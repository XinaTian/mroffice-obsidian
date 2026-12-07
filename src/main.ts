// MR Office for Obsidian: the Word, Excel and PowerPoint files in a vault (and,
// when the person turns it on, PDFs) open in an MR Office view, and the
// editor's saves are written back into the vault file -- by themselves, a
// moment after each change, as Obsidian saves notes.
//
// Where the editor runs:
//  - On this computer, when MR Office's desktop app is running: the app
//    reads the vault file from its path and serves the editor's frame from
//    its own address on 127.0.0.1 (../core/local.ts). No sign-in, and
//    nothing is sent to MR Office's servers. Installed but not running, the
//    app is started in the background with its own link (./desktop-app.ts;
//    the setting "Start the desktop app in the background"), and quits by
//    itself a while after the plugin's views close (each view says it edits
//    through the app: LocalApi.presence). Not installed: "Get the desktop
//    app" downloads this computer's installer in the browser, and the file
//    opens here by itself once the app runs.
//  - Otherwise through the person's MR Office account (OAuth in the browser;
//    the tokens in Obsidian's secret storage, never in the vault): a working
//    copy of the file is kept there while it is open. The setting "Local
//    only: never upload" refuses this and asks for the desktop app instead.

import {
  getLanguage,
  FileSystemAdapter,
  FileView,
  Menu,
  Notice,
  Plugin,
  PluginSettingTab,
  Setting,
  TFile,
  requestUrl,
  type App,
  type SettingDefinitionItem,
  type TAbstractFile,
  type WorkspaceLeaf,
} from "obsidian";

import { createHash } from "node:crypto";
import { translator } from "./i18n.ts";
import { hostname } from "node:os";

import { Account, NotSignedIn, type SecretStore } from "../core/account.ts";
import { mountEditor, type MountedEditor, type SavedEvent } from "../core/frame.ts";
import { LocalApi, LocalDesktopGone, findLocalDesktop, type LocalDesktop, type LocalDesktopSearch } from "../core/local.ts";
import { BACKGROUND_LINK, openDesktopLink, thisComputersDownload } from "./desktop-app.ts";
import { ApiError, FileSession, PersonalApi, fileKey, sha256, type ClientInfo, type FilesApi } from "../core/personal.ts";

export const VIEW_TYPE = "mroffice-editor";
const OFFICE_EXTENSIONS = ["docx", "xlsx", "pptx"];
/** A moment after a change, the editor saves and the file is written. */
const AUTOSAVE_MS = 2_000;
/** How long one look for the desktop app is good for (several views open at once). */
const DESKTOP_LOOK_MS = 3_000;
/** How long a desktop app started in the background has to answer (a launch on a busy computer). */
const DESKTOP_START_MS = 180_000;
/** An app that answers it cannot open files for Obsidian for this long after it was started is taken at its word. */
const DESKTOP_OUTDATED_MS = 45_000;
/** The app is started again at most this often (several views opening at once share one start). */
const DESKTOP_WAKE_AGAIN_MS = 30_000;
/** How often a view waiting for the desktop app looks for it (the person installing or starting it). */
const DESKTOP_WATCH_MS = 3_000;
/** How often the plugin tells the app that its views still edit through it. */
const PRESENCE_MS = 30_000;
/** What the desktop app answers while its services still start, and how often an open is tried again then (2 s apart). */
const STARTING_CODES = new Set(["editor_host_unavailable", "editor_host_starting"]);
const STARTING_RETRIES = 45;
/** How long the first local open waits before it says the app may be asking the person. */
const ASKING_HINT_MS = 4_000;

interface Settings {
  url: string;
  openPdf: boolean;
  /** Never the account's working copy: only MR Office's desktop app on this computer. */
  localOnly: boolean;
  /** Installed but not running, the desktop app is started in the background (no window). */
  startDesktop: boolean;
}

const DEFAULTS: Settings = { url: "https://mroffice.ai", openPdf: false, localOnly: false, startDesktop: true };

/** The plugin's words in Obsidian's language (./i18n.ts); the language is read once, as Obsidian applies a change on restart. */
const t = translator(getLanguage());

/** Obsidian's secret storage (1.11.4, the plugin's minAppVersion): never a file in the vault, never synced with it. */
function secretStore(app: App): SecretStore {
  const id = (key: string) => `mroffice-${createHash("sha256").update(key).digest("hex").slice(0, 32)}`;
  const secrets = app.secretStorage;
  return {
    get: async (key) => secrets.getSecret(id(key)) || undefined,
    set: async (key, value) => secrets.setSecret(id(key), value),
    delete: async (key) => secrets.setSecret(id(key), ""),
  };
}

/** fetch over Obsidian's requestUrl: MR Office's API is not held to the window's CORS. */
const obsidianFetch: typeof fetch = async (input, init) => {
  const url = typeof input === "string" ? input : input instanceof URL ? input.href : input.url;
  const headers: Record<string, string> = {};
  new Headers(init?.headers).forEach((value, key) => (headers[key] = value));
  let body: string | ArrayBuffer | undefined;
  const raw = init?.body;
  if (typeof raw === "string") body = raw;
  else if (raw instanceof URLSearchParams) body = raw.toString();
  else if (raw instanceof Uint8Array) body = raw.buffer.slice(raw.byteOffset, raw.byteOffset + raw.byteLength) as ArrayBuffer;
  else if (raw instanceof ArrayBuffer) body = raw;
  const response = await requestUrl({ url, method: init?.method ?? "GET", headers, body, throw: false });
  return new Response(response.status === 204 || response.status === 304 ? null : response.arrayBuffer, {
    status: response.status,
    headers: response.headers,
  });
};

export default class MrOfficePlugin extends Plugin {
  settings: Settings = { ...DEFAULTS };
  account!: Account;
  api!: PersonalApi;
  private pdfRegistered = false;
  private looked: { at: number; search: Promise<LocalDesktopSearch> } | null = null;
  private waking: { at: number; started: Promise<boolean> } | null = null;
  /** When this run of the plugin last started the desktop app (an older app opens its window). */
  private wokeAt = 0;
  private toldToUpdate = false;
  private toldAboutAsking = false;
  /** What each desktop app was last told of the views editing through it, by endpoint. */
  private presence = new Map<string, { api: LocalApi; open: number }>();
  private presenceTimer: number | null = null;
  /** Starts the installed desktop app with its link (tests and checks put their own here). */
  openDesktopLink: (link: string) => Promise<boolean> = openDesktopLink;

  async onload(): Promise<void> {
    this.settings = { ...DEFAULTS, ...((await this.loadData()) as Partial<Settings> | null) };
    this.connect();
    this.registerView(VIEW_TYPE, (leaf) => new MrOfficeView(leaf, this));
    this.registerExtensions(OFFICE_EXTENSIONS, VIEW_TYPE);
    this.applyPdfSetting();
    this.addSettingTab(new MrOfficeSettings(this.app, this));
    this.addCommand({ id: "sign-in", name: t("signIn"), callback: () => void this.signIn() });
    this.addCommand({ id: "sign-out", name: t("signOut"), callback: () => void this.signOut() });
    this.addCommand({
      id: "save",
      name: t("saveCommand"),
      checkCallback: (checking) => {
        const view = this.app.workspace.getActiveViewOfType(MrOfficeView);
        if (!view) return false;
        if (!checking) void view.save(true);
        return true;
      },
    });
    this.registerEvent(
      this.app.workspace.on("file-menu", (menu: Menu, file: TAbstractFile) => {
        if (!(file instanceof TFile) || ![...OFFICE_EXTENSIONS, "pdf"].includes(file.extension.toLowerCase())) return;
        menu.addItem((item) =>
          item
            .setTitle(t("openIn"))
            .setIcon("file-pen")
            .onClick(async () => {
              const leaf = this.app.workspace.getLeaf(true);
              await leaf.setViewState({ type: VIEW_TYPE, state: { file: file.path }, active: true });
            }),
        );
      }),
    );
  }

  /** This integration, as MR Office (the account's API, the desktop app) knows it. */
  get client(): ClientInfo {
    return { name: "obsidian", version: this.manifest.version };
  }

  /** The account and the API for the configured address. */
  connect(): void {
    this.account = new Account({
      url: this.settings.url || DEFAULTS.url,
      secrets: secretStore(this.app),
      openUrl: (url) => {
        window.open(url);
      },
      clientMetadataUrl: "https://mroffice.ai/obsidian/client.json",
      clientName: "MR Office for Obsidian",
      softwareId: "mroffice-obsidian",
      fetch: obsidianFetch,
      timers: {
        set: (callback, ms) => window.setTimeout(callback, ms),
        clear: (handle) => window.clearTimeout(handle as number),
      },
    });
    this.api = new PersonalApi(this.account, this.client);
    this.account.onDidChange(() => this.restartViews((view) => !view.local));
  }

  /** MR Office's desktop app on this computer, looked for now (or a moment ago). */
  localDesktop(fresh = false): Promise<LocalDesktopSearch> {
    if (!fresh && this.looked && Date.now() - this.looked.at < DESKTOP_LOOK_MS) return this.looked.search;
    const search = findLocalDesktop().catch((): LocalDesktopSearch => ({ status: "none" }));
    this.looked = { at: Date.now(), search };
    return search;
  }

  /**
   * The installed desktop app started in the background with its own link
   * (no window; ./desktop-app.ts): false when it is not installed, or cannot
   * open files for Obsidian here (Linux). Views asking at once share one start.
   */
  wakeDesktop(): Promise<boolean> {
    if (this.waking && Date.now() - this.waking.at < DESKTOP_WAKE_AGAIN_MS) return this.waking.started;
    const started = this.openDesktopLink(BACKGROUND_LINK).catch(() => false);
    this.waking = { at: Date.now(), started };
    void started.then((yes) => {
      if (yes) this.wokeAt = Date.now();
    });
    return started;
  }

  /**
   * Looks for the desktop app until it opens files for Obsidian, for up to
   * ``timeoutMs`` (``gone``: the view stopped waiting). An app that keeps
   * answering it cannot (an older version) is taken at its word after a while.
   */
  async waitForDesktop(timeoutMs: number, gone: () => boolean): Promise<LocalDesktopSearch> {
    const until = Date.now() + timeoutMs;
    let outdatedSince = 0;
    for (;;) {
      const search = await this.localDesktop(true);
      if (gone() || search.status === "found") return search;
      if (search.status === "outdated") {
        outdatedSince ||= Date.now();
        if (Date.now() - outdatedSince >= DESKTOP_OUTDATED_MS) return search;
      } else outdatedSince = 0;
      if (Date.now() >= until) return search;
      await new Promise((resolve) => window.setTimeout(resolve, 1_000));
    }
  }

  /** A view opened a file through ``desktop``: an older app this plugin started opened its window, which the person is told once. */
  foundDesktop(desktop: LocalDesktop): void {
    if (desktop.background || this.toldToUpdate || !this.wokeAt || Date.now() - this.wokeAt > DESKTOP_START_MS + 60_000) return;
    this.toldToUpdate = true;
    new Notice(`MR Office: ${t("updateForBackground", { app: desktop.app, version: desktop.version })}`, 12_000);
  }

  /** Once a run: the first local open is slow, perhaps the app asking the person whether Obsidian may open files in it. */
  hintAsking(app: string): void {
    if (this.toldAboutAsking) return;
    this.toldAboutAsking = true;
    new Notice(`MR Office: ${t("answerDesktop", { app })}`, 10_000);
  }

  /**
   * Tells each desktop app how many views edit through it (a view with its
   * editor open, unsaved changes or a save being written), at once when that
   * changes and every half minute while any do; 0 once none does. An app
   * started for the plugin alone quits a while after that.
   */
  notePresence(again = false): void {
    const now = new Map<string, { api: LocalApi; open: number }>();
    for (const leaf of this.app.workspace.getLeavesOfType(VIEW_TYPE)) {
      const view = leaf.view;
      const api = view instanceof MrOfficeView ? view.localUse() : null;
      if (!api) continue;
      const entry = now.get(api.desktop.endpoint) ?? { api, open: 0 };
      entry.open += 1;
      now.set(api.desktop.endpoint, entry);
    }
    for (const [endpoint, last] of this.presence) if (!now.has(endpoint)) void last.api.presence(0);
    for (const [endpoint, entry] of now) {
      if (again || this.presence.get(endpoint)?.open !== entry.open) void entry.api.presence(entry.open);
    }
    this.presence = now;
    if (now.size && this.presenceTimer === null) this.presenceTimer = window.setInterval(() => this.notePresence(true), PRESENCE_MS);
    else if (!now.size && this.presenceTimer !== null) {
      window.clearInterval(this.presenceTimer);
      this.presenceTimer = null;
    }
  }

  onunload(): void {
    if (this.presenceTimer !== null) window.clearInterval(this.presenceTimer);
    this.presenceTimer = null;
    // Obsidian closing, or the plugin turned off: the views are gone.
    for (const entry of this.presence.values()) void entry.api.presence(0);
    this.presence.clear();
  }

  restartViews(which: (view: MrOfficeView) => boolean = () => true): void {
    for (const leaf of this.app.workspace.getLeavesOfType(VIEW_TYPE)) {
      const view = leaf.view;
      if (view instanceof MrOfficeView && which(view)) void view.restart();
    }
  }

  applyPdfSetting(): void {
    if (this.settings.openPdf && !this.pdfRegistered) {
      try {
        this.registerExtensions(["pdf"], VIEW_TYPE);
        this.pdfRegistered = true;
      } catch {
        new Notice(`MR Office: ${t("pdfTaken")}`);
      }
    } else if (!this.settings.openPdf && this.pdfRegistered) {
      // Back to Obsidian's own PDF viewer.
      (this.app as App & { viewRegistry?: { unregisterExtensions(extensions: string[]): void; registerExtensions(extensions: string[], type: string): void } }).viewRegistry?.unregisterExtensions(["pdf"]);
      (this.app as App & { viewRegistry?: { registerExtensions(extensions: string[], type: string): void } }).viewRegistry?.registerExtensions(["pdf"], "pdf");
      this.pdfRegistered = false;
    }
  }

  async saveSettings(): Promise<void> {
    await this.saveData(this.settings);
  }

  /** A setting changed (either settings interface): kept, and what follows from it done. */
  async changeSetting<K extends keyof Settings>(key: K, value: Settings[K]): Promise<void> {
    this.settings[key] = value;
    await this.saveSettings();
    if (key === "openPdf") this.applyPdfSetting();
    if (key === "url") this.connect();
    // A file that was open through the account is closed there when the person turns local-only on.
    if (key === "localOnly") this.restartViews((view) => !view.local);
  }

  async signIn(): Promise<void> {
    try {
      new Notice(`MR Office: ${t("allowInBrowser")}`);
      const credentials = await this.account.signIn();
      new Notice(`MR Office: ${credentials.account ? t("noticeSignedInAs", { email: credentials.account.email }) : t("noticeSignedIn")}`);
    } catch (error) {
      new Notice(`MR Office: ${error instanceof Error ? error.message : String(error)}`);
    }
  }

  async signOut(): Promise<void> {
    const signedOut = await this.account.signOut();
    new Notice(`MR Office: ${signedOut ? t("noticeSignedOut") : t("noticeWasNotSignedIn")}`);
  }
}

/** The vault file a view holds: what it is opened under, and its bytes as last read or written. */
interface Source {
  readonly key: string;
  readonly name: string;
  /** Its absolute path on disk (what the desktop app reads); undefined when the vault is not a folder on disk. */
  readonly path: string | undefined;
  bytes: Uint8Array;
}

export class MrOfficeView extends FileView {
  private readonly plugin: MrOfficePlugin;
  private source: Source | null = null;
  private session: FileSession | null = null;
  private editor: MountedEditor | null = null;
  private modified = false;
  private timer: number | null = null;
  private writes: Promise<unknown> = Promise.resolve();
  private writtenVersion: number | null = null;
  private writing = 0;
  private readyListeners: (() => void)[] = [];
  private starts = 0;
  /** Opens tried again while a desktop app just started was still starting its services (an older app says it is ready too soon). */
  private startingRetries = 0;
  /** An open is tried again in a moment: the editor's own report of the refusal is not shown meanwhile. */
  private retrying = false;
  /** Looking for the desktop app while a screen asks for it (the person installing or starting it). */
  private watch: number | null = null;
  private where!: HTMLElement;
  private host!: HTMLElement;
  private panel!: HTMLElement;
  allowNoFile = false;

  constructor(leaf: WorkspaceLeaf, plugin: MrOfficePlugin) {
    super(leaf);
    this.plugin = plugin;
    this.navigation = true;
  }

  getViewType(): string {
    return VIEW_TYPE;
  }

  getIcon(): string {
    return "file-pen";
  }

  getDisplayText(): string {
    return this.file?.name ?? "MR Office";
  }

  canAcceptExtension(extension: string): boolean {
    return [...OFFICE_EXTENSIONS, "pdf"].includes(extension.toLowerCase());
  }

  /** Whether the open editor runs on this computer (the desktop app); null with no editor open. */
  get local(): boolean | null {
    return this.editor && this.session ? this.session.api.local : null;
  }

  /** The desktop app this view edits through now (its editor open, unsaved changes, a save being written), or null. */
  localUse(): LocalApi | null {
    const api = this.session?.api;
    if (!(api instanceof LocalApi)) return null;
    return this.editor || this.modified || this.writing > 0 ? api : null;
  }

  async onOpen(): Promise<void> {
    this.contentEl.empty();
    this.contentEl.addClass("mroffice-view");
    this.where = this.contentEl.createDiv({ cls: "mroffice-where" });
    this.where.hide();
    this.host = this.contentEl.createDiv({ cls: "mroffice-host" });
    this.panel = this.contentEl.createDiv({ cls: "mroffice-panel" });
    this.registerEvent(
      this.app.vault.on("modify", (file) => {
        if (file === this.file) void this.changedOnDisk();
      }),
    );
    this.registerEvent(this.app.workspace.on("css-change", () => this.editor?.setTheme(this.theme())));
  }

  async onLoadFile(file: TFile): Promise<void> {
    const bytes = new Uint8Array(await this.app.vault.readBinary(file));
    const vaultId = (this.app as App & { appId?: string }).appId ?? this.app.vault.getName();
    const adapter = this.app.vault.adapter;
    this.source = {
      key: fileKey("obs", `${hostname()}\n${vaultId}`, file.path),
      name: file.name,
      path: adapter instanceof FileSystemAdapter ? adapter.getFullPath(file.path) : undefined,
      bytes,
    };
    this.session = null;
    this.modified = false;
    this.writtenVersion = null;
    void this.start();
  }

  async onUnloadFile(): Promise<void> {
    if (this.modified) await this.save(false).catch(() => undefined);
    this.starts += 1;
    this.stopWatching();
    await this.unmount();
    await this.writes;
    this.session = null;
    this.source = null;
    this.plugin.notePresence();
  }

  async onClose(): Promise<void> {
    if (this.timer !== null) window.clearTimeout(this.timer);
    // Closed within the moment before an edit's autosave: saved and written now, while the editor's
    // frame is still there. (Obsidian takes a closed tab's page away before onClose, and a frame no
    // longer on the page cannot save: then this is skipped, never waited for.)
    if (this.editor && this.modified && this.host?.isConnected) {
      await Promise.race([this.save(false), new Promise((resolve) => window.setTimeout(resolve, 5_000))]).catch(() => undefined);
    }
    this.starts += 1;
    this.stopWatching();
    await this.unmount();
    await this.writes;
    // Nothing of this view edits through the desktop app any more: an app started for the plugin may quit.
    this.modified = false;
    this.session = null;
    this.plugin.notePresence();
  }

  private theme(): "light" | "dark" {
    return document.body.classList.contains("theme-dark") ? "dark" : "light";
  }

  private show(text: string, actions: { label: string; run: () => void; primary?: boolean }[] = [], fine?: string): void {
    this.stopWatching();
    this.where.hide();
    this.host.hide();
    this.panel.show();
    this.panel.empty();
    const card = this.panel.createDiv({ cls: "mroffice-card" });
    card.createEl("h3", { text: this.file?.name ?? "MR Office" });
    card.createEl("p", { text });
    const row = card.createDiv({ cls: "mroffice-actions" });
    for (const action of actions) {
      const button = row.createEl("button", { text: action.label, cls: action.primary ? "mod-cta" : "" });
      button.addEventListener("click", action.run);
    }
    if (fine) card.createEl("p", { text: fine, cls: "mroffice-fine" });
  }

  /**
   * Opens the file where it may be opened: in MR Office's desktop app on this
   * computer when it runs, or when it is installed and can be started in the
   * background (the setting, on by default); else, unless "Local only"
   * refuses it, through the person's MR Office account (signed in: the
   * editor; not: the sign-in screen). A screen that asks for the desktop app
   * goes on looking for it, and the file opens as soon as it runs.
   */
  async start(): Promise<void> {
    const source = this.source;
    if (!source) return;
    const turn = (this.starts += 1);
    const previous = this.session;
    this.retrying = false;
    this.stopWatching();
    await this.unmount();
    this.session = null;
    // "Local only" turned on over a file open through the account: its working copy there goes.
    if (this.plugin.settings.localOnly && previous && !previous.api.local) await previous.api.forget(previous.key).catch(() => undefined);
    const gone = () => turn !== this.starts || source !== this.source;
    let search = await this.plugin.localDesktop(true);
    if (gone()) return;
    // Not running: started in the background when it is installed, and waited for.
    let installed: boolean | null = null;
    if (source.path && (search.status === "starting" || (search.status === "none" && this.plugin.settings.startDesktop))) {
      installed = search.status === "starting" || (await this.plugin.wakeDesktop());
      if (gone()) return;
      if (installed) {
        this.show(t("startingDesktop"));
        search = await this.plugin.waitForDesktop(DESKTOP_START_MS, gone);
        if (gone()) return;
      }
    }
    if (search.status === "found" && source.path) {
      this.mountOn(source, new LocalApi(search.desktop, this.plugin.client), t("here", { app: search.desktop.app }));
      this.plugin.foundDesktop(search.desktop);
      return;
    }
    const again = { label: t("tryAgain"), run: () => void this.start() };
    const download = thisComputersDownload(getLanguage() || navigator.language || "en");
    // Its installer for this computer, downloaded in the browser (never by the plugin), unless it is installed.
    const get = download && (installed !== true || search.status === "outdated") ? [{ label: t("getDesktop"), run: () => void window.open(download.url) }] : [];
    const outdated =
      search.status === "outdated" ? t("outdated", { app: search.app, version: search.version }) : "";
    // Which screen: the app runs but is too old; Linux (no desktop app that opens files for Obsidian);
    // not installed (its link opened nothing); or installed and not running.
    const missing = !outdated && installed === false;
    const linux = !download && !outdated;
    const fine = (text: string) =>
      [text, !outdated && download && installed !== true ? t("downloadFine", { file: download.file }) : ""]
        .filter(Boolean)
        .join(" ")
        // No space after a full stop of Chinese or Japanese.
        .replace(/([。！？」』）])\s+/g, "$1");
    if (this.plugin.settings.localOnly) {
      this.show(
        outdated || (linux ? t("linuxDesktop") : missing ? t("notInstalledLocal") : `${t("startDesktop")} ${t("opensByItself")}`),
        linux ? [{ ...again, primary: true }] : [...get.map((action) => ({ ...action, primary: true })), again],
        fine(t("localOnlyFine", { setting: t("localOnlyName") })),
      );
      this.watchForDesktop(turn, search.status);
      return;
    }
    if (!(await this.plugin.account.credentials())) {
      if (gone()) return;
      this.show(
        linux ? `${t("linuxDesktop")} ${t("linuxSignIn")}` : missing ? t("notInstalled") : `${t("notRunning")} ${t("opensByItself")}`,
        [{ label: t("signInToMrOffice"), primary: true, run: () => void this.plugin.signIn() }, ...get, ...(linux ? [] : [again])],
        fine(`${outdated ? `${outdated} ` : ""}${t("accountFine", { setting: t("localOnlyName") })}`),
      );
      this.watchForDesktop(turn, search.status);
      return;
    }
    if (gone()) return;
    this.mountOn(source, this.plugin.api, t("throughAccount"));
  }

  /**
   * While a screen asks for the desktop app: looks for it every few seconds
   * (the person installing it, starting it, updating it), and opens the file
   * through it as soon as it can (``shown``: what was found when the screen
   * was drawn; anything else draws it again).
   */
  private watchForDesktop(turn: number, shown: LocalDesktopSearch["status"]): void {
    this.stopWatching();
    if (!this.source?.path) return;
    const look = async () => {
      if (turn !== this.starts) return this.stopWatching();
      const search = await this.plugin.localDesktop(true);
      if (turn !== this.starts) return;
      if (search.status === "found" || (search.status !== shown && search.status !== "starting")) {
        this.stopWatching();
        void this.start();
      }
    };
    this.watch = window.setInterval(() => void look(), DESKTOP_WATCH_MS);
  }

  private stopWatching(): void {
    if (this.watch !== null) window.clearInterval(this.watch);
    this.watch = null;
  }

  /** start(), after the open editor's edits are saved and written (a setting or the sign-in changed under it). */
  async restart(): Promise<void> {
    if (this.editor && this.modified) await this.save(false).catch(() => undefined);
    await this.start();
  }

  /** Mounts the editor's frame on `api` (the account's, or the desktop app's). */
  private mountOn(source: Source, api: FilesApi, where: string): void {
    const session = new FileSession(api, source.key, source.name, source.bytes, source.path);
    this.session = session;
    this.panel.hide();
    this.where.setText(where);
    this.where.toggleClass("mroffice-where-local", api.local);
    this.where.show();
    this.host.show();
    this.editor = mountEditor({
      container: this.host,
      origin: api.url,
      locale: getLanguage() || navigator.language || "en",
      theme: this.theme(),
      title: session.name,
      token: async () => {
        // The first local open may wait for the person to allow Obsidian in the app.
        const hint = api instanceof LocalApi ? window.setTimeout(() => this.plugin.hintAsking(api.desktop.app), ASKING_HINT_MS) : null;
        try {
          return (await session.token()).token;
        } catch (error) {
          if (error instanceof NotSignedIn) void this.start();
          else if (api instanceof LocalApi && error instanceof ApiError && STARTING_CODES.has(error.code) && this.startingRetries < STARTING_RETRIES) {
            // The app answers before its services do (MR Office 0.1.11 started by its link): opened again in a moment.
            this.startingRetries += 1;
            this.retrying = true;
            void this.unmount().then(() => {
              this.show(t("startingDesktop"));
              window.setTimeout(() => void this.start(), 2_000);
            });
          } else if (error instanceof LocalDesktopGone) this.failed(t("desktopGone", { app: error.app }));
          else if (error instanceof ApiError) this.failed(error.message);
          throw error;
        } finally {
          if (hint !== null) window.clearTimeout(hint);
        }
      },
      onReady: () => {
        this.startingRetries = 0;
        const listeners = this.readyListeners;
        this.readyListeners = [];
        for (const listener of listeners) listener();
      },
      onModified: (modified) => {
        this.modified = modified;
        if (modified) this.schedule();
      },
      onSaved: (saved) => void this.write(saved),
      onError: (error) => {
        if (error.fatal) this.failed(error.message);
        else new Notice(`MR Office: ${error.message}`);
      },
      onDownload: (download) => void this.download(download),
    });
    this.plugin.notePresence();
  }

  private failed(message: string): void {
    if (this.retrying) return;
    void this.unmount().then(() => this.show(message, [{ label: t("tryAgain"), run: () => void this.start() }]));
  }

  private async unmount(): Promise<void> {
    const editor = this.editor;
    this.editor = null;
    this.host?.empty();
    if (editor) await editor.destroy().catch(() => undefined);
    if (editor) this.plugin.notePresence();
  }

  /** Resolves when the editor has the file open (tests, commands). */
  whenReady(): Promise<void> {
    return new Promise((resolve) => this.readyListeners.push(resolve));
  }

  /** The open editor's Automation API (handle.word.insertText…). */
  get handle(): MountedEditor["handle"] | null {
    return this.editor?.handle ?? null;
  }

  private schedule(): void {
    if (this.timer !== null) window.clearTimeout(this.timer);
    this.timer = window.setTimeout(() => {
      this.timer = null;
      void this.save(false);
    }, AUTOSAVE_MS);
  }

  /** Saves the editor and writes the file (a no-op when nothing changed). */
  async save(announce: boolean): Promise<void> {
    if (!this.editor) return;
    try {
      const saved = await this.editor.save();
      await this.write(saved);
      if (announce) new Notice(`MR Office: ${t("savedFile", { name: this.file?.name ?? t("theFile") })}`);
    } catch (error) {
      new Notice(`MR Office: ${t("saveFailed", { message: error instanceof Error ? error.message : String(error) })}`);
      if (this.modified) this.schedule();
    }
  }

  /** Writes a save's file into the vault, one write at a time and each version once. */
  private write(saved: SavedEvent): Promise<void> {
    const run = async () => {
      const file = this.file;
      const session = this.session;
      const source = this.source;
      if (!file || !session || !source) return;
      if (saved.version !== null && saved.version === this.writtenVersion) return;
      if (saved.unchanged && saved.version === null) return;
      const bytes = await session.saved(saved.version);
      if (session !== this.session) return;
      session.replace(bytes);
      source.bytes = bytes;
      this.writtenVersion = saved.version;
      await this.app.vault.modifyBinary(file, bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer);
    };
    this.writing += 1;
    const next = this.writes.then(run, run).finally(() => {
      this.writing -= 1;
      if (!this.editor) this.plugin.notePresence();
    });
    this.writes = next.catch(() => undefined);
    return next;
  }

  /** The vault file changed (sync, another app): an unedited editor follows it. */
  private async changedOnDisk(): Promise<void> {
    const file = this.file;
    const source = this.source;
    if (!file || !source) return;
    const bytes = new Uint8Array(await this.app.vault.readBinary(file));
    if (sha256(bytes) === sha256(source.bytes)) return; // our own write
    if (this.modified) {
      new Notice(`MR Office: ${t("changedOnDisk", { name: file.name })}`);
      return;
    }
    const session = this.session;
    await this.unmount();
    if (session) await session.api.forget(session.key).catch(() => undefined);
    if (source !== this.source) return;
    source.bytes = bytes;
    this.writtenVersion = null;
    await this.start();
  }

  private async download(download: { name: string; handledBy: string; data?: ArrayBuffer; blob?: Blob; url?: string }): Promise<void> {
    if (download.handledBy !== "host") return;
    let data = download.data ?? (download.blob ? await download.blob.arrayBuffer() : null);
    if (!data && download.url) data = (await requestUrl({ url: download.url })).arrayBuffer;
    if (!data) return;
    const folder = this.file?.parent?.path ?? "";
    const base = download.name.replace(/[\\/:*?"<>|]/g, "_") || "download";
    let path = folder ? `${folder}/${base}` : base;
    for (let n = 2; this.app.vault.getAbstractFileByPath(path); n += 1) path = (folder ? `${folder}/` : "") + base.replace(/(\.[^.]*)?$/, ` ${n}$1`);
    await this.app.vault.createBinary(path, data);
    new Notice(`MR Office: ${t("savedPath", { path })}`);
  }
}

class MrOfficeSettings extends PluginSettingTab {
  private readonly plugin: MrOfficePlugin;

  constructor(app: App, plugin: MrOfficePlugin) {
    super(app, plugin);
    this.plugin = plugin;
  }

  /**
   * The settings, declared (Obsidian 1.13 and later: drawn, searched and kept
   * by Obsidian; display() below is not called there).
   */
  getSettingDefinitions(): SettingDefinitionItem[] {
    return [
      { name: t("localOnlyName"), desc: t("localOnlyDesc"), aliases: ["offline", "desktop app", "privacy", "upload"], control: { type: "toggle", key: "localOnly", defaultValue: DEFAULTS.localOnly } },
      { name: t("startDesktopName"), desc: t("startDesktopDesc"), aliases: ["desktop app", "background", "start", "launch"], control: { type: "toggle", key: "startDesktop", defaultValue: DEFAULTS.startDesktop } },
      { name: t("pdfName"), desc: t("pdfDesc"), aliases: ["pdf"], control: { type: "toggle", key: "openPdf", defaultValue: DEFAULTS.openPdf } },
      { name: t("accountName"), desc: t("accountDesc"), aliases: ["sign in", "sign out", "login"], render: (setting) => this.accountRow(setting) },
      { name: t("urlName"), desc: t("urlDesc"), control: { type: "text", key: "url", placeholder: DEFAULTS.url, defaultValue: DEFAULTS.url } },
    ];
  }

  getControlValue(key: string): unknown {
    return (this.plugin.settings as unknown as Record<string, unknown>)[key];
  }

  async setControlValue(key: string, value: unknown): Promise<void> {
    if (key === "localOnly" || key === "openPdf" || key === "startDesktop") await this.plugin.changeSetting(key, value === true);
    else if (key === "url") await this.plugin.changeSetting("url", (typeof value === "string" ? value.trim() : "") || DEFAULTS.url);
  }

  /** Draws the settings again: Obsidian's own redraw where it has one (1.13), display() before. */
  private redraw(): void {
    const update = (this as unknown as { update?: () => void }).update;
    if (typeof update === "function") update.call(this);
    else this.display();
  }

  /** Who is signed in, and the button to sign in or out. */
  private accountRow(setting: Setting): void {
    setting.setName(t("accountName")).setDesc(`${t("accountDesc")} ${t("checking")}`);
    void this.plugin.account.credentials().then((credentials) => {
      setting.setDesc(`${t("accountDesc")} ${credentials ? (credentials.account ? t("signedInAs", { email: credentials.account.email }) : t("signedInNoEmail")) : t("notSignedIn")}`);
      setting.addButton((button) =>
        credentials
          ? button.setButtonText(t("signOut")).onClick(async () => {
              await this.plugin.signOut();
              this.redraw();
            })
          : button
              .setButtonText(t("signIn"))
              .setCta()
              .onClick(async () => {
                await this.plugin.signIn();
                this.redraw();
              }),
      );
    });
  }

  /** Obsidian before 1.13 (the plugin's minAppVersion is 1.11.4): the same settings, drawn here. */
  display(): void {
    const { containerEl } = this;
    containerEl.empty();
    new Setting(containerEl)
      .setName(t("localOnlyName"))
      .setDesc(t("localOnlyDesc"))
      .addToggle((toggle) => toggle.setValue(this.plugin.settings.localOnly).onChange((value) => this.plugin.changeSetting("localOnly", value)));
    new Setting(containerEl)
      .setName(t("startDesktopName"))
      .setDesc(t("startDesktopDesc"))
      .addToggle((toggle) => toggle.setValue(this.plugin.settings.startDesktop).onChange((value) => this.plugin.changeSetting("startDesktop", value)));
    new Setting(containerEl)
      .setName(t("pdfName"))
      .setDesc(t("pdfDesc"))
      .addToggle((toggle) => toggle.setValue(this.plugin.settings.openPdf).onChange((value) => this.plugin.changeSetting("openPdf", value)));
    this.accountRow(new Setting(containerEl));
    new Setting(containerEl)
      .setName(t("urlName"))
      .setDesc(t("urlDesc"))
      .addText((text) =>
        text
          .setPlaceholder(DEFAULTS.url)
          .setValue(this.plugin.settings.url)
          .onChange((value) => this.plugin.changeSetting("url", value.trim() || DEFAULTS.url)),
      );
  }
}
