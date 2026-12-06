// MR Office for Obsidian: the Word, Excel and PowerPoint files in a vault (and,
// when the person turns it on, PDFs) open in an MR Office view, and the
// editor's saves are written back into the vault file -- by themselves, a
// moment after each change, as Obsidian saves notes.
//
// Where the editor runs:
//  - On this computer, when MR Office's desktop app is running: the app
//    reads the vault file from its path and serves the editor's frame from
//    its own address on 127.0.0.1 (../core/local.ts). No sign-in, and
//    nothing is sent to MR Office's servers.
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
import { LocalApi, LocalDesktopGone, findLocalDesktop, type LocalDesktopSearch } from "../core/local.ts";
import { ApiError, FileSession, PersonalApi, fileKey, sha256, type ClientInfo, type FilesApi } from "../core/personal.ts";

export const VIEW_TYPE = "mroffice-editor";
const OFFICE_EXTENSIONS = ["docx", "xlsx", "pptx"];
/** A moment after a change, the editor saves and the file is written. */
const AUTOSAVE_MS = 2_000;
/** How long one look for the desktop app is good for (several views open at once). */
const DESKTOP_LOOK_MS = 3_000;
const DOWNLOAD_URL = "https://mroffice.ai/download";

interface Settings {
  url: string;
  openPdf: boolean;
  /** Never the account's working copy: only MR Office's desktop app on this computer. */
  localOnly: boolean;
}

const DEFAULTS: Settings = { url: "https://mroffice.ai", openPdf: false, localOnly: false };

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
  private readyListeners: (() => void)[] = [];
  private starts = 0;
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
    await this.unmount();
    this.session = null;
    this.source = null;
  }

  async onClose(): Promise<void> {
    if (this.timer !== null) window.clearTimeout(this.timer);
    this.starts += 1;
    await this.unmount();
  }

  private theme(): "light" | "dark" {
    return document.body.classList.contains("theme-dark") ? "dark" : "light";
  }

  private show(text: string, actions: { label: string; run: () => void; primary?: boolean }[] = [], fine?: string): void {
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
   * computer when it runs; else, unless "Local only" refuses it, through the
   * person's MR Office account (signed in: the editor; not: the sign-in screen).
   */
  async start(): Promise<void> {
    const source = this.source;
    if (!source) return;
    const turn = (this.starts += 1);
    const previous = this.session;
    await this.unmount();
    this.session = null;
    // "Local only" turned on over a file open through the account: its working copy there goes.
    if (this.plugin.settings.localOnly && previous && !previous.api.local) await previous.api.forget(previous.key).catch(() => undefined);
    const search = await this.plugin.localDesktop(true);
    if (turn !== this.starts || source !== this.source) return;
    const again = { label: t("tryAgain"), run: () => void this.start() };
    if (search.status === "found" && source.path) {
      this.mountOn(source, new LocalApi(search.desktop, this.plugin.client), t("here", { app: search.desktop.app }));
      return;
    }
    const outdated =
      search.status === "outdated" ? t("outdated", { app: search.app, version: search.version }) : "";
    if (this.plugin.settings.localOnly) {
      this.show(
        outdated || t("startDesktop"),
        [
          { ...again, primary: true },
          { label: t("getDesktop"), run: () => void window.open(DOWNLOAD_URL) },
        ],
        t("localOnlyFine", { setting: t("localOnlyName") }),
      );
      return;
    }
    if (!(await this.plugin.account.credentials())) {
      if (turn !== this.starts) return;
      this.show(
        t("notRunning"),
        [
          { label: t("signInToMrOffice"), primary: true, run: () => void this.plugin.signIn() },
          { ...again, label: t("iStartedIt") },
        ],
        `${outdated ? `${outdated} ` : ""}${t("accountFine", { setting: t("localOnlyName") })}`,
      );
      return;
    }
    if (turn !== this.starts) return;
    this.mountOn(source, this.plugin.api, t("throughAccount"));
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
        try {
          return (await session.token()).token;
        } catch (error) {
          if (error instanceof NotSignedIn) void this.start();
          else if (error instanceof LocalDesktopGone) this.failed(t("desktopGone", { app: error.app }));
          else if (error instanceof ApiError) this.failed(error.message);
          throw error;
        }
      },
      onReady: () => {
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
  }

  private failed(message: string): void {
    void this.unmount().then(() => this.show(message, [{ label: t("tryAgain"), run: () => void this.start() }]));
  }

  private async unmount(): Promise<void> {
    const editor = this.editor;
    this.editor = null;
    this.host?.empty();
    if (editor) await editor.destroy().catch(() => undefined);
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
    const next = this.writes.then(run, run);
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
      { name: t("pdfName"), desc: t("pdfDesc"), aliases: ["pdf"], control: { type: "toggle", key: "openPdf", defaultValue: DEFAULTS.openPdf } },
      { name: t("accountName"), desc: t("accountDesc"), aliases: ["sign in", "sign out", "login"], render: (setting) => this.accountRow(setting) },
      { name: t("urlName"), desc: t("urlDesc"), control: { type: "text", key: "url", placeholder: DEFAULTS.url, defaultValue: DEFAULTS.url } },
    ];
  }

  getControlValue(key: string): unknown {
    return (this.plugin.settings as unknown as Record<string, unknown>)[key];
  }

  async setControlValue(key: string, value: unknown): Promise<void> {
    if (key === "localOnly" || key === "openPdf") await this.plugin.changeSetting(key, value === true);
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
