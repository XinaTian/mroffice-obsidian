// MR Office for Obsidian: the Word, Excel and PowerPoint files in a vault (and,
// when the person turns it on, PDFs) open in an MR Office view, signed in with
// the person's MR Office account (OAuth in the browser; the tokens in
// Obsidian's secret storage, never in the vault), and the editor's saves are
// written back into the vault file -- by themselves, a moment after each
// change, as Obsidian saves notes.

import {
  getLanguage,
  FileView,
  Menu,
  Notice,
  Plugin,
  PluginSettingTab,
  Setting,
  TFile,
  requestUrl,
  type App,
  type TAbstractFile,
  type WorkspaceLeaf,
} from "obsidian";

import { createHash } from "node:crypto";
import { hostname } from "node:os";

import { Account, NotSignedIn, type SecretStore } from "../core/account.ts";
import { mountEditor, type MountedEditor, type SavedEvent } from "../core/frame.ts";
import { ApiError, FileSession, PersonalApi, fileKey, sha256 } from "../core/personal.ts";

export const VIEW_TYPE = "mroffice-editor";
const OFFICE_EXTENSIONS = ["docx", "xlsx", "pptx"];
/** A moment after a change, the editor saves and the file is written. */
const AUTOSAVE_MS = 2_000;

interface Settings {
  url: string;
  openPdf: boolean;
}

const DEFAULTS: Settings = { url: "https://mroffice.ai", openPdf: false };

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

  async onload(): Promise<void> {
    this.settings = { ...DEFAULTS, ...((await this.loadData()) as Partial<Settings> | null) };
    this.connect();
    this.registerView(VIEW_TYPE, (leaf) => new MrOfficeView(leaf, this));
    this.registerExtensions(OFFICE_EXTENSIONS, VIEW_TYPE);
    this.applyPdfSetting();
    this.addSettingTab(new MrOfficeSettings(this.app, this));
    this.addCommand({ id: "sign-in", name: "Sign in", callback: () => void this.signIn() });
    this.addCommand({ id: "sign-out", name: "Sign out", callback: () => void this.signOut() });
    this.addCommand({
      id: "save",
      name: "Save the open file now",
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
            .setTitle("Open in MR Office")
            .setIcon("file-pen")
            .onClick(async () => {
              const leaf = this.app.workspace.getLeaf(true);
              await leaf.setViewState({ type: VIEW_TYPE, state: { file: file.path }, active: true });
            }),
        );
      }),
    );
  }

  /** The account and the API for the configured address. */
  connect(): void {
    const version = this.manifest.version;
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
    });
    this.api = new PersonalApi(this.account, { name: "obsidian", version });
    this.account.onDidChange(() => {
      for (const leaf of this.app.workspace.getLeavesOfType(VIEW_TYPE)) {
        const view = leaf.view;
        if (view instanceof MrOfficeView) void view.start();
      }
    });
  }

  applyPdfSetting(): void {
    if (this.settings.openPdf && !this.pdfRegistered) {
      try {
        this.registerExtensions(["pdf"], VIEW_TYPE);
        this.pdfRegistered = true;
      } catch {
        new Notice("MR Office: another plugin opens PDFs; use the file menu's “Open in MR Office” instead.");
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

  async signIn(): Promise<void> {
    try {
      new Notice("MR Office: allow Obsidian in the browser window that opened.");
      const credentials = await this.account.signIn();
      new Notice(`MR Office: signed in${credentials.account ? ` as ${credentials.account.email}` : ""}.`);
    } catch (error) {
      new Notice(`MR Office: ${error instanceof Error ? error.message : String(error)}`);
    }
  }

  async signOut(): Promise<void> {
    const signedOut = await this.account.signOut();
    new Notice(signedOut ? "MR Office: signed out." : "MR Office: you were not signed in.");
  }
}

export class MrOfficeView extends FileView {
  private readonly plugin: MrOfficePlugin;
  private session: FileSession | null = null;
  private editor: MountedEditor | null = null;
  private modified = false;
  private timer: number | null = null;
  private writes: Promise<unknown> = Promise.resolve();
  private writtenVersion: number | null = null;
  private readyListeners: (() => void)[] = [];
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

  async onOpen(): Promise<void> {
    this.contentEl.empty();
    this.contentEl.addClass("mroffice-view");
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
    const key = fileKey("obs", `${hostname()}\n${vaultId}`, file.path);
    this.session = new FileSession(this.plugin.api, key, file.name, bytes);
    this.modified = false;
    this.writtenVersion = null;
    void this.start();
  }

  async onUnloadFile(): Promise<void> {
    if (this.modified) await this.save(false).catch(() => undefined);
    await this.unmount();
    this.session = null;
  }

  async onClose(): Promise<void> {
    if (this.timer !== null) window.clearTimeout(this.timer);
    await this.unmount();
  }

  private theme(): "light" | "dark" {
    return document.body.classList.contains("theme-dark") ? "dark" : "light";
  }

  private show(text: string, actions: { label: string; run: () => void; primary?: boolean }[] = [], fine?: string): void {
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

  /** Signed in: the editor; not: the sign-in screen. */
  async start(): Promise<void> {
    const session = this.session;
    if (!session) return;
    await this.unmount();
    if (!(await this.plugin.account.credentials())) {
      this.show(
        "Sign in with your MR Office account to edit this file here.",
        [{ label: "Sign in to MR Office", primary: true, run: () => void this.plugin.signIn() }],
        "MR Office opens in your browser to sign in. Your file stays in your vault: each save writes it back, and while it is open a working copy is kept in your MR Office account.",
      );
      return;
    }
    this.panel.hide();
    this.host.show();
    this.editor = mountEditor({
      container: this.host,
      origin: this.plugin.account.url,
      locale: getLanguage() || navigator.language || "en",
      theme: this.theme(),
      title: session.name,
      token: async () => {
        try {
          return (await session.token()).token;
        } catch (error) {
          if (error instanceof NotSignedIn) void this.start();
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
    void this.unmount().then(() => this.show(message, [{ label: "Try again", run: () => void this.start() }]));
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
      if (announce) new Notice(`MR Office: ${this.file?.name ?? "the file"} saved.`);
    } catch (error) {
      new Notice(`MR Office: the file could not be saved: ${error instanceof Error ? error.message : String(error)}`);
      if (this.modified) this.schedule();
    }
  }

  /** Writes a save's file into the vault, one write at a time and each version once. */
  private write(saved: SavedEvent): Promise<void> {
    const run = async () => {
      const file = this.file;
      const session = this.session;
      if (!file || !session) return;
      if (saved.version !== null && saved.version === this.writtenVersion) return;
      if (saved.unchanged && saved.version === null) return;
      const bytes = await session.saved(saved.version);
      session.replace(bytes);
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
    const session = this.session;
    if (!file || !session) return;
    const bytes = new Uint8Array(await this.app.vault.readBinary(file));
    if (sha256(bytes) === session.version) return; // our own write
    if (this.modified) {
      new Notice(`MR Office: ${file.name} changed while you were editing it; your next save overwrites it.`);
      return;
    }
    await this.unmount();
    await this.plugin.api.forget(session.key).catch(() => undefined);
    session.replace(bytes);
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
    new Notice(`MR Office: saved ${path}`);
  }
}

class MrOfficeSettings extends PluginSettingTab {
  private readonly plugin: MrOfficePlugin;

  constructor(app: App, plugin: MrOfficePlugin) {
    super(app, plugin);
    this.plugin = plugin;
  }

  display(): void {
    const { containerEl } = this;
    containerEl.empty();
    const account = new Setting(containerEl).setName("MR Office account").setDesc("Checking…");
    void this.plugin.account.credentials().then((credentials) => {
      account.setDesc(credentials ? `Signed in${credentials.account ? ` as ${credentials.account.email}` : ""}.` : "Not signed in.");
      account.addButton((button) =>
        credentials
          ? button.setButtonText("Sign out").onClick(async () => {
              await this.plugin.signOut();
              this.display();
            })
          : button
              .setButtonText("Sign in")
              .setCta()
              .onClick(async () => {
                await this.plugin.signIn();
                this.display();
              }),
      );
    });
    new Setting(containerEl)
      .setName("Open PDFs in MR Office")
      .setDesc("Off: PDFs open in Obsidian's own viewer (the file menu still offers “Open in MR Office”).")
      .addToggle((toggle) =>
        toggle.setValue(this.plugin.settings.openPdf).onChange(async (value) => {
          this.plugin.settings.openPdf = value;
          await this.plugin.saveSettings();
          this.plugin.applyPdfSetting();
        }),
      );
    new Setting(containerEl)
      .setName("MR Office address")
      .setDesc("Leave it at https://mroffice.ai unless your organization runs its own MR Office.")
      .addText((text) =>
        text
          .setPlaceholder(DEFAULTS.url)
          .setValue(this.plugin.settings.url)
          .onChange(async (value) => {
            this.plugin.settings.url = value.trim() || DEFAULTS.url;
            await this.plugin.saveSettings();
            this.plugin.connect();
          }),
      );
  }
}
