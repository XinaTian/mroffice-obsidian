// The editor inside the desktop editor's own page (a VS Code webview,
// Obsidian's view): MR Office's embed SDK (the mroffice-embed package, bundled),
// framing the person's personal app with tokens the integration mints for
// its OAuth sign-in. What the page hears is handed to the integration:
// changed (dirty), saved (the save's version), errors.

import { open, type DownloadEvent, type EmbedError, type EmbedHandle, type SavedEvent } from "mroffice-embed";

export type { DownloadEvent, EmbedError, SavedEvent } from "mroffice-embed";

export interface MountOptions {
  readonly container: HTMLElement;
  /** MR Office's address (https://mroffice.ai, or a local stack's web origin). */
  readonly origin: string;
  /** The personal app, when known (the frame then loads while the token is minted). */
  readonly appId?: string;
  readonly locale: string;
  readonly theme: "light" | "dark";
  readonly title: string;
  readonly token: () => Promise<string>;
  readonly onReady?: () => void;
  /** The document holds edits not yet saved to the file (or no longer does). */
  readonly onModified?: (modified: boolean) => void;
  /** A save the person (or the integration) made: write it to the file. */
  readonly onSaved?: (saved: SavedEvent) => void;
  readonly onError?: (error: EmbedError) => void;
  readonly onConnection?: (online: boolean) => void;
  /** A file the editor hands out (an export, a printed PDF): the integration saves it where the person says. */
  readonly onDownload?: (download: DownloadEvent) => void;
}

export interface MountedEditor {
  readonly handle: EmbedHandle;
  save(): Promise<SavedEvent>;
  setTheme(theme: "light" | "dark"): void;
  destroy(): Promise<void>;
}

export function mountEditor(options: MountOptions): MountedEditor {
  const handle = open({
    container: options.container,
    origin: options.origin,
    ...(options.appId ? { appId: options.appId } : {}),
    locale: options.locale,
    theme: options.theme,
    title: options.title,
    token: () => options.token(),
    // Exports and prints are saved by the desktop editor (its own save dialog).
    downloads: "host",
    onDownload: (event) => options.onDownload?.(event),
    onReady: () => options.onReady?.(),
    onChange: (event) => options.onModified?.(event.modified),
    onSave: (event) => options.onSaved?.(event),
    onError: (error) => options.onError?.(error),
    onConnectionChange: (event) => options.onConnection?.(event.online),
  });
  return {
    handle,
    save: () => handle.requestSave(),
    setTheme: (theme) => handle.setTheme(theme),
    destroy: () => handle.destroy(),
  };
}
