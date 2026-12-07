// The person's own files edited on this computer alone: when MR Office's
// desktop app runs here, a desktop editor's integration (the Obsidian plugin)
// opens the file through it instead of the person's MR Office account. The
// app reads the file from its path, serves the editor's frame from its own
// web server on 127.0.0.1, and hands each save's bytes back; nothing is sent
// to MR Office's servers and no sign-in is needed.
//
// The app is found as `mroffice-mcp` finds it (the discovery file it writes,
// `ai-screen.json`: a loopback port and a bearer token readable by this user
// only; ./desktop-discovery.ts). Its endpoint answers
// `/editor-host/*` with
// the same token, and asks the person once whether this editor may open
// their files in it. Every request goes over Node's http to 127.0.0.1, never
// the window's fetch: the endpoint refuses web pages (any Origin header).

import { request as httpRequest } from "node:http";

import { findDesktop, type FoundDesktop } from "./desktop-discovery.ts";
import { ApiError, sha256, type ClientInfo, type DocumentView, type FilesApi, type SessionGrant } from "./personal.ts";

/** The version of `/editor-host` this integration speaks. */
export const EDITOR_HOST_VERSION = 1;

/** fetch over Node's http, to this computer only (no Origin header, not held to a page's CORS). */
export const loopbackFetch: typeof fetch = (input, init) =>
  new Promise<Response>((resolve, reject) => {
    const url = new URL(typeof input === "string" ? input : input instanceof URL ? input.href : input.url);
    if (url.protocol !== "http:" || url.hostname !== "127.0.0.1") {
      reject(new Error(`Not an address on this computer: ${url.origin}`));
      return;
    }
    const headers: Record<string, string> = {};
    new Headers(init?.headers).forEach((value, key) => (headers[key] = value));
    const body = typeof init?.body === "string" ? Buffer.from(init.body) : init?.body instanceof Uint8Array ? Buffer.from(init.body) : null;
    if (body) headers["content-length"] = String(body.length);
    const call = httpRequest(url, { method: init?.method ?? "GET", headers, signal: init?.signal ?? undefined }, (answer) => {
      const chunks: Buffer[] = [];
      answer.on("data", (chunk: Buffer) => chunks.push(chunk));
      answer.on("error", reject);
      answer.on("end", () => {
        const status = answer.statusCode ?? 502;
        const out = new Headers();
        for (const [name, value] of Object.entries(answer.headers)) if (typeof value === "string") out.set(name, value);
        const data = Buffer.concat(chunks);
        resolve(new Response(status === 204 || status === 304 ? null : new Uint8Array(data), { status, headers: out }));
      });
    });
    call.on("error", reject);
    call.end(body ?? undefined);
  });

/** MR Office's desktop app, running on this computer and offering its editors to this integration. */
export interface LocalDesktop {
  /** The app's name as the person reads it ("MR Office"). */
  readonly app: string;
  readonly version: string;
  /** The app's endpoint (http://127.0.0.1:<port>) and its token. */
  readonly endpoint: string;
  readonly token: string;
  /** Where the app serves the editor's frame (http://127.0.0.1:<port>). */
  readonly origin: string;
  /**
   * The app starts in the background for an editor host's link and quits a
   * while after its views close (`presence`); false for a version before that
   * (MR Office 0.1.11), which opens its window when started by the link.
   */
  readonly background: boolean;
}

export type LocalDesktopSearch =
  | { readonly status: "found"; readonly desktop: LocalDesktop }
  /** The app runs, but is a version from before it opened files for other editors. */
  | { readonly status: "outdated"; readonly app: string; readonly version: string }
  /** The app is starting: it opens files for other editors in a moment. */
  | { readonly status: "starting"; readonly app: string; readonly version: string }
  | { readonly status: "none" };

function loopbackOrigin(value: unknown): string | null {
  if (typeof value !== "string") return null;
  try {
    const url = new URL(value);
    return url.protocol === "http:" && url.hostname === "127.0.0.1" && url.port ? url.origin : null;
  } catch {
    return null;
  }
}

function offered(found: FoundDesktop): LocalDesktopSearch {
  const { discovery } = found;
  const offer = found.health?.editorHost as { v?: unknown; origin?: unknown; starting?: unknown; background?: unknown } | undefined;
  if (offer && offer.v === EDITOR_HOST_VERSION && offer.starting === true) return { status: "starting", app: discovery.app, version: discovery.version };
  const origin = loopbackOrigin(offer?.origin);
  if (!offer || offer.v !== EDITOR_HOST_VERSION || !origin) return { status: "outdated", app: discovery.app, version: discovery.version };
  return {
    status: "found",
    desktop: {
      app: discovery.app,
      version: discovery.version,
      endpoint: `http://127.0.0.1:${discovery.port}`,
      token: discovery.token,
      origin,
      background: offer.background === true,
    },
  };
}

/** The running desktop app, when there is one (its discovery file, its pid alive, its /health). */
export async function findLocalDesktop(env: NodeJS.ProcessEnv = process.env): Promise<LocalDesktopSearch> {
  const found = await findDesktop(env, loopbackFetch);
  return found ? offered(found) : { status: "none" };
}

/** The desktop app went away or restarted (a new port and token): look for it again. */
export class LocalDesktopGone extends Error {
  readonly app: string;
  constructor(app: string) {
    super(`${app} is not running on this computer any more.`);
    this.name = "LocalDesktopGone";
    this.app = app;
  }
}

/**
 * The app's `/editor-host` routes, with the shape of the account's API
 * (./personal.ts PersonalApi), so a FileSession opens a file the same way
 * through either. "Uploading" a file here is naming its path: the app reads
 * it from disk (and refuses when it is not the bytes this integration read).
 */
export class LocalApi implements FilesApi {
  readonly local = true;
  readonly desktop: LocalDesktop;
  private readonly client: ClientInfo;

  constructor(desktop: LocalDesktop, client: ClientInfo) {
    this.desktop = desktop;
    this.client = client;
  }

  get url(): string {
    return this.desktop.origin;
  }

  private async call(path: string, init: { method?: string; json?: unknown } = {}): Promise<Response> {
    let response: Response;
    try {
      response = await loopbackFetch(`${this.desktop.endpoint}/editor-host${path}`, {
        method: init.method ?? (init.json === undefined ? "GET" : "POST"),
        headers: {
          authorization: `Bearer ${this.desktop.token}`,
          accept: "application/json, */*",
          "x-mroffice-editor-host": this.client.name,
          "x-mroffice-editor-host-version": this.client.version,
          ...(init.json === undefined ? {} : { "content-type": "application/json" }),
        },
        ...(init.json === undefined ? {} : { body: JSON.stringify(init.json) }),
        // Opening waits for the person's answer to the app's question, and a large file's read.
        signal: AbortSignal.timeout(180_000),
      });
    } catch (error) {
      if (error instanceof Error && error.name === "TimeoutError") throw error;
      throw new LocalDesktopGone(this.desktop.app);
    }
    // The token is the launch's: a restarted app has another.
    if (response.status === 401) throw new LocalDesktopGone(this.desktop.app);
    if (!response.ok) {
      let code = "error";
      let message = `${this.desktop.app} answered ${response.status}`;
      let details: Record<string, unknown> | undefined;
      try {
        const body = (await response.json()) as { error?: { code?: string; message?: string; details?: Record<string, unknown> } | string };
        if (typeof body.error === "string") code = message = body.error;
        else if (body.error) {
          code = body.error.code ?? code;
          message = body.error.message ?? message;
          details = body.error.details;
        }
      } catch {
        // not JSON
      }
      throw new ApiError(response.status, code, message, details);
    }
    return response;
  }

  async upload(name: string, bytes: Uint8Array, path?: string): Promise<string> {
    if (!path) throw new ApiError(422, "local_file_unavailable", `${name} has no path on this computer.`);
    const response = await this.call("/files", { json: { path, sha256: sha256(bytes) } });
    return ((await response.json()) as { upload_id: string }).upload_id;
  }

  async session(file: { key: string; name: string; uploadId: string; version: string }, mode: "edit" | "view" = "edit"): Promise<SessionGrant> {
    const response = await this.call("/sessions", {
      json: { file: { key: file.key, name: file.name, upload_id: file.uploadId, version: file.version }, mode, client: this.client },
    });
    const body = (await response.json()) as { token: string; expires_at: number; app_id: string };
    return { token: body.token, expiresAt: body.expires_at * 1000, appId: body.app_id };
  }

  async document(key: string): Promise<DocumentView | null> {
    try {
      return (await (await this.call(`/documents/${encodeURIComponent(key)}`)).json()) as DocumentView;
    } catch (error) {
      if (error instanceof ApiError && error.status === 404) return null;
      throw error;
    }
  }

  async content(key: string, version?: number): Promise<Uint8Array> {
    const query = version === undefined ? "" : `?version=${version}`;
    const response = await this.call(`/documents/${encodeURIComponent(key)}/content${query}`);
    return new Uint8Array(await response.arrayBuffer());
  }

  /**
   * How many of this integration's views edit through the app now (0 once
   * the last is closed and its saves are written): an app started for them
   * alone quits a while after none is open. An app that does not take it
   * (0.1.11) answers 404, which is fine.
   */
  async presence(open: number): Promise<void> {
    try {
      await this.call("/presence", { json: { open } });
    } catch {
      // Not taken, or the app is gone: nothing to keep alive.
    }
  }

  async forget(key: string): Promise<void> {
    try {
      await this.call(`/documents/${encodeURIComponent(key)}`, { method: "DELETE" });
    } catch (error) {
      if (!(error instanceof ApiError && error.status === 404)) throw error;
    }
  }
}
