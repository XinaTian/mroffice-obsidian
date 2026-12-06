// The person's own files in MR Office's embed editor, from a desktop editor:
// MR Office's personal-files API, with the account's
// OAuth token. A file is uploaded, opened under a key the editor keeps for
// it (its path, hashed) at the version read from disk (its SHA-256), and each
// save the person makes comes back as the saved file's bytes.

import { createHash } from "node:crypto";

import type { Account } from "./account.ts";
import { NotSignedIn } from "./account.ts";

/** The formats the integrations open (each is MR Office's own editor). */
export const FORMATS = ["docx", "xlsx", "pptx", "pdf"] as const;
export type Format = (typeof FORMATS)[number];

export function formatOf(name: string): Format | null {
  const extension = name.toLowerCase().split(".").pop() ?? "";
  return (FORMATS as readonly string[]).includes(extension) ? (extension as Format) : null;
}

export class ApiError extends Error {
  readonly status: number;
  readonly code: string;
  readonly details: Record<string, unknown> | undefined;
  constructor(status: number, code: string, message: string, details?: Record<string, unknown>) {
    super(message);
    this.name = "ApiError";
    this.status = status;
    this.code = code;
    this.details = details;
  }
}

export interface SessionGrant {
  readonly token: string;
  readonly expiresAt: number;
  readonly appId: string;
}

export interface DocumentView {
  readonly key: string;
  readonly name: string;
  readonly status: string;
  readonly version: number;
  readonly partner_version: string | null;
  readonly active_sessions: number;
  readonly last_save: { readonly id: string; readonly status: string; readonly version: number | null } | null;
}

export interface ClientInfo {
  readonly name: string;
  readonly version: string;
}

export function sha256(bytes: Uint8Array): string {
  return createHash("sha256").update(bytes).digest("hex");
}

/** The key a file is opened under: one per machine and path (the account's
 * personal app holds every integration's files; the prefix keeps them apart). */
export function fileKey(prefix: string, machine: string, path: string): string {
  return `${prefix}-${createHash("sha256").update(`${machine}\n${path}`).digest("hex").slice(0, 40)}`;
}

/**
 * Where a file is opened and its saves come back from: the person's MR Office
 * account (PersonalApi, the file sent there as a working copy), or MR
 * Office's desktop app on this computer (./local.ts LocalApi: the file read
 * from its path, nothing leaving the computer).
 */
export interface FilesApi {
  /** The origin the editor's frame is served from. */
  readonly url: string;
  /** Whether a file opened here leaves this computer. */
  readonly local: boolean;
  /** Hands the file over; `path` (its absolute path on disk) is what a local API reads instead of the bytes. */
  upload(name: string, bytes: Uint8Array, path?: string): Promise<string>;
  session(file: { key: string; name: string; uploadId: string; version: string }, mode?: "edit" | "view"): Promise<SessionGrant>;
  document(key: string): Promise<DocumentView | null>;
  content(key: string, version?: number): Promise<Uint8Array>;
  forget(key: string): Promise<void>;
}

export class PersonalApi implements FilesApi {
  readonly local = false;
  private readonly account: Account;
  private readonly client: ClientInfo;

  constructor(account: Account, client: ClientInfo) {
    this.account = account;
    this.client = client;
  }

  get url(): string {
    return this.account.url;
  }

  private async call(path: string, init: RequestInit = {}, retry = true): Promise<Response> {
    const token = await this.account.requireToken(!retry);
    const response = await this.account.fetch(`${this.account.url}/api/v1/embed/personal${path}`, {
      ...init,
      headers: { ...(init.headers as Record<string, string> | undefined), authorization: `Bearer ${token}`, accept: "application/json, */*" },
      signal: init.signal ?? AbortSignal.timeout(180_000),
    });
    if (response.status === 401 && retry) return this.call(path, init, false);
    if (response.status === 401) {
      await this.account.forget();
      throw new NotSignedIn();
    }
    if (!response.ok) {
      let code = "error";
      let message = `MR Office answered ${response.status}`;
      let details: Record<string, unknown> | undefined;
      try {
        const body = (await response.json()) as { error?: { code?: string; message?: string; details?: Record<string, unknown> } | string; error_description?: string };
        if (typeof body.error === "string") {
          code = body.error;
          message = body.error_description ?? message;
        } else if (body.error) {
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

  async upload(name: string, bytes: Uint8Array): Promise<string> {
    const response = await this.call(`/files?name=${encodeURIComponent(name)}`, {
      method: "POST",
      headers: { "content-type": "application/octet-stream" },
      body: bytes as unknown as BodyInit,
    });
    return ((await response.json()) as { upload_id: string }).upload_id;
  }

  async session(file: { key: string; name: string; uploadId: string; version: string }, mode: "edit" | "view" = "edit"): Promise<SessionGrant> {
    const response = await this.call("/sessions", {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify({ file: { key: file.key, name: file.name, upload_id: file.uploadId, version: file.version }, mode, client: this.client }),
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

  /** The newest saved file (or that version). */
  async content(key: string, version?: number): Promise<Uint8Array> {
    const query = version === undefined ? "" : `?version=${version}`;
    const response = await this.call(`/documents/${encodeURIComponent(key)}/content${query}`);
    return new Uint8Array(await response.arrayBuffer());
  }

  async forget(key: string): Promise<void> {
    try {
      await this.call(`/documents/${encodeURIComponent(key)}`, { method: "DELETE" });
    } catch (error) {
      if (!(error instanceof ApiError && error.status === 404)) throw error;
    }
  }
}

/**
 * One file open in the editor: its bytes uploaded once per version read from
 * disk, and a session token whenever the editor asks for one (the frame asks
 * again before a session ends, and on a reload).
 */
export class FileSession {
  readonly api: FilesApi;
  readonly key: string;
  readonly name: string;
  /** The file's absolute path on disk, when the host knows it (what a local API reads). */
  readonly path: string | undefined;
  private bytes: Uint8Array;
  private uploadId: string | null = null;
  private uploadedAt = 0;
  /** The SHA-256 of what the editor opened (or last wrote back) on disk. */
  version: string;
  appId: string | null = null;

  constructor(api: FilesApi, key: string, name: string, bytes: Uint8Array, path?: string) {
    this.api = api;
    this.key = key;
    this.name = name;
    this.path = path;
    this.bytes = bytes;
    this.version = sha256(bytes);
  }

  /** The file on disk changed (written back, or by someone else): the next token opens it. */
  replace(bytes: Uint8Array): void {
    this.bytes = bytes;
    this.version = sha256(bytes);
    this.uploadId = null;
  }

  /** The bytes the editor opened (or last wrote back). */
  get content(): Uint8Array {
    return this.bytes;
  }

  /** A token for the editor's frame. An upload is kept 24 hours by MR Office;
   * a fresh one is made well before that, and again if the token is refused. */
  async token(mode: "edit" | "view" = "edit"): Promise<SessionGrant> {
    const stale = !this.uploadId || Date.now() - this.uploadedAt > 20 * 60 * 60 * 1000;
    if (stale) await this.upload();
    try {
      const grant = await this.api.session({ key: this.key, name: this.name, uploadId: this.uploadId!, version: this.version.slice(0, 64) }, mode);
      this.appId = grant.appId;
      return grant;
    } catch (error) {
      if (stale || !(error instanceof ApiError) || error.status >= 500) throw error;
      await this.upload();
      const grant = await this.api.session({ key: this.key, name: this.name, uploadId: this.uploadId!, version: this.version.slice(0, 64) }, mode);
      this.appId = grant.appId;
      return grant;
    }
  }

  private async upload(): Promise<void> {
    this.uploadId = await this.api.upload(this.name, this.bytes, this.path);
    this.uploadedAt = Date.now();
  }

  /** The bytes of a save the person made (the save's version, or the newest). */
  async saved(version: number | null): Promise<Uint8Array> {
    return this.api.content(this.key, version ?? undefined);
  }
}
