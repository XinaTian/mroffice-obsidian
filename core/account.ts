// Signing in to MR Office from a desktop editor (VS Code and its forks,
// Obsidian): OAuth 2.1 for a native app (RFC 8252, loopback redirect, PKCE),
// as MR Office's MCP server does. The editor finds
// MR Office's authorization server metadata (RFC 8414), names itself by its
// client ID metadata document when MR Office reads those over https
// (https://mroffice.ai/vscode/client.json, /obsidian/client.json) or
// registers (RFC 7591) with a local stack, sends the person's browser to the
// consent page with a redirect to a one-off port on 127.0.0.1, and trades the
// code for tokens. The tokens go to the editor's own secret store (VS Code's
// SecretStorage, the OS keychain; Obsidian's app storage outside the vault),
// per MR Office address, and the access token is refreshed (rotating the
// refresh token) when it runs out.

import { createHash, randomBytes } from "node:crypto";
import { createServer, type Server } from "node:http";

/** What the editor's integration asks for: its files opened and saved back
 * (``office.edit``, given only to MR Office's own tools), and the account's
 * name and e-mail for the status line. */
export const SCOPES = "office.edit account.read";
const CALLBACK_PATH = "/callback";
const LOGIN_TIMEOUT_MS = 5 * 60_000;

export interface Credentials {
  readonly clientId: string;
  readonly accessToken: string;
  readonly refreshToken: string;
  /** Epoch ms. */
  readonly expiresAt: number;
  readonly scope: string;
  readonly account?: { readonly email: string; readonly name: string };
}

/** A small key-value store the host keeps secret (never in a workspace or vault). */
export interface SecretStore {
  get(key: string): Promise<string | undefined>;
  set(key: string, value: string): Promise<void>;
  delete(key: string): Promise<void>;
}

export interface AccountOptions {
  /** MR Office's address: https://mroffice.ai, or a local stack's web origin. */
  readonly url: string;
  readonly secrets: SecretStore;
  /** Opens the consent page in the person's browser. */
  readonly openUrl: (url: string) => void | Promise<unknown>;
  /** The client ID metadata document (used where MR Office reads it: https only). */
  readonly clientMetadataUrl: string;
  /** For a local stack's registration (RFC 7591). */
  readonly clientName: string;
  readonly softwareId: string;
  /** How requests are made (default: the global fetch). Obsidian's renderer
   * passes its requestUrl, which is not held to the page's CORS. */
  readonly fetch?: typeof fetch;
  /** The host's timers (default: the runtime's own). Obsidian passes its
   * window's, as its plugins must; VS Code's extension host has Node's. */
  readonly timers?: {
    readonly set: (callback: () => void, ms: number) => unknown;
    readonly clear: (handle: unknown) => void;
  };
}

interface Metadata {
  readonly issuer: string;
  readonly authorization_endpoint: string;
  readonly token_endpoint: string;
  readonly registration_endpoint?: string;
  readonly revocation_endpoint?: string;
  readonly userinfo_endpoint?: string;
  readonly client_id_metadata_document_supported?: boolean;
}

export class NotSignedIn extends Error {
  constructor() {
    super("Sign in to MR Office to open this file.");
    this.name = "NotSignedIn";
  }
}

const base64url = (bytes: Buffer) => bytes.toString("base64url");

async function postForm(request: typeof fetch, url: string, form: Record<string, string>): Promise<Response> {
  return request(url, {
    method: "POST",
    headers: { "content-type": "application/x-www-form-urlencoded", accept: "application/json" },
    body: new URLSearchParams(form),
    signal: AbortSignal.timeout(30_000),
  });
}

const PAGE_STYLE = "font:16px system-ui,sans-serif;max-width:480px;margin:20vh auto;padding:0 20px;color:#222";

/** MR Office's sign-in for one address. */
export class Account {
  readonly url: string;
  private readonly options: AccountOptions;
  private metadata: Promise<Metadata> | null = null;
  private refreshing: Promise<Credentials> | null = null;
  private pendingLogin: { url: string; done: Promise<Credentials>; cancel: () => void } | null = null;
  private readonly listeners = new Set<(signedIn: boolean) => void>();
  readonly fetch: typeof fetch;

  constructor(options: AccountOptions) {
    this.options = options;
    this.fetch = options.fetch ?? ((input, init) => fetch(input, init));
    this.url = options.url.replace(/\/+$/, "");
  }

  private get credentialsKey(): string {
    return `mroffice.credentials:${this.url}`;
  }

  private get clientKey(): string {
    return `mroffice.client:${this.url}`;
  }

  /** The resource the tokens are for: MR Office's API (RFC 8707). */
  get resource(): string {
    return `${this.url}/api`;
  }

  onDidChange(listener: (signedIn: boolean) => void): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  private changed(signedIn: boolean): void {
    for (const listener of this.listeners) {
      try {
        listener(signedIn);
      } catch {
        // a listener's error is its own
      }
    }
  }

  async credentials(): Promise<Credentials | null> {
    const raw = await this.options.secrets.get(this.credentialsKey);
    if (!raw) return null;
    try {
      const parsed = JSON.parse(raw) as Credentials;
      return parsed && typeof parsed.accessToken === "string" && typeof parsed.refreshToken === "string" ? parsed : null;
    } catch {
      return null;
    }
  }

  private async store(credentials: Credentials): Promise<void> {
    await this.options.secrets.set(this.credentialsKey, JSON.stringify(credentials));
  }

  private discover(): Promise<Metadata> {
    if (!this.metadata) {
      this.metadata = (async () => {
        const response = await this.fetch(`${this.url}/.well-known/oauth-authorization-server`, { signal: AbortSignal.timeout(15_000) });
        if (!response.ok) throw new Error(`MR Office at ${this.url} does not offer sign-in for apps (${response.status}).`);
        return (await response.json()) as Metadata;
      })();
      this.metadata.catch(() => (this.metadata = null));
    }
    return this.metadata;
  }

  private async clientId(metadata: Metadata): Promise<string> {
    // the published metadata document, where MR Office can read it (public https only)
    if (metadata.client_id_metadata_document_supported && new URL(this.url).protocol === "https:") return this.options.clientMetadataUrl;
    const known = await this.options.secrets.get(this.clientKey);
    if (known) return known;
    if (!metadata.registration_endpoint) throw new Error("MR Office's sign-in offers no way for this app to identify itself.");
    const response = await this.fetch(metadata.registration_endpoint, {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify({
        client_name: this.options.clientName,
        redirect_uris: [`http://127.0.0.1${CALLBACK_PATH}`],
        grant_types: ["authorization_code", "refresh_token"],
        response_types: ["code"],
        token_endpoint_auth_method: "none",
        software_id: this.options.softwareId,
      }),
      signal: AbortSignal.timeout(15_000),
    });
    if (!response.ok) throw new Error(`MR Office refused to register this app (${response.status}).`);
    const registered = (await response.json()) as { client_id: string };
    await this.options.secrets.set(this.clientKey, registered.client_id);
    return registered.client_id;
  }

  /** Starts a sign-in (one at a time): the consent page's URL, opened in the
   * browser, and the credentials once the person allowed it there. */
  async startLogin(openBrowser = true): Promise<{ url: string; done: Promise<Credentials>; cancel: () => void }> {
    if (this.pendingLogin) {
      if (openBrowser) await this.options.openUrl(this.pendingLogin.url);
      return this.pendingLogin;
    }
    const metadata = await this.discover();
    const verifier = base64url(randomBytes(48));
    const challenge = base64url(createHash("sha256").update(verifier).digest());
    const state = base64url(randomBytes(16));
    let finish!: (code: string) => void;
    let fail!: (error: Error) => void;
    const codeArrived = new Promise<string>((resolve, reject) => {
      finish = resolve;
      fail = reject;
    });
    const server: Server = createServer((request, response) => {
      const url = new URL(request.url ?? "/", "http://127.0.0.1");
      if (url.pathname !== CALLBACK_PATH) {
        response.writeHead(404).end();
        return;
      }
      const ok = url.searchParams.get("state") === state && url.searchParams.get("code");
      response.writeHead(200, { "content-type": "text/html; charset=utf-8", "cache-control": "no-store" });
      response.end(
        `<!doctype html><meta charset=utf-8><title>MR Office</title><body style="${PAGE_STYLE}">` +
          (ok
            ? `<h1>Signed in</h1><p>You can close this tab and go back to ${escapeHtml(this.options.clientName.replace(/^MR Office for /, ""))}.</p>`
            : "<h1>Not signed in</h1><p>The sign-in was cancelled or did not match. Start again from your editor.</p>"),
      );
      if (ok) finish(url.searchParams.get("code")!);
      else fail(new Error(url.searchParams.get("error_description") || url.searchParams.get("error") || "The sign-in did not complete."));
    });
    await new Promise<void>((resolve, reject) => {
      server.once("error", reject);
      server.listen(0, "127.0.0.1", () => resolve());
    });
    const port = (server.address() as { port: number }).port;
    const redirectUri = `http://127.0.0.1:${port}${CALLBACK_PATH}`;
    let clientId: string;
    try {
      clientId = await this.clientId(metadata);
    } catch (error) {
      server.close();
      throw error;
    }
    const authorize = new URL(metadata.authorization_endpoint);
    authorize.search = new URLSearchParams({
      response_type: "code",
      client_id: clientId,
      redirect_uri: redirectUri,
      code_challenge: challenge,
      code_challenge_method: "S256",
      scope: SCOPES,
      state,
      resource: this.resource,
    }).toString();
    const url = authorize.toString();
    const timers = this.options.timers ?? {
      set: (callback: () => void, ms: number): unknown => setTimeout(callback, ms),
      clear: (handle: unknown) => clearTimeout(handle as ReturnType<typeof setTimeout>),
    };
    const timer = timers.set(() => fail(new Error("The sign-in was not finished within 5 minutes.")), LOGIN_TIMEOUT_MS);
    const done = (async () => {
      try {
        const code = await codeArrived;
        const response = await postForm(this.fetch, metadata.token_endpoint, {
          grant_type: "authorization_code",
          code,
          client_id: clientId,
          redirect_uri: redirectUri,
          code_verifier: verifier,
          resource: this.resource,
        });
        const body = (await response.json().catch(() => ({}))) as {
          access_token?: string;
          refresh_token?: string;
          expires_in?: number;
          scope?: string;
          error_description?: string;
        };
        if (!response.ok || !body.access_token || !body.refresh_token) throw new Error(`MR Office did not sign this app in: ${body.error_description ?? response.status}`);
        let credentials: Credentials = {
          clientId,
          accessToken: body.access_token,
          refreshToken: body.refresh_token,
          expiresAt: Date.now() + (body.expires_in ?? 3600) * 1000,
          scope: body.scope ?? SCOPES,
        };
        if (metadata.userinfo_endpoint) {
          const who = await this.fetch(metadata.userinfo_endpoint, { headers: { authorization: `Bearer ${credentials.accessToken}` } }).catch(() => null);
          if (who?.ok) {
            const info = (await who.json()) as { email: string; name: string };
            credentials = { ...credentials, account: { email: info.email, name: info.name } };
          }
        }
        await this.store(credentials);
        this.changed(true);
        return credentials;
      } finally {
        timers.clear(timer);
        server.close();
        this.pendingLogin = null;
      }
    })();
    done.catch(() => undefined);
    this.pendingLogin = { url, done, cancel: () => fail(new Error("The sign-in was cancelled.")) };
    if (openBrowser) await this.options.openUrl(url);
    return this.pendingLogin;
  }

  /** Signs in (the browser opens) and waits for the person to allow it. */
  async signIn(): Promise<Credentials> {
    const { done } = await this.startLogin(true);
    return done;
  }

  /** A valid access token, refreshed when it is (nearly) out; null when not signed in. */
  async accessToken(force = false): Promise<string | null> {
    const current = await this.credentials();
    if (!current) return null;
    if (!force && current.expiresAt - Date.now() > 60_000) return current.accessToken;
    if (!this.refreshing) {
      this.refreshing = (async () => {
        const metadata = await this.discover();
        const response = await postForm(this.fetch, metadata.token_endpoint, { grant_type: "refresh_token", refresh_token: current.refreshToken, client_id: current.clientId });
        const body = (await response.json().catch(() => ({}))) as { access_token?: string; refresh_token?: string; expires_in?: number; scope?: string };
        if (!response.ok || !body.access_token || !body.refresh_token) {
          if (response.status >= 400 && response.status < 500) {
            // the sign-in was revoked or ran out: forget it
            await this.forget();
            throw new NotSignedIn();
          }
          throw new Error(`MR Office could not refresh the sign-in (${response.status}).`);
        }
        const next: Credentials = {
          ...current,
          accessToken: body.access_token,
          refreshToken: body.refresh_token,
          expiresAt: Date.now() + (body.expires_in ?? 3600) * 1000,
          scope: body.scope ?? current.scope,
        };
        await this.store(next);
        return next;
      })().finally(() => (this.refreshing = null));
    }
    return (await this.refreshing).accessToken;
  }

  /** Like accessToken, but a missing sign-in is an error. */
  async requireToken(force = false): Promise<string> {
    const token = await this.accessToken(force);
    if (!token) throw new NotSignedIn();
    return token;
  }

  async forget(): Promise<void> {
    await this.options.secrets.delete(this.credentialsKey);
    this.changed(false);
  }

  /** Revokes the sign-in at MR Office and forgets it here. */
  async signOut(): Promise<boolean> {
    const current = await this.credentials();
    if (!current) return false;
    try {
      const metadata = await this.discover();
      if (metadata.revocation_endpoint) await postForm(this.fetch, metadata.revocation_endpoint, { token: current.refreshToken, client_id: current.clientId }).catch(() => undefined);
    } finally {
      await this.forget();
    }
    return true;
  }
}

function escapeHtml(value: string): string {
  return value.replace(/[&<>"']/g, (char) => `&#${char.charCodeAt(0)};`);
}
