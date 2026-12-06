// Finding MR Office's desktop app on this computer: the discovery file the
// running app writes (`ai-screen.json` in its data folder: a loopback port and a bearer token,
// readable by this user only) and its `/health`.
//
// Shared, and so free of anything but Node's own modules: `mroffice-mcp`
// hands an AI app's MCP connection to the endpoint it names, and MR Office's
// editor integrations (./local.ts: this plugin) open the person's files through the same app, so a file
// edited inside another desktop app never leaves the computer.

import { readFileSync } from "node:fs";
import { homedir } from "node:os";
import { join } from "node:path";

/** What the app writes (version 1). */
export interface DesktopDiscovery {
  readonly v: 1;
  readonly app: string;
  readonly product: string;
  readonly version: string;
  readonly url: string;
  readonly port: number;
  readonly token: string;
  readonly pid: number;
}

export interface FoundDesktop {
  readonly file: string;
  readonly discovery: DesktopDiscovery;
  /** What the app's `/health` said besides ok (its name and version, what it offers). */
  readonly health?: Readonly<Record<string, unknown>>;
}

/** The desktop apps, in the order they are looked for. */
export const DESKTOP_APPS = ["MR Office", "MRNote Classic"] as const;

/** Where each app's discovery file is on this platform (MROFFICE_DESKTOP_DISCOVERY names one instead). */
export function discoveryFiles(env: NodeJS.ProcessEnv = process.env, platform: NodeJS.Platform = process.platform): string[] {
  if (env.MROFFICE_DESKTOP_DISCOVERY) return [env.MROFFICE_DESKTOP_DISCOVERY];
  const home = env.HOME || env.USERPROFILE || homedir();
  const base =
    platform === "darwin"
      ? join(home, "Library", "Application Support")
      : platform === "win32"
        ? env.APPDATA || join(home, "AppData", "Roaming")
        : env.XDG_CONFIG_HOME || join(home, ".config");
  return DESKTOP_APPS.map((app) => join(base, app, "ai-screen.json"));
}

export function readDiscovery(file: string): DesktopDiscovery | null {
  try {
    const value = JSON.parse(readFileSync(file, "utf8")) as Partial<DesktopDiscovery>;
    if (value.v !== 1 || typeof value.token !== "string" || typeof value.port !== "number" || typeof value.url !== "string") return null;
    // Only ever a loopback endpoint: a file that names another host is not the app's.
    const url = new URL(value.url);
    if (url.protocol !== "http:" || url.hostname !== "127.0.0.1" || Number(url.port) !== value.port) return null;
    return value as DesktopDiscovery;
  } catch {
    return null;
  }
}

export function processAlive(pid: number): boolean {
  if (!Number.isInteger(pid) || pid <= 0) return false;
  try {
    process.kill(pid, 0);
    return true;
  } catch (error) {
    // EPERM: it runs, as another user (not ours to use, but alive).
    return (error as NodeJS.ErrnoException).code === "EPERM";
  }
}

/** The running app's endpoint, when one answers (its pid alive, /health with the token). */
export async function findDesktop(env: NodeJS.ProcessEnv = process.env, fetchImpl: typeof fetch = fetch): Promise<FoundDesktop | null> {
  for (const file of discoveryFiles(env)) {
    const discovery = readDiscovery(file);
    if (!discovery || !processAlive(discovery.pid)) continue;
    try {
      const response = await fetchImpl(`http://127.0.0.1:${discovery.port}/health`, {
        headers: { authorization: `Bearer ${discovery.token}` },
        signal: AbortSignal.timeout(2_000),
      });
      if (!response.ok) continue;
      const health = (await response.json().catch(() => null)) as Record<string, unknown> | null;
      return { file, discovery, ...(health && typeof health === "object" ? { health } : {}) };
    } catch {
      // Not answering (starting, or a file left by a crash): the next.
    }
  }
  return null;
}
