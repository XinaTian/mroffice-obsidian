// MR Office's desktop app, seen from the plugin: which installer this
// computer takes, and starting the installed app in the background.
//
// The plugin never downloads, installs or runs an installer (Obsidian's
// developer policies): "Get the desktop app" opens the installer's address in
// the person's browser, which downloads it; the person installs it. Once the
// app is installed, the plugin starts it as any app starts another, with the
// app's own link (`mroffice://editor-host?client=obsidian`), which MR Office
// 0.1.12 and later take as "start in the background, no window, for an editor
// host" and quit by themselves a while after the plugin's views close. An
// older app (0.1.11) opens its window instead.

import { execFile } from "node:child_process";
import { existsSync } from "node:fs";
import { cpus } from "node:os";
import { join } from "node:path";

/** The installers' stable names on MR Office's download host (each release points them at itself). */
export const DOWNLOADS = "https://mroffice.ai/downloads/desktop/office/";
/** The same files on the copy in Shanghai, for the mainland. */
export const DOWNLOADS_MAINLAND = "https://mroffice-downloads-cn.oss-cn-shanghai.aliyuncs.com/desktop/office/";

export type DesktopBuild = "mac-arm64" | "mac-x64" | "win-x64";

const FILES: Record<DesktopBuild, string> = {
  "mac-arm64": "MR-Office-mac.dmg",
  "mac-x64": "MR-Office-mac-intel.dmg",
  "win-x64": "MR-Office-Setup.exe",
};

/** Obsidian's own Electron shell, in its window (a desktop-only plugin; no Electron types needed to build). */
interface ElectronShell {
  openExternal(url: string, options?: { activate?: boolean }): Promise<void>;
}

function electronShell(): ElectronShell {
  return (require("electron") as { shell: ElectronShell }).shell;
}

/** The link the plugin starts the installed app with. */
export const BACKGROUND_LINK = "mroffice://editor-host?client=obsidian";

/** The time zones of mainland China (Hong Kong, Macau and Taiwan have their own). */
const MAINLAND_ZONES = new Set(["Asia/Shanghai", "Asia/Chongqing", "Asia/Chungking", "Asia/Harbin", "Asia/Urumqi", "Asia/Kashgar", "PRC"]);

/**
 * Whether the computer is in mainland China, where mroffice.ai's download host
 * is slow or out of reach: its time zone, which the system sets from where it
 * is (a Chinese speaker abroad is not; an English one in Shanghai is). With no
 * zone named (some Linux set-ups say UTC), Simplified Chinese at UTC+8.
 */
export function inMainlandChina(where: { timeZone?: string; language?: string; offsetMinutes?: number }): boolean {
  const zone = (where.timeZone ?? "").trim();
  if (MAINLAND_ZONES.has(zone)) return true;
  if (zone && !/^(UTC|GMT|Etc\/|Universal|Zulu)/i.test(zone)) return false;
  return /^zh(?:[-_](?:cn|hans|hans[-_]cn))?$/i.test((where.language ?? "").trim()) && where.offsetMinutes === -480;
}

/**
 * The installer this computer takes, or null where there is none that opens
 * files for Obsidian (Linux: its desktop app is an older version). A Mac is
 * Apple silicon when Obsidian runs natively on it (arm64), or when its
 * processor is Apple's while Obsidian runs translated (Rosetta).
 */
export function desktopBuild(computer: { platform: string; arch: string; cpuModel?: string }): DesktopBuild | null {
  if (computer.platform === "darwin") return computer.arch === "arm64" || /\bApple\b/i.test(computer.cpuModel ?? "") ? "mac-arm64" : "mac-x64";
  if (computer.platform === "win32") return "win-x64";
  return null;
}

/** Where the installer for ``build`` is downloaded from. */
export function downloadUrl(build: DesktopBuild, mainland: boolean): string {
  return `${mainland ? DOWNLOADS_MAINLAND : DOWNLOADS}${FILES[build]}`;
}

/** The installer's file name (what the browser saves). */
export function downloadFile(build: DesktopBuild): string {
  return FILES[build];
}

/** This computer's installer and where it is downloaded from, or null (Linux). */
export function thisComputersDownload(language: string): { build: DesktopBuild; file: string; url: string } | null {
  let cpuModel = "";
  try {
    cpuModel = cpus()[0]?.model ?? "";
  } catch {
    // unknown: the architecture alone
  }
  const build = desktopBuild({ platform: process.platform, arch: process.arch, cpuModel });
  if (!build) return null;
  let timeZone = "";
  try {
    timeZone = Intl.DateTimeFormat().resolvedOptions().timeZone ?? "";
  } catch {
    // unknown: the language and the offset
  }
  const mainland = inMainlandChina({ timeZone, language, offsetMinutes: new Date().getTimezoneOffset() });
  return { build, file: downloadFile(build), url: downloadUrl(build, mainland) };
}

/** Whether Windows knows an app for `mroffice:` links (the installer registers it for the person, or for the computer). */
function windowsHasLinkHandler(): Promise<boolean> {
  const reg = join(process.env.SystemRoot || "C:\\Windows", "System32", "reg.exe");
  const ask = (root: string) =>
    new Promise<boolean>((resolve) => {
      execFile(reg, ["query", `${root}\\Software\\Classes\\mroffice\\shell\\open\\command`, "/ve"], { windowsHide: true, timeout: 5_000 }, (error) => resolve(!error));
    });
  return ask("HKCU").then((found) => found || ask("HKLM"));
}

/** The app where the installer puts it, should the registry not be readable. */
function windowsAppInstalled(): boolean {
  const local = process.env.LOCALAPPDATA;
  return Boolean(local && existsSync(join(local, "Programs", "MR Office", "MR Office.exe")));
}

/**
 * Opens the app's link with the app installed on this computer, without
 * bringing anything forward: true when there is an app for it, false when
 * there is none (not installed) or on Linux, where its desktop app does not
 * open files for Obsidian. On Windows the app is looked for first: a link
 * with no app for it makes Windows offer to find one in the Store.
 */
export async function openDesktopLink(link: string): Promise<boolean> {
  if (process.platform !== "darwin" && process.platform !== "win32") return false;
  // The app is looked for elsewhere (MROFFICE_DESKTOP_DISCOVERY: checks of
  // the plugin against an app of their own): the link would start the app
  // installed on this computer instead, so nothing is started.
  if (process.env.MROFFICE_DESKTOP_DISCOVERY) return false;
  if (process.platform === "win32" && !(await windowsHasLinkHandler()) && !windowsAppInstalled()) return false;
  // Obsidian's own Electron (a desktop-only plugin): macOS starts the app
  // without making it the front app, and refuses a link no app takes.
  try {
    await electronShell().openExternal(link, { activate: false });
    return true;
  } catch {
    return false;
  }
}
