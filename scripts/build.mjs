#!/usr/bin/env node
// Builds the plugin's release files into dist/: main.js (the plugin, with the
// shared core in ../core and MR Office's embed SDK bundled in), manifest.json
// and styles.css -- what an Obsidian release attaches.
//
//   node scripts/build.mjs [--production] [--watch]

import { builtinModules } from "node:module";
import { copyFileSync, mkdirSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

import * as esbuild from "esbuild";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const production = process.argv.includes("--production");
const out = join(root, "dist");
mkdirSync(out, { recursive: true });
for (const name of ["manifest.json", "styles.css"]) copyFileSync(join(root, name), join(out, name));

const options = {
  entryPoints: [join(root, "src", "main.ts")],
  outfile: join(out, "main.js"),
  bundle: true,
  format: "cjs",
  platform: "browser",
  target: "es2022",
  minify: production,
  sourcemap: production ? false : "inline",
  legalComments: "none",
  logLevel: "info",
  external: ["obsidian", "electron", ...builtinModules, ...builtinModules.map((name) => `node:${name}`)],
  banner: { js: "/* MR Office for Obsidian -- https://mroffice.ai -- Copyright (c) 2026 MR Note. All rights reserved. */" },
};
if (process.argv.includes("--watch")) await (await esbuild.context(options)).watch();
else await esbuild.build(options);
