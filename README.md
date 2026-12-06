# MR Office for Obsidian

Open and edit the Word (.docx), Excel (.xlsx), PowerPoint (.pptx) and PDF files
in your vault with MR Office's editors. Your changes are saved back into the
vault file by themselves, a moment after you make them, as Obsidian saves
notes.

- Click a .docx, .xlsx or .pptx file in the file explorer and it opens in MR
  Office. PDFs keep opening in Obsidian's own viewer unless you turn on
  *Open PDFs in MR Office* in the plugin's settings; the file menu's *Open in
  MR Office* opens any of the four.
- **On this computer only:** when MR Office's desktop app is running, the file
  opens through it. The app reads the file from your vault, its editor runs on
  this computer, and each save is written straight back to the file. No
  sign-in is needed. The first time, the desktop app asks whether Obsidian may
  open your files in it. A line above the editor says which way the file is
  open.
- **Through your MR Office account:** when the desktop app is not running,
  the first file asks you to sign in to MR Office in your browser (a free
  account works). The sign-in is kept in Obsidian's secret storage, never in
  your vault, so it does not sync with it.
- To make sure a file is never uploaded, turn on *Local only: never upload*
  in the plugin's settings: files then open only through the desktop app.
- Exports and printed PDFs from the editor are saved next to the file.
- The plugin and its editor follow Obsidian's language (English, 简体中文, 繁體中文,
  日本語, 한국어, Deutsch, Français, Español, Português (Brasil), Italiano,
  Nederlands, Svenska, Dansk, Norsk, Suomi, Bahasa Indonesia, ไทย, Tiếng Việt).

Desktop only (Obsidian 1.11.4 or newer). Support: support@mr-note.com

## Disclosures

- **Account or desktop app required.** Editing needs either MR Office's
  desktop app running on this computer, or an MR Office account (a free
  account works). Some MR Office features may need a paid plan; the plugin
  itself is free.
- **Network use.** With the desktop app running, the plugin talks only to that
  app on this computer (127.0.0.1); nothing leaves the computer. Without it,
  the plugin talks only to MR Office (`https://mroffice.ai`): to sign you in,
  to upload the file you open to your MR Office account as a working copy
  while it is open, to show MR Office's editor for it, and to fetch the saved
  file back into your vault. *Local only: never upload* turns that second way
  off. Nothing else in your vault is read or uploaded.
- **Privacy.** How MR Office handles your data:
  https://mroffice.ai/privacy. The plugin itself collects no telemetry.

## Building from source

```
npm ci
npm run build      # dist/main.js, dist/manifest.json, dist/styles.css
npm run typecheck
```

`src/` is the plugin, `core/` the sign-in, file and editor-frame code it shares
with MR Office's other editor integrations, and MR Office's embed SDK comes
from npm (`mroffice-embed`, MIT).

## License

Copyright (c) 2026 MR Note. All rights reserved. The source is published for
review; see [LICENSE](LICENSE) for what you may do with it.
