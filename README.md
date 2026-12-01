# MR Office for Obsidian

Open and edit the Word (.docx), Excel (.xlsx), PowerPoint (.pptx) and PDF files
in your vault with MR Office's editors. Your changes are saved back into the
vault file by themselves, a moment after you make them, as Obsidian saves
notes.

- Click a .docx, .xlsx or .pptx file in the file explorer and it opens in MR
  Office. PDFs keep opening in Obsidian's own viewer unless you turn on
  *Open PDFs in MR Office* in the plugin's settings; the file menu's *Open in
  MR Office* opens any of the four.
- The first file asks you to sign in to MR Office in your browser (a free
  account works). The sign-in is kept in Obsidian's secret storage, never in
  your vault, so it does not sync with it.
- Exports and printed PDFs from the editor are saved next to the file.

Desktop only (Obsidian 1.5 or newer). Support: support@mr-note.com

## Disclosures

- **Account required.** Editing needs an MR Office account (a free account
  works). Some MR Office features may need a paid plan; the plugin itself is
  free.
- **Network use.** The plugin talks only to MR Office (`https://mroffice.ai`):
  to sign you in, to upload the file you open to your MR Office account as a
  working copy while it is open, to show MR Office's editor for it, and to
  fetch the saved file back into your vault. Nothing else in your vault is
  read or uploaded.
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
