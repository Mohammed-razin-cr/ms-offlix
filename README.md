<picture>
  <source media="(prefers-color-scheme: dark)" srcset="apps/desktop/build/icon.png">
  <img alt="ms-Offlix logo" src="assets/branding/ms-offlix-logo.png" width="92">
</picture>

# ms-Offlix

An open-source workspace for documents, spreadsheets, slides, PDFs, and code. Open a file from your device, edit it, and save a local copy. Use ms-Offlix on Windows, Android, or in a browser without an account.

[Download the Windows x64 installer or Android APK](https://github.com/Mohammed-razin-cr/ms-offlix/releases/latest) · [Report an issue](https://github.com/Mohammed-razin-cr/ms-offlix/issues)

![ms-Offlix in Light mode with its file drop area, editor launcher, and recent files](docs/screenshots/ms-offlix-workspace.png)

## Getting started

1. Drop a file onto the workspace or select **Open a file**. To start from scratch, choose an editor or use **New** to select an Office format.
2. Switch between open files with the tabs. Select the ms-Offlix logo to return to the workspace. Files load when you first visit their tabs.
3. Select **Save** to download a copy in the browser. On Windows, the first save of an imported Office file suggests a separate copy. On Android, the first save uses the system picker to create a copy. Use **Save As** to choose a new destination.
4. Use **Recent files** to search and reopen local copies. Star files you want to keep in **Favorites**. The workspace stores up to 12 recent copies, each up to 10 MB, and prioritizes favorites.

Switch themes from the toolbar. **Help & formats** lists supported extensions and lets you change the editor language.

| Editor | Common formats |
| --- | --- |
| Documents | Create, open, and save `.mrdoc` and `.docx`. Open HTML, Markdown, and plain text. |
| Spreadsheets | Create, open, and save `.mrsheet`, `.xlsx`, CSV, and TSV. |
| Presentations | Create, open, and save `.mrslides` and `.pptx`. |
| PDF viewer | Read, search, and print PDF files. |
| Code editor | Edit common source files, JSON, Markdown, and plain text. |

Use **New** to create an Office-compatible file. The local converters support basic Word paragraphs, headings, lists and tables, Excel worksheets, cells, formulas, simple styles and merges, and PowerPoint slides, text, common shapes and plain-text speaker notes. Complex Office formatting, images, charts, macros, animations and embedded objects have limited or no conversion support. The first desktop save of an opened Office file offers a separate copy so the original can be retained. Use the native formats for the most complete editor feature preservation.

## Run from source

Use Node.js 20.19 or later. CI uses Node.js 22.

```bash
npm ci
npm run fonts
npm run build
npm run preview
```

Open [localhost:5178](http://localhost:5178). Use `npm run dev` during development or `npm run desktop` after building to launch the desktop app. See the [desktop build guide](apps/desktop/README.md) for packaging instructions.

With the preview running, `npm run smoke:office` checks Office format import, editing, saving, reopening, and selected ribbon workflows using independent sample files. The test requires Playwright and its Chromium browser.

To rebuild the Windows x64 installer:

```bash
npm --prefix apps/desktop ci
npm --prefix apps/desktop run dist -- --win nsis --x64 --publish never
```

The setup executable is written to `apps/desktop/release/`.

See the [Android build guide](apps/android/README.md) to build the APK.

`npm run smoke` checks the production build. Install Playwright and its Chromium browser to run the full browser checks, as shown in [CI](.github/workflows/ci.yml).

## Project structure

```text
ms-Offlix/
├── apps/
│   ├── android/       Android app and system file picker
│   ├── desktop/       Electron shell, Windows installer and desktop resources
│   ├── playground/    Browser and desktop workspace UI
│   └── mcp/           Upstream editor integration
├── packages/
│   ├── core/src/office/    Shared Office package handling and format metadata
│   ├── docs/src/formats/   DOCX import and export
│   ├── sheets/src/formats/ XLSX import and export
│   ├── slides/src/formats/ PPTX import and export
│   ├── pdf/                PDF editor
│   └── code/               Code editor
├── assets/branding/  Master ms-Offlix logo
├── docs/             Screenshots and documentation media
├── fonts/            Local Office-compatible font assets
├── i18n/             Upstream language documentation
└── scripts/
    ├── test/office/   Office ribbon tests and sample files
    └── ...            Asset preparation and build tools
```

The logo master is [ms-offlix-logo.png](assets/branding/ms-offlix-logo.png). To regenerate the web favicon, Windows icons and splash image from it, run `python scripts/prepare-branding.py` with Pillow installed.

## Source and contributions

The browser workspace lives in [apps/playground](apps/playground), the Electron shell in [apps/desktop](apps/desktop), and the shared editors in [packages](packages). Report issues in the [ms-Offlix repository](https://github.com/Mohammed-razin-cr/ms-offlix/issues) and see [CONTRIBUTING.md](CONTRIBUTING.md) before sending a patch.

ms-Offlix is maintained by [Mohammed-razin-cr](https://github.com/Mohammed-razin-cr). It is based on the open-source [MR Office](https://mroffice.ai) editors by MRNote. The project uses the [GNU Affero General Public License v3.0](LICENSE) with the additional terms in [NOTICE.md](NOTICE.md). See [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md) for dependency, font, and runtime acknowledgments.
