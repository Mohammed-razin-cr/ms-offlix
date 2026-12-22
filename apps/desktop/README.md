# ms-Offlix desktop

The Electron shell runs the same workspace as the browser app. It can open files from the file manager and save back to the original location when the format is unchanged. If an editor saves in a different format, the app asks where to write the new file. Recent files in the workspace reopen local copies.

## Run and package

From the repository root with Node.js 20.19 or later:

```bash
npm ci
npm run fonts
npm run build
npm run desktop
```

Run `npm run desktop:package` to build an unpacked app in `apps/desktop/release`. Run `npm --prefix apps/desktop run dist` to build platform installers. These builds use no distribution certificates and have no automatic update feed.

Run `npm --prefix apps/desktop test` to type-check and test the shell.

## Upstream integration

Standard ms-Offlix builds use the standalone editors, with basic local editing and export for `.docx`, `.xlsx`, and `.pptx`. The first save of an imported Office file suggests a separate copy. See the [project README](../../README.md) for conversion limits. The upstream bridge remains available for the separately distributed [MR Office component](https://mroffice.ai).

The shell and bundled editors use the [GNU AGPL v3.0](../../LICENSE) with the terms in [NOTICE.md](../../NOTICE.md). Based on [MR Office](https://mroffice.ai).
