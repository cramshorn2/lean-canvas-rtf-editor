# Lean Canvas RTF Editor

Browser-only editor for Lean Canvas documents in RTF format: upload an `.rtf`
canvas, edit the nine blocks and any trailing sections, and download the revised
document. Nothing is uploaded to a server — parsing, editing and RTF generation
all run in the browser.

Live site: `https://<your-user>.github.io/lean-canvas-rtf-editor/`

## Features

- Import an RTF Lean Canvas verbatim — bullet and number markers, heading
  qualifiers such as `[from source]`, and trailing sections are preserved.
- Nine-block grid with sub-boxes (e.g. "Existing alternatives"); boxes auto-grow
  instead of scrolling.
- List-aware editing: Enter creates the next list item, Backspace/Delete merge
  items, numbered lists renumber automatically.
- Export uses named RTF paragraph styles plus real `\listtable` /
  `\listoverridetable` definitions, so Word and Pages see actual bullet and
  ordered lists.
- Autosaves the working draft to `localStorage`.

## Local development

```sh
npm install
npm run dev      # http://localhost:5173
npm test         # RTF round-trip test suite
npm run build    # static output in dist/
```

## Deploying to GitHub Pages

1. Create a repository named `lean-canvas-rtf-editor` and push this folder's
   contents to the `main` branch.
2. In **Settings → Pages**, set **Source** to **GitHub Actions**.
3. Push to `main`. `.github/workflows/deploy.yml` runs the tests, builds with
   `VITE_BASE=/<repo-name>/`, and publishes `dist/`.

Using a custom domain or a `<user>.github.io` root repository? Set
`VITE_BASE: /` in the workflow's build step.

## Project layout

```text
index.html                    static head metadata + font links
src/main.tsx                  React root
src/App.tsx                   editor page (upload, grid, sections, download)
src/components/canvas/        BlockCard, AutoTextarea, LineEditor
src/lib/rtf/canvas.ts         canvas types, block specs, marker detection
src/lib/rtf/parse.ts          RTF -> canvas parser with import report
src/lib/rtf/serialize.ts      canvas -> RTF writer (styles + list tables)
src/lib/rtf/roundtrip.test.ts fidelity tests against the example fixture
```
