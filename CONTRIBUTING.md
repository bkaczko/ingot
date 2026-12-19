# Contributing to Ingot

Thanks for helping. Bug reports with a small `.xlsx` that shows the problem are the most useful thing you can send.

## Building

```bash
npm install
npm run dev     # rebuild on change
npm run build   # type-check and production build
```

To try it, link or copy `main.js`, `manifest.json` and `styles.css` into `<vault>/.obsidian/plugins/ingot/` and turn the plugin on.

`src/chart-convert` is the chart converter from [excel-chart-echarts](https://github.com/fishstormX/excel-chart-echarts) (MIT), copied in with Ingot's changes marked "Ingot:". It's type-checked with `tsconfig.charts.json` and left out of linting; the rest of Ingot reaches it through `src/chart-convert.d.ts`.

## Tests

```bash
npm test        # unit tests
npm run lint
```

End-to-end tests run Ingot in real Obsidian:

- `scripts/e2e-docker.sh` runs them in a Linux container with a virtual display, so no Obsidian window opens on your screen (needs Docker). Arguments go to wdio, e.g. `scripts/e2e-docker.sh --spec tests/e2e/specs/graph.e2e.ts`; `E2E_ONLY=desktop` picks configurations.
- `npm run e2e` runs them on your machine: the oldest supported and the latest Obsidian; desktop windows from a small laptop to a 4K monitor, and a narrow split pane; and the mobile layout at phone and tablet sizes, including with the on-screen keyboard open. Each phone layout is then laid out again in WebKit, the engine Obsidian uses on iPhone and iPad.
- `npm run e2e:android` runs them in the real Obsidian Android app on an emulator without a window (see `wdio.android.conf.mts`), including taps, drags and pinches through Android's own touch input. Boot the emulator with `-gpu host`.

Check on a real iPhone before a release.

### Checks against real spreadsheets

These run over a folder of real-world `.xlsx` files (`corpus/`, not included; see `scripts/`):

| Command | Checks |
| --- | --- |
| `npm run eval` | the reader opens every file |
| `npm run eval:scan` | the fast sheet reader matches the XML document reader, cell for cell |
| `npm run eval:graph` | the formula graph's edges match a slow cell-by-cell check |
| `npm run eval:calc` | recalculated values match what Excel saved |
| `npm run roundtrip` | saving an edit keeps everything else in the file |
| `npm run check:libreoffice` | LibreOffice opens Ingot's saved files and agrees with its results |
| `npm run check:structure` | inserting and deleting rows and columns matches LibreOffice doing the same, cell for cell |
| `npm run check:format` | LibreOffice reads the formats, borders, column widths and row heights Ingot saves |

The LibreOffice checks need LibreOffice in `/Applications`.

## Code

| File | What it does |
| --- | --- |
| `src/main.ts` | The plugin: commands, views, link handling |
| `src/xlsx.ts` | Reads `.xlsx` files |
| `src/xlsx-write.ts` | Saves cell edits, touching only the changed cells |
| `src/structure.ts` | Inserts and deletes rows and columns, freezes panes |
| `src/refs.ts` | Moves the references inside formulas |
| `src/calc.ts`, `src/calc-worker.ts` | Recalculates with IronCalc in a worker |
| `src/file-formula.ts` | Converts formulas between Excel's stored form (`_xlfn.`, `_xlpm.`) and the typed form |
| `src/protection.ts` | What a protected sheet lets people change |
| `src/editing.ts` | Edits, undo and redo |
| `src/view.ts` | The spreadsheet view |
| `src/find.ts`, `src/clipboard.ts` | Find and replace; copy and paste formats |
| `src/styles.ts` | Reads cell formats and borders; changes them, column widths and row heights |
| `src/comments.ts`, `src/comment-modal.ts` | Adds, changes and deletes cell comments (Excel's notes) |
| `src/csv.ts`, `src/files.ts` | CSV files: read into a workbook, saved back as CSV, converted to .xlsx |
| `src/graph.ts`, `src/graph-view.ts` | The formula graph and its view |

## Releasing

1. `npm version patch` (or `minor`) updates `manifest.json` and `versions.json`.
2. Push the tag. The release workflow builds and attaches `main.js`, `manifest.json` and `styles.css` to a draft release.
3. Write the release notes, then publish.
4. On the plugin's page at community.obsidian.md/account/plugins, choose **Check for new releases**. The directory doesn't always notice a new release on its own, and it lists the new version only once that release's scan passes.

Tags are the bare version (`0.2.0`), with no `v`, as Obsidian expects.

After adding or updating a package that ends up in `main.js`, run `node scripts/notices.mjs` to rewrite `THIRD-PARTY-NOTICES.md`.
