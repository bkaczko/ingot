# Ingot

See how a spreadsheet works. Ingot draws the formulas of an Excel workbook as a graph, like Obsidian's graph view: what feeds each number, what it feeds, and the typed-in numbers that should probably live in one cell. It also opens and edits `.xlsx` files in your vault and links their cells to your notes.

![A budget workbook open in Obsidian, showing the selected cell's labels, its formula and the note that mentions it](images/screenshot.png)

## Features

- **Formula graph:** "Ingot: Show formula graph", or the graph button on a spreadsheet. Cells filled with the same formula (a column filled down, a row filled across) are one node, so a model with thousands of formulas draws as a few dozen. It reads like the model does: typed-in values first, flowing to the results, colored by sheet. Select a node for its formula; double-click it, or "Open in sheet", to go to its cells.
- **Big workbooks:** a workbook with many formulas on several sheets opens one node per sheet, joined where one sheet reads another. Select a sheet to see what it reads and feeds, then "Show its formulas" for its blocks. Switch between Sheets and Blocks at the top.
- **What it follows:** cell and range references across sheets, whole columns and rows, named ranges, Excel tables (`Sales[Amount]`, `[@Qty]`), spilled ranges (`A1#`), references across several sheets (`Jan:Mar!B4`) and `INDIRECT` of fixed text.
- **Trace a cell:** select a cell and press the trace button (or run "Ingot: Trace selected cell") to see only what feeds it and what it feeds, a set number of steps each way.
- **Repeated numbers:** a number typed into two or more formulas, such as a tax rate written as `0.0725` in several places, shows as an orange diamond. Formulas that pick their cells while calculating (`INDIRECT`, `OFFSET`, table columns) get a dashed red ring, since some of what feeds them can't be drawn.
- **Spreadsheet view:** sheet tabs, number formats, and the selected cell's labels and formula, e.g. `Budget!F4  Groceries · Avg/mo  =AVERAGE(B4:D4)`.
- **Editing:** type into a cell, or press Enter to edit it. Formulas recalculate as you go, and undo works as in a spreadsheet. "Ingot: New spreadsheet" creates a blank `.xlsx`.
- **Cell links:** `[[Finance/Budget.xlsx#Budget!E10]]` opens the workbook at that cell. The link button copies a cell's link.
- **Live values:** `` `cell: Finance/Budget.xlsx#Budget!E10` `` shows the cell's value in a note, in Reading view and Live Preview, and updates when the file changes. Quote sheet names with spaces: `'Net Worth'!B7`.
- **Tables in notes:** `![[Finance/Budget.xlsx#Budget!A1:F11]]` shows that range as a table; a single cell shows just its value.
- **Note links in cells:** `[[Groceries plan]]` typed into a cell opens the note and appears in graph view (with the Attachments filter on).
- **Linked cells panel:** the cells that link to the open note. Run "Ingot: Show linked cells".
- **Marked cells:** cells that notes link to have a corner mark. Selecting one lists those notes.

Formulas are calculated with [IronCalc](https://github.com/ironcalc/IronCalc). A formula using a function IronCalc doesn't support keeps the value Excel last saved, and the file asks Excel to recalculate it on open. Formatting, charts and comments are kept but can't be edited in Ingot yet.

## Installation

Download `main.js`, `manifest.json` and `styles.css` from the latest release into `<vault>/.obsidian/plugins/ingot/`, then turn on Ingot under Settings → Community plugins.

## Development

```bash
npm install
npm run dev     # rebuild on change
npm test
npm run build   # type-check and production build
```

`scripts/e2e-docker.sh` runs the same tests in a Linux container, so no Obsidian windows open on your screen (needs Docker). `npm run e2e` runs Ingot in real Obsidian (the oldest supported version and the latest) and in the mobile layout at phone and tablet sizes, including with the on-screen keyboard open. Phone runs use Obsidian's mobile emulation in Chrome, and each phone layout is then laid out again in WebKit, the engine Obsidian uses on iPhone and iPad. `npm run e2e:android` runs the same tests in the real Obsidian Android app on an emulator without a window (see `wdio.android.conf.mts`), including taps, drags and pinches made through Android's own touch input. Check on a real iPhone before a release.

`npm run eval`, `npm run roundtrip`, `npm run eval:calc`, `npm run eval:graph`, `npm run eval:scan` and `npm run check:libreoffice` check the reader, the save, the calculations, the formula graph (against a slow cell-by-cell check), the fast sheet reader (against the XML document reader) and how LibreOffice opens saved files against a folder of real-world `.xlsx` files (`corpus/`, not included; see `scripts/`).

## License

MIT
