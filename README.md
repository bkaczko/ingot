# Ingot

Connect your notes to the Excel spreadsheets you already have. Ingot opens and edits `.xlsx` files in your vault, and saves only the cells you change, so everything else in the file stays as Excel left it.

![A budget workbook open in Obsidian, showing the selected cell's labels, its formula and the note that mentions it](images/screenshot.png)

## Features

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

`npm run e2e` runs Ingot in real Obsidian (the oldest supported version and the latest) and in the mobile layout at phone and tablet sizes, including with the on-screen keyboard open. Phone runs use Obsidian's mobile emulation in Chrome, and each phone layout is then laid out again in WebKit, the engine Obsidian uses on iPhone and iPad. `npm run e2e:android` runs the same tests in the real Obsidian Android app on an emulator (see `wdio.android.conf.mts`). Check on a real iPhone before a release.

`npm run eval`, `npm run roundtrip`, `npm run eval:calc` and `npm run check:libreoffice` check the reader, the save, the calculations and how LibreOffice opens saved files against a folder of real-world `.xlsx` files (`corpus/`, not included; see `scripts/`).

## License

MIT
