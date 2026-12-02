# Ingot

Connect your notes to the Excel spreadsheets you already have. Ingot reads `.xlsx` files in your vault and never rewrites them.

![A budget workbook open in Obsidian, showing the selected cell's labels, its formula and the note that mentions it](images/screenshot.png)

## Features

- **Spreadsheet view:** sheet tabs, number formats, and the selected cell's labels and formula, e.g. `Budget!F4  Groceries · Avg/mo  =AVERAGE(B4:D4)`.
- **Cell links:** `[[Finance/Budget.xlsx#Budget!E10]]` opens the workbook at that cell. The link button copies a cell's link.
- **Live values:** `` `cell: Finance/Budget.xlsx#Budget!E10` `` shows the cell's value in a note, in Reading view and Live Preview, and updates when the file changes. Quote sheet names with spaces: `'Net Worth'!B7`.
- **Tables in notes:** `![[Finance/Budget.xlsx#Budget!A1:F11]]` shows that range as a table; a single cell shows just its value.
- **Note links in cells:** `[[Groceries plan]]` typed into a cell opens the note and appears in graph view (with the Attachments filter on).
- **Linked cells panel:** the cells that link to the open note. Run "Ingot: Show linked cells".
- **Marked cells:** cells that notes link to have a corner mark. Selecting one lists those notes.

Ingot shows the values a spreadsheet app last saved. Formulas in files written by scripts have no saved values, so they show as formulas until the file is saved in Excel, LibreOffice or Numbers.

## Installation

Download `main.js`, `manifest.json` and `styles.css` from the latest release into `<vault>/.obsidian/plugins/ingot/`, then turn on Ingot under Settings → Community plugins.

## Development

```bash
npm install
npm run dev     # rebuild on change
npm test
npm run build   # type-check and production build
```

## License

MIT
