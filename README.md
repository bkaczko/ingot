# Ingot

See how a spreadsheet works, right in your vault. Ingot draws an Excel workbook's formulas as a graph, like Obsidian's graph view: what feeds each number, what it feeds, and the numbers typed into formulas that should probably live in one cell. It also opens, edits and links `.xlsx` files, so your notes and your spreadsheets stay in one place.

![A budget workbook open in Obsidian, showing the selected cell's labels, its formula and the note that mentions it](images/screenshot.png)

## Features

### Formula graph

![A rental property model beside its formula graph: the assumptions at the top feed rent, costs and debt service, which flow down through net operating income and cash flow to the after-tax results](images/graph.png)

- **See the whole model:** run "Ingot: Show formula graph", or press the graph button on a spreadsheet. Cells filled with the same formula (a column filled down, a row filled across) become one node, so a model with thousands of formulas draws as a few dozen.
- **Big workbooks:** a workbook with many formulas on several sheets opens as one node per sheet, joined where one sheet reads another. Pick a sheet, then "Show its formulas".
- **Trace a cell:** select a cell and press the trace button (or "Ingot: Trace selected cell") to see only what feeds it and what it feeds.
- **Typed-in numbers:** a number typed into several formulas, such as a tax rate written as `0.0725` in five places, shows as an orange diamond. Formulas that pick their cells while calculating (`INDIRECT`, `OFFSET`) get a dashed ring, since some of what feeds them can't be drawn.
- **What it follows:** references across sheets, whole columns and rows, named ranges, Excel tables (`Sales[Amount]`, `[@Qty]`), spilled ranges (`A1#`), references across several sheets (`Jan:Mar!B4`) and `INDIRECT` of fixed text.

### Spreadsheets

- **Open and edit `.xlsx` and `.xlsm` files** with sheet tabs, cell formats, borders, column widths, row heights and frozen header rows. Formulas recalculate as you type.
- **Work like a spreadsheet:** select ranges with the mouse or Shift+arrows, copy and paste (with Excel, Google Sheets and Numbers too), fill down and right, insert and delete rows and columns, freeze panes, undo and redo.
- **Format cells:** bold, italic, underline, font and font size, text and fill colours, borders (diagonal too), alignment, wrapped text and number formats, from the format button or the cell menu. Drag a column letter's or row number's edge to resize it.
- **Comments:** add, edit and delete a cell's comment from the cell menu. Commented cells get a red corner, and the selected cell's comment shows above the grid. Threaded comments from Excel show with their replies, and you can reply to them.
- **Protected sheets:** locked cells, and anything else a sheet's protection doesn't allow, can't be changed, as in Excel.
- **Find and replace** across every sheet.
- **CSV files:** `.csv` and `.tsv` files open as a sheet. Saving keeps the file's delimiter, line endings and encoding, and the text of every value you didn't change stays as it was. To format one, convert it to `.xlsx` from the file's menu: Ingot saves a copy and leaves the CSV file alone.
- **Long sheets** with tens of thousands of rows scroll smoothly.
- **Your file stays yours:** Ingot saves only what you change. Formatting, charts, comments and everything else in the file are kept as they were.

### Links between notes and cells

- **Cell links:** `[[Finance/Budget.xlsx#Budget!E10]]` opens the workbook at that cell. The link button copies a cell's link.
- **Live values:** `` `cell: Finance/Budget.xlsx#Budget!E10` `` shows the cell's value in a note and updates when the file changes.
- **Tables in notes:** `![[Finance/Budget.xlsx#Budget!A1:F11]]` shows that range as a table.
- **Notes in cells:** `[[Groceries plan]]` typed into a cell links to the note, and shows up in graph view.
- **Backlinks for cells:** "Ingot: Show linked cells" lists the cells that link to the open note, and cells that notes mention get a corner mark.

## Keyboard

| Keys | Does |
| --- | --- |
| Arrows, Tab | Move |
| Shift+arrows, Shift+click, drag | Select a range |
| Enter, F2, or start typing | Edit the cell |
| Delete, Backspace | Clear the selection |
| Mod+C, Mod+X, Mod+V | Copy, cut, paste |
| Mod+D, Mod+R | Fill down, fill right |
| Mod+B, Mod+I, Mod+U | Bold, italic, underline |
| Mod+A | Select all |
| Mod+F | Find and replace |
| Mod+Z, Mod+Shift+Z | Undo, redo |

Mod is Cmd on macOS and Ctrl elsewhere. Right-click a cell (or use the ⋯ button above the grid) for copy, paste, insert, delete and freeze. On a phone or tablet, tap a cell to select it and tap again to edit.

## Installation

**From Obsidian:** Settings → Community plugins → Browse, search for "Ingot", then Install and Enable. *(Not listed yet.)*

**Beta versions:** install [BRAT](https://github.com/TfTHacker/obsidian42-brat), then add `bkaczko/ingot` as a beta plugin.

**By hand:** download `main.js`, `manifest.json` and `styles.css` from the [latest release](https://github.com/bkaczko/ingot/releases/latest) into `<vault>/.obsidian/plugins/ingot/`, then turn on Ingot under Settings → Community plugins.

Ingot works on desktop and mobile.

## Limitations

- Formulas are calculated with [IronCalc](https://github.com/ironcalc/IronCalc), which knows all but about 30 of Excel's functions. Most of those need an online service or an add-in (`STOCKHISTORY`, `WEBSERVICE`, the `CUBE` functions); the others are `AGGREGATE`, `GETPIVOTDATA`, `GROUPBY`, `PIVOTBY`, the `FORECAST.ETS` functions, `FILTERXML`, `FORMATNUMBER` and a few Japanese and Thai text functions. A formula using one keeps the value Excel last saved, and the file asks Excel to recalculate it when it next opens.
- Ingot doesn't draw or change charts; they're kept as they are. Threaded comments (Excel 365) take replies, but editing, deleting or resolving them is done in Excel. Excel shows your replies under the name you give, not a Microsoft account.
- `.xlsm` files open and save with their macros kept, but Ingot never runs macros.
- `.xls` and `.ods` files aren't opened.
- A `.csv` file holds only values, so it can't keep formatting or column widths. Formulas typed into it are saved as text that starts with `=`, which Excel and Ingot calculate when they open the file.
- Inserting or deleting rows or columns is refused where it would split an array formula, a data table or a pivot table (Excel refuses those too). Columns inserted inside a table become new table columns, as in Excel; deleting a table column is refused while a formula, pivot table or slicer reads it by name, and so is adding or removing a column of a pivot table's source. Do those in Excel.

## Privacy

Ingot works entirely on your device. It makes no network requests, collects nothing, and changes a file only when you edit it. Each edit can be undone.

## Support

Found a bug or want a feature? [Open an issue](https://github.com/bkaczko/ingot/issues). For a bug, a small `.xlsx` that shows it helps a lot.

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md) for building, testing and how the code is laid out.

## License

[MIT](LICENSE). Ingot includes IronCalc, d3-force and JSZip, each under its own licence: see [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).
