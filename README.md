<h1><picture><source media="(prefers-color-scheme: dark)" srcset="images/logo-dark.svg"><img src="images/logo-light.svg" alt="" width="40" height="25"></picture> Ingot</h1>

Ingot is an Obsidian plugin for spreadsheets. Create, open and edit `.xlsx` and `.csv` files in your vault, with working formulas, and see your formulas drawn as a graph so you can follow how a spreadsheet works.

Obsidian keeps notes local, as plain Markdown files with no proprietary format. Spreadsheets don't get that: they live in Excel or Google Sheets, so Microsoft or Google holds them. Obsidian can't open `.xlsx` or `.csv` files on its own.

![A budget workbook beside a note. Groceries for January is changed to -650, and the totals in the sheet and the live values in the note update](images/editing.gif)

## Installing

Settings → Community plugins → Browse, search for "Ingot". *(Not listed yet.)*

Or add `bkaczko/ingot` in [BRAT](https://github.com/TfTHacker/obsidian42-brat), or copy `main.js`, `manifest.json` and `styles.css` from the [latest release](https://github.com/bkaczko/ingot/releases/latest) into `<vault>/.obsidian/plugins/ingot/`.

Works on desktop and mobile. If you use Obsidian Sync, turn on **Sync all other types** in its settings, or your spreadsheets won't sync.

## Formula graph

Run **Ingot: Show formula graph**, or press the graph button on a spreadsheet.

![A rental property model opening its formula graph: assumptions at the top feed rent, costs and debt service, down through net operating income and cash flow to the after-tax results. Then the cash flow row is traced: it reads net operating income and debt service, and feeds tax and the summary totals](images/graph.gif)

A column filled down with one formula is one node, so a model with thousands of formulas draws as a few dozen. Select a cell and press the trace button to see only what feeds it and what it feeds.

An orange diamond is a number typed into several formulas, like a tax rate written as `0.0725` in five places. A dashed ring is a formula that picks its cells while it calculates (`INDIRECT`, `OFFSET`), so some of its inputs can't be drawn.

The graph follows other sheets, named ranges, tables (`Sales[Amount]`), spills (`A1#`) and 3D references (`Jan:Mar!B4`).

## Editing

`.xlsx`, `.xlsm`, `.csv` and `.tsv` files open as spreadsheets. Formulas recalculate as you type. Copy and paste works with Excel, Google Sheets and Numbers.

You can format cells, resize rows and columns, insert and delete rows and columns, freeze panes, find and replace, and add comments, including replies to Excel 365 threaded comments. Right-click a cell for the full menu.

Ingot saves only what you change. Charts, macros and everything else in the file stay as they were.

## Links

```markdown
[[Finance/Budget.xlsx#Budget!E10]]          opens the workbook at E10
`cell: Finance/Budget.xlsx#Budget!E10`      shows E10's value, and updates
![[Finance/Budget.xlsx#Budget!A1:F11]]      shows the range as a table
```

Type `[[Groceries plan]]` into a cell and it links to that note, and shows up in graph view. **Ingot: Show linked cells** lists the cells that link to the open note.

## Keys

Mod is Cmd on macOS and Ctrl elsewhere.

- Mod+C / X / V: copy, cut, paste
- Mod+D / R: fill down, fill right
- Mod+B / I / U: bold, italic, underline
- Mod+F: find and replace
- Mod+Z, Mod+Shift+Z: undo, redo
- Enter, F2 or just typing: edit the cell

On a phone, tap a cell to select it and tap again to edit.

## Limitations and plans

- Formulas are calculated by [IronCalc](https://github.com/ironcalc/IronCalc), which doesn't have about 30 of Excel's functions. About 20 need an online service or an add-in (`STOCKHISTORY`, `WEBSERVICE`, the `CUBE` functions) and can't work offline. The rest, such as `AGGREGATE`, `GROUPBY` and `PIVOTBY`, will work once IronCalc adds them. Until then those cells keep the value Excel last saved, and Excel recalculates them next time it opens the file.
- Charts are kept but not drawn yet. Drawing them is planned.
- Macros are kept but never run. Running code from a file you downloaded isn't safe, and Excel for the web doesn't run them either.
- `.xls` and `.ods` files don't open yet. Opening them is planned.
- A CSV file only holds values: the format has no place for formatting. To format one, convert it to `.xlsx` from the file menu.
- Inserting or deleting rows or columns is refused where it would split an array formula, a data table or a pivot table, and in a few table cases Ingot leaves to Excel. Handling more of these is planned.

## Privacy

Everything happens on your device. No network requests, no data collected.

## Issues and contributing

[Open an issue](https://github.com/bkaczko/ingot/issues), with a small `.xlsx` that shows the problem if you can. For building and testing, see [CONTRIBUTING.md](CONTRIBUTING.md).

## License

[MIT](LICENSE). Includes IronCalc, d3-force and JSZip under their own licences: see [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).
