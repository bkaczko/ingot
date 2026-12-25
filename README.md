<h1><picture><source media="(prefers-color-scheme: dark)" srcset="images/logo-dark.svg"><img src="images/logo-light.svg" alt="" width="40" height="25"></picture> Ingot</h1>

Obsidian can't open a `.xlsx` or `.csv` on its own. Ingot is a plugin that lets you create `.xlsx` files and open and edit `.xlsx` and `.csv` files right in your vault, with working formulas, and it draws your formulas as a graph so you can follow how a spreadsheet works.

![A budget workbook beside a note. Groceries for January is changed to -650, and the totals in the sheet and the live values in the note update](images/editing.gif)

## Installing

In Obsidian, go to Settings → Community plugins → Browse and search for "Ingot", or open [its listing](https://community.obsidian.md/plugins/ingot) and click Add to Obsidian.

You can also copy `main.js`, `manifest.json` and `styles.css` from the [latest release](https://github.com/bkaczko/ingot/releases/latest) into `<vault>/.obsidian/plugins/ingot/`.

It works on desktop and mobile. If you use Obsidian Sync, turn on **Sync all other types** in its settings, or your spreadsheets won't sync.

## Formula graph

Run **Ingot: Show formula graph**, or press the graph button on a spreadsheet. Select a cell and press the trace button to see just what feeds it and what it feeds.

![A rental property model opening its formula graph: assumptions at the top feed rent, costs and debt service, down through net operating income and cash flow to the after-tax results. Then the cash flow row is traced: it reads net operating income and debt service, and feeds tax and the summary totals](images/graph.gif)

## Editing

Ingot opens the spreadsheet files you already have (`.xlsx`, `.xlsm`, `.csv` and `.tsv`), or you can create your own in Obsidian. It shows `.ods` and old `.xls` files too, and opens password-protected workbooks once you type the password. By and large it covers most of the basics of Excel and Google Sheets, including formulas, copy and paste, formatting, resizing, adding and removing rows or columns, find and replace, comments, etc.

To create a spreadsheet, run **Ingot: New spreadsheet** from the command palette (Mod+P, or pull down from the top on a phone), or right-click a folder (long-press on a phone) and choose **New spreadsheet**. It makes an `Untitled spreadsheet.xlsx` and opens it.

Right-click a cell or a sheet tab (long-press on a phone) for most of what you can do: charts, sparklines, slicers, pivot tables, sorting, filters, links and more. The file's menu has **Set password** and, on a computer, **Print…**.

It saves on its own as you edit, like a note does, and it only changes what you edited, so charts, macros and everything else in the file stay as they were.

## Links

You can link at the cell level, the range level or the spreadsheet level across Obsidian, both from your notes and from within the spreadsheet itself.

```markdown
[[Finance/Budget.xlsx#Budget!E10]]          opens the workbook at E10
`cell: Finance/Budget.xlsx#Budget!E10`      shows E10's value, and updates
![[Finance/Budget.xlsx#Budget!A1:F11]]      shows the range as a table
```

Type `[[Groceries plan]]` into a cell and it links to that note. **Ingot: Show linked cells** lists the cells that link to the open note.

## Keys

Mod is Cmd on a Mac and Ctrl everywhere else.

- Mod+C / X / V: copy, cut, paste
- Mod+D / R: fill down, fill right
- Mod+B / I / U: bold, italic, underline
- Mod+F: find and replace
- Mod+Z, Mod+Shift+Z: undo, redo
- Enter, F2 or just typing: edit the cell

On a phone, tap a cell to select it, and tap it again to edit.

## Limitations

- `.xls` and `.xlsb` files are view-only: choose **Convert to .xlsx** from the file's menu to edit one.
- `.ods` files can be edited, but some things (tables, pivot tables, comment threads) need converting to `.xlsx` first.
- Macros don't run, but they stay in the file.
- A few Excel functions are missing, such as FORECAST.ETS, IMAGE and WEBSERVICE. Their cells keep the value Excel last saved.
- Some pivot tables and finer chart formatting can only be changed in Excel.

The full list, and more on editing, is in [DETAILS.md](DETAILS.md).

## Privacy

Everything happens on your device. Ingot doesn't make any network requests or collect any data.

## Issues and contributing

If something's broken, [open an issue](https://github.com/bkaczko/ingot/issues), and if you can, attach a small `.xlsx` that shows the problem. For building and testing, see [CONTRIBUTING.md](CONTRIBUTING.md).

## License

[MIT](LICENSE). Includes IronCalc, ECharts, ECharts-GL, ClayGL, excel-chart-echarts, d3-force, JSZip and SheetJS under their own licences: see [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).
