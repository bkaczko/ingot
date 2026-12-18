<h1><picture><source media="(prefers-color-scheme: dark)" srcset="images/logo-dark.svg"><img src="images/logo-light.svg" alt="" width="40" height="25"></picture> Ingot</h1>

If you're going to take notes somewhere, Obsidian gives you that, and it's just Markdown files. But if you're going to make a spreadsheet somewhere, today you pretty much have to go to Excel or Google Sheets, and then Microsoft or Google holds your spreadsheets. Obsidian can't even open a `.xlsx` or `.csv` on its own.

Ingot fixes that. It's an Obsidian plugin that lets you create `.xlsx` files and open and edit `.xlsx` and `.csv` files right in your vault, with working formulas, and it draws your formulas as a graph so you can follow how a spreadsheet works.

![A budget workbook beside a note. Groceries for January is changed to -650, and the totals in the sheet and the live values in the note update](images/editing.gif)

## Installing

In Obsidian, go to Settings → Community plugins → Browse and search for "Ingot", or open [its listing](https://community.obsidian.md/plugins/ingot) and click Add to Obsidian.

You can also copy `main.js`, `manifest.json` and `styles.css` from the [latest release](https://github.com/bkaczko/ingot/releases/latest) into `<vault>/.obsidian/plugins/ingot/`.

It works on desktop and mobile. If you use Obsidian Sync, turn on **Sync all other types** in its settings, or your spreadsheets won't sync.

## Formula graph

One of Obsidian's flashiest features is graph view, but because Obsidian doesn't support `.xlsx` or `.csv`, your spreadsheets don't get one. And a spreadsheet can be a lot more complicated than a Markdown file, so having graph view can actually help you understand what you're working with.

Run **Ingot: Show formula graph**, or press the graph button on a spreadsheet.

![A rental property model opening its formula graph: assumptions at the top feed rent, costs and debt service, down through net operating income and cash flow to the after-tax results. Then the cash flow row is traced: it reads net operating income and debt service, and feeds tax and the summary totals](images/graph.gif)

Select a cell and press the trace button to see just what feeds it and what it feeds. An orange diamond is a number typed into several formulas, and a dashed ring is a formula using `INDIRECT` or `OFFSET`, whose inputs can't all be drawn.

## Editing

Ingot opens the spreadsheet files you already have (`.xlsx`, `.xlsm`, `.csv` and `.tsv`), or you can create your own in Obsidian. It shows `.ods` and old `.xls` files too, and opens password-protected workbooks once you type the password. By and large it covers most of the basics of Excel and Google Sheets, including formulas, copy and paste, formatting, resizing, adding and removing rows or columns, find and replace, comments, etc.

To create a spreadsheet, run **Ingot: New spreadsheet** from the command palette (Mod+P, or pull down from the top on a phone), or right-click a folder (long-press on a phone) and choose **New spreadsheet**. It makes an `Untitled spreadsheet.xlsx` and opens it.

It saves on its own as you edit, like a note does, and it only changes what you edited, so charts, macros and everything else in the file stay as they were.

Charts show up where Excel puts them, and they update as you edit the cells they draw from. The pencil on a chart changes its title, its kind (column, bar, line, area, pie or doughnut) and the cells it draws from.

A password-protected workbook asks for its password when you open it, and saves your changes with the same password. Ingot keeps it unlocked until Obsidian closes, and never stores the password. To give a workbook a password, or change or remove one, choose **Set password** from the file's menu.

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

## Limitations and plans

- For Excel's newer chart kinds (waterfall, funnel, histogram, treemap, sunburst, box and whisker and map), Ingot can change only the title; use Excel for the rest. On a device without 3-D graphics (WebGL), 3-D charts are drawn flat. Every chart stays in the file, and Excel still shows it.
- Ingot shows `.xls` and `.xlsb` files but doesn't save them: choose **Convert to .xlsx** from the file's menu to edit one.
- A few Excel functions are missing for now, because [IronCalc](https://github.com/ironcalc/IronCalc), which does the math, doesn't have them yet, and links to other workbooks don't recalculate. Those cells keep the value Excel last saved.
- Like Excel, Ingot won't insert or delete rows or columns through a pivot table, an old Ctrl+Shift+Enter array formula or a data table. Unlike Excel, it also won't delete every cell a pivot table reads, which would leave the pivot table nothing to refresh from. In an `.ods` file it also won't while LibreOffice is tracking changes.

Some things are up to the file format, not Ingot: a `.csv` can't hold formatting like bold or colors (convert it to `.xlsx` if you want that), and macros in a spreadsheet don't run, just like in Excel for the web.

## Privacy

Everything happens on your device. Ingot doesn't make any network requests or collect any data.

## Issues and contributing

If something's broken, [open an issue](https://github.com/bkaczko/ingot/issues), and if you can, attach a small `.xlsx` that shows the problem. For building and testing, see [CONTRIBUTING.md](CONTRIBUTING.md).

## License

[MIT](LICENSE). Includes IronCalc, ECharts, excel-chart-echarts, d3-force and JSZip under their own licences: see [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).
