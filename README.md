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

Charts show up where Excel puts them, and they update as you edit the cells they draw from. The pencil on a chart changes its title, colours, data labels, legend, axes, kind and the cells it draws from, Excel's newer kinds (waterfall, funnel, histogram, Pareto, box and whisker, treemap and sunburst) included. To add a chart, right-click the cells (long-press on a phone) and choose **Insert chart**. Trendlines show their equation and R² when Excel's chart says to. Pictures, shapes, text boxes, sparklines, slicers and timelines are drawn where the file puts them. Clicking a slicer filters its table or pivot table, as in Excel (Ctrl or Cmd picks more than one), and clicking a timeline's period filters its pivot tables to those dates (Shift picks a span). **Refresh pivot tables** in the cell menu works pivot tables out again from the cells they read, and **Change pivot table fields** picks a pivot table's rows, columns, values and filters again.

The **+** after the sheet tabs adds a sheet. Right-click a tab (long-press on a phone) to insert, rename, move, hide, unhide or delete sheets, give a tab a colour, or protect or unprotect a sheet, with or without a password. Double-click a tab to rename it. As in Excel, formulas, charts and names that use a renamed sheet follow it, and ones that used a deleted sheet show #REF!. Notes that link to a renamed sheet's cells are updated too.

Right-click cells (long-press on a phone) to merge or unmerge them, or to sort. **Sort A to Z** and **Sort Z to A** go by the column you're on: select the rows to sort, or select one cell to sort the block of cells around it, leaving out its headings, as Excel does. Formulas, formats, notes and links move with their rows.

The cell menu also inserts a link to a web page, an email address, a file or a cell, and **Paste special** pastes only the values, the formulas or the formats, or turns rows into columns. As in Excel, Ctrl+arrow (Cmd+arrow on a Mac) jumps to the edge of the data, with Shift to select up to there, and double-clicking the fill handle fills down as far as the column beside it goes.

Cells pasted from Excel, Google Sheets, LibreOffice or a web page keep their formatting (fonts, colours, borders, number formats and merged cells), as they do in Excel.

Drag the square on a selection's corner to fill the cells next to it, as in Excel: two or more numbers carry on their steps, a date goes up a day, text ending in a number counts up, day and month names carry on, and formulas move with their cells.

**Add filters** in the same menu puts filter buttons on the block's headings, as Excel's Data › Filter does, and tables keep theirs. A button sorts by its column, picks the values to show, or filters by a condition, the top or bottom items, above or below average, a date period like "this month", or a cell colour, font colour or icon the column shows; **Remove filters** shows every row again.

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

- On a map chart, Ingot changes the title, legend, labels and colours but not which cells or places it shows, because Excel finds the places with Bing's map data, which Ingot doesn't have. 3-D charts are drawn flat on a device without 3-D graphics (WebGL), past eight on screen at once, and for sideways 3-D bars. Every chart stays in the file, and Excel still shows it. A new chart can be a column, bar, line, area, pie, doughnut or scatter chart, or one of Excel's newer kinds (treemap, sunburst, waterfall and the rest). Column, bar, line and area charts can be stacked or stacked to 100%, and column, bar, line and scatter charts that aren't stacked can have straight trendlines; combo and stock charts, other kinds of trendline and a second axis are made in Excel. A chart grouped with shapes, or whose cells aren't one block, is moved, resized or given new cells in Excel. Changing a chart between column, bar, line, area, pie, doughnut and scatter keeps its colours, data labels, legend, and axis titles and limits where the new kind has them; other formatting, such as fonts, gridlines and trendlines, can be lost when the chart has to be made again (to or from scatter, for example). Changing to or from one of Excel's newer kinds keeps only its title, cells, name, alt text and place. When cells have two or more columns of labels, a new chart uses the one next to the numbers; Excel shows them all, one level each. Slicers, timelines, sparklines and shapes are shown, but new ones are made in Excel.
- Ingot shows `.xls` and `.xlsb` files but doesn't save them: choose **Convert to .xlsx** from the file's menu to edit one. The copy keeps the cells, their formatting, charts and pictures. From an `.xls`, a chart keeps its kind, series, title, legend and series colours but not finer styling (fonts, gridline styles), and old Mac PICT pictures are left out.
- Refreshing a pivot table keeps its rows and columns as they are: an item, or a combination of items, that's new in its data is reported, and Excel adds a row or column for it when it refreshes. Ingot makes pivot tables in Excel's usual (compact) layout and changes their fields; other layouts, grouping, calculated fields, filters by label or value, hidden or collapsed items, and values shown as a percent, a difference or a rank are set in Excel, and Ingot won't change the fields of a pivot table that has them, one a slicer or timeline filters, or one that summarises a table or a name, hides its grand totals or its headers, puts its values in rows or before a column field, has an item picked in a filter or its filters in more than one column, blank rows or page breaks after items, merged or repeated item labels, renamed items, its own way of showing errors or blanks, a row or column field that shows items with no data, formats kept with it, or other subtotals, layout or sort than a new one. Its values' number formats, renamed fields, its own headings (Row Labels, Grand Total), banded rows and columns and Excel 2010's options for it are kept. So are its other options and an order you gave its items by hand, with new items at the end. Pivot tables with data from outside the workbook, or with calculated items, are left as they were. A slicer on a pivot table filters it unless its field is also one of the pivot table's rows or columns, which Excel lays out again when it filters, so use that slicer in Excel. Timelines can't be deleted in Ingot, and a timeline's filter is changed in Ingot only when it's one span of dates.
- A few Excel functions (such as FORECAST.ETS, IMAGE, WEBSERVICE, FILTERXML and BAHTTEXT) are missing for now, because [IronCalc](https://github.com/ironcalc/IronCalc), which does the math, doesn't have them yet. Those cells keep the value Excel last saved, and a new formula that uses one shows no value until Excel opens the file (a name Excel doesn't know either gives #NAME? there). In a workbook that counts dates from 1904 (some made on a Mac), TEXT with a format from a cell that has words, colours, elapsed time (`[h]`), more than one section or padding in it, or a typed format that mixes dates and numbers, is left to Excel, and a new formula that does sums on a date typed as text (`"1/1/2024"+1`) shows a date four years off; Excel works both out again when it opens the file. Links to other workbooks use the values Excel last saved from them until you choose **Update links**, which reads them again from the linked files in your vault.
- In an `.ods` file, Ingot saves cells, formulas, formatting, sizes, frozen panes, notes, sheets, merged cells, tab colours, links, grouped rows and columns, names, passwords, filters (all but by average, date period or icon), and new or changed column, bar, line, area, pie and doughnut charts. A link goes on text only, as LibreOffice keeps it. To filter by average, date period or icon, add or change formatting rules, data validation, tables or pivot tables, refresh pivot tables or change their fields, insert, move or delete pictures and charts, duplicate a sheet, delete a sheet that has or feeds a pivot table, or save a formula that uses a table's name, `#`, `@` or another file's cells, convert it to `.xlsx` from the file's menu.
- **Duplicate** won't copy a chart sheet or a sheet with a slicer or timeline, a comment that @mentions someone is edited in Excel, a table a slicer filters can't be turned back into a range until the slicer is removed, and cells can't be merged through a formula Excel fills from one cell; do those in Excel. **Resize Table** won't leave out a column that a slicer filters, or that a name, a chart, a formatting rule, a validation or another table's formula reads by name; change that first. When a workbook's structure is protected, its sheets can't be added, deleted, renamed, moved or copied until it's unprotected in Excel.
- Dropdowns whose list is worked out by a formula, like OFFSET, show no arrow in Ingot. Those, custom checks, and limits that are formulas (other than one cell, or TODAY() with days added) aren't checked as you type; Excel still checks them.
- Like Excel, Ingot won't insert or delete rows or columns through a pivot table, an old Ctrl+Shift+Enter array formula or a data table. Unlike Excel, it also won't delete every cell a pivot table reads, which would leave the pivot table nothing to refresh from, a table column a slicer filters, or one at either end of a span of columns a formula reads (`Sales[[Qty]:[Total]]`). It also won't delete a table's header row, all of its rows or all of its columns, so a whole table can't be deleted this way: turn it back into a range first. In an `.ods` file it also won't on a scenario's own sheet, or through a link to another file's cells.
- Formulas and numbers are typed and shown the US English way (`=SUM(1.5,2)`), and dates are typed that way too (`12/25/2026`), unless you choose English (UK), German, French, Italian or Spanish in Ingot's settings, the languages IronCalc knows. A date you type shows as `2026-12-25` in every language until you give it another format. Formulas, numbers and list items in the dialogs for rules, validation and names follow the language too (dates there are typed as 2026-12-31, and in a language that types lists with `;` a list's items can't have a comma); number format codes (`#,##0.00`), table columns in brackets and arrays in braces stay as Excel saves them, in English. A few function names aren't translated, so type those in English. Text inside a formula (`">1,5"`, `"TT.MM.JJJJ"`) is read as US English. In a `.csv`, what you type is always read the US English way, whatever the language.
- Conditional formatting rules that only Excel 2010 and later have (icons of your own choosing, or the stars, triangles and boxes icon sets), rules above or below a number of standard deviations or "equal to or above average", icon sets with a stop at the lowest or highest value or that compare with > rather than >=, and any other rule Excel keeps in its 2010 part (such as one that compares with another sheet's cells) show as they are but are changed in Excel; they can still be moved or deleted. On a data bar with Excel 2010's settings (a solid fill, borders, negative bars), Ingot changes the colour and the ends, and keeps the rest.
- Inserting or deleting cells that shift the rest down or right (or up or left) works in `.xlsx` files, and, as in Excel, not through part of a table (cells across just a table's width add or delete table rows, and across just its height table columns, as Excel's Insert Table Rows does), pivot table, filter, merged cells, data table or old array formula, nor on a protected sheet; in `.ods` and `.csv` files rows and columns are inserted or deleted whole.
- **Print…** in the file's menu (on a computer) prints the selection, the sheet's print area or the whole sheet, with its formatting, charts and pictures, and the print window can save it as a PDF. The sheet's paper size, orientation, margins, scale, fit to pages, gridlines, headings, centring, title rows and columns, page breaks and page order, and headers and footers (with page numbers, the date, the file and sheet names, and pictures) are used, and each range of a print area prints on its own pages. At most 100,000 cells print at once. Text that runs past the edge of a page is cut off there instead of going on to the next page, a cell set to Shrink to fit isn't shrunk, and a chart sheet prints on its side without its own page setup, header or footer.
- Cutting cells to another sheet leaves threaded comments and sparklines behind, merged cells don't move with a cut, and in an `.ods` file dropdowns, checks and formatting rules stay where they were. Cut cells leave their formatting behind as well as taking it along. A formula that reads only part of the cells you cut keeps reading the old place, and one that read the cells you paste over reads what's there now (Excel shows #REF!).
- A row typed right under a table doesn't join it; use **Resize Table**. Formatting a whole column or row reaches only as far as the sheet's data.
- If Obsidian is force-quit, or a phone closes it, while you're still typing in a cell, that cell may not be saved.

Some things are up to the file format, not Ingot: a `.csv` can't hold formatting like bold or colors (convert it to `.xlsx` if you want that), and macros in a spreadsheet don't run, just like in Excel for the web.

## Privacy

Everything happens on your device. Ingot doesn't make any network requests or collect any data.

## Issues and contributing

If something's broken, [open an issue](https://github.com/bkaczko/ingot/issues), and if you can, attach a small `.xlsx` that shows the problem. For building and testing, see [CONTRIBUTING.md](CONTRIBUTING.md).

## License

[MIT](LICENSE). Includes IronCalc, ECharts, ECharts-GL, ClayGL, excel-chart-echarts, d3-force, JSZip and SheetJS under their own licences: see [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).
