# Changelog

## Unreleased

- Fixed: the text of a merged cell where frozen rows and frozen columns cross was hidden, in the sheet and while typing in it.
- Fixed: typing in a merged cell that was scrolled out of view, or in frozen columns on a phone, used a text box smaller than the cell.
- Fixed: a merged cell that starts in frozen rows or columns and ends past them covered other cells as the sheet scrolled.
- Fixed: in a pop-out window, a sheet went blank as it scrolled while Obsidian's main window was hidden or minimized, and a selection kept following the mouse after its button was let go.

## 0.3.12

- Fixed: on iPhones, iPads and Macs, numbers made smaller to fit their column could still be cut off.
- Fixed: a merged cell is typed in across its whole size, not only its first cell's, and its fill handle sits at its corner.

## 0.3.11

- Fixed: numbers that Excel shows whole could be cut off in Ingot, in columns as wide as Excel makes them. Numbers have more of the column's width now, and one that's still a little too wide is shown a little smaller. Long decimals are rounded to fit, as in Excel.
- Fixed: with an older Obsidian installer, a workbook with several big sheets could use so much memory that Obsidian crashed. Sheets of more than about 2,000 cells draw only the rows in view now, which also opens them faster.
- Fixed: on long sheets, wrapped text was shown on one line. It fills its row's height now.

## 0.3.10

- Fixed: a formula in an older file that uses a whole column or range where one cell goes, such as =VLOOKUP(A:A,…) or =IF(A1:A9>0,…), could show the wrong result once it was worked out again, edited or sorted. It takes the cell in its own row now, as Excel does.
- Fixed: a table column's new heading couldn't be used in a formula until the file was opened again, and a column with @ in its name broke the table's totals.
- Pasting from a web page brings the text around a table, and every table, not only the first one.
- A number typed in a cell that shows percentages is a percent: 60 gives 60%. "5 PM" is a time. Checked against Excel.
- Fixed: a color rule for text held in another cell colored nothing or the wrong cells.
- Fixed: filling cells down or across lost the formatting of single words in them.
- Fixed: a picture added to a password-protected .ods file was saved without protection.
- Fixed: some damaged .xls and .xlsb files, also ones whose folders go round in a circle, could freeze Obsidian. Ingot opens them or says they're damaged.
- Fixed: replacing a word in a table's headings and its formulas at once turned the formulas into #REF!.
- Fixed: a data validation check whose error alert is off still refused entries, and changing one saved a file Excel could call damaged. "Do nothing" in the window is that setting.
- Fixed: dates ticked in a filter, also ones shown only as a month, were saved as they're shown, so Excel could hide every row when it applied the filter again.
- Fixed: whole rows formatted in LibreOffice lost their format in new cells, and when formatted further.
- Fixed: a number format picked in a file that gives Excel's own format numbers another meaning could show as something else.
- Fixed: a filter that belongs to a saved Custom View showed as the sheet's own and couldn't be removed.
- A new border, or No border, also replaces the line the cell beside has on the edge they share. Checked against Excel.
- Fixed: a table's slicer on a column of dates showed every date as picked when Excel had filtered it, and saved a click in a form Excel reads by the computer's date setting. Its buttons now go in the order of their values, not of how they're written.
- Fixed: Ctrl-clicking a slicer too small to show all its values also hid the ones out of sight.
- A filter with * or ? standing for other characters can't be saved in an .ods file, which has no form for it, and Ingot says so.
- Fixed: in .ods files, filters for text that begins with, ends with or does not contain something were saved in words LibreOffice doesn't know, and those it saved couldn't be changed in Ingot. The same for filters for cells that aren't blank.
- Moving or renaming a workbook or a note in Obsidian updates `cell:` values that would no longer find their workbook, as Obsidian does for links.
- Replace all no longer stops at an array formula or data table: it changes the rest and says how many cells it left. It also leaves cells a formula's results fill, instead of typing over them.
- A filter's list has only the values in rows the other columns' filters show, as Excel's does.
- The formula graph is much faster on tall sheets, and shows cells reached through sheet names with accents or in other scripts, a sheet's own names, and names made of other names.
- Undoing a sheet's new name changes the links in notes back. Renaming one updates Markdown links too, and leaves links shown as code alone.
- Moving across a sheet of more than 100 columns is much faster.
- Fixed: a merged cell lost its text, was drawn at the wrong size and couldn't be typed in when its first cell was scrolled far out of view or hidden.
- Fixed: Escape didn't let go of selected cells once the first of them was scrolled far out of view.
- Fixed: on phones and tablets, a second tap on a merged cell edited it only on its first cell.
- Fixed: long numbers could be cut off in a long sheet or .csv file that sets no column widths, on phones from six digits.

## 0.3.9

- Fixed: a formula on another sheet kept its old result when the cell it reads was deleted, or cells were cut and pasted over it. It shows #REF! now, and what reads it follows.
- Fixed: on a protected sheet, pasting a whole column took away merged cells, checks and notes in its locked cells, and pasting formats could unlock a cell.
- Fixed: refreshing or changing a pivot table with hundreds of items, some of them grouped by hand, could freeze Obsidian.
- Fixed: a format one item of a pivot table has could spread to the others after a slicer showed only that one.
- A chart's range follows its first or last cell when it's cut and pasted further along, as formulas do. Checked against Excel.
- .fods: fixed freezing rows or columns, which reset the file's other view settings.
- Fixed: Find stopped with more than about 100,000 matches on a sheet, and Replace could turn a picture in a cell into text.

## 0.3.8

- Fixed: changing one group of a pivot table's items cleared the filter on the groups, opened collapsed ones and undid their order. The others now stay as they were.
- Fixed: grouping items moved the values when they were listed between two column fields, and the groups' field could get the name of a column the data has already. Checked against Excel.
- Fixed: a pivot table's fields changed while its data had an item new to groups made by hand left the groups without it. Checked against Excel.
- Fixed: a new largest number that still fitted the last group (25 to 26 in "23-32") emptied that group at Refresh, and groups of numbers stopped following the data once whole numbers became decimals. Checked against Excel.
- Fixed: Refresh saved an item new to groups made by hand in a way Excel could call damaged when it had an unusual character, or was a number among text or text among numbers. Checked against Excel.
- Fixed: changing the groups of a pivot table could sort another field by the wrong group, and reset a filter whose picked group was replaced to (All).
- Fixed: a new item that a filter on groups left out stopped later changes to the pivot table, even after Refresh.
- Fixed: unusual characters in another workbook's data were shown and saved wrong when a pivot table on it was refreshed.
- Fixed: a filter picked by hand or slicers that leave nothing in a pivot table kept its old rows. It's emptied now, as in Excel, and fills again; when the item picked in its filter is gone from the data, Ingot says so.
- A pivot table whose filters leave nothing can have its fields changed, and a slicer on its own rows or columns can leave it nothing.
- Fixed: refreshing a pivot table on another workbook could list a blank twice in the file, or say a list with text has only numbers.
- Cutting the first or last cells of a range a formula reads, or pasting over them, moves the end of the range as Excel does: with A4 cut to A6, SUM(A1:A4) reads A1:A6. Checked against Excel.
- Fixed: cutting cells and pasting them over others left formulas and names that read the cells underneath reading the new ones. They show #REF! now, as in Excel.
- Fixed: moving a sheet past the other end of a run like Jan:Apr left formulas over the run wrong. The run now ends on the sheet beside it, as in Excel.
- Fixed: deleting the first row of a table lost its calculated columns' formula for new rows, and so could cutting a table to another sheet.
- Fixed: a rule or formula on a whole column written as A1:A1048576 lost its last rows when rows were inserted or deleted.
- Fixed: deleting the heading row of filtered cells left the filter behind and its rows hidden, deleting all the frozen rows left a freeze Excel could call damaged, and a data table whose input cell was deleted, cut to another sheet or pasted over kept its results instead of #REF!. Checked against Excel.
- Fixed: a data table cut and pasted whole became plain numbers. It's still a data table now, as in Excel.
- Fixed: links to a place in another workbook changed when a sheet here with the same name was renamed or cells were cut.
- Fixed: adding a sheet to a file that names parts it doesn't have could make one Excel won't open.
- Fixed: a filter on a pivot table that picked all its data had for a while was dropped when fields were changed, and a smaller number in the data could move a pick of the last group of numbers to another group, both with wrong totals.
- Fixed: a pivot table that shows items with no data could leave out one that a slicer or the data brought back.
- Pasted and filled cells bring their conditional formatting, data checks and links along, pasted ones their notes too, as in Excel. Cells pasted or filled over merged ones take them apart, and merged cells are filled as merged cells. Checked against Excel.
- **Resize Table…** fills calculated columns down into the new rows, an inserted row is as tall as the one above it, and merging cells whose first is empty keeps the first that isn't. Checked against Excel.
- Fixed: copying part of an old array formula ({=…}) pasted a formula with a different result.
- Fixed: a picture in a cell was lost when the cell was copied, filled or sorted, and so was the link of a sorted row that covers several cells.
- Fixed: changing a note reset its box and fonts.
- Fixed: a table heading with a line break lost it, or its formulas, when the table was made, resized or converted.
- Fixed: undoing a paste over a table's headings could leave one with a number after it.
- Fixed: filling very small numbers down gave zeros or rounded ones, and a blank cell typed over a formatted column could take the wrong format.
- Fixed: a new conditional format could damage a file whose rules have no priority.
- Fixed: a name that means "the cell to the left" and the like pointed elsewhere after rows or columns were inserted or deleted.
- Fixed: a rule or check comparing with the cell above read the wrong cell when it was copied to the first row, and rules pasted on another sheet could swap places.
- Fixed: merging cells replaced the note, link or conditional format of an empty first cell with those of the one kept.
- Fixed: a formula with a name that means "the cell to the left" and the like was worked out wrong. Each cell that uses it now gets its own.
- Conditional formats, drop-downs and checks that use such a name follow it too, and it can be one end of a range.
- Filling merged cells of several rows goes on with the series (1, 2, then 3), and **Ctrl+D** and **Ctrl+R** merge the cells they fill as the first ones are. Checked against Excel.
- Fixed: a rule or check comparing with the cell above, from the first row, only worked on its first cell, was damaged when part of it was cut or changed, and compared with another cell after rows were inserted or deleted.
- Fixed: **Ctrl+D** on a cell right under a merged one emptied it.
- Fixed: AGGREGATE over a name counted the hidden rows, errors or other totals it was told to leave out.
- Fixed: pasting or filling tens of thousands of cells could freeze Obsidian for a minute or more, most of all with formulas.
- Fixed: cutting a table's first row of data to another sheet left its calculated columns with a formula that new rows couldn't use.
- Pasting where there isn't room before the sheet's last row or column says so.
- Fixed: filling thousands of cells among filtered rows was slow when they had a conditional format or check.
- .ods: fixed a name like 0.2*Sheet1!$A$1 that was saved as a range on a sheet that isn't there, formulas that cross or join ranges given by names or functions, the $ of a whole row's address (.$2), and a check on a whole column that missed rows after some were inserted or deleted.
- .ods: a rule, check or name comparing with the cell above, from the first row, works in LibreOffice too, and names without a sheet mean the one they were made on.
- .ods: fixed a save nothing could open when a cell had a character from Word (its line break), formulas with F.DIST, F.INV, SKEW.P, ERROR.TYPE or two ranges at once that LibreOffice read as other ones, relative names that pointed to the wrong cell, words like FORMULA( changed inside quoted text, and merged cells lost in repeated rows. Checked against LibreOffice.
- **Group pivot items…** sends you to the pivot window for dates, which showed as plain numbers there.

## 0.3.7

- **Group pivot items…** in the cell menu groups items of a pivot table you pick (East and West as "Coast"), and renames, changes or ungroups groups, those made in Excel too. Refresh gives a new item a group by itself, as Excel does.
- Items, numbers and dates can be grouped, and calculated fields added, in pivot tables with slicers, timelines or groups made in Excel. Checked against Excel.
- Column fields of a pivot table can each have a layout of their own, and keep it when it's changed.
- A tabular pivot table with a calculated field keeps its fields' names as headings when Excel opens it.
- Pivot tables sorted by a value can be changed when some items have nothing to total, and so can those with an error's name in the file's language.
- Pivot tables whose data is in another workbook can have their fields changed, their items grouped or collapsed, and their slicers used, from the copy of the data Excel keeps in the file.
- Pivot tables can group numbers by range (10-19, 20-29…): **Grouped by** in the pivot window takes the size of a group and, if wanted, where the groups start and end. Refresh groups them again when the numbers go past the ends, as Excel does. Checked against Excel.
- Pivot tables in nearly every layout Excel has can now be changed, and refreshed with new items: values before fields with subtotals, blank rows or collapsed items; row fields with layouts of their own beside values in rows, blank rows or repeated labels; repeated labels beside blank rows or subtotals, and over columns; merged labels beside blank rows, repeated labels or collapsed items; hidden field headers; and the classic layout without a row field. Checked against Excel in more than 600 layouts.
- **Refresh pivot tables** also refreshes those whose data is in another workbook, when it's in the vault, and the copy of the data Excel keeps in the file. Checked against Excel.
- Pivot tables that another program wrote for Excel to lay out when it opens the file are laid out by **Refresh pivot tables**, and their fields can be changed. Checked against Excel.
- Dates in pivot tables can be grouped by several days at a time, like weeks, and start and end at days you type. **Refresh pivot tables** groups them again when the first or last date moves, as with numbers, in every pivot table that shares them. Checked against Excel.
- When a date in a grouped column is emptied, **Refresh pivot tables** puts it under "(blank)", and Excel keeps the groups when it next refreshes the file.
- Pivot tables with calculated items ("Coasts" = East + West) can be refreshed and have their fields changed, and **Add calculated item** in the pivot window makes one. They can be filtered by label or value too. Checked against Excel.
- Fixed: a value or top-10 filter on a pivot table's rows also took out the columns it left empty, and one on its columns the rows. Excel keeps those, and applies several such filters in the order they're listed.
- Pivot tables that show items with no data can have label and value filters too, in Refresh and when their fields change. Checked against Excel.
- Fixed: a pivot table whose filters leave nothing kept its old rows and columns at Refresh, and one with an item new to its data and a value or top-10 filter could be left as it was. Ingot empties the first as Excel does, and it fills again when its data is back. A filter that leaves nothing can be picked too, rather than being refused.
- Fixed: a calculated field in a pivot table was left empty where a row and a column have no data together. Excel works it out there too, and an error in its row totals goes into the totals under them.
- Fixed: "Difference from", "% of" and "% difference from" the previous or next item showed #N/A when that item had no row beside it. As in Excel, they go by the nearest one that has.
- Fixed: ranks in a pivot table skipped a number after a tie, and "% running total" was worked out from the wrong total for largest and smallest values and in pivot tables without subtotals.
- **Zoom…** is saved in the file, except on phones, where it's for the open tab only.
- Moving through a long sheet is faster and takes far less memory on computers with an older Obsidian installer, where it could crash Obsidian.
- Fixed: a collapsed item in a pivot table whose field has one subtotal of its own (its largest, say) showed that instead of its value's total, and subtotals of the innermost field's own were left out when Ingot laid the pivot table out.
- Large pivot tables change faster, and so do other edits of thousands of cells at once.

## 0.3.6

- Pivot tables with their values in rows, before other fields, or with no row field can be refreshed with new items and have their fields changed, and **Values go in** in the pivot window puts several values in columns or rows. Checked against Excel.
- Fixed: refreshing a pivot table with its values in rows could put a total on a heading line Excel leaves empty, or one value's grand total on another's, and `GETPIVOTDATA` could read that empty line.
- The fields of a pivot table with slicers, timelines or a chart's own formats can be changed: the slicers and timelines go on filtering it, and the chart keeps its items' formats.
- The fields of a pivot table with groups of numbers, of items picked by hand, of several days or with their own start or end can be changed. The groups stay as Excel made them.
- Fixed: refreshing a pivot table put a new item in A to Z order where Excel puts it last, unless the field is sorted.
- Fixed: a pivot table's filter that hides only the blank kept new items out after the blanks were gone from its data. Excel clears it.
- Pivot tables with subtotals of a field's own (averages, counts and the rest), items with no data shown, a sort by one item's values, fields with different layouts, or merged labels can be refreshed with new items and have their fields changed. Checked against Excel.
- Cell formats and conditional formatting kept with a pivot table go where its items go when it's refreshed or its fields change.
- A slicer or timeline shows the items that are new when its pivot table is refreshed.
- Fixed: refreshing a pivot table gave wrong numbers when a field no longer in it still had a filter and no slicer. Excel ignores that filter.

## 0.3.5

- **Duplicate** copies a sheet with a timeline, and the copy's timeline filters its own pivot table.
- Charts, pictures, shapes, slicers and timelines in frozen rows or columns can be picked, moved, resized and changed there while the sheet is scrolled.
- Fixed: a chart, picture or shape dragged down many rows landed further than where it was dropped.
- Pivot tables with collapsed items in tabular form, in columns with several values or beside blank rows, with blank rows after several fields' items, or with labels repeated beside subtotals in tabular form can be refreshed with new items and have their fields changed. Checked against Excel.

## 0.3.4

- Small code cleanup for Obsidian's plugin review. Nothing changes in how Ingot works.

## 0.3.3

- Pivot tables can group dates by year, quarter, month or day: a date column's groups are fields to pick ("Date (years)"), saved as Excel saves them. The fields of a pivot table with dates grouped in Excel can be changed too.
- Pivot tables can show only the top or bottom items, or those picked by a value or a label, and can have calculated fields (`=(Amount-Cost)/Amount`). Their items can be collapsed and expanded from the cell menu, and the fields of pivot tables that have any of these can be changed.
- Pivot tables can be sorted by a value's totals or by label (**Sorted by** in the pivot window), and the fields of those sorted by a value, with cell formats kept with them, or in Excel's classic layout can be changed.
- Refreshing a pivot table with dates grouped by year adds the years that are new, as Excel does.
- **Insert timeline** adds a timeline for a pivot table's dates, by year, quarter, month or day; timelines scroll when their periods don't all fit, and dragging across them picks a span.
- **Insert text box** and **Insert shape** add text boxes, rectangles, ellipses, lines and arrows.
- **Edit shape** changes the text, fill and outline of text boxes, shapes, lines and arrows, Excel's own and those in groups included, and **Slicer settings** changes a slicer's caption, columns, button height and style. Slicers are drawn in their style's colours.
- Sheets open at the zoom they were saved with, and **Zoom…** in the cell menu changes it while the file is open.
- Sheets with their headings turned off show without them; **Show headings** and **Hide headings** in the cell menu save the choice as Excel does.
- Fixed: Obsidian's button colour covered a slicer's buttons, hiding their text.
- Fixed: on a phone or tablet, dragging a picked chart, picture or shape, a column's edge or the fill handle could swipe Obsidian's sidebar open.
- Fixed: a shape's text that takes its colour from the shape's style was drawn black.
- Fixed: perfectly horizontal or vertical lines and arrows weren't drawn.
- EUROCONVERT and DBCS (JIS) are worked out.
- Fixed: `GROUPBY` and `PIVOTBY` over whole columns (`A:A`) read only the first rows.

## 0.3.2

- In `.ods` files, data validation and conditional formatting can be added, changed and removed and follow cut cells, pictures can be inserted, pictures and charts can be moved, resized and deleted, and sheets can be duplicated.
- Fixed: in `.ods` files, hiding a row or column with its own size didn't hide it or lost the size, deleting the row or column a picture or chart starts in deleted it, deleting the first row of a rule's or check's cells broke its formula, inserting a column could narrow its neighbours, and renaming or moving sheets could miss sparklines and scenarios.
- Fixed: GETPIVOTDATA found an empty heading instead of a total when the pivot table shows its values as the outer row field.
- Renaming a sheet now updates calls to a LAMBDA name kept on it ('My Sheet'!Twice(3)).
- Deleting a sheet keeps its names that formulas still use for the whole workbook, as Excel does, instead of turning them into #REF!, and Ingot works out formulas that use them. Hyperlinks to the deleted sheet stay as they were, as in Excel.
- Ingot now works out formulas that use a name kept on a sheet (Data!Rate, or Rate on Data's own cells), a name that's a number or a sum rather than cells (Tax = 0.07), or a name kept on one sheet that shares its name with the workbook's, instead of showing the value Excel last saved.
- In a workbook that counts dates from 1904 (some made on a Mac), formulas with dates now give what Excel gives, instead of dates four years off: date functions, TEXT, VALUE and criteria like ">=1/1/2024".
- Conditional formatting's formulas now use names kept on their sheet, and 1904 dates, as cell formulas do.
- Typing reads more as Excel does: dates with a month's name or without a year (`Jan 5`, `5-Jan-26`, `January 5, 2026`, `1/2`), fractions (`1 1/2`) and negatives in brackets (`(100)`).
- Conditional formatting can add and edit icon sets, "a date occurring" rules (like last week), and colour scales and data bars that start or end at a number, percent, percentile or formula of your own.
- Charts: scatter charts can be made and changed, column, bar, line and area charts can be stacked or stacked to 100%, combo charts with a second axis and stock charts can be made, every kind of trendline can be added, and two or more columns of labels show a level each, as in Excel.
- Refreshing a pivot table adds rows and columns for new items and takes out those that are gone, as Excel does, and a slicer on a row or column field filters it. A pivot table that would grow over other cells is left as it was, saying which cell.
- Pivot tables can be made and changed in outline and tabular form, with grand totals and subtotals on or off, and values as a % of a total, a difference, a running total or a rank. Those with blank rows, repeated labels, renamed or hidden items, or a table or name as their source can have their fields changed.
- Fixed: a pivot table with dates or blanks in its rows or columns couldn't be refreshed or changed from the cell menu.
- Pivot tables: a pivot table's fields can be changed (**Change pivot table fields** in the cell menu), a new one can have more than one column field, and values can be summarised by all of Excel's functions (product, count numbers, standard deviation and variance too).
- Cells can be inserted or deleted with the rest shifting down, right, up or left, as in Excel (in `.xlsx` files): formulas, formatting rules, notes and pictures move with them as Excel moves them. Cells across a whole table add or delete table rows or columns.
- Changing a pivot table's fields keeps its values' number formats, renamed fields, its own headings, banded rows and columns and Excel 2010's options for it.
- **Print…** (in the file's menu or the command palette, on a computer) prints the selection, the print area or the sheet with its formatting, charts and pictures, using the sheet's page setup (paper, orientation, margins, scale, fit to pages, gridlines, headings, centring, title rows and columns, page breaks and page order, headers and footers with their pictures), each range of a print area on its own pages, and the print window can save it as a PDF.
- Formulas, numbers and dates can be typed and shown as Excel does in the UK, Germany, France, Italy or Spain (`=SUMME(1,5;2)`, `25.12.2026`): choose in Ingot's settings. The rules, validation and names dialogs follow it too. Files are saved the same way whichever you choose.
- Slicers can be deleted: like Excel, Ingot also removes the slicer's settings once no other slicer uses them, and the pivot table stays filtered as the slicer left it.
- Fixed: inserting or deleting rows, columns, cells or sheets left totals at their old values until Excel opened the file; they're now worked out at once.
- Fixed: sorting part of a table moved only the selected cells and split its rows; the whole table is now sorted, as in Excel.
- Fixed: a pivot table's totals ignored errors in its data; they now show the error, as in Excel.
- Fixed: with a filter on, deleting, clearing, copying, filling and formatting also reached the rows it hid; they now leave them alone, as in Excel.
- Fixed: a change from Sync or another app that landed while Ingot was saving could be overwritten; Ingot now saves on top of it.
- Cutting and pasting cells moves what refers to them (formulas, names, charts, rules), and their notes, links and validation, as in Excel.
- Fixed: numbers too wide for their cell printed cut off; they print as ####, long text runs over empty cells, and chart sheets can be printed.
- Fixed: in `.ods` files, a number formatted as TRUE or FALSE lost its value, and newer functions in `.xls` and `.xlsb` files showed #NAME? in Excel after converting.
- The fill handle continues months, years, times, quarters and long numbers as Excel does, and counts down when dragged up or left.
- Fixed: a file with a calculation chain could need repair in Excel after a sheet with formulas was deleted, or formulas were merged away.
- Rows inserted in a table get its calculated columns' formulas, and linked cells, text boxes, scenarios and formatting scales follow inserted and deleted rows and renamed sheets.
- Fixed: changing or clearing part of a formatting rule's or validation's cells could leave its formula reading the wrong cells.
- Dropdowns can take their list from whole columns, table columns and INDIRECT, picking an item saves the cell's exact value, and dates and times are checked as they're typed.
- In German, French, Italian, Spanish or UK English, amounts with a currency, brackets or a percent sign, and dates with dashes or month names, are read as typed, and Find searches formulas as they're shown.
- Changing a pivot table's fields keeps its options and the order you gave its items, and changing a chart's kind keeps its colours, labels and axis settings.
- Cutting cells takes their merged cells along, and to another sheet their comment threads and sparklines too. Cut cells no longer leave their formatting behind, and copying merged cells pastes them merged, as in Excel.
- Typing right under a table, or beside it, adds a row or column to it as in Excel: its column formulas fill in, and formulas, names, charts and rules that read the whole column take in the new row.
- Dropdowns whose list a formula works out (OFFSET, INDEX, INDIRECT, IF, CHOOSE) show their arrow, and those and limits that are formulas are checked as you type.
- Printing: long text goes on to the next page instead of being cut off at the page's edge, and cells set to Shrink to fit are shrunk.
- The fill handle goes by what's beside a lone number, as Excel does.
- A table's blank headings are named from Column1 on, as in Excel.
- Fixed: a photo taken with the phone or camera turned went in squashed or on its side, and pictures turned or mirrored in Excel were shown and printed unturned.
- Fixed: a picture placed past the cells in use wasn't shown.
- Fixed: changing a pivot table's fields cleared cells beside its filters.
- Fixed: pivot tables mixed up long numbers that differ only in their last digits (order numbers, say), and Refresh missed small changes to large totals.
- Fixed: Refresh emptied a pivot table's row for a date with a fraction of a second, like a pasted NOW().
- Fixed: a new pivot table made from a table with a totals row counted the totals too.
- Fixed: a difference from the previous or next item showed #N/A when the item beside it was no longer in the data.
- Fixed: Refresh left out new items when a pivot table's filter is set to include them.
- Fixed: two columns whose headings differ only by a space were read as one in pivot tables.
- Fixed: pivot tables counted rows twice when they had both empty cells and cells with empty text, Count left out cells with empty text, and an error was mixed up with text that reads the same.
- Pivot charts follow their pivot table after a refresh, a slicer or timeline pick, or a change of fields. Ingot says so when it has to leave one as it was.
- Fixed: slicers and timelines could change pivot tables on a protected sheet.
- Fixed: a pivot table made or changed in a Strict Open XML workbook was saved in the ordinary form.
- Fixed: shifting cells left or right under a filtered list changed or dropped its filter.
- In a cell formatted as a fraction, `1/2` is a half, as in Excel.
- A validation's formula that uses ROW() or COLUMN() goes by the cell being checked.
- Fixed: in `.ods` files, deleting a sheet could delete another sheet's dropdowns, inserted rows or columns could leave a dropdown reading the wrong cells, and deleting a chart's column was refused or doubled another chart.
- Fixed: when a whole column or row has a fill, borders or another format, its empty cells now show it.
- Fixed: in `.xls` and `.xlsb` files, a formula that reads another workbook could show an error or read one of the workbook's own sheets. Converted, it now keeps its last value.
- Fixed: links to a sheet with & or an apostrophe in its name didn't work in some files.
- A formula that fills several cells (SORT, FILTER, UNIQUE, SEQUENCE, GROUPBY) shows all its results as soon as it's typed, and they grow, shrink or show #SPILL! as in Excel. Before, only the first showed until Excel opened the file.
- What you were typing when Obsidian was force-quit is offered back when you open the file again.
- Custom checks (data validation by a formula) are checked as you type.
- Conditional formatting can add and change icons of your own choosing, the stars, triangles and boxes icons, rules above or below a number of standard deviations, and rules that read another sheet.
- Formatting a whole column or row covers all of it, so cells filled in later have it too.
- Cells set to Shrink to fit are made smaller on screen too.
- BAHTTEXT is calculated.
- Cutting a whole table moves the table, inserted rows and columns look like the ones before them, whole columns and rows pasted replace what was there, and a table grows when you fill cells down under it, as in Excel.
- An error value typed, copied, sorted or filled (#N/A) stays an error rather than text.
- Comments that @mention someone can be edited; the mentions stay on their names.
- Array formulas can be copied, and cleared or typed over all at once.
- SUBTOTAL(9) and the like leave out rows a filter hides, and count those hidden by hand.
- Links in notes to `.ods` and the other files Ingot opens follow renamed sheets.
- In a `.csv`, fields you didn't change keep the quotes and capitals they had.
- Printing: a chart or picture over a page's edge carries on to the next page, and one whose first row is hidden, or that starts outside the print area, is printed.
- Fixed: a tall chart or picture under the data could be cut off in print, and blank rows printed too thin.
- Chart sheets print with their own paper, margins, headers and footers, and can be duplicated.
- Rows, columns or cells that hold a whole table can be deleted, and the table goes with them.
- Cells can be merged over the first cell of a formula Excel fills down.
- Fixed: a sheet whose cells don't say where they are (as some programs write them) could be saved with cells out of place.
- Fixed: cells could be merged on a protected sheet.
- Fixed: a formula with XNPV and only two arguments stopped the whole workbook from recalculating.
- Duplicating a sheet copies its slicers, which filter the copy. Turning a table into a range, or deleting a column a slicer filters, removes the slicer, as in Excel.
- Sheets whose gridlines or zeros are turned off in Excel show without them.
- Fixed: Excel repaired some workbooks converted from `.xls` or `.xlsb`: ones whose author's name had a space around it, with references to deleted sheets, a print area for the whole workbook, very wide columns, a sheet called S2 or 2024, or names with spaces or that read as cells.
- Fixed: some damaged `.xls` and `.xlsb` files could freeze Obsidian.
- Fixed: converting an `.xls` or `.xlsb` file lost its frozen panes, page setup, headers and footers, page breaks, tab colours and formatting on part of a cell's text, and an `.xls` file's links on empty cells.
- **Print…** and **Convert to .xlsx** follow an `.ods` file's page setup: paper, margins, scale, headers and footers, print ranges, repeated rows and columns, and page breaks.
- In `.ods` files, formatting on part of a cell's text is shown, and stays when the cell is moved or copied. Resizing a row or column keeps its page break.
- Fixed: a conditional formatting rule couldn't be added to a workbook with no styles in it, as some programs write them.
- Fixed: after picking dates on a timeline, Excel could open the file with the dates picked but its pivot table unfiltered.

## 0.3.1

- Fixed: sorting with a filter on moved rows the filter hid into view; hidden rows now stay where they are, as in Excel.
- Fixed: deleting the first row or column of a conditional format's or data validation's cells broke its formula (#REF!); it now follows the cells, as in Excel.
- Fixed: a data validation's title over 32 characters or message over 255 made Excel repair the file; they're now kept to Excel's limits.
- Fixed: renaming or deleting a sheet now updates formulas that use a name kept on that sheet (Data!Rate).
- UTF-16 `.csv` and `.tsv` files (Excel's "Unicode Text") open and save in UTF-16.
- Fixed: GETPIVOTDATA found an empty cell instead of an item's subtotal when the pivot table shows subtotals at the bottom.
- Fixed: a newer chart's title could show its old text after an edit, and a classic chart's title taken from a cell showed blank in Edit chart.
- Changing the kind of a chart grouped with shapes is refused (it lost its size); change it in Excel.
- Typing with AltGr (Windows) or Option (Mac), such as @, € or [, now starts editing a cell.
- Cells pasted from Excel as Text stay text ("007" stays 007).
- Moving cells to another sheet undoes in one step, and Mod+D or Mod+R on one row or column fills it from the one above or to the left, as in Excel.
- Saving a filter keeps the buttons Excel hid on other columns.
- Fixed: a failed read of a file still being written could replace a sheet that had already loaded with an error.
- THIRD-PARTY-NOTICES.md now includes ECharts-GL and ClayGL, which draw 3-D charts.

## 0.3.0

- Pictures and charts can be moved, resized and deleted by dragging them or with Delete, and **Insert picture** in the cell menu puts a picture from the vault at the selected cell, as Excel keeps them.
- **Update links** in the cell menu and the command palette reads linked workbooks again from the vault, and Ingot says when a linked file has changed.
- **Insert pivot table** takes several row fields, a column field, several values and filter fields. Refreshing works out pivot tables with calculated fields and value or top 10 filters too.
- Sheets with tables or pivot tables can be deleted; formulas that read them show #REF!, as in Excel.
- **Duplicate** in a tab's menu copies a sheet of an `.xlsx` file with its tables, charts, pivot tables, notes, comments, rules and names, as Excel's Move or Copy does (not yet a sheet with slicers or timelines).
- **Manage rules** in the cell menu lists a sheet's conditional formatting rules, each to edit, delete or apply to other cells. **Design** (a table's name) in the cell menu resizes the table and changes its totals row, banding and style.
- **New comment** starts a threaded comment Excel shows in its Comments pane; **New note** is the old kind.
- **Insert sparklines** makes line, column and win/loss sparklines, with their points, colours, line width and axis limits; **Edit sparklines** changes a group's data and look, and they can be cleared one by one or by group.
- **Insert slicer** adds slicers for a table's columns, or for a pivot table's fields.
- Timelines can be deleted, which clears the dates they picked.
- A chart grouped with shapes is drawn in its own place in the group, and can be moved, resized or deleted alone. A chart whose cells aren't one block can be given new cells.
- Fixed: in `.ods` files, rows and columns could be inserted or deleted through a pivot table on a sheet with a space in its name, conditional formatting didn't show on a sheet with a dot in its name, and a chart whose cells were all deleted disappeared.
- Fixed: an array formula (Ctrl+Shift+Enter) could update only some of its cells, or none, when its result was a different size from its range. The whole range now updates, as in Excel.
- Fixed: duplicating a sheet could give its table a name Excel doesn't allow, like Tax3, which is also a cell. It's now Tax_3.
- Fixed: a cell whose whole text had its own font (all of it bold and red, say) didn't show it, and lost it when moved or copied.
- Fixed: changing a whole cell's font, size, colour, bold, italic, underline or strikethrough left words with their own look as they were. They now change too, as in Excel, also when you paste only formats.
- Fixed: charts drew areas over columns, and didn't show data labels on lines and areas without markers.
- Fixed: changing a chart to one of Excel's newer kinds could leave a file from some apps for Excel to repair.
- Fixed: a right-to-left sparkline coloured its first and last points the wrong way round.
- Turning a filtered table into a range, or deleting a column with a filter, shows the rows the filter hid.
- Fixed: sparklines drew cells in hidden rows and columns, which Excel leaves out, and a slicer could read the wrong column of a table whose columns had been moved.
- Each shape of a treemap or sunburst can have its own colour. On a map chart, the legend, data labels, map labels and colour scale can change.
- In `.ods` files: a password can be set, changed or removed, kept as LibreOffice 24.2 and later keep it; existing charts can change; filters by colour and by date groups save; and rows and columns can be inserted or deleted in files with scenarios, consolidation, label ranges, sparklines, detective arrows or links to other files.
- Filters by a date period (today, this week, last month, a quarter and the rest), by cell or font colour, and by icon, as in Excel; a column Excel filtered one of these ways no longer stops the others from changing.
- TODAY() and NOW() are saved as of the save, with the file's save time, so the next opening shows the right day; RAND() and RANDBETWEEN() draw new numbers when a file opens, as in Excel.
- Replace keeps the looks of text with several looks in one cell.
- Formulas LibreOffice saved with its own names for Excel's add-in functions (such as `com.sun.star.sheet.addin.Analysis.getEomonth`) are worked out as Excel's (EOMONTH), instead of keeping the value last saved.
- Protect sheet, in a tab's menu and the cell menu, with an optional password kept as Excel 2010 and later keep it (or as LibreOffice does, in an `.ods` file).
- Tab color in a tab's menu: Excel's standard colours or any other, shown along the tab.
- Insert link, Edit link and Remove link in the cell menu: a web page, an email address, a file or a cell in the workbook.
- Paste special in the cell menu: values, formulas or formats only, or transposed.
- Ctrl+arrow (Cmd+arrow on a Mac) jumps to the edge of the data, and Ctrl+Shift+arrow selects up to there, as in Excel.
- Double-clicking the fill handle fills down as far as the column beside the selection goes, as in Excel.
- In `.ods` files: tab colours, links, grouped rows and columns, names and top or bottom filters, read and saved as LibreOffice keeps them.
- A hidden column in an `.ods` file keeps its width, so it comes back at its own size when shown again.
- Custom number formats and colours: Number format, Text colour and Fill colour in the cell menu each have Custom…, with a preview of the cell as the format shows it.
- Vertical alignment, text direction (angled, up, down, stacked) and indent in the cell menu, saved as Excel and LibreOffice save them, `.ods` files included.
- Text with several looks in one cell (a bold word, a red one, a superscript) shows as Excel shows it.
- Find and replace has Match case, Match entire cell contents and This sheet only, and takes Excel's wildcards (* ? and ~).
- Custom sort… in the cell menu sorts by several columns, each A to Z or Z to A, with or without headings, as Excel's Sort does.
- Filter buttons can also filter by a condition (equals, greater than, begins with, contains and the rest, one or two joined by And or Or), the top or bottom items or percent, or above or below average. Filters Excel set by date groups now work out too.
- Insert chart in the cell menu: a column, bar, line, area, pie or doughnut chart of the cells picked (or of the block around the one picked), placed beside them, which Excel opens and changes like its own.
- Shapes, text boxes, lines and arrows, and groups of them, are drawn where Excel places them, with their fill, outline and text.
- Sparklines (line, column and win/loss) are drawn in their cells, with Excel's markers and colours, and redraw as their cells change.
- Slicers are drawn with their buttons, the picked ones shaded, for pivot tables and tables, and timelines with their periods. Clicking a slicer filters its table or pivot table, and clicking a timeline's period filters its pivot tables to those dates, as in Excel.
- Refresh pivot tables in the cell menu works each pivot table out again from the cells it reads (sums, counts, averages and the rest, with its filters, hidden items and grouped dates or numbers), as Excel's Refresh does, keeping its layout.
- The chart pencil changes the kind of any chart, Excel's newer kinds (waterfall, funnel, histogram, Pareto, box and whisker, treemap, sunburst) included, to and from each other and the classic kinds. Insert chart offers them too.
- Convert to .xlsx keeps the charts and pictures of an `.xlsb` as they are, and those of an `.xls` too: its charts' kinds, series, titles, legends and series colours, and its pictures where the file puts them.
- Trendlines show their equation and R² when Excel's chart says to.
- Pasting cells from Excel, Google Sheets, LibreOffice or a web page keeps their bold, italics, underline, fonts, sizes, colours, fills, alignment, borders, number formats and merged cells.
- The fill handle: drag the square on a selection's corner to fill down, up, left or right, with Excel's series, dates, numbered text, day and month names, and formulas.
- Undo goes back up to 100 steps, as in Excel (fewer for very large workbooks).
- main.js is 4.1 MB instead of 5.4 MB (the formula engine is stored compressed), so Obsidian Sync's Standard plan syncs it.
- Filter buttons: Add filters and Remove filters in the cell menu, and the buttons on a filter's or table's headings sort by that column or pick the values to show, saved so Excel shows the same filter.
- Fixed: rows hidden or shown by a change elsewhere (a filter, Hide) now redraw at once.
- Merge cells, Merge and center, and Unmerge cells in the cell menu. As in Excel, merging keeps the top-left cell's contents (it asks first when others have some) and refuses tables and array formulas.
- Sort A to Z and Sort Z to A in the cell menu, by the active cell's column, with Excel's order and its guess at headings. Formulas, formats, notes and links move with their rows.
- Sheets can be added (the **+** after the tabs), renamed, moved, hidden, unhidden and deleted from a tab's menu, or renamed by double-clicking the tab. References to a renamed sheet follow it everywhere in the file, and links to it in your notes are updated; references to a deleted sheet show #REF!, as in Excel. Undo brings a change back.
- Fixed: after a sheet was hidden, or another sheet shown, the tabs could stay as they were.
- In an `.ods` file where LibreOffice is recording changes, your edits are recorded too, as LibreOffice records them, so they show in its Manage Changes and can be accepted or rejected there. Inserting and deleting rows and columns now works in such a file and is recorded the same way.
- Formulas that link to other workbooks ([1]Sheet1!A1, and their names) recalculate from the values Excel kept of those workbooks, as Excel does until you update the links.
- GETPIVOTDATA recalculates, from the values its pivot table shows.
- Formulas that use Excel tables (Table1[Sales], [@Qty], Table1[#Totals]) recalculate; before, they kept the value Excel saved.
- Formulas whose results fill several cells (FILTER, UNIQUE, SORT, old Ctrl+Shift+Enter arrays) recalculate all of those cells.
- SUBTOTAL(9) and the like skip rows a filter hid, as in Excel, and still count rows hidden by hand.
- AGGREGATE leaves out what its options say, as in Excel: other SUBTOTAL and AGGREGATE cells in its range, hidden rows, and errors (PRODUCT included).
- 3-D references like =SUM(Jan:Dec!B5) recalculate, adding the same cells on every sheet from Jan to Dec.
- A circular reference keeps the value Excel saved, as Excel shows it, instead of an error.
- In a `.csv`, freezing panes and resizing rows and columns work while it's open, as in Excel; a `.csv` can't save them.
- Old formulas that use a range where one value goes (=B:B, =A1:A9*2) take the cell in their own row or column, as Excel does, instead of an error.
- The pencil on Excel's newer charts (treemap, sunburst, waterfall, funnel, histogram, box and whisker) changes the cells they draw from and their look (colours, data labels, legend, value axis and axis titles), as well as the title.
- The pencil on scatter, bubble, radar, stock, 3-D and combined charts changes the cells they draw from, and their kind, as well as their title and colours.
- Refresh pivot tables works out "Show values as" cells too (% of total, of a row, column or parent, difference from, % difference, running total, rank and index), as Excel shows them.
- In an `.ods` file, sheets can be added, renamed, moved, hidden and deleted, with what refers to them following as in LibreOffice, and formulas over several sheets (=SUM(Jan:Dec!B5)), number formats with three or four sections, conditions, thousands, fractions or digits shown as spaces, and cells' locking are saved.
- Notes, and adding or changing charts, work in workbooks saved as Strict Open XML, which Excel opens without repair.
- GROUPBY, PIVOTBY, TRIMRANGE and trim references (A1:.A50) work out their cells, with Excel's totals and headings, and new formulas whose results fill several cells are saved so Excel treats them as its own (no @ added).
- TODAY and NOW show the current date and time when a workbook opens, as in Excel (not yet in a workbook that counts dates from 1904, as old Mac files do).
- Text with several looks in one cell keeps them through sort, fill, paste and moving cells.
- Group rows and Group columns in the cell menu, with the buttons to collapse and expand them, as Excel's outline.
- Define name… and Names… in the cell menu add, change, rename and delete names (a renamed one follows into every formula that uses it). Data validation… sets a list, whole number, decimal, date, time, text length or custom rule on the cells picked; Conditional formatting… adds a highlight, top or bottom, above or below average, duplicate, blank or error rule, colour scale or data bar; Clear formatting rules takes them off.
- Format as table makes the cells picked an Excel table, which can be renamed (formulas using its name follow) or converted back to a range.
- Insert pivot table… makes a pivot table of the cells picked on a new sheet: a row field and one or more values, or one value with a column field (sum, count, average, max or min), laid out as Excel lays it out.
- GROUPBY and PIVOTBY results act as Excel's do: typed over or blocked by other cells they show #SPILL!, a new one typed in works out, and large ones take moments, not minutes. Functions given by name to BYROW, MAP, SCAN and REDUCE, and formulas whose results fill several cells, are saved so Excel reads them as its own.
- In an `.ods` file, merging and unmerging cells, filters (adding, changing and removing them, read from LibreOffice's AutoFilter too) and inserting a column, bar, line, area, pie or doughnut chart are saved as LibreOffice saves them.

## 0.2.0

- Draws Excel charts over the grid where the file places them, and redraws them as you edit the cells they read. Bar, column, line, area, pie, doughnut, scatter, bubble, radar, stock, surface, waterfall, funnel, histogram, Pareto, treemap, sunburst and box and whisker charts are drawn, and a chart sheet shows in its own tab. 3-D charts are drawn in 3-D, turned as Excel shows them (flat on a device without WebGL), and map charts are drawn from the region outlines Excel saves with them. Ingot keeps charts in the file, and inserting or deleting rows or columns moves the cells they read, as in Excel.
- Edit a chart from the pencil on it: its title, its kind (column, bar, line, area, pie or doughnut), the cells it draws from, its series or slice colours, data labels, legend, and its axes' titles, minimum and maximum. Everything else about the chart is kept, and Undo puts it back.
- Opens password-protected workbooks: type the password once, and Ingot keeps the workbook unlocked until Obsidian closes and saves your changes with the same password. Workbooks that are only protected from changes open without asking. Password-protected `.xls` workbooks open too.
- Set password, from a workbook's file menu, gives it a password or changes or removes the one it has. Excel and LibreOffice ask for it to open the workbook.
- Inserting or deleting columns of a table that a slicer or query uses now works, and so does inserting or deleting columns a pivot table reads: as in Excel, the pivot table picks them up when it's refreshed.
- Inserting or deleting rows or columns through a formula's spilled results now works, as in Excel: the spill grows or shrinks, and Excel fills it afresh. Old Ctrl+Shift+Enter array formulas still can't be cut through, as in Excel.
- Opens and edits `.ods` files (LibreOffice, Google Sheets): values, formulas, formatting, column widths, row heights, frozen rows and columns, comments, and inserted or deleted rows and columns are saved into the file, and everything else in it is kept. Inserting or deleting moves formulas, merged cells, named ranges, validations, conditional formats, filters, charts and pivot tables with the cells. Deleting every cell of a named range leaves it `#REF!`, and deleting a filtered column drops just that column's filter, as in Excel. A protected sheet's locked cells stay locked.
- Shows old `.xls` workbooks (Excel 97-2003) with their formulas, number formats, fonts, colours, borders, merged cells, comments and names. Convert to .xlsx saves a copy to edit.
- Merged cells show as one cell, and hidden rows and columns stay hidden. Hide and Unhide rows or columns from the cell menu.
- Conditional formatting shows as in Excel: highlight rules, top and bottom, above average, duplicates, dates, colour scales, data bars and icon sets. A cell with a dropdown list (Data Validation) shows an arrow when selected, to pick from its choices.
- Pictures show over the cells where Excel puts them, and a cell's link opens with Ctrl-click (Cmd-click on a Mac).
- Undo and redo buttons on phones and tablets.
- AGGREGATE now calculates, and SUBTOTAL(101-111) and AGGREGATE's options that skip hidden rows leave them out, as in Excel. Hiding or showing rows works them out again.
- What-if data tables (Data > What-If Analysis > Data Table in Excel) are worked out again when the cells they depend on change, as in Excel.
- Shows `.xlsb` workbooks (Excel binary) with their fonts, fills, borders and alignment, flat OpenDocument (`.fods`) files, which also save, and Excel templates (`.xltx`, `.xltm`).
- `.xls` workbooks show their conditional formats, and keep their dropdown lists when converted to `.xlsx`.
- `.ods` files show their pictures and charts, and password-protected `.ods` files open once you type the password and save with it.
- Unprotect sheet, from the cell menu, takes a sheet's protection off, asking for its password if it has one.
- Sheets with hundreds or thousands of columns open quickly: only the columns on screen are drawn.
- A `.csv` file saved in an old Windows encoding switches to UTF-8 when you type a character that encoding can't hold, so nothing you type is lost.
- Fixes a password-protected workbook with a damaged integrity check opening with wrong contents instead of being refused as damaged.
- Tells you when a file named `.xlsx` is really an old `.xls` workbook (rename it to `.xls` to see it), or when a password-protected workbook is damaged, instead of failing to read it.
- Fixes rows scrolled under frozen rows showing through the frozen rows' lines on phones and tablets (iPhone, iPad, Android).
- A chart in frozen rows or columns stays put with them as you scroll, as in Excel: the part of it in the frozen rows stays, and the rest scrolls with the sheet.
- Fixes a link to a cell past a sheet's data (like `#Sheet!P30`) not opening at that cell.
- Fixes long sheets lagging when scrolled on phones and tablets.
- Fixes a name defined for one sheet being used on another when a chart sheet comes before it in the workbook.

## 0.1.1

- Removes old-browser code from a bundled library (JSZip) that Obsidian's plugin review flags.

## 0.1.0

First release.

- Open and edit `.xlsx` files, cell links, live cell values, tables in notes, linked cells panel.
- Reply to, edit, resolve and delete threaded comments from Excel 365.
- Columns inserted or deleted inside a table add or remove table columns, as in Excel. Formulas that read a deleted column by name show #REF!.
- Select ranges with the mouse or Shift+arrows, with the sum, average and count of what's selected.
- Copy, cut and paste, within Ingot (formulas move along) and with other spreadsheet apps. Pasting a range into a note makes a table.
- Fill down and fill right.
- Insert and delete rows and columns, with every formula, name, merge, conditional format, validation, table, comment, picture and chart range following.
- Frozen rows and columns, and Freeze / Unfreeze from the cell menu.
- Find and replace across sheets.
- Redo.
- Cell formats show as in Excel: bold, italic, underline, strikethrough, text and fill colours, alignment and wrapped text.
- Format cells: from the format button, the cell menu, or Mod+B, Mod+I and Mod+U. Number formats, with more and fewer decimals.
- Column widths from the file; drag a column letter's edge to resize it, or double-click the edge to fit the contents.
- Borders and font sizes show as in Excel, and can be set from the format menu (all, outside, thick, bottom, double bottom and more).
- Row heights from the file; drag a row number's edge to resize the row, or double-click the edge to fit the contents again.
- Open and edit `.csv` and `.tsv` files. Saves keep the file's delimiter, line endings, encoding and number text. Convert to .xlsx saves a copy that can keep formatting.
- Sheets of any length: only the rows on screen are drawn.
- Formula graph.
- Open and edit `.xlsm` files; their macros are kept and never run.
- Fonts: shown as in the file, and set from the format menu.
- Diagonal borders: shown, and set from the format menu.
- Comments: shown with a red corner and above the grid, and added, edited and deleted from the cell menu. Threaded comments show with their replies.
- Protected sheets: locked cells, and anything else the sheet's protection doesn't allow, can't be changed, as in Excel.
- Rows and columns can be inserted and deleted on a sheet with a pivot table, as long as the change doesn't cut through it; the pivot table moves along.
- Formulas typed in Ingot are saved the way Excel stores them, so newer functions (NORM.DIST, LET, LAMBDA and others), `@` and spilled ranges (`A1#`) work in Excel too. Formulas using `@` and `A1#` from Excel files calculate.
- Inserting rows or columns on a sheet whose last rows or columns are only formatted drops those empty cells off the end, as in Excel.
