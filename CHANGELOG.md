# Changelog

## Unreleased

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
