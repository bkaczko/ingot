# Changelog

## Unreleased

- Draws Excel charts over the grid where the file places them, and redraws them as you edit the cells they read. Bar, column, line, area, pie, doughnut, scatter, bubble, radar, stock, waterfall and funnel charts are drawn; others show what they are. Charts are only drawn: they're changed in Excel, and saved as they were.
- Fixes rows scrolled under frozen rows showing through the frozen rows' lines on phones and tablets (iPhone, iPad, Android).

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
