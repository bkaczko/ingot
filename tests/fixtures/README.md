# Test files

The files named `poi-*.xls` are from the test data of Apache POI (https://poi.apache.org), under the Apache License 2.0.
Each name ends with the workbook's password: `poi-xor-abc.xls` uses Excel's XOR obfuscation, `poi-rc4-password.xls`
RC4 and `poi-cryptoapi-freedom.xls` RC4 CryptoAPI. `poi-excel95-no-password.xls` is an Excel 95 workbook
encrypted with Excel's no-password default, so it opens without asking.

The other files were made for Ingot's tests.
`styled.xls` was made by LibreOffice from a hand-written .xlsx, to test that an .xls file's fonts, fills, borders and alignment carry over.

`picture.xlsx`, `hyperlinks-internal.xlsx` and `hyperlinks-web.xlsx` are from the test files of rust_xlsxwriter
(https://github.com/jmcnamara/rust_xlsxwriter, `image11.xlsx`, `hyperlink04.xlsx` and `hyperlink05.xlsx`), under the
MIT and Apache 2.0 licences. `cond.xlsx` and `libreoffice-cond.ods` (LibreOffice's copy of it) test conditional
formatting and dropdown lists.
`calamine-*.xlsb` are from the test files of calamine (https://github.com/tafia/calamine), under the MIT licence, and
`libreoffice-draw-image-link.fods` from LibreOffice's (https://www.libreoffice.org), under the MPL 2.0.
`libreoffice-protected.xlsx`/`.ods` were made with LibreOffice for these tests (sheet passwords "Sécret1" and "secret").
`libreoffice-password.ods` (LibreOffice 26.8: Argon2id, AES-256-GCM) and `libreoffice-password-odf13.ods` (saved as ODF 1.3: PBKDF2, AES-256-CBC) were made with LibreOffice for these tests; their password is "ingot-test".
`libreoffice-pictures-charts.ods` and `.fods` were made with LibreOffice for these tests: two pictures (one in a cell, one on the sheet) and a bar, line and pie chart.

`poi-bug66682.xlsb` is from the test data of Apache POI (https://poi.apache.org), under the Apache License 2.0: an
.xlsb workbook whose cells use an 8-point purple Arial font. `poi-conditional-formatting.xls` (POI's WithConditionalFormatting.xls) and `poi-dropdown-list.xls` (POI's
32822.xls) are from the same test data: an .xls workbook with conditional formats, and one with dropdown lists.
`libreoffice-data-table.xlsx` and `libreoffice-data-table-2d.xlsx` are LibreOffice's test files `data-table/one-variable.xlsx`
and `data-table/multi-table.xlsx` (MPL 2.0): what-if data tables with one input and two.

`poi-links.xlsx` (POI's ref2-56737.xlsx, Apache License 2.0) links to two other workbooks: their cells, a name of one of
their sheets and a name of the whole workbook, with the values Excel kept of them.

`poi-getpivotdata.xlsx` (POI's 54436.xlsx, Apache License 2.0) has a pivot table and a GETPIVOTDATA formula reading it.

`poi-strict.xlsx` (POI's SimpleStrict.xlsx, Apache License 2.0) is saved as Strict Open XML.

`pivot-showas.xlsx` was made in LibreOffice (scratch script, made for Ingot): one pivot table per sheet of the Data sheet's
amounts by region and city (rows) and month (columns), each showing values another way ("Show values as": % of total,
difference from an item, running total and so on). `pivot-showas-x14.xlsx` is a copy whose first six use Excel 2010's
kinds (% of parent, rank, % running total), saved in their extension. The values Excel shows for both, after Refresh in
Excel for the web, are the ones the tests check.
