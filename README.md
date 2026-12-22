# Excel RichEdit POC

A .NET 9 MVC sample that hosts the DevExpress ASP.NET Core RichEdit control. It imports workbook cell values into the rich-text document and checks for saved changes to `wwwroot/Book1.xlsx`.

## Requirements

- .NET 9 SDK
- Node.js and npm
- A DevExpress account and an active trial or subscription that includes ASP.NET Core RichEdit
- DevExpress licensing configured for your environment

The project uses matching `DevExpress.AspNetCore.RichEdit`, `devexpress-richedit`, and `devextreme` assets at version 25.2.11. If your account requires the DevExpress NuGet feed, add it using the feed URL and credentials from your DevExpress account before restoring.

## Run

From this directory:

```powershell
npm ci
dotnet restore
dotnet run
```

Open the local URL printed by `dotnet run`.

## Live Excel workbook sync

1. Open `wwwroot/Book1.xlsx` in Excel.
2. Edit cells or formulas, then save the workbook.
3. Keep the RichEdit page open. It checks for saved workbook changes every two seconds.

To edit a value directly in the grid, click a cell and start typing, or double-click to replace/edit its contents. Values save automatically after a short pause; press **Enter** to save immediately or **Esc** to cancel. Formula cells are read-only. Each successful edit is written to `wwwroot/Book1.xlsx` and refreshes linked RichEdit tables. The value field and **Save value** button are also available below the grid. To change formatting, select one cell or drag across a range, choose fill and font colors, and click **Apply colors**. If the workbook has changed since the preview loaded, the page reloads it and asks you to apply the edit again. Close the workbook in desktop Excel before saving from the page if Excel has it locked.

To add tables, choose a worksheet and drag over the cells you want. The selected addresses appear in the range field. Place the cursor in RichEdit and click **Insert selection at cursor**. Repeat to insert multiple ranges from any worksheet. Inserted tables are linked to their source ranges and refresh after workbook changes; other document content, including text between tables, stays in place. Refreshing a linked table replaces edits made inside that table with the latest saved Excel values. The preview is limited to worksheets with up to 20,000 cells in their used range.

## Capital ratios Excel macro

The ready-to-open workbook is [`wwwroot/CapitalRatios-Corrected.xlsx`](./wwwroot/CapitalRatios-Corrected.xlsx). Its Actual column has separate `Actual` and `Q4'25` header cells with a divider, matching the reference image. The VBA module at [`docs/CapitalRatios.bas`](./docs/CapitalRatios.bas) can also create the same worksheet: save a workbook as an Excel Macro-Enabled Workbook (`.xlsm`), press **Alt+F11**, choose **File > Import File**, and select `CapitalRatios.bas`. Run `CreateCapitalRatiosSheet` from the Macros dialog (**Alt+F8**). It adds a new uniquely named sheet and stores the ratios as numeric percentage values.

The project currently references DevExpress RichEdit, not a DevExpress Spreadsheet control. The in-page grid supports cell values and solid fill/font color edits but does not provide a full spreadsheet editing or recalculation surface. Formulas stay read-only and show their last calculated values saved by Excel; formulas are not spreadsheet formulas inside RichEdit, and unsaved desktop Excel changes cannot be observed by the web server.

For a deployed app, put the source workbook in an appropriate server-accessible location and update the configured path rather than writing to the application’s static asset folder.

Workbook cell formatting is imported from the Excel styles: solid cell fills, font colors, bold/italic/underline, and cell borders are applied to the generated RichEdit tables. Conditional formatting and other Excel-only display rules are not evaluated.

## Excel paste test

Copy a formatted range from Excel and paste it into the document with `Ctrl+V` to test the existing clipboard formatting import. Clipboard paste is separate from the saved-file synchronization described above.

[View the application architecture and paste flow diagrams](./docs/architecture-and-flow.md) for a visual explanation of the page components and clipboard handling.

When the clipboard contains an HTML table, this POC intercepts the paste before RichEdit's own listener and inserts that HTML table directly through the RichEdit document API. Excel often stores fills, font colors, bold text, and other formatting in CSS class rules, which RichEdit's HTML importer may not retain. The POC resolves those rules, inlines supported formatting including explicit row heights and column widths, converts CSS bold to semantic bold markup, and applies uniform cell font colors through the document API. For tables with explicit source dimensions, it disables RichEdit autofit when needed, sets imported cell widths and exact row heights, and sets the table width to the sum of the source columns so RichEdit's default 100% table width does not stretch the columns. If the source has no borders, it removes the default table borders RichEdit would otherwise add; source borders are retained when present. This also avoids DevExpress importing Excel's HTML and RTF representations simultaneously. The page status shows the clipboard formats detected, cell fills and font colors preserved, bold cells preserved, whether source dimensions were applied, and whether editor-default borders were removed. If no HTML table is available, the editor uses its standard paste behavior; text-only clipboard data cannot preserve cell colors or borders.

Use the normal paste command (`Ctrl+V`) so the browser can provide the rich clipboard representation. Exact results still depend on the HTML content provided by Excel and browser clipboard support. Formulas and workbook-specific behavior such as conditional formatting are not retained as spreadsheet features.

## Paste validation matrix

Browser simulations using Excel-style clipboard HTML were checked for:

- The current `Book1.xlsx` 2-row by 4-column layout: all 8 fills, red font in C1, no bold text, and no borders.
- CSS class fills and bold, competing CSS selectors, inline style overrides, row-level formatting, and `bgcolor` cells.
- Mixed bold and regular text within a cell; font color, font family, font size, italics, underline, horizontal and vertical alignment, and border formatting.
- Explicit borders, no-border tables, empty cells, `colspan`, `rowspan`, repeated table pastes, and pasting over a selected document.
- Plain-text-only clipboard detection and its standard-paste fallback status.

These simulations dispatch clipboard events in the browser; they do not copy from a live Excel process. For end-to-end verification, copy `A1:D2` from `Book1.xlsx` in Excel and confirm that the C1 text is red, both fill colors appear, and no borders are added. Also test an explicitly bordered range, a merged-cell range, a mixed-format cell, repeated paste, pasting over selected content, and a plain-text copy. The browser's synthetic paste event cannot validate the native plain-text paste itself.

## Notes

- DevExpress RichEdit supports document tables and rich formatting, making it appropriate for testing Excel-to-document paste.
- The POC intentionally does not persist the document. Add an application-specific save endpoint and storage after confirming the desired paste behavior.
- The DevExpress component requires a valid license/evaluation setup. See [DevExpress licensing](https://www.devexpress.com/go/Licensing_Documentation.aspx).
