# RichEdit Excel Paste: Architecture and Flow

This POC runs as an ASP.NET Core 9 MVC web app. The server reads saved workbook values and styles to generate HTML tables; the browser polls for changes and imports them into RichEdit. Clipboard paste formatting also runs in the browser.

## Application architecture

```mermaid
flowchart LR
    User["User"]
    Excel["Microsoft Excel"]
    Clipboard["System clipboard<br/>HTML · RTF · plain text"]
    Browser["Browser"]

    subgraph App["ASP.NET Core 9 MVC application"]
        Program["Program.cs<br/>Middleware and static files"]
        Controller["HomeController"]
        View["Views/Home/Index.cshtml<br/>RichEdit control and status"]
        Layout["Views/Shared/_Layout.cshtml<br/>Page shell and script loading"]
        PasteJS["wwwroot/js/rich-edit-clipboard.js<br/>Paste interception and formatting"]
        RichEdit["DevExpress RichEdit<br/>Document model in browser"]
        Vendor["DevExpress client assets<br/>RichEdit · DevExtreme · JSZip"]

        Program --> Controller
        Controller --> View
        Layout --> View
        Layout --> PasteJS
        Layout --> Vendor
        View --> RichEdit
        PasteJS --> RichEdit
    end

    User -->|"1. Copy cells"| Excel
    Excel -->|"2. Publishes clipboard formats"| Clipboard
    User -->|"3. Paste into editor"| Browser
    Clipboard -->|"4. Browser exposes clipboard data"| Browser
    Browser -->|"5. Page and assets"| App
    RichEdit -->|"6. Updated document and paste status"| User
```

## Excel table paste flow

```mermaid
flowchart TD
    Start(["User presses Ctrl+V in RichEdit"])
    Capture["Clipboard handler captures paste<br/>in RichEdit's hidden input iframe"]
    ClipboardData{"Clipboard has HTML<br/>containing a table?"}
    Fallback["Do not intercept<br/>RichEdit handles standard paste"]
    Ready{"RichEdit initialized?"}
    NotReady["Show status and console error<br/>Table is not pasted"]
    StopDefault["Prevent browser and RichEdit<br/>from processing the same paste"]
    Parse["Parse Excel HTML and CSS"]
    Inline["Resolve CSS class rules and inline styles<br/>Preserve fills and text formatting"]
    Analyze["Detect source borders and explicit table dimensions,<br/>plus uniform per-cell font colors"]
    Selection{"Document text selected?"}
    Delete["Delete selected content"]
    Insert["Insert normalized HTML table<br/>through RichEdit document API"]
    Imported{"RichEdit returned<br/>an inserted interval?"}
    ImportFailure["Show import-failed status"]
    Borders{"Source HTML has<br/>visible borders?"}
    KeepBorders["Keep imported source borders"]
    RemoveBorders["Remove RichEdit default table<br/>and cell borders"]
    Colors["Apply supported uniform cell font colors<br/>through RichEdit character properties"]
    Widths["Apply explicit source cell widths and row heights<br/>through the RichEdit document API"]
    Finish["Move cursor after inserted table<br/>and show paste summary"]
    Exception["Show paste-failed status<br/>and log error"]
    End(["Paste flow complete"])

    Start --> Capture --> ClipboardData
    ClipboardData -->|"No"| Fallback --> End
    ClipboardData -->|"Yes"| Ready
    Ready -->|"No"| NotReady --> End
    Ready -->|"Yes"| StopDefault --> Parse --> Inline --> Analyze --> Selection
    Selection -->|"Yes"| Delete --> Insert
    Selection -->|"No"| Insert
    Insert --> Imported
    Imported -->|"No"| ImportFailure --> End
    Imported -->|"Yes"| Borders
    Borders -->|"Yes"| KeepBorders --> Widths
    Borders -->|"No"| RemoveBorders --> Widths
    Widths --> Colors --> Finish --> End
    Parse -. "If processing throws" .-> Exception
    Inline -. "If processing throws" .-> Exception
    Insert -. "If processing throws" .-> Exception
    Exception --> End
```

## What the formatting steps do

| Step | Behavior |
|---|---|
| Capture | Installs a capture-phase paste listener on RichEdit's iframe before RichEdit's own paste listener runs. |
| Normalize | Resolves Excel CSS class rules, inlines supported styles, converts CSS bold to semantic markup, and writes cell fills as inline background colors. |
| Table dimensions | Inlines explicit widths and heights from Excel CSS rules and attributes. Applies widths from `<col>` elements or first-row cells, sets the table width to the summed source column widths, and applies exact row heights through the RichEdit document API. |
| Borders | Retains visible borders declared by the source. If none are declared, clears borders that RichEdit adds by default. |
| Font color | Applies a color to a cell's text when its non-whitespace source text has one consistent, explicit color. |
| Fallback | If the clipboard has no HTML table, leaves the event to RichEdit's normal paste handling. |
| Status | Reports successful paste and preserved formatting, or gives a warning/error message when the table cannot be handled. |

The handler does not interpret spreadsheet formulas, conditional formatting, or other workbook-only features. Browser simulations test Excel-style HTML; final validation should also use a real copy operation from Excel.

## Insert worksheet ranges

The page requests worksheet names from `HomeController.WorkbookSheets` and a cell grid from `HomeController.WorkbookPreview`. The styled grid renders cell addresses and saved Excel formatting; the user can edit one non-formula cell value or select cells and apply fill/font colors. `HomeController.UpdateWorkbookCells` validates the requested edits and workbook version, updates the worksheet and style XML, then replaces `Book1.xlsx` with the updated workbook. Formula cells cannot be changed from the page. A successful save reloads the preview and refreshes linked tables. The user can also drag across cells to choose a range; the selected range is requested from `HomeController.WorkbookTable`, converted to a styled HTML table, and inserted at the RichEdit selection without replacing the rest of the document. Each inserted table is tracked with a RichEdit bookmark. Workbook polling calls `HomeController.WorkbookTables` after a saved change and refreshes each bookmarked range in place, preserving text and content between tables.

The current project does not include DevExpress Spreadsheet; the in-page grid is not a full spreadsheet editor and does not recalculate formulas or provide other spreadsheet features.
