using System.IO.Compression;
using System.Text;
using System.Text.Encodings.Web;
using System.Xml.Linq;

namespace ExcelRichEditPoc.Models;

public static class ExcelWorkbookReader
{
    private static readonly XNamespace SpreadsheetNamespace =
        "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace RelationshipNamespace =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace PackageRelationshipNamespace =
        "http://schemas.openxmlformats.org/package/2006/relationships";
    private const int MaximumRowsPerSheet = 5000;
    private const int MaximumColumnsPerSheet = 256;

    public static IReadOnlyList<string> GetSheetNames(byte[] workbookBytes)
    {
        using var stream = new MemoryStream(workbookBytes, writable: false);
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read);
        var workbook = LoadXml(archive, "xl/workbook.xml");
        return workbook.Root?
            .Element(SpreadsheetNamespace + "sheets")?
            .Elements(SpreadsheetNamespace + "sheet")
            .Select(sheet => (string?)sheet.Attribute("name") ?? "Sheet")
            .ToList() ?? [];
    }

    public static string ToHtml(byte[] workbookBytes)
    {
        var baseHtml = ToHtml(workbookBytes, null, null);
        var sampleSections = @"
            <h1>1. Executive Summary</h1>
            <p>Welcome to the DevExpress RichEdit & Excel Live Sync POC. This document demonstrates advanced Microsoft Word-style features combined with real-time Excel spreadsheet synchronization.</p>

            <h1>2. Project Architecture & Live Excel Integration</h1>
            <p>Changes made to the Excel grid above automatically propagate to linked tables within this document.</p>

            <h2>3. Financial Performance & Data Tables</h2>
            <p>Review the primary revenue and operational metrics synchronized directly from Book1.xlsx.</p>

            <h2>4. Implementation Roadmap & Timeline</h2>
            <p>The system is built on .NET 9 MVC, utilizing DevExpress RichEdit, DevExtreme UI widgets, and robust asynchronous file locking.</p>

            <h1>5. Conclusion & Next Steps</h1>
            <p>Use the Navigation Pane on the left to jump across document sections instantly.</p>
            <hr/>
        ";
        var postTableSections = @"
            <hr/>
            <h1>6. Post-Table Testing & Navigation</h1>
            <p>This section is located after the embedded Excel tables. You can test typing immediately below tables, selecting text, and navigating using the Navigation Pane on the left sidebar.</p>
            <h2>6.1 Post-Table Typing Verification</h2>
            <p>Press Enter or click here to verify that the cursor moves correctly past tables.</p>
        ";
        return baseHtml
            .Replace("<body>", "<body>" + sampleSections)
            .Replace("</body>", postTableSections + "</body>");
    }

    public static string ToTableHtml(byte[] workbookBytes, string sheetName, string cellRange) =>
        ToHtml(workbookBytes, sheetName, ParseCellRange(cellRange));

    public static string ToPreviewHtml(byte[] workbookBytes, string sheetName) =>
        ToHtml(workbookBytes, sheetName, null, true);

    private static string ToHtml(
        byte[] workbookBytes,
        string? selectedSheet,
        (int StartRow, int StartColumn, int EndRow, int EndColumn)? cellRange,
        bool includeCellCoordinates = false)
    {
        using var stream = new MemoryStream(workbookBytes, writable: false);
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read);

        var workbook = LoadXml(archive, "xl/workbook.xml");
        var relationships = LoadXml(archive, "xl/_rels/workbook.xml.rels")
            .Root?
            .Elements(PackageRelationshipNamespace + "Relationship")
            .ToDictionary(
                relationship => (string?)relationship.Attribute("Id") ?? string.Empty,
                relationship => ResolveWorkbookPath((string?)relationship.Attribute("Target")
                    ?? throw new InvalidDataException("A workbook relationship has no target.")));
        if (relationships is null)
        {
            throw new InvalidDataException("The workbook relationships are missing.");
        }

        var sharedStrings = ReadSharedStrings(archive);
        var cellStyles = ReadCellStyles(archive);
        var html = new StringBuilder("<html><body>");
        var hasData = false;

        foreach (var sheet in workbook.Root?
            .Element(SpreadsheetNamespace + "sheets")?
            .Elements(SpreadsheetNamespace + "sheet") ?? [])
        {
            var name = (string?)sheet.Attribute("name") ?? "Sheet";
            if (selectedSheet is not null
                && !string.Equals(name, selectedSheet, StringComparison.Ordinal))
            {
                continue;
            }

            var relationshipId = (string?)sheet.Attribute(RelationshipNamespace + "id");
            if (relationshipId is null || !relationships.TryGetValue(relationshipId, out var path))
            {
                throw new InvalidDataException($"The worksheet relationship for '{name}' is missing.");
            }

            var worksheet = LoadXml(archive, path);
            var rows = ReadRows(worksheet, sharedStrings, cellStyles);
            if (includeCellCoordinates)
            {
                if (rows.Count == 0)
                {
                    throw new InvalidDataException($"The worksheet '{name}' is empty.");
                }

                var firstRow = rows.Keys.Min();
                var lastRow = rows.Keys.Max();
                var firstColumn = rows.Values.SelectMany(row => row.Keys).Min();
                var lastColumn = rows.Values.SelectMany(row => row.Keys).Max();
                if ((long)(lastRow - firstRow + 1) * (lastColumn - firstColumn + 1) > 20000)
                {
                    throw new InvalidDataException(
                        $"The used range in '{name}' is too large to preview. Enter its cell range manually.");
                }

                hasData = true;
                html.Append("<table class=\"workbook-preview-grid\"><thead><tr><th></th>");
                for (var column = firstColumn; column <= lastColumn; column++)
                {
                    html.Append("<th>").Append(FormatColumnName(column)).Append("</th>");
                }
                html.Append("</tr></thead><tbody>");
                for (var rowIndex = firstRow; rowIndex <= lastRow; rowIndex++)
                {
                    html.Append("<tr><th>").Append(rowIndex + 1).Append("</th>");
                    rows.TryGetValue(rowIndex, out var row);
                    for (var column = firstColumn; column <= lastColumn; column++)
                    {
                        var address = FormatCellReference(column, rowIndex);
                        html.Append("<td role=\"gridcell\" tabindex=\"-1\" data-cell=\"").Append(address).Append('"');
                        if (row is not null && row.TryGetValue(column, out var previewCell))
                        {
                            if (previewCell.IsFormula)
                            {
                                html.Append(" data-formula=\"true\" title=\"Formula cells are read-only in the web editor\"");
                            }
                            if (previewCell.Style.Length > 0)
                            {
                                html.Append(" style=\"").Append(previewCell.Style).Append('"');
                            }
                            html.Append('>').Append(HtmlEncoder.Default.Encode(previewCell.Value)).Append("</td>");
                        }
                        else
                        {
                            html.Append("></td>");
                        }
                    }
                    html.Append("</tr>");
                }
                html.Append("</tbody></table>");
                break;
            }

            if (rows.Count == 0 && cellRange is null)
            {
                continue;
            }

            if (cellRange is not null)
            {
                var range = cellRange.Value;
                var containsData = rows.Any(row =>
                    row.Key >= range.StartRow && row.Key <= range.EndRow
                    && row.Value.Keys.Any(column => column >= range.StartColumn && column <= range.EndColumn));
                if (!containsData)
                {
                    throw new InvalidDataException($"The range '{selectedSheet}!{FormatCellRange(range)}' does not contain any cells.");
                }
            }

            hasData = true;
            html.Append("<table>");
            var rowIndexes = cellRange is null
                ? rows.Keys.ToList()
                : Enumerable.Range(
                    cellRange.Value.StartRow,
                    cellRange.Value.EndRow - cellRange.Value.StartRow + 1).ToList();
            foreach (var rowIndex in rowIndexes)
            {
                rows.TryGetValue(rowIndex, out var row);
                html.Append("<tr>");
                var startColumn = cellRange?.StartColumn ?? 0;
                var endColumn = cellRange?.EndColumn ?? row?.Keys.DefaultIfEmpty(-1).Max() ?? -1;
                for (var column = startColumn; column <= endColumn; column++)
                {
                    if (row is null || !row.TryGetValue(column, out var cell))
                    {
                        html.Append("<td></td>");
                        continue;
                    }

                    var tag = rowIndex == rowIndexes[0] ? "th" : "td";
                    html.Append('<').Append(tag);
                    if (cell.IsFormula)
                    {
                        html.Append(" title=\"Formula: ")
                            .Append(HtmlEncoder.Default.Encode(string.IsNullOrEmpty(cell.Formula)
                                ? "Formula cell"
                                : cell.Formula))
                            .Append('"');
                    }
                    if (cell.Style.Length > 0)
                    {
                        html.Append(" style=\"").Append(cell.Style).Append('"');
                    }
                    html.Append('>')
                        .Append(HtmlEncoder.Default.Encode(cell.Value))
                        .Append("</").Append(tag).Append('>');
                }
                html.Append("</tr>");
            }
            html.Append("</table>");
            if (cellRange is not null)
            {
                break;
            }
        }

        if (!hasData)
        {
            throw new InvalidDataException("The workbook does not contain any populated worksheets.");
        }

        return html.Append("</body></html>").ToString();
    }

    private static (int StartRow, int StartColumn, int EndRow, int EndColumn) ParseCellRange(string cellRange)
    {
        var cells = cellRange.Trim().Split(':');
        if (cells.Length is < 1 or > 2)
        {
            throw new InvalidDataException("Enter a cell range such as A1:D8.");
        }

        var start = ParseCellReference(cells[0].Trim().ToUpperInvariant());
        var end = ParseCellReference((cells.Length == 2 ? cells[1] : cells[0]).Trim().ToUpperInvariant());
        if (end.Row < start.Row || end.Column < start.Column)
        {
            throw new InvalidDataException("The range end must be below and to the right of its start.");
        }

        if (end.Row >= MaximumRowsPerSheet || end.Column >= MaximumColumnsPerSheet)
        {
            throw new InvalidDataException(
                $"The selected range cannot exceed {MaximumRowsPerSheet} rows or {MaximumColumnsPerSheet} columns per sheet.");
        }

        return (start.Row, start.Column, end.Row, end.Column);
    }

    private static string FormatCellRange((int StartRow, int StartColumn, int EndRow, int EndColumn) range) =>
        $"{FormatCellReference(range.StartColumn, range.StartRow)}:{FormatCellReference(range.EndColumn, range.EndRow)}";

    private static string FormatCellReference(int column, int row)
    {
        return $"{FormatColumnName(column)}{row + 1}";
    }

    private static string FormatColumnName(int column)
    {
        var columnName = new StringBuilder();
        for (var number = column + 1; number > 0; number = (number - 1) / 26)
        {
            columnName.Insert(0, (char)('A' + (number - 1) % 26));
        }

        return columnName.ToString();
    }

    private static XDocument LoadXml(ZipArchive archive, string path)
    {
        var entry = archive.GetEntry(path)
            ?? throw new InvalidDataException($"The workbook is missing '{path}'.");
        using var entryStream = entry.Open();
        return XDocument.Load(entryStream);
    }

    private static List<string> ReadSharedStrings(ZipArchive archive)
    {
        var entry = archive.GetEntry("xl/sharedStrings.xml");
        if (entry is null)
        {
            return [];
        }

        using var entryStream = entry.Open();
        var document = XDocument.Load(entryStream);
        return document.Root?
            .Elements(SpreadsheetNamespace + "si")
            .Select(item => string.Concat(item.Descendants(SpreadsheetNamespace + "t").Select(text => text.Value)))
            .ToList() ?? [];
    }

    private static IReadOnlyList<string> ReadCellStyles(ZipArchive archive)
    {
        var stylesEntry = archive.GetEntry("xl/styles.xml");
        if (stylesEntry is null)
        {
            return [string.Empty];
        }

        using var stylesStream = stylesEntry.Open();
        var styles = XDocument.Load(stylesStream);
        var themeColors = ReadThemeColors(archive);
        var fonts = styles.Root?
            .Element(SpreadsheetNamespace + "fonts")?
            .Elements(SpreadsheetNamespace + "font")
            .Select(font => ReadFontStyle(font, themeColors))
            .ToList() ?? [];
        var fills = styles.Root?
            .Element(SpreadsheetNamespace + "fills")?
            .Elements(SpreadsheetNamespace + "fill")
            .Select(fill => ReadFillStyle(fill, themeColors))
            .ToList() ?? [];
        var borders = styles.Root?
            .Element(SpreadsheetNamespace + "borders")?
            .Elements(SpreadsheetNamespace + "border")
            .Select(border => ReadBorderStyle(border, themeColors))
            .ToList() ?? [];

        return styles.Root?
            .Element(SpreadsheetNamespace + "cellXfs")?
            .Elements(SpreadsheetNamespace + "xf")
            .Select(format => ComposeCellStyle(
                fonts,
                fills,
                borders,
                ReadIndex(format, "fontId"),
                ReadIndex(format, "fillId"),
                ReadIndex(format, "borderId")))
            .ToList() ?? [string.Empty];
    }

    private static IReadOnlyList<string> ReadThemeColors(ZipArchive archive)
    {
        var themeEntry = archive.GetEntry("xl/theme/theme1.xml");
        if (themeEntry is null)
        {
            return [];
        }

        using var themeStream = themeEntry.Open();
        var theme = XDocument.Load(themeStream);
        var colorScheme = theme.Root?
            .Elements()
            .FirstOrDefault(element => element.Name.LocalName == "themeElements")?
            .Elements()
            .FirstOrDefault(element => element.Name.LocalName == "clrScheme");
        var colorNames = new[]
        {
            "lt1", "dk1", "lt2", "dk2",
            "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
            "hlink", "folHlink"
        };
        return colorNames
            .Select(name =>
            {
                var color = colorScheme?.Elements().FirstOrDefault(element => element.Name.LocalName == name);
                var value = color?.Elements().FirstOrDefault();
                return (string?)value?.Attribute("lastClr")
                    ?? (string?)value?.Attribute("val")
                    ?? string.Empty;
            })
            .ToList();
    }

    private static string ReadFontStyle(XElement font, IReadOnlyList<string> themeColors)
    {
        var style = new StringBuilder();
        var color = ResolveColor(font.Element(SpreadsheetNamespace + "color"), themeColors);
        if (color is not null)
        {
            style.Append("color:").Append(color).Append(';');
        }
        if (font.Element(SpreadsheetNamespace + "b") is not null)
        {
            style.Append("font-weight:bold;");
        }
        if (font.Element(SpreadsheetNamespace + "i") is not null)
        {
            style.Append("font-style:italic;");
        }
        if (font.Element(SpreadsheetNamespace + "u") is not null)
        {
            style.Append("text-decoration:underline;");
        }

        return style.ToString();
    }

    private static string ReadFillStyle(XElement fill, IReadOnlyList<string> themeColors)
    {
        var patternFill = fill.Element(SpreadsheetNamespace + "patternFill");
        if ((string?)patternFill?.Attribute("patternType") != "solid")
        {
            return string.Empty;
        }

        var color = ResolveColor(
            patternFill.Element(SpreadsheetNamespace + "fgColor")
                ?? patternFill.Element(SpreadsheetNamespace + "bgColor"),
            themeColors);
        return color is null ? string.Empty : $"background-color:{color};";
    }

    private static string ReadBorderStyle(XElement border, IReadOnlyList<string> themeColors)
    {
        var style = new StringBuilder();
        foreach (var sideName in new[] { "left", "right", "top", "bottom" })
        {
            var side = border.Element(SpreadsheetNamespace + sideName);
            var borderType = (string?)side?.Attribute("style");
            if (string.IsNullOrEmpty(borderType) || borderType == "none")
            {
                continue;
            }

            var color = ResolveColor(side?.Element(SpreadsheetNamespace + "color"), themeColors) ?? "#000000";
            style.Append("border-").Append(sideName).Append(':')
                .Append(BorderWidth(borderType)).Append(' ')
                .Append(BorderLineStyle(borderType)).Append(' ')
                .Append(color).Append(';');
        }

        return style.ToString();
    }

    private static string ComposeCellStyle(
        IReadOnlyList<string> fonts,
        IReadOnlyList<string> fills,
        IReadOnlyList<string> borders,
        int fontIndex,
        int fillIndex,
        int borderIndex)
    {
        var style = new StringBuilder();
        AppendStyleIfValid(style, fonts, fontIndex);
        AppendStyleIfValid(style, fills, fillIndex);
        AppendStyleIfValid(style, borders, borderIndex);
        return style.ToString();
    }

    private static void AppendStyleIfValid(StringBuilder style, IReadOnlyList<string> styles, int index)
    {
        if (index >= 0 && index < styles.Count)
        {
            style.Append(styles[index]);
        }
    }

    private static int ReadIndex(XElement element, string attributeName) =>
        int.TryParse((string?)element.Attribute(attributeName), out var index) ? index : 0;

    private static string? ResolveColor(XElement? color, IReadOnlyList<string> themeColors)
    {
        if (color is null)
        {
            return null;
        }

        string? value = (string?)color.Attribute("rgb");
        if (value is null && int.TryParse((string?)color.Attribute("theme"), out var themeIndex)
            && themeIndex >= 0 && themeIndex < themeColors.Count)
        {
            value = themeColors[themeIndex];
        }

        if (value is null || value.Length is not (6 or 8) || !value.All(Uri.IsHexDigit))
        {
            return null;
        }

        var rgb = value.Length == 8 ? value[2..] : value;
        if (double.TryParse((string?)color.Attribute("tint"),
            System.Globalization.NumberStyles.Float,
            System.Globalization.CultureInfo.InvariantCulture,
            out var tint))
        {
            rgb = ApplyTint(rgb, tint);
        }

        return $"#{rgb.ToUpperInvariant()}";
    }

    private static string ApplyTint(string rgb, double tint)
    {
        var adjusted = new StringBuilder(6);
        for (var offset = 0; offset < 6; offset += 2)
        {
            var channel = Convert.ToInt32(rgb.Substring(offset, 2), 16);
            var result = tint < 0
                ? channel * (1 + tint)
                : channel * (1 - tint) + 255 * tint;
            adjusted.Append(Math.Clamp((int)Math.Round(result), 0, 255).ToString("X2"));
        }

        return adjusted.ToString();
    }

    private static string BorderWidth(string borderType) => borderType switch
    {
        "hair" or "thin" or "dotted" or "dashed" or "dashDot" or "dashDotDot" => "1px",
        "medium" or "mediumDashed" or "mediumDashDot" or "mediumDashDotDot" or "slantDashDot" => "2px",
        "thick" or "double" => "3px",
        _ => "1px"
    };

    private static string BorderLineStyle(string borderType) => borderType switch
    {
        "dotted" or "hair" => "dotted",
        "dashed" or "mediumDashed" => "dashed",
        "dashDot" or "dashDotDot" or "mediumDashDot" or "mediumDashDotDot" or "slantDashDot" => "dashed",
        "double" => "double",
        _ => "solid"
    };

    private static SortedDictionary<int, SortedDictionary<int, CellValue>> ReadRows(
        XDocument worksheet,
        IReadOnlyList<string> sharedStrings,
        IReadOnlyList<string> cellStyles)
    {
        var rows = new SortedDictionary<int, SortedDictionary<int, CellValue>>();
        var maximumColumn = -1;

        foreach (var cell in worksheet.Root?
            .Element(SpreadsheetNamespace + "sheetData")?
            .Elements(SpreadsheetNamespace + "row")
            .SelectMany(row => row.Elements(SpreadsheetNamespace + "c")) ?? [])
        {
            var reference = (string?)cell.Attribute("r")
                ?? throw new InvalidDataException("A worksheet cell has no reference.");
            var (rowIndex, columnIndex) = ParseCellReference(reference);
            if (rowIndex >= MaximumRowsPerSheet || columnIndex >= MaximumColumnsPerSheet)
            {
                throw new InvalidDataException(
                    $"The workbook exceeds the supported limit of {MaximumRowsPerSheet} rows or {MaximumColumnsPerSheet} columns per sheet.");
            }

            if (!rows.TryGetValue(rowIndex, out var row))
            {
                row = [];
                rows.Add(rowIndex, row);
            }

            var value = cell.Element(SpreadsheetNamespace + "v")?.Value ?? string.Empty;
            var type = (string?)cell.Attribute("t");
            var displayValue = type switch
            {
                "s" => ResolveSharedString(value, sharedStrings),
                "inlineStr" => string.Concat(cell.Descendants(SpreadsheetNamespace + "t").Select(text => text.Value)),
                "b" => value == "1" ? "TRUE" : "FALSE",
                _ => value
            };

            var formulaElement = cell.Element(SpreadsheetNamespace + "f");
            var formula = formulaElement?.Value;
            var styleIndex = ReadIndex(cell, "s");
            var style = styleIndex < cellStyles.Count ? cellStyles[styleIndex] : string.Empty;
            row[columnIndex] = new CellValue(displayValue, formula, style, formulaElement is not null);
            maximumColumn = Math.Max(maximumColumn, columnIndex);
        }

        if ((long)rows.Count * (maximumColumn + 1) > MaximumRowsPerSheet * MaximumColumnsPerSheet)
        {
            throw new InvalidDataException("The worksheet contains too many populated cells to import safely.");
        }

        return rows;
    }

    private static string ResolveSharedString(string indexValue, IReadOnlyList<string> sharedStrings)
    {
        if (!int.TryParse(indexValue, out var index) || index < 0 || index >= sharedStrings.Count)
        {
            throw new InvalidDataException("A worksheet references an invalid shared string.");
        }

        return sharedStrings[index];
    }

    private static (int Row, int Column) ParseCellReference(string reference)
    {
        var column = 0;
        var offset = 0;
        while (offset < reference.Length && char.IsLetter(reference[offset]))
        {
            column = checked(column * 26 + char.ToUpperInvariant(reference[offset]) - 'A' + 1);
            offset++;
        }

        if (offset == 0
            || offset == reference.Length
            || !int.TryParse(reference.AsSpan(offset), out var row)
            || row < 1)
        {
            throw new InvalidDataException($"The worksheet cell reference '{reference}' is invalid.");
        }

        return (row - 1, column - 1);
    }

    private static string ResolveWorkbookPath(string target)
    {
        var segments = target.StartsWith("/", StringComparison.Ordinal)
            ? new List<string>()
            : new List<string> { "xl" };
        foreach (var segment in target.Replace('\\', '/').Split('/'))
        {
            if (segment is "" or ".")
            {
                continue;
            }

            if (segment == "..")
            {
                if (segments.Count == 0)
                {
                    throw new InvalidDataException("A workbook relationship points outside the workbook.");
                }
                segments.RemoveAt(segments.Count - 1);
                continue;
            }

            segments.Add(segment);
        }

        var path = string.Join('/', segments);
        return path;
    }

    private sealed record CellValue(string Value, string? Formula, string Style, bool IsFormula);
}
