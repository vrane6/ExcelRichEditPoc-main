using System.Globalization;
using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace ExcelRichEditPoc.Models;

public sealed record WorkbookEditResult(byte[] WorkbookBytes, int UpdatedCells);

public static partial class ExcelWorkbookEditor
{
    private static readonly XNamespace SpreadsheetNamespace =
        "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace RelationshipNamespace =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace PackageRelationshipNamespace =
        "http://schemas.openxmlformats.org/package/2006/relationships";
    private const int MaximumRowsPerSheet = 5000;
    private const int MaximumColumnsPerSheet = 256;
    private const int MaximumCellsPerRequest = 20000;

    [GeneratedRegex("^#[0-9A-Fa-f]{6}$", RegexOptions.CultureInvariant)]
    private static partial Regex HtmlColorPattern();

    [GeneratedRegex(@"^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$", RegexOptions.CultureInvariant)]
    private static partial Regex NumberPattern();

    public static WorkbookEditResult ApplyUpdates(
        byte[] workbookBytes,
        string sheetName,
        IReadOnlyList<WorkbookCellUpdate> updates)
    {
        if (updates.Count is < 1 or > MaximumCellsPerRequest)
        {
            throw new InvalidDataException($"Provide between 1 and {MaximumCellsPerRequest} cells to update.");
        }

        var parsedUpdates = updates.Select(update =>
        {
            if (string.IsNullOrWhiteSpace(update.Address))
            {
                throw new InvalidDataException("Every cell update must include a cell address.");
            }

            if (update.Value is null && update.FillColor is null && update.FontColor is null)
            {
                throw new InvalidDataException($"Cell {update.Address} has no value or formatting changes.");
            }

            if (update.Value?.Length > 32767)
            {
                throw new InvalidDataException($"Cell {update.Address} exceeds Excel's 32,767-character limit.");
            }

            return new ParsedUpdate(
                update,
                ParseCellReference(update.Address),
                NormalizeColor(update.FillColor, update.Address),
                NormalizeColor(update.FontColor, update.Address));
        }).ToList();

        if (parsedUpdates.Select(update => update.Address).Distinct(StringComparer.OrdinalIgnoreCase).Count()
            != parsedUpdates.Count)
        {
            throw new InvalidDataException("A cell address can only be updated once per request.");
        }

        using var sourceStream = new MemoryStream(workbookBytes, writable: false);
        using var sourceArchive = new ZipArchive(sourceStream, ZipArchiveMode.Read);
        var (worksheetPath, worksheet) = LoadWorksheet(sourceArchive, sheetName);
        var sheetData = worksheet.Root?.Element(SpreadsheetNamespace + "sheetData")
            ?? throw new InvalidDataException($"The worksheet '{sheetName}' has no cell data.");
        var existingCells = sheetData.Elements(SpreadsheetNamespace + "row")
            .SelectMany(row => row.Elements(SpreadsheetNamespace + "c"))
            .ToDictionary(
                cell => (string?)cell.Attribute("r")
                    ?? throw new InvalidDataException("A worksheet cell has no reference."),
                StringComparer.OrdinalIgnoreCase);
        var updatedCells = 0;
        XDocument? styles = null;
        var stylesChanged = false;

        foreach (var parsed in parsedUpdates)
        {
            if (!existingCells.TryGetValue(parsed.Address, out var cell))
            {
                cell = CreateCell(sheetData, parsed.Address, parsed.Position);
                existingCells.Add(parsed.Address, cell);
            }

            if (parsed.Update.Value is not null)
            {
                if (cell.Element(SpreadsheetNamespace + "f") is not null)
                {
                    throw new InvalidDataException(
                        $"Cell {parsed.Address} contains a formula and is read-only. Change it in Excel instead.");
                }
                SetCellValue(cell, parsed.Update.Value);
            }

            if (parsed.FillColor is not null || parsed.FontColor is not null)
            {
                styles ??= LoadStyles(sourceArchive);
                ApplyFormatting(cell, styles, parsed.FillColor, parsed.FontColor);
                stylesChanged = true;
            }

            updatedCells++;
        }

        SortWorksheetCells(sheetData);
        var modifiedEntries = new Dictionary<string, XDocument>(StringComparer.Ordinal)
        {
            [worksheetPath] = worksheet
        };
        if (stylesChanged && styles is not null)
        {
            modifiedEntries["xl/styles.xml"] = styles;
        }

        using var destinationStream = new MemoryStream();
        using (var destinationArchive = new ZipArchive(destinationStream, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var entry in sourceArchive.Entries)
            {
                var destinationEntry = destinationArchive.CreateEntry(entry.FullName, CompressionLevel.Optimal);
                using var destinationEntryStream = destinationEntry.Open();
                if (modifiedEntries.Remove(entry.FullName, out var document))
                {
                    document.Save(destinationEntryStream);
                    continue;
                }

                using var sourceEntryStream = entry.Open();
                sourceEntryStream.CopyTo(destinationEntryStream);
            }

            foreach (var (path, document) in modifiedEntries)
            {
                var destinationEntry = destinationArchive.CreateEntry(path, CompressionLevel.Optimal);
                using var destinationEntryStream = destinationEntry.Open();
                document.Save(destinationEntryStream);
            }
        }

        return new WorkbookEditResult(destinationStream.ToArray(), updatedCells);
    }

    private static (string Path, XDocument Worksheet) LoadWorksheet(ZipArchive archive, string sheetName)
    {
        var workbook = LoadXml(archive, "xl/workbook.xml");
        var relationships = LoadXml(archive, "xl/_rels/workbook.xml.rels")
            .Root?
            .Elements(PackageRelationshipNamespace + "Relationship")
            .ToDictionary(
                relationship => (string?)relationship.Attribute("Id") ?? string.Empty,
                relationship => ResolveWorkbookPath((string?)relationship.Attribute("Target")
                    ?? throw new InvalidDataException("A workbook relationship has no target.")))
            ?? throw new InvalidDataException("The workbook relationships are missing.");

        var sheet = workbook.Root?
            .Element(SpreadsheetNamespace + "sheets")?
            .Elements(SpreadsheetNamespace + "sheet")
            .FirstOrDefault(item => string.Equals(
                (string?)item.Attribute("name"),
                sheetName,
                StringComparison.Ordinal));
        if (sheet is null)
        {
            throw new InvalidDataException($"The worksheet '{sheetName}' does not exist.");
        }

        var relationshipId = (string?)sheet.Attribute(RelationshipNamespace + "id");
        if (relationshipId is null || !relationships.TryGetValue(relationshipId, out var worksheetPath))
        {
            throw new InvalidDataException($"The worksheet relationship for '{sheetName}' is missing.");
        }

        return (worksheetPath, LoadXml(archive, worksheetPath));
    }

    private static XDocument LoadStyles(ZipArchive archive)
    {
        var entry = archive.GetEntry("xl/styles.xml")
            ?? throw new InvalidDataException(
                "This workbook has no styles table, so formatting cannot be edited.");
        using var stream = entry.Open();
        return XDocument.Load(stream);
    }

    private static void ApplyFormatting(
        XElement cell,
        XDocument styles,
        string? fillColor,
        string? fontColor)
    {
        var root = styles.Root ?? throw new InvalidDataException("The workbook styles are invalid.");
        var fonts = root.Element(SpreadsheetNamespace + "fonts")
            ?? throw new InvalidDataException("The workbook font styles are missing.");
        var fills = root.Element(SpreadsheetNamespace + "fills")
            ?? throw new InvalidDataException("The workbook fill styles are missing.");
        var cellFormats = root.Element(SpreadsheetNamespace + "cellXfs")
            ?? throw new InvalidDataException("The workbook cell styles are missing.");
        var currentStyleIndex = ReadIndex(cell, "s");
        var currentFormat = cellFormats.Elements(SpreadsheetNamespace + "xf")
            .ElementAtOrDefault(currentStyleIndex)
            ?? throw new InvalidDataException($"Cell {cell.Attribute("r")?.Value} has an invalid style.");
        var updatedFormat = new XElement(currentFormat);

        if (fillColor is not null)
        {
            var fill = new XElement(
                SpreadsheetNamespace + "fill",
                new XElement(
                    SpreadsheetNamespace + "patternFill",
                    new XAttribute("patternType", "solid"),
                    new XElement(SpreadsheetNamespace + "fgColor", new XAttribute("rgb", $"FF{fillColor}")),
                    new XElement(SpreadsheetNamespace + "bgColor", new XAttribute("indexed", "64"))));
            var fillIndex = FindOrAppendStyle(fills, fill);
            updatedFormat.SetAttributeValue("fillId", fillIndex);
            updatedFormat.SetAttributeValue("applyFill", "1");
        }

        if (fontColor is not null)
        {
            var fontIndex = ReadIndex(currentFormat, "fontId");
            var font = new XElement(fonts.Elements(SpreadsheetNamespace + "font").ElementAtOrDefault(fontIndex)
                ?? throw new InvalidDataException("The workbook font style is invalid."));
            var color = new XElement(
                SpreadsheetNamespace + "color",
                new XAttribute("rgb", $"FF{fontColor}"));
            var existingColor = font.Element(SpreadsheetNamespace + "color");
            if (existingColor is not null)
            {
                existingColor.ReplaceWith(color);
            }
            else
            {
                var nextElement = font.Elements().FirstOrDefault(element =>
                    element.Name == SpreadsheetNamespace + "sz"
                    || element.Name == SpreadsheetNamespace + "u"
                    || element.Name == SpreadsheetNamespace + "vertAlign"
                    || element.Name == SpreadsheetNamespace + "scheme");
                if (nextElement is null)
                {
                    font.Add(color);
                }
                else
                {
                    nextElement.AddBeforeSelf(color);
                }
            }
            var updatedFontIndex = FindOrAppendStyle(fonts, font);
            updatedFormat.SetAttributeValue("fontId", updatedFontIndex);
            updatedFormat.SetAttributeValue("applyFont", "1");
        }

        var styleIndex = FindOrAppendStyle(cellFormats, updatedFormat);
        cell.SetAttributeValue("s", styleIndex);
    }

    private static int FindOrAppendStyle(XElement collection, XElement item)
    {
        var items = collection.Elements().ToList();
        for (var index = 0; index < items.Count; index++)
        {
            if (XNode.DeepEquals(items[index], item))
            {
                return index;
            }
        }

        collection.Add(item);
        collection.SetAttributeValue("count", items.Count + 1);
        return items.Count;
    }

    private static void SetCellValue(XElement cell, string value)
    {
        cell.Elements(SpreadsheetNamespace + "f").Remove();
        cell.Elements(SpreadsheetNamespace + "v").Remove();
        cell.Elements(SpreadsheetNamespace + "is").Remove();

        if (NumberPattern().IsMatch(value)
            && decimal.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number))
        {
            cell.Attribute("t")?.Remove();
            InsertCellContent(cell, new XElement(
                SpreadsheetNamespace + "v",
                number.ToString("G", CultureInfo.InvariantCulture)));
            return;
        }

        cell.SetAttributeValue("t", "inlineStr");
        InsertCellContent(cell, new XElement(
            SpreadsheetNamespace + "is",
            new XElement(
                SpreadsheetNamespace + "t",
                new XAttribute(XNamespace.Xml + "space", "preserve"),
                value)));
    }

    private static void InsertCellContent(XElement cell, XElement content)
    {
        var extensionList = cell.Element(SpreadsheetNamespace + "extLst");
        if (extensionList is null)
        {
            cell.Add(content);
        }
        else
        {
            extensionList.AddBeforeSelf(content);
        }
    }

    private static XElement CreateCell(
        XElement sheetData,
        string address,
        (int Row, int Column) position)
    {
        var rowNumber = position.Row + 1;
        var row = sheetData.Elements(SpreadsheetNamespace + "row")
            .FirstOrDefault(item => ReadIndex(item, "r") == rowNumber);
        if (row is null)
        {
            row = new XElement(
                SpreadsheetNamespace + "row",
                new XAttribute("r", rowNumber));
            sheetData.Add(row);
        }

        var cell = new XElement(
            SpreadsheetNamespace + "c",
            new XAttribute("r", address));
        row.Add(cell);
        return cell;
    }

    private static void SortWorksheetCells(XElement sheetData)
    {
        foreach (var row in sheetData.Elements(SpreadsheetNamespace + "row").ToList())
        {
            var orderedCells = row.Elements(SpreadsheetNamespace + "c")
                .Select(cell => (Cell: cell, Position: ParseCellReference(
                    (string?)cell.Attribute("r")
                        ?? throw new InvalidDataException("A worksheet cell has no reference."))))
                .OrderBy(item => item.Position.Column)
                .Select(item => item.Cell)
                .ToList();
            foreach (var cell in row.Elements(SpreadsheetNamespace + "c").ToList())
            {
                cell.Remove();
            }
            row.Add(orderedCells);
        }

        var orderedRows = sheetData.Elements(SpreadsheetNamespace + "row")
            .OrderBy(row => ReadIndex(row, "r"))
            .ToList();
        foreach (var row in sheetData.Elements(SpreadsheetNamespace + "row").ToList())
        {
            row.Remove();
        }
        sheetData.Add(orderedRows);
    }

    private static string? NormalizeColor(string? color, string address)
    {
        if (color is null)
        {
            return null;
        }
        if (!HtmlColorPattern().IsMatch(color))
        {
            throw new InvalidDataException($"The color for cell {address} must be a six-digit hex color.");
        }

        return color[1..].ToUpperInvariant();
    }

    private static int ReadIndex(XElement element, string attributeName) =>
        int.TryParse((string?)element.Attribute(attributeName), NumberStyles.None, CultureInfo.InvariantCulture, out var index)
            ? index
            : 0;

    private static (int Row, int Column) ParseCellReference(string reference)
    {
        var column = 0;
        var offset = 0;
        while (offset < reference.Length && char.IsLetter(reference[offset]))
        {
            var letter = char.ToUpperInvariant(reference[offset]);
            if (letter is < 'A' or > 'Z')
            {
                throw new InvalidDataException($"The worksheet cell reference '{reference}' is invalid.");
            }
            column = column * 26 + letter - 'A' + 1;
            if (column > MaximumColumnsPerSheet)
            {
                throw new InvalidDataException($"The worksheet cell reference '{reference}' is outside supported limits.");
            }
            offset++;
        }

        if (offset == 0
            || offset == reference.Length
            || !int.TryParse(reference.AsSpan(offset), NumberStyles.None, CultureInfo.InvariantCulture, out var row)
            || reference[offset] == '0'
            || row < 1
            || row > MaximumRowsPerSheet
            || column < 1
            || column > MaximumColumnsPerSheet)
        {
            throw new InvalidDataException($"The worksheet cell reference '{reference}' is outside supported limits.");
        }

        return (row - 1, column - 1);
    }

    private static XDocument LoadXml(ZipArchive archive, string path)
    {
        var entry = archive.GetEntry(path)
            ?? throw new InvalidDataException($"The workbook is missing '{path}'.");
        using var stream = entry.Open();
        return XDocument.Load(stream);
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
        return string.Join('/', segments);
    }

    private sealed record ParsedUpdate(
        WorkbookCellUpdate Update,
        (int Row, int Column) Position,
        string? FillColor,
        string? FontColor)
    {
        public string Address => Update.Address.ToUpperInvariant();
    }
}
