namespace ExcelRichEditPoc.Models;

public sealed record WorkbookCellUpdate(
    string Address,
    string? Value,
    string? FillColor,
    string? FontColor);

public sealed record WorkbookEditRequest(
    string Sheet,
    string ExpectedVersion,
    IReadOnlyList<WorkbookCellUpdate> Cells);
