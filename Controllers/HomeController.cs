using System.Diagnostics;
using System.Security.Cryptography;
using ExcelRichEditPoc.Models;
using Microsoft.AspNetCore.Mvc;

namespace ExcelRichEditPoc.Controllers;

public class HomeController : Controller
{
    private static readonly SemaphoreSlim WorkbookWriteLock = new(1, 1);
    private readonly ILogger<HomeController> _logger;
    private readonly IWebHostEnvironment _environment;

    public HomeController(ILogger<HomeController> logger, IWebHostEnvironment environment)
    {
        _logger = logger;
        _environment = environment;
    }

    public IActionResult Index()
    {
        return View();
    }

    public IActionResult Privacy()
    {
        return View();
    }

    [HttpGet]
    public async Task<IActionResult> Workbook(string? since, CancellationToken cancellationToken)
    {
        var workbookPath = Path.Combine(_environment.WebRootPath, "Book1.xlsx");

        try
        {
            var workbookBytes = await ReadWorkbookBytesAsync(workbookPath, cancellationToken);
            var version = Convert.ToHexString(SHA256.HashData(workbookBytes));
            if (string.Equals(since, version, StringComparison.OrdinalIgnoreCase))
            {
                return NoContent();
            }

            if (!string.IsNullOrEmpty(since))
            {
                return Json(new { version });
            }

            return Json(new
            {
                version,
                html = ExcelWorkbookReader.ToHtml(workbookBytes)
            });
        }
        catch (IOException exception)
        {
            _logger.LogWarning(exception, "Could not read the Excel workbook at {WorkbookPath}.", workbookPath);
            return Problem(
                title: "The Excel workbook is temporarily unavailable.",
                statusCode: StatusCodes.Status503ServiceUnavailable);
        }
        catch (InvalidDataException exception)
        {
            _logger.LogWarning(exception, "The Excel workbook at {WorkbookPath} could not be imported.", workbookPath);
            return Problem(
                title: "The Excel workbook is invalid or is still being saved.",
                statusCode: StatusCodes.Status422UnprocessableEntity);
        }
        catch (System.Xml.XmlException exception)
        {
            _logger.LogWarning(exception, "The Excel workbook at {WorkbookPath} contains invalid XML.", workbookPath);
            return Problem(
                title: "The Excel workbook is invalid or is still being saved.",
                statusCode: StatusCodes.Status422UnprocessableEntity);
        }
    }

    [HttpGet]
    public async Task<IActionResult> WorkbookSheets(CancellationToken cancellationToken)
    {
        var workbookPath = Path.Combine(_environment.WebRootPath, "Book1.xlsx");
        try
        {
            var workbookBytes = await ReadWorkbookBytesAsync(workbookPath, cancellationToken);
            return Json(new
            {
                version = Convert.ToHexString(SHA256.HashData(workbookBytes)),
                sheets = ExcelWorkbookReader.GetSheetNames(workbookBytes)
            });
        }
        catch (IOException exception)
        {
            _logger.LogWarning(exception, "Could not read the Excel workbook at {WorkbookPath}.", workbookPath);
            return Problem(
                title: "The Excel workbook is temporarily unavailable.",
                statusCode: StatusCodes.Status503ServiceUnavailable);
        }
        catch (InvalidDataException exception)
        {
            _logger.LogWarning(exception, "The Excel workbook at {WorkbookPath} could not be read.", workbookPath);
            return Problem(
                title: "The Excel workbook is invalid or is still being saved.",
                statusCode: StatusCodes.Status422UnprocessableEntity);
        }
        catch (System.Xml.XmlException exception)
        {
            _logger.LogWarning(exception, "The Excel workbook at {WorkbookPath} contains invalid XML.", workbookPath);
            return Problem(
                title: "The Excel workbook is invalid or is still being saved.",
                statusCode: StatusCodes.Status422UnprocessableEntity);
        }
    }

    [HttpGet]
    public async Task<IActionResult> WorkbookPreview(
        [FromQuery] string? sheet,
        CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(sheet))
        {
            return BadRequest(new ProblemDetails
            {
                Title = "Choose a worksheet to preview.",
                Status = StatusCodes.Status400BadRequest
            });
        }

        var workbookPath = Path.Combine(_environment.WebRootPath, "Book1.xlsx");
        try
        {
            var workbookBytes = await ReadWorkbookBytesAsync(workbookPath, cancellationToken);
            return Json(new
            {
                version = Convert.ToHexString(SHA256.HashData(workbookBytes)),
                html = ExcelWorkbookReader.ToPreviewHtml(workbookBytes, sheet)
            });
        }
        catch (IOException exception)
        {
            _logger.LogWarning(exception, "Could not read the Excel workbook at {WorkbookPath}.", workbookPath);
            return Problem(
                title: "The Excel workbook is temporarily unavailable.",
                statusCode: StatusCodes.Status503ServiceUnavailable);
        }
        catch (InvalidDataException exception)
        {
            _logger.LogWarning(exception, "The Excel worksheet {Sheet} could not be previewed.", sheet);
            return Problem(
                title: exception.Message,
                statusCode: StatusCodes.Status400BadRequest);
        }
        catch (System.Xml.XmlException exception)
        {
            _logger.LogWarning(exception, "The Excel workbook at {WorkbookPath} contains invalid XML.", workbookPath);
            return Problem(
                title: "The Excel workbook is invalid or is still being saved.",
                statusCode: StatusCodes.Status422UnprocessableEntity);
        }
    }

    [HttpGet]
    public async Task<IActionResult> WorkbookTable(
        [FromQuery] string? sheet,
        [FromQuery] string? range,
        CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(sheet) || string.IsNullOrWhiteSpace(range))
        {
            return BadRequest(new ProblemDetails
            {
                Title = "Choose a worksheet and enter a cell range, for example A1:D8.",
                Status = StatusCodes.Status400BadRequest
            });
        }

        var workbookPath = Path.Combine(_environment.WebRootPath, "Book1.xlsx");
        try
        {
            var workbookBytes = await ReadWorkbookBytesAsync(workbookPath, cancellationToken);
            return Json(new
            {
                version = Convert.ToHexString(SHA256.HashData(workbookBytes)),
                html = ExcelWorkbookReader.ToTableHtml(workbookBytes, sheet, range)
            });
        }
        catch (IOException exception)
        {
            _logger.LogWarning(exception, "Could not read the Excel workbook at {WorkbookPath}.", workbookPath);
            return Problem(
                title: "The Excel workbook is temporarily unavailable.",
                statusCode: StatusCodes.Status503ServiceUnavailable);
        }
        catch (InvalidDataException exception)
        {
            _logger.LogWarning(exception, "The Excel range {Sheet}!{Range} could not be imported.", sheet, range);
            return Problem(
                title: exception.Message,
                statusCode: StatusCodes.Status400BadRequest);
        }
        catch (System.Xml.XmlException exception)
        {
            _logger.LogWarning(exception, "The Excel workbook at {WorkbookPath} contains invalid XML.", workbookPath);
            return Problem(
                title: "The Excel workbook is invalid or is still being saved.",
                statusCode: StatusCodes.Status422UnprocessableEntity);
        }
    }

    [HttpPost]
    [ValidateAntiForgeryToken]
    public async Task<IActionResult> UpdateWorkbookCells(
        [FromBody] WorkbookEditRequest? request,
        CancellationToken cancellationToken)
    {
        if (request is null
            || string.IsNullOrWhiteSpace(request.Sheet)
            || string.IsNullOrWhiteSpace(request.ExpectedVersion)
            || request.Cells is null
            || request.Cells.Count is < 1 or > 20000)
        {
            return BadRequest(new ProblemDetails
            {
                Title = "Provide a worksheet, the current workbook version, and between 1 and 20,000 cell changes.",
                Status = StatusCodes.Status400BadRequest
            });
        }

        var workbookPath = Path.Combine(_environment.WebRootPath, "Book1.xlsx");
        string? temporaryPath = null;
        await WorkbookWriteLock.WaitAsync(cancellationToken);
        try
        {
            var workbookBytes = await ReadWorkbookBytesAsync(workbookPath, cancellationToken);
            var currentVersion = Convert.ToHexString(SHA256.HashData(workbookBytes));
            if (!string.Equals(request.ExpectedVersion, currentVersion, StringComparison.OrdinalIgnoreCase))
            {
                return Conflict(new ProblemDetails
                {
                    Title = "The workbook changed after this preview loaded. It has been reloaded; apply your change again.",
                    Status = StatusCodes.Status409Conflict
                });
            }

            var result = ExcelWorkbookEditor.ApplyUpdates(workbookBytes, request.Sheet, request.Cells);
            temporaryPath = Path.Combine(
                _environment.ContentRootPath,
                $".Book1-{Guid.NewGuid():N}.xlsx.tmp");
            await System.IO.File.WriteAllBytesAsync(temporaryPath, result.WorkbookBytes, cancellationToken);
            System.IO.File.Move(temporaryPath, workbookPath, overwrite: true);
            temporaryPath = null;

            return Json(new
            {
                version = Convert.ToHexString(SHA256.HashData(result.WorkbookBytes)),
                updatedCells = result.UpdatedCells
            });
        }
        catch (InvalidDataException exception)
        {
            _logger.LogWarning(exception, "The Excel workbook edit request was invalid for sheet {Sheet}.", request.Sheet);
            return BadRequest(new ProblemDetails
            {
                Title = exception.Message,
                Status = StatusCodes.Status400BadRequest
            });
        }
        catch (System.Xml.XmlException exception)
        {
            _logger.LogWarning(exception, "The Excel workbook at {WorkbookPath} contains invalid XML.", workbookPath);
            return Problem(
                title: "The Excel workbook is invalid or is still being saved.",
                statusCode: StatusCodes.Status422UnprocessableEntity);
        }
        catch (IOException exception)
        {
            _logger.LogWarning(exception, "Could not save the Excel workbook at {WorkbookPath}.", workbookPath);
            return Problem(
                title: "Could not save Book1.xlsx. Close it in Excel and try again.",
                statusCode: StatusCodes.Status423Locked);
        }
        catch (UnauthorizedAccessException exception)
        {
            _logger.LogError(exception, "The application cannot write the Excel workbook at {WorkbookPath}.", workbookPath);
            return Problem(
                title: "The application does not have permission to update Book1.xlsx.",
                statusCode: StatusCodes.Status500InternalServerError);
        }
        finally
        {
            if (temporaryPath is not null)
            {
                try
                {
                    System.IO.File.Delete(temporaryPath);
                }
                catch (IOException exception)
                {
                    _logger.LogWarning(exception, "Could not remove temporary workbook file {TemporaryPath}.", temporaryPath);
                }
                catch (UnauthorizedAccessException exception)
                {
                    _logger.LogWarning(exception, "Could not remove temporary workbook file {TemporaryPath}.", temporaryPath);
                }
            }

            WorkbookWriteLock.Release();
        }
    }

    [HttpPost]
    public async Task<IActionResult> WorkbookTables(
        [FromBody] IReadOnlyList<WorkbookRangeRequest>? ranges,
        CancellationToken cancellationToken)
    {
        if (ranges is null || ranges.Count is < 1 or > 50
            || ranges.Any(range =>
                string.IsNullOrWhiteSpace(range.Sheet)
                || string.IsNullOrWhiteSpace(range.Range)))
        {
            return BadRequest(new ProblemDetails
            {
                Title = "Provide between 1 and 50 worksheet ranges.",
                Status = StatusCodes.Status400BadRequest
            });
        }

        var workbookPath = Path.Combine(_environment.WebRootPath, "Book1.xlsx");
        try
        {
            var workbookBytes = await ReadWorkbookBytesAsync(workbookPath, cancellationToken);
            var tables = ranges.Select(range => new
                {
                    range.Sheet,
                    range.Range,
                    html = ExcelWorkbookReader.ToTableHtml(workbookBytes, range.Sheet, range.Range)
                })
                .ToList();
            return Json(new
            {
                version = Convert.ToHexString(SHA256.HashData(workbookBytes)),
                tables
            });
        }
        catch (IOException exception)
        {
            _logger.LogWarning(exception, "Could not read the Excel workbook at {WorkbookPath}.", workbookPath);
            return Problem(
                title: "The Excel workbook is temporarily unavailable.",
                statusCode: StatusCodes.Status503ServiceUnavailable);
        }
        catch (InvalidDataException exception)
        {
            _logger.LogWarning(exception, "A linked Excel range could not be refreshed.");
            return Problem(
                title: exception.Message,
                statusCode: StatusCodes.Status400BadRequest);
        }
        catch (System.Xml.XmlException exception)
        {
            _logger.LogWarning(exception, "The Excel workbook at {WorkbookPath} contains invalid XML.", workbookPath);
            return Problem(
                title: "The Excel workbook is invalid or is still being saved.",
                statusCode: StatusCodes.Status422UnprocessableEntity);
        }
    }

    [HttpPost]
    public IActionResult RichEditImageUpload()
    {
        try
        {
            var file = Request.Form.Files[0];
            if (file == null || file.Length == 0)
            {
                return BadRequest("No file uploaded.");
            }

            var uploadsFolder = Path.Combine(_environment.WebRootPath, "uploads");
            Directory.CreateDirectory(uploadsFolder);

            var fileName = $"{Guid.NewGuid():N}_{Path.GetFileName(file.FileName)}";
            var filePath = Path.Combine(uploadsFolder, fileName);

            using (var stream = new FileStream(filePath, FileMode.Create))
            {
                file.CopyTo(stream);
            }

            var imageUrl = $"{Request.Scheme}://{Request.Host}/uploads/{fileName}";
            return Content(imageUrl, "text/plain");
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Failed to upload image for RichEdit.");
            return StatusCode(500, ex.Message);
        }
    }

    [ResponseCache(Duration = 0, Location = ResponseCacheLocation.None, NoStore = true)]
    public IActionResult Error()
    {
        return View(new ErrorViewModel { RequestId = Activity.Current?.Id ?? HttpContext.TraceIdentifier });
    }

    private static async Task<byte[]> ReadWorkbookBytesAsync(string workbookPath, CancellationToken cancellationToken)
    {
        await using var stream = new FileStream(
            workbookPath,
            FileMode.Open,
            FileAccess.Read,
            FileShare.ReadWrite | FileShare.Delete,
            bufferSize: 81920,
            useAsync: true);
        using var memoryStream = new MemoryStream();
        await stream.CopyToAsync(memoryStream, cancellationToken);
        return memoryStream.ToArray();
    }
}
