// A web endpoint that converts an uploaded document to PDF:
//   curl -F file=@report.docx http://localhost:5000/convert -o report.pdf
// Fonts: put .ttf/.otf files in ./fonts (the Dockerfile copies them) for output that does not depend on the server.
using DotOffice;

var builder = WebApplication.CreateBuilder(args);
builder.Services.AddSingleton(_ =>
{
    var fonts = new FontCollection();
    if (Directory.Exists("fonts")) fonts.AddDirectory("fonts");
    return fonts;
});
var app = builder.Build();

// Conversion is CPU-bound and runs on the calling thread; this bounds how many run at once.
var slots = new SemaphoreSlim(Environment.ProcessorCount);

app.MapPost("/convert", async (IFormFile file, FontCollection fonts, HttpContext http, CancellationToken ct) =>
{
    if (!DocumentConverter.TryGetFormat(file.FileName, out var format) || format == DocumentFormat.Pdf)
        return Results.BadRequest($"'{file.FileName}' is not a document DotOffice converts.");

    var warnings = new ConversionWarningList();
    var options = new ConvertOptions
    {
        Fonts = fonts,
        UseSystemFonts = fonts.Count == 0,
        Warnings = warnings,
        MaxPages = 500,
    };
    // A request may take at most a minute of work.
    using var timeout = CancellationTokenSource.CreateLinkedTokenSource(ct);
    timeout.CancelAfter(TimeSpan.FromMinutes(1));

    var pdf = new MemoryStream();
    await slots.WaitAsync(timeout.Token);
    try
    {
        await using var input = file.OpenReadStream();
        await Task.Run(() => DocumentConverter.ConvertAsync(input, pdf, format, DocumentFormat.Pdf, options, timeout.Token), timeout.Token);
    }
    catch (NotSupportedException e) { return Results.Problem(e.Message, statusCode: StatusCodes.Status415UnsupportedMediaType); }
    catch (InvalidDataException e) { return Results.Problem(e.Message, statusCode: StatusCodes.Status422UnprocessableEntity); }
    catch (OperationCanceledException) when (!ct.IsCancellationRequested) { return Results.Problem("The conversion took too long.", statusCode: StatusCodes.Status503ServiceUnavailable); }
    finally { slots.Release(); }

    http.Response.Headers["X-Conversion-Warnings"] = warnings.Warnings.Count.ToString();
    pdf.Position = 0;
    return Results.File(pdf, "application/pdf", Path.ChangeExtension(file.FileName, ".pdf"));
}).DisableAntiforgery();

app.Run();
