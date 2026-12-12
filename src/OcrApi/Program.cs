using OcrApi;

System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance); // legacy .xls codepages
var builder = WebApplication.CreateBuilder(args);
builder.Services.Configure<TesseractOptions>(builder.Configuration.GetSection("Tesseract"));
builder.Services.AddSingleton<Tesseract>();
builder.Services.AddSingleton<Extractor>();
var app = builder.Build();

// 503 when the tesseract binary or language data is missing, so a broken install is visible.
app.MapGet("/health", async (Tesseract t) =>
    await t.CheckAsync() is { } problem ? Results.Problem(problem, statusCode: 503) : Results.Ok());

// Test page for choosing a file in the browser.
app.MapGet("/", () => Results.Content(
    new StreamReader(typeof(Program).Assembly.GetManifestResourceStream("OcrApi.index.html")!).ReadToEnd(), "text/html; charset=utf-8"));

// POST multipart/form-data, field "file" -> { text }
app.MapPost("/extract", async (IFormFile file, Extractor x, CancellationToken ct) =>
{
    try
    {
        await using var s = file.OpenReadStream();
        return Results.Ok(new { text = await x.ExtractAsync(file.FileName, s, ct) });
    }
    catch (UnsupportedException e) { return Results.BadRequest(new { error = e.Message }); }
    catch (TesseractUnavailableException e) { return Results.Problem(e.Message, statusCode: 503); }
    catch (ExtractException e) { return Results.Problem(e.Message, statusCode: 500); }
}).DisableAntiforgery();

// POST multipart "file" -> markdown text with the pictures embedded in place as base64 data URIs
app.MapPost("/markdown", async (IFormFile file, Extractor x) =>
{
    try
    {
        await using var s = file.OpenReadStream();
        return Results.Text(await x.MarkdownAsync(file.FileName, s), "text/markdown; charset=utf-8");
    }
    catch (UnsupportedException e) { return Results.BadRequest(new { error = e.Message }); }
}).DisableAntiforgery();

// POST multipart "file" -> zip of the images embedded in the document (no OCR)
app.MapPost("/images", async (IFormFile file) =>
{
    var ext = Path.GetExtension(file.FileName).ToLowerInvariant();
    try
    {
        var ms = new MemoryStream();
        await using (var s = file.OpenReadStream()) await s.CopyToAsync(ms);
        ms.Position = 0;
        var images = DocImages.Extract(ext, ms);
        return images.Count == 0
            ? Results.NotFound(new { error = "No images in this document." })
            : Results.File(DocImages.ToZip(images), "application/zip", "images.zip");
    }
    catch (UnsupportedException e) { return Results.BadRequest(new { error = e.Message }); }
    catch (Exception e) when (e is InvalidDataException or IOException or ArgumentException or IndexOutOfRangeException)
    { return Results.BadRequest(new { error = $"Cannot read {file.FileName}: {e.Message}" }); }
}).DisableAntiforgery();

app.Run();

public partial class Program { }
