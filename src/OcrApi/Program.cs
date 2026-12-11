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

app.Run();

public partial class Program { }
