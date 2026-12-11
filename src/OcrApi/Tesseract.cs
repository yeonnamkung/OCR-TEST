using System.Diagnostics;
using Microsoft.Extensions.Options;

namespace OcrApi;

public sealed class TesseractOptions
{
    public string Path { get; set; } = "tesseract";
    public string TessdataDir { get; set; } = "";
    public string Language { get; set; } = "kor+eng";
}

public sealed class TesseractUnavailableException(string message) : Exception(message);

public sealed class Tesseract(IOptions<TesseractOptions> options)
{
    readonly TesseractOptions _o = Resolve(options.Value);

    // Relative paths with a folder part (tesseract\\tesseract.exe, tessdata) are relative to the app folder, not the shell's cwd.
    static TesseractOptions Resolve(TesseractOptions o)
    {
        var app = System.IO.Path.GetDirectoryName(Environment.ProcessPath) ?? AppContext.BaseDirectory;
        string Abs(string p) => p == "" || System.IO.Path.IsPathRooted(p) ? p : System.IO.Path.Combine(app, p);
        return new() { Path = o.Path.IndexOfAny(['/', '\\']) < 0 ? o.Path : Abs(o.Path), TessdataDir = Abs(o.TessdataDir), Language = o.Language };
    }

    ProcessStartInfo Psi(params string[] args)
    {
        var psi = new ProcessStartInfo(_o.Path)
        {
            RedirectStandardOutput = true, RedirectStandardError = true,
            // tesseract writes UTF-8; without this Windows decodes with the system codepage (CP949) and Korean turns to garbage
            StandardOutputEncoding = System.Text.Encoding.UTF8, StandardErrorEncoding = System.Text.Encoding.UTF8
        };
        foreach (var a in args) psi.ArgumentList.Add(a);
        if (_o.TessdataDir != "") { psi.ArgumentList.Add("--tessdata-dir"); psi.ArgumentList.Add(_o.TessdataDir); }
        return psi;
    }

    /// <summary>Returns a problem description, or null when tesseract and the configured languages work.</summary>
    public async Task<string?> CheckAsync()
    {
        try
        {
            var langs = (await Run(Psi("--list-langs"), default)).Split('\n').Select(l => l.Trim()).ToHashSet();
            var missing = _o.Language.Split('+').Where(l => !langs.Contains(l)).ToList();
            return missing.Count == 0 ? null : $"Tesseract language data missing: {string.Join(", ", missing)}";
        }
        catch (System.ComponentModel.Win32Exception)
        {
            return $"Tesseract not found at '{_o.Path}'. Install Tesseract, or set Tesseract:Path in appsettings.json to its full path.";
        }
        catch (Exception e) { return $"Tesseract not usable: {e.Message}"; }
    }

    /// <summary>Fail fast, before rendering or reading the upload, when OCR cannot run.</summary>
    public async Task EnsureAsync()
    {
        if (await CheckAsync() is { } problem) throw new TesseractUnavailableException(problem);
    }

    public Task<string> OcrAsync(string imagePath, CancellationToken ct) =>
        Run(Psi(imagePath, "stdout", "-l", _o.Language), ct);

    static async Task<string> Run(ProcessStartInfo psi, CancellationToken ct)
    {
        using var p = Process.Start(psi) ?? throw new ExtractException("Cannot start tesseract.");
        var err = p.StandardError.ReadToEndAsync(ct);
        var output = await p.StandardOutput.ReadToEndAsync(ct);
        await p.WaitForExitAsync(ct);
        // older versions print --list-langs to stderr; success is judged by exit code
        return p.ExitCode == 0 ? output : throw new ExtractException($"tesseract failed: {await err}");
    }
}
