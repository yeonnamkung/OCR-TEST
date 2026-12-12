using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using ExcelDataReader;
using OpenMcdf;
using PDFtoImage;
using SkiaSharp;

namespace OcrApi;

public sealed class UnsupportedException(string message) : Exception(message);
public sealed class ExtractException(string message) : Exception(message);

public sealed class Extractor(Tesseract tesseract)
{
    static readonly HashSet<string> Images = [".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".gif", ".webp"];

    public async Task<string> ExtractAsync(string fileName, Stream input, CancellationToken ct)
    {
        var ext = Path.GetExtension(fileName).ToLowerInvariant();
        // Seekable copy: zip, OLE and PDF readers all need it.
        var ms = new MemoryStream();
        await input.CopyToAsync(ms, ct);
        ms.Position = 0;
        try
        {
            return ext switch
            {
                _ when Images.Contains(ext) => await OcrFirst(() => OcrBytes(ms, ct)),
                ".pdf" => await OcrFirst(() => Pdf(ms, ct)),
                ".docx" or ".pptx" or ".hwpx" => Ooxml(ms, ext),
                ".xlsx" or ".xls" => Sheets(ms),
                ".hwp" => Hwp(ms),
                ".doc" => Doc(ms),
                ".ppt" => Ppt(ms),
                _ => throw new UnsupportedException($"Unsupported file type: {(ext == "" ? fileName : ext)}")
            };
        }
        catch (Exception e) when (e is not (UnsupportedException or ExtractException or TesseractUnavailableException or OperationCanceledException))
        {
            throw new UnsupportedException($"Cannot read {fileName}: {e.Message}");
        }
    }

    async Task<string> OcrFirst(Func<Task<string>> ocr) { await tesseract.EnsureAsync(); return await ocr(); }

    async Task<string> OcrBytes(Stream s, CancellationToken ct, string ext = ".img")
    {
        var path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ext);
        try
        {
            await File.WriteAllBytesAsync(path, ((MemoryStream)s).ToArray(), ct);
            return await tesseract.OcrAsync(path, ct);
        }
        finally { File.Delete(path); }
    }

    async Task<string> Pdf(MemoryStream pdf, CancellationToken ct)
    {
        var pages = new List<string>();
        foreach (var bmp in Conversion.ToImages(pdf, options: new(Dpi: 300)))
        {
            using (bmp)
            {
                var png = new MemoryStream();
                bmp.Encode(png, SKEncodedImageFormat.Png, 100);
                pages.Add(await OcrBytes(png, ct, ".png"));
            }
        }
        return string.Join("\f", pages);
    }

    // docx, pptx and hwpx are zips of XML where text lives in <t> elements inside <p> paragraphs.
    static string Ooxml(Stream s, string ext, bool markdown = false)
    {
        using var zip = new ZipArchive(s, ZipArchiveMode.Read);
        var prefix = ext switch { ".docx" => "word/document", ".pptx" => "ppt/slides/slide", _ => "Contents/section" };
        var parts = zip.Entries.Where(e => e.FullName.StartsWith(prefix) && e.FullName.EndsWith(".xml"))
            .OrderBy(e => e.FullName.Length).ThenBy(e => e.FullName, StringComparer.Ordinal); // slide2 before slide10
        var sb = new StringBuilder();
        foreach (var e in parts)
        {
            using var es = e.Open();
            Walk(XDocument.Load(es).Root!, sb, markdown ? ImageResolver(zip, e.FullName, ext) : null);
            sb.Append(markdown ? "\n\n---\n\n" : "\f");
        }
        return sb.ToString().Trim('\f', '\n', '-');
    }

    static string DataUri(string name, byte[] data)
    {
        var mime = Path.GetExtension(name).ToLowerInvariant() switch
        {
            ".png" => "image/png", ".jpg" or ".jpeg" => "image/jpeg", ".gif" => "image/gif", ".bmp" => "image/bmp",
            ".tif" or ".tiff" => "image/tiff", ".webp" => "image/webp", ".svg" => "image/svg+xml", var x => "image/" + x.TrimStart('.')
        };
        return $"![](data:{mime};base64,{Convert.ToBase64String(data)})";
    }

    // Maps a picture element in docx/pptx (a:blip r:embed -> relationship) or hwpx (hc:img binaryItemIDRef -> BinData/<id>.*) to a data URI.
    static Func<XElement, string?> ImageResolver(ZipArchive zip, string part, string ext)
    {
        byte[]? Read(string path)
        {
            var entry = zip.GetEntry(path);
            if (entry == null) return null;
            using var s = entry.Open(); var ms = new MemoryStream(); s.CopyTo(ms); return ms.ToArray();
        }
        if (ext == ".hwpx")
            return el =>
            {
                var id = el.Name.LocalName == "img" ? (string?)el.Attribute("binaryItemIDRef") : null;
                var entry = id == null ? null : zip.Entries.FirstOrDefault(x => x.FullName.StartsWith("BinData/") && Path.GetFileNameWithoutExtension(x.Name).Equals(id, StringComparison.OrdinalIgnoreCase));
                return entry == null ? null : DataUri(entry.Name, Read(entry.FullName)!);
            };
        var dir = Path.GetDirectoryName(part)!.Replace('\\', '/');
        var relsEntry = zip.GetEntry($"{dir}/_rels/{Path.GetFileName(part)}.rels");
        var rels = new Dictionary<string, string>();
        if (relsEntry != null)
        {
            using var rs = relsEntry.Open();
            foreach (var r in XDocument.Load(rs).Root!.Elements())
                rels[(string)r.Attribute("Id")!] = (string)r.Attribute("Target")!;
        }
        return el =>
        {
            if (el.Name.LocalName != "blip") return null;
            var id = el.Attributes().FirstOrDefault(a => a.Name.LocalName == "embed")?.Value;
            if (id == null || !rels.TryGetValue(id, out var target)) return null;
            var full = target.StartsWith('/') ? target.TrimStart('/') : Path.GetFullPath("/" + dir + "/" + target).TrimStart('/');
            return Read(full) is { } data ? DataUri(full, data) : null;
        };
    }

    public Task<string> MarkdownAsync(string fileName, Stream input)
    {
        var ext = Path.GetExtension(fileName).ToLowerInvariant();
        var ms = new MemoryStream(); input.CopyTo(ms); ms.Position = 0;
        try
        {
            return Task.FromResult(ext switch
            {
                ".docx" or ".pptx" or ".hwpx" => Ooxml(ms, ext, markdown: true),
                ".hwp" => Hwp(ms, markdown: true),
                _ => throw new UnsupportedException($"Markdown with images is supported for docx, pptx, hwpx, hwp, not {ext}.")
            });
        }
        catch (Exception e) when (e is not (UnsupportedException or ExtractException or OperationCanceledException))
        {
            throw new UnsupportedException($"Cannot read {fileName}: {e.Message}");
        }
    }

    static void Walk(XElement el, StringBuilder sb, Func<XElement, string?>? image = null)
    {
        if (image?.Invoke(el) is { } md) { sb.Append('\n').Append(md).Append('\n'); return; }
        switch (el.Name.LocalName)
        {
            case "t": sb.Append(string.Concat(el.Nodes().OfType<XText>().Select(t => t.Value))); return;
            case "tab": sb.Append('\t'); return;
            case "br" or "lineBreak": sb.Append('\n'); return;
        }
        foreach (var c in el.Elements()) Walk(c, sb, image);
        if (el.Name.LocalName == "p") sb.Append('\n');
    }

    static string Sheets(Stream s)
    {
        using var r = ExcelReaderFactory.CreateReader(s);
        var sb = new StringBuilder();
        do
        {
            while (r.Read())
                sb.AppendLine(string.Join('\t', Enumerable.Range(0, r.FieldCount).Select(i => r.GetValue(i)?.ToString())));
            sb.Append('\f');
        } while (r.NextResult());
        return sb.ToString().Trim('\f');
    }

    // HWP 5: OLE file; BodyText/SectionN holds (optionally deflated) records; tag 0x43 is paragraph text.
    static string Hwp(Stream s, bool markdown = false)
    {
        using var root = RootStorage.Open(s);
        var header = ReadAll(root.OpenStream("FileHeader"));
        var flags = BitConverter.ToUInt32(header, 36);
        if ((flags & 2) != 0) throw new UnsupportedException("Password-protected HWP is not supported.");
        if ((flags & 4) != 0) throw new UnsupportedException("Distribution-only HWP is not supported.");
        var pics = new Dictionary<int, string>();
        if (markdown)
            foreach (var (name, data) in DocImages.Extract(".hwp", new MemoryStream(((MemoryStream)s).ToArray())))
                if (name.StartsWith("BIN") && int.TryParse(Path.GetFileNameWithoutExtension(name)[3..], System.Globalization.NumberStyles.HexNumber, null, out var id))
                    pics[id] = DataUri(name, data);
        var body = root.OpenStorage("BodyText");
        var sections = body.EnumerateEntries().Where(e => e.Name.StartsWith("Section")).OrderBy(e => e.Name.Length).ThenBy(e => e.Name, StringComparer.Ordinal);
        var sb = new StringBuilder();
        foreach (var sec in sections)
        {
            var data = ReadAll(body.OpenStream(sec.Name));
            if ((flags & 1) != 0) data = Inflate(data);
            for (int p = 0; p + 4 <= data.Length;)
            {
                var h = BitConverter.ToUInt32(data, p); p += 4;
                int size = (int)(h >> 20);
                if (size == 0xFFF) { size = (int)BitConverter.ToUInt32(data, p); p += 4; }
                if ((h & 0x3FF) == 0x43) HwpText(data.AsSpan(p, size), sb);
                // SHAPE_COMPONENT_PICTURE: the BinData id sits at byte 71 of the record
                else if (markdown && (h & 0x3FF) == 0x55 && size >= 73 && pics.TryGetValue(BitConverter.ToUInt16(data, p + 71), out var pic))
                    sb.Append('\n').Append(pic).Append('\n');
                p += size;
            }
        }
        return sb.ToString();
    }

    static void HwpText(ReadOnlySpan<byte> b, StringBuilder sb)
    {
        for (int i = 0; i + 1 < b.Length; i += 2)
        {
            char c = (char)(b[i] | b[i + 1] << 8);
            if (c >= 32) sb.Append(c);
            else if (c == 13) sb.Append('\n');
            else if (c == 9) { sb.Append('\t'); i += 14; }
            else if (c is '\0' or '\n' || (c >= 24 && c <= 31)) { }
            else i += 14; // inline/extended control occupies 8 UTF-16 units
        }
    }

    // Word 97-2003: text is split into pieces described by the piece table in the 0Table/1Table stream.
    static string Doc(Stream s)
    {
        using var root = RootStorage.Open(s);
        var wd = ReadAll(root.OpenStream("WordDocument"));
        var table = ReadAll(root.OpenStream((BitConverter.ToUInt16(wd, 0x0A) & 0x0200) != 0 ? "1Table" : "0Table"));
        int fcClx = BitConverter.ToInt32(wd, 0x1A2), ccpText = BitConverter.ToInt32(wd, 0x4C);
        int p = fcClx;
        while (table[p] == 1) p += 3 + BitConverter.ToUInt16(table, p + 1); // skip Prc entries
        if (table[p] != 2) throw new UnsupportedException("Unsupported .doc structure.");
        int lcb = BitConverter.ToInt32(table, p + 1); p += 5;
        int n = (lcb - 4) / 12;
        var sb = new StringBuilder();
        for (int i = 0; i < n; i++)
        {
            int cpStart = BitConverter.ToInt32(table, p + 4 * i), cpEnd = BitConverter.ToInt32(table, p + 4 * (i + 1));
            int fc = BitConverter.ToInt32(table, p + 4 * (n + 1) + 8 * i + 2);
            int len = Math.Min(cpEnd, ccpText) - cpStart;
            if (len <= 0) break;
            sb.Append((fc & 0x40000000) != 0
                ? Encoding.Latin1.GetString(wd, (fc & 0x3FFFFFFF) / 2, len)
                : Encoding.Unicode.GetString(wd, fc, len * 2));
        }
        return sb.ToString().Replace('\r', '\n').Replace('\a', '\t').Replace("\u0007", "");
    }

    // PowerPoint 97-2003: walk the record tree, collecting TextCharsAtom (UTF-16) and TextBytesAtom (Latin-1).
    static string Ppt(Stream s)
    {
        using var root = RootStorage.Open(s);
        var data = ReadAll(root.OpenStream("PowerPoint Document"));
        var sb = new StringBuilder();
        PptRecords(data, 0, data.Length, sb);
        return sb.ToString();
    }

    static void PptRecords(byte[] d, int start, int end, StringBuilder sb)
    {
        for (int p = start; p + 8 <= end;)
        {
            int ver = d[p] & 0xF, type = BitConverter.ToUInt16(d, p + 2), len = BitConverter.ToInt32(d, p + 4);
            p += 8;
            if (len < 0 || p + len > end) return;
            if (type == 0x03F8) { } // MainMaster: placeholder text only
            else if (ver == 0xF) PptRecords(d, p, p + len, sb);
            else if (type == 0x0FA0) sb.Append(Encoding.Unicode.GetString(d, p, len & ~1).Replace('\r', '\n')).Append('\n');
            else if (type == 0x0FA8) sb.Append(Encoding.Latin1.GetString(d, p, len).Replace('\r', '\n')).Append('\n');
            p += len;
        }
    }

    static byte[] ReadAll(Stream s) { using (s) { var ms = new MemoryStream(); s.CopyTo(ms); return ms.ToArray(); } }

    static byte[] Inflate(byte[] data)
    {
        using var ds = new DeflateStream(new MemoryStream(data), CompressionMode.Decompress);
        var ms = new MemoryStream(); ds.CopyTo(ms); return ms.ToArray();
    }
}
