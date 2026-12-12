using System.IO.Compression;
using OpenMcdf;

namespace OcrApi;

/// <summary>Pulls the embedded picture files out of a document, unchanged. No OCR.</summary>
public static class DocImages
{
    static readonly HashSet<string> ImageExt = [".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".webp", ".emf", ".wmf", ".svg"];

    public static List<(string Name, byte[] Data)> Extract(string ext, Stream s) => ext switch
    {
        ".docx" => Zip(s, "word/media/"),
        ".pptx" => Zip(s, "ppt/media/"),
        ".xlsx" => Zip(s, "xl/media/"),
        ".hwpx" => Zip(s, "BinData/"),
        ".hwp" => Hwp(s),
        _ => throw new UnsupportedException($"Image extraction is not supported for {ext} (works for docx, pptx, xlsx, hwpx, hwp).")
    };

    static List<(string, byte[])> Zip(Stream s, string folder)
    {
        using var zip = new ZipArchive(s, ZipArchiveMode.Read);
        var list = new List<(string, byte[])>();
        foreach (var e in zip.Entries.Where(e => e.FullName.StartsWith(folder) && ImageExt.Contains(Path.GetExtension(e.Name).ToLowerInvariant())))
        {
            using var es = e.Open();
            var ms = new MemoryStream(); es.CopyTo(ms);
            list.Add((e.Name, ms.ToArray()));
        }
        return list;
    }

    // HWP keeps pictures as BinData/BINxxxx streams, often raw-deflated, so detect the image by its first bytes.
    static List<(string, byte[])> Hwp(Stream s)
    {
        using var root = RootStorage.Open(s);
        var list = new List<(string, byte[])>();
        if (!root.TryOpenStorage("BinData", out var bin)) return list;
        foreach (var entry in bin.EnumerateEntries().Where(e => e.Type == EntryType.Stream))
        {
            var ms = new MemoryStream();
            using (var st = bin.OpenStream(entry.Name)) st.CopyTo(ms);
            var data = ms.ToArray();
            var type = Sniff(data);
            if (type == null)
            {
                try
                {
                    using var ds = new DeflateStream(new MemoryStream(data), CompressionMode.Decompress);
                    var o = new MemoryStream(); ds.CopyTo(o);
                    data = o.ToArray(); type = Sniff(data);
                }
                catch (InvalidDataException) { }
            }
            if (type != null) list.Add((Path.GetFileNameWithoutExtension(entry.Name) + type, data));
        }
        return list;
    }

    static string? Sniff(byte[] d) =>
        d.Length < 4 ? null :
        d[0] == 0x89 && d[1] == 'P' ? ".png" :
        d[0] == 0xFF && d[1] == 0xD8 ? ".jpg" :
        d[0] == 'G' && d[1] == 'I' && d[2] == 'F' ? ".gif" :
        d[0] == 'B' && d[1] == 'M' ? ".bmp" :
        (d[0] == 'I' && d[1] == 'I' && d[2] == 42) || (d[0] == 'M' && d[1] == 'M' && d[3] == 42) ? ".tif" :
        d.Length > 4 && d[0] == 1 && d[1] == 0 && d[2] == 0 && d[3] == 0 ? ".emf" : null;

    public static byte[] ToZip(List<(string Name, byte[] Data)> images)
    {
        var ms = new MemoryStream();
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, true))
        {
            var used = new HashSet<string>();
            foreach (var (name, data) in images)
            {
                var n = name; var i = 1;
                while (!used.Add(n)) n = $"{Path.GetFileNameWithoutExtension(name)}_{i++}{Path.GetExtension(name)}";
                using var es = zip.CreateEntry(n, CompressionLevel.NoCompression).Open();
                es.Write(data);
            }
        }
        return ms.ToArray();
    }
}
