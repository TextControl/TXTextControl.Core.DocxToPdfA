using System.Globalization;
using System.Security.Cryptography;
using System.Text.Json;
using TXTextControl;

namespace DocxToPdfA;
public sealed record ArchiveOptions(string? Title = null, string Author = "Cedar Engineering", string? Language = null, bool AttachSource = false);
public sealed record ArchiveResult(string InputFile, string OutputFile, string RequestedProfile, string ExportStatus, int Pages, long Bytes, string SourceSha256, string PdfSha256, string[] Attachments, string EngineAssembly);
public static class ArchiveConverter
{
    public static readonly JsonSerializerOptions JsonOptions = new()
    {
        WriteIndented = true
    };
    // The returned bytes are a PDF/A export candidate. Validate the final artifact independently.
    public static byte[] ConvertDocument(byte[] docx, string sourceName, ArchiveOptions options, out int pages)
    {
        using var tx = new ServerTextControl();
        tx.Create();
        tx.FontSettings.EmbeddableFontsOnly = true;
        tx.Load(docx, BinaryStreamType.WordprocessingML);
        // Preserve the source language unless the caller deliberately requests a document-wide override.
        if (options.Language is not null)
        {
            tx.Select(0, tx.Text.Length);
            tx.Selection.Culture = CultureInfo.GetCultureInfo(options.Language);
            tx.Select(0, 0);
        }

        string title = options.Title ?? tx.DocumentSettings.DocumentTitle;
        if (string.IsNullOrWhiteSpace(title))
            title = Path.GetFileNameWithoutExtension(sourceName);
        tx.DocumentSettings.DocumentTitle = title;
        var settings = new SaveSettings
        {
            DocumentTitle = title,
            Author = options.Author,
            DocumentSubject = "Approved engineering record",
            DocumentKeywords = ["engineering", "records", "PDF/A-3a"],
            CreatorApplication = "TX Text Control DOCX to PDF/A console sample",
            EmbeddedFiles = options.AttachSource ? CreateAttachments(docx, sourceName) : []
        };
        tx.Save(out byte[] pdf, BinaryStreamType.AdobePDFA, settings);
        pages = tx.Pages;
        return pdf;
    }

    public static EmbeddedFile[] CreateAttachments(byte[] docx, string sourceName)
    {
        string fileName = Path.GetFileName(sourceName);
        var source = new EmbeddedFile(fileName, docx, null)
        {
            MIMEType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            Relationship = "Source",
            Description = "Original DOCX used to create these PDF pages"
        };
        byte[] provenance = JsonSerializer.SerializeToUtf8Bytes(new { sourceFile = fileName, sourceSha256 = Hash(docx), requestedProfile = "PDF/A-3a", engine = typeof(ServerTextControl).Assembly.GetName().Version?.ToString(), exportedUtc = DateTimeOffset.UtcNow, note = "Conversion provenance; this is not a conformance certificate." }, JsonOptions);
        var data = new EmbeddedFile("provenance.json", provenance, null)
        {
            MIMEType = "application/json",
            Relationship = "Data",
            Description = "Source digest and conversion provenance"
        };
        return[source, data];
    }

    public static ArchiveResult ConvertFile(string input, string output, ArchiveOptions options)
    {
        input = Path.GetFullPath(input);
        output = Path.GetFullPath(output);
        if (!Path.GetExtension(input).Equals(".docx", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("The input must be a DOCX file.");
        if (!Path.GetExtension(output).Equals(".pdf", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("The output must have a .pdf extension.");
        if (!File.Exists(input))
            throw new FileNotFoundException("Input DOCX not found.", Path.GetFileName(input));
        if (File.Exists(output) || File.Exists(Path.ChangeExtension(output, ".export.json")))
            throw new IOException("Output already exists; choose a new destination.");
        byte[] docx = File.ReadAllBytes(input);
        byte[] pdf = ConvertDocument(docx, Path.GetFileName(input), options, out int pages);
        if (!pdf.AsSpan().StartsWith("%PDF-"u8))
            throw new InvalidDataException("The export did not produce PDF bytes.");
        var report = new ArchiveResult(Path.GetFileName(input), Path.GetFileName(output), "PDF/A-3a", "Exported; independent PDF/A validation pending", pages, pdf.LongLength, Hash(docx), Hash(pdf), options.AttachSource ? [Path.GetFileName(input), "provenance.json"] : [], typeof(ServerTextControl).Assembly.FullName ?? "Unknown");
        Directory.CreateDirectory(Path.GetDirectoryName(output)!);
        // A temporary file beside the destination avoids exposing a partially written PDF.
        // Move without overwrite also protects against a destination created during conversion.
        string temporary = output + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            File.WriteAllBytes(temporary, pdf);
            File.Move(temporary, output, overwrite: false);
        }
        finally
        {
            if (File.Exists(temporary))
                File.Delete(temporary);
        }

        using var sidecar = new FileStream(Path.ChangeExtension(output, ".export.json"), FileMode.CreateNew, FileAccess.Write);
        JsonSerializer.Serialize(sidecar, report, JsonOptions);
        return report;
    }

    public static string Hash(byte[] bytes) => Convert.ToHexString(SHA256.HashData(bytes)).ToLowerInvariant();
}
