using System.Text.Json;
using TXTextControl.DocumentServer.PDF;

namespace DocxToPdfA;
public static class WorkflowChecks
{
    public static void Run(string output)
    {
        if (Directory.Exists(output))
            throw new IOException("Choose a new test output directory.");
        string source = Path.Combine(output, "source");
        SampleDocuments.Write(source);
        string input = Path.Combine(source, "engineering-record.docx");
        byte[] original = File.ReadAllBytes(input);
        string target = Path.Combine(output, "engineering-record.pdf");
        var result = ArchiveConverter.ConvertFile(input, target, new(AttachSource: true));
        Require(result.Pages == 2 && result.Bytes > 1000, "Two-page conversion");
        Require(File.ReadAllBytes(input).SequenceEqual(original), "Source unchanged");
        var files = Attachments.GetFromData(File.ReadAllBytes(target)) ?? [];
        Require(files.Length == 2, "Two real embedded files");
        var embedded = files.Single(f => f.FileName == "engineering-record.docx");
        Require(embedded.BinaryData.SequenceEqual(original), "Original DOCX attachment bytes");
        Require(embedded.Relationship.TrimStart('/') == "Source", "Original DOCX relationship: " + embedded.Relationship);
        var provenance = files.Single(f => f.FileName == "provenance.json");
        byte[] json = provenance.HasBinaryData ? provenance.BinaryData : System.Text.Encoding.UTF8.GetBytes(provenance.StringData);
        using var data = JsonDocument.Parse(json);
        Require(data.RootElement.GetProperty("sourceSha256").GetString() == ArchiveConverter.Hash(original), "Embedded source digest");
        byte[] before = File.ReadAllBytes(target);
        ExpectFailure(() => ArchiveConverter.ConvertFile(input, target, new()), "Existing output refused");
        Require(File.ReadAllBytes(target).SequenceEqual(before), "Existing output unchanged");
        ExpectFailure(() => ArchiveConverter.ConvertFile(Path.Combine(source, "absent.docx"), Path.Combine(output, "absent.pdf"), new()), "Missing source reported");
        string bad = Path.Combine(source, "broken.docx");
        File.WriteAllText(bad, "Not an Office Open XML document");
        ExpectFailure(() => ArchiveConverter.ConvertFile(bad, Path.Combine(output, "broken.pdf"), new()), "Invalid input rejected");
        Require(!File.Exists(Path.Combine(output, "broken.pdf")), "No partial PDF on import failure");
        string mixed = Path.Combine(output, "mixed-batch");
        Require(Program.Batch(source, mixed, new()) == 1, "Batch reports failed item");
        Require(Directory.GetFiles(mixed, "*.pdf").Length == 2, "Batch continues with valid documents");
        var plain = Attachments.GetFromData(File.ReadAllBytes(Path.Combine(mixed, "engineering-record.pdf"))) ?? [];
        Require(plain.Length == 0, "Plain export has no attachments");
        using var sidecar = JsonDocument.Parse(File.ReadAllBytes(Path.ChangeExtension(target, ".export.json")));
        Require(sidecar.RootElement.GetProperty("ExportStatus").GetString()!.Contains("pending"), "Export does not assert validation success");
        File.WriteAllText(Path.Combine(output, "test-result.txt"), "PASS");
    }

    private static void Require(bool condition, string name)
    {
        if (!condition)
            throw new InvalidOperationException("Check failed: " + name);
    }

    private static void ExpectFailure(Action action, string name)
    {
        bool failed = false;
        try
        {
            action();
        }
        catch
        {
            failed = true;
        }

        Require(failed, name);
    }
}
