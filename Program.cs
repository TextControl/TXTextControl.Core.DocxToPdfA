using System.Globalization;
using System.Text.Json;

namespace DocxToPdfA;
public static class Program
{
    public static int Main(string[] args)
    {
        if (args.Length == 0 || args[0] is "--help" or "-h")
        {
            Console.WriteLine("""
                TX Text Control | DOCX to PDF/A-3a
                convert <input.docx> <output.pdf> [--attach-source] [--title "Title"] [--author "Name"] [--language en-US]
                batch <input-directory> <output-directory> [--attach-source] [--author "Name"] [--language en-US]
                demo <new-output-directory>
                self-test <new-output-directory>

                Exports candidates directly with the TX document engine; no Microsoft Office automation.
                Run Validate-PdfA.ps1 with veraPDF to check the final files. Existing outputs are never overwritten.
                Exit 0: export/check completed; 1: one or more files failed; 2: invalid command.
                """);
            return 0;
        }

        try
        {
            switch (args[0])
            {
                case "convert" when args.Length >= 3:
                    Print(ArchiveConverter.ConvertFile(args[1], args[2], ParseOptions(args[3..], allowTitle: true)));
                    return 0;
                case "batch" when args.Length >= 3:
                    return Batch(args[1], args[2], ParseOptions(args[3..], allowTitle: false));
                case "demo" when args.Length == 2:
                    RunDemo(args[1]);
                    return 0;
                case "self-test" when args.Length == 2:
                    WorkflowChecks.Run(args[1]);
                    Console.WriteLine("PASS: conversion, attachments, source preservation and failure handling.");
                    return 0;
                default:
                    Console.Error.WriteLine("Invalid command. Run with --help for usage.");
                    return 2;
            }
        }
        catch (ArgumentException error)
        {
            Console.Error.WriteLine("Usage error: " + error.Message);
            return 2;
        }
        catch (Exception error)
        {
            Console.Error.WriteLine("FAILED: " + error.Message);
            return 1;
        }
    }

    private static ArchiveOptions ParseOptions(string[] args, bool allowTitle)
    {
        string? title = null, language = null;
        string author = "Cedar Engineering";
        bool attach = false;
        for (int i = 0; i < args.Length; i++)
        {
            string Value()
            {
                if (++i >= args.Length || string.IsNullOrWhiteSpace(args[i]))
                    throw new ArgumentException("A value is required.");
                return args[i];
            }

            switch (args[i])
            {
                case "--attach-source":
                    attach = true;
                    break;
                case "--author":
                    author = Value();
                    break;
                case "--title" when allowTitle:
                    title = Value();
                    break;
                case "--language":
                    language = CultureInfo.GetCultureInfo(Value()).Name;
                    break;
                default:
                    throw new ArgumentException("Unknown or unsupported option: " + args[i]);
            }
        }

        return new(title, author, language, attach);
    }

    public static int Batch(string inputDirectory, string outputDirectory, ArchiveOptions options)
    {
        string[] files = Directory.EnumerateFiles(inputDirectory).Where(file => Path.GetExtension(file).Equals(".docx", StringComparison.OrdinalIgnoreCase)).Order(StringComparer.OrdinalIgnoreCase).ToArray();
        if (files.Length == 0)
            throw new InvalidOperationException("No DOCX files found.");
        int failures = 0;
        for (int i = 0; i < files.Length; i++)
        {
            Console.WriteLine($"[{i + 1}/{files.Length}] {Path.GetFileName(files[i])}");
            try
            {
                string destination = Path.Combine(outputDirectory, Path.GetFileNameWithoutExtension(files[i]) + ".pdf");
                Print(ArchiveConverter.ConvertFile(files[i], destination, options));
            }
            catch (Exception error)
            {
                failures++;
                Console.Error.WriteLine($"FAILED {Path.GetFileName(files[i])}: {error.Message}");
            }
        }

        Console.WriteLine($"Export complete: {files.Length - failures} succeeded, {failures} failed. PDF/A validation is a separate step.");
        return failures == 0 ? 0 : 1;
    }

    public static void RunDemo(string output)
    {
        if (Directory.Exists(output))
            throw new IOException("Choose a new demo output directory.");
        string source = Path.Combine(output, "source");
        SampleDocuments.Write(source);
        if (Batch(source, Path.Combine(output, "plain"), new()) != 0)
            throw new InvalidOperationException("Plain export failed.");
        if (Batch(source, Path.Combine(output, "with-source"), new(AttachSource: true)) != 0)
            throw new InvalidOperationException("Associated-file export failed.");
        Console.WriteLine("Demo created four PDF/A export candidates and four JSON export records.");
    }

    private static void Print(ArchiveResult result)
    {
        Console.WriteLine($"EXPORTED {result.OutputFile} | {result.Pages} page(s) | {result.Bytes:N0} bytes | {result.Attachments.Length} attachment(s)");
        Console.WriteLine("  " + result.ExportStatus);
    }
}
