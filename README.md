# DOCX to PDF/A-3a in C#

A .NET 10 console sample using TX Text Control .NET Server. Convert DOCX directly to PDF/A bytes, set metadata, optionally associate the original DOCX and JSON provenance, and process a folder with per-file results. No Microsoft Office automation is used.

## Requirements

- .NET 10 SDK, x64. Built and exercised on Windows with SDK 10.0.303.
- Official TXTextControl.TextControl.Core.SDK 34.0.5 from your authorized Text Control NuGet source. Resolved document engine assembly: 34.0.1900.500.
- An appropriate licensed or trial setup. PDF/A export requires Enterprise-capable licensing. Production deployments require applicable runtime licensing. The official feed supplies licensed package contents during restore; no license key belongs in this code or source repository.
- The Core engine supports Windows and Linux; this repository's execution and validation evidence is from Windows x64. Follow the platform's native prerequisites when deploying elsewhere.
- Install/deploy the embeddable fonts your sources require. The fictional documents use Lato, available in the tested deployment. This repository does not redistribute font or proprietary runtime binaries.

NuGet.Config contains only official source addresses and source mapping. Configure authorization through your approved NuGet setup. No credentials, licenses or packages are included. Restore through an account authorized for the feed.

## Restore and run

~~~powershell
dotnet restore --locked-mode
dotnet build -c Release --no-restore
dotnet run -c Release --no-build -- demo ./ArchiveOutput
~~~

Demo requires a new output directory. It creates fictional source documents, two plain PDF/A export candidates and two candidates with associated source/provenance files. Each PDF has a .export.json sidecar. The status deliberately says independent PDF/A validation is pending.

~~~powershell
dotnet run -c Release --no-build -- convert ./Assets/engineering-record.docx ./Record.pdf --attach-source --title "Engineering change record" --author "Cedar Engineering"
dotnet run -c Release --no-build -- batch ./Assets ./ArchiveBatch --attach-source
dotnet run -c Release --no-build -- self-test ./WorkflowOutput
~~~

The batch reads only DOCX files in the selected directory, without recursion. Each file has its own ServerTextControl. It continues after per-file failure and returns 1 if any file failed. Conversion returns 0 for successful export, 1 for runtime failure and 2 for invalid usage. Existing PDF/sidecar destinations are refused. PDF bytes are written to a sibling temporary file and moved without overwrite; the input is unchanged.

The title is taken from the source unless --title overrides it; a missing title falls back to the filename. Author/subject/keywords defaults illustrate this engineering archive workflow; customize them for your application. Language runs are preserved unless --language deliberately applies a document-wide culture. Do not apply that override indiscriminately to multilingual files.

## Validate independently

Install an approved veraPDF distribution and Java. Validation is separate from the SDK and the console export; the validator is not redistributed or downloaded by this project. With PowerShell 7:

~~~powershell
./Validate-PdfA.ps1 -InputDirectory ./ArchiveOutput -VeraPdfHome C:/Tools/veraPDF/app
~~~

VeraPdfHome is the directory containing veraPDF's bin folder. JavaPath defaults to java on PATH; pass -JavaPath if needed. The script runs the PDF/A-3a profile, saves XML and stderr beside every PDF, writes pdfa-validation.json with the final PDF digest, and fails unless every file has a successful process result and an explicit compliant report. An intake system should release only artifacts with passing reports for their exact bytes.

The four representative files in SampleOutput passed veraPDF 1.30.4 PDF/A-3a checks (155 passed rules and zero failed rules/checks each). Their sanitized XML reports and validation-summary.json are included. Two inputs yield two-page and one-page output respectively. Associated DOCX bytes, relationships, MIME types, title and en-US language were inspected. These are sample-specific results, not a promise for arbitrary DOCX inputs, PDF/UA conformance, or legal compliance.

## Source retention and provenance

--attach-source retains the exact original DOCX using relationship Source and the Word MIME type. provenance.json uses relationship Data and application/json. It records source SHA-256, engine version and export time. The source digest supports byte comparison; it is not a digital signature or a conformance certificate. Source retention is optional and should follow your archive's requirements.

## Checks and boundaries

self-test drives actual Core engine conversion and verifies page count, real embedded files, byte-identical source extraction, source/provenance digest, unchanged input, existing-output refusal, missing and corrupt input behavior, continued mixed-batch processing, a plain export without attachments, and an export status that does not assert validation success.

It does not invoke Microsoft Word. An Office-free machine, Linux runtime, every Word feature, and arbitrary fonts were not separately tested. Visually inspect representative pages on the deployment machine. The code targets version 34's PDF/A-3a output; it does not offer a selector for PDF/A-1b or PDF/A-2b.

## Files

- ArchiveConverter.cs: byte-array conversion, metadata, associated files, atomic destination write and export record.
- Program.cs: CLI parsing, sequential batch, demo.
- SampleDocuments.cs: original fictional DOCX fixtures, constructed using Office Open XML.
- WorkflowChecks.cs: actual document-engine workflow checks.
- Validate-PdfA.ps1: optional independent PDF/A validation stage.
- Assets and SampleOutput: fictional source fixtures and representative validated outputs.

Documentation: [PDF/A export](https://docs.textcontrol.com/tx-text-control-dotnet-server/getting-started/pdf/create/), [associated files](https://docs.textcontrol.com/tx-text-control-dotnet-server/pdf/attachments/), [licensing](https://docs.textcontrol.com/tx-text-control-dotnet-server/installation/licensing/).
