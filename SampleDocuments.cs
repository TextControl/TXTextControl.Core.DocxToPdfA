using System.IO.Compression;
using System.Xml.Linq;

namespace DocxToPdfA;
public static class SampleDocuments
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    public static void Write(string directory)
    {
        Directory.CreateDirectory(directory);
        File.WriteAllBytes(Path.Combine(directory, "engineering-record.docx"), Build("Engineering change record", [P("Engineering change record", "Title"), P("CEDAR ENGINEERING  /  ARC-2026-042", "Subtitle"), P("Record overview", "Heading1"), P("This fictional record describes an approved warehouse interface change. It combines the final decision, implementation scope, and evidence retained for the engineering archive."), Table(["Record field", "Approved value"], ["Record ID", "ARC-2026-042"], ["Decision date", "December 30, 2026"], ["Owner", "Engineering delivery team"], ["Source format", "Office Open XML (.docx)"]), P("Approved scope", "Heading1"), P("Add a document handover event to the warehouse integration. Each event identifies the approved specification revision and the matching delivery record. The original source remains available for future revisions."), P("Archive package", "Heading1"), P("The archive contains readable PDF pages. An optional associated DOCX retains the exact input bytes, and a JSON attachment records their SHA-256 digest. The digest supports byte comparison; it is not a digital signature."), Break(), P("Review and retention", "Heading1"), P("The technical reviewer checked the interface fields and the delivery owner accepted the scope. This fictional workflow note is an example of application content, not a legal retention policy."), Table(["Check", "Recorded outcome"], ["Specification revision", "Revision 4 approved"], ["Implementation handover", "Integration notes retained"], ["Source document", "Original DOCX available"], ["Archive validation", "Check the final exported PDF separately"]), P("Handover notes", "Heading1"), P("Compare the exported pages with the source, including headings, table rows, page breaks, and fonts. Keep the validation report alongside the exact PDF that was checked. A later edit or export creates a new artifact requiring its own checks."), P("Fictional data for a TX Text Control document conversion example.", "Subtitle")]));
        File.WriteAllBytes(Path.Combine(directory, "handover-note.docx"), Build("Engineering handover note", [P("Engineering handover note", "Title"), P("CEDAR ENGINEERING  /  ARC-2026-043", "Subtitle"), P("Delivery summary", "Heading1"), P("The delivery team received the approved interface specification and its supporting notes. All content in this sample is fictional."), Table(["Item", "Status"], ["Approved specification", "Received"], ["Integration notes", "Received"], ["Source document", "Retained"]), P("Next review", "Heading1"), P("Review source and PDF pages together before accepting the record into your archive. Validate the output against the profile the receiving system requires.")]));
    }

    private static XElement P(string text, string? style = null) => new(W + "p", new XElement(W + "pPr", style is null ? null : new XElement(W + "pStyle", new XAttribute(W + "val", style))), new XElement(W + "r", new XElement(W + "t", text)));
    private static XElement Break() => new(W + "p", new XElement(W + "r", new XElement(W + "br", new XAttribute(W + "type", "page"))));
    private static XElement Table(params string[][] rows) => new(W + "tbl", new XElement(W + "tblPr", new XElement(W + "tblW", new XAttribute(W + "w", "9400"), new XAttribute(W + "type", "dxa")), new XElement(W + "tblBorders", new[] { "top", "left", "bottom", "right", "insideH", "insideV" }.Select(n => new XElement(W + n, new XAttribute(W + "val", "single"), new XAttribute(W + "sz", 5), new XAttribute(W + "color", "D7CEE6"))))), rows.Select((row, i) => new XElement(W + "tr", i == 0 ? new XElement(W + "trPr", new XElement(W + "tblHeader")) : null, row.Select(value => new XElement(W + "tc", new XElement(W + "tcPr", new XElement(W + "tcW", new XAttribute(W + "w", 9400 / row.Length), new XAttribute(W + "type", "dxa")), i == 0 ? new XElement(W + "shd", new XAttribute(W + "fill", "EEE7F6")) : null), P(value))))));
    private static byte[] Build(string title, IEnumerable<XElement> body)
    {
        using var buffer = new MemoryStream();
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, true))
        {
            void Put(string name, string content)
            {
                using var writer = new StreamWriter(zip.CreateEntry(name).Open());
                writer.Write(content);
            }

            Put("[Content_Types].xml", """
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/header.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/footer.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>
                """);
            Put("_rels/.rels", """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="document" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="properties" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>
                """);
            Put("word/_rels/document.xml.rels", """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="styles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="header" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header.xml"/><Relationship Id="footer" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer.xml"/></Relationships>
                """);
            Put("word/styles.xml", """
                <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Lato" w:hAnsi="Lato"/><w:sz w:val="23"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="180" w:line="290" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
                  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
                  <w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/></w:pPr><w:rPr><w:b/><w:color w:val="522B83"/><w:sz w:val="46"/></w:rPr></w:style>
                  <w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:rPr><w:color w:val="687480"/><w:sz w:val="20"/></w:rPr></w:style>
                  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="Heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="522B83"/><w:sz w:val="29"/></w:rPr></w:style>
                </w:styles>
                """);
            Put("word/header.xml", new XElement(W + "hdr", P("CEDAR ENGINEERING     /     RECORDS ARCHIVE", "Subtitle")).ToString());
            Put("word/footer.xml", new XElement(W + "ftr", new XElement(W + "p", new XElement(W + "r", new XElement(W + "t", "Fictional engineering record   |   Page ")), new XElement(W + "fldSimple", new XAttribute(W + "instr", "PAGE"), new XElement(W + "r", new XElement(W + "t", "1"))))).ToString());
            Put("docProps/core.xml", new XElement(XName.Get("coreProperties", "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"), new XElement(XName.Get("title", "http://purl.org/dc/elements/1.1/"), title), new XElement(XName.Get("creator", "http://purl.org/dc/elements/1.1/"), "Cedar Engineering")).ToString());
            var content = body.ToList();
            content.Add(new XElement(W + "sectPr", new XElement(W + "headerReference", new XAttribute(W + "type", "default"), new XAttribute(R + "id", "header")), new XElement(W + "footerReference", new XAttribute(W + "type", "default"), new XAttribute(R + "id", "footer")), new XElement(W + "pgSz", new XAttribute(W + "w", "11906"), new XAttribute(W + "h", "16838")), new XElement(W + "pgMar", new XAttribute(W + "top", "1250"), new XAttribute(W + "bottom", "1100"), new XAttribute(W + "left", "1250"), new XAttribute(W + "right", "1250"), new XAttribute(W + "header", "550"), new XAttribute(W + "footer", "550"))));
            Put("word/document.xml", new XElement(W + "document", new XAttribute(XNamespace.Xmlns + "w", W), new XAttribute(XNamespace.Xmlns + "r", R), new XElement(W + "body", content)).ToString());
        }

        return buffer.ToArray();
    }
}
