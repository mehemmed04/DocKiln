using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace DocKiln.Tests
{
    /// <summary>Builds template documents in memory and reads rendered documents back.</summary>
    internal static class Docs
    {
        // ------------------------------------------------------------------ building

        public static byte[] Create(
            Action<Body> body,
            Action<Header>? header = null,
            Action<Footer>? footer = null,
            Action<Footnotes>? footnotes = null,
            Action<Endnotes>? endnotes = null)
        {
            using var stream = new MemoryStream();
            using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                var main = document.AddMainDocumentPart();
                main.Document = new Document(new Body());
                var b = main.Document.Body!;
                body(b);

                var sectPr = new SectionProperties();
                if (header != null)
                {
                    var part = main.AddNewPart<HeaderPart>();
                    part.Header = new Header();
                    header(part.Header);
                    sectPr.Append(new HeaderReference { Type = HeaderFooterValues.Default, Id = main.GetIdOfPart(part) });
                }
                if (footer != null)
                {
                    var part = main.AddNewPart<FooterPart>();
                    part.Footer = new Footer();
                    footer(part.Footer);
                    sectPr.Append(new FooterReference { Type = HeaderFooterValues.Default, Id = main.GetIdOfPart(part) });
                }
                if (footnotes != null)
                {
                    var part = main.AddNewPart<FootnotesPart>();
                    part.Footnotes = new Footnotes(
                        new Footnote(new Paragraph(new Run(new SeparatorMark()))) { Type = FootnoteEndnoteValues.Separator, Id = -1 },
                        new Footnote(new Paragraph(new Run(new ContinuationSeparatorMark()))) { Type = FootnoteEndnoteValues.ContinuationSeparator, Id = 0 });
                    footnotes(part.Footnotes);
                }
                if (endnotes != null)
                {
                    var part = main.AddNewPart<EndnotesPart>();
                    part.Endnotes = new Endnotes(
                        new Endnote(new Paragraph(new Run(new SeparatorMark()))) { Type = FootnoteEndnoteValues.Separator, Id = -1 },
                        new Endnote(new Paragraph(new Run(new ContinuationSeparatorMark()))) { Type = FootnoteEndnoteValues.ContinuationSeparator, Id = 0 });
                    endnotes(part.Endnotes);
                }

                sectPr.Append(new PageSize { Width = 11906U, Height = 16838U });
                b.Append(sectPr);
            }
            return stream.ToArray();
        }

        /// <summary>A template whose body is the given paragraphs (each string a separate paragraph, one run each).</summary>
        public static byte[] Doc(params string[] paragraphs) => Create(b => b.Append(paragraphs.Select(t => P(t))));

        /// <summary>A paragraph; every string becomes its own run (to simulate how Word splits text).</summary>
        public static Paragraph P(params string[] runs) => new Paragraph(runs.Select(t => R(t)));

        public static Paragraph P(params OpenXmlElement[] children) => new Paragraph(children);

        public static Run R(string text, bool bold = false, bool italic = false, string? color = null)
        {
            var run = new Run();
            if (bold || italic || color != null)
            {
                var props = new RunProperties();
                if (bold) props.Append(new Bold());
                if (italic) props.Append(new Italic());
                if (color != null) props.Append(new Color { Val = color });
                run.Append(props);
            }
            run.Append(new Text(text) { Space = SpaceProcessingModeValues.Preserve });
            return run;
        }

        public static Table Tbl(params TableRow[] rows)
        {
            int columns = rows.Length == 0 ? 1 : rows.Max(r => r.Elements<TableCell>().Count());
            var table = new Table(
                new TableProperties(new TableWidth { Width = "5000", Type = TableWidthUnitValues.Pct }),
                new TableGrid(Enumerable.Range(0, columns).Select(_ => new GridColumn { Width = "2000" })));
            table.Append(rows);
            return table;
        }

        public static TableRow Tr(params string[] cells) => new TableRow(cells.Select(c => Tc(c)));

        public static TableRow Tr(params TableCell[] cells) => new TableRow(cells);

        public static TableCell Tc(params string[] paragraphs) => new TableCell(paragraphs.Select(t => P(t)));

        public static TableCell Tc(params OpenXmlElement[] blocks) => new TableCell(blocks);

        // ------------------------------------------------------------------ rendering

        public static byte[] Render(byte[] template, object? data, RenderOptions? options = null)
        {
            using var t = DocTemplate.Open(new MemoryStream(template));
            t.Render(data, options);
            using var output = new MemoryStream();
            t.Save(output);
            var bytes = output.ToArray();
            AssertValid(bytes);
            return bytes;
        }

        public static IReadOnlyList<TemplateError> Validate(byte[] template)
        {
            using var t = DocTemplate.Open(new MemoryStream(template));
            return t.Validate();
        }

        public static void AssertValid(byte[] document)
        {
            using var doc = WordprocessingDocument.Open(new MemoryStream(document), false);
            var validator = new OpenXmlValidator(FileFormatVersions.Office2019);
            var errors = validator.Validate(doc).ToList();
            Assert.True(errors.Count == 0, "Output is not valid OpenXML:\n" + string.Join("\n", errors.Select(e => e.Description + " @ " + e.Path?.XPath)));
        }

        // ------------------------------------------------------------------ reading

        public static WordprocessingDocument Read(byte[] document) => WordprocessingDocument.Open(new MemoryStream(document), false);

        /// <summary>Texts of the top-level body paragraphs.</summary>
        public static List<string> Lines(byte[] document)
        {
            using var doc = Read(document);
            return doc.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().Select(TextOf).ToList();
        }

        /// <summary>Texts of all paragraphs in the body, in document order (tables and text boxes included).</summary>
        public static List<string> AllLines(byte[] document)
        {
            using var doc = Read(document);
            return doc.MainDocumentPart!.Document!.Body!.Descendants<Paragraph>().Select(TextOf).ToList();
        }

        /// <summary>The cell texts of a body table (paragraphs in a cell joined with '|').</summary>
        public static List<List<string>> Cells(byte[] document, int tableIndex = 0)
        {
            using var doc = Read(document);
            var table = doc.MainDocumentPart!.Document!.Body!.Elements<Table>().ElementAt(tableIndex);
            return table.Elements<TableRow>()
                .Select(r => r.Elements<TableCell>().Select(c => string.Join("|", c.Elements<Paragraph>().Select(TextOf))).ToList())
                .ToList();
        }

        public static string TextOf(Paragraph paragraph)
        {
            var sb = new StringBuilder();
            Append(paragraph, sb);
            return sb.ToString();
        }

        private static void Append(OpenXmlElement element, StringBuilder sb)
        {
            foreach (var child in element.ChildElements)
            {
                switch (child)
                {
                    case Text t: sb.Append(t.Text); break;
                    case Break _: sb.Append('\n'); break;
                    case TabChar _: sb.Append('\t'); break;
                    case Paragraph _: break; // text box: not part of this paragraph's text
                    default:
                        if (child.HasChildren) Append(child, sb);
                        break;
                }
            }
        }

        public static string Join(IEnumerable<string> lines) => string.Join("\n", lines);
    }
}
