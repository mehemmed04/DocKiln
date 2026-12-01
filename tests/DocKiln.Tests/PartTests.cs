using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;
using static DocKiln.Tests.Docs;
using V = DocumentFormat.OpenXml.Vml;

namespace DocKiln.Tests
{
    /// <summary>Headers, footers, footnotes, endnotes and text boxes.</summary>
    public class PartTests
    {
        private static readonly object Data = new
        {
            Company = "MORB GAMES",
            Number = "INV-7",
            Pages = new[] { "a", "b" },
            Note = "Prices include VAT",
        };

        [Fact]
        public void Headers_and_footers_are_rendered()
        {
            var template = Create(
                b => b.Append(P("Body {{Number}}")),
                header: h => h.Append(P("{{Company}}", " — invoice ", "{{Num", "ber}}")),
                footer: f => f.Append(P("{{#if Note}}Note: {{Note}}{{/if}}"), Tbl(Tr("{{#each Pages}}{{this}}{{/each}}"))));

            using var doc = Read(Render(template, Data));
            var main = doc.MainDocumentPart!;
            Assert.Equal("Body INV-7", main.Document!.Body!.Elements<Paragraph>().Select(TextOf).First());
            Assert.Equal("MORB GAMES — invoice INV-7", TextOf(main.HeaderParts.Single().Header!.Elements<Paragraph>().Single()));

            var footer = main.FooterParts.Single().Footer!;
            Assert.Equal("Note: Prices include VAT", TextOf(footer.Elements<Paragraph>().First()));
            Assert.Equal(new[] { "a", "b" }, footer.Descendants<TableRow>().Select(r => r.InnerText));
            Assert.IsType<Paragraph>(footer.ChildElements.Last());
        }

        [Fact]
        public void A_header_whose_content_disappears_keeps_an_empty_paragraph()
        {
            var template = Create(b => b.Append(P("x")), header: h => h.Append(P("{{#if Show}}"), P("Draft"), P("{{/if}}")));
            using var doc = Read(Render(template, new { Show = false }));
            var header = doc.MainDocumentPart!.HeaderParts.Single().Header!;
            Assert.Single(header.Elements<Paragraph>());
            Assert.Equal("", header.InnerText);
        }

        [Fact]
        public void Footnotes_and_endnotes_are_rendered()
        {
            var template = Create(
                b => b.Append(new Paragraph(R("Total"), new Run(new FootnoteReference { Id = 1 }), new Run(new EndnoteReference { Id = 1 }))),
                footnotes: f => f.Append(new Footnote(P("Issued by {{Company}}")) { Id = 1 }),
                endnotes: e => e.Append(new Endnote(P("{{Note}}.")) { Id = 1 }));

            using var doc = Read(Render(template, Data));
            var footnote = doc.MainDocumentPart!.FootnotesPart!.Footnotes!.Elements<Footnote>().Single(f => f.Id!.Value == 1);
            Assert.Equal("Issued by MORB GAMES", footnote.InnerText);
            var endnote = doc.MainDocumentPart!.EndnotesPart!.Endnotes!.Elements<Endnote>().Single(f => f.Id!.Value == 1);
            Assert.Equal("Prices include VAT.", endnote.InnerText);
        }

        [Fact]
        public void Text_boxes_are_rendered_with_their_own_blocks()
        {
            var box = new TextBoxContent(P("{{Company}}"), P("{{#each Pages}}"), P("- {{this}}"), P("{{/each}}"));
            var shape = new V.Shape(new V.TextBox(box)) { Id = "box1", Style = "width:200pt;height:80pt" };
            var template = Create(b => b.Append(new Paragraph(R("Before "), new Run(new Picture(shape)), R(" after {{Number}}"))));

            var output = Render(template, Data);
            using var doc = Read(output);
            var body = doc.MainDocumentPart!.Document!.Body!;
            Assert.Equal("Before  after INV-7", TextOf(body.Elements<Paragraph>().Single()));
            var boxParagraphs = body.Descendants<TextBoxContent>().Single().Elements<Paragraph>().Select(TextOf).ToList();
            Assert.Equal(new[] { "MORB GAMES", "- a", "- b" }, boxParagraphs);
        }

        [Fact]
        public void Text_boxes_inside_a_repeated_block_use_the_item_scope()
        {
            var shape = new V.Shape(new V.TextBox(new TextBoxContent(P("Page {{this}}")))) { Id = "box1", Style = "width:200pt;height:80pt" };
            var template = Create(b => b.Append(P("{{#each Pages}}"), new Paragraph(new Run(new Picture(shape))), P("{{/each}}")));

            using var doc = Read(Render(template, Data));
            var boxes = doc.MainDocumentPart!.Document!.Body!.Descendants<TextBoxContent>().Select(t => t.InnerText).ToList();
            Assert.Equal(new[] { "Page a", "Page b" }, boxes);
        }

        [Fact]
        public void Word_style_text_boxes_with_alternate_content_are_rendered_in_both_branches()
        {
            const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            string runXml =
                "<w:r xmlns:w=\"" + W + "\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" " +
                "xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\" " +
                "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" " +
                "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" " +
                "xmlns:v=\"urn:schemas-microsoft-com:vml\">" +
                "<mc:AlternateContent><mc:Choice Requires=\"wps\"><w:drawing><wp:anchor distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"1\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\">" +
                "<wp:simplePos x=\"0\" y=\"0\"/><wp:positionH relativeFrom=\"column\"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>0</wp:posOffset></wp:positionV>" +
                "<wp:extent cx=\"1828800\" cy=\"457200\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/><wp:wrapNone/><wp:docPr id=\"5\" name=\"Text Box 5\"/><wp:cNvGraphicFramePr/>" +
                "<a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:wsp><wps:cNvSpPr txBox=\"1\"/><wps:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"1828800\" cy=\"457200\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></wps:spPr>" +
                "<wps:txbx><w:txbxContent><w:p><w:r><w:t>{{Comp</w:t></w:r><w:r><w:t>any}}</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice>" +
                "<mc:Fallback><w:pict><v:shape id=\"tb5\" style=\"width:144pt;height:36pt\"><v:textbox><w:txbxContent><w:p><w:r><w:t>{{Company}}</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>";

            var template = Create(b => b.Append(new Paragraph(R("x"), new Run(runXml))));
            using var t = DocTemplate.Open(new System.IO.MemoryStream(template));
            t.Render(Data);
            using var output = new System.IO.MemoryStream();
            t.Save(output);

            using var doc = Read(output.ToArray());
            var boxes = doc.MainDocumentPart!.Document!.Body!.Descendants<TextBoxContent>().Select(b => b.InnerText).ToList();
            Assert.Equal(new[] { "MORB GAMES", "MORB GAMES" }, boxes);
        }
    }
}
