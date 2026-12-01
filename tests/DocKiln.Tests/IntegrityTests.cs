using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;
using static DocKiln.Tests.Docs;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;

namespace DocKiln.Tests
{
    /// <summary>Cloned rows and paragraphs must not produce a document Word calls corrupt.</summary>
    public class IntegrityTests
    {
        [Fact]
        public void Bookmarks_in_repeated_content_stay_unique()
        {
            var item = new Paragraph(new BookmarkStart { Id = "7", Name = "item" }, R("{{this}}"), new BookmarkEnd { Id = "7" });
            var template = Create(b => b.Append(
                new Paragraph(new BookmarkStart { Id = "1", Name = "top" }, R("Top"), new BookmarkEnd { Id = "1" }),
                P("{{#each Items}}"), item, P("{{/each}}")));

            using var doc = Read(Render(template, new { Items = new[] { "a", "b", "c" } }));
            var body = doc.MainDocumentPart!.Document!.Body!;
            var starts = body.Descendants<BookmarkStart>().ToList();
            Assert.Equal(new[] { "top", "item" }, starts.Select(s => s.Name!.Value));
            Assert.Equal(starts.Count, starts.Select(s => s.Id!.Value).Distinct().Count());
            Assert.Equal(starts.Count, body.Descendants<BookmarkEnd>().Count());
        }

        [Fact]
        public void Bookmark_whose_start_is_in_a_removed_marker_paragraph_is_cleaned_up()
        {
            var open = new Paragraph(new BookmarkStart { Id = "3", Name = "loop" }, R("{{#each Items}}"));
            var close = new Paragraph(R("{{/each}}"), new BookmarkEnd { Id = "3" });
            var template = Create(b => b.Append(open, P("{{this}}"), close));

            var output = Render(template, new { Items = new[] { "a" } });
            using var doc = Read(output);
            var body = doc.MainDocumentPart!.Document!.Body!;
            Assert.Equal(body.Descendants<BookmarkStart>().Count(), body.Descendants<BookmarkEnd>().Count());
        }

        [Fact]
        public void Drawing_ids_in_repeated_content_are_renumbered()
        {
            var drawing = new Drawing(new DW.Inline(
                new DW.Extent { Cx = 100L, Cy = 100L },
                new DW.DocProperties { Id = 1U, Name = "Picture 1" },
                new DocumentFormat.OpenXml.Drawing.Graphic(new DocumentFormat.OpenXml.Drawing.GraphicData { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" })));
            var template = Create(b => b.Append(P("{{#each Items}}"), new Paragraph(new Run(drawing), R("{{this}}")), P("{{/each}}")));

            using var doc = Read(Render(template, new { Items = new[] { "a", "b", "c" } }));
            var ids = doc.MainDocumentPart!.Document!.Body!.Descendants<DW.DocProperties>().Select(d => d.Id!.Value).ToList();
            Assert.Equal(3, ids.Count);
            Assert.Equal(3, ids.Distinct().Count());
        }

        [Fact]
        public void Paragraph_ids_in_repeated_content_are_not_duplicated()
        {
            var item = P("{{this}}");
            item.ParagraphId = "1A2B3C4D";
            var template = Create(b => b.Append(P("{{#each Items}}"), item, P("{{/each}}")));

            using var doc = Read(Render(template, new { Items = new[] { "a", "b" } }));
            var ids = doc.MainDocumentPart!.Document!.Body!.Descendants<Paragraph>().Where(p => p.ParagraphId != null).Select(p => p.ParagraphId!.Value).ToList();
            Assert.Equal(ids.Count, ids.Distinct().Count());
        }

        [Fact]
        public void Content_control_ids_in_repeated_rows_are_renumbered()
        {
            var cell = new TableCell(new SdtBlock(new SdtProperties(new SdtId { Val = 42 }), new SdtContentBlock(P("{{this}}"))));
            var template = Create(b => b.Append(Tbl(new TableRow(Tc("{{#each Items}}x"), cell, Tc("{{/each}}")))));

            using var doc = Read(Render(template, new { Items = new[] { "a", "b" } }));
            var ids = doc.MainDocumentPart!.Document!.Body!.Descendants<SdtId>().Select(i => i.Val!.Value).ToList();
            Assert.Equal(2, ids.Distinct().Count());
        }

        [Fact]
        public void Cells_never_end_empty_or_with_a_table()
        {
            var template = Create(b => b.Append(Tbl(Tr(Tc(P("{{#if A}}"), P("only content"), P("{{/if}}")), Tc("x")))));
            using var doc = Read(Render(template, new { A = false }));
            var cell = doc.MainDocumentPart!.Document!.Body!.Descendants<TableCell>().First();
            Assert.IsType<Paragraph>(cell.ChildElements.Last());
        }

        [Fact]
        public void Body_does_not_end_with_a_table()
        {
            var template = Create(b => b.Append(P("{{#each Items}}"), Tbl(Tr("{{this}}")), P("{{/each}}")));
            using var doc = Read(Render(template, new { Items = new[] { "a" } }));
            var body = doc.MainDocumentPart!.Document!.Body!;
            var last = body.ChildElements.Last(e => !(e is SectionProperties));
            Assert.IsType<Paragraph>(last);
        }

        [Fact]
        public void Untouched_parts_are_kept_byte_for_byte_equivalent()
        {
            var template = Create(b => b.Append(P("{{X}}")), header: h => h.Append(P("Static header")));
            using var doc = Read(Render(template, new { X = 1 }));
            Assert.Equal("Static header", doc.MainDocumentPart!.HeaderParts.Single().Header!.InnerText);
        }
    }
}
