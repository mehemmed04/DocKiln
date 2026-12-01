using System.Globalization;
using System.Linq;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;
using static DocKiln.Tests.Docs;

namespace DocKiln.Tests
{
    public class EdgeCaseTests
    {
        [Fact]
        public void Several_inline_blocks_that_all_render_empty_remove_the_paragraph()
        {
            var template = Doc("A", "{{#if X}}x{{/if}}{{#if Y}}y{{/if}}", "B");
            Assert.Equal(new[] { "A", "B" }, Lines(Render(template, new { X = false, Y = false })));
            Assert.Equal(new[] { "A", "y", "B" }, Lines(Render(template, new { X = false, Y = true })));
        }

        [Fact]
        public void Tags_inside_inline_content_controls()
        {
            var sdt = new SdtRun(new SdtProperties(new SdtAlias { Val = "Customer" }), new SdtContentRun(R("{{Cus"), R("tomer}}")));
            var template = Create(b => b.Append(new Paragraph(R("To: "), sdt)));
            var output = Render(template, new { Customer = "Acme" });
            Assert.Equal("To: Acme", Lines(output).Single());
        }

        [Fact]
        public void Tags_inside_block_content_controls()
        {
            var sdt = new SdtBlock(new SdtProperties(new SdtAlias { Val = "Items" }), new SdtContentBlock(P("{{#each Items}}"), P("{{this}}"), P("{{/each}}")));
            var template = Create(b => b.Append(sdt));
            Assert.Equal(new[] { "a", "b" }, AllLines(Render(template, new { Items = new[] { "a", "b" } })));
        }

        [Fact]
        public void Tags_inside_tracked_insertions()
        {
            var template = Create(b => b.Append(new Paragraph(
                R("Hi "),
                new InsertedRun(R("{{Na"), R("me}}")) { Id = "1", Author = "me" })));
            Assert.Equal("Hi Ada", Lines(Render(template, new { Name = "Ada" })).Single());
        }

        [Fact]
        public void Azerbaijani_culture_formatting()
        {
            var options = new RenderOptions { Culture = new CultureInfo("az-Latn-AZ") };
            var output = Render(Doc("{{Total:N2}}", "{{Date:d MMMM yyyy}}"), new { Total = 1234.5m, Date = new System.DateTime(2026, 11, 30) }, options);
            var lines = Lines(output);
            Assert.Equal(1234.5m.ToString("N2", options.Culture), lines[0]);
            Assert.Equal("30 noyabr 2026", lines[1]);
        }

        [Fact]
        public void Json_keys_with_dashes_and_non_ascii_names()
        {
            var data = TemplateData.FromJson(@"{ ""first-name"": ""Ada"", ""Müştəri"": ""Acme"" }");
            var output = Render(Doc("{{first-name}} / {{Müştəri}}"), data);
            Assert.Equal("Ada / Acme", Lines(output).Single());
        }

        [Fact]
        public void Value_tag_alone_in_a_paragraph_keeps_the_paragraph_when_empty()
        {
            Assert.Equal(new[] { "A", "", "B" }, Lines(Render(Doc("A", "{{Missing}}", "B"), new { })));
        }

        [Fact]
        public void Block_tag_with_surrounding_text_splits_into_paragraphs_with_the_same_style()
        {
            var paragraph = P("Before {{#if X}}inside{{/if}} after");
            var template = Create(b => b.Append(paragraph));
            Assert.Equal("Before inside after", Lines(Render(template, new { X = true })).Single());
            Assert.Equal("Before  after", Lines(Render(template, new { X = false })).Single());
        }

        [Fact]
        public void Deeply_nested_blocks_across_rows_cells_and_paragraphs()
        {
            var data = new
            {
                Groups = new[]
                {
                    new { Name = "G1", Visible = true, People = new[] { new { N = "a", Vip = true }, new { N = "b", Vip = false } } },
                    new { Name = "G2", Visible = false, People = new[] { new { N = "c", Vip = true } } },
                    new { Name = "G3", Visible = true, People = new[] { new { N = "d", Vip = false } } },
                },
            };
            var template = Create(b => b.Append(Tbl(
                Tr(Tc("{{#each Groups}}{{#if Visible}}{{Name}}"), Tc(P("{{#each People}}"), P("{{N}}{{#if Vip}}*{{/if}}"), P("{{/each}}{{/if}}{{/each}}"))))));

            var rows = Cells(Render(template, data));
            Assert.Equal(2, rows.Count);
            Assert.Equal(new[] { "G1", "a*|b" }, rows[0]);
            Assert.Equal(new[] { "G3", "d" }, rows[1]);
        }
    }
}
