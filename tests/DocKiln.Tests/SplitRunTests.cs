using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;
using static DocKiln.Tests.Docs;

namespace DocKiln.Tests
{
    /// <summary>Word often splits "{{Name}}" over several runs (spell check, edits, formatting changes).</summary>
    public class SplitRunTests
    {
        [Fact]
        public void Finds_tags_split_over_many_runs()
        {
            var template = Create(b => b.Append(P("Dear ", "{", "{Cus", "tomer.", "Na", "me}", "}", ", welcome")));
            var output = Render(template, new { Customer = new { Name = "Acme" } });
            Assert.Equal("Dear Acme, welcome", Lines(output).Single());
        }

        [Fact]
        public void Replacement_keeps_the_formatting_of_the_run_where_the_tag_starts()
        {
            var template = Create(b => b.Append(new Paragraph(
                R("Total: "),
                R("{{To", bold: true, color: "FF0000"),
                R("tal:N", italic: true),
                R("2}} AZN"))));

            var output = Render(template, new { Total = 12.5m }, new RenderOptions { Culture = System.Globalization.CultureInfo.InvariantCulture });
            Assert.Equal("Total: 12.50 AZN", Lines(output).Single());

            using var doc = Read(output);
            var runs = doc.MainDocumentPart!.Document!.Body!.Descendants<Run>().ToList();
            var valueRun = runs.Single(r => r.InnerText == "12.50");
            Assert.NotNull(valueRun.RunProperties?.Bold);
            Assert.Equal("FF0000", valueRun.RunProperties!.Color!.Val!.Value);
            Assert.Null(valueRun.RunProperties.Italic);

            // The text after the tag keeps its own (plain) run.
            var after = runs.Single(r => r.InnerText == " AZN");
            Assert.Null(after.RunProperties);
        }

        [Fact]
        public void Handles_proofing_marks_and_bookmarks_between_the_pieces()
        {
            var template = Create(b => b.Append(new Paragraph(
                R("{{"),
                new ProofError { Type = ProofingErrorValues.SpellStart },
                R("Name"),
                new ProofError { Type = ProofingErrorValues.SpellEnd },
                new BookmarkStart { Id = "1", Name = "mark" },
                R("}}"),
                new BookmarkEnd { Id = "1" })));

            var output = Render(template, new { Name = "Acme" });
            Assert.Equal("Acme", Lines(output).Single());
        }

        [Fact]
        public void Several_tags_in_one_run_and_one_tag_over_several_runs_mix()
        {
            var template = Create(b => b.Append(P("{{A}}-{{B}}-{{", "C}}-{{D}}")));
            var output = Render(template, new { A = 1, B = 2, C = 3, D = 4 });
            Assert.Equal("1-2-3-4", Lines(output).Single());
        }

        [Fact]
        public void Keeps_tabs_and_breaks_that_share_a_run_with_a_tag()
        {
            var run = new Run(new TabChar(), new Text("{{A}}"), new Break(), new Text("x") { Space = SpaceProcessingModeValues.Preserve });
            var template = Create(b => b.Append(new Paragraph(run)));
            var output = Render(template, new { A = "v" });
            Assert.Equal("\tv\nx", Lines(output).Single());
        }

        [Fact]
        public void Tags_inside_hyperlinks_are_replaced_and_the_link_survives()
        {
            var template = Create(b => b.Append(new Paragraph(
                R("See "),
                new Hyperlink(R("{{Link", bold: true), R("Text}}")) { Anchor = "top" })));

            var output = Render(template, new { LinkText = "the docs" });
            Assert.Equal("See the docs", Lines(output).Single());
            using var doc = Read(output);
            var link = doc.MainDocumentPart!.Document!.Body!.Descendants<Hyperlink>().Single();
            Assert.Equal("the docs", link.InnerText);
            Assert.Equal("top", link.Anchor!.Value);
        }

        [Fact]
        public void Text_that_only_looks_like_braces_is_left_alone()
        {
            var output = Render(Doc("a { b } c }} d {x}"), new { });
            Assert.Equal("a { b } c }} d {x}", Lines(output).Single());
        }
    }
}
