using System.Collections.Generic;
using System.Linq;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;
using static DocKiln.Tests.Docs;

namespace DocKiln.Tests
{
    public class ConditionalTests
    {
        [Theory]
        [InlineData(true, "yes")]
        [InlineData(false, "no")]
        public void Inline_if_else(bool paid, string expected)
        {
            var output = Render(Doc("Paid: {{#if Paid}}yes{{else}}no{{/if}}."), new { Paid = paid });
            Assert.Equal("Paid: " + expected + ".", Lines(output).Single());
        }

        [Fact]
        public void Inline_if_keeps_formatting_of_the_content()
        {
            var template = Create(b => b.Append(new Paragraph(R("{{#if Urgent}}"), R("URGENT", bold: true), R("{{/if}} note"))));
            using var doc = Read(Render(template, new { Urgent = true }));
            var run = doc.MainDocumentPart!.Document!.Body!.Descendants<Run>().Single(r => r.InnerText == "URGENT");
            Assert.NotNull(run.RunProperties!.Bold);
        }

        [Fact]
        public void Block_if_over_paragraphs_and_tables()
        {
            var template = Create(b => b.Append(
                P("Intro"),
                P("{{#if ShowDetails}}"),
                P("Details:"),
                Tbl(Tr("{{Detail}}")),
                P("{{else}}"),
                P("No details."),
                P("{{/if}}"),
                P("End")));

            var shown = Render(template, new { ShowDetails = true, Detail = "D1" });
            Assert.Equal(new[] { "Intro", "Details:", "End" }, Lines(shown));
            Assert.Equal("D1", Cells(shown)[0][0]);

            var hidden = Render(template, new { ShowDetails = false, Detail = "D1" });
            Assert.Equal(new[] { "Intro", "No details.", "End" }, Lines(hidden));
            using var doc = Read(hidden);
            Assert.Empty(doc.MainDocumentPart!.Document!.Body!.Descendants<Table>());
        }

        [Theory]
        [InlineData("A", "first")]
        [InlineData("B", "second")]
        [InlineData("C", "other")]
        public void Else_if_chains(string status, string expected)
        {
            var data = new { IsA = status == "A", IsB = status == "B" };
            var output = Render(Doc("{{#if IsA}}first{{else if IsB}}second{{else}}other{{/if}}"), data);
            Assert.Equal(expected, Lines(output).Single());
        }

        [Fact]
        public void Unless_is_the_negation()
        {
            var template = Doc("{{#unless Paid}}Please pay.{{else}}Thank you.{{/unless}}");
            Assert.Equal("Please pay.", Lines(Render(template, new { Paid = false })).Single());
            Assert.Equal("Thank you.", Lines(Render(template, new { Paid = true })).Single());
        }

        public static IEnumerable<object?[]> Truthiness => new[]
        {
            new object?[] { null, false },
            new object?[] { false, false },
            new object?[] { true, true },
            new object?[] { 0, false },
            new object?[] { 0m, false },
            new object?[] { 0.0, false },
            new object?[] { double.NaN, false },
            new object?[] { 3, true },
            new object?[] { -1.5m, true },
            new object?[] { "", false },
            new object?[] { " ", true },
            new object?[] { "false", true },
            new object?[] { new int[0], false },
            new object?[] { new List<string> { "x" }, true },
            new object?[] { new Dictionary<string, object?>(), false },
            new object?[] { new object(), true },
        };

        [Theory]
        [MemberData(nameof(Truthiness))]
        public void Truthiness_rules(object? value, bool expected)
        {
            var output = Render(Doc("{{#if V}}T{{else}}F{{/if}}"), new Dictionary<string, object?> { ["V"] = value });
            Assert.Equal(expected ? "T" : "F", Lines(output).Single());
        }

        [Fact]
        public void Missing_condition_is_false_unless_missing_values_throw()
        {
            Assert.Equal("F", Lines(Render(Doc("{{#if Nope}}T{{else}}F{{/if}}"), new { })).Single());
            Assert.Throws<TemplateException>(() => Render(Doc("{{#if Nope}}T{{/if}}"), new { }, new RenderOptions { MissingValue = MissingValue.Throw }));
        }

        [Fact]
        public void A_paragraph_that_only_holds_an_inline_conditional_disappears_when_it_renders_empty()
        {
            var template = Doc("Subtotal: {{Subtotal}}", "{{#if Discount}}Discount: {{Discount}}{{/if}}", "Total: {{Total}}");
            Assert.Equal(new[] { "Subtotal: 100", "Total: 100" }, Lines(Render(template, new { Subtotal = 100, Discount = 0, Total = 100 })));
            Assert.Equal(new[] { "Subtotal: 100", "Discount: 10", "Total: 90" }, Lines(Render(template, new { Subtotal = 100, Discount = 10, Total = 90 })));
        }

        [Fact]
        public void A_paragraph_with_other_text_stays_even_when_its_conditional_is_false()
        {
            var output = Render(Doc("Note: {{#if X}}x{{/if}}"), new { X = false });
            Assert.Equal("Note: ", Lines(output).Single());
        }

        [Fact]
        public void Conditional_table_rows()
        {
            var template = Create(b => b.Append(Tbl(
                Tr("Subtotal", "{{Subtotal}}"),
                Tr("{{#if Discount}}Discount", "-{{Discount}}{{/if}}"),
                Tr("Total", "{{Total}}"))));

            Assert.Equal(new[] { "Subtotal", "Total" }, Cells(Render(template, new { Subtotal = 100, Discount = 0, Total = 100 })).Select(r => r[0]));
            Assert.Equal(new[] { "Subtotal", "Discount", "Total" }, Cells(Render(template, new { Subtotal = 100, Discount = 10, Total = 90 })).Select(r => r[0]));
        }

        [Fact]
        public void Conditional_rows_with_else_rows()
        {
            var template = Create(b => b.Append(Tbl(
                Tr("{{#if Paid}}Status", "Paid"),
                Tr("{{else}}Status", "Due {{DueDate}}{{/if}}"))));

            Assert.Equal(new[] { "Status", "Paid" }, Cells(Render(template, new { Paid = true, DueDate = "1 Dec" })).Single());
            Assert.Equal(new[] { "Status", "Due 1 Dec" }, Cells(Render(template, new { Paid = false, DueDate = "1 Dec" })).Single());
        }

        [Fact]
        public void If_inside_each_uses_the_item_scope()
        {
            var data = new { Items = new[] { new { Name = "a", Gift = true }, new { Name = "b", Gift = false } } };
            var template = Doc("{{#each Items}}", "{{Name}}{{#if Gift}} (gift){{/if}}", "{{/each}}");
            Assert.Equal(new[] { "a (gift)", "b" }, Lines(Render(template, data)));
        }

        [Fact]
        public void Row_level_each_with_row_level_if_on_the_same_row()
        {
            var data = new { Items = new[] { new { Name = "a", Show = true }, new { Name = "b", Show = false }, new { Name = "c", Show = true } } };
            var template = Create(b => b.Append(Tbl(Tr("{{#each Items}}{{#if Show}}{{Name}}", "x{{/if}}{{/each}}"))));
            Assert.Equal(new[] { "a", "c" }, Cells(Render(template, data)).Select(r => r[0]));
        }

        [Fact]
        public void Section_breaks_inside_conditional_content_are_kept_once()
        {
            var sectionParagraph = new Paragraph(new ParagraphProperties(new SectionProperties(new PageSize { Width = 11906U, Height = 16838U })), R("Part 1 end"));
            var template = Create(b => b.Append(P("{{#if A}}"), sectionParagraph, P("{{/if}}"), P("Part 2")));

            using var doc = Read(Render(template, new { A = true }));
            Assert.Equal(2, doc.MainDocumentPart!.Document!.Body!.Descendants<SectionProperties>().Count());
        }
    }
}
