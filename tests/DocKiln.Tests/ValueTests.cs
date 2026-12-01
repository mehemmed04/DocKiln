using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;
using static DocKiln.Tests.Docs;

namespace DocKiln.Tests
{
    public class ValueTests
    {
        private static readonly RenderOptions Invariant = new RenderOptions { Culture = CultureInfo.InvariantCulture };

        [Fact]
        public void Replaces_simple_and_nested_values()
        {
            var template = Doc("Hello {{Name}}!", "Customer: {{Customer.Name}}, {{Customer.Address.City}}");
            var output = Render(template, new { Name = "World", Customer = new { Name = "Acme LLC", Address = new { City = "Baku" } } });

            Assert.Equal(new[] { "Hello World!", "Customer: Acme LLC, Baku" }, Lines(output));
        }

        [Fact]
        public void Keeps_text_around_tags_and_spaces()
        {
            var template = Doc("  Dear {{First}} {{Last}},  ");
            var output = Render(template, new { First = "Ada", Last = "Lovelace" });

            Assert.Equal("  Dear Ada Lovelace,  ", Lines(output).Single());
            using var doc = Read(output);
            Assert.All(doc.MainDocumentPart!.Document!.Body!.Descendants<Text>(), t => Assert.Equal(DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve, t.Space!.Value));
        }

        [Fact]
        public void Supports_whitespace_inside_tags()
        {
            var output = Render(Doc("{{ Customer.Name }}|{{Total : N2}}"), new { Customer = new { Name = "Acme" }, Total = 5m }, Invariant);
            Assert.Equal("Acme|5.00", Lines(output).Single());
        }

        [Fact]
        public void Supports_indexers_and_quoted_keys()
        {
            var data = new Dictionary<string, object?>
            {
                ["Items"] = new[] { new { Name = "First" }, new { Name = "Second" } },
                ["Full Name"] = "Ada Lovelace",
                ["Matrix"] = new[] { new[] { 1, 2 }, new[] { 3, 4 } },
            };
            var output = Render(Doc("{{Items[1].Name}}", "{{[\"Full Name\"]}}", "{{Matrix[1][0]}}", "{{Items[5].Name}}"), data);

            Assert.Equal(new[] { "Second", "Ada Lovelace", "3", "" }, Lines(output));
        }

        [Fact]
        public void Accepts_curly_quotes_typed_by_word_in_indexers()
        {
            var data = new Dictionary<string, object?> { ["Full Name"] = "Ada" };
            var output = Render(Doc("{{[“Full Name”]}}"), data);
            Assert.Equal("Ada", Lines(output).Single());
        }

        [Fact]
        public void Applies_format_strings_with_the_configured_culture()
        {
            var data = new { Total = 1234.5m, Date = new DateTime(2026, 11, 30), Ratio = 0.256 };
            var template = Doc("{{Total:N2}}", "{{Date:dd.MM.yyyy}}", "{{Date:MMMM}}", "{{Ratio:P1}}", "{{Total:C}}");

            var us = Lines(Render(template, data, new RenderOptions { Culture = new CultureInfo("en-US") }));
            Assert.Equal(new[] { "1,234.50", "30.11.2026", "November", "25.6%", "$1,234.50" }, us);

            var de = Lines(Render(template, data, new RenderOptions { Culture = new CultureInfo("de-DE") }));
            Assert.Equal("1.234,50", de[0]);
            Assert.Equal("November", de[2]);
            Assert.Equal("1.234,50 €", de[4]);
        }

        [Fact]
        public void Uses_current_culture_when_no_culture_is_set()
        {
            var previous = CultureInfo.CurrentCulture;
            try
            {
                CultureInfo.CurrentCulture = new CultureInfo("fr-FR");
                var output = Render(Doc("{{X:N1}}"), new { X = 1.5m });
                Assert.Equal("1,5", Lines(output).Single());
            }
            finally
            {
                CultureInfo.CurrentCulture = previous;
            }
        }

        [Fact]
        public void Dates_without_time_print_as_short_dates()
        {
            var output = Render(Doc("{{D}}", "{{T}}"), new { D = new DateTime(2026, 11, 30), T = new DateTime(2026, 11, 30, 14, 5, 0) }, Invariant);
            Assert.Equal(new[] { "11/30/2026", "11/30/2026 14:05:00" }, Lines(output));
        }

        [Fact]
        public void Formats_iso_date_and_numeric_strings_when_a_format_is_given()
        {
            var output = Render(Doc("{{D:dd.MM.yyyy}}", "{{N:N2}}", "{{S:N2}}", "{{O:HH:mm}}"),
                new { D = "2026-11-30", N = "1234.5", S = "abc", O = "2026-11-30T09:15:00+04:00" }, Invariant);
            Assert.Equal(new[] { "30.11.2026", "1,234.50", "abc", "09:15" }, Lines(output));
        }

        [Fact]
        public void Line_breaks_tabs_and_page_breaks_in_values_become_word_elements()
        {
            var output = Render(Doc("A{{V}}B"), new { V = "1\n2\r\n3\t4" });
            Assert.Equal("A1\n2\n3\t4B", Lines(output).Single());

            using var doc = Read(output);
            var body = doc.MainDocumentPart!.Document!.Body!;
            Assert.Equal(2, body.Descendants<Break>().Count());
            Assert.Single(body.Descendants<TabChar>());

            var page = Render(Doc("{{V}}"), new { V = "a\fb" });
            using var pageDoc = Read(page);
            Assert.Equal(BreakValues.Page, pageDoc.MainDocumentPart!.Document!.Body!.Descendants<Break>().Single().Type!.Value);
        }

        [Fact]
        public void Drops_characters_that_xml_cannot_store()
        {
            var output = Render(Doc("{{V}}"), new { V = "a\u0001b\u0008c￿d" });
            Assert.Equal("abcd", Lines(output).Single());
        }

        [Fact]
        public void Null_values_render_empty_and_null_in_the_middle_of_a_path_is_not_missing()
        {
            var options = new RenderOptions { MissingValue = MissingValue.Throw };
            var output = Render(Doc("[{{A}}]", "[{{B.Name}}]"), new { A = (string?)null, B = (object?)null }, options);
            Assert.Equal(new[] { "[]", "[]" }, Lines(output));
        }

        [Fact]
        public void Missing_values_render_empty_by_default()
        {
            var output = Render(Doc("[{{Nope}}]", "[{{Customer.Nope}}]"), new { Customer = new { Name = "x" } });
            Assert.Equal(new[] { "[]", "[]" }, Lines(output));
        }

        [Fact]
        public void Missing_values_can_keep_the_tag()
        {
            var output = Render(Doc("[{{Nope:N2}}] {{Name}}"), new { Name = "ok" }, new RenderOptions { MissingValue = MissingValue.KeepTag });
            Assert.Equal("[{{Nope:N2}}] ok", Lines(output).Single());
        }

        [Fact]
        public void Missing_values_can_throw_with_location()
        {
            var template = Create(b => b.Append(P("Intro"), Tbl(Tr("x", "Total: {{Totl}}"))));
            var ex = Assert.Throws<TemplateException>(() => Render(template, new { Total = 1 }, new RenderOptions { MissingValue = MissingValue.Throw }));

            var error = Assert.Single(ex.Errors);
            Assert.Equal(TemplateErrorKind.MissingValue, error.Kind);
            Assert.Equal("{{Totl}}", error.Tag);
            Assert.StartsWith("Body > Table 1 > Row 1 > Cell 2 > Paragraph 1", error.Location);
            Assert.Contains("Total: {{Totl}}", error.Location);
            Assert.Contains("Totl", ex.Message);
        }

        [Fact]
        public void Invalid_format_reports_the_tag_and_location()
        {
            var ex = Assert.Throws<TemplateException>(() => Render(Doc("{{X:X}}"), new { X = 5m }));
            var error = Assert.Single(ex.Errors);
            Assert.Equal(TemplateErrorKind.InvalidFormat, error.Kind);
            Assert.Equal("{{X:X}}", error.Tag);
        }

        [Fact]
        public void Booleans_enums_and_collections_render_as_text()
        {
            var output = Render(Doc("{{B}}", "{{E}}", "{{L}}", "{{Nums:N1}}"),
                new { B = true, E = DayOfWeek.Monday, L = new[] { "a", "b", "c" }, Nums = new[] { 1m, 2m } }, Invariant);
            Assert.Equal(new[] { "True", "Monday", "a, b, c", "1.0, 2.0" }, Lines(output));
        }

        [Fact]
        public void Property_names_fall_back_to_case_insensitive_matching()
        {
            var output = Render(Doc("{{customer.name}}"), new { Customer = new { Name = "Acme" } });
            Assert.Equal("Acme", Lines(output).Single());
        }

        [Fact]
        public void Comments_are_removed()
        {
            var output = Render(Doc("A{{! note for the template author }}B", "{{! a paragraph with only a comment }}", "C"), new { });
            Assert.Equal(new[] { "AB", "C" }, Lines(output));
        }

        [Fact]
        public void Root_data_can_be_null()
        {
            var output = Render(Doc("[{{X}}]"), null);
            Assert.Equal("[]", Lines(output).Single());
        }

        [Fact]
        public void This_renders_the_root_value()
        {
            Assert.Equal("42", Lines(Render(Doc("{{this}}"), 42)).Single());
            Assert.Equal("42", Lines(Render(Doc("{{.}}"), 42)).Single());
        }
    }
}
