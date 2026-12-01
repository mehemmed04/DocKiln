using System.Linq;
using Xunit;
using static DocKiln.Tests.Docs;

namespace DocKiln.Tests
{
    /// <summary>Malformed templates: Validate() and the errors Render() throws.</summary>
    public class ValidationTests
    {
        [Fact]
        public void A_valid_template_has_no_errors()
        {
            var template = Create(b => b.Append(
                P("{{#each Items}}"), P("{{Name}}"), P("{{/each}}"),
                Tbl(Tr("{{#if A}}x", "y{{/if}}"))));
            Assert.Empty(Validate(template));
        }

        [Fact]
        public void Unclosed_block()
        {
            var error = Assert.Single(Validate(Doc("Intro", "{{#each Items}}", "{{Name}}")));
            Assert.Equal(TemplateErrorKind.UnclosedBlock, error.Kind);
            Assert.Equal("{{#each Items}}", error.Tag);
            Assert.Equal("Body > Paragraph 2 (\"{{#each Items}}\")", error.Location);
            Assert.Contains("{{/each}}", error.Message);
        }

        [Fact]
        public void Close_without_open()
        {
            var error = Assert.Single(Validate(Doc("text {{/if}}")));
            Assert.Equal(TemplateErrorKind.UnexpectedClose, error.Kind);
            Assert.Equal("{{/if}}", error.Tag);
        }

        [Fact]
        public void Mismatched_close_reports_the_inner_unclosed_block()
        {
            var errors = Validate(Doc("{{#each Items}}", "{{#if X}}", "{{/each}}"));
            var error = Assert.Single(errors);
            Assert.Equal(TemplateErrorKind.UnclosedBlock, error.Kind);
            Assert.Equal("{{#if X}}", error.Tag);
            Assert.Contains("is not closed before {{/each}}", error.Message);
        }

        [Fact]
        public void Close_that_matches_nothing_open()
        {
            var error = Assert.Single(Validate(Doc("{{#each Items}}", "{{/unless}}", "{{/each}}")));
            Assert.Equal(TemplateErrorKind.UnexpectedClose, error.Kind);
            Assert.Contains("does not match the open block {{#each Items}}", error.Message);
        }

        [Theory]
        [InlineData("{{}}")]
        [InlineData("{{#with X}}")]
        [InlineData("{{#each}}")]
        [InlineData("{{/foreach}}")]
        [InlineData("{{Customer Name}}")]
        [InlineData("{{Items[x]}}")]
        [InlineData("{{Items[0}}")]
        [InlineData("{{Total:}}")]
        [InlineData("{{@idx}}")]
        [InlineData("{{{Raw}}}")]
        [InlineData("{{#if X:N2}}")]
        [InlineData("{{a..b}}")]
        [InlineData("{{> partial}}")]
        [InlineData("{{else unless X}}")]
        public void Invalid_tags(string text)
        {
            var errors = Validate(Doc("x " + text + " y"));
            Assert.Contains(errors, e => e.Kind == TemplateErrorKind.InvalidTag);
        }

        [Fact]
        public void Unclosed_braces_in_a_paragraph()
        {
            var error = Assert.Single(Validate(Doc("Dear {{Name", "}}")));
            Assert.Equal(TemplateErrorKind.InvalidTag, error.Kind);
            Assert.Contains("not closed", error.Message);
        }

        [Fact]
        public void Else_outside_a_block()
        {
            Assert.Equal(TemplateErrorKind.MisplacedElse, Assert.Single(Validate(Doc("a {{else}} b"))).Kind);
        }

        [Fact]
        public void Two_plain_elses()
        {
            Assert.Equal(TemplateErrorKind.MisplacedElse, Assert.Single(Validate(Doc("{{#if A}}1{{else}}2{{else}}3{{/if}}"))).Kind);
        }

        [Fact]
        public void Else_if_inside_each()
        {
            Assert.Equal(TemplateErrorKind.MisplacedElse, Assert.Single(Validate(Doc("{{#each A}}1{{else if B}}2{{/each}}"))).Kind);
        }

        [Fact]
        public void Else_after_a_block_closed_in_the_same_paragraph()
        {
            // {{#if}} and {{/if}} share paragraph 1, but {{else}} is in paragraph 2: impossible to nest.
            var errors = Validate(Doc("{{#if A}}{{#if B}}x{{/if}}", "{{else}}"));
            Assert.Contains(errors, e => e.Kind == TemplateErrorKind.UnclosedBlock);

            var template = Create(b => b.Append(
                new DocumentFormat.OpenXml.Wordprocessing.Paragraph(R("{{#if A}}a"), R("{{/if}}")),
                P("{{else}}")));
            Assert.Contains(Validate(template), e => e.Kind == TemplateErrorKind.MisplacedElse);
        }

        [Fact]
        public void Block_from_body_into_a_table_is_rejected()
        {
            var template = Create(b => b.Append(P("{{#each Items}}"), Tbl(Tr("{{Name}}{{/each}}"))));
            var error = Assert.Single(Validate(template));
            Assert.Equal(TemplateErrorKind.InvalidBlockPlacement, error.Kind);
            Assert.Contains("Table 1 > Row 1 > Cell 1", error.Message);
        }

        [Fact]
        public void Row_block_else_in_the_same_row_is_rejected()
        {
            var template = Create(b => b.Append(Tbl(Tr("{{#if A}}x", "{{else}}y", "{{/if}}"))));
            Assert.Equal(TemplateErrorKind.MisplacedElse, Assert.Single(Validate(template)).Kind);
        }

        [Fact]
        public void Row_blocks_that_share_a_row_are_rejected()
        {
            var template = Create(b => b.Append(Tbl(
                Tr("{{#if A}}a", "x"),
                Tr("b{{/if}}{{#if B}}", "c"),
                Tr("d", "{{/if}}"))));
            Assert.Equal(TemplateErrorKind.InvalidBlockPlacement, Assert.Single(Validate(template)).Kind);
        }

        [Fact]
        public void Inline_block_partly_inside_a_hyperlink_is_rejected()
        {
            var template = Create(b => b.Append(new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                R("{{#if A}}x"),
                new DocumentFormat.OpenXml.Wordprocessing.Hyperlink(R("link{{/if}}")) { Anchor = "a" })));
            Assert.Equal(TemplateErrorKind.InvalidBlockPlacement, Assert.Single(Validate(template)).Kind);
        }

        [Fact]
        public void Errors_in_headers_name_the_header()
        {
            var template = Create(b => b.Append(P("ok")), header: h => h.Append(P("{{#if X}}")));
            var error = Assert.Single(Validate(template));
            Assert.StartsWith("Header (default, section 1) > Paragraph 1", error.Location);
        }

        [Fact]
        public void Render_throws_all_template_errors_at_once()
        {
            var template = Doc("{{#each A}}", "{{/if}}", "{{Bad Name}}");
            var ex = Assert.Throws<TemplateException>(() => Render(template, new { }));
            Assert.True(ex.Errors.Count >= 3, string.Join("\n", ex.Errors));
            Assert.Contains("The template has", ex.Message);
            Assert.Contains("Paragraph 2", ex.Message);
        }

        [Fact]
        public void Error_messages_quote_the_paragraph_and_truncate_long_text()
        {
            var longText = new string('x', 100);
            var error = Assert.Single(Validate(Doc(longText + " {{/each}}")));
            Assert.Contains("...", error.Location);
            Assert.True(error.Location.Length < 120);
            Assert.Equal(error.Message + " Location: " + error.Location, error.ToString());
        }

        [Fact]
        public void Validate_does_not_change_the_template()
        {
            var template = Doc("{{Name}}");
            using var t = DocTemplate.Open(new System.IO.MemoryStream(template));
            Assert.Empty(t.Validate());
            using var saved = new System.IO.MemoryStream();
            t.Save(saved);
            Assert.Equal(template, saved.ToArray());
        }
    }
}
