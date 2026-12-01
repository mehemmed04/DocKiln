using System.Collections.Generic;
using System.Linq;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;
using static DocKiln.Tests.Docs;

namespace DocKiln.Tests
{
    public class EachTests
    {
        private readonly Xunit.Abstractions.ITestOutputHelper _output;

        public EachTests(Xunit.Abstractions.ITestOutputHelper output)
        {
            _output = output;
        }

        private static readonly object Order = new
        {
            Customer = "Acme",
            Currency = "AZN",
            Items = new[]
            {
                new { Name = "Consulting", Qty = 2, Price = 150m },
                new { Name = "Support", Qty = 1, Price = 90m },
                new { Name = "Training", Qty = 3, Price = 40m },
            },
        };

        [Fact]
        public void Repeats_a_block_of_paragraphs_without_leaving_empty_lines()
        {
            var template = Doc("Before", "{{#each Items}}", "Item: {{Name}}", "Qty: {{Qty}}", "{{/each}}", "After");
            var output = Render(template, Order);

            Assert.Equal(new[]
            {
                "Before",
                "Item: Consulting", "Qty: 2",
                "Item: Support", "Qty: 1",
                "Item: Training", "Qty: 3",
                "After",
            }, Lines(output));
        }

        [Fact]
        public void Repeats_a_table_row()
        {
            var template = Create(b => b.Append(Tbl(
                Tr("Name", "Qty", "Price"),
                Tr("{{#each Items}}{{Name}}", "{{Qty}}", "{{Price:N2}}{{/each}}"),
                Tr("Total", "", "390.00"))));

            var output = Render(template, Order, new RenderOptions { Culture = System.Globalization.CultureInfo.InvariantCulture });
            var rows = Cells(output);

            Assert.Equal(5, rows.Count);
            Assert.Equal(new[] { "Name", "Qty", "Price" }, rows[0]);
            Assert.Equal(new[] { "Consulting", "2", "150.00" }, rows[1]);
            Assert.Equal(new[] { "Support", "1", "90.00" }, rows[2]);
            Assert.Equal(new[] { "Training", "3", "40.00" }, rows[3]);
            Assert.Equal(new[] { "Total", "", "390.00" }, rows[4]);
        }

        [Fact]
        public void Repeats_several_rows_as_a_group()
        {
            var template = Create(b => b.Append(Tbl(
                Tr("{{#each Items}}Name", "{{Name}}"),
                Tr("Qty", "{{Qty}}{{/each}}"))));

            var rows = Cells(Render(template, Order));
            Assert.Equal(6, rows.Count);
            Assert.Equal(new[] { "Name", "Consulting" }, rows[0]);
            Assert.Equal(new[] { "Qty", "2" }, rows[1]);
            Assert.Equal(new[] { "Name", "Training" }, rows[4]);
            Assert.Equal(new[] { "Qty", "3" }, rows[5]);
        }

        [Fact]
        public void Block_tags_in_their_own_cell_paragraphs_do_not_leave_empty_paragraphs()
        {
            var template = Create(b => b.Append(Tbl(
                Tr(Tc("{{#each Items}}", "{{Name}}"), Tc("{{Qty}}", "{{/each}}")))));

            var rows = Cells(Render(template, Order));
            Assert.Equal(new[] { "Consulting", "2" }, rows[0]);
            Assert.Equal(3, rows.Count);
        }

        [Fact]
        public void Repeats_inline_inside_a_paragraph()
        {
            var output = Render(Doc("Tags: {{#each Tags}}{{this}}{{#unless @last}}, {{/unless}}{{/each}}."), new { Tags = new[] { "a", "b", "c" } });
            Assert.Equal("Tags: a, b, c.", Lines(output).Single());
        }

        [Fact]
        public void Loop_variables()
        {
            var template = Doc("Items: {{#each Items}}{{@index}}/{{@number}}/{{@first}}/{{@last}}/{{@count}} {{/each}}");
            var output = Render(template, new { Items = new[] { "x", "y", "z" } });
            Assert.Equal("Items: 0/1/True/False/3 1/2/False/False/3 2/3/False/True/3 ", Lines(output).Single());
        }

        [Fact]
        public void Nested_loops_with_parent_scope_access()
        {
            var data = new
            {
                Title = "Report",
                Groups = new[]
                {
                    new { Name = "G1", Members = new[] { "a", "b" } },
                    new { Name = "G2", Members = new[] { "c" } },
                },
            };
            var template = Doc(
                "{{#each Groups}}",
                "Group {{@number}}: {{Name}}",
                "{{#each Members}}",
                "- {{this}} in {{../Name}} of {{../../Title}} ({{@root.Title}}) #{{@number}}",
                "{{/each}}",
                "{{/each}}");

            Assert.Equal(new[]
            {
                "Group 1: G1",
                "- a in G1 of Report (Report) #1",
                "- b in G1 of Report (Report) #2",
                "Group 2: G2",
                "- c in G2 of Report (Report) #1",
            }, Lines(Render(template, data)));
        }

        [Fact]
        public void Names_not_found_on_the_item_are_looked_up_in_outer_scopes()
        {
            var template = Doc("{{#each Items}}{{Name}} {{Currency}}{{/each}}");
            Assert.Equal(new[] { "Consulting AZN", "Support AZN", "Training AZN" }, Lines(Render(template, Order)));
        }

        [Fact]
        public void This_prefix_disables_outer_scope_lookup()
        {
            var template = Doc("x{{#each Items}}[{{this.Currency}}]{{/each}}");
            Assert.Equal("x[][][]", Lines(Render(template, Order)).Single());
        }

        [Fact]
        public void Nested_loop_inside_a_repeated_row_cell()
        {
            var data = new
            {
                Orders = new[]
                {
                    new { No = "A-1", Lines = new[] { "pen", "ink" } },
                    new { No = "A-2", Lines = new[] { "paper" } },
                },
            };
            var template = Create(b => b.Append(Tbl(
                Tr(Tc("{{#each Orders}}{{No}}"), Tc("{{#each Lines}}", "{{this}}", "{{/each}}{{/each}}")))));

            var rows = Cells(Render(template, data));
            Assert.Equal(new[] { "A-1", "pen|ink" }, rows[0]);
            Assert.Equal(new[] { "A-2", "paper" }, rows[1]);
        }

        [Fact]
        public void Nested_tables_repeat_inner_rows()
        {
            var inner = Tbl(Tr("{{#each Lines}}{{this}}{{/each}}"));
            var template = Create(b => b.Append(Tbl(Tr(Tc(P("{{Title}}"), inner, P("end"))))));
            var output = Render(template, new { Title = "T", Lines = new[] { "a", "b", "c" } });

            using var doc = Read(output);
            var innerTable = doc.MainDocumentPart!.Document!.Body!.Descendants<Table>().Skip(1).Single();
            Assert.Equal(new[] { "a", "b", "c" }, innerTable.Elements<TableRow>().Select(r => r.InnerText));
        }

        [Fact]
        public void Empty_or_missing_collections_remove_the_block_and_the_rows()
        {
            var template = Create(b => b.Append(
                P("Start"),
                P("{{#each Items}}"),
                P("{{Name}}"),
                P("{{/each}}"),
                Tbl(Tr("Header"), Tr("{{#each Items}}{{Name}}{{/each}}")),
                P("End")));

            foreach (var data in new object[] { new { Items = new string[0] }, new { Items = (string[]?)null }, new { } })
            {
                var output = Render(template, data);
                Assert.Equal(new[] { "Start", "End" }, Lines(output));
                Assert.Single(Cells(output));
            }
        }

        [Fact]
        public void A_table_whose_rows_all_disappear_is_removed()
        {
            var template = Create(b => b.Append(P("A"), Tbl(Tr("{{#each Items}}{{this}}{{/each}}")), P("B")));
            var output = Render(template, new { Items = new string[0] });

            using var doc = Read(output);
            Assert.Empty(doc.MainDocumentPart!.Document!.Body!.Descendants<Table>());
            Assert.Equal(new[] { "A", "B" }, Lines(output));
        }

        [Fact]
        public void Else_renders_when_the_collection_is_empty()
        {
            var template = Doc("{{#each Items}}", "{{this}}", "{{else}}", "No items.", "{{/each}}");
            Assert.Equal(new[] { "No items." }, Lines(Render(template, new { Items = new string[0] })));
            Assert.Equal(new[] { "x" }, Lines(Render(template, new { Items = new[] { "x" } })));
        }

        [Fact]
        public void Else_row_renders_when_the_table_collection_is_empty()
        {
            var template = Create(b => b.Append(Tbl(
                Tr("Item"),
                Tr("{{#each Items}}{{this}}"),
                Tr("{{else}}Nothing ordered{{/each}}"))));

            Assert.Equal(new[] { "Item", "Nothing ordered" }, Cells(Render(template, new { Items = new string[0] })).Select(r => r[0]));
            Assert.Equal(new[] { "Item", "a", "b" }, Cells(Render(template, new { Items = new[] { "a", "b" } })).Select(r => r[0]));
        }

        [Fact]
        public void Iterates_dictionaries_with_key()
        {
            var data = new { Prices = new Dictionary<string, decimal> { ["tea"] = 1.5m, ["coffee"] = 2m } };
            var output = Render(Doc("{{#each Prices}}{{@key}}={{this}}{{/each}}"), data, new RenderOptions { Culture = System.Globalization.CultureInfo.InvariantCulture });
            Assert.Equal(new[] { "tea=1.5", "coffee=2" }, Lines(output));
        }

        [Fact]
        public void A_single_object_is_iterated_as_one_item()
        {
            var output = Render(Doc("{{#each Customer}}{{Name}} ({{@number}}){{/each}}"), new { Customer = new { Name = "Acme" } });
            Assert.Equal("Acme (1)", Lines(output).Single());
        }

        [Fact]
        public void Text_before_and_after_block_tags_in_the_same_paragraph_stays_outside_the_block()
        {
            var template = Doc("Items: {{#each Items}}", "{{Name}}", "{{/each}}Done.");
            Assert.Equal(new[] { "Items: ", "Consulting", "Support", "Training", "Done." }, Lines(Render(template, Order)));
        }

        [Fact]
        public void Paragraph_formatting_is_kept_on_repeated_paragraphs()
        {
            var item = P("{{Name}}");
            item.PrependChild(new ParagraphProperties(new ParagraphStyleId { Val = "ListBullet" }));
            var template = Create(b => b.Append(P("{{#each Items}}"), item, P("{{/each}}")));

            using var doc = Read(Render(template, Order));
            var paragraphs = doc.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().ToList();
            Assert.Equal(3, paragraphs.Count);
            Assert.All(paragraphs, p => Assert.Equal("ListBullet", p.ParagraphProperties!.ParagraphStyleId!.Val!.Value));
        }

        [Fact]
        public void A_loop_that_is_the_whole_paragraph_repeats_the_paragraph()
        {
            var item = P("{{#each Items}}", "{{Name}} x {{Qty}}", "{{/each}}");
            item.PrependChild(new ParagraphProperties(new NumberingProperties(new NumberingLevelReference { Val = 0 }, new NumberingId { Val = 1 })));
            var template = Create(b => b.Append(P("List:"), item, P("End")));

            using var doc = Read(Render(template, Order));
            var paragraphs = doc.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().ToList();
            Assert.Equal(new[] { "List:", "Consulting x 2", "Support x 1", "Training x 3", "End" }, paragraphs.Select(TextOf));
            Assert.All(paragraphs.Skip(1).Take(3), p => Assert.NotNull(p.ParagraphProperties!.NumberingProperties));
        }

        [Fact]
        public void A_loop_that_is_the_whole_content_of_a_single_cell_row_repeats_the_row()
        {
            var template = Create(b => b.Append(Tbl(Tr("Tags"), Tr("{{#each Tags}}{{this}}{{/each}}"))));
            Assert.Equal(new[] { "Tags", "a", "b" }, Cells(Render(template, new { Tags = new[] { "a", "b" } })).Select(r => r[0]));
        }

        [Fact]
        public void Nested_whole_paragraph_loops()
        {
            var data = new { Rows = new[] { new[] { 1, 2 }, new[] { 3 } } };
            var output = Render(Doc("{{#each Rows}}{{#each this}}<{{this}}>{{/each}}{{/each}}"), data);
            Assert.Equal(new[] { "<1>", "<2>", "<3>" }, Lines(output));
        }

        [Fact]
        public void Large_loops_render_quickly()
        {
            var items = Enumerable.Range(1, 200).Select(i => new { No = i, Name = "Item " + i, Qty = i % 7, Price = i * 1.25m }).ToArray();
            var paragraphs = Enumerable.Range(1, 120).Select(i => P("Paragraph " + i + " for {{Customer}} with some filler text to make a realistic page.")).ToList();
            var template = Create(b =>
            {
                b.Append(paragraphs);
                b.Append(Tbl(Tr("No", "Name", "Qty", "Price"), Tr("{{#each Items}}{{No}}", "{{Name}}", "{{Qty}}", "{{Price:N2}}{{/each}}")));
            });

            using var t = DocTemplate.Open(new System.IO.MemoryStream(template));
            t.Render(new { Customer = "Acme", Items = items }); // warm-up (JIT, compile)

            var watch = System.Diagnostics.Stopwatch.StartNew();
            t.Render(new { Customer = "Acme", Items = items });
            watch.Stop();

            using var saved = new System.IO.MemoryStream();
            t.Save(saved);
            using (var doc = Read(saved.ToArray()))
            {
                Assert.Equal(201, doc.MainDocumentPart!.Document!.Body!.Descendants<TableRow>().Count());
            }

            _output.WriteLine("200 rows + 120 paragraphs rendered in " + watch.ElapsedMilliseconds + " ms");
            Assert.True(watch.ElapsedMilliseconds < 1000, "Rendering took " + watch.ElapsedMilliseconds + " ms");
        }
    }
}
