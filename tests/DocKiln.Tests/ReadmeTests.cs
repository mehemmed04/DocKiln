using System;
using System.Globalization;
using System.Linq;
using Xunit;
using static DocKiln.Tests.Docs;

namespace DocKiln.Tests
{
    /// <summary>The examples in README.md must keep working.</summary>
    public class ReadmeTests
    {
        [Fact]
        public void Quickstart()
        {
            var template = Create(b => b.Append(
                P("Invoice {{Number}}    Date: {{Date:dd.MM.yyyy}}"),
                P("Bill to: {{Customer.Name}}"),
                Tbl(
                    Tr("#", "Item", "Qty", "Price"),
                    Tr("{{@number}}", "{{#each Items}}{{Name}}", "{{Qty}}", "{{Price:N2}}{{/each}}")),
                P("{{#if HasDiscount}}Discount: {{Discount:N2}}{{/if}}"),
                P("Total: {{Total:N2}} AZN")));

            var model = new
            {
                Number = "INV-7",
                Date = new DateTime(2026, 11, 30),
                Customer = new { Name = "Acme LLC" },
                Items = new[]
                {
                    new { Name = "Consulting", Qty = 2, Price = 150m },
                    new { Name = "Support", Qty = 1, Price = 90m },
                },
                HasDiscount = true,
                Discount = 24m,
                Total = 216m,
            };

            var options = new RenderOptions { Culture = CultureInfo.InvariantCulture };
            var output = Render(template, model, options);
            Assert.Equal(new[] { "Invoice INV-7    Date: 30.11.2026", "Bill to: Acme LLC", "Discount: 24.00", "Total: 216.00 AZN" }, Lines(output));
            var rows = Cells(output);
            Assert.Equal(new[] { "1", "Consulting", "2", "150.00" }, rows[1]);
            Assert.Equal(new[] { "2", "Support", "1", "90.00" }, rows[2]);

            var withoutDiscount = Render(template, new { model.Number, model.Date, model.Customer, model.Items, HasDiscount = false, model.Total }, options);
            Assert.DoesNotContain(Lines(withoutDiscount), l => l.StartsWith("Discount", StringComparison.Ordinal));
        }

        [Fact]
        public void Error_example()
        {
            var template = Create(b => b.Append(Tbl(Tr("x"), Tr("{{#each Items}}{{Name}}"))));
            var ex = Assert.Throws<TemplateException>(() => Render(template, new { }));
            var e = ex.Errors.Single();
            Assert.Equal(
                "UnclosedBlock: {{#each Items}} has no matching {{/each}}. at Body > Table 1 > Row 2 > Cell 1 > Paragraph 1 (\"{{#each Items}}{{Name}}\")",
                $"{e.Kind}: {e.Message} at {e.Location}");
        }
    }
}
