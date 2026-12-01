using System.Globalization;
using System.Linq;
using InvoiceSample;
using Xunit;
using static DocKiln.Tests.Docs;

namespace DocKiln.Tests
{
    /// <summary>The sample invoice: a realistic template with header, footer, tables, loops and conditionals.</summary>
    public class InvoiceSampleTests
    {
        private static readonly RenderOptions Options = new RenderOptions { Culture = CultureInfo.GetCultureInfo("en-US"), MissingValue = MissingValue.Throw };

        [Fact]
        public void Template_is_valid()
        {
            var template = InvoiceTemplate.Build();
            AssertValid(template);
            Assert.Empty(Validate(template));
        }

        [Fact]
        public void Unpaid_invoice_with_discount()
        {
            var output = Render(InvoiceTemplate.Build(), SampleData.Unpaid(), Options);
            var text = Join(AllLines(output));

            Assert.Contains("Invoice INV-2026-0147", text);
            Assert.Contains("Acme Logistics LLC", text);
            Assert.Contains("Floor 5, 12 Sample Avenue\nBaku AZ1029, Azerbaijan", text);
            Assert.Contains("Discount (10%)", text);
            Assert.Contains("−63.50", text);
            Assert.Contains("674.37", text);
            Assert.Contains("Please pay 674.37 AZN by 14 December 2026", text);
            Assert.DoesNotContain("{{", text);

            var items = Cells(output, 1);
            Assert.Equal(1 + 4 + 4, items.Count); // header, 4 items, subtotal/discount/VAT/total
            Assert.Equal(new[] { "1", "Business cards, double-sided|350 g/m² matte paper", "500", "0.12", "60.00" }, items[1]);
            Assert.Equal(new[] { "2", "A4 brochures, 8 pages", "200", "1.85", "370.00" }, items[2]);

            using var doc = Read(output);
            Assert.Equal("Caspian Print LLC", doc.MainDocumentPart!.HeaderParts.Single().Header!.Elements<DocumentFormat.OpenXml.Wordprocessing.Paragraph>().Select(TextOf).First());
            Assert.Contains("billing@caspianprint.example", doc.MainDocumentPart!.FooterParts.Single().Footer!.InnerText);
        }

        [Fact]
        public void Paid_invoice_without_discount_or_notes()
        {
            var output = Render(InvoiceTemplate.Build(), SampleData.Paid(), Options);
            var text = Join(AllLines(output));

            Assert.DoesNotContain("Discount", text);
            Assert.DoesNotContain("Notes", text);
            Assert.Contains("Paid on 02 December 2026. Thank you!", text);
            Assert.DoesNotContain("Please pay", text);
            Assert.Equal(1 + 2 + 3, Cells(output, 1).Count);
        }
    }
}
