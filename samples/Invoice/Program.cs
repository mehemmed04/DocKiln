using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using DocKiln;

namespace InvoiceSample
{
    /// <summary>
    /// Generates output/invoice-template.docx (the template, as a person would type it in Word) and renders it
    /// twice: output/invoice.docx (with a discount, unpaid) and output/invoice-paid.docx (no discount, paid).
    /// Usage: dotnet run --project samples/Invoice [outputDirectory]
    /// </summary>
    internal static class Program
    {
        private static int Main(string[] args)
        {
            string outputDirectory = args.Length > 0 ? args[0] : DefaultOutputDirectory();
            Directory.CreateDirectory(outputDirectory);

            string templatePath = Path.Combine(outputDirectory, "invoice-template.docx");
            File.WriteAllBytes(templatePath, InvoiceTemplate.Build());
            Console.WriteLine("Template: " + templatePath);

            using var template = DocTemplate.Open(templatePath);

            var errors = template.Validate();
            if (errors.Count > 0)
            {
                foreach (var error in errors) Console.Error.WriteLine(error);
                return 1;
            }

            var options = new RenderOptions
            {
                Culture = CultureInfo.GetCultureInfo("en-US"),
                MissingValue = MissingValue.Throw, // a typo in the template should fail loudly
            };

            var watch = Stopwatch.StartNew();
            template.Render(SampleData.Unpaid(), options);
            watch.Stop();
            string invoicePath = Path.Combine(outputDirectory, "invoice.docx");
            template.Save(invoicePath);
            Console.WriteLine("Invoice:  " + invoicePath + " (" + watch.ElapsedMilliseconds + " ms, including first-use warm-up)");

            watch.Restart();
            template.Render(SampleData.Paid(), options);
            watch.Stop();
            string paidPath = Path.Combine(outputDirectory, "invoice-paid.docx");
            template.Save(paidPath);
            Console.WriteLine("Invoice:  " + paidPath + " (" + watch.ElapsedMilliseconds + " ms)");
            return 0;
        }

        /// <summary>samples/Invoice/output, found by walking up from the build output to the project file.</summary>
        private static string DefaultOutputDirectory()
        {
            for (var dir = new DirectoryInfo(AppContext.BaseDirectory); dir != null; dir = dir.Parent)
            {
                if (dir.GetFiles("Invoice.csproj").Any()) return Path.Combine(dir.FullName, "output");
            }
            return Path.Combine(Directory.GetCurrentDirectory(), "output");
        }
    }

    /// <summary>Fictional sample data. Amounts are computed here; the template only formats them.</summary>
    public static class SampleData
    {
        private static readonly object Company = new
        {
            Name = "Caspian Print LLC",
            Address = "28 Example Street, Baku AZ1000",
            TaxId = "0000000000",
            Bank = "Example Bank",
            Iban = "AZ00 EXMP 0000 0000 0000 0000 0000",
            Email = "billing@caspianprint.example",
            Phone = "+994 12 000 00 00",
            Signatory = "R. Example",
        };

        public static object Unpaid()
        {
            var items = new[]
            {
                Item("Business cards, double-sided", 500, 0.12m, "350 g/m² matte paper"),
                Item("A4 brochures, 8 pages", 200, 1.85m, null),
                Item("Roll-up banner 85 × 200 cm", 2, 65.00m, "Carry bag included"),
                Item("Design adjustments (hours)", 3, 25.00m, null),
            };
            return Invoice("INV-2026-0147", items, discountPercent: 10, paid: false,
                notes: "Delivery to the customer's office is included.\nGoods remain our property until paid in full.");
        }

        public static object Paid()
        {
            var items = new[] { Item("Letterheads, A4", 1000, 0.09m, null), Item("Envelopes DL with window", 1000, 0.07m, null) };
            return Invoice("INV-2026-0148", items, discountPercent: 0, paid: true, notes: null);
        }

        private static object Item(string description, int qty, decimal unitPrice, string? note)
        {
            return new { Description = description, Qty = qty, UnitPrice = unitPrice, Amount = qty * unitPrice, Note = note };
        }

        private static object Invoice(string number, object[] items, int discountPercent, bool paid, string? notes)
        {
            decimal subtotal = items.Sum(i => (decimal)i.GetType().GetProperty("Amount")!.GetValue(i)!);
            decimal discount = Math.Round(subtotal * discountPercent / 100m, 2);
            const int vatPercent = 18;
            decimal vat = Math.Round((subtotal - discount) * vatPercent / 100m, 2);
            var date = new DateTime(2026, 11, 30);

            return new
            {
                Number = number,
                Date = date,
                DueDate = date.AddDays(14),
                Company,
                Customer = new
                {
                    Name = "Acme Logistics LLC",
                    Address = "Floor 5, 12 Sample Avenue\nBaku AZ1029, Azerbaijan",
                    TaxId = "1111111111",
                },
                Items = items,
                Subtotal = subtotal,
                DiscountPercent = discountPercent,
                Discount = discount,
                VatPercent = vatPercent,
                Vat = vat,
                Total = subtotal - discount + vat,
                Currency = "AZN",
                Notes = notes,
                Paid = paid,
                PaidOn = date.AddDays(2),
            };
        }
    }
}
