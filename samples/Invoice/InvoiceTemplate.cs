using System.IO;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace InvoiceSample
{
    /// <summary>
    /// Builds the invoice template in code, the way a person would type it in Word:
    /// tags such as {{Customer.Name}}, a repeated item row, totals with a conditional discount row,
    /// and a header and footer. Open the generated invoice-template.docx in Word to see the tags.
    /// </summary>
    public static class InvoiceTemplate
    {
        private const string Accent = "1F4E79";
        private const string Muted = "7F7F7F";
        private const string HeaderFill = "DEEAF6";
        private const string TotalFill = "F2F2F2";

        public static byte[] Build()
        {
            using var stream = new MemoryStream();
            using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                var main = document.AddMainDocumentPart();
                AddStyles(main);

                var header = main.AddNewPart<HeaderPart>();
                header.Header = BuildHeader();
                var footer = main.AddNewPart<FooterPart>();
                footer.Footer = BuildFooter();

                var body = new Body();
                BuildBody(body);
                body.Append(new SectionProperties(
                    new HeaderReference { Type = HeaderFooterValues.Default, Id = main.GetIdOfPart(header) },
                    new FooterReference { Type = HeaderFooterValues.Default, Id = main.GetIdOfPart(footer) },
                    new PageSize { Width = 11906U, Height = 16838U },
                    new PageMargin { Top = 1134, Right = 1134U, Bottom = 1134, Left = 1134U, Header = 567U, Footer = 567U, Gutter = 0U }));
                main.Document = new Document(body);
            }
            return stream.ToArray();
        }

        private static Header BuildHeader()
        {
            var name = Para(R("{{Company.Name}}", bold: true, size: 28, color: Accent));
            var details = Para(R("{{Company.Address}}  ·  Tax ID {{Company.TaxId}}", size: 16, color: Muted));
            details.ParagraphProperties!.PrependChild(new ParagraphBorders(new BottomBorder { Val = BorderValues.Single, Size = 6U, Color = Accent, Space = 4U }));
            return new Header(name, details);
        }

        private static Footer BuildFooter()
        {
            var p = Para(JustificationValues.Center,
                R("{{Company.Name}}  ·  {{Company.Email}}  ·  {{Company.Phone}}  ·  Page ", size: 16, color: Muted));
            p.Append(new SimpleField(R("1", size: 16, color: Muted)) { Instruction = " PAGE " });
            p.Append(R(" of ", size: 16, color: Muted));
            p.Append(new SimpleField(R("1", size: 16, color: Muted)) { Instruction = " NUMPAGES " });
            return new Footer(p);
        }

        private static void BuildBody(Body body)
        {
            // Title. The number tag is deliberately split over two runs, as Word often does after an edit;
            // the value takes the formatting of the run where the tag starts.
            body.Append(Para(
                R("Invoice ", bold: true, size: 40, color: Accent),
                R("{{Num", bold: true, size: 40, color: Accent),
                R("ber}}", size: 40)));
            body.Append(Para(R("Issue date: ", color: Muted), R("{{Date:dd MMMM yyyy}}"), R("     Due date: ", color: Muted), R("{{DueDate:dd MMMM yyyy}}")));
            body.Append(Para(R(" ")));

            // Customer and payment details side by side, in a table without borders.
            var info = new Table(
                new TableProperties(
                    new TableWidth { Width = "5000", Type = TableWidthUnitValues.Pct },
                    new TableBorders(new TopBorder { Val = BorderValues.None }, new BottomBorder { Val = BorderValues.None }, new InsideHorizontalBorder { Val = BorderValues.None }, new InsideVerticalBorder { Val = BorderValues.None })),
                new TableGrid(new GridColumn { Width = "4819" }, new GridColumn { Width = "4819" }),
                new TableRow(
                    new TableCell(
                        new TableCellProperties(new TableCellWidth { Width = "2500", Type = TableWidthUnitValues.Pct }),
                        Para(R("BILL TO", bold: true, size: 16, color: Muted)),
                        Para(R("{{Customer.", bold: true), R("Name}}", bold: true)),
                        Para(R("{{Customer.Address}}")),
                        Para(R("{{#if Customer.TaxId}}Tax ID: {{Customer.TaxId}}{{/if}}", color: Muted))),
                    new TableCell(
                        new TableCellProperties(new TableCellWidth { Width = "2500", Type = TableWidthUnitValues.Pct }),
                        Para(R("PAYMENT DETAILS", bold: true, size: 16, color: Muted)),
                        Para(R("Bank: {{Company.Bank}}")),
                        Para(R("IBAN: {{Company.Iban}}")),
                        Para(R("Reference: {{Number}}")))));
            body.Append(info);
            body.Append(Para(R(" ")));

            // Items: the row with {{#each Items}} ... {{/each}} is repeated for every item.
            var items = new Table(
                new TableProperties(
                    new TableWidth { Width = "5000", Type = TableWidthUnitValues.Pct },
                    new TableBorders(
                        new TopBorder { Val = BorderValues.Single, Size = 4U, Color = "BFBFBF" },
                        new BottomBorder { Val = BorderValues.Single, Size = 4U, Color = "BFBFBF" },
                        new InsideHorizontalBorder { Val = BorderValues.Single, Size = 4U, Color = "BFBFBF" }),
                    new TableCellMarginDefault(new TopMargin { Width = "60", Type = TableWidthUnitValues.Dxa }, new BottomMargin { Width = "60", Type = TableWidthUnitValues.Dxa })),
                new TableGrid(
                    new GridColumn { Width = "850" },
                    new GridColumn { Width = "4110" },
                    new GridColumn { Width = "1134" },
                    new GridColumn { Width = "1700" },
                    new GridColumn { Width = "1844" }));

            items.Append(new TableRow(
                new TableRowProperties(new TableHeader()),
                HeaderCell("#", 850, JustificationValues.Left),
                HeaderCell("Description", 4110, JustificationValues.Left),
                HeaderCell("Qty", 1134, JustificationValues.Right),
                HeaderCell("Unit price", 1700, JustificationValues.Right),
                HeaderCell("Amount", 1844, JustificationValues.Right)));

            // The block starts in the Description cell and ends in the last cell: the whole row repeats.
            items.Append(new TableRow(
                Cell(850, null, Para(R("{{@number}}", size: 16, color: Muted))),
                Cell(4110, null,
                    Para(R("{{#each Items}}{{Description}}")),
                    Para(R("{{#if Note}}{{Note}}{{/if}}", size: 16, italic: true, color: Muted))),
                Cell(1134, null, Para(JustificationValues.Right, R("{{Qty}}"))),
                Cell(1700, null, Para(JustificationValues.Right, R("{{UnitPrice:N2}}"))),
                Cell(1844, null, Para(JustificationValues.Right, R("{{Amount:N2}}{{/each}}")))));

            items.Append(TotalRow(Para(JustificationValues.Right, R("Subtotal")), Para(JustificationValues.Right, R("{{Subtotal:N2}}")), null));
            // The discount row exists only when there is a discount.
            items.Append(TotalRow(
                Para(JustificationValues.Right, R("{{#if Discount}}Discount ({{DiscountPercent}}%)")),
                Para(JustificationValues.Right, R("−{{Discount:N2}}{{/if}}")),
                null));
            items.Append(TotalRow(Para(JustificationValues.Right, R("VAT ({{VatPercent}}%)")), Para(JustificationValues.Right, R("{{Vat:N2}}")), null));
            items.Append(TotalRow(
                Para(JustificationValues.Right, R("Total, {{Currency}}", bold: true)),
                Para(JustificationValues.Right, R("{{Total:N2}}", bold: true, size: 24)),
                TotalFill));
            body.Append(items);
            body.Append(Para(R(" ")));

            // A conditional block of whole paragraphs: removed completely when there are no notes.
            body.Append(Para(R("{{#if Notes}}")));
            body.Append(Para(R("Notes", bold: true, color: Accent)));
            body.Append(Para(R("{{Notes}}")));
            body.Append(Para(R("{{/if}}")));

            // A whole-paragraph if/else.
            body.Append(Para(
                R("{{#if Paid}}"),
                R("Paid on {{PaidOn:dd MMMM yyyy}}. Thank you!", bold: true, color: "2E7D32"),
                R("{{else}}"),
                R("Please pay {{Total:N2}} {{Currency}} by {{DueDate:dd MMMM yyyy}}, quoting reference {{Number}}."),
                R("{{/if}}")));

            body.Append(Para(R(" ")));
            body.Append(Para(R("Authorised by: ", color: Muted), R("{{Company.Signatory}}")));
        }

        private static TableRow TotalRow(Paragraph label, Paragraph value, string? fill)
        {
            return new TableRow(
                new TableCell(
                    new TableCellProperties(new GridSpan { Val = 4 }, Shading(fill)),
                    label),
                Cell(1844, fill, value));
        }

        private static TableCell HeaderCell(string text, int width, JustificationValues align)
        {
            return Cell(width, HeaderFill, Para(align, R(text, bold: true, size: 18, color: Accent)));
        }

        private static TableCell Cell(int width, string? fill, params Paragraph[] paragraphs)
        {
            var cell = new TableCell(new TableCellProperties(new TableCellWidth { Width = width.ToString(System.Globalization.CultureInfo.InvariantCulture), Type = TableWidthUnitValues.Dxa }, Shading(fill)));
            cell.Append(paragraphs);
            return cell;
        }

        private static Shading Shading(string? fill)
        {
            return new Shading { Val = ShadingPatternValues.Clear, Color = "auto", Fill = fill ?? "auto" };
        }

        private static Paragraph Para(params Run[] runs) => Para(JustificationValues.Left, runs);

        private static Paragraph Para(JustificationValues align, params Run[] runs)
        {
            var p = new Paragraph(new ParagraphProperties(new Justification { Val = align }));
            p.Append(runs);
            return p;
        }

        private static Run R(string text, bool bold = false, int? size = null, string? color = null, bool italic = false)
        {
            var props = new RunProperties();
            if (bold) props.Append(new Bold());
            if (italic) props.Append(new Italic());
            if (color != null) props.Append(new Color { Val = color });
            if (size != null) props.Append(new FontSize { Val = size.Value.ToString(System.Globalization.CultureInfo.InvariantCulture) });
            var run = new Run();
            if (props.HasChildren) run.Append(props);
            run.Append(new Text(text) { Space = SpaceProcessingModeValues.Preserve });
            return run;
        }

        private static void AddStyles(MainDocumentPart main)
        {
            var styles = main.AddNewPart<StyleDefinitionsPart>();
            styles.Styles = new Styles(
                new DocDefaults(
                    new RunPropertiesDefault(new RunPropertiesBaseStyle(
                        new RunFonts { Ascii = "Calibri", HighAnsi = "Calibri", ComplexScript = "Calibri", EastAsia = "Calibri" },
                        new FontSize { Val = "20" },
                        new FontSizeComplexScript { Val = "20" })),
                    new ParagraphPropertiesDefault(new ParagraphPropertiesBaseStyle(
                        new SpacingBetweenLines { After = "40", Line = "264", LineRule = LineSpacingRuleValues.Auto }))),
                new Style(new StyleName { Val = "Normal" }, new PrimaryStyle()) { Type = StyleValues.Paragraph, StyleId = "Normal", Default = true });
        }
    }
}
