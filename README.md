# DocKiln

**Fill Word (.docx) templates with data from .NET: type `{{Customer.Name}}`, `{{#each Items}}` and `{{#if Paid}}` in Word, render from objects, dictionaries or JSON.**

- Tags typed in Word just work, even when Word splits them over several runs. The value keeps the formatting of the tag.
- Repeat table rows, paragraphs or text; show or hide them with conditions; nest loops as deep as needed.
- Body, tables (also nested), headers, footers, footnotes, endnotes and text boxes.
- Precise errors: `Body > Table 1 > Row 2 > Cell 3 > Paragraph 1 ("{{Price:N2}}{{/each}}")`.
- `netstandard2.0` and `net8.0`. One dependency: [DocumentFormat.OpenXml](https://www.nuget.org/packages/DocumentFormat.OpenXml) (MIT). No Office installation; runs on Windows, Linux, macOS and in containers.

> Status: **0.1.0**, first public release. Feedback and issues are welcome: https://github.com/mehemmed04/DocKiln/issues

## Install

```bash
dotnet add package DocKiln
```

To build the package yourself: `dotnet pack -c Release` (output in `artifacts/`).

## 60-second quickstart

**1. Write the template in Word** (`invoice-template.docx`):

```text
Invoice {{Number}}                                   Date: {{Date:dd.MM.yyyy}}
Bill to: {{Customer.Name}}

| #           | Item                         | Qty     | Price             |
| {{@number}} | {{#each Items}}{{Name}}      | {{Qty}} | {{Price:N2}}{{/each}} |

{{#if HasDiscount}}Discount: {{Discount:N2}}{{/if}}
Total: {{Total:N2}} AZN
```

**2. Render it:**

```csharp
using DocKiln;

var model = new
{
    Number = "INV-7",
    Date = DateTime.Today,
    Customer = new { Name = "Acme LLC" },
    Items = new[]
    {
        new { Name = "Consulting", Qty = 2, Price = 150m },
        new { Name = "Support",    Qty = 1, Price = 90m },
    },
    HasDiscount = true,
    Discount = 24m,
    Total = 216m,
};

DocTemplate.Render("invoice-template.docx", model, "invoice.docx");
```

**3. Open `invoice.docx`:** the item row appears once per item, the discount line only when `HasDiscount` is true, and everything keeps the fonts and styles of the template.

With streams, options and validation:

```csharp
using var template = DocTemplate.Open(inputStream);

var errors = template.Validate();              // syntax problems, each with its location
if (errors.Count > 0) { /* show them to the template author */ }

template.Render(model, new RenderOptions
{
    Culture = new CultureInfo("az-Latn-AZ"),   // number and date formatting
    MissingValue = MissingValue.Throw,         // fail on typos such as {{Custmer.Name}}
});
template.Save(outputStream);
```

A complete example (header, customer block, item table with totals, a conditional discount row, notes and a footer) is in [`samples/Invoice`](samples/Invoice). Run `dotnet run --project samples/Invoice` and open `samples/Invoice/output/invoice-template.docx` and `invoice.docx` in Word.

## Template syntax

| Syntax | Meaning |
|---|---|
| `{{Name}}`, `{{Customer.Address.City}}` | A value; nested properties, fields or dictionary keys. |
| `{{Items[0].Name}}`, `{{["Full Name"]}}` | Index into a list; a key with spaces or special characters. Word's curly quotes are accepted. |
| `{{Total:N2}}`, `{{Date:dd.MM.yyyy}}` | A [.NET format string](https://learn.microsoft.com/dotnet/standard/base-types/formatting-types), applied with `RenderOptions.Culture`. |
| `{{#each Items}} ... {{/each}}` | Repeat for every item. See *Where blocks apply* below. |
| `{{#each Items}} ... {{else}} ... {{/each}}` | The `{{else}}` part renders once when the collection is empty. |
| `{{@index}}`, `{{@number}}`, `{{@first}}`, `{{@last}}` | Loop variables: 0-based index, 1-based number, first/last item flags. Also `{{@count}}` and, for dictionaries, `{{@key}}`. |
| `{{#if Paid}} ... {{else if Overdue}} ... {{else}} ... {{/if}}` | Conditional. False are: `null`, `false`, `0`, `""` and empty collections. Everything else is true. |
| `{{#unless Paid}} ... {{else}} ... {{/unless}}` | Negated conditional. |
| `{{this}}` or `{{.}}` | The current item (inside `#each`) or the root data. |
| `{{../Name}}`, `{{../../Title}}`, `{{@root.Company.Name}}` | Parent scope, grandparent scope, root data. |
| `{{! note for the template author }}` | A comment; removed from the output. |

Spaces inside tags are allowed: `{{ Customer.Name }}`, `{{Total : N2}}`.

**Name lookup.** Names are matched exactly first, then ignoring case (`{{customer.name}}` finds `Customer.Name`). Inside a loop, a name that the current item does not have is looked up in the outer scopes, so `{{Currency}}` works inside `{{#each Items}}`. Start with `this.` or `../` to be explicit.

### Where blocks apply

A block (`#each`, `#if`, `#unless`) is cut out of the document according to where its tags are:

| Tags placed ... | The block covers ... |
|---|---|
| In one paragraph, with other text around them: `Paid: {{#if Paid}}yes{{else}}no{{/if}}.` | Only the text between the tags. |
| As the whole content of one paragraph: `{{#each Items}}{{Name}}{{/each}}` | The paragraph: it is repeated (handy for list items) or removed. |
| In separate paragraphs: `{{#each Items}}` ⏎ ... ⏎ `{{/each}}` | The paragraphs (and tables) between them. The paragraphs holding only the tags disappear, so no empty lines are left. |
| In different cells of one table row, or in rows of the same table | The table row(s) from the opening to the closing tag: they are repeated or hidden. |
| As the whole content of a table row (e.g. a one-column table) | That row. |

In a block over table rows, `{{else}}` must be in a later row; the rows from `{{else}}` to the closing tag form the else part. Text before an opening tag or after a closing tag in the same paragraph stays outside the block.

## Data sources

| Data | Notes |
|---|---|
| Classes, records, structs, anonymous types | Public properties and fields; cached reflection. |
| `IDictionary<string, object?>`, `IReadOnlyDictionary<string, object?>`, `ExpandoObject`, any `IDictionary` (e.g. `Hashtable`, `Dictionary<string, decimal>`) | Keys as names; `#each` over a dictionary gives `{{this}}` = value and `{{@key}}` = key. |
| JSON | `TemplateData.FromJson(jsonText)`, or pass a `JsonElement`, `JsonDocument` or `JsonNode`. ISO date strings can be formatted: `{{Date:dd.MM.yyyy}}`. |
| `DataTable`, `DataRow` | Rows for `#each`, column names for values; `DBNull` is treated as null. |
| Any `IEnumerable` | For `#each`. A single non-collection value is treated as a one-item list. |

A `null` in the middle of a path (`{{Customer.Name}}` when `Customer` is null) renders empty; it is not a missing value.

## Values and formatting

- Numbers and dates use `RenderOptions.Culture` (default: `CultureInfo.CurrentCulture`).
- A `DateTime` without a time of day and without a format renders as a short date.
- With a format, text values that look like ISO dates (`2026-11-30`, typical in JSON) or invariant numbers (`"1234.5"`) are formatted as dates or numbers.
- `\n` in a value becomes a line break, `\t` a tab, `\f` a page break. Characters XML cannot store are dropped.
- A collection used as a value is joined with `, `.

## Options

| `RenderOptions` | Default | Meaning |
|---|---|---|
| `Culture` | `null` (current culture) | Culture for number and date formatting. |
| `MissingValue` | `Empty` | A name that does not exist in the data: `Empty` renders nothing, `KeepTag` leaves `{{Name}}` in the output, `Throw` stops with a `TemplateException`. For blocks, missing means an empty list or false (`Throw` still throws). |

## Errors

`Validate()` returns every syntax problem without rendering. `Render()` throws a `TemplateException` with all of them if there are any, and also for data problems (a missing name with `MissingValue.Throw`, a value that does not fit its format string).

```csharp
try
{
    template.Render(model);
}
catch (TemplateException ex)
{
    foreach (TemplateError e in ex.Errors)
        Console.WriteLine($"{e.Kind}: {e.Message} at {e.Location}");
}
```

```text
UnclosedBlock: {{#each Items}} has no matching {{/each}}. at Body > Table 1 > Row 2 > Cell 1 > Paragraph 1 ("{{#each Items}}{{Name}}")
```

`TemplateError` has `Kind` (`InvalidTag`, `UnclosedBlock`, `UnexpectedClose`, `MisplacedElse`, `InvalidBlockPlacement`, `MissingValue`, `InvalidFormat`, `HandlerFailed`), `Message`, `Location` (with the start of the paragraph text, to find it in Word) and `Tag`.

## Rendering many documents

`DocTemplate.Open` reads and parses the template once. Call `Render` + `Save` as often as needed; every call starts from the original template. An instance is not thread-safe: use one per thread. The library keeps the output valid when content is repeated: bookmark, drawing, content-control and shape ids stay unique, tables without rows are removed, and every table cell, header and footer keeps a final paragraph.

## FAQ

**Word split my tag into several pieces (spell check, an edit, a formatting change). Does it still work?**
Yes. All text of a paragraph is joined before tags are searched, and the value takes the formatting of the run where the tag starts.

**How do I remove a line when a value is empty?**
Wrap the whole paragraph: `{{#if Address2}}{{Address2}}{{/if}}`. A paragraph that consists only of blocks disappears when they render nothing. A paragraph with a plain empty value (`{{Address2}}`) stays, so that layouts do not shift unexpectedly.

**Can I compare values, e.g. `{{#if Status == "Paid"}}`?**
Not in 0.1. Compute a boolean in your model (`IsPaid`) and test that.

**How do I print `{{` literally?**
Put it in a value: `{{Braces}}` with `Braces = "{{"`.

**Images, QR codes, charts, PDF output, Excel templates?**
Not in 0.1. The engine has an internal tag-handler extension point (`{{img:Logo}}`-style tags) for adding them later.

**Tracked changes in the template?**
Tags inside tracked insertions work, but a block must not start inside a revision and end outside it. Accepting all changes before using a document as a template avoids surprises.

**Does it need Word or LibreOffice installed?**
No. It is pure .NET on top of the Open XML SDK, so it runs in containers and on Linux.

**How fast is it?**
On the developer machine, a template with 120 paragraphs and a 200-row table renders in about 30 ms after warm-up; the sample invoice in about 5 ms. Measure with your own templates before relying on numbers.

## Other options

Several good libraries exist and may suit you better: [DocxTemplater](https://github.com/Amberg/DocxTemplater) (MIT, rich feature set with its own tag syntax and expressions), [MiniWord](https://github.com/mini-software/MiniWord), [TemplateEngine.Docx](https://github.com/UNIT6-open/TemplateEngine.Docx) (content controls), [Clippit](https://github.com/sergey-tihon/Clippit) (DocumentAssembler with XML data), and commercial suites such as Aspose.Words, GemBox.Document and Syncfusion DocIO, which also cover PDF conversion, charts and much more. DocKiln focuses on one thing: Handlebars-style tags typed directly in Word, with plain .NET data, clear errors and a single dependency, on `netstandard2.0` and `net8.0`.

## Known limitations (0.1)

- No images, barcodes, charts, PDF output or document merging.
- Conditions test one value; no comparisons or expressions.
- A tag cannot span two paragraphs.
- Footnote references and comments inside repeated content point to the same footnote/comment.

## License

MIT. See [LICENSE](LICENSE).
