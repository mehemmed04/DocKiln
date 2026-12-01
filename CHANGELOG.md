# Changelog

All notable changes to this project are documented here. The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/) and the project uses [Semantic Versioning](https://semver.org/).

## [0.1.0] - 2026-12-01

First public release.

### Added
- `DocTemplate`: `Open(path|stream)`, `Validate()`, `Render(data, options)`, `Save(path|stream)`, and one-call `DocTemplate.Render(...)` for files and streams. A template is parsed once and can be rendered many times.
- Template syntax: values with nested paths, indexers and quoted keys; .NET format strings; `#each` with `{{else}}` for empty lists; `@index`, `@number`, `@first`, `@last`, `@count`, `@key`; `#if` with `{{else if}}` and `{{else}}`; `#unless`; `this`, `../`, `@root`; comments `{{! ... }}`.
- Block placement: inline, whole paragraph, paragraphs between tag paragraphs, table rows (single row, row groups, whole-row blocks), nested blocks across rows, cells and paragraphs.
- Tags split across runs are joined; the value keeps the formatting of the run where the tag starts.
- Parts: body, tables and nested tables, headers, footers, footnotes, endnotes, text boxes (VML and DrawingML), content controls.
- Data: POCOs, records, anonymous types, dictionaries, `ExpandoObject`, `DataTable`/`DataRow`, JSON (`TemplateData.FromJson`, `JsonElement`, `JsonDocument`, `JsonNode`), any `IEnumerable`.
- `RenderOptions.Culture` and `RenderOptions.MissingValue` (`Empty`, `KeepTag`, `Throw`).
- Errors with kind, message, tag and location (`Body > Table 1 > Row 2 > Cell 3 > Paragraph 1 ("...")`).
- Output integrity: unique bookmark, drawing, content-control, shape and paragraph ids after repetition; no empty tables; cells, headers and footers end with a paragraph; `.dotx` templates produce `.docx` documents.
- Internal tag-handler extension point for future add-ons (e.g. images).
- Sample: `samples/Invoice`.
