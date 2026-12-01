using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocProperties = DocumentFormat.OpenXml.Drawing.Wordprocessing.DocProperties;

namespace DocKiln.Engine
{
    /// <summary>
    /// Keeps the rendered document valid after rows, paragraphs and runs were cloned or removed:
    /// unique bookmark names and ids, unique drawing and content-control ids, no duplicate paragraph ids,
    /// no tables without rows, and every table cell (and header, footer, note) ending with a paragraph.
    /// </summary>
    internal static class OutputFixer
    {
        public static void Fix(WordprocessingDocument document)
        {
            var main = document.MainDocumentPart;
            if (main == null) return;

            var roots = new List<OpenXmlElement>();
            if (main.Document?.Body != null) roots.Add(main.Document.Body);
            roots.AddRange(main.HeaderParts.Select(p => (OpenXmlElement?)p.Header).Where(r => r != null)!);
            roots.AddRange(main.FooterParts.Select(p => (OpenXmlElement?)p.Footer).Where(r => r != null)!);
            if (main.FootnotesPart?.Footnotes != null) roots.Add(main.FootnotesPart.Footnotes);
            if (main.EndnotesPart?.Endnotes != null) roots.Add(main.EndnotesPart.Endnotes);

            foreach (var root in roots) FixStructure(root);
            FixBookmarks(roots);
            FixDrawingIds(roots);
            FixContentControlIds(roots);
            FixParagraphIds(roots);
            FixVmlShapeIds(roots);
        }

        private const string VmlNamespace = "urn:schemas-microsoft-com:vml";
        private const string OfficeNamespace = "urn:schemas-microsoft-com:office:office";

        /// <summary>Legacy (VML) shapes, used for text boxes in older files and as fallback content, carry ids that must be unique.</summary>
        private static void FixVmlShapeIds(List<OpenXmlElement> roots)
        {
            var usedIds = new HashSet<string>(StringComparer.Ordinal);
            var usedSpids = new HashSet<string>(StringComparer.Ordinal);
            foreach (var element in roots.SelectMany(r => r.Descendants()))
            {
                if (element.NamespaceUri != VmlNamespace) continue;
                MakeUnique(element, "id", string.Empty, usedIds);
                MakeUnique(element, "spid", OfficeNamespace, usedSpids);
            }
        }

        private static void MakeUnique(OpenXmlElement element, string localName, string namespaceUri, HashSet<string> used)
        {
            string? value = null;
            foreach (var attribute in element.GetAttributes())
            {
                if (attribute.LocalName == localName && attribute.NamespaceUri == namespaceUri)
                {
                    value = attribute.Value;
                    break;
                }
            }
            if (string.IsNullOrEmpty(value) || used.Add(value!)) return;

            int suffix = 2;
            string candidate;
            do
            {
                candidate = value + "_" + suffix.ToString(CultureInfo.InvariantCulture);
                suffix++;
            }
            while (!used.Add(candidate));

            var original = element.GetAttribute(localName, namespaceUri);
            element.SetAttribute(new OpenXmlAttribute(original.Prefix, localName, namespaceUri, candidate));
        }

        private static void FixStructure(OpenXmlElement root)
        {
            foreach (var table in root.Descendants<Table>().Reverse().ToList())
            {
                if (!table.Elements<TableRow>().Any()) table.Remove();
            }

            foreach (var row in root.Descendants<TableRow>().ToList())
            {
                if (!row.Elements<TableCell>().Any()) row.AppendChild(new TableCell(new Paragraph()));
            }

            foreach (var cell in root.Descendants<TableCell>().ToList()) EnsureEndsWithParagraph(cell);
            foreach (var box in root.Descendants<TextBoxContent>().ToList()) EnsureEndsWithParagraph(box);

            switch (root)
            {
                case Header _:
                case Footer _:
                    EnsureEndsWithParagraph(root);
                    break;
                case Footnotes _:
                case Endnotes _:
                    foreach (var note in root.ChildElements.Where(n => n is Footnote || n is Endnote)) EnsureHasParagraph(note);
                    break;
                case Body body:
                    // Word expects a paragraph after a table at the end of the body.
                    var lastBlock = body.ChildElements.LastOrDefault(e => !(e is SectionProperties));
                    if (lastBlock is Table)
                    {
                        var sectPr = body.GetFirstChild<SectionProperties>();
                        if (sectPr != null) body.InsertBefore(new Paragraph(), sectPr);
                        else body.AppendChild(new Paragraph());
                    }
                    break;
            }
        }

        private static void EnsureEndsWithParagraph(OpenXmlElement container)
        {
            var last = container.ChildElements.LastOrDefault(e => e is Paragraph || e is Table || e is SdtBlock || e is CustomXmlBlock);
            if (last == null || last is Table) container.AppendChild(new Paragraph());
        }

        private static void EnsureHasParagraph(OpenXmlElement note)
        {
            if (!note.ChildElements.Any(e => e is Paragraph || e is Table)) note.AppendChild(new Paragraph());
        }

        private static void FixBookmarks(List<OpenXmlElement> roots)
        {
            var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var usedIds = new HashSet<string>(StringComparer.Ordinal);
            int nextId = 0;
            foreach (var root in roots)
            {
                foreach (var start in root.Descendants<BookmarkStart>())
                {
                    if (int.TryParse(start.Id?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int id) && id >= nextId) nextId = id + 1;
                }
            }

            foreach (var root in roots)
            {
                // Per original id, the decisions for the starts that are still waiting for their end:
                // the new id, or null when the bookmark is a duplicate and is removed.
                var pending = new Dictionary<string, Stack<(BookmarkStart Start, string? NewId)>>(StringComparer.Ordinal);
                foreach (var element in root.Descendants().Where(e => e is BookmarkStart || e is BookmarkEnd).ToList())
                {
                    if (element is BookmarkStart start)
                    {
                        string oldId = start.Id?.Value ?? string.Empty;
                        string? name = start.Name?.Value;
                        string? newId;
                        if (name == null || !usedNames.Add(name))
                        {
                            newId = null;
                        }
                        else
                        {
                            newId = oldId;
                            if (oldId.Length == 0 || !usedIds.Add(oldId))
                            {
                                newId = (nextId++).ToString(CultureInfo.InvariantCulture);
                                usedIds.Add(newId);
                            }
                            start.Id = newId;
                        }

                        if (!pending.TryGetValue(oldId, out var stack))
                        {
                            stack = new Stack<(BookmarkStart, string?)>();
                            pending[oldId] = stack;
                        }
                        stack.Push((start, newId));
                        if (newId == null) start.Remove();
                    }
                    else
                    {
                        var end = (BookmarkEnd)element;
                        string oldId = end.Id?.Value ?? string.Empty;
                        if (pending.TryGetValue(oldId, out var stack) && stack.Count > 0)
                        {
                            var (_, newId) = stack.Pop();
                            if (newId == null) end.Remove();
                            else end.Id = newId;
                        }
                        else
                        {
                            end.Remove(); // orphan end (its start was dropped)
                        }
                    }
                }

                foreach (var stack in pending.Values)
                {
                    foreach (var (start, newId) in stack)
                    {
                        if (newId != null)
                        {
                            start.Remove(); // start without an end (its end was dropped)
                            usedNames.Remove(start.Name?.Value ?? string.Empty);
                        }
                    }
                }
            }
        }

        private static void FixDrawingIds(List<OpenXmlElement> roots)
        {
            var all = roots.SelectMany(r => r.Descendants<DocProperties>()).ToList();
            if (all.Count == 0) return;

            uint next = all.Where(d => d.Id != null && d.Id.HasValue).Select(d => d.Id!.Value).DefaultIfEmpty(0u).Max() + 1;
            var used = new HashSet<uint>();
            foreach (var properties in all)
            {
                if (properties.Id == null || !properties.Id.HasValue || !used.Add(properties.Id.Value))
                {
                    properties.Id = next;
                    used.Add(next);
                    next++;
                }
            }
        }

        private static void FixContentControlIds(List<OpenXmlElement> roots)
        {
            var all = roots.SelectMany(r => r.Descendants<SdtId>()).ToList();
            if (all.Count == 0) return;

            var used = new HashSet<int>();
            int next = 1;
            foreach (var id in all)
            {
                if (id.Val != null && id.Val.HasValue && used.Add(id.Val.Value)) continue;
                while (used.Contains(next)) next++;
                id.Val = next;
                used.Add(next);
            }
        }

        private static void FixParagraphIds(List<OpenXmlElement> roots)
        {
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var root in roots)
            {
                foreach (var element in root.Descendants())
                {
                    if (element is Paragraph paragraph && paragraph.ParagraphId?.Value is string pid)
                    {
                        if (!used.Add(pid))
                        {
                            paragraph.ParagraphId = null;
                            paragraph.TextId = null;
                        }
                    }
                    else if (element is TableRow row && row.ParagraphId?.Value is string rid)
                    {
                        if (!used.Add(rid))
                        {
                            row.ParagraphId = null;
                            row.TextId = null;
                        }
                    }
                }
            }
        }
    }
}
