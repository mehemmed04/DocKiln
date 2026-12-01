using System.Collections.Generic;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace DocKiln.Engine
{
    /// <summary>Builds human-readable locations such as <c>Body &gt; Table 1 &gt; Row 2 &gt; Cell 3 &gt; Paragraph 1 ("{{Price}}")</c>.</summary>
    internal static class Locations
    {
        private const int SnippetLength = 60;

        public static string Describe(Paragraph paragraph, OpenXmlElement root, string partName)
        {
            var parts = new List<string>();
            for (OpenXmlElement? e = paragraph; e != null && !ReferenceEquals(e, root); e = e.Parent)
            {
                switch (e)
                {
                    case Paragraph p:
                        parts.Add("Paragraph " + (p.ElementsBefore().OfType<Paragraph>().Count() + 1));
                        break;
                    case TableCell c:
                        parts.Add("Cell " + (c.ElementsBefore().OfType<TableCell>().Count() + 1));
                        break;
                    case TableRow r:
                        parts.Add("Row " + (r.ElementsBefore().OfType<TableRow>().Count() + 1));
                        break;
                    case Table t:
                        parts.Add("Table " + (t.ElementsBefore().OfType<Table>().Count() + 1));
                        break;
                    case TextBoxContent _:
                        parts.Add("Text box");
                        break;
                    case Footnote f:
                        parts.Add("Footnote " + f.Id?.Value);
                        break;
                    case Endnote n:
                        parts.Add("Endnote " + n.Id?.Value);
                        break;
                }
            }
            parts.Add(partName);
            parts.Reverse();

            string text = WordXml.GetOwnText(paragraph).Trim();
            if (text.Length > SnippetLength) text = text.Substring(0, SnippetLength) + "...";
            return string.Join(" > ", parts) + " (\"" + text + "\")";
        }

        /// <summary>Names for header and footer parts, e.g. "Header (first page, section 2)".</summary>
        public static Dictionary<string, string> NameHeadersAndFooters(MainDocumentPart main)
        {
            var names = new Dictionary<string, string>();
            var body = main.Document?.Body;
            if (body == null) return names;

            int section = 0;
            foreach (var sectPr in body.Descendants<SectionProperties>())
            {
                section++;
                foreach (var reference in sectPr.Elements<HeaderReference>())
                {
                    if (reference.Id?.Value is string id && !names.ContainsKey(id))
                        names[id] = "Header (" + Describe(reference.Type) + ", section " + section + ")";
                }
                foreach (var reference in sectPr.Elements<FooterReference>())
                {
                    if (reference.Id?.Value is string id && !names.ContainsKey(id))
                        names[id] = "Footer (" + Describe(reference.Type) + ", section " + section + ")";
                }
            }
            return names;
        }

        private static string Describe(EnumValue<HeaderFooterValues>? type)
        {
            if (type == null || !type.HasValue) return "default";
            var value = type.Value;
            if (value == HeaderFooterValues.First) return "first page";
            if (value == HeaderFooterValues.Even) return "even pages";
            return "default";
        }
    }
}
