using System.Collections.Generic;
using System.IO;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace DocKiln.Engine
{
    /// <summary>Compiles every part of a template document that can hold tags.</summary>
    internal static class TemplateCompiler
    {
        public static CompiledTemplate Compile(WordprocessingDocument document)
        {
            var result = new CompiledTemplate();
            var main = document.MainDocumentPart ?? throw new InvalidDataException("The document has no main document part.");
            var names = Locations.NameHeadersAndFooters(main);

            var body = main.Document?.Body;
            if (body != null) CompilePart(PartKeys.Body, body, "Body", result);

            int index = 0;
            foreach (var header in main.HeaderParts)
            {
                index++;
                if (header.Header == null) continue;
                CompilePart(PartKeys.Header + main.GetIdOfPart(header), header.Header, PartName(main, header, names, "Header " + index), result);
            }

            index = 0;
            foreach (var footer in main.FooterParts)
            {
                index++;
                if (footer.Footer == null) continue;
                CompilePart(PartKeys.Footer + main.GetIdOfPart(footer), footer.Footer, PartName(main, footer, names, "Footer " + index), result);
            }

            var footnotes = main.FootnotesPart;
            if (footnotes?.Footnotes != null) CompilePart(PartKeys.Footnotes, footnotes.Footnotes, "Footnotes", result);

            var endnotes = main.EndnotesPart;
            if (endnotes?.Endnotes != null) CompilePart(PartKeys.Endnotes, endnotes.Endnotes, "Endnotes", result);

            return result;
        }

        private static string PartName(MainDocumentPart main, OpenXmlPart part, Dictionary<string, string> names, string fallback)
        {
            string id = main.GetIdOfPart(part);
            return names.TryGetValue(id, out var name) ? name : fallback;
        }

        private static void CompilePart(string key, OpenXmlElement root, string name, CompiledTemplate result)
        {
            var nodes = new PartCompiler(root, name, result.Errors).Compile();
            if (nodes != null) result.Parts.Add(new CompiledPart(key, name, nodes));
        }

        /// <summary>Finds the part (and its root element) a compiled part belongs to, in another copy of the template.</summary>
        public static (OpenXmlPart? Host, OpenXmlElement? Root) FindPart(MainDocumentPart main, string key)
        {
            if (key == PartKeys.Body) return (main, main.Document?.Body);
            if (key == PartKeys.Footnotes) return (main.FootnotesPart, main.FootnotesPart?.Footnotes);
            if (key == PartKeys.Endnotes) return (main.EndnotesPart, main.EndnotesPart?.Endnotes);

            if (key.StartsWith(PartKeys.Header, System.StringComparison.Ordinal) &&
                main.TryGetPartById(key.Substring(PartKeys.Header.Length), out var header) && header is HeaderPart h)
                return (h, h.Header);

            if (key.StartsWith(PartKeys.Footer, System.StringComparison.Ordinal) &&
                main.TryGetPartById(key.Substring(PartKeys.Footer.Length), out var footer) && footer is FooterPart f)
                return (f, f.Footer);

            return (null, null);
        }

        private static class PartKeys
        {
            public const string Body = "body";
            public const string Footnotes = "footnotes";
            public const string Endnotes = "endnotes";
            public const string Header = "header:";
            public const string Footer = "footer:";
        }
    }
}
