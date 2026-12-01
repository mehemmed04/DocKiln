using System.Collections.Generic;
using System.Runtime.CompilerServices;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;

namespace DocKiln.Engine
{
    /// <summary>Small helpers over the WordprocessingML DOM.</summary>
    internal static class WordXml
    {
        /// <summary>
        /// True when the element (a paragraph, run or inline container) holds something visible:
        /// non-empty text, a tab, a break, a drawing, a field, a footnote reference, ...
        /// Bookmarks, proofing marks and empty runs do not count.
        /// </summary>
        public static bool HasContent(OpenXmlElement element)
        {
            foreach (var child in element.ChildElements)
            {
                if (IsContent(child)) return true;
            }
            return false;
        }

        /// <summary>True when this single child element of a paragraph or run is (or holds) visible content.</summary>
        public static bool IsContent(OpenXmlElement child)
        {
            switch (child)
            {
                case ParagraphProperties _:
                case RunProperties _:
                case SdtProperties _:
                case SdtEndCharProperties _:
                case BookmarkStart _:
                case BookmarkEnd _:
                case ProofError _:
                case PermStart _:
                case PermEnd _:
                case CommentRangeStart _:
                case CommentRangeEnd _:
                case LastRenderedPageBreak _:
                case MoveFromRangeStart _:
                case MoveFromRangeEnd _:
                case MoveToRangeStart _:
                case MoveToRangeEnd _:
                    return false;
                case Text text:
                    return text.Text.Length > 0;
                case Run _:
                case Hyperlink _:
                case SimpleField _:
                case SdtRun _:
                case SdtContentRun _:
                case InsertedRun _:
                case CustomXmlRun _:
                    return HasContent(child);
                default:
                    return true;
            }
        }

        /// <summary>The text of the paragraph's own runs (text boxes inside it excluded).</summary>
        public static string GetOwnText(Paragraph paragraph)
        {
            var sb = new StringBuilder();
            foreach (var t in CollectOwnTexts(paragraph)) sb.Append(t.Text);
            return sb.ToString();
        }

        /// <summary>The <c>w:t</c> elements that belong to this paragraph, in order (paragraphs nested in text boxes excluded).</summary>
        public static List<Text> CollectOwnTexts(Paragraph paragraph)
        {
            var result = new List<Text>();
            Collect(paragraph, result);
            return result;
        }

        private static void Collect(OpenXmlElement element, List<Text> result)
        {
            foreach (var child in element.ChildElements)
            {
                if (child is Text text)
                {
                    result.Add(text);
                }
                else if (child is Paragraph)
                {
                    // nested paragraph (text box): processed on its own
                }
                else if (child.HasChildren)
                {
                    Collect(child, result);
                }
            }
        }

        public static Text MakeText(string value)
        {
            return new Text(value) { Space = SpaceProcessingModeValues.Preserve };
        }

        /// <summary>A new empty run with the same attributes and run properties as <paramref name="template"/>.</summary>
        public static Run CloneRunShell(Run template)
        {
            var run = (Run)template.CloneNode(false);
            var properties = template.RunProperties;
            if (properties != null) run.AppendChild(properties.CloneNode(true));
            return run;
        }

        public static bool HasSectionBreak(Paragraph paragraph)
        {
            return paragraph.ParagraphProperties?.GetFirstChild<SectionProperties>() != null;
        }

        /// <summary>The chain of elements from <paramref name="root"/> (inclusive) down to <paramref name="element"/> (inclusive).</summary>
        public static List<OpenXmlElement> PathFromRoot(OpenXmlElement element, OpenXmlElement root)
        {
            var path = new List<OpenXmlElement>();
            for (var e = element; e != null; e = e.Parent)
            {
                path.Add(e);
                if (ReferenceEquals(e, root)) break;
            }
            path.Reverse();
            return path;
        }

        /// <summary>
        /// Appends <paramref name="text"/> to <paramref name="run"/>: line breaks become <c>w:br</c>, tabs <c>w:tab</c>,
        /// form feeds page breaks; characters that XML cannot hold are dropped.
        /// </summary>
        public static void AppendText(Run run, string text)
        {
            var sb = new StringBuilder();
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                switch (c)
                {
                    case '\r':
                        Flush(run, sb);
                        run.AppendChild(new Break());
                        if (i + 1 < text.Length && text[i + 1] == '\n') i++;
                        break;
                    case '\n':
                    case '\u2028':
                    case '\v':
                        Flush(run, sb);
                        run.AppendChild(new Break());
                        break;
                    case '\f':
                        Flush(run, sb);
                        run.AppendChild(new Break { Type = BreakValues.Page });
                        break;
                    case '\t':
                        Flush(run, sb);
                        run.AppendChild(new TabChar());
                        break;
                    default:
                        if (char.IsHighSurrogate(c))
                        {
                            if (i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]))
                            {
                                sb.Append(c).Append(text[i + 1]);
                                i++;
                            }
                        }
                        else if (IsXmlChar(c))
                        {
                            sb.Append(c);
                        }
                        break;
                }
            }
            Flush(run, sb);
        }

        private static void Flush(Run run, StringBuilder sb)
        {
            if (sb.Length == 0) return;
            run.AppendChild(MakeText(sb.ToString()));
            sb.Clear();
        }

        private static bool IsXmlChar(char c)
        {
            if (c < 0x20) return c == '\t' || c == '\n' || c == '\r';
            if (char.IsLowSurrogate(c)) return false;
            return c != '\uFFFE' && c != '\uFFFF';
        }
    }

    /// <summary>Reference equality for DOM elements used as dictionary keys.</summary>
    internal sealed class ReferenceComparer : IEqualityComparer<OpenXmlElement>
    {
        public static readonly ReferenceComparer Instance = new ReferenceComparer();

        public bool Equals(OpenXmlElement? x, OpenXmlElement? y) => ReferenceEquals(x, y);

        public int GetHashCode(OpenXmlElement obj) => RuntimeHelpers.GetHashCode(obj);
    }
}
