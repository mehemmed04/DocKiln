using System.Collections.Generic;
using System.Linq;
using System.Text;
using DocKiln.Parsing;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using Tag = DocKiln.Parsing.Tag;

namespace DocKiln.Engine
{
    /// <summary>
    /// Compiles the content of one part root (Body, Header, Footer, Footnotes, Endnotes) into a node tree.
    /// <para>Steps:</para>
    /// <list type="number">
    /// <item>Per paragraph, tags split across runs are moved into the run where they start, then each tag is isolated in its own run.</item>
    /// <item>Block tags are paired per story (the part, or one text box) with a stack.</item>
    /// <item>Each block is classified, outermost first: table rows (tags in rows of the same table, or a block that is
    /// the whole content of a row), paragraphs (tags in sibling paragraphs, or a block that is a whole paragraph)
    /// or inline (all tags in one paragraph with other text around them).</item>
    /// <item>Paragraph blocks: each block tag is split out into its own marker paragraph, so the block covers whole
    /// paragraphs and leaves no empty lines. Row blocks: the tag runs are removed from the cells.</item>
    /// <item>The DOM is turned into nodes; elements without tags become static nodes that are deep-cloned when rendering.</item>
    /// </list>
    /// The DOM passed in is modified; it belongs to a private copy of the template.
    /// </summary>
    internal sealed class PartCompiler
    {
        private readonly OpenXmlElement _root;
        private readonly string _partName;
        private readonly List<TemplateError> _errors;
        private readonly int _initialErrorCount;

        private readonly List<TagRun> _tags = new List<TagRun>();
        private readonly Dictionary<OpenXmlElement, TagRun> _tagByRun = new Dictionary<OpenXmlElement, TagRun>(ReferenceComparer.Instance);
        private readonly Dictionary<OpenXmlElement, List<Span>> _spansByParent = new Dictionary<OpenXmlElement, List<Span>>(ReferenceComparer.Instance);
        private readonly HashSet<OpenXmlElement> _dynamic = new HashSet<OpenXmlElement>(ReferenceComparer.Instance);
        private readonly HashSet<OpenXmlElement> _structuralMarkers = new HashSet<OpenXmlElement>(ReferenceComparer.Instance);

        public PartCompiler(OpenXmlElement root, string partName, List<TemplateError> errors)
        {
            _root = root;
            _partName = partName;
            _errors = errors;
            _initialErrorCount = errors.Count;
        }

        private bool HasErrors => _errors.Count > _initialErrorCount;

        /// <summary>Returns the nodes for the root's children, or <c>null</c> when the part has no tags or has errors.</summary>
        public List<Node>? Compile()
        {
            foreach (var paragraph in _root.Descendants<Paragraph>().ToList())
            {
                NormalizeParagraph(paragraph);
            }

            if (_tags.Count == 0) return null;

            var blocks = PairBlocks();
            foreach (var block in blocks) Classify(block);
            if (HasErrors) return null;

            SplitParagraphMarkers(blocks);
            RemoveRowMarkers(blocks);
            BuildSpans(blocks);
            MarkDynamic();

            var nodes = BuildChildren(_root, new BuildContext());
            return HasErrors ? null : nodes;
        }

        // ------------------------------------------------------------------ step 1: runs

        private void NormalizeParagraph(Paragraph paragraph)
        {
            var texts = WordXml.CollectOwnTexts(paragraph);
            if (texts.Count == 0) return;

            var starts = new int[texts.Count];
            var lengths = new int[texts.Count];
            var sb = new StringBuilder();
            for (int i = 0; i < texts.Count; i++)
            {
                starts[i] = sb.Length;
                string t = texts[i].Text;
                lengths[i] = t.Length;
                sb.Append(t);
            }

            string full = sb.ToString();
            if (full.IndexOf("{{", System.StringComparison.Ordinal) < 0) return;

            string? location = null;
            string Location() => location ?? (location = Locations.Describe(paragraph, _root, _partName));

            var unclosed = new List<int>();
            var matches = TagScanner.Find(full, unclosed);
            foreach (int position in unclosed)
            {
                string excerpt = full.Substring(position, System.Math.Min(30, full.Length - position));
                AddError(TemplateErrorKind.InvalidTag, "'{{' is not closed by '}}' in the same paragraph: \"" + excerpt + "\".", Location(), null);
            }

            // Move the text of each tag that spans several w:t elements into the one where it starts,
            // so the tag keeps the formatting of its first character. Done from the last tag backwards,
            // because edits only touch text at or after the tag start.
            var modified = new bool[texts.Count];
            for (int k = matches.Count - 1; k >= 0; k--)
            {
                var m = matches[k];
                int a = TextIndexAt(starts, lengths, m.Start);
                int b = TextIndexAt(starts, lengths, m.End - 1);
                if (a == b) continue;

                string tagText = full.Substring(m.Start, m.Length);
                int offsetA = m.Start - starts[a];
                int offsetB = m.End - starts[b];

                SetText(texts[a], texts[a].Text.Substring(0, offsetA) + tagText);
                for (int i = a + 1; i < b; i++) SetText(texts[i], string.Empty);
                SetText(texts[b], texts[b].Text.Substring(offsetB));
                modified[a] = modified[b] = true;
                for (int i = a + 1; i < b; i++) modified[i] = true;
            }

            for (int i = 0; i < texts.Count; i++)
            {
                if (!modified[i] || texts[i].Text.Length > 0) continue;
                var run = texts[i].Parent;
                texts[i].Remove();
                if (run is Run r && !r.ChildElements.Any(c => !(c is RunProperties))) r.Remove();
            }

            // Isolate every tag in a run of its own.
            foreach (var text in texts)
            {
                if (text.Parent is Run run)
                {
                    string value = text.Text;
                    if (value.IndexOf("{{", System.StringComparison.Ordinal) < 0) continue;
                    var inText = TagScanner.Find(value, null);
                    if (inText.Count > 0) IsolateTags(run, text, inText, paragraph, Location);
                }
            }
        }

        private static int TextIndexAt(int[] starts, int[] lengths, int position)
        {
            for (int i = 0; i < starts.Length; i++)
            {
                if (position >= starts[i] && position < starts[i] + lengths[i]) return i;
            }
            return starts.Length - 1;
        }

        private static void SetText(Text text, string value)
        {
            text.Text = value;
            text.Space = SpaceProcessingModeValues.Preserve;
        }

        private void IsolateTags(Run run, Text text, List<TagScanner.Match> matches, Paragraph paragraph, System.Func<string> location)
        {
            var parent = run.Parent!;
            var before = new List<OpenXmlElement>();
            var after = new List<OpenXmlElement>();
            bool seen = false;
            foreach (var child in run.ChildElements)
            {
                if (child is RunProperties) continue;
                if (ReferenceEquals(child, text))
                {
                    seen = true;
                    continue;
                }
                (seen ? after : before).Add(child);
            }

            string value = text.Text;
            var output = new List<Run>();
            var current = WordXml.CloneRunShell(run);
            foreach (var child in before)
            {
                child.Remove();
                current.AppendChild(child);
            }

            int position = 0;
            foreach (var m in matches)
            {
                if (m.Start > position) current.AppendChild(WordXml.MakeText(value.Substring(position, m.Start - position)));
                if (HasChildrenBesidesProperties(current)) output.Add(current);

                string raw = value.Substring(m.Start, m.Length);
                var tagRun = WordXml.CloneRunShell(run);
                tagRun.AppendChild(WordXml.MakeText(raw));
                output.Add(tagRun);
                RegisterTag(tagRun, raw, paragraph, location());

                current = WordXml.CloneRunShell(run);
                position = m.End;
            }

            if (position < value.Length) current.AppendChild(WordXml.MakeText(value.Substring(position)));
            foreach (var child in after)
            {
                child.Remove();
                current.AppendChild(child);
            }
            if (HasChildrenBesidesProperties(current)) output.Add(current);

            foreach (var r in output) parent.InsertBefore(r, run);
            run.Remove();
        }

        private static bool HasChildrenBesidesProperties(Run run) => run.ChildElements.Any(c => !(c is RunProperties));

        private void RegisterTag(Run run, string raw, Paragraph paragraph, string location)
        {
            var tag = TagParser.Parse(raw, out string? error);
            if (tag == null)
            {
                AddError(TemplateErrorKind.InvalidTag, "Invalid tag " + raw + ": " + error, location, raw);
                return;
            }

            var story = (OpenXmlElement?)paragraph.Ancestors<TextBoxContent>().FirstOrDefault() ?? _root;
            var tagRun = new TagRun(run, tag, paragraph, location, story);
            _tags.Add(tagRun);
            _tagByRun[run] = tagRun;
        }

        // ------------------------------------------------------------------ step 2: pairing

        private List<Block> PairBlocks()
        {
            var blocks = new List<Block>();
            var stories = new List<OpenXmlElement>();
            var byStory = new Dictionary<OpenXmlElement, List<TagRun>>(ReferenceComparer.Instance);
            foreach (var t in _tags)
            {
                if (!byStory.TryGetValue(t.Story, out var list))
                {
                    list = new List<TagRun>();
                    byStory[t.Story] = list;
                    stories.Add(t.Story);
                }
                list.Add(t);
            }

            foreach (var story in stories)
            {
                var stack = new List<Block>();
                foreach (var t in byStory[story])
                {
                    switch (t.Tag.Kind)
                    {
                        case TagKind.Each:
                        case TagKind.If:
                        case TagKind.Unless:
                            var block = new Block(t, stack.Count > 0 ? stack[stack.Count - 1] : null);
                            t.Block = block;
                            stack.Add(block);
                            blocks.Add(block);
                            break;

                        case TagKind.Else:
                            AttachElse(t, stack);
                            break;

                        case TagKind.Close:
                            CloseBlock(t, stack);
                            break;
                    }
                }

                foreach (var open in stack)
                {
                    AddError(TemplateErrorKind.UnclosedBlock,
                        open.Open.Tag.Raw + " has no matching {{/" + open.Open.Tag.OpenName + "}}.",
                        open.Open.Location, open.Open.Tag.Raw);
                }
            }

            return blocks.Where(b => b.Close != null).ToList();
        }

        private void AttachElse(TagRun t, List<Block> stack)
        {
            if (stack.Count == 0)
            {
                AddError(TemplateErrorKind.MisplacedElse, t.Tag.Raw + " is not inside an {{#if}}, {{#unless}} or {{#each}} block.", t.Location, t.Tag.Raw);
                return;
            }

            var top = stack[stack.Count - 1];
            var kind = top.Open.Tag.Kind;
            if (t.Tag.Path != null && kind != TagKind.If)
            {
                AddError(TemplateErrorKind.MisplacedElse, t.Tag.Raw + " can only be used inside {{#if}}; inside " + top.Open.Tag.Raw + " use {{else}}.", t.Location, t.Tag.Raw);
                return;
            }

            if (top.Elses.Count > 0 && top.Elses[top.Elses.Count - 1].Tag.Path == null)
            {
                AddError(TemplateErrorKind.MisplacedElse, "The block " + top.Open.Tag.Raw + " already has an {{else}}; " + t.Tag.Raw + " cannot follow it.", t.Location, t.Tag.Raw);
                return;
            }

            top.Elses.Add(t);
            t.Block = top;
        }

        private void CloseBlock(TagRun t, List<Block> stack)
        {
            string name = t.Tag.BlockName!;
            int match = -1;
            for (int i = stack.Count - 1; i >= 0; i--)
            {
                if (stack[i].Open.Tag.OpenName == name)
                {
                    match = i;
                    break;
                }
            }

            if (match < 0)
            {
                string message = stack.Count == 0
                    ? t.Tag.Raw + " has no matching {{#" + name + "}}."
                    : t.Tag.Raw + " does not match the open block " + stack[stack.Count - 1].Open.Tag.Raw + " (at " + stack[stack.Count - 1].Open.Location + ").";
                AddError(TemplateErrorKind.UnexpectedClose, message, t.Location, t.Tag.Raw);
                return;
            }

            for (int i = stack.Count - 1; i > match; i--)
            {
                var inner = stack[i];
                AddError(TemplateErrorKind.UnclosedBlock,
                    inner.Open.Tag.Raw + " is not closed before " + t.Tag.Raw + " (at " + t.Location + "). Add {{/" + inner.Open.Tag.OpenName + "}} before it.",
                    inner.Open.Location, inner.Open.Tag.Raw);
                stack.RemoveAt(i);
            }

            var block = stack[match];
            block.Close = t;
            t.Block = block;
            stack.RemoveAt(match);
        }

        // ------------------------------------------------------------------ step 3: placement

        /// <summary>
        /// Decides how a block is cut out of the document. Blocks are classified outermost first, so the tags of
        /// enclosing row/paragraph blocks are already known as markers (they do not count as content).
        /// </summary>
        private void Classify(Block block)
        {
            int errorsBefore = _errors.Count;
            ClassifyCore(block);
            if (_errors.Count == errorsBefore && block.Placement != Placement.Inline)
            {
                foreach (var t in block.AllTags()) _structuralMarkers.Add(t.Run);
            }
        }

        private void ClassifyCore(Block block)
        {
            var all = block.AllTags();
            var open = block.Open;
            var close = block.Close!;

            if (all.All(t => ReferenceEquals(t.Paragraph, open.Paragraph)))
            {
                var parent = open.Run.Parent;
                if (all.Any(t => !ReferenceEquals(t.Run.Parent, parent)))
                {
                    AddError(TemplateErrorKind.InvalidBlockPlacement,
                        "The tags of " + open.Tag.Raw + " ... " + close.Tag.Raw + " must be at the same level of the paragraph; one of them is inside a hyperlink, content control or tracked change and the other is not.",
                        open.Location, open.Tag.Raw);
                    return;
                }

                // A block that is the whole content of a table row repeats or hides the row ...
                if (block.Elses.Count == 0 && CoversRow(block, out var wholeRow))
                {
                    block.Placement = Placement.Rows;
                    block.Table = (Table)wholeRow.Parent!;
                    block.StartRow = block.EndRow = wholeRow;
                    return;
                }

                // ... one that is the whole paragraph repeats or hides the paragraph (e.g. a list item) ...
                if (parent is Paragraph && CoversParagraph(block))
                {
                    block.Placement = Placement.Paragraphs;
                    return;
                }

                // ... anything else stays inside the paragraph.
                block.Placement = Placement.Inline;
                return;
            }

            var pathOpen = WordXml.PathFromRoot(open.Paragraph, _root);
            var pathClose = WordXml.PathFromRoot(close.Paragraph, _root);
            int depth = 0;
            while (depth + 1 < pathOpen.Count && depth + 1 < pathClose.Count && ReferenceEquals(pathOpen[depth + 1], pathClose[depth + 1])) depth++;
            var lca = pathOpen[depth];
            var childOpen = depth + 1 < pathOpen.Count ? pathOpen[depth + 1] : null;
            var childClose = depth + 1 < pathClose.Count ? pathClose[depth + 1] : null;

            if (ReferenceEquals(childOpen, open.Paragraph) && ReferenceEquals(childClose, close.Paragraph))
            {
                foreach (var t in all)
                {
                    if (!(t.Run.Parent is Paragraph))
                    {
                        AddError(TemplateErrorKind.InvalidBlockPlacement,
                            t.Tag.Raw + " is inside a hyperlink, content control or tracked change, but its block spans several paragraphs. Move the tag out of it.",
                            t.Location, t.Tag.Raw);
                        return;
                    }
                }

                foreach (var e in block.Elses)
                {
                    if (!ReferenceEquals(e.Paragraph.Parent, lca))
                    {
                        AddError(TemplateErrorKind.MisplacedElse,
                            e.Tag.Raw + " must be in a paragraph at the same level as " + open.Tag.Raw + " and " + close.Tag.Raw + " (not inside a table or text box between them).",
                            e.Location, e.Tag.Raw);
                        return;
                    }
                }

                block.Placement = Placement.Paragraphs;
                return;
            }

            Table? table = null;
            TableRow? startRow = null;
            TableRow? endRow = null;
            if (lca is TableRow row && row.Parent is Table rowTable)
            {
                table = rowTable;
                startRow = endRow = row;
            }
            else if (lca is Table t2 && childOpen is TableRow ro && childClose is TableRow rc)
            {
                table = t2;
                startRow = ro;
                endRow = rc;
            }

            if (table == null || startRow == null || endRow == null)
            {
                AddError(TemplateErrorKind.InvalidBlockPlacement,
                    open.Tag.Raw + " and its " + close.Tag.Raw + " (at " + close.Location + ") must be in the same paragraph, in paragraphs at the same level " +
                    "(for example both in the body, or both in one table cell), or in rows of the same table.",
                    open.Location, open.Tag.Raw);
                return;
            }

            var rows = table.Elements<TableRow>().ToList();
            int startIndex = rows.IndexOf(startRow);
            int previous = startIndex;
            foreach (var e in block.Elses)
            {
                var path = WordXml.PathFromRoot(e.Paragraph, _root);
                int tableAt = path.FindIndex(x => ReferenceEquals(x, table));
                var elseRow = tableAt >= 0 && tableAt + 1 < path.Count ? path[tableAt + 1] as TableRow : null;
                int elseIndex = elseRow == null ? -1 : rows.IndexOf(elseRow);
                if (elseRow == null || elseIndex <= previous)
                {
                    AddError(TemplateErrorKind.MisplacedElse,
                        "In a block that repeats or hides table rows, " + e.Tag.Raw + " must be in a later row than " +
                        (previous == startIndex ? open.Tag.Raw : "the previous {{else}}") + ". The rows from " + e.Tag.Raw + " to " + close.Tag.Raw + " form that branch.",
                        e.Location, e.Tag.Raw);
                    return;
                }
                block.ElseRows.Add(elseRow);
                previous = elseIndex;
            }

            block.Placement = Placement.Rows;
            block.Table = table;
            block.StartRow = startRow;
            block.EndRow = endRow;
        }

        /// <summary>True when nothing but whitespace (or enclosing block tags) comes before the open tag and after the close tag in its table row.</summary>
        private bool CoversRow(Block block, out TableRow row)
        {
            row = null!;
            TableRow? found = null;
            for (var e = block.Open.Paragraph.Parent; e != null && !ReferenceEquals(e, _root); e = e.Parent)
            {
                if (e is TextBoxContent) return false;
                if (e is TableRow r)
                {
                    found = r;
                    break;
                }
            }
            if (found == null || !(found.Parent is Table)) return false;

            var sb = new StringBuilder();
            int openStart = -1;
            int closeEnd = -1;
            foreach (var text in found.Descendants<Text>())
            {
                var run = text.Parent;
                if (ReferenceEquals(run, block.Open.Run)) openStart = sb.Length;
                if (run != null && _structuralMarkers.Contains(run)) continue;
                sb.Append(text.Text);
                if (ReferenceEquals(run, block.Close!.Run)) closeEnd = sb.Length;
            }
            if (openStart < 0 || closeEnd < 0) return false;

            string all = sb.ToString();
            if (all.Substring(0, openStart).Trim().Length > 0 || all.Substring(closeEnd).Trim().Length > 0) return false;
            row = found;
            return true;
        }

        /// <summary>True when the open tag is the first and the close tag the last content of the paragraph.</summary>
        private bool CoversParagraph(Block block)
        {
            var paragraph = block.Open.Run.Parent!;
            bool beforeOpen = true;
            bool afterClose = false;
            foreach (var child in paragraph.ChildElements)
            {
                if (ReferenceEquals(child, block.Open.Run))
                {
                    beforeOpen = false;
                    continue;
                }
                if (ReferenceEquals(child, block.Close!.Run))
                {
                    afterClose = true;
                    continue;
                }
                if ((beforeOpen || afterClose) && !_structuralMarkers.Contains(child) && WordXml.IsContent(child)) return false;
            }
            return true;
        }

        // ------------------------------------------------------------------ step 4: restructure

        private void SplitParagraphMarkers(List<Block> blocks)
        {
            var paragraphs = new List<Paragraph>();
            var markers = new Dictionary<OpenXmlElement, HashSet<OpenXmlElement>>(ReferenceComparer.Instance);
            foreach (var block in blocks)
            {
                if (block.Placement != Placement.Paragraphs) continue;
                foreach (var t in block.AllTags())
                {
                    if (!markers.TryGetValue(t.Paragraph, out var set))
                    {
                        set = new HashSet<OpenXmlElement>(ReferenceComparer.Instance);
                        markers[t.Paragraph] = set;
                        paragraphs.Add(t.Paragraph);
                    }
                    set.Add(t.Run);
                }
            }

            foreach (var paragraph in paragraphs) Split(paragraph, markers[paragraph]);
        }

        /// <summary>
        /// Splits a paragraph at its block tags: the text before and after each tag stays in paragraphs of its own
        /// (with the same paragraph properties) and each tag goes into a marker paragraph. Empty pieces are dropped.
        /// </summary>
        private void Split(Paragraph paragraph, HashSet<OpenXmlElement> markerRuns)
        {
            var parent = paragraph.Parent!;
            var properties = paragraph.ParagraphProperties;
            bool sectionBreak = WordXml.HasSectionBreak(paragraph);

            var pieces = new List<Paragraph>();
            var isMarker = new List<bool>();
            var current = (Paragraph)paragraph.CloneNode(false);
            foreach (var child in paragraph.ChildElements.ToList())
            {
                if (child is ParagraphProperties) continue;
                child.Remove();
                if (markerRuns.Contains(child))
                {
                    pieces.Add(current);
                    isMarker.Add(false);

                    var marker = new Paragraph();
                    marker.AppendChild(child);
                    _tagByRun[child].MarkerParagraph = marker;
                    pieces.Add(marker);
                    isMarker.Add(true);

                    current = (Paragraph)paragraph.CloneNode(false);
                }
                else
                {
                    current.AppendChild(child);
                }
            }
            pieces.Add(current);
            isMarker.Add(false);

            int last = pieces.Count - 1;
            for (int i = 0; i < pieces.Count; i++)
            {
                var piece = pieces[i];
                if (!isMarker[i])
                {
                    bool keep = WordXml.HasContent(piece) || (i == last && sectionBreak);
                    if (!keep) continue;
                    if (properties != null)
                    {
                        var copy = (ParagraphProperties)properties.CloneNode(true);
                        if (i != last) copy.GetFirstChild<SectionProperties>()?.Remove();
                        piece.PrependChild(copy);
                    }
                }
                parent.InsertBefore(piece, paragraph);
            }
            paragraph.Remove();
        }

        private void RemoveRowMarkers(List<Block> blocks)
        {
            var affected = new List<Paragraph>();
            foreach (var block in blocks)
            {
                if (block.Placement != Placement.Rows) continue;
                foreach (var t in block.AllTags())
                {
                    var paragraph = t.Run.Ancestors<Paragraph>().FirstOrDefault();
                    t.Run.Remove();
                    t.Removed = true;
                    if (paragraph != null) affected.Add(paragraph);
                }
            }

            foreach (var paragraph in affected)
            {
                var container = paragraph.Parent;
                if (container == null || WordXml.HasContent(paragraph) || WordXml.HasSectionBreak(paragraph)) continue;
                bool hasOtherBlocks = container.ChildElements.Any(c => !ReferenceEquals(c, paragraph) && (c is Paragraph || c is Table || c is SdtBlock));
                if (hasOtherBlocks) paragraph.Remove();
            }
        }

        private void BuildSpans(List<Block> blocks)
        {
            foreach (var block in blocks)
            {
                Span span;
                switch (block.Placement)
                {
                    case Placement.Inline:
                        span = new Span(block, block.Open.Run.Parent!, block.Open.Run, block.Close!.Run,
                            block.Elses.Select(e => (OpenXmlElement)e.Run).ToList(), inclusive: false);
                        break;
                    case Placement.Paragraphs:
                        var start = block.Open.MarkerParagraph!;
                        span = new Span(block, start.Parent!, start, block.Close!.MarkerParagraph!,
                            block.Elses.Select(e => (OpenXmlElement)e.MarkerParagraph!).ToList(), inclusive: false);
                        break;
                    default:
                        span = new Span(block, block.Table!, block.StartRow!, block.EndRow!,
                            block.ElseRows.Cast<OpenXmlElement>().ToList(), inclusive: true);
                        break;
                }

                block.Span = span;
                if (!_spansByParent.TryGetValue(span.Parent, out var list))
                {
                    list = new List<Span>();
                    _spansByParent[span.Parent] = list;
                }
                list.Add(span);
            }

            // Nest spans that share a parent element, following the block nesting.
            foreach (var block in blocks)
            {
                var span = block.Span!;
                for (var outer = block.Outer; outer != null; outer = outer.Outer)
                {
                    if (outer.Span != null && ReferenceEquals(outer.Span.Parent, span.Parent))
                    {
                        span.IsNested = true;
                        outer.Span.Children.Add(span);
                        break;
                    }
                }
            }
        }

        private void MarkDynamic()
        {
            foreach (var t in _tags)
            {
                if (!t.Removed) MarkWithAncestors(t.Run);
            }
            foreach (var parent in _spansByParent.Keys) MarkWithAncestors(parent);
        }

        private void MarkWithAncestors(OpenXmlElement element)
        {
            for (var e = element; e != null; e = e.Parent)
            {
                if (!_dynamic.Add(e)) break;
                if (ReferenceEquals(e, _root)) break;
            }
        }

        // ------------------------------------------------------------------ step 5: nodes

        private sealed class BuildContext
        {
            public bool SawComment { get; set; }
        }

        private List<Node> BuildChildren(OpenXmlElement element, BuildContext context)
        {
            var children = element.ChildElements.ToList();
            var spans = _spansByParent.TryGetValue(element, out var all) ? all.Where(s => !s.IsNested).ToList() : new List<Span>();

            Dictionary<OpenXmlElement, int>? index = null;
            if (all != null)
            {
                index = new Dictionary<OpenXmlElement, int>(ReferenceComparer.Instance);
                for (int i = 0; i < children.Count; i++) index[children[i]] = i;
            }

            return BuildRange(children, index, 0, children.Count - 1, spans, context);
        }

        private List<Node> BuildRange(List<OpenXmlElement> children, Dictionary<OpenXmlElement, int>? index, int from, int to, List<Span> spans, BuildContext context)
        {
            var nodes = new List<Node>();
            var sorted = spans.OrderBy(s => index![s.Start]).ToList();

            int previousEnd = from - 1;
            var valid = new List<Span>();
            foreach (var span in sorted)
            {
                int start = index![span.Start];
                int end = index[span.End];
                if (start <= previousEnd || start < from || end > to)
                {
                    AddError(TemplateErrorKind.InvalidBlockPlacement,
                        span.Block.Open.Tag.Raw + " overlaps another block in the same table rows. Blocks that repeat or hide rows must not share a row unless one is inside the other.",
                        span.Block.Open.Location, span.Block.Open.Tag.Raw);
                    continue;
                }
                valid.Add(span);
                previousEnd = end;
            }

            int k = 0;
            int i = from;
            while (i <= to)
            {
                if (k < valid.Count && index![valid[k].Start] == i)
                {
                    var span = valid[k++];
                    nodes.Add(BuildSpan(span, children, index));
                    i = index[span.End] + 1;
                    continue;
                }

                BuildElement(children[i], nodes, context);
                i++;
            }
            return nodes;
        }

        private Node BuildSpan(Span span, List<OpenXmlElement> children, Dictionary<OpenXmlElement, int> index)
        {
            int start = index[span.Start];
            int end = index[span.End];
            var elses = span.Elses.Select(e => index[e]).ToList();

            var bounds = new List<(int From, int To)>();
            if (span.Inclusive)
            {
                int current = start;
                foreach (int e in elses)
                {
                    bounds.Add((current, e - 1));
                    current = e;
                }
                bounds.Add((current, end));
            }
            else
            {
                int current = start + 1;
                foreach (int e in elses)
                {
                    bounds.Add((current, e - 1));
                    current = e + 1;
                }
                bounds.Add((current, end - 1));
            }

            var nested = bounds.Select(_ => new List<Span>()).ToList();
            foreach (var child in span.Children)
            {
                int cs = index[child.Start];
                int ce = index[child.End];
                int segment = bounds.FindIndex(b => cs >= b.From && ce <= b.To);
                if (segment < 0)
                {
                    AddError(TemplateErrorKind.InvalidBlockPlacement,
                        child.Block.Open.Tag.Raw + " crosses an {{else}} of " + span.Block.Open.Tag.Raw + ". A block must end before the {{else}} or start after it.",
                        child.Block.Open.Location, child.Block.Open.Tag.Raw);
                    continue;
                }
                nested[segment].Add(child);
            }

            var bodies = new List<List<Node>>();
            for (int i = 0; i < bounds.Count; i++)
            {
                bodies.Add(BuildRange(children, index, bounds[i].From, bounds[i].To, nested[i], new BuildContext()));
            }

            var block = span.Block;
            var openTag = block.Open.Tag;
            if (openTag.Kind == TagKind.Each)
            {
                return new EachNode(openTag, block.Open.Location, bodies[0], bodies.Count > 1 ? bodies[1] : null);
            }

            var branches = new List<ConditionalNode.Branch>
            {
                new ConditionalNode.Branch(openTag, openTag.Path!, openTag.Kind == TagKind.Unless, bodies[0], block.Open.Location),
            };
            List<Node>? otherwise = null;
            for (int i = 0; i < block.Elses.Count; i++)
            {
                var elseTag = block.Elses[i];
                if (elseTag.Tag.Path != null)
                    branches.Add(new ConditionalNode.Branch(elseTag.Tag, elseTag.Tag.Path, false, bodies[i + 1], elseTag.Location));
                else
                    otherwise = bodies[i + 1];
            }
            return new ConditionalNode(branches, otherwise);
        }

        private void BuildElement(OpenXmlElement child, List<Node> nodes, BuildContext context)
        {
            if (_tagByRun.TryGetValue(child, out var tagRun))
            {
                if (tagRun.Tag.Kind == TagKind.Value)
                    nodes.Add(new ValueNode(tagRun.Tag, (Run)child, tagRun.Location));
                else if (tagRun.Tag.Kind == TagKind.Comment)
                    context.SawComment = true;
                return;
            }

            if (_dynamic.Contains(child))
            {
                var inner = new BuildContext();
                var kids = BuildChildren(child, inner);
                bool removeIfEmpty = child is Paragraph paragraph
                    && !WordXml.HasSectionBreak(paragraph)
                    && (inner.SawComment || kids.Any(n => n is EachNode || n is ConditionalNode))
                    && !kids.Any(IsContentNode);
                nodes.Add(new ElementNode(child, kids, removeIfEmpty));
                return;
            }

            nodes.Add(new StaticNode(child));
        }

        private static bool IsContentNode(Node node)
        {
            switch (node)
            {
                case ValueNode _:
                case ElementNode _:
                    return true;
                case StaticNode s:
                    return WordXml.IsContent(s.Element);
                default:
                    return false;
            }
        }

        private void AddError(TemplateErrorKind kind, string message, string location, string? tag)
        {
            _errors.Add(new TemplateError(kind, message, location, tag));
        }

        // ------------------------------------------------------------------ model

        private enum Placement
        {
            Inline,
            Paragraphs,
            Rows,
        }

        private sealed class TagRun
        {
            public TagRun(Run run, Tag tag, Paragraph paragraph, string location, OpenXmlElement story)
            {
                Run = run;
                Tag = tag;
                Paragraph = paragraph;
                Location = location;
                Story = story;
            }

            public Run Run { get; }

            public Tag Tag { get; }

            /// <summary>The paragraph the tag was found in (before any split).</summary>
            public Paragraph Paragraph { get; }

            public string Location { get; }

            public OpenXmlElement Story { get; }

            public Block? Block { get; set; }

            public Paragraph? MarkerParagraph { get; set; }

            public bool Removed { get; set; }
        }

        private sealed class Block
        {
            public Block(TagRun open, Block? outer)
            {
                Open = open;
                Outer = outer;
            }

            public TagRun Open { get; }

            public Block? Outer { get; }

            public List<TagRun> Elses { get; } = new List<TagRun>();

            public TagRun? Close { get; set; }

            public Placement Placement { get; set; }

            public Table? Table { get; set; }

            public TableRow? StartRow { get; set; }

            public TableRow? EndRow { get; set; }

            public List<TableRow> ElseRows { get; } = new List<TableRow>();

            public Span? Span { get; set; }

            public List<TagRun> AllTags()
            {
                var all = new List<TagRun> { Open };
                all.AddRange(Elses);
                if (Close != null) all.Add(Close);
                return all;
            }
        }

        /// <summary>A block expressed as a range of sibling elements under one parent element.</summary>
        private sealed class Span
        {
            public Span(Block block, OpenXmlElement parent, OpenXmlElement start, OpenXmlElement end, List<OpenXmlElement> elses, bool inclusive)
            {
                Block = block;
                Parent = parent;
                Start = start;
                End = end;
                Elses = elses;
                Inclusive = inclusive;
            }

            public Block Block { get; }

            public OpenXmlElement Parent { get; }

            /// <summary>First element: the opening marker (exclusive spans) or the first row (inclusive spans).</summary>
            public OpenXmlElement Start { get; }

            public OpenXmlElement End { get; }

            public List<OpenXmlElement> Elses { get; }

            /// <summary>True for table rows: the rows holding the tags are part of the block. False for markers, which render nothing.</summary>
            public bool Inclusive { get; }

            public bool IsNested { get; set; }

            public List<Span> Children { get; } = new List<Span>();
        }
    }
}
