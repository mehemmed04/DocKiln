using System;
using System.Collections.Generic;
using System.Globalization;
using DocKiln.Data;
using DocKiln.Extensibility;
using DocKiln.Parsing;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace DocKiln.Engine
{
    /// <summary>A data context: the root data, or one item of a loop.</summary>
    internal sealed class Scope
    {
        public Scope(object? value, Scope? parent, bool isLoop, int index, int count, string? key)
        {
            Value = value;
            Parent = parent;
            IsLoop = isLoop;
            Index = index;
            Count = count;
            Key = key;
        }

        public object? Value { get; }

        public Scope? Parent { get; }

        public bool IsLoop { get; }

        public int Index { get; }

        public int Count { get; }

        public string? Key { get; }
    }

    /// <summary>Renders compiled nodes with data into new DOM elements.</summary>
    internal sealed class Renderer
    {
        private readonly RenderOptions _options;
        private readonly CultureInfo _culture;
        private readonly Scope _root;
        private readonly MainDocumentPart _mainPart;
        private readonly Dictionary<string, ITagHandler> _handlers = new Dictionary<string, ITagHandler>(StringComparer.OrdinalIgnoreCase);
        private OpenXmlPart _hostPart;

        public Renderer(RenderOptions options, object? data, MainDocumentPart mainPart)
        {
            _options = options;
            _culture = options.EffectiveCulture;
            _root = new Scope(data, null, false, 0, 0, null);
            _mainPart = mainPart;
            _hostPart = mainPart;
            foreach (var handler in options.TagHandlers) _handlers[handler.Name] = handler;
        }

        public void RenderPart(CompiledPart part, OpenXmlElement outputRoot, OpenXmlPart hostPart)
        {
            _hostPart = hostPart;
            var output = new List<OpenXmlElement>();
            RenderNodes(part.Nodes, _root, output);
            outputRoot.RemoveAllChildren();
            outputRoot.Append(output);
        }

        private void RenderNodes(List<Node> nodes, Scope scope, IList<OpenXmlElement> output)
        {
            foreach (var node in nodes)
            {
                switch (node)
                {
                    case StaticNode s:
                        output.Add(s.Element.CloneNode(true));
                        break;
                    case ElementNode e:
                        RenderElement(e, scope, output);
                        break;
                    case ValueNode v:
                        RenderValue(v, scope, output);
                        break;
                    case EachNode each:
                        RenderEach(each, scope, output);
                        break;
                    case ConditionalNode c:
                        RenderConditional(c, scope, output);
                        break;
                }
            }
        }

        private void RenderElement(ElementNode node, Scope scope, IList<OpenXmlElement> output)
        {
            var clone = node.Element.CloneNode(false);
            var children = new List<OpenXmlElement>();
            RenderNodes(node.Children, scope, children);
            clone.Append(children);
            if (node.RemoveIfEmpty && !WordXml.HasContent(clone)) return;
            output.Add(clone);
        }

        private void RenderValue(ValueNode node, Scope scope, IList<OpenXmlElement> output)
        {
            var tag = node.Tag;
            var path = tag.Path!;

            if (_handlers.Count > 0 && tag.Format != null && path.IsSimpleName && _handlers.TryGetValue(path.Segments[0].Name!, out var handler))
            {
                RenderWithHandler(handler, node, scope, output);
                return;
            }

            if (!TryResolve(path, scope, out var value))
            {
                switch (_options.MissingValue)
                {
                    case MissingValue.KeepTag:
                        var keep = WordXml.CloneRunShell(node.TemplateRun);
                        WordXml.AppendText(keep, tag.Raw);
                        output.Add(keep);
                        return;
                    case MissingValue.Throw:
                        throw Missing(tag, path, node.Location);
                    default:
                        return;
                }
            }

            string text;
            try
            {
                text = ValueFormatter.Format(value, tag.Format, _culture);
            }
            catch (FormatException ex)
            {
                throw new TemplateException(
                    new TemplateError(TemplateErrorKind.InvalidFormat,
                        "Cannot format the value of " + tag.Raw + " (" + (value?.GetType().Name ?? "null") + ") with format '" + tag.Format + "': " + ex.Message,
                        node.Location, tag.Raw),
                    ex);
            }

            if (text.Length == 0) return;
            var run = WordXml.CloneRunShell(node.TemplateRun);
            WordXml.AppendText(run, text);
            output.Add(run);
        }

        private void RenderWithHandler(ITagHandler handler, ValueNode node, Scope scope, IList<OpenXmlElement> output)
        {
            var context = new TagHandlerContext(
                node.Tag.Format!,
                node.Tag.Raw,
                node.TemplateRun,
                _hostPart,
                _mainPart,
                _culture,
                output,
                node.Location,
                text =>
                {
                    var parsed = TagParser.ParsePath(text, out string? error);
                    if (parsed == null) throw new FormatException(error);
                    bool found = TryResolve(parsed, scope, out var v);
                    return (found, v);
                });

            try
            {
                handler.Render(context);
            }
            catch (TemplateException)
            {
                throw;
            }
            catch (Exception ex)
            {
                throw new TemplateException(
                    new TemplateError(TemplateErrorKind.HandlerFailed, "The '" + handler.Name + "' tag handler failed for " + node.Tag.Raw + ": " + ex.Message, node.Location, node.Tag.Raw),
                    ex);
            }
        }

        private void RenderEach(EachNode node, Scope scope, IList<OpenXmlElement> output)
        {
            var path = node.Tag.Path!;
            if (!TryResolve(path, scope, out var value))
            {
                if (_options.MissingValue == MissingValue.Throw) throw Missing(node.Tag, path, node.Location);
                value = null;
            }

            var items = value == null ? new List<LoopItem>() : ValueAccess.Enumerate(value);
            for (int i = 0; i < items.Count; i++)
            {
                var itemScope = new Scope(items[i].Value, scope, true, i, items.Count, items[i].Key);
                RenderNodes(node.Body, itemScope, output);
            }

            if (items.Count == 0 && node.Empty != null) RenderNodes(node.Empty, scope, output);
        }

        private void RenderConditional(ConditionalNode node, Scope scope, IList<OpenXmlElement> output)
        {
            foreach (var branch in node.Branches)
            {
                bool found = TryResolve(branch.Condition, scope, out var value);
                if (!found && _options.MissingValue == MissingValue.Throw) throw Missing(branch.Tag, branch.Condition, branch.Location);

                bool truthy = found && ValueAccess.IsTruthy(value);
                if (branch.Negate) truthy = !truthy;
                if (truthy)
                {
                    RenderNodes(branch.Body, scope, output);
                    return;
                }
            }

            if (node.Otherwise != null) RenderNodes(node.Otherwise, scope, output);
        }

        private static TemplateException Missing(Tag tag, PathExpr path, string location)
        {
            return new TemplateException(
                new TemplateError(TemplateErrorKind.MissingValue, "No value named '" + path.Text + "' was found in the data for " + tag.Raw + ".", location, tag.Raw),
                null);
        }

        /// <summary>
        /// Resolves a path. The first name is looked up in the current scope and then, if not found, in the outer scopes
        /// (unless the path starts with <c>this</c>, <c>../</c> or <c>@root</c>). A null in the middle of a path gives null.
        /// </summary>
        internal static bool TryResolve(PathExpr path, Scope scope, out object? value)
        {
            value = null;
            Scope? current = scope;

            if (path.FromRoot)
            {
                while (current.Parent != null) current = current.Parent;
            }

            for (int i = 0; i < path.ParentLevels; i++)
            {
                current = current.Parent;
                if (current == null) return false;
            }

            if (path.LoopVariable != LoopVariable.None)
            {
                var loop = current;
                while (loop != null && !loop.IsLoop) loop = loop.Parent;
                if (loop == null) return false;
                switch (path.LoopVariable)
                {
                    case LoopVariable.Index: value = loop.Index; break;
                    case LoopVariable.Number: value = loop.Index + 1; break;
                    case LoopVariable.First: value = loop.Index == 0; break;
                    case LoopVariable.Last: value = loop.Index == loop.Count - 1; break;
                    case LoopVariable.Count: value = loop.Count; break;
                    case LoopVariable.Key:
                        value = loop.Key;
                        return loop.Key != null;
                }
                return true;
            }

            var segments = path.Segments;
            if (segments.Count == 0)
            {
                value = current.Value;
                return true;
            }

            object? target;
            if (path.ExplicitThis || path.FromRoot || path.ParentLevels > 0)
            {
                if (!Step(current.Value, segments[0], out target)) return false;
            }
            else
            {
                bool found = false;
                target = null;
                for (var probe = current; probe != null; probe = probe.Parent)
                {
                    if (Step(probe.Value, segments[0], out target))
                    {
                        found = true;
                        break;
                    }
                }
                if (!found) return false;
            }

            for (int i = 1; i < segments.Count; i++)
            {
                if (target == null)
                {
                    value = null;
                    return true;
                }
                if (!Step(target, segments[i], out target)) return false;
            }

            value = target;
            return true;
        }

        private static bool Step(object? target, PathSegment segment, out object? value)
        {
            return segment.IsIndex
                ? ValueAccess.TryGetIndex(target, segment.Index, out value)
                : ValueAccess.TryGetMember(target, segment.Name!, out value);
        }
    }
}
