using System;
using System.Collections.Generic;
using DocKiln.Parsing;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using Tag = DocKiln.Parsing.Tag;

namespace DocKiln.Engine
{
    /// <summary>A compiled template is a tree of nodes over the (normalized) template DOM.</summary>
    internal abstract class Node
    {
    }

    /// <summary>An element without any tag inside: deep-cloned as is.</summary>
    internal sealed class StaticNode : Node
    {
        public StaticNode(OpenXmlElement element) => Element = element;

        public OpenXmlElement Element { get; }
    }

    /// <summary>An element with tags somewhere inside: shallow-cloned, then its children are rendered.</summary>
    internal sealed class ElementNode : Node
    {
        public ElementNode(OpenXmlElement element, List<Node> children, bool removeIfEmpty)
        {
            Element = element;
            Children = children;
            RemoveIfEmpty = removeIfEmpty;
        }

        public OpenXmlElement Element { get; }

        public List<Node> Children { get; }

        /// <summary>
        /// For paragraphs whose only content is inline blocks or comments: when everything inside renders
        /// to nothing, the paragraph is dropped instead of leaving an empty line.
        /// </summary>
        public bool RemoveIfEmpty { get; }
    }

    /// <summary>A value tag such as <c>{{Customer.Name}}</c> or <c>{{Total:N2}}</c>.</summary>
    internal sealed class ValueNode : Node
    {
        public ValueNode(Tag tag, Run templateRun, string location)
        {
            Tag = tag;
            TemplateRun = templateRun;
            Location = location;
        }

        public Tag Tag { get; }

        public Run TemplateRun { get; }

        public string Location { get; }
    }

    /// <summary><c>{{#each}} ... {{else}} ... {{/each}}</c>.</summary>
    internal sealed class EachNode : Node
    {
        public EachNode(Tag tag, string location, List<Node> body, List<Node>? empty)
        {
            Tag = tag;
            Location = location;
            Body = body;
            Empty = empty;
        }

        public Tag Tag { get; }

        public string Location { get; }

        public List<Node> Body { get; }

        /// <summary>Rendered once when the collection has no items (the <c>{{else}}</c> part); may be null.</summary>
        public List<Node>? Empty { get; }
    }

    /// <summary><c>{{#if}}</c> / <c>{{#unless}}</c> with optional <c>{{else if}}</c> branches and <c>{{else}}</c>.</summary>
    internal sealed class ConditionalNode : Node
    {
        public ConditionalNode(List<Branch> branches, List<Node>? otherwise)
        {
            Branches = branches;
            Otherwise = otherwise;
        }

        public List<Branch> Branches { get; }

        /// <summary>The plain <c>{{else}}</c> part; may be null.</summary>
        public List<Node>? Otherwise { get; }

        internal sealed class Branch
        {
            public Branch(Tag tag, PathExpr condition, bool negate, List<Node> body, string location)
            {
                Tag = tag;
                Condition = condition ?? throw new ArgumentNullException(nameof(condition));
                Negate = negate;
                Body = body;
                Location = location;
            }

            public Tag Tag { get; }

            public PathExpr Condition { get; }

            public bool Negate { get; }

            public List<Node> Body { get; }

            public string Location { get; }
        }
    }

    /// <summary>The compiled content of one part (body, a header, a footer, footnotes or endnotes).</summary>
    internal sealed class CompiledPart
    {
        public CompiledPart(string partKey, string name, List<Node> nodes)
        {
            PartKey = partKey;
            Name = name;
            Nodes = nodes;
        }

        /// <summary>
        /// Identifies the part in a fresh copy of the template: "body", "footnotes", "endnotes",
        /// or "header:"/"footer:" followed by the relationship id from the main part.
        /// </summary>
        public string PartKey { get; }

        public string Name { get; }

        /// <summary>The nodes that replace the children of the part's root (Body, Header, Footer, Footnotes, Endnotes).</summary>
        public List<Node> Nodes { get; }
    }

    internal sealed class CompiledTemplate
    {
        public List<CompiledPart> Parts { get; } = new List<CompiledPart>();

        public List<TemplateError> Errors { get; } = new List<TemplateError>();
    }
}
