using System.Collections.Generic;

namespace DocKiln.Parsing
{
    internal enum TagKind
    {
        Value,
        Each,
        If,
        Unless,
        Else,
        Close,
        Comment,
    }

    /// <summary>A parsed <c>{{...}}</c> tag.</summary>
    internal sealed class Tag
    {
        public Tag(TagKind kind, string raw)
        {
            Kind = kind;
            Raw = raw;
        }

        public TagKind Kind { get; }

        /// <summary>The tag exactly as typed, including the braces.</summary>
        public string Raw { get; }

        /// <summary>The value path (Value), the collection/condition (Each/If/Unless) or the <c>else if</c> condition (Else).</summary>
        public PathExpr? Path { get; set; }

        /// <summary>The format string after <c>:</c> in a value tag, trimmed; <c>null</c> when absent.</summary>
        public string? Format { get; set; }

        /// <summary>For Close tags: <c>each</c>, <c>if</c> or <c>unless</c>.</summary>
        public string? BlockName { get; set; }

        public bool IsBlockOpen => Kind == TagKind.Each || Kind == TagKind.If || Kind == TagKind.Unless;

        public string OpenName => Kind == TagKind.Each ? "each" : Kind == TagKind.If ? "if" : Kind == TagKind.Unless ? "unless" : "";

        public override string ToString() => Raw;
    }

    internal enum LoopVariable
    {
        None,
        Index,
        Number,
        First,
        Last,
        Key,
        Count,
    }

    /// <summary>One step of a path: a member name or a numeric index.</summary>
    internal readonly struct PathSegment
    {
        public PathSegment(string name)
        {
            Name = name;
            Index = -1;
        }

        public PathSegment(int index)
        {
            Name = null;
            Index = index;
        }

        public string? Name { get; }

        public int Index { get; }

        public bool IsIndex => Name == null;

        public override string ToString() => IsIndex ? "[" + Index + "]" : Name!;
    }

    /// <summary>A parsed data path such as <c>../Customer.Addresses[0].City</c>.</summary>
    internal sealed class PathExpr
    {
        public PathExpr(string text)
        {
            Text = text;
        }

        /// <summary>The path as typed (trimmed).</summary>
        public string Text { get; }

        /// <summary>Number of leading <c>../</c>.</summary>
        public int ParentLevels { get; set; }

        /// <summary>Starts at <c>@root</c>.</summary>
        public bool FromRoot { get; set; }

        /// <summary>Starts with <c>this</c> or <c>.</c>: no lookup in outer scopes.</summary>
        public bool ExplicitThis { get; set; }

        public LoopVariable LoopVariable { get; set; }

        public List<PathSegment> Segments { get; } = new List<PathSegment>();

        /// <summary>True for a plain single name like <c>img</c> (used to match tag handlers).</summary>
        public bool IsSimpleName =>
            ParentLevels == 0 && !FromRoot && !ExplicitThis && LoopVariable == LoopVariable.None &&
            Segments.Count == 1 && !Segments[0].IsIndex;

        public override string ToString() => Text;
    }
}
