namespace DocKiln
{
    /// <summary>The kind of problem described by a <see cref="TemplateError"/>.</summary>
    public enum TemplateErrorKind
    {
        /// <summary>The text between <c>{{</c> and <c>}}</c> is not a valid tag, or a <c>{{</c> has no closing <c>}}</c> in the same paragraph.</summary>
        InvalidTag = 0,

        /// <summary>A block tag such as <c>{{#each}}</c> or <c>{{#if}}</c> has no matching closing tag.</summary>
        UnclosedBlock = 1,

        /// <summary>A closing tag such as <c>{{/each}}</c> has no matching opening tag, or closes a different kind of block.</summary>
        UnexpectedClose = 2,

        /// <summary>An <c>{{else}}</c> appears outside a block, twice, or in a position the block does not support.</summary>
        MisplacedElse = 3,

        /// <summary>The opening and closing tags of a block are placed so that the block cannot be cut out of the document,
        /// for example one tag in the body and the other inside a table.</summary>
        InvalidBlockPlacement = 4,

        /// <summary>A tag refers to a name that does not exist in the data and <see cref="RenderOptions.MissingValue"/> is <see cref="MissingValue.Throw"/>.</summary>
        MissingValue = 5,

        /// <summary>A value could not be formatted with the format string of the tag, for example <c>{{Name:N2}}</c> on text.</summary>
        InvalidFormat = 6,

        /// <summary>A custom tag handler failed.</summary>
        HandlerFailed = 7,
    }

    /// <summary>A problem in a template, with the place in the document where it occurs.</summary>
    public sealed class TemplateError
    {
        internal TemplateError(TemplateErrorKind kind, string message, string location, string? tag)
        {
            Kind = kind;
            Message = message;
            Location = location;
            Tag = tag;
        }

        /// <summary>The kind of problem.</summary>
        public TemplateErrorKind Kind { get; }

        /// <summary>A description of the problem, without the location.</summary>
        public string Message { get; }

        /// <summary>
        /// Where the problem is, for example <c>Body &gt; Table 1 &gt; Row 2 &gt; Cell 3 &gt; Paragraph 1 ("{{Price:N2}}{{/each}}")</c>.
        /// The quoted text is the start of the paragraph, to help find it in Word.
        /// </summary>
        public string Location { get; }

        /// <summary>The tag involved, for example <c>{{#each Items}}</c>, or <c>null</c> when the problem is not tied to one tag.</summary>
        public string? Tag { get; }

        /// <summary>Returns the message followed by the location.</summary>
        public override string ToString() => Message + " Location: " + Location;
    }
}
