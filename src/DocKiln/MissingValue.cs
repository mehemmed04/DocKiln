namespace DocKiln
{
    /// <summary>
    /// Controls what happens when a tag refers to a name that does not exist in the data
    /// (for example <c>{{Customer.Nmae}}</c>). A name that exists but holds <c>null</c> is not missing;
    /// it always renders as empty text.
    /// </summary>
    public enum MissingValue
    {
        /// <summary>The tag renders as empty text. Missing collections render no items and missing conditions are false.</summary>
        Empty = 0,

        /// <summary>The tag text (for example <c>{{Customer.Nmae}}</c>) stays in the output so it is easy to spot.
        /// Block tags (<c>#each</c>, <c>#if</c>, <c>#unless</c>) behave as with <see cref="Empty"/>.</summary>
        KeepTag = 1,

        /// <summary>Rendering stops with a <see cref="TemplateException"/> that names the tag and its location.</summary>
        Throw = 2,
    }
}
