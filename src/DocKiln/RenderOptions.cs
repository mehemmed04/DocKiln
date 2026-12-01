using System.Collections.Generic;
using System.Globalization;
using DocKiln.Extensibility;

namespace DocKiln
{
    /// <summary>Options that control how a template is rendered.</summary>
    public sealed class RenderOptions
    {
        /// <summary>
        /// Culture used for number and date formatting, for example <c>{{Total:N2}}</c> or <c>{{Date:d}}</c>.
        /// When <c>null</c> (the default), <see cref="CultureInfo.CurrentCulture"/> at render time is used.
        /// </summary>
        public CultureInfo? Culture { get; set; }

        /// <summary>
        /// What to do when a tag refers to a name that does not exist in the data.
        /// The default is <see cref="DocKiln.MissingValue.Empty"/>.
        /// </summary>
        public MissingValue MissingValue { get; set; } = MissingValue.Empty;

        /// <summary>Extension point for add-on packages: custom tag handlers such as <c>{{img:Logo}}</c>.</summary>
        internal List<ITagHandler> TagHandlers { get; } = new List<ITagHandler>();

        internal CultureInfo EffectiveCulture => Culture ?? CultureInfo.CurrentCulture;
    }
}
