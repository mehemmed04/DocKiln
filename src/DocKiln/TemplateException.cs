using System;
using System.Collections.Generic;
using System.Text;

namespace DocKiln
{
    /// <summary>
    /// Thrown when a template cannot be rendered: syntax errors in the template, or a problem with the data
    /// (a missing name with <see cref="MissingValue.Throw"/>, or a value that does not fit its format string).
    /// </summary>
    public sealed class TemplateException : Exception
    {
        internal TemplateException(IReadOnlyList<TemplateError> errors)
            : base(BuildMessage(errors))
        {
            Errors = errors;
        }

        internal TemplateException(TemplateError error, Exception? inner)
            : base(BuildMessage(new[] { error }), inner)
        {
            Errors = new[] { error };
        }

        /// <summary>All problems found. Syntax errors are reported together; data errors stop at the first one.</summary>
        public IReadOnlyList<TemplateError> Errors { get; }

        private static string BuildMessage(IReadOnlyList<TemplateError> errors)
        {
            if (errors == null) throw new ArgumentNullException(nameof(errors));
            if (errors.Count == 1) return errors[0].ToString();

            var sb = new StringBuilder();
            sb.Append("The template has ").Append(errors.Count).Append(" errors:");
            foreach (var e in errors)
            {
                sb.AppendLine().Append(" - ").Append(e);
            }
            return sb.ToString();
        }
    }
}
