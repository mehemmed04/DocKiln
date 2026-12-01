using System;
using DocKiln.Data;

namespace DocKiln
{
    /// <summary>Helpers for preparing data to render.</summary>
    public static class TemplateData
    {
        /// <summary>
        /// Parses a JSON text into data a template can render: objects become
        /// <c>IDictionary&lt;string, object?&gt;</c>, arrays become lists, numbers become
        /// <see cref="long"/> or <see cref="decimal"/> (or <see cref="double"/> when out of range).
        /// </summary>
        /// <param name="json">The JSON text, for example <c>{"Customer":{"Name":"Acme"}}</c>.</param>
        /// <returns>The parsed value; <c>null</c> for the JSON literal <c>null</c>.</returns>
        /// <exception cref="ArgumentNullException"><paramref name="json"/> is <c>null</c>.</exception>
        /// <exception cref="FormatException">The text is not valid JSON. The message includes the line and column.</exception>
        public static object? FromJson(string json)
        {
            if (json == null) throw new ArgumentNullException(nameof(json));
            return JsonParser.Parse(json);
        }
    }
}
