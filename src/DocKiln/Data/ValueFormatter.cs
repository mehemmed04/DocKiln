using System;
using System.Collections;
using System.Globalization;
using System.Text;
#if NET8_0_OR_GREATER
using System.Text.Json;
#endif

namespace DocKiln.Data
{
    /// <summary>Turns data values into text, applying the optional .NET format string of a tag.</summary>
    internal static class ValueFormatter
    {
        /// <summary>Formats <paramref name="value"/>. Throws <see cref="FormatException"/> for an invalid format string.</summary>
        public static string Format(object? value, string? format, CultureInfo culture)
        {
            switch (value)
            {
                case null:
                    return string.Empty;

                case string s:
                    return format == null ? s : FormatString(s, format, culture);

                case DateTime dt when format == null:
                    // A date without a time of day prints as a short date rather than "30.11.2026 00:00:00".
                    return dt.TimeOfDay == TimeSpan.Zero ? dt.ToString("d", culture) : dt.ToString(culture);

                case bool b:
                    return b ? "True" : "False";

                case IFormattable formattable:
                    return formattable.ToString(format, culture);

#if NET8_0_OR_GREATER
                case JsonElement element:
                    return element.GetRawText();
#endif

                case IEnumerable enumerable:
                    var sb = new StringBuilder();
                    foreach (var item in enumerable)
                    {
                        if (sb.Length > 0) sb.Append(", ");
                        sb.Append(Format(ValueAccess.Normalize(item), format, culture));
                    }
                    return sb.ToString();

                default:
                    return Convert.ToString(value, culture) ?? string.Empty;
            }
        }

        /// <summary>
        /// Text values with a format string: ISO dates (common in JSON) and invariant numbers are formatted
        /// as dates and numbers; anything else is returned unchanged.
        /// </summary>
        private static string FormatString(string s, string format, CultureInfo culture)
        {
            if (LooksLikeIsoDate(s))
            {
                bool hasOffset = s.IndexOf('T') > 0 && (s.EndsWith("Z", StringComparison.OrdinalIgnoreCase) || s.LastIndexOf('+') > 10 || s.LastIndexOf('-') > 10);
                if (hasOffset && DateTimeOffset.TryParse(s, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dto))
                    return dto.ToString(format, culture);
                if (DateTime.TryParse(s, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt))
                    return dt.ToString(format, culture);
            }

            if (decimal.TryParse(s, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out var number))
                return number.ToString(format, culture);

            return s;
        }

        private static bool LooksLikeIsoDate(string s)
        {
            return s.Length >= 10 &&
                   char.IsDigit(s[0]) && char.IsDigit(s[1]) && char.IsDigit(s[2]) && char.IsDigit(s[3]) &&
                   s[4] == '-' && char.IsDigit(s[5]) && char.IsDigit(s[6]) && s[7] == '-' && char.IsDigit(s[8]) && char.IsDigit(s[9]);
        }
    }
}
