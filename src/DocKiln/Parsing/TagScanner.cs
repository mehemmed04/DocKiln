using System.Collections.Generic;

namespace DocKiln.Parsing
{
    /// <summary>Finds <c>{{...}}</c> tags in plain text.</summary>
    internal static class TagScanner
    {
        internal readonly struct Match
        {
            public Match(int start, int end)
            {
                Start = start;
                End = end;
            }

            /// <summary>Index of the first <c>{</c>.</summary>
            public int Start { get; }

            /// <summary>Index just after the last <c>}</c>.</summary>
            public int End { get; }

            public int Length => End - Start;
        }

        /// <summary>
        /// Returns the tags in <paramref name="text"/>. A <c>{{</c> that is not closed by <c>}}</c> before the
        /// next <c>{{</c> (or the end of the text) is reported in <paramref name="unclosed"/>.
        /// </summary>
        public static List<Match> Find(string text, List<int>? unclosed)
        {
            var result = new List<Match>();
            int i = 0;
            while (i < text.Length)
            {
                int start = text.IndexOf("{{", i, System.StringComparison.Ordinal);
                if (start < 0) break;

                int end = text.IndexOf("}}", start + 2, System.StringComparison.Ordinal);
                if (end < 0)
                {
                    unclosed?.Add(start);
                    break;
                }

                int next = text.IndexOf("{{", start + 2, System.StringComparison.Ordinal);
                if (next >= 0 && next < end)
                {
                    unclosed?.Add(start);
                    i = next;
                    continue;
                }

                result.Add(new Match(start, end + 2));
                i = end + 2;
            }
            return result;
        }
    }
}
