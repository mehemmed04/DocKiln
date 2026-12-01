using System;
using System.Globalization;

namespace DocKiln.Parsing
{
    /// <summary>Parses the text of one tag, for example <c>{{#each Items}}</c> or <c>{{Total:N2}}</c>.</summary>
    internal static class TagParser
    {
        /// <summary>Parses <paramref name="raw"/> (including braces). Returns <c>null</c> and sets <paramref name="error"/> on failure.</summary>
        public static Tag? Parse(string raw, out string? error)
        {
            error = null;
            string inner = raw.Substring(2, raw.Length - 4).Trim();

            if (inner.Length == 0)
            {
                error = "Empty tag.";
                return null;
            }

            char first = inner[0];
            if (first == '!')
            {
                return new Tag(TagKind.Comment, raw);
            }

            if (first == '{')
            {
                error = "Triple braces are not supported; use {{Name}}.";
                return null;
            }

            if (first == '#')
            {
                return ParseBlockOpen(raw, inner.Substring(1), out error);
            }

            if (first == '/')
            {
                string name = inner.Substring(1).Trim();
                string lower = name.ToLowerInvariant();
                if (lower == "each" || lower == "if" || lower == "unless")
                {
                    return new Tag(TagKind.Close, raw) { BlockName = lower };
                }
                error = name.Length == 0
                    ? "A closing tag needs a block name: {{/each}}, {{/if}} or {{/unless}}."
                    : "Unknown closing tag '/" + name + "'. Use {{/each}}, {{/if}} or {{/unless}}.";
                return null;
            }

            if (StartsWithWord(inner, "else"))
            {
                string rest = inner.Substring(4).Trim();
                if (rest.Length == 0) return new Tag(TagKind.Else, raw);

                if (StartsWithWord(rest, "if"))
                {
                    string condition = rest.Substring(2).Trim();
                    if (condition.Length == 0)
                    {
                        error = "{{else if}} needs a condition, for example {{else if IsPaid}}.";
                        return null;
                    }
                    var path = ParsePath(condition, out error);
                    if (path == null) return null;
                    return new Tag(TagKind.Else, raw) { Path = path };
                }

                error = "Unexpected text after 'else'. Use {{else}} or {{else if Condition}}.";
                return null;
            }

            if (first == '>' || first == '^' || first == '&' || first == '=')
            {
                error = "'" + first + "' tags are not supported.";
                return null;
            }

            // Value tag: path, optionally followed by ':' and a .NET format string.
            int colon = FindTopLevelColon(inner);
            string pathText = colon < 0 ? inner : inner.Substring(0, colon).Trim();
            string? format = null;
            if (colon >= 0)
            {
                format = inner.Substring(colon + 1).Trim();
                if (format.Length == 0)
                {
                    error = "Missing format after ':'. Example: {{Total:N2}}.";
                    return null;
                }
            }

            if (pathText.Length == 0)
            {
                error = "Missing name before ':'.";
                return null;
            }

            var valuePath = ParsePath(pathText, out error);
            if (valuePath == null) return null;
            return new Tag(TagKind.Value, raw) { Path = valuePath, Format = format };
        }

        private static Tag? ParseBlockOpen(string raw, string body, out string? error)
        {
            error = null;
            int i = 0;
            while (i < body.Length && !char.IsWhiteSpace(body[i])) i++;
            string name = body.Substring(0, i);
            string argument = body.Substring(i).Trim();

            TagKind kind;
            switch (name.ToLowerInvariant())
            {
                case "each": kind = TagKind.Each; break;
                case "if": kind = TagKind.If; break;
                case "unless": kind = TagKind.Unless; break;
                default:
                    error = name.Length == 0
                        ? "Missing block name after '#'. Use #each, #if or #unless."
                        : "Unknown block '#" + name + "'. Use #each, #if or #unless.";
                    return null;
            }

            if (argument.Length == 0)
            {
                error = "{{#" + name + "}} needs a name, for example {{#" + name + (kind == TagKind.Each ? " Items" : " IsPaid") + "}}.";
                return null;
            }

            if (FindTopLevelColon(argument) >= 0)
            {
                error = "Block tags do not take a format string.";
                return null;
            }

            var path = ParsePath(argument, out error);
            if (path == null) return null;
            return new Tag(kind, raw) { Path = path };
        }

        /// <summary>Parses a data path. Returns <c>null</c> and sets <paramref name="error"/> on failure.</summary>
        public static PathExpr? ParsePath(string text, out string? error)
        {
            error = null;
            text = text.Trim();
            var path = new PathExpr(text);
            int pos = 0;

            while (string.CompareOrdinal(text, pos, "../", 0, 3) == 0)
            {
                path.ParentLevels++;
                pos += 3;
            }

            if (pos >= text.Length)
            {
                error = "Incomplete path '" + text + "'.";
                return null;
            }

            if (string.CompareOrdinal(text, pos, "@root", 0, 5) == 0 && (pos + 5 == text.Length || text[pos + 5] == '.'))
            {
                if (path.ParentLevels > 0)
                {
                    error = "'../' cannot be combined with '@root'.";
                    return null;
                }
                path.FromRoot = true;
                pos += 5;
                if (pos == text.Length) return path;
                pos++; // '.'
            }
            else if (text[pos] == '@')
            {
                string name = text.Substring(pos + 1);
                switch (name)
                {
                    case "index": path.LoopVariable = LoopVariable.Index; break;
                    case "number": path.LoopVariable = LoopVariable.Number; break;
                    case "first": path.LoopVariable = LoopVariable.First; break;
                    case "last": path.LoopVariable = LoopVariable.Last; break;
                    case "key": path.LoopVariable = LoopVariable.Key; break;
                    case "count": path.LoopVariable = LoopVariable.Count; break;
                    default:
                        error = "Unknown loop variable '@" + name + "'. Use @index, @number, @first, @last, @key or @count.";
                        return null;
                }
                return path;
            }
            else if (IsThisAt(text, pos, out int thisLength))
            {
                path.ExplicitThis = true;
                pos += thisLength;
                if (pos == text.Length) return path;
                if (text[pos] == '.' || text[pos] == '/')
                {
                    pos++;
                }
                else if (text[pos] != '[')
                {
                    error = "Unexpected '" + text[pos] + "' after 'this'.";
                    return null;
                }
            }

            return ParseSegments(text, pos, path, out error) ? path : null;
        }

        private static bool ParseSegments(string text, int pos, PathExpr path, out string? error)
        {
            error = null;
            bool expectName = true;
            while (pos < text.Length)
            {
                char c = text[pos];
                if (c == '[')
                {
                    int close = FindIndexerEnd(text, pos);
                    if (close < 0)
                    {
                        error = "Missing ']' in '" + text + "'.";
                        return false;
                    }
                    string content = text.Substring(pos + 1, close - pos - 1).Trim();
                    if (!ParseIndexer(content, path, out error)) return false;
                    pos = close + 1;
                    expectName = false;
                    continue;
                }

                if (c == '.')
                {
                    pos++;
                    if (pos >= text.Length || text[pos] == '.' || text[pos] == '[')
                    {
                        error = "Invalid path '" + text + "': a name is missing after '.'.";
                        return false;
                    }
                    expectName = true;
                    continue;
                }

                if (!expectName)
                {
                    error = "Invalid path '" + text + "': expected '.' or '[' after ']'.";
                    return false;
                }

                int start = pos;
                while (pos < text.Length && text[pos] != '.' && text[pos] != '[') pos++;
                string name = text.Substring(start, pos - start);
                string? nameError = ValidateName(name, text);
                if (nameError != null)
                {
                    error = nameError;
                    return false;
                }
                path.Segments.Add(new PathSegment(name));
                expectName = false;
            }

            if (path.Segments.Count == 0 && !path.ExplicitThis && !path.FromRoot)
            {
                error = "Incomplete path '" + text + "'.";
                return false;
            }
            return true;
        }

        private static bool ParseIndexer(string content, PathExpr path, out string? error)
        {
            error = null;
            if (content.Length == 0)
            {
                error = "Empty indexer '[]'.";
                return false;
            }

            if (char.IsDigit(content[0]))
            {
                if (int.TryParse(content, NumberStyles.None, CultureInfo.InvariantCulture, out int index))
                {
                    path.Segments.Add(new PathSegment(index));
                    return true;
                }
                error = "Invalid index '[" + content + "]'. Use a whole number such as [0].";
                return false;
            }

            if (content.Length >= 2 && IsQuote(content[0]) && IsQuote(content[content.Length - 1]))
            {
                path.Segments.Add(new PathSegment(content.Substring(1, content.Length - 2)));
                return true;
            }

            error = "Invalid indexer '[" + content + "]'. Use a number like [0] or a quoted name like [\"Full Name\"].";
            return false;
        }

        private static string? ValidateName(string name, string fullPath)
        {
            if (name.Length == 0) return "Invalid path '" + fullPath + "'.";
            foreach (char ch in name)
            {
                if (char.IsWhiteSpace(ch))
                {
                    return "Unexpected space in '" + fullPath + "'. Names cannot contain spaces; for a key with spaces use [\"" + fullPath.Trim() + "\"].";
                }
                if (ch == ']' || ch == '{' || ch == '}' || ch == '"' || ch == '\'' || ch == ':' || ch == '(' || ch == ')' ||
                    ch == '=' || ch == '<' || ch == '>' || ch == '!' || ch == '&' || ch == '|' || ch == ',' || ch == '/' ||
                    ch == '\u201C' || ch == '\u201D' || ch == '\u2018' || ch == '\u2019')
                {
                    return "Unexpected '" + ch + "' in '" + fullPath + "'.";
                }
            }
            return null;
        }

        private static bool IsThisAt(string text, int pos, out int length)
        {
            length = 0;
            if (string.CompareOrdinal(text, pos, "this", 0, 4) == 0 &&
                (pos + 4 == text.Length || text[pos + 4] == '.' || text[pos + 4] == '[' || text[pos + 4] == '/'))
            {
                length = 4;
                return true;
            }

            if (text[pos] == '.' && (pos + 1 == text.Length || text[pos + 1] == '/'))
            {
                length = 1;
                return true;
            }
            return false;
        }

        private static int FindIndexerEnd(string text, int openPos)
        {
            char quote = '\0';
            for (int i = openPos + 1; i < text.Length; i++)
            {
                char c = text[i];
                if (quote != '\0')
                {
                    if (IsQuote(c)) quote = '\0';
                    continue;
                }
                if (IsQuote(c)) quote = c;
                else if (c == ']') return i;
            }
            return -1;
        }

        /// <summary>Finds a ':' that is not inside a [...] indexer.</summary>
        private static int FindTopLevelColon(string text)
        {
            int depth = 0;
            char quote = '\0';
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if (quote != '\0')
                {
                    if (IsQuote(c)) quote = '\0';
                    continue;
                }
                if (depth > 0 && IsQuote(c)) quote = c;
                else if (c == '[') depth++;
                else if (c == ']' && depth > 0) depth--;
                else if (c == ':' && depth == 0) return i;
            }
            return -1;
        }

        // Word's AutoFormat turns straight quotes into curly ones; accept both.
        private static bool IsQuote(char c) => c == '"' || c == '\'' || c == '\u201C' || c == '\u201D' || c == '\u2018' || c == '\u2019' || c == '\u201E';

        private static bool StartsWithWord(string text, string word)
        {
            return text.StartsWith(word, StringComparison.OrdinalIgnoreCase) &&
                   (text.Length == word.Length || char.IsWhiteSpace(text[word.Length]));
        }
    }
}
