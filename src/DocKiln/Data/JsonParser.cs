using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace DocKiln.Data
{
    /// <summary>
    /// A small, strict JSON (RFC 8259) parser that produces plain .NET values:
    /// <see cref="Dictionary{TKey,TValue}"/> for objects, <see cref="List{T}"/> for arrays,
    /// <see cref="string"/>, <see cref="bool"/>, <see cref="long"/>/<see cref="decimal"/>/<see cref="double"/> and <c>null</c>.
    /// Used on every target so JSON behaves the same on netstandard2.0 and net8.0.
    /// </summary>
    internal sealed class JsonParser
    {
        private const int MaxDepth = 256;
        private readonly string _s;
        private int _pos;

        private JsonParser(string s)
        {
            _s = s;
        }

        public static object? Parse(string json)
        {
            var p = new JsonParser(json);
            p.SkipWhitespace();
            var value = p.ReadValue(0);
            p.SkipWhitespace();
            if (p._pos < p._s.Length) throw p.Error("Unexpected text after the end of the JSON value");
            return value;
        }

        private object? ReadValue(int depth)
        {
            if (depth > MaxDepth) throw Error("JSON is nested too deeply");
            if (_pos >= _s.Length) throw Error("Unexpected end of JSON");

            char c = _s[_pos];
            switch (c)
            {
                case '{': return ReadObject(depth);
                case '[': return ReadArray(depth);
                case '"': return ReadString();
                case 't': ExpectLiteral("true"); return true;
                case 'f': ExpectLiteral("false"); return false;
                case 'n': ExpectLiteral("null"); return null;
                default:
                    if (c == '-' || (c >= '0' && c <= '9')) return ReadNumber();
                    throw Error("Unexpected character '" + c + "'");
            }
        }

        private Dictionary<string, object?> ReadObject(int depth)
        {
            var result = new Dictionary<string, object?>(StringComparer.Ordinal);
            _pos++; // {
            SkipWhitespace();
            if (TryConsume('}')) return result;

            while (true)
            {
                SkipWhitespace();
                if (_pos >= _s.Length || _s[_pos] != '"') throw Error("Expected a property name in double quotes");
                string key = ReadString();
                SkipWhitespace();
                if (!TryConsume(':')) throw Error("Expected ':' after the property name");
                SkipWhitespace();
                result[key] = ReadValue(depth + 1);
                SkipWhitespace();
                if (TryConsume(',')) continue;
                if (TryConsume('}')) return result;
                throw Error("Expected ',' or '}' in object");
            }
        }

        private List<object?> ReadArray(int depth)
        {
            var result = new List<object?>();
            _pos++; // [
            SkipWhitespace();
            if (TryConsume(']')) return result;

            while (true)
            {
                SkipWhitespace();
                result.Add(ReadValue(depth + 1));
                SkipWhitespace();
                if (TryConsume(',')) continue;
                if (TryConsume(']')) return result;
                throw Error("Expected ',' or ']' in array");
            }
        }

        private string ReadString()
        {
            _pos++; // opening quote
            var sb = new StringBuilder();
            while (true)
            {
                if (_pos >= _s.Length) throw Error("Unterminated string");
                char c = _s[_pos++];
                if (c == '"') return sb.ToString();
                if (c < 0x20) throw Error("Control characters must be escaped in strings");
                if (c != '\\')
                {
                    sb.Append(c);
                    continue;
                }

                if (_pos >= _s.Length) throw Error("Unterminated escape sequence");
                char e = _s[_pos++];
                switch (e)
                {
                    case '"': sb.Append('"'); break;
                    case '\\': sb.Append('\\'); break;
                    case '/': sb.Append('/'); break;
                    case 'b': sb.Append('\b'); break;
                    case 'f': sb.Append('\f'); break;
                    case 'n': sb.Append('\n'); break;
                    case 'r': sb.Append('\r'); break;
                    case 't': sb.Append('\t'); break;
                    case 'u': sb.Append(ReadHex4()); break;
                    default: throw Error("Invalid escape sequence '\\" + e + "'");
                }
            }
        }

        private char ReadHex4()
        {
            if (_pos + 4 > _s.Length) throw Error("Invalid \\u escape");
            int value = 0;
            for (int i = 0; i < 4; i++)
            {
                char h = _s[_pos++];
                int d = h >= '0' && h <= '9' ? h - '0'
                    : h >= 'a' && h <= 'f' ? h - 'a' + 10
                    : h >= 'A' && h <= 'F' ? h - 'A' + 10
                    : -1;
                if (d < 0) throw Error("Invalid \\u escape");
                value = (value << 4) | d;
            }
            return (char)value;
        }

        private object ReadNumber()
        {
            int start = _pos;
            bool isInteger = true;

            if (_s[_pos] == '-') _pos++;
            if (_pos >= _s.Length) throw Error("Invalid number");

            if (_s[_pos] == '0')
            {
                _pos++;
            }
            else if (_s[_pos] >= '1' && _s[_pos] <= '9')
            {
                while (_pos < _s.Length && IsDigit(_s[_pos])) _pos++;
            }
            else
            {
                throw Error("Invalid number");
            }

            if (_pos < _s.Length && _s[_pos] == '.')
            {
                isInteger = false;
                _pos++;
                if (_pos >= _s.Length || !IsDigit(_s[_pos])) throw Error("Invalid number: digits expected after '.'");
                while (_pos < _s.Length && IsDigit(_s[_pos])) _pos++;
            }

            if (_pos < _s.Length && (_s[_pos] == 'e' || _s[_pos] == 'E'))
            {
                isInteger = false;
                _pos++;
                if (_pos < _s.Length && (_s[_pos] == '+' || _s[_pos] == '-')) _pos++;
                if (_pos >= _s.Length || !IsDigit(_s[_pos])) throw Error("Invalid number: digits expected in exponent");
                while (_pos < _s.Length && IsDigit(_s[_pos])) _pos++;
            }

            string text = _s.Substring(start, _pos - start);
            if (isInteger && long.TryParse(text, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out long l))
                return l;
            if (decimal.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out decimal m))
                return m;
            return double.Parse(text, NumberStyles.Float, CultureInfo.InvariantCulture);
        }

        private static bool IsDigit(char c) => c >= '0' && c <= '9';

        private void ExpectLiteral(string literal)
        {
            if (string.CompareOrdinal(_s, _pos, literal, 0, literal.Length) != 0)
                throw Error("Invalid literal; expected '" + literal + "'");
            _pos += literal.Length;
        }

        private bool TryConsume(char c)
        {
            if (_pos < _s.Length && _s[_pos] == c)
            {
                _pos++;
                return true;
            }
            return false;
        }

        private void SkipWhitespace()
        {
            while (_pos < _s.Length)
            {
                char c = _s[_pos];
                if (c == ' ' || c == '\t' || c == '\n' || c == '\r') _pos++;
                else break;
            }
        }

        private FormatException Error(string message)
        {
            int line = 1, column = 1;
            for (int i = 0; i < _pos && i < _s.Length; i++)
            {
                if (_s[i] == '\n')
                {
                    line++;
                    column = 1;
                }
                else
                {
                    column++;
                }
            }
            return new FormatException(message + " (JSON line " + line + ", column " + column + ").");
        }
    }
}
