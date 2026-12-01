using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
#if NET8_0_OR_GREATER
using System.Text.Json;
using System.Text.Json.Nodes;
#else
using System.Collections.Concurrent;
using System.Reflection;
#endif

namespace DocKiln.Data
{
    /// <summary>One item of a collection being iterated by <c>{{#each}}</c>.</summary>
    internal readonly struct LoopItem
    {
        public LoopItem(object? value, string? key)
        {
            Value = value;
            Key = key;
        }

        public object? Value { get; }

        /// <summary>The key when iterating a dictionary or JSON object; otherwise <c>null</c>.</summary>
        public string? Key { get; }
    }

    /// <summary>
    /// Uniform read access to the supported data shapes: POCOs and anonymous types, dictionaries,
    /// <see cref="DataTable"/>/<see cref="DataRow"/>, JSON (<c>JsonElement</c>, <c>JsonDocument</c>, <c>JsonNode</c>,
    /// or text parsed by <see cref="TemplateData.FromJson"/>) and any <see cref="IEnumerable"/>.
    /// </summary>
    internal static class ValueAccess
    {
        /// <summary>Converts transport types to plain values: JSON scalars to .NET scalars, <see cref="DBNull"/> to null.</summary>
        public static object? Normalize(object? value)
        {
            switch (value)
            {
                case null:
                    return null;
                case string _:
                    return value;
                case DBNull _:
                    return null;
#if NET8_0_OR_GREATER
                case JsonElement element:
                    return FromJsonElement(element);
                case JsonDocument document:
                    return FromJsonElement(document.RootElement);
                case JsonNode node:
                    return JsonParser.Parse(node.ToJsonString());
#endif
            }
#if !NET8_0_OR_GREATER
            if (JsonReflection.TryConvert(value, out var converted)) return converted;
#endif
            return value;
        }

        /// <summary>Looks up a member (property, field, dictionary key, JSON property or data column) by name.</summary>
        public static bool TryGetMember(object? target, string name, out object? value)
        {
            value = null;
            switch (target)
            {
                case null:
                    return false;
#if NET8_0_OR_GREATER
                case JsonElement element:
                    return TryGetJsonMember(element, name, out value);
#endif
                case IDictionary<string, object?> dictionary:
                    if (dictionary.TryGetValue(name, out value) || TryFindIgnoreCase(dictionary, name, out value))
                    {
                        value = Normalize(value);
                        return true;
                    }
                    return false;
                case IReadOnlyDictionary<string, object?> readOnly:
                    if (readOnly.TryGetValue(name, out value) || TryFindIgnoreCase(readOnly, name, out value))
                    {
                        value = Normalize(value);
                        return true;
                    }
                    return false;
                case IDictionary legacy:
                    return TryGetLegacyDictionary(legacy, name, out value);
                case DataRow row:
                    if (row.Table.Columns.Contains(name))
                    {
                        value = Normalize(row[name]);
                        return true;
                    }
                    return false;
            }

            if (target is string || target.GetType().IsPrimitive)
            {
                // Plain values have no members a template author would expect (except string Length).
                if (target is string s && string.Equals(name, "Length", StringComparison.OrdinalIgnoreCase))
                {
                    value = s.Length;
                    return true;
                }
                return false;
            }

            if (TypeAccessor.For(target.GetType()).TryGet(target, name, out value))
            {
                value = Normalize(value);
                return true;
            }
            return false;
        }

        /// <summary>Looks up an element by zero-based index.</summary>
        public static bool TryGetIndex(object? target, int index, out object? value)
        {
            value = null;
            if (target == null || index < 0) return false;

#if NET8_0_OR_GREATER
            if (target is JsonElement element)
            {
                if (element.ValueKind != JsonValueKind.Array || index >= element.GetArrayLength()) return false;
                value = FromJsonElement(element[index]);
                return true;
            }
#endif
            if (target is string) return false;

            if (target is IList list)
            {
                if (index >= list.Count) return false;
                value = Normalize(list[index]);
                return true;
            }

            if (target is DataTable table)
            {
                if (index >= table.Rows.Count) return false;
                value = table.Rows[index];
                return true;
            }

            if (target is IEnumerable enumerable)
            {
                int i = 0;
                foreach (var item in enumerable)
                {
                    if (i++ == index)
                    {
                        value = Normalize(item);
                        return true;
                    }
                }
            }
            return false;
        }

        /// <summary>Returns the items <c>{{#each}}</c> iterates. A single non-collection value is treated as a one-item list.</summary>
        public static List<LoopItem> Enumerate(object value)
        {
            var items = new List<LoopItem>();
            switch (value)
            {
                case string _:
                    items.Add(new LoopItem(value, null));
                    return items;
#if NET8_0_OR_GREATER
                case JsonElement element:
                    if (element.ValueKind == JsonValueKind.Array)
                    {
                        foreach (var item in element.EnumerateArray()) items.Add(new LoopItem(FromJsonElement(item), null));
                    }
                    else if (element.ValueKind == JsonValueKind.Object)
                    {
                        foreach (var property in element.EnumerateObject()) items.Add(new LoopItem(FromJsonElement(property.Value), property.Name));
                    }
                    else
                    {
                        items.Add(new LoopItem(FromJsonElement(element), null));
                    }
                    return items;
#endif
                case IDictionary<string, object?> dictionary:
                    foreach (var pair in dictionary) items.Add(new LoopItem(Normalize(pair.Value), pair.Key));
                    return items;
                case IReadOnlyDictionary<string, object?> readOnly:
                    foreach (var pair in readOnly) items.Add(new LoopItem(Normalize(pair.Value), pair.Key));
                    return items;
                case IDictionary legacy:
                    foreach (DictionaryEntry entry in legacy) items.Add(new LoopItem(Normalize(entry.Value), Convert.ToString(entry.Key, System.Globalization.CultureInfo.InvariantCulture)));
                    return items;
                case DataTable table:
                    foreach (DataRow row in table.Rows) items.Add(new LoopItem(row, null));
                    return items;
                case IEnumerable enumerable:
                    foreach (var item in enumerable) items.Add(new LoopItem(Normalize(item), null));
                    return items;
                default:
                    items.Add(new LoopItem(value, null));
                    return items;
            }
        }

        /// <summary>Truthiness for <c>#if</c>/<c>#unless</c>: null, false, 0, "" and empty collections are false.</summary>
        public static bool IsTruthy(object? value)
        {
            switch (value)
            {
                case null: return false;
                case bool b: return b;
                case string s: return s.Length > 0;
                case char c: return c != '\0';
                case int i: return i != 0;
                case long l: return l != 0;
                case decimal m: return m != 0m;
                case double d: return d != 0d && !double.IsNaN(d);
                case float f: return f != 0f && !float.IsNaN(f);
                case short sh: return sh != 0;
                case byte by: return by != 0;
                case sbyte sb: return sb != 0;
                case ushort us: return us != 0;
                case uint ui: return ui != 0;
                case ulong ul: return ul != 0;
#if NET8_0_OR_GREATER
                case JsonElement element:
                    switch (element.ValueKind)
                    {
                        case JsonValueKind.Array: return element.GetArrayLength() > 0;
                        case JsonValueKind.Object:
                            using (var e = element.EnumerateObject()) return e.MoveNext();
                        default: return IsTruthy(FromJsonElement(element));
                    }
#endif
                case DataTable table: return table.Rows.Count > 0;
                case ICollection collection: return collection.Count > 0;
                case IEnumerable enumerable:
                    var enumerator = enumerable.GetEnumerator();
                    try
                    {
                        return enumerator.MoveNext();
                    }
                    finally
                    {
                        (enumerator as IDisposable)?.Dispose();
                    }
                default: return true;
            }
        }

        private static bool TryFindIgnoreCase(IEnumerable<KeyValuePair<string, object?>> pairs, string name, out object? value)
        {
            foreach (var pair in pairs)
            {
                if (string.Equals(pair.Key, name, StringComparison.OrdinalIgnoreCase))
                {
                    value = pair.Value;
                    return true;
                }
            }
            value = null;
            return false;
        }

        private static bool TryGetLegacyDictionary(IDictionary dictionary, string name, out object? value)
        {
            if (dictionary.Contains(name))
            {
                value = Normalize(dictionary[name]);
                return true;
            }

            foreach (DictionaryEntry entry in dictionary)
            {
                if (entry.Key is string key && string.Equals(key, name, StringComparison.OrdinalIgnoreCase))
                {
                    value = Normalize(entry.Value);
                    return true;
                }
            }
            value = null;
            return false;
        }

#if NET8_0_OR_GREATER
        private static object? FromJsonElement(JsonElement element)
        {
            switch (element.ValueKind)
            {
                case JsonValueKind.String:
                    return element.GetString();
                case JsonValueKind.Number:
                    if (element.TryGetInt64(out long l)) return l;
                    if (element.TryGetDecimal(out decimal m)) return m;
                    return element.GetDouble();
                case JsonValueKind.True:
                    return true;
                case JsonValueKind.False:
                    return false;
                case JsonValueKind.Null:
                case JsonValueKind.Undefined:
                    return null;
                default:
                    return element; // object or array: keep for further navigation
            }
        }

        private static bool TryGetJsonMember(JsonElement element, string name, out object? value)
        {
            value = null;
            if (element.ValueKind == JsonValueKind.Object)
            {
                if (element.TryGetProperty(name, out var property))
                {
                    value = FromJsonElement(property);
                    return true;
                }

                foreach (var candidate in element.EnumerateObject())
                {
                    if (string.Equals(candidate.Name, name, StringComparison.OrdinalIgnoreCase))
                    {
                        value = FromJsonElement(candidate.Value);
                        return true;
                    }
                }
                return false;
            }

            if (element.ValueKind == JsonValueKind.Array &&
                (string.Equals(name, "Count", StringComparison.OrdinalIgnoreCase) || string.Equals(name, "Length", StringComparison.OrdinalIgnoreCase)))
            {
                value = (long)element.GetArrayLength();
                return true;
            }
            return false;
        }
#else
        /// <summary>
        /// On netstandard2.0 the library does not reference System.Text.Json. If the caller passes
        /// JsonElement / JsonDocument / JsonNode anyway, their JSON text is read through reflection and parsed.
        /// </summary>
        private static class JsonReflection
        {
            private enum Kind
            {
                None,
                Element,
                Document,
                Node,
            }

            private static readonly ConcurrentDictionary<Type, Kind> Kinds = new ConcurrentDictionary<Type, Kind>();

            public static bool TryConvert(object value, out object? converted)
            {
                converted = null;
                var type = value.GetType();
                var kind = Kinds.GetOrAdd(type, Classify);
                if (kind == Kind.None) return false;

                switch (kind)
                {
                    case Kind.Element:
                        converted = JsonParser.Parse(Call(value, "GetRawText"));
                        return true;
                    case Kind.Document:
                        var root = type.GetProperty("RootElement")!.GetValue(value, null)!;
                        converted = JsonParser.Parse(Call(root, "GetRawText"));
                        return true;
                    default:
                        var method = type.GetMethod("ToJsonString", BindingFlags.Public | BindingFlags.Instance)!;
                        var args = new object?[method.GetParameters().Length];
                        converted = JsonParser.Parse((string)method.Invoke(value, args)!);
                        return true;
                }
            }

            private static string Call(object target, string method)
            {
                var m = target.GetType().GetMethod(method, BindingFlags.Public | BindingFlags.Instance, null, Type.EmptyTypes, null)!;
                return (string)m.Invoke(target, null)!;
            }

            private static Kind Classify(Type type)
            {
                if (type.FullName == "System.Text.Json.JsonElement") return Kind.Element;
                if (type.FullName == "System.Text.Json.JsonDocument") return Kind.Document;
                for (var t = type; t != null; t = t.BaseType)
                {
                    if (t.FullName == "System.Text.Json.Nodes.JsonNode") return Kind.Node;
                }
                return Kind.None;
            }
        }
#endif
    }
}
