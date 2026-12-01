using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Reflection;

namespace DocKiln.Data
{
    /// <summary>
    /// Cached access to the public instance properties and fields of a type (POCOs, records, anonymous types).
    /// Names are matched exactly first, then ignoring case.
    /// </summary>
    internal sealed class TypeAccessor
    {
        private static readonly ConcurrentDictionary<Type, TypeAccessor> Cache = new ConcurrentDictionary<Type, TypeAccessor>();

        private readonly Dictionary<string, Func<object, object?>> _exact = new Dictionary<string, Func<object, object?>>(StringComparer.Ordinal);
        private readonly Dictionary<string, Func<object, object?>> _ignoreCase = new Dictionary<string, Func<object, object?>>(StringComparer.OrdinalIgnoreCase);

        private TypeAccessor(Type type)
        {
            foreach (var property in type.GetProperties(BindingFlags.Public | BindingFlags.Instance))
            {
                if (!property.CanRead || property.GetIndexParameters().Length > 0) continue;
                var getter = property.GetGetMethod();
                if (getter == null) continue;
                Add(property.Name, target => property.GetValue(target, null));
            }

            foreach (var field in type.GetFields(BindingFlags.Public | BindingFlags.Instance))
            {
                Add(field.Name, field.GetValue);
            }
        }

        public static TypeAccessor For(Type type) => Cache.GetOrAdd(type, t => new TypeAccessor(t));

        public bool TryGet(object target, string name, out object? value)
        {
            if (_exact.TryGetValue(name, out var getter) || _ignoreCase.TryGetValue(name, out getter))
            {
                value = Invoke(getter, target, name);
                return true;
            }
            value = null;
            return false;
        }

        private void Add(string name, Func<object, object?> getter)
        {
            // A derived class may hide a base member with "new"; the most derived one comes first, keep it.
            if (!_exact.ContainsKey(name)) _exact[name] = getter;
            if (!_ignoreCase.ContainsKey(name)) _ignoreCase[name] = getter;
        }

        private static object? Invoke(Func<object, object?> getter, object target, string name)
        {
            try
            {
                return getter(target);
            }
            catch (TargetInvocationException ex) when (ex.InnerException != null)
            {
                throw new InvalidOperationException("Reading '" + name + "' on " + target.GetType().Name + " threw: " + ex.InnerException.Message, ex.InnerException);
            }
        }
    }
}
