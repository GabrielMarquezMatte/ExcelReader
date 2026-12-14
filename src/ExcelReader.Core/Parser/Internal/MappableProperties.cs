using System.Diagnostics.CodeAnalysis;
using System.Reflection;

namespace ExcelReader.Core.Parser.Internal
{
    internal static class MappableProperties
    {
        [RequiresUnreferencedCode("Reflects over the type's public properties, which trimming may remove.")]
        internal static List<PropertyInfo> Of(Type type)
        {
            return [.. Declared(type).Where(static prop => !Attribute.IsDefined(prop, typeof(ExcelRowNumberAttribute)))];
        }

        [RequiresUnreferencedCode("Reflects over the type's public properties, which trimming may remove.")]
        internal static PropertyInfo? RowNumberOf(Type type)
        {
            PropertyInfo[] marked = [.. Declared(type).Where(static prop => Attribute.IsDefined(prop, typeof(ExcelRowNumberAttribute)))];
            if (marked.Length == 0)
            {
                return null;
            }
            if (marked.Length > 1)
            {
                throw new InvalidOperationException(
                    $"Type '{type.Name}' has more than one [ExcelRowNumber] property ({string.Join(", ", marked.Select(static prop => prop.Name))}). Keep one.");
            }
            PropertyInfo property = marked[0];
            if (property.PropertyType != typeof(int) || property.GetSetMethod() is null)
            {
                throw new InvalidOperationException(
                    $"Property '{type.Name}.{property.Name}' is marked [ExcelRowNumber] but is not an int with a public set or init accessor.");
            }
            return property;
        }

        // Most-derived type first, so a property hidden with `new` loses to the one hiding it, as in the source generator.
        [RequiresUnreferencedCode("Reflects over the type's public properties, which trimming may remove.")]
        private static List<PropertyInfo> Declared(Type type)
        {
            var seenNames = new HashSet<string>(StringComparer.Ordinal);
            var properties = new List<PropertyInfo>();
            for (Type? current = type; current is not null; current = current.BaseType)
            {
                foreach (PropertyInfo prop in current.GetProperties(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly))
                {
                    if (prop.GetIndexParameters().Length == 0 && seenNames.Add(prop.Name) && !Attribute.IsDefined(prop, typeof(ExcelIgnoreAttribute)))
                    {
                        properties.Add(prop);
                    }
                }
            }
            return properties;
        }
    }
}
