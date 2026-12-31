using System.Diagnostics.CodeAnalysis;
using System.Linq.Expressions;
using System.Reflection;
using System.Runtime.CompilerServices;

namespace ExcelReader.Core.Parser.Internal
{
    [RequiresUnreferencedCode("Typed parsing reflects over T's public properties, which trimming may remove.")]
    [RequiresDynamicCode("Typed parsing binds property setters at runtime (MethodInfo.CreateDelegate / MakeGenericMethod).")]
    internal static class TypeMapper<T>
        where T : allows ref struct
    {
        private static readonly Lazy<TypeMapInfo<T>> _info =
            new(static () => Build(csvTextDates: false), LazyThreadSafetyMode.ExecutionAndPublication);

        private static readonly Lazy<TypeMapInfo<T>> _csvInfo =
            new(BuildCsvInfo, LazyThreadSafetyMode.ExecutionAndPublication);

        internal static TypeMapInfo<T> GetInfo()
        {
            return _info.Value;
        }

        internal static TypeMapInfo<T> GetCsvInfo()
        {
            return _csvInfo.Value;
        }

        private static TypeMapInfo<T> BuildCsvInfo()
        {
            return HasDateProperty() ? Build(csvTextDates: true) : _info.Value;
        }

        private static bool HasDateProperty()
        {
            return MappableProperties.Of(typeof(T)).Any(static prop =>
            {
                return IsDateType(prop.PropertyType);
            });
        }

        private static bool IsDateType(Type type)
        {
            Type effective = Nullable.GetUnderlyingType(type) ?? type;
            return effective == typeof(DateTime) || effective == typeof(DateOnly) || effective == typeof(TimeOnly);
        }

        private static string[]? FormatsOf(PropertyInfo prop, ExcelConverterAttribute? converter)
        {
            ExcelFormatAttribute? attribute = prop.GetCustomAttribute<ExcelFormatAttribute>();
            if (attribute is null)
            {
                return null;
            }
            if (converter is not null)
            {
                throw new InvalidOperationException(
                    $"Property '{typeof(T).Name}.{prop.Name}' is marked [ExcelFormat] and [ExcelConverter], but a converter reads the cell itself. Keep one.");
            }
            if (!IsDateType(prop.PropertyType))
            {
                throw new InvalidOperationException(
                    $"Property '{typeof(T).Name}.{prop.Name}' is marked [ExcelFormat] but its type '{prop.PropertyType}' is not DateTime, DateOnly or TimeOnly.");
            }
            return [.. attribute.Formats];
        }

        private static TypeMapInfo<T> Build(bool csvTextDates)
        {
            List<PropertyInfo> properties = MappableProperties.Of(typeof(T));

            var propertyMaps = new List<PropertyMap<T>>(properties.Count);

            foreach (PropertyInfo prop in properties)
            {
                ExcelRequiredAttribute? requiredAttr = prop.GetCustomAttribute<ExcelRequiredAttribute>();
                bool isRequired = requiredAttr is not null;
                ExcelConverterAttribute? converterAttr = prop.GetCustomAttribute<ExcelConverterAttribute>();
                string[]? formats = FormatsOf(prop, converterAttr);
                if (prop.GetSetMethod() is null)
                {
                    if (isRequired)
                    {
                        throw new InvalidOperationException(
                            $"Property '{typeof(T).Name}.{prop.Name}' is marked [ExcelRequired] but has no public set or init accessor, so it can never be read. Add one, or remove [ExcelRequired].");
                    }
                    continue;
                }
                bool requireValue = isRequired && !requiredAttr!.AllowEmpty;
                ColumnParser<T>? parser = converterAttr is not null
                    ? ColumnParserFactory.BuildConverter<T>(prop, converterAttr.ConverterType)
                    : ColumnParserFactory.Build<T>(prop, csvTextDates, formats);
                if (parser is null)
                {
                    if (isRequired)
                    {
                        throw new InvalidOperationException(
                            $"Property '{typeof(T).Name}.{prop.Name}' is marked [ExcelRequired] but its type '{prop.PropertyType}' has no parser. Add an [ExcelConverter] for it.");
                    }
                    continue;
                }
                ExcelColumnAttribute[] attrs = [.. prop.GetCustomAttributes<ExcelColumnAttribute>()];
                string[] names = attrs.Length == 0
                    ? [prop.Name]
                    : [.. attrs.Select(static attr => attr.Name)];
                propertyMaps.Add(new PropertyMap<T>(names, parser, isRequired, requireValue));
            }

            bool useDefault = typeof(T).IsValueType && typeof(T).GetConstructor(Type.EmptyTypes) is null;
            Func<T>? factory = useDefault ? null : BuildFactory();
            PropertyInfo? rowNumber = MappableProperties.RowNumberOf(typeof(T));
            RefAction<T, int>? rowNumberSetter = rowNumber is null ? null : ColumnParserFactory.CompileSetter<T, int>(rowNumber);
            return new TypeMapInfo<T>([.. propertyMaps], factory, useDefault, rowNumberSetter);
        }

        private static Func<T> BuildFactory()
        {
            if (RuntimeFeature.IsDynamicCodeCompiled)
            {
                return Expression.Lambda<Func<T>>(Expression.New(typeof(T))).Compile();
            }
            return static () => Activator.CreateInstance<T>();
        }
    }
}
