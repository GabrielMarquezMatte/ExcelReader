using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Linq.Expressions;
using System.Reflection;
using System.Runtime.CompilerServices;
using ExcelReader.Core.Parser;
using ExcelReader.Core.Parser.Internal;

namespace ExcelReader.Core.Writer.Internal
{
    [RequiresUnreferencedCode("Record writing reflects over T's public properties, which trimming may remove.")]
    [RequiresDynamicCode("Record writing compiles the per-type column writer at runtime (Expression.Compile / MakeGenericMethod).")]
    internal static class RecordColumns<T>
    {
        private static readonly PropertyInfo[] _props = FilterProperties();
        internal static string[] Headers { get; } = BuildHeaders(_props);

        internal static void WriteRow<TRow>(TRow row, T record) where TRow : IRowWriter
        {
            Plan<TRow>.Write(row, record);
        }

        private static PropertyInfo[] FilterProperties()
        {
            return [.. MappableProperties.Of(typeof(T)).Where(static prop => prop.GetGetMethod() is not null)];
        }

        private static string[] BuildHeaders(PropertyInfo[] props)
        {
            var headers = new string[props.Length];
            for (int i = 0; i < props.Length; i++)
            {
                ExcelColumnAttribute? attr = props[i].GetCustomAttributes<ExcelColumnAttribute>().FirstOrDefault();
                headers[i] = attr?.Name ?? props[i].Name;
            }
            return headers;
        }

        internal static CellStyle?[]? BuildStyles()
        {
            CellStyle?[]? styles = null;
            for (int i = 0; i < _props.Length; i++)
            {
                ExcelStyleAttribute? attr = _props[i].GetCustomAttribute<ExcelStyleAttribute>();
                if (attr is null)
                {
                    continue;
                }
                styles ??= new CellStyle?[_props.Length];
                styles[i] = attr.ToCellStyle();
            }
            return styles;
        }

        internal static double?[]? BuildWidths()
        {
            double?[]? widths = null;
            for (int i = 0; i < _props.Length; i++)
            {
                ExcelColumnAttribute? attr = _props[i].GetCustomAttributes<ExcelColumnAttribute>().FirstOrDefault(static attr => attr.Width != 0);
                if (attr is null)
                {
                    continue;
                }
                SheetColumnValidation.ValidateWidth(attr.Width, nameof(ExcelColumnAttribute.Width));
                widths ??= new double?[_props.Length];
                widths[i] = attr.Width;
            }
            return widths;
        }

        [RequiresUnreferencedCode("Record writing reflects over T's public properties, which trimming may remove.")]
        [RequiresDynamicCode("Record writing compiles the per-type column writer at runtime (Expression.Compile / MakeGenericMethod).")]
        private static class Plan<TRow> where TRow : IRowWriter
        {
            internal static readonly Action<TRow, T> Write = Build();
            private static Expression ToStringExpression(Expression value, Type pt)
            {
                Type? underlying = Nullable.GetUnderlyingType(pt);
                Type core = underlying ?? pt;
                if (typeof(IFormattable).IsAssignableFrom(core))
                {
                    string helper = underlying is not null ? nameof(InvariantText.FormatNullable)
                        : core.IsValueType ? nameof(InvariantText.FormatValue)
                        : nameof(InvariantText.FormatReference);
                    return Expression.Call(typeof(InvariantText).GetMethod(helper, BindingFlags.NonPublic | BindingFlags.Static)!.MakeGenericMethod(core), value);
                }
                MethodInfo toString = typeof(object).GetMethod(nameof(ToString), Type.EmptyTypes)!;
                if (pt.IsValueType && Nullable.GetUnderlyingType(pt) is null)
                {
                    return Expression.Call(Expression.Convert(value, typeof(object)), toString);
                }
                Expression boxed = Expression.Convert(value, typeof(object));
                return Expression.Condition(
                    Expression.NotEqual(boxed, Expression.Constant(null, typeof(object))),
                    Expression.Call(boxed, toString),
                    Expression.Constant(null, typeof(string)));
            }
            // Runtime value types (Guid, DateTimeOffset, TimeSpan...) format to the same text as UTF-8, without the string.
            private static MethodCallExpression? TryBuildUtf8Write(ParameterExpression rowParam, Expression value, Type pt)
            {
                Type? underlying = Nullable.GetUnderlyingType(pt);
                Type core = underlying ?? pt;
                // char is left out: its UTF-8 TryFormat throws on a lone surrogate.
                if (!core.IsValueType || core.Assembly != typeof(object).Assembly || core == typeof(char)
                    || !typeof(IUtf8SpanFormattable).IsAssignableFrom(core) || !typeof(IFormattable).IsAssignableFrom(core))
                {
                    return null;
                }
                string helper = underlying is null ? nameof(InvariantText.WriteValue) : nameof(InvariantText.WriteNullable);
                MethodInfo method = typeof(InvariantText).GetMethod(helper, BindingFlags.NonPublic | BindingFlags.Static)!.MakeGenericMethod(typeof(TRow), core);
                return Expression.Call(method, rowParam, value);
            }

            private static MethodCallExpression? TryBuildConverterWrite(
                PropertyInfo prop, ParameterExpression rowParam, Expression value, Dictionary<Type, object> instances)
            {
                ExcelConverterAttribute? converter = prop.GetCustomAttribute<ExcelConverterAttribute>();
                if (converter is null)
                {
                    return null;
                }
                Type writerInterface = typeof(IExcelCellWriter<>).MakeGenericType(prop.PropertyType);
                if (!writerInterface.IsAssignableFrom(converter.ConverterType))
                {
                    return null;
                }
                if (!instances.TryGetValue(converter.ConverterType, out object? instance))
                {
                    instance = Activator.CreateInstance(converter.ConverterType)
                        ?? throw new InvalidOperationException($"Converter '{converter.ConverterType}' could not be instantiated.");
                    instances.Add(converter.ConverterType, instance);
                }
                MethodInfo writeMethod = writerInterface.GetMethod(nameof(IExcelCellWriter<>.Write))!;
                return Expression.Call(Expression.Constant(instance, writerInterface), writeMethod, rowParam, value);
            }
            private static Action<TRow, T> Build()
            {
                ParameterExpression rowParam = Expression.Parameter(typeof(TRow), "row");
                ParameterExpression recParam = Expression.Parameter(typeof(T), "record");
                var body = new List<Expression>(_props.Length);
                var converterInstances = new Dictionary<Type, object>();

                foreach (PropertyInfo prop in _props)
                {
                    Expression value = Expression.Property(recParam, prop);
                    Expression? converterCall = TryBuildConverterWrite(prop, rowParam, value, converterInstances);
                    if (converterCall is not null)
                    {
                        body.Add(converterCall);
                        continue;
                    }
                    MethodInfo write = RowWriteMethods<TRow>.Select(prop.PropertyType, out bool asString);
                    if (asString && TryBuildUtf8Write(rowParam, value, prop.PropertyType) is { } utf8Write)
                    {
                        body.Add(utf8Write);
                        continue;
                    }
                    if (asString)
                    {
                        value = ToStringExpression(value, prop.PropertyType);
                    }
                    body.Add(Expression.Call(rowParam, write, value));
                }

                return body.Count == 0 ? static (_, _) => { } : Expression.Lambda<Action<TRow, T>>(Expression.Block(body), rowParam, recParam).Compile();
            }
        }
    }

    [RequiresUnreferencedCode("Record writing reflects over TRow's Write overloads, which trimming may remove.")]
    [RequiresDynamicCode("Record writing dispatches through MakeGenericMethod for numeric column types.")]
    internal static class RowWriteMethods<TRow> where TRow : IRowWriter
    {
        private readonly record struct MethodInfoSet(MethodInfo Str, MethodInfo Bool, MethodInfo BoolN, MethodInfo Date,
                                                     MethodInfo DateN, MethodInfo DateOnly, MethodInfo DateOnlyN,
                                                     MethodInfo TimeOnly, MethodInfo TimeOnlyN,
                                                     MethodInfo Generic, MethodInfo GenericN);
        private static readonly HashSet<Type> Numeric =
        [
            typeof(byte), typeof(sbyte), typeof(short), typeof(ushort), typeof(int), typeof(uint),
            typeof(long), typeof(ulong), typeof(float), typeof(double), typeof(decimal), typeof(Half),
        ];

        private static readonly MethodInfoSet M = Resolve();

        private static MethodInfoSet Resolve()
        {
            MethodInfo? str = null, boolean = null, booleanN = null, date = null, dateN = null,
                dateOnly = null, dateOnlyN = null, timeOnly = null, timeOnlyN = null, generic = null, genericN = null;
            foreach (MethodInfo m in typeof(TRow).GetMethods())
            {
                if (!string.Equals(m.Name, nameof(IRowWriter.Write), StringComparison.Ordinal))
                {
                    continue;
                }
                Type p = m.GetParameters()[0].ParameterType;
                if (m.IsGenericMethodDefinition)
                {
                    if (p == m.GetGenericArguments()[0]) { generic = m; }
                    else { genericN = m; }
                }
                else if (p == typeof(string)) { str = m; }
                else if (p == typeof(bool)) { boolean = m; }
                else if (p == typeof(bool?)) { booleanN = m; }
                else if (p == typeof(DateTime)) { date = m; }
                else if (p == typeof(DateTime?)) { dateN = m; }
                else if (p == typeof(DateOnly)) { dateOnly = m; }
                else if (p == typeof(DateOnly?)) { dateOnlyN = m; }
                else if (p == typeof(TimeOnly)) { timeOnly = m; }
                else if (p == typeof(TimeOnly?)) { timeOnlyN = m; }
            }
            return new(str!, boolean!, booleanN!, date!, dateN!, dateOnly!, dateOnlyN!, timeOnly!, timeOnlyN!, generic!, genericN!);
        }

        internal static MethodInfo Select(Type pt, out bool asString)
        {
            asString = false;
            if (pt == typeof(string)) { return M.Str; }
            if (pt == typeof(bool)) { return M.Bool; }
            if (pt == typeof(bool?)) { return M.BoolN; }
            if (pt == typeof(DateTime)) { return M.Date; }
            if (pt == typeof(DateTime?)) { return M.DateN; }
            if (pt == typeof(DateOnly)) { return M.DateOnly; }
            if (pt == typeof(DateOnly?)) { return M.DateOnlyN; }
            if (pt == typeof(TimeOnly)) { return M.TimeOnly; }
            if (pt == typeof(TimeOnly?)) { return M.TimeOnlyN; }
            Type? underlying = Nullable.GetUnderlyingType(pt);
            if (underlying is null && Numeric.Contains(pt)) { return M.Generic.MakeGenericMethod(pt); }
            if (underlying is not null && Numeric.Contains(underlying)) { return M.GenericN.MakeGenericMethod(underlying); }
            asString = true;
            return M.Str;
        }
    }

    /// <summary>
    /// Formats text-fallback columns with the invariant culture, which is what <see cref="ExcelParserOptions.Culture"/>
    /// defaults to, so a column written on any machine parses back.
    /// </summary>
    internal static class InvariantText
    {
        internal static string FormatValue<TValue>(TValue value)
            where TValue : struct, IFormattable
        {
            return value.ToString(typeof(TValue) == typeof(DateTimeOffset) ? "O" : null, CultureInfo.InvariantCulture);
        }

        internal static string? FormatNullable<TValue>(TValue? value)
            where TValue : struct, IFormattable
        {
            return value.HasValue ? FormatValue(value.GetValueOrDefault()) : null;
        }

        [SkipLocalsInit]
        internal static void WriteValue<TRow, TValue>(TRow row, TValue value)
            where TRow : IRowWriter
            where TValue : struct, IFormattable, IUtf8SpanFormattable
        {
            Span<byte> utf8 = stackalloc byte[128];
            if (value.TryFormat(utf8, out int written, typeof(TValue) == typeof(DateTimeOffset) ? "O" : default, CultureInfo.InvariantCulture))
            {
                row.WriteUtf8(utf8[..written]);
                return;
            }
            row.Write(FormatValue(value));
        }

        internal static void WriteNullable<TRow, TValue>(TRow row, TValue? value)
            where TRow : IRowWriter
            where TValue : struct, IFormattable, IUtf8SpanFormattable
        {
            if (!value.HasValue)
            {
                row.Write((string?)null);
                return;
            }
            WriteValue(row, value.GetValueOrDefault());
        }

        internal static string? FormatReference<TValue>(TValue? value)
            where TValue : class, IFormattable
        {
            return value?.ToString(null, CultureInfo.InvariantCulture);
        }
    }
}
