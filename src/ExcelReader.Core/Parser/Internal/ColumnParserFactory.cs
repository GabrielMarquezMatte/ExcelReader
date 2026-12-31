using System.Collections.Frozen;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Linq.Expressions;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Text;
using ExcelReader.Core.Reader;
using ExcelReader.Core.Reader.Internal;

namespace ExcelReader.Core.Parser.Internal
{
    internal static class ColumnParserFactory
    {
        private static readonly MethodInfo _buildParsableMethod =
            typeof(ColumnParserFactory).GetMethod(
                nameof(BuildParsableCore),
                BindingFlags.NonPublic | BindingFlags.Static)!;

        private static readonly MethodInfo _buildNullableParsableMethod =
            typeof(ColumnParserFactory).GetMethod(
                nameof(BuildNullableParsableCore),
                BindingFlags.NonPublic | BindingFlags.Static)!;

        private static readonly MethodInfo _buildSpanParsableMethod =
            typeof(ColumnParserFactory).GetMethod(
                nameof(BuildSpanParsableCore),
                BindingFlags.NonPublic | BindingFlags.Static)!;

        private static readonly MethodInfo _buildNullableSpanParsableMethod =
            typeof(ColumnParserFactory).GetMethod(
                nameof(BuildNullableSpanParsableCore),
                BindingFlags.NonPublic | BindingFlags.Static)!;

        private static readonly MethodInfo _buildEnumMethod =
            typeof(ColumnParserFactory).GetMethod(
                nameof(BuildEnumCore),
                BindingFlags.NonPublic | BindingFlags.Static)!;

        private static readonly MethodInfo _buildNullableEnumMethod =
            typeof(ColumnParserFactory).GetMethod(
                nameof(BuildNullableEnumCore),
                BindingFlags.NonPublic | BindingFlags.Static)!;

        private static readonly MethodInfo _buildConverterMethod =
            typeof(ColumnParserFactory).GetMethod(
                nameof(BuildConverterCore),
                BindingFlags.NonPublic | BindingFlags.Static)!;

        private static readonly FrozenSet<Type> _parsableTypes = FrozenSet.ToFrozenSet(
        [
            typeof(int), typeof(long), typeof(double), typeof(float), typeof(decimal),
            typeof(short), typeof(byte), typeof(uint), typeof(ulong), typeof(ushort),
            typeof(sbyte), typeof(char), typeof(Half), typeof(Int128), typeof(UInt128),
            typeof(Guid),
        ]);

        private static readonly FrozenSet<Type> _spanParsableTypes = FrozenSet.ToFrozenSet(
        [
            typeof(TimeSpan), typeof(DateTimeOffset),
        ]);

        [RequiresUnreferencedCode("Building a column parser reflects over the property's type and setter, which trimming may remove.")]
        [RequiresDynamicCode("Building a column parser dispatches through MakeGenericMethod for the property's concrete type.")]
        internal static ColumnParser<T>? Build<T>(PropertyInfo prop, bool csvTextDates = false, string[]? formats = null)
            where T : allows ref struct
        {
            Type propType = prop.PropertyType;
            Type? innerNullable = Nullable.GetUnderlyingType(propType);
            if (innerNullable is not null)
            {
                return BuildNullableParser<T>(prop, innerNullable, csvTextDates, formats);
            }
            return BuildConcreteParser<T>(prop, propType, csvTextDates, formats);
        }

        [RequiresUnreferencedCode("Building a converter-backed parser instantiates converterType and dispatches through MakeGenericMethod, which trimming may remove.")]
        [RequiresDynamicCode("Building a converter-backed parser calls MakeGenericType/MakeGenericMethod for the converter's concrete type.")]
        internal static ColumnParser<T> BuildConverter<T>(PropertyInfo prop, Type converterType)
            where T : allows ref struct
        {
            Type propType = prop.PropertyType;
            Type ifaceType = typeof(IExcelCellConverter<>).MakeGenericType(propType);
            if (!ifaceType.IsAssignableFrom(converterType))
            {
                throw new InvalidOperationException(
                    $"Converter '{converterType}' must implement IExcelCellConverter<{propType}> to convert property '{prop.DeclaringType?.Name}.{prop.Name}'.");
            }
            object converter = Activator.CreateInstance(converterType)
                ?? throw new InvalidOperationException($"Converter '{converterType}' could not be instantiated.");
            return (ColumnParser<T>)_buildConverterMethod
                .MakeGenericMethod(typeof(T), propType, converterType)
                .Invoke(null, [prop, converter])!;
        }

        [RequiresUnreferencedCode("Building a column parser reflects over the property's type and setter, which trimming may remove.")]
        [RequiresDynamicCode("Building a column parser dispatches through MakeGenericMethod for the property's concrete type.")]
        private static ColumnParser<T>? BuildConcreteParser<T>(PropertyInfo prop, Type propType, bool textDates, string[]? formats)
            where T : allows ref struct
        {
            if (propType == typeof(string))
            {
                return BuildStringParser<T>(prop);
            }
            if (propType == typeof(ReadOnlySpan<byte>))
            {
                return BuildSpanParser<T>(prop);
            }
            if (propType == typeof(bool))
            {
                return BuildValue<T, bool>(prop, ReadBool);
            }
            if (propType == typeof(DateTime))
            {
                return BuildValue<T, DateTime>(prop, DateTimeReader(textDates, formats));
            }
            if (propType == typeof(DateOnly))
            {
                return BuildValue<T, DateOnly>(prop, DateOnlyReader(textDates, formats));
            }
            if (propType == typeof(TimeOnly))
            {
                return BuildValue<T, TimeOnly>(prop, TimeOnlyReader(textDates, formats));
            }
            if (propType.IsEnum)
            {
                return (ColumnParser<T>?)_buildEnumMethod
                    .MakeGenericMethod(typeof(T), propType)
                    .Invoke(null, [prop]);
            }
            if (_spanParsableTypes.Contains(propType))
            {
                return (ColumnParser<T>?)_buildSpanParsableMethod
                    .MakeGenericMethod(typeof(T), propType)
                    .Invoke(null, [prop]);
            }
            if (!_parsableTypes.Contains(propType))
            {
                return null;
            }
            return (ColumnParser<T>?)_buildParsableMethod
                .MakeGenericMethod(typeof(T), propType)
                .Invoke(null, [prop]);
        }

        [RequiresUnreferencedCode("Building a column parser reflects over the property's type and setter, which trimming may remove.")]
        [RequiresDynamicCode("Building a column parser dispatches through MakeGenericMethod for the property's concrete type.")]
        private static ColumnParser<T>? BuildNullableParser<T>(PropertyInfo prop, Type innerType, bool textDates, string[]? formats)
            where T : allows ref struct
        {
            if (innerType == typeof(bool))
            {
                return BuildNullableValue<T, bool>(prop, ReadBool);
            }
            if (innerType == typeof(DateTime))
            {
                return BuildNullableValue<T, DateTime>(prop, DateTimeReader(textDates, formats));
            }
            if (innerType == typeof(DateOnly))
            {
                return BuildNullableValue<T, DateOnly>(prop, DateOnlyReader(textDates, formats));
            }
            if (innerType == typeof(TimeOnly))
            {
                return BuildNullableValue<T, TimeOnly>(prop, TimeOnlyReader(textDates, formats));
            }
            if (innerType.IsEnum)
            {
                return (ColumnParser<T>?)_buildNullableEnumMethod
                    .MakeGenericMethod(typeof(T), innerType)
                    .Invoke(null, [prop]);
            }
            if (_spanParsableTypes.Contains(innerType))
            {
                return (ColumnParser<T>?)_buildNullableSpanParsableMethod
                    .MakeGenericMethod(typeof(T), innerType)
                    .Invoke(null, [prop]);
            }
            if (!_parsableTypes.Contains(innerType))
            {
                return null;
            }
            return (ColumnParser<T>?)_buildNullableParsableMethod
                .MakeGenericMethod(typeof(T), innerType)
                .Invoke(null, [prop]);
        }

        private static ColumnParser<T> BuildStringParser<T>(PropertyInfo prop)
            where T : allows ref struct
        {
            RefAction<T, string> setter = CompileSetter<T, string>(prop);
            return (ref model, in cell, in _) =>
            {
                setter(ref model, cell.GetString());
                return true;
            };
        }

        private static ColumnParser<T> BuildSpanParser<T>(PropertyInfo prop)
            where T : allows ref struct
        {
            RefAction<T, ReadOnlySpan<byte>> setter = CompileRefStructSetter<T, ReadOnlySpan<byte>>(prop);
            return (ref model, in cell, in _) =>
            {
                setter(ref model, cell.Value);
                return true;
            };
        }

        private static ColumnParser<T> BuildValue<T, V>(PropertyInfo prop, ExcelCellReader<V> read)
            where T : allows ref struct
        {
            RefAction<T, V> setter = CompileSetter<T, V>(prop);
            return (ref model, in cell, in context) =>
            {
                if (!read(in cell, in context, out V value))
                {
                    return false;
                }
                setter(ref model, value);
                return true;
            };
        }

        private static ColumnParser<T> BuildNullableValue<T, V>(PropertyInfo prop, ExcelCellReader<V> read)
            where V : struct
            where T : allows ref struct
        {
            RefAction<T, V?> setter = CompileSetter<T, V?>(prop);
            return (ref model, in cell, in context) =>
            {
                if (!read(in cell, in context, out V value))
                {
                    return false;
                }
                setter(ref model, value);
                return true;
            };
        }

#pragma warning disable S1172 
        internal static bool ReadBool(in Cell cell, in ExcelRowContext context, out bool value)
        {
            return TryParseBool(in cell, out value);
        }

        internal static bool ReadDateTime(in Cell cell, in ExcelRowContext context, out DateTime value)
        {
            return cell.TryGetDateTime(context.IsDate1904, out value);
        }

        internal static bool ReadDateOnly(in Cell cell, in ExcelRowContext context, out DateOnly value)
        {
            if (!cell.TryGetDateTime(context.IsDate1904, out DateTime dt))
            {
                value = default;
                return false;
            }
            value = DateOnly.FromDateTime(dt);
            return true;
        }

        internal static bool ReadDateTimeAuto(in Cell cell, in ExcelRowContext context, out DateTime value)
        {
            return ReadDateTime(in cell, in context, out value) || ReadTextDateTime(in cell, in context, out value);
        }

        internal static bool ReadDateOnlyAuto(in Cell cell, in ExcelRowContext context, out DateOnly value)
        {
            return ReadDateOnly(in cell, in context, out value) || ReadTextDateOnly(in cell, in context, out value);
        }

        internal static bool ReadTimeOnly(in Cell cell, in ExcelRowContext context, out TimeOnly value)
        {
            if (!cell.TryGetDouble(out double serial) || !double.IsFinite(serial))
            {
                value = default;
                return false;
            }
            value = TimeOnlyFromSerial(serial);
            return true;
        }

        internal static bool ReadTimeOnlyAuto(in Cell cell, in ExcelRowContext context, out TimeOnly value)
        {
            return ReadTimeOnly(in cell, in context, out value) || ReadTextTimeOnly(in cell, in context, out value);
        }

        // CSV text has no serial form: digits alone are not a time, so a serial counts only with a fraction.
        private static bool ReadCsvTimeOnly(in Cell cell, in ExcelRowContext context, out TimeOnly value)
        {
            if (cell.TryGetDouble(out double serial) && double.IsFinite(serial) && serial != Math.Floor(serial))
            {
                value = TimeOnlyFromSerial(serial);
                return true;
            }
            return ReadTextTimeOnly(in cell, in context, out value);
        }

        internal static bool ReadTextDateTime(in Cell cell, in ExcelRowContext context, out DateTime value)
        {
            return TryParseDateTimeText(in cell, context.FormatProvider, out value);
        }

        internal static bool ReadTextDateOnly(in Cell cell, in ExcelRowContext context, out DateOnly value)
        {
            return TryParseDateOnlyText(in cell, context.FormatProvider, out value);
        }

        internal static bool ReadTextTimeOnly(in Cell cell, in ExcelRowContext context, out TimeOnly value)
        {
            return TryParseTimeOnlyText(in cell, context.FormatProvider, out value);
        }
#pragma warning restore S1172

        [SkipLocalsInit]
        internal static bool TryParseSpanParsable<TValue>(in Cell cell, IFormatProvider provider, [MaybeNullWhen(false)] out TValue value)
            where TValue : ISpanParsable<TValue>
        {
            provider = cell.TextProvider(provider);
            // XLSB and XLS keep a number in binary, with no text in Value to parse.
            if (cell.Value.IsEmpty && cell.Type is CellType.Number or CellType.Date)
            {
                return TValue.TryParse(cell.GetString(), provider, out value);
            }
            Span<char> stack = stackalloc char[Utf8Text.StackChars];
            ReadOnlySpan<char> chars = Utf8Text.Decode(cell.Value, stack, out char[]? rented);
            try
            {
                return TValue.TryParse(chars, provider, out value);
            }
            finally
            {
                Utf8Text.Release(rented);
            }
        }

        internal static bool TryParseEnum<TEnum>(in Cell cell, out TEnum value)
            where TEnum : struct, Enum
        {
            return EnumCache<TEnum>.TryParse(in cell, out value);
        }

        private static ExcelCellReader<DateTime> DateTimeReader(bool textDates, string[]? formats)
        {
            if (formats is not null)
            {
                return ExactFormats.DateTimeReader(formats);
            }
            return textDates ? ReadTextDateTime : ReadDateTimeAuto;
        }

        private static ExcelCellReader<DateOnly> DateOnlyReader(bool textDates, string[]? formats)
        {
            if (formats is not null)
            {
                return ExactFormats.DateOnlyReader(formats);
            }
            return textDates ? ReadTextDateOnly : ReadDateOnlyAuto;
        }

        private static ExcelCellReader<TimeOnly> TimeOnlyReader(bool textDates, string[]? formats)
        {
            if (formats is not null)
            {
                return ExactFormats.TimeOnlyReader(formats);
            }
            return textDates ? ReadCsvTimeOnly : ReadTimeOnlyAuto;
        }

        private static TimeOnly TimeOnlyFromSerial(double serial)
        {
            double fraction = serial - Math.Floor(serial);
            long ticks = (long)Math.Round(fraction * TimeSpan.TicksPerDay, MidpointRounding.AwayFromZero);
            return new TimeOnly(ticks == TimeSpan.TicksPerDay ? 0 : ticks);
        }

        [SkipLocalsInit]
        private static bool TryParseDateTimeText(in Cell cell, IFormatProvider provider, out DateTime value)
        {
            ReadOnlySpan<byte> utf8 = cell.Value;
            if (FastDate.TryParse(utf8, out value))
            {
                return true;
            }
            if (ReferenceEquals(provider, CultureInfo.InvariantCulture) && FastDate.TryParseInvariantGeneral(utf8, out value))
            {
                return true;
            }
            Span<char> stack = stackalloc char[Utf8Text.StackChars];
            ReadOnlySpan<char> chars = Utf8Text.Decode(utf8, stack, out char[]? rented);
            try
            {
                return DateTime.TryParse(chars, provider, DateTimeStyles.AdjustToUniversal, out value);
            }
            finally
            {
                Utf8Text.Release(rented);
            }
        }

        [SkipLocalsInit]
        private static bool TryParseDateOnlyText(in Cell cell, IFormatProvider provider, out DateOnly value)
        {
            if (cell.Value.Length == 10 && FastDate.TryParse(cell.Value, out DateTime date))
            {
                value = DateOnly.FromDateTime(date);
                return true;
            }
            Span<char> stack = stackalloc char[Utf8Text.StackChars];
            ReadOnlySpan<char> chars = Utf8Text.Decode(cell.Value, stack, out char[]? rented);
            try
            {
                return DateOnly.TryParse(chars, provider, DateTimeStyles.None, out value);
            }
            finally
            {
                Utf8Text.Release(rented);
            }
        }

        [SkipLocalsInit]
        private static bool TryParseTimeOnlyText(in Cell cell, IFormatProvider provider, out TimeOnly value)
        {
            Span<char> stack = stackalloc char[Utf8Text.StackChars];
            ReadOnlySpan<char> chars = Utf8Text.Decode(cell.Value, stack, out char[]? rented);
            try
            {
                return TimeOnly.TryParse(chars, provider, DateTimeStyles.None, out value);
            }
            finally
            {
                Utf8Text.Release(rented);
            }
        }

        private static ColumnParser<T> BuildParsableCore<T, TProp>(PropertyInfo prop)
            where TProp : IUtf8SpanParsable<TProp>
            where T : allows ref struct
        {
            RefAction<T, TProp> setter = CompileSetter<T, TProp>(prop);
            return (ref model, in cell, in context) =>
            {
                if (!cell.TryParse<TProp>(context.FormatProvider, out var value))
                {
                    return false;
                }
                setter(ref model, value);
                return true;
            };
        }

        private static ColumnParser<T> BuildNullableParsableCore<T, TProp>(PropertyInfo prop)
            where TProp : struct, IUtf8SpanParsable<TProp>
            where T : allows ref struct
        {
            RefAction<T, TProp?> setter = CompileSetter<T, TProp?>(prop);
            return (ref model, in cell, in context) =>
            {
                if (!cell.TryParse(context.FormatProvider, out TProp parsed))
                {
                    return false;
                }
                TProp? value = parsed;
                setter(ref model, value);
                return true;
            };
        }

        private static ColumnParser<T> BuildSpanParsableCore<T, TProp>(PropertyInfo prop)
            where TProp : ISpanParsable<TProp>
            where T : allows ref struct
        {
            RefAction<T, TProp> setter = CompileSetter<T, TProp>(prop);
            return (ref model, in cell, in context) =>
            {
                if (!TryParseSpanParsable<TProp>(in cell, context.FormatProvider, out var value))
                {
                    return false;
                }
                setter(ref model, value);
                return true;
            };
        }

        private static ColumnParser<T> BuildNullableSpanParsableCore<T, TProp>(PropertyInfo prop)
            where TProp : struct, ISpanParsable<TProp>
            where T : allows ref struct
        {
            RefAction<T, TProp?> setter = CompileSetter<T, TProp?>(prop);
            return (ref model, in cell, in context) =>
            {
                if (!TryParseSpanParsable(in cell, context.FormatProvider, out TProp parsed))
                {
                    return false;
                }
                setter(ref model, parsed);
                return true;
            };
        }

        private static class EnumCache<TEnum>
            where TEnum : struct, Enum
        {
            private static readonly FrozenDictionary<string, TEnum> _nameMap = BuildNameMap();
            private static readonly FrozenDictionary<string, TEnum>.AlternateLookup<ReadOnlySpan<char>> _alternateLookup = _nameMap.GetAlternateLookup<ReadOnlySpan<char>>();
            private static readonly FrozenDictionary<Int128, TEnum> _valueMap = BuildValueMap();
            private static readonly FrozenDictionary<long, TEnum> _longMap = _valueMap.Where(p => p.Key >= long.MinValue && p.Key <= long.MaxValue).ToFrozenDictionary(p => (long)p.Key, p => p.Value);

            private static FrozenDictionary<string, TEnum> BuildNameMap()
            {
                Dictionary<string, TEnum> map = new(StringComparer.OrdinalIgnoreCase);
                foreach (string name in Enum.GetNames<TEnum>())
                {
                    TEnum value = Enum.Parse<TEnum>(name);
                    map[name] = value;
                    map[value.ToString("D")] = value;
                }
                return map.ToFrozenDictionary(StringComparer.OrdinalIgnoreCase);
            }

            private static FrozenDictionary<Int128, TEnum> BuildValueMap()
            {
                Dictionary<Int128, TEnum> map = [];
                foreach (TEnum value in Enum.GetValues<TEnum>())
                {
                    map[Numeric(value)] = value;
                }
                return map.ToFrozenDictionary();
            }

            // Int128 holds every value of both a signed and an unsigned underlying type exactly.
            private static Int128 Numeric(TEnum value)
            {
                if (Type.GetTypeCode(Enum.GetUnderlyingType(typeof(TEnum))) is TypeCode.Byte or TypeCode.UInt16 or TypeCode.UInt32 or TypeCode.UInt64)
                {
                    return Convert.ToUInt64(value, CultureInfo.InvariantCulture);
                }
                return Convert.ToInt64(value, CultureInfo.InvariantCulture);
            }

            private static bool TryParseLong(ReadOnlySpan<byte> text, out long result)
            {
                result = 0;
                bool negative = !text.IsEmpty && text[0] == (byte)'-';
                ReadOnlySpan<byte> digits = negative ? text[1..] : text;
                if (digits.IsEmpty || digits.Length > 18)
                {
                    return false;
                }
                long acc = 0;
                foreach (byte b in digits)
                {
                    uint digit = (uint)(b - (byte)'0');
                    if (digit > 9)
                    {
                        return false;
                    }
                    acc = acc * 10 + digit;
                }
                result = negative ? -acc : acc;
                return true;
            }

            // Integer text is parsed exactly; a double cannot tell apart integers above 2^53.
            private static bool TryGetIntegral(in Cell cell, double number, out Int128 integral)
            {
                if (!cell.Value.IsEmpty && Int128.TryParse(cell.Value, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out integral))
                {
                    return true;
                }
                if (number == Math.Truncate(number) && number is >= -9223372036854775808.0 and < 18446744073709551616.0)
                {
                    integral = (Int128)number;
                    return true;
                }
                integral = default;
                return false;
            }

            [SkipLocalsInit]
            public static bool TryParse(in Cell cell, out TEnum value)
            {
                if (cell.Type is CellType.Number or CellType.Date && cell.TryGetDouble(out double d))
                {
                    if (TryParseLong(cell.Value, out long small))
                    {
                        return _longMap.TryGetValue(small, out value);
                    }
                    if (cell.Value.IsEmpty && d == Math.Truncate(d) && d is >= -9223372036854775808.0 and < 9223372036854775808.0)
                    {
                        return _longMap.TryGetValue((long)d, out value);
                    }
                    if (!TryGetIntegral(in cell, d, out Int128 integral))
                    {
                        value = default;
                        return false;
                    }
                    return _valueMap.TryGetValue(integral, out value);
                }
                Span<char> stack = stackalloc char[Utf8Text.StackChars];
                ReadOnlySpan<char> chars = Utf8Text.Decode(cell.Value, stack, out char[]? rented);
                try
                {
                    return TryLookupName(chars, out value);
                }
                finally
                {
                    Utf8Text.Release(rented);
                }
            }

            private static bool TryLookupName(ReadOnlySpan<char> name, out TEnum value)
            {
                return _alternateLookup.TryGetValue(name, out value);
            }
        }

        private static ColumnParser<T> BuildEnumCore<T, TEnum>(PropertyInfo prop)
            where TEnum : struct, Enum
            where T : allows ref struct
        {
            RefAction<T, TEnum> setter = CompileSetter<T, TEnum>(prop);
            return (ref model, in cell, in _) =>
            {
                if (!EnumCache<TEnum>.TryParse(in cell, out TEnum value))
                {
                    return false;
                }
                setter(ref model, value);
                return true;
            };
        }

        private static ColumnParser<T> BuildNullableEnumCore<T, TEnum>(PropertyInfo prop)
            where TEnum : struct, Enum
            where T : allows ref struct
        {
            RefAction<T, TEnum?> setter = CompileSetter<T, TEnum?>(prop);
            return (ref model, in cell, in _) =>
            {
                if (!EnumCache<TEnum>.TryParse(in cell, out TEnum parsed))
                {
                    return false;
                }
                setter(ref model, parsed);
                return true;
            };
        }

        private static ColumnParser<T> BuildConverterCore<T, TProp, TConv>(PropertyInfo prop, object converter)
            where TConv : IExcelCellConverter<TProp>
            where T : allows ref struct
        {
            var typed = (TConv)converter;
            RefAction<T, TProp> setter = CompileSetter<T, TProp>(prop);
            return (ref model, in cell, in context) =>
            {
                if (!typed.TryConvert(in cell, in context, out TProp value))
                {
                    return false;
                }
                setter(ref model, value);
                return true;
            };
        }

        internal static RefAction<T, TProp> CompileSetter<T, TProp>(PropertyInfo prop)
            where T : allows ref struct
        {
            MethodInfo setter = prop.GetSetMethod()!;
            if (typeof(T).IsValueType)
            {
                return setter.CreateDelegate<RefAction<T, TProp>>();
            }
            if (RuntimeFeature.IsDynamicCodeCompiled)
            {
                // One compiled call per cell instead of this wrapper plus the open setter delegate inside it.
                ParameterExpression model = Expression.Parameter(typeof(T).MakeByRefType());
                ParameterExpression value = Expression.Parameter(typeof(TProp));
                return Expression.Lambda<RefAction<T, TProp>>(Expression.Assign(Expression.Property(model, prop), value), model, value).Compile();
            }
            Action<T, TProp> act = setter.CreateDelegate<Action<T, TProp>>();
            return (ref model, value) => act(model, value);
        }

        private static RefAction<T, TProp> CompileRefStructSetter<T, TProp>(PropertyInfo prop)
            where T : allows ref struct
            where TProp : allows ref struct
        {
            return prop.GetSetMethod()!.CreateDelegate<RefAction<T, TProp>>();
        }

        private static bool TryParseBool(in Cell cell, out bool value)
        {
            ReadOnlySpan<byte> v = cell.Value;
            if (v.Length == 1)
            {
                if (v[0] == (byte)'1') { value = true; return true; }
                if (v[0] == (byte)'0') { value = false; return true; }
            }
            if (Ascii.EqualsIgnoreCase(v, "true"u8)) { value = true; return true; }
            if (Ascii.EqualsIgnoreCase(v, "false"u8)) { value = false; return true; }
            // XLSB and XLS keep a number in binary, with no text in Value to compare.
            if (cell.Type is CellType.Number or CellType.Date && cell.TryGetDouble(out double number) && number is 0 or 1)
            {
                value = number == 1;
                return true;
            }
            value = false;
            return false;
        }
    }
}
