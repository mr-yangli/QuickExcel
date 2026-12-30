using System.Globalization;

namespace QuickExcel.Internal;

/// <summary>
/// Converts a raw worksheet value (string / double / bool / DateTime produced by the reader) into a
/// target CLR type, tolerating nullables, enums, GUIDs and Excel date serials. Returns a diagnostic
/// message on failure so import can report a located cell error rather than throw.
/// </summary>
internal static class ValueConverter
{
    public static bool TryConvert(object? raw, Type target, bool trim, out object? value, out string? error, string? rawNumber = null)
    {
        value = null;
        error = null;

        var underlying = Nullable.GetUnderlyingType(target) ?? target;

        if (raw is null)
        {
            value = underlying.IsValueType && Nullable.GetUnderlyingType(target) is null
                ? Activator.CreateInstance(underlying)
                : null;
            return true; // required-ness is enforced by validation, not conversion
        }

        // byte[] target: accept image, raw bytes, or base64 text
        if (underlying == typeof(byte[]))
        {
            if (raw is ExcelImage bi) { value = bi.Data.ToArray(); return true; }
            if (raw is byte[] rb) { value = rb; return true; }
            string bs = (raw.ToString() ?? string.Empty).Trim();
            if (bs.Length == 0) { value = Array.Empty<byte>(); return true; }
            try { value = Convert.FromBase64String(bs); return true; }
            catch { error = ExcelStrings.Get("NotBase64Image"); return false; }
        }

        // ExcelImage target expects reader-provided bytes already wrapped
        if (underlying == typeof(ExcelImage))
        {
            if (raw is ExcelImage img) { value = img; return true; }
            if (raw is byte[] b) { value = new ExcelImage(b); return true; }
            error = ExcelStrings.Get("NotAnImage");
            return false;
        }

        if (underlying == typeof(string))
        {
            string s = raw is double && rawNumber is not null
                ? rawNumber
                : raw switch
                {
                    double d => FormatNumber(d),
                    _ => raw.ToString() ?? string.Empty
                };
            value = trim ? s.Trim() : s;
            return true;
        }

        // fast path: reader already produced the right type
        if (underlying.IsInstanceOfType(raw))
        {
            value = raw;
            return true;
        }

        if (rawNumber is not null && TryConvertRawNumber(rawNumber, underlying, out value))
            return true;

        // Numeric fast path: the SAX reader produces double for every numeric cell, so an
        // int/decimal/long column would otherwise pay a double -> string -> Parse round trip
        // on every cell. Handle it before materialising the display text.
        if (raw is double num)
        {
            if (underlying == typeof(float)) { value = (float)num; return true; }
            if (underlying == typeof(double)) { value = num; return true; }
            // decimal uses the string path: parsing the round-trippable text preserves precision
            // that a direct double -> decimal cast can lose.
            // Integral targets must be whole numbers; fractional values keep the old path so
            // they still produce a located conversion error instead of being silently truncated.
            if (double.IsFinite(num) && num == Math.Truncate(num))
            {
                try
                {
                    if (underlying == typeof(int)) { value = checked((int)num); return true; }
                    if (underlying == typeof(long)) { value = checked((long)num); return true; }
                    if (underlying == typeof(short)) { value = checked((short)num); return true; }
                    if (underlying == typeof(byte)) { value = checked((byte)num); return true; }
                    if (underlying == typeof(sbyte)) { value = checked((sbyte)num); return true; }
                    if (underlying == typeof(ushort)) { value = checked((ushort)num); return true; }
                    if (underlying == typeof(uint)) { value = checked((uint)num); return true; }
                    if (underlying == typeof(ulong)) { value = checked((ulong)num); return true; }
                }
                catch (OverflowException)
                {
                    error = ExcelStrings.Format("CannotConvert", Truncate(FormatNumber(num)), underlying.Name);
                    return false;
                }
            }
        }

        string text = raw switch
        {
            double d => FormatNumber(d),
            bool bl => bl ? "true" : "false",
            _ => (raw.ToString() ?? string.Empty)
        };
        if (trim) text = text.Trim();

        if (text.Length == 0)
        {
            value = underlying.IsValueType ? Activator.CreateInstance(underlying) : null;
            return true;
        }

        try
        {
            if (underlying == typeof(int)) { value = ParseInt(text); return true; }
            if (underlying == typeof(long)) { value = long.Parse(text, NumberStyles.Any, CultureInfo.InvariantCulture); return true; }
            if (underlying == typeof(short)) { value = short.Parse(text, NumberStyles.Any, CultureInfo.InvariantCulture); return true; }
            if (underlying == typeof(byte)) { value = byte.Parse(text, CultureInfo.InvariantCulture); return true; }
            if (underlying == typeof(uint)) { value = uint.Parse(text, CultureInfo.InvariantCulture); return true; }
            if (underlying == typeof(ulong)) { value = ulong.Parse(text, CultureInfo.InvariantCulture); return true; }
            if (underlying == typeof(sbyte)) { value = sbyte.Parse(text, CultureInfo.InvariantCulture); return true; }
            if (underlying == typeof(ushort)) { value = ushort.Parse(text, CultureInfo.InvariantCulture); return true; }
            if (underlying == typeof(float)) { value = Convert.ToSingle(ParseDoubleOrThrow(text), CultureInfo.InvariantCulture); return true; }
            if (underlying == typeof(double)) { value = ParseDoubleOrThrow(text); return true; }
            if (underlying == typeof(decimal)) { value = decimal.Parse(text, NumberStyles.Any, CultureInfo.InvariantCulture); return true; }
            if (underlying == typeof(bool)) { value = ParseBool(text); return true; }
            if (underlying == typeof(Guid)) { value = Guid.Parse(text); return true; }
            if (underlying.IsEnum) { value = Enum.Parse(underlying, text, ignoreCase: true); return true; }
            if (underlying == typeof(DateTime)) { value = ParseDateTime(text, raw); return true; }
            if (underlying == typeof(DateOnly))
            {
                var dt = ParseDateTime(text, raw);
                value = DateOnly.FromDateTime(dt);
                return true;
            }
            if (underlying == typeof(DateTimeOffset))
            {
                var dt = ParseDateTime(text, raw);
                value = new DateTimeOffset(dt.ToUniversalTime());
                return true;
            }
            if (underlying == typeof(TimeSpan))
            {
                if (rawNumber is not null
                    && double.TryParse(rawNumber, NumberStyles.Any, CultureInfo.InvariantCulture, out double rawSerial))
                {
                    value = TimeSpan.FromDays(rawSerial);
                    return true;
                }

                if (raw is double serial) { value = TimeSpan.FromDays(serial); return true; }
                value = TimeSpan.Parse(text, CultureInfo.InvariantCulture);
                return true;
            }
            if (underlying == typeof(TimeOnly))
            {
                if (rawNumber is not null
                    && double.TryParse(rawNumber, NumberStyles.Any, CultureInfo.InvariantCulture, out double rawSerial))
                {
                    value = TimeOnly.FromTimeSpan(TimeSpan.FromDays(rawSerial));
                    return true;
                }

                if (raw is double serial) { value = TimeOnly.FromTimeSpan(TimeSpan.FromDays(serial)); return true; }
                value = TimeOnly.Parse(text, CultureInfo.InvariantCulture);
                return true;
            }
            if (underlying == typeof(Uri)) { value = new Uri(text, UriKind.RelativeOrAbsolute); return true; }

            // last resort
            value = Convert.ChangeType(raw, underlying, CultureInfo.InvariantCulture);
            return true;
        }
        catch (Exception ex) when (ex is FormatException or InvalidCastException or OverflowException or ArgumentException)
        {
            error = ExcelStrings.Format("CannotConvert", Truncate(text), underlying.Name);
            return false;
        }
    }

    private static bool TryConvertRawNumber(string text, Type target, out object? value)
    {
        value = null;
        const NumberStyles style = NumberStyles.Any;

        if (target == typeof(decimal))
        {
            if (decimal.TryParse(text, style, CultureInfo.InvariantCulture, out decimal d))
            {
                value = d;
                return true;
            }

            return false;
        }

        if (target == typeof(float))
        {
            if (float.TryParse(text, style, CultureInfo.InvariantCulture, out float f))
            {
                value = f;
                return true;
            }

            return false;
        }

        if (target == typeof(double))
        {
            if (double.TryParse(text, style, CultureInfo.InvariantCulture, out double d))
            {
                value = d;
                return true;
            }

            return false;
        }

        if (!decimal.TryParse(text, style, CultureInfo.InvariantCulture, out decimal number)
            || number != decimal.Truncate(number))
            return false;

        try
        {
            switch (target)
            {
                case Type intType when intType == typeof(int): value = checked((int)number); return true;
                case Type longType when longType == typeof(long): value = checked((long)number); return true;
                case Type shortType when shortType == typeof(short): value = checked((short)number); return true;
                case Type byteType when byteType == typeof(byte): value = checked((byte)number); return true;
                case Type sbyteType when sbyteType == typeof(sbyte): value = checked((sbyte)number); return true;
                case Type ushortType when ushortType == typeof(ushort): value = checked((ushort)number); return true;
                case Type uintType when uintType == typeof(uint): value = checked((uint)number); return true;
                case Type ulongType when ulongType == typeof(ulong): value = checked((ulong)number); return true;
                default: return false;
            }
        }
        catch (OverflowException)
        {
            return false;
        }
    }

    private static object ParseInt(string text)
    {
        // tolerate "1,234" and "1234.0"
        if (int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int i)) return i;
        if (double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out double d)
            && d == Math.Truncate(d)
            && d >= int.MinValue
            && d <= int.MaxValue)
            return checked((int)d);
        throw new FormatException();
    }

    private static bool ParseDouble(string text, out double result) =>
        double.TryParse(text, NumberStyles.Any, CultureInfo.CurrentCulture, out result)
        || double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out result);

    private static double ParseDoubleOrThrow(string text)
    {
        if (ParseDouble(text, out double d)) return d;
        throw new FormatException();
    }

    private static bool ParseBool(string text) => text.ToLowerInvariant() switch
    {
        "true" or "1" or "yes" or "y" => true,
        "false" or "0" or "no" or "n" => false,
        _ => throw new FormatException()
    };

    private static DateTime ParseDateTime(string text, object? raw)
    {
        if (raw is double serial) return DateTime.FromOADate(serial);
        var ci = CultureInfo.CurrentCulture;
        if (DateTime.TryParse(text, ci, DateTimeStyles.None, out var dt)) return dt;
        if (DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.None, out dt)) return dt;
        // common explicit formats
        string[] formats = { "yyyy-MM-dd", "yyyy/MM/dd", "yyyy-MM-dd HH:mm:ss", "MM/dd/yyyy", "dd-MM-yyyy", "yyyy/M/d H:mm" };
        if (DateTime.TryParseExact(text, formats, ci, DateTimeStyles.None, out dt)) return dt;
        throw new FormatException();
    }

    private static string FormatNumber(double d) =>
        d == Math.Truncate(d) && Math.Abs(d) < 1e15
            ? ((long)d).ToString(CultureInfo.InvariantCulture)
            : d.ToString("R", CultureInfo.InvariantCulture);

    private static string Truncate(string s) => s.Length <= 40 ? s : s[..40] + "…";
}
