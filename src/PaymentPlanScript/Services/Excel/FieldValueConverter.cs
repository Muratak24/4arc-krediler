using System.Globalization;

namespace PaymentPlanScript.Services.Excel;

internal enum FieldDataType
{
    Text,
    Integer,
    Decimal,
    Date,
    Boolean
}

// Retina dms-api Infra/FileData/Extraction/FieldValueConverter.cs ile aynı kurallar ve aynı hata mesajları.
// Ham hücre değerini alanın tipine çevirir. Sayısal taşıyıcı decimal'dir, double değil.
internal static class FieldValueConverter
{
    private static readonly CultureInfo Turkish = CultureInfo.GetCultureInfo("tr-TR");

    private const double MinOaDate = 1;
    private const double MaxOaDate = 2958465;

    private static readonly string[] TrueWords = ["1", "true", "evet", "e", "yes", "y", "x"];
    private static readonly string[] FalseWords = ["0", "false", "hayır", "hayir", "h", "no", "n"];

    public static bool TryConvert(object? raw, FieldDataType dataType, string? format, out object? result, out string? error)
    {
        result = null;
        error = null;

        if (raw is null || (raw is string text && text.Trim().Length == 0))
        {
            return true;
        }

        if (raw is CellErrorValue cellError)
        {
            return Fail($"Hücrede hata değeri var: {cellError.Code}.", out result, out error);
        }

        return dataType switch
        {
            FieldDataType.Text => TryText(raw, format, out result, out error),
            FieldDataType.Integer => TryInteger(raw, format, out result, out error),
            FieldDataType.Decimal => TryDecimal(raw, format, out result, out error),
            FieldDataType.Date => TryDate(raw, format, out result, out error),
            FieldDataType.Boolean => TryBoolean(raw, out result, out error),
            _ => Fail($"Tanımsız veri tipi: {dataType}.", out result, out error)
        };
    }

    // Retina RuleValue.Normalize: Cell('B1') ifadesinin sonucu bu politikadan geçer.
    public static object? NormalizeRuleValue(object? value)
        => value switch
        {
            int i => (decimal)i,
            long l => (decimal)l,
            short s => (decimal)s,
            byte b => (decimal)b,
            double d => IsDecimalSafe(d) ? (decimal)d : value,
            float f => IsDecimalSafe(f) ? (decimal)f : value,
            _ => value,
        };

    private static bool IsDecimalSafe(double value)
        => !double.IsNaN(value)
           && !double.IsInfinity(value)
           && value >= (double)decimal.MinValue
           && value <= (double)decimal.MaxValue;

    private static bool TryText(object raw, string? format, out object? result, out string? error)
    {
        error = null;
        result = raw switch
        {
            string s => s.Trim(),
            decimal d => string.IsNullOrEmpty(format) ? d.ToString(CultureInfo.InvariantCulture) : d.ToString(format, Turkish),
            long l => l.ToString(CultureInfo.InvariantCulture),
            DateTime dt => dt.ToString(string.IsNullOrEmpty(format) ? DefaultDateFormat(dt) : format, CultureInfo.InvariantCulture),
            bool b => b ? "true" : "false",
            IFormattable f => f.ToString(null, CultureInfo.InvariantCulture),
            _ => raw.ToString()
        };
        return true;
    }

    private static bool TryInteger(object raw, string? format, out object? result, out string? error)
    {
        if (!TryDecimal(raw, format, out object? number, out error))
        {
            result = null;
            return false;
        }

        decimal value = (decimal)number!;
        if (value != decimal.Truncate(value))
        {
            return Fail($"'{Describe(raw)}' tam sayı değil.", out result, out error);
        }

        if (value < long.MinValue || value > long.MaxValue)
        {
            return Fail($"'{Describe(raw)}' tam sayı aralığının dışında.", out result, out error);
        }

        result = (long)value;
        return true;
    }

    private static bool TryDecimal(object raw, string? format, out object? result, out string? error)
    {
        error = null;
        switch (raw)
        {
            case decimal d:
                result = d;
                return true;
            case long l:
                result = (decimal)l;
                return true;
            case int i:
                result = (decimal)i;
                return true;
            case double db when !double.IsNaN(db) && !double.IsInfinity(db) && Math.Abs(db) < 7.9e28:
                result = (decimal)db;
                return true;
            case bool:
            case DateTime:
                return Fail($"'{Describe(raw)}' sayı değil.", out result, out error);
            case string s:
                if (TryParseDecimal(s, format, out decimal parsed))
                {
                    result = parsed;
                    return true;
                }

                return Fail($"'{s.Trim()}' sayıya çevrilemedi.", out result, out error);
            default:
                return Fail($"'{Describe(raw)}' sayı değil.", out result, out error);
        }
    }

    private static bool TryDate(object raw, string? format, out object? result, out string? error)
    {
        error = null;
        switch (raw)
        {
            case DateTime dt:
                result = dt;
                return true;
            case decimal d:
                return TryFromOaDate((double)d, raw, out result, out error);
            case double db:
                return TryFromOaDate(db, raw, out result, out error);
            case string s:
                if (TryParseDate(s.Trim(), format, out DateTime parsed))
                {
                    result = parsed;
                    return true;
                }

                string expected = string.IsNullOrEmpty(format) ? "gg.aa.yyyy ya da yyyy-aa-gg" : format;
                return Fail($"'{s.Trim()}' tarihe çevrilemedi (beklenen: {expected}).", out result, out error);
            default:
                return Fail($"'{Describe(raw)}' tarih değil.", out result, out error);
        }
    }

    private static bool TryBoolean(object raw, out object? result, out string? error)
    {
        error = null;
        switch (raw)
        {
            case bool b:
                result = b;
                return true;
            case decimal d when d == 0m || d == 1m:
                result = d == 1m;
                return true;
            case string s:
                string word = s.Trim().ToLower(Turkish);
                if (TrueWords.Contains(word))
                {
                    result = true;
                    return true;
                }

                if (FalseWords.Contains(word))
                {
                    result = false;
                    return true;
                }

                return Fail($"'{s.Trim()}' mantıksal değere çevrilemedi (evet/hayır, true/false, 1/0).", out result, out error);
            default:
                return Fail($"'{Describe(raw)}' mantıksal değer değil.", out result, out error);
        }
    }

    // Metin sayı. Format bir kültür adıysa o kültür; değilse ayraç sezilir:
    //   hem '.' hem ',' var → sondaki ondalık ayraçtır (1.234,56 / 1,234.56)
    //   yalnız ','          → ondalık virgül (12,5) — birden çok ',' ise binlik (1,234,567)
    //   yalnız '.'          → birden çok '.' ise binlik (1.234.567), tek '.' ondalık nokta (12.5)
    public static bool TryParseDecimal(string text, string? format, out decimal value)
    {
        string s = text.Trim().Replace(" ", string.Empty).Replace(" ", string.Empty);
        value = 0;

        if (s.Length == 0)
        {
            return false;
        }

        bool negative = false;
        if (s.StartsWith('(') && s.EndsWith(')'))
        {
            negative = true;
            s = s[1..^1];
        }

        const NumberStyles styles = NumberStyles.AllowLeadingSign | NumberStyles.AllowTrailingSign
            | NumberStyles.AllowDecimalPoint | NumberStyles.AllowThousands | NumberStyles.AllowExponent;

        bool parsed;
        if (!string.IsNullOrWhiteSpace(format) && TryGetCulture(format, out CultureInfo? culture))
        {
            parsed = decimal.TryParse(s, styles, culture, out value);
        }
        else
        {
            parsed = decimal.TryParse(NormalizeSeparators(s), styles, CultureInfo.InvariantCulture, out value);
        }

        if (parsed && negative)
        {
            value = -value;
        }

        return parsed;
    }

    private static string NormalizeSeparators(string s)
    {
        int lastDot = s.LastIndexOf('.');
        int lastComma = s.LastIndexOf(',');

        if (lastDot >= 0 && lastComma >= 0)
        {
            return lastComma > lastDot
                ? s.Replace(".", string.Empty).Replace(',', '.')
                : s.Replace(",", string.Empty);
        }

        if (lastComma >= 0)
        {
            return s.IndexOf(',') == lastComma ? s.Replace(',', '.') : s.Replace(",", string.Empty);
        }

        if (lastDot >= 0 && s.IndexOf('.') != lastDot)
        {
            return s.Replace(".", string.Empty);
        }

        return s;
    }

    public static bool TryParseDate(string text, string? format, out DateTime value)
    {
        if (!string.IsNullOrWhiteSpace(format))
        {
            string[] formats = format.Split('|', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
            return DateTime.TryParseExact(text, formats, Turkish, DateTimeStyles.AllowWhiteSpaces, out value)
                || DateTime.TryParseExact(text, formats, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out value);
        }

        string[] defaults =
        [
            "yyyy-MM-dd", "yyyy-MM-ddTHH:mm:ss", "yyyy-MM-dd HH:mm:ss", "yyyy-MM-ddTHH:mm:ss.FFFFFFF",
            "dd.MM.yyyy", "d.M.yyyy", "dd.MM.yyyy HH:mm", "dd.MM.yyyy HH:mm:ss", "dd/MM/yyyy", "d/M/yyyy", "yyyyMMdd"
        ];
        return DateTime.TryParseExact(text, defaults, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out value);
    }

    private static bool TryFromOaDate(double oa, object raw, out object? result, out string? error)
    {
        if (oa < MinOaDate || oa > MaxOaDate)
        {
            return Fail($"'{Describe(raw)}' geçerli bir Excel tarihi değil.", out result, out error);
        }

        error = null;
        result = DateTime.FromOADate(oa);
        return true;
    }

    private static bool TryGetCulture(string name, out CultureInfo? culture)
    {
        try
        {
            culture = name.Equals("invariant", StringComparison.OrdinalIgnoreCase)
                ? CultureInfo.InvariantCulture
                : CultureInfo.GetCultureInfo(name);
            return true;
        }
        catch (CultureNotFoundException)
        {
            culture = null;
            return false;
        }
    }

    private static string DefaultDateFormat(DateTime value)
        => value.TimeOfDay == TimeSpan.Zero ? "yyyy-MM-dd" : "yyyy-MM-dd HH:mm:ss";

    private static string Describe(object raw)
        => raw is IFormattable f ? f.ToString(null, CultureInfo.InvariantCulture) : raw.ToString() ?? string.Empty;

    private static bool Fail(string message, out object? result, out string? error)
    {
        result = null;
        error = message;
        return false;
    }
}
