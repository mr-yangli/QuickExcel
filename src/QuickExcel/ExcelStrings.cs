using System.Globalization;
using System.Resources;
using System.Threading;

namespace QuickExcel;

/// <summary>Languages QuickExcel can use for its own messages. Simplified Chinese is the default.</summary>
public enum ExcelLanguage
{
    /// <summary>简体中文（默认）。</summary>
    SimplifiedChinese = 0,

    /// <summary>繁體中文。</summary>
    TraditionalChinese = 1,

    /// <summary>English.</summary>
    English = 2
}

/// <summary>
/// The message layer. QuickExcel never hardcodes a user-facing string in code: exceptions, located
/// import errors and DataAnnotations display names all come from here, so one switch translates the
/// whole library. Simplified Chinese is the neutral (source) set; English and Traditional Chinese
/// are satellites.
/// </summary>
/// <remarks>
/// <see cref="Language"/> is process-wide by design (set once at startup); <see cref="UseLanguage"/>
/// gives async-flow-local overrides for a single call without racing other users of the library.
/// Unknown or missing resource keys fall back to the neutral Chinese text, never to a raw key.
/// </remarks>
public static class ExcelStrings
{
    /// <summary>The language used before the caller changes anything.</summary>
    public const ExcelLanguage DefaultLanguage = ExcelLanguage.SimplifiedChinese;

    private static readonly ResourceManager Manager = new(typeof(ExcelStrings));
    private static readonly AsyncLocal<ExcelLanguage?> Scoped = new();
    private static readonly CultureInfo[] Cultures =
    {
        new CultureInfo("zh-Hans"),
        new CultureInfo("zh-Hant"),
        new CultureInfo("en")
    };

    private static int _default = (int)DefaultLanguage;

    /// <summary>The active language: an async-flow override first, then the process default.</summary>
    public static ExcelLanguage Language
    {
        get => Scoped.Value ?? (ExcelLanguage)Volatile.Read(ref _default);
        set => Volatile.Write(ref _default, (int)value);
    }

    /// <summary>Back to the default (简体中文).</summary>
    public static void Reset() => Language = DefaultLanguage;

    /// <summary>Override the language for the current async flow until the returned scope is disposed.</summary>
    public static IDisposable UseLanguage(ExcelLanguage language) => new Scope(language);

    /// <summary>Names for the language picker, each in its own language.</summary>
    public static string DisplayName(ExcelLanguage language) => language switch
    {
        ExcelLanguage.TraditionalChinese => "繁體中文",
        ExcelLanguage.English => "English",
        _ => "简体中文"
    };

    /// <summary>All selectable languages; an explicit list, not runtime resource discovery.</summary>
    public static IReadOnlyList<ExcelLanguage> Available { get; } = new[]
    {
        ExcelLanguage.SimplifiedChinese,
        ExcelLanguage.TraditionalChinese,
        ExcelLanguage.English
    };

    private static CultureInfo CultureFor(ExcelLanguage language)
    {
        int index = (int)language;
        return Cultures[index >= 0 && index < Cultures.Length ? index : 0];
    }

    internal static string Get(string key) => Get(key, CultureFor(Language));

    internal static string Get(string key, ExcelLanguage language) => Get(key, CultureFor(language));

    private static string Get(string key, CultureInfo culture)
    {
        var text = Manager.GetString(key, culture);
        return string.IsNullOrEmpty(text) ? key : text;
    }

    internal static string Format(string key, params object?[] args) =>
        string.Format(CultureInfo.InvariantCulture, Get(key), args);

    internal static string Format(ExcelLanguage language, string key, params object?[] args) =>
        string.Format(CultureInfo.InvariantCulture, Get(key, language), args);

    private sealed class Scope : IDisposable
    {
        private readonly ExcelLanguage? _previous;

        public Scope(ExcelLanguage language)
        {
            _previous = Scoped.Value;
            Scoped.Value = language;
        }

        public void Dispose() => Scoped.Value = _previous;
    }
}
