using System.Collections.Concurrent;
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
/// gives async-flow-local overrides for a single call without racing other users of the library —
/// hold the returned scope inside one async flow only, since an <c>AsyncLocal</c> value flows down
/// into child work but is not reclaimed by a parent flow.
/// A missing satellite (or a host whose requested culture cannot be resolved) falls back to the
/// neutral 简体中文 text. A key missing from every table surfaces as the key itself rather than an
/// empty string, so the gap is visible instead of silent.
/// </remarks>
public static class ExcelStrings
{
    /// <summary>The language used before the caller changes anything.</summary>
    public const ExcelLanguage DefaultLanguage = ExcelLanguage.SimplifiedChinese;

    private static readonly ResourceManager Manager = new(typeof(ExcelStrings));
    private static readonly AsyncLocal<ExcelLanguage?> Scoped = new();
    private static readonly string[] CultureNames = { "zh-Hans", "zh-Hant", "en" };
    private static readonly CultureInfo?[] Cultures = new CultureInfo?[CultureNames.Length];
    private static readonly ConcurrentDictionary<(int Slot, string Key), string> Patterns = new();
    private static readonly Func<(int Slot, string Key), string> ResolvePattern = Resolve;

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

    private static int SlotOf(ExcelLanguage language)
    {
        int index = (int)language;
        return index >= 0 && index < CultureNames.Length ? index : 0;
    }

    internal static CultureInfo CultureOf(ExcelLanguage language) => CultureFor(SlotOf(language));

    /// <summary>
    /// The culture a language maps to. The importer aligns <see cref="Thread.CurrentUICulture"/> with it
    /// for the synchronous DataAnnotations call, so BCL-supplied attribute text can follow the switch too.
    /// </summary>
    internal static CultureInfo CultureFor(int slot)
    {
        var culture = Volatile.Read(ref Cultures[slot]);
        if (culture is null)
        {
            try
            {
                culture = new CultureInfo(CultureNames[slot]);
            }
            catch (CultureNotFoundException)
            {
                culture = CultureInfo.InvariantCulture;
            }

            Interlocked.CompareExchange(ref Cultures[slot], culture, null);
            culture = Volatile.Read(ref Cultures[slot]) ?? culture;
        }

        return culture;
    }

    internal static string Get(string key) => Pattern(SlotOf(Language), key);

    internal static string Get(string key, ExcelLanguage language) => Pattern(SlotOf(language), key);

    private static string Pattern(int slot, string key) => Patterns.GetOrAdd((slot, key), ResolvePattern);

    private static string Resolve((int Slot, string Key) tuple)
    {
        var text = Manager.GetString(tuple.Key, CultureFor(tuple.Slot));
        return string.IsNullOrEmpty(text) ? tuple.Key : text;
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
