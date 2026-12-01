using System.Collections.Concurrent;
using System.Text;

namespace QuickExcel.Internal.OpenXml;

/// <summary>Low-level helpers for hand-built OOXML: escaping and column-letter caching.</summary>
internal static class XmlUtility
{
    // net462 没有 SearchValues<T>：脏字符全是 ASCII，用 128 长度的布尔查表等价替代。
    private static readonly bool[] TextDirtyChars = BuildDirtyChars(includeQuote: false);
    private static readonly bool[] AttributeDirtyChars = BuildDirtyChars(includeQuote: true);

    private static bool[] BuildDirtyChars(bool includeQuote)
    {
        var flags = new bool[0x80];
        flags['&'] = flags['<'] = flags['>'] = true;
        if (includeQuote) flags['"'] = true;
        for (int c = 0x00; c <= 0x08; c++) flags[c] = true;
        flags[0x0B] = flags[0x0C] = true;
        for (int c = 0x0E; c <= 0x1F; c++) flags[c] = true;
        return flags;
    }

    private static bool ContainsDirty(string? text, bool[] flags)
    {
        if (text is null) return false;
        foreach (char c in text)
            if (c < flags.Length && flags[c]) return true;
        return false;
    }

    /// <summary>Escapes text content for an XML element (does not touch quotes since element text
    /// needs none). Attribute values must go through <see cref="EscapeAttribute"/> instead.</summary>
    public static string Escape(string? text)
    {
        // 不用 string.IsNullOrEmpty：net462 的 BCL 没有 [NotNullWhen(false)] 注解，编译器无法收窄
        if (text is null || text.Length == 0) return string.Empty;
        if (!ContainsDirty(text, TextDirtyChars)) return text;

        var sb = new StringBuilder(text.Length + 8);
        foreach (char c in text)
        {
            switch (c)
            {
                case '&': sb.Append("&amp;"); break;
                case '<': sb.Append("&lt;"); break;
                case '>': sb.Append("&gt;"); break;
                default:
                    // Control chars are illegal in XML 1.0; drop them to keep the package valid.
                    if (c < 0x20 && c != '\t' && c != '\n' && c != '\r') break;
                    sb.Append(c);
                    break;
            }
        }
        return sb.ToString();
    }

    /// <summary>Escapes text for a double-quoted XML attribute value: element escaping plus
    /// &amp;quot; on <c>"</c>. <see cref="Escape"/> leaves quotes alone and therefore breaks
    /// <c>&lt;sheet name="…"/&gt;</c> when a sheet name carries one.</summary>
    public static string EscapeAttribute(string? text)
    {
        // 不用 string.IsNullOrEmpty：net462 的 BCL 没有 [NotNullWhen(false)] 注解，编译器无法收窄
        if (text is null || text.Length == 0) return string.Empty;
        if (!ContainsDirty(text, AttributeDirtyChars)) return text;

        var sb = new StringBuilder(text.Length + 8);
        foreach (char c in text)
        {
            switch (c)
            {
                case '&': sb.Append("&amp;"); break;
                case '<': sb.Append("&lt;"); break;
                case '>': sb.Append("&gt;"); break;
                case '"': sb.Append("&quot;"); break;
                default:
                    if (c < 0x20 && c != '\t' && c != '\n' && c != '\r') break;
                    sb.Append(c);
                    break;
            }
        }
        return sb.ToString();
    }

    private static readonly ConcurrentDictionary<int, string> ColumnCache = new();

    /// <summary>Cached zero-based column index -&gt; A1 letters.</summary>
    public static string ColumnLetter(int index) =>
        ColumnCache.GetOrAdd(index, CellReference.GetColumnName);
}
