namespace QuickExcel;

/// <summary>
/// Controls <see cref="Excel.SaveAsByTemplate(string, string, object, TemplateOptions?)"/> rendering.
/// </summary>
public sealed class TemplateOptions
{
    /// <summary>Sheet inside the template to render. Null = first sheet.</summary>
    public string? SheetName { get; set; }

    /// <summary>
    /// Format used when a DateTime value replaces a placeholder as text. Default "yyyy-MM-dd HH:mm:ss".
    /// Set to "serial" to write the OADate number instead and keep the template cell's date style.
    /// </summary>
    public string DateTimeFormat { get; set; } = "yyyy-MM-dd HH:mm:ss";

    /// <summary>Format used for DateOnly values rendered as text. Default "yyyy-MM-dd".</summary>
    public string DateOnlyFormat { get; set; } = "yyyy-MM-dd";

    /// <summary>
    /// Column letters (e.g. <c>new[] { "A" }</c>) to vertically merge across the generated rows of
    /// each expanded collection block. The block's first generated row keeps its value; the
    /// remaining rows in that column are emitted blank (style preserved) and covered by a
    /// <c>mergeCell</c> range. Single-row expansions and non-collection rows are unaffected.
    /// </summary>
    public string[] MergeColumns { get; set; } = Array.Empty<string>();

    public TemplateOptions() { }

    public TemplateOptions Clone()
    {
        var copy = (TemplateOptions)MemberwiseClone();
        copy.MergeColumns = MergeColumns is null
            ? Array.Empty<string>()
            : (string[])MergeColumns.Clone();
        return copy;
    }
}
