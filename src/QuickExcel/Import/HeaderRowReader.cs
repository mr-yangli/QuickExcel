using QuickExcel.Internal.OpenXml;

namespace QuickExcel.Import;

/// <summary>
/// Shared header-row positioning for import and query paths. A negative index means
/// "first non-empty row"; otherwise the reader advances to the requested zero-based row.
/// </summary>
internal static class HeaderRowReader
{
    public static bool Read(WorksheetReader reader, int headerRowIndex)
    {
        if (headerRowIndex < 0)
        {
            while (reader.Read())
            {
                if (reader.HasAny)
                    return true;
            }

            return false;
        }

        long targetRow = (long)headerRowIndex + 1;
        if (!reader.Read())
            return false;

        while (reader.RowNumber < targetRow && reader.Read())
        {
        }

        return reader.RowNumber >= targetRow;
    }

    public static async ValueTask<bool> ReadAsync(WorksheetReader reader, int headerRowIndex, CancellationToken ct)
    {
        if (headerRowIndex < 0)
        {
            while (await reader.ReadAsync(ct).ConfigureAwait(false))
            {
                if (reader.HasAny)
                    return true;
            }

            return false;
        }

        long targetRow = (long)headerRowIndex + 1;
        if (!await reader.ReadAsync(ct).ConfigureAwait(false))
            return false;

        while (reader.RowNumber < targetRow && await reader.ReadAsync(ct).ConfigureAwait(false))
        {
        }

        return reader.RowNumber >= targetRow;
    }
}
