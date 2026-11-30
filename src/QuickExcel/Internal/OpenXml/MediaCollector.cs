namespace QuickExcel.Internal.OpenXml;

/// <summary>One embedded image part after de-duplication.</summary>
internal sealed record MediaPart(string PartName, string Extension, string ContentType, byte[] Data, int ContentId);

/// <summary>
/// Accumulates images referenced by worksheets, de-duplicating identical bytes so a logo reused on
/// every row is stored once. Thread-unsafe by design: export is single-writer.
/// </summary>
internal sealed class MediaCollector
{
    private readonly Dictionary<int, List<(MediaPart Part, byte[] Bytes)>> _byContentHash = new();
    private readonly List<MediaPart> _parts = new();
    private int _nextId;

    /// <param name="startId">First media index to name; template rendering passes existing-count+1.</param>
    public MediaCollector(int startId = 1) => _nextId = startId;

    public IReadOnlyList<MediaPart> Parts => _parts;

    /// <summary>Returns the (possibly shared) media part for an image, creating it on first sight.</summary>
    public MediaPart Add(in ExcelImage image)
    {
        int hash = image.ContentHash;
        if (_byContentHash.TryGetValue(hash, out var bucket))
        {
            // Compare against the stored bytes directly: copying the image up front would make
            // every deduplicated hit (e.g. a logo on every row) allocate the full image bytes.
            foreach (var (part, bytes) in bucket)
                if (bytes.AsSpan().SequenceEqual(image.Data.Span))
                    return part;
        }
        else
        {
            bucket = new List<(MediaPart, byte[])>();
            _byContentHash[hash] = bucket;
        }

        int id = _nextId++;
        var ext = image.Extension;
        var partName = $"xl/media/image{id}.{ext}";
        var media = new MediaPart(partName, ext, image.ContentType, image.Data.ToArray(), hash);
        _parts.Add(media);
        bucket.Add((media, media.Data));
        return media;
    }

    private int _flushed;

    /// <summary>
    /// 取出尚未写入 zip 的媒体部件（按 Add 顺序）。写入方在每个工作表条目关闭后调用，
    /// 让媒体字节逐 sheet 落盘，而非累积到包收尾一次性写出。
    /// Data 仍由去重表持有（后续相同图片按内容去重需要比对字节）。
    /// </summary>
    public IReadOnlyList<MediaPart> TakeUnwritten()
    {
        if (_flushed >= _parts.Count)
        {
            return Array.Empty<MediaPart>();
        }

        var pending = _parts.GetRange(_flushed, _parts.Count - _flushed);
        _flushed = _parts.Count;
        return pending;
    }
}
