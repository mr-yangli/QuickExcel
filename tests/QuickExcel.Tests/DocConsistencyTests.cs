using System.Text;
using System.Text.RegularExpressions;

namespace QuickExcel.Tests;

/// <summary>
/// 发布元数据防漂移：props 的 &lt;Version&gt;、CHANGELOG 顶部小节、PackageReleaseNotes 三处必须指向同一版本。
/// 只校验顶部小节：旧版本条目是当时的历史快照，不参与对账。
/// </summary>
public class DocConsistencyTests
{
    private static readonly Regex PropsVersion = new(@"<Version>([0-9][0-9A-Za-z.\-]*)</Version>", RegexOptions.Compiled);
    private static readonly Regex ChangelogTop = new(@"^##\s+([0-9][0-9A-Za-z.\-]*)", RegexOptions.Compiled | RegexOptions.Multiline);
    private static readonly Regex ReleaseNotes = new(@"<PackageReleaseNotes>(.*?)</PackageReleaseNotes>", RegexOptions.Compiled | RegexOptions.Singleline);

    [Fact]
    public void package_metadata_matches_changelog()
    {
        string root = FindRepoRoot();
        string props = ReadDoc(root, "Directory.Build.props");
        string changelog = ReadDoc(root, "CHANGELOG.md");

        string current = Single(PropsVersion, props, "Directory.Build.props", "<Version>x.y.z</Version>").Groups[1].Value;

        MatchCollection sections = ChangelogTop.Matches(changelog);
        Assert.True(sections.Count > 0, "CHANGELOG 没有任何版本小节");
        Assert.Equal(current, sections[0].Groups[1].Value);
        // 同一版本号在两个小节里出现，是复制 CHANGELOG 而未改标题的典型后果
        int duplicates = 0;
        foreach (Match section in sections)
        {
            if (section.Groups[1].Value == current)
            {
                duplicates++;
            }
        }

        Assert.Equal(1, duplicates);

        string text = Single(ReleaseNotes, props, "Directory.Build.props", "<PackageReleaseNotes>").Groups[1].Value.Trim();
        Assert.True(text.Length >= 80, $"包内发布说明过短（{text.Length} 字），等于没写");
        Assert.Contains(current, text);
        Assert.Contains("CHANGELOG.md", text);
    }

    /// <summary>
    /// 取唯一匹配：出现两次以上就失败。只查第一处的话，文件里另留一处旧数字照样能过。
    /// </summary>
    private static Match Single(Regex regex, string text, string doc, string what)
    {
        MatchCollection all = regex.Matches(text);
        Assert.True(all.Count == 1, $"{doc} 里「{what}」应恰好出现一次，实际 {all.Count} 次");
        return all[0];
    }

    private static string FindRepoRoot()
    {
        DirectoryInfo? dir = new(AppContext.BaseDirectory);
        while (dir is not null && !File.Exists(Path.Combine(dir.FullName, "QuickExcel.slnx")))
        {
            dir = dir.Parent;
        }

        Assert.True(dir is not null, "未找到仓库根（QuickExcel.slnx）");
        return dir!.FullName;
    }

    private static string ReadDoc(string root, string relative)
    {
        string path = Path.Combine(root, relative.Replace('/', Path.DirectorySeparatorChar));
        Assert.True(File.Exists(path), $"文档不存在：{relative}");
        return File.ReadAllText(path, Encoding.UTF8);
    }
}
