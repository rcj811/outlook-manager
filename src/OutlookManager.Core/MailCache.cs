namespace OutlookManager.Core;

/// <summary>
/// 往來紀錄用的郵件快取：收件匣（含所有子資料夾，例如重要／追蹤／已結案）＋寄件備份。
/// 只存摘要，第一次載入後重複使用，按「重新整理」才重抓。
/// </summary>
public sealed class MailCache
{
    private readonly IMailStore _store;
    private List<MailItemInfo>? _all;

    public MailCache(IMailStore store) => _store = store;

    public int LimitPerFolder { get; set; } = 3000;
    public DateTime? LoadedAt { get; private set; }

    public IReadOnlyList<MailItemInfo> All => _all ??= Load(null);

    public void Invalidate() => _all = null;

    public IReadOnlyList<MailItemInfo> Reload(IProgress<string>? progress = null)
    {
        _all = Load(progress);
        return _all;
    }

    private List<MailItemInfo> Load(IProgress<string>? progress)
    {
        var result = new List<MailItemInfo>();
        foreach (var path in FoldersToScan())
        {
            progress?.Report("讀取 " + path);
            try
            {
                var sent = string.Equals(path, _store.SentPath, StringComparison.OrdinalIgnoreCase);
                foreach (var m in _store.GetMails(path, LimitPerFolder))
                {
                    if (sent) m.IsSent = true;
                    result.Add(m);
                }
            }
            catch { /* 單一資料夾讀不到就略過 */ }
        }
        LoadedAt = DateTime.Now;
        return result;
    }

    /// <summary>收件匣與其所有子資料夾、寄件備份。</summary>
    public IReadOnlyList<string> FoldersToScan()
    {
        var list = new List<string> { _store.InboxPath };
        void Walk(FolderInfo f) { foreach (var c in f.Children) { list.Add(c.Path); Walk(c); } }
        var inbox = Find(_store.GetFolderTree(), _store.InboxPath);
        if (inbox != null) Walk(inbox);
        list.Add(_store.SentPath);
        return list.Distinct(StringComparer.OrdinalIgnoreCase).ToList();
    }

    public static FolderInfo? Find(IEnumerable<FolderInfo> nodes, string path)
    {
        foreach (var n in nodes)
        {
            if (string.Equals(n.Path, path, StringComparison.OrdinalIgnoreCase)) return n;
            var c = Find(n.Children, path);
            if (c != null) return c;
        }
        return null;
    }

    /// <summary>某聯絡人最近幾封往來（聯絡人畫面右側使用）。</summary>
    public IReadOnlyList<MailItemInfo> Recent(ContactInfo contact, int count) =>
        TimelineBuilder.Filter(All, Correspondent.FromContact(contact), new TimelineFilter()).Take(count).ToList();
}
