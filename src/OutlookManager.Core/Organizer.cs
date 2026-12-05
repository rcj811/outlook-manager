namespace OutlookManager.Core;

/// <summary>Email / 網域比對。</summary>
public static class AddressMatcher
{
    /// <summary>
    /// 規則可以是完整 Email（大小寫不分）或網域（@example.com，含子網域）。
    /// </summary>
    public static bool Matches(string rule, string email)
    {
        if (string.IsNullOrWhiteSpace(rule) || string.IsNullOrWhiteSpace(email)) return false;
        rule = rule.Trim().ToLowerInvariant();
        email = email.Trim().ToLowerInvariant();
        if (rule.StartsWith('@'))
        {
            var at = email.LastIndexOf('@');
            if (at < 0) return false;
            var domain = email[(at + 1)..];
            var ruleDomain = rule[1..];
            return domain == ruleDomain || domain.EndsWith("." + ruleDomain, StringComparison.Ordinal);
        }
        return email == rule;
    }

    public static bool MatchesAny(IEnumerable<string> rules, string email) => rules.Any(r => Matches(r, email));

    /// <summary>從「王小明 &lt;a@b.com&gt;; c@d.com」這類字串中抓出所有 Email。</summary>
    public static IReadOnlyList<string> ExtractEmails(string text)
    {
        var result = new List<string>();
        if (string.IsNullOrEmpty(text)) return result;
        foreach (System.Text.RegularExpressions.Match m in
                 System.Text.RegularExpressions.Regex.Matches(text, @"[A-Za-z0-9._%+\-']+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}"))
        {
            var e = m.Value.Trim('.').ToLowerInvariant();
            if (!result.Contains(e)) result.Add(e);
        }
        return result;
    }

    /// <summary>規範化使用者輸入：去空白、轉小寫；網域自動補 @。不合格回傳 null。</summary>
    public static string? Normalize(string input)
    {
        if (string.IsNullOrWhiteSpace(input)) return null;
        var s = input.Trim().ToLowerInvariant();
        if (s.StartsWith('@'))
            return s.Length > 3 && s.Contains('.') && !s[1..].Contains('@') ? s : null;
        var emails = ExtractEmails(s);
        if (emails.Count == 1) return emails[0];
        // 只輸入網域（example.com）
        if (!s.Contains('@') && s.Contains('.') && !s.Contains(' ')) return "@" + s;
        return null;
    }
}

public sealed record OrganizeAction(MailItemInfo Mail, OrganizeFolder Target);

public sealed class OrganizeResult
{
    public List<OrganizeAction> Done { get; } = new();
    public List<(OrganizeAction Action, string Error)> Failed { get; } = new();

    public string Summary()
    {
        if (Done.Count == 0 && Failed.Count == 0) return "沒有需要整理的郵件";
        var parts = Done.GroupBy(a => a.Target.Name).Select(g => $"{g.Count()} 封到「{g.Key}」");
        var s = "已整理：" + string.Join("、", parts);
        if (Done.Count == 0) s = "整理失敗";
        if (Failed.Count > 0) s += $"（{Failed.Count} 封失敗）";
        return s;
    }
}

/// <summary>依整理規則把郵件搬到整理資料夾。</summary>
public sealed class Organizer
{
    private readonly IMailStore _store;
    private readonly OrganizeSettings _settings;
    private readonly ProcessedLog? _copyLog;

    public Organizer(IMailStore store, OrganizeSettings settings, ProcessedLog? copyLog = null)
    {
        _store = store;
        _settings = settings;
        _copyLog = copyLog;
    }

    /// <summary>判斷一封信應該去哪個自動整理資料夾（第一個符合者），沒有就回傳 null。</summary>
    public static OrganizeFolder? FindTarget(OrganizeSettings settings, MailItemInfo mail)
    {
        foreach (var f in settings.Folders)
        {
            if (f.Kind != OrganizeKind.Auto || f.Addresses.Count == 0) continue;
            if (mail.IsSent)
            {
                var recipients = AddressMatcher.ExtractEmails(mail.To + ";" + mail.Cc);
                if (recipients.Any(r => AddressMatcher.MatchesAny(f.Addresses, r))) return f;
            }
            else if (AddressMatcher.MatchesAny(f.Addresses, mail.SenderEmail))
            {
                return f;
            }
        }
        return null;
    }

    /// <summary>列出要整理的動作（不實際搬移）。</summary>
    public IReadOnlyList<OrganizeAction> Plan(DateTime? onlyAfter = null)
    {
        var actions = new List<OrganizeAction>();
        void Scan(string path, bool sent)
        {
            foreach (var m in _store.GetMails(path, _settings.ScanLimit))
            {
                if (onlyAfter.HasValue && m.Time < onlyAfter.Value) continue;
                m.IsSent = sent;
                var target = FindTarget(_settings, m);
                if (target == null) continue;
                if (_settings.Mode == OrganizeMode.Copy && _copyLog != null && _copyLog.Contains(m.EntryId)) continue;
                actions.Add(new OrganizeAction(m, target));
            }
        }
        Scan(_store.InboxPath, false);
        if (_settings.IncludeSent) Scan(_store.SentPath, true);
        return actions;
    }

    /// <summary>執行整理。onlyAfter：只看這個時間之後的信（新信輪詢用）。</summary>
    public OrganizeResult Run(DateTime? onlyAfter = null, IProgress<string>? progress = null)
    {
        var result = new OrganizeResult();
        var actions = Plan(onlyAfter);
        foreach (var name in actions.Select(a => a.Target.Name).Distinct())
            _store.EnsureOrganizeFolder(name);

        var i = 0;
        foreach (var a in actions)
        {
            i++;
            progress?.Report($"整理中 {i}/{actions.Count}：{a.Mail.Subject}");
            try
            {
                if (_settings.Mode == OrganizeMode.Copy)
                {
                    _store.CopyToOrganizeFolder(a.Mail, a.Target.Name);
                    _copyLog?.Add(a.Mail.EntryId);
                }
                else
                {
                    _store.MoveToOrganizeFolder(a.Mail, a.Target.Name);
                }
                result.Done.Add(a);
            }
            catch (Exception ex)
            {
                result.Failed.Add((a, ex.Message));
            }
        }
        _copyLog?.Save();
        return result;
    }
}

/// <summary>「複製」模式下記住已處理過的信，避免每次開啟都重複複製。</summary>
public sealed class ProcessedLog
{
    private readonly string _path;
    private readonly HashSet<string> _ids = new(StringComparer.Ordinal);

    public ProcessedLog(string path)
    {
        _path = path;
        try
        {
            if (File.Exists(path))
                foreach (var line in File.ReadAllLines(path))
                    if (!string.IsNullOrWhiteSpace(line)) _ids.Add(line.Trim());
        }
        catch { }
    }

    public bool Contains(string id) => _ids.Contains(id);
    public void Add(string id) => _ids.Add(id);

    public void Save()
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(_path)!);
            File.WriteAllLines(_path, _ids.TakeLast(50000));
        }
        catch { }
    }
}
