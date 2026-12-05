using System.Globalization;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookManager.Core;

/// <summary>往來對象：一個人（多個 Email）或整個網域。</summary>
public sealed class Correspondent
{
    public string DisplayName { get; set; } = "";
    /// <summary>Email 或 @網域 規則。</summary>
    public List<string> Addresses { get; set; } = new();
    /// <summary>寄出信件只有顯示名稱時，用這些名稱比對收件者。</summary>
    public List<string> Names { get; set; } = new();

    public static Correspondent FromContact(ContactInfo c) => new()
    {
        DisplayName = c.DisplayName,
        Addresses = c.Emails.Select(e => e.ToLowerInvariant()).ToList(),
        Names = string.IsNullOrWhiteSpace(c.FullName) ? new() : new() { c.FullName },
    };

    /// <summary>整家公司（依 Email 網域）。</summary>
    public static Correspondent FromDomain(string email, string company)
    {
        var at = email.LastIndexOf('@');
        var domain = at >= 0 ? email[at..].ToLowerInvariant() : "@" + email.ToLowerInvariant();
        return new Correspondent
        {
            DisplayName = string.IsNullOrWhiteSpace(company) ? domain : $"{company}（{domain}）",
            Addresses = new() { domain },
        };
    }

    public bool IsMatch(MailItemInfo m)
    {
        if (!m.IsSent) return AddressMatcher.MatchesAny(Addresses, m.SenderEmail);
        var text = m.To + ";" + m.Cc;
        if (AddressMatcher.ExtractEmails(text).Any(e => AddressMatcher.MatchesAny(Addresses, e))) return true;
        // 收件者欄位常常只有顯示名稱
        var parts = text.Split(new[] { ';', ',' }, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
                        .Select(p => p.Trim('\'', '"', ' '));
        return parts.Any(p => Names.Any(n => n.Length > 0 && string.Equals(p, n, StringComparison.OrdinalIgnoreCase)));
    }
}

public sealed class TimelineEntry
{
    /// <summary>單封信時只有一封；對話串時依時間舊到新排列。</summary>
    public List<MailItemInfo> Mails { get; } = new();
    public bool IsThread => Mails.Count > 1;
    public MailItemInfo Latest => Mails[^1];
    public string ThreadSubject { get; set; } = "";
    public DateTime Time => Latest.Time;
}

public sealed class TimelineMonth
{
    public int Year { get; set; }
    public int Month { get; set; }
    public string Title => $"{Year} 年 {Month} 月";
    public List<TimelineEntry> Entries { get; } = new();
}

public sealed class TimelineStats
{
    public int Received { get; set; }
    public int Sent { get; set; }
    public DateTime? First { get; set; }
    public DateTime? Last { get; set; }
}

public sealed class TimelineFilter
{
    public DateTime? From { get; set; }
    public bool OnlyImportant { get; set; }
    public bool OnlyAttachments { get; set; }
    public bool GroupThreads { get; set; } = true;
}

public static class TimelineBuilder
{
    private static readonly Regex PrefixRegex = new(
        @"^\s*((re|fw|fwd|aw|wg|sv|vs|tr|回覆|回复|答覆|答复|轉寄|转发|轉送|转送|轉發)\s*(\[\d+\]|\(\d+\))?\s*[:：]\s*)+",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    /// <summary>去掉 RE: / FW: / 回覆： 等前綴，作為對話串的比對鍵。</summary>
    public static string NormalizeSubject(string subject)
    {
        if (string.IsNullOrWhiteSpace(subject)) return "";
        var s = PrefixRegex.Replace(subject, "");
        s = Regex.Replace(s, @"\s+", " ").Trim();
        return s;
    }

    public static IReadOnlyList<MailItemInfo> Filter(IEnumerable<MailItemInfo> mails, Correspondent who, TimelineFilter filter)
    {
        // 同一封信可能被複製到整理資料夾，依 EntryId + 時間 + 主旨去重
        return mails
            .Where(who.IsMatch)
            .Where(m => !filter.From.HasValue || m.Time >= filter.From.Value)
            .Where(m => !filter.OnlyImportant || m.Importance == 2)
            .Where(m => !filter.OnlyAttachments || m.HasAttachments)
            .GroupBy(m => (m.Time, m.Subject, m.IsSent))
            .Select(g => g.First())
            .OrderByDescending(m => m.Time)
            .ToList();
    }

    public static TimelineStats Stats(IEnumerable<MailItemInfo> mails)
    {
        var list = mails.ToList();
        return new TimelineStats
        {
            Received = list.Count(m => !m.IsSent),
            Sent = list.Count(m => m.IsSent),
            First = list.Count == 0 ? null : list.Min(m => m.Time),
            Last = list.Count == 0 ? null : list.Max(m => m.Time),
        };
    }

    /// <summary>依月份分組（新到舊），可把同主旨的信串成一串。</summary>
    public static IReadOnlyList<TimelineMonth> Build(IEnumerable<MailItemInfo> mails, bool groupThreads)
    {
        var entries = new List<TimelineEntry>();
        var list = mails.OrderBy(m => m.Time).ToList();
        if (groupThreads)
        {
            foreach (var g in list.GroupBy(m => NormalizeSubject(m.Subject).ToLowerInvariant()))
            {
                if (string.IsNullOrEmpty(g.Key))
                {
                    foreach (var m in g) { var e = new TimelineEntry { ThreadSubject = m.Subject }; e.Mails.Add(m); entries.Add(e); }
                    continue;
                }
                var entry = new TimelineEntry { ThreadSubject = NormalizeSubject(g.First().Subject) };
                entry.Mails.AddRange(g.OrderBy(m => m.Time));
                entries.Add(entry);
            }
        }
        else
        {
            foreach (var m in list) { var e = new TimelineEntry { ThreadSubject = m.Subject }; e.Mails.Add(m); entries.Add(e); }
        }

        return entries
            .OrderByDescending(e => e.Time)
            .GroupBy(e => (e.Time.Year, e.Time.Month))
            .Select(g =>
            {
                var month = new TimelineMonth { Year = g.Key.Year, Month = g.Key.Month };
                month.Entries.AddRange(g);
                return month;
            })
            .ToList();
    }
}

public static class TimelineExporter
{
    /// <summary>CSV（UTF-8 含 BOM，Excel 可直接開啟中文）。</summary>
    public static string ToCsv(IEnumerable<MailItemInfo> mails)
    {
        var sb = new StringBuilder();
        sb.AppendLine("日期,時間,方向,寄件者,收件者,主旨,重要性,附件,資料夾");
        foreach (var m in mails.OrderBy(m => m.Time))
        {
            sb.AppendLine(string.Join(",",
                m.Time.ToString("yyyy/MM/dd", CultureInfo.InvariantCulture),
                m.Time.ToString("HH:mm", CultureInfo.InvariantCulture),
                m.IsSent ? "寄出" : "收到",
                Csv(m.IsSent ? "我" : $"{m.SenderName} <{m.SenderEmail}>"),
                Csv(m.IsSent ? m.To : "我"),
                Csv(m.Subject),
                m.Importance == 2 ? "高" : m.Importance == 0 ? "低" : "一般",
                m.HasAttachments ? "有" : "",
                Csv(m.FolderName)));
        }
        return sb.ToString();
    }

    public static void SaveCsv(IEnumerable<MailItemInfo> mails, string path) =>
        File.WriteAllText(path, ToCsv(mails), new UTF8Encoding(true));

    private static string Csv(string s)
    {
        s ??= "";
        // 避免 Excel 公式注入
        if (s.Length > 0 && "=+-@".Contains(s[0])) s = "'" + s;
        return s.IndexOfAny(new[] { ',', '"', '\n', '\r' }) >= 0 ? "\"" + s.Replace("\"", "\"\"") + "\"" : s;
    }

    /// <summary>列印用 HTML（可用「Microsoft Print to PDF」存成 PDF）。</summary>
    public static string ToHtml(string title, TimelineStats stats, IReadOnlyList<TimelineMonth> months)
    {
        var sb = new StringBuilder();
        sb.Append("<!doctype html><html><head><meta charset=\"utf-8\"><title>").Append(WebUtility.HtmlEncode(title)).Append("</title>");
        sb.Append("<style>body{font-family:'Microsoft JhengHei',sans-serif;font-size:11pt;color:#1F2430;margin:24px}")
          .Append("h1{font-size:18pt;margin:0 0 6px}.s{color:#4A5262;margin-bottom:16px}h2{font-size:13pt;margin:18px 0 6px;border-bottom:1px solid #ccc}")
          .Append("table{border-collapse:collapse;width:100%}td{padding:4px 6px;border-bottom:1px solid #eee;vertical-align:top}")
          .Append(".in{color:#1F5FBF;font-weight:bold}.out{color:#9A4A04;font-weight:bold}.t{color:#4A5262;font-size:9pt}</style></head><body>");
        sb.Append("<h1>").Append(WebUtility.HtmlEncode(title)).Append("</h1>");
        sb.Append("<div class=\"s\">收到 ").Append(stats.Received).Append(" 封　寄出 ").Append(stats.Sent).Append(" 封");
        if (stats.First.HasValue) sb.Append("　期間 ").Append(stats.First.Value.ToString("yyyy/MM/dd")).Append(" ～ ").Append(stats.Last!.Value.ToString("yyyy/MM/dd"));
        sb.Append("</div>");
        foreach (var month in months)
        {
            sb.Append("<h2>").Append(month.Title).Append("</h2><table>");
            foreach (var e in month.Entries)
            {
                if (e.IsThread)
                    sb.Append("<tr><td colspan=\"3\"><b>對話串：").Append(WebUtility.HtmlEncode(e.ThreadSubject)).Append("（").Append(e.Mails.Count).Append(" 封）</b></td></tr>");
                foreach (var m in e.Mails)
                {
                    sb.Append("<tr><td style=\"width:110px\" class=\"t\">").Append(m.Time.ToString("MM/dd HH:mm")).Append("</td>")
                      .Append("<td style=\"width:40px\" class=\"").Append(m.IsSent ? "out\">寄" : "in\">收").Append("</td><td>")
                      .Append(WebUtility.HtmlEncode(m.Subject));
                    if (m.Importance == 2) sb.Append("　<span style=\"color:#B42318\">［重要］</span>");
                    if (m.HasAttachments) sb.Append("　<span class=\"t\">［附件］</span>");
                    sb.Append("</td></tr>");
                }
            }
            sb.Append("</table>");
        }
        sb.Append("</body></html>");
        return sb.ToString();
    }
}
