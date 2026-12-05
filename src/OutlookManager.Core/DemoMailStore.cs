namespace OutlookManager.Core;

/// <summary>
/// 示範資料（沒有安裝傳統版 Outlook 時，可以先看畫面與操作；單元測試也使用它）。
/// 所有資料都存在記憶體，關閉程式就消失。
/// </summary>
public sealed class DemoMailStore : IMailStore
{
    private const string Root = @"\\示範資料.pst";
    private readonly List<MailItemInfo> _mails = new();
    private readonly Dictionary<string, MailDetail> _details = new();
    private readonly List<ContactInfo> _contacts = new();
    private readonly List<string> _folders = new();
    private int _nextId = 1;

    public DemoMailStore(DateTime? now = null, bool withSampleData = true)
    {
        _folders.Add(InboxPath);
        _folders.Add(SentPath);
        _folders.Add(Root + @"\草稿");
        _folders.Add(Root + @"\刪除的郵件");
        if (withSampleData) Seed(now ?? DateTime.Now);
    }

    public string Description => "示範模式（未連線 Outlook，資料不會儲存）";
    public string InboxPath => Root + @"\收件匣";
    public string SentPath => Root + @"\寄件備份";
    public List<OutgoingMail> SentMails { get; } = new();

    public MailItemInfo AddMail(string folderPath, string senderName, string senderEmail, string subject, DateTime time,
        bool sent = false, string to = "", int importance = 1, bool unread = false, bool attach = false, string body = "")
    {
        var m = new MailItemInfo
        {
            EntryId = "E" + (_nextId++).ToString("D6"),
            StoreId = "DEMO",
            FolderPath = folderPath,
            FolderName = folderPath[(folderPath.LastIndexOf('\\') + 1)..],
            SenderName = senderName,
            SenderEmail = senderEmail,
            Subject = subject,
            Time = time,
            IsSent = sent,
            To = sent ? to : (string.IsNullOrEmpty(to) ? "我 <me@example-corp.com.tw>" : to),
            Importance = importance,
            UnRead = unread,
            HasAttachments = attach,
        };
        _mails.Add(m);
        var text = string.IsNullOrEmpty(body) ? $"{(sent ? "您好" : "您好")}：\r\n\r\n這是示範郵件「{subject}」的內文。\r\n\r\n{senderName} 敬上" : body;
        _details[m.EntryId] = new MailDetail
        {
            Info = m,
            TextBody = text,
            Attachments = attach ? new() { new AttachmentInfo(1, "附件.xlsx", 48 * 1024) } : new(),
        };
        return m;
    }

    public ContactInfo AddContact(string name, string company, string email, params string[] categories)
    {
        var c = new ContactInfo
        {
            EntryId = "C" + (_nextId++).ToString("D6"),
            FullName = name,
            CompanyName = company,
            Emails = { email },
            BusinessPhone = "02-1234-5678",
            Categories = categories.ToList(),
        };
        _contacts.Add(c);
        return c;
    }

    private void Seed(DateTime now)
    {
        var inbox = InboxPath; var sent = SentPath;
        AddContact("陳經理", "範例貿易股份有限公司", "chen@example.com.tw", "客戶");
        AddContact("王小明", "範例科技有限公司", "wang@example-tech.com.tw", "客戶");
        AddContact("吳協理", "範例工業股份有限公司", "wu@example-ind.com.tw", "客戶");
        AddContact("林小姐", "範例材料行", "lin@example-supply.com.tw", "廠商");
        AddContact("黃先生", "範例物流股份有限公司", "huang@example-logi.com.tw", "廠商");
        AddContact("張副理", "本公司", "chang@example-corp.com.tw", "公司內部");
        AddContact("會計部", "本公司", "acct@example-corp.com.tw", "公司內部");

        AddMail(inbox, "陳經理", "chen@example.com.tw", "【急】12 月訂單交期確認", now.AddHours(-1), importance: 2, unread: true, attach: true);
        AddMail(inbox, "林小姐", "lin@example-supply.com.tw", "報價單修改版本（第二版）", now.AddHours(-3), attach: true);
        AddMail(inbox, "王小明", "wang@example-tech.com.tw", "RE: 樣品寄送地址", now.AddHours(-4), unread: true);
        AddMail(inbox, "會計部", "acct@example-corp.com.tw", "11 月份請款單彙整", now.AddDays(-1));
        AddMail(inbox, "張副理", "chang@example-corp.com.tw", "合約用印流程", now.AddDays(-1).AddHours(-2), importance: 2);
        AddMail(inbox, "黃先生", "huang@example-logi.com.tw", "出貨單與發票掃描檔", now.AddDays(-2), attach: true);
        AddMail(inbox, "系統通知", "noreply@example.com", "每週備份完成通知", now.AddDays(-4));
        AddMail(inbox, "陳經理", "chen@example.com.tw", "11 月對帳單", now.AddDays(-4).AddHours(-1));
        AddMail(sent, "我", "me@example-corp.com.tw", "RE: 11 月對帳單", now.AddDays(-3), sent: true, to: "陳經理");
        AddMail(inbox, "陳經理", "chen@example.com.tw", "RE: RE: 11 月對帳單", now.AddDays(-2).AddHours(-5));
        AddMail(sent, "我", "me@example-corp.com.tw", "報價單與型錄", now.AddDays(-15), sent: true, to: "chen@example.com.tw", attach: true);
        AddMail(inbox, "陳經理", "chen@example.com.tw", "詢價：明年度合作方案", now.AddDays(-17));
        AddMail(sent, "我", "me@example-corp.com.tw", "RE: 樣品寄送地址", now.AddDays(-1).AddHours(-6), sent: true, to: "王小明");
    }

    public IReadOnlyList<FolderInfo> GetFolderTree()
    {
        FolderInfo Make(string path) => new()
        {
            Name = path[(path.LastIndexOf('\\') + 1)..],
            Path = path,
            ItemCount = _mails.Count(m => m.FolderPath == path),
            UnreadCount = _mails.Count(m => m.FolderPath == path && m.UnRead),
        };
        var root = new FolderInfo { Name = "示範資料.pst", Path = Root };
        foreach (var f in _folders.Where(f => f.Count(c => c == '\\') == 3))
        {
            var node = Make(f);
            node.Children.AddRange(_folders.Where(c => c.StartsWith(f + "\\")).Select(Make));
            root.Children.Add(node);
        }
        return new[] { root };
    }

    public IReadOnlyList<MailItemInfo> GetMails(string folderPath, int max) =>
        _mails.Where(m => string.Equals(m.FolderPath, folderPath, StringComparison.OrdinalIgnoreCase))
              .OrderByDescending(m => m.Time).Take(max)
              .Select(Clone).ToList();

    private static MailItemInfo Clone(MailItemInfo m) => m.Clone();

    private MailItemInfo Find(MailItemInfo m) =>
        _mails.FirstOrDefault(x => x.EntryId == m.EntryId) ?? throw new InvalidOperationException("找不到這封郵件（可能已被移動或刪除）");

    public MailDetail GetMailDetail(MailItemInfo mail)
    {
        var d = _details[Find(mail).EntryId];
        return new MailDetail { Info = Clone(Find(mail)), TextBody = d.TextBody, HtmlBody = d.HtmlBody, Attachments = d.Attachments };
    }

    public string EnsureOrganizeFolder(string name)
    {
        var path = InboxPath + "\\" + name;
        if (!_folders.Contains(path)) _folders.Add(path);
        return path;
    }

    public void MoveToOrganizeFolder(MailItemInfo mail, string folderName)
    {
        var m = Find(mail);
        m.FolderPath = EnsureOrganizeFolder(folderName);
        m.FolderName = folderName;
    }

    public void CopyToOrganizeFolder(MailItemInfo mail, string folderName)
    {
        var m = Find(mail);
        var copy = AddMail(EnsureOrganizeFolder(folderName), m.SenderName, m.SenderEmail, m.Subject, m.Time, m.IsSent, m.To, m.Importance, m.UnRead, m.HasAttachments);
        copy.Cc = m.Cc;
    }

    public void MoveToInbox(MailItemInfo mail)
    {
        var m = Find(mail);
        m.FolderPath = m.IsSent ? SentPath : InboxPath;
        m.FolderName = m.IsSent ? "寄件備份" : "收件匣";
    }

    public void MarkRead(MailItemInfo mail, bool read) => Find(mail).UnRead = !read;

    public IReadOnlyList<ContactInfo> GetContacts() => _contacts.ToList();

    public IReadOnlyList<CategoryInfo> GetCategories() => new[]
    {
        new CategoryInfo { Name = "客戶", OutlookColor = 8 },
        new CategoryInfo { Name = "廠商", OutlookColor = 5 },
        new CategoryInfo { Name = "公司內部", OutlookColor = 9 },
        new CategoryInfo { Name = "待處理", OutlookColor = 2 },
    };

    public void SetContactCategories(ContactInfo contact, IEnumerable<string> categories)
    {
        var c = _contacts.First(x => x.EntryId == contact.EntryId);
        c.Categories = categories.Distinct().ToList();
        contact.Categories = c.Categories.ToList();
    }

    public void SaveContact(ContactInfo contact)
    {
        if (string.IsNullOrEmpty(contact.EntryId))
        {
            contact.EntryId = "C" + (_nextId++).ToString("D6");
            _contacts.Add(contact);
        }
        else
        {
            var i = _contacts.FindIndex(x => x.EntryId == contact.EntryId);
            if (i >= 0) _contacts[i] = contact;
        }
    }

    public void Send(OutgoingMail mail)
    {
        if (mail.To.Count == 0) throw new InvalidOperationException("請輸入收件者");
        SentMails.Add(mail);
        AddMail(SentPath, "我", "me@example-corp.com.tw", mail.Subject, DateTime.Now, sent: true,
            to: string.Join("; ", mail.To), importance: mail.Importance, attach: mail.AttachmentPaths.Count > 0, body: mail.Body);
    }

    public void SaveDraft(OutgoingMail mail) =>
        AddMail(Root + @"\草稿", "我", "me@example-corp.com.tw", mail.Subject, DateTime.Now, sent: true, to: string.Join("; ", mail.To), body: mail.Body);

    public void OpenReply(MailItemInfo mail, bool replyAll) => throw new NotSupportedException("示範模式無法開啟 Outlook 視窗");
    public void OpenForward(MailItemInfo mail) => throw new NotSupportedException("示範模式無法開啟 Outlook 視窗");
    public void OpenInOutlook(MailItemInfo mail) => throw new NotSupportedException("示範模式無法開啟 Outlook 視窗");
    public void SaveAttachment(MailItemInfo mail, int index, string targetPath) =>
        File.WriteAllText(targetPath, "示範附件");

    public IReadOnlyList<DataFileInfo> GetDataFiles() => Array.Empty<DataFileInfo>();

    public void Dispose() { }
}
