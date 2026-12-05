using System.Diagnostics;
using System.Runtime.InteropServices;
using OutlookManager.Core;

namespace OutlookManager.App.Outlook;

/// <summary>
/// 透過 COM（Outlook 物件模型）操作傳統版 Outlook。
/// 使用 late binding（dynamic），不需要安裝 Office PIA，Outlook 2013～365 都能用。
/// 所有呼叫都必須在 UI（STA）執行緒進行。
/// </summary>
public sealed class OutlookComStore : IMailStore
{
    private const int olFolderSentMail = 5;
    private const int olFolderInbox = 6;
    private const int olFolderContacts = 10;
    private const int olMailItem = 0;
    private const int olContactItem = 2;
    private const int olContact = 43;

    private const string PropHasAttach = "http://schemas.microsoft.com/mapi/proptag/0x0E1B000B";
    private const string PropSenderSmtp = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F";

    private dynamic? _app;
    private dynamic? _ns;
    private dynamic? _inbox;
    private dynamic? _sent;
    private readonly Dictionary<string, dynamic> _folderCache = new(StringComparer.OrdinalIgnoreCase);
    private HashSet<string> _myAddresses = new(StringComparer.OrdinalIgnoreCase);
    private string _myName = "";

    public string Description { get; private set; } = "模式 A：傳統版 Outlook";
    public string InboxPath { get; private set; } = "";
    public string SentPath { get; private set; } = "";

    public void Connect()
    {
        var type = Type.GetTypeFromProgID("Outlook.Application")
                   ?? throw new InvalidOperationException("這台電腦沒有安裝傳統版 Outlook（找不到 Outlook.Application）");
        _app = Activator.CreateInstance(type) ?? throw new InvalidOperationException("無法啟動 Outlook");
        _ns = _app.GetNamespace("MAPI");
        _inbox = _ns.GetDefaultFolder(olFolderInbox);
        _sent = _ns.GetDefaultFolder(olFolderSentMail);
        InboxPath = (string)_inbox.FolderPath;
        SentPath = (string)_sent.FolderPath;
        _folderCache.Clear();
        _folderCache[InboxPath] = _inbox;
        _folderCache[SentPath] = _sent;

        _myAddresses = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        try
        {
            dynamic accounts = _ns.Accounts;
            for (var i = 1; i <= (int)accounts.Count; i++)
            {
                var smtp = Str(() => accounts.Item(i).SmtpAddress);
                if (smtp.Length > 0) _myAddresses.Add(smtp);
            }
        }
        catch { }
        _myName = Str(() => _ns.CurrentUser.Name);

        string version = Str(() => _app.Version);
        Description = $"模式 A：傳統版 Outlook {version}";
    }

    private dynamic App => _app ?? throw new InvalidOperationException("尚未連線 Outlook");
    private dynamic Ns => _ns ?? throw new InvalidOperationException("尚未連線 Outlook");

    private static string Str(Func<object?> f)
    {
        try { return f()?.ToString() ?? ""; } catch { return ""; }
    }

    // ---------------- 資料夾 ----------------

    public IReadOnlyList<FolderInfo> GetFolderTree()
    {
        var list = new List<FolderInfo>();
        dynamic roots = Ns.Folders;
        for (var i = 1; i <= (int)roots.Count; i++)
        {
            try { list.Add(BuildFolder(roots.Item(i), 0)); } catch { }
        }
        return list;
    }

    private FolderInfo BuildFolder(dynamic folder, int depth)
    {
        var info = new FolderInfo { Name = (string)folder.Name, Path = (string)folder.FolderPath };
        try { info.ItemCount = (int)folder.Items.Count; } catch { }
        try { info.UnreadCount = (int)folder.UnReadItemCount; } catch { }
        _folderCache[info.Path] = folder;
        if (depth >= 5) return info;
        dynamic subs = folder.Folders;
        for (var i = 1; i <= (int)subs.Count; i++)
        {
            try
            {
                dynamic sub = subs.Item(i);
                // 只顯示郵件資料夾（DefaultItemType 0 = olMailItem）
                if ((int)sub.DefaultItemType != olMailItem) continue;
                info.Children.Add(BuildFolder(sub, depth + 1));
            }
            catch { }
        }
        return info;
    }

    private dynamic GetFolder(string path)
    {
        if (_folderCache.TryGetValue(path, out var cached)) return cached;
        var parts = path.TrimStart('\\').Split('\\');
        dynamic? current = null;
        dynamic roots = Ns.Folders;
        for (var i = 1; i <= (int)roots.Count; i++)
        {
            dynamic r = roots.Item(i);
            if (string.Equals((string)r.Name, parts[0], StringComparison.OrdinalIgnoreCase)) { current = r; break; }
        }
        if (current == null) throw new InvalidOperationException($"找不到資料夾：{path}");
        for (var p = 1; p < parts.Length; p++)
        {
            dynamic next = FindChild(current, parts[p]) ?? throw new InvalidOperationException($"找不到資料夾：{path}");
            current = next;
        }
        _folderCache[path] = current;
        return current;
    }

    private static dynamic? FindChild(dynamic parent, string name)
    {
        dynamic subs = parent.Folders;
        for (var i = 1; i <= (int)subs.Count; i++)
        {
            dynamic f = subs.Item(i);
            if (string.Equals((string)f.Name, name, StringComparison.OrdinalIgnoreCase)) return f;
        }
        return null;
    }

    public string EnsureOrganizeFolder(string name)
    {
        var inbox = _inbox ?? throw new InvalidOperationException("尚未連線 Outlook");
        dynamic folder = FindChild(inbox, name) ?? inbox.Folders.Add(name);
        var path = (string)folder.FolderPath;
        _folderCache[path] = folder;
        return path;
    }

    // ---------------- 郵件 ----------------

    public IReadOnlyList<MailItemInfo> GetMails(string folderPath, int max)
    {
        dynamic folder = GetFolder(folderPath);
        var folderName = (string)folder.Name;
        var isSentFolder = string.Equals(folderPath, SentPath, StringComparison.OrdinalIgnoreCase);
        var storeId = (string)folder.StoreID;

        dynamic table = folder.GetTable("", 0);
        dynamic cols = table.Columns;
        cols.RemoveAll();
        var names = new List<string>();
        foreach (var c in new[] { "EntryID", "Subject", "SenderName", "SenderEmailAddress", "ReceivedTime", "Importance",
                                  "UnRead", "To", "CC", "Categories", "MessageClass", "Size", PropHasAttach, PropSenderSmtp })
        {
            try { cols.Add(c); names.Add(c); } catch { }
        }
        try { table.Sort("ReceivedTime", true); } catch { }

        int Col(string n) => names.IndexOf(n);
        var result = new List<MailItemInfo>();
        while (!(bool)table.EndOfTable && result.Count < max)
        {
            dynamic row = table.GetNextRow();
            var values = (Array)row.GetValues();
            object? V(string n) { var i = Col(n); return i < 0 ? null : values.GetValue(i); }

            var messageClass = V("MessageClass")?.ToString() ?? "";
            if (!messageClass.StartsWith("IPM.Note", StringComparison.OrdinalIgnoreCase) &&
                !messageClass.StartsWith("IPM.Schedule", StringComparison.OrdinalIgnoreCase)) continue;

            var smtp = V(PropSenderSmtp)?.ToString() ?? "";
            var senderAddr = V("SenderEmailAddress")?.ToString() ?? "";
            var m = new MailItemInfo
            {
                EntryId = V("EntryID")?.ToString() ?? "",
                StoreId = storeId,
                FolderPath = folderPath,
                FolderName = folderName,
                Subject = V("Subject")?.ToString() ?? "",
                SenderName = V("SenderName")?.ToString() ?? "",
                SenderEmail = (smtp.Length > 0 ? smtp : senderAddr).ToLowerInvariant(),
                To = V("To")?.ToString() ?? "",
                Cc = V("CC")?.ToString() ?? "",
                Time = V("ReceivedTime") is DateTime dt ? dt : DateTime.MinValue,
                Importance = V("Importance") is int imp ? imp : Convert.ToInt32(V("Importance") ?? 1),
                UnRead = V("UnRead") is bool ur && ur,
                Categories = V("Categories")?.ToString() ?? "",
                HasAttachments = V(PropHasAttach) is bool ha && ha,
                Size = V("Size") is int sz ? sz : 0,
            };
            m.IsSent = isSentFolder || IsMe(m);
            result.Add(m);
        }
        return result;
    }

    private bool IsMe(MailItemInfo m) =>
        (m.SenderEmail.Length > 0 && _myAddresses.Contains(m.SenderEmail)) ||
        (_myName.Length > 0 && string.Equals(m.SenderName, _myName, StringComparison.OrdinalIgnoreCase));

    private dynamic GetItem(MailItemInfo mail)
    {
        try { return Ns.GetItemFromID(mail.EntryId, mail.StoreId); }
        catch (Exception ex) { throw new InvalidOperationException("找不到這封郵件（可能已被移動或刪除），請重新整理清單。", ex); }
    }

    public MailDetail GetMailDetail(MailItemInfo mail)
    {
        dynamic item = GetItem(mail);
        var d = new MailDetail { Info = mail.Clone() };
        d.HtmlBody = Str(() => item.HTMLBody);
        d.TextBody = Str(() => item.Body);
        d.Info.To = Str(() => item.To);
        d.Info.Cc = Str(() => item.CC);
        try
        {
            dynamic atts = item.Attachments;
            for (var i = 1; i <= (int)atts.Count; i++)
            {
                dynamic a = atts.Item(i);
                long size = 0; try { size = (int)a.Size; } catch { }
                d.Attachments.Add(new AttachmentInfo(i, (string)a.FileName, size));
            }
        }
        catch { }
        return d;
    }

    public void MoveToOrganizeFolder(MailItemInfo mail, string folderName)
    {
        dynamic target = GetFolder(EnsureOrganizeFolder(folderName));
        dynamic item = GetItem(mail);
        item.Move(target);
    }

    public void CopyToOrganizeFolder(MailItemInfo mail, string folderName)
    {
        dynamic target = GetFolder(EnsureOrganizeFolder(folderName));
        dynamic copy = GetItem(mail).Copy();
        copy.Move(target);
    }

    public void MoveToInbox(MailItemInfo mail)
    {
        dynamic item = GetItem(mail);
        item.Move(mail.IsSent ? _sent : _inbox);
    }

    public void MarkRead(MailItemInfo mail, bool read)
    {
        dynamic item = GetItem(mail);
        if ((bool)item.UnRead == read)
        {
            item.UnRead = !read;
            item.Save();
        }
    }

    // ---------------- 聯絡人 ----------------

    public IReadOnlyList<ContactInfo> GetContacts()
    {
        var list = new List<ContactInfo>();
        dynamic folder = Ns.GetDefaultFolder(olFolderContacts);
        CollectContacts(folder, list, 0);
        return list.OrderBy(c => c.DisplayName, StringComparer.CurrentCulture).ToList();
    }

    private void CollectContacts(dynamic folder, List<ContactInfo> list, int depth)
    {
        dynamic items = folder.Items;
        var count = (int)items.Count;
        for (var i = 1; i <= count; i++)
        {
            try
            {
                dynamic it = items.Item(i);
                if ((int)it.Class != olContact) continue;
                list.Add(ReadContact(it));
            }
            catch { }
        }
        if (depth >= 2) return;
        dynamic subs = folder.Folders;
        for (var i = 1; i <= (int)subs.Count; i++)
        {
            try { CollectContacts(subs.Item(i), list, depth + 1); } catch { }
        }
    }

    private static ContactInfo ReadContact(dynamic it)
    {
        var c = new ContactInfo
        {
            EntryId = (string)it.EntryID,
            FullName = Str(() => it.FullName),
            CompanyName = Str(() => it.CompanyName),
            Department = Str(() => it.Department),
            JobTitle = Str(() => it.JobTitle),
            BusinessPhone = Str(() => it.BusinessTelephoneNumber),
            MobilePhone = Str(() => it.MobileTelephoneNumber),
            Address = Str(() => it.BusinessAddress),
        };
        foreach (var n in new[] { 1, 2, 3 })
        {
            var type = n switch { 1 => Str(() => it.Email1AddressType), 2 => Str(() => it.Email2AddressType), _ => Str(() => it.Email3AddressType) };
            var addr = n switch { 1 => Str(() => it.Email1Address), 2 => Str(() => it.Email2Address), _ => Str(() => it.Email3Address) };
            if (string.Equals(type, "EX", StringComparison.OrdinalIgnoreCase))
            {
                // Exchange 位址：從顯示名稱「王小明 (wang@x.com)」抓 SMTP
                var disp = n switch { 1 => Str(() => it.Email1DisplayName), 2 => Str(() => it.Email2DisplayName), _ => Str(() => it.Email3DisplayName) };
                addr = AddressMatcher.ExtractEmails(disp).FirstOrDefault() ?? "";
            }
            if (addr.Contains('@') && !c.Emails.Contains(addr.ToLowerInvariant())) c.Emails.Add(addr.ToLowerInvariant());
        }
        c.Categories = SplitCategories(Str(() => it.Categories));
        return c;
    }

    private static List<string> SplitCategories(string s) =>
        s.Split(new[] { ',', ';', '，', '；' }, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries).Distinct().ToList();

    public IReadOnlyList<CategoryInfo> GetCategories()
    {
        var list = new List<CategoryInfo>();
        try
        {
            dynamic cats = Ns.Categories;
            for (var i = 1; i <= (int)cats.Count; i++)
            {
                dynamic c = cats.Item(i);
                list.Add(new CategoryInfo { Name = (string)c.Name, OutlookColor = (int)c.Color });
            }
        }
        catch { }
        return list;
    }

    public void SetContactCategories(ContactInfo contact, IEnumerable<string> categories)
    {
        var cats = categories.Distinct().ToList();
        dynamic item = Ns.GetItemFromID(contact.EntryId);
        item.Categories = string.Join(", ", cats);
        item.Save();
        contact.Categories = cats;
        // 新類別加進 Outlook 主類別清單，Outlook 裡才會顯示顏色
        try
        {
            var existing = GetCategories().Select(c => c.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
            foreach (var c in cats.Where(c => !existing.Contains(c))) Ns.Categories.Add(c);
        }
        catch { }
    }

    public void SaveContact(ContactInfo contact)
    {
        dynamic item = string.IsNullOrEmpty(contact.EntryId) ? App.CreateItem(olContactItem) : Ns.GetItemFromID(contact.EntryId);
        item.FullName = contact.FullName;
        item.CompanyName = contact.CompanyName;
        item.Department = contact.Department;
        item.JobTitle = contact.JobTitle;
        item.BusinessTelephoneNumber = contact.BusinessPhone;
        item.MobileTelephoneNumber = contact.MobilePhone;
        item.BusinessAddress = contact.Address;
        item.Email1Address = contact.Emails.ElementAtOrDefault(0) ?? "";
        if (contact.Emails.Count > 1) item.Email2Address = contact.Emails[1];
        if (contact.Emails.Count > 2) item.Email3Address = contact.Emails[2];
        item.Categories = string.Join(", ", contact.Categories);
        item.Save();
        contact.EntryId = (string)item.EntryID;
    }

    // ---------------- 寄信 ----------------

    private dynamic BuildMail(OutgoingMail m)
    {
        dynamic mail = App.CreateItem(olMailItem);
        mail.To = string.Join("; ", m.To);
        mail.CC = string.Join("; ", m.Cc);
        mail.Subject = m.Subject;
        mail.Body = m.Body;
        mail.Importance = m.Importance;
        if (!string.IsNullOrWhiteSpace(m.Categories)) mail.Categories = m.Categories;
        mail.ReadReceiptRequested = m.ReadReceipt;
        foreach (var path in m.AttachmentPaths) mail.Attachments.Add(path);
        return mail;
    }

    public void Send(OutgoingMail mail)
    {
        if (mail.To.Count == 0) throw new InvalidOperationException("請輸入收件者");
        dynamic m = BuildMail(mail);
        dynamic recips = m.Recipients;
        if (!(bool)recips.ResolveAll())
            throw new InvalidOperationException("有收件者無法辨識，請確認名稱或 Email 是否正確。");
        m.Send();
    }

    public void SaveDraft(OutgoingMail mail) => BuildMail(mail).Save();

    public void OpenReply(MailItemInfo mail, bool replyAll)
    {
        dynamic item = GetItem(mail);
        dynamic r = replyAll ? item.ReplyAll() : item.Reply();
        r.Display();
    }

    public void OpenForward(MailItemInfo mail) => GetItem(mail).Forward().Display();
    public void OpenInOutlook(MailItemInfo mail) => GetItem(mail).Display();

    public void SaveAttachment(MailItemInfo mail, int index, string targetPath) =>
        GetItem(mail).Attachments.Item(index).SaveAsFile(targetPath);

    // ---------------- 資料檔 ----------------

    public IReadOnlyList<DataFileInfo> GetDataFiles()
    {
        var list = new List<DataFileInfo>();
        dynamic stores = Ns.Stores;
        for (var i = 1; i <= (int)stores.Count; i++)
        {
            try
            {
                dynamic s = stores.Item(i);
                var path = Str(() => s.FilePath);
                if (string.IsNullOrEmpty(path)) continue;
                long size = -1;
                try { size = new FileInfo(path).Length; } catch { }
                list.Add(new DataFileInfo { DisplayName = Str(() => s.DisplayName), FilePath = path, SizeBytes = size });
            }
            catch { }
        }
        return list;
    }

    /// <summary>
    /// 把日期範圍內的收件匣（含子資料夾）與寄件備份郵件複製到一個新的 PST。
    /// </summary>
    public int ExportRangeToPst(string pstPath, DateTime from, DateTime toExclusive, IProgress<string>? progress)
    {
        if (File.Exists(pstPath)) throw new InvalidOperationException("目標 PST 已存在：" + pstPath);
        Ns.AddStoreEx(pstPath, 2 /* olStoreUnicode */);
        dynamic? store = null;
        dynamic stores = Ns.Stores;
        for (var i = 1; i <= (int)stores.Count; i++)
        {
            dynamic s = stores.Item(i);
            if (string.Equals(Str(() => s.FilePath), pstPath, StringComparison.OrdinalIgnoreCase)) { store = s; break; }
        }
        if (store == null) throw new InvalidOperationException("無法建立 PST");
        dynamic root = store.GetRootFolder();
        var total = 0;
        try
        {
            var filter = "@SQL=\"urn:schemas:httpmail:datereceived\" >= '" + from.ToUniversalTime().ToString("yyyy-MM-dd HH:mm") +
                         "' AND \"urn:schemas:httpmail:datereceived\" < '" + toExclusive.ToUniversalTime().ToString("yyyy-MM-dd HH:mm") + "'";
            total += CopyFolderRange(_inbox!, root, filter, progress);
            total += CopyFolderRange(_sent!, root, filter, progress);
        }
        finally
        {
            try { Ns.RemoveStore(root); } catch { }
        }
        return total;
    }

    private int CopyFolderRange(dynamic source, dynamic targetParent, string filter, IProgress<string>? progress)
    {
        var name = (string)source.Name;
        dynamic target = FindChild(targetParent, name) ?? targetParent.Folders.Add(name);
        var copied = 0;
        dynamic items = source.Items.Restrict(filter);
        var ids = new List<string>();
        for (var i = 1; i <= (int)items.Count; i++) { try { ids.Add((string)items.Item(i).EntryID); } catch { } }
        var storeId = (string)source.StoreID;
        foreach (var id in ids)
        {
            try
            {
                dynamic copy = Ns.GetItemFromID(id, storeId).Copy();
                copy.Move(target);
                copied++;
                if (copied % 20 == 0) progress?.Report($"匯出 {name}：{copied} 封");
            }
            catch { }
        }
        dynamic subs = source.Folders;
        for (var i = 1; i <= (int)subs.Count; i++)
        {
            try { copied += CopyFolderRange(subs.Item(i), target, filter, progress); } catch { }
        }
        return copied;
    }

    // ---------------- 關閉 Outlook ----------------

    /// <summary>請 Outlook 結束，並釋放本程式持有的連線（不等待）。</summary>
    public void RequestQuit()
    {
        try { _app?.Quit(); } catch { }
        Release();
    }

    /// <summary>等待 Outlook 程序結束（可在背景執行緒呼叫）。</summary>
    public static bool WaitForExit(TimeSpan wait)
    {
        var sw = Stopwatch.StartNew();
        while (sw.Elapsed < wait)
        {
            if (!OutlookDetector.IsRunning("OUTLOOK")) return true;
            Thread.Sleep(500);
        }
        return !OutlookDetector.IsRunning("OUTLOOK");
    }

    /// <summary>請 Outlook 結束（備份 PST 前），並等待它關閉。</summary>
    public bool QuitOutlook(TimeSpan wait)
    {
        RequestQuit();
        var sw = Stopwatch.StartNew();
        while (sw.Elapsed < wait)
        {
            if (!OutlookDetector.IsRunning("OUTLOOK")) return true;
            Thread.Sleep(500);
        }
        return !OutlookDetector.IsRunning("OUTLOOK");
    }

    public bool IsConnected => _app != null;

    private void Release()
    {
        foreach (var f in _folderCache.Values) TryRelease(f);
        _folderCache.Clear();
        TryRelease(_inbox); TryRelease(_sent); TryRelease(_ns); TryRelease(_app);
        _inbox = _sent = _ns = _app = null;
        GC.Collect();
        GC.WaitForPendingFinalizers();
    }

    private static void TryRelease(object? o)
    {
        try { if (o != null && Marshal.IsComObject(o)) Marshal.FinalReleaseComObject(o); } catch { }
    }

    public void Dispose() => Release();
}
