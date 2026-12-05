using OutlookManager.App.Outlook;
using OutlookManager.Core;

namespace OutlookManager.App;

/// <summary>整個程式共用的狀態：資料來源、設定、快取。</summary>
public sealed class AppState
{
    public AppState(IMailStore store, AppSettings settings, OutlookDetection detection)
    {
        Store = store;
        Settings = settings;
        Detection = detection;
        Cache = new MailCache(store) { LimitPerFolder = settings.HistoryLimit };
    }

    public IMailStore Store { get; }
    public AppSettings Settings { get; }
    public OutlookDetection Detection { get; }
    public MailCache Cache { get; }
    public OutlookComStore? Com => Store as OutlookComStore;
    public bool IsDemo => Store is DemoMailStore;

    private IReadOnlyList<ContactInfo>? _contacts;
    public IReadOnlyList<ContactInfo> Contacts => _contacts ??= Store.GetContacts();
    public void InvalidateContacts() => _contacts = null;

    /// <summary>郵件被移動、寄出等變動後觸發，各畫面自行更新。</summary>
    public event EventHandler? MailChanged;
    public void NotifyMailChanged()
    {
        Cache.Invalidate();
        MailChanged?.Invoke(this, EventArgs.Empty);
    }

    public event EventHandler? SettingsChanged;
    public void SaveSettings()
    {
        try { SettingsStore.Save(Settings); } catch { }
        SettingsChanged?.Invoke(this, EventArgs.Empty);
    }

    /// <summary>要求切換到往來紀錄並顯示某人。</summary>
    public event EventHandler<ContactInfo>? ShowHistoryRequested;
    public void ShowHistory(ContactInfo c) => ShowHistoryRequested?.Invoke(this, c);

    /// <summary>找出寄件者對應的聯絡人（找不到就用寄件者資料建一個暫時的）。</summary>
    public ContactInfo ContactFor(string name, string email)
    {
        var c = Contacts.FirstOrDefault(x => x.Emails.Any(e => string.Equals(e, email, StringComparison.OrdinalIgnoreCase)));
        return c ?? new ContactInfo { FullName = name, Emails = string.IsNullOrEmpty(email) ? new() : new() { email.ToLowerInvariant() } };
    }

    public ProcessedLog CopyLog() => new(Path.Combine(SettingsStore.DefaultDirectory, "copied-mails.txt"));

    public OrganizeResult RunOrganizer(DateTime? onlyAfter = null)
    {
        var result = new Organizer(Store, Settings.Organize, CopyLog()).Run(onlyAfter);
        if (result.Done.Count > 0) NotifyMailChanged();
        return result;
    }

    /// <summary>把信移到整理資料夾（右鍵選單）。</summary>
    public void MoveTo(MailItemInfo mail, OrganizeFolder folder)
    {
        Store.MoveToOrganizeFolder(mail, folder.Name);
        NotifyMailChanged();
    }

    public string OrganizeFolderPath(OrganizeFolder f) => Store.InboxPath + "\\" + f.Name;

    /// <summary>判斷這封信目前所在的整理資料夾（不在任何整理資料夾就回傳 null）。</summary>
    public OrganizeFolder? FolderOf(MailItemInfo mail) =>
        Settings.Organize.Folders.FirstOrDefault(f => string.Equals(mail.FolderPath, OrganizeFolderPath(f), StringComparison.OrdinalIgnoreCase));

    /// <summary>清單顏色：所在整理資料夾的顏色，否則看寄件者是否屬於自動整理名單。</summary>
    public OrganizeFolder? ColorFolderFor(MailItemInfo mail) =>
        FolderOf(mail) ?? Organizer.FindTarget(Settings.Organize, mail);
}
