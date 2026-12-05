namespace OutlookManager.Core;

/// <summary>
/// 郵件資料來源。正式版由 Outlook COM 實作；示範模式與測試使用 DemoMailStore。
/// 「整理資料夾」一律以名稱指定，建立在預設收件匣底下。
/// </summary>
public interface IMailStore : IDisposable
{
    /// <summary>顯示在狀態列的來源說明。</summary>
    string Description { get; }

    /// <summary>預設收件匣的完整路徑。</summary>
    string InboxPath { get; }

    /// <summary>寄件備份的完整路徑。</summary>
    string SentPath { get; }

    IReadOnlyList<FolderInfo> GetFolderTree();

    /// <summary>取得資料夾內的郵件摘要，依時間新到舊，最多 max 封。</summary>
    IReadOnlyList<MailItemInfo> GetMails(string folderPath, int max);

    MailDetail GetMailDetail(MailItemInfo mail);

    /// <summary>確認收件匣底下有此名稱的子資料夾（沒有就建立），回傳完整路徑。</summary>
    string EnsureOrganizeFolder(string name);

    /// <summary>移動郵件到收件匣底下的整理資料夾。</summary>
    void MoveToOrganizeFolder(MailItemInfo mail, string folderName);

    /// <summary>複製郵件到收件匣底下的整理資料夾（原信保留）。</summary>
    void CopyToOrganizeFolder(MailItemInfo mail, string folderName);

    /// <summary>移回收件匣。</summary>
    void MoveToInbox(MailItemInfo mail);

    void MarkRead(MailItemInfo mail, bool read);

    IReadOnlyList<ContactInfo> GetContacts();
    IReadOnlyList<CategoryInfo> GetCategories();
    void SetContactCategories(ContactInfo contact, IEnumerable<string> categories);
    void SaveContact(ContactInfo contact);

    void Send(OutgoingMail mail);
    void SaveDraft(OutgoingMail mail);

    /// <summary>用 Outlook 開啟回覆 / 全部回覆 / 轉寄視窗。</summary>
    void OpenReply(MailItemInfo mail, bool replyAll);
    void OpenForward(MailItemInfo mail);
    void OpenInOutlook(MailItemInfo mail);
    void SaveAttachment(MailItemInfo mail, int index, string targetPath);

    IReadOnlyList<DataFileInfo> GetDataFiles();
}
