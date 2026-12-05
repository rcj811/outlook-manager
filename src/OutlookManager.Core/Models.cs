namespace OutlookManager.Core;

/// <summary>郵件摘要（清單、往來紀錄使用，不含完整內文）。</summary>
public sealed class MailItemInfo
{
    public string EntryId { get; set; } = "";
    public string StoreId { get; set; } = "";
    /// <summary>所在資料夾的 Outlook 路徑，例如 \\Outlook.pst\收件匣\重要</summary>
    public string FolderPath { get; set; } = "";
    public string FolderName { get; set; } = "";
    public string Subject { get; set; } = "";
    public string SenderName { get; set; } = "";
    public string SenderEmail { get; set; } = "";
    /// <summary>收件者顯示字串（Outlook 的 To 欄位）。</summary>
    public string To { get; set; } = "";
    public string Cc { get; set; } = "";
    public DateTime Time { get; set; }
    /// <summary>true = 我寄出的信（在寄件備份中）。</summary>
    public bool IsSent { get; set; }
    public bool UnRead { get; set; }
    /// <summary>0 = 低, 1 = 一般, 2 = 高（與 Outlook OlImportance 相同）。</summary>
    public int Importance { get; set; } = 1;
    public bool HasAttachments { get; set; }
    public string Categories { get; set; } = "";
    public long Size { get; set; }

    public MailItemInfo Clone() => (MailItemInfo)MemberwiseClone();

    public override string ToString() => $"{Time:yyyy/MM/dd HH:mm} {SenderName} {Subject}";
}

/// <summary>完整郵件內容（預覽窗格使用）。</summary>
public sealed class MailDetail
{
    public MailItemInfo Info { get; set; } = new();
    public string HtmlBody { get; set; } = "";
    public string TextBody { get; set; } = "";
    public List<AttachmentInfo> Attachments { get; set; } = new();
}

public sealed record AttachmentInfo(int Index, string FileName, long Size);

public sealed class ContactInfo
{
    public string EntryId { get; set; } = "";
    public string FullName { get; set; } = "";
    public string CompanyName { get; set; } = "";
    public string Department { get; set; } = "";
    public string JobTitle { get; set; } = "";
    public List<string> Emails { get; set; } = new();
    public string BusinessPhone { get; set; } = "";
    public string MobilePhone { get; set; } = "";
    public string Address { get; set; } = "";
    public List<string> Categories { get; set; } = new();

    public string PrimaryEmail => Emails.FirstOrDefault() ?? "";
    public string DisplayName => string.IsNullOrWhiteSpace(FullName) ? PrimaryEmail : FullName;
    public override string ToString() => DisplayName;
}

public sealed class CategoryInfo
{
    public string Name { get; set; } = "";
    /// <summary>Outlook OlCategoryColor 的值（0 = 無色）。</summary>
    public int OutlookColor { get; set; }
    public override string ToString() => Name;
}

public sealed class FolderInfo
{
    public string Name { get; set; } = "";
    public string Path { get; set; } = "";
    public int ItemCount { get; set; }
    public int UnreadCount { get; set; }
    public List<FolderInfo> Children { get; set; } = new();
    public override string ToString() => Name;
}

public sealed class DataFileInfo
{
    public string DisplayName { get; set; } = "";
    public string FilePath { get; set; } = "";
    public long SizeBytes { get; set; }
    /// <summary>true = OST 快取檔（Exchange / IMAP），通常不需要備份。</summary>
    public bool IsOst => FilePath.EndsWith(".ost", StringComparison.OrdinalIgnoreCase);
}

public sealed class OutgoingMail
{
    public List<string> To { get; set; } = new();
    public List<string> Cc { get; set; } = new();
    public string Subject { get; set; } = "";
    public string Body { get; set; } = "";
    /// <summary>0 = 低, 1 = 一般, 2 = 高</summary>
    public int Importance { get; set; } = 1;
    public string Categories { get; set; } = "";
    public bool ReadReceipt { get; set; }
    public List<string> AttachmentPaths { get; set; } = new();
}
