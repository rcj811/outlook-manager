using System.Text.Json;
using System.Text.Json.Serialization;

namespace OutlookManager.Core;

public enum OrganizeKind
{
    /// <summary>依聯絡人名單自動整理（例如「重要」）。</summary>
    Auto,
    /// <summary>只靠右鍵手動移入（例如「追蹤」「已結案」）。</summary>
    Manual,
}

public sealed class OrganizeFolder
{
    public string Name { get; set; } = "";
    public OrganizeKind Kind { get; set; } = OrganizeKind.Auto;
    /// <summary>背景色（#RRGGBB）。</summary>
    public string BackColor { get; set; } = "#FDECEC";
    /// <summary>文字色（#RRGGBB）。</summary>
    public string ForeColor { get; set; } = "#8A1C14";
    /// <summary>Email（boss@x.com）或整個網域（@x.com）。</summary>
    public List<string> Addresses { get; set; } = new();
    /// <summary>右鍵選單上的動作名稱，例如「設定追蹤」。空白就用「移到 {Name}」。</summary>
    public string MenuText { get; set; } = "";

    [JsonIgnore]
    public string DisplayMenuText => string.IsNullOrWhiteSpace(MenuText) ? $"移到「{Name}」" : MenuText;
}

public enum OrganizeMode { Move, Copy }

public sealed class OrganizeSettings
{
    public List<OrganizeFolder> Folders { get; set; } = new();
    public bool RunOnStartup { get; set; } = true;
    public bool RunOnNewMail { get; set; } = true;
    /// <summary>連寄件備份中「我寄給重要聯絡人的信」也一起整理。</summary>
    public bool IncludeSent { get; set; }
    public OrganizeMode Mode { get; set; } = OrganizeMode.Move;
    /// <summary>每次掃描收件匣最多看幾封（新到舊）。</summary>
    public int ScanLimit { get; set; } = 2000;

    public static OrganizeSettings CreateDefault() => new()
    {
        Folders =
        {
            new OrganizeFolder { Name = "重要", Kind = OrganizeKind.Auto, BackColor = "#FDECEC", ForeColor = "#8A1C14", MenuText = "移到重要" },
            new OrganizeFolder { Name = "追蹤", Kind = OrganizeKind.Manual, BackColor = "#FFF4E0", ForeColor = "#7A3E06", MenuText = "設定追蹤" },
            new OrganizeFolder { Name = "已結案", Kind = OrganizeKind.Manual, BackColor = "#E3F1E4", ForeColor = "#1E5E22", MenuText = "已結案" },
        },
    };
}

public enum ArchiveFormat { Zip, SevenZip }
public enum BackupFrequency { Daily, Weekly, Monthly }

public sealed class BackupSettings
{
    /// <summary>勾選要備份的資料檔完整路徑。空白 = 全部 PST。</summary>
    public List<string> SelectedFiles { get; set; } = new();
    public string Destination { get; set; } = "";
    public ArchiveFormat Format { get; set; } = ArchiveFormat.Zip;
    /// <summary>以 Windows DPAPI 加密後的 Base64；空白 = 不加密碼。</summary>
    public string ProtectedPassword { get; set; } = "";
    public int KeepCount { get; set; } = 4;
    public bool ScheduleEnabled { get; set; }
    public BackupFrequency Frequency { get; set; } = BackupFrequency.Weekly;
    public DayOfWeek WeeklyDay { get; set; } = DayOfWeek.Friday;
    public int MonthlyDay { get; set; } = 1;
    public string Time { get; set; } = "18:00";
    /// <summary>7z.exe 路徑；空白時自動尋找。</summary>
    public string SevenZipPath { get; set; } = "";
    public string FilePrefix { get; set; } = "Outlook";
    /// <summary>排程備份時，如果 Outlook 開著就自動關閉（否則略過這次備份）。</summary>
    public bool AutoCloseOutlook { get; set; }
    /// <summary>備份方式：false = 完整複製 PST；true = 只匯出日期範圍。</summary>
    public bool ExportRange { get; set; }
    public DateTime RangeFrom { get; set; } = new(DateTime.Now.Year - 1, 1, 1);
    public DateTime RangeTo { get; set; } = new(DateTime.Now.Year - 1, 12, 31);
}

public sealed class MailTemplate
{
    public string Name { get; set; } = "";
    public string Subject { get; set; } = "";
    public string Body { get; set; } = "";
    public override string ToString() => Name;
}

public sealed class AppSettings
{
    /// <summary>0 = 小, 1 = 標準, 2 = 中, 3 = 大, 4 = 特大</summary>
    public int FontLevel { get; set; } = 1;
    /// <summary>郵件內文縮放百分比。</summary>
    public int BodyZoom { get; set; } = 110;
    public string FontFamily { get; set; } = "Microsoft JhengHei UI";
    public bool ShowPreviewPane { get; set; } = true;
    /// <summary>每個資料夾最多載入幾封（清單）。</summary>
    public int ListLimit { get; set; } = 500;
    /// <summary>往來紀錄每個資料夾最多看幾封。</summary>
    public int HistoryLimit { get; set; } = 3000;
    public OrganizeSettings Organize { get; set; } = OrganizeSettings.CreateDefault();
    public BackupSettings Backup { get; set; } = new();
    public List<MailTemplate> Templates { get; set; } = new()
    {
        new MailTemplate { Name = "報價回覆", Subject = "RE: 報價", Body = "您好：\r\n\r\n附件為本次報價，請查收。\r\n\r\n" },
        new MailTemplate { Name = "出貨通知", Subject = "出貨通知", Body = "您好：\r\n\r\n貨品已於今日出貨，請留意收貨。\r\n\r\n" },
    };
    public string Signature { get; set; } = "";

    public static readonly float[] FontSizes = { 9f, 10.5f, 12f, 13.5f, 16f };
    public static readonly string[] FontLevelNames = { "小", "標準", "中", "大", "特大" };

    public float FontSize => FontSizes[Math.Clamp(FontLevel, 0, FontSizes.Length - 1)];
}

/// <summary>設定檔讀寫：%AppData%\OutlookManager\settings.json</summary>
public static class SettingsStore
{
    private static readonly JsonSerializerOptions Options = new()
    {
        WriteIndented = true,
        Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
        Converters = { new JsonStringEnumConverter() },
    };

    public static string DefaultDirectory =>
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "OutlookManager");

    public static string DefaultPath => Path.Combine(DefaultDirectory, "settings.json");

    public static AppSettings Load(string? path = null)
    {
        path ??= DefaultPath;
        try
        {
            if (File.Exists(path))
            {
                var s = JsonSerializer.Deserialize<AppSettings>(File.ReadAllText(path), Options);
                if (s != null)
                {
                    s.Organize ??= OrganizeSettings.CreateDefault();
                    if (s.Organize.Folders.Count == 0) s.Organize = OrganizeSettings.CreateDefault();
                    s.Backup ??= new BackupSettings();
                    s.Templates ??= new List<MailTemplate>();
                    s.FontLevel = Math.Clamp(s.FontLevel, 0, AppSettings.FontSizes.Length - 1);
                    return s;
                }
            }
        }
        catch (Exception)
        {
            // 設定檔壞掉時保留一份，改用預設值
            try { File.Copy(path, path + ".bad", true); } catch { }
        }
        return new AppSettings();
    }

    public static void Save(AppSettings settings, string? path = null)
    {
        path ??= DefaultPath;
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        var tmp = path + ".tmp";
        File.WriteAllText(tmp, JsonSerializer.Serialize(settings, Options));
        File.Move(tmp, path, true);
    }

    public static string Serialize<T>(T value) => JsonSerializer.Serialize(value, Options);
    public static T? Deserialize<T>(string json) => JsonSerializer.Deserialize<T>(json, Options);
}
