using System.Diagnostics;
using System.Security.Cryptography;
using System.Text;
using OutlookManager.App.Outlook;
using OutlookManager.Core;

namespace OutlookManager.App;

/// <summary>備份流程（畫面與排程共用）。</summary>
public static class BackupRunner
{
    public static string ProtectPassword(string password) =>
        string.IsNullOrEmpty(password) ? "" :
        Convert.ToBase64String(ProtectedData.Protect(Encoding.UTF8.GetBytes(password), null, DataProtectionScope.CurrentUser));

    public static string UnprotectPassword(string protectedValue)
    {
        if (string.IsNullOrEmpty(protectedValue)) return "";
        try { return Encoding.UTF8.GetString(ProtectedData.Unprotect(Convert.FromBase64String(protectedValue), null, DataProtectionScope.CurrentUser)); }
        catch { return ""; }
    }

    public static BackupRequest BuildRequest(BackupSettings s, IEnumerable<string> files) => new()
    {
        Files = files.ToList(),
        Destination = s.Destination,
        Format = s.Format,
        Password = UnprotectPassword(s.ProtectedPassword),
        KeepCount = s.KeepCount,
        Prefix = s.FilePrefix,
        SevenZipPath = s.SevenZipPath,
        Now = DateTime.Now,
    };

    /// <summary>日期範圍模式：先用 Outlook 匯出成暫時 PST（必須在 UI 執行緒）。回傳暫存 PST 路徑。</summary>
    public static string ExportRange(OutlookComStore com, BackupSettings s, IProgress<string>? progress)
    {
        Directory.CreateDirectory(s.Destination);
        var pst = Path.Combine(s.Destination, $"{s.FilePrefix}_範圍_{s.RangeFrom:yyyyMMdd}-{s.RangeTo:yyyyMMdd}_{DateTime.Now:HHmmss}.pst");
        var count = com.ExportRangeToPst(pst, s.RangeFrom.Date, s.RangeTo.Date.AddDays(1), progress);
        progress?.Report($"已匯出 {count} 封，開始壓縮");
        return pst;
    }

    /// <summary>Windows 工作排程器呼叫（--backup）：不開視窗，結果寫入備份紀錄。</summary>
    public static int RunScheduled(AppSettings settings)
    {
        var s = settings.Backup;
        var entry = new BackupHistoryEntry { Time = DateTime.Now, Scheduled = true };
        string? tempPst = null;
        try
        {
            if (string.IsNullOrWhiteSpace(s.Destination)) throw new InvalidOperationException("尚未設定備份存放位置");
            List<string> files;
            if (s.ExportRange)
            {
                using var com = new OutlookComStore();
                com.Connect();
                tempPst = ExportRange(com, s, null);
                files = new() { tempPst };
            }
            else
            {
                files = s.SelectedFiles.Where(File.Exists).ToList();
                if (files.Count == 0) throw new InvalidOperationException("沒有可備份的資料檔，請在程式的「備份」畫面勾選");
                if (files.Any(BackupService.IsFileLocked))
                {
                    if (!s.AutoCloseOutlook) throw new InvalidOperationException("Outlook 開著，PST 被鎖住，略過這次備份（可在設定勾選「排程備份時自動關閉 Outlook」）");
                    using var com = new OutlookComStore();
                    com.Connect();
                    if (!com.QuitOutlook(TimeSpan.FromSeconds(60)))
                        throw new InvalidOperationException("無法關閉 Outlook，略過這次備份");
                }
            }
            entry = new BackupService().Run(BuildRequest(s, files));
            entry.Scheduled = true;
        }
        catch (Exception ex)
        {
            entry.Success = false;
            entry.Message = ex.Message;
        }
        finally
        {
            if (tempPst != null) try { File.Delete(tempPst); } catch { }
        }
        try { BackupHistoryStore.Append(entry); } catch { }
        return entry.Success ? 0 : 1;
    }

    private static Encoding OemEncoding()
    {
        try
        {
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
            return Encoding.GetEncoding(System.Globalization.CultureInfo.CurrentCulture.TextInfo.OEMCodePage);
        }
        catch { return Encoding.UTF8; }
    }

    /// <summary>建立或刪除 Windows 工作排程。</summary>
    public static (bool Ok, string Message) ApplySchedule(BackupSettings s)
    {
        var exe = Environment.ProcessPath ?? Application.ExecutablePath;
        var args = s.ScheduleEnabled
            ? BackupSchedule.SchtasksCreateArgs(s, exe)
            : new List<string> { "/Delete", "/F", "/TN", BackupSchedule.TaskName };
        var psi = new ProcessStartInfo("schtasks.exe")
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            StandardOutputEncoding = OemEncoding(),
            StandardErrorEncoding = OemEncoding(),
        };
        foreach (var a in args) psi.ArgumentList.Add(a);
        using var p = Process.Start(psi)!;
        var output = p.StandardOutput.ReadToEnd() + p.StandardError.ReadToEnd();
        p.WaitForExit();
        if (!s.ScheduleEnabled && p.ExitCode != 0) return (true, "已取消排程");
        return p.ExitCode == 0
            ? (true, s.ScheduleEnabled ? "已設定 Windows 工作排程，關閉本程式也會照時間備份" : "已取消排程")
            : (false, output.Trim());
    }
}
