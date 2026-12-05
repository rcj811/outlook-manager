using System.Diagnostics;
using System.Globalization;
using System.IO.Compression;
using System.Text.RegularExpressions;

namespace OutlookManager.Core;

public sealed record BackupProgress(string Message, int Percent);

public sealed class BackupHistoryEntry
{
    public DateTime Time { get; set; }
    public string ArchivePath { get; set; } = "";
    public long OriginalBytes { get; set; }
    public long ArchiveBytes { get; set; }
    public bool Success { get; set; }
    public string Message { get; set; } = "";
    public bool Scheduled { get; set; }
}

public sealed class BackupRequest
{
    public List<string> Files { get; set; } = new();
    public string Destination { get; set; } = "";
    public ArchiveFormat Format { get; set; } = ArchiveFormat.Zip;
    public string Password { get; set; } = "";
    public int KeepCount { get; set; } = 4;
    public string Prefix { get; set; } = "Outlook";
    public string SevenZipPath { get; set; } = "";
    public DateTime Now { get; set; } = DateTime.Now;
}

public static class FormatUtil
{
    public static string Size(long bytes)
    {
        if (bytes < 0) return "—";
        string[] u = { "B", "KB", "MB", "GB", "TB" };
        double v = bytes; var i = 0;
        while (v >= 1024 && i < u.Length - 1) { v /= 1024; i++; }
        return i == 0 ? $"{bytes} B" : $"{v.ToString(v >= 100 ? "0" : "0.0", CultureInfo.InvariantCulture)} {u[i]}";
    }
}

public sealed class BackupService
{
    /// <summary>檔案是否被其他程式（通常是 Outlook）鎖住。</summary>
    public static bool IsFileLocked(string path)
    {
        try
        {
            using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
            return false;
        }
        catch (IOException) { return true; }
        catch (UnauthorizedAccessException) { return true; }
    }

    /// <summary>尋找 7-Zip（設定值 → Program Files → PATH）。</summary>
    public static string? FindSevenZip(string? configured)
    {
        var candidates = new List<string>();
        if (!string.IsNullOrWhiteSpace(configured)) candidates.Add(configured);
        foreach (var env in new[] { "ProgramFiles", "ProgramW6432", "ProgramFiles(x86)" })
        {
            var pf = Environment.GetEnvironmentVariable(env);
            if (!string.IsNullOrEmpty(pf)) candidates.Add(Path.Combine(pf, "7-Zip", "7z.exe"));
        }
        foreach (var dir in (Environment.GetEnvironmentVariable("PATH") ?? "").Split(Path.PathSeparator))
            if (!string.IsNullOrWhiteSpace(dir)) candidates.Add(Path.Combine(dir.Trim(), OperatingSystem.IsWindows() ? "7z.exe" : "7z"));
        return candidates.FirstOrDefault(File.Exists);
    }

    public static string ArchiveName(string prefix, DateTime now, ArchiveFormat format) =>
        $"{SafePrefix(prefix)}_{now:yyyyMMdd_HHmmss}{(format == ArchiveFormat.SevenZip ? ".7z" : ".zip")}";

    private static string SafePrefix(string prefix)
    {
        var p = string.IsNullOrWhiteSpace(prefix) ? "Outlook" : prefix.Trim();
        foreach (var c in Path.GetInvalidFileNameChars()) p = p.Replace(c, '_');
        return p;
    }

    /// <summary>檢查備份前的條件，回傳錯誤訊息（null = 可以備份）。</summary>
    public static string? Validate(BackupRequest req, string? sevenZipExe)
    {
        if (req.Files.Count == 0) return "請至少勾選一個資料檔";
        if (string.IsNullOrWhiteSpace(req.Destination)) return "請設定存放位置";
        var missing = req.Files.FirstOrDefault(f => !File.Exists(f));
        if (missing != null) return $"找不到檔案：{missing}";
        if ((req.Format == ArchiveFormat.SevenZip || !string.IsNullOrEmpty(req.Password)) && sevenZipExe == null)
            return req.Format == ArchiveFormat.SevenZip
                ? "7z 格式需要先安裝 7-Zip（https://www.7-zip.org）"
                : "壓縮檔加密碼需要先安裝 7-Zip（https://www.7-zip.org），或改成不加密碼";
        var locked = req.Files.FirstOrDefault(IsFileLocked);
        if (locked != null) return $"檔案被鎖住（通常是 Outlook 還開著）：{Path.GetFileName(locked)}";
        return null;
    }

    public BackupHistoryEntry Run(BackupRequest req, IProgress<BackupProgress>? progress = null, CancellationToken ct = default)
    {
        var entry = new BackupHistoryEntry { Time = req.Now };
        var sevenZip = (req.Format == ArchiveFormat.SevenZip || !string.IsNullOrEmpty(req.Password))
            ? FindSevenZip(req.SevenZipPath) : null;
        var error = Validate(req, sevenZip);
        if (error != null) { entry.Message = error; return entry; }

        Directory.CreateDirectory(req.Destination);
        var archive = Path.Combine(req.Destination, ArchiveName(req.Prefix, req.Now, req.Format));
        entry.ArchivePath = archive;
        entry.OriginalBytes = req.Files.Sum(f => new FileInfo(f).Length);
        var temp = archive + ".part";
        try
        {
            if (sevenZip != null) RunSevenZip(sevenZip, req, temp, progress, ct);
            else ZipFiles(req.Files, temp, entry.OriginalBytes, progress, ct);
            File.Move(temp, archive, true);
            entry.ArchiveBytes = new FileInfo(archive).Length;
            entry.Success = true;
            entry.Message = "成功";
            progress?.Report(new BackupProgress("備份完成", 100));
            var removed = ApplyRetention(req.Destination, req.Prefix, req.KeepCount);
            if (removed.Count > 0) entry.Message += $"，已刪除較舊備份 {removed.Count} 份";
        }
        catch (OperationCanceledException)
        {
            entry.Message = "已取消";
            TryDelete(temp);
        }
        catch (Exception ex)
        {
            entry.Message = ex.Message;
            TryDelete(temp);
        }
        return entry;
    }

    private static void TryDelete(string path) { try { if (File.Exists(path)) File.Delete(path); } catch { } }

    private static void ZipFiles(List<string> files, string target, long totalBytes, IProgress<BackupProgress>? progress, CancellationToken ct)
    {
        using var fs = new FileStream(target, FileMode.Create, FileAccess.Write);
        using var zip = new ZipArchive(fs, ZipArchiveMode.Create);
        long done = 0;
        var buffer = new byte[1024 * 1024];
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var file in files)
        {
            var name = Path.GetFileName(file);
            var n = 2;
            while (!names.Add(name)) name = $"{Path.GetFileNameWithoutExtension(file)} ({n++}){Path.GetExtension(file)}";
            var e = zip.CreateEntry(name, CompressionLevel.Optimal);
            e.LastWriteTime = File.GetLastWriteTime(file);
            using var src = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.Read);
            using var dst = e.Open();
            int read;
            while ((read = src.Read(buffer, 0, buffer.Length)) > 0)
            {
                ct.ThrowIfCancellationRequested();
                dst.Write(buffer, 0, read);
                done += read;
                var pct = totalBytes == 0 ? 100 : (int)(done * 100 / totalBytes);
                progress?.Report(new BackupProgress($"壓縮中：{Path.GetFileName(file)}", Math.Min(pct, 99)));
            }
        }
    }

    private static void RunSevenZip(string exe, BackupRequest req, string target, IProgress<BackupProgress>? progress, CancellationToken ct)
    {
        var psi = new ProcessStartInfo(exe)
        {
            UseShellExecute = false,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            CreateNoWindow = true,
        };
        psi.ArgumentList.Add("a");
        psi.ArgumentList.Add(req.Format == ArchiveFormat.SevenZip ? "-t7z" : "-tzip");
        psi.ArgumentList.Add("-mx=5");
        psi.ArgumentList.Add("-bsp1");
        psi.ArgumentList.Add("-y");
        if (!string.IsNullOrEmpty(req.Password))
        {
            psi.ArgumentList.Add("-p" + req.Password);
            if (req.Format == ArchiveFormat.SevenZip) psi.ArgumentList.Add("-mhe=on");
            else psi.ArgumentList.Add("-mem=AES256");
        }
        psi.ArgumentList.Add(target);
        foreach (var f in req.Files) psi.ArgumentList.Add(f);

        using var p = Process.Start(psi) ?? throw new InvalidOperationException("無法啟動 7-Zip");
        var err = p.StandardError.ReadToEndAsync();
        var pct = new Regex(@"(\d{1,3})%");
        var buf = new char[256];
        int read;
        while ((read = p.StandardOutput.Read(buf, 0, buf.Length)) > 0)
        {
            if (ct.IsCancellationRequested) { try { p.Kill(true); } catch { } ct.ThrowIfCancellationRequested(); }
            var m = pct.Matches(new string(buf, 0, read));
            if (m.Count > 0 && int.TryParse(m[^1].Groups[1].Value, out var v))
                progress?.Report(new BackupProgress("7-Zip 壓縮中", Math.Min(v, 99)));
        }
        p.WaitForExit();
        if (p.ExitCode > 1) // 1 = 警告
            throw new InvalidOperationException($"7-Zip 錯誤（代碼 {p.ExitCode}）：{err.Result.Trim()}");
    }

    /// <summary>只保留最近 keep 份，其餘刪除；回傳被刪掉的檔案。</summary>
    public static IReadOnlyList<string> ApplyRetention(string folder, string prefix, int keep)
    {
        var removed = new List<string>();
        if (keep <= 0 || !Directory.Exists(folder)) return removed;
        var rx = new Regex("^" + Regex.Escape(SafePrefix(prefix)) + @"_\d{8}_\d{6}\.(zip|7z)$", RegexOptions.IgnoreCase);
        var files = new DirectoryInfo(folder).GetFiles()
            .Where(f => rx.IsMatch(f.Name))
            .OrderByDescending(f => f.Name, StringComparer.Ordinal)
            .ToList();
        foreach (var f in files.Skip(keep))
        {
            try { f.Delete(); removed.Add(f.FullName); } catch { }
        }
        return removed;
    }
}

public static class BackupHistoryStore
{
    public static string DefaultPath => Path.Combine(SettingsStore.DefaultDirectory, "backup-history.json");

    public static List<BackupHistoryEntry> Load(string? path = null)
    {
        path ??= DefaultPath;
        try
        {
            if (File.Exists(path))
                return SettingsStore.Deserialize<List<BackupHistoryEntry>>(File.ReadAllText(path)) ?? new();
        }
        catch { }
        return new();
    }

    public static void Append(BackupHistoryEntry entry, string? path = null)
    {
        path ??= DefaultPath;
        var list = Load(path);
        list.Insert(0, entry);
        if (list.Count > 200) list.RemoveRange(200, list.Count - 200);
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        File.WriteAllText(path, SettingsStore.Serialize(list));
    }
}

public static class BackupSchedule
{
    public static bool TryParseTime(string text, out TimeSpan time)
    {
        time = default;
        return TimeSpan.TryParseExact((text ?? "").Trim(), new[] { @"h\:mm", @"hh\:mm" }, CultureInfo.InvariantCulture, out time)
               && time >= TimeSpan.Zero && time < TimeSpan.FromDays(1);
    }

    /// <summary>計算 after 之後的下一次排程時間。</summary>
    public static DateTime? NextRun(BackupSettings s, DateTime after)
    {
        if (!s.ScheduleEnabled || !TryParseTime(s.Time, out var t)) return null;
        for (var d = 0; d <= 62; d++)
        {
            var day = after.Date.AddDays(d);
            var candidate = day + t;
            if (candidate <= after) continue;
            var ok = s.Frequency switch
            {
                BackupFrequency.Daily => true,
                BackupFrequency.Weekly => day.DayOfWeek == s.WeeklyDay,
                BackupFrequency.Monthly => day.Day == Math.Min(Math.Max(s.MonthlyDay, 1), DateTime.DaysInMonth(day.Year, day.Month)),
                _ => false,
            };
            if (ok) return candidate;
        }
        return null;
    }

    /// <summary>上次執行之後是否已到排程時間。</summary>
    public static bool IsDue(BackupSettings s, DateTime lastRun, DateTime now)
    {
        var next = NextRun(s, lastRun);
        return next.HasValue && next.Value <= now;
    }

    public const string TaskName = "OutlookManager 郵件備份";

    /// <summary>Windows 工作排程器（schtasks）參數。</summary>
    public static List<string> SchtasksCreateArgs(BackupSettings s, string exePath)
    {
        if (!TryParseTime(s.Time, out var t)) throw new ArgumentException("時間格式錯誤，請輸入例如 18:00");
        var args = new List<string> { "/Create", "/F", "/TN", TaskName, "/TR", $"\"{exePath}\" --backup", "/ST", $"{t.Hours:00}:{t.Minutes:00}" };
        switch (s.Frequency)
        {
            case BackupFrequency.Daily:
                args.AddRange(new[] { "/SC", "DAILY" }); break;
            case BackupFrequency.Weekly:
                args.AddRange(new[] { "/SC", "WEEKLY", "/D", s.WeeklyDay.ToString().ToUpperInvariant()[..3] }); break;
            case BackupFrequency.Monthly:
                args.AddRange(new[] { "/SC", "MONTHLY", "/D", Math.Clamp(s.MonthlyDay, 1, 28).ToString(CultureInfo.InvariantCulture) }); break;
        }
        return args;
    }
}
