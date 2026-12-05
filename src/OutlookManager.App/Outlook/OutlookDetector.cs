using System.Diagnostics;
using Microsoft.Win32;

namespace OutlookManager.App.Outlook;

/// <summary>偵測這台電腦安裝／使用的是傳統版還是新版 Outlook。</summary>
public sealed class OutlookDetection
{
    public bool ClassicInstalled { get; init; }
    public string ClassicPath { get; init; } = "";
    public bool NewInstalled { get; init; }
    public bool ClassicRunning { get; init; }
    public bool NewRunning { get; init; }
    /// <summary>傳統版右上角「試用新版 Outlook」開關是否打開。</summary>
    public bool NewToggleOn { get; init; }

    public string Summary()
    {
        var parts = new List<string>();
        parts.Add(ClassicInstalled ? "已安裝傳統版 Outlook" : "未安裝傳統版 Outlook");
        if (NewInstalled) parts.Add("已安裝新版 Outlook");
        if (NewRunning) parts.Add("新版 Outlook 執行中");
        if (NewToggleOn) parts.Add("「新版 Outlook」開關已開啟");
        return string.Join("，", parts);
    }
}

public static class OutlookDetector
{
    public static OutlookDetection Detect()
    {
        var classicPath = FindClassicPath();
        return new OutlookDetection
        {
            ClassicInstalled = classicPath != null || Type.GetTypeFromProgID("Outlook.Application") != null,
            ClassicPath = classicPath ?? "",
            NewInstalled = IsNewOutlookInstalled(),
            ClassicRunning = IsRunning("OUTLOOK"),
            NewRunning = IsRunning("olk"),
            NewToggleOn = ReadDword(Registry.CurrentUser, @"Software\Microsoft\Office\16.0\Outlook\Preferences", "UseNewOutlook") == 1,
        };
    }

    public static bool IsRunning(string processName)
    {
        try
        {
            var ps = Process.GetProcessesByName(processName);
            foreach (var p in ps) p.Dispose();
            return ps.Length > 0;
        }
        catch { return false; }
    }

    private static string? FindClassicPath()
    {
        foreach (var view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
        {
            try
            {
                using var hklm = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view);
                using var key = hklm.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE");
                if (key?.GetValue("") is string path)
                {
                    path = path.Trim('"');
                    if (File.Exists(path)) return path;
                }
            }
            catch { }
        }
        return null;
    }

    private static bool IsNewOutlookInstalled()
    {
        try
        {
            using var key = Registry.CurrentUser.OpenSubKey(
                @"Software\Classes\Local Settings\Software\Microsoft\Windows\CurrentVersion\AppModel\Repository\Packages");
            if (key != null && key.GetSubKeyNames().Any(n => n.StartsWith("Microsoft.OutlookForWindows", StringComparison.OrdinalIgnoreCase)))
                return true;
        }
        catch { }
        var local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        return Directory.Exists(Path.Combine(local, "Packages")) &&
               Directory.EnumerateDirectories(Path.Combine(local, "Packages"), "Microsoft.OutlookForWindows*").Any();
    }

    private static int? ReadDword(RegistryKey root, string path, string name)
    {
        try
        {
            using var key = root.OpenSubKey(path);
            return key?.GetValue(name) is int v ? v : null;
        }
        catch { return null; }
    }
}
