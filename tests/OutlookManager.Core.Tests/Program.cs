using System.IO.Compression;
using OutlookManager.Core;

// 不依賴任何測試套件的簡易測試執行器：dotnet run --project tests/OutlookManager.Core.Tests
var tests = new List<(string Name, Action Body)>();
void Test(string name, Action body) => tests.Add((name, body));

static void Eq<T>(T expected, T actual, string what = "")
{
    if (!EqualityComparer<T>.Default.Equals(expected, actual))
        throw new Exception($"{what} 預期 <{expected}>，實際 <{actual}>");
}
static void True(bool cond, string what) { if (!cond) throw new Exception("不成立：" + what); }

string TempDir()
{
    var d = Path.Combine(Path.GetTempPath(), "om-test-" + Guid.NewGuid().ToString("N")[..8]);
    Directory.CreateDirectory(d);
    return d;
}

// ---------- Email 比對 ----------
Test("Email 完整比對（大小寫不分）", () =>
{
    True(AddressMatcher.Matches("Chen@Example.com.tw", "chen@example.com.tw"), "大小寫");
    True(!AddressMatcher.Matches("chen@example.com.tw", "chen2@example.com.tw"), "不同人");
    True(!AddressMatcher.Matches("", "a@b.com"), "空規則");
});
Test("網域比對含子網域、不誤判相似網域", () =>
{
    True(AddressMatcher.Matches("@example.com.tw", "a@example.com.tw"), "同網域");
    True(AddressMatcher.Matches("@example.com.tw", "a@mail.example.com.tw"), "子網域");
    True(!AddressMatcher.Matches("@example.com.tw", "a@badexample.com.tw"), "相似網域");
});
Test("使用者輸入規範化", () =>
{
    Eq("boss@example.com", AddressMatcher.Normalize("  王老闆 <Boss@Example.com> "));
    Eq("@example.com", AddressMatcher.Normalize("@Example.com"));
    Eq("@example.com", AddressMatcher.Normalize("example.com"));
    Eq<string?>(null, AddressMatcher.Normalize("亂打的字"));
    Eq<string?>(null, AddressMatcher.Normalize("@x"));
});
Test("從收件者字串抓 Email", () =>
{
    var e = AddressMatcher.ExtractEmails("陳經理 <chen@example.com.tw>; 'wang@x.com'; 林小姐");
    Eq(2, e.Count);
    Eq("chen@example.com.tw", e[0]);
});

// ---------- 自動整理 ----------
OrganizeSettings ImportantSettings(params string[] addresses)
{
    var s = OrganizeSettings.CreateDefault();
    s.Folders[0].Addresses.AddRange(addresses);
    return s;
}

Test("重要聯絡人的信會移到「重要」", () =>
{
    var store = new DemoMailStore(new DateTime(2026, 12, 5, 12, 0, 0));
    var r = new Organizer(store, ImportantSettings("chen@example.com.tw")).Run();
    Eq(4, r.Done.Count, "移動數");
    var important = store.GetMails(store.InboxPath + "\\重要", 100);
    Eq(4, important.Count, "重要資料夾");
    True(important.All(m => m.SenderEmail == "chen@example.com.tw"), "都是陳經理");
    True(store.GetMails(store.InboxPath, 100).All(m => m.SenderEmail != "chen@example.com.tw"), "收件匣已沒有");
    True(r.Summary().Contains("4 封到「重要」"), r.Summary());
});
Test("整理第二次不會重複搬", () =>
{
    var store = new DemoMailStore(new DateTime(2026, 12, 5));
    var org = new Organizer(store, ImportantSettings("@example.com.tw"));
    org.Run();
    Eq(0, org.Run().Done.Count);
});
Test("已移到「追蹤」「已結案」的信不會被搬回「重要」", () =>
{
    var store = new DemoMailStore(new DateTime(2026, 12, 5));
    var chen = store.GetMails(store.InboxPath, 100).First(m => m.SenderEmail == "chen@example.com.tw");
    store.MoveToOrganizeFolder(chen, "追蹤");
    new Organizer(store, ImportantSettings("chen@example.com.tw")).Run();
    Eq(1, store.GetMails(store.InboxPath + "\\追蹤", 100).Count);
    Eq(3, store.GetMails(store.InboxPath + "\\重要", 100).Count);
});
Test("手動資料夾即使有名單也不會自動整理", () =>
{
    var store = new DemoMailStore(new DateTime(2026, 12, 5));
    var s = ImportantSettings();
    s.Folders[1].Addresses.Add("chen@example.com.tw"); // 追蹤是手動
    Eq(0, new Organizer(store, s).Run().Done.Count);
});
Test("包含寄件備份：我寄給重要聯絡人的信也整理（用名稱或 Email）", () =>
{
    var store = new DemoMailStore(new DateTime(2026, 12, 5));
    var s = ImportantSettings("chen@example.com.tw");
    s.IncludeSent = true;
    var r = new Organizer(store, s).Run();
    // 寄出：報價單與型錄（To 為 Email）。「RE: 11 月對帳單」To 只有名稱，名稱不在規則內所以不算
    Eq(1, r.Done.Count(a => a.Mail.IsSent));
});
Test("複製模式：收件匣保留，且不重複複製", () =>
{
    var dir = TempDir();
    var store = new DemoMailStore(new DateTime(2026, 12, 5));
    var s = ImportantSettings("wang@example-tech.com.tw");
    s.Mode = OrganizeMode.Copy;
    var log = new ProcessedLog(Path.Combine(dir, "copied.txt"));
    Eq(1, new Organizer(store, s, log).Run().Done.Count);
    Eq(1, store.GetMails(store.InboxPath, 100).Count(m => m.SenderEmail == "wang@example-tech.com.tw"), "收件匣保留");
    var log2 = new ProcessedLog(Path.Combine(dir, "copied.txt"));
    Eq(0, new Organizer(store, s, log2).Run().Done.Count, "重開後不重複");
    Eq(1, store.GetMails(store.InboxPath + "\\重要", 100).Count);
});
Test("新信輪詢只看指定時間之後", () =>
{
    var now = new DateTime(2026, 12, 5, 12, 0, 0);
    var store = new DemoMailStore(now);
    var r = new Organizer(store, ImportantSettings("chen@example.com.tw")).Run(onlyAfter: now.AddHours(-2));
    Eq(1, r.Done.Count);
});
Test("移回收件匣", () =>
{
    var store = new DemoMailStore(new DateTime(2026, 12, 5));
    var m = store.GetMails(store.InboxPath, 1)[0];
    store.MoveToOrganizeFolder(m, "已結案");
    store.MoveToInbox(m);
    Eq(0, store.GetMails(store.InboxPath + "\\已結案", 10).Count);
});

// ---------- 往來紀錄 ----------
Test("主旨前綴移除（RE/FW/回覆/轉寄）", () =>
{
    Eq("11 月對帳單", TimelineBuilder.NormalizeSubject("RE: RE: 11 月對帳單"));
    Eq("報價", TimelineBuilder.NormalizeSubject("回覆：FW: 報價"));
    Eq("報價", TimelineBuilder.NormalizeSubject("Fwd[2]: 報價"));
    Eq("Revenue report", TimelineBuilder.NormalizeSubject("Revenue report"));
});
Test("往來紀錄：收與寄都找到，且同主旨串成一串", () =>
{
    var store = new DemoMailStore(new DateTime(2026, 12, 5, 12, 0, 0));
    var chen = store.GetContacts().First(c => c.FullName == "陳經理");
    var all = store.GetMails(store.InboxPath, 500).Concat(store.GetMails(store.SentPath, 500).Select(m => { m.IsSent = true; return m; }));
    var mails = TimelineBuilder.Filter(all, Correspondent.FromContact(chen), new TimelineFilter());
    var stats = TimelineBuilder.Stats(mails);
    Eq(4, stats.Received, "收");
    Eq(2, stats.Sent, "寄");
    var months = TimelineBuilder.Build(mails, groupThreads: true);
    var thread = months.SelectMany(x => x.Entries).Single(e => e.IsThread);
    Eq(3, thread.Mails.Count, "對話串");
    Eq("11 月對帳單", thread.ThreadSubject);
    True(months[0].Year * 100 + months[0].Month >= months[^1].Year * 100 + months[^1].Month, "月份新到舊");
});
Test("往來紀錄：整家公司（網域）", () =>
{
    var store = new DemoMailStore(new DateTime(2026, 12, 5));
    var who = Correspondent.FromDomain("x@example-corp.com.tw", "本公司");
    var mails = TimelineBuilder.Filter(store.GetMails(store.InboxPath, 500), who, new TimelineFilter());
    Eq(2, mails.Count);
});
Test("往來紀錄：只看重要／附件", () =>
{
    var store = new DemoMailStore(new DateTime(2026, 12, 5));
    var chen = Correspondent.FromContact(store.GetContacts().First(c => c.FullName == "陳經理"));
    var inbox = store.GetMails(store.InboxPath, 500);
    Eq(1, TimelineBuilder.Filter(inbox, chen, new TimelineFilter { OnlyImportant = true }).Count);
    Eq(1, TimelineBuilder.Filter(inbox, chen, new TimelineFilter { OnlyAttachments = true }).Count);
});
Test("CSV 匯出：逗號、引號與公式注入處理", () =>
{
    var csv = TimelineExporter.ToCsv(new[]
    {
        new MailItemInfo { Subject = "a,\"b\"", SenderName = "x", SenderEmail = "x@y.com", Time = new DateTime(2026, 1, 2, 3, 4, 0) },
        new MailItemInfo { Subject = "=SUM(1)", IsSent = true, To = "z", Time = new DateTime(2026, 1, 3) },
    });
    True(csv.Contains("\"a,\"\"b\"\"\""), "引號跳脫");
    True(csv.Contains("'=SUM(1)"), "公式注入");
    True(csv.Contains("2026/01/02,03:04,收到"), csv);
});
Test("列印 HTML 會跳脫特殊字元", () =>
{
    var m = new MailItemInfo { Subject = "<script>", Time = DateTime.Now };
    var html = TimelineExporter.ToHtml("測試", TimelineBuilder.Stats(new[] { m }), TimelineBuilder.Build(new[] { m }, true));
    True(html.Contains("&lt;script&gt;") && !html.Contains("<script>"), "跳脫");
});

Test("郵件快取包含整理資料夾與寄件備份", () =>
{
    var store = new DemoMailStore(new DateTime(2026, 12, 5));
    new Organizer(store, ImportantSettings("chen@example.com.tw")).Run();
    var cache = new MailCache(store);
    True(cache.FoldersToScan().Contains(store.InboxPath + "\\重要"), "含重要資料夾");
    var chen = store.GetContacts().First(c => c.FullName == "陳經理");
    var recent = cache.Recent(chen, 10);
    Eq(6, recent.Count, "收4寄2");
    True(recent.Count(m => m.IsSent) == 2, "寄出標記");
});

// ---------- 備份 ----------
Test("ZIP 備份：內容正確、檔名含時間", () =>
{
    var dir = TempDir();
    var src = Path.Combine(dir, "src"); Directory.CreateDirectory(src);
    var f1 = Path.Combine(src, "Outlook.pst"); File.WriteAllBytes(f1, Enumerable.Range(0, 300_000).Select(i => (byte)(i % 7)).ToArray());
    var f2 = Path.Combine(src, "封存 2025.pst"); File.WriteAllText(f2, "archive");
    var progress = new List<int>();
    var entry = new BackupService().Run(new BackupRequest
    {
        Files = { f1, f2 }, Destination = Path.Combine(dir, "out"), Now = new DateTime(2026, 12, 5, 18, 0, 0),
    }, new Progress<BackupProgress>(p => progress.Add(p.Percent)));
    True(entry.Success, entry.Message);
    Eq("Outlook_20261205_180000.zip", Path.GetFileName(entry.ArchivePath));
    True(entry.ArchiveBytes < entry.OriginalBytes, "有壓縮");
    using var zip = ZipFile.OpenRead(entry.ArchivePath);
    Eq(2, zip.Entries.Count);
    using var s = zip.GetEntry("Outlook.pst")!.Open();
    using var ms = new MemoryStream(); s.CopyTo(ms);
    Eq(300_000L, ms.Length);
    True(zip.GetEntry("封存 2025.pst") != null, "中文檔名");
    True(!File.Exists(entry.ArchivePath + ".part"), "暫存檔已清除");
});
Test("備份前檢查：沒選檔案、找不到檔案、要密碼但沒有 7-Zip", () =>
{
    var dir = TempDir();
    var f = Path.Combine(dir, "a.pst"); File.WriteAllText(f, "x");
    True(BackupService.Validate(new BackupRequest { Destination = dir }, null)!.Contains("勾選"), "沒選");
    True(BackupService.Validate(new BackupRequest { Files = { f + "x" }, Destination = dir }, null)!.Contains("找不到"), "找不到");
    True(BackupService.Validate(new BackupRequest { Files = { f }, Destination = dir, Password = "1" }, null)!.Contains("7-Zip"), "密碼");
    True(BackupService.Validate(new BackupRequest { Files = { f }, Destination = dir, Format = ArchiveFormat.SevenZip }, null)!.Contains("7-Zip"), "7z");
    Eq<string?>(null, BackupService.Validate(new BackupRequest { Files = { f }, Destination = dir }, null));
});
Test("備份失敗時寫出錯誤訊息，不會丟例外", () =>
{
    var e = new BackupService().Run(new BackupRequest { Files = { "/no/such.pst" }, Destination = TempDir() });
    True(!e.Success && e.Message.Contains("找不到"), e.Message);
});
if (OperatingSystem.IsWindows())
{
    Test("偵測被鎖住的 PST（Windows）", () =>
    {
        var f = Path.Combine(TempDir(), "lock.pst"); File.WriteAllText(f, "x");
        using (new FileStream(f, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            True(BackupService.IsFileLocked(f), "鎖住");
        True(!BackupService.IsFileLocked(f), "解鎖");
    });
}
Test("只保留最近 N 份，不動其他檔案", () =>
{
    var dir = TempDir();
    foreach (var d in new[] { "20261101", "20261108", "20261115", "20261122", "20261129" })
        File.WriteAllText(Path.Combine(dir, $"Outlook_{d}_180000.zip"), "x");
    File.WriteAllText(Path.Combine(dir, "別的檔案.zip"), "x");
    var removed = BackupService.ApplyRetention(dir, "Outlook", 3);
    Eq(2, removed.Count);
    True(!File.Exists(Path.Combine(dir, "Outlook_20261101_180000.zip")), "最舊的刪掉");
    True(File.Exists(Path.Combine(dir, "Outlook_20261129_180000.zip")), "最新的保留");
    True(File.Exists(Path.Combine(dir, "別的檔案.zip")), "其他檔案保留");
});
Test("容量顯示", () =>
{
    Eq("2.3 GB", FormatUtil.Size((long)(2.3 * 1024 * 1024 * 1024)));
    Eq("48.0 KB", FormatUtil.Size(48 * 1024));
    Eq("512 B", FormatUtil.Size(512));
});
Test("排程：每週五 18:00", () =>
{
    var s = new BackupSettings { ScheduleEnabled = true, Frequency = BackupFrequency.Weekly, WeeklyDay = DayOfWeek.Friday, Time = "18:00" };
    Eq(new DateTime(2026, 12, 11, 18, 0, 0), BackupSchedule.NextRun(s, new DateTime(2026, 12, 5, 18, 0, 0)));  // 12/5 是週六
    Eq(new DateTime(2026, 12, 4, 18, 0, 0), BackupSchedule.NextRun(s, new DateTime(2026, 12, 4, 9, 0, 0)));
    True(BackupSchedule.IsDue(s, new DateTime(2026, 11, 27, 18, 5, 0), new DateTime(2026, 12, 4, 18, 1, 0)), "到期");
    True(!BackupSchedule.IsDue(s, new DateTime(2026, 12, 4, 18, 1, 0), new DateTime(2026, 12, 5, 10, 0, 0)), "未到期");
});
Test("排程：每月 31 日遇到小月改成月底；停用時沒有下次", () =>
{
    var s = new BackupSettings { ScheduleEnabled = true, Frequency = BackupFrequency.Monthly, MonthlyDay = 31, Time = "9:30" };
    Eq(new DateTime(2027, 2, 28, 9, 30, 0), BackupSchedule.NextRun(s, new DateTime(2027, 2, 1)));
    s.ScheduleEnabled = false;
    Eq<DateTime?>(null, BackupSchedule.NextRun(s, DateTime.Now));
});
Test("Windows 工作排程器參數", () =>
{
    var s = new BackupSettings { Frequency = BackupFrequency.Weekly, WeeklyDay = DayOfWeek.Friday, Time = "18:00" };
    var a = string.Join(" ", BackupSchedule.SchtasksCreateArgs(s, @"C:\App\OutlookManager.exe"));
    True(a.Contains("/SC WEEKLY /D FRI") && a.Contains("/ST 18:00") && a.Contains("--backup"), a);
    var bad = false;
    try { BackupSchedule.SchtasksCreateArgs(new BackupSettings { Time = "25:99" }, "x"); } catch (ArgumentException) { bad = true; }
    True(bad, "錯誤時間要擋下");
});

// ---------- 設定 ----------
Test("設定存檔與讀回（中文、整理規則）", () =>
{
    var path = Path.Combine(TempDir(), "settings.json");
    var s = new AppSettings { FontLevel = 3 };
    s.Organize.Folders[0].Addresses.Add("chen@example.com.tw");
    s.Organize.Folders.Add(new OrganizeFolder { Name = "客戶A", Addresses = { "@a.com" } });
    s.Backup.Destination = @"D:\備份";
    SettingsStore.Save(s, path);
    True(File.ReadAllText(path).Contains("重要"), "中文不跳脫");
    var r = SettingsStore.Load(path);
    Eq(3, r.FontLevel);
    Eq(4, r.Organize.Folders.Count);
    Eq("chen@example.com.tw", r.Organize.Folders[0].Addresses[0]);
    Eq(@"D:\備份", r.Backup.Destination);
    Eq(OrganizeKind.Manual, r.Organize.Folders[1].Kind);
});
Test("設定檔損壞時改用預設值並保留壞檔", () =>
{
    var path = Path.Combine(TempDir(), "settings.json");
    File.WriteAllText(path, "{ 壞掉");
    var r = SettingsStore.Load(path);
    Eq(1, r.FontLevel);
    Eq("重要", r.Organize.Folders[0].Name);
    True(File.Exists(path + ".bad"), "保留壞檔");
});
Test("字型等級超出範圍會被修正", () =>
{
    var path = Path.Combine(TempDir(), "settings.json");
    File.WriteAllText(path, "{\"FontLevel\": 99}");
    Eq(4, SettingsStore.Load(path).FontLevel);
});

// ---------- 執行 ----------
var failed = 0;
foreach (var (name, body) in tests)
{
    try { body(); Console.WriteLine($"  通過  {name}"); }
    catch (Exception ex) { failed++; Console.WriteLine($"✗ 失敗  {name}\n        {ex.Message}"); }
}
Console.WriteLine($"\n共 {tests.Count} 項，通過 {tests.Count - failed}，失敗 {failed}");
return failed == 0 ? 0 : 1;
