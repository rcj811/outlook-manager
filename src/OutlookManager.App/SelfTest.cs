using OutlookManager.App.Forms;
using OutlookManager.App.Outlook;
using OutlookManager.App.Ui;
using OutlookManager.Core;

namespace OutlookManager.App;

/// <summary>
/// 自我測試（GitHub Actions 在 Windows 上執行）：用示範資料開啟每個畫面、
/// 切換所有字型大小、整理郵件、開對話框，任何例外都會讓測試失敗。
/// OutlookManager.exe --selftest 結果.log
/// </summary>
internal static class SelfTest
{
    public static int Run(string logPath)
    {
        var lines = new List<string>();
        void Log(string s) { lines.Add($"{DateTime.Now:HH:mm:ss} {s}"); File.WriteAllLines(logPath, lines); }
        Theme.SelfTestLog = Log;
        Application.SetUnhandledExceptionMode(UnhandledExceptionMode.ThrowException);
        try
        {
            var settingsPath = Path.Combine(Path.GetTempPath(), "om-selftest-settings.json");
            var settings = new AppSettings();
            settings.Organize.Folders[0].Addresses.Add("chen@example.com.tw");
            var store = new DemoMailStore();
            var detection = OutlookDetector.Detect();
            Log("偵測：" + detection.Summary());
            var state = new AppState(store, settings, detection);

            using var form = new MainForm(state);
            form.Show();
            Pump();
            Check(store.GetMails(store.InboxPath + "\\重要", 100).Count == 4, "開啟時自動整理：陳經理 4 封移到「重要」");

            var shots = Path.Combine(Path.GetDirectoryName(Path.GetFullPath(logPath))!, "selftest-shots");
            Directory.CreateDirectory(shots);
            void Shot(string name)
            {
                using var bmp = new Bitmap(form.Width, form.Height);
                form.DrawToBitmap(bmp, new Rectangle(0, 0, form.Width, form.Height));
                bmp.Save(Path.Combine(shots, name + ".png"), System.Drawing.Imaging.ImageFormat.Png);
            }
            form.Size = new Size(1320, 860);
            Pump();
            foreach (var key in new[] { "mail", "contacts", "timeline", "backup", "organize", "settings", "mail" })
            {
                form.ShowViewForTest(key);
                Pump();
                Shot("1_" + key);
                Log("畫面 OK：" + key);
            }

            for (var level = 0; level < AppSettings.FontSizes.Length; level++)
            {
                settings.FontLevel = level;
                state.SaveSettings();
                foreach (var key in new[] { "mail", "contacts", "timeline", "organize" }) { form.ShowViewForTest(key); Pump(); if (level is 0 or 4) Shot($"2_font{level}_{key}"); }
                Log($"字型等級 {AppSettings.FontLevelNames[level]} OK");
            }
            settings.FontLevel = 1;
            state.SaveSettings();

            // 右鍵整理：把收件匣第一封移到「已結案」
            var first = store.GetMails(store.InboxPath, 1)[0];
            state.MoveTo(first, settings.Organize.Folders[2]);
            Pump();
            Check(store.GetMails(store.InboxPath + "\\已結案", 10).Count == 1, "移到「已結案」");

            // 往來紀錄
            var chen = state.Contacts.First(c => c.FullName == "陳經理");
            state.ShowHistory(chen);
            Pump();
            Shot("3_timeline_chen");
            Log("往來紀錄 OK");

            // 對話框
            using (var c = new ComposeForm(state, new OutgoingMail { To = { "chen@example.com.tw" }, Subject = "測試" }))
            {
                c.Font = form.Font;
                c.Show(); Pump();
                using var bmp = new Bitmap(c.Width, c.Height);
                c.DrawToBitmap(bmp, new Rectangle(0, 0, c.Width, c.Height));
                bmp.Save(Path.Combine(shots, "4_compose.png"));
                c.Close();
            }
            using (var c = new ContactEditForm(chen, new[] { "客戶" })) { c.Show(); Pump(); c.Close(); }
            using (var c = new ContactPickerForm(state.Contacts, "測試")) { c.Show(); Pump(); c.Close(); }
            Log("對話框 OK");

            // 寄信（示範模式存在記憶體）
            store.Send(new OutgoingMail { To = { "chen@example.com.tw" }, Subject = "自我測試" });
            Check(store.SentMails.Count == 1, "寄信");

            form.Close();
            Pump();
            try { File.Delete(settingsPath); } catch { }
            Log("全部通過");
            return 0;
        }
        catch (Exception ex)
        {
            Log("失敗：" + ex);
            return 1;
        }

        void Check(bool ok, string what)
        {
            if (!ok) throw new Exception("檢查失敗：" + what);
            Log("檢查通過：" + what);
        }
    }

    private static void Pump()
    {
        for (var i = 0; i < 5; i++) { Application.DoEvents(); Thread.Sleep(30); }
    }
}
