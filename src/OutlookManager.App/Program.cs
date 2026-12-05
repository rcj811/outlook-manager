using OutlookManager.App.Outlook;
using OutlookManager.Core;

namespace OutlookManager.App;

internal static class Program
{
    /// <summary>
    /// 參數：
    ///   --backup  由 Windows 工作排程器呼叫，不開視窗直接備份
    ///   --demo    強制以示範模式開啟
    /// </summary>
    [STAThread]
    private static int Main(string[] args)
    {
        ApplicationConfiguration.Initialize();

        var selfTest = Array.FindIndex(args, a => a.Equals("--selftest", StringComparison.OrdinalIgnoreCase));
        if (selfTest >= 0)
            return SelfTest.Run(args.Length > selfTest + 1 ? args[selfTest + 1] : "selftest.log");

        Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
        Application.ThreadException += (_, e) => Ui.Theme.Error(null, "發生未預期的錯誤", e.Exception);

        var settings = SettingsStore.Load();

        if (args.Any(a => a.Equals("--backup", StringComparison.OrdinalIgnoreCase)))
            return BackupRunner.RunScheduled(settings);

        using var mutex = new Mutex(true, "OutlookManager_SingleInstance_v1", out var first);
        if (!first)
        {
            Ui.Theme.Info(null, "Outlook 郵件管家已經開啟了。");
            return 0;
        }

        var detection = OutlookDetector.Detect();
        var store = OpenStore(detection, args.Any(a => a.Equals("--demo", StringComparison.OrdinalIgnoreCase)));
        if (store == null) return 0;

        using (store)
        {
            Application.Run(new MainForm(new AppState(store, settings, detection)));
        }
        return 0;
    }

    private static IMailStore? OpenStore(OutlookDetection detection, bool forceDemo)
    {
        if (forceDemo) return new DemoMailStore();

        if (!detection.ClassicInstalled)
        {
            var text = "本程式使用「傳統版 Outlook」作為資料庫，但這台電腦沒有安裝。\n\n" +
                       "偵測結果：" + detection.Summary() + "\n\n" +
                       (detection.NewInstalled
                           ? "新版 Outlook 沒有開放程式介面，無法直接讀取。請安裝 Microsoft 365／Office 的傳統版 Outlook（兩版可以同時存在）。"
                           : "請先安裝 Microsoft 365／Office 的 Outlook。");
            return AskDemo("找不到傳統版 Outlook", text) ? new DemoMailStore() : null;
        }

        while (true)
        {
            try
            {
                var com = new OutlookComStore();
                Cursor.Current = Cursors.WaitCursor;
                com.Connect();
                return com;
            }
            catch (Exception ex)
            {
                var retry = new TaskDialogButton("重試");
                var demo = new TaskDialogButton("以示範模式開啟");
                var exit = new TaskDialogButton("結束");
                var page = new TaskDialogPage
                {
                    Caption = "Outlook 郵件管家",
                    Heading = "無法連線到 Outlook",
                    Text = "請確認 Outlook 可以正常開啟（第一次使用需要先在 Outlook 設定好帳號）。\n\n錯誤訊息：" + ex.Message,
                    Icon = TaskDialogIcon.Warning,
                    Buttons = { retry, demo, exit },
                };
                var r = TaskDialog.ShowDialog(page);
                if (r == retry) continue;
                return r == demo ? new DemoMailStore() : null;
            }
            finally
            {
                Cursor.Current = Cursors.Default;
            }
        }
    }

    private static bool AskDemo(string heading, string text)
    {
        var demo = new TaskDialogButton("以示範模式開啟");
        var exit = new TaskDialogButton("結束");
        var page = new TaskDialogPage
        {
            Caption = "Outlook 郵件管家",
            Heading = heading,
            Text = text,
            Icon = TaskDialogIcon.Warning,
            Buttons = { demo, exit },
        };
        return TaskDialog.ShowDialog(page) == demo;
    }
}
