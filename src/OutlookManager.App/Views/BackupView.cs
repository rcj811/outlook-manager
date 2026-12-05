using System.Diagnostics;
using OutlookManager.App.Outlook;
using OutlookManager.App.Ui;
using OutlookManager.Core;

namespace OutlookManager.App.Views;

/// <summary>備份與壓縮 PST。</summary>
public sealed class BackupView : UserControl, IAppView
{
    private readonly AppState _s;
    private BackupSettings B => _s.Settings.Backup;

    private readonly FlowLayoutPanel _warning = Theme.Flow();
    private readonly CheckedListBox _files = new() { CheckOnClick = true, IntegralHeight = false, Height = 130, Dock = DockStyle.Fill, BorderStyle = BorderStyle.FixedSingle };
    private readonly Label _total = Theme.Label("", bold: true);
    private readonly RadioButton _full = new() { Text = "完整複製 PST 檔（需要先關閉 Outlook）", AutoSize = true };
    private readonly RadioButton _range = new() { Text = "只匯出日期範圍內的信件成新的 PST（Outlook 不用關）：", AutoSize = true };
    private readonly DateTimePicker _from = new() { Format = DateTimePickerFormat.Custom, CustomFormat = "yyyy/MM/dd", Width = 130 };
    private readonly DateTimePicker _to = new() { Format = DateTimePickerFormat.Custom, CustomFormat = "yyyy/MM/dd", Width = 130 };
    private readonly RadioButton _zip = new() { Text = "ZIP", AutoSize = true };
    private readonly RadioButton _7z = new() { Text = "7z（壓得更小，需安裝 7-Zip）", AutoSize = true };
    private readonly TextBox _password = new() { UseSystemPasswordChar = true, Width = 220, PlaceholderText = "不填就不加密碼" };
    private readonly Label _sevenZip = Theme.Label("", Theme.Muted, scale: 0.9f);
    private readonly TextBox _dest = new() { Width = 360 };
    private readonly NumericUpDown _keep = new() { Minimum = 1, Maximum = 99, Width = 70 };
    private readonly CheckBox _schedule = new() { Text = "啟用自動排程（使用 Windows 工作排程器，程式沒開也會備份）", AutoSize = true };
    private readonly ComboBox _freq = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 90 };
    private readonly ComboBox _weekday = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 90 };
    private readonly NumericUpDown _monthDay = new() { Minimum = 1, Maximum = 28, Width = 60 };
    private readonly TextBox _time = new() { Width = 70 };
    private readonly CheckBox _autoClose = new() { Text = "排程備份時，如果 Outlook 開著就自動關閉（否則該次略過）", AutoSize = true };
    private readonly Button _run;
    private readonly Button _cancel;
    private readonly ProgressBar _progress = new() { Width = 360, Height = 18, Visible = false };
    private readonly Label _progressText = Theme.Label("", Theme.Muted);
    private readonly DataGridView _history = Theme.Grid();
    private CancellationTokenSource? _cts;
    private bool _loaded;

    public BackupView(AppState state)
    {
        _s = state;
        BackColor = Theme.Background;
        AutoScroll = true;
        _run = Theme.Button("立即備份", (_, _) => RunBackup(), primary: true);
        Theme.Bold(_run, 1.15f);
        _run.Padding = new Padding(24, 8, 24, 8);
        _cancel = Theme.Button("取消", (_, _) => _cts?.Cancel());
        _cancel.Visible = false;

        var page = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 1, Padding = new Padding(16) };
        page.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        void Add(Control c) { page.RowStyles.Add(new RowStyle(SizeType.AutoSize)); page.Controls.Add(c); }

        // 警告
        _warning.Dock = DockStyle.Fill;
        _warning.BackColor = Theme.WarningBack;
        _warning.Padding = new Padding(12, 6, 12, 6);
        _warning.Margin = new Padding(0, 0, 0, 10);
        _warning.Controls.Add(Theme.Label("Outlook 目前開啟中", Theme.Warning, bold: true));
        _warning.Controls.Add(Theme.Label("PST 檔在 Outlook 開著時會被鎖住，完整備份前需要先關閉 Outlook（按「立即備份」時會詢問你）。", Theme.Warning));
        Add(_warning);

        // 1. 資料檔
        var s1 = Section("1. 選擇要備份的資料檔");
        s1.Controls.Add(Theme.Label("程式會自動找出 Outlook 使用中的資料檔。OST 是 Exchange／IMAP 的快取，通常不需要備份。", Theme.Muted, scale: 0.9f));
        s1.Controls.Add(_files);
        var r1 = Theme.Flow();
        r1.Controls.Add(_total);
        r1.Controls.Add(Theme.Button("重新偵測", (_, _) => LoadFiles()));
        r1.Controls.Add(Theme.Button("加入其他 PST…", (_, _) => AddPst()));
        s1.Controls.Add(r1);
        _files.ItemCheck += (_, _) => BeginInvoke(UpdateTotal);
        Add(s1);

        // 2. 備份方式
        var s2 = Section("2. 備份方式");
        s2.Controls.Add(_full);
        var rr = Theme.Flow();
        rr.Controls.Add(_range);
        rr.Controls.Add(_from);
        rr.Controls.Add(Theme.Label("～"));
        rr.Controls.Add(_to);
        s2.Controls.Add(rr);
        var g = new TableLayoutPanel { AutoSize = true, ColumnCount = 2, Margin = new Padding(0, 8, 0, 0) };
        void Opt(string label, Control c) { g.Controls.Add(Theme.Label(label, bold: true)); g.Controls.Add(c); }
        var fmt = Theme.Flow(); fmt.Controls.Add(_zip); fmt.Controls.Add(_7z);
        Opt("壓縮格式", fmt);
        var pw = Theme.Flow(); pw.Controls.Add(_password); pw.Controls.Add(_sevenZip);
        Opt("壓縮密碼", pw);
        var dest = Theme.Flow(); dest.Controls.Add(_dest);
        dest.Controls.Add(Theme.Button("瀏覽…", (_, _) => Browse()));
        dest.Controls.Add(Theme.Button("開啟資料夾", (_, _) => OpenFolder(_dest.Text)));
        Opt("存放位置", dest);
        var keep = Theme.Flow(); keep.Controls.Add(Theme.Label("只保留最近")); keep.Controls.Add(_keep); keep.Controls.Add(Theme.Label("份，較舊的自動刪除"));
        Opt("保留份數", keep);
        s2.Controls.Add(g);
        Add(s2);

        // 3. 排程
        var s3 = Section("3. 自動排程");
        s3.Controls.Add(_schedule);
        var sc = Theme.Flow();
        sc.Controls.Add(_freq); sc.Controls.Add(_weekday); sc.Controls.Add(Theme.Label("每月")); sc.Controls.Add(_monthDay); sc.Controls.Add(Theme.Label("日　時間"));
        sc.Controls.Add(_time);
        sc.Controls.Add(Theme.Button("套用排程", (_, _) => ApplySchedule()));
        s3.Controls.Add(sc);
        s3.Controls.Add(_autoClose);
        Add(s3);

        // 執行
        var run = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, BackColor = Color.White, Padding = new Padding(14), Margin = new Padding(0, 0, 0, 12) };
        run.Controls.Add(_run);
        run.Controls.Add(Theme.Button("儲存設定", (_, _) => { SaveFromUi(); (FindForm() as MainForm)?.SetStatus("備份設定已儲存"); }));
        run.Controls.Add(_cancel);
        var prog = Theme.Flow(FlowDirection.TopDown, false);
        prog.Margin = new Padding(16, 4, 3, 3);
        prog.Controls.Add(_progress);
        prog.Controls.Add(_progressText);
        run.Controls.Add(prog);
        Add(run);

        // 紀錄
        var s4 = Section("備份紀錄");
        _history.Dock = DockStyle.None;
        _history.Height = 220;
        _history.Width = 900;
        _history.Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top;
        _history.Columns.Add(Theme.Col("時間", width: 160));
        _history.Columns.Add(Theme.Col("備份檔", 50));
        _history.Columns.Add(Theme.Col("原始大小", width: 100));
        _history.Columns.Add(Theme.Col("壓縮後", width: 100));
        _history.Columns.Add(Theme.Col("結果", 30));
        _history.CellDoubleClick += (_, e) =>
        {
            if (e.RowIndex >= 0 && _history.Rows[e.RowIndex].Tag is BackupHistoryEntry h && File.Exists(h.ArchivePath))
                Process.Start("explorer.exe", $"/select,\"{h.ArchivePath}\"");
        };
        s4.Controls.Add(_history);
        s4.Controls.Add(Theme.Label("雙擊紀錄可開啟備份檔所在資料夾。還原：把 ZIP 解壓縮後，在 Outlook「檔案 → 開啟和匯出 → 開啟 Outlook 資料檔」選擇 PST。", Theme.Muted, scale: 0.9f));
        Add(s4);

        Controls.Add(page);
        Resize += (_, _) => _history.Width = Math.Max(500, ClientSize.Width - 80);

        _freq.Items.AddRange(new object[] { "每天", "每週", "每月" });
        foreach (var d in new[] { "週日", "週一", "週二", "週三", "週四", "週五", "週六" }) _weekday.Items.Add(d);
        _freq.SelectedIndexChanged += (_, _) => UpdateScheduleUi();
        _range.CheckedChanged += (_, _) => UpdateModeUi();
        _7z.CheckedChanged += (_, _) => UpdateSevenZipLabel();
        _password.TextChanged += (_, _) => UpdateSevenZipLabel();
    }

    private static FlowLayoutPanel Section(string title)
    {
        var box = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.TopDown,
            WrapContents = false,
            AutoSize = true,
            Dock = DockStyle.Fill,
            BackColor = Color.White,
            Padding = new Padding(14, 10, 14, 10),
            Margin = new Padding(0, 0, 0, 12),
        };
        box.Controls.Add(Theme.Label(title, bold: true, scale: 1.15f));
        return box;
    }

    public void OnActivated()
    {
        if (!_loaded)
        {
            _loaded = true;
            LoadUi();
            LoadFiles();
        }
        _warning.Visible = OutlookDetector.IsRunning("OUTLOOK") && !_range.Checked;
        LoadHistory();
    }

    public void ApplyFont()
    {
        Theme.FitGridRows(_history);
        _files.ItemHeight = Font.Height + 4;
    }

    private void LoadUi()
    {
        if (string.IsNullOrWhiteSpace(B.Destination))
            B.Destination = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "Outlook 備份");
        _full.Checked = !B.ExportRange;
        _range.Checked = B.ExportRange;
        _from.Value = B.RangeFrom < _from.MinDate ? DateTime.Today.AddYears(-1) : B.RangeFrom;
        _to.Value = B.RangeTo < _to.MinDate ? DateTime.Today : B.RangeTo;
        _zip.Checked = B.Format == ArchiveFormat.Zip;
        _7z.Checked = B.Format == ArchiveFormat.SevenZip;
        _password.Text = BackupRunner.UnprotectPassword(B.ProtectedPassword);
        _dest.Text = B.Destination;
        _keep.Value = Math.Clamp(B.KeepCount, 1, 99);
        _schedule.Checked = B.ScheduleEnabled;
        _freq.SelectedIndex = (int)B.Frequency;
        _weekday.SelectedIndex = (int)B.WeeklyDay;
        _monthDay.Value = Math.Clamp(B.MonthlyDay, 1, 28);
        _time.Text = B.Time;
        _autoClose.Checked = B.AutoCloseOutlook;
        UpdateScheduleUi();
        UpdateModeUi();
        UpdateSevenZipLabel();
    }

    private void SaveFromUi()
    {
        B.ExportRange = _range.Checked;
        B.RangeFrom = _from.Value.Date;
        B.RangeTo = _to.Value.Date;
        B.Format = _7z.Checked ? ArchiveFormat.SevenZip : ArchiveFormat.Zip;
        B.ProtectedPassword = BackupRunner.ProtectPassword(_password.Text);
        B.Destination = _dest.Text.Trim();
        B.KeepCount = (int)_keep.Value;
        B.ScheduleEnabled = _schedule.Checked;
        B.Frequency = (BackupFrequency)Math.Max(0, _freq.SelectedIndex);
        B.WeeklyDay = (DayOfWeek)Math.Max(0, _weekday.SelectedIndex);
        B.MonthlyDay = (int)_monthDay.Value;
        B.Time = _time.Text.Trim();
        B.AutoCloseOutlook = _autoClose.Checked;
        B.SelectedFiles = _files.CheckedItems.Cast<FileItem>().Select(f => f.Info.FilePath).ToList();
        _s.SaveSettings();
    }

    private void UpdateScheduleUi()
    {
        _weekday.Visible = _freq.SelectedIndex == 1;
        _monthDay.Enabled = _freq.SelectedIndex == 2;
    }

    private void UpdateModeUi()
    {
        _from.Enabled = _to.Enabled = _range.Checked;
        _files.Enabled = _full.Checked;
        _warning.Visible = _loaded && _full.Checked && OutlookDetector.IsRunning("OUTLOOK");
    }

    private void UpdateSevenZipLabel()
    {
        var need = _7z.Checked || _password.Text.Length > 0;
        var exe = BackupService.FindSevenZip(B.SevenZipPath);
        _sevenZip.Text = !need ? "" : exe != null ? "已找到 7-Zip" : "需要安裝 7-Zip（www.7-zip.org）才能加密碼或用 7z 格式";
        _sevenZip.ForeColor = exe != null ? Theme.Success : Theme.Danger;
    }

    private sealed record FileItem(DataFileInfo Info)
    {
        public override string ToString() =>
            $"{Info.DisplayName}　{FormatUtil.Size(Info.SizeBytes)}　{Info.FilePath}" + (Info.IsOst ? "　（OST 快取檔）" : "");
    }

    private void LoadFiles()
    {
        var files = new List<DataFileInfo>();
        Theme.Busy(this, "偵測資料檔", () => files = _s.Store.GetDataFiles().ToList());
        foreach (var extra in B.SelectedFiles.Where(p => files.All(f => !string.Equals(f.FilePath, p, StringComparison.OrdinalIgnoreCase)) && File.Exists(p)))
            files.Add(new DataFileInfo { DisplayName = Path.GetFileNameWithoutExtension(extra), FilePath = extra, SizeBytes = new FileInfo(extra).Length });
        _files.Items.Clear();
        foreach (var f in files)
        {
            var check = B.SelectedFiles.Count == 0 ? !f.IsOst : B.SelectedFiles.Contains(f.FilePath, StringComparer.OrdinalIgnoreCase);
            _files.Items.Add(new FileItem(f), check);
        }
        if (files.Count == 0) _total.Text = _s.IsDemo ? "示範模式沒有資料檔" : "沒有找到 PST／OST 資料檔";
        else UpdateTotal();
    }

    private void UpdateTotal()
    {
        var sel = _files.CheckedItems.Cast<FileItem>().ToList();
        _total.Text = $"已選 {sel.Count} 個檔案，合計 {FormatUtil.Size(sel.Sum(f => Math.Max(0, f.Info.SizeBytes)))}";
    }

    private void AddPst()
    {
        using var dlg = new OpenFileDialog { Filter = "Outlook 資料檔|*.pst", Multiselect = true };
        if (dlg.ShowDialog(FindForm()) != DialogResult.OK) return;
        foreach (var f in dlg.FileNames)
            _files.Items.Add(new FileItem(new DataFileInfo { DisplayName = Path.GetFileNameWithoutExtension(f), FilePath = f, SizeBytes = new FileInfo(f).Length }), true);
        UpdateTotal();
    }

    private void Browse()
    {
        using var dlg = new FolderBrowserDialog { SelectedPath = _dest.Text, Description = "選擇備份存放位置" };
        if (dlg.ShowDialog(FindForm()) == DialogResult.OK) _dest.Text = dlg.SelectedPath;
    }

    private void OpenFolder(string path)
    {
        try
        {
            Directory.CreateDirectory(path);
            Process.Start("explorer.exe", $"\"{path}\"");
        }
        catch (Exception ex) { Theme.Error(FindForm(), "無法開啟資料夾", ex); }
    }

    private void ApplySchedule()
    {
        SaveFromUi();
        if (B.ScheduleEnabled && !BackupSchedule.TryParseTime(B.Time, out _)) { Theme.Info(FindForm(), "時間格式請輸入例如 18:00"); return; }
        if (B.ScheduleEnabled && !B.ExportRange && B.SelectedFiles.Count == 0) { Theme.Info(FindForm(), "請先勾選要備份的資料檔"); return; }
        try
        {
            var (ok, msg) = BackupRunner.ApplySchedule(B);
            if (ok)
            {
                var next = BackupSchedule.NextRun(B, DateTime.Now);
                Theme.Info(FindForm(), msg + (next.HasValue ? $"\n下次備份：{next:yyyy/MM/dd（ddd）HH:mm}" : ""));
            }
            else Theme.Error(FindForm(), "設定排程失敗：\n" + msg);
        }
        catch (Exception ex) { Theme.Error(FindForm(), "設定排程失敗", ex); }
    }

    private async void RunBackup()
    {
        SaveFromUi();
        var com = _s.Com;
        string? tempPst = null;
        var closedOutlook = false;
        List<string> files;
        _run.Enabled = false;
        try
        {
            if (B.ExportRange)
            {
                if (com == null) { Theme.Info(FindForm(), "示範模式無法匯出日期範圍"); return; }
                if (_to.Value.Date < _from.Value.Date) { Theme.Info(FindForm(), "結束日期不能早於開始日期"); return; }
                ShowProgress("用 Outlook 匯出日期範圍內的信件…", 0);
                Cursor = Cursors.WaitCursor;
                tempPst = BackupRunner.ExportRange(com, B, new Progress<string>(t => _progressText.Text = t));
                Cursor = Cursors.Default;
                files = new() { tempPst };
            }
            else
            {
                files = B.SelectedFiles.ToList();
                if (files.Count == 0) { Theme.Info(FindForm(), "請至少勾選一個資料檔"); return; }
                if (files.Any(f => File.Exists(f) && BackupService.IsFileLocked(f)))
                {
                    if (com == null) { Theme.Info(FindForm(), "檔案被鎖住，請先關閉 Outlook"); return; }
                    if (!Theme.Confirm(FindForm(), "PST 檔被 Outlook 鎖住，需要先關閉 Outlook 才能備份。\n\n要現在關閉 Outlook 嗎？（備份完成後會自動重新開啟）")) return;
                    ShowProgress("正在關閉 Outlook…", 0);
                    Cursor = Cursors.WaitCursor;
                    closedOutlook = true;
                    com.RequestQuit();
                    var ok = await Task.Run(() => OutlookComStore.WaitForExit(TimeSpan.FromSeconds(45)));
                    Cursor = Cursors.Default;
                    if (!ok)
                    {
                        Theme.Error(FindForm(), "Outlook 沒有完全關閉（可能有開著的郵件視窗或對話框），請手動關閉 Outlook 後再試一次。");
                        return;
                    }
                }
            }

            var req = BackupRunner.BuildRequest(B, files);
            _cts = new CancellationTokenSource();
            _cancel.Visible = true;
            var progress = new Progress<BackupProgress>(p => ShowProgress(p.Message, p.Percent));
            var entry = await Task.Run(() => new BackupService().Run(req, progress, _cts.Token));
            BackupHistoryStore.Append(entry);
            LoadHistory();
            ShowProgress(entry.Success ? $"完成：{Path.GetFileName(entry.ArchivePath)}（{FormatUtil.Size(entry.ArchiveBytes)}）" : "失敗：" + entry.Message, entry.Success ? 100 : 0);
            (FindForm() as MainForm)?.SetStatus(entry.Success ? "備份完成" : "備份失敗：" + entry.Message);
            if (!entry.Success) Theme.Error(FindForm(), "備份失敗：" + entry.Message);
        }
        catch (Exception ex)
        {
            ShowProgress("失敗：" + ex.Message, 0);
            Theme.Error(FindForm(), "備份失敗", ex);
        }
        finally
        {
            Cursor = Cursors.Default;
            _cancel.Visible = false;
            _run.Enabled = true;
            if (tempPst != null) try { File.Delete(tempPst); } catch { }
            if (closedOutlook && com != null) Reconnect(com);
        }
    }

    private void Reconnect(OutlookComStore com)
    {
        try
        {
            if (!string.IsNullOrEmpty(_s.Detection.ClassicPath))
                Process.Start(new ProcessStartInfo(_s.Detection.ClassicPath) { UseShellExecute = true });
            // 等 Outlook 啟動後再連線
            for (var i = 0; i < 40 && !OutlookDetector.IsRunning("OUTLOOK"); i++) { Thread.Sleep(250); Application.DoEvents(); }
            com.Connect();
            _s.NotifyMailChanged();
        }
        catch (Exception ex)
        {
            Theme.Error(FindForm(), "重新連線 Outlook 失敗，請重新開啟本程式。", ex);
        }
    }

    private void ShowProgress(string text, int percent)
    {
        _progress.Visible = true;
        _progress.Value = Math.Clamp(percent, 0, 100);
        _progressText.Text = text;
    }

    private void LoadHistory()
    {
        _history.Rows.Clear();
        foreach (var h in BackupHistoryStore.Load())
        {
            var i = _history.Rows.Add(h.Time.ToString("yyyy/MM/dd HH:mm") + (h.Scheduled ? "（排程）" : ""),
                string.IsNullOrEmpty(h.ArchivePath) ? "—" : Path.GetFileName(h.ArchivePath),
                h.OriginalBytes > 0 ? FormatUtil.Size(h.OriginalBytes) : "—",
                h.ArchiveBytes > 0 ? FormatUtil.Size(h.ArchiveBytes) : "—",
                h.Message);
            _history.Rows[i].Tag = h;
            _history.Rows[i].DefaultCellStyle.ForeColor = h.Success ? Theme.Success : Theme.Danger;
        }
    }
}
