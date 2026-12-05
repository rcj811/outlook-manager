using OutlookManager.App.Ui;
using OutlookManager.App.Views;
using OutlookManager.Core;

namespace OutlookManager.App;

/// <summary>每個主畫面（郵件、聯絡人…）都實作這個介面。</summary>
public interface IAppView
{
    /// <summary>切換到這個畫面時呼叫。</summary>
    void OnActivated();
    /// <summary>字型大小改變後呼叫（調整列高等）。</summary>
    void ApplyFont();
}

public sealed class MainForm : Form
{
    private readonly AppState _s;
    private readonly Panel _content = new() { Dock = DockStyle.Fill, BackColor = Theme.Background };
    private readonly Dictionary<string, Button> _nav = new();
    private readonly Dictionary<string, Func<Control>> _factories;
    private readonly Dictionary<string, Control> _views = new();
    private readonly Label _fontLabel = new() { AutoSize = true, ForeColor = Color.White, Margin = new Padding(4, 12, 4, 4) };
    private readonly Label _statusMode = Theme.Label("");
    private readonly Label _statusMessage = Theme.Label("", bold: true);
    private readonly Label _statusRight = Theme.Label("", Theme.Muted);
    private readonly System.Windows.Forms.Timer _pollTimer = new() { Interval = 60_000 };
    private DateTime _lastPoll = DateTime.Now;
    private string _current = "";
    private string _fontKey = "";

    private string FontKey() => $"{_s.Settings.FontLevel}|{_s.Settings.FontFamily}";

    public MainForm(AppState state)
    {
        _s = state;
        Text = "Outlook 郵件管家";
        StartPosition = FormStartPosition.CenterScreen;
        Size = new Size(1320, 860);
        MinimumSize = new Size(960, 620);
        AutoScaleMode = AutoScaleMode.Dpi;
        BackColor = Theme.Background;
        KeyPreview = true;
        Font = MakeFont();
        try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

        _factories = new()
        {
            ["mail"] = () => new MailView(_s),
            ["contacts"] = () => new ContactsView(_s),
            ["timeline"] = () => new TimelineView(_s),
            ["backup"] = () => new BackupView(_s),
            ["organize"] = () => new OrganizeView(_s),
            ["settings"] = () => new SettingsView(_s),
        };

        Controls.Add(_content);
        Controls.Add(BuildStatusBar());
        Controls.Add(BuildHeader());

        _s.SettingsChanged += (_, _) =>
        {
            // 只有字型相關設定改變時才重新套用（避免每次存設定都重排版面）
            var key = FontKey();
            if (key != _fontKey) ApplyFont();
        };
        _s.ShowHistoryRequested += (_, c) =>
        {
            ShowView("timeline");
            ((TimelineView)_views["timeline"]).ShowContact(c);
        };
        _s.MailChanged += (_, _) => UpdateStatusRight();

        _pollTimer.Tick += (_, _) => PollNewMail();
        Shown += (_, _) => OnFirstShown();
        KeyDown += OnKeyDown;
        FormClosing += (_, _) => _s.SaveSettings();

        ShowView("mail");
        ApplyFont();
    }

    private Font MakeFont()
    {
        try { return new Font(_s.Settings.FontFamily, _s.Settings.FontSize); }
        catch { return new Font("Microsoft JhengHei UI", _s.Settings.FontSize); }
    }

    private Control BuildHeader()
    {
        var header = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            BackColor = Theme.Navy,
            ColumnCount = 3,
            RowCount = 1,
            Padding = new Padding(12, 6, 12, 6),
        };
        header.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        header.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

        var title = Theme.Label("Outlook 郵件管家", Color.White, bold: true, scale: 1.15f);
        title.Margin = new Padding(0, 8, 24, 0);
        header.Controls.Add(title, 0, 0);

        var nav = Theme.Flow();
        foreach (var (key, text) in new[] { ("mail", "郵件"), ("contacts", "聯絡人"), ("timeline", "往來紀錄"), ("backup", "備份"), ("organize", "整理規則"), ("settings", "設定") })
        {
            var b = new Button
            {
                Text = text,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlatStyle = FlatStyle.Flat,
                Padding = new Padding(12, 4, 12, 4),
                Margin = new Padding(2),
                ForeColor = Color.White,
                BackColor = Theme.Navy,
                Cursor = Cursors.Hand,
                UseVisualStyleBackColor = false,
            };
            b.FlatAppearance.BorderSize = 0;
            b.FlatAppearance.MouseOverBackColor = Theme.NavyLight;
            b.Click += (_, _) => ShowView(key);
            _nav[key] = b;
            nav.Controls.Add(b);
        }
        header.Controls.Add(nav, 1, 0);

        var font = Theme.Flow(wrap: false);
        font.BackColor = Theme.NavyLight;
        font.Padding = new Padding(6, 2, 6, 2);
        var fontTitle = Theme.Label("字型", Theme.Hex("#D6E2F2"));
        fontTitle.Margin = new Padding(4, 12, 4, 4);
        font.Controls.Add(fontTitle);
        var smaller = Theme.Bold(Theme.Button("A−", (_, _) => ChangeFont(-1)));
        var bigger = Theme.Bold(Theme.Button("A＋", (_, _) => ChangeFont(+1)));
        smaller.AccessibleName = "縮小字型";
        bigger.AccessibleName = "放大字型";
        Theme.Bold(_fontLabel);
        font.Controls.Add(smaller);
        font.Controls.Add(_fontLabel);
        font.Controls.Add(bigger);
        header.Controls.Add(font, 2, 0);
        return header;
    }

    private Control BuildStatusBar()
    {
        var bar = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            AutoSize = true,
            BackColor = Theme.Hex("#E3E8EF"),
            Padding = new Padding(10, 2, 10, 2),
            WrapContents = true,
        };
        bar.Controls.Add(_statusMode);
        bar.Controls.Add(_statusMessage);
        bar.Controls.Add(_statusRight);
        _statusMode.Text = "● " + _s.Store.Description;
        _statusMode.ForeColor = _s.IsDemo ? Theme.Warning : Theme.Success;
        if (_s.Detection.NewRunning || _s.Detection.NewToggleOn)
            _statusRight.Text = "偵測到新版 Outlook：本程式讀取的是傳統版 Outlook 的資料";
        return bar;
    }

    private void UpdateStatusRight()
    {
        var last = BackupHistoryStore.Load().FirstOrDefault(h => h.Success);
        var text = last == null ? "尚未備份" : $"上次備份：{last.Time:MM/dd HH:mm}";
        if (_s.Detection.NewRunning || _s.Detection.NewToggleOn) text += "　｜　偵測到新版 Outlook，本程式讀取傳統版的資料";
        _statusRight.Text = text;
    }

    public void SetStatus(string message) => _statusMessage.Text = message;

    internal void ShowViewForTest(string key) => ShowView(key);

    private void ShowView(string key)
    {
        if (!_views.TryGetValue(key, out var view))
        {
            view = _factories[key]();
            view.Dock = DockStyle.Fill;
            _views[key] = view;
            _content.Controls.Add(view);
            Theme.ApplyFonts(view, Font);
            (view as IAppView)?.ApplyFont();
        }
        foreach (var (k, b) in _nav)
        {
            var active = k == key;
            b.BackColor = active ? Color.White : Theme.Navy;
            b.ForeColor = active ? Theme.Navy : Color.White;
            b.FlatAppearance.MouseOverBackColor = active ? Color.White : Theme.NavyLight;
        }
        view.BringToFront();
        view.Visible = true;
        foreach (var other in _views.Values.Where(v => v != view)) other.Visible = false;
        _current = key;
        (view as IAppView)?.OnActivated();
    }

    private void ChangeFont(int delta)
    {
        var level = Math.Clamp(_s.Settings.FontLevel + delta, 0, AppSettings.FontSizes.Length - 1);
        if (level == _s.Settings.FontLevel) return;
        _s.Settings.FontLevel = level;
        _s.SaveSettings(); // 會觸發 ApplyFont
    }

    private void ApplyFont()
    {
        SuspendLayout();
        _fontKey = FontKey();
        Font = MakeFont();
        _fontLabel.Text = AppSettings.FontLevelNames[_s.Settings.FontLevel];
        Theme.ApplyFonts(this, Font);
        foreach (var v in _views.Values.OfType<IAppView>()) v.ApplyFont();
        ResumeLayout(true);
    }

    private void OnKeyDown(object? sender, KeyEventArgs e)
    {
        if (!e.Control) return;
        if (e.KeyCode is Keys.Oemplus or Keys.Add) { ChangeFont(+1); e.Handled = true; }
        if (e.KeyCode is Keys.OemMinus or Keys.Subtract) { ChangeFont(-1); e.Handled = true; }
    }

    private void OnFirstShown()
    {
        UpdateStatusRight();
        if (_s.Settings.Organize.RunOnStartup)
        {
            try
            {
                Cursor = Cursors.WaitCursor;
                var r = _s.RunOrganizer();
                SetStatus("開啟時自動整理：" + r.Summary().Replace("已整理：", ""));
            }
            catch (Exception ex) { SetStatus("自動整理失敗：" + ex.Message); }
            finally { Cursor = Cursors.Default; }
        }
        _lastPoll = DateTime.Now;
        _pollTimer.Start();
    }

    /// <summary>程式開著時，每分鐘整理一次新進的信。</summary>
    private void PollNewMail()
    {
        if (!_s.Settings.Organize.RunOnNewMail) return;
        if (_s.Com is { IsConnected: false }) return;
        var since = _lastPoll.AddMinutes(-2);
        _lastPoll = DateTime.Now;
        try
        {
            var r = _s.RunOrganizer(since);
            if (r.Done.Count > 0) SetStatus($"{DateTime.Now:HH:mm} 新信自動整理：" + r.Summary().Replace("已整理：", ""));
        }
        catch { /* Outlook 忙碌時略過，下次再試 */ }
    }
}
