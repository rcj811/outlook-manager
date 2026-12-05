using OutlookManager.App.Ui;
using OutlookManager.Core;

namespace OutlookManager.App.Views;

/// <summary>顯示設定（字型大小、內文縮放、字型）、郵件範本、簽名、偵測資訊。</summary>
public sealed class SettingsView : UserControl, IAppView
{
    private readonly AppState _s;
    private readonly RadioButton[] _levels = new RadioButton[AppSettings.FontSizes.Length];
    private readonly TrackBar _zoom = new() { Minimum = 80, Maximum = 200, TickFrequency = 10, SmallChange = 5, LargeChange = 10, Width = 320 };
    private readonly Label _zoomLabel = Theme.Label("", bold: true);
    private readonly ComboBox _family = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 260 };
    private readonly Label _preview = Theme.Label("陳經理您好：這是郵件內文的預覽文字。");
    private readonly ListBox _templates = new() { Width = 220, Height = 200, IntegralHeight = false };
    private readonly TextBox _tName = new() { Width = 300 };
    private readonly TextBox _tSubject = new() { Width = 420 };
    private readonly TextBox _tBody = new() { Width = 420, Height = 140, Multiline = true, ScrollBars = ScrollBars.Vertical, AcceptsReturn = true };
    private readonly TextBox _signature = new() { Width = 420, Height = 100, Multiline = true, ScrollBars = ScrollBars.Vertical, AcceptsReturn = true };
    private readonly NumericUpDown _listLimit = new() { Minimum = 100, Maximum = 20000, Increment = 100, Width = 90 };
    private readonly NumericUpDown _historyLimit = new() { Minimum = 500, Maximum = 50000, Increment = 500, Width = 90 };
    private readonly Label _info = Theme.Label("", Theme.Muted);
    private bool _loading;

    public SettingsView(AppState state)
    {
        _s = state;
        BackColor = Theme.Background;
        AutoScroll = true;

        var page = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(16), WrapContents = true };

        // 字型
        var font = Card("字型大小");
        var levels = Theme.Flow();
        for (var i = 0; i < _levels.Length; i++)
        {
            var lv = i;
            _levels[i] = new RadioButton { Text = AppSettings.FontLevelNames[i], AutoSize = true, Margin = new Padding(4, 4, 10, 4) };
            Theme.Role(_levels[i], AppSettings.FontSizes[i] / AppSettings.FontSizes[1]);
            _levels[i].CheckedChanged += (_, _) => { if (_levels[lv].Checked && !_loading) { _s.Settings.FontLevel = lv; _s.SaveSettings(); } };
            levels.Controls.Add(_levels[i]);
        }
        font.Controls.Add(Theme.Label("整個畫面", bold: true));
        font.Controls.Add(levels);
        font.Controls.Add(Theme.Label("郵件內文縮放（可以比畫面再大一點）", bold: true));
        var z = Theme.Flow(); z.Controls.Add(_zoom); z.Controls.Add(_zoomLabel);
        font.Controls.Add(z);
        font.Controls.Add(Theme.Label("字型", bold: true));
        font.Controls.Add(_family);
        var pv = new Panel { AutoSize = true, BackColor = Theme.Side, Padding = new Padding(10), Margin = new Padding(0, 8, 0, 8) };
        pv.Controls.Add(_preview);
        font.Controls.Add(pv);
        font.Controls.Add(Theme.Label("主畫面右上角的 A− / A＋，或 Ctrl＋加號／減號，也能隨時調整，設定會自動記住。", Theme.Muted, scale: 0.9f));
        page.Controls.Add(font.Parent!);

        // 範本與簽名
        var tpl = Card("郵件範本與簽名");
        var tg = new TableLayoutPanel { AutoSize = true, ColumnCount = 2 };
        var tl = Theme.Flow(FlowDirection.TopDown, false);
        tl.Controls.Add(_templates);
        var tb = Theme.Flow();
        tb.Controls.Add(Theme.Button("新增", (_, _) => AddTemplate()));
        tb.Controls.Add(Theme.Button("刪除", (_, _) => DeleteTemplate()));
        tl.Controls.Add(tb);
        tg.Controls.Add(tl, 0, 0);
        var te = Theme.Flow(FlowDirection.TopDown, false);
        te.Controls.Add(Theme.Label("範本名稱")); te.Controls.Add(_tName);
        te.Controls.Add(Theme.Label("主旨")); te.Controls.Add(_tSubject);
        te.Controls.Add(Theme.Label("內文")); te.Controls.Add(_tBody);
        te.Controls.Add(Theme.Button("儲存範本", (_, _) => SaveTemplate(), primary: true));
        tg.Controls.Add(te, 1, 0);
        tpl.Controls.Add(tg);
        tpl.Controls.Add(Theme.Label("簽名（寫新郵件時自動加在最後）", bold: true));
        tpl.Controls.Add(_signature);
        tpl.Controls.Add(Theme.Button("儲存簽名", (_, _) => { _s.Settings.Signature = _signature.Text; _s.SaveSettings(); Status("簽名已儲存"); }));
        page.Controls.Add(tpl.Parent!);

        // 進階與資訊
        var adv = Card("進階");
        var l1 = Theme.Flow(); l1.Controls.Add(Theme.Label("郵件清單每個資料夾最多顯示")); l1.Controls.Add(_listLimit); l1.Controls.Add(Theme.Label("封"));
        var l2 = Theme.Flow(); l2.Controls.Add(Theme.Label("往來紀錄每個資料夾最多讀取")); l2.Controls.Add(_historyLimit); l2.Controls.Add(Theme.Label("封（越多越慢）"));
        adv.Controls.Add(l1);
        adv.Controls.Add(l2);
        adv.Controls.Add(Theme.Label("關於這台電腦", bold: true));
        adv.Controls.Add(_info);
        page.Controls.Add(adv.Parent!);

        Controls.Add(page);

        _zoom.ValueChanged += (_, _) =>
        {
            _zoomLabel.Text = $"{_zoom.Value}%";
            UpdatePreview();
            if (!_loading) { _s.Settings.BodyZoom = _zoom.Value; _s.SaveSettings(); }
        };
        _family.SelectedIndexChanged += (_, _) =>
        {
            if (_loading || _family.SelectedItem is not string f) return;
            _s.Settings.FontFamily = f;
            _s.SaveSettings();
        };
        _templates.SelectedIndexChanged += (_, _) => ShowTemplate();
        _listLimit.ValueChanged += (_, _) => { if (!_loading) { _s.Settings.ListLimit = (int)_listLimit.Value; _s.SaveSettings(); } };
        _historyLimit.ValueChanged += (_, _) =>
        {
            if (_loading) return;
            _s.Settings.HistoryLimit = (int)_historyLimit.Value;
            _s.Cache.LimitPerFolder = _s.Settings.HistoryLimit;
            _s.Cache.Invalidate();
            _s.SaveSettings();
        };
    }

    private static FlowLayoutPanel Card(string title)
    {
        var outer = new Panel { AutoSize = true, BackColor = Color.White, Margin = new Padding(0, 0, 16, 16), Padding = new Padding(16) };
        var box = new FlowLayoutPanel { FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoSize = true, Dock = DockStyle.Fill };
        box.Controls.Add(Theme.Label(title, bold: true, scale: 1.2f));
        outer.Controls.Add(box);
        return box;
    }

    public void OnActivated()
    {
        _loading = true;
        try
        {
            _levels[_s.Settings.FontLevel].Checked = true;
            _zoom.Value = Math.Clamp(_s.Settings.BodyZoom, _zoom.Minimum, _zoom.Maximum);
            _zoomLabel.Text = $"{_zoom.Value}%";
            if (_family.Items.Count == 0)
            {
                var preferred = new[] { "Microsoft JhengHei UI", "Microsoft JhengHei", "微軟正黑體", "Noto Sans TC", "PMingLiU", "新細明體", "DFKai-SB", "標楷體", "Segoe UI" };
                using var fonts = new System.Drawing.Text.InstalledFontCollection();
                var installed = fonts.Families.Select(f => f.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
                foreach (var f in preferred.Where(installed.Contains)) _family.Items.Add(f);
                if (!_family.Items.Contains(_s.Settings.FontFamily)) _family.Items.Insert(0, _s.Settings.FontFamily);
            }
            _family.SelectedItem = _s.Settings.FontFamily;
            _signature.Text = _s.Settings.Signature;
            _listLimit.Value = Math.Clamp(_s.Settings.ListLimit, (int)_listLimit.Minimum, (int)_listLimit.Maximum);
            _historyLimit.Value = Math.Clamp(_s.Settings.HistoryLimit, (int)_historyLimit.Minimum, (int)_historyLimit.Maximum);
            FillTemplates();
            _info.Text = $"資料來源：{_s.Store.Description}\n偵測結果：{_s.Detection.Summary()}\n設定檔：{SettingsStore.DefaultPath}\n版本：{Application.ProductVersion}";
        }
        finally { _loading = false; }
        UpdatePreview();
    }

    public void ApplyFont()
    {
        _templates.Height = Font.Height * 10;
        UpdatePreview();
    }

    private void UpdatePreview()
    {
        var size = Font.Size * _zoom.Value / 100f;
        try { _preview.Font = new Font(_family.SelectedItem as string ?? Font.FontFamily.Name, size); }
        catch { _preview.Font = new Font(Font.FontFamily, size); }
    }

    private void FillTemplates()
    {
        _templates.Items.Clear();
        foreach (var t in _s.Settings.Templates) _templates.Items.Add(t);
        if (_templates.Items.Count > 0) _templates.SelectedIndex = 0;
    }

    private void ShowTemplate()
    {
        if (_templates.SelectedItem is not MailTemplate t) { _tName.Text = _tSubject.Text = _tBody.Text = ""; return; }
        _tName.Text = t.Name;
        _tSubject.Text = t.Subject;
        _tBody.Text = t.Body;
    }

    private void AddTemplate()
    {
        var t = new MailTemplate { Name = "新範本" };
        _s.Settings.Templates.Add(t);
        _s.SaveSettings();
        FillTemplates();
        _templates.SelectedItem = t;
        _tName.Focus();
        _tName.SelectAll();
    }

    private void DeleteTemplate()
    {
        if (_templates.SelectedItem is not MailTemplate t) return;
        if (!Theme.Confirm(FindForm(), $"要刪除範本「{t.Name}」嗎？")) return;
        _s.Settings.Templates.Remove(t);
        _s.SaveSettings();
        FillTemplates();
    }

    private void SaveTemplate()
    {
        if (_templates.SelectedItem is not MailTemplate t) { AddTemplate(); return; }
        if (string.IsNullOrWhiteSpace(_tName.Text)) { Theme.Info(FindForm(), "請輸入範本名稱"); return; }
        t.Name = _tName.Text.Trim();
        t.Subject = _tSubject.Text;
        t.Body = _tBody.Text;
        _s.SaveSettings();
        var idx = _templates.SelectedIndex;
        FillTemplates();
        _templates.SelectedIndex = idx;
        Status("範本已儲存");
    }

    private void Status(string s) => (FindForm() as MainForm)?.SetStatus(s);
}
