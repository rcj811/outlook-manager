using OutlookManager.App.Ui;
using OutlookManager.Core;

namespace OutlookManager.App.Views;

/// <summary>往來紀錄：選一位聯絡人（或整家公司），以時間軸呈現收寄信。</summary>
public sealed class TimelineView : UserControl, IAppView
{
    private readonly AppState _s;
    private readonly ComboBox _who = new() { Width = 420, DropDownStyle = ComboBoxStyle.DropDown, AutoCompleteMode = AutoCompleteMode.SuggestAppend, AutoCompleteSource = AutoCompleteSource.ListItems };
    private readonly RadioButton _person = new() { Text = "只有這個人", AutoSize = true, Checked = true, Margin = new Padding(8, 6, 3, 3) };
    private readonly RadioButton _company = new() { Text = "整家公司（同網域）", AutoSize = true, Margin = new Padding(3, 6, 3, 3) };
    private readonly ComboBox _period = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 130 };
    private readonly CheckBox _threads = new() { Text = "同主旨串成一串", AutoSize = true, Checked = true, Margin = new Padding(8, 6, 3, 3) };
    private readonly CheckBox _important = new() { Text = "只看重要", AutoSize = true, Margin = new Padding(8, 6, 3, 3) };
    private readonly CheckBox _attach = new() { Text = "只看有附件", AutoSize = true, Margin = new Padding(8, 6, 3, 3) };
    private readonly Label _name = Theme.Label("", bold: true, scale: 1.35f);
    private readonly Label _sub = Theme.Label("", Theme.Muted);
    private readonly FlowLayoutPanel _stats = Theme.Flow(wrap: false);
    private readonly TimelinePanel _timeline = new() { Dock = DockStyle.Fill };
    private readonly WebBrowser _printer = new() { Visible = false, ScriptErrorsSuppressed = true };
    private List<ContactInfo> _choices = new();
    private IReadOnlyList<MailItemInfo> _current = Array.Empty<MailItemInfo>();
    private IReadOnlyList<TimelineMonth> _months = Array.Empty<TimelineMonth>();
    private TimelineStats _currentStats = new();
    private bool _loaded;

    public TimelineView(AppState state)
    {
        _s = state;
        BackColor = Theme.Background;

        var filters = Theme.Flow();
        filters.Dock = DockStyle.Top;
        filters.BackColor = Theme.Side;
        filters.Padding = new Padding(12, 6, 12, 6);
        filters.Controls.Add(Theme.Label("對象", bold: true));
        _who.Margin = new Padding(3, 5, 3, 3);
        filters.Controls.Add(_who);
        filters.Controls.Add(_person);
        filters.Controls.Add(_company);
        filters.Controls.Add(Theme.Label("期間"));
        _period.Margin = new Padding(3, 5, 3, 3);
        filters.Controls.Add(_period);
        filters.Controls.Add(_threads);
        filters.Controls.Add(_important);
        filters.Controls.Add(_attach);
        filters.Controls.Add(Theme.Button("重新讀取", (_, _) => { Theme.Busy(this, "讀取郵件", () => _s.Cache.Reload()); Run(); }));
        filters.Controls.Add(Theme.Button("匯出 Excel（CSV）", (_, _) => ExportCsv()));
        filters.Controls.Add(Theme.Button("列印／存成 PDF", (_, _) => Print()));

        var header = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 2, BackColor = Color.White, Padding = new Padding(16, 10, 16, 10) };
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        header.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        var names = Theme.Flow(FlowDirection.TopDown, false);
        names.Controls.Add(_name);
        names.Controls.Add(_sub);
        header.Controls.Add(names, 0, 0);
        header.Controls.Add(_stats, 1, 0);

        _period.Items.AddRange(new object[] { "最近 3 個月", "最近 1 年", "今年", "全部" });
        _period.SelectedIndex = 3;
        foreach (var c in new Control[] { _person, _company, _period, _threads, _important, _attach })
        {
            if (c is RadioButton rb) rb.CheckedChanged += (_, _) => { if (rb.Checked) Run(); };
            else if (c is CheckBox cb) cb.CheckedChanged += (_, _) => Run();
            else if (c is ComboBox co) co.SelectedIndexChanged += (_, _) => Run();
        }
        _who.SelectionChangeCommitted += (_, _) => Run();
        _who.KeyDown += (_, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; Run(); } };
        _timeline.MailClicked += (_, m) => OpenMail(m);

        Controls.Add(_timeline);
        Controls.Add(header);
        Controls.Add(filters);
        Controls.Add(_printer);
        _s.MailChanged += (_, _) => { if (Visible && _loaded && _who.SelectedItem != null) Run(); };
    }

    public void OnActivated()
    {
        if (!_loaded)
        {
            _loaded = true;
            FillChoices();
            UpdateHeader(null);
        }
    }

    public void ApplyFont()
    {
        _timeline.Font = Font;
        if (_months.Count > 0) _timeline.SetData(_months);
    }

    private void FillChoices(ContactInfo? extra = null)
    {
        _choices = _s.Contacts.Where(c => c.Emails.Count > 0).ToList();
        if (extra != null && !_choices.Any(c => c.Emails.SequenceEqual(extra.Emails))) _choices.Insert(0, extra);
        _who.BeginUpdate();
        _who.Items.Clear();
        foreach (var c in _choices) _who.Items.Add(new Choice(c));
        _who.EndUpdate();
    }

    private sealed record Choice(ContactInfo C)
    {
        public override string ToString() => $"{C.DisplayName}　{C.CompanyName}　<{C.PrimaryEmail}>".Replace("　　", "　");
    }

    /// <summary>從其他畫面（郵件、聯絡人）跳過來。</summary>
    public void ShowContact(ContactInfo c)
    {
        if (!_loaded) { _loaded = true; }
        FillChoices(c);
        var idx = _choices.FindIndex(x => x == c || x.Emails.Intersect(c.Emails, StringComparer.OrdinalIgnoreCase).Any());
        _person.Checked = true;
        if (idx >= 0) _who.SelectedIndex = idx;
        Run();
    }

    private ContactInfo? SelectedContact()
    {
        if (_who.SelectedItem is Choice ch) return ch.C;
        var text = _who.Text.Trim();
        if (text.Length == 0) return null;
        var email = AddressMatcher.ExtractEmails(text).FirstOrDefault();
        if (email != null) return _s.ContactFor(text, email);
        return _choices.FirstOrDefault(c => c.DisplayName.Contains(text, StringComparison.OrdinalIgnoreCase));
    }

    private Correspondent? BuildCorrespondent(ContactInfo c)
    {
        if (_person.Checked) return Correspondent.FromContact(c);
        var email = c.PrimaryEmail;
        return email.Length == 0 ? null : Correspondent.FromDomain(email, c.CompanyName);
    }

    private TimelineFilter BuildFilter() => new()
    {
        From = _period.SelectedIndex switch
        {
            0 => DateTime.Today.AddMonths(-3),
            1 => DateTime.Today.AddYears(-1),
            2 => new DateTime(DateTime.Today.Year, 1, 1),
            _ => null,
        },
        OnlyImportant = _important.Checked,
        OnlyAttachments = _attach.Checked,
        GroupThreads = _threads.Checked,
    };

    private void Run()
    {
        if (!_loaded) return;
        var c = SelectedContact();
        if (c == null) { UpdateHeader(null); return; }
        var who = BuildCorrespondent(c);
        if (who == null) { Theme.Info(FindForm(), "這位聯絡人沒有 Email"); return; }
        Theme.Busy(this, "整理往來紀錄", () =>
        {
            var filter = BuildFilter();
            _current = TimelineBuilder.Filter(_s.Cache.All, who, filter);
            _currentStats = TimelineBuilder.Stats(_current);
            _months = TimelineBuilder.Build(_current, filter.GroupThreads);
            _timeline.EmptyText = "沒有符合條件的往來郵件";
            _timeline.SetData(_months);
            UpdateHeader(who);
        });
    }

    private void UpdateHeader(Correspondent? who)
    {
        _stats.Controls.Clear();
        if (who == null)
        {
            _name.Text = "往來紀錄";
            _sub.Text = "選擇聯絡人，或輸入 Email 後按 Enter";
            _timeline.SetData(Array.Empty<TimelineMonth>());
            return;
        }
        _name.Text = $"與 {who.DisplayName} 的往來紀錄";
        _sub.Text = string.Join("、", who.Addresses) + (_s.Cache.LoadedAt.HasValue ? $"　·　資料讀取於 {_s.Cache.LoadedAt:HH:mm}" : "");
        void Stat(string title, string value, Color back, Color fore)
        {
            var box = Theme.Flow(FlowDirection.TopDown, false);
            box.BackColor = back;
            box.Padding = new Padding(10, 4, 10, 6);
            box.Margin = new Padding(4);
            box.Controls.Add(Theme.Label(title, fore, bold: true, scale: 0.85f));
            box.Controls.Add(Theme.Label(value, Theme.Text, bold: true, scale: 1.25f));
            _stats.Controls.Add(box);
        }
        var st = _currentStats;
        Stat("收到", $"{st.Received} 封", Theme.InBack, Theme.InFore);
        Stat("寄出", $"{st.Sent} 封", Theme.OutBack, Theme.OutFore);
        Stat("第一次往來", st.First?.ToString("yyyy/MM/dd") ?? "—", Theme.Hex("#F2F4F7"), Theme.Muted);
        Stat("最近往來", st.Last?.ToString("yyyy/MM/dd HH:mm") ?? "—", Theme.Hex("#F2F4F7"), Theme.Muted);
        Theme.ApplyFonts(_stats, Font);
    }

    private void OpenMail(MailItemInfo m)
    {
        try { _s.Store.OpenInOutlook(m); }
        catch (NotSupportedException)
        {
            try
            {
                var d = _s.Store.GetMailDetail(m);
                Theme.Info(FindForm(), $"{m.Subject}\n{m.Time:yyyy/MM/dd HH:mm}\n\n{d.TextBody}");
            }
            catch (Exception ex) { Theme.Error(FindForm(), "無法開啟", ex); }
        }
        catch (Exception ex) { Theme.Error(FindForm(), "無法開啟這封信", ex); }
    }

    private void ExportCsv()
    {
        if (_current.Count == 0) { Theme.Info(FindForm(), "目前沒有往來紀錄可以匯出"); return; }
        using var dlg = new SaveFileDialog { Filter = "CSV（Excel 可開啟）|*.csv", FileName = $"往來紀錄_{SafeName(_name.Text)}_{DateTime.Now:yyyyMMdd}.csv" };
        if (dlg.ShowDialog(FindForm()) != DialogResult.OK) return;
        if (Theme.Busy(this, "匯出", () => TimelineExporter.SaveCsv(_current, dlg.FileName)))
            (FindForm() as MainForm)?.SetStatus("已匯出：" + dlg.FileName);
    }

    private static string SafeName(string s)
    {
        foreach (var c in Path.GetInvalidFileNameChars()) s = s.Replace(c, '_');
        return s.Replace("與 ", "").Replace(" 的往來紀錄", "");
    }

    private void Print()
    {
        if (_current.Count == 0) { Theme.Info(FindForm(), "目前沒有往來紀錄可以列印"); return; }
        var html = TimelineExporter.ToHtml(_name.Text, _currentStats, _months);
        void Handler(object? s, WebBrowserDocumentCompletedEventArgs e)
        {
            _printer.DocumentCompleted -= Handler;
            Theme.Info(FindForm(), "要存成 PDF：在列印視窗的印表機選「Microsoft Print to PDF」。");
            _printer.ShowPrintPreviewDialog();
        }
        _printer.DocumentCompleted += Handler;
        _printer.DocumentText = html;
    }
}
