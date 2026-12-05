using OutlookManager.App.Ui;
using OutlookManager.Core;

namespace OutlookManager.App.Forms;

/// <summary>寫新郵件：右側可從聯絡人類別挑收件者，用 Outlook 帳號寄出。</summary>
public sealed class ComposeForm : Form
{
    private readonly AppState _s;
    private readonly TextBox _to = new() { Dock = DockStyle.Fill, PlaceholderText = "多位收件者用分號 ; 分隔" };
    private readonly TextBox _cc = new() { Dock = DockStyle.Fill };
    private readonly TextBox _subject = new() { Dock = DockStyle.Fill };
    private readonly ComboBox _importance = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 90 };
    private readonly ComboBox _category = new() { DropDownStyle = ComboBoxStyle.DropDown, Width = 130 };
    private readonly ComboBox _template = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 150 };
    private readonly CheckBox _receipt = new() { Text = "要求讀取回條", AutoSize = true, Margin = new Padding(8, 6, 3, 3) };
    private readonly TextBox _body = new() { Dock = DockStyle.Fill, Multiline = true, ScrollBars = ScrollBars.Vertical, AcceptsReturn = true, AcceptsTab = true };
    private readonly ListBox _attachments = new() { Dock = DockStyle.Fill, IntegralHeight = false };

    // 右側挑選聯絡人
    private readonly ComboBox _pickCategory = new() { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill };
    private readonly TextBox _pickSearch = new() { Dock = DockStyle.Fill, PlaceholderText = "搜尋姓名、公司…" };
    private readonly CheckedListBox _pickList = new() { Dock = DockStyle.Fill, CheckOnClick = true, IntegralHeight = false };

    public string ResultMessage { get; private set; } = "";

    public ComposeForm(AppState state, OutgoingMail? prefill)
    {
        _s = state;
        Text = "寫新郵件";
        StartPosition = FormStartPosition.CenterParent;
        Size = new Size(1100, 760);
        MinimumSize = new Size(820, 560);
        BackColor = Theme.Background;
        AutoScaleMode = AutoScaleMode.Dpi;

        var top = Theme.Flow();
        top.Dock = DockStyle.Top;
        top.BackColor = Color.White;
        top.Padding = new Padding(10, 6, 10, 6);
        top.Controls.Add(Theme.Label("寫新郵件", bold: true, scale: 1.25f));
        top.Controls.Add(Theme.Button("寄出", (_, _) => SendMail(), primary: true));
        top.Controls.Add(Theme.Button("存草稿", (_, _) => SaveDraft()));
        top.Controls.Add(Theme.Button("附加檔案…", (_, _) => AddAttachment()));
        top.Controls.Add(Theme.Button("取消", (_, _) => Close()));

        var split = new SplitContainer { Dock = DockStyle.Fill, FixedPanel = FixedPanel.Panel2, BorderStyle = BorderStyle.None };
        split.Panel1.Controls.Add(BuildEditor());
        split.Panel2.Controls.Add(BuildPicker());
        split.Panel2.BackColor = Color.White;
        Load += (_, _) => { try { split.SplitterDistance = Math.Max(400, split.Width - 320); } catch { } };

        Controls.Add(split);
        Controls.Add(top);

        _importance.Items.AddRange(new object[] { "低", "一般", "高" });
        _importance.SelectedIndex = 1;
        _category.Items.Add("");
        foreach (var c in SafeCategories()) _category.Items.Add(c.Name);
        _template.Items.Add("（不使用範本）");
        foreach (var t in _s.Settings.Templates) _template.Items.Add(t);
        _template.SelectedIndex = 0;
        _template.SelectedIndexChanged += (_, _) => ApplyTemplate();

        if (prefill != null)
        {
            _to.Text = string.Join("; ", prefill.To);
            _cc.Text = string.Join("; ", prefill.Cc);
            _subject.Text = prefill.Subject;
            _body.Text = prefill.Body;
            _importance.SelectedIndex = Math.Clamp(prefill.Importance, 0, 2);
        }
        if (string.IsNullOrEmpty(_body.Text) && !string.IsNullOrEmpty(_s.Settings.Signature))
            _body.Text = "\r\n\r\n" + _s.Settings.Signature;

        Shown += (_, _) =>
        {
            Theme.ApplyFonts(this, Font);
            (_to.Text.Length == 0 ? _to : _subject.Text.Length == 0 ? (Control)_subject : _body).Focus();
        };
    }

    private IReadOnlyList<CategoryInfo> SafeCategories()
    {
        try { return _s.Store.GetCategories(); } catch { return Array.Empty<CategoryInfo>(); }
    }

    private Control BuildEditor()
    {
        var t = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, Padding = new Padding(12), BackColor = Color.White };
        t.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        void Row(string label, Control c)
        {
            t.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            t.Controls.Add(Theme.Label(label, bold: true));
            t.Controls.Add(c);
        }
        Row("收件者", _to);
        Row("副本", _cc);
        Row("主旨", _subject);

        var opts = Theme.Flow();
        opts.Controls.Add(Theme.Label("重要性"));
        opts.Controls.Add(_importance);
        opts.Controls.Add(Theme.Label("類別"));
        opts.Controls.Add(_category);
        opts.Controls.Add(Theme.Label("範本"));
        opts.Controls.Add(_template);
        opts.Controls.Add(_receipt);
        t.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        t.Controls.Add(opts);
        t.SetColumnSpan(opts, 2);

        t.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        t.Controls.Add(_body);
        t.SetColumnSpan(_body, 2);

        var att = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, Height = 90, AutoSize = false };
        att.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        att.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        att.Controls.Add(_attachments, 0, 0);
        var remove = Theme.Button("移除附件", (_, _) =>
        {
            if (_attachments.SelectedIndex >= 0) _attachments.Items.RemoveAt(_attachments.SelectedIndex);
        });
        att.Controls.Add(remove, 1, 0);
        t.RowStyles.Add(new RowStyle(SizeType.Absolute, 90));
        t.Controls.Add(att);
        t.SetColumnSpan(att, 2);

        var note = Theme.Label("寄出時使用 Outlook 本身的帳號，寄件備份會留在 Outlook 的「寄件備份」資料夾", Theme.Muted, scale: 0.9f);
        t.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        t.Controls.Add(note);
        t.SetColumnSpan(note, 2);
        return t;
    }

    private Control BuildPicker()
    {
        var t = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, Padding = new Padding(10), BackColor = Color.White };
        t.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        t.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        t.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        t.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        t.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        t.Controls.Add(Theme.Label("從聯絡人選取收件者", bold: true, scale: 1.1f));
        t.Controls.Add(_pickCategory);
        t.Controls.Add(_pickSearch);
        t.Controls.Add(_pickList);
        var buttons = Theme.Flow();
        buttons.Controls.Add(Theme.Button("全選", (_, _) => { for (var i = 0; i < _pickList.Items.Count; i++) _pickList.SetItemChecked(i, true); }));
        buttons.Controls.Add(Theme.Button("加到收件者", (_, _) => AddPicked(_to), primary: true));
        buttons.Controls.Add(Theme.Button("加到副本", (_, _) => AddPicked(_cc)));
        t.Controls.Add(buttons);

        _pickCategory.Items.Add("全部聯絡人");
        var cats = _s.Contacts.SelectMany(c => c.Categories).Distinct().OrderBy(c => c).ToList();
        foreach (var c in cats) _pickCategory.Items.Add(c);
        _pickCategory.SelectedIndex = 0;
        _pickCategory.SelectedIndexChanged += (_, _) => FillPicker();
        _pickSearch.TextChanged += (_, _) => FillPicker();
        FillPicker();
        return t;
    }

    private void FillPicker()
    {
        var cat = _pickCategory.SelectedIndex > 0 ? _pickCategory.SelectedItem as string : null;
        var q = _pickSearch.Text.Trim();
        _pickList.Items.Clear();
        foreach (var c in _s.Contacts.Where(c => c.Emails.Count > 0))
        {
            if (cat != null && !c.Categories.Contains(cat)) continue;
            if (q.Length > 0 && !(c.DisplayName.Contains(q, StringComparison.OrdinalIgnoreCase) ||
                                  c.CompanyName.Contains(q, StringComparison.OrdinalIgnoreCase) ||
                                  c.PrimaryEmail.Contains(q, StringComparison.OrdinalIgnoreCase))) continue;
            _pickList.Items.Add(new PickItem(c));
        }
    }

    private sealed record PickItem(ContactInfo Contact)
    {
        public override string ToString() =>
            $"{Contact.DisplayName}　{Contact.CompanyName}".Trim();
    }

    private void AddPicked(TextBox target)
    {
        var existing = Split(target.Text);
        foreach (PickItem p in _pickList.CheckedItems)
            if (!existing.Contains(p.Contact.PrimaryEmail, StringComparer.OrdinalIgnoreCase)) existing.Add(p.Contact.PrimaryEmail);
        target.Text = string.Join("; ", existing);
        for (var i = 0; i < _pickList.Items.Count; i++) _pickList.SetItemChecked(i, false);
    }

    private static List<string> Split(string text) =>
        text.Split(new[] { ';', ',', '；', '，' }, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries).ToList();

    private void ApplyTemplate()
    {
        if (_template.SelectedItem is not MailTemplate t) return;
        if (_subject.Text.Length == 0) _subject.Text = t.Subject;
        _body.Text = t.Body + (string.IsNullOrEmpty(_s.Settings.Signature) ? "" : "\r\n" + _s.Settings.Signature);
    }

    private void AddAttachment()
    {
        using var dlg = new OpenFileDialog { Multiselect = true, Title = "選擇附件" };
        if (dlg.ShowDialog(this) == DialogResult.OK)
            foreach (var f in dlg.FileNames) _attachments.Items.Add(f);
    }

    private OutgoingMail Build() => new()
    {
        To = Split(_to.Text),
        Cc = Split(_cc.Text),
        Subject = _subject.Text.Trim(),
        Body = _body.Text,
        Importance = _importance.SelectedIndex,
        Categories = _category.Text.Trim(),
        ReadReceipt = _receipt.Checked,
        AttachmentPaths = _attachments.Items.Cast<string>().ToList(),
    };

    private void SendMail()
    {
        var m = Build();
        if (m.To.Count == 0) { Theme.Info(this, "請輸入收件者"); _to.Focus(); return; }
        if (m.Subject.Length == 0 && !Theme.Confirm(this, "沒有主旨，確定要寄出嗎？")) return;
        if (Theme.Busy(this, "寄信", () => _s.Store.Send(m)))
        {
            ResultMessage = $"已寄出：{m.Subject}";
            _s.NotifyMailChanged();
            DialogResult = DialogResult.OK;
            Close();
        }
    }

    private void SaveDraft()
    {
        var m = Build();
        if (Theme.Busy(this, "存草稿", () => _s.Store.SaveDraft(m)))
        {
            ResultMessage = "已存到 Outlook 的「草稿」";
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
