using OutlookManager.App.Forms;
using OutlookManager.App.Ui;
using OutlookManager.Core;

namespace OutlookManager.App.Views;

/// <summary>整理規則：整理資料夾（重要／追蹤／已結案…）、重要聯絡人名單、整理時機。</summary>
public sealed class OrganizeView : UserControl, IAppView
{
    private readonly AppState _s;
    private OrganizeSettings O => _s.Settings.Organize;

    private readonly FlowLayoutPanel _flow = Theme.Flow();
    private readonly ListBox _folders = new() { Dock = DockStyle.Fill, DrawMode = DrawMode.OwnerDrawFixed, BorderStyle = BorderStyle.None, IntegralHeight = false };
    private readonly Label _editTitle = Theme.Label("", bold: true, scale: 1.2f);
    private readonly TextBox _name = new() { Width = 220 };
    private readonly RadioButton _auto = new() { Text = "自動：依聯絡人名單整理", AutoSize = true };
    private readonly RadioButton _manual = new() { Text = "手動：只靠右鍵移入", AutoSize = true };
    private readonly TextBox _menuText = new() { Width = 220, PlaceholderText = "例如：設定追蹤" };
    private readonly FlowLayoutPanel _swatches = Theme.Flow();
    private readonly ListBox _addresses = new() { Height = 180, Width = 460, IntegralHeight = false, SelectionMode = SelectionMode.MultiExtended };
    private readonly TextBox _newAddress = new() { Width = 320, PlaceholderText = "boss@example.com 或 @example.com（整個公司）" };
    private readonly Panel _addressPanel = new() { AutoSize = true, Dock = DockStyle.Fill };
    private readonly CheckBox _onStart = new() { Text = "開啟程式時自動整理", AutoSize = true };
    private readonly CheckBox _onNew = new() { Text = "程式開著時，新信一到就整理（每分鐘檢查）", AutoSize = true };
    private readonly CheckBox _includeSent = new() { Text = "我寄給名單內聯絡人的信（寄件備份）也一起整理", AutoSize = true };
    private readonly RadioButton _move = new() { Text = "移動（收件匣裡就不再出現）", AutoSize = true };
    private readonly RadioButton _copy = new() { Text = "複製（收件匣保留一份）", AutoSize = true };
    private OrganizeFolder? _editing;
    private (string Back, string Fore) _color;
    private bool _loaded;
    private SplitContainer? _split;

    public OrganizeView(AppState state)
    {
        _s = state;
        BackColor = Theme.Background;

        _flow.Dock = DockStyle.Top;
        _flow.BackColor = Color.White;
        _flow.Padding = new Padding(16, 10, 16, 10);

        // 左：資料夾清單
        var left = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, BackColor = Color.White, Padding = new Padding(12) };
        left.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        left.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        left.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        left.Controls.Add(Theme.Label("整理資料夾", bold: true, scale: 1.15f));
        left.Controls.Add(_folders);
        var lb = Theme.Flow();
        lb.Controls.Add(Theme.Button("＋ 新增", (_, _) => AddFolder()));
        lb.Controls.Add(Theme.Button("刪除", (_, _) => DeleteFolder()));
        lb.Controls.Add(Theme.Button("▲", (_, _) => MoveFolder(-1)));
        lb.Controls.Add(Theme.Button("▼", (_, _) => MoveFolder(+1)));
        left.Controls.Add(lb);
        _folders.DrawItem += DrawFolder;
        _folders.SelectedIndexChanged += (_, _) => { if (_folders.SelectedItem is OrganizeFolder f && f != _editing) Edit(f); };

        // 右：編輯
        var right = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, BackColor = Color.White, Padding = new Padding(16), AutoScroll = true };
        right.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        right.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        void Row(string label, Control c)
        {
            right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            right.Controls.Add(Theme.Label(label, bold: true));
            right.Controls.Add(c);
        }
        void Full(Control c)
        {
            right.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            right.Controls.Add(c);
            right.SetColumnSpan(c, 2);
        }
        var head = Theme.Flow();
        head.Controls.Add(_editTitle);
        head.Controls.Add(Theme.Button("儲存", (_, _) => SaveEditing(true), primary: true));
        head.Controls.Add(Theme.Button("立即整理", (_, _) => { SaveEditing(false); OrganizeNow(); }));
        Full(head);
        Row("資料夾名稱", _name);
        var kind = Theme.Flow(); kind.Controls.Add(_auto); kind.Controls.Add(_manual);
        Row("類型", kind);
        Row("右鍵選單文字", _menuText);
        Row("顯示顏色", _swatches);
        Full(Theme.Label("資料夾建立在 Outlook 的「收件匣」底下；改名會建立新資料夾，舊資料夾和裡面的信不會被刪除。", Theme.Muted, scale: 0.9f));

        // 名單
        var ap = new TableLayoutPanel { AutoSize = true, ColumnCount = 1, Dock = DockStyle.Fill };
        ap.Controls.Add(Theme.Label("這些人寄來的信，會自動移到這個資料夾（可以填 Email 或 @網域 代表整家公司）", Theme.Muted));
        ap.Controls.Add(_addresses);
        var addRow = Theme.Flow();
        addRow.Controls.Add(_newAddress);
        addRow.Controls.Add(Theme.Button("加入", (_, _) => AddAddress()));
        addRow.Controls.Add(Theme.Button("從聯絡人挑選…", (_, _) => PickContacts(), fore: Theme.Accent));
        addRow.Controls.Add(Theme.Button("移除選取", (_, _) => RemoveAddresses()));
        ap.Controls.Add(addRow);
        _addressPanel.Controls.Add(ap);
        Row("聯絡人名單", _addressPanel);
        _newAddress.KeyDown += (_, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; AddAddress(); } };

        // 共用選項
        var sep = new Label { Height = 1, Dock = DockStyle.Fill, BackColor = Theme.Border, Margin = new Padding(0, 12, 0, 12) };
        Full(sep);
        Full(Theme.Label("整理時機與方式（所有自動資料夾共用）", bold: true, scale: 1.1f));
        var when = Theme.Flow(FlowDirection.TopDown, false);
        when.Controls.Add(_onStart); when.Controls.Add(_onNew); when.Controls.Add(_includeSent);
        Row("何時整理", when);
        var how = Theme.Flow(); how.Controls.Add(_move); how.Controls.Add(_copy);
        Row("方式", how);
        Full(Theme.Label("已經移到手動資料夾（例如「追蹤」「已結案」）的信，不會再被自動整理搬走。", Theme.Muted, scale: 0.9f));

        var split = new SplitContainer { Dock = DockStyle.Fill, FixedPanel = FixedPanel.Panel1, BorderStyle = BorderStyle.None };
        split.Panel1.Controls.Add(left);
        split.Panel2.Controls.Add(right);
        _split = split;
        Controls.Add(split);
        Controls.Add(_flow);

        _auto.CheckedChanged += (_, _) => _addressPanel.Enabled = _auto.Checked;
        foreach (var c in new Control[] { _onStart, _onNew, _includeSent, _move, _copy })
            if (c is CheckBox cb) cb.CheckedChanged += (_, _) => SaveOptions();
            else if (c is RadioButton rb) rb.CheckedChanged += (_, _) => { if (rb.Checked) SaveOptions(); };
    }

    public void OnActivated()
    {
        if (_loaded) { FillFolders(); return; }
        _loaded = true;
        _onStart.Checked = O.RunOnStartup;
        _onNew.Checked = O.RunOnNewMail;
        _includeSent.Checked = O.IncludeSent;
        _move.Checked = O.Mode == OrganizeMode.Move;
        _copy.Checked = O.Mode == OrganizeMode.Copy;
        FillFolders();
        if (O.Folders.Count > 0) _folders.SelectedIndex = 0;
    }

    public void ApplyFont()
    {
        _folders.ItemHeight = (int)(Font.Height * 2.8);
        if (_split != null) Theme.SplitLeft(_split, () => Math.Min(Font.Height * 16, (int)(_split.Width * 0.32)));
        _folders.Invalidate();
        _addresses.Height = Font.Height * 9;
        _addresses.Width = Font.Height * 30;
        BuildSwatches();
        BuildFlow();
    }

    private void FillFolders()
    {
        var sel = _folders.SelectedItem;
        _folders.BeginUpdate();
        _folders.Items.Clear();
        foreach (var f in O.Folders) _folders.Items.Add(f);
        _folders.EndUpdate();
        if (sel != null && _folders.Items.Contains(sel)) _folders.SelectedItem = sel;
        BuildFlow();
    }

    /// <summary>上方流程圖：收件匣 → 重要 → 追蹤 → 已結案。</summary>
    private void BuildFlow()
    {
        _flow.Controls.Clear();
        _flow.Controls.Add(Theme.Pill("收件匣", Theme.Hex("#F2F4F7"), Theme.Text));
        foreach (var f in O.Folders)
        {
            var how = f.Kind == OrganizeKind.Auto ? "自動 →" : $"右鍵「{f.DisplayMenuText}」→";
            _flow.Controls.Add(Theme.Label(how, Theme.Muted));
            _flow.Controls.Add(Theme.Pill(f.Name, Theme.Hex(f.BackColor), Theme.Hex(f.ForeColor)));
        }
        Theme.ApplyFonts(_flow, Font);
        foreach (Control c in _flow.Controls) if (c is Label l && l.BackColor != Color.Transparent) l.Font = new Font(Font, FontStyle.Bold);
    }

    private void DrawFolder(object? sender, DrawItemEventArgs e)
    {
        if (e.Index < 0 || _folders.Items[e.Index] is not OrganizeFolder f) return;
        var selected = (e.State & DrawItemState.Selected) != 0;
        var r = e.Bounds;
        using (var bg = new SolidBrush(Color.White)) e.Graphics.FillRectangle(bg, r);
        var card = Rectangle.Inflate(r, -4, -3);
        using (var fill = new SolidBrush(selected ? Theme.InBack : Color.White)) e.Graphics.FillRectangle(fill, card);
        using (var pen = new Pen(selected ? Theme.Accent : Theme.Border, selected ? 2 : 1)) e.Graphics.DrawRectangle(pen, card);
        var sw = Font.Height;
        using (var b = new SolidBrush(Theme.Hex(f.BackColor))) e.Graphics.FillRectangle(b, card.X + 8, card.Y + 8, sw, sw);
        using (var p = new Pen(Theme.Hex(f.ForeColor))) e.Graphics.DrawRectangle(p, card.X + 8, card.Y + 8, sw, sw);
        using var bold = new Font(Font, FontStyle.Bold);
        TextRenderer.DrawText(e.Graphics, f.Name, bold, new Point(card.X + 16 + sw, card.Y + 6), Theme.Hex(f.ForeColor));
        var sub = f.Kind == OrganizeKind.Auto ? $"自動：名單 {f.Addresses.Count} 個" : $"手動：右鍵「{f.DisplayMenuText}」";
        TextRenderer.DrawText(e.Graphics, sub, Font, new Point(card.X + 16 + sw, card.Y + 8 + bold.Height), Theme.Muted);
    }

    private void BuildSwatches()
    {
        _swatches.Controls.Clear();
        foreach (var (name, back, fore) in Theme.Swatches)
        {
            var b = new Button
            {
                Width = Font.Height * 2,
                Height = Font.Height * 2,
                FlatStyle = FlatStyle.Flat,
                BackColor = Theme.Hex(back),
                Text = "",
                AccessibleName = name,
                Margin = new Padding(3),
                UseVisualStyleBackColor = false,
                Tag = (back, fore),
            };
            var selected = string.Equals(_color.Back, back, StringComparison.OrdinalIgnoreCase);
            b.FlatAppearance.BorderColor = selected ? Theme.Text : Theme.InputBorder;
            b.FlatAppearance.BorderSize = selected ? 3 : 1;
            b.Click += (_, _) => { _color = (back, fore); BuildSwatches(); };
            _swatches.Controls.Add(b);
        }
    }

    private void Edit(OrganizeFolder f)
    {
        _editing = f;
        _editTitle.Text = $"設定「{f.Name}」";
        _name.Text = f.Name;
        _auto.Checked = f.Kind == OrganizeKind.Auto;
        _manual.Checked = f.Kind == OrganizeKind.Manual;
        _menuText.Text = f.MenuText;
        _color = (f.BackColor, f.ForeColor);
        BuildSwatches();
        _addresses.Items.Clear();
        foreach (var a in f.Addresses) _addresses.Items.Add(a);
        _addressPanel.Enabled = _auto.Checked;
    }

    private bool SaveEditing(bool notify)
    {
        if (_editing == null) return false;
        var name = _name.Text.Trim();
        if (name.Length == 0 || name.IndexOfAny(new[] { '\\', '/' }) >= 0)
        {
            Theme.Info(FindForm(), "資料夾名稱不能空白，也不能有 \\ 或 /");
            return false;
        }
        if (O.Folders.Any(f => f != _editing && string.Equals(f.Name, name, StringComparison.OrdinalIgnoreCase)))
        {
            Theme.Info(FindForm(), "已經有同名的整理資料夾");
            return false;
        }
        _editing.Name = name;
        _editing.Kind = _auto.Checked ? OrganizeKind.Auto : OrganizeKind.Manual;
        _editing.MenuText = _menuText.Text.Trim();
        _editing.BackColor = _color.Back;
        _editing.ForeColor = _color.Fore;
        _editing.Addresses = _addresses.Items.Cast<string>().ToList();
        _s.SaveSettings();
        FillFolders();
        _folders.Invalidate();
        _editTitle.Text = $"設定「{name}」";
        if (notify) (FindForm() as MainForm)?.SetStatus($"「{name}」設定已儲存");
        return true;
    }

    private void SaveOptions()
    {
        if (!_loaded) return;
        O.RunOnStartup = _onStart.Checked;
        O.RunOnNewMail = _onNew.Checked;
        O.IncludeSent = _includeSent.Checked;
        O.Mode = _copy.Checked ? OrganizeMode.Copy : OrganizeMode.Move;
        _s.SaveSettings();
    }

    private void AddAddress()
    {
        var a = AddressMatcher.Normalize(_newAddress.Text);
        if (a == null) { Theme.Info(FindForm(), "請輸入正確的 Email（例如 boss@example.com）或網域（例如 @example.com）"); return; }
        if (!_addresses.Items.Contains(a)) _addresses.Items.Add(a);
        _newAddress.Clear();
        SaveEditing(false);
    }

    private void RemoveAddresses()
    {
        foreach (var item in _addresses.SelectedItems.Cast<string>().ToList()) _addresses.Items.Remove(item);
        SaveEditing(false);
    }

    private void PickContacts()
    {
        IReadOnlyList<ContactInfo> contacts = Array.Empty<ContactInfo>();
        if (!Theme.Busy(this, "讀取聯絡人", () => contacts = _s.Contacts)) return;
        using var f = new ContactPickerForm(contacts, $"挑選要加入「{_name.Text}」的聯絡人");
        f.Font = Font;
        if (f.ShowDialog(FindForm()) != DialogResult.OK) return;
        foreach (var e in f.Selected.SelectMany(c => c.Emails))
            if (!_addresses.Items.Contains(e)) _addresses.Items.Add(e);
        SaveEditing(false);
    }

    private void AddFolder()
    {
        var name = Prompt.Ask(FindForm(), Font, "新增整理資料夾", "資料夾名稱（例如：客戶A、報價中）：");
        if (string.IsNullOrWhiteSpace(name)) return;
        if (O.Folders.Any(f => string.Equals(f.Name, name, StringComparison.OrdinalIgnoreCase))) { Theme.Info(FindForm(), "已經有同名的整理資料夾"); return; }
        var (_, back, fore) = Theme.Swatches[O.Folders.Count % Theme.Swatches.Length];
        var folder = new OrganizeFolder { Name = name.Trim(), Kind = OrganizeKind.Auto, BackColor = back, ForeColor = fore };
        O.Folders.Add(folder);
        _s.SaveSettings();
        FillFolders();
        _folders.SelectedItem = folder;
    }

    private void DeleteFolder()
    {
        if (_editing == null) return;
        if (!Theme.Confirm(FindForm(), $"要從整理規則移除「{_editing.Name}」嗎？\n\nOutlook 裡的資料夾和信件不會被刪除。")) return;
        O.Folders.Remove(_editing);
        _editing = null;
        _s.SaveSettings();
        FillFolders();
        if (_folders.Items.Count > 0) _folders.SelectedIndex = 0;
    }

    private void MoveFolder(int delta)
    {
        if (_editing == null) return;
        var i = O.Folders.IndexOf(_editing);
        var j = i + delta;
        if (j < 0 || j >= O.Folders.Count) return;
        (O.Folders[i], O.Folders[j]) = (O.Folders[j], O.Folders[i]);
        _s.SaveSettings();
        FillFolders();
        _folders.SelectedItem = _editing;
    }

    private void OrganizeNow()
    {
        OrganizeResult? r = null;
        Theme.Busy(this, "整理郵件", () => r = _s.RunOrganizer());
        if (r == null) return;
        (FindForm() as MainForm)?.SetStatus(r.Summary());
        Theme.Info(FindForm(), r.Summary() + (r.Failed.Count > 0 ? "\n\n失敗原因：" + r.Failed[0].Error : ""));
    }
}
