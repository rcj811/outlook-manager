using OutlookManager.App.Forms;
using OutlookManager.App.Ui;
using OutlookManager.Core;

namespace OutlookManager.App.Views;

/// <summary>聯絡人：依 Outlook 類別分組、設定類別、寄信、加入自動整理名單。</summary>
public sealed class ContactsView : UserControl, IAppView
{
    private const string All = "全部聯絡人";
    private const string None = "未分類";

    private readonly AppState _s;
    private readonly ListBox _cats = new() { Dock = DockStyle.Fill, BorderStyle = BorderStyle.None, BackColor = Theme.Side, DrawMode = DrawMode.OwnerDrawFixed, IntegralHeight = false };
    private readonly DataGridView _grid = Theme.Grid();
    private readonly TextBox _search = new() { Width = 240, PlaceholderText = "姓名、公司、Email、電話…" };
    private readonly Label _gridTitle = Theme.Label("", bold: true, scale: 1.1f);
    private readonly TableLayoutPanel _detail = new() { Dock = DockStyle.Fill, BackColor = Color.White, ColumnCount = 1, Padding = new Padding(16), AutoScroll = true };
    private readonly ContextMenuStrip _catMenu = new();
    private readonly ContextMenuStrip _autoMenu = new();
    private Dictionary<string, Color> _catColors = new();
    private bool _loaded;
    private ContactInfo? _current;
    private SplitContainer? _outer, _inner;

    public ContactsView(AppState state)
    {
        _s = state;
        BackColor = Theme.Background;

        var toolbar = Theme.Flow();
        toolbar.Dock = DockStyle.Top;
        toolbar.BackColor = Color.White;
        toolbar.Padding = new Padding(10, 6, 10, 6);
        toolbar.Controls.Add(Theme.Button("＋ 新增聯絡人", (_, _) => Edit(new ContactInfo()), primary: true));
        toolbar.Controls.Add(Theme.Button("編輯", (_, _) => { if (_current != null) Edit(_current); }));
        var catBtn = Theme.Button("設定類別 ▾");
        catBtn.Click += (_, _) => { BuildCatMenu(); _catMenu.Show(catBtn, new Point(0, catBtn.Height)); };
        toolbar.Controls.Add(catBtn);
        var autoBtn = Theme.Button("加入自動整理 ▾");
        autoBtn.Click += (_, _) => { BuildAutoMenu(); _autoMenu.Show(autoBtn, new Point(0, autoBtn.Height)); };
        toolbar.Controls.Add(autoBtn);
        toolbar.Controls.Add(Theme.Button("寄信給勾選的人", (_, _) => MailChecked()));
        toolbar.Controls.Add(Theme.Button("匯出 Excel（CSV）", (_, _) => Export()));
        toolbar.Controls.Add(Theme.Button("重新整理", (_, _) => Reload()));
        var search = Theme.Flow(wrap: false);
        var sl = Theme.Label("搜尋", Theme.Muted);
        sl.Margin = new Padding(16, 9, 3, 3);
        search.Controls.Add(sl);
        _search.Margin = new Padding(3, 6, 3, 3);
        _search.TextChanged += (_, _) => FillGrid();
        search.Controls.Add(_search);
        toolbar.Controls.Add(search);

        // 左：類別
        var left = new Panel { Dock = DockStyle.Fill, BackColor = Theme.Side, Padding = new Padding(8) };
        left.Controls.Add(_cats);
        var leftTitle = Theme.Label("依 Outlook 類別分組", Theme.Muted, bold: true, scale: 0.9f);
        leftTitle.Dock = DockStyle.Top;
        left.Controls.Add(leftTitle);
        _cats.DrawItem += DrawCategory;
        _cats.SelectedIndexChanged += (_, _) => FillGrid();

        // 中：清單
        var chk = new DataGridViewCheckBoxColumn { HeaderText = "", Width = 36, AutoSizeMode = DataGridViewAutoSizeColumnMode.None };
        _grid.Columns.Add(chk);
        _grid.Columns.Add(Theme.Col("姓名", 18));
        _grid.Columns.Add(Theme.Col("公司", 28));
        _grid.Columns.Add(Theme.Col("Email", 30));
        _grid.Columns.Add(Theme.Col("電話", 18));
        _grid.Columns.Add(Theme.Col("類別", 18));
        _grid.ReadOnly = false;
        for (var i = 1; i < _grid.Columns.Count; i++) _grid.Columns[i].ReadOnly = true;
        _grid.SelectionChanged += (_, _) => { if (_grid.CurrentRow?.Tag is ContactInfo c) ShowDetail(c); };
        _grid.CellDoubleClick += (_, e) => { if (e.RowIndex >= 0 && _grid.Rows[e.RowIndex].Tag is ContactInfo c) Edit(c); };
        _grid.CurrentCellDirtyStateChanged += (_, _) => { if (_grid.IsCurrentCellDirty) _grid.CommitEdit(DataGridViewDataErrorContexts.Commit); };

        var center = new Panel { Dock = DockStyle.Fill, BackColor = Color.White };
        _gridTitle.Dock = DockStyle.Top;
        _gridTitle.Padding = new Padding(10, 6, 0, 6);
        center.Controls.Add(_grid);
        center.Controls.Add(_gridTitle);

        var inner = new SplitContainer { Dock = DockStyle.Fill, FixedPanel = FixedPanel.Panel2, BorderStyle = BorderStyle.None };
        inner.Panel1.Controls.Add(center);
        inner.Panel2.Controls.Add(_detail);
        var outer = new SplitContainer { Dock = DockStyle.Fill, FixedPanel = FixedPanel.Panel1, BorderStyle = BorderStyle.None };
        outer.Panel1.Controls.Add(left);
        outer.Panel2.Controls.Add(inner);
        _outer = outer;
        _inner = inner;

        Controls.Add(outer);
        Controls.Add(toolbar);
    }

    public void OnActivated()
    {
        if (_loaded) return;
        _loaded = true;
        Reload();
    }

    public void ApplyFont()
    {
        Theme.FitGridRows(_grid);
        _grid.Columns[0].Width = Font.Height * 2;
        if (_outer != null) Theme.SplitLeft(_outer, () => Math.Min(Font.Height * 12, (int)(_outer.Width * 0.22)));
        if (_inner != null) Theme.SplitRight(_inner, () => Math.Min(Font.Height * 22, (int)(_inner.Width * 0.42)));
        _cats.ItemHeight = (int)(Font.Height * 1.8);
        _catMenu.Font = Font;
        _autoMenu.Font = Font;
        _cats.Invalidate();
        if (_current != null) ShowDetail(_current);
    }

    private void Reload()
    {
        Theme.Busy(this, "讀取聯絡人", () =>
        {
            _s.InvalidateContacts();
            _catColors = _s.Store.GetCategories().GroupBy(c => c.Name, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(g => g.Key, g => Theme.CategoryColor(g.First().OutlookColor), StringComparer.OrdinalIgnoreCase);
            FillCategories();
            FillGrid();
        });
    }

    private void FillCategories()
    {
        var selected = _cats.SelectedItem as string ?? All;
        var names = _catColors.Keys.Union(_s.Contacts.SelectMany(c => c.Categories), StringComparer.OrdinalIgnoreCase).OrderBy(n => n).ToList();
        _cats.BeginUpdate();
        _cats.Items.Clear();
        _cats.Items.Add(All);
        foreach (var n in names) _cats.Items.Add(n);
        _cats.Items.Add(None);
        _cats.EndUpdate();
        _cats.SelectedItem = _cats.Items.Contains(selected) ? selected : All;
    }

    private int CountFor(string cat) => cat switch
    {
        All => _s.Contacts.Count,
        None => _s.Contacts.Count(c => c.Categories.Count == 0),
        _ => _s.Contacts.Count(c => c.Categories.Contains(cat, StringComparer.OrdinalIgnoreCase)),
    };

    private void DrawCategory(object? sender, DrawItemEventArgs e)
    {
        if (e.Index < 0) return;
        var name = (string)_cats.Items[e.Index];
        var selected = (e.State & DrawItemState.Selected) != 0;
        using (var bg = new SolidBrush(selected ? Theme.Selected : Theme.Side)) e.Graphics.FillRectangle(bg, e.Bounds);
        var x = e.Bounds.X + 8;
        var d = Font.Height / 2 + 2;
        if (name != All)
        {
            var color = name == None ? Theme.Hex("#B8C0CC") : _catColors.TryGetValue(name, out var c) ? c : Theme.Hex("#8A93A3");
            e.Graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            using var b = new SolidBrush(color);
            e.Graphics.FillEllipse(b, x, e.Bounds.Y + (e.Bounds.Height - d) / 2, d, d);
            x += d + 8;
        }
        var font = selected ? new Font(Font, FontStyle.Bold) : Font;
        TextRenderer.DrawText(e.Graphics, name, font, new Rectangle(x, e.Bounds.Y, e.Bounds.Width - x - 50, e.Bounds.Height), Theme.Text,
            TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
        TextRenderer.DrawText(e.Graphics, CountFor(name).ToString(), Font, new Rectangle(e.Bounds.Right - 50, e.Bounds.Y, 42, e.Bounds.Height), Theme.Muted,
            TextFormatFlags.VerticalCenter | TextFormatFlags.Right);
    }

    private IEnumerable<ContactInfo> Filtered()
    {
        var cat = _cats.SelectedItem as string ?? All;
        var q = _search.Text.Trim();
        return _s.Contacts.Where(c =>
            (cat == All || (cat == None ? c.Categories.Count == 0 : c.Categories.Contains(cat, StringComparer.OrdinalIgnoreCase))) &&
            (q.Length == 0 || c.DisplayName.Contains(q, StringComparison.OrdinalIgnoreCase) || c.CompanyName.Contains(q, StringComparison.OrdinalIgnoreCase)
             || c.Emails.Any(e => e.Contains(q, StringComparison.OrdinalIgnoreCase)) || c.BusinessPhone.Contains(q) || c.MobilePhone.Contains(q)));
    }

    private void FillGrid()
    {
        var checkedIds = CheckedContacts().Select(c => c.EntryId).ToHashSet();
        _grid.Rows.Clear();
        var list = Filtered().ToList();
        foreach (var c in list)
        {
            var i = _grid.Rows.Add(checkedIds.Contains(c.EntryId), c.DisplayName, c.CompanyName, c.PrimaryEmail,
                string.IsNullOrEmpty(c.BusinessPhone) ? c.MobilePhone : c.BusinessPhone, string.Join("、", c.Categories));
            _grid.Rows[i].Tag = c;
        }
        _gridTitle.Text = $"{_cats.SelectedItem as string ?? All}　{list.Count} 位";
        if (list.Count == 0) ShowDetail(null);
    }

    private List<ContactInfo> CheckedContacts() =>
        _grid.Rows.Cast<DataGridViewRow>().Where(r => r.Cells[0].Value is true).Select(r => r.Tag).OfType<ContactInfo>().ToList();

    /// <summary>勾選的人；沒勾就用目前選取的那一位。</summary>
    private List<ContactInfo> Targets()
    {
        var list = CheckedContacts();
        if (list.Count == 0 && _current != null) list.Add(_current);
        return list;
    }

    private void ShowDetail(ContactInfo? c)
    {
        _current = c;
        _detail.SuspendLayout();
        _detail.Controls.Clear();
        _detail.RowStyles.Clear();
        if (c == null) { _detail.ResumeLayout(); return; }
        void Add(Control ctl) { _detail.RowStyles.Add(new RowStyle(SizeType.AutoSize)); _detail.Controls.Add(ctl); }

        Add(Theme.Label(c.DisplayName, bold: true, scale: 1.4f));
        Add(Theme.Label($"{c.CompanyName}　{c.Department}　{c.JobTitle}".Trim(), Theme.Muted));
        var pills = Theme.Flow();
        foreach (var cat in c.Categories)
        {
            var color = _catColors.TryGetValue(cat, out var cc) ? cc : Theme.Accent;
            pills.Controls.Add(Theme.Pill(cat, Color.FromArgb(40, color), Theme.Text));
        }
        foreach (var f in _s.Settings.Organize.Folders.Where(f => c.Emails.Any(e => AddressMatcher.MatchesAny(f.Addresses, e))))
            pills.Controls.Add(Theme.Pill("自動整理到：" + f.Name, Theme.Hex(f.BackColor), Theme.Hex(f.ForeColor)));
        Add(pills);

        var info = new TableLayoutPanel { AutoSize = true, ColumnCount = 2, Margin = new Padding(0, 8, 0, 8) };
        void Info(string k, string v) { if (string.IsNullOrWhiteSpace(v)) return; info.Controls.Add(Theme.Label(k, Theme.Muted)); info.Controls.Add(Theme.Label(v)); }
        Info("Email", string.Join("\n", c.Emails));
        Info("公司電話", c.BusinessPhone);
        Info("手機", c.MobilePhone);
        Info("地址", c.Address);
        Add(info);

        var buttons = Theme.Flow();
        buttons.Controls.Add(Theme.Button("寫信給他", (_, _) => MailTo(new[] { c }), primary: true));
        buttons.Controls.Add(Theme.Button("完整往來紀錄 →", (_, _) => _s.ShowHistory(c), fore: Theme.Accent));
        Add(buttons);

        Add(Theme.Label("最近往來", bold: true));
        try
        {
            foreach (var m in _s.Cache.Recent(c, 8))
            {
                var l = Theme.Label($"{(m.IsSent ? "寄" : "收")}　{Theme.FormatTime(m.Time),-6}　{m.Subject}", m.IsSent ? Theme.OutFore : Theme.InFore);
                l.MaximumSize = new Size(Math.Max(200, _detail.ClientSize.Width - 40), 0);
                Add(l);
            }
        }
        catch (Exception ex) { Add(Theme.Label("無法讀取往來：" + ex.Message, Theme.Muted)); }

        Theme.ApplyFonts(_detail, Font);
        _detail.ResumeLayout(true);
    }

    // ---------------- 動作 ----------------

    private void BuildCatMenu()
    {
        _catMenu.Items.Clear();
        var targets = Targets();
        if (targets.Count == 0) { _catMenu.Items.Add(new ToolStripLabel("請先勾選或選取聯絡人")); return; }
        _catMenu.Items.Add(new ToolStripLabel(targets.Count == 1 ? targets[0].DisplayName : $"已勾選 {targets.Count} 位") { ForeColor = Theme.Muted });
        var names = _catColors.Keys.Union(_s.Contacts.SelectMany(c => c.Categories), StringComparer.OrdinalIgnoreCase).OrderBy(n => n);
        foreach (var n in names)
        {
            var name = n;
            var all = targets.All(t => t.Categories.Contains(name, StringComparer.OrdinalIgnoreCase));
            var item = new ToolStripMenuItem(name) { Checked = all };
            item.Click += (_, _) => SetCategory(targets, name, !all);
            _catMenu.Items.Add(item);
        }
        _catMenu.Items.Add(new ToolStripSeparator());
        _catMenu.Items.Add("新增類別…", null, (_, _) =>
        {
            var n = Prompt.Ask(FindForm(), Font, "新增類別", "類別名稱：");
            if (!string.IsNullOrWhiteSpace(n)) SetCategory(targets, n, true);
        });
    }

    private void SetCategory(List<ContactInfo> targets, string category, bool add)
    {
        Theme.Busy(this, "設定類別", () =>
        {
            foreach (var c in targets)
            {
                var cats = c.Categories.Where(x => !string.Equals(x, category, StringComparison.OrdinalIgnoreCase)).ToList();
                if (add) cats.Add(category);
                _s.Store.SetContactCategories(c, cats);
            }
        });
        Reload();
    }

    private void BuildAutoMenu()
    {
        _autoMenu.Items.Clear();
        var targets = Targets();
        var autos = _s.Settings.Organize.Folders.Where(f => f.Kind == OrganizeKind.Auto).ToList();
        if (targets.Count == 0) { _autoMenu.Items.Add(new ToolStripLabel("請先勾選或選取聯絡人")); return; }
        if (autos.Count == 0) { _autoMenu.Items.Add(new ToolStripLabel("沒有自動整理資料夾，請到「整理規則」新增")); return; }
        foreach (var f in autos)
        {
            var folder = f;
            var item = new ToolStripMenuItem($"加入「{folder.Name}」名單") { BackColor = Theme.Hex(folder.BackColor), ForeColor = Theme.Hex(folder.ForeColor) };
            item.Click += (_, _) => AddToAuto(folder, targets);
            _autoMenu.Items.Add(item);
            var remove = new ToolStripMenuItem($"從「{folder.Name}」名單移除");
            remove.Click += (_, _) =>
            {
                foreach (var e in targets.SelectMany(t => t.Emails)) folder.Addresses.RemoveAll(a => string.Equals(a, e, StringComparison.OrdinalIgnoreCase));
                _s.SaveSettings();
                if (_current != null) ShowDetail(_current);
            };
            _autoMenu.Items.Add(remove);
        }
    }

    private void AddToAuto(OrganizeFolder folder, List<ContactInfo> targets)
    {
        var added = 0;
        foreach (var e in targets.SelectMany(t => t.Emails))
        {
            if (folder.Addresses.Contains(e, StringComparer.OrdinalIgnoreCase)) continue;
            folder.Addresses.Add(e);
            added++;
        }
        _s.SaveSettings();
        if (_current != null) ShowDetail(_current);
        if (Theme.Confirm(FindForm(), $"已加入「{folder.Name}」名單（{added} 個 Email）。\n\n要現在整理收件匣嗎？"))
        {
            OrganizeResult? r = null;
            Theme.Busy(this, "整理", () => r = _s.RunOrganizer());
            if (r != null) (FindForm() as MainForm)?.SetStatus(r.Summary());
        }
    }

    private void MailChecked()
    {
        var targets = Targets();
        if (targets.Count == 0) { Theme.Info(FindForm(), "請先勾選聯絡人"); return; }
        MailTo(targets);
    }

    private void MailTo(IEnumerable<ContactInfo> targets)
    {
        var to = targets.Select(t => t.PrimaryEmail).Where(e => e.Length > 0).ToList();
        if (to.Count == 0) { Theme.Info(FindForm(), "選取的聯絡人沒有 Email"); return; }
        using var f = new ComposeForm(_s, new OutgoingMail { To = to });
        f.Font = Font;
        if (f.ShowDialog(FindForm()) == DialogResult.OK) (FindForm() as MainForm)?.SetStatus(f.ResultMessage);
    }

    private void Edit(ContactInfo c)
    {
        var copy = new ContactInfo
        {
            EntryId = c.EntryId, FullName = c.FullName, CompanyName = c.CompanyName, Department = c.Department, JobTitle = c.JobTitle,
            Emails = c.Emails.ToList(), BusinessPhone = c.BusinessPhone, MobilePhone = c.MobilePhone, Address = c.Address, Categories = c.Categories.ToList(),
        };
        using var f = new ContactEditForm(copy, _catColors.Keys);
        f.Font = Font;
        if (f.ShowDialog(FindForm()) != DialogResult.OK) return;
        if (Theme.Busy(this, "儲存聯絡人", () => _s.Store.SaveContact(copy))) Reload();
    }

    private void Export()
    {
        using var dlg = new SaveFileDialog { Filter = "CSV（Excel 可開啟）|*.csv", FileName = $"聯絡人_{DateTime.Now:yyyyMMdd}.csv" };
        if (dlg.ShowDialog(FindForm()) != DialogResult.OK) return;
        var sb = new System.Text.StringBuilder("姓名,公司,部門,職稱,Email,公司電話,手機,地址,類別\r\n");
        static string Q(string s) => "\"" + (s ?? "").Replace("\"", "\"\"") + "\"";
        foreach (var c in Filtered())
            sb.Append(string.Join(",", Q(c.FullName), Q(c.CompanyName), Q(c.Department), Q(c.JobTitle), Q(string.Join("; ", c.Emails)),
                Q(c.BusinessPhone), Q(c.MobilePhone), Q(c.Address), Q(string.Join("、", c.Categories)))).Append("\r\n");
        if (Theme.Busy(this, "匯出", () => File.WriteAllText(dlg.FileName, sb.ToString(), new System.Text.UTF8Encoding(true))))
            (FindForm() as MainForm)?.SetStatus("已匯出聯絡人：" + dlg.FileName);
    }
}
