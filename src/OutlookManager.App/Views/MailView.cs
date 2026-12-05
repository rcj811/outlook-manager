using System.Diagnostics;
using System.Net;
using OutlookManager.App.Forms;
using OutlookManager.App.Ui;
using OutlookManager.Core;

namespace OutlookManager.App.Views;

/// <summary>主畫面：資料夾、郵件清單、預覽、右鍵整理。</summary>
public sealed class MailView : UserControl, IAppView
{
    private readonly AppState _s;
    private readonly TreeView _tree = new()
    {
        Dock = DockStyle.Fill,
        BorderStyle = BorderStyle.None,
        BackColor = Theme.Side,
        FullRowSelect = true,
        HideSelection = false,
        ShowLines = false,
        ShowPlusMinus = true,
        ShowRootLines = false,
    };
    private readonly DataGridView _grid = Theme.Grid();
    private readonly Label _listTitle = Theme.Label("", bold: true, scale: 1.1f);
    private readonly Label _listCount = Theme.Label("", Theme.Muted);
    private readonly TextBox _search = new() { Width = 220, PlaceholderText = "搜尋寄件者、主旨…" };
    private readonly FlowLayoutPanel _toolbar = Theme.Flow();
    private readonly FlowLayoutPanel _legend = Theme.Flow();
    private readonly ContextMenuStrip _menu = new();

    // 預覽
    private readonly FlowLayoutPanel _pills = Theme.Flow();
    private readonly Label _subject = Theme.Label("", bold: true, scale: 1.3f);
    private readonly Label _meta = Theme.Label("", Theme.Text);
    private readonly WebBrowser _browser = new()
    {
        Dock = DockStyle.Fill,
        ScriptErrorsSuppressed = true,
        IsWebBrowserContextMenuEnabled = true,
        AllowWebBrowserDrop = false,
        WebBrowserShortcutsEnabled = true,
    };
    private readonly RichTextBox _text = new()
    {
        Dock = DockStyle.Fill,
        ReadOnly = true,
        BorderStyle = BorderStyle.None,
        BackColor = Color.White,
        DetectUrls = true,
        Visible = false,
    };
    private int _pendingZoom = 100;
    private readonly FlowLayoutPanel _attachments = Theme.Flow();
    private readonly FlowLayoutPanel _previewButtons = Theme.Flow();
    private readonly TableLayoutPanel _preview = new() { Dock = DockStyle.Fill, BackColor = Color.White, ColumnCount = 1, Padding = new Padding(14, 10, 14, 10) };
    private readonly SplitContainer _outer = new() { Dock = DockStyle.Fill, FixedPanel = FixedPanel.Panel1, BorderStyle = BorderStyle.None };
    private readonly SplitContainer _inner = new() { Dock = DockStyle.Fill, BorderStyle = BorderStyle.None };

    private string _currentPath = "";
    private List<MailItemInfo> _mails = new();
    private MailItemInfo? _shown;
    private bool _loaded;
    private bool _dirty;
    private Font? _boldFont;

    public MailView(AppState state)
    {
        _s = state;
        BackColor = Theme.Background;

        BuildToolbar();
        BuildList();
        BuildPreview();

        _outer.Panel1.Controls.Add(_tree);
        _outer.Panel1.BackColor = Theme.Side;
        _outer.Panel1.Padding = new Padding(6);
        _inner.Panel1.Controls.Add(ListPanel());
        _inner.Panel2.Controls.Add(_preview);
        _outer.Panel2.Controls.Add(_inner);

        Controls.Add(_outer);
        Controls.Add(_toolbar);

        _tree.AfterSelect += (_, e) => { if (e.Node?.Tag is string p) LoadFolder(p); };
        _tree.BeforeSelect += (_, e) => { if (e.Node?.Tag is not string) e.Cancel = true; };
        _s.MailChanged += (_, _) => { if (Visible) RefreshAll(); else _dirty = true; };
        _s.SettingsChanged += (_, _) => { if (_loaded) { BuildToolbarActions(); BuildLegend(); _grid.Invalidate(); } };
    }

    // ---------------- 版面 ----------------

    private readonly FlowLayoutPanel _actions = Theme.Flow(wrap: false);
    private readonly CheckBox _previewToggle = new() { Text = "預覽窗格", AutoSize = true, Checked = true, Margin = new Padding(12, 9, 3, 3) };

    private void BuildToolbar()
    {
        _toolbar.Dock = DockStyle.Top;
        _toolbar.AutoSize = true;
        _toolbar.BackColor = Color.White;
        _toolbar.Padding = new Padding(10, 6, 10, 6);
        _toolbar.Controls.Add(Theme.Button("＋ 新郵件", (_, _) => Compose(null), primary: true));
        _toolbar.Controls.Add(Theme.Button("重新整理", (_, _) => RefreshAll()));
        _toolbar.Controls.Add(Theme.Button("回覆", (_, _) => WithSelected(m => Reply(m, false))));
        _toolbar.Controls.Add(Theme.Button("全部回覆", (_, _) => WithSelected(m => Reply(m, true))));
        _toolbar.Controls.Add(Theme.Button("轉寄", (_, _) => WithSelected(Forward)));
        _toolbar.Controls.Add(_actions);
        _toolbar.Controls.Add(Theme.Button("立即整理", (_, _) => OrganizeNow()));
        _toolbar.Controls.Add(_previewToggle);
        _previewToggle.CheckedChanged += (_, _) =>
        {
            _inner.Panel2Collapsed = !_previewToggle.Checked;
            _s.Settings.ShowPreviewPane = _previewToggle.Checked;
            _s.SaveSettings();
        };
        var search = Theme.Flow(wrap: false);
        var searchLabel = Theme.Label("搜尋", Theme.Muted);
        searchLabel.Margin = new Padding(16, 9, 3, 3);
        search.Controls.Add(searchLabel);
        _search.Margin = new Padding(3, 6, 3, 3);
        _search.TextChanged += (_, _) => FillGrid();
        search.Controls.Add(_search);
        _toolbar.Controls.Add(search);
        BuildToolbarActions();
    }

    /// <summary>每個手動整理資料夾一個按鈕（設定追蹤、已結案…）。</summary>
    private void BuildToolbarActions()
    {
        _actions.Controls.Clear();
        foreach (var f in _s.Settings.Organize.Folders.Where(f => f.Kind == OrganizeKind.Manual))
        {
            var folder = f;
            var b = Theme.Button(folder.DisplayMenuText, (_, _) => MoveSelected(folder),
                fore: Theme.Hex(folder.ForeColor), back: Theme.Hex(folder.BackColor));
            Theme.Bold(b);
            b.FlatAppearance.BorderColor = Theme.Hex(folder.ForeColor);
            _actions.Controls.Add(b);
        }
        Theme.ApplyFonts(_actions, Font);
    }

    private void BuildList()
    {
        _grid.MultiSelect = true;
        _grid.Columns.Add(Theme.Col("標記", width: 70));
        _grid.Columns.Add(Theme.Col("寄件者", 25));
        _grid.Columns.Add(Theme.Col("主旨", 60));
        _grid.Columns.Add(Theme.Col("類別", 15));
        _grid.Columns.Add(Theme.Col("日期", width: 110));
        _grid.CellFormatting += OnCellFormatting;
        _grid.SelectionChanged += (_, _) => ShowSelected();
        _grid.CellDoubleClick += (_, e) => { if (e.RowIndex >= 0) WithSelected(Open); };
        _grid.CellMouseDown += (_, e) =>
        {
            if (e.Button != MouseButtons.Right || e.RowIndex < 0) return;
            if (!_grid.Rows[e.RowIndex].Selected)
            {
                _grid.ClearSelection();
                _grid.Rows[e.RowIndex].Selected = true;
                _grid.CurrentCell = _grid.Rows[e.RowIndex].Cells[1];
            }
        };
        _grid.KeyDown += (_, e) => { if (e.KeyCode == Keys.Apps) _menu.Show(_grid, new Point(40, 40)); };
        _menu.Opening += (_, e) => e.Cancel = !BuildMenu();
        _grid.ContextMenuStrip = _menu;
    }

    private Control ListPanel()
    {
        var head = Theme.Flow(wrap: false);
        head.Dock = DockStyle.Top;
        head.BackColor = Color.White;
        head.Padding = new Padding(10, 6, 10, 4);
        head.Controls.Add(_listTitle);
        head.Controls.Add(_listCount);

        _legend.Dock = DockStyle.Bottom;
        _legend.BackColor = Color.White;
        _legend.Padding = new Padding(10, 4, 10, 4);
        BuildLegend();

        var panel = new Panel { Dock = DockStyle.Fill, BackColor = Color.White };
        panel.Controls.Add(_grid);
        panel.Controls.Add(_legend);
        panel.Controls.Add(head);
        return panel;
    }

    private void BuildLegend()
    {
        _legend.Controls.Clear();
        _legend.Controls.Add(Theme.Label("顏色：", Theme.Muted, scale: 0.9f));
        foreach (var f in _s.Settings.Organize.Folders)
            _legend.Controls.Add(Theme.Pill(f.Name, Theme.Hex(f.BackColor), Theme.Hex(f.ForeColor)));
        _legend.Controls.Add(Theme.Label("紅字＝寄件者標示重要　粗體＝未讀　在信上按右鍵可整理", Theme.Muted, scale: 0.9f));
        Theme.ApplyFonts(_legend, Font);
    }

    private void BuildPreview()
    {
        _preview.RowStyles.Add(new RowStyle(SizeType.AutoSize));  // pills
        _preview.RowStyles.Add(new RowStyle(SizeType.AutoSize));  // subject
        _preview.RowStyles.Add(new RowStyle(SizeType.AutoSize));  // meta
        _preview.RowStyles.Add(new RowStyle(SizeType.Percent, 100)); // body
        _preview.RowStyles.Add(new RowStyle(SizeType.AutoSize));  // attachments
        _preview.RowStyles.Add(new RowStyle(SizeType.AutoSize));  // buttons
        _preview.Controls.Add(_pills, 0, 0);
        _preview.Controls.Add(_subject, 0, 1);
        _preview.Controls.Add(_meta, 0, 2);
        var bodyHost = new Panel { Dock = DockStyle.Fill, BorderStyle = BorderStyle.FixedSingle, Margin = new Padding(0, 8, 0, 8) };
        bodyHost.Controls.Add(_browser);
        bodyHost.Controls.Add(_text);
        _text.LinkClicked += (_, e) =>
        {
            try { Process.Start(new ProcessStartInfo(e.LinkText!) { UseShellExecute = true }); } catch { }
        };
        _browser.DocumentCompleted += (_, _) => ApplyBrowserZoom();
        _preview.Controls.Add(bodyHost, 0, 3);
        _preview.Controls.Add(_attachments, 0, 4);
        _preview.Controls.Add(_previewButtons, 0, 5);
        _preview.Resize += (_, _) => _subject.MaximumSize = new Size(Math.Max(200, _preview.ClientSize.Width - 30), 0);

        _previewButtons.Controls.Add(Theme.Button("回覆", (_, _) => { if (_shown != null) Reply(_shown, false); }, primary: true));
        _previewButtons.Controls.Add(Theme.Button("全部回覆", (_, _) => { if (_shown != null) Reply(_shown, true); }));
        _previewButtons.Controls.Add(Theme.Button("轉寄", (_, _) => { if (_shown != null) Forward(_shown); }));
        _previewButtons.Controls.Add(Theme.Button("在 Outlook 開啟", (_, _) => { if (_shown != null) Open(_shown); }));
        _previewButtons.Controls.Add(Theme.Button("往來紀錄 →", (_, _) => { if (_shown != null) History(_shown); }, fore: Theme.Accent));

        _browser.Navigating += (_, e) =>
        {
            var url = e.Url?.ToString() ?? "";
            if (url.StartsWith("http", StringComparison.OrdinalIgnoreCase) || url.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase))
            {
                e.Cancel = true;
                try { Process.Start(new ProcessStartInfo(url) { UseShellExecute = true }); } catch { }
            }
        };
        _browser.NewWindow += (_, e) => e.Cancel = true;
        ShowEmptyPreview();
    }

    public void ApplyFont()
    {
        _boldFont = new Font(Font, FontStyle.Bold);
        Theme.FitGridRows(_grid);
        _grid.Columns[0].Width = (int)(Font.Height * 2.2);
        _grid.Columns[1].MinimumWidth = Font.Height * 4;
        _grid.Columns[2].MinimumWidth = Font.Height * 8;
        _grid.Columns[3].MinimumWidth = Font.Height * 3;
        _grid.Columns[4].Width = (int)(Font.Height * 4.8);
        _previewToggle.Checked = _s.Settings.ShowPreviewPane;
        _inner.Panel2Collapsed = !_s.Settings.ShowPreviewPane;
        Theme.SplitLeft(_outer, () => Math.Min(Font.Height * 13, (int)(_outer.Width * 0.24)));
        Theme.SplitRight(_inner, () => Math.Min(Math.Max(Font.Height * 20, (int)(_inner.Width * 0.40)), (int)(_inner.Width * 0.5)));
        _tree.ItemHeight = (int)(Font.Height * 1.7);
        _menu.Font = Font;
        if (_loaded) BuildTree();
        if (_shown != null) ShowMail(_shown);
    }

    public void OnActivated()
    {
        if (!_loaded) { _loaded = true; RefreshAll(); }
        else if (_dirty) RefreshAll();
    }

    // ---------------- 資料 ----------------

    private void RefreshAll()
    {
        _dirty = false;
        Theme.Busy(this, "讀取 Outlook", () =>
        {
            foreach (var f in _s.Settings.Organize.Folders) _s.Store.EnsureOrganizeFolder(f.Name);
            BuildTree();
            LoadFolder(string.IsNullOrEmpty(_currentPath) ? _s.Store.InboxPath : _currentPath);
        });
    }

    private void BuildTree()
    {
        var folders = _s.Store.GetFolderTree();
        var selected = _currentPath;
        _tree.BeginUpdate();
        _tree.Nodes.Clear();
        var bold = new Font(Font, FontStyle.Bold);

        var org = new TreeNode("整理資料夾") { NodeFont = bold, ForeColor = Theme.Muted };
        var inboxInfo = MailCache.Find(folders, _s.Store.InboxPath);
        org.Nodes.Add(new TreeNode($"收件匣（未整理）{Count(inboxInfo, unread: true)}") { Tag = _s.Store.InboxPath, NodeFont = bold });
        foreach (var f in _s.Settings.Organize.Folders)
        {
            var path = _s.OrganizeFolderPath(f);
            var info = MailCache.Find(folders, path);
            org.Nodes.Add(new TreeNode($"■ {f.Name}{Count(info, unread: false)}") { Tag = path, ForeColor = Theme.Hex(f.ForeColor), NodeFont = bold });
        }
        _tree.Nodes.Add(org);

        var all = new TreeNode("Outlook 資料夾") { NodeFont = bold, ForeColor = Theme.Muted };
        foreach (var root in folders) all.Nodes.Add(MakeNode(root));
        _tree.Nodes.Add(all);
        org.Expand();
        all.Expand();
        foreach (TreeNode n in all.Nodes) n.Expand();
        _tree.EndUpdate();
        SelectNode(_tree.Nodes, selected);
    }

    private static string Count(FolderInfo? f, bool unread)
    {
        if (f == null) return "";
        var n = unread ? f.UnreadCount : f.ItemCount;
        return n > 0 ? $"  ({n})" : "";
    }

    private static TreeNode MakeNode(FolderInfo f)
    {
        var node = new TreeNode(f.Name + (f.UnreadCount > 0 ? $"  ({f.UnreadCount})" : "")) { Tag = f.Path };
        foreach (var c in f.Children) node.Nodes.Add(MakeNode(c));
        return node;
    }

    private bool SelectNode(TreeNodeCollection nodes, string path)
    {
        foreach (TreeNode n in nodes)
        {
            if (n.Tag is string p && string.Equals(p, path, StringComparison.OrdinalIgnoreCase))
            {
                _tree.SelectedNode = n;
                return true;
            }
            if (SelectNode(n.Nodes, path)) return true;
        }
        return false;
    }

    private void LoadFolder(string path)
    {
        if (string.IsNullOrEmpty(path)) return;
        _currentPath = path;
        Theme.Busy(this, "讀取郵件", () =>
        {
            _mails = _s.Store.GetMails(path, _s.Settings.ListLimit).ToList();
            var folder = _s.Settings.Organize.Folders.FirstOrDefault(f => string.Equals(_s.OrganizeFolderPath(f), path, StringComparison.OrdinalIgnoreCase));
            _listTitle.Text = string.Equals(path, _s.Store.InboxPath, StringComparison.OrdinalIgnoreCase)
                ? "收件匣（未整理）"
                : folder?.Name ?? path[(path.LastIndexOf('\\') + 1)..];
            _listTitle.ForeColor = folder != null ? Theme.Hex(folder.ForeColor) : Theme.Text;
            FillGrid();
        });
    }

    private bool IsSentView => string.Equals(_currentPath, _s.Store.SentPath, StringComparison.OrdinalIgnoreCase);

    private void FillGrid()
    {
        var q = _search.Text.Trim();
        var list = string.IsNullOrEmpty(q)
            ? _mails
            : _mails.Where(m => m.Subject.Contains(q, StringComparison.OrdinalIgnoreCase)
                                || m.SenderName.Contains(q, StringComparison.OrdinalIgnoreCase)
                                || m.SenderEmail.Contains(q, StringComparison.OrdinalIgnoreCase)
                                || m.To.Contains(q, StringComparison.OrdinalIgnoreCase)).ToList();
        _grid.Columns[1].HeaderText = IsSentView ? "收件者" : "寄件者";
        _grid.SuspendLayout();
        _grid.Rows.Clear();
        foreach (var m in list)
        {
            var mark = (m.Importance == 2 ? "！" : "") + (m.HasAttachments ? "附" : "");
            var who = m.IsSent ? "→ " + m.To : m.SenderName;
            var i = _grid.Rows.Add(mark.Trim(), who, m.Subject, m.Categories, Theme.FormatTime(m.Time));
            _grid.Rows[i].Tag = m;
        }
        _grid.ResumeLayout();
        var unread = list.Count(m => m.UnRead);
        _listCount.Text = $"{list.Count} 封" + (unread > 0 ? $"，{unread} 封未讀" : "") +
                          (_mails.Count >= _s.Settings.ListLimit ? $"（只顯示最新 {_s.Settings.ListLimit} 封）" : "") + "　·　按右鍵即可整理";
        if (_grid.Rows.Count == 0) ShowEmptyPreview();
    }

    private void OnCellFormatting(object? sender, DataGridViewCellFormattingEventArgs e)
    {
        if (e.RowIndex < 0 || _grid.Rows[e.RowIndex].Tag is not MailItemInfo m || e.CellStyle == null) return;
        var folder = _s.ColorFolderFor(m);
        if (folder != null)
        {
            e.CellStyle.BackColor = Theme.Hex(folder.BackColor);
            e.CellStyle.ForeColor = Theme.Hex(folder.ForeColor);
        }
        if (m.Importance == 2) e.CellStyle.ForeColor = Theme.Danger;
        e.CellStyle.SelectionForeColor = e.CellStyle.ForeColor;
        if (m.UnRead && _boldFont != null) e.CellStyle.Font = _boldFont;
    }

    private List<MailItemInfo> Selected() =>
        _grid.SelectedRows.Cast<DataGridViewRow>().Select(r => r.Tag).OfType<MailItemInfo>().ToList();

    private void WithSelected(Action<MailItemInfo> action)
    {
        var m = (_grid.CurrentRow?.Tag as MailItemInfo) ?? Selected().FirstOrDefault();
        if (m == null) { Theme.Info(FindForm(), "請先選一封信"); return; }
        try { action(m); }
        catch (Exception ex) { Theme.Error(FindForm(), "操作失敗", ex); }
    }

    // ---------------- 預覽 ----------------

    private void ShowSelected()
    {
        if (_grid.CurrentRow?.Tag is MailItemInfo m && _grid.SelectedRows.Count <= 1) ShowMail(m);
    }

    private void ShowEmptyPreview()
    {
        _shown = null;
        _pills.Controls.Clear();
        _subject.Text = "請在左邊選一封信";
        _meta.Text = "";
        _attachments.Controls.Clear();
        _previewButtons.Visible = false;
        _text.Visible = false;
        _browser.Visible = true;
        _browser.DocumentText = "<html><body></body></html>";
    }

    private void ShowMail(MailItemInfo m)
    {
        MailDetail d;
        try { d = _s.Store.GetMailDetail(m); }
        catch (Exception ex) { _subject.Text = "無法讀取這封信"; _meta.Text = ex.Message; return; }
        _shown = m;
        _previewButtons.Visible = true;

        _pills.Controls.Clear();
        var folder = _s.FolderOf(m);
        _pills.Controls.Add(folder != null
            ? Theme.Pill("位置：" + folder.Name, Theme.Hex(folder.BackColor), Theme.Hex(folder.ForeColor))
            : Theme.Pill("位置：" + m.FolderName, Theme.Hex("#F2F4F7"), Theme.Text));
        if (m.Importance == 2) _pills.Controls.Add(Theme.Pill("重要性：高", Theme.DangerBack, Theme.Danger));
        foreach (var c in m.Categories.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
            _pills.Controls.Add(Theme.Pill(c, Theme.Selected, Theme.Accent));
        Theme.ApplyFonts(_pills, Font);

        _subject.Text = string.IsNullOrEmpty(m.Subject) ? "（無主旨）" : m.Subject;
        _meta.Text = $"寄件者：{m.SenderName} <{m.SenderEmail}>\n收件者：{d.Info.To}" +
                     (string.IsNullOrEmpty(d.Info.Cc) ? "" : $"\n副本：{d.Info.Cc}") +
                     $"\n日期：{m.Time:yyyy/MM/dd（ddd）HH:mm}";

        _attachments.Controls.Clear();
        foreach (var a in d.Attachments)
        {
            var att = a;
            var link = new LinkLabel { Text = $"附件：{a.FileName}（{FormatUtil.Size(a.Size)}）", AutoSize = true, Margin = new Padding(3, 4, 12, 4) };
            link.LinkClicked += (_, _) => SaveAttachment(m, att);
            _attachments.Controls.Add(link);
        }

        if (string.IsNullOrWhiteSpace(d.HtmlBody))
        {
            // 純文字信：用文字框顯示，字級跟著程式設定
            _text.Font = new Font(Font.FontFamily, Font.Size * _s.Settings.BodyZoom / 100f);
            _text.Text = d.TextBody;
            _text.Visible = true;
            _browser.Visible = false;
        }
        else
        {
            _pendingZoom = (int)(_s.Settings.BodyZoom * (_s.Settings.FontSize / 10.5f));
            _text.Visible = false;
            _browser.Visible = true;
            _browser.DocumentText = BuildHtml(d);
        }

        if (m.UnRead)
        {
            try { _s.Store.MarkRead(m, true); m.UnRead = false; _grid.InvalidateRow(_grid.CurrentRow!.Index); } catch { }
        }
    }

    /// <summary>用瀏覽元件本身的縮放（等同 IE 的 Ctrl＋滾輪），HTML 信裡寫死的字級也會一起放大。</summary>
    private void ApplyBrowserZoom()
    {
        try
        {
            dynamic? ax = _browser.ActiveXInstance;
            ax?.ExecWB(63 /* OLECMDID_OPTICAL_ZOOM */, 2 /* DONTPROMPTUSER */, Math.Clamp(_pendingZoom, 10, 1000), IntPtr.Zero);
        }
        catch { }
    }

    private static string BuildHtml(MailDetail d)
    {
        var style = "<meta http-equiv=\"X-UA-Compatible\" content=\"IE=edge\"><meta charset=\"utf-8\"><style>body{margin:10px;word-wrap:break-word}</style>";
        var html = d.HtmlBody;
        var i = html.IndexOf("<head", StringComparison.OrdinalIgnoreCase);
        if (i >= 0)
        {
            var close = html.IndexOf('>', i);
            if (close > 0) return html.Insert(close + 1, style);
        }
        return "<html><head>" + style + "</head><body>" + html + "</body></html>";
    }

    private void SaveAttachment(MailItemInfo m, AttachmentInfo a)
    {
        using var dlg = new SaveFileDialog { FileName = a.FileName, Title = "儲存附件" };
        if (dlg.ShowDialog(FindForm()) != DialogResult.OK) return;
        if (Theme.Busy(this, "儲存附件", () => _s.Store.SaveAttachment(m, a.Index, dlg.FileName)) &&
            Theme.Confirm(FindForm(), "已儲存，要現在開啟嗎？"))
        {
            try { Process.Start(new ProcessStartInfo(dlg.FileName) { UseShellExecute = true }); } catch { }
        }
    }

    // ---------------- 右鍵選單與動作 ----------------

    private bool BuildMenu()
    {
        _menu.Items.Clear();
        var sel = Selected();
        if (sel.Count == 0) return false;
        var first = sel[0];
        var title = sel.Count == 1 ? $"{(first.IsSent ? "→ " + first.To : first.SenderName)}｜{first.Subject}" : $"已選 {sel.Count} 封";
        _menu.Items.Add(new ToolStripLabel(title.Length > 40 ? title[..40] + "…" : title) { ForeColor = Theme.Muted });

        var currentFolder = _s.FolderOf(first);
        foreach (var f in _s.Settings.Organize.Folders)
        {
            if (currentFolder == f) continue;
            var folder = f;
            var item = new ToolStripMenuItem(folder.DisplayMenuText + $"　→ {folder.Name}")
            {
                BackColor = Theme.Hex(folder.BackColor),
                ForeColor = Theme.Hex(folder.ForeColor),
                Font = new Font(Font, folder.Kind == OrganizeKind.Manual ? FontStyle.Bold : FontStyle.Regular),
            };
            item.Click += (_, _) => MoveSelected(folder);
            _menu.Items.Add(item);
        }
        if (currentFolder != null || !string.Equals(first.FolderPath, first.IsSent ? _s.Store.SentPath : _s.Store.InboxPath, StringComparison.OrdinalIgnoreCase))
            _menu.Items.Add("移回" + (first.IsSent ? "寄件備份" : "收件匣"), null, (_, _) => MoveBack());

        _menu.Items.Add(new ToolStripSeparator());
        if (!first.IsSent && !string.IsNullOrEmpty(first.SenderEmail))
        {
            foreach (var f in _s.Settings.Organize.Folders.Where(f => f.Kind == OrganizeKind.Auto))
            {
                var folder = f;
                var already = AddressMatcher.MatchesAny(folder.Addresses, first.SenderEmail);
                var item = new ToolStripMenuItem(already
                    ? $"把「{first.SenderName}」從「{folder.Name}」名單移除"
                    : $"把「{first.SenderName}」加入「{folder.Name}」聯絡人（以後自動整理）");
                item.Click += (_, _) => ToggleAutoContact(folder, first, already);
                _menu.Items.Add(item);
            }
            _menu.Items.Add(new ToolStripSeparator());
        }
        _menu.Items.Add("回覆", null, (_, _) => WithSelected(m => Reply(m, false)));
        _menu.Items.Add("全部回覆", null, (_, _) => WithSelected(m => Reply(m, true)));
        _menu.Items.Add("轉寄", null, (_, _) => WithSelected(Forward));
        _menu.Items.Add("在 Outlook 開啟", null, (_, _) => WithSelected(Open));
        _menu.Items.Add(first.UnRead ? "標示為已讀" : "標示為未讀", null, (_, _) => ToggleRead(sel, first.UnRead));
        _menu.Items.Add(new ToolStripSeparator());
        _menu.Items.Add("查看往來紀錄", null, (_, _) => WithSelected(History));
        return true;
    }

    private void MoveSelected(OrganizeFolder folder)
    {
        var sel = Selected();
        if (sel.Count == 0) { Theme.Info(FindForm(), "請先選擇要整理的信"); return; }
        var failed = 0;
        Theme.Busy(this, "移動郵件", () =>
        {
            foreach (var m in sel)
            {
                try { _s.Store.MoveToOrganizeFolder(m, folder.Name); }
                catch { failed++; }
            }
        });
        Status($"已將 {sel.Count - failed} 封移到「{folder.Name}」" + (failed > 0 ? $"（{failed} 封失敗）" : ""));
        _s.NotifyMailChanged();
    }

    private void MoveBack()
    {
        var sel = Selected();
        Theme.Busy(this, "移動郵件", () => { foreach (var m in sel) _s.Store.MoveToInbox(m); });
        Status($"已將 {sel.Count} 封移回");
        _s.NotifyMailChanged();
    }

    private void ToggleAutoContact(OrganizeFolder folder, MailItemInfo m, bool remove)
    {
        if (remove)
        {
            folder.Addresses.RemoveAll(a => AddressMatcher.Matches(a, m.SenderEmail) && !a.StartsWith('@'));
            _s.SaveSettings();
            Status($"已把 {m.SenderName} 從「{folder.Name}」名單移除");
            return;
        }
        folder.Addresses.Add(m.SenderEmail.ToLowerInvariant());
        _s.SaveSettings();
        if (Theme.Confirm(FindForm(), $"已把 {m.SenderName}（{m.SenderEmail}）加入「{folder.Name}」名單。\n\n要現在把收件匣裡他的信都整理到「{folder.Name}」嗎？"))
            OrganizeNow();
    }

    private void ToggleRead(List<MailItemInfo> sel, bool read)
    {
        Theme.Busy(this, "更新", () => { foreach (var m in sel) { _s.Store.MarkRead(m, read); m.UnRead = !read; } });
        _grid.Invalidate();
    }

    private void OrganizeNow()
    {
        OrganizeResult? r = null;
        Theme.Busy(this, "整理郵件", () => r = _s.RunOrganizer());
        if (r != null) Status(r.Summary());
    }

    private void Status(string text) => (FindForm() as MainForm)?.SetStatus(text);

    private void Compose(OutgoingMail? prefill)
    {
        using var f = new ComposeForm(_s, prefill);
        f.Font = Font;
        if (f.ShowDialog(FindForm()) == DialogResult.OK) Status(f.ResultMessage);
    }

    private void Reply(MailItemInfo m, bool all)
    {
        try { _s.Store.OpenReply(m, all); }
        catch (NotSupportedException)
        {
            Compose(new OutgoingMail { To = { m.SenderEmail }, Subject = "RE: " + TimelineBuilder.NormalizeSubject(m.Subject) });
        }
    }

    private void Forward(MailItemInfo m)
    {
        try { _s.Store.OpenForward(m); }
        catch (NotSupportedException) { Compose(new OutgoingMail { Subject = "FW: " + TimelineBuilder.NormalizeSubject(m.Subject) }); }
    }

    private void Open(MailItemInfo m)
    {
        try { _s.Store.OpenInOutlook(m); }
        catch (NotSupportedException ex) { Theme.Info(FindForm(), ex.Message); }
    }

    private void History(MailItemInfo m)
    {
        if (m.IsSent)
        {
            var email = AddressMatcher.ExtractEmails(m.To).FirstOrDefault();
            var name = m.To.Split(';')[0].Trim().Trim('\'');
            var c = email != null ? _s.ContactFor(name, email) : _s.Contacts.FirstOrDefault(x => x.FullName == name);
            if (c == null) { Theme.Info(FindForm(), "找不到收件者的 Email，無法查詢往來紀錄"); return; }
            _s.ShowHistory(c);
        }
        else _s.ShowHistory(_s.ContactFor(m.SenderName, m.SenderEmail));
    }
}
