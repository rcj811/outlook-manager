using System.Runtime.CompilerServices;

namespace OutlookManager.App.Ui;

/// <summary>字型角色：相對於基本字型的倍率與樣式，切換字型大小時會一起重算。</summary>
public sealed record FontRole(float Scale, FontStyle Style);

public static class Theme
{
    public static readonly Color Navy = Hex("#1E3A5F");
    public static readonly Color NavyLight = Hex("#2C4C75");
    public static readonly Color Accent = Hex("#1F5FBF");
    public static readonly Color AccentDark = Hex("#15457F");
    public static readonly Color Background = Hex("#EEF1F5");
    public static readonly Color Side = Hex("#F7F9FB");
    public static readonly Color Border = Hex("#D5DBE3");
    public static readonly Color InputBorder = Hex("#C5CDD8");
    public static readonly Color Text = Hex("#1F2430");
    public static readonly Color Muted = Hex("#4A5262");
    public static readonly Color Selected = Hex("#DCE7F7");
    public static readonly Color SelectedStrong = Hex("#CFE0F7");
    public static readonly Color InBack = Hex("#EAF1FB");
    public static readonly Color InFore = Hex("#1F5FBF");
    public static readonly Color OutBack = Hex("#FFF4E0");
    public static readonly Color OutFore = Hex("#9A4A04");
    public static readonly Color Danger = Hex("#B42318");
    public static readonly Color DangerBack = Hex("#FDECEC");
    public static readonly Color Success = Hex("#2E7D32");
    public static readonly Color Warning = Hex("#7A3E06");
    public static readonly Color WarningBack = Hex("#FFF4E0");

    /// <summary>可選的資料夾顏色（背景, 文字）。</summary>
    public static readonly (string Name, string Back, string Fore)[] Swatches =
    {
        ("紅", "#FDECEC", "#8A1C14"),
        ("橘", "#FFF4E0", "#7A3E06"),
        ("黃", "#FFF9C4", "#6B5800"),
        ("綠", "#E3F1E4", "#1E5E22"),
        ("藍", "#EAF1FB", "#15457F"),
        ("紫", "#EEE8F7", "#4E3A78"),
        ("灰", "#EEF0F3", "#3D4452"),
    };

    public static Color Hex(string? hex)
    {
        try { return string.IsNullOrWhiteSpace(hex) ? Color.Empty : ColorTranslator.FromHtml(hex); }
        catch { return Color.Empty; }
    }

    public static string ToHex(Color c) => $"#{c.R:X2}{c.G:X2}{c.B:X2}";

    /// <summary>Outlook 類別顏色（OlCategoryColor 1～25）的近似色。</summary>
    public static Color CategoryColor(int outlookColor) => outlookColor switch
    {
        1 => Hex("#E7514A"), 2 => Hex("#F09A3E"), 3 => Hex("#B07A3E"), 4 => Hex("#E5C33A"), 5 => Hex("#4CAF50"),
        6 => Hex("#2BA39A"), 7 => Hex("#7A9A3A"), 8 => Hex("#1F5FBF"), 9 => Hex("#6B4FA0"), 10 => Hex("#B0306A"),
        11 => Hex("#9AA5B1"), 12 => Hex("#5F6B78"), 13 => Hex("#7B8794"), 14 => Hex("#3D4452"), 15 => Hex("#1F2430"),
        16 => Hex("#A4262C"), 17 => Hex("#C0571B"), 18 => Hex("#7A4E1E"), 19 => Hex("#9A7B00"), 20 => Hex("#1E6B23"),
        21 => Hex("#0E6B63"), 22 => Hex("#4F6B1E"), 23 => Hex("#15457F"), 24 => Hex("#4E3A78"), 25 => Hex("#7A1E4C"),
        _ => Hex("#8A93A3"),
    };

    // ---------- 字型 ----------

    private static readonly ConditionalWeakTable<Control, FontRole> Roles = new();

    public static T Role<T>(T control, float scale, FontStyle style = FontStyle.Regular) where T : Control
    {
        Roles.AddOrUpdate(control, new FontRole(scale, style));
        return control;
    }

    public static T Bold<T>(T control, float scale = 1f) where T : Control => Role(control, scale, FontStyle.Bold);

    /// <summary>從 root 往下，替有字型角色的控制項重新設定字型（其他控制項自動繼承 root 字型）。</summary>
    public static void ApplyFonts(Control root, Font baseFont)
    {
        foreach (Control c in root.Controls)
        {
            if (Roles.TryGetValue(c, out var role))
                c.Font = new Font(baseFont.FontFamily, baseFont.Size * role.Scale, role.Style);
            ApplyFonts(c, baseFont);
        }
    }

    // ---------- 分割視窗 ----------

    /// <summary>設定左欄（Panel1）寬度；視窗還沒排好時，等有實際大小再套用。</summary>
    public static void SplitLeft(SplitContainer sc, Func<int> width) =>
        WhenReady(sc, () => sc.SplitterDistance = Clamp(sc, width()));

    /// <summary>設定右欄（Panel2）寬度。</summary>
    public static void SplitRight(SplitContainer sc, Func<int> width) =>
        WhenReady(sc, () => sc.SplitterDistance = Clamp(sc, sc.Width - sc.SplitterWidth - width()));

    private static int Clamp(SplitContainer sc, int d)
    {
        var max = Math.Max(sc.Panel1MinSize, sc.Width - sc.Panel2MinSize - sc.SplitterWidth);
        return Math.Clamp(d, sc.Panel1MinSize, max);
    }

    private static void WhenReady(SplitContainer sc, Action apply)
    {
        if (sc.Width > 400) { try { apply(); } catch { } return; }
        EventHandler? h = null;
        h = (_, _) =>
        {
            if (sc.Width <= 400) return;
            sc.SizeChanged -= h;
            try { apply(); } catch { }
        };
        sc.SizeChanged += h;
    }

    // ---------- 控制項工廠 ----------

    public static Button Button(string text, EventHandler? click = null, bool primary = false, Color? fore = null, Color? back = null)
    {
        var b = new Button
        {
            Text = text,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            FlatStyle = FlatStyle.Flat,
            Padding = new Padding(10, 5, 10, 5),
            Margin = new Padding(3),
            BackColor = back ?? (primary ? Accent : Color.White),
            ForeColor = fore ?? (primary ? Color.White : Text),
            UseVisualStyleBackColor = false,
            Cursor = Cursors.Hand,
        };
        b.FlatAppearance.BorderColor = primary ? Accent : InputBorder;
        if (primary) Bold(b);
        if (click != null) b.Click += click;
        return b;
    }

    public static Label Label(string text, Color? fore = null, bool bold = false, float scale = 1f)
    {
        var l = new Label
        {
            Text = text,
            AutoSize = true,
            ForeColor = fore ?? Text,
            Margin = new Padding(3, 6, 3, 3),
            BackColor = Color.Transparent,
        };
        if (bold || scale != 1f) Role(l, scale, bold ? FontStyle.Bold : FontStyle.Regular);
        return l;
    }

    public static Label Pill(string text, Color back, Color fore)
    {
        var l = Role(new Label
        {
            Text = text,
            AutoSize = true,
            BackColor = back,
            ForeColor = fore,
            Padding = new Padding(8, 2, 8, 2),
            Margin = new Padding(2, 4, 2, 2),
        }, 0.9f);
        return l;
    }

    public static FlowLayoutPanel Flow(FlowDirection dir = FlowDirection.LeftToRight, bool wrap = true) => new()
    {
        FlowDirection = dir,
        WrapContents = wrap,
        AutoSize = true,
        AutoSizeMode = AutoSizeMode.GrowAndShrink,
        Margin = new Padding(0),
        Padding = new Padding(0),
    };

    public static DataGridView Grid()
    {
        var g = new DataGridView
        {
            Dock = DockStyle.Fill,
            BackgroundColor = Color.White,
            BorderStyle = BorderStyle.None,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AllowUserToResizeRows = false,
            ReadOnly = true,
            RowHeadersVisible = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            MultiSelect = false,
            AutoGenerateColumns = false,
            CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
            GridColor = Hex("#E3E7ED"),
            ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize,
            EnableHeadersVisualStyles = false,
        };
        g.ColumnHeadersDefaultCellStyle.BackColor = Color.White;
        g.ColumnHeadersDefaultCellStyle.ForeColor = Muted;
        g.ColumnHeadersDefaultCellStyle.SelectionBackColor = Color.White;
        g.ColumnHeadersDefaultCellStyle.Padding = new Padding(4, 6, 4, 6);
        g.DefaultCellStyle.SelectionBackColor = SelectedStrong;
        g.DefaultCellStyle.SelectionForeColor = Text;
        g.DefaultCellStyle.Padding = new Padding(4, 0, 4, 0);
        g.ColumnHeaderMouseClick += (_, _) => { };
        return g;
    }

    public static void FitGridRows(DataGridView g)
    {
        var h = (int)(g.Font.Height * 2.0);
        g.RowTemplate.Height = h;
        foreach (DataGridViewRow r in g.Rows) r.Height = h;
    }

    public static DataGridViewTextBoxColumn Col(string header, int fillWeight = 100, int? width = null)
    {
        var c = new DataGridViewTextBoxColumn
        {
            HeaderText = header,
            SortMode = DataGridViewColumnSortMode.NotSortable,
        };
        if (width.HasValue) { c.AutoSizeMode = DataGridViewAutoSizeColumnMode.None; c.Width = width.Value; }
        else { c.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill; c.FillWeight = fillWeight; }
        return c;
    }

    public static string FormatTime(DateTime t)
    {
        if (t == DateTime.MinValue) return "";
        var today = DateTime.Today;
        if (t.Date == today) return t.ToString("HH:mm");
        if (t.Date == today.AddDays(-1)) return "昨天";
        if (t.Year == today.Year) return t.ToString("MM/dd");
        return t.ToString("yyyy/MM/dd");
    }

    /// <summary>自我測試模式：不跳出訊息框，錯誤直接丟出例外。</summary>
    public static Action<string>? SelfTestLog { get; set; }

    public static void Error(IWin32Window? owner, string message, Exception? ex = null)
    {
        if (SelfTestLog != null) throw new InvalidOperationException(message + (ex == null ? "" : "：" + ex), ex);
        MessageBox.Show(owner, ex == null ? message : $"{message}\n\n{ex.Message}", "Outlook 郵件管家", MessageBoxButtons.OK, MessageBoxIcon.Warning);
    }

    public static void Info(IWin32Window? owner, string message)
    {
        if (SelfTestLog != null) { SelfTestLog("訊息：" + message); return; }
        MessageBox.Show(owner, message, "Outlook 郵件管家", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    public static bool Confirm(IWin32Window? owner, string message)
    {
        if (SelfTestLog != null) { SelfTestLog("詢問（回答否）：" + message); return false; }
        return MessageBox.Show(owner, message, "Outlook 郵件管家", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes;
    }

    /// <summary>執行可能較久的操作：顯示等待游標，錯誤以訊息框呈現。</summary>
    public static bool Busy(Control owner, string what, Action action)
    {
        var old = Cursor.Current;
        Cursor.Current = Cursors.WaitCursor;
        try { action(); return true; }
        catch (Exception ex) { Error(owner.FindForm(), what + "失敗", ex); return false; }
        finally { Cursor.Current = old; }
    }
}
