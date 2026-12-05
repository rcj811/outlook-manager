using OutlookManager.Core;

namespace OutlookManager.App.Ui;

/// <summary>
/// 往來紀錄時間軸：左邊是對方寄來（收），右邊是我寄出（寄），中間是日期。
/// 自行繪製，字型大小跟著程式設定變化。
/// </summary>
public sealed class TimelinePanel : Panel
{
    private IReadOnlyList<TimelineMonth> _months = Array.Empty<TimelineMonth>();
    private readonly List<(Rectangle Rect, MailItemInfo Mail)> _hits = new();
    private readonly List<DrawOp> _ops = new();
    private int _contentHeight;
    private MailItemInfo? _hover;

    public event EventHandler<MailItemInfo>? MailClicked;
    public string EmptyText { get; set; } = "請在上方選擇聯絡人";

    private abstract record DrawOp(Rectangle Rect);
    private sealed record MonthOp(Rectangle Rect, string Title) : DrawOp(Rect);
    private sealed record CardOp(Rectangle Rect, TimelineEntry Entry, bool Sent, Rectangle Dot, string DateText) : DrawOp(Rect);

    public TimelinePanel()
    {
        DoubleBuffered = true;
        AutoScroll = true;
        BackColor = Theme.Background;
        SetStyle(ControlStyles.ResizeRedraw | ControlStyles.OptimizedDoubleBuffer | ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint, true);
    }

    public void SetData(IReadOnlyList<TimelineMonth> months)
    {
        _months = months;
        AutoScrollPosition = Point.Empty;
        Relayout();
    }

    protected override void OnFontChanged(EventArgs e) { base.OnFontChanged(e); Relayout(); }
    protected override void OnResize(EventArgs e) { base.OnResize(e); Relayout(); }

    private int Pad => Font.Height / 2;

    private void Relayout()
    {
        _ops.Clear();
        _hits.Clear();
        var width = Math.Max(500, ClientSize.Width - SystemInformation.VerticalScrollBarWidth);
        var maxW = Math.Min(width, (int)(Font.Height * 70));
        var left = (width - maxW) / 2 + Pad * 2;
        var inner = maxW - Pad * 4;
        var center = (int)(Font.Height * 5.5);
        var cardW = (inner - center) / 2;
        var y = Pad * 2;
        // 圖例
        y += Font.Height * 2;

        using var g = CreateGraphics();
        foreach (var month in _months)
        {
            var mh = Font.Height * 2;
            _ops.Add(new MonthOp(new Rectangle(left, y, inner, mh), month.Title));
            y += mh + Pad;
            foreach (var e in month.Entries)
            {
                var sent = e.IsThread ? e.Latest.IsSent : e.Mails[0].IsSent;
                var h = MeasureCard(g, e, cardW);
                var x = sent ? left + cardW + center : left;
                var rect = new Rectangle(x, y, cardW, h);
                var dotSize = Font.Height * 3 / 4;
                var dot = new Rectangle(left + cardW + center / 2 - dotSize / 2, y + Pad * 2, dotSize, dotSize);
                var date = e.Time.ToString("MM/dd") + "\n" + e.Time.ToString("HH:mm");
                _ops.Add(new CardOp(rect, e, sent, dot, date));
                RegisterHits(g, e, rect);
                y += h + Pad * 2;
            }
        }
        _contentHeight = y + Pad * 4;
        AutoScrollMinSize = new Size(0, _contentHeight);
        Invalidate();
    }

    private Font? _small, _bold;
    private float _fontKey;
    private Font SmallFont { get { EnsureFonts(); return _small!; } }
    private Font BoldFont { get { EnsureFonts(); return _bold!; } }

    private void EnsureFonts()
    {
        var key = Font.Size + Font.FontFamily.Name.GetHashCode();
        if (_small != null && key == _fontKey) return;
        _small?.Dispose(); _bold?.Dispose();
        _small = new Font(Font.FontFamily, Font.Size * 0.88f);
        _bold = new Font(Font, FontStyle.Bold);
        _fontKey = key;
    }

    private int MeasureCard(Graphics g, TimelineEntry e, int w)
    {
        var textW = w - Pad * 3;
        var h = Pad * 2;
        if (e.IsThread)
        {
            h += Font.Height + Pad;
            h += e.Mails.Count * (int)(Font.Height * 1.5);
        }
        else
        {
            var m = e.Mails[0];
            if (m.Importance == 2 || m.HasAttachments || !string.IsNullOrEmpty(m.Categories)) h += SmallFont.Height + Pad / 2;
            h += TextRenderer.MeasureText(g, Subject(m), BoldFont, new Size(textW, 0), TextFormatFlags.WordBreak).Height;
            h += SmallFont.Height + Pad / 2;
        }
        return h + Pad;
    }

    private static string Subject(MailItemInfo m) => string.IsNullOrEmpty(m.Subject) ? "（無主旨）" : m.Subject;

    private void RegisterHits(Graphics g, TimelineEntry e, Rectangle rect)
    {
        if (!e.IsThread) { _hits.Add((rect, e.Mails[0])); return; }
        var y = rect.Y + Pad + Font.Height + Pad;
        var lh = (int)(Font.Height * 1.5);
        foreach (var m in e.Mails)
        {
            _hits.Add((new Rectangle(rect.X, y, rect.Width, lh), m));
            y += lh;
        }
    }

    protected override void OnPaint(PaintEventArgs pe)
    {
        var g = pe.Graphics;
        g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
        g.Clear(BackColor);
        g.TranslateTransform(AutoScrollPosition.X, AutoScrollPosition.Y);

        if (_months.Count == 0)
        {
            TextRenderer.DrawText(g, EmptyText, Font, new Rectangle(0, Font.Height * 4, ClientSize.Width, Font.Height * 2), Theme.Muted, TextFormatFlags.HorizontalCenter);
            return;
        }

        // 圖例
        var legendRect = new Rectangle(0, Pad * 2, ClientSize.Width, Font.Height * 2);
        {
            var bold = BoldFont;
            var half = ClientSize.Width / 2;
            TextRenderer.DrawText(g, "← 左邊：對方寄來（收）", bold, new Rectangle(0, legendRect.Y, half - Font.Height, legendRect.Height), Theme.InFore, TextFormatFlags.Right | TextFormatFlags.VerticalCenter);
            TextRenderer.DrawText(g, "右邊：我寄出（寄）→", bold, new Rectangle(half + Font.Height, legendRect.Y, half, legendRect.Height), Theme.OutFore, TextFormatFlags.Left | TextFormatFlags.VerticalCenter);
        }

        // 中線
        var firstCard = _ops.OfType<CardOp>().FirstOrDefault();
        if (firstCard != null)
        {
            var cx = firstCard.Dot.X + firstCard.Dot.Width / 2;
            using var pen = new Pen(Theme.Border, 2);
            g.DrawLine(pen, cx, firstCard.Rect.Y, cx, _contentHeight - Pad * 4);
        }

        var small = SmallFont;
        var boldFont = BoldFont;
        foreach (var op in _ops)
        {
            switch (op)
            {
                case MonthOp mo:
                    using (var b = new SolidBrush(Theme.Background)) g.FillRectangle(b, mo.Rect);
                    TextRenderer.DrawText(g, mo.Title, boldFont, mo.Rect, Theme.Text, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
                    break;
                case CardOp co:
                    DrawCard(g, co, small, boldFont);
                    break;
            }
        }
    }

    private void DrawCard(Graphics g, CardOp co, Font small, Font bold)
    {
        var r = co.Rect;
        var border = co.Sent ? Theme.Hex("#F2DFC0") : Theme.Hex("#D5E2F4");
        var important = !co.Entry.IsThread && co.Entry.Mails[0].Importance == 2;
        if (important) border = Theme.Hex("#F3D0D0");
        var hover = _hover != null && co.Entry.Mails.Contains(_hover);
        using (var path = RoundRect(r, Font.Height / 2))
        {
            using var fill = new SolidBrush(hover ? Theme.Hex("#F8FAFD") : Color.White);
            g.FillPath(fill, path);
            using var pen = new Pen(hover ? Theme.Accent : border, hover ? 2 : 1);
            g.DrawPath(pen, path);
        }
        using (var dot = new SolidBrush(co.Sent ? Theme.Hex("#D97706") : Theme.Accent)) g.FillEllipse(dot, co.Dot);
        var dateRect = new Rectangle(co.Dot.X - Font.Height * 2, co.Dot.Bottom + 2, co.Dot.Width + Font.Height * 4, small.Height * 2 + 4);
        TextRenderer.DrawText(g, co.DateText, small, dateRect, Theme.Muted, TextFormatFlags.HorizontalCenter);

        var x = r.X + Pad * 3 / 2;
        var y = r.Y + Pad;
        var w = r.Width - Pad * 3;
        if (co.Entry.IsThread)
        {
            TextRenderer.DrawText(g, $"對話串：{co.Entry.ThreadSubject}（共 {co.Entry.Mails.Count} 封）", bold, new Rectangle(x, y, w, Font.Height + 2), Theme.Text, TextFormatFlags.EndEllipsis);
            y += Font.Height + Pad;
            var lh = (int)(Font.Height * 1.5);
            foreach (var m in co.Entry.Mails)
            {
                var tag = m.IsSent ? "寄" : "收";
                var color = m.IsSent ? Theme.OutFore : Theme.InFore;
                if (_hover == m) using (var hb = new SolidBrush(Theme.Hex("#EEF3FB"))) g.FillRectangle(hb, r.X + 2, y, r.Width - 4, lh);
                TextRenderer.DrawText(g, tag, bold, new Rectangle(x, y, Font.Height * 2, lh), color, TextFormatFlags.VerticalCenter);
                var dateW = Font.Height * 4;
                TextRenderer.DrawText(g, Subject(m) + (m.Importance == 2 ? "　［重要］" : ""), Font, new Rectangle(x + Font.Height * 2, y, w - Font.Height * 2 - dateW, lh),
                    m.Importance == 2 ? Theme.Danger : Theme.Text, TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
                TextRenderer.DrawText(g, m.Time.ToString("MM/dd"), small, new Rectangle(x + w - dateW, y, dateW, lh), Theme.Muted, TextFormatFlags.VerticalCenter | TextFormatFlags.Right);
                y += lh;
            }
            return;
        }

        var mail = co.Entry.Mails[0];
        if (mail.Importance == 2 || mail.HasAttachments || !string.IsNullOrEmpty(mail.Categories))
        {
            var tags = new List<string>();
            if (mail.Importance == 2) tags.Add("［重要性：高］");
            if (mail.HasAttachments) tags.Add("［附件］");
            if (!string.IsNullOrEmpty(mail.Categories)) tags.Add("［" + mail.Categories + "］");
            TextRenderer.DrawText(g, string.Join(" ", tags), small, new Rectangle(x, y, w, small.Height), mail.Importance == 2 ? Theme.Danger : Theme.Muted, TextFormatFlags.EndEllipsis);
            y += small.Height + Pad / 2;
        }
        var subjH = TextRenderer.MeasureText(g, Subject(mail), bold, new Size(w, 0), TextFormatFlags.WordBreak).Height;
        TextRenderer.DrawText(g, Subject(mail), bold, new Rectangle(x, y, w, subjH), Theme.Text, TextFormatFlags.WordBreak);
        y += subjH + Pad / 2;
        var who = mail.IsSent ? "收件者：" + mail.To : "寄件者：" + mail.SenderName;
        TextRenderer.DrawText(g, who + "　·　" + mail.FolderName, small, new Rectangle(x, y, w, small.Height), Theme.Muted, TextFormatFlags.EndEllipsis);
    }

    private static System.Drawing.Drawing2D.GraphicsPath RoundRect(Rectangle r, int radius)
    {
        var p = new System.Drawing.Drawing2D.GraphicsPath();
        var d = radius * 2;
        p.AddArc(r.X, r.Y, d, d, 180, 90);
        p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
        p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
        p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
        p.CloseFigure();
        return p;
    }

    private MailItemInfo? HitTest(Point client)
    {
        var p = new Point(client.X - AutoScrollPosition.X, client.Y - AutoScrollPosition.Y);
        // 對話串的單行優先
        return _hits.LastOrDefault(h => h.Rect.Contains(p)).Mail;
    }

    protected override void OnMouseMove(MouseEventArgs e)
    {
        base.OnMouseMove(e);
        var m = HitTest(e.Location);
        Cursor = m != null ? Cursors.Hand : Cursors.Default;
        if (m != _hover) { _hover = m; Invalidate(); }
    }

    protected override void OnMouseLeave(EventArgs e)
    {
        base.OnMouseLeave(e);
        if (_hover != null) { _hover = null; Invalidate(); }
    }

    protected override void OnMouseClick(MouseEventArgs e)
    {
        base.OnMouseClick(e);
        Focus();
        var m = HitTest(e.Location);
        if (m != null) MailClicked?.Invoke(this, m);
    }

    protected override void OnMouseWheel(MouseEventArgs e)
    {
        base.OnMouseWheel(e);
        Invalidate();
    }

    protected override void OnScroll(ScrollEventArgs se)
    {
        base.OnScroll(se);
        Invalidate();
    }
}
