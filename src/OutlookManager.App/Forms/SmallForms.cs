using OutlookManager.App.Ui;
using OutlookManager.Core;

namespace OutlookManager.App.Forms;

/// <summary>簡單的輸入對話框。</summary>
public static class Prompt
{
    public static string? Ask(IWin32Window? owner, Font font, string title, string label, string value = "")
    {
        using var f = new Form
        {
            Text = title,
            StartPosition = FormStartPosition.CenterParent,
            FormBorderStyle = FormBorderStyle.FixedDialog,
            MinimizeBox = false,
            MaximizeBox = false,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Font = font,
            Padding = new Padding(12),
        };
        var t = new TableLayoutPanel { AutoSize = true, ColumnCount = 1, Dock = DockStyle.Fill };
        var box = new TextBox { Text = value, Width = 360 };
        var buttons = Theme.Flow();
        var ok = Theme.Button("確定", null, primary: true);
        ok.DialogResult = DialogResult.OK;
        var cancel = Theme.Button("取消");
        cancel.DialogResult = DialogResult.Cancel;
        buttons.Controls.Add(ok);
        buttons.Controls.Add(cancel);
        t.Controls.Add(Theme.Label(label));
        t.Controls.Add(box);
        t.Controls.Add(buttons);
        f.Controls.Add(t);
        f.AcceptButton = ok;
        f.CancelButton = cancel;
        Theme.ApplyFonts(f, font);
        return f.ShowDialog(owner) == DialogResult.OK ? box.Text.Trim() : null;
    }
}

/// <summary>從聯絡人挑選多位（加入整理名單用）。</summary>
public sealed class ContactPickerForm : Form
{
    private readonly IReadOnlyList<ContactInfo> _contacts;
    private readonly TextBox _search = new() { Dock = DockStyle.Fill, PlaceholderText = "搜尋姓名、公司、Email…" };
    private readonly ComboBox _category = new() { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill };
    private readonly CheckedListBox _list = new() { Dock = DockStyle.Fill, CheckOnClick = true, IntegralHeight = false };
    private readonly HashSet<ContactInfo> _checked = new();

    public List<ContactInfo> Selected => _checked.ToList();

    public ContactPickerForm(IReadOnlyList<ContactInfo> contacts, string title)
    {
        _contacts = contacts.Where(c => c.Emails.Count > 0).ToList();
        Text = title;
        StartPosition = FormStartPosition.CenterParent;
        Size = new Size(560, 640);
        AutoScaleMode = AutoScaleMode.Dpi;
        var t = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, Padding = new Padding(10) };
        t.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        t.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        t.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        t.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        t.Controls.Add(_category);
        t.Controls.Add(_search);
        t.Controls.Add(_list);
        var buttons = Theme.Flow();
        var ok = Theme.Button("加入勾選的人", null, primary: true);
        ok.DialogResult = DialogResult.OK;
        buttons.Controls.Add(ok);
        var cancel = Theme.Button("取消");
        cancel.DialogResult = DialogResult.Cancel;
        buttons.Controls.Add(cancel);
        t.Controls.Add(buttons);
        Controls.Add(t);

        _category.Items.Add("全部類別");
        foreach (var c in _contacts.SelectMany(c => c.Categories).Distinct().OrderBy(c => c)) _category.Items.Add(c);
        _category.SelectedIndex = 0;
        _category.SelectedIndexChanged += (_, _) => Fill();
        _search.TextChanged += (_, _) => Fill();
        _list.ItemCheck += (_, e) =>
        {
            if (_list.Items[e.Index] is Item it)
            {
                if (e.NewValue == CheckState.Checked) _checked.Add(it.C); else _checked.Remove(it.C);
            }
        };
        Fill();
        Shown += (_, _) => Theme.ApplyFonts(this, Font);
    }

    private sealed record Item(ContactInfo C)
    {
        public override string ToString() => $"{C.DisplayName}　{C.CompanyName}　<{C.PrimaryEmail}>";
    }

    private void Fill()
    {
        var q = _search.Text.Trim();
        var cat = _category.SelectedIndex > 0 ? _category.SelectedItem as string : null;
        _list.BeginUpdate();
        _list.Items.Clear();
        foreach (var c in _contacts)
        {
            if (cat != null && !c.Categories.Contains(cat)) continue;
            if (q.Length > 0 && !(c.DisplayName.Contains(q, StringComparison.OrdinalIgnoreCase) ||
                                  c.CompanyName.Contains(q, StringComparison.OrdinalIgnoreCase) ||
                                  c.Emails.Any(e => e.Contains(q, StringComparison.OrdinalIgnoreCase)))) continue;
            _list.Items.Add(new Item(c), _checked.Contains(c));
        }
        _list.EndUpdate();
    }
}

/// <summary>新增／編輯聯絡人。</summary>
public sealed class ContactEditForm : Form
{
    private readonly ContactInfo _c;
    private readonly TextBox _name = new() { Dock = DockStyle.Fill };
    private readonly TextBox _company = new() { Dock = DockStyle.Fill };
    private readonly TextBox _dept = new() { Dock = DockStyle.Fill };
    private readonly TextBox _title = new() { Dock = DockStyle.Fill };
    private readonly TextBox _email1 = new() { Dock = DockStyle.Fill };
    private readonly TextBox _email2 = new() { Dock = DockStyle.Fill };
    private readonly TextBox _email3 = new() { Dock = DockStyle.Fill };
    private readonly TextBox _phone = new() { Dock = DockStyle.Fill };
    private readonly TextBox _mobile = new() { Dock = DockStyle.Fill };
    private readonly TextBox _address = new() { Dock = DockStyle.Fill };
    private readonly CheckedListBox _cats = new() { Dock = DockStyle.Fill, CheckOnClick = true, Height = 120, IntegralHeight = false };

    public ContactEditForm(ContactInfo contact, IEnumerable<string> categories)
    {
        _c = contact;
        Text = string.IsNullOrEmpty(contact.EntryId) ? "新增聯絡人" : "編輯聯絡人";
        StartPosition = FormStartPosition.CenterParent;
        Size = new Size(560, 640);
        AutoScaleMode = AutoScaleMode.Dpi;
        var t = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, Padding = new Padding(12), AutoScroll = true };
        t.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        void Row(string label, Control c) { t.Controls.Add(Theme.Label(label, bold: true)); t.Controls.Add(c); }
        Row("姓名", _name); Row("公司", _company); Row("部門", _dept); Row("職稱", _title);
        Row("Email 1", _email1); Row("Email 2", _email2); Row("Email 3", _email3);
        Row("公司電話", _phone); Row("手機", _mobile); Row("地址", _address);
        Row("類別", _cats);
        var buttons = Theme.Flow();
        buttons.Controls.Add(Theme.Button("儲存", (_, _) => SaveAndClose(), primary: true));
        var cancel = Theme.Button("取消");
        cancel.DialogResult = DialogResult.Cancel;
        buttons.Controls.Add(cancel);
        t.Controls.Add(new Label());
        t.Controls.Add(buttons);
        Controls.Add(t);

        _name.Text = contact.FullName; _company.Text = contact.CompanyName; _dept.Text = contact.Department; _title.Text = contact.JobTitle;
        _email1.Text = contact.Emails.ElementAtOrDefault(0) ?? ""; _email2.Text = contact.Emails.ElementAtOrDefault(1) ?? ""; _email3.Text = contact.Emails.ElementAtOrDefault(2) ?? "";
        _phone.Text = contact.BusinessPhone; _mobile.Text = contact.MobilePhone; _address.Text = contact.Address;
        foreach (var cat in categories.Union(contact.Categories).Distinct()) _cats.Items.Add(cat, contact.Categories.Contains(cat));
        Shown += (_, _) => Theme.ApplyFonts(this, Font);
    }

    private void SaveAndClose()
    {
        if (string.IsNullOrWhiteSpace(_name.Text) && string.IsNullOrWhiteSpace(_email1.Text))
        {
            Theme.Info(this, "請至少輸入姓名或 Email");
            return;
        }
        var emails = new[] { _email1.Text, _email2.Text, _email3.Text }.Select(e => e.Trim()).Where(e => e.Length > 0).ToList();
        var bad = emails.FirstOrDefault(e => AddressMatcher.ExtractEmails(e).Count != 1);
        if (bad != null) { Theme.Info(this, $"Email 格式不正確：{bad}"); return; }
        _c.FullName = _name.Text.Trim(); _c.CompanyName = _company.Text.Trim(); _c.Department = _dept.Text.Trim(); _c.JobTitle = _title.Text.Trim();
        _c.Emails = emails.Select(e => e.ToLowerInvariant()).ToList();
        _c.BusinessPhone = _phone.Text.Trim(); _c.MobilePhone = _mobile.Text.Trim(); _c.Address = _address.Text.Trim();
        _c.Categories = _cats.CheckedItems.Cast<string>().ToList();
        DialogResult = DialogResult.OK;
        Close();
    }
}
