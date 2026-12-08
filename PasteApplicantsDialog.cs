using System.Drawing;

namespace NetYarMohajer;

public sealed class PasteApplicantsDialog : Form
{
    public string PastedText => _text.Text;

    private readonly TextBox _text = new();

    public PasteApplicantsDialog()
    {
        Text = "ورود اطلاعات از دفترچه یادداشت";
        StartPosition = FormStartPosition.CenterParent;
        Size = new Size(820, 620);
        MinimumSize = new Size(640, 460);
        RightToLeft = RightToLeft.Yes;
        RightToLeftLayout = true;
        Font = new Font("Tahoma", 9.5F);
        BackColor = Color.FromArgb(245, 248, 251);

        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            Padding = new Padding(14)
        };
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 72));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 54));

        var instructions = new Label
        {
            Dock = DockStyle.Fill,
            Text = "اطلاعات را از Notepad کپی و اینجا جای‌گذاری کنید.\nقالب پیشنهادی: «نام: علی»؛ برای چند متقاضی، بین هر پرونده یک سطر خالی بگذارید. جدول دارای سرستون و ستون‌های جداشده با Tab نیز پشتیبانی می‌شود.",
            TextAlign = ContentAlignment.MiddleRight,
            AutoEllipsis = true
        };
        layout.Controls.Add(instructions, 0, 0);

        _text.Dock = DockStyle.Fill;
        _text.Multiline = true;
        _text.ScrollBars = ScrollBars.Both;
        _text.WordWrap = false;
        _text.AcceptsReturn = true;
        _text.AcceptsTab = true;
        _text.RightToLeft = RightToLeft.Yes;
        _text.TextAlign = HorizontalAlignment.Right;
        _text.Font = new Font("Tahoma", 10F);
        _text.BorderStyle = BorderStyle.FixedSingle;
        layout.Controls.Add(_text, 0, 1);

        var actions = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false
        };
        var import = new Button { Text = "ورود اطلاعات", Width = 130, Height = 38, DialogResult = DialogResult.OK };
        var cancel = new Button { Text = "انصراف", Width = 100, Height = 38, DialogResult = DialogResult.Cancel };
        actions.Controls.Add(import);
        actions.Controls.Add(cancel);
        layout.Controls.Add(actions, 0, 2);

        Controls.Add(layout);
        AcceptButton = import;
        CancelButton = cancel;
    }
}