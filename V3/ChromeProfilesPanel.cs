using System.Drawing;
using System.Diagnostics;

namespace NetYarMohajer.V3;

public sealed class ChromeProfilesPanel : UserControl
{
    private readonly ChromeProfileManager _manager = new();
    private readonly Label[] _statuses = new Label[ChromeProfileManager.ProfileCount];

    public ChromeProfilesPanel()
    {
        RightToLeft = RightToLeft.Yes;
        BackColor = Color.FromArgb(241, 245, 249);
        BuildUi();
    }

    private void BuildUi()
    {
        var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3, Padding = new Padding(12) };
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 72));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 58));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        Controls.Add(root);

        var heading = new Panel { Dock = DockStyle.Fill };
        heading.Controls.Add(new Label
        {
            Dock = DockStyle.Top, Height = 34, Text = "مدیریت ۲۰ پروفایل مستقل Google Chrome",
            Font = new Font("Segoe UI", 15, FontStyle.Bold), TextAlign = ContentAlignment.MiddleRight
        });
        heading.Controls.Add(new Label
        {
            Dock = DockStyle.Bottom, Height = 28,
            Text = "هر خانه پوشه داده، کوکی و نشست جداگانه دارد؛ ورود حساب فقط در صفحه رسمی Google انجام می‌شود.",
            ForeColor = Color.FromArgb(105, 121, 139), TextAlign = ContentAlignment.MiddleRight
        });
        root.Controls.Add(heading, 0, 0);

        var actions = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, WrapContents = false };
        actions.Controls.Add(MakeButton("باز کردن همه ۲۰ مرورگر", Color.FromArgb(38, 126, 201), (_, _) => OpenAll()));
        actions.Controls.Add(MakeButton("بستن پنجره‌های اجراشده", Color.FromArgb(180, 66, 75), (_, _) => CloseAll()));
        actions.Controls.Add(MakeButton("باز کردن پوشه پروفایل‌ها", Color.FromArgb(28, 145, 105), (_, _) =>
        {
            Directory.CreateDirectory(_manager.RootDirectory);
            Process.Start(new ProcessStartInfo("explorer.exe", _manager.RootDirectory) { UseShellExecute = true });
        }));
        root.Controls.Add(actions, 0, 1);

        var grid = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 4, RowCount = 5, Padding = new Padding(0, 8, 0, 0) };
        for (var c = 0; c < 4; c++) grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25));
        for (var r = 0; r < 5; r++) grid.RowStyles.Add(new RowStyle(SizeType.Percent, 20));
        for (var i = 1; i <= ChromeProfileManager.ProfileCount; i++)
        {
            var slot = i;
            var card = new Panel { Dock = DockStyle.Fill, Margin = new Padding(6), Padding = new Padding(10), BackColor = Color.White, BorderStyle = BorderStyle.FixedSingle };
            var title = new Label { Dock = DockStyle.Top, Height = 30, Text = $"Chrome {slot:00}", Font = new Font("Segoe UI", 11, FontStyle.Bold), TextAlign = ContentAlignment.MiddleRight };
            var status = new Label { Dock = DockStyle.Top, Height = 26, Text = "آماده اجرا", ForeColor = Color.FromArgb(105, 121, 139), TextAlign = ContentAlignment.MiddleRight };
            _statuses[slot - 1] = status;
            var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 42, FlowDirection = FlowDirection.RightToLeft, WrapContents = false };
            buttons.Controls.Add(MakeButton("ورود / بازکردن", Color.FromArgb(38, 126, 201), (_, _) => Run(() => _manager.Open(slot))));
            buttons.Controls.Add(MakeButton("بستن", Color.FromArgb(105, 121, 139), (_, _) => Run(() => _manager.Close(slot))));
            card.Controls.Add(buttons);
            card.Controls.Add(status);
            card.Controls.Add(title);
            grid.Controls.Add(card, (slot - 1) % 4, (slot - 1) / 4);
        }
        root.Controls.Add(grid, 0, 2);
        if (!_manager.IsChromeInstalled)
            MessageBox.Show(this, "Google Chrome پیدا نشد. برای استفاده از این بخش ابتدا Chrome را نصب کنید.",
                "نیازمندی مرورگر", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    private void OpenAll()
    {
        if (MessageBox.Show(this, "اجرای هم‌زمان ۲۰ پنجره Chrome ممکن است RAM زیادی مصرف کند. ادامه می‌دهید؟",
            "تأیید اجرای همه", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;
        Run(() => _manager.OpenAll());
    }

    private void CloseAll()
    {
        if (MessageBox.Show(this, "درخواست بستن پنجره‌هایی که این برنامه اجرا کرده ارسال شود؟",
            "تأیید بستن", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
        Run(_manager.CloseAll);
    }

    private void Run(Action action)
    {
        try
        {
            action();
            RefreshStatuses();
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.Message, "خطای مرورگر", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void RefreshStatuses()
    {
        for (var i = 1; i <= ChromeProfileManager.ProfileCount; i++)
            _statuses[i - 1].Text = _manager.IsRunning(i) ? "در حال اجرا" : "آماده اجرا";
    }

    private static Button MakeButton(string text, Color color, EventHandler click)
    {
        var button = new Button
        {
            Text = text, AutoSize = true, Height = 34, FlatStyle = FlatStyle.Flat,
            BackColor = color, ForeColor = Color.White, Font = new Font("Segoe UI", 8.5F, FontStyle.Bold),
            Margin = new Padding(4), Padding = new Padding(8, 2, 8, 2), Cursor = Cursors.Hand
        };
        button.FlatAppearance.BorderSize = 0;
        button.Click += click;
        return button;
    }
}
