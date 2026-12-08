using System.Diagnostics;
using System.Drawing;
using Microsoft.Win32;

namespace NetYarMohajer.V3;

/// <summary>
/// Compact responsive grid for twenty independent Chrome profiles, with an in-app watchdog.
/// Monitoring runs while this desktop application is open; it is not a Windows service.
/// </summary>
public sealed class ChromeProfilesPanel : UserControl
{
    private readonly ChromeProfileManager _manager = new();
    private readonly Label[] _statuses = new Label[ChromeProfileManager.ProfileCount];
    private readonly Panel[] _cards = new Panel[ChromeProfileManager.ProfileCount];
    private readonly TableLayoutPanel _grid = new();
    private readonly CheckBox _monitorToggle = new();
    private readonly CheckBox _recoveryToggle = new();
    private readonly CheckBox _startupToggle = new();
    private readonly Label _monitorStatus = new();
    private readonly System.Windows.Forms.Timer _monitorTimer = new() { Interval = 5000 };

    private bool _changingOptions;

    public ChromeProfilesPanel()
    {
        RightToLeft = RightToLeft.Yes;
        BackColor = Color.FromArgb(241, 245, 249);
        Font = new Font("Tahoma", 8.5F);
        BuildUi();
        LoadOptions();
        _monitorTimer.Tick += (_, _) => MonitorTick();
        if (_monitorToggle.Checked) _monitorTimer.Start();
        SizeChanged += (_, _) => LayoutProfileGrid();
        Disposed += (_, _) => _monitorTimer.Dispose();
    }

    private void BuildUi()
    {
        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            Padding = new Padding(7),
            BackColor = BackColor
        };
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 50));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 78));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        Controls.Add(root);

        var heading = new Panel { Dock = DockStyle.Fill };
        heading.Controls.Add(new Label
        {
            Dock = DockStyle.Top,
            Height = 27,
            Text = "۲۰ نشست مستقل Google Chrome",
            Font = new Font("Tahoma", 12F, FontStyle.Bold),
            TextAlign = ContentAlignment.MiddleRight,
            AutoEllipsis = true
        });
        heading.Controls.Add(new Label
        {
            Dock = DockStyle.Bottom,
            Height = 21,
            Text = "کارت‌ها فشرده و واکنش‌گرا هستند؛ تعداد ستون‌ها با عرض صفحه تغییر می‌کند.",
            ForeColor = Color.FromArgb(105, 121, 139),
            Font = new Font("Tahoma", 8F),
            TextAlign = ContentAlignment.MiddleRight,
            AutoEllipsis = true
        });
        root.Controls.Add(heading, 0, 0);

        var actionHost = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 2,
            BackColor = BackColor
        };
        actionHost.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));
        actionHost.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        var buttons = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.RightToLeft,
            WrapContents = false,
            AutoScroll = true,
            BackColor = BackColor,
            Margin = Padding.Empty
        };
        buttons.Controls.Add(MakeButton("اجرای ۲۰ پروفایل", Color.FromArgb(38, 126, 201), (_, _) => OpenAll()));
        buttons.Controls.Add(MakeButton("بستن همه", Color.FromArgb(180, 66, 75), (_, _) => CloseAll()));
        buttons.Controls.Add(MakeButton("چینش پنجره‌ها", Color.FromArgb(28, 145, 105), (_, _) => ArrangeWindows()));
        buttons.Controls.Add(MakeButton("پوشه اطلاعات", Color.FromArgb(91, 105, 118), (_, _) => OpenProfileFolder()));
        buttons.Controls.Add(MakeButton("انتخاب Chrome", Color.FromArgb(115, 93, 168), (_, _) => SelectChromeExecutable()));
        actionHost.Controls.Add(buttons, 0, 0);

        var options = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.RightToLeft,
            WrapContents = true,
            BackColor = BackColor,
            Padding = new Padding(2, 2, 2, 0)
        };
        _monitorToggle.Text = "پایش ۲۴ ساعته (تا وقتی برنامه باز است)";
        _monitorToggle.AutoSize = true;
        _monitorToggle.Font = new Font("Tahoma", 8F, FontStyle.Bold);
        _monitorToggle.CheckedChanged += (_, _) => SaveOptions();
        options.Controls.Add(_monitorToggle);

        _recoveryToggle.Text = "بازیابی خودکار نشست‌های قطع‌شده";
        _recoveryToggle.AutoSize = true;
        _recoveryToggle.Font = new Font("Tahoma", 8F);
        _recoveryToggle.CheckedChanged += (_, _) => SaveOptions();
        options.Controls.Add(_recoveryToggle);

        _startupToggle.Text = "اجرای برنامه هنگام ورود به ویندوز";
        _startupToggle.AutoSize = true;
        _startupToggle.Font = new Font("Tahoma", 8F);
        _startupToggle.CheckedChanged += (_, _) => SaveOptions();
        options.Controls.Add(_startupToggle);

        _monitorStatus.AutoSize = true;
        _monitorStatus.ForeColor = Color.FromArgb(105, 121, 139);
        _monitorStatus.Font = new Font("Tahoma", 8F);
        _monitorStatus.Text = "پایش خاموش است";
        options.Controls.Add(_monitorStatus);
        actionHost.Controls.Add(options, 0, 1);
        root.Controls.Add(actionHost, 0, 1);

        _grid.Dock = DockStyle.Fill;
        _grid.Margin = new Padding(0, 4, 0, 0);
        _grid.Padding = Padding.Empty;
        _grid.BackColor = BackColor;
        root.Controls.Add(_grid, 0, 2);

        for (int slot = 1; slot <= ChromeProfileManager.ProfileCount; slot++)
        {
            int current = slot;
            var card = new Panel
            {
                Dock = DockStyle.Fill,
                Margin = new Padding(2),
                Padding = new Padding(4),
                BackColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle
            };
            var title = new Label
            {
                Dock = DockStyle.Top,
                Height = 20,
                Text = $"Chrome {slot:00}",
                Font = new Font("Tahoma", 9F, FontStyle.Bold),
                TextAlign = ContentAlignment.MiddleCenter,
                AutoEllipsis = true
            };
            var status = new Label
            {
                Dock = DockStyle.Top,
                Height = 17,
                Text = "آماده اجرا",
                ForeColor = Color.FromArgb(105, 121, 139),
                Font = new Font("Tahoma", 8F),
                TextAlign = ContentAlignment.MiddleCenter,
                AutoEllipsis = true
            };
            _statuses[slot - 1] = status;

            var buttonsRow = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                Height = 26,
                FlowDirection = FlowDirection.RightToLeft,
                WrapContents = false,
                BackColor = Color.White,
                Padding = Padding.Empty,
                Margin = Padding.Empty
            };
            buttonsRow.Controls.Add(MakeSlotButton("بازکردن", Color.FromArgb(38, 126, 201),
                (_, _) => Run(() => _manager.Open(current))));
            buttonsRow.Controls.Add(MakeSlotButton("بستن", Color.FromArgb(105, 121, 139),
                (_, _) => Run(() => _manager.Close(current))));

            card.Controls.Add(buttonsRow);
            card.Controls.Add(status);
            card.Controls.Add(title);
            _cards[slot - 1] = card;
        }

        LayoutProfileGrid();
        if (!_manager.IsChromeInstalled)
            HandleCreated += (_, _) => BeginInvoke(new Action(() => MessageBox.Show(this,
                "Google Chrome پیدا نشد. ابتدا Chrome را نصب کنید یا مسیر نصب استاندارد را بررسی کنید.",
                "نیازمندی مرورگر", MessageBoxButtons.OK, MessageBoxIcon.Information)));
    }

    private void LayoutProfileGrid()
    {
        if (_grid.IsDisposed) return;
        int availableWidth = Math.Max(360, _grid.ClientSize.Width);
        int columns = availableWidth >= 1120 ? 5 : availableWidth >= 650 ? 4 : availableWidth >= 450 ? 3 : 2;
        int rows = (int)Math.Ceiling(ChromeProfileManager.ProfileCount / (double)columns);

        _grid.SuspendLayout();
        _grid.Controls.Clear();
        _grid.ColumnStyles.Clear();
        _grid.RowStyles.Clear();
        _grid.ColumnCount = columns;
        _grid.RowCount = rows;

        for (int col = 0; col < columns; col++)
            _grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F / columns));
        for (int row = 0; row < rows; row++)
            _grid.RowStyles.Add(new RowStyle(SizeType.Percent, 100F / rows));

        for (int index = 0; index < _cards.Length; index++)
            _grid.Controls.Add(_cards[index], index % columns, index / columns);

        _grid.ResumeLayout(true);
        RefreshStatuses();
    }

    private void OpenAll()
    {
        if (MessageBox.Show(this,
            "اجرای هم‌زمان ۲۰ پنجره Chrome ممکن است RAM زیادی مصرف کند. بهتر است ابتدا مصرف حافظه را بررسی کنید. ادامه می‌دهید؟",
            "تأیید اجرای همه", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;

        IReadOnlyList<string> errors = _manager.OpenAll();
        RefreshStatuses();
        if (errors.Count > 0)
            MessageBox.Show(this, "برخی پروفایل‌ها اجرا نشدند:\n" + string.Join("\n", errors),
                "گزارش اجرا", MessageBoxButtons.OK, MessageBoxIcon.Warning);
    }

    private void CloseAll()
    {
        if (MessageBox.Show(this, "برای همه پروفایل‌هایی که برنامه اجرا کرده درخواست بستن ارسال شود؟",
            "تأیید بستن", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
        _manager.CloseAll();
        RefreshStatuses();
    }

    private void ArrangeWindows()
    {
        int arranged = _manager.ArrangeWindows();
        if (arranged == 0)
            MessageBox.Show(this, "پنجره قابل‌شناسایی از میان پروفایل‌هایی که همین برنامه اجرا کرده پیدا نشد. ابتدا پروفایل‌ها را باز کنید.",
                "چینش پنجره‌ها", MessageBoxButtons.OK, MessageBoxIcon.Information);
        else
            _monitorStatus.Text = $"چینش {arranged} پنجره انجام شد";
    }

    private void SelectChromeExecutable()
    {
        using var dialog = new OpenFileDialog
        {
            Title = "انتخاب فایل اجرایی Google Chrome",
            Filter = "Google Chrome (chrome.exe)|chrome.exe|Executable (*.exe)|*.exe",
            CheckFileExists = true,
            Multiselect = false
        };
        if (dialog.ShowDialog(this) != DialogResult.OK) return;
        try
        {
            _manager.SetChromeExecutable(dialog.FileName);
            _monitorStatus.Text = "مسیر Chrome ذخیره شد";
        }
        catch (Exception ex) { ShowError(ex); }
    }

    private void OpenProfileFolder()
    {
        try
        {
            Directory.CreateDirectory(_manager.RootDirectory);
            Process.Start(new ProcessStartInfo("explorer.exe", _manager.RootDirectory) { UseShellExecute = true });
        }
        catch (Exception ex) { ShowError(ex); }
    }

    private void Run(Action action)
    {
        try
        {
            action();
            RefreshStatuses();
        }
        catch (Exception ex) { ShowError(ex); }
    }

    private void MonitorTick()
    {
        try
        {
            if (_recoveryToggle.Checked)
            {
                IReadOnlyList<string> failures = _manager.RecoverUnexpectedExits();
                if (failures.Count > 0)
                    _monitorStatus.Text = "خطای بازیابی: " + string.Join("، ", failures.Take(2));
            }

            RefreshStatuses();
            int running = Enumerable.Range(1, ChromeProfileManager.ProfileCount).Count(_manager.IsRunning);
            _monitorStatus.Text = $"پایش فعال | {DateTime.Now:HH:mm:ss} | {running}/20 نشست فعال";
        }
        catch (Exception ex)
        {
            _monitorStatus.Text = "خطا در پایش: " + ex.Message;
        }
    }

    private void RefreshStatuses()
    {
        for (int slot = 1; slot <= ChromeProfileManager.ProfileCount; slot++)
        {
            bool running = _manager.IsRunning(slot);
            _statuses[slot - 1].Text = running ? "در حال اجرا" : "آماده اجرا";
            _statuses[slot - 1].ForeColor = running
                ? Color.FromArgb(28, 145, 105)
                : Color.FromArgb(105, 121, 139);
        }
    }

    private void LoadOptions()
    {
        _changingOptions = true;
        try
        {
            if (File.Exists(OptionsPath))
            {
                string[] values = File.ReadAllLines(OptionsPath);
                _monitorToggle.Checked = values.Length > 0 && values[0] == "1";
                _recoveryToggle.Checked = values.Length > 1 && values[1] == "1";
            }
            _startupToggle.Checked = IsStartupEnabled();
        }
        catch { }
        finally { _changingOptions = false; }
        _monitorStatus.Text = _monitorToggle.Checked ? "پایش فعال | منتظر بررسی نخست" : "پایش خاموش است";
    }

    private void SaveOptions()
    {
        if (_changingOptions) return;
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(OptionsPath)!);
            File.WriteAllLines(OptionsPath, new[]
            {
                _monitorToggle.Checked ? "1" : "0",
                _recoveryToggle.Checked ? "1" : "0"
            });
            SetStartupEnabled(_startupToggle.Checked);
        }
        catch (Exception ex) { _monitorStatus.Text = "ذخیره تنظیم پایش ناموفق بود: " + ex.Message; }

        if (_monitorToggle.Checked)
        {
            _monitorTimer.Start();
            _monitorStatus.Text = "پایش فعال | بررسی هر ۵ ثانیه";
            MonitorTick();
        }
        else
        {
            _monitorTimer.Stop();
            _monitorStatus.Text = "پایش خاموش است";
        }
    }


    private static bool IsStartupEnabled()
    {
        try
        {
            using RegistryKey? key = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Run", false);
            return key?.GetValue("NetYarMohajer") is not null;
        }
        catch { return false; }
    }

    private static void SetStartupEnabled(bool enabled)
    {
        using RegistryKey key = Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Windows\CurrentVersion\Run", true)
            ?? throw new InvalidOperationException("تنظیم شروع خودکار ویندوز در دسترس نیست.");

        if (enabled)
        {
            string executable = Application.ExecutablePath;
            key.SetValue("NetYarMohajer", "\"" + executable + "\"");
        }
        else
        {
            key.DeleteValue("NetYarMohajer", false);
        }
    }

    private static string OptionsPath => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "NetYarMohajer", "chrome-monitor.options");

    private void ShowError(Exception ex) =>
        MessageBox.Show(this, ex.Message, "خطای عملیات", MessageBoxButtons.OK, MessageBoxIcon.Error);

    private static Button MakeButton(string text, Color color, EventHandler click)
    {
        var button = new Button
        {
            Text = text,
            AutoSize = true,
            Height = 31,
            MinimumSize = new Size(78, 28),
            FlatStyle = FlatStyle.Flat,
            BackColor = color,
            ForeColor = Color.White,
            Font = new Font("Tahoma", 8F, FontStyle.Bold),
            Margin = new Padding(3),
            Padding = new Padding(7, 0, 7, 0),
            Cursor = Cursors.Hand,
            AutoEllipsis = true
        };
        button.FlatAppearance.BorderSize = 0;
        button.Click += click;
        return button;
    }

    private static Button MakeSlotButton(string text, Color color, EventHandler click)
    {
        var button = MakeButton(text, color, click);
        button.AutoSize = false;
        button.Width = 62;
        button.Height = 23;
        button.MinimumSize = new Size(0, 23);
        button.Font = new Font("Tahoma", 7.5F, FontStyle.Bold);
        button.Margin = new Padding(1);
        button.Padding = new Padding(2);
        return button;
    }
}