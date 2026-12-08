using System.Diagnostics;
using System.Drawing;
using System.Text;
using System.Text.Json;
using Microsoft.Web.WebView2.WinForms;

namespace NetYarMohajer;

public sealed class MainForm : Form
{
    private const string OfficialUrl = "https://ivsf.gsia.gov.af/appointment_form";
    private const int BrowserTabCount = 20;
    private readonly string _dataDirectory = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NetYarMohajer");
    private string ClientPath => Path.Combine(_dataDirectory, "clients.dat");
    private string AppointmentPath => Path.Combine(_dataDirectory, "appointments.dat");

    private readonly List<ClientProfile> _clients = new();
    private readonly List<AppointmentRecord> _appointments = new();
    private readonly Dictionary<string, Control> _clientInputs = new(StringComparer.Ordinal);
    private readonly Dictionary<string, Control> _pages = new(StringComparer.Ordinal);
    private readonly Dictionary<string, Button> _navigationButtons = new(StringComparer.Ordinal);
    private readonly List<BrowserTabState> _browserTabs = new();

    private readonly Panel _pageHost = new();
    private readonly Label _statusLabel = new();
    private readonly Label _headerClock = new();
    private readonly ComboBox _clientPicker = new();
    private readonly DataGridView _appointmentGrid = new();
    private readonly ComboBox _appointmentClient = new();
    private readonly ComboBox _appointmentCenter = new();
    private readonly ComboBox _appointmentStatus = new();
    private readonly DateTimePicker _appointmentDate = new();
    private readonly TextBox _appointmentReference = new();
    private readonly TextBox _appointmentNotes = new();
    private readonly Label _dashboardClients = new();
    private readonly Label _dashboardAppointments = new();
    private readonly Label _dashboardPending = new();
    private readonly Label _dashboardToday = new();

    private readonly FlowLayoutPanel _browserTabStrip = new();
    private readonly Panel _browserHost = new();
    private readonly TextBox _addressBar = new();
    private readonly Label _browserStatus = new();
    private readonly Panel _captchaBanner = new();
    private readonly Label _captchaBannerText = new();

    private bool _loadingClientPicker;
    private bool _loadingAppointmentClient;
    private string? _selectedClientId;
    private string? _activePage = "dashboard";
    private BrowserTabState? _activeBrowserTab;

    private static readonly Color Navy = Color.FromArgb(15, 35, 58);
    private static readonly Color NavyLight = Color.FromArgb(25, 52, 80);
    private static readonly Color Blue = Color.FromArgb(38, 126, 201);
    private static readonly Color Cyan = Color.FromArgb(32, 180, 190);
    private static readonly Color Canvas = Color.FromArgb(241, 245, 249);
    private static readonly Color Ink = Color.FromArgb(30, 43, 58);
    private static readonly Color Muted = Color.FromArgb(105, 121, 139);
    private static readonly Color Green = Color.FromArgb(28, 145, 105);
    private static readonly Color Red = Color.FromArgb(180, 66, 75);

    public MainForm()
    {
        Text = "NET YAR MOHAJER | نت‌یار مهاجر";
        StartPosition = FormStartPosition.CenterScreen;
        Size = new Size(1600, 980);
        MinimumSize = new Size(1180, 760);
        WindowState = FormWindowState.Maximized;
        BackColor = Canvas;
        ForeColor = Ink;
        Font = new Font("Segoe UI", 9.5F);
        RightToLeft = RightToLeft.Yes;

        LoadLocalData();
        BuildShell();
        RefreshClientPicker(null);
        RefreshAppointmentClientPicker(null);
        RefreshAppointmentGrid();
        RefreshDashboard();
        ShowPage("dashboard");
    }

    private void LoadLocalData()
    {
        try
        {
            _clients.AddRange(ProfileStore.Load<ClientProfile>(ClientPath));
            _appointments.AddRange(ProfileStore.Load<AppointmentRecord>(AppointmentPath));
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "بازیابی اطلاعات محلی انجام نشد:\n" + ex.Message,
                "خطای اطلاعات", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private void BuildShell()
    {
        var shell = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 3,
            BackColor = Canvas,
            RightToLeft = RightToLeft.Yes,
            Padding = Padding.Empty,
            Margin = Padding.Empty
        };
        shell.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 228));
        shell.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        shell.RowStyles.Add(new RowStyle(SizeType.Absolute, 78));
        shell.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        shell.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
        Controls.Add(shell);

        var header = BuildHeader();
        shell.Controls.Add(header, 0, 0);
        shell.SetColumnSpan(header, 2);

        shell.Controls.Add(BuildSidebar(), 0, 1);
        _pageHost.Dock = DockStyle.Fill;
        _pageHost.BackColor = Canvas;
        _pageHost.Padding = new Padding(17, 15, 17, 12);
        shell.Controls.Add(_pageHost, 1, 1);

        _statusLabel.Dock = DockStyle.Fill;
        _statusLabel.TextAlign = ContentAlignment.MiddleRight;
        _statusLabel.Padding = new Padding(14, 0, 14, 0);
        _statusLabel.BackColor = Color.FromArgb(226, 233, 241);
        _statusLabel.ForeColor = Muted;
        _statusLabel.Text = "آماده | اطلاعات مشتریان به‌صورت محلی و رمزگذاری‌شده نگهداری می‌شود.";
        shell.Controls.Add(_statusLabel, 0, 2);
        shell.SetColumnSpan(_statusLabel, 2);

        RegisterPage("dashboard", BuildDashboardPage());
        RegisterPage("clients", BuildClientsPage());
        RegisterPage("appointments", BuildAppointmentsPage());
        RegisterPage("browser", BuildBrowserPage());
        RegisterPage("reports", BuildReportsPage());
        RegisterPage("settings", BuildSettingsPage());
    }

    private Control BuildHeader()
    {
        var header = new Panel { Dock = DockStyle.Fill, BackColor = Navy, Padding = new Padding(18, 8, 18, 8) };
        var logo = new Panel { Dock = DockStyle.Right, Width = 54, BackColor = Blue, Margin = new Padding(0, 3, 0, 3) };
        var logoText = new Label
        {
            Dock = DockStyle.Fill,
            Text = "NY",
            TextAlign = ContentAlignment.MiddleCenter,
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 18, FontStyle.Bold)
        };
        logo.Controls.Add(logoText);

        var brand = new Label
        {
            Dock = DockStyle.Right,
            Width = 420,
            Text = "NET YAR MOHAJER\nمرکز مدیریت خدمات و نوبت‌دهی",
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 12, FontStyle.Bold)
        };
        var subtitle = new Label
        {
            Dock = DockStyle.Fill,
            Text = "پنل حرفه‌ای اپراتور  •  مدیریت مشتریان  •  مرورگر چندتب  •  گزارش‌ها",
            TextAlign = ContentAlignment.MiddleLeft,
            ForeColor = Color.FromArgb(196, 214, 231),
            Font = new Font("Segoe UI", 9.5F)
        };
        var headerRight = new Panel { Dock = DockStyle.Left, Width = 190 };
        var status = new Label
        {
            Dock = DockStyle.Top,
            Height = 25,
            Text = "●  سیستم آماده است",
            TextAlign = ContentAlignment.MiddleLeft,
            ForeColor = Color.FromArgb(126, 225, 185),
            Font = new Font("Segoe UI", 9F, FontStyle.Bold)
        };
        _headerClock.Dock = DockStyle.Bottom;
        _headerClock.Height = 25;
        _headerClock.TextAlign = ContentAlignment.MiddleLeft;
        _headerClock.ForeColor = Color.FromArgb(196, 214, 231);
        _headerClock.Text = DateTime.Now.ToString("yyyy/MM/dd  HH:mm");
        headerRight.Controls.Add(status);
        headerRight.Controls.Add(_headerClock);

        var clockTimer = new System.Windows.Forms.Timer { Interval = 30000 };
        clockTimer.Tick += (_, _) => _headerClock.Text = DateTime.Now.ToString("yyyy/MM/dd  HH:mm");
        clockTimer.Start();

        header.Controls.Add(subtitle);
        header.Controls.Add(headerRight);
        header.Controls.Add(brand);
        header.Controls.Add(logo);
        return header;
    }

    private Control BuildSidebar()
    {
        var sidebar = new Panel { Dock = DockStyle.Fill, BackColor = Navy, Padding = new Padding(10, 14, 10, 12) };
        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 8,
            BackColor = Navy,
            Padding = Padding.Empty
        };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 42));
        for (int i = 1; i < 7; i++) layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 51));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        var sectionLabel = new Label
        {
            Dock = DockStyle.Fill,
            Text = "منوی اصلی",
            ForeColor = Color.FromArgb(146, 170, 192),
            TextAlign = ContentAlignment.MiddleRight,
            Font = new Font("Segoe UI", 9F, FontStyle.Bold),
            Padding = new Padding(4, 0, 8, 0)
        };
        layout.Controls.Add(sectionLabel, 0, 0);

        AddNavigation(layout, 1, "dashboard", "⌂   داشبورد");
        AddNavigation(layout, 2, "clients", "♙   پرونده مشتریان");
        AddNavigation(layout, 3, "appointments", "▦   مدیریت نوبت‌ها");
        AddNavigation(layout, 4, "browser", "◎   مرورگر ۲۰ تب");
        AddNavigation(layout, 5, "reports", "▤   گزارش‌ها و خروجی");
        AddNavigation(layout, 6, "settings", "⚙   تنظیمات");

        var footer = new Label
        {
            Dock = DockStyle.Fill,
            Text = "NET YAR MOHAJER\nنسخه دسکتاپ ویندوز",
            ForeColor = Color.FromArgb(127, 151, 174),
            TextAlign = ContentAlignment.BottomCenter,
            Font = new Font("Segoe UI", 8.5F)
        };
        layout.Controls.Add(footer, 0, 7);
        sidebar.Controls.Add(layout);
        return sidebar;
    }

    private void AddNavigation(TableLayoutPanel layout, int row, string key, string text)
    {
        var button = new Button
        {
            Text = text,
            Dock = DockStyle.Fill,
            TextAlign = ContentAlignment.MiddleRight,
            FlatStyle = FlatStyle.Flat,
            BackColor = Navy,
            ForeColor = Color.FromArgb(220, 232, 243),
            Font = new Font("Segoe UI", 9.5F, FontStyle.Bold),
            Padding = new Padding(12, 0, 14, 0),
            Margin = new Padding(0, 3, 0, 3),
            Cursor = Cursors.Hand
        };
        button.FlatAppearance.BorderSize = 0;
        button.FlatAppearance.MouseOverBackColor = NavyLight;
        button.Click += (_, _) => ShowPage(key);
        layout.Controls.Add(button, 0, row);
        _navigationButtons[key] = button;
    }

    private void RegisterPage(string key, Control page)
    {
        page.Dock = DockStyle.Fill;
        page.Visible = false;
        _pageHost.Controls.Add(page);
        _pages[key] = page;
    }

    private void ShowPage(string key)
    {
        if (!_pages.TryGetValue(key, out Control? page)) return;
        foreach (var item in _pages.Values) item.Visible = false;
        page.Visible = true;
        page.BringToFront();
        _activePage = key;

        foreach (var item in _navigationButtons)
        {
            bool active = item.Key == key;
            item.Value.BackColor = active ? Blue : Navy;
            item.Value.ForeColor = active ? Color.White : Color.FromArgb(220, 232, 243);
            item.Value.FlatAppearance.BorderSize = active ? 1 : 0;
            item.Value.FlatAppearance.BorderColor = Cyan;
        }

        if (key == "dashboard") RefreshDashboard();
        if (key == "appointments") RefreshAppointmentGrid();
        if (key == "browser" && _activeBrowserTab is not null)
            _ = SelectBrowserTabAsync(_activeBrowserTab);
        SetStatus("بخش فعال: " + PageTitle(key));
    }

    private static string PageTitle(string key) => key switch
    {
        "dashboard" => "داشبورد",
        "clients" => "پرونده مشتریان",
        "appointments" => "مدیریت نوبت‌ها",
        "browser" => "مرورگر چندتب",
        "reports" => "گزارش‌ها و خروجی",
        "settings" => "تنظیمات",
        _ => key
    };

    private Control BuildDashboardPage()
    {
        var root = PageScroll();
        var flow = (FlowLayoutPanel)root.Controls[0];
        flow.Controls.Add(PageHeading("داشبورد مدیریتی", "نمای کلی فعالیت دفتر نت‌یار مهاجر و میانبرهای روزانه"));

        flow.Controls.Add(StatsRow());
        var quick = CardPanel(1000, 164);
        quick.Controls.Add(CardTitle("دسترسی سریع", "عملیات پرکاربرد بدون جست‌وجو در منوها"));
        var actions = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            Height = 72,
            FlowDirection = FlowDirection.RightToLeft,
            WrapContents = false,
            Padding = new Padding(8, 6, 8, 2),
            BackColor = Color.White
        };
        AddActionButton(actions, "＋  پرونده مشتری جدید", Blue, () => { ShowPage("clients"); NewClient(); });
        AddActionButton(actions, "▦  ثبت نوبت / رسید", Green, () => ShowPage("appointments"));
        AddActionButton(actions, "◎  باز کردن مرورگر", NavyLight, () => ShowPage("browser"));
        AddActionButton(actions, "⇩  خروجی گزارش", Color.FromArgb(115, 93, 168), () => ExportAppointmentsCsv());
        quick.Controls.Add(actions);
        flow.Controls.Add(quick);

        var note = CardPanel(1000, 160);
        note.Controls.Add(CardTitle("وضعیت اتصال سامانه", "فرم رسمی تثبیت هویت ویژه"));
        var detail = new Label
        {
            Dock = DockStyle.Bottom,
            Height = 78,
            Text = "سامانه رسمی داخل مرورگر برنامه باز می‌شود. در حال حاضر بررسی ظرفیت یا رزرو خودکار از طریق API فعال نیست. بارگذاری سند، CAPTCHA و ارسال نهایی باید توسط اپراتور انجام شود.",
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = Muted,
            Font = new Font("Segoe UI", 9.5F),
            Padding = new Padding(8)
        };
        note.Controls.Add(detail);
        flow.Controls.Add(note);
        return root;
    }

    private Control StatsRow()
    {
        var row = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            Height = 142,
            AutoSize = true,
            WrapContents = true,
            FlowDirection = FlowDirection.RightToLeft,
            BackColor = Canvas,
            Margin = new Padding(0, 4, 0, 12)
        };
        row.Controls.Add(StatCard("پرونده مشتریان", _dashboardClients, "تعداد پرونده‌های ذخیره‌شده", Blue));
        row.Controls.Add(StatCard("سوابق نوبت", _dashboardAppointments, "نوبت‌های ثبت‌شده در برنامه", Color.FromArgb(115, 93, 168)));
        row.Controls.Add(StatCard("در انتظار پیگیری", _dashboardPending, "سوابقی که هنوز نهایی نشده‌اند", Color.FromArgb(214, 145, 45)));
        row.Controls.Add(StatCard("نوبت‌های امروز", _dashboardToday, "بر اساس تاریخ ذخیره‌شده", Green));
        return row;
    }

    private Control StatCard(string title, Label value, string subtitle, Color accent)
    {
        var card = CardPanel(236, 126);
        var stripe = new Panel { Dock = DockStyle.Right, Width = 5, BackColor = accent };
        var titleLabel = new Label
        {
            Dock = DockStyle.Top,
            Height = 28,
            Text = title,
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = Muted,
            Font = new Font("Segoe UI", 9F, FontStyle.Bold),
            Padding = new Padding(4, 0, 8, 0)
        };
        value.Dock = DockStyle.Top;
        value.Height = 43;
        value.Text = "۰";
        value.TextAlign = ContentAlignment.MiddleRight;
        value.ForeColor = Ink;
        value.Font = new Font("Segoe UI", 22, FontStyle.Bold);
        value.Padding = new Padding(4, 0, 8, 0);
        var sub = new Label
        {
            Dock = DockStyle.Bottom,
            Height = 25,
            Text = subtitle,
            ForeColor = Muted,
            TextAlign = ContentAlignment.MiddleRight,
            Font = new Font("Segoe UI", 8F),
            Padding = new Padding(4, 0, 8, 0)
        };
        card.Controls.Add(sub);
        card.Controls.Add(value);
        card.Controls.Add(titleLabel);
        card.Controls.Add(stripe);
        return card;
    }

    private Control BuildClientsPage()
    {
        var root = PageScroll();
        var flow = (FlowLayoutPanel)root.Controls[0];
        flow.Controls.Add(PageHeading("مدیریت پرونده مشتریان", "ثبت و نگهداری اطلاعات متقاضیان با ذخیره‌سازی محلی رمزگذاری‌شده"));

        var toolbar = CardPanel(1000, 76);
        var bar = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, WrapContents = true, Padding = new Padding(8), BackColor = Color.White };
        bar.Controls.Add(MiniLabel("انتخاب پرونده"));
        _clientPicker.Width = 245;
        _clientPicker.DropDownStyle = ComboBoxStyle.DropDownList;
        _clientPicker.Font = new Font("Segoe UI", 9.5F);
        _clientPicker.Margin = new Padding(7);
        _clientPicker.SelectedIndexChanged += (_, _) => LoadSelectedClient();
        bar.Controls.Add(_clientPicker);
        AddActionButton(bar, "پرونده جدید", Color.FromArgb(91, 105, 118), NewClient);
        AddActionButton(bar, "ذخیره پرونده", Blue, SaveClient);
        AddActionButton(bar, "حذف پرونده", Red, DeleteClient);
        toolbar.Controls.Add(bar);
        flow.Controls.Add(toolbar);

        var fieldPanel = CardPanel(1000, 610);
        var tabs = new TabControl { Dock = DockStyle.Fill, Font = new Font("Segoe UI", 9.5F), RightToLeft = RightToLeft.Yes };
        tabs.TabPages.Add(BuildClientInputTab("مشخصات فردی", new (string, string, bool, string)[]
        {
            ("name", "نام", false, "نام متقاضی"),
            ("surname", "تخلص", false, "نام خانوادگی"),
            ("fathers_name", "نام پدر (ولد)", false, ""),
            ("grandfathers_name", "نام پدرکلان (ولدیت)", false, ""),
            ("mothers_name", "نام مادر", false, ""),
            ("date_of_birth", "تاریخ تولد", false, "YYYY/MM/DD"),
            ("gender", "جنسیت", false, "choice:gender"),
            ("occupation", "وظیفه", false, "choice:occupation"),
            ("religion", "دین", false, ""),
            ("country", "کشور محل تولد", false, ""),
            ("province", "ولایت محل تولد", false, ""),
            ("city", "شهر / ولسوالی محل تولد", false, "")
        }));
        tabs.TabPages.Add(BuildClientInputTab("سکونت و فامیل", new (string, string, bool, string)[]
        {
            ("duration_of_residence_abroad", "مدت زندگی در خارج", false, "مثلاً ۸ سال"),
            ("last_return_date_to_afghanistan", "آخرین بازگشت به افغانستان", false, "YYYY-MM-DD"),
            ("current_residenced", "محل سکونت فعلی", false, ""),
            ("Number_of_children", "تعداد اعضای فامیل", false, ""),
            ("Ch_names", "نام‌های اعضای فامیل", true, "نام‌ها را وارد کنید"),
            ("marital_status", "حالت مدنی", false, "choice:marital"),
            ("mother_tongue", "زبان مادری", false, ""),
            ("thumbprint", "قوم", false, "")
        }));
        tabs.TabPages.Add(BuildClientInputTab("تماس و ثبت‌نام", new (string, string, bool, string)[]
        {
            ("phone_number", "شماره تماس", false, ""),
            ("email_address", "ایمیل (اختیاری)", false, ""),
            ("post_address", "آدرس پوستی", true, "آدرس کامل"),
            ("team", "محل ثبت‌نام", false, "choice:team"),
            ("team_detail_label", "نوع سند خارجی", false, "choice:document"),
            ("foreign_document_number", "شماره سند خارجی", false, "")
        }));
        fieldPanel.Controls.Add(tabs);
        flow.Controls.Add(fieldPanel);

        var uploadNote = CardPanel(1000, 78);
        uploadNote.Controls.Add(new Label
        {
            Dock = DockStyle.Fill,
            Text = "یادآوری: فایل تذکره و اسناد هویتی از داخل خود سامانه رسمی بارگذاری می‌شوند؛ این برنامه فایل‌های حساس را در پوشه پروژه یا GitHub قرار نمی‌دهد.",
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = Muted,
            Font = new Font("Segoe UI", 9F),
            Padding = new Padding(12)
        });
        flow.Controls.Add(uploadNote);
        return root;
    }

    private TabPage BuildClientInputTab(string title, IEnumerable<(string Key, string Label, bool Multiline, string Hint)> definitions)
    {
        var page = new TabPage(title) { BackColor = Canvas, Padding = new Padding(8) };
        var scroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = Canvas };
        var flow = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            FlowDirection = FlowDirection.RightToLeft,
            WrapContents = true,
            BackColor = Canvas,
            Padding = new Padding(4)
        };

        foreach (var field in definitions)
        {
            if (field.Hint.StartsWith("choice:", StringComparison.Ordinal))
                AddChoiceField(flow, field.Key, field.Label, field.Hint[7..]);
            else
                AddTextField(flow, field.Key, field.Label, field.Multiline, field.Hint);
        }
        scroll.Controls.Add(flow);
        page.Controls.Add(scroll);
        return page;
    }

    private void AddTextField(FlowLayoutPanel parent, string key, string labelText, bool multiline, string hint)
    {
        var card = new Panel { Width = 280, Height = multiline ? 138 : 86, BackColor = Color.White, Margin = new Padding(7), Padding = new Padding(9) };
        var label = new Label
        {
            Text = labelText,
            Dock = DockStyle.Top,
            Height = 26,
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = Ink,
            Font = new Font("Segoe UI", 9F, FontStyle.Bold)
        };
        var text = new TextBox
        {
            Dock = DockStyle.Top,
            Height = multiline ? 82 : 34,
            Multiline = multiline,
            ScrollBars = multiline ? ScrollBars.Vertical : ScrollBars.None,
            TextAlign = HorizontalAlignment.Right,
            RightToLeft = RightToLeft.Yes,
            Font = new Font("Segoe UI", 9.5F),
            BorderStyle = BorderStyle.FixedSingle,
            PlaceholderText = hint
        };
        card.Controls.Add(text);
        card.Controls.Add(label);
        parent.Controls.Add(card);
        _clientInputs[key] = text;
    }

    private void AddChoiceField(FlowLayoutPanel parent, string key, string labelText, string choiceKind)
    {
        var card = new Panel { Width = 280, Height = 86, BackColor = Color.White, Margin = new Padding(7), Padding = new Padding(9) };
        var label = new Label
        {
            Text = labelText,
            Dock = DockStyle.Top,
            Height = 26,
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = Ink,
            Font = new Font("Segoe UI", 9F, FontStyle.Bold)
        };
        var combo = new ComboBox
        {
            Dock = DockStyle.Top,
            DropDownStyle = ComboBoxStyle.DropDownList,
            RightToLeft = RightToLeft.Yes,
            Font = new Font("Segoe UI", 9.5F),
            IntegralHeight = false,
            Height = 34
        };
        foreach (ChoiceItem item in GetChoices(choiceKind)) combo.Items.Add(item);
        if (combo.Items.Count > 0) combo.SelectedIndex = 0;
        card.Controls.Add(combo);
        card.Controls.Add(label);
        parent.Controls.Add(card);
        _clientInputs[key] = combo;
    }

    private static IEnumerable<ChoiceItem> GetChoices(string kind) => kind switch
    {
        "gender" => new[] { new ChoiceItem("انتخاب جنسیت", ""), new ChoiceItem("مرد", "Male"), new ChoiceItem("زن", "Female") },
        "occupation" => new[]
        {
            new ChoiceItem("انتخاب وظیفه", ""),
            new ChoiceItem("شغل آزاد", "self-employed"),
            new ChoiceItem("کارگر ماهر", "skilledworker"),
            new ChoiceItem("بیکار", "Unemployed"),
            new ChoiceItem("دیگر", "other")
        },
        "marital" => new[] { new ChoiceItem("انتخاب حالت مدنی", ""), new ChoiceItem("متأهل", "Married"), new ChoiceItem("مجرد", "Unmarried") },
        "team" => new[] { new ChoiceItem("انتخاب محل ثبت‌نام", ""), new ChoiceItem("زاهدان", "team2"), new ChoiceItem("مشهد", "team3") },
        "document" => new[]
        {
            new ChoiceItem("انتخاب نوع سند", ""),
            new ChoiceItem("پاسپورت خانوار (دارای نوبت کفالت)", "پاسپورت خانوار (دارای نوبت کفالت)"),
            new ChoiceItem("کارت آمایش", "کارت آمایش"),
            new ChoiceItem("برگه سرشماری", "برگه سرشماری"),
            new ChoiceItem("پاسپورت اقامت", "پاسپورت اقامت"),
            new ChoiceItem("دیگر", "دیگر")
        },
        _ => new[] { new ChoiceItem("انتخاب", "") }
    };

    private Control BuildAppointmentsPage()
    {
        var root = PageScroll();
        var flow = (FlowLayoutPanel)root.Controls[0];
        flow.Controls.Add(PageHeading("مدیریت نوبت‌ها و رسیدها", "ثبت وضعیت نوبت‌هایی که توسط اپراتور در سامانه رسمی دریافت شده‌اند"));

        var form = CardPanel(1000, 245);
        form.Controls.Add(CardTitle("ثبت سابقه نوبت", "برای ثبت رسید یا پیگیری مشتری، اطلاعات را تکمیل کنید"));
        var grid = new TableLayoutPanel
        {
            Dock = DockStyle.Bottom,
            Height = 162,
            ColumnCount = 4,
            RowCount = 3,
            BackColor = Color.White,
            Padding = new Padding(8),
            RightToLeft = RightToLeft.Yes
        };
        for (int i = 0; i < 4; i++) grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25));
        grid.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
        grid.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
        grid.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        ConfigureCombo(_appointmentClient, 260);
        _appointmentClient.SelectedIndexChanged += (_, _) => { };
        ConfigureCombo(_appointmentCenter, 150);
        _appointmentCenter.Items.Clear();
        _appointmentCenter.Items.AddRange(new object[] { "مشهد", "زاهدان" });
        _appointmentCenter.SelectedIndex = 0;
        ConfigureCombo(_appointmentStatus, 150);
        _appointmentStatus.Items.Clear();
        _appointmentStatus.Items.AddRange(new object[] { "در انتظار نوبت", "نوبت دریافت شد", "انجام شد", "لغو شد" });
        _appointmentStatus.SelectedIndex = 0;

        _appointmentDate.Format = DateTimePickerFormat.Custom;
        _appointmentDate.CustomFormat = "yyyy/MM/dd";
        _appointmentDate.Dock = DockStyle.Fill;
        _appointmentReference.Dock = DockStyle.Fill;
        _appointmentReference.PlaceholderText = "کد پیگیری / شماره رسید";
        _appointmentReference.TextAlign = HorizontalAlignment.Right;
        _appointmentNotes.Dock = DockStyle.Fill;
        _appointmentNotes.PlaceholderText = "توضیحات تکمیلی";
        _appointmentNotes.TextAlign = HorizontalAlignment.Right;

        AddLabeledControl(grid, "مشتری", _appointmentClient, 0, 0);
        AddLabeledControl(grid, "محل ثبت‌نام", _appointmentCenter, 1, 0);
        AddLabeledControl(grid, "تاریخ نوبت", _appointmentDate, 2, 0);
        AddLabeledControl(grid, "وضعیت", _appointmentStatus, 3, 0);
        AddLabeledControl(grid, "کد پیگیری / رسید", _appointmentReference, 0, 1);
        AddLabeledControl(grid, "یادداشت", _appointmentNotes, 1, 1, 3);
        form.Controls.Add(grid);
        var save = MakeButton("＋  ثبت سابقه نوبت", Green);
        save.Anchor = AnchorStyles.Left | AnchorStyles.Bottom;
        save.Location = new Point(14, 12);
        save.Click += (_, _) => SaveAppointment();
        form.Controls.Add(save);
        flow.Controls.Add(form);

        var listCard = CardPanel(1000, 380);
        var listTitle = CardTitle("فهرست نوبت‌ها", "سوابق دستی ذخیره‌شده در همین رایانه");
        listCard.Controls.Add(listTitle);
        ConfigureGrid(_appointmentGrid);
        _appointmentGrid.Dock = DockStyle.Fill;
        _appointmentGrid.Margin = new Padding(8, 54, 8, 8);
        _appointmentGrid.Columns.Clear();
        _appointmentGrid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Id", Visible = false });
        _appointmentGrid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "مشتری", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill });
        _appointmentGrid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "مرکز", Width = 95 });
        _appointmentGrid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "تاریخ", Width = 105 });
        _appointmentGrid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "وضعیت", Width = 120 });
        _appointmentGrid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "کد پیگیری", Width = 145 });
        listCard.Controls.Add(_appointmentGrid);
        var delete = MakeButton("حذف سابقه انتخاب‌شده", Red);
        delete.Anchor = AnchorStyles.Left | AnchorStyles.Top;
        delete.Location = new Point(14, 10);
        delete.Click += (_, _) => DeleteAppointment();
        listCard.Controls.Add(delete);
        flow.Controls.Add(listCard);
        return root;
    }

    private void SaveAppointment()
    {
        if (_appointmentClient.SelectedItem is not ClientProfile client)
        {
            MessageBox.Show(this, "ابتدا یک مشتری را انتخاب کنید. اگر فهرست خالی است، اول پرونده مشتری بسازید.", "مشتری", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        var record = new AppointmentRecord
        {
            ClientId = client.Id,
            ClientName = client.DisplayName,
            Center = _appointmentCenter.Text,
            AppointmentDate = _appointmentDate.Value.Date,
            Status = _appointmentStatus.Text,
            Reference = _appointmentReference.Text.Trim(),
            Notes = _appointmentNotes.Text.Trim(),
            CreatedAt = DateTime.Now
        };
        _appointments.Add(record);
        try
        {
            ProfileStore.Save(AppointmentPath, _appointments);
            _appointmentReference.Clear();
            _appointmentNotes.Clear();
            RefreshAppointmentGrid();
            RefreshDashboard();
            SetStatus("سابقه نوبت در حافظه محلی رمزگذاری‌شده ذخیره شد.");
        }
        catch (Exception ex)
        {
            _appointments.Remove(record);
            MessageBox.Show(this, "ذخیره سابقه انجام نشد: " + ex.Message, "خطا", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void DeleteAppointment()
    {
        if (_appointmentGrid.SelectedRows.Count == 0) return;
        string id = Convert.ToString(_appointmentGrid.SelectedRows[0].Cells[0].Value) ?? "";
        AppointmentRecord? record = _appointments.FirstOrDefault(x => x.Id == id);
        if (record is null) return;
        if (MessageBox.Show(this, "این سابقه حذف شود؟", "تأیید حذف", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;
        _appointments.Remove(record);
        ProfileStore.Save(AppointmentPath, _appointments);
        RefreshAppointmentGrid();
        RefreshDashboard();
    }

    private void RefreshAppointmentGrid()
    {
        _appointmentGrid.Rows.Clear();
        foreach (AppointmentRecord item in _appointments.OrderByDescending(x => x.CreatedAt))
            _appointmentGrid.Rows.Add(item.Id, item.ClientName, item.Center,
                item.AppointmentDate.ToString("yyyy/MM/dd"), item.Status, item.Reference);
    }

    private Control BuildReportsPage()
    {
        var root = PageScroll();
        var flow = (FlowLayoutPanel)root.Controls[0];
        flow.Controls.Add(PageHeading("گزارش‌ها و خروجی اطلاعات", "خروجی CSV برای سوابق ثبت‌شده؛ اطلاعات پرونده محرمانه به‌صورت پیش‌فرض صادر نمی‌شود"));

        var report = CardPanel(1000, 220);
        report.Controls.Add(CardTitle("گزارش وضعیت نوبت‌ها", "خلاصه سوابق ثبت‌شده در برنامه"));
        var summary = new Label
        {
            Name = "reportSummary",
            Dock = DockStyle.Bottom,
            Height = 100,
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = Muted,
            Font = new Font("Segoe UI", 11F),
            Padding = new Padding(14),
            Text = BuildReportSummary()
        };
        report.Controls.Add(summary);
        var export = MakeButton("⇩  دریافت خروجی CSV", Blue);
        export.Anchor = AnchorStyles.Left | AnchorStyles.Top;
        export.Location = new Point(16, 10);
        export.Click += (_, _) => ExportAppointmentsCsv();
        report.Controls.Add(export);
        flow.Controls.Add(report);

        var privacy = CardPanel(1000, 130);
        privacy.Controls.Add(new Label
        {
            Dock = DockStyle.Fill,
            Text = "حفاظت از اطلاعات: گزارش‌ها فقط شامل نام مشتری، مرکز، تاریخ، وضعیت و کد پیگیری هستند. اطلاعات هویتی کامل و فایل اسناد در خروجی گزارش قرار نمی‌گیرند.",
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = Muted,
            Padding = new Padding(18),
            Font = new Font("Segoe UI", 9.5F)
        });
        flow.Controls.Add(privacy);
        return root;
    }

    private string BuildReportSummary()
    {
        int pending = _appointments.Count(x => x.Status == "در انتظار نوبت");
        int booked = _appointments.Count(x => x.Status == "نوبت دریافت شد");
        int done = _appointments.Count(x => x.Status == "انجام شد");
        return $"کل سوابق: {_appointments.Count}     |     در انتظار: {pending}     |     نوبت دریافت‌شده: {booked}     |     انجام‌شده: {done}";
    }

    private void ExportAppointmentsCsv()
    {
        using var dialog = new SaveFileDialog
        {
            Filter = "CSV UTF-8 (*.csv)|*.csv",
            FileName = "NetYarMohajer_Appointments_" + DateTime.Now.ToString("yyyyMMdd") + ".csv",
            Title = "ذخیره گزارش سوابق نوبت"
        };
        if (dialog.ShowDialog(this) != DialogResult.OK) return;

        static string Csv(string? value) => "\"" + (value ?? "").Replace("\"", "\"\"") + "\"";
        var lines = new List<string>
        {
            string.Join(",", new[] { "Client", "Center", "AppointmentDate", "Status", "Reference", "Notes" })
        };
        lines.AddRange(_appointments.Select(x => string.Join(",", new[]
        {
            Csv(x.ClientName), Csv(x.Center), Csv(x.AppointmentDate.ToString("yyyy-MM-dd")),
            Csv(x.Status), Csv(x.Reference), Csv(x.Notes)
        })));
        File.WriteAllText(dialog.FileName, string.Join(Environment.NewLine, lines), new UTF8Encoding(true));
        MessageBox.Show(this, "گزارش ذخیره شد.", "خروجی موفق", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    private Control BuildSettingsPage()
    {
        var root = PageScroll();
        var flow = (FlowLayoutPanel)root.Controls[0];
        flow.Controls.Add(PageHeading("تنظیمات برنامه", "وضعیت مرورگر، مسیر نگهداری اطلاعات و دسترسی‌های نرم‌افزار"));

        var general = CardPanel(1000, 190);
        general.Controls.Add(CardTitle("تنظیمات و مشخصات", "نسخه دسکتاپ نت‌یار مهاجر"));
        var details = new Label
        {
            Dock = DockStyle.Bottom,
            Height = 116,
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = Muted,
            Font = new Font("Segoe UI", 9.5F),
            Padding = new Padding(12),
            Text = $"نسخه برنامه: 2.0.0\nتعداد تب مرورگر: {BrowserTabCount} تب افقی\nپوشه اطلاعات: {_dataDirectory}\nسامانه هدف: {OfficialUrl}"
        };
        general.Controls.Add(details);
        flow.Controls.Add(general);

        var data = CardPanel(1000, 150);
        data.Controls.Add(CardTitle("مدیریت محل اطلاعات", "پرونده‌ها با Windows DPAPI برای حساب فعلی ویندوز رمزگذاری می‌شوند"));
        var openFolder = MakeButton("باز کردن پوشه اطلاعات", Blue);
        openFolder.Anchor = AnchorStyles.Left | AnchorStyles.Top;
        openFolder.Location = new Point(15, 12);
        openFolder.Click += (_, _) =>
        {
            Directory.CreateDirectory(_dataDirectory);
            Process.Start(new ProcessStartInfo("explorer.exe", _dataDirectory) { UseShellExecute = true });
        };
        data.Controls.Add(openFolder);
        var privacy = new Label
        {
            Dock = DockStyle.Bottom,
            Height = 62,
            Text = "فایل‌های clients.dat و appointments.dat را به مخزن عمومی یا رایانه‌های دیگر منتقل نکنید. داده‌ها برای همان حساب ویندوز رمزگذاری شده‌اند.",
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = Muted,
            Padding = new Padding(10)
        };
        data.Controls.Add(privacy);
        flow.Controls.Add(data);

        var system = CardPanel(1000, 120);
        system.Controls.Add(CardTitle("سامانه رسمی", "وب‌سایت در مرورگر چندتب برنامه باز می‌شود"));
        var openSite = MakeButton("باز کردن سامانه تثبیت هویت ویژه", Green);
        openSite.Anchor = AnchorStyles.Left | AnchorStyles.Top;
        openSite.Location = new Point(15, 12);
        openSite.Click += (_, _) => { ShowPage("browser"); _ = NavigateActiveBrowserAsync(OfficialUrl); };
        system.Controls.Add(openSite);
        flow.Controls.Add(system);
        return root;
    }

    private Control BuildBrowserPage()
    {
        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            RowCount = 4,
            ColumnCount = 1,
            BackColor = Color.White,
            Padding = new Padding(8)
        };
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 54));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 47));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 0));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        var toolbar = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.RightToLeft,
            WrapContents = false,
            BackColor = Color.White,
            Padding = new Padding(0, 6, 0, 0)
        };
        AddBrowserButton(toolbar, "➜", "جلو", () => { if (_activeBrowserTab?.View?.CoreWebView2?.CanGoForward == true) _activeBrowserTab.View.CoreWebView2.GoForward(); });
        AddBrowserButton(toolbar, "←", "عقب", () => { if (_activeBrowserTab?.View?.CoreWebView2?.CanGoBack == true) _activeBrowserTab.View.CoreWebView2.GoBack(); });
        AddBrowserButton(toolbar, "⟳", "بازخوانی", () => _activeBrowserTab?.View?.CoreWebView2?.Reload());
        AddBrowserButton(toolbar, "⌂", "خانه سامانه", () => _ = NavigateActiveBrowserAsync(OfficialUrl));
        AddBrowserButton(toolbar, "＋", "تب خالی", OpenNextBlankBrowserTab);

        _addressBar.Width = 410;
        _addressBar.Height = 34;
        _addressBar.Font = new Font("Segoe UI", 9.5F);
        _addressBar.RightToLeft = RightToLeft.No;
        _addressBar.Text = OfficialUrl;
        _addressBar.Margin = new Padding(6, 3, 6, 3);
        _addressBar.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                _ = NavigateActiveBrowserAsync(_addressBar.Text);
            }
        };
        toolbar.Controls.Add(_addressBar);
        AddBrowserButton(toolbar, "برو", "رفتن به نشانی", () => _ = NavigateActiveBrowserAsync(_addressBar.Text));
        AddBrowserButton(toolbar, "⇱", "باز کردن در مرورگر ویندوز", OpenActiveBrowserExternally);
        _browserStatus.Dock = DockStyle.Fill;
        _browserStatus.AutoSize = true;
        _browserStatus.Padding = new Padding(5, 9, 0, 0);
        _browserStatus.ForeColor = Muted;
        _browserStatus.Text = "مرورگر آماده‌سازی می‌شود…";
        toolbar.Controls.Add(_browserStatus);

        _browserTabStrip.Dock = DockStyle.Fill;
        _browserTabStrip.AutoScroll = true;
        _browserTabStrip.WrapContents = false;
        _browserTabStrip.FlowDirection = FlowDirection.LeftToRight;
        _browserTabStrip.BackColor = Color.FromArgb(231, 237, 244);
        _browserTabStrip.Padding = new Padding(4, 3, 4, 3);
        _browserTabStrip.Margin = Padding.Empty;

        _captchaBanner.Dock = DockStyle.Fill;
        _captchaBanner.BackColor = Color.FromArgb(255, 244, 211);
        _captchaBanner.Visible = false;
        _captchaBannerText.Dock = DockStyle.Fill;
        _captchaBannerText.TextAlign = ContentAlignment.MiddleRight;
        _captchaBannerText.ForeColor = Color.FromArgb(120, 79, 10);
        _captchaBannerText.Font = new Font("Segoe UI", 9F, FontStyle.Bold);
        _captchaBannerText.Padding = new Padding(10, 0, 10, 0);
        _captchaBanner.Controls.Add(_captchaBannerText);

        _browserHost.Dock = DockStyle.Fill;
        _browserHost.BackColor = Color.White;
        _browserHost.Margin = new Padding(0);
        layout.Controls.Add(toolbar, 0, 0);
        layout.Controls.Add(_browserTabStrip, 0, 1);
        layout.Controls.Add(_captchaBanner, 0, 2);
        layout.Controls.Add(_browserHost, 0, 3);

        for (int i = 0; i < BrowserTabCount; i++)
        {
            var tab = new BrowserTabState
            {
                Index = i,
                Title = "مرورگر " + (i + 1).ToString("00"),
                Url = i == 0 ? OfficialUrl : "about:blank"
            };
            var button = new Button
            {
                Text = tab.Title,
                Width = 122,
                Height = 36,
                Margin = new Padding(3),
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White,
                ForeColor = Ink,
                Font = new Font("Segoe UI", 8.7F, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            button.FlatAppearance.BorderColor = Color.FromArgb(211, 221, 231);
            button.FlatAppearance.BorderSize = 1;
            button.Click += async (_, _) => await SelectBrowserTabAsync(tab);
            tab.Button = button;
            _browserTabs.Add(tab);
            _browserTabStrip.Controls.Add(button);
        }

        _activeBrowserTab = _browserTabs[0];
        HighlightBrowserTab(_activeBrowserTab);
        return layout;
    }

    private static void AddBrowserButton(FlowLayoutPanel toolbar, string text, string hint, Action action)
    {
        var button = MakeButton(text, NavyLight);
        button.MinimumSize = new Size(42, 34);
        button.Height = 34;
        button.Padding = new Padding(7, 0, 7, 0);
        button.Margin = new Padding(3);
        button.AccessibleName = hint;
        button.Click += (_, _) => action();
        toolbar.Controls.Add(button);
    }

    private async Task SelectBrowserTabAsync(BrowserTabState tab)
    {
        _activeBrowserTab = tab;
        HighlightBrowserTab(tab);
        foreach (BrowserTabState item in _browserTabs)
            if (item.View is not null) item.View.Visible = item == tab;

        _addressBar.Text = tab.Url == "about:blank" ? "" : tab.Url;
        _browserStatus.Text = tab.Title;
        _captchaBanner.Visible = false;

        if (tab.View is null)
        {
            var view = new WebView2
            {
                Dock = DockStyle.Fill,
                Visible = true,
                DefaultBackgroundColor = Color.White
            };
            tab.View = view;
            _browserHost.Controls.Add(view);
            view.BringToFront();
            view.NavigationCompleted += (_, e) =>
            {
                if (_activeBrowserTab == tab)
                {
                    _browserStatus.Text = e.IsSuccess ? "صفحه بارگذاری شد" : "خطا در بارگذاری صفحه";
                    if (view.Source is not null)
                    {
                        tab.Url = view.Source.ToString();
                        _addressBar.Text = tab.Url;
                    }
                }
            };
            view.SourceChanged += (_, _) =>
            {
                if (_activeBrowserTab == tab && view.Source is not null)
                {
                    tab.Url = view.Source.ToString();
                    _addressBar.Text = tab.Url;
                }
            };
            view.CoreWebView2InitializationCompleted += (_, e) =>
            {
                if (!e.IsSuccess) _browserStatus.Text = "راه‌اندازی موتور مرورگر ناموفق بود";
            };
        }

        if (tab.Initializing) return;
        if (!tab.Initialized)
        {
            tab.Initializing = true;
            try
            {
                await tab.View!.EnsureCoreWebView2Async();
                tab.View.CoreWebView2.Settings.AreDefaultContextMenusEnabled = true;
                tab.View.CoreWebView2.Settings.IsZoomControlEnabled = true;
                tab.View.CoreWebView2.Settings.AreDevToolsEnabled = false;
                await tab.View.CoreWebView2.AddScriptToExecuteOnDocumentCreatedAsync(CaptchaPresenceMonitorScript);
                tab.View.CoreWebView2.WebMessageReceived += (_, e) => Browser_WebMessageReceived(tab, e);
                tab.Initialized = true;
                if (tab.Url != "about:blank")
                    tab.View.CoreWebView2.Navigate(tab.Url);
                else
                    _browserStatus.Text = "تب خالی آماده است";
            }
            catch (Exception ex)
            {
                _browserStatus.Text = "مرورگر آماده نشد";
                MessageBox.Show(this, "برای مرورگر داخلی، Microsoft Edge WebView2 Runtime لازم است.\n\n" + ex.Message,
                    "راه‌اندازی مرورگر", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally { tab.Initializing = false; }
        }
        else
        {
            tab.View!.Visible = true;
            tab.View.BringToFront();
        }
    }

    private void HighlightBrowserTab(BrowserTabState active)
    {
        foreach (BrowserTabState tab in _browserTabs)
        {
            if (tab.Button is null) continue;
            bool selected = tab == active;
            tab.Button.BackColor = selected ? Blue : Color.White;
            tab.Button.ForeColor = selected ? Color.White : Ink;
            tab.Button.FlatAppearance.BorderColor = selected ? Cyan : Color.FromArgb(211, 221, 231);
        }
    }

    private void OpenNextBlankBrowserTab()
    {
        BrowserTabState? blank = _browserTabs.FirstOrDefault(x => x != _activeBrowserTab && x.Url == "about:blank");
        if (blank is null)
        {
            MessageBox.Show(this, "هر ۲۰ تب در حال استفاده است. یکی از تب‌ها را به صفحه خالی برگردانید یا از همان تب استفاده کنید.",
                "۲۰ تب مرورگر", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        _ = SelectBrowserTabAsync(blank);
    }

    private async Task NavigateActiveBrowserAsync(string address)
    {
        if (_activeBrowserTab is null) return;
        string target = NormalizeAddress(address);
        _activeBrowserTab.Url = target;
        if (_activeBrowserTab.View is null)
        {
            await SelectBrowserTabAsync(_activeBrowserTab);
            return;
        }
        if (!_activeBrowserTab.Initialized)
        {
            await SelectBrowserTabAsync(_activeBrowserTab);
            return;
        }
        _activeBrowserTab.View.CoreWebView2.Navigate(target);
        _browserStatus.Text = "در حال بارگذاری…";
    }

    private static string NormalizeAddress(string address)
    {
        string value = (address ?? "").Trim();
        if (string.IsNullOrWhiteSpace(value)) return "about:blank";
        if (value.Equals("about:blank", StringComparison.OrdinalIgnoreCase)) return "about:blank";
        if (!value.Contains("://", StringComparison.Ordinal)) value = "https://" + value;
        return Uri.TryCreate(value, UriKind.Absolute, out Uri? uri) ? uri.ToString() : OfficialUrl;
    }

    private void OpenActiveBrowserExternally()
    {
        string target = _activeBrowserTab?.Url ?? OfficialUrl;
        if (target == "about:blank") target = OfficialUrl;
        Process.Start(new ProcessStartInfo(target) { UseShellExecute = true });
    }

    private void Browser_WebMessageReceived(BrowserTabState tab, Microsoft.Web.WebView2.Core.CoreWebView2WebMessageReceivedEventArgs e)
    {
        if (tab != _activeBrowserTab || !string.Equals(tab.View?.Source?.Host, "ivsf.gsia.gov.af", StringComparison.OrdinalIgnoreCase))
            return;
        try
        {
            using JsonDocument document = JsonDocument.Parse(e.TryGetWebMessageAsString());
            JsonElement root = document.RootElement;
            if (!root.TryGetProperty("type", out JsonElement type) || type.GetString() != "captcha-presence") return;
            bool google = root.TryGetProperty("google", out JsonElement g) && g.GetBoolean();
            bool cloudflare = root.TryGetProperty("cloudflare", out JsonElement c) && c.GetBoolean();
            bool visible = google || cloudflare;
            if (!visible)
            {
                _captchaBanner.Visible = false;
                return;
            }
            var names = new List<string>();
            if (google) names.Add("Google reCAPTCHA");
            if (cloudflare) names.Add("Cloudflare Turnstile");
            _captchaBannerText.Text = "تأیید امنیتی نمایش داده شد: " + string.Join(" + ", names) +
                "  |  لطفاً شخصاً آن را در صفحه تکمیل کنید؛ برنامه در CAPTCHA مداخله نمی‌کند.";
            _captchaBanner.Visible = true;
        }
        catch (JsonException) { }
    }

    private async Task FillOfficialFormAsync()
    {
        if (_activeBrowserTab?.View?.CoreWebView2 is null)
        {
            MessageBox.Show(this, "ابتدا یک تب مرورگر را باز کنید.", "مرورگر", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (!string.Equals(_activeBrowserTab.View.Source?.Host, "ivsf.gsia.gov.af", StringComparison.OrdinalIgnoreCase))
        {
            MessageBox.Show(this, "پرکردن فرم فقط روی دامنه رسمی ivsf.gsia.gov.af فعال است.", "دامنه غیرمجاز", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        if (string.IsNullOrWhiteSpace(_selectedClientId))
        {
            MessageBox.Show(this, "ابتدا در بخش پرونده مشتریان، پرونده را انتخاب کنید.", "انتخاب مشتری", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        string json = JsonSerializer.Serialize(CollectClientFields());
        string script = $$"""
            (() => {
              const f = {{json}};
              const filled = [];
              const skipped = [];
              const setField = (name, value) => {
                if (value === undefined || value === null || String(value).trim() === '') return;
                const el = document.querySelector('[name="' + name + '"]');
                if (!el || el.type === 'file') { skipped.push(name); return; }
                if (el.tagName === 'SELECT' && !Array.from(el.options).some(o => o.value === String(value))) {
                  skipped.push(name); return;
                }
                el.value = String(value);
                el.dispatchEvent(new Event('input', { bubbles: true }));
                el.dispatchEvent(new Event('change', { bubbles: true }));
                filled.push(name);
              };
              setField('team', f['team']);
              for (const [key, value] of Object.entries(f)) {
                if (key === 'team' || key === 'team_detail_label') continue;
                setField(key, value);
              }
              const detailLabel = f['team_detail_label'];
              const detailName = f['team'] === 'team2' ? 'team2_detail' : (f['team'] === 'team3' ? 'team3_detail' : '');
              if (detailLabel && detailName) {
                const select = document.querySelector('[name="' + detailName + '"]');
                if (select) {
                  const option = Array.from(select.options).find(o => o.textContent.trim() === detailLabel.trim());
                  if (option) {
                    select.value = option.value;
                    select.dispatchEvent(new Event('input', { bubbles: true }));
                    select.dispatchEvent(new Event('change', { bubbles: true }));
                    filled.push(detailName);
                  } else skipped.push(detailName);
                } else skipped.push(detailName);
              }
              return { filled, skipped };
            })();
            """;
        try
        {
            string result = await _activeBrowserTab.View.CoreWebView2.ExecuteScriptAsync(script);
            int filledCount = 0, skippedCount = 0;
            using (JsonDocument doc = JsonDocument.Parse(result))
            {
                if (doc.RootElement.TryGetProperty("filled", out JsonElement filled)) filledCount = filled.GetArrayLength();
                if (doc.RootElement.TryGetProperty("skipped", out JsonElement skipped)) skippedCount = skipped.GetArrayLength();
            }
            MessageBox.Show(this,
                $"فیلدهای آماده‌شده: {filledCount}\nفیلدهای پیدا‌نشده یا ناسازگار: {skippedCount}\n\nاطلاعات را بازبینی کنید. فایل تذکره، CAPTCHA و ارسال نهایی باید توسط اپراتور در سایت انجام شود. این برنامه فرم را ارسال نمی‌کند.",
                "آماده‌سازی فرم", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "آماده‌سازی فرم ناموفق بود: " + ex.Message, "خطا", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private static readonly string CaptchaPresenceMonitorScript = """
        (() => {
          if (location.hostname.toLowerCase() !== 'ivsf.gsia.gov.af') return;
          let last = '';
          const inspect = () => {
            const google = !!document.querySelector('iframe[src*="recaptcha"], .g-recaptcha iframe');
            const cloudflare = !!document.querySelector('iframe[src*="challenges.cloudflare.com"], iframe[src*="turnstile"], .cf-turnstile iframe');
            const state = JSON.stringify({ type: 'captcha-presence', google, cloudflare });
            if (state !== last) {
              last = state;
              if (window.chrome && chrome.webview) chrome.webview.postMessage(state);
            }
          };
          const start = () => {
            inspect();
            if (document.documentElement) {
              new MutationObserver(inspect).observe(document.documentElement,
                { childList: true, subtree: true, attributes: true, attributeFilter: ['src', 'class'] });
            }
          };
          if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start, { once: true });
          else start();
        })();
        """;

    private Control BuildReportsPage()
    {
        var root = PageScroll();
        var flow = (FlowLayoutPanel)root.Controls[0];
        flow.Controls.Add(PageHeading("گزارش‌ها و خروجی", "گزارش سوابق پیگیری نوبت‌ها؛ بدون افشای جزئیات هویتی مشتریان"));
        var card = CardPanel(1000, 210);
        card.Controls.Add(CardTitle("گزارش وضعیت", "شاخص‌ها بر اساس سوابق ذخیره‌شده در این برنامه محاسبه می‌شوند"));
        var summary = new Label
        {
            Name = "reportSummary",
            Dock = DockStyle.Bottom,
            Height = 100,
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = Muted,
            Font = new Font("Segoe UI", 11F),
            Padding = new Padding(14)
        };
        card.Controls.Add(summary);
        var export = MakeButton("⇩  دریافت CSV", Blue);
        export.Location = new Point(14, 10);
        export.Click += (_, _) => ExportAppointmentsCsv();
        card.Controls.Add(export);
        flow.Controls.Add(card);

        var privacy = CardPanel(1000, 115);
        privacy.Controls.Add(new Label
        {
            Dock = DockStyle.Fill,
            Text = "گزارش خروجی شامل نام مشتری، مرکز، تاریخ، وضعیت، کد پیگیری و یادداشت است. اطلاعات شخصی کامل، شماره تماس و اسناد هویتی صادر نمی‌شوند.",
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = Muted,
            Padding = new Padding(18),
            Font = new Font("Segoe UI", 9.5F)
        });
        flow.Controls.Add(privacy);
        return root;
    }

    private void ExportAppointmentsCsv()
    {
        using var dialog = new SaveFileDialog
        {
            Filter = "CSV UTF-8 (*.csv)|*.csv",
            FileName = "NetYarMohajer_Reports_" + DateTime.Now.ToString("yyyyMMdd") + ".csv",
            Title = "ذخیره گزارش سوابق نوبت"
        };
        if (dialog.ShowDialog(this) != DialogResult.OK) return;
        static string Csv(string? value) => "\"" + (value ?? "").Replace("\"", "\"\"") + "\"";
        var lines = new List<string> { "Client,Center,Date,Status,Reference,Notes" };
        lines.AddRange(_appointments.Select(x => string.Join(",", new[]
        {
            Csv(x.ClientName), Csv(x.Center), Csv(x.AppointmentDate.ToString("yyyy-MM-dd")),
            Csv(x.Status), Csv(x.Reference), Csv(x.Notes)
        })));
        File.WriteAllText(dialog.FileName, string.Join(Environment.NewLine, lines), new UTF8Encoding(true));
        MessageBox.Show(this, "گزارش ذخیره شد.", "خروجی موفق", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    private Control BuildSettingsPage()
    {
        var root = PageScroll();
        var flow = (FlowLayoutPanel)root.Controls[0];
        flow.Controls.Add(PageHeading("تنظیمات برنامه", "مشخصات نسخه، مرورگر و محل ذخیره امن اطلاعات"));

        var general = CardPanel(1000, 195);
        general.Controls.Add(CardTitle("مشخصات نرم‌افزار", "NET YAR MOHAJER Desktop"));
        var detail = new Label
        {
            Dock = DockStyle.Bottom,
            Height = 120,
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = Muted,
            Font = new Font("Segoe UI", 9.5F),
            Padding = new Padding(14),
            Text = $"نسخه: 2.0.0\nمرورگر: ۲۰ تب افقی با بارگذاری تنبل\nفناوری: C# / .NET 10 / WebView2\nآدرس سامانه: {OfficialUrl}"
        };
        general.Controls.Add(detail);
        flow.Controls.Add(general);

        var data = CardPanel(1000, 155);
        data.Controls.Add(CardTitle("محل داده‌ها", "پرونده‌ها و سوابق با Windows DPAPI رمزگذاری می‌شوند"));
        var folder = MakeButton("باز کردن پوشه اطلاعات", Blue);
        folder.Location = new Point(14, 10);
        folder.Click += (_, _) =>
        {
            Directory.CreateDirectory(_dataDirectory);
            Process.Start(new ProcessStartInfo("explorer.exe", _dataDirectory) { UseShellExecute = true });
        };
        data.Controls.Add(folder);
        var privacy = new Label
        {
            Dock = DockStyle.Bottom,
            Height = 62,
            Text = _dataDirectory + "\nاطلاعات واقعی مشتریان را در مخزن عمومی GitHub قرار ندهید.",
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = Muted,
            Padding = new Padding(10)
        };
        data.Controls.Add(privacy);
        flow.Controls.Add(data);

        var security = CardPanel(1000, 145);
        security.Controls.Add(CardTitle("حریم خصوصی و امنیت", "کنترل‌های امنیتی سامانه در اختیار خود سامانه باقی می‌مانند"));
        security.Controls.Add(new Label
        {
            Dock = DockStyle.Bottom,
            Height = 82,
            Text = "برنامه CAPTCHA را حل یا دور نمی‌زند و به آن کلیک خودکار انجام نمی‌دهد. ارسال فرم، انتخاب اسناد و تأییدهای امنیتی دستی هستند. اتصال خودکار ظرفیت فقط با API رسمی و دسترسی فنی مستند قابل افزودن است.",
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = Muted,
            Padding = new Padding(12)
        });
        flow.Controls.Add(security);
        return root;
    }

    private void AddLabeledControl(TableLayoutPanel layout, string labelText, Control control, int column, int row, int span = 1)
    {
        var panel = new Panel { Dock = DockStyle.Fill, Padding = new Padding(4) };
        var label = new Label { Dock = DockStyle.Top, Height = 20, Text = labelText, TextAlign = ContentAlignment.MiddleRight, ForeColor = Muted };
        control.Dock = DockStyle.Fill;
        panel.Controls.Add(control);
        panel.Controls.Add(label);
        layout.Controls.Add(panel, column, row);
        if (span > 1) layout.SetColumnSpan(panel, span);
    }

    private static void ConfigureCombo(ComboBox combo, int width)
    {
        combo.Width = width;
        combo.DropDownStyle = ComboBoxStyle.DropDownList;
        combo.Font = new Font("Segoe UI", 9.5F);
        combo.RightToLeft = RightToLeft.Yes;
    }

    private static void ConfigureGrid(DataGridView grid)
    {
        grid.BackgroundColor = Color.White;
        grid.BorderStyle = BorderStyle.None;
        grid.GridColor = Color.FromArgb(229, 235, 241);
        grid.AllowUserToAddRows = false;
        grid.AllowUserToDeleteRows = false;
        grid.ReadOnly = true;
        grid.RowHeadersVisible = false;
        grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        grid.MultiSelect = false;
        grid.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None;
        grid.RowTemplate.Height = 34;
        grid.EnableHeadersVisualStyles = false;
        grid.ColumnHeadersHeight = 38;
        grid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(232, 239, 246);
        grid.ColumnHeadersDefaultCellStyle.ForeColor = Ink;
        grid.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9F, FontStyle.Bold);
        grid.DefaultCellStyle.Font = new Font("Segoe UI", 9F);
        grid.DefaultCellStyle.SelectionBackColor = Color.FromArgb(217, 235, 251);
        grid.DefaultCellStyle.SelectionForeColor = Ink;
        grid.RightToLeft = RightToLeft.Yes;
    }

    private static Panel CardPanel(int width, int height)
    {
        return new Panel
        {
            Width = width,
            Height = height,
            BackColor = Color.White,
            Margin = new Padding(0, 0, 0, 12),
            Padding = new Padding(14)
        };
    }

    private static Control CardTitle(string title, string subtitle)
    {
        var panel = new Panel { Dock = DockStyle.Top, Height = 54, BackColor = Color.White };
        var titleLabel = new Label
        {
            Dock = DockStyle.Top,
            Height = 27,
            Text = title,
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = Ink,
            Font = new Font("Segoe UI", 11F, FontStyle.Bold)
        };
        var subLabel = new Label
        {
            Dock = DockStyle.Top,
            Height = 23,
            Text = subtitle,
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = Muted,
            Font = new Font("Segoe UI", 8.5F)
        };
        panel.Controls.Add(subLabel);
        panel.Controls.Add(titleLabel);
        return panel;
    }

    private static Control PageHeading(string title, string subtitle)
    {
        var panel = new Panel { Width = 1000, Height = 73, BackColor = Canvas, Margin = new Padding(0, 0, 0, 10) };
        var titleLabel = new Label
        {
            Dock = DockStyle.Top,
            Height = 38,
            Text = title,
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = Ink,
            Font = new Font("Segoe UI", 17F, FontStyle.Bold)
        };
        var subLabel = new Label
        {
            Dock = DockStyle.Top,
            Height = 27,
            Text = subtitle,
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = Muted,
            Font = new Font("Segoe UI", 9.5F)
        };
        panel.Controls.Add(subLabel);
        panel.Controls.Add(titleLabel);
        return panel;
    }

    private static Label MiniLabel(string text) => new()
    {
        Text = text,
        AutoSize = true,
        Padding = new Padding(0, 11, 0, 0),
        ForeColor = Muted,
        Font = new Font("Segoe UI", 9F, FontStyle.Bold)
    };

    private static Panel PageScroll()
    {
        var root = new Panel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = Canvas };
        var flow = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            FlowDirection = FlowDirection.TopDown,
            WrapContents = false,
            BackColor = Canvas,
            Padding = new Padding(0, 0, 14, 10),
            Margin = Padding.Empty
        };
        root.Controls.Add(flow);
        return root;
    }

    private static void AddActionButton(FlowLayoutPanel parent, string text, Color color, Action action)
    {
        var button = MakeButton(text, color);
        button.Height = 42;
        button.Margin = new Padding(5);
        button.Click += (_, _) => action();
        parent.Controls.Add(button);
    }

    private static Button MakeButton(string text, Color color)
    {
        var button = new Button
        {
            Text = text,
            AutoSize = true,
            Height = 37,
            MinimumSize = new Size(88, 36),
            FlatStyle = FlatStyle.Flat,
            BackColor = color,
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 9F, FontStyle.Bold),
            Cursor = Cursors.Hand,
            Padding = new Padding(10, 2, 10, 2),
            Margin = new Padding(4)
        };
        button.FlatAppearance.BorderSize = 0;
        button.FlatAppearance.MouseOverBackColor = ControlPaint.Light(color, 0.12F);
        return button;
    }

    private void RefreshDashboard()
    {
        _dashboardClients.Text = _clients.Count.ToString("N0");
        _dashboardAppointments.Text = _appointments.Count.ToString("N0");
        _dashboardPending.Text = _appointments.Count(x => x.Status == "در انتظار نوبت").ToString("N0");
        _dashboardToday.Text = _appointments.Count(x => x.AppointmentDate.Date == DateTime.Today).ToString("N0");

        if (_pages.TryGetValue("reports", out Control? report))
        {
            Label? summary = report.Controls.Find("reportSummary", true).OfType<Label>().FirstOrDefault();
            if (summary is not null) summary.Text = BuildReportSummary();
        }
    }

    private string BuildReportSummary()
    {
        int pending = _appointments.Count(x => x.Status == "در انتظار نوبت");
        int booked = _appointments.Count(x => x.Status == "نوبت دریافت شد");
        int done = _appointments.Count(x => x.Status == "انجام شد");
        return $"کل سوابق: {_appointments.Count}     |     در انتظار: {pending}     |     نوبت دریافت‌شده: {booked}     |     انجام‌شده: {done}";
    }

    private void RefreshClientPicker(string? selectedId)
    {
        _loadingClientPicker = true;
        try
        {
            _clientPicker.DataSource = null;
            _clientPicker.DisplayMember = nameof(ClientProfile.DisplayName);
            _clientPicker.DataSource = _clients.OrderBy(x => x.DisplayName).ToList();
            _clientPicker.SelectedIndex = -1;
            if (!string.IsNullOrWhiteSpace(selectedId))
            {
                for (int i = 0; i < _clientPicker.Items.Count; i++)
                {
                    if (_clientPicker.Items[i] is ClientProfile item && item.Id == selectedId)
                    {
                        _clientPicker.SelectedIndex = i;
                        break;
                    }
                }
            }
        }
        finally { _loadingClientPicker = false; }
        RefreshAppointmentClientPicker(null);
    }

    private void RefreshAppointmentClientPicker(string? selectedId)
    {
        _loadingAppointmentClient = true;
        try
        {
            _appointmentClient.DataSource = null;
            _appointmentClient.DisplayMember = nameof(ClientProfile.DisplayName);
            _appointmentClient.DataSource = _clients.OrderBy(x => x.DisplayName).ToList();
            _appointmentClient.SelectedIndex = -1;
            if (!string.IsNullOrWhiteSpace(selectedId))
            {
                for (int i = 0; i < _appointmentClient.Items.Count; i++)
                {
                    if (_appointmentClient.Items[i] is ClientProfile item && item.Id == selectedId)
                    {
                        _appointmentClient.SelectedIndex = i;
                        break;
                    }
                }
            }
        }
        finally { _loadingAppointmentClient = false; }
    }

    private void LoadSelectedClient()
    {
        if (_loadingClientPicker || _clientPicker.SelectedItem is not ClientProfile client) return;
        _selectedClientId = client.Id;
        ClearClientInputs();
        foreach (var item in client.Fields)
            if (_clientInputs.TryGetValue(item.Key, out Control? control))
                SetControlValue(control, item.Value);
        SetStatus("پرونده «" + client.DisplayName + "» بارگذاری شد.");
    }

    private void NewClient()
    {
        _selectedClientId = null;
        _loadingClientPicker = true;
        _clientPicker.SelectedIndex = -1;
        _loadingClientPicker = false;
        ClearClientInputs();
        SetStatus("پرونده جدید؛ اطلاعات را وارد و ذخیره کنید.");
    }

    private void SaveClient()
    {
        Dictionary<string, string> fields = CollectClientFields();
        string name = fields.GetValueOrDefault("name", "").Trim();
        string surname = fields.GetValueOrDefault("surname", "").Trim();
        if (string.IsNullOrWhiteSpace(name))
        {
            MessageBox.Show(this, "نام متقاضی را وارد کنید.", "اطلاعات ناقص", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        ClientProfile? client = _clients.FirstOrDefault(x => x.Id == _selectedClientId);
        if (client is null)
        {
            client = new ClientProfile();
            _clients.Add(client);
        }
        client.Fields = fields;
        client.DisplayName = (name + " " + surname).Trim();

        try
        {
            ProfileStore.Save(ClientPath, _clients);
            _selectedClientId = client.Id;
            RefreshClientPicker(client.Id);
            RefreshDashboard();
            SetStatus("پرونده «" + client.DisplayName + "» رمزگذاری و ذخیره شد.");
        }
        catch (Exception ex)
        {
            _clients.Remove(client);
            MessageBox.Show(this, "ذخیره پرونده ناموفق بود: " + ex.Message, "خطا", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void DeleteClient()
    {
        ClientProfile? client = _clients.FirstOrDefault(x => x.Id == _selectedClientId);
        if (client is null) return;
        if (MessageBox.Show(this, "پرونده «" + client.DisplayName + "» حذف شود؟", "تأیید حذف",
            MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;

        _clients.Remove(client);
        foreach (AppointmentRecord appointment in _appointments.Where(x => x.ClientId == client.Id))
            appointment.ClientName = client.DisplayName + " (پرونده حذف شده)";
        ProfileStore.Save(ClientPath, _clients);
        ProfileStore.Save(AppointmentPath, _appointments);
        NewClient();
        RefreshClientPicker(null);
        RefreshAppointmentGrid();
        RefreshDashboard();
    }

    private Dictionary<string, string> CollectClientFields()
    {
        var fields = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var item in _clientInputs)
        {
            fields[item.Key] = item.Value switch
            {
                TextBox text => text.Text.Trim(),
                ComboBox combo when combo.SelectedItem is ChoiceItem choice => choice.Value,
                ComboBox combo => combo.Text,
                _ => ""
            };
        }
        return fields;
    }

    private void ClearClientInputs()
    {
        foreach (Control control in _clientInputs.Values)
        {
            if (control is TextBox text) text.Clear();
            else if (control is ComboBox combo && combo.Items.Count > 0) combo.SelectedIndex = 0;
        }
    }

    private static void SetControlValue(Control control, string value)
    {
        if (control is TextBox text) { text.Text = value; return; }
        if (control is ComboBox combo)
        {
            for (int i = 0; i < combo.Items.Count; i++)
            {
                if (combo.Items[i] is ChoiceItem choice && choice.Value == value)
                {
                    combo.SelectedIndex = i;
                    return;
                }
            }
            combo.SelectedIndex = 0;
        }
    }

    private void SetStatus(string text) => _statusLabel.Text = text;

    private static Panel CardPanel(int width, int height)
    {
        return new Panel
        {
            Width = width,
            Height = height,
            BackColor = Color.White,
            Margin = new Padding(0, 0, 0, 13),
            Padding = new Padding(14)
        };
    }

    private static Control CardTitle(string title, string subtitle)
    {
        var panel = new Panel { Dock = DockStyle.Top, Height = 54, BackColor = Color.White };
        var titleLabel = new Label
        {
            Dock = DockStyle.Top,
            Height = 28,
            Text = title,
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = Ink,
            Font = new Font("Segoe UI", 11F, FontStyle.Bold)
        };
        var subLabel = new Label
        {
            Dock = DockStyle.Top,
            Height = 23,
            Text = subtitle,
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = Muted,
            Font = new Font("Segoe UI", 8.5F)
        };
        panel.Controls.Add(subLabel);
        panel.Controls.Add(titleLabel);
        return panel;
    }

    private static Control PageHeading(string title, string subtitle)
    {
        var panel = new Panel { Width = 1040, Height = 74, BackColor = Canvas, Margin = new Padding(0, 0, 0, 12) };
        var titleLabel = new Label
        {
            Dock = DockStyle.Top,
            Height = 40,
            Text = title,
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = Ink,
            Font = new Font("Segoe UI", 17F, FontStyle.Bold)
        };
        var subLabel = new Label
        {
            Dock = DockStyle.Top,
            Height = 28,
            Text = subtitle,
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = Muted,
            Font = new Font("Segoe UI", 9.5F)
        };
        panel.Controls.Add(subLabel);
        panel.Controls.Add(titleLabel);
        return panel;
    }

    private static Label MiniLabel(string text) => new()
    {
        Text = text,
        AutoSize = true,
        Padding = new Padding(0, 11, 0, 0),
        ForeColor = Muted,
        Font = new Font("Segoe UI", 9F, FontStyle.Bold)
    };

    private static Panel PageScroll()
    {
        var root = new Panel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = Canvas };
        var flow = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            FlowDirection = FlowDirection.TopDown,
            WrapContents = false,
            BackColor = Canvas,
            Padding = new Padding(0, 0, 14, 10),
            Margin = Padding.Empty
        };
        root.Controls.Add(flow);
        return root;
    }

    private static void AddLabeledControl(TableLayoutPanel layout, string labelText, Control control, int column, int row, int span = 1)
    {
        var panel = new Panel { Dock = DockStyle.Fill, Padding = new Padding(4) };
        var label = new Label { Dock = DockStyle.Top, Height = 20, Text = labelText, TextAlign = ContentAlignment.MiddleRight, ForeColor = Muted };
        control.Dock = DockStyle.Fill;
        panel.Controls.Add(control);
        panel.Controls.Add(label);
        layout.Controls.Add(panel, column, row);
        if (span > 1) layout.SetColumnSpan(panel, span);
    }

    private static void ConfigureCombo(ComboBox combo, int width)
    {
        combo.Width = width;
        combo.DropDownStyle = ComboBoxStyle.DropDownList;
        combo.Font = new Font("Segoe UI", 9.5F);
        combo.RightToLeft = RightToLeft.Yes;
    }

    private static void ConfigureGrid(DataGridView grid)
    {
        grid.BackgroundColor = Color.White;
        grid.BorderStyle = BorderStyle.None;
        grid.GridColor = Color.FromArgb(229, 235, 241);
        grid.AllowUserToAddRows = false;
        grid.AllowUserToDeleteRows = false;
        grid.ReadOnly = true;
        grid.RowHeadersVisible = false;
        grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        grid.MultiSelect = false;
        grid.RowTemplate.Height = 34;
        grid.EnableHeadersVisualStyles = false;
        grid.ColumnHeadersHeight = 38;
        grid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(232, 239, 246);
        grid.ColumnHeadersDefaultCellStyle.ForeColor = Ink;
        grid.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9F, FontStyle.Bold);
        grid.DefaultCellStyle.Font = new Font("Segoe UI", 9F);
        grid.DefaultCellStyle.SelectionBackColor = Color.FromArgb(217, 235, 251);
        grid.DefaultCellStyle.SelectionForeColor = Ink;
        grid.RightToLeft = RightToLeft.Yes;
    }

    private static void AddActionButton(FlowLayoutPanel parent, string text, Color color, Action action)
    {
        var button = MakeButton(text, color);
        button.Height = 42;
        button.Margin = new Padding(5);
        button.Click += (_, _) => action();
        parent.Controls.Add(button);
    }

    private static Button MakeButton(string text, Color color)
    {
        var button = new Button
        {
            Text = text,
            AutoSize = true,
            Height = 37,
            MinimumSize = new Size(88, 36),
            FlatStyle = FlatStyle.Flat,
            BackColor = color,
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 9F, FontStyle.Bold),
            Cursor = Cursors.Hand,
            Padding = new Padding(10, 2, 10, 2),
            Margin = new Padding(4)
        };
        button.FlatAppearance.BorderSize = 0;
        button.FlatAppearance.MouseOverBackColor = ControlPaint.Light(color, 0.12F);
        return button;
    }

    private void RefreshAppointmentClientPicker(string? selectedId)
    {
        _loadingAppointmentClient = true;
        try
        {
            _appointmentClient.DataSource = null;
            _appointmentClient.DisplayMember = nameof(ClientProfile.DisplayName);
            _appointmentClient.DataSource = _clients.OrderBy(x => x.DisplayName).ToList();
            _appointmentClient.SelectedIndex = -1;
            if (!string.IsNullOrWhiteSpace(selectedId))
            {
                for (int i = 0; i < _appointmentClient.Items.Count; i++)
                    if (_appointmentClient.Items[i] is ClientProfile item && item.Id == selectedId)
                    {
                        _appointmentClient.SelectedIndex = i;
                        break;
                    }
            }
        }
        finally { _loadingAppointmentClient = false; }
    }

    private void RefreshAppointmentGrid()
    {
        _appointmentGrid.Rows.Clear();
        foreach (AppointmentRecord item in _appointments.OrderByDescending(x => x.CreatedAt))
            _appointmentGrid.Rows.Add(item.Id, item.ClientName, item.Center,
                item.AppointmentDate.ToString("yyyy/MM/dd"), item.Status, item.Reference);
    }

    private void RefreshDashboard()
    {
        _dashboardClients.Text = _clients.Count.ToString("N0");
        _dashboardAppointments.Text = _appointments.Count.ToString("N0");
        _dashboardPending.Text = _appointments.Count(x => x.Status == "در انتظار نوبت").ToString("N0");
        _dashboardToday.Text = _appointments.Count(x => x.AppointmentDate.Date == DateTime.Today).ToString("N0");
        if (_pages.TryGetValue("reports", out Control? report))
        {
            Label? label = report.Controls.Find("reportSummary", true).OfType<Label>().FirstOrDefault();
            if (label is not null) label.Text = BuildReportSummary();
        }
    }

    private string BuildReportSummary()
    {
        int pending = _appointments.Count(x => x.Status == "در انتظار نوبت");
        int booked = _appointments.Count(x => x.Status == "نوبت دریافت شد");
        int done = _appointments.Count(x => x.Status == "انجام شد");
        return $"کل سوابق: {_appointments.Count}     |     در انتظار: {pending}     |     نوبت دریافت‌شده: {booked}     |     انجام‌شده: {done}";
    }

    private sealed class BrowserTabState
    {
        public int Index { get; set; }
        public string Title { get; set; } = "";
        public string Url { get; set; } = "about:blank";
        public Button? Button { get; set; }
        public WebView2? View { get; set; }
        public bool Initializing { get; set; }
        public bool Initialized { get; set; }
    }
}
