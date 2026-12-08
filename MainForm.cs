using System.Diagnostics;
using System.Drawing;
using System.Text.Json;
using Microsoft.Web.WebView2.WinForms;

namespace NetYarMohajer;

public sealed class MainForm : Form
{
    private const string OfficialUrl = "https://ivsf.gsia.gov.af/appointment_form";
    private readonly string _profilePath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "NetYarMohajer", "clients.dat");

    private readonly Dictionary<string, Control> _inputs = new(StringComparer.Ordinal);
    private readonly List<ClientProfile> _profiles = new();
    private readonly ComboBox _clientSelector = new();
    private readonly WebView2 _browser = new();
    private readonly Label _statusLabel = new();
    private readonly Label _browserStatusLabel = new();
    private readonly Panel _captchaNoticePanel = new();
    private readonly Label _captchaNoticeLabel = new();
    private TableLayoutPanel? _browserLayout;
    private bool _loadingProfiles;
    private bool _captchaNoticeDismissed;
    private string? _selectedProfileId;

    private static readonly Color Navy = Color.FromArgb(17, 43, 67);
    private static readonly Color Blue = Color.FromArgb(30, 111, 168);
    private static readonly Color Canvas = Color.FromArgb(244, 247, 250);
    private static readonly Color Ink = Color.FromArgb(34, 48, 62);

    public MainForm()
    {
        Text = "نت‌یار مهاجر | مدیریت نوبت تثبیت هویت ویژه";
        StartPosition = FormStartPosition.CenterScreen;
        Size = new Size(1580, 950);
        MinimumSize = new Size(1120, 720);
        WindowState = FormWindowState.Maximized;
        BackColor = Canvas;
        ForeColor = Ink;
        Font = new Font("Segoe UI", 9.5F, FontStyle.Regular);
        RightToLeft = RightToLeft.Yes;

        BuildLayout();
        LoadProfiles();
        Shown += async (_, _) => await InitializeBrowserAsync();
    }

    private void BuildLayout()
    {
        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            BackColor = Canvas,
            Margin = Padding.Empty,
            Padding = Padding.Empty
        };
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 78));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 29));
        Controls.Add(root);

        root.Controls.Add(BuildHeader(), 0, 0);

        var split = new SplitContainer
        {
            Dock = DockStyle.Fill,
            Size = new Size(1480, 800),
            Orientation = Orientation.Vertical,
            BorderStyle = BorderStyle.FixedSingle,
            Panel1MinSize = 440,
            Panel2MinSize = 480,
            BackColor = Canvas,
            SplitterWidth = 6
        };
        split.Panel1.Controls.Add(BuildClientPane());
        split.Panel2.Controls.Add(BuildBrowserPane());
        root.Controls.Add(split, 0, 1);
        Shown += (_, _) =>
        {
            if (split.Width > 1050)
                split.SplitterDistance = Math.Min(700, split.Width - split.Panel2MinSize - split.SplitterWidth);
        };

        _statusLabel.Dock = DockStyle.Fill;
        _statusLabel.TextAlign = ContentAlignment.MiddleRight;
        _statusLabel.Padding = new Padding(12, 0, 12, 0);
        _statusLabel.BackColor = Color.FromArgb(230, 237, 243);
        _statusLabel.ForeColor = Color.FromArgb(76, 91, 106);
        _statusLabel.Text = "آماده | اطلاعات پرونده‌ها روی همین ویندوز رمزگذاری می‌شود.";
        root.Controls.Add(_statusLabel, 0, 2);
    }

    private Control BuildHeader()
    {
        var header = new Panel { Dock = DockStyle.Fill, BackColor = Navy, Padding = new Padding(18, 8, 18, 8) };
        var mark = new Label
        {
            Text = "NY",
            Width = 52,
            Dock = DockStyle.Right,
            TextAlign = ContentAlignment.MiddleCenter,
            Font = new Font("Segoe UI", 17, FontStyle.Bold),
            ForeColor = Color.White,
            BackColor = Blue
        };
        var title = new Label
        {
            Dock = DockStyle.Right,
            AutoSize = false,
            Width = 490,
            Text = "NET YAR MOHAJER\nسامانه مدیریت پرونده و نوبت تثبیت هویت ویژه",
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 12, FontStyle.Bold)
        };
        var note = new Label
        {
            Dock = DockStyle.Fill,
            Text = "نسخه کمکی اپراتور | آماده‌سازی اطلاعات، پرکردن فرم و ثبت دستی نهایی",
            TextAlign = ContentAlignment.MiddleLeft,
            ForeColor = Color.FromArgb(206, 222, 235),
            Font = new Font("Segoe UI", 9.5F)
        };
        header.Controls.Add(note);
        header.Controls.Add(title);
        header.Controls.Add(mark);
        return header;
    }

    private Control BuildClientPane()
    {
        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 2,
            BackColor = Canvas,
            Padding = new Padding(9)
        };
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 82));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        layout.Controls.Add(BuildProfileToolbar(), 0, 0);

        var tabs = new TabControl { Dock = DockStyle.Fill, Font = new Font("Segoe UI", 9.5F), RightToLeft = RightToLeft.Yes };
        tabs.TabPages.Add(BuildInputTab("مشخصات فردی", new (string, string, bool, string)[]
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
        tabs.TabPages.Add(BuildInputTab("سکونت و فامیل", new (string, string, bool, string)[]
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
        tabs.TabPages.Add(BuildInputTab("تماس و ثبت‌نام", new (string, string, bool, string)[]
        {
            ("phone_number", "شماره تماس", false, ""),
            ("email_address", "ایمیل (اختیاری)", false, ""),
            ("post_address", "آدرس پوستی", true, "آدرس کامل"),
            ("team", "محل ثبت‌نام", false, "choice:team"),
            ("team_detail_label", "نوع سند خارجی", false, "choice:document"),
            ("foreign_document_number", "شماره سند خارجی", false, "")
        }));
        layout.Controls.Add(tabs, 0, 1);
        return layout;
    }

    private Control BuildProfileToolbar()
    {
        var outer = new Panel { Dock = DockStyle.Fill, BackColor = Color.White, Padding = new Padding(8), Margin = new Padding(0, 0, 0, 7) };
        var flow = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.RightToLeft,
            WrapContents = true,
            BackColor = Color.White,
            Padding = new Padding(0),
            Margin = Padding.Empty
        };

        var caption = new Label { Text = "پرونده مشتری", AutoSize = true, Padding = new Padding(0, 11, 0, 0), ForeColor = Ink, Font = new Font("Segoe UI", 9.5F, FontStyle.Bold) };
        _clientSelector.Width = 190;
        _clientSelector.DropDownStyle = ComboBoxStyle.DropDownList;
        _clientSelector.Font = new Font("Segoe UI", 9.5F);
        _clientSelector.Margin = new Padding(7, 4, 7, 4);
        _clientSelector.SelectedIndexChanged += ClientSelectionChanged;

        var newButton = MakeButton("پرونده جدید", Color.FromArgb(91, 105, 118));
        var saveButton = MakeButton("ذخیره", Blue);
        var deleteButton = MakeButton("حذف", Color.FromArgb(174, 66, 66));
        newButton.Click += (_, _) => CreateNewProfile();
        saveButton.Click += (_, _) => SaveProfile();
        deleteButton.Click += (_, _) => DeleteProfile();

        flow.Controls.Add(caption);
        flow.Controls.Add(_clientSelector);
        flow.Controls.Add(newButton);
        flow.Controls.Add(saveButton);
        flow.Controls.Add(deleteButton);
        outer.Controls.Add(flow);
        return outer;
    }

    private TabPage BuildInputTab(string title, IEnumerable<(string Key, string Label, bool Multiline, string Hint)> definitions)
    {
        var tab = new TabPage(title) { BackColor = Canvas, Padding = new Padding(7) };
        var scroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = Canvas };
        var flow = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            FlowDirection = FlowDirection.RightToLeft,
            WrapContents = true,
            BackColor = Canvas,
            Padding = new Padding(4),
            Margin = Padding.Empty
        };

        foreach (var item in definitions)
        {
            if (item.Hint.StartsWith("choice:", StringComparison.Ordinal))
                AddChoiceField(flow, item.Key, item.Label, item.Hint[7..]);
            else
                AddTextField(flow, item.Key, item.Label, item.Multiline, item.Hint);
        }
        scroll.Controls.Add(flow);
        tab.Controls.Add(scroll);
        return tab;
    }

    private void AddTextField(FlowLayoutPanel parent, string key, string labelText, bool multiline, string hint)
    {
        var card = new Panel
        {
            Width = 260,
            Height = multiline ? 132 : 83,
            BackColor = Color.White,
            Margin = new Padding(6),
            Padding = new Padding(8)
        };
        var label = new Label
        {
            Text = labelText,
            Dock = DockStyle.Top,
            Height = 25,
            TextAlign = ContentAlignment.MiddleRight,
            ForeColor = Ink,
            Font = new Font("Segoe UI", 9F, FontStyle.Bold)
        };
        var text = new TextBox
        {
            Dock = DockStyle.Top,
            Height = multiline ? 76 : 32,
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
        _inputs[key] = text;
    }

    private void AddChoiceField(FlowLayoutPanel parent, string key, string labelText, string choiceKind)
    {
        var card = new Panel { Width = 260, Height = 83, BackColor = Color.White, Margin = new Padding(6), Padding = new Padding(8) };
        var label = new Label
        {
            Text = labelText,
            Dock = DockStyle.Top,
            Height = 25,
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
            Height = 32
        };

        foreach (ChoiceItem option in GetChoices(choiceKind)) combo.Items.Add(option);
        if (combo.Items.Count > 0) combo.SelectedIndex = 0;
        card.Controls.Add(combo);
        card.Controls.Add(label);
        parent.Controls.Add(card);
        _inputs[key] = combo;
    }

    private static IEnumerable<ChoiceItem> GetChoices(string kind) => kind switch
    {
        "gender" => new[]
        {
            new ChoiceItem("انتخاب جنسیت", ""),
            new ChoiceItem("مرد", "Male"),
            new ChoiceItem("زن", "Female")
        },
        "occupation" => new[]
        {
            new ChoiceItem("انتخاب وظیفه", ""),
            new ChoiceItem("شغل آزاد", "self-employed"),
            new ChoiceItem("کارگر ماهر", "skilledworker"),
            new ChoiceItem("بیکار", "Unemployed"),
            new ChoiceItem("دیگر", "other")
        },
        "marital" => new[]
        {
            new ChoiceItem("انتخاب حالت مدنی", ""),
            new ChoiceItem("متأهل", "Married"),
            new ChoiceItem("مجرد", "Unmarried")
        },
        "team" => new[]
        {
            new ChoiceItem("انتخاب محل ثبت‌نام", ""),
            new ChoiceItem("زاهدان", "team2"),
            new ChoiceItem("مشهد", "team3")
        },
        "document" => new[]
        {
            new ChoiceItem("انتخاب نوع سند", ""),
            new ChoiceItem("پاسپورت خانوار (دارای نوبت کفالت)", "پاسپورت خانوار (دارای نوبت کفالت)"),
            new ChoiceItem("کارت آمایش", "کارت آمایش"),
            new ChoiceItem("برگه سرشماری", "برگه سرشماری"),
            new ChoiceItem("پاسپورت اقامت", "پاسپورت اقامت")
        },
        _ => new[] { new ChoiceItem("انتخاب", "") }
    };

    private Control BuildBrowserPane()
    {
        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            BackColor = Color.White,
            Padding = new Padding(8)
        };
        _browserLayout = layout;
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 52));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 0));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        var toolbar = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.RightToLeft,
            WrapContents = true,
            BackColor = Color.White,
            Padding = new Padding(0, 3, 0, 0)
        };
        var reload = MakeButton("بارگذاری سامانه", Blue);
        var external = MakeButton("بازکردن در مرورگر", Color.FromArgb(91, 105, 118));
        var fill = MakeButton("پرکردن فرم با اطلاعات مشتری", Color.FromArgb(25, 135, 84));
        _browserStatusLabel.AutoSize = true;
        _browserStatusLabel.Padding = new Padding(8, 9, 0, 0);
        _browserStatusLabel.Text = "در حال آماده‌سازی مرورگر…";
        _browserStatusLabel.ForeColor = Color.FromArgb(76, 91, 106);

        reload.Click += (_, _) => NavigateToOfficialSite();
        external.Click += (_, _) => OpenExternalBrowser();
        fill.Click += async (_, _) => await FillOfficialFormAsync();
        toolbar.Controls.Add(reload);
        toolbar.Controls.Add(external);
        toolbar.Controls.Add(fill);
        toolbar.Controls.Add(_browserStatusLabel);

        _browser.Dock = DockStyle.Fill;
        _browser.Margin = Padding.Empty;
        _browser.DefaultBackgroundColor = Color.White;

        _captchaNoticePanel.Dock = DockStyle.Fill;
        _captchaNoticePanel.BackColor = Color.FromArgb(255, 245, 214);
        _captchaNoticePanel.Padding = new Padding(10, 5, 10, 5);
        _captchaNoticePanel.Visible = false;
        var noticeFlow = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.RightToLeft,
            WrapContents = false,
            BackColor = Color.Transparent,
            Padding = Padding.Empty,
            Margin = Padding.Empty
        };
        _captchaNoticeLabel.AutoSize = false;
        _captchaNoticeLabel.Width = 620;
        _captchaNoticeLabel.Height = 44;
        _captchaNoticeLabel.TextAlign = ContentAlignment.MiddleRight;
        _captchaNoticeLabel.ForeColor = Color.FromArgb(105, 69, 0);
        _captchaNoticeLabel.Font = new Font("Segoe UI", 9F, FontStyle.Bold);
        var dismissNotice = MakeButton("فهمیدم", Color.FromArgb(130, 94, 31));
        dismissNotice.Click += (_, _) =>
        {
            _captchaNoticeDismissed = true;
            _captchaNoticePanel.Visible = false;
            if (_browserLayout is not null) _browserLayout.RowStyles[1].Height = 0;
        };
        noticeFlow.Controls.Add(_captchaNoticeLabel);
        noticeFlow.Controls.Add(dismissNotice);
        _captchaNoticePanel.Controls.Add(noticeFlow);

        layout.Controls.Add(toolbar, 0, 0);
        layout.Controls.Add(_captchaNoticePanel, 0, 1);
        layout.Controls.Add(_browser, 0, 2);
        return layout;
    }

    private static Button MakeButton(string text, Color color)
    {
        return new Button
        {
            Text = text,
            AutoSize = true,
            Height = 36,
            MinimumSize = new Size(82, 36),
            FlatStyle = FlatStyle.Flat,
            BackColor = color,
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 9F, FontStyle.Bold),
            Cursor = Cursors.Hand,
            Padding = new Padding(10, 2, 10, 2),
            Margin = new Padding(4)
        };
    }

    private void LoadProfiles()
    {
        try
        {
            _profiles.AddRange(ProfileStore.Load(_profilePath));
            RefreshProfileSelector(null);
            SetStatus($"{_profiles.Count} پرونده ذخیره‌شده | ذخیره‌سازی محلی رمزگذاری‌شده است.");
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.Message, "خطا در خواندن پرونده‌ها", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            SetStatus("پرونده‌های قبلی خوانده نشدند.");
        }
    }

    private void RefreshProfileSelector(string? selectId)
    {
        _loadingProfiles = true;
        try
        {
            _clientSelector.DataSource = null;
            _clientSelector.DisplayMember = nameof(ClientProfile.DisplayName);
            _clientSelector.DataSource = _profiles.OrderBy(p => p.DisplayName).ToList();
            _clientSelector.SelectedIndex = -1;
            if (!string.IsNullOrWhiteSpace(selectId))
            {
                for (int i = 0; i < _clientSelector.Items.Count; i++)
                {
                    if (_clientSelector.Items[i] is ClientProfile profile && profile.Id == selectId)
                    {
                        _clientSelector.SelectedIndex = i;
                        break;
                    }
                }
            }
        }
        finally { _loadingProfiles = false; }
    }

    private void ClientSelectionChanged(object? sender, EventArgs e)
    {
        if (_loadingProfiles) return;
        if (_clientSelector.SelectedItem is not ClientProfile profile) return;

        _selectedProfileId = profile.Id;
        ClearInputControls();
        foreach (var pair in profile.Fields)
        {
            if (!_inputs.TryGetValue(pair.Key, out Control? control)) continue;
            SetControlValue(control, pair.Value);
        }
        SetStatus($"پرونده «{profile.DisplayName}» بارگذاری شد.");
    }

    private void CreateNewProfile()
    {
        _selectedProfileId = null;
        _loadingProfiles = true;
        _clientSelector.SelectedIndex = -1;
        _loadingProfiles = false;
        ClearInputControls();
        SetStatus("پرونده جدید؛ اطلاعات را وارد و ذخیره کنید.");
    }

    private void SaveProfile()
    {
        Dictionary<string, string> fields = CollectFields();
        string name = fields.GetValueOrDefault("name", "").Trim();
        string surname = fields.GetValueOrDefault("surname", "").Trim();
        if (string.IsNullOrWhiteSpace(name))
        {
            MessageBox.Show(this, "لطفاً حداقل نام متقاضی را وارد کنید.", "اطلاعات ناقص", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        ClientProfile? profile = _profiles.FirstOrDefault(p => p.Id == _selectedProfileId);
        if (profile is null)
        {
            profile = new ClientProfile();
            _profiles.Add(profile);
        }
        profile.Fields = fields;
        profile.DisplayName = (name + " " + surname).Trim();

        try
        {
            ProfileStore.Save(_profilePath, _profiles);
            _selectedProfileId = profile.Id;
            RefreshProfileSelector(profile.Id);
            SetStatus($"پرونده «{profile.DisplayName}» با رمزگذاری ذخیره شد.");
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "ذخیره‌سازی انجام نشد: " + ex.Message, "خطا", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void DeleteProfile()
    {
        ClientProfile? profile = _profiles.FirstOrDefault(p => p.Id == _selectedProfileId);
        if (profile is null)
        {
            MessageBox.Show(this, "ابتدا یک پرونده را انتخاب کنید.", "حذف پرونده", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (MessageBox.Show(this, $"پرونده «{profile.DisplayName}» حذف شود؟", "تأیید حذف", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
            return;

        _profiles.Remove(profile);
        try
        {
            ProfileStore.Save(_profilePath, _profiles);
            CreateNewProfile();
            RefreshProfileSelector(null);
            SetStatus("پرونده حذف شد.");
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "حذف ذخیره نشد: " + ex.Message, "خطا", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private Dictionary<string, string> CollectFields()
    {
        var result = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var pair in _inputs)
        {
            string value = pair.Value switch
            {
                TextBox text => text.Text.Trim(),
                ComboBox combo when combo.SelectedItem is ChoiceItem option => option.Value,
                ComboBox combo => combo.Text,
                _ => ""
            };
            result[pair.Key] = value;
        }
        return result;
    }

    private static void SetControlValue(Control control, string value)
    {
        if (control is TextBox text)
        {
            text.Text = value;
            return;
        }
        if (control is ComboBox combo)
        {
            for (int i = 0; i < combo.Items.Count; i++)
            {
                if (combo.Items[i] is ChoiceItem item && item.Value == value)
                {
                    combo.SelectedIndex = i;
                    return;
                }
            }
            combo.SelectedIndex = 0;
        }
    }

    private void ClearInputControls()
    {
        foreach (Control control in _inputs.Values)
        {
            if (control is TextBox text) text.Clear();
            else if (control is ComboBox combo && combo.Items.Count > 0) combo.SelectedIndex = 0;
        }
    }

    private async Task InitializeBrowserAsync()
    {
        try
        {
            await _browser.EnsureCoreWebView2Async();
            _browser.CoreWebView2.Settings.AreDefaultContextMenusEnabled = true;
            _browser.CoreWebView2.Settings.IsZoomControlEnabled = true;
            _browser.CoreWebView2.Settings.AreDevToolsEnabled = false;
            _browser.CoreWebView2.WebMessageReceived += Browser_WebMessageReceived;
            await _browser.CoreWebView2.AddScriptToExecuteOnDocumentCreatedAsync(CaptchaPresenceMonitorScript);
            _browser.NavigationCompleted += (_, e) =>
            {
                _browserStatusLabel.Text = e.IsSuccess ? "سامانه بارگذاری شد" : "بارگذاری کامل نشد";
                SetStatus(e.IsSuccess ? "صفحه رسمی سامانه آماده است." : "اتصال به سامانه موفق نبود؛ اتصال اینترنت یا وضعیت سایت را بررسی کنید.");
            };
            _browser.Source = new Uri(OfficialUrl);
        }
        catch (Exception ex)
        {
            _browserStatusLabel.Text = "مرورگر داخلی آماده نشد";
            MessageBox.Show(this,
                "مرورگر داخلی اجرا نشد. Microsoft Edge WebView2 Runtime را نصب یا به‌روزرسانی کنید.\n\n" + ex.Message,
                "نیاز به WebView2 Runtime", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private void NavigateToOfficialSite()
    {
        if (_browser.CoreWebView2 is null)
        {
            _browser.Source = new Uri(OfficialUrl);
            return;
        }
        _browser.CoreWebView2.Navigate(OfficialUrl);
    }

    private static void OpenExternalBrowser()
    {
        Process.Start(new ProcessStartInfo(OfficialUrl) { UseShellExecute = true });
    }

    private async Task FillOfficialFormAsync()
    {
        if (_browser.CoreWebView2 is null)
        {
            MessageBox.Show(this, "مرورگر داخلی هنوز آماده نیست.", "سامانه", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (_browser.Source is null || !string.Equals(_browser.Source.Host, "ivsf.gsia.gov.af", StringComparison.OrdinalIgnoreCase))
        {
            MessageBox.Show(this, "برای امنیت، پرکردن خودکار فقط روی دامنه رسمی ivsf.gsia.gov.af فعال است.", "دامنه غیرمجاز", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        Dictionary<string, string> fields = CollectFields();
        if (string.IsNullOrWhiteSpace(fields.GetValueOrDefault("name")) ||
            string.IsNullOrWhiteSpace(fields.GetValueOrDefault("surname")))
        {
            MessageBox.Show(this, "ابتدا پرونده مشتری را انتخاب کنید یا نام و تخلص را وارد کنید.", "پرونده مشتری", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        string json = JsonSerializer.Serialize(fields);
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

              // Select the registration location first so the site's dependent document list appears.
              setField('team', f['team']);

              for (const [key, value] of Object.entries(f)) {
                if (key === 'team' || key === 'team_detail_label') continue;
                setField(key, value);
              }

              const detailLabel = f['team_detail_label'];
              const detailName = f['team'] === 'team2' ? 'team2_detail' : (f['team'] === 'team3' ? 'team3_detail' : '');
              if (detailLabel && detailName) {
                const detailSelect = document.querySelector('[name="' + detailName + '"]');
                if (detailSelect) {
                  const match = Array.from(detailSelect.options).find(o => o.textContent.trim() === detailLabel.trim());
                  if (match) {
                    detailSelect.value = match.value;
                    detailSelect.dispatchEvent(new Event('input', { bubbles: true }));
                    detailSelect.dispatchEvent(new Event('change', { bubbles: true }));
                    filled.push(detailName);
                  } else {
                    skipped.push(detailName + ': ' + detailLabel);
                  }
                } else {
                  skipped.push(detailName);
                }
              }
              return { filled, skipped };
            })();
            """;

        try
        {
            string result = await _browser.ExecuteScriptAsync(script);
            int filledCount = 0;
            int skippedCount = 0;
            try
            {
                using JsonDocument document = JsonDocument.Parse(result);
                JsonElement root = document.RootElement;
                if (root.TryGetProperty("filled", out JsonElement filled)) filledCount = filled.GetArrayLength();
                if (root.TryGetProperty("skipped", out JsonElement skipped)) skippedCount = skipped.GetArrayLength();
            }
            catch (JsonException) { }

            MessageBox.Show(this,
                $"تعداد فیلدهای پرشده: {filledCount}\nفیلدهای پیدا‌نشده یا ناسازگار: {skippedCount}\n\nاکنون اطلاعات را در سایت بازبینی کنید، فایل تذکره را از قسمت بارگذاری خود سایت انتخاب کنید و تأییدهای امنیتی را شخصاً انجام دهید. برنامه فرم را ارسال نمی‌کند.",
                "آماده‌سازی فرم", MessageBoxButtons.OK, MessageBoxIcon.Information);
            SetStatus($"فرم برای مشتری آماده شد؛ {filledCount} فیلد پر شد. ارسال نهایی با اپراتور است.");
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "پرکردن فرم انجام نشد: " + ex.Message, "خطا", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }


    // This monitor only detects whether the official page has rendered a CAPTCHA widget.
    // It does not read tokens, interact with the widget, click it, or attempt to solve it.
    private const string CaptchaPresenceMonitorScript = """
        (() => {
          if (location.hostname.toLowerCase() !== 'ivsf.gsia.gov.af') return;
          let lastState = '';
          const inspect = () => {
            const google = !!document.querySelector('iframe[src*="recaptcha"], .g-recaptcha iframe');
            const cloudflare = !!document.querySelector('iframe[src*="challenges.cloudflare.com"], iframe[src*="turnstile"], .cf-turnstile iframe');
            const state = JSON.stringify({ type: 'captcha-presence', google, cloudflare });
            if (state !== lastState) {
              lastState = state;
              if (window.chrome && chrome.webview) chrome.webview.postMessage(state);
            }
          };
          const start = () => {
            inspect();
            if (document.documentElement) {
              const observer = new MutationObserver(inspect);
              observer.observe(document.documentElement, { childList: true, subtree: true, attributes: true, attributeFilter: ['src', 'class'] });
            }
          };
          if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start, { once: true });
          else start();
        })();
        """;

    private void Browser_WebMessageReceived(object? sender, Microsoft.Web.WebView2.Core.CoreWebView2WebMessageReceivedEventArgs e)
    {
        if (!string.Equals(_browser.Source?.Host, "ivsf.gsia.gov.af", StringComparison.OrdinalIgnoreCase)) return;
        try
        {
            using JsonDocument document = JsonDocument.Parse(e.TryGetWebMessageAsString());
            JsonElement root = document.RootElement;
            if (!root.TryGetProperty("type", out JsonElement type) || type.GetString() != "captcha-presence") return;
            bool google = root.TryGetProperty("google", out JsonElement g) && g.GetBoolean();
            bool cloudflare = root.TryGetProperty("cloudflare", out JsonElement c) && c.GetBoolean();
            UpdateCaptchaNotice(google, cloudflare);
        }
        catch (JsonException)
        {
            // Ignore unrelated or malformed page messages.
        }
    }

    private void UpdateCaptchaNotice(bool google, bool cloudflare)
    {
        bool visible = google || cloudflare;
        if (!visible)
        {
            _captchaNoticeDismissed = false;
            _captchaNoticePanel.Visible = false;
            if (_browserLayout is not null) _browserLayout.RowStyles[1].Height = 0;
            return;
        }

        if (_captchaNoticeDismissed) return;

        var widgets = new List<string>();
        if (google) widgets.Add("Google reCAPTCHA");
        if (cloudflare) widgets.Add("Cloudflare Turnstile");
        _captchaNoticeLabel.Text = $"تأیید امنیتی ظاهر شد ({string.Join(" + ", widgets)}). لطفاً شخصاً آن را در صفحه تکمیل کنید؛ برنامه در CAPTCHA هیچ کلیک یا مداخله‌ای انجام نمی‌دهد.";
        _captchaNoticePanel.Visible = true;
        if (_browserLayout is not null) _browserLayout.RowStyles[1].Height = 62;
        SetStatus("تأیید امنیتی سامانه نیازمند اقدام دستی اپراتور است.");
    }

    private void SetStatus(string text) => _statusLabel.Text = text;
}
