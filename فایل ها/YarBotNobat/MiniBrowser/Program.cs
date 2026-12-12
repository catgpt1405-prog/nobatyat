using System.Net;
using System.Net.Http.Headers;
using System.Text;
using System.Text.RegularExpressions;

namespace NobatMiniBrowser;

internal static class Program
{
    [STAThread]
    private static int Main(string[] args)
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

        if (args.Contains("--self-test", StringComparer.OrdinalIgnoreCase))
        {
            try
            {
                MiniBrowserSelfTests.Run();
                return 0;
            }
            catch (Exception ex)
            {
                string logPath = Path.Combine(Path.GetTempPath(), "NobatMiniBrowser-self-test.log");
                File.WriteAllText(logPath, ex.ToString(), Encoding.UTF8);
                return 1;
            }
        }

        ApplicationConfiguration.Initialize();
        Application.Run(new BrowserForm());
        return 0;
    }
}

internal sealed class BrowserForm : Form
{
    private const int MaximumResponseBytes = 5 * 1024 * 1024;

    private readonly TextBox addressBox = new()
    {
        Width = 560,
        Height = 32,
        Font = new Font("Segoe UI", 10),
        RightToLeft = RightToLeft.No,
        PlaceholderText = "https://example.com"
    };

    private readonly Button backButton = MakeButton("←");
    private readonly Button forwardButton = MakeButton("→");
    private readonly Button reloadButton = MakeButton("بازخوانی");
    private readonly Button goButton = MakeButton("برو");
    private readonly Label pageTitle = new()
    {
        Dock = DockStyle.Top,
        Height = 42,
        Font = new Font("Segoe UI", 15, FontStyle.Bold),
        ForeColor = Color.FromArgb(25, 45, 70),
        TextAlign = ContentAlignment.MiddleLeft,
        Padding = new Padding(10, 0, 10, 0)
    };
    private readonly FlowLayoutPanel pageContent = new()
    {
        Dock = DockStyle.Fill,
        AutoScroll = true,
        FlowDirection = FlowDirection.TopDown,
        WrapContents = false,
        BackColor = Color.White,
        Padding = new Padding(16)
    };
    private readonly Label statusLabel = new()
    {
        Dock = DockStyle.Bottom,
        Height = 26,
        Text = "آماده — نمایشگر آزمایشی HTML",
        TextAlign = ContentAlignment.MiddleLeft,
        Padding = new Padding(8, 0, 8, 0),
        ForeColor = Color.DimGray
    };

    private readonly HttpClient httpClient;
    private readonly List<Uri> history = [];
    private CancellationTokenSource? activeNavigation;
    private Uri? currentUri;
    private int historyIndex = -1;

    public BrowserForm()
    {
        Text = "Nobat Mini Browser 0.1 — مرورگر سبک آزمایشی";
        StartPosition = FormStartPosition.CenterScreen;
        MinimumSize = new Size(800, 560);
        Size = new Size(1120, 780);
        BackColor = Color.FromArgb(243, 246, 250);
        Font = new Font("Segoe UI", 9.5f);

        var handler = new HttpClientHandler
        {
            CookieContainer = new CookieContainer(),
            UseCookies = true,
            AllowAutoRedirect = true,
            AutomaticDecompression = DecompressionMethods.GZip | DecompressionMethods.Deflate | DecompressionMethods.Brotli
        };
        httpClient = new HttpClient(handler) { Timeout = TimeSpan.FromSeconds(25) };
        httpClient.DefaultRequestHeaders.UserAgent.ParseAdd("NobatMiniBrowser/0.1 (+native lightweight HTML viewer)");
        httpClient.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue("text/html"));
        httpClient.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue("text/plain", 0.8));

        var toolbar = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            Height = 48,
            Padding = new Padding(8),
            WrapContents = false,
            BackColor = Color.FromArgb(231, 237, 245)
        };
        toolbar.Controls.AddRange([backButton, forwardButton, reloadButton, addressBox, goButton]);

        var limitationBanner = new Label
        {
            Dock = DockStyle.Top,
            Height = 32,
            Padding = new Padding(10, 6, 10, 4),
            ForeColor = Color.FromArgb(120, 75, 20),
            BackColor = Color.FromArgb(255, 246, 224),
            Text = "نسخهٔ آزمایشی: JavaScript، CSS، تصاویر، فرم‌ها و CAPTCHA اجرا نمی‌شوند."
        };

        var body = new Panel { Dock = DockStyle.Fill, Padding = new Padding(12) };
        body.Controls.Add(pageContent);
        body.Controls.Add(pageTitle);

        Controls.Add(body);
        Controls.Add(statusLabel);
        Controls.Add(limitationBanner);
        Controls.Add(toolbar);

        backButton.Click += async (_, _) => await GoBackAsync();
        forwardButton.Click += async (_, _) => await GoForwardAsync();
        reloadButton.Click += async (_, _) =>
        {
            if (currentUri != null) await NavigateAsync(currentUri, addToHistory: false);
        };
        goButton.Click += async (_, _) => await NavigateFromAddressAsync();
        addressBox.KeyDown += async (_, e) =>
        {
            if (e.KeyCode != Keys.Enter) return;
            e.SuppressKeyPress = true;
            await NavigateFromAddressAsync();
        };
        pageContent.SizeChanged += (_, _) => ResizeRenderedBlocks();
        FormClosed += (_, _) =>
        {
            activeNavigation?.Cancel();
            activeNavigation?.Dispose();
            httpClient.Dispose();
        };

        ShowWelcomePage();
        UpdateNavigationButtons();
    }

    private static Button MakeButton(string text) => new()
    {
        Text = text,
        Width = 76,
        Height = 30,
        Margin = new Padding(3, 0, 3, 0),
        FlatStyle = FlatStyle.System,
        Cursor = Cursors.Hand
    };

    private async Task NavigateFromAddressAsync()
    {
        string input = addressBox.Text.Trim();
        if (input.Length == 0) return;

        if (!input.Contains("://", StringComparison.Ordinal))
            input = "https://" + input;

        if (!Uri.TryCreate(input, UriKind.Absolute, out Uri? uri) ||
            (uri.Scheme != Uri.UriSchemeHttp && uri.Scheme != Uri.UriSchemeHttps))
        {
            SetStatus("فقط نشانی‌های معتبر HTTP و HTTPS پذیرفته می‌شوند.");
            return;
        }

        await NavigateAsync(uri, addToHistory: true);
    }

    private async Task NavigateAsync(Uri uri, bool addToHistory)
    {
        if (uri.Scheme != Uri.UriSchemeHttp && uri.Scheme != Uri.UriSchemeHttps)
        {
            SetStatus("این نوع نشانی پشتیبانی نمی‌شود.");
            return;
        }

        if (addToHistory)
        {
            if (historyIndex >= 0 && historyIndex < history.Count - 1)
                history.RemoveRange(historyIndex + 1, history.Count - historyIndex - 1);

            if (historyIndex < 0 || history[historyIndex] != uri)
            {
                history.Add(uri);
                historyIndex = history.Count - 1;
            }
        }

        activeNavigation?.Cancel();
        activeNavigation?.Dispose();
        var navigationSource = new CancellationTokenSource();
        activeNavigation = navigationSource;
        CancellationToken token = navigationSource.Token;

        goButton.Enabled = false;
        reloadButton.Enabled = false;
        SetStatus("در حال دریافت صفحه…");
        addressBox.Text = uri.ToString();

        try
        {
            using HttpResponseMessage response = await httpClient.GetAsync(
                uri, HttpCompletionOption.ResponseHeadersRead, token);

            response.EnsureSuccessStatusCode();

            string? mediaType = response.Content.Headers.ContentType?.MediaType;
            if (!string.IsNullOrWhiteSpace(mediaType) &&
                !mediaType.Equals("text/html", StringComparison.OrdinalIgnoreCase) &&
                !mediaType.Equals("application/xhtml+xml", StringComparison.OrdinalIgnoreCase) &&
                !mediaType.Equals("text/plain", StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException($"نوع محتوای {mediaType} در مرورگر متنی پشتیبانی نمی‌شود.");

            long? declaredLength = response.Content.Headers.ContentLength;
            if (declaredLength > MaximumResponseBytes)
                throw new InvalidDataException("اندازه صفحه بیشتر از سقف ۵ مگابایت است.");

            await using Stream input = await response.Content.ReadAsStreamAsync(token);
            using var memory = new MemoryStream();
            byte[] buffer = new byte[32 * 1024];

            while (true)
            {
                int read = await input.ReadAsync(buffer, token);
                if (read == 0) break;

                if (memory.Length + read > MaximumResponseBytes)
                    throw new InvalidDataException("اندازه صفحه از سقف ۵ مگابایت عبور کرد.");

                await memory.WriteAsync(buffer.AsMemory(0, read), token);
            }

            token.ThrowIfCancellationRequested();
            Uri finalUri = response.RequestMessage?.RequestUri ?? uri;
            if (finalUri.Scheme is not ("http" or "https"))
                throw new InvalidDataException("تغییر مسیر به نشانی غیرمجاز متوقف شد.");

            byte[] responseBytes = memory.ToArray();
            string charset = response.Content.Headers.ContentType?.CharSet
                ?? MiniHtmlParser.ReadCharset(responseBytes)
                ?? "utf-8";
            string html = DecodeResponse(responseBytes, charset);
            IReadOnlyList<HtmlBlock> blocks = MiniHtmlParser.Parse(html);
            string title = MiniHtmlParser.ReadTitle(html);

            currentUri = finalUri;
            addressBox.Text = finalUri.ToString();
            pageTitle.Text = string.IsNullOrWhiteSpace(title) ? finalUri.Host : title;
            RenderBlocks(blocks);
            SetStatus($"HTTP {(int)response.StatusCode} {response.ReasonPhrase} — {finalUri.Host} — نمایش محدود HTML");
        }
        catch (OperationCanceledException) when (token.IsCancellationRequested)
        {
            // A newer navigation replaced this request; do not overwrite its status.
        }
        catch (HttpRequestException ex)
        {
            if (!token.IsCancellationRequested) ShowError("خطای شبکه یا پاسخ HTTP", ex.Message);
        }
        catch (InvalidDataException ex)
        {
            if (!token.IsCancellationRequested) ShowError("صفحه قابل نمایش نیست", ex.Message);
        }
        catch (Exception ex)
        {
            if (!token.IsCancellationRequested) ShowError("خطا در نمایش صفحه", ex.Message);
        }
        finally
        {
            if (ReferenceEquals(activeNavigation, navigationSource) && !IsDisposed && !Disposing)
            {
                goButton.Enabled = true;
                reloadButton.Enabled = true;
                UpdateNavigationButtons();
            }
        }
    }

    private static string DecodeResponse(byte[] bytes, string? charset)
    {
        if (!string.IsNullOrWhiteSpace(charset))
        {
            try
            {
                string normalized = charset.Trim().Trim('"', '\'');
                return Encoding.GetEncoding(normalized).GetString(bytes);
            }
            catch (ArgumentException) { }
            catch (NotSupportedException) { }
        }

        using var stream = new MemoryStream(bytes);
        using var reader = new StreamReader(stream, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
        return reader.ReadToEnd();
    }

    private async Task GoBackAsync()
    {
        if (historyIndex <= 0) return;
        historyIndex--;
        await NavigateAsync(history[historyIndex], addToHistory: false);
    }

    private async Task GoForwardAsync()
    {
        if (historyIndex >= history.Count - 1) return;
        historyIndex++;
        await NavigateAsync(history[historyIndex], addToHistory: false);
    }

    private void UpdateNavigationButtons()
    {
        backButton.Enabled = historyIndex > 0;
        forwardButton.Enabled = historyIndex >= 0 && historyIndex < history.Count - 1;
    }

    private void RenderBlocks(IReadOnlyList<HtmlBlock> blocks)
    {
        pageContent.SuspendLayout();
        pageContent.Controls.Clear();

        foreach (HtmlBlock block in blocks)
        {
            if (string.IsNullOrWhiteSpace(block.Text)) continue;

            if (!string.IsNullOrWhiteSpace(block.Href) &&
                Uri.TryCreate(currentUri, block.Href, out Uri? target) &&
                (target.Scheme == Uri.UriSchemeHttp || target.Scheme == Uri.UriSchemeHttps))
            {
                var link = new LinkLabel
                {
                    Text = block.Text,
                    AutoSize = true,
                    MaximumSize = new Size(Math.Max(320, pageContent.ClientSize.Width - 48), 0),
                    Font = new Font("Segoe UI", 10, FontStyle.Underline),
                    LinkColor = Color.FromArgb(31, 95, 180),
                    ActiveLinkColor = Color.DarkOrange,
                    Margin = new Padding(6, 5, 6, 7),
                    Tag = target
                };
                link.LinkClicked += async (_, _) =>
                {
                    if (link.Tag is Uri destination)
                        await NavigateAsync(destination, addToHistory: true);
                };
                pageContent.Controls.Add(link);
                continue;
            }

            float fontSize = block.Kind switch
            {
                "h1" => 20f,
                "h2" => 17f,
                "h3" => 14f,
                "pre" => 9f,
                _ => 10f
            };

            FontStyle style = block.Kind.StartsWith('h') ? FontStyle.Bold : FontStyle.Regular;
            var label = new Label
            {
                Text = block.Text,
                AutoSize = true,
                MaximumSize = new Size(Math.Max(320, pageContent.ClientSize.Width - 48), 0),
                Font = new Font("Segoe UI", fontSize, style),
                ForeColor = Color.FromArgb(35, 45, 60),
                BackColor = Color.White,
                Padding = new Padding(block.Kind.StartsWith('h') ? 4 : 2),
                Margin = new Padding(4, block.Kind.StartsWith('h') ? 10 : 4, 4, 5),
                UseMnemonic = false
            };
            pageContent.Controls.Add(label);
        }

        if (pageContent.Controls.Count == 0)
        {
            pageContent.Controls.Add(new Label
            {
                AutoSize = true,
                Text = "متن قابل نمایش در این صفحه پیدا نشد.",
                Font = new Font("Segoe UI", 11),
                Padding = new Padding(8)
            });
        }

        pageContent.ResumeLayout();
    }

    private void ResizeRenderedBlocks()
    {
        int width = Math.Max(320, pageContent.ClientSize.Width - 48);
        foreach (Control control in pageContent.Controls)
            control.MaximumSize = new Size(width, 0);
    }

    private void ShowWelcomePage()
    {
        pageTitle.Text = "Nobat Mini Browser";
        pageContent.Controls.Clear();
        pageContent.Controls.Add(new Label
        {
            AutoSize = true,
            MaximumSize = new Size(850, 0),
            Font = new Font("Segoe UI", 12),
            Text =
                "این یک نمونهٔ اولیهٔ مرورگر بومی و سبک است.\r\n\r\n" +
                "نشانی یک صفحه ساده را در نوار بالا وارد کنید. این برنامه درخواست HTTP/HTTPS را با شبکهٔ .NET ارسال می‌کند " +
                "و متن و پیوندهای اصلی HTML را با کنترل‌های بومی ویندوز نمایش می‌دهد.\r\n\r\n" +
                "محدودیت‌ها: JavaScript، CSS، DOM، تصویر، ویدئو، ورودی‌های فرم، دانلود و CAPTCHA پشتیبانی نمی‌شوند. " +
                "بنابراین هنوز جایگزین مرورگر موردنیاز برای فرم نوبت‌دهی نیست."
        });
    }

    private void ShowError(string heading, string detail)
    {
        pageTitle.Text = heading;
        pageContent.Controls.Clear();
        pageContent.Controls.Add(new Label
        {
            AutoSize = true,
            MaximumSize = new Size(850, 0),
            Font = new Font("Segoe UI", 10),
            ForeColor = Color.DarkRed,
            Text = detail
        });
        SetStatus(heading);
    }

    private void SetStatus(string message) => statusLabel.Text = message;
}


internal static class MiniBrowserSelfTests
{
    public static void Run()
    {
        const string html = """
            <!doctype html>
            <html>
              <head>
                <meta charset="windows-1256">
                <title>آزمایش مرورگر</title>
                <script>window.__activeScriptSentinel = 'MUST_NOT_RENDER';</script>
                <style>.secret { display:none }</style>
              </head>
              <body>
                <h1>سلام، مرورگر سبک</h1>
                <p>متن فارسی با نویسهٔ &amp; و پیوند
                  <a href="/appointment">فرم نوبت</a>
                </p>
              </body>
            </html>
            """;

        string title = MiniHtmlParser.ReadTitle(html);
        if (!string.Equals(title, "آزمایش مرورگر", StringComparison.Ordinal))
            throw new InvalidOperationException("Self-test failed: Persian title parsing.");

        IReadOnlyList<HtmlBlock> blocks = MiniHtmlParser.Parse(html);
        if (!blocks.Any(x => x.Kind == "h1" && x.Text.Contains("سلام", StringComparison.Ordinal)))
            throw new InvalidOperationException("Self-test failed: heading rendering.");

        if (!blocks.Any(x => x.Kind == "a" &&
                             x.Text == "فرم نوبت" &&
                             x.Href == "/appointment"))
            throw new InvalidOperationException("Self-test failed: relative link parsing.");

        if (blocks.Any(x => x.Text.Contains("MUST_NOT_RENDER", StringComparison.Ordinal) ||
                            x.Text.Contains(".secret", StringComparison.Ordinal)))
            throw new InvalidOperationException("Self-test failed: active or style content was exposed.");

        string? charset = MiniHtmlParser.ReadCharset(Encoding.ASCII.GetBytes(html));
        if (!string.Equals(charset, "windows-1256", StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException("Self-test failed: meta charset detection.");
    }
}

internal sealed record HtmlBlock(string Text, string Kind, string? Href = null);

internal static class MiniHtmlParser
{
    private static readonly Regex Tokens = new(@"<!--[\s\S]*?-->|<[^>]*>|[^<]+", RegexOptions.Compiled);
    private static readonly Regex TagName = new(@"^</?\s*([a-zA-Z0-9]+)", RegexOptions.Compiled);
    private static readonly Regex HrefAttribute = new(@"\bhref\s*=\s*(?:""([^""]*)""|'([^']*)'|([^\s>]+))", RegexOptions.IgnoreCase | RegexOptions.Compiled);
    private static readonly Regex TitlePattern = new(@"<title\b[^>]*>([\s\S]*?)</title>", RegexOptions.IgnoreCase | RegexOptions.Compiled);
    private static readonly Regex MetaCharsetPattern = new(@"<meta\b[^>]*charset\s*=\s*[""']?\s*([a-zA-Z0-9._:-]+)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
    private const int MaximumRenderedBlocks = 1500;
    private static readonly Regex StripTags = new(@"<[^>]+>", RegexOptions.Compiled);
    private static readonly HashSet<string> BlockTags = new(StringComparer.OrdinalIgnoreCase)
    {
        "address", "article", "blockquote", "div", "dl", "dt", "dd", "fieldset",
        "figcaption", "figure", "footer", "form", "h1", "h2", "h3", "h4", "h5",
        "h6", "header", "hr", "li", "main", "ol", "p", "pre", "section", "table",
        "tr", "td", "th", "ul"
    };

    public static string? ReadCharset(byte[] bytes)
    {
        int length = Math.Min(bytes.Length, 8192);
        string header = Encoding.ASCII.GetString(bytes, 0, length);
        Match match = MetaCharsetPattern.Match(header);
        return match.Success ? match.Groups[1].Value : null;
    }

    public static string ReadTitle(string html)
    {
        Match match = TitlePattern.Match(html);
        if (!match.Success) return "";
        return CleanText(StripTags.Replace(match.Groups[1].Value, " "));
    }

    public static IReadOnlyList<HtmlBlock> Parse(string html)
    {
        // Strip entire non-visible/active subtrees before tokenization. This is
        // intentionally conservative: the mini-browser displays static text only.
        html = Regex.Replace(
            html,
            @"<(head|script|style|noscript|svg|iframe|template)\b[^>]*>[\s\S]*?</\1\s*>",
            string.Empty,
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        var result = new List<HtmlBlock>();
        var text = new StringBuilder();
        var linkText = new StringBuilder();
        string kind = "p";
        string? linkHref = null;
        string? skipTag = null;
        bool inLink = false;

        void FlushText()
        {
            string value = CleanText(text.ToString());
            if (value.Length > 0) result.Add(new HtmlBlock(value, kind));
            text.Clear();
        }

        void FlushLink()
        {
            string value = CleanText(linkText.ToString());
            if (value.Length > 0) result.Add(new HtmlBlock(value, "a", linkHref));
            linkText.Clear();
            linkHref = null;
            inLink = false;
        }

        foreach (Match tokenMatch in Tokens.Matches(html))
        {
            if (result.Count >= MaximumRenderedBlocks) break;
            string token = tokenMatch.Value;
            if (token.StartsWith("<!--", StringComparison.Ordinal)) continue;

            if (token.StartsWith('<'))
            {
                Match tagMatch = TagName.Match(token);
                if (!tagMatch.Success) continue;

                string name = tagMatch.Groups[1].Value.ToLowerInvariant();
                bool closing = token.StartsWith("</", StringComparison.Ordinal);

                if (skipTag != null)
                {
                    if (closing && name == skipTag) skipTag = null;
                    continue;
                }

                if (!closing && name is "head" or "script" or "style" or "noscript" or "svg" or "iframe" or "template")
                {
                    if (inLink) linkText.Clear(); else text.Clear();
                    skipTag = name;
                    continue;
                }

                if (closing && name == "a" && inLink)
                {
                    FlushLink();
                    continue;
                }

                if (!closing && name == "a")
                {
                    if (!inLink) FlushText();
                    Match href = HrefAttribute.Match(token);
                    linkHref = href.Success
                        ? WebUtility.HtmlDecode(href.Groups[1].Success ? href.Groups[1].Value :
                            href.Groups[2].Success ? href.Groups[2].Value : href.Groups[3].Value)
                        : null;
                    inLink = true;
                    continue;
                }

                if (name == "br" && !closing)
                {
                    (inLink ? linkText : text).Append('\n');
                    continue;
                }

                if (!closing && name == "li")
                    (inLink ? linkText : text).Append("• ");

                if (BlockTags.Contains(name))
                {
                    if (inLink) FlushLink(); else FlushText();
                    if (!closing && name.StartsWith('h')) kind = name;
                    else if (!closing && name == "pre") kind = "pre";
                    else if (!closing && name == "li") kind = "li";
                    else if (closing) kind = "p";
                }

                continue;
            }

            string decoded = WebUtility.HtmlDecode(token);
            if (inLink) linkText.Append(decoded);
            else text.Append(decoded);
        }

        if (inLink) FlushLink();
        FlushText();

        return result;
    }

    private static string CleanText(string value)
    {
        string decoded = WebUtility.HtmlDecode(value)
            .Replace('\u00A0', ' ')
            .Replace("\r", "")
            .Trim();

        decoded = Regex.Replace(decoded, @"[ \t\f\v]+", " ");
        decoded = Regex.Replace(decoded, @" *\n *", "\n");
        decoded = Regex.Replace(decoded, @"\n{3,}", "\n\n");
        return decoded.Trim();
    }
}
