using System.Xml;
using System.Xml.Linq;
using System.IO.Compression;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.Media;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using Microsoft.Win32;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace YarBotNobat;

internal static class Program
{
    [STAThread]
    private static void Main(string[] args)
    {
        ApplicationConfiguration.Initialize();
        bool startHidden = args.Any(x => x.Equals("--background", StringComparison.OrdinalIgnoreCase));
        Application.Run(new MainForm(startHidden));
    }
}

internal static class AppTheme
{
    public static readonly Color Background = Color.FromArgb(244, 247, 252);
    public static readonly Color Surface = Color.White;
    public static readonly Color Sidebar = Color.FromArgb(15, 23, 42);
    public static readonly Color SidebarMuted = Color.FromArgb(148, 163, 184);
    public static readonly Color Primary = Color.FromArgb(37, 99, 235);
    public static readonly Color PrimarySoft = Color.FromArgb(232, 240, 255);
    public static readonly Color Text = Color.FromArgb(26, 39, 61);
    public static readonly Color Muted = Color.FromArgb(105, 119, 142);
    public static readonly Color Border = Color.FromArgb(226, 232, 240);
    public static readonly Color SurfaceAlt = Color.FromArgb(248, 250, 253);
    public static readonly Color PrimaryDark = Color.FromArgb(29, 78, 216);
    public static readonly Color Green = Color.FromArgb(16, 145, 98);
    public static readonly Color GreenSoft = Color.FromArgb(232, 248, 240);
    public static readonly Color AmberSoft = Color.FromArgb(255, 247, 230);
    public static readonly Color RedSoft = Color.FromArgb(255, 239, 239);
    public static readonly Color Purple = Color.FromArgb(124, 92, 219);
    public static readonly Color Amber = Color.FromArgb(202, 132, 31);
    public static readonly Color Red = Color.FromArgb(204, 73, 73);
    public static readonly Font Body = new("Segoe UI", 9.5f);
    public static readonly Font Small = new("Segoe UI", 8.5f);
    public static readonly Font Heading = new("Segoe UI", 17f, FontStyle.Bold);
}

internal sealed class ApplicantProfile
{
    public Guid Id { get; set; } = Guid.NewGuid();
    public Dictionary<string, string> Values { get; set; } = new(StringComparer.OrdinalIgnoreCase);
    public string DocumentPath { get; set; } = "";
    public string Status { get; set; } = "پیش‌نویس";
    public string ReceiptFolder { get; set; } = "";
    public string CreatedAt { get; set; } = DateTime.Now.ToString("O");
    public string UpdatedAt { get; set; } = DateTime.Now.ToString("O");
    public int AttemptCount { get; set; }
    public string LastAttemptAt { get; set; } = "";
    public string LastError { get; set; } = "";
    public string LastResult { get; set; } = "";
    public string Note { get; set; } = "";
    public string Get(string name) => Values.TryGetValue(name, out string? value) ? value : "";
}

internal sealed record FormChoice(string Label, string Value)
{
    public override string ToString() => Label;
}

internal sealed record FieldDefinition(string Name, string Caption, bool Required = true, string Kind = "text", FormChoice[]? Choices = null);

internal static class FormSchema
{
    private static FormChoice[] Choice(params (string Label, string Value)[] items) =>
        items.Select(x => new FormChoice(x.Label, x.Value)).ToArray();

    public static readonly FieldDefinition[] Fields =
    [
        new("name", "نام"),
        new("surname", "تخلص"),
        new("fathers_name", "نام پدر"),
        new("grandfathers_name", "نام پدربزرگ"),
        new("mothers_name", "نام مادر"),
        new("date_of_birth", "تاریخ تولد (YYYY/MM/DD)"),
        new("gender", "جنسیت", true, "select", Choice(("مرد", "Male"), ("زن", "Female"))),
        new("occupation", "وظیفه", true, "select", Choice(("شغل آزاد", "self-employed"), ("کارگر ماهر", "skilledworker"), ("بیکار", "Unemployed"), ("دیگر", "other"))),
        new("religion", "دین"),
        new("country", "کشور محل تولد"),
        new("province", "ولایت محل تولد"),
        new("city", "شهر / ولسوالی محل تولد"),
        new("duration_of_residence_abroad", "مدت زندگی در خارج"),
        new("last_return_date_to_afghanistan", "تاریخ آخرین بازگشت (میلادی YYYY-MM-DD)", true, "date"),
        new("current_residenced", "سکونت فعلی"),
        new("Number_of_children", "تعداد اعضای فامیل", false, "number"),
        new("Ch_names", "نام اعضای فامیل", false, "multiline"),
        new("marital_status", "حالت مدنی", true, "select", Choice(("متأهل", "Married"), ("مجرد", "Unmarried"))),
        new("mother_tongue", "زبان مادری"),
        new("thumbprint", "قوم (فیلد thumbprint در فرم ذخیره‌شده)"),
        new("phone_number", "شماره تماس"),
        new("email_address", "ایمیل", false, "email"),
        new("post_address", "آدرس پوستی"),
        new("team", "محل ثبت‌نام", true, "select", Choice(("زاهدان", "team2"), ("مشهد", "team3"))),
        new("team2_detail", "نوع سند برای زاهدان", false, "select", Choice(("پاسپورت خانوار (دارای نوبت کفالت)", "foreign"))),
        new("team3_detail", "نوع سند برای مشهد", false, "select", Choice(
            ("پاسپورت خانوار (دارای نوبت کفالت)", "foreign"), ("کارت آمایش", "foreign"),
            ("برگه سرشماری", "foreign"), ("پاسپورت اقامت", "foreign"))),
        new("foreign_document_number", "شماره سند خارجی")
    ];
}

internal sealed class ExcelImportReport
{
    public List<ApplicantProfile> Profiles { get; } = [];
    public int SourceRows { get; set; }
    public int DuplicateRows { get; set; }
    public int EmptyRows { get; set; }
    public int HeaderRowNumber { get; set; }
    public int MatchedColumnCount { get; set; }
    public string SourceSheetName { get; set; } = "";
    public List<string> RowWarnings { get; } = [];
}

internal sealed record ExcelWorksheetData(string Name, List<List<string>> Rows, int Order);
internal sealed record ExcelHeaderMatch(ExcelWorksheetData Worksheet, int RowIndex, Dictionary<int, string> ColumnMap, int MatchedFieldCount, int Score);

/// <summary>
/// Minimal .xlsx reader/writer implemented with the Open XML package parts available in .NET.
/// No third-party Excel package is required. All worksheets are searched for the best-matching header row.
/// </summary>
internal static class ExcelApplicantService
{
    private static readonly XNamespace MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace PackageRelNs = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace ContentNs = "http://schemas.openxmlformats.org/package/2006/content-types";

    public static ExcelImportReport Import(string filePath, List<ApplicantProfile> existingProfiles)
    {
        List<ExcelWorksheetData> worksheets = ReadWorksheets(filePath);
        if (worksheets.Count == 0)
            throw new InvalidDataException("هیچ برگه قابل‌خواندن در فایل Excel پیدا نشد. فایل را با فرمت Excel Workbook (*.xlsx) ذخیره کنید.");

        ExcelHeaderMatch? header = FindBestHeader(worksheets);
        if (header == null)
            throw new InvalidDataException(BuildHeaderDiagnostic(worksheets));

        List<List<string>> rows = header.Worksheet.Rows;
        int headerRowIndex = header.RowIndex;
        Dictionary<int, string> columnMap = header.ColumnMap;
        if (headerRowIndex >= rows.Count - 1)
            throw new InvalidDataException($"سرستون‌ها در برگه «{header.Worksheet.Name}»، سطر {headerRowIndex + 1} پیدا شدند؛ اما پس از آن ردیف اطلاعاتی وجود ندارد.");

        var report = new ExcelImportReport
        {
            SourceRows = rows.Count - headerRowIndex - 1,
            HeaderRowNumber = headerRowIndex + 1,
            MatchedColumnCount = header.MatchedFieldCount,
            SourceSheetName = header.Worksheet.Name
        };
        var knownKeys = new HashSet<string>(existingProfiles.Select(GetDuplicateKey).Where(x => x.Length > 0), StringComparer.OrdinalIgnoreCase);
        string workbookFolder = Path.GetDirectoryName(Path.GetFullPath(filePath)) ?? Environment.CurrentDirectory;

        for (int rowIndex = headerRowIndex + 1; rowIndex < rows.Count; rowIndex++)
        {
            List<string> cells = rows[rowIndex];
            if (cells.All(string.IsNullOrWhiteSpace)) { report.EmptyRows++; continue; }

            var profile = new ApplicantProfile();
            foreach (var column in columnMap)
            {
                int col = column.Key;
                string target = column.Value;
                string value = col < cells.Count ? cells[col].Trim() : "";
                if (string.IsNullOrWhiteSpace(value)) continue;

                if (target == "__Note") { profile.Note = value; continue; }
                if (target == "__DocumentPath")
                {
                    string suppliedPath = value.Trim().Trim('"');
                    profile.DocumentPath = Path.IsPathRooted(suppliedPath)
                        ? suppliedPath
                        : Path.GetFullPath(Path.Combine(workbookFolder, suppliedPath));
                    continue;
                }
                if (target == "__Status")
                {
                    string importedStatus = value.Trim();
                    string[] allowed = ["پیش‌نویس", "در انتظار", "در صف", "نیازمند بررسی"];
                    if (allowed.Contains(importedStatus, StringComparer.Ordinal)) profile.Status = importedStatus;
                    continue;
                }

                FieldDefinition? definition = FormSchema.Fields.FirstOrDefault(x => x.Name.Equals(target, StringComparison.OrdinalIgnoreCase));
                if (definition == null) continue;
                value = NormalizeImportedValue(definition, value);
                if (definition.Kind == "select" && definition.Choices != null)
                {
                    FormChoice? choice = definition.Choices.FirstOrDefault(c =>
                        NormalizeHeader(c.Value) == NormalizeHeader(value) || NormalizeHeader(c.Label) == NormalizeHeader(value));
                    if (choice != null)
                    {
                        profile.Values[definition.Name] = choice.Value;
                        profile.Values["__label:" + definition.Name] = choice.Label;
                    }
                    else
                    {
                        profile.Values[definition.Name] = value;
                        profile.LastError = AppendIssue(profile.LastError, $"گزینه ستون «{definition.Caption}» شناخته نشد: {value}");
                    }
                }
                else profile.Values[definition.Name] = value;
            }

            string duplicateKey = GetDuplicateKey(profile);
            if (duplicateKey.Length > 0 && !knownKeys.Add(duplicateKey))
            {
                report.DuplicateRows++;
                continue;
            }

            List<string> missing = FormSchema.Fields
                .Where(x => x.Required && string.IsNullOrWhiteSpace(profile.Values.GetValueOrDefault(x.Name)))
                .Select(x => x.Caption).ToList();

            string birthDate = NormalizeDigits(profile.Get("date_of_birth"));
            if (!string.IsNullOrWhiteSpace(birthDate) && !DateTime.TryParseExact(
                birthDate, ["yyyy/MM/dd", "yyyy-MM-dd", "yyyy/M/d", "yyyy-M-d"], CultureInfo.InvariantCulture, DateTimeStyles.None, out _))
                missing.Add("قالب تاریخ تولد باید YYYY/MM/DD باشد");

            string returnDate = NormalizeDigits(profile.Get("last_return_date_to_afghanistan"));
            if (!string.IsNullOrWhiteSpace(returnDate) && !DateTime.TryParseExact(
                returnDate, ["yyyy-MM-dd", "yyyy/M/d", "yyyy-M-d"], CultureInfo.InvariantCulture, DateTimeStyles.None, out _))
                missing.Add("قالب تاریخ بازگشت باید YYYY-MM-DD باشد");

            string email = profile.Get("email_address");
            if (!string.IsNullOrWhiteSpace(email) && !System.Net.Mail.MailAddress.TryCreate(email, out _))
                missing.Add("قالب ایمیل معتبر نیست");

            string children = NormalizeDigits(profile.Get("Number_of_children"));
            if (!string.IsNullOrWhiteSpace(children))
            {
                if (!int.TryParse(children, NumberStyles.Integer, CultureInfo.InvariantCulture, out int childCount) || childCount < 0)
                    missing.Add("تعداد اعضای فامیل باید عدد صفر یا بیشتر باشد");
                else
                    profile.Values["Number_of_children"] = childCount.ToString(CultureInfo.InvariantCulture);
            }

            if (!string.IsNullOrWhiteSpace(profile.LastError))
                missing.Add("یک یا چند گزینه کشویی نامعتبر است؛ مقدار ستون‌های انتخابی را با فهرست قالب تطبیق دهید");

            if (string.IsNullOrWhiteSpace(profile.DocumentPath)) missing.Add("مسیر فایل تذکره وارد نشده است");
            else if (!File.Exists(profile.DocumentPath)) missing.Add("فایل تذکره پیدا نشد: " + profile.DocumentPath);

            if (missing.Count > 0)
            {
                profile.Status = "پیش‌نویس";
                profile.LastError = AppendIssue(profile.LastError, "موارد ناقص: " + string.Join("، ", missing));
                profile.LastResult = "از Excel وارد شد؛ برای تکمیل به بررسی نیاز دارد.";
                report.RowWarnings.Add($"ردیف {rowIndex + 1}: {ShortList(missing)}");
            }
            else
            {
                if (profile.Status is not ("در صف" or "در انتظار" or "نیازمند بررسی")) profile.Status = "پیش‌نویس";
                profile.LastResult = "پرونده از فایل Excel وارد شد.";
            }

            report.Profiles.Add(profile);
        }

        return report;
    }

    public static void WriteTemplate(string filePath)
    {
        string[] headers = FormSchema.Fields
            .Select(x => x.Caption + (x.Required ? "  *" : ""))
            .Concat(["مسیر فایل تذکره *", "یادداشت پرونده", "وضعیت پرونده"])
            .ToArray();

        using FileStream stream = new(filePath, FileMode.Create, FileAccess.ReadWrite, FileShare.None);
        using var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: false);

        WriteXml(archive, "[Content_Types].xml", new XDocument(
            new XElement(ContentNs + "Types",
                new XElement(ContentNs + "Default", new XAttribute("Extension", "rels"), new XAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml")),
                new XElement(ContentNs + "Default", new XAttribute("Extension", "xml"), new XAttribute("ContentType", "application/xml")),
                new XElement(ContentNs + "Override", new XAttribute("PartName", "/xl/workbook.xml"), new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml")),
                new XElement(ContentNs + "Override", new XAttribute("PartName", "/xl/worksheets/sheet1.xml"), new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")),
                new XElement(ContentNs + "Override", new XAttribute("PartName", "/xl/worksheets/sheet2.xml"), new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")),
                new XElement(ContentNs + "Override", new XAttribute("PartName", "/xl/styles.xml"), new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml")))));

        WriteXml(archive, "_rels/.rels", new XDocument(
            new XElement(PackageRelNs + "Relationships",
                new XElement(PackageRelNs + "Relationship", new XAttribute("Id", "rId1"), new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"), new XAttribute("Target", "xl/workbook.xml")))));

        WriteXml(archive, "xl/workbook.xml", new XDocument(
            new XElement(MainNs + "workbook",
                new XAttribute(XNamespace.Xmlns + "r", RelNs),
                new XElement(MainNs + "bookViews", new XElement(MainNs + "workbookView", new XAttribute("activeTab", "0"))),
                new XElement(MainNs + "sheets",
                    new XElement(MainNs + "sheet", new XAttribute("name", "متقاضیان"), new XAttribute("sheetId", "1"), new XAttribute(RelNs + "id", "rId1")),
                    new XElement(MainNs + "sheet", new XAttribute("name", "راهنمای سریع"), new XAttribute("sheetId", "2"), new XAttribute(RelNs + "id", "rId2"))))));

        WriteXml(archive, "xl/_rels/workbook.xml.rels", new XDocument(
            new XElement(PackageRelNs + "Relationships",
                new XElement(PackageRelNs + "Relationship", new XAttribute("Id", "rId1"), new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"), new XAttribute("Target", "worksheets/sheet1.xml")),
                new XElement(PackageRelNs + "Relationship", new XAttribute("Id", "rId2"), new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"), new XAttribute("Target", "worksheets/sheet2.xml")),
                new XElement(PackageRelNs + "Relationship", new XAttribute("Id", "rId3"), new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"), new XAttribute("Target", "styles.xml")))));

        WriteXml(archive, "xl/styles.xml", BuildStylesDocument());
        WriteApplicantTemplateSheet(archive, headers);
        WriteGuideTemplateSheet(archive);
    }

    private static XDocument BuildStylesDocument()
    {
        XElement rgbBorder = new(MainNs + "left", new XAttribute("style", "thin"), new XElement(MainNs + "color", new XAttribute("rgb", "FFE2E8F0")));
        XElement rightBorder = new(MainNs + "right", new XAttribute("style", "thin"), new XElement(MainNs + "color", new XAttribute("rgb", "FFE2E8F0")));
        XElement topBorder = new(MainNs + "top", new XAttribute("style", "thin"), new XElement(MainNs + "color", new XAttribute("rgb", "FFE2E8F0")));
        XElement bottomBorder = new(MainNs + "bottom", new XAttribute("style", "thin"), new XElement(MainNs + "color", new XAttribute("rgb", "FFE2E8F0")));
        XElement align(string horizontal, bool wrap = true) => new(MainNs + "alignment", new XAttribute("horizontal", horizontal), new XAttribute("vertical", "center"), new XAttribute("wrapText", wrap ? "1" : "0"));

        return new XDocument(new XElement(MainNs + "styleSheet",
            new XElement(MainNs + "numFmts", new XAttribute("count", "2"),
                new XElement(MainNs + "numFmt", new XAttribute("numFmtId", "164"), new XAttribute("formatCode", "yyyy-mm-dd")),
                new XElement(MainNs + "numFmt", new XAttribute("numFmtId", "165"), new XAttribute("formatCode", "yyyy/mm/dd"))),
            new XElement(MainNs + "fonts", new XAttribute("count", "5"),
                new XElement(MainNs + "font", new XElement(MainNs + "sz", new XAttribute("val", "10")), new XElement(MainNs + "name", new XAttribute("val", "Segoe UI")), new XElement(MainNs + "family", new XAttribute("val", "2"))),
                new XElement(MainNs + "font", new XElement(MainNs + "b"), new XElement(MainNs + "sz", new XAttribute("val", "16")), new XElement(MainNs + "color", new XAttribute("rgb", "FFFFFFFF")), new XElement(MainNs + "name", new XAttribute("val", "Segoe UI"))),
                new XElement(MainNs + "font", new XElement(MainNs + "b"), new XElement(MainNs + "sz", new XAttribute("val", "10")), new XElement(MainNs + "color", new XAttribute("rgb", "FFFFFFFF")), new XElement(MainNs + "name", new XAttribute("val", "Segoe UI"))),
                new XElement(MainNs + "font", new XElement(MainNs + "sz", new XAttribute("val", "10")), new XElement(MainNs + "color", new XAttribute("rgb", "FF334155")), new XElement(MainNs + "name", new XAttribute("val", "Segoe UI"))),
                new XElement(MainNs + "font", new XElement(MainNs + "b"), new XElement(MainNs + "sz", new XAttribute("val", "11")), new XElement(MainNs + "color", new XAttribute("rgb", "FF1E3A8A")), new XElement(MainNs + "name", new XAttribute("val", "Segoe UI")))),
            new XElement(MainNs + "fills", new XAttribute("count", "7"),
                new XElement(MainNs + "fill", new XElement(MainNs + "patternFill", new XAttribute("patternType", "none"))),
                new XElement(MainNs + "fill", new XElement(MainNs + "patternFill", new XAttribute("patternType", "gray125"))),
                new XElement(MainNs + "fill", new XElement(MainNs + "patternFill", new XAttribute("patternType", "solid"), new XElement(MainNs + "fgColor", new XAttribute("rgb", "FF0F172A")), new XElement(MainNs + "bgColor", new XAttribute("indexed", "64")))),
                new XElement(MainNs + "fill", new XElement(MainNs + "patternFill", new XAttribute("patternType", "solid"), new XElement(MainNs + "fgColor", new XAttribute("rgb", "FF2563EB")), new XElement(MainNs + "bgColor", new XAttribute("indexed", "64")))),
                new XElement(MainNs + "fill", new XElement(MainNs + "patternFill", new XAttribute("patternType", "solid"), new XElement(MainNs + "fgColor", new XAttribute("rgb", "FFEFF6FF")), new XElement(MainNs + "bgColor", new XAttribute("indexed", "64")))),
                new XElement(MainNs + "fill", new XElement(MainNs + "patternFill", new XAttribute("patternType", "solid"), new XElement(MainNs + "fgColor", new XAttribute("rgb", "FFF8FAFC")), new XElement(MainNs + "bgColor", new XAttribute("indexed", "64")))),
                new XElement(MainNs + "fill", new XElement(MainNs + "patternFill", new XAttribute("patternType", "solid"), new XElement(MainNs + "fgColor", new XAttribute("rgb", "FFDCFCE7")), new XElement(MainNs + "bgColor", new XAttribute("indexed", "64"))))),
            new XElement(MainNs + "borders", new XAttribute("count", "3"),
                new XElement(MainNs + "border", new XElement(MainNs + "left"), new XElement(MainNs + "right"), new XElement(MainNs + "top"), new XElement(MainNs + "bottom"), new XElement(MainNs + "diagonal")),
                new XElement(MainNs + "border", rgbBorder, rightBorder, topBorder, bottomBorder, new XElement(MainNs + "diagonal")),
                new XElement(MainNs + "border", new XElement(MainNs + "left"), new XElement(MainNs + "right"), new XElement(MainNs + "top"), new XElement(MainNs + "bottom", new XAttribute("style", "medium"), new XElement(MainNs + "color", new XAttribute("rgb", "FF1D4ED8"))), new XElement(MainNs + "diagonal"))),
            new XElement(MainNs + "cellStyleXfs", new XAttribute("count", "1"), new XElement(MainNs + "xf", new XAttribute("numFmtId", "0"), new XAttribute("fontId", "0"), new XAttribute("fillId", "0"), new XAttribute("borderId", "0"))),
            new XElement(MainNs + "cellXfs", new XAttribute("count", "9"),
                new XElement(MainNs + "xf", new XAttribute("numFmtId", "0"), new XAttribute("fontId", "0"), new XAttribute("fillId", "0"), new XAttribute("borderId", "0"), new XAttribute("xfId", "0")),
                new XElement(MainNs + "xf", new XAttribute("numFmtId", "0"), new XAttribute("fontId", "1"), new XAttribute("fillId", "2"), new XAttribute("borderId", "0"), new XAttribute("xfId", "0"), new XAttribute("applyAlignment", "1"), align("center")),
                new XElement(MainNs + "xf", new XAttribute("numFmtId", "0"), new XAttribute("fontId", "3"), new XAttribute("fillId", "4"), new XAttribute("borderId", "0"), new XAttribute("xfId", "0"), new XAttribute("applyAlignment", "1"), align("right")),
                new XElement(MainNs + "xf", new XAttribute("numFmtId", "0"), new XAttribute("fontId", "2"), new XAttribute("fillId", "3"), new XAttribute("borderId", "2"), new XAttribute("xfId", "0"), new XAttribute("applyAlignment", "1"), align("center")),
                new XElement(MainNs + "xf", new XAttribute("numFmtId", "0"), new XAttribute("fontId", "0"), new XAttribute("fillId", "5"), new XAttribute("borderId", "1"), new XAttribute("xfId", "0"), new XAttribute("applyAlignment", "1"), align("right")),
                new XElement(MainNs + "xf", new XAttribute("numFmtId", "0"), new XAttribute("fontId", "4"), new XAttribute("fillId", "4"), new XAttribute("borderId", "0"), new XAttribute("xfId", "0"), new XAttribute("applyAlignment", "1"), align("right")),
                new XElement(MainNs + "xf", new XAttribute("numFmtId", "0"), new XAttribute("fontId", "3"), new XAttribute("fillId", "6"), new XAttribute("borderId", "1"), new XAttribute("xfId", "0"), new XAttribute("applyAlignment", "1"), align("right")),
                new XElement(MainNs + "xf", new XAttribute("numFmtId", "164"), new XAttribute("fontId", "0"), new XAttribute("fillId", "5"), new XAttribute("borderId", "1"), new XAttribute("xfId", "0"), new XAttribute("applyNumberFormat", "1"), new XAttribute("applyAlignment", "1"), align("center")),
                new XElement(MainNs + "xf", new XAttribute("numFmtId", "165"), new XAttribute("fontId", "0"), new XAttribute("fillId", "5"), new XAttribute("borderId", "1"), new XAttribute("xfId", "0"), new XAttribute("applyNumberFormat", "1"), new XAttribute("applyAlignment", "1"), align("center"))),
            new XElement(MainNs + "cellStyles", new XAttribute("count", "1"), new XElement(MainNs + "cellStyle", new XAttribute("name", "Normal"), new XAttribute("xfId", "0"), new XAttribute("builtinId", "0"))),
            new XElement(MainNs + "dxfs", new XAttribute("count", "0")),
            new XElement(MainNs + "tableStyles", new XAttribute("count", "0"), new XAttribute("defaultTableStyle", "TableStyleMedium2"), new XAttribute("defaultPivotStyle", "PivotStyleLight16"))));
    }

    private static XElement InlineCell(int columnIndex, int rowIndex, string value, int styleId = 0)
    {
        var cell = new XElement(MainNs + "c",
            new XAttribute("r", ColumnName(columnIndex) + rowIndex),
            new XAttribute("t", "inlineStr"),
            new XElement(MainNs + "is", new XElement(MainNs + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), value ?? "")));
        if (styleId > 0) cell.Add(new XAttribute("s", styleId));
        return cell;
    }

    private static void WriteApplicantTemplateSheet(ZipArchive archive, string[] headers)
    {
        int lastColumn = headers.Length;
        string lastCol = ColumnName(lastColumn - 1);
        var rows = new XElement(MainNs + "sheetData");
        rows.Add(new XElement(MainNs + "row", new XAttribute("r", "1"), new XAttribute("ht", "34"), new XAttribute("customHeight", "1"), InlineCell(0, 1, "فرم ورود اطلاعات متقاضیان | یار بات نوبت", 1)));
        rows.Add(new XElement(MainNs + "row", new XAttribute("r", "2"), new XAttribute("ht", "27"), new XAttribute("customHeight", "1"), InlineCell(0, 2, "اطلاعات هر متقاضی را فقط در یک ردیف وارد کنید؛ خانه‌های دارای ستاره الزامی هستند.", 2)));
        rows.Add(new XElement(MainNs + "row", new XAttribute("r", "3"), new XAttribute("ht", "25"), new XAttribute("customHeight", "1"), InlineCell(0, 3, "برای ستون‌های انتخابی از فهرست کشویی استفاده کنید. ردیف عنوان‌ها را حذف یا جابه‌جا نکنید.", 6)));
        rows.Add(new XElement(MainNs + "row", new XAttribute("r", "4"), new XAttribute("ht", "8"), new XAttribute("customHeight", "1")));
        var headerRow = new XElement(MainNs + "row", new XAttribute("r", "5"), new XAttribute("ht", "54"), new XAttribute("customHeight", "1"));
        for (int i = 0; i < headers.Length; i++) headerRow.Add(InlineCell(i, 5, headers[i], 3));
        rows.Add(headerRow);

        var cols = new XElement(MainNs + "cols");
        for (int i = 0; i < headers.Length; i++)
        {
            double width = i switch
            {
                5 => 18, 6 => 13, 7 => 18, 8 => 14, 9 => 16, 10 => 16, 11 => 18, 12 => 18,
                13 => 21, 14 => 25, 15 => 13, 16 => 34, 17 => 16, 18 => 16, 19 => 18, 20 => 24,
                21 => 34, 22 => 15, 23 => 26, 24 => 30, 25 => 22, 26 => 42, 27 => 36, 28 => 20,
                _ => 19
            };
            int style = i == 5 ? 8 : i == 13 ? 7 : 4;
            cols.Add(new XElement(MainNs + "col", new XAttribute("min", i + 1), new XAttribute("max", i + 1), new XAttribute("width", width.ToString(CultureInfo.InvariantCulture)), new XAttribute("customWidth", "1"), new XAttribute("style", style)));
        }

        var validations = new List<XElement>();
        AddListValidation(validations, headers, "gender", "مرد,زن", "جنسیت", "یکی از گزینه‌ها را انتخاب کنید.");
        AddListValidation(validations, headers, "occupation", "شغل آزاد,کارگر ماهر,بیکار,دیگر", "وظیفه", "یکی از گزینه‌ها را انتخاب کنید.");
        AddListValidation(validations, headers, "marital_status", "متأهل,مجرد", "حالت مدنی", "یکی از گزینه‌ها را انتخاب کنید.");
        AddListValidation(validations, headers, "team", "زاهدان,مشهد", "محل ثبت‌نام", "محل موردنظر را انتخاب کنید.");
        AddListValidation(validations, headers, "team2_detail", "پاسپورت خانوار (دارای نوبت کفالت)", "نوع سند زاهدان", "نوع سند را انتخاب کنید.");
        AddListValidation(validations, headers, "team3_detail", "پاسپورت خانوار (دارای نوبت کفالت),کارت آمایش,برگه سرشماری,پاسپورت اقامت", "نوع سند مشهد", "نوع سند را انتخاب کنید.");
        AddListValidation(validations, headers, "وضعیت پرونده", "پیش‌نویس,در صف,در انتظار,نیازمند بررسی", "وضعیت پرونده", "وضعیت اولیه پرونده را انتخاب کنید.");

        var sheet = new XElement(MainNs + "worksheet",
            new XElement(MainNs + "sheetPr", new XElement(MainNs + "tabColor", new XAttribute("rgb", "FF2563EB"))),
            new XElement(MainNs + "dimension", new XAttribute("ref", $"A1:{lastCol}5")),
            new XElement(MainNs + "sheetViews", new XElement(MainNs + "sheetView", new XAttribute("workbookViewId", "0"), new XAttribute("rightToLeft", "1"), new XAttribute("showGridLines", "0"),
                new XElement(MainNs + "pane", new XAttribute("ySplit", "5"), new XAttribute("topLeftCell", "A6"), new XAttribute("activePane", "bottomLeft"), new XAttribute("state", "frozen")),
                new XElement(MainNs + "selection", new XAttribute("pane", "bottomLeft"), new XAttribute("activeCell", "A6"), new XAttribute("sqref", "A6")))),
            new XElement(MainNs + "sheetFormatPr", new XAttribute("defaultRowHeight", "25"), new XAttribute("defaultColWidth", "18")),
            cols,
            rows,
            new XElement(MainNs + "autoFilter", new XAttribute("ref", $"A5:{lastCol}1005")),
            new XElement(MainNs + "mergeCells", new XAttribute("count", "3"),
                new XElement(MainNs + "mergeCell", new XAttribute("ref", $"A1:{lastCol}1")),
                new XElement(MainNs + "mergeCell", new XAttribute("ref", $"A2:{lastCol}2")),
                new XElement(MainNs + "mergeCell", new XAttribute("ref", $"A3:{lastCol}3"))),
            validations.Count == 0 ? null : new XElement(MainNs + "dataValidations", new XAttribute("count", validations.Count), validations),
            new XElement(MainNs + "pageMargins", new XAttribute("left", "0.25"), new XAttribute("right", "0.25"), new XAttribute("top", "0.5"), new XAttribute("bottom", "0.5"), new XAttribute("header", "0.2"), new XAttribute("footer", "0.2")));
        WriteXml(archive, "xl/worksheets/sheet1.xml", new XDocument(sheet));
    }

    private static void AddListValidation(List<XElement> validations, string[] headers, string headerOrField, string values, string promptTitle, string prompt)
    {
        int index = Array.FindIndex(headers, x => NormalizeHeader(x).Equals(NormalizeHeader(headerOrField), StringComparison.OrdinalIgnoreCase));
        if (index < 0)
        {
            FieldDefinition? field = FormSchema.Fields.FirstOrDefault(x => x.Name.Equals(headerOrField, StringComparison.OrdinalIgnoreCase));
            if (field != null) index = Array.FindIndex(headers, x => NormalizeHeader(x).Equals(NormalizeHeader(field.Caption + (field.Required ? "  *" : "")), StringComparison.OrdinalIgnoreCase));
        }
        if (index < 0) return;
        string column = ColumnName(index);
        validations.Add(new XElement(MainNs + "dataValidation",
            new XAttribute("type", "list"), new XAttribute("allowBlank", "1"), new XAttribute("showInputMessage", "1"), new XAttribute("showErrorMessage", "1"),
            new XAttribute("errorTitle", "گزینه نامعتبر"), new XAttribute("error", "یکی از گزینه‌های فهرست را انتخاب کنید."),
            new XAttribute("promptTitle", promptTitle), new XAttribute("prompt", prompt), new XAttribute("sqref", $"{column}6:{column}1005"),
            new XElement(MainNs + "formula1", "\"" + values + "\"")));
    }

    private static void WriteGuideTemplateSheet(ZipArchive archive)
    {
        string[,] content =
        {
            { "۱", "ساختار فایل", "برگه «متقاضیان» برای ورود اطلاعات است. برگه «راهنمای سریع» فقط توضیحات را نشان می‌دهد." },
            { "۲", "هر ردیف یک نفر", "برای هر متقاضی فقط یک ردیف جدید وارد کنید؛ اطلاعات دو نفر را در یک ردیف ننویسید." },
            { "۳", "ستون‌های الزامی", "ستون‌های دارای علامت * باید تکمیل شوند. اگر اطلاعات اجباری یا فایل تذکره ناقص باشد، پرونده به‌صورت پیش‌نویس وارد می‌شود." },
            { "۴", "فهرست‌های کشویی", "برای جنسیت، وظیفه، حالت مدنی، محل ثبت‌نام، نوع سند و وضعیت، از فهرست کشویی همان خانه استفاده کنید." },
            { "۵", "تاریخ تولد", "تاریخ تولد را به‌صورت YYYY/MM/DD وارد کنید؛ نمونه: 1995/08/21." },
            { "۶", "تاریخ بازگشت", "تاریخ آخرین بازگشت به افغانستان به‌صورت میلادی YYYY-MM-DD وارد شود؛ نمونه: 2026-04-15." },
            { "۷", "فایل تذکره", "مسیر کامل فایل را وارد کنید؛ نمونه: C:\\Files\\Tazkira.pdf. مسیر نسبی نیز نسبت به پوشه فایل Excel بررسی می‌شود." },
            { "۸", "یادداشت", "ستون یادداشت برای توضیحات اختصاصی همان متقاضی است و در برنامه نیز نمایش داده می‌شود." },
            { "۹", "وضعیت اولیه", "برای پرونده آماده می‌توانید «در صف» را انتخاب کنید. وضعیت‌های پایانی و رسید را در خود برنامه مدیریت کنید." },
            { "۱۰", "جلوگیری از تکرار", "پرونده تکراری بر اساس شماره سند خارجی بررسی می‌شود؛ در نبود آن، نام، تخلص و تلفن بررسی خواهد شد." },
            { "۱۱", "نام ستون‌ها", "عنوان‌های سطر ۵ را تغییر ندهید. برنامه این سطر را به‌صورت خودکار پیدا می‌کند." },
            { "۱۲", "ورود فایل", "در برنامه به «پرونده متقاضیان» بروید، «ورود از Excel» را بزنید و این فایل را انتخاب کنید." },
            { "۱۳", "پس از ورود", "گزارش تعداد واردشده، تکراری، خالی و پرونده‌های ناقص در برنامه نمایش داده می‌شود." }
        };

        var rows = new XElement(MainNs + "sheetData");
        rows.Add(new XElement(MainNs + "row", new XAttribute("r", "1"), new XAttribute("ht", "36"), new XAttribute("customHeight", "1"), InlineCell(0, 1, "راهنمای استفاده از قالب Excel", 1)));
        rows.Add(new XElement(MainNs + "row", new XAttribute("r", "2"), new XAttribute("ht", "28"), new XAttribute("customHeight", "1"), InlineCell(0, 2, "قبل از ورود گروهی متقاضیان، این راهنما را یک‌بار مطالعه کنید.", 2)));
        rows.Add(new XElement(MainNs + "row", new XAttribute("r", "3"), new XAttribute("ht", "9"), new XAttribute("customHeight", "1")));
        rows.Add(new XElement(MainNs + "row", new XAttribute("r", "4"), new XAttribute("ht", "32"), new XAttribute("customHeight", "1"),
            InlineCell(0, 4, "ردیف", 3), InlineCell(1, 4, "موضوع", 3), InlineCell(2, 4, "توضیحات", 3)));
        for (int i = 0; i < content.GetLength(0); i++)
        {
            int rowNumber = i + 5;
            var row = new XElement(MainNs + "row", new XAttribute("r", rowNumber), new XAttribute("ht", "38"), new XAttribute("customHeight", "1"));
            row.Add(InlineCell(0, rowNumber, content[i, 0], 5));
            row.Add(InlineCell(1, rowNumber, content[i, 1], 6));
            row.Add(InlineCell(2, rowNumber, content[i, 2], 4));
            rows.Add(row);
        }
        var sheet = new XElement(MainNs + "worksheet",
            new XElement(MainNs + "sheetPr", new XElement(MainNs + "tabColor", new XAttribute("rgb", "FF10A572"))),
            new XElement(MainNs + "dimension", new XAttribute("ref", $"A1:C{content.GetLength(0) + 4}")),
            new XElement(MainNs + "sheetViews", new XElement(MainNs + "sheetView", new XAttribute("workbookViewId", "0"), new XAttribute("rightToLeft", "1"), new XAttribute("showGridLines", "0"))),
            new XElement(MainNs + "sheetFormatPr", new XAttribute("defaultRowHeight", "30")),
            new XElement(MainNs + "cols",
                new XElement(MainNs + "col", new XAttribute("min", "1"), new XAttribute("max", "1"), new XAttribute("width", "9"), new XAttribute("customWidth", "1")),
                new XElement(MainNs + "col", new XAttribute("min", "2"), new XAttribute("max", "2"), new XAttribute("width", "24"), new XAttribute("customWidth", "1")),
                new XElement(MainNs + "col", new XAttribute("min", "3"), new XAttribute("max", "3"), new XAttribute("width", "92"), new XAttribute("customWidth", "1"))),
            rows,
            new XElement(MainNs + "mergeCells", new XAttribute("count", "2"),
                new XElement(MainNs + "mergeCell", new XAttribute("ref", "A1:C1")),
                new XElement(MainNs + "mergeCell", new XAttribute("ref", "A2:C2"))),
            new XElement(MainNs + "autoFilter", new XAttribute("ref", $"A4:C{content.GetLength(0) + 4}")),
            new XElement(MainNs + "pageMargins", new XAttribute("left", "0.3"), new XAttribute("right", "0.3"), new XAttribute("top", "0.5"), new XAttribute("bottom", "0.5"), new XAttribute("header", "0.2"), new XAttribute("footer", "0.2")));
        WriteXml(archive, "xl/worksheets/sheet2.xml", new XDocument(sheet));
    }

    private static List<ExcelWorksheetData> ReadWorksheets(string filePath)
    {
        using ZipArchive archive = ZipFile.OpenRead(filePath);
        XDocument workbook = ReadXml(archive, "xl/workbook.xml");
        XDocument relations = ReadXml(archive, "xl/_rels/workbook.xml.rels");
        Dictionary<string, string> relationshipTargets = relations.Root?
            .Elements(PackageRelNs + "Relationship")
            .Where(x => !string.IsNullOrWhiteSpace(x.Attribute("Id")?.Value))
            .ToDictionary(x => x.Attribute("Id")!.Value, x => x.Attribute("Target")?.Value ?? "", StringComparer.Ordinal)
            ?? new Dictionary<string, string>(StringComparer.Ordinal);

        List<string> sharedStrings = ReadSharedStrings(archive, relationshipTargets);
        var sheets = new List<ExcelWorksheetData>();
        IEnumerable<XElement> sheetElements = workbook.Root?.Element(MainNs + "sheets")?.Elements(MainNs + "sheet") ?? [];
        int order = 0;
        foreach (XElement sheetElement in sheetElements)
        {
            string sheetName = sheetElement.Attribute("name")?.Value ?? $"برگه {order + 1}";
            string relationshipId = sheetElement.Attribute(RelNs + "id")?.Value ?? "";
            if (!relationshipTargets.TryGetValue(relationshipId, out string? target) || string.IsNullOrWhiteSpace(target))
            {
                order++;
                continue;
            }

            string sheetPath = ResolvePackagePath("xl/workbook.xml", target);
            XDocument sheetDocument;
            try { sheetDocument = ReadXml(archive, sheetPath); }
            catch (InvalidDataException) { order++; continue; }

            List<List<string>> rows = ReadWorksheetRows(sheetDocument, sharedStrings);
            if (rows.Count > 0)
                sheets.Add(new ExcelWorksheetData(sheetName, rows, order));
            order++;
        }
        return sheets;
    }

    private static List<string> ReadSharedStrings(ZipArchive archive, Dictionary<string, string> relationshipTargets)
    {
        string sharedPath = "xl/sharedStrings.xml";
        string sharedRelation = relationshipTargets.Keys.FirstOrDefault(id =>
        {
            string target = relationshipTargets[id];
            return id.Contains("shared", StringComparison.OrdinalIgnoreCase) || target.Contains("sharedStrings", StringComparison.OrdinalIgnoreCase);
        }) ?? "";
        if (sharedRelation.Length > 0 && relationshipTargets.TryGetValue(sharedRelation, out string? sharedTarget) && !string.IsNullOrWhiteSpace(sharedTarget))
            sharedPath = ResolvePackagePath("xl/workbook.xml", sharedTarget);

        ZipArchiveEntry? sharedEntry = archive.GetEntry(sharedPath);
        if (sharedEntry == null) return [];
        using Stream sharedStream = sharedEntry.Open();
        XDocument sharedDocument = XDocument.Load(sharedStream);
        return sharedDocument.Root?.Elements(MainNs + "si")
            .Select(si => string.Concat(si.Descendants(MainNs + "t").Select(t => t.Value)))
            .ToList() ?? [];
    }

    private static List<List<string>> ReadWorksheetRows(XDocument sheet, List<string> sharedStrings)
    {
        List<List<string>> result = [];
        IEnumerable<XElement> sheetRows = sheet.Root?.Element(MainNs + "sheetData")?.Elements(MainNs + "row") ?? [];
        foreach (XElement row in sheetRows)
        {
            int declaredRowNumber = int.TryParse(row.Attribute("r")?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsedRowNumber)
                ? Math.Clamp(parsedRowNumber, 1, 20000) : result.Count + 1;
            while (result.Count < declaredRowNumber - 1) result.Add([]);

            Dictionary<int, string> values = [];
            int fallbackColumn = 0;
            foreach (XElement cell in row.Elements(MainNs + "c"))
            {
                int column = ColumnIndex(cell.Attribute("r")?.Value) ?? fallbackColumn;
                if (column < 0 || column > 500) continue;
                fallbackColumn = column + 1;
                string type = cell.Attribute("t")?.Value ?? "";
                string value = type == "inlineStr"
                    ? string.Concat(cell.Descendants(MainNs + "t").Select(t => t.Value))
                    : cell.Element(MainNs + "v")?.Value ?? "";

                if (type == "s" && int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int sharedIndex))
                    value = sharedIndex >= 0 && sharedIndex < sharedStrings.Count ? sharedStrings[sharedIndex] : "";
                else if (type == "b")
                    value = value == "1" ? "TRUE" : value == "0" ? "FALSE" : value;
                else if (type == "e")
                    value = "خطای Excel: " + value;

                values[column] = value.Trim();
            }

            int length = values.Count == 0 ? 0 : values.Keys.Max() + 1;
            List<string> rowValues = Enumerable.Repeat("", length).ToList();
            foreach (var pair in values) rowValues[pair.Key] = pair.Value;
            result.Add(rowValues);
        }

        while (result.Count > 0 && result[^1].All(string.IsNullOrWhiteSpace)) result.RemoveAt(result.Count - 1);
        return result;
    }

    private static ExcelHeaderMatch? FindBestHeader(List<ExcelWorksheetData> worksheets)
    {
        ExcelHeaderMatch? best = null;
        foreach (ExcelWorksheetData worksheet in worksheets)
        {
            int scanLimit = Math.Min(worksheet.Rows.Count, 100);
            for (int candidateRow = 0; candidateRow < scanLimit; candidateRow++)
            {
                Dictionary<int, string> candidate = MapHeaders(worksheet.Rows[candidateRow]);
                int matchedFields = candidate.Values
                    .Where(x => FormSchema.Fields.Any(f => f.Name.Equals(x, StringComparison.OrdinalIgnoreCase)))
                    .Distinct(StringComparer.OrdinalIgnoreCase).Count();
                int specialColumns = candidate.Values.Count(x => x.StartsWith("__", StringComparison.Ordinal));
                if (matchedFields < 4) continue;

                int score = matchedFields * 100 + specialColumns * 12;
                string normalizedSheetName = NormalizeHeader(worksheet.Name);
                if (normalizedSheetName.Contains("متقاضیان", StringComparison.Ordinal) || normalizedSheetName.Contains("applicant", StringComparison.Ordinal))
                    score += 30;
                // Prefer a more complete row; for ties, prefer an earlier row and then the first sheet.
                score -= Math.Min(candidateRow, 99);
                if (best == null || score > best.Score)
                    best = new ExcelHeaderMatch(worksheet, candidateRow, candidate, matchedFields, score);
            }
        }
        return best;
    }

    private static string BuildHeaderDiagnostic(List<ExcelWorksheetData> worksheets)
    {
        var lines = new List<string>
        {
            "سرستون‌های پرونده متقاضیان به‌طور خودکار تشخیص داده نشدند.",
            "برنامه همه برگه‌های فایل و ۱۰۰ سطر نخست هر برگه را بررسی کرده است.",
            "برای رفع مشکل، از برگه «متقاضیان» قالب رسمی استفاده کنید و سطر عنوان ستون‌ها را حذف نکنید.",
            "برگه‌های بررسی‌شده:"
        };
        foreach (ExcelWorksheetData sheet in worksheets.Take(8))
        {
            lines.Add("• " + sheet.Name + " (" + sheet.Rows.Count.ToString("N0") + " سطر)");
            foreach (string sample in sheet.Rows.Take(8).Select((row, index) => $"  سطر {index + 1}: {string.Join(" | ", row.Where(x => !string.IsNullOrWhiteSpace(x)).Take(8))}").Where(x => x.Length > 10).Take(3))
                lines.Add(sample.Length > 220 ? sample[..220] + "…" : sample);
        }
        lines.Add("نکته: نام‌هایی مانند «نام»، «تخلص»، «نام پدر»، «ولد»، «ولدیت»، «شماره تماس» و کدهای فنی فیلدها پشتیبانی می‌شوند.");
        return string.Join(Environment.NewLine, lines);
    }

    private static Dictionary<int, string> MapHeaders(List<string> headers)
    {
        var result = new Dictionary<int, string>();
        Dictionary<string, string> aliases = new(StringComparer.OrdinalIgnoreCase)
        {
            [NormalizeHeader("مسیر فایل تذکره")] = "__DocumentPath",
            [NormalizeHeader("مسیر تذکره")] = "__DocumentPath",
            [NormalizeHeader("document_path")] = "__DocumentPath",
            [NormalizeHeader("یادداشت")] = "__Note",
            [NormalizeHeader("یادداشت پرونده")] = "__Note",
            [NormalizeHeader("توضیحات")] = "__Note",
            [NormalizeHeader("note")] = "__Note",
            [NormalizeHeader("notes")] = "__Note",
            [NormalizeHeader("وضعیت پرونده")] = "__Status",
            [NormalizeHeader("وضعیت")] = "__Status",
            [NormalizeHeader("status")] = "__Status",
            [NormalizeHeader("ولد")] = "fathers_name",
            [NormalizeHeader("ولدیت")] = "grandfathers_name",
            [NormalizeHeader("تاریخ تولد")] = "date_of_birth",
            [NormalizeHeader("تاریخ آخرین بازگشت")] = "last_return_date_to_afghanistan",
            [NormalizeHeader("تاریخ بازگشت به افغانستان")] = "last_return_date_to_afghanistan",
            [NormalizeHeader("قوم")] = "thumbprint",
            [NormalizeHeader("نام خانوادگی")] = "surname",
            [NormalizeHeader("نام پدر")] = "fathers_name",
            [NormalizeHeader("نام پدربزرگ")] = "grandfathers_name",
            [NormalizeHeader("نام مادر")] = "mothers_name",
            [NormalizeHeader("محل ثبت نام")] = "team",
            [NormalizeHeader("نام کوچک")] = "name",
            [NormalizeHeader("first name")] = "name",
            [NormalizeHeader("last name")] = "surname",
            [NormalizeHeader("family name")] = "surname",
            [NormalizeHeader("father name")] = "fathers_name",
            [NormalizeHeader("grandfather name")] = "grandfathers_name",
            [NormalizeHeader("mother name")] = "mothers_name",
            [NormalizeHeader("date of birth")] = "date_of_birth",
            [NormalizeHeader("birth date")] = "date_of_birth",
            [NormalizeHeader("gender")] = "gender",
            [NormalizeHeader("occupation")] = "occupation",
            [NormalizeHeader("religion")] = "religion",
            [NormalizeHeader("country")] = "country",
            [NormalizeHeader("province")] = "province",
            [NormalizeHeader("city")] = "city",
            [NormalizeHeader("duration of residence abroad")] = "duration_of_residence_abroad",
            [NormalizeHeader("last return date to afghanistan")] = "last_return_date_to_afghanistan",
            [NormalizeHeader("current residence")] = "current_residenced",
            [NormalizeHeader("marital status")] = "marital_status",
            [NormalizeHeader("mother tongue")] = "mother_tongue",
            [NormalizeHeader("phone number")] = "phone_number",
            [NormalizeHeader("شماره تلفن")] = "phone_number",
            [NormalizeHeader("موبایل")] = "phone_number",
            [NormalizeHeader("email address")] = "email_address",
            [NormalizeHeader("postal address")] = "post_address",
            [NormalizeHeader("team")] = "team",
            [NormalizeHeader("foreign document number")] = "foreign_document_number",
            [NormalizeHeader("شماره سند")] = "foreign_document_number",
            [NormalizeHeader("tazkira path")] = "__DocumentPath",
            [NormalizeHeader("file path")] = "__DocumentPath",
            [NormalizeHeader("اسم")] = "name",
            [NormalizeHeader("نام کامل")]= "name",
            [NormalizeHeader("نام متقاضی")] = "name",
            [NormalizeHeader("فامیلی")] = "surname",
            [NormalizeHeader("نام فامیل")] = "surname",
            [NormalizeHeader("اسم پدر")] = "fathers_name",
            [NormalizeHeader("پدر")]= "fathers_name",
            [NormalizeHeader("نام پدرکلان")] = "grandfathers_name",
            [NormalizeHeader("پدرکلان")] = "grandfathers_name",
            [NormalizeHeader("اسم مادر")] = "mothers_name",
            [NormalizeHeader("تاریخ برگشت")] = "last_return_date_to_afghanistan",
            [NormalizeHeader("تاریخ برگشت به افغانستان")] = "last_return_date_to_afghanistan",
            [NormalizeHeader("شغل")] = "occupation",
            [NormalizeHeader("حرفه")] = "occupation",
            [NormalizeHeader("کشور تولد")] = "country",
            [NormalizeHeader("ولایت تولد")] = "province",
            [NormalizeHeader("شهر تولد")] = "city",
            [NormalizeHeader("مدت اقامت در خارج")] = "duration_of_residence_abroad",
            [NormalizeHeader("محل سکونت فعلی")] = "current_residenced",
            [NormalizeHeader("تعداد اعضای خانواده")] = "Number_of_children",
            [NormalizeHeader("تعداد فامیل")] = "Number_of_children",
            [NormalizeHeader("نام اعضای خانواده")] = "Ch_names",
            [NormalizeHeader("زبان مادری")] = "mother_tongue",
            [NormalizeHeader("ملیت")] = "thumbprint",
            [NormalizeHeader("شماره موبایل")] = "phone_number",
            [NormalizeHeader("تلفن")] = "phone_number",
            [NormalizeHeader("آدرس")] = "post_address",
            [NormalizeHeader("شهر ثبت نام")] = "team",
            [NormalizeHeader("مرکز ثبت نام")] = "team",
            [NormalizeHeader("محل نوبت")] = "team",
            [NormalizeHeader("نمبر سند خارجی")] = "foreign_document_number",
            [NormalizeHeader("نمبر مدرک خارجی")] = "foreign_document_number",
            [NormalizeHeader("شماره تذکره")] = "foreign_document_number",
            [NormalizeHeader("فایل تذکره")] = "__DocumentPath",
            [NormalizeHeader("آدرس فایل تذکره")] = "__DocumentPath",
            [NormalizeHeader("فایل مدرک")] = "__DocumentPath",
            [NormalizeHeader("مسیر مدرک")] = "__DocumentPath",
            [NormalizeHeader("شرح")] = "__Note",
            [NormalizeHeader("توضیحات متقاضی")] = "__Note"
        };

        for (int i = 0; i < headers.Count; i++)
        {
            string normalized = NormalizeHeader(headers[i]);
            if (normalized.Length == 0) continue;
            if (aliases.TryGetValue(normalized, out string? alias)) { result[i] = alias; continue; }
            FieldDefinition? field = FormSchema.Fields.FirstOrDefault(f =>
                NormalizeHeader(f.Name) == normalized || NormalizeHeader(f.Caption) == normalized);
            if (field != null) result[i] = field.Name;
        }
        return result;
    }

    private static string NormalizeHeader(string value)
    {
        var b = new StringBuilder();
        string normalized = (value ?? "").Trim().TrimStart('\uFEFF').Normalize(NormalizationForm.FormKC).ToLowerInvariant();
        foreach (char raw in normalized)
        {
            char c = raw switch
            {
                '\u064A' or '\u0649' => 'ی',
                '\u0643' => 'ک',
                '\u0629' => 'ه',
                '\u06C0' => 'ه',
                _ => raw
            };
            UnicodeCategory category = CharUnicodeInfo.GetUnicodeCategory(c);
            if (category is UnicodeCategory.NonSpacingMark or UnicodeCategory.SpacingCombiningMark or UnicodeCategory.EnclosingMark) continue;
            if (char.IsLetterOrDigit(c)) b.Append(c);
        }
        return b.ToString();
    }

    private static string NormalizeImportedValue(FieldDefinition field, string value)
    {
        value = NormalizeDigits(value.Trim());
        if (field.Name is "date_of_birth" or "last_return_date_to_afghanistan")
        {
            string[] formats = ["yyyy/MM/dd", "yyyy-MM-dd", "yyyy/M/d", "yyyy-M-d", "M/d/yyyy", "d/M/yyyy"];
            DateTime? parsed = null;
            if (double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double serial) && serial > 10000 && serial < 100000)
            {
                try { parsed = DateTime.FromOADate(serial); } catch { }
            }
            if (parsed == null && DateTime.TryParseExact(value, formats, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime exact)) parsed = exact;
            if (parsed == null && DateTime.TryParse(value, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime flexible)) parsed = flexible;
            if (parsed.HasValue)
                return field.Name == "date_of_birth"
                    ? parsed.Value.ToString("yyyy/MM/dd", CultureInfo.InvariantCulture)
                    : parsed.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        }
        return value;
    }

    private static string NormalizeDigits(string value)
    {
        const string persian = "۰۱۲۳۴۵۶۷۸۹";
        const string arabic = "٠١٢٣٤٥٦٧٨٩";
        var result = new StringBuilder(value.Length);
        foreach (char c in value)
        {
            int p = persian.IndexOf(c);
            int a = arabic.IndexOf(c);
            if (p >= 0) result.Append((char)('0' + p));
            else if (a >= 0) result.Append((char)('0' + a));
            else result.Append(c);
        }
        return result.ToString();
    }

    private static string GetDuplicateKey(ApplicantProfile profile)
    {
        string foreign = NormalizeHeader(profile.Get("foreign_document_number"));
        if (foreign.Length > 0) return "doc:" + foreign;
        string name = NormalizeHeader(profile.Get("name"));
        string surname = NormalizeHeader(profile.Get("surname"));
        string phone = NormalizeDigits(profile.Get("phone_number")).Trim();
        return name.Length > 0 && surname.Length > 0 && phone.Length > 0 ? $"person:{name}|{surname}|{phone}" : "";
    }

    private static string AppendIssue(string current, string issue) => string.IsNullOrWhiteSpace(current) ? issue : current + " | " + issue;
    private static string ShortList(List<string> values) => string.Join("، ", values.Take(5)) + (values.Count > 5 ? " و موارد دیگر" : "");

    private static int? ColumnIndex(string? cellReference)
    {
        if (string.IsNullOrWhiteSpace(cellReference)) return null;
        int result = 0, found = 0;
        foreach (char c in cellReference)
        {
            if (!((c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z'))) break;
            char upper = char.ToUpperInvariant(c);
            result = result * 26 + (upper - 'A' + 1);
            found++;
        }
        return found == 0 ? null : result - 1;
    }

    private static string ResolvePackagePath(string basePart, string target)
    {
        string combined = target.StartsWith('/') ? target.TrimStart('/') : Path.GetDirectoryName(basePart)!.Replace('\\', '/') + "/" + target;
        var stack = new List<string>();
        foreach (string part in combined.Split('/'))
        {
            if (part.Length == 0 || part == ".") continue;
            if (part == "..") { if (stack.Count > 0) stack.RemoveAt(stack.Count - 1); }
            else stack.Add(part);
        }
        return string.Join('/', stack);
    }

    private static XDocument ReadXml(ZipArchive archive, string entryName)
    {
        ZipArchiveEntry entry = archive.GetEntry(entryName) ?? throw new InvalidDataException($"بخش {entryName} در فایل Excel وجود ندارد.");
        using Stream stream = entry.Open();
        return XDocument.Load(stream);
    }

    private static void WriteXml(ZipArchive archive, string entryName, XDocument document)
    {
        ZipArchiveEntry entry = archive.CreateEntry(entryName, CompressionLevel.Optimal);
        using Stream stream = entry.Open();
        using XmlWriter writer = XmlWriter.Create(stream, new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = true });
        document.Save(writer);
    }

    private static void WriteWorksheet(ZipArchive archive, string path, List<List<string>> rows)
    {
        var sheetData = new XElement(MainNs + "sheetData");
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++)
        {
            var row = new XElement(MainNs + "row", new XAttribute("r", rowIndex + 1));
            for (int columnIndex = 0; columnIndex < rows[rowIndex].Count; columnIndex++)
            {
                string value = rows[rowIndex][columnIndex] ?? "";
                if (value.Length == 0) continue;
                row.Add(new XElement(MainNs + "c",
                    new XAttribute("r", ColumnName(columnIndex) + (rowIndex + 1)),
                    new XAttribute("t", "inlineStr"),
                    new XElement(MainNs + "is", new XElement(MainNs + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), value))));
            }
            sheetData.Add(row);
        }
        WriteXml(archive, path, new XDocument(new XElement(MainNs + "worksheet", sheetData)));
    }

    private static string ColumnName(int zeroBased)
    {
        int value = zeroBased + 1;
        var name = new StringBuilder();
        while (value > 0)
        {
            value--;
            name.Insert(0, (char)('A' + value % 26));
            value /= 26;
        }
        return name.ToString();
    }
}

internal static class LocalData
{
    private static readonly string Root = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "YarBotNobat");
    private static readonly string ProfilesFile = Path.Combine(Root, "profiles.dat");
    private static readonly string LogFile = Path.Combine(Root, "activity.log");
    public static string ReceiptsFolder => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "YarBotNobat", "Receipts");
    public static string RootFolder => Root;

    public static void Initialize()
    {
        Directory.CreateDirectory(Root);
        Directory.CreateDirectory(ReceiptsFolder);
    }

    public static List<ApplicantProfile> LoadProfiles()
    {
        if (!File.Exists(ProfilesFile)) return [];
        try
        {
            byte[] encrypted = File.ReadAllBytes(ProfilesFile);
            byte[] plain = ProtectedData.Unprotect(encrypted, null, DataProtectionScope.CurrentUser);
            List<ApplicantProfile> profiles = JsonSerializer.Deserialize<List<ApplicantProfile>>(plain, new JsonSerializerOptions { PropertyNameCaseInsensitive = true }) ?? [];
            foreach (ApplicantProfile profile in profiles)
            {
                profile.Values = new Dictionary<string, string>(profile.Values ?? new(), StringComparer.OrdinalIgnoreCase);
                if (string.IsNullOrWhiteSpace(profile.Status)) profile.Status = "پیش‌نویس";
                if (string.IsNullOrWhiteSpace(profile.CreatedAt)) profile.CreatedAt = DateTime.Now.ToString("O");
            }
            return profiles;
        }
        catch (Exception ex) when (ex is CryptographicException or JsonException or IOException)
        {
            Log("خطا", "خواندن پرونده‌های ذخیره‌شده انجام نشد: " + ex.Message);
            return [];
        }
    }

    private static void ValidateExistingProfilesFile()
    {
        if (!File.Exists(ProfilesFile)) return;

        try
        {
            byte[] encrypted = File.ReadAllBytes(ProfilesFile);
            byte[] plain = ProtectedData.Unprotect(encrypted, null, DataProtectionScope.CurrentUser);
            List<ApplicantProfile>? existingProfiles = JsonSerializer.Deserialize<List<ApplicantProfile>>(plain,
                new JsonSerializerOptions { PropertyNameCaseInsensitive = true });
            if (existingProfiles == null || existingProfiles.Any(profile => profile == null))
                throw new JsonException("ساختار فایل پرونده‌ها معتبر نیست یا شامل پرونده خالی است.");
        }
        catch (Exception ex) when (ex is CryptographicException or JsonException or IOException or UnauthorizedAccessException)
        {
            Log("خطای حفاظت اطلاعات", "ذخیره متوقف شد؛ فایل فعلی پرونده‌ها قابل خواندن نیست و برای جلوگیری از بازنویسی اطلاعات حفظ شد: " + ex.Message);
            throw new InvalidDataException("فایل پرونده‌های قبلی قابل خواندن نیست؛ برای جلوگیری از حذف اطلاعات، ذخیره انجام نشد. فایل اصلی را حفظ و نسخه پشتیبان را بررسی کنید.", ex);
        }
    }

    public static void SaveProfiles(List<ApplicantProfile> profiles)
    {
        ArgumentNullException.ThrowIfNull(profiles);
        Directory.CreateDirectory(Root);

        // Never replace an existing store unless its encrypted contents can still be read.
        // This protects applicant data when LoadProfiles had to fall back to an empty list.
        ValidateExistingProfilesFile();

        string backup = ProfilesFile + ".bak";
        if (File.Exists(ProfilesFile))
            File.Copy(ProfilesFile, backup, true);

        foreach (ApplicantProfile p in profiles) p.UpdatedAt = DateTime.Now.ToString("O");
        byte[] plain = JsonSerializer.SerializeToUtf8Bytes(profiles);
        byte[] encrypted = ProtectedData.Protect(plain, null, DataProtectionScope.CurrentUser);
        string temp = ProfilesFile + ".tmp";
        try
        {
            File.WriteAllBytes(temp, encrypted);
            File.Move(temp, ProfilesFile, true);
        }
        finally
        {
            try { if (File.Exists(temp)) File.Delete(temp); }
            catch (Exception ex) { Log("هشدار ذخیره", "پاک‌سازی فایل موقت پرونده‌ها ناموفق بود: " + ex.Message); }
        }
    }

    public static void Log(string category, string message)
    {
        try
        {
            string clean = message.Replace('\r', ' ').Replace('\n', ' ');
            File.AppendAllText(LogFile, $"{DateTime.Now:yyyy-MM-dd HH:mm:ss}\t{category}\t{clean}{Environment.NewLine}", Encoding.UTF8);
        }
        catch { }
    }

    public static string[] ReadRecentLogs(int maxLines = 500)
    {
        if (!File.Exists(LogFile)) return [];
        try { return File.ReadLines(LogFile, Encoding.UTF8).TakeLast(maxLines).Reverse().ToArray(); }
        catch { return []; }
    }
}


internal sealed class YarBotAppSettings
{
    // Resolve the current Windows user's Desktop instead of hard-coding another account name.
    public string ScreenshotVbsPath { get; set; } = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory), "Run.vbs");
    public bool AutoRunScreenshotWhenCaptchaOpens { get; set; } = true;
    // One-time migration prevents overwriting a path the user later selects in Settings.
    public bool ScreenshotVbsDefaultPathMigrated { get; set; }
    // The queue may click the portal's official Submit button once to expose CAPTCHA;
    // CAPTCHA completion and the resulting user decision remain manual.
    public bool AutoQueueEnabled { get; set; } = false;
    // A Mashhad queue waits for its daily start time in Tehran time.
    public bool MashhadQueueMode { get; set; } = false;
    public DateTime? MashhadScheduledStartUtc { get; set; }
    // Legacy marker retained for settings compatibility.
    public bool MashhadStartReached { get; set; } = false;
    // Tehran-local date of the last daily Mashhad start, formatted yyyy-MM-dd.
    public string MashhadLastStartedLocalDate { get; set; } = "";
    // Start the app in the notification area after the current Windows user signs in.
    public bool StartWithWindows { get; set; } = true;
    // Persisted so a restart never silently starts a second applicant while one is awaiting review.
    public string ActiveApplicantId { get; set; } = "";
}

internal static class AppSettingsStore
{
    private static string SettingsFile => Path.Combine(LocalData.RootFolder, "app-settings.json");

    public static YarBotAppSettings Load()
    {
        try
        {
            if (!File.Exists(SettingsFile)) return new YarBotAppSettings();
            return JsonSerializer.Deserialize<YarBotAppSettings>(File.ReadAllText(SettingsFile, Encoding.UTF8))
                   ?? new YarBotAppSettings();
        }
        catch (Exception ex) when (ex is IOException or JsonException or UnauthorizedAccessException)
        {
            LocalData.Log("تنظیمات", "خواندن تنظیمات ابزار اسکرین‌شات ناموفق بود: " + ex.Message);
            return new YarBotAppSettings();
        }
    }

    public static void Save(YarBotAppSettings settings)
    {
        Directory.CreateDirectory(LocalData.RootFolder);
        string temporary = SettingsFile + ".tmp";
        File.WriteAllText(temporary, JsonSerializer.Serialize(settings, new JsonSerializerOptions { WriteIndented = true }), new UTF8Encoding(false));
        File.Move(temporary, SettingsFile, true);
    }
}

internal sealed class ProfileEditorForm : Form
{
    private readonly ApplicantProfile profile;
    private readonly Dictionary<string, Control> inputs = new(StringComparer.OrdinalIgnoreCase);
    private readonly TextBox documentBox = new() { Dock = DockStyle.Fill, ReadOnly = true };
    private readonly TextBox noteBox = new() { Dock = DockStyle.Fill, Multiline = true, ScrollBars = ScrollBars.Vertical, Height = 88, BorderStyle = BorderStyle.FixedSingle };
    private readonly ComboBox statusBox = new() { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList };
    public ApplicantProfile Result => profile;

    public ProfileEditorForm(ApplicantProfile? source)
    {
        profile = source == null ? new ApplicantProfile() : new ApplicantProfile
        {
            Id = source.Id,
            Values = new Dictionary<string, string>(source.Values, StringComparer.OrdinalIgnoreCase),
            DocumentPath = source.DocumentPath,
            Status = source.Status,
            ReceiptFolder = source.ReceiptFolder,
            CreatedAt = source.CreatedAt,
            UpdatedAt = source.UpdatedAt,
            AttemptCount = source.AttemptCount,
            LastAttemptAt = source.LastAttemptAt,
            LastError = source.LastError,
            LastResult = source.LastResult,
            Note = source.Note
        };
        Text = source == null ? "ثبت پرونده متقاضی" : "ویرایش پرونده متقاضی";
        Width = 980; Height = 900; MinimumSize = new Size(820, 700);
        StartPosition = FormStartPosition.CenterParent;
        RightToLeft = RightToLeft.Yes; RightToLeftLayout = true;
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = AppTheme.Body; BackColor = AppTheme.Background;
        BuildForm();
    }

    private void BuildForm()
    {
        var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3, Padding = new Padding(16), BackColor = AppTheme.Background };
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 70));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 62));
        Controls.Add(root);
        root.Controls.Add(new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = AppTheme.Surface,
            Padding = new Padding(14),
            Controls = { new Label { Text = "پرونده متقاضی", Font = new Font("Segoe UI", 14, FontStyle.Bold), ForeColor = AppTheme.Text, Dock = DockStyle.Top, Height = 27 }, new Label { Text = "اطلاعات را دقیقاً مطابق مدرک هویتی وارد کنید. ذخیره این فرم به‌معنای ارسال درخواست نیست.", Font = AppTheme.Small, ForeColor = AppTheme.Muted, Dock = DockStyle.Bottom, Height = 22 } }
        }, 0, 0);

        var scroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = AppTheme.Surface, Padding = new Padding(18) };
        root.Controls.Add(scroll, 0, 1);
        var table = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 2, RightToLeft = RightToLeft.Yes, Padding = new Padding(8) };
        table.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 245));
        table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        scroll.Controls.Add(table);
        string currentSection = "";

        foreach (FieldDefinition def in FormSchema.Fields)
        {
            string section = GetFieldSection(def.Name);
            if (!string.Equals(section, currentSection, StringComparison.Ordinal))
            {
                currentSection = section;
                var sectionHeader = new Panel { Dock = DockStyle.Fill, Height = 34, BackColor = AppTheme.PrimarySoft, Margin = new Padding(2, 14, 2, 5) };
                sectionHeader.Controls.Add(new Label { Text = section, Dock = DockStyle.Fill, ForeColor = AppTheme.PrimaryDark, Font = new Font("Segoe UI", 10, FontStyle.Bold), TextAlign = ContentAlignment.MiddleRight, Padding = new Padding(10, 0, 10, 0) });
                table.Controls.Add(sectionHeader, 0, table.RowCount);
                table.SetColumnSpan(sectionHeader, 2);
                table.RowStyles.Add(new RowStyle(SizeType.Absolute, 40));
                table.RowCount++;
            }
            Control input;
            if (def.Kind == "select")
            {
                var combo = new ComboBox { Dock = DockStyle.Fill, Height = 36, Margin = new Padding(6, 5, 6, 5), DropDownStyle = ComboBoxStyle.DropDownList, Font = AppTheme.Body, FlatStyle = FlatStyle.Flat, IntegralHeight = false, BackColor = Color.White };
                combo.Items.Add(new FormChoice("انتخاب کنید", ""));
                if (def.Choices != null) combo.Items.AddRange(def.Choices);
                combo.SelectedIndex = 0;
                input = combo;
            }
            else if (def.Kind == "date")
            {
                input = new DateTimePicker
                {
                    Dock = DockStyle.Fill,
                    Format = DateTimePickerFormat.Custom,
                    CustomFormat = "yyyy-MM-dd",
                    ShowCheckBox = true,
                    Checked = false,
                    Font = AppTheme.Body,
                    Margin = new Padding(6, 5, 6, 5),
                    CalendarForeColor = AppTheme.Text
                };
            }
            else
            {
                var textInput = new TextBox { Dock = DockStyle.Fill, Font = AppTheme.Body, BorderStyle = BorderStyle.FixedSingle, Multiline = def.Kind == "multiline", Height = def.Kind == "multiline" ? 86 : 35, MinimumSize = new Size(0, def.Kind == "multiline" ? 76 : 33), ScrollBars = def.Kind == "multiline" ? ScrollBars.Vertical : ScrollBars.None, Margin = new Padding(6, 5, 6, 5), BackColor = Color.White };
                textInput.PlaceholderText = def.Name switch
                {
                    "date_of_birth" => "مثال: 1995/08/21",
                    "phone_number" => "شماره تماس با پیش‌شماره کشور",
                    "last_return_date_to_afghanistan" => "YYYY-MM-DD",
                    "foreign_document_number" => "شماره سند را دقیق وارد کنید",
                    "email_address" => "example@email.com",
                    _ => ""
                };
                input = textInput;
            }
            inputs[def.Name] = input;
            if (profile.Values.TryGetValue(def.Name, out string? current)) SetValue(input, current);
            if (input is ComboBox existingCombo && profile.Values.TryGetValue("__label:" + def.Name, out string? selectedLabel))
                SetChoiceByLabel(existingCombo, selectedLabel);
            var fieldLabel = new Label { Text = def.Caption + (def.Required ? "  *" : "  (اختیاری)"), Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleRight, AutoSize = true, ForeColor = def.Required ? AppTheme.Text : AppTheme.Muted, Font = def.Required ? new Font("Segoe UI", 9.5f, FontStyle.Bold) : AppTheme.Body, Padding = new Padding(4) };
            table.Controls.Add(fieldLabel, 0, table.RowCount);
            table.Controls.Add(input, 1, table.RowCount);
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.RowCount++;
        }

        documentBox.Text = profile.DocumentPath;
        var filePanel = new Panel { Dock = DockStyle.Fill, Height = 42, MinimumSize = new Size(0, 40), Margin = new Padding(6, 5, 6, 5) };
        var browse = StyledButton("انتخاب فایل تذکره", true, 150);
        browse.Dock = DockStyle.Right;
        browse.AccessibleName = "انتخاب فایل تذکره متقاضی";
        browse.Click += (_, _) =>
        {
            using var dialog = new OpenFileDialog { Title = "انتخاب فایل تذکره", Filter = "فایل‌های تصویر و PDF|*.jpg;*.jpeg;*.png;*.pdf|همه فایل‌ها|*.*" };
            if (dialog.ShowDialog(this) == DialogResult.OK) { profile.DocumentPath = dialog.FileName; documentBox.Text = dialog.FileName; }
        };
        documentBox.BorderStyle = BorderStyle.FixedSingle;
        documentBox.RightToLeft = RightToLeft.No;
        documentBox.BackColor = AppTheme.SurfaceAlt;
        documentBox.PlaceholderText = "هنوز فایلی انتخاب نشده است";
        filePanel.Controls.Add(documentBox); filePanel.Controls.Add(browse);
        AddRow(table, "فایل تذکره", filePanel);

        noteBox.Text = profile.Note;
        noteBox.MinimumSize = new Size(0, 104);
        noteBox.Margin = new Padding(6, 5, 6, 5);
        noteBox.Font = AppTheme.Body;
        AddRow(table, "یادداشت پرونده", noteBox);

        statusBox.Items.AddRange(["پیش‌نویس", "در انتظار", "در صف", "در حال تکمیل", "آماده تأیید", "نیازمند بررسی", "رسید ذخیره شد"]);
        statusBox.SelectedItem = statusBox.Items.Contains(profile.Status) ? profile.Status : "پیش‌نویس";
        statusBox.Font = AppTheme.Body;
        statusBox.FlatStyle = FlatStyle.Flat;
        statusBox.Margin = new Padding(6, 5, 6, 5);
        AddRow(table, "وضعیت پرونده", statusBox);

        var actions = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(2), WrapContents = false };
        var save = StyledButton("ذخیره پرونده", true, 150);
        save.DialogResult = DialogResult.OK;
        save.Click += (_, _) =>
        {
            profile.Values.Clear();
            foreach (var item in inputs)
            {
                profile.Values[item.Key] = ReadValue(item.Value);
                if (item.Value is ComboBox combo && combo.SelectedItem is FormChoice choice && !string.IsNullOrWhiteSpace(choice.Value))
                    profile.Values["__label:" + item.Key] = choice.Label;
            }
            profile.Note = noteBox.Text.Trim();
            profile.Status = statusBox.SelectedItem?.ToString() ?? "پیش‌نویس";
            List<string> missing = FormSchema.Fields.Where(x => x.Required && string.IsNullOrWhiteSpace(profile.Values.GetValueOrDefault(x.Name))).Select(x => x.Caption).ToList();
            string birthDate = NormalizeDigitsForForm(profile.Values.GetValueOrDefault("date_of_birth", "").Trim());
            profile.Values["date_of_birth"] = birthDate;
            if (!string.IsNullOrWhiteSpace(birthDate) && !DateTime.TryParseExact(birthDate, ["yyyy/MM/dd", "yyyy-M-d", "yyyy-MM-dd"], CultureInfo.InvariantCulture, DateTimeStyles.None, out _))
                missing.Add("قالب تاریخ تولد باید YYYY/MM/DD باشد");
            string email = profile.Values.GetValueOrDefault("email_address", "");
            if (!string.IsNullOrWhiteSpace(email) && !System.Net.Mail.MailAddress.TryCreate(email, out _))
                missing.Add("قالب ایمیل معتبر نیست");
            string children = NormalizeDigitsForForm(profile.Values.GetValueOrDefault("Number_of_children", ""));
            if (!string.IsNullOrWhiteSpace(children))
            {
                if (!int.TryParse(children, NumberStyles.Integer, CultureInfo.InvariantCulture, out int childCount) || childCount < 0)
                    missing.Add("تعداد اعضای فامیل باید عدد صفر یا بیشتر باشد");
                else
                    profile.Values["Number_of_children"] = childCount.ToString(CultureInfo.InvariantCulture);
            }
            if (string.IsNullOrWhiteSpace(profile.DocumentPath) || !File.Exists(profile.DocumentPath)) missing.Add("فایل معتبر تذکره");
            if (missing.Count > 0)
            {
                DialogResult answer = MessageBox.Show("موارد ناقص:\n" + string.Join("، ", missing) + "\n\nپرونده به‌صورت پیش‌نویس ذخیره شود؟", "بررسی پرونده", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                if (answer != DialogResult.Yes) DialogResult = DialogResult.None;
                else profile.Status = "پیش‌نویس";
            }
        };
        var cancel = StyledButton("انصراف", false, 110); cancel.DialogResult = DialogResult.Cancel;
        actions.Controls.Add(save); actions.Controls.Add(cancel);
        root.Controls.Add(actions, 0, 2);
        AcceptButton = save; CancelButton = cancel;
    }

    private static string NormalizeDigitsForForm(string value)
    {
        const string persian = "۰۱۲۳۴۵۶۷۸۹";
        const string arabic = "٠١٢٣٤٥٦٧٨٩";
        var builder = new StringBuilder(value.Length);
        foreach (char character in value)
        {
            int index = persian.IndexOf(character);
            if (index >= 0) builder.Append((char)('0' + index));
            else
            {
                index = arabic.IndexOf(character);
                builder.Append(index >= 0 ? (char)('0' + index) : character);
            }
        }
        return builder.ToString();
    }

    private static void AddRow(TableLayoutPanel table, string caption, Control input)
    {
        table.Controls.Add(new Label { Text = caption, Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleRight, ForeColor = AppTheme.Text, Font = new Font("Segoe UI", 9.5f, FontStyle.Bold), Padding = new Padding(4) }, 0, table.RowCount);
        table.Controls.Add(input, 1, table.RowCount);
        table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        table.RowCount++;
    }

    private static string GetFieldSection(string fieldName) => fieldName switch
    {
        "name" or "surname" or "fathers_name" or "grandfathers_name" or "mothers_name" => "۱. مشخصات هویتی",
        "date_of_birth" or "gender" or "occupation" or "religion" or "country" or "province" or "city" => "۲. تولد و مشخصات فردی",
        "duration_of_residence_abroad" or "last_return_date_to_afghanistan" or "current_residenced" => "۳. اطلاعات محل سکونت",
        "Number_of_children" or "Ch_names" or "marital_status" => "۴. اطلاعات خانواده",
        "mother_tongue" or "thumbprint" or "phone_number" or "email_address" or "post_address" => "۵. زبان و اطلاعات تماس",
        _ => "۶. محل ثبت‌نام و مدارک"
    };

    private static void SetValue(Control control, string value)
    {
        if (control is TextBox text) text.Text = value;
        else if (control is DateTimePicker datePicker)
        {
            string[] formats = ["yyyy-MM-dd", "yyyy/MM/dd", "yyyy-M-d", "yyyy/M/d"];
            if (DateTime.TryParseExact(value, formats, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime parsed))
            {
                datePicker.Value = parsed;
                datePicker.Checked = true;
            }
        }
        else if (control is ComboBox combo)
            for (int i = 0; i < combo.Items.Count; i++)
                if (combo.Items[i] is FormChoice choice && choice.Value == value) { combo.SelectedIndex = i; break; }
    }

    private static void SetChoiceByLabel(ComboBox combo, string label)
    {
        for (int i = 0; i < combo.Items.Count; i++)
            if (combo.Items[i] is FormChoice choice && string.Equals(choice.Label, label, StringComparison.Ordinal))
            { combo.SelectedIndex = i; break; }
    }

    private static string ReadValue(Control control) => control switch
    {
        TextBox text => text.Text.Trim(),
        DateTimePicker datePicker when datePicker.Checked => datePicker.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
        ComboBox combo when combo.SelectedItem is FormChoice choice => choice.Value,
        _ => ""
    };

    private static Button StyledButton(string text, bool primary, int width)
    {
        var button = new Button { Text = text, Width = width, Height = 38, FlatStyle = FlatStyle.Flat, BackColor = primary ? AppTheme.Primary : Color.White, ForeColor = primary ? Color.White : AppTheme.Text, Font = new Font("Segoe UI", 9, FontStyle.Bold), Cursor = Cursors.Hand };
        button.FlatAppearance.BorderSize = primary ? 0 : 1;
        button.FlatAppearance.BorderColor = AppTheme.Border;
        return button;
    }
}

internal sealed class ExcelImportPreviewForm : Form
{
    private readonly DataGridView previewGrid = new() { Dock = DockStyle.Fill, ReadOnly = true, AllowUserToAddRows = false, AllowUserToDeleteRows = false, AllowUserToResizeRows = false, AutoGenerateColumns = false, AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, RowHeadersVisible = false, SelectionMode = DataGridViewSelectionMode.FullRowSelect, MultiSelect = false, BackgroundColor = Color.White, BorderStyle = BorderStyle.None, RightToLeft = RightToLeft.Yes, EnableHeadersVisualStyles = false };

    public ExcelImportPreviewForm(ExcelImportReport report, string filePath)
    {
        Text = "پیش‌نمایش ورود پرونده از Excel";
        Width = 1120; Height = 760; MinimumSize = new Size(900, 620);
        StartPosition = FormStartPosition.CenterParent;
        RightToLeft = RightToLeft.Yes; RightToLeftLayout = true;
        AutoScaleMode = AutoScaleMode.Dpi;
        BackColor = AppTheme.Background;
        Font = AppTheme.Body;

        var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3, Padding = new Padding(16), BackColor = AppTheme.Background };
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 118));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 66));
        Controls.Add(root);

        var top = new Panel { Dock = DockStyle.Fill, BackColor = AppTheme.Surface, Padding = new Padding(16) };
        top.Paint += (_, e) => DrawBorder(top, e.Graphics);
        top.Controls.Add(new Label { Text = "پیش‌نمایش پرونده‌های قابل ورود", Font = new Font("Segoe UI", 13, FontStyle.Bold), ForeColor = AppTheme.Text, AutoSize = true, Location = new Point(16, 12) });
        top.Controls.Add(new Label { Text = $"فایل: {Path.GetFileName(filePath)}  |  برگه: {report.SourceSheetName}  |  سطر سرستون: {report.HeaderRowNumber}  |  {report.MatchedColumnCount} ستون شناسایی شد", Font = AppTheme.Small, ForeColor = AppTheme.Muted, AutoSize = false, AutoEllipsis = true, Size = new Size(1035, 24), Location = new Point(18, 42), Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right });
        var stats = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 42, FlowDirection = FlowDirection.RightToLeft, WrapContents = false, BackColor = AppTheme.Surface };
        stats.Controls.Add(Stat("پرونده‌های جدید", report.Profiles.Count, AppTheme.Primary));
        stats.Controls.Add(Stat("ناقص / پیش‌نویس", report.RowWarnings.Count, AppTheme.Amber));
        stats.Controls.Add(Stat("تکراری ردشده", report.DuplicateRows, AppTheme.Red));
        stats.Controls.Add(Stat("ردیف خالی", report.EmptyRows, AppTheme.Muted));
        top.Controls.Add(stats);
        root.Controls.Add(top, 0, 0);

        StyleGrid(previewGrid);
        AddColumn("Name", "نام", 14);
        AddColumn("Surname", "تخلص", 13);
        AddColumn("Phone", "تلفن", 14);
        AddColumn("Place", "محل", 10);
        AddColumn("Status", "وضعیت", 14);
        AddColumn("Document", "فایل تذکره", 20);
        AddColumn("Note", "یادداشت پرونده", 18);
        AddColumn("Issue", "نقص / خطا", 28);
        previewGrid.DataSource = report.Profiles.Take(150).Select(p => new
        {
            Name = p.Get("name"),
            Surname = p.Get("surname"),
            Phone = p.Get("phone_number"),
            Place = p.Get("team") == "team2" ? "زاهدان" : p.Get("team") == "team3" ? "مشهد" : "—",
            Status = p.Status,
            Document = string.IsNullOrWhiteSpace(p.DocumentPath) ? "انتخاب نشده" : Path.GetFileName(p.DocumentPath),
            Note = Short(p.Note, 110),
            Issue = Short(p.LastError, 130)
        }).ToList();
        root.Controls.Add(previewGrid, 0, 1);

        var bottom = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, WrapContents = false, BackColor = AppTheme.Background, Padding = new Padding(0, 8, 0, 0) };
        var accept = new Button { Text = $"تأیید و ورود {report.Profiles.Count:N0} پرونده", Width = 210, Height = 42, BackColor = AppTheme.Green, ForeColor = Color.White, FlatStyle = FlatStyle.Flat, Font = new Font("Segoe UI", 9.5f, FontStyle.Bold), DialogResult = DialogResult.OK, Cursor = Cursors.Hand };
        accept.FlatAppearance.BorderSize = 0;
        var cancel = new Button { Text = "انصراف", Width = 112, Height = 42, BackColor = Color.White, ForeColor = AppTheme.Text, FlatStyle = FlatStyle.Flat, Font = new Font("Segoe UI", 9.5f, FontStyle.Bold), DialogResult = DialogResult.Cancel, Cursor = Cursors.Hand };
        cancel.FlatAppearance.BorderColor = AppTheme.Border;
        bottom.Controls.Add(accept); bottom.Controls.Add(cancel);
        root.Controls.Add(bottom, 0, 2);
        AcceptButton = accept; CancelButton = cancel;

        void AddColumn(string name, string header, float weight)
        {
            previewGrid.Columns.Add(new DataGridViewTextBoxColumn { Name = name, DataPropertyName = name, HeaderText = header, FillWeight = weight, SortMode = DataGridViewColumnSortMode.Automatic });
        }
    }

    private static Control Stat(string title, int value, Color accent)
    {
        var panel = new Panel { Width = 180, Height = 38, BackColor = AppTheme.SurfaceAlt, Margin = new Padding(0, 0, 8, 0), Padding = new Padding(8) };
        panel.Controls.Add(new Label { Text = title, AutoSize = true, ForeColor = AppTheme.Muted, Font = AppTheme.Small, Location = new Point(8, 3) });
        panel.Controls.Add(new Label { Text = value.ToString("N0"), AutoSize = true, ForeColor = accent, Font = new Font("Segoe UI", 11, FontStyle.Bold), Location = new Point(135, 2) });
        return panel;
    }

    private static void StyleGrid(DataGridView grid)
    {
        grid.ColumnHeadersHeight = 42;
        grid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(239, 244, 251);
        grid.ColumnHeadersDefaultCellStyle.ForeColor = AppTheme.Text;
        grid.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9, FontStyle.Bold);
        grid.DefaultCellStyle.ForeColor = AppTheme.Text;
        grid.DefaultCellStyle.SelectionBackColor = AppTheme.PrimarySoft;
        grid.DefaultCellStyle.SelectionForeColor = AppTheme.Text;
        grid.DefaultCellStyle.Padding = new Padding(6, 3, 6, 3);
        grid.DefaultCellStyle.WrapMode = DataGridViewTriState.True;
        grid.AlternatingRowsDefaultCellStyle.BackColor = AppTheme.SurfaceAlt;
        grid.AlternatingRowsDefaultCellStyle.WrapMode = DataGridViewTriState.True;
        grid.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.DisplayedCellsExceptHeaders;
        grid.RowTemplate.Height = 40;
        grid.GridColor = AppTheme.Border;
    }

    private static void DrawBorder(Control panel, Graphics graphics)
    {
        using var pen = new Pen(AppTheme.Border);
        graphics.DrawRectangle(pen, 0, 0, Math.Max(0, panel.Width - 1), Math.Max(0, panel.Height - 1));
    }

    private static string Short(string value, int max) => value.Length <= max ? value : value[..max] + "…";
}

internal sealed class MainForm : Form
{
    private const string OfficialUrl = "https://ivsf.gsia.gov.af/appointment_form";
    private const string ReceiptPath = "/appointmetn_teckit";
    private const uint EsContinuous = 0x80000000;
    private const uint EsSystemRequired = 0x00000001;
    private const int AvailabilityProbeIntervalSeconds = 30;
    private const int SubmissionResultProbeIntervalSeconds = 2;
    private const int SubmissionResultTimeoutSeconds = 90;
    private const int RefreshAfterAvailabilityChecks = 10;
    private const byte VkLWin = 0x5B;
    private const byte VkR = 0x52;
    private const byte VkControl = 0x11;
    private const byte VkA = 0x41;
    private const byte VkBackspace = 0x08;
    private const byte VkEnter = 0x0D;
    private const uint KeyeventfKeyup = 0x0002;
    private const uint InputKeyboard = 1;
    private const uint KeyeventfUnicode = 0x0004;
    [DllImport("kernel32.dll")] private static extern uint SetThreadExecutionState(uint esFlags);
    [DllImport("user32.dll", SetLastError = true)]
    private static extern void keybd_event(byte virtualKey, byte scanCode, uint flags, UIntPtr extraInfo);
    [DllImport("user32.dll", SetLastError = true)]
    private static extern uint SendInput(uint inputCount, INPUT[] inputs, int inputSize);

    [StructLayout(LayoutKind.Sequential)]
    private struct INPUT
    {
        public uint type;
        public InputUnion union;
    }

    [StructLayout(LayoutKind.Explicit)]
    private struct InputUnion
    {
        [FieldOffset(0)] public KEYBDINPUT keyboard;
        [FieldOffset(0)] public MOUSEINPUT mouse;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct KEYBDINPUT
    {
        public ushort virtualKey;
        public ushort scanCode;
        public uint flags;
        public uint time;
        public UIntPtr extraInfo;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct MOUSEINPUT
    {
        public int dx;
        public int dy;
        public uint mouseData;
        public uint flags;
        public uint time;
        public UIntPtr extraInfo;
    }

    private readonly bool startHidden;
    private readonly DataGridView applicantsGrid = CreateGrid();
    private readonly DataGridView queueGrid = CreateGrid();
    private readonly DataGridView receiptsGrid = CreateGrid();
    private readonly DataGridView logsGrid = CreateGrid();
    private readonly WebView2 browser = new() { Dock = DockStyle.Fill };
    private readonly Panel pageHost = new() { Dock = DockStyle.Fill, BackColor = AppTheme.Background };
    private readonly Dictionary<string, Control> pageCache = new(StringComparer.OrdinalIgnoreCase);
    private Label dashboardBrowserStatus = new() { AutoSize = true, Font = new Font("Segoe UI", 10, FontStyle.Bold), ForeColor = AppTheme.Amber };
    private readonly Label headerTitle = new() { AutoSize = true, Font = new Font("Segoe UI", 17, FontStyle.Bold), ForeColor = AppTheme.Text };
    private readonly Label headerSubtitle = new() { AutoSize = true, Font = AppTheme.Small, ForeColor = AppTheme.Muted };
    private readonly Label globalStatus = new() { AutoSize = true, ForeColor = AppTheme.Green, Font = new Font("Segoe UI", 9, FontStyle.Bold) };
    private readonly Label browserStatus = new() { AutoSize = true, ForeColor = AppTheme.Muted, Font = AppTheme.Small, Padding = new Padding(8, 10, 8, 0) };
    private readonly Label monitorStatus = new() { AutoSize = true, ForeColor = AppTheme.Green, Font = new Font("Segoe UI", 10, FontStyle.Bold) };
    private readonly TextBox searchBox = new() { Width = 255, Height = 34, PlaceholderText = "جست‌وجو در نام، تلفن، سند یا یادداشت...", Font = AppTheme.Body, BorderStyle = BorderStyle.FixedSingle };
    private readonly ComboBox applicantStatusFilter = new() { Width = 205, Height = 34, DropDownStyle = ComboBoxStyle.DropDownList, Font = AppTheme.Body, FlatStyle = FlatStyle.Flat, BackColor = Color.White };
    private readonly Label applicantsSummaryLabel = new() { AutoSize = true, Font = new Font("Segoe UI", 9, FontStyle.Bold), ForeColor = AppTheme.Text };
    private readonly CheckBox startupCheck = new() { Text = "اجرای خودکار هنگام ورود به ویندوز", AutoSize = true, ForeColor = AppTheme.Text, Font = AppTheme.Body };
    private readonly TextBox screenshotVbsPathBox = new() { Font = AppTheme.Body, BorderStyle = BorderStyle.FixedSingle, RightToLeft = RightToLeft.No };
    private readonly CheckBox autoRunScreenshotCheck = new() { Text = "اجرای خودکار اسکرین‌شات پس از کلیک دکمه رسمی", AutoSize = true, ForeColor = AppTheme.Text, Font = AppTheme.Body };
    private readonly Button autoQueueToggleButton = new() { Width = 185, Height = 38, FlatStyle = FlatStyle.Flat, Font = new Font("Segoe UI", 9, FontStyle.Bold), ForeColor = Color.White, Cursor = Cursors.Hand };
    private readonly Label queueRuntimeLabel = new() { AutoSize = true, ForeColor = AppTheme.Green, Font = AppTheme.Small };
    private YarBotAppSettings appSettings = new();
    private bool screenshotHelperLaunchedForCurrentCaptcha;
    private bool queueProcessingBusy;
    private DateTime lastAvailabilityProbeUtc = DateTime.MinValue;
    private int unavailableCheckCount;
    private string lastAvailabilityLogState = "";
    private DateTime lastAvailabilitySummaryLogUtc = DateTime.MinValue;
    private DateTime submissionFlowOpenedUtc = DateTime.MinValue;
    private DateTime submissionResultWaitStartedUtc = DateTime.MinValue;
    private bool captchaTimeoutNotified;
    private DateTime lastPowerRequestUtc = DateTime.MinValue;
    private readonly NotifyIcon tray = new() { Icon = SystemIcons.Application, Text = "یار بات نوبت", Visible = true };
    private readonly System.Windows.Forms.Timer routeTimer = new() { Interval = 5000 };
    private readonly System.Windows.Forms.Timer clockTimer = new() { Interval = 1000 };
    private readonly System.Windows.Forms.Timer queueTimer = new() { Interval = 2000 };
    private readonly System.Windows.Forms.Timer mashhadScheduleTimer = new() { Interval = 100 };
    private readonly System.Windows.Forms.Timer captchaAlarmTimer = new() { Interval = 2000 };
    private bool webReady;
    private bool isSavingReceipt;
    private bool receiptSavedForCurrentPage;
    private bool receiptReturnNavigationPending;
    private bool exitRequested;
    private string? lastSavedUrl;
    private DateTime receiptRetryAfter = DateTime.MinValue;
    private Guid? activeApplicantId;
    private string currentPage = "dashboard";

    public MainForm(bool hidden)
    {
        startHidden = hidden;
        Text = "یار بات نوبت | مدیریت هوشمند پرونده‌ها | نسخه ۲.۴.۸";
        Width = 1400; Height = 900; MinimumSize = new Size(1040, 690);
        StartPosition = FormStartPosition.CenterScreen;
        RightToLeft = RightToLeft.Yes; RightToLeftLayout = true;
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = AppTheme.Body; BackColor = AppTheme.Background;
        LocalData.Initialize();
        appSettings = AppSettingsStore.Load();
        // Migrate older one-shot Mashhad schedules to a recurring daily schedule.
        // If the previous version had already fired today's event, preserve that
        // fact so restarting cannot trigger a duplicate cycle on the same day.
        if (appSettings.MashhadQueueMode && !appSettings.MashhadScheduledStartUtc.HasValue)
        {
            if (appSettings.MashhadStartReached && string.IsNullOrWhiteSpace(appSettings.MashhadLastStartedLocalDate))
                appSettings.MashhadLastStartedLocalDate = GetTehranDateKey(DateTime.UtcNow);
            appSettings.MashhadScheduledStartUtc = GetNextMashhadStartUtc();
            appSettings.MashhadStartReached = false;
            try { AppSettingsStore.Save(appSettings); }
            catch (Exception ex) { LocalData.Log("زمان‌بندی مشهد", "مهاجرت زمان‌بندی روزانه ذخیره نشد: " + ex.Message); }
        }
        RecoverQueueStateAfterRestart();
        if (appSettings.StartWithWindows && !IsStartupEnabled())
        {
            try
            {
                SetWindowsStartupRegistration(true);
                LocalData.Log("اجرای ۲۴ ساعته", "اجرای خودکار برنامه هنگام ورود ویندوز فعال شد.");
            }
            catch (Exception ex)
            {
                LocalData.Log("خطا", "فعال‌سازی اجرای خودکار ویندوز ناموفق بود: " + ex.Message);
            }
        }
        if (!appSettings.ScreenshotVbsDefaultPathMigrated)
        {
            appSettings.ScreenshotVbsPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory), "Run.vbs");
            appSettings.AutoRunScreenshotWhenCaptchaOpens = true;
            appSettings.ScreenshotVbsDefaultPathMigrated = true;
            try
            {
                AppSettingsStore.Save(appSettings);
                LocalData.Log("تنظیمات", "مسیر Run.vbs روی مسیر اعلام‌شده تنظیم و اجرای خودکار فعال شد: " + appSettings.ScreenshotVbsPath);
            }
            catch (Exception ex)
            {
                LocalData.Log("خطا", "ذخیره مسیر پیش‌فرض Run.vbs ناموفق بود: " + ex.Message);
            }
        }
        else if (string.IsNullOrWhiteSpace(appSettings.ScreenshotVbsPath))
        {
            appSettings.ScreenshotVbsPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory), "Run.vbs");
        }
        autoQueueToggleButton.FlatAppearance.BorderSize = 0;
        autoQueueToggleButton.Click += (_, _) => ToggleAutoQueue();
        BuildShell();
        ConfigureTray();
        routeTimer.Tick += async (_, _) => await CheckReceiptRouteAsync();
        routeTimer.Start();
        clockTimer.Tick += (_, _) => UpdateClock();
        clockTimer.Start();
        queueTimer.Tick += async (_, _) => await AutoQueueTickAsync();
        mashhadScheduleTimer.Tick += (_, _) => CheckMashhadScheduledStart();
        captchaAlarmTimer.Tick += (_, _) => SystemSounds.Exclamation.Play();
        if (appSettings.AutoQueueEnabled)
        {
            queueTimer.Start();
            if (appSettings.MashhadQueueMode)
            {
                if (!appSettings.MashhadScheduledStartUtc.HasValue)
                    appSettings.MashhadScheduledStartUtc = GetNextMashhadStartUtc();
                mashhadScheduleTimer.Start();
            }
        }
        UpdateQueueRuntimeStatus();
        Shown += async (_, _) =>
        {
            if (appSettings.AutoQueueEnabled) KeepWindowsAwake(); else ReleaseWindowsAwake();
            ShowPage("browser");
            await InitializeBrowserAsync();
            if (startHidden) Hide();
        };
        FormClosing += OnFormClosing;
    }

    private void BuildShell()
    {
        var shell = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, RightToLeft = RightToLeft.Yes, BackColor = AppTheme.Background, Padding = new Padding(14) };
        shell.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 238));
        shell.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        Controls.Add(shell);

        var sidebar = BuildSidebar();
        shell.Controls.Add(sidebar, 0, 0);

        var workspace = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2, BackColor = AppTheme.Background, Padding = new Padding(14, 0, 0, 0) };
        workspace.RowStyles.Add(new RowStyle(SizeType.Absolute, 82));
        workspace.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        shell.Controls.Add(workspace, 1, 0);
        workspace.Controls.Add(BuildHeader(), 0, 0);
        workspace.Controls.Add(pageHost, 0, 1);
        ShowPage("dashboard");
    }

    private Control BuildSidebar()
    {
        var panel = new Panel { Dock = DockStyle.Fill, BackColor = AppTheme.Sidebar, Padding = new Padding(12) };
        var brand = new Panel { Dock = DockStyle.Top, Height = 112, BackColor = AppTheme.Sidebar };
        var logo = new Panel { Width = 48, Height = 48, BackColor = AppTheme.Primary, Location = new Point(156, 14) };
        logo.Controls.Add(new Label { Text = "ی", Dock = DockStyle.Fill, ForeColor = Color.White, Font = new Font("Segoe UI", 25, FontStyle.Bold), TextAlign = ContentAlignment.MiddleCenter });
        brand.Controls.Add(logo);
        brand.Controls.Add(new Label { Text = "یار بات نوبت", AutoSize = true, ForeColor = Color.White, Font = new Font("Segoe UI", 17, FontStyle.Bold), Location = new Point(8, 69) });
        brand.Controls.Add(new Label { Text = "مدیریت هوشمند پرونده و نوبت", AutoSize = true, ForeColor = AppTheme.SidebarMuted, Font = AppTheme.Small, Location = new Point(8, 94) });
        var nav = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false, BackColor = AppTheme.Sidebar, Padding = new Padding(0, 8, 0, 0), AutoScroll = true };
        nav.Controls.Add(NavButton("◫   نمای کلی", "dashboard"));
        nav.Controls.Add(NavButton("▤   پرونده متقاضیان", "applicants"));
        nav.Controls.Add(NavButton("⇄   صف پردازش", "queue"));
        nav.Controls.Add(NavButton("◎   پایش و مرورگر", "browser"));
        nav.Controls.Add(NavButton("▣   بایگانی رسیدها", "receipts"));
        nav.Controls.Add(NavButton("≡   گزارش فعالیت", "logs"));
        nav.Controls.Add(NavButton("⚙   تنظیمات", "settings"));

        var footer = new Panel { Dock = DockStyle.Fill, BackColor = AppTheme.Sidebar };
        footer.Controls.Add(new Label { Text = "سامانه هدف", ForeColor = AppTheme.SidebarMuted, Font = AppTheme.Small, AutoSize = true, Location = new Point(8, 6) });
        footer.Controls.Add(new Label { Text = "ivsf.gsia.gov.af", ForeColor = Color.White, Font = new Font("Segoe UI", 10, FontStyle.Bold), AutoSize = true, Location = new Point(8, 27) });
        footer.Controls.Add(new Label { Text = "نسخه ۲.۴.۳", ForeColor = AppTheme.SidebarMuted, Font = new Font("Segoe UI", 8, FontStyle.Regular), AutoSize = true, Location = new Point(8, 49) });

        var sections = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3, BackColor = AppTheme.Sidebar };
        sections.RowStyles.Add(new RowStyle(SizeType.Absolute, 112));
        sections.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        sections.RowStyles.Add(new RowStyle(SizeType.Absolute, 68));
        sections.Controls.Add(brand, 0, 0);
        sections.Controls.Add(nav, 0, 1);
        sections.Controls.Add(footer, 0, 2);
        panel.Controls.Add(sections);
        return panel;
    }

    private Button NavButton(string text, string key)
    {
        var button = new Button { Text = text, Tag = key, Width = 210, Height = 47, FlatStyle = FlatStyle.Flat, TextAlign = ContentAlignment.MiddleRight, Padding = new Padding(12, 0, 12, 0), BackColor = AppTheme.Sidebar, ForeColor = Color.FromArgb(203, 213, 225), Font = new Font("Segoe UI", 9.5f, FontStyle.Bold), Cursor = Cursors.Hand, Margin = new Padding(0, 3, 0, 3) };
        button.FlatAppearance.BorderSize = 0;
        button.FlatAppearance.MouseOverBackColor = Color.FromArgb(30, 48, 77);
        button.Click += (_, _) => ShowPage(key);
        return button;
    }

    private Control BuildHeader()
    {
        var header = new Panel { Dock = DockStyle.Fill, BackColor = AppTheme.Background };
        header.Controls.Add(headerTitle);
        header.Controls.Add(headerSubtitle);
        headerTitle.Location = new Point(0, 8);
        headerSubtitle.Location = new Point(2, 43);
        var actions = new FlowLayoutPanel { FlowDirection = FlowDirection.LeftToRight, WrapContents = false, AutoSize = true, Anchor = AnchorStyles.Top | AnchorStyles.Left };
        var official = MakeButton("بازکردن سامانه رسمی", true, 166, (_, _) => ShowPage("browser"));
        var add = MakeButton("+ متقاضی جدید", false, 142, (_, _) => EditProfile(null));
        actions.Controls.Add(official); actions.Controls.Add(add);
        header.Controls.Add(actions);
        var status = new Panel { Width = 210, Height = 40, Anchor = AnchorStyles.Top | AnchorStyles.Right, BackColor = Color.FromArgb(232, 248, 240), Location = new Point(header.Width - 222, 15) };
        globalStatus.Text = "●  در حال آماده‌سازی مرورگر";
        globalStatus.Dock = DockStyle.Fill;
        globalStatus.TextAlign = ContentAlignment.MiddleCenter;
        status.Controls.Add(globalStatus);
        header.Controls.Add(status);
        void ArrangeHeader()
        {
            status.Left = header.ClientSize.Width - status.Width;
            int safeLeft = Math.Max(300, status.Left - actions.Width - 14);
            actions.Location = new Point(safeLeft, 12);
        }
        header.Resize += (_, _) => ArrangeHeader();
        ArrangeHeader();
        return header;
    }

    private void ShowPage(string key)
    {
        currentPage = key;
        headerTitle.Text = key switch
        {
            "dashboard" => "نمای کلی",
            "applicants" => "مدیریت متقاضیان",
            "queue" => "صف پردازش متقاضیان",
            "browser" => "پایش و فرم رسمی",
            "receipts" => "بایگانی رسیدها",
            "logs" => "گزارش فعالیت",
            "settings" => "تنظیمات برنامه",
            _ => "یار بات نوبت"
        };
        headerSubtitle.Text = key switch
        {
            "dashboard" => "نمای لحظه‌ای پرونده‌ها، رسیدها و وضعیت سامانه",
            "applicants" => "ثبت، ویرایش و نگهداری اطلاعات متقاضیان",
            "queue" => "پردازش کنترل‌شده پرونده‌ها به‌ترتیب، بدون ارسال تکراری",
            "browser" => "مرورگر داخلی برای فرم رسمی و تشخیص صفحه رسید",
            "receipts" => "رسیدهای بایگانی‌شده و فایل‌های قابل مشاهده",
            "logs" => "سوابق خطاها، تغییر وضعیت‌ها و عملیات برنامه",
            "settings" => "راه‌اندازی خودکار و اطلاعات ذخیره‌سازی",
            _ => ""
        };
        StyleNavButtons(key);
        // Keep each page alive. In particular, WebView2 must remain parented even when
        // another page is visible so receipt-navigation events continue to be monitored.
        if (key == "dashboard" && pageCache.TryGetValue("dashboard", out Control? oldDashboard))
        {
            pageHost.Controls.Remove(oldDashboard);
            oldDashboard.Dispose();
            pageCache.Remove("dashboard");
        }
        if (!pageCache.TryGetValue(key, out Control? page))
        {
            page = key switch
            {
                "dashboard" => BuildDashboardPage(),
                "applicants" => BuildApplicantsPage(),
                "queue" => BuildQueuePage(),
                "browser" => BuildBrowserPage(),
                "receipts" => BuildReceiptsPage(),
                "logs" => BuildLogsPage(),
                "settings" => BuildSettingsPage(),
                _ => BuildDashboardPage()
            };
            page.Dock = DockStyle.Fill;
            pageCache[key] = page;
            pageHost.Controls.Add(page);
        }
        foreach (var item in pageCache)
            item.Value.Visible = item.Key.Equals(key, StringComparison.OrdinalIgnoreCase);
        page.BringToFront();
    }

    private void StyleNavButtons(string active)
    {
        var sidebar = FindSidebar();
        if (sidebar == null) return;
        foreach (Button button in FindAll<Button>(sidebar))
        {
            if (button.Tag is not string key) continue;
            bool selected = key == active;
            button.BackColor = selected ? Color.FromArgb(37, 99, 235) : AppTheme.Sidebar;
            button.ForeColor = selected ? Color.White : Color.FromArgb(203, 213, 225);
        }
    }

    private Control? FindSidebar()
    {
        if (Controls.Count == 0 || Controls[0] is not TableLayoutPanel shell) return null;
        return shell.GetControlFromPosition(0, 0);
    }

    private static IEnumerable<T> FindAll<T>(Control parent) where T : Control
    {
        foreach (Control child in parent.Controls)
        {
            if (child is T t) yield return t;
            foreach (T nested in FindAll<T>(child)) yield return nested;
        }
    }

    private Control BuildDashboardPage()
    {
        var scroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = AppTheme.Background };
        var layout = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 1, RowCount = 3, Padding = new Padding(0, 2, 4, 12), BackColor = AppTheme.Background };
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 138));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 250));
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 180));
        scroll.Controls.Add(layout);

        var stats = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 4, RowCount = 1, Padding = new Padding(0, 6, 0, 0), BackColor = AppTheme.Background };
        for (int i = 0; i < 4; i++) stats.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25));
        List<ApplicantProfile> profiles = LocalData.LoadProfiles();
        int receipts = profiles.Count(x => x.Status == "رسید ذخیره شد");
        stats.Controls.Add(StatCard("کل پرونده‌ها", profiles.Count.ToString(), "تمام متقاضیان ثبت‌شده", AppTheme.Primary, "▤"), 0, 0);
        stats.Controls.Add(StatCard("در صف پردازش", profiles.Count(x => x.Status is "در صف" or "در انتظار" or "در انتظار ظرفیت" or "در حال تکمیل" or "آماده تأیید").ToString(), "پرونده‌های منتظر یا فعال", AppTheme.Amber, "⇄"), 1, 0);
        stats.Controls.Add(StatCard("رسیدهای ذخیره‌شده", receipts.ToString(), "پرونده‌های دارای رسید", AppTheme.Green, "▣"), 2, 0);
        stats.Controls.Add(StatCard("نیازمند بررسی", profiles.Count(x => x.Status == "نیازمند بررسی").ToString(), "پرونده‌های متوقف‌شده", AppTheme.Red, "!"), 3, 0);
        layout.Controls.Add(stats, 0, 0);

        var middle = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, BackColor = AppTheme.Background, Padding = new Padding(0, 7, 0, 7) };
        middle.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 54));
        middle.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 46));
        var quick = Card("دسترسی سریع", "عملیات پرکاربرد برنامه");
        var quickFlow = new FlowLayoutPanel { FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(4), BackColor = Color.White, Location = new Point(14, 68), Size = new Size(460, 160), Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right };
        quick.Resize += (_, _) => quickFlow.Size = new Size(Math.Max(100, quick.ClientSize.Width - 28), Math.Max(70, quick.ClientSize.Height - 82));
        quickFlow.Controls.Add(MakeButton("+ ثبت متقاضی جدید", true, 170, (_, _) => EditProfile(null)));
        quickFlow.Controls.Add(MakeButton("بازکردن فرم رسمی", false, 160, (_, _) => ShowPage("browser")));
        quickFlow.Controls.Add(MakeButton("رفتن به صف پردازش", false, 160, (_, _) => ShowPage("queue")));
        quickFlow.Controls.Add(MakeButton("مشاهده رسیدها", false, 145, (_, _) => ShowPage("receipts")));
        quickFlow.Controls.Add(MakeButton("ورود گروهی Excel", true, 150, (_, _) => { ShowPage("applicants"); ImportProfilesFromExcel(); }));
        quickFlow.Controls.Add(MakeButton("دریافت قالب Excel", false, 145, (_, _) => ExportExcelTemplate()));
        quick.Controls.Add(quickFlow);
        middle.Controls.Add(quick, 0, 0);

        var live = Card("وضعیت پایش", "وضعیت مرورگر داخلی و تشخیص رسید");
        dashboardBrowserStatus = new Label { AutoSize = true, Font = new Font("Segoe UI", 10, FontStyle.Bold) };
        dashboardBrowserStatus.Text = "●  " + (webReady ? "مرورگر داخلی آماده است" : "در انتظار راه‌اندازی مرورگر");
        dashboardBrowserStatus.ForeColor = webReady ? AppTheme.Green : AppTheme.Amber;
        dashboardBrowserStatus.Location = new Point(18, 78);
        live.Controls.Add(dashboardBrowserStatus);
        live.Controls.Add(new Label { Text = "سامانه هدف: ivsf.gsia.gov.af", ForeColor = AppTheme.Text, Font = AppTheme.Body, AutoSize = true, Location = new Point(18, 112) });
        live.Controls.Add(new Label { Text = "صفحه رسید: /appointmetn_teckit", ForeColor = AppTheme.Muted, Font = AppTheme.Small, AutoSize = true, Location = new Point(18, 143) });
        live.Controls.Add(new Label { Text = appSettings.AutoQueueEnabled ? "صف خودکار: روشن" : "صف خودکار: خاموش", ForeColor = appSettings.AutoQueueEnabled ? AppTheme.Green : AppTheme.Amber, Font = AppTheme.Small, AutoSize = true, Location = new Point(18, 166) });
        live.Controls.Add(MakeButton("بازکردن صفحه پایش", true, 170, (_, _) => ShowPage("browser")));
        live.Controls[live.Controls.Count - 1].Location = new Point(18, 194);
        middle.Controls.Add(live, 1, 0);
        layout.Controls.Add(middle, 0, 1);

        var recent = Card("آخرین رویدادها", "جدیدترین گزارش‌های برنامه");
        var lines = LocalData.ReadRecentLogs(5);
        var text = new Label { Location = new Point(14, 70), Size = new Size(900, 95), Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right, TextAlign = ContentAlignment.TopRight, ForeColor = AppTheme.Muted, Font = AppTheme.Small, Text = lines.Length == 0 ? "هنوز رویدادی ثبت نشده است." : string.Join(Environment.NewLine, lines.Select(x => x.Length > 130 ? x[..130] + "…" : x)) };
        recent.Resize += (_, _) => text.Size = new Size(Math.Max(120, recent.ClientSize.Width - 28), Math.Max(40, recent.ClientSize.Height - 82));
        recent.Controls.Add(text);
        layout.Controls.Add(recent, 0, 2);
        return scroll;
    }

    private Control StatCard(string title, string value, string subtitle, Color accent, string glyph)
    {
        var card = new Panel { Dock = DockStyle.Fill, Height = 116, BackColor = AppTheme.Surface, Margin = new Padding(0, 0, 10, 0), Padding = new Padding(15) };
        card.Paint += (_, e) => DrawCardBorder(card, e.Graphics);
        var icon = new Label { Text = glyph, BackColor = accent, ForeColor = Color.White, Font = new Font("Segoe UI", 16, FontStyle.Bold), TextAlign = ContentAlignment.MiddleCenter, Size = new Size(40, 40), Anchor = AnchorStyles.Top | AnchorStyles.Right };
        icon.Location = new Point(card.ClientSize.Width - 56, 14);
        card.Resize += (_, _) => icon.Left = card.ClientSize.Width - 56;
        card.Controls.Add(icon);
        card.Controls.Add(new Label { Text = title, AutoSize = true, ForeColor = AppTheme.Muted, Font = AppTheme.Small, Location = new Point(12, 12) });
        card.Controls.Add(new Label { Text = value, AutoSize = true, ForeColor = AppTheme.Text, Font = new Font("Segoe UI", 23, FontStyle.Bold), Location = new Point(12, 34) });
        card.Controls.Add(new Label { Text = subtitle, AutoSize = true, ForeColor = AppTheme.Muted, Font = new Font("Segoe UI", 8), Location = new Point(12, 86) });
        return card;
    }

    private Control BuildApplicantsPage()
    {
        var page = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2, Padding = new Padding(0, 6, 4, 8), BackColor = AppTheme.Background };
        page.RowStyles.Add(new RowStyle(SizeType.Absolute, 136));
        page.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        var tools = new Panel { Dock = DockStyle.Fill, BackColor = AppTheme.Background };
        applicantsSummaryLabel.Text = "مدیریت پرونده‌ها | ورود گروهی، جست‌وجو و پیگیری وضعیت";
        applicantsSummaryLabel.Location = new Point(4, 4);
        tools.Controls.Add(applicantsSummaryLabel);
        searchBox.Location = new Point(4, 91);
        searchBox.RightToLeft = RightToLeft.Yes;
        searchBox.Height = 34;
        tools.Controls.Add(searchBox);

        applicantStatusFilter.Items.Clear();
        applicantStatusFilter.Items.AddRange(["همه وضعیت‌ها", "پیش‌نویس", "در انتظار", "در صف", "در حال تکمیل", "آماده تأیید", "در انتظار ظرفیت", "نیازمند بررسی", "رسید ذخیره شد"]);
        applicantStatusFilter.SelectedIndex = 0;
        applicantStatusFilter.RightToLeft = RightToLeft.Yes;
        applicantStatusFilter.Height = 34;
        applicantStatusFilter.AccessibleName = "فیلتر وضعیت پرونده‌ها";
        tools.Controls.Add(applicantStatusFilter);

        var actions = new FlowLayoutPanel
        {
            FlowDirection = FlowDirection.RightToLeft,
            WrapContents = false,
            AutoSize = false,
            AutoScroll = true,
            Height = 50,
            Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
            BackColor = AppTheme.Background,
            Padding = new Padding(0),
            Margin = new Padding(0)
        };
        actions.Controls.Add(MakeButton("+ متقاضی جدید", true, 116, (_, _) => EditProfile(null)));
        actions.Controls.Add(MakeButton("ویرایش", false, 70, (_, _) => EditSelectedProfile()));
        actions.Controls.Add(MakeButton("حذف", false, 62, (_, _) => DeleteSelectedProfile()));
        actions.Controls.Add(MakeButton("افزودن به صف", false, 100, (_, _) => AddSelectedToQueue()));
        actions.Controls.Add(MakeButton("ورود از Excel", true, 110, (_, _) => ImportProfilesFromExcel()));
        actions.Controls.Add(MakeButton("قالب Excel", false, 128, (_, _) => ExportExcelTemplate()));
        tools.Controls.Add(actions);
        void ArrangeToolbar()
        {
            // Put actions on their own row; search remains directly below them.
            // This avoids overlap on compact screens and when Windows display scaling is above 100%.
            actions.Left = 0;
            actions.Top = 29;
            actions.Width = Math.Max(320, tools.ClientSize.Width);
            actions.Height = 54;
            searchBox.Left = 4;
            searchBox.Top = 91;
            searchBox.Width = Math.Min(420, Math.Max(220, (int)((tools.ClientSize.Width - 250) * 0.62)));
            applicantStatusFilter.Left = searchBox.Right + 10;
            applicantStatusFilter.Top = 91;
            applicantStatusFilter.Width = Math.Max(170, Math.Min(240, tools.ClientSize.Width - applicantStatusFilter.Left - 8));
        }
        tools.Resize += (_, _) => ArrangeToolbar();
        ArrangeToolbar();
        page.Controls.Add(tools, 0, 0);

        StyleGrid(applicantsGrid);
        applicantsGrid.Columns.Clear();
        AddGridColumn(applicantsGrid, "Id", "شناسه", 1, false);
        AddGridColumn(applicantsGrid, "Name", "نام", 14);
        AddGridColumn(applicantsGrid, "Surname", "تخلص", 13);
        AddGridColumn(applicantsGrid, "Phone", "شماره تماس", 14);
        AddGridColumn(applicantsGrid, "Place", "محل ثبت‌نام", 11);
        AddGridColumn(applicantsGrid, "Document", "شماره سند", 13);
        AddGridColumn(applicantsGrid, "Status", "وضعیت", 12);
        AddGridColumn(applicantsGrid, "Note", "یادداشت", 18);
        AddGridColumn(applicantsGrid, "Error", "آخرین خطا / نتیجه", 22);
        if (applicantsGrid.Columns["Note"] is DataGridViewColumn noteColumn)
            noteColumn.DefaultCellStyle.WrapMode = DataGridViewTriState.True;
        if (applicantsGrid.Columns["Error"] is DataGridViewColumn errorColumn)
            errorColumn.DefaultCellStyle.WrapMode = DataGridViewTriState.True;
        applicantsGrid.CellDoubleClick -= ApplicantsGridCellDoubleClick;
        applicantsGrid.CellDoubleClick += ApplicantsGridCellDoubleClick;
        page.Controls.Add(applicantsGrid, 0, 1);
        searchBox.TextChanged -= SearchProfiles;
        searchBox.TextChanged += SearchProfiles;
        applicantStatusFilter.SelectedIndexChanged -= SearchProfiles;
        applicantStatusFilter.SelectedIndexChanged += SearchProfiles;
        ReloadProfiles();
        return page;
    }

    private void ApplicantsGridCellDoubleClick(object? sender, DataGridViewCellEventArgs e)
    {
        if (e.RowIndex >= 0) EditSelectedProfile();
    }

    private Control BuildQueuePage()
    {
        var page = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3, Padding = new Padding(0, 6, 4, 8), BackColor = AppTheme.Background };
        page.RowStyles.Add(new RowStyle(SizeType.Absolute, 132));
        page.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        page.RowStyles.Add(new RowStyle(SizeType.Absolute, 55));
        var info = new Panel { Dock = DockStyle.Fill, BackColor = AppTheme.Surface, Padding = new Padding(10) };
        info.Paint += (_, e) => DrawCardBorder(info, e.Graphics);
        info.Controls.Add(new Label { Text = "صف متقاضیان", Font = new Font("Segoe UI", 11, FontStyle.Bold), ForeColor = AppTheme.Text, AutoSize = true, Location = new Point(14, 8) });
        info.Controls.Add(new Label { Text = "پرونده‌ها را از فهرست به صف اضافه کنید؛ شروع و توقف صف، اطلاعات ذخیره‌شده را تغییر نمی‌دهد.", Font = AppTheme.Small, ForeColor = AppTheme.Muted, AutoSize = true, Location = new Point(15, 35) });
        info.Controls.Add(new Label { Text = "شروع و توقف پایش از بخش «مرورگر داخلی» انجام می‌شود.", Font = AppTheme.Small, ForeColor = AppTheme.Muted, AutoSize = true, Location = new Point(14, 72) });
        UpdateAutoQueueToggleButton();
        var actions = new FlowLayoutPanel { FlowDirection = FlowDirection.LeftToRight, WrapContents = false, AutoSize = true, Anchor = AnchorStyles.Top | AnchorStyles.Right };
        actions.Controls.Add(MakeButton("انتخاب از فهرست پرونده‌ها", false, 185, (_, _) => ShowPage("applicants")));
        actions.Controls.Add(MakeButton("تکمیل پرونده بعدی", true, 160, async (_, _) => await ProcessNextQueuedAsync()));
        actions.Controls.Add(MakeButton("نیازمند بررسی", false, 130, (_, _) => SetSelectedStatus("نیازمند بررسی")));
        info.Controls.Add(actions);
        info.Resize += (_, _) =>
        {
            actions.Location = new Point(Math.Max(330, info.ClientSize.Width - actions.Width - 8), 10);
        };
        page.Controls.Add(info, 0, 0);
        StyleGrid(queueGrid); queueGrid.Columns.Clear();
        AddGridColumn(queueGrid, "Id", "شناسه", 1, false);
        AddGridColumn(queueGrid, "Name", "نام", 20);
        AddGridColumn(queueGrid, "Surname", "تخلص", 18);
        AddGridColumn(queueGrid, "Phone", "شماره تماس", 20);
        AddGridColumn(queueGrid, "Place", "محل", 14);
        AddGridColumn(queueGrid, "Status", "وضعیت", 13);
        AddGridColumn(queueGrid, "Note", "یادداشت", 18);
        AddGridColumn(queueGrid, "Error", "آخرین خطا / نتیجه", 24);
        page.Controls.Add(queueGrid, 0, 1);
        page.Controls.Add(new Label { Text = "هر بار فقط یک پرونده در همان نشست مرورگر آماده می‌شود. خطای شخصی پرونده ثبت و آن پرونده برای بررسی جدا می‌شود؛ خطای سراسری سامانه با آدرس ثبت و همان پرونده در انتظار می‌ماند. پایش کم‌فشار هر ۳۰ ثانیه و تازه‌سازی حدود هر ۵ دقیقه انجام می‌شود. CAPTCHA و مرحله نهایی فقط با تأیید انسانی ادامه می‌یابد.", Dock = DockStyle.Fill, ForeColor = AppTheme.Muted, Font = AppTheme.Small, TextAlign = ContentAlignment.MiddleRight }, 0, 2);
        ReloadQueue();
        return page;
    }

    private Control BuildBrowserPage()
    {
        var page = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2, Padding = new Padding(0, 6, 4, 8), BackColor = AppTheme.Background };
        page.RowStyles.Add(new RowStyle(SizeType.Absolute, 120));
        page.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        var toolbar = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, WrapContents = true, BackColor = AppTheme.Background, AutoScroll = true };
        toolbar.Controls.Add(MakeButton("بازکردن فرم رسمی", true, 150, async (_, _) => await NavigateOfficialAsync()));
        toolbar.Controls.Add(MakeButton("صفحه جاری در Chrome", false, 155, (_, _) =>
            OpenExternalBrowser("chrome.exe", "Google Chrome", "")));
        toolbar.Controls.Add(MakeButton("صفحه جاری در Firefox", false, 155, (_, _) =>
            OpenExternalBrowser("firefox.exe", "Mozilla Firefox", "")));
        toolbar.Controls.Add(MakeButton("تکمیل پرونده انتخاب‌شده", false, 190, async (_, _) => await FillSelectedProfileAsync()));
        toolbar.Controls.Add(MakeButton("بازکردن تأیید امنیتی", true, 170, async (_, _) => await OpenCaptchaForCurrentFormAsync()));
        toolbar.Controls.Add(MakeButton("ذخیره دستی رسید", false, 140, async (_, _) => await SaveCurrentPageManuallyAsync()));
        toolbar.Controls.Add(MakeButton("راهنمای ارسال", false, 125, (_, _) => ShowSubmitGuidance()));
        toolbar.Controls.Add(autoQueueToggleButton);
        toolbar.Controls.Add(queueRuntimeLabel);
        toolbar.Controls.Add(browserStatus);
        UpdateAutoQueueToggleButton();
        UpdateQueueRuntimeStatus();
        page.Controls.Add(toolbar, 0, 0);

        var views = new TabControl { Dock = DockStyle.Fill, RightToLeft = RightToLeft.Yes, RightToLeftLayout = true };
        var primaryTab = new TabPage("نمای اصلی (کنترل صف)") { BackColor = AppTheme.Surface };
        browser.Margin = new Padding(0);
        primaryTab.Controls.Add(browser);
        views.TabPages.Add(primaryTab);
        views.TabPages.Add(CreateExternalBrowserTab("نمای دوم | Google Chrome", "Google Chrome", "chrome.exe"));
        views.TabPages.Add(CreateExternalBrowserTab("نمای سوم | Mozilla Firefox", "Mozilla Firefox", "firefox.exe"));
        page.Controls.Add(views, 0, 1);
        return page;
    }

    private TabPage CreateExternalBrowserTab(string title, string browserName, string executableName)
    {
        var tab = new TabPage(title) { BackColor = AppTheme.Surface };
        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2, BackColor = AppTheme.Surface, Padding = new Padding(12) };
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        var addressBar = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, WrapContents = false, Padding = new Padding(4) };
        var address = new TextBox
        {
            Width = 560,
            Height = 28,
            Font = AppTheme.Body,
            RightToLeft = RightToLeft.No,
            PlaceholderText = "نشانی HTTP یا HTTPS؛ خالی باشد صفحه مرورگر اصلی باز می‌شود"
        };
        var open = MakeButton("بازکردن دستی در " + browserName, true, 190, (_, _) =>
            OpenExternalBrowser(executableName, browserName, address.Text));
        addressBar.Controls.Add(address);
        addressBar.Controls.Add(open);

        var note = new Label
        {
            Dock = DockStyle.Fill,
            TextAlign = ContentAlignment.TopRight,
            Font = AppTheme.Body,
            ForeColor = AppTheme.Muted,
            Padding = new Padding(12),
            Text = browserName + " به‌صورت برنامه مستقل ویندوز باز می‌شود. انتقال صفحه و ادامه کار فقط با انتخاب اپراتور انجام می‌شود؛ این نما CAPTCHA یا ارسال نهایی را خودکار تکرار نمی‌کند."
        };

        layout.Controls.Add(addressBar, 0, 0);
        layout.Controls.Add(note, 0, 1);
        tab.Controls.Add(layout);
        return tab;
    }

    private void OpenExternalBrowser(string executableName, string browserName, string requestedAddress)
    {
        string target = requestedAddress.Trim();
        if (string.IsNullOrWhiteSpace(target))
            target = browser.Source?.ToString() ?? OfficialUrl;

        if (!Uri.TryCreate(target, UriKind.Absolute, out Uri? uri) ||
            (uri.Scheme != Uri.UriSchemeHttps && uri.Scheme != Uri.UriSchemeHttp))
        {
            MessageBox.Show("فقط نشانی کامل HTTP یا HTTPS مجاز است.", "نشانی نامعتبر", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        try
        {
            string executable = FindExternalBrowserExecutable(executableName) ?? executableName;
            Process.Start(new ProcessStartInfo
            {
                FileName = executable,
                Arguments = "\"" + uri.AbsoluteUri + "\"",
                UseShellExecute = true
            });
            LocalData.Log("مرورگر خارجی", $"اپراتور صفحه {uri.Host} را برای ادامه دستی در {browserName} باز کرد.");
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                $"بازکردن {browserName} ناموفق بود. مطمئن شوید مرورگر نصب است.\n{ex.Message}",
                "مرورگر نصب نیست یا اجرا نشد",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
        }
    }

    private static string? FindExternalBrowserExecutable(string executableName)
    {
        string[] registryPaths =
        [
            $@"Software\Microsoft\Windows\CurrentVersion\App Paths\{executableName}",
            $@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\{executableName}",
            $@"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\{executableName}"
        ];

        foreach (string registryPath in registryPaths)
        {
            using RegistryKey? userKey = Registry.CurrentUser.OpenSubKey(registryPath);
            string? userPath = (userKey?.GetValue(null) as string)?.Trim('"');
            if (!string.IsNullOrWhiteSpace(userPath) && File.Exists(userPath)) return userPath;

            using RegistryKey? machineKey = Registry.LocalMachine.OpenSubKey(registryPath);
            string? machinePath = (machineKey?.GetValue(null) as string)?.Trim('"');
            if (!string.IsNullOrWhiteSpace(machinePath) && File.Exists(machinePath)) return machinePath;
        }

        string[] roots =
        [
            Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),
            Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86),
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData)
        ];
        string relativePath = executableName.Equals("chrome.exe", StringComparison.OrdinalIgnoreCase)
            ? Path.Combine("Google", "Chrome", "Application", "chrome.exe")
            : Path.Combine("Mozilla Firefox", "firefox.exe");

        foreach (string root in roots.Where(x => !string.IsNullOrWhiteSpace(x)))
        {
            string candidate = Path.Combine(root, relativePath);
            if (File.Exists(candidate)) return candidate;
        }
        return null;
    }

    private Control BuildReceiptsPage()
    {
        var page = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2, Padding = new Padding(0, 6, 4, 8), BackColor = AppTheme.Background };
        page.RowStyles.Add(new RowStyle(SizeType.Absolute, 58)); page.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        var actions = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft };
        actions.Controls.Add(MakeButton("بازکردن پوشه رسیدها", true, 165, (_, _) => OpenReceiptFolder()));
        actions.Controls.Add(MakeButton("بازکردن رسید انتخاب‌شده", false, 190, (_, _) => OpenSelectedReceipt()));
        actions.Controls.Add(MakeButton("به‌روزرسانی", false, 115, (_, _) => ReloadReceipts()));
        page.Controls.Add(actions, 0, 0);
        StyleGrid(receiptsGrid); receiptsGrid.Columns.Clear();
        AddGridColumn(receiptsGrid, "Folder", "پوشه", 55);
        AddGridColumn(receiptsGrid, "Saved", "زمان ذخیره", 25);
        AddGridColumn(receiptsGrid, "Files", "فایل‌های موجود", 20);
        receiptsGrid.CellDoubleClick += (_, _) => OpenSelectedReceipt();
        page.Controls.Add(receiptsGrid, 0, 1); ReloadReceipts();
        return page;
    }

    private Control BuildLogsPage()
    {
        var page = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2, Padding = new Padding(0, 6, 4, 8), BackColor = AppTheme.Background };
        page.RowStyles.Add(new RowStyle(SizeType.Absolute, 55)); page.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        var bar = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft };
        bar.Controls.Add(MakeButton("به‌روزرسانی گزارش‌ها", true, 170, (_, _) => ReloadLogs()));
        bar.Controls.Add(MakeButton("بازکردن فایل گزارش", false, 150, (_, _) => OpenLogFile()));
        page.Controls.Add(bar, 0, 0);
        StyleGrid(logsGrid); logsGrid.Columns.Clear();
        AddGridColumn(logsGrid, "Time", "زمان", 22);
        AddGridColumn(logsGrid, "Category", "بخش", 16);
        AddGridColumn(logsGrid, "Message", "شرح رویداد", 62);
        page.Controls.Add(logsGrid, 0, 1); ReloadLogs();
        return page;
    }

    private Control BuildSettingsPage()
    {
        var scroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = AppTheme.Background };

        var settings = Card("تنظیمات عمومی", "تنظیمات اجرای مداوم و نگهداری اطلاعات");
        settings.Dock = DockStyle.Top; settings.Height = 320; settings.Padding = new Padding(22);
        startupCheck.Location = new Point(22, 82);
        startupCheck.Checked = IsStartupEnabled();
        appSettings.StartWithWindows = startupCheck.Checked;
        startupCheck.CheckedChanged -= StartupCheckChanged;
        startupCheck.CheckedChanged += StartupCheckChanged;
        settings.Controls.Add(startupCheck);
        settings.Controls.Add(new Label
        {
            Text = "محل نگهداری پرونده‌ها (رمزگذاری‌شده با حساب فعلی ویندوز):\n" + LocalData.RootFolder +
                   "\n\nمحل نگهداری رسیدها:\n" + LocalData.ReceiptsFolder +
                   "\n\nسامانه هدف:\n" + OfficialUrl + "\n\nمسیر شناسایی رسید:\n" + ReceiptPath,
            AutoSize = true, MaximumSize = new Size(1050, 0), ForeColor = AppTheme.Muted,
            Font = AppTheme.Body, Location = new Point(22, 130)
        });

        var helper = Card("ابزار اسکرین‌شات پنجره تأیید", "انتخاب Run.vbs و اجرای آن ۱٫۲ ثانیه پس از کلیک دکمه رسمی");
        helper.Dock = DockStyle.Top; helper.Height = 225; helper.Padding = new Padding(22);
        autoRunScreenshotCheck.Location = new Point(22, 76);
        autoRunScreenshotCheck.Checked = appSettings.AutoRunScreenshotWhenCaptchaOpens;
        helper.Controls.Add(autoRunScreenshotCheck);

        helper.Controls.Add(new Label
        {
            Text = "مسیر فایل محلی Run.vbs:", AutoSize = true, ForeColor = AppTheme.Text,
            Font = AppTheme.Body, Location = new Point(22, 108)
        });

        screenshotVbsPathBox.Text = appSettings.ScreenshotVbsPath;
        screenshotVbsPathBox.Location = new Point(22, 135);
        screenshotVbsPathBox.Height = 32;
        screenshotVbsPathBox.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
        var chooseVbs = MakeButton("انتخاب فایل", false, 125, (_, _) => ChooseScreenshotVbs());
        chooseVbs.Anchor = AnchorStyles.Top | AnchorStyles.Right;
        chooseVbs.Location = new Point(helper.ClientSize.Width - 155, 132);
        helper.Controls.Add(screenshotVbsPathBox);
        helper.Controls.Add(chooseVbs);

        var saveHelper = MakeButton("ذخیره تنظیمات", true, 140, (_, _) => SaveScreenshotHelperSettings());
        saveHelper.Anchor = AnchorStyles.Top | AnchorStyles.Right;
        saveHelper.Location = new Point(helper.ClientSize.Width - 155, 177);
        var testHelper = MakeButton("آزمایش اسکرین‌شات", false, 155, (_, _) => TestScreenshotHelper());
        testHelper.Anchor = AnchorStyles.Top | AnchorStyles.Left;
        testHelper.Location = new Point(22, 177);
        helper.Controls.Add(saveHelper);
        helper.Controls.Add(testHelper);

        helper.Resize += (_, _) =>
        {
            chooseVbs.Left = helper.ClientSize.Width - chooseVbs.Width - 22;
            saveHelper.Left = helper.ClientSize.Width - saveHelper.Width - 22;
            screenshotVbsPathBox.Width = Math.Max(250, chooseVbs.Left - screenshotVbsPathBox.Left - 12);
        };
        screenshotVbsPathBox.Width = Math.Max(250, chooseVbs.Left - screenshotVbsPathBox.Left - 12);

        var guide = Card("نکات مهم کارکرد ۲۴ ساعته", "شرایط لازم برای پایش پیوسته");
        guide.Dock = DockStyle.Top; guide.Height = 315; guide.Padding = new Padding(22);
        guide.Controls.Add(new Label
        {
            Text = "• صف با یک نشست مرورگر و یک پرونده فعال کار می‌کند؛ پرونده بعدی پس از نتیجه پرونده فعلی آماده می‌شود.\n" +
                   "• اگر اطلاعات یک پرونده ناقص یا انتقال آن ناموفق باشد، علت در همان پرونده ذخیره و مورد بعدی بررسی می‌شود.\n" +
                   "• برنامه با بستن پنجره به نوار اعلان‌ها می‌رود؛ برای خروج کامل از منوی آیکون کنار ساعت استفاده کنید.\n" +
                   "• برنامه هنگام اجرا مانع Sleep خودکار ویندوز می‌شود؛ خاموش‌شدن رایانه یا قطع اینترنت را نمی‌تواند جبران کند.\n" +
                   "• اجرای خودکار هنگام ورود ویندوز فعال است و برنامه را پس از ورود کاربر به‌صورت پس‌زمینه اجرا می‌کند. روشن‌شدن پس از قطع برق به تنظیمات BIOS/UEFI بستگی دارد.\n" +
                   "• رسید در مرورگر داخلی پایش و پس از شناسایی ذخیره می‌شود.\n" +
                   "• Run.vbs از کل دسکتاپ تصویر می‌گیرد؛ تصویر ممکن است پنجره‌ها و اطلاعات دیگر را نیز شامل شود.\n" +
                   "• هنگام پیام تکمیل ظرفیت، همان پرونده در انتظار می‌ماند؛ DOM صفحه هر ۳۰ ثانیه بررسی می‌شود و در صورت آماده‌نشدن فرم، پس از حدود پنج دقیقه یک‌بار صفحه تازه‌سازی می‌شود. این نسخه از یک نشست مرورگر استفاده می‌کند و چند درخواست هم‌زمان یا پنجره‌های موازی نمی‌فرستد. CAPTCHA و مرحله نهایی فقط با تأیید انسانی ادامه می‌یابد.",
            AutoSize = true, MaximumSize = new Size(1050, 0), Location = new Point(22, 75),
            ForeColor = AppTheme.Text, Font = AppTheme.Body
        });

        scroll.Controls.Add(guide);
        scroll.Controls.Add(helper);
        scroll.Controls.Add(settings);
        return scroll;
    }

    private void ChooseScreenshotVbs()
    {
        using var dialog = new OpenFileDialog
        {
            Title = "انتخاب فایل ابزار اسکرین‌شات",
            Filter = "VBScript (*.vbs)|*.vbs|همه فایل‌ها (*.*)|*.*",
            CheckFileExists = true
        };
        string current = screenshotVbsPathBox.Text.Trim().Trim('"');
        if (File.Exists(current)) dialog.InitialDirectory = Path.GetDirectoryName(current);
        if (dialog.ShowDialog(this) == DialogResult.OK)
            screenshotVbsPathBox.Text = dialog.FileName;
    }

    private void SaveScreenshotHelperSettings()
    {
        string path = screenshotVbsPathBox.Text.Trim().Trim('"');
        if (autoRunScreenshotCheck.Checked)
        {
            if (string.IsNullOrWhiteSpace(path))
            {
                MessageBox.Show("ابتدا مسیر فایل Run.vbs را انتخاب کنید.", "مسیر فایل", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (!Path.IsPathFullyQualified(path) || !File.Exists(path) || !string.Equals(Path.GetExtension(path), ".vbs", StringComparison.OrdinalIgnoreCase))
            {
                MessageBox.Show("مسیر باید به یک فایل موجود با پسوند .vbs اشاره کند.", "مسیر نامعتبر", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
        }
        else if (!string.IsNullOrWhiteSpace(path) && !string.Equals(Path.GetExtension(path), ".vbs", StringComparison.OrdinalIgnoreCase))
        {
            MessageBox.Show("فایل انتخاب‌شده باید پسوند .vbs داشته باشد.", "نوع فایل نامعتبر", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        appSettings.ScreenshotVbsPath = path;
        appSettings.AutoRunScreenshotWhenCaptchaOpens = autoRunScreenshotCheck.Checked;
        try
        {
            AppSettingsStore.Save(appSettings);
            LocalData.Log("تنظیمات", appSettings.AutoRunScreenshotWhenCaptchaOpens
                ? "اجرای خودکار ابزار اسکرین‌شات پس از کلیک دکمه رسمی فعال شد: " + path
                : "اجرای خودکار ابزار اسکرین‌شات پس از کلیک دکمه رسمی غیرفعال شد.");
            MessageBox.Show("تنظیمات ابزار اسکرین‌شات ذخیره شد.", "تنظیمات", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            LocalData.Log("خطا", "ذخیره تنظیمات ابزار اسکرین‌شات ناموفق بود: " + ex.Message);
            MessageBox.Show("ذخیره تنظیمات ناموفق بود:\n" + ex.Message, "خطا", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void TestScreenshotHelper()
    {
        string path = screenshotVbsPathBox.Text.Trim().Trim('"');
        try
        {
            StartScreenshotVbs(path);
            LocalData.Log("اسکرین‌شات", "اجرای آزمایشی Run.vbs از بخش تنظیمات شروع شد.");
        }
        catch (Exception ex)
        {
            LocalData.Log("خطا", "اجرای آزمایشی Run.vbs ناموفق بود: " + ex.Message);
            MessageBox.Show("اجرای فایل ناموفق بود:\n" + ex.Message, "خطا", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private static void StartScreenshotVbs(string path)
    {
        path = path?.Trim().Trim('"') ?? string.Empty;
        if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            throw new FileNotFoundException("فایل اعلان Run.vbs پیدا نشد. مسیر انتخاب‌شده را بررسی کنید.", path);

        if (!string.Equals(Path.GetExtension(path), ".vbs", StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException("فایل انتخاب‌شده باید پسوند .vbs داشته باشد.");

        string fullPath = Path.GetFullPath(path);
        string wscriptPath = Path.Combine(Environment.SystemDirectory, "wscript.exe");
        if (!File.Exists(wscriptPath))
            throw new FileNotFoundException("Windows Script Host (wscript.exe) در پوشه ویندوز پیدا نشد.", wscriptPath);

        var startInfo = new ProcessStartInfo
        {
            FileName = wscriptPath,
            UseShellExecute = false,
            CreateNoWindow = false,
            WindowStyle = ProcessWindowStyle.Normal,
            WorkingDirectory = Path.GetDirectoryName(fullPath) ?? Environment.SystemDirectory
        };
        startInfo.ArgumentList.Add(fullPath);

        Process? process = Process.Start(startInfo);
        if (process is null)
            throw new InvalidOperationException("ویندوز نتوانست فرایند اجرای فایل VBS را شروع کند.");
    }

    private static void OpenWindowsRunDialogAndExecute(string filePath)
    {
        // Open the visible Windows Run dialog. These keystrokes operate only on the
        // local Run dialog used to launch the user's screenshot helper.
        try
        {
            keybd_event(VkLWin, 0, 0, UIntPtr.Zero);
            Thread.Sleep(120);
            keybd_event(VkR, 0, 0, UIntPtr.Zero);
            Thread.Sleep(120);
        }
        finally
        {
            keybd_event(VkR, 0, KeyeventfKeyup, UIntPtr.Zero);
            keybd_event(VkLWin, 0, KeyeventfKeyup, UIntPtr.Zero);
        }

        // Wait for Windows Run to appear and take keyboard focus.
        Thread.Sleep(850);

        // Select the previous Run command using a real Ctrl+A key chord.
        // Do not use SendKeys("^a"): on some systems it was delivered as a stray 'a'.
        try
        {
            keybd_event(VkControl, 0, 0, UIntPtr.Zero);
            Thread.Sleep(70);
            keybd_event(VkA, 0, 0, UIntPtr.Zero);
            Thread.Sleep(90);
            keybd_event(VkA, 0, KeyeventfKeyup, UIntPtr.Zero);
            Thread.Sleep(50);
        }
        finally
        {
            keybd_event(VkControl, 0, KeyeventfKeyup, UIntPtr.Zero);
        }

        Thread.Sleep(100);
        TapVirtualKey(VkBackspace);
        Thread.Sleep(120);

        // No quotes are added for the supplied path (it contains no spaces).
        // If a user selects a path containing spaces, quote it as required by Run.
        string commandText = filePath.Contains(' ') ? $"\"{filePath}\"" : filePath;

        // Enter the path gradually so Windows Run has time to process every character.
        // Unicode SendInput is independent of the current keyboard layout.
        foreach (char character in commandText)
        {
            SendUnicodeCharacter(character);
            Thread.Sleep(55);
        }

        Thread.Sleep(300);
        TapVirtualKey(VkEnter);
        LocalData.Log("اسکرین‌شات", "مسیر Run.vbs به‌صورت مرحله‌ای در پنجره Windows Run وارد و اجرا شد: " + filePath);
    }

    private static void TapVirtualKey(byte virtualKey)
    {
        keybd_event(virtualKey, 0, 0, UIntPtr.Zero);
        Thread.Sleep(55);
        keybd_event(virtualKey, 0, KeyeventfKeyup, UIntPtr.Zero);
        Thread.Sleep(55);
    }

    private static void SendUnicodeCharacter(char character)
    {
        INPUT[] inputs =
        [
            new INPUT
            {
                type = InputKeyboard,
                union = new InputUnion
                {
                    keyboard = new KEYBDINPUT { scanCode = character, flags = KeyeventfUnicode }
                }
            },
            new INPUT
            {
                type = InputKeyboard,
                union = new InputUnion
                {
                    keyboard = new KEYBDINPUT { scanCode = character, flags = KeyeventfUnicode | KeyeventfKeyup }
                }
            }
        ];

        uint sent = SendInput((uint)inputs.Length, inputs, Marshal.SizeOf<INPUT>());
        if (sent != inputs.Length)
            throw new Win32Exception(Marshal.GetLastWin32Error(), "ارسال یکی از نویسه‌های مسیر به پنجره Windows Run ناموفق بود.");
    }

    private async Task RunScreenshotHelperForCaptchaAsync()
    {
        if (!appSettings.AutoRunScreenshotWhenCaptchaOpens || screenshotHelperLaunchedForCurrentCaptcha)
            return;

        try
        {
            // Launch immediately after the CAPTCHA modal is confirmed visible.
            StartScreenshotVbs(appSettings.ScreenshotVbsPath);
            screenshotHelperLaunchedForCurrentCaptcha = true;
            browserStatus.Text = "۱٫۲ ثانیه پس از کلیک روی دکمه رسمی، ابزار اسکرین‌شات اجرا شد.";
            LocalData.Log("اسکرین‌شات", "Run.vbs با مکث دقیق ۱۲۰۰ میلی‌ثانیه پس از کلیک روی دکمه رسمی اجرا شد.");
        }
        catch (Exception ex)
        {
            LocalData.Log("خطا", "اجرای خودکار Run.vbs ناموفق بود: " + ex.Message);
            ShowBalloon("اجرای ابزار اسکرین‌شات ناموفق بود", ex.Message);
            browserStatus.Text = "اجرای ابزار اسکرین‌شات ناموفق بود؛ مسیر فایل را در تنظیمات بررسی کنید.";
        }
    }

    private static Panel Card(string title, string subtitle)
    {
        var card = new Panel { BackColor = AppTheme.Surface, Padding = new Padding(16), Margin = new Padding(0, 0, 0, 8) };
        card.Paint += (_, e) => DrawCardBorder(card, e.Graphics);
        card.Controls.Add(new Label { Text = title, Font = new Font("Segoe UI", 11, FontStyle.Bold), ForeColor = AppTheme.Text, AutoSize = true, Location = new Point(16, 13) });
        card.Controls.Add(new Label { Text = subtitle, Font = AppTheme.Small, ForeColor = AppTheme.Muted, AutoSize = true, Location = new Point(17, 40) });
        return card;
    }

    private static void DrawCardBorder(Control control, Graphics graphics)
    {
        graphics.SmoothingMode = SmoothingMode.AntiAlias;
        using var pen = new Pen(AppTheme.Border);
        graphics.DrawRectangle(pen, 0, 0, Math.Max(0, control.Width - 1), Math.Max(0, control.Height - 1));
    }

    private Button MakeButton(string text, bool primary, int width, EventHandler handler)
    {
        var button = new Button { Text = text, Width = width, Height = 40, FlatStyle = FlatStyle.Flat, BackColor = primary ? AppTheme.Primary : Color.White, ForeColor = primary ? Color.White : AppTheme.Text, Font = new Font("Segoe UI", 9.2f, FontStyle.Bold), Cursor = Cursors.Hand, Margin = new Padding(4), UseVisualStyleBackColor = false };
        button.FlatAppearance.BorderSize = primary ? 0 : 1; button.FlatAppearance.BorderColor = AppTheme.Border;
        button.FlatAppearance.MouseOverBackColor = primary ? AppTheme.PrimaryDark : AppTheme.PrimarySoft;
        button.FlatAppearance.MouseDownBackColor = primary ? Color.FromArgb(30, 64, 175) : Color.FromArgb(219, 234, 254);
        button.Click += handler;
        return button;
    }

    private static DataGridView CreateGrid() => new()
    {
        Dock = DockStyle.Fill, ReadOnly = true, AllowUserToAddRows = false, AllowUserToDeleteRows = false,
        AllowUserToResizeRows = false, SelectionMode = DataGridViewSelectionMode.FullRowSelect, MultiSelect = false,
        AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, RowHeadersVisible = false, AutoGenerateColumns = false,
        BackgroundColor = Color.White, BorderStyle = BorderStyle.None, RightToLeft = RightToLeft.Yes,
        EnableHeadersVisualStyles = false, ColumnHeadersHeight = 46, ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
        RowTemplate = { Height = 42 }, GridColor = AppTheme.Border, Font = AppTheme.Body,
        AllowUserToOrderColumns = true, ClipboardCopyMode = DataGridViewClipboardCopyMode.EnableAlwaysIncludeHeaderText
    };

    private static void StyleGrid(DataGridView grid)
    {
        grid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(239, 244, 251);
        grid.ColumnHeadersDefaultCellStyle.ForeColor = AppTheme.Text;
        grid.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9, FontStyle.Bold);
        grid.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
        grid.DefaultCellStyle.BackColor = Color.White;
        grid.DefaultCellStyle.ForeColor = AppTheme.Text;
        grid.DefaultCellStyle.SelectionBackColor = AppTheme.PrimarySoft;
        grid.DefaultCellStyle.SelectionForeColor = AppTheme.Text;
        grid.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
        grid.DefaultCellStyle.Padding = new Padding(6, 3, 6, 3);
        grid.DefaultCellStyle.WrapMode = DataGridViewTriState.True;
        grid.AlternatingRowsDefaultCellStyle.BackColor = AppTheme.SurfaceAlt;
        grid.AlternatingRowsDefaultCellStyle.WrapMode = DataGridViewTriState.True;
        grid.RowTemplate.Height = 42;
        grid.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.DisplayedCellsExceptHeaders;
        grid.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
        grid.CellFormatting -= GridCellFormatting;
        grid.CellFormatting += GridCellFormatting;
        grid.CellToolTipTextNeeded -= GridCellToolTipTextNeeded;
        grid.CellToolTipTextNeeded += GridCellToolTipTextNeeded;
        grid.ShowCellToolTips = true;
        grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        grid.MultiSelect = false;
    }

    private static void GridCellToolTipTextNeeded(object? sender, DataGridViewCellToolTipTextNeededEventArgs e)
    {
        if (sender is not DataGridView grid || e.RowIndex < 0 || e.ColumnIndex < 0) return;
        string name = grid.Columns[e.ColumnIndex].DataPropertyName;
        if (name is "Note" or "Error" or "Message")
            e.ToolTipText = Convert.ToString(grid.Rows[e.RowIndex].Cells[e.ColumnIndex].Value) ?? "";
    }

    private static void GridCellFormatting(object? sender, DataGridViewCellFormattingEventArgs e)
    {
        if (sender is not DataGridView grid || e.RowIndex < 0 || e.ColumnIndex < 0) return;
        string column = grid.Columns[e.ColumnIndex].DataPropertyName;
        string value = Convert.ToString(e.Value) ?? "";
        if (column == "Status")
        {
            Color? color = value switch
            {
                "رسید ذخیره شد" => AppTheme.Green,
                "آماده تأیید" => AppTheme.Primary,
                "در صف" or "در انتظار" or "در انتظار ظرفیت" => AppTheme.Amber,
                "در حال تکمیل" => AppTheme.PrimaryDark,
                "پیش‌نویس" => AppTheme.Muted,
                "نیازمند بررسی" => AppTheme.Red,
                _ => null
            };
            if (color.HasValue)
            {
                e.CellStyle.ForeColor = color.Value;
                e.CellStyle.Font = new Font("Segoe UI", 9, FontStyle.Bold);
            }
        }
        else if (column == "Error" && !string.IsNullOrWhiteSpace(value))
        {
            e.CellStyle.ForeColor = value.Contains("خطا", StringComparison.OrdinalIgnoreCase) || value.Contains("ناموفق", StringComparison.OrdinalIgnoreCase)
                ? AppTheme.Red : AppTheme.Muted;
        }
    }

    private static void AddGridColumn(DataGridView grid, string name, string header, float fill, bool visible = true)
    {
        var col = new DataGridViewTextBoxColumn { Name = name, DataPropertyName = name, HeaderText = header, FillWeight = fill, Visible = visible, SortMode = DataGridViewColumnSortMode.Automatic };
        grid.Columns.Add(col);
    }

    private void ReloadProfiles()
    {
        string query = searchBox.Text.Trim();
        string selectedStatus = applicantStatusFilter.SelectedItem?.ToString() ?? "همه وضعیت‌ها";
        var rows = LocalData.LoadProfiles()
            .Where(p => selectedStatus == "همه وضعیت‌ها" || p.Status.Equals(selectedStatus, StringComparison.Ordinal))
            .Where(p => string.IsNullOrWhiteSpace(query) || new[] { p.Get("name"), p.Get("surname"), p.Get("phone_number"), p.Get("foreign_document_number"), p.Get("email_address"), p.Get("post_address"), p.Note, p.Status, p.LastError, p.LastResult }.Any(x => x.Contains(query, StringComparison.OrdinalIgnoreCase)))
            .Select(p => new ProfileGridRow
            {
                Id = p.Id.ToString(), Name = p.Get("name"), Surname = p.Get("surname"), Phone = p.Get("phone_number"),
                Place = p.Get("team") == "team3" ? "مشهد" : p.Get("team") == "team2" ? "زاهدان" : "—",
                Document = p.Get("foreign_document_number"), Status = p.Status,
                Error = ShortError(string.IsNullOrWhiteSpace(p.LastError) ? p.LastResult : p.LastError, 120),
                Note = ShortError(p.Note, 110)
            }).ToList();
        applicantsGrid.DataSource = new BindingList<ProfileGridRow>(rows);
        if (applicantsGrid.Columns["Id"] is DataGridViewColumn applicantIdColumn)
            applicantIdColumn.Visible = false;
        List<ApplicantProfile> allProfiles = LocalData.LoadProfiles();
        int waiting = allProfiles.Count(x => x.Status is "در صف" or "در انتظار" or "در انتظار ظرفیت" or "در حال تکمیل" or "آماده تأیید");
        int completed = allProfiles.Count(x => x.Status == "رسید ذخیره شد");
        applicantsSummaryLabel.Text = $"مجموع {allProfiles.Count:N0} پرونده   •   در صف {waiting:N0}   •   دارای رسید {completed:N0}   •   نمایش {rows.Count:N0}";
        if (currentPage == "dashboard") RefreshDashboardIfVisible();
    }

    private void SearchProfiles(object? sender, EventArgs e) => ReloadProfiles();

    private Guid? SelectedProfileId(DataGridView grid)
    {
        DataGridViewRow? currentRow = grid.CurrentRow;
        object? idValue = currentRow?.Cells["Id"]?.Value;
        return Guid.TryParse(Convert.ToString(idValue), out Guid id) ? id : null;
    }

    private ApplicantProfile? GetSelectedProfile() => SelectedProfileId(applicantsGrid) is Guid id ? LocalData.LoadProfiles().FirstOrDefault(p => p.Id == id) : null;

    private void ExportExcelTemplate()
    {
        using var dialog = new SaveFileDialog
        {
            Title = "ذخیره قالب ورود پرونده‌ها",
            Filter = "Excel Workbook (*.xlsx)|*.xlsx",
            FileName = "YarBotNobat-Applicants-Template.xlsx",
            AddExtension = true,
            DefaultExt = "xlsx"
        };
        if (dialog.ShowDialog(this) != DialogResult.OK) return;
        try
        {
            string bundledTemplate = Path.Combine(AppContext.BaseDirectory, "Templates", "YarBotNobat-Excel-Template-Modern-2.3.4.xlsx");
            if (File.Exists(bundledTemplate))
            {
                string sourcePath = Path.GetFullPath(bundledTemplate);
                string targetPath = Path.GetFullPath(dialog.FileName);
                if (!sourcePath.Equals(targetPath, StringComparison.OrdinalIgnoreCase))
                    File.Copy(sourcePath, targetPath, overwrite: true);
            }
            else
            {
                ExcelApplicantService.WriteTemplate(dialog.FileName);
                LocalData.Log("هشدار Excel", "فایل قالب مدرن کنار برنامه پیدا نشد؛ قالب ساده داخلی ساخته شد.");
            }
            LocalData.Log("Excel", "قالب ورود پرونده‌های مدرن ذخیره شد: " + dialog.FileName);
            MessageBox.Show("قالب Excel مدرن با گروه‌بندی ستون‌ها و فهرست‌های کشویی ذخیره شد. برگه «متقاضیان» را تکمیل و سپس از برنامه وارد کنید.", "قالب Excel", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            LocalData.Log("خطا", "ساخت قالب Excel ناموفق بود: " + ex.Message);
            MessageBox.Show("ساخت قالب Excel ناموفق بود:\n" + ex.Message, "خطا", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void ImportProfilesFromExcel()
    {
        using var dialog = new OpenFileDialog
        {
            Title = "انتخاب فایل Excel متقاضیان",
            Filter = "Excel Workbook (*.xlsx)|*.xlsx",
            CheckFileExists = true,
            Multiselect = false
        };
        if (dialog.ShowDialog(this) != DialogResult.OK) return;

        try
        {
            List<ApplicantProfile> existing = LocalData.LoadProfiles();
            ExcelImportReport report = ExcelApplicantService.Import(dialog.FileName, existing);
            if (report.Profiles.Count == 0)
            {
                MessageBox.Show($"در برگه «{report.SourceSheetName}»، عنوان ستون‌ها در سطر {report.HeaderRowNumber} پیدا شد؛ اما پرونده جدیدی برای ورود باقی نماند.\n\nردیف‌های بررسی‌شده: {report.SourceRows:N0}\nتکراری‌های ردشده: {report.DuplicateRows:N0}\nردیف‌های خالی: {report.EmptyRows:N0}", "نتیجه ورود Excel", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            using (var preview = new ExcelImportPreviewForm(report, dialog.FileName))
            {
                if (preview.ShowDialog(this) != DialogResult.OK) return;
            }

            existing.AddRange(report.Profiles);
            LocalData.SaveProfiles(existing);
            LocalData.Log("Excel", $"ورود Excel از برگه {report.SourceSheetName}، سطر سرستون {report.HeaderRowNumber}؛ اضافه‌شده: {report.Profiles.Count}، تکراری: {report.DuplicateRows}، خالی: {report.EmptyRows}، نیازمند بررسی: {report.RowWarnings.Count}.");
            ReloadProfiles(); ReloadQueue(); RefreshDashboardIfVisible();

            string warnings = report.RowWarnings.Count == 0
                ? "هیچ ردیف ناقصی شناسایی نشد."
                : "نمونه ردیف‌های نیازمند بررسی:\n" + string.Join("\n", report.RowWarnings.Take(8)) + (report.RowWarnings.Count > 8 ? "\n..." : "");
            MessageBox.Show(
                $"ورود Excel انجام شد.\nبرگه: {report.SourceSheetName} | سطر سرستون: {report.HeaderRowNumber} | ستون‌های شناسایی‌شده: {report.MatchedColumnCount}\n\nردیف‌های بررسی‌شده: {report.SourceRows}\nپرونده‌های اضافه‌شده: {report.Profiles.Count}\nردیف تکراری ردشده: {report.DuplicateRows}\nردیف خالی: {report.EmptyRows}\nپرونده‌های ناقص نیازمند ویرایش: {report.RowWarnings.Count}\n\n{warnings}",
                "نتیجه ورود Excel", MessageBoxButtons.OK,
                report.RowWarnings.Count == 0 ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
        }
        catch (Exception ex)
        {
            LocalData.Log("خطا", "ورود فایل Excel ناموفق بود: " + ex.Message);
            MessageBox.Show("خواندن فایل Excel ناموفق بود:\n\n" + ex.Message + "\n\nبرنامه همه برگه‌ها و ۱۰۰ سطر نخست هر برگه را بررسی می‌کند. فایل باید با فرمت .xlsx باشد.", "خطای ورود Excel", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void EditProfile(ApplicantProfile? profile)
    {
        using var editor = new ProfileEditorForm(profile);
        if (editor.ShowDialog(this) != DialogResult.OK) return;
        List<ApplicantProfile> all = LocalData.LoadProfiles();
        int index = all.FindIndex(p => p.Id == editor.Result.Id);
        if (index >= 0) all[index] = editor.Result; else all.Add(editor.Result);
        LocalData.SaveProfiles(all);
        LocalData.Log("پرونده", $"پرونده متقاضی {editor.Result.Get("name")} ذخیره شد.");
        ReloadProfiles(); ReloadQueue(); RefreshDashboardIfVisible();
    }

    private void EditSelectedProfile()
    {
        ApplicantProfile? profile = GetSelectedProfile();
        if (profile == null) { MessageBox.Show("ابتدا یک پرونده را انتخاب کنید."); return; }
        EditProfile(profile);
    }

    private void DeleteSelectedProfile()
    {
        Guid? id = SelectedProfileId(applicantsGrid);
        if (!id.HasValue) { MessageBox.Show("ابتدا یک پرونده را انتخاب کنید."); return; }
        if (MessageBox.Show("این پرونده از همین رایانه حذف شود؟", "تأیید حذف", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;
        List<ApplicantProfile> all = LocalData.LoadProfiles(); all.RemoveAll(p => p.Id == id.Value); LocalData.SaveProfiles(all);
        LocalData.Log("پرونده", $"پرونده {id.Value} حذف شد."); ReloadProfiles(); ReloadQueue(); RefreshDashboardIfVisible();
    }

    private void AddSelectedToQueue()
    {
        ApplicantProfile? p = GetSelectedProfile();
        if (p == null) { MessageBox.Show("ابتدا یک متقاضی را انتخاب کنید."); return; }
        if (p.Status == "رسید ذخیره شد") { MessageBox.Show("برای این متقاضی رسید ذخیره شده است؛ از ثبت دوباره جلوگیری شد."); return; }
        if (activeApplicantId == p.Id)
        {
            MessageBox.Show("این پرونده همین حالا فعال است و در انتظار تعیین تکلیف یا رسید قرار دارد.");
            return;
        }
        p.Status = "در صف";
        p.LastError = "";
        p.LastResult = "پس از بررسی مجدد به صف اضافه شد.";
        SaveProfileObject(p);
        LocalData.Log("صف", $"متقاضی {p.Get("name")} به صف اضافه شد.");
        ReloadQueue(); ReloadProfiles(); RefreshDashboardIfVisible();
    }

    private void SetSelectedStatus(string status)
    {
        Guid? id = SelectedProfileId(queueGrid);
        if (!id.HasValue) { MessageBox.Show("ابتدا یک پرونده در صف انتخاب کنید."); return; }
        ApplicantProfile? p = LocalData.LoadProfiles().FirstOrDefault(x => x.Id == id.Value);
        if (p == null) return;
        p.Status = status; SaveProfileObject(p);
        if (activeApplicantId == p.Id && (status is "نیازمند بررسی" or "در صف")) SetActiveApplicant(null);
        LocalData.Log("صف", $"وضعیت {p.Get("name")} به «{status}» تغییر کرد.");
        ReloadQueue(); ReloadProfiles(); RefreshDashboardIfVisible();
    }

    private void SaveProfileObject(ApplicantProfile profile)
    {
        List<ApplicantProfile> all = LocalData.LoadProfiles();
        int index = all.FindIndex(x => x.Id == profile.Id);
        if (index >= 0) all[index] = profile; else all.Add(profile);
        LocalData.SaveProfiles(all);
    }

    private void ReloadQueue()
    {
        var rows = LocalData.LoadProfiles().Where(p => p.Status is "در صف" or "در انتظار" or "در انتظار ظرفیت" or "در حال تکمیل" or "آماده تأیید" or "نیازمند بررسی")
            .OrderBy(p => p.Status == "آماده تأیید" ? 0 : p.Status == "در حال تکمیل" ? 1 : p.Status == "در صف" ? 2 : 3).ThenBy(p => p.CreatedAt)
            .Select(p => new ProfileGridRow { Id = p.Id.ToString(), Name = p.Get("name"), Surname = p.Get("surname"), Phone = p.Get("phone_number"), Place = p.Get("team") == "team3" ? "مشهد" : p.Get("team") == "team2" ? "زاهدان" : "—", Status = p.Status, Note = ShortError(p.Note, 110), Error = ShortError(string.IsNullOrWhiteSpace(p.LastError) ? p.LastResult : p.LastError, 120) }).ToList();
        queueGrid.DataSource = new BindingList<ProfileGridRow>(rows);
        if (queueGrid.Columns["Id"] is DataGridViewColumn queueIdColumn)
            queueIdColumn.Visible = false;
    }

    private void RecoverQueueStateAfterRestart()
    {
        List<ApplicantProfile> profiles = LocalData.LoadProfiles();
        bool changed = false;
        Guid? persistedActive = Guid.TryParse(appSettings.ActiveApplicantId, out Guid parsed) ? parsed : null;

        foreach (ApplicantProfile profile in profiles)
        {
            if (profile.Status == "آماده تأیید" || (persistedActive == profile.Id && profile.Status == "در حال تکمیل"))
            {
                // An active/prepared record may have been submitted just before a crash.
                // Do not queue it automatically; ask for review to avoid duplicate booking.
                profile.Status = "نیازمند بررسی";
                changed = true;
                LocalData.Log("بازیابی صف", "پرونده فعال یا آماده تأیید اجرای قبلی برای جلوگیری از ثبت تکراری به نیازمند بررسی منتقل شد.");
            }
            else if (profile.Status is "در حال تکمیل" or "در انتظار ظرفیت")
            {
                // Resume the oldest capacity-waiting profile after restart, but never
                // resume a prepared submission automatically (handled above as review).
                profile.Status = "در صف";
                profile.LastResult = "صف پس از راه‌اندازی مجدد بازیابی شد؛ بررسی ظرفیت از سر گرفته می‌شود.";
                changed = true;
            }
        }

        appSettings.ActiveApplicantId = "";
        try { AppSettingsStore.Save(appSettings); }
        catch (Exception ex) { LocalData.Log("خطا", "ذخیره وضعیت بازیابی صف ناموفق بود: " + ex.Message); }
        if (changed) LocalData.SaveProfiles(profiles);
        LocalData.Log("بازیابی صف", "وضعیت صف پس از راه‌اندازی برنامه بازیابی شد.");
    }

    private void SetActiveApplicant(Guid? id)
    {
        activeApplicantId = id;
        appSettings.ActiveApplicantId = id?.ToString() ?? "";
        try { AppSettingsStore.Save(appSettings); }
        catch (Exception ex) { LocalData.Log("خطا", "ذخیره شناسه پرونده فعال ناموفق بود: " + ex.Message); }
    }

    private void ToggleAutoQueue()
    {
        bool previous = appSettings.AutoQueueEnabled;
        bool previousMashhadMode = appSettings.MashhadQueueMode;
        bool previousMashhadStartReached = appSettings.MashhadStartReached;
        string previousMashhadLastStartedDate = appSettings.MashhadLastStartedLocalDate;
        DateTime? previousSchedule = appSettings.MashhadScheduledStartUtc;
        appSettings.AutoQueueEnabled = !previous;
        try
        {
            if (appSettings.AutoQueueEnabled)
            {
                List<ApplicantProfile> pendingProfiles = LocalData.LoadProfiles()
                    .Where(p => p.Status is "در صف" or "در انتظار" or "در انتظار ظرفیت")
                    .ToList();

                // Zahedan (team2) is processed immediately. Mashhad (team3) is
                // held until its scheduled Tehran-time start, even when both cities
                // are present in the queue.
                appSettings.MashhadQueueMode = pendingProfiles.Any(IsMashhadApplicant);
                appSettings.MashhadStartReached = false;
                appSettings.MashhadLastStartedLocalDate = "";
                appSettings.MashhadScheduledStartUtc = appSettings.MashhadQueueMode
                    ? GetNextMashhadStartUtc()
                    : null;
            }
            else
            {
                appSettings.MashhadScheduledStartUtc = null;
                appSettings.MashhadQueueMode = false;
                appSettings.MashhadStartReached = false;
                appSettings.MashhadLastStartedLocalDate = "";
            }

            AppSettingsStore.Save(appSettings);
            if (appSettings.AutoQueueEnabled)
            {
                KeepWindowsAwake();
                queueTimer.Start();
                if (appSettings.MashhadScheduledStartUtc is DateTime scheduledStart)
                {
                    mashhadScheduleTimer.Start();
                    string localStart = FormatTehranDateTime(scheduledStart);
                    queueRuntimeLabel.Text = "● شروع پایش مشهد زمان‌بندی شد: " + localStart;
                    LocalData.Log("زمان‌بندی مشهد", "شروع صف مشهد برای ساعت " + localStart + " به وقت تهران ذخیره شد.");
                    ShowBalloon("پایش مشهد زمان‌بندی شد", "شروع چرخه در ساعت " + localStart + " به وقت تهران انجام می‌شود.");
                }
                else
                {
                    mashhadScheduleTimer.Stop();
                    LocalData.Log("صف خودکار", "کاربر دکمه شروع خودکار را روشن کرد؛ صف فعال شد.");
                    ShowBalloon("صف خودکار روشن شد", "پایش فرم و آماده‌سازی ترتیبی پرونده‌ها آغاز شد.");
                }
            }
            else
            {
                ReleaseWindowsAwake();
                mashhadScheduleTimer.Stop();
                queueTimer.Stop();
                LocalData.Log("صف خودکار", "کاربر دکمه توقف خودکار را زد؛ زمان‌بندی احتمالی مشهد لغو و چرخه‌های بعدی متوقف شدند.");
                ShowBalloon("صف خودکار خاموش شد", queueProcessingBusy
                    ? "چرخه جاری در حال پایان امن است؛ پرونده جدیدی شروع نمی‌شود."
                    : "پرونده‌ها و اطلاعات ذخیره‌شده باقی می‌مانند.");
            }
            UpdateAutoQueueToggleButton();
            UpdateQueueRuntimeStatus();
        }
        catch (Exception ex)
        {
            appSettings.AutoQueueEnabled = previous;
            appSettings.MashhadQueueMode = previousMashhadMode;
            appSettings.MashhadStartReached = previousMashhadStartReached;
            appSettings.MashhadLastStartedLocalDate = previousMashhadLastStartedDate;
            appSettings.MashhadScheduledStartUtc = previousSchedule;
            try { AppSettingsStore.Save(appSettings); } catch { }
            if (previousSchedule.HasValue) mashhadScheduleTimer.Start(); else mashhadScheduleTimer.Stop();
            MessageBox.Show("ذخیره وضعیت شروع خودکار ناموفق بود:\n" + ex.Message, "خطا", MessageBoxButtons.OK, MessageBoxIcon.Error);
            UpdateAutoQueueToggleButton();
        }
    }

    private static bool IsMashhadApplicant(ApplicantProfile profile) =>
        string.Equals(profile.Get("team"), "team3", StringComparison.OrdinalIgnoreCase);

    private static TimeZoneInfo GetTehranTimeZone()
    {
        try { return TimeZoneInfo.FindSystemTimeZoneById("Iran Standard Time"); }
        catch (TimeZoneNotFoundException)
        {
            try { return TimeZoneInfo.FindSystemTimeZoneById("Asia/Tehran"); }
            catch (TimeZoneNotFoundException)
            {
                return TimeZoneInfo.CreateCustomTimeZone("Asia/Tehran-Fallback", TimeSpan.FromHours(3.5), "Asia/Tehran", "Asia/Tehran");
            }
        }
    }

    private static DateTime GetNextMashhadStartUtc()
    {
        TimeZoneInfo tehran = GetTehranTimeZone();
        DateTime nowTehran = TimeZoneInfo.ConvertTimeFromUtc(DateTime.UtcNow, tehran);
        DateTime target = nowTehran.Date.AddHours(3).AddMinutes(29).AddSeconds(23);
        if (nowTehran > target) target = target.AddDays(1);
        return TimeZoneInfo.ConvertTimeToUtc(DateTime.SpecifyKind(target, DateTimeKind.Unspecified), tehran);
    }

    private static string GetTehranDateKey(DateTime utcDateTime)
    {
        DateTime utc = utcDateTime.Kind == DateTimeKind.Utc
            ? utcDateTime
            : DateTime.SpecifyKind(utcDateTime, DateTimeKind.Utc);
        return TimeZoneInfo.ConvertTimeFromUtc(utc, GetTehranTimeZone())
            .ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
    }

    private bool HasMashhadStartedToday() =>
        !string.IsNullOrWhiteSpace(appSettings.MashhadLastStartedLocalDate)
        && string.Equals(
            appSettings.MashhadLastStartedLocalDate,
            GetTehranDateKey(DateTime.UtcNow),
            StringComparison.Ordinal);

    private static string FormatTehranDateTime(DateTime utcDateTime)
    {
        DateTime utc = utcDateTime.Kind == DateTimeKind.Utc
            ? utcDateTime
            : DateTime.SpecifyKind(utcDateTime, DateTimeKind.Utc);
        return TimeZoneInfo.ConvertTimeFromUtc(utc, GetTehranTimeZone()).ToString("yyyy/MM/dd HH:mm:ss", CultureInfo.InvariantCulture);
    }

    private void CheckMashhadScheduledStart()
    {
        if (!appSettings.AutoQueueEnabled || !appSettings.MashhadQueueMode)
        {
            mashhadScheduleTimer.Stop();
            return;
        }

        if (appSettings.MashhadScheduledStartUtc is not DateTime scheduledStart)
        {
            // Repair a missing persisted next-run value without disabling recurrence.
            appSettings.MashhadScheduledStartUtc = GetNextMashhadStartUtc();
            try { AppSettingsStore.Save(appSettings); }
            catch (Exception ex) { LocalData.Log("خطای زمان‌بندی", "ذخیره زمان بعدی مشهد ناموفق بود: " + ex.Message); }
            return;
        }

        DateTime dueUtc = scheduledStart.Kind == DateTimeKind.Utc
            ? scheduledStart
            : DateTime.SpecifyKind(scheduledStart, DateTimeKind.Utc);
        if (DateTime.UtcNow < dueUtc) return;

        string todayKey = GetTehranDateKey(DateTime.UtcNow);
        bool alreadyStartedToday = string.Equals(
            appSettings.MashhadLastStartedLocalDate,
            todayKey,
            StringComparison.Ordinal);

        DateTime? previousSchedule = appSettings.MashhadScheduledStartUtc;
        string previousStartedDate = appSettings.MashhadLastStartedLocalDate;
        bool previousLegacyFlag = appSettings.MashhadStartReached;

        // Record today's event exactly once, then immediately arm tomorrow's run.
        if (!alreadyStartedToday)
        {
            appSettings.MashhadLastStartedLocalDate = todayKey;
            appSettings.MashhadStartReached = true;
        }
        appSettings.MashhadScheduledStartUtc = GetNextMashhadStartUtc();

        try
        {
            AppSettingsStore.Save(appSettings);
        }
        catch (Exception ex)
        {
            appSettings.MashhadScheduledStartUtc = previousSchedule;
            appSettings.MashhadLastStartedLocalDate = previousStartedDate;
            appSettings.MashhadStartReached = previousLegacyFlag;
            LocalData.Log("خطای زمان‌بندی", "ذخیره چرخه روزانه مشهد ناموفق بود: " + ex.Message);
            return;
        }

        // Keep the timer alive for the next calendar day.
        mashhadScheduleTimer.Start();

        if (!alreadyStartedToday)
        {
            string localStart = FormatTehranDateTime(dueUtc);
            string nextStart = FormatTehranDateTime(appSettings.MashhadScheduledStartUtc.Value);
            LocalData.Log("زمان‌بندی مشهد", "چرخه روزانه مشهد در " + localStart + " تهران فعال شد؛ اجرای بعدی: " + nextStart + ".");
            ShowBalloon("زمان پایش روزانه مشهد رسید", "چرخه امروز آغاز شد؛ اجرای بعدی فردا ساعت ۰۳:۲۹:۲۳ تهران است.");
            queueRuntimeLabel.Text = "● پایش روزانه مشهد آغاز شد؛ اجرای بعدی: " + nextStart;
            _ = AutoQueueTickAsync();
        }
    }

    private void UpdateAutoQueueToggleButton()
    {
        if (autoQueueToggleButton.IsDisposed) return;
        bool enabled = appSettings.AutoQueueEnabled;
        autoQueueToggleButton.Text = enabled ? "■ توقف پایش" : "▶ شروع پایش ظرفیت";
        autoQueueToggleButton.BackColor = enabled ? Color.FromArgb(190, 45, 55) : AppTheme.Green;
        autoQueueToggleButton.ForeColor = Color.White;
        autoQueueToggleButton.FlatAppearance.MouseOverBackColor = enabled
            ? Color.FromArgb(155, 35, 45)
            : Color.FromArgb(12, 118, 78);
        autoQueueToggleButton.AccessibleName = enabled ? "توقف پایش ظرفیت سامانه" : "شروع پایش ظرفیت سامانه";
    }

    private void UpdateQueueRuntimeStatus()
    {
        UpdateAutoQueueToggleButton();
        if (queueRuntimeLabel.IsDisposed) return;
        if (appSettings.AutoQueueEnabled && appSettings.MashhadQueueMode && appSettings.MashhadScheduledStartUtc is DateTime scheduledStart)
        {
            string caption = HasMashhadStartedToday()
                ? "● پایش مشهد امروز آغاز شده؛ اجرای روزانه بعدی: "
                : "● شروع پایش روزانه مشهد: ";
            queueRuntimeLabel.Text = caption + FormatTehranDateTime(scheduledStart) + " (وقت تهران)";
            queueRuntimeLabel.ForeColor = AppTheme.Amber;
            return;
        }
        if (activeApplicantId.HasValue)
        {
            ApplicantProfile? active = LocalData.LoadProfiles().FirstOrDefault(p => p.Id == activeApplicantId.Value);
            if (active?.Status == "آماده تأیید")
            {
                queueRuntimeLabel.Text = "● پرونده آماده تأیید؛ صف منتظر رسید است";
                queueRuntimeLabel.ForeColor = AppTheme.Amber;
                return;
            }
            if (active?.Status == "در انتظار ظرفیت")
            {
                queueRuntimeLabel.Text = "● ظرفیت تکمیل است؛ همان پرونده پس از ۳۰ ثانیه دوباره آماده بررسی می‌شود";
                queueRuntimeLabel.ForeColor = AppTheme.Amber;
                return;
            }
            if (active?.Status == "در حال تکمیل")
            {
                queueRuntimeLabel.Text = "● در حال آماده‌سازی پرونده فعال";
                queueRuntimeLabel.ForeColor = AppTheme.Green;
                return;
            }
        }
        queueRuntimeLabel.Text = appSettings.AutoQueueEnabled
            ? "● پایش فعال | بررسی کم‌فشار هر ۳۰ ثانیه؛ تازه‌سازی حدود هر ۵ دقیقه"
            : "● پایش متوقف است";
        queueRuntimeLabel.ForeColor = appSettings.AutoQueueEnabled ? AppTheme.Green : AppTheme.Muted;
    }

    private async Task RecordMonitoringPageIssueAsync(string address, ApplicantProfile profile)
    {
        if (browser.CoreWebView2 == null) return;

        string pageText = "";
        try
        {
            string bodyJson = await browser.CoreWebView2.ExecuteScriptAsync("document.body ? document.body.innerText : ''");
            pageText = JsonSerializer.Deserialize<string>(bodyJson) ?? "";
        }
        catch (Exception ex)
        {
            pageText = "خواندن متن صفحه ناموفق بود: " + ex.Message;
        }

        string safeAddress = address;
        if (Uri.TryCreate(address, UriKind.Absolute, out Uri? uri))
            safeAddress = uri.GetLeftPart(UriPartial.Path);

        string detail = string.IsNullOrWhiteSpace(pageText)
            ? "صفحه مورد انتظار نمایش داده نشد."
            : ShortError(pageText, 420);
        string error = ShortError($"آدرس پاسخ: {safeAddress} | شرح: {detail}", 900);
        if (string.Equals(profile.LastError, error, StringComparison.Ordinal)) return;

        profile.LastError = error;
        profile.LastResult = "خطای موقت یا صفحه غیرمنتظره سامانه هنگام پایش ثبت شد؛ پرونده حفظ و تلاش مجدد با فاصله کنترل‌شده انجام می‌شود.";
        SaveProfileObject(profile);
        LocalData.Log("خطای پایش", $"سامانه در پایش پرونده {profile.Get("name")} صفحه غیرمنتظره برگرداند؛ آدرس و شرح خطا در پرونده ذخیره شد.");
        ReloadQueue();
        ReloadProfiles();
    }

    private async Task AutoQueueTickAsync()
    {
        if (!appSettings.AutoQueueEnabled || queueProcessingBusy || !webReady || browser.CoreWebView2 == null || IsDisposed)
            return;
        queueProcessingBusy = true;
        try
        {
            List<ApplicantProfile> profiles = LocalData.LoadProfiles();
            bool hasPendingMashhad = profiles.Any(p =>
                IsMashhadApplicant(p) && (p.Status is "در صف" or "در انتظار" or "در انتظار ظرفیت"));

            // Also schedule Mashhad applicants added after monitoring was already enabled.
            if (hasPendingMashhad && !appSettings.MashhadQueueMode)
            {
                appSettings.MashhadQueueMode = true;
                appSettings.MashhadStartReached = false;
                appSettings.MashhadLastStartedLocalDate = "";
                appSettings.MashhadScheduledStartUtc = GetNextMashhadStartUtc();
                try
                {
                    AppSettingsStore.Save(appSettings);
                    mashhadScheduleTimer.Start();
                    string localStart = FormatTehranDateTime(appSettings.MashhadScheduledStartUtc.Value);
                    LocalData.Log("زمان‌بندی مشهد", "پرونده مشهد هنگام پایش فعال اضافه شد؛ شروع برای ساعت " + localStart + " تهران زمان‌بندی شد.");
                    ShowBalloon("پرونده مشهد به صف اضافه شد", "شروع پایش مشهد در ساعت " + localStart + " به وقت تهران خواهد بود.");
                }
                catch (Exception ex)
                {
                    appSettings.MashhadQueueMode = false;
                    appSettings.MashhadStartReached = false;
                    appSettings.MashhadScheduledStartUtc = null;
                    LocalData.Log("خطای زمان‌بندی", "زمان‌بندی مشهد برای پرونده تازه‌اضافه‌شده ذخیره نشد: " + ex.Message);
                }
            }

            ApplicantProfile? activeWaitingCapacity = null;
            if (activeApplicantId.HasValue)
            {
                ApplicantProfile? active = profiles.FirstOrDefault(p => p.Id == activeApplicantId.Value);
                if (active == null || active.Status is "رسید ذخیره شد" or "نیازمند بررسی")
                {
                    SetActiveApplicant(null);
                }
                else if (active.Status == "در انتظار ظرفیت")
                {
                    // A site-wide capacity message is not a personal data error.
                    // Keep the same applicant active and retry only the availability check.
                    activeWaitingCapacity = active;
                }
                else if (active.Status == "در حال تکمیل" && submissionFlowOpenedUtc != DateTime.MinValue)
                {
                    if (DateTime.UtcNow - submissionFlowOpenedUtc < TimeSpan.FromSeconds(SubmissionResultProbeIntervalSeconds)) return;
                    await InspectPendingSubmissionAsync(active);
                    return;
                }
                else
                {
                    // Do not open another applicant while the current one is awaiting verification/submission.
                    return;
                }
            }

            // If the 100 ms scheduler tick and queue tick race at the target second,
            // process the due schedule here before selecting an applicant.
            if (appSettings.MashhadQueueMode
                && appSettings.MashhadScheduledStartUtc is DateTime dueMashhad
                && DateTime.UtcNow >= dueMashhad.ToUniversalTime())
                CheckMashhadScheduledStart();

            bool mashhadStartedToday = appSettings.MashhadQueueMode && HasMashhadStartedToday();
            bool mashhadIsStillWaiting = appSettings.MashhadQueueMode
                && !mashhadStartedToday
                && appSettings.MashhadScheduledStartUtc is DateTime pendingMashhadStart
                && DateTime.UtcNow < pendingMashhadStart.ToUniversalTime();

            hasPendingMashhad = profiles.Any(p =>
                IsMashhadApplicant(p) && (p.Status is "در صف" or "در انتظار" or "در انتظار ظرفیت"));

            if (mashhadIsStillWaiting && activeWaitingCapacity != null && IsMashhadApplicant(activeWaitingCapacity))
            {
                // Keep the Mashhad applicant persisted, but release the single active
                // slot so Zahedan applicants can be processed before the Mashhad window.
                SetActiveApplicant(null);
                activeWaitingCapacity = null;
            }

            // At 03:29:23 Tehran time, release a Zahedan applicant only when it is
            // merely waiting for capacity; never interrupt an active CAPTCHA/review flow.
            if (!mashhadIsStillWaiting
                && appSettings.MashhadQueueMode
                && mashhadStartedToday
                && hasPendingMashhad
                && activeWaitingCapacity != null
                && !IsMashhadApplicant(activeWaitingCapacity))
            {
                SetActiveApplicant(null);
                activeWaitingCapacity = null;
                LocalData.Log("اولویت صف", "زمان مشهد رسید؛ پرونده زاهدانِ منتظر ظرفیت بدون حذف از صف کنار رفت تا پرونده‌های مشهد بررسی شوند.");
            }

            // Keep the daily Mashhad schedule enabled even after today's backlog is
            // drained. The normal FIFO queue can continue serving Zahedan applicants;
            // tomorrow's 03:29:23 trigger will prioritize any new Mashhad records.
            IEnumerable<ApplicantProfile> queuedProfiles = profiles
                .Where(p => p.Status is "در صف" or "در انتظار" or "در انتظار ظرفیت");
            if (mashhadIsStillWaiting)
                queuedProfiles = queuedProfiles.Where(p => !IsMashhadApplicant(p));
            else if (appSettings.MashhadQueueMode && mashhadStartedToday && hasPendingMashhad)
                queuedProfiles = queuedProfiles.Where(IsMashhadApplicant);

            ApplicantProfile? next = activeWaitingCapacity ?? queuedProfiles
                .OrderBy(p => p.CreatedAt)
                .FirstOrDefault();

            if (next == null)
            {
                queueRuntimeLabel.Text = mashhadIsStillWaiting
                    ? "● پرونده زاهدان آماده‌ای ندارد؛ پرونده‌های مشهد تا ساعت " + FormatTehranDateTime(appSettings.MashhadScheduledStartUtc!.Value) + " تهران منتظر می‌مانند."
                    : "● صف خودکار فعال است؛ پرونده آماده‌ای وجود ندارد";
                return;
            }

            string currentUrl = browser.Source?.ToString() ?? "";
            if (IsReceiptUrl(currentUrl))
            {
                if (receiptSavedForCurrentPage)
                {
                    if (receiptReturnNavigationPending)
                    {
                        queueRuntimeLabel.Text = "● بازگشت به فرم در حال انجام است...";
                        return;
                    }
                    if (DateTime.UtcNow - lastAvailabilityProbeUtc < TimeSpan.FromSeconds(AvailabilityProbeIntervalSeconds))
                    {
                        queueRuntimeLabel.Text = "● بازگشت به فرم با فاصلهٔ کنترل‌شده دوباره امتحان می‌شود...";
                        return;
                    }

                    queueRuntimeLabel.Text = "● رسید بایگانی شد؛ بازگشت به فرم برای پرونده بعدی";
                    receiptReturnNavigationPending = true;
                    lastAvailabilityProbeUtc = DateTime.UtcNow;
                    browser.CoreWebView2.Navigate(OfficialUrl);
                }
                else
                {
                    queueRuntimeLabel.Text = "● رسید در حال ذخیره است؛ صف پس از بایگانی ادامه می‌یابد";
                }
                return;
            }

            if (!IsAppointmentFormUrl(currentUrl))
            {
                if (DateTime.UtcNow - lastAvailabilityProbeUtc < TimeSpan.FromSeconds(AvailabilityProbeIntervalSeconds))
                    return;

                if (Uri.TryCreate(currentUrl, UriKind.Absolute, out Uri? unexpectedUri) &&
                    unexpectedUri.Host.Equals("ivsf.gsia.gov.af", StringComparison.OrdinalIgnoreCase))
                    await RecordMonitoringPageIssueAsync(currentUrl, next);

                browserStatus.Text = "پایش: صفحه مورد انتظار نیست؛ تلاش کنترل‌شده برای بازکردن فرم رسمی...";
                browser.CoreWebView2.Navigate(OfficialUrl);
                lastAvailabilityProbeUtc = DateTime.UtcNow;
                return;
            }

            // Probe the already-loaded DOM at a conservative 30-second interval. The
            // fallback reload runs only after ten unsuccessful checks (about five minutes).
            if (DateTime.UtcNow - lastAvailabilityProbeUtc < TimeSpan.FromSeconds(AvailabilityProbeIntervalSeconds))
                return;
            lastAvailabilityProbeUtc = DateTime.UtcNow;

            // Before submission, only confirm that the form controls are ready.
            // Capacity is classified exclusively from the portal response after the
            // operator completes CAPTCHA; the pre-submit page text is not authoritative.
            const string probeScript = """
                (() => {
                  const form = document.querySelector('form.appointment-form');
                  const submit = form?.querySelector('#submitAppointment');
                  const visible = el => {
                    if (!el) return false;
                    const style = window.getComputedStyle(el);
                    const rect = el.getBoundingClientRect();
                    return style.display !== 'none' && style.visibility !== 'hidden' &&
                           Number(style.opacity || 1) > 0 && rect.width > 0 && rect.height > 0;
                  };
                  const ready = visible(form) && visible(submit);
                  return { ready, title: document.title || '', url: location.href };
                })()
                """;

            string rawProbe = await browser.CoreWebView2.ExecuteScriptAsync(probeScript);
            using JsonDocument probe = JsonDocument.Parse(rawProbe);
            bool formReady = probe.RootElement.TryGetProperty("ready", out JsonElement readyElement) && readyElement.GetBoolean();

            if (!formReady)
            {
                unavailableCheckCount++;
                const string currentAvailabilityState = "فرم هنوز آماده نیست";
                bool availabilityStateChanged = !string.Equals(lastAvailabilityLogState, currentAvailabilityState, StringComparison.Ordinal);
                bool summaryLogDue = DateTime.UtcNow - lastAvailabilitySummaryLogUtc >= TimeSpan.FromSeconds(30);
                queueRuntimeLabel.Text = $"● فرم هنوز آماده نیست؛ بررسی هر ۳۰ ثانیه ({unavailableCheckCount}/{RefreshAfterAvailabilityChecks})";

                if (availabilityStateChanged || summaryLogDue)
                {
                    LocalData.Log("پایش سامانه", $"فرم رسمی هنوز آماده نیست؛ بررسی شماره {unavailableCheckCount}.");
                    lastAvailabilityLogState = currentAvailabilityState;
                    lastAvailabilitySummaryLogUtc = DateTime.UtcNow;
                }

                if (unavailableCheckCount >= RefreshAfterAvailabilityChecks)
                {
                    unavailableCheckCount = 0;
                    browserStatus.Text = "پس از حدود ۵ دقیقه نبود فرم آماده، صفحه رسمی یک‌بار تازه‌سازی می‌شود.";
                    LocalData.Log("پایش سامانه", "پس از ده بررسی کم‌فشار (حدود پنج دقیقه)، صفحه رسمی یک‌بار تازه‌سازی شد.");
                    browser.CoreWebView2.Reload();
                    lastAvailabilityProbeUtc = DateTime.UtcNow;
                }
                return;
            }

            unavailableCheckCount = 0;
            if (!string.IsNullOrEmpty(lastAvailabilityLogState))
            {
                LocalData.Log("پایش ظرفیت", $"وضعیت سامانه تغییر کرد؛ فرم آماده تشخیص داده شد و پرونده {next.Get("name")} برای تکمیل آماده است.");
            }
            lastAvailabilityLogState = "";
            lastAvailabilitySummaryLogUtc = DateTime.MinValue;
            next.Status = "در حال تکمیل";
            next.LastError = "";
            next.LastResult = "سامانه در دسترس است؛ آماده‌سازی پرونده آغاز شد.";
            SaveProfileObject(next);
            SetActiveApplicant(next.Id);
            LocalData.Log("صف خودکار", $"سامانه آماده تشخیص داده شد؛ آماده‌سازی ترتیبی پرونده {next.Get("name")} آغاز شد.");
            ReloadQueue(); ReloadProfiles();
            await FillProfileAsync(next, automaticQueue: true);
        }
        catch (Exception ex)
        {
            LocalData.Log("خطا", "اجرای چرخه صف خودکار ناموفق بود: " + ex.Message);
            if (activeApplicantId.HasValue)
            {
                ApplicantProfile? failed = LocalData.LoadProfiles().FirstOrDefault(p => p.Id == activeApplicantId.Value);
                bool keepActiveForCapacityRetry = failed?.Status == "در انتظار ظرفیت";
                bool keepActiveForUserConfirmation = failed?.Status == "آماده تأیید";

                if (failed != null && failed.Status == "در حال تکمیل")
                {
                    failed.Status = "نیازمند بررسی";
                    failed.LastError = ShortError(ex.Message);
                    failed.LastResult = "خطا در آماده‌سازی؛ برای جلوگیری از ارسال تکراری، پرونده به بررسی دستی منتقل شد.";
                    SaveProfileObject(failed);
                }
                else if (failed != null && keepActiveForCapacityRetry)
                {
                    failed.LastError = ShortError(ex.Message);
                    failed.LastResult = "خطای موقت در پایش سامانه ثبت شد؛ پرونده در انتظار ظرفیت حفظ شده است.";
                    SaveProfileObject(failed);
                }

                // A transient monitoring error must not orphan a capacity-waiting profile.
                // A prepared submission also stays active until the user resolves it.
                if (!keepActiveForCapacityRetry && !keepActiveForUserConfirmation)
                    SetActiveApplicant(null);

                ReloadQueue(); ReloadProfiles();
            }
            queueRuntimeLabel.Text = "● خطا در چرخه صف؛ جزئیات در گزارش فعالیت ثبت شد";
        }
        finally
        {
            queueProcessingBusy = false;
            UpdateQueueRuntimeStatus();
        }
    }

    private async Task InspectPendingSubmissionAsync(ApplicantProfile profile)
    {
        if (browser.CoreWebView2 == null || !activeApplicantId.HasValue || activeApplicantId.Value != profile.Id)
            return;

        string url = browser.Source?.ToString() ?? "";
        if (IsReceiptUrl(url))
        {
            captchaAlarmTimer.Stop();
            captchaTimeoutNotified = false;
            await CheckReceiptRouteAsync();
            return;
        }

        // Do not interpret the CAPTCHA dialog itself as a failed submission.
        // The operator must complete the challenge; the portal performs the actual POST.
        const string captchaStateScript = """
            (() => {
              const visible = el => !!el
                && getComputedStyle(el).display !== 'none'
                && getComputedStyle(el).visibility !== 'hidden'
                && el.getBoundingClientRect().width > 0
                && el.getBoundingClientRect().height > 0;
              const modal = document.getElementById('captchaModal');
              if (visible(modal)) return true;
              const widget = document.querySelector('.g-recaptcha, iframe[src*="recaptcha"]');
              const response = document.querySelector('#g-recaptcha-response');
              return visible(widget) && !(response?.value || '').trim();
            })()
            """;
        string captchaRaw = await browser.CoreWebView2.ExecuteScriptAsync(captchaStateScript);
        bool captchaVisible = bool.TryParse(captchaRaw, out bool captchaPending) && captchaPending;
        bool submissionHasWaitedEightSeconds = submissionFlowOpenedUtc != DateTime.MinValue
            && DateTime.UtcNow - submissionFlowOpenedUtc >= TimeSpan.FromSeconds(8);

        // Start the repeating alarm eight seconds after the official click, whether
        // or not the page's CAPTCHA DOM is detectable. This never submits or retries.
        bool operatorActionStillPending = captchaVisible || submissionResultWaitStartedUtc != DateTime.MinValue;
        if (submissionHasWaitedEightSeconds && operatorActionStillPending && !captchaAlarmTimer.Enabled)
        {
            SystemSounds.Exclamation.Play();
            captchaAlarmTimer.Start();
        }

        if (!captchaTimeoutNotified && submissionHasWaitedEightSeconds && operatorActionStillPending)
        {
            captchaTimeoutNotified = true;
            string timeoutNotice = captchaVisible
                ? "CAPTCHA نمایش داده شده اما پس از ۸ ثانیه تأیید نشده است؛ اپراتور را بررسی کنید."
                : "پس از Submit، تا ۸ ثانیه CAPTCHA یا پاسخ نهایی در مرورگر اصلی تشخیص داده نشد؛ ممکن است پنجره/عنصر در WebView2 نمایش داده نشده باشد. اپراتور باید صفحه را بررسی کند.";
            profile.LastResult = timeoutNotice;
            SaveProfileObject(profile);
            LocalData.Log("مهلت CAPTCHA", $"پس از ۸ ثانیه برای پرونده {profile.Get("name")} هنوز CAPTCHA/پاسخ قطعی دیده نشد؛ هشدار صوتی فعال و کنترل به اپراتور واگذار شد.");
            ShowBalloon("بررسی CAPTCHA لازم است", "هشت ثانیه گذشته است؛ صدای هشدار فعال است. می‌توانید صفحه جاری را دستی در Chrome یا Firefox باز کنید.");
            ReloadQueue();
        }

        if (captchaVisible)
        {
            const string waitingMessage = "منتظر تکمیل و تأیید CAPTCHA توسط اپراتور هستیم؛ هیچ ارسال مجددی انجام نمی‌شود.";
            if (!captchaTimeoutNotified && !string.Equals(profile.LastResult, waitingMessage, StringComparison.Ordinal))
            {
                profile.LastResult = waitingMessage;
                SaveProfileObject(profile);
                ReloadQueue();
            }
            queueRuntimeLabel.Text = "● منتظر تأیید انسانی CAPTCHA؛ ارسال مجدد متوقف است";
            return;
        }

        // If a detected CAPTCHA has closed, stop the wake-up alarm and begin
        // watching the portal response. If CAPTCHA detection failed, the alarm
        // remains active while the response is unresolved.
        if (submissionResultWaitStartedUtc == DateTime.MinValue)
        {
            if (captchaAlarmTimer.Enabled)
            {
                captchaAlarmTimer.Stop();
                LocalData.Log("هشدار CAPTCHA", "عنصر CAPTCHA بسته شد؛ هشدار تکراری متوقف و پاسخ سامانه بررسی می‌شود.");
            }
            submissionResultWaitStartedUtc = DateTime.UtcNow;
            profile.LastResult = "CAPTCHA بسته شد؛ در انتظار پاسخ نهایی سامانه هستیم.";
            SaveProfileObject(profile);
            ReloadQueue();
            return;
        }

        if (DateTime.UtcNow - submissionResultWaitStartedUtc < TimeSpan.FromSeconds(SubmissionResultProbeIntervalSeconds))
            return;

        string textJson = await browser.CoreWebView2.ExecuteScriptAsync("document.body ? document.body.innerText : ''");
        string pageText = JsonSerializer.Deserialize<string>(textJson) ?? "";

        if (IsCapacityFullText(pageText))
        {
            captchaAlarmTimer.Stop();
            captchaTimeoutNotified = false;
            profile.Status = "در انتظار ظرفیت";
            profile.LastError = "";
            profile.LastResult = "پاسخ نهایی سامانه: تاریخ/ظرفیت نوبت پر است؛ همین پرونده پس از ۳۰ ثانیه برای بررسی مجدد آماده می‌شود.";
            SaveProfileObject(profile);
            submissionFlowOpenedUtc = DateTime.MinValue;
            submissionResultWaitStartedUtc = DateTime.MinValue;
            lastAvailabilityProbeUtc = DateTime.UtcNow;
            unavailableCheckCount = 0;
            browser.CoreWebView2.Navigate(OfficialUrl);
            LocalData.Log("ظرفیت تکمیل", $"پس از تأیید CAPTCHA، پیام ظرفیت برای پرونده {profile.Get("name")} دریافت شد؛ همان پرونده حفظ شد.");
            ReloadQueue(); ReloadProfiles();
            return;
        }

        // A successful submission is confirmed only by the portal's official receipt
        // route, which is archived by CheckReceiptRouteAsync/SaveReceiptAsync.
        if (DateTime.UtcNow - submissionResultWaitStartedUtc < TimeSpan.FromSeconds(SubmissionResultTimeoutSeconds))
        {
            queueRuntimeLabel.Text = "● CAPTCHA تأیید شد؛ در انتظار پاسخ نهایی سامانه...";
            return;
        }

        string detail = string.IsNullOrWhiteSpace(pageText)
            ? "پس از تأیید CAPTCHA، طی مهلت بررسی نه رسید دریافت شد و نه پیام ظرفیت قابل تشخیص."
            : ShortError(pageText);
        captchaAlarmTimer.Stop();
        captchaTimeoutNotified = false;
        profile.Status = "نیازمند بررسی";
        profile.LastError = ShortError($"آدرس جاری: {url} | پاسخ صفحه: {detail}");
        profile.LastResult = LooksLikeSubmissionError(pageText)
            ? "سامانه خطا برگرداند؛ پرونده برای جلوگیری از ارسال تکراری به بررسی منتقل شد."
            : "نتیجه ارسال مبهم است؛ برای جلوگیری از ثبت تکراری، پرونده به بررسی منتقل شد.";
        SaveProfileObject(profile);
        SetActiveApplicant(null);
        submissionFlowOpenedUtc = DateTime.MinValue;
        submissionResultWaitStartedUtc = DateTime.MinValue;
        LocalData.Log("پایش نتیجه", $"پس از CAPTCHA، نتیجه قطعی برای پرونده {profile.Get("name")} دریافت نشد؛ جزئیات ذخیره و پرونده از صف فعال خارج شد.");
        ShowBalloon("نتیجه پرونده مشخص نشد", "شرح پاسخ ذخیره شد؛ برای جلوگیری از ثبت تکراری، پرونده بعدی خودکار ارسال نمی‌شود.");
        ReloadQueue(); ReloadProfiles();
    }

    private static string ShortError(string? value, int maxLength = 1800)
    {
        string clean = (value ?? "").Replace('\r', ' ').Replace('\n', ' ').Trim();
        return clean.Length <= maxLength ? clean : clean[..maxLength] + "…";
    }

    private static bool IsCapacityFullText(string? value)
    {
        // The portal may describe a full booking date rather than using the word
        // "capacity" (for example: "تاریخ پر است به مشهد").
        // Normalize Persian/Arabic spelling and whitespace before matching.
        string text = (value ?? "")
            .ToLowerInvariant()
            .Replace('\u064A', '\u06CC') // Arabic Yeh -> Persian Yeh
            .Replace('\u0643', '\u06A9') // Arabic Kaf -> Persian Kaf
            .Replace('\u0623', '\u0627')
            .Replace('\u0625', '\u0627')
            .Replace('\u0622', '\u0627')
            .Replace('\u200C', ' ')
            .Replace('\u200F', ' ')
            .Replace('\uFEFF', ' ');
        text = string.Join(' ', text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));

        string[] phrases =
        [
            "capacity is full", "capacity full", "fully booked", "no appointment available",
            "no appointments available", "no slots available", "all appointments are booked",
            "date is full", "booking date is full", "no slots for this date",
            "ظرفیت تکمیل", "تکمیل ظرفیت", "ظرفیت پر", "نوبت موجود نیست", "نوبت تکمیل", "نوبت پر شده",
            "تاریخ پر است", "تاریخ مورد نظر پر است", "تاریخ انتخابی پر است",
            "تاریخ نوبت پر است", "این تاریخ پر است", "وقت پر است", "تمام نوبت ها پر شده"
        ];
        return phrases.Any(phrase => text.Contains(phrase, StringComparison.OrdinalIgnoreCase));
    }

    private static bool LooksLikeSubmissionError(string? value)
    {
        string text = (value ?? "").ToLowerInvariant();
        string[] indicators = ["error", "invalid", "failed", "failure", "denied", "required", "خطا", "نامعتبر", "ناموفق", "ثبت نشد", "تأیید نشد"];
        return indicators.Any(indicator => text.Contains(indicator, StringComparison.OrdinalIgnoreCase));
    }

    private async Task HandleUnexpectedSubmissionNavigationAsync(string currentUrl)
    {
        if (!activeApplicantId.HasValue || submissionFlowOpenedUtc == DateTime.MinValue || browser.CoreWebView2 == null)
            return;
        if (DateTime.UtcNow - submissionFlowOpenedUtc < TimeSpan.FromSeconds(1)) return;
        if (!Uri.TryCreate(currentUrl, UriKind.Absolute, out Uri? uri) ||
            (uri.Scheme != Uri.UriSchemeHttp && uri.Scheme != Uri.UriSchemeHttps))
            return;

        string textJson = await browser.CoreWebView2.ExecuteScriptAsync("document.body ? document.body.innerText : ''");
        string pageText = JsonSerializer.Deserialize<string>(textJson) ?? "";
        ApplicantProfile? profile = LocalData.LoadProfiles().FirstOrDefault(p => p.Id == activeApplicantId.Value);
        if (profile == null) { SetActiveApplicant(null); submissionFlowOpenedUtc = DateTime.MinValue; submissionResultWaitStartedUtc = DateTime.MinValue; return; }

        if (IsCapacityFullText(pageText))
        {
            profile.Status = "در انتظار ظرفیت";
            profile.LastError = "";
            profile.LastResult = "تاریخ/ظرفیت نوبت پر است؛ همان پرونده در صف انتظار باقی می‌ماند.";
            SaveProfileObject(profile);
            SetActiveApplicant(profile.Id);
            submissionFlowOpenedUtc = DateTime.MinValue;
            submissionResultWaitStartedUtc = DateTime.MinValue;
            unavailableCheckCount = 0;
            lastAvailabilityProbeUtc = DateTime.UtcNow;
            LocalData.Log("ظرفیت تکمیل", $"ثبت پرونده {profile.Get("name")} به علت پیام ظرفیت انجام نشد؛ پرونده حفظ و پس از فاصله کنترل‌شده دوباره آماده می‌شود.");
            ShowBalloon("ظرفیت نوبت تکمیل است", "همین پرونده حفظ شد؛ پس از ۳۰ ثانیه چرخه با تأیید اپراتور دوباره آغاز می‌شود.");
            browser.CoreWebView2.Navigate(OfficialUrl);
            ReloadQueue(); ReloadProfiles();
            return;
        }

        string reason = ShortError(pageText);
        if (string.IsNullOrWhiteSpace(reason)) reason = "سامانه پس از شروع ارسال به صفحه‌ای غیر از صفحه رسید منتقل شد؛ نتیجه قطعی نیست.";
        reason = ShortError($"آدرس پاسخ: {currentUrl} | پیام صفحه: {reason}");
        bool explicitError = LooksLikeSubmissionError(pageText);
        profile.Status = "نیازمند بررسی";
        profile.LastError = reason;
        profile.LastResult = explicitError
            ? "سامانه پیام خطا برگرداند؛ پرونده برای جلوگیری از ثبت تکراری به بررسی منتقل شد."
            : "پاسخ قطعی/رسید دریافت نشد؛ پرونده برای جلوگیری از ثبت تکراری به بررسی منتقل شد.";
        SaveProfileObject(profile);
        SetActiveApplicant(null);
        submissionFlowOpenedUtc = DateTime.MinValue;
        submissionResultWaitStartedUtc = DateTime.MinValue;
        LocalData.Log("خطای ثبت", $"نتیجه پرونده {profile.Get("name")} رسید موفق نبود؛ شرح پاسخ ذخیره شد و پرونده بعدی در صف بررسی می‌شود.");
        ShowBalloon("ثبت این پرونده تأیید نشد", "علت در پرونده ذخیره شد؛ صف به پرونده بعدی می‌رود.");
        ReloadQueue(); ReloadProfiles();
    }

    private static bool IsAppointmentFormUrl(string? address)
    {
        if (!Uri.TryCreate(address, UriKind.Absolute, out Uri? uri)) return false;
        return uri.Host.Equals("ivsf.gsia.gov.af", StringComparison.OrdinalIgnoreCase)
            && uri.AbsolutePath.TrimEnd('/').Equals("/appointment_form", StringComparison.OrdinalIgnoreCase);
    }

    private async Task ProcessNextQueuedAsync()
    {
        if (queueProcessingBusy) return;
        if (activeApplicantId.HasValue)
        {
            MessageBox.Show("یک پرونده فعال در انتظار تأیید یا رسید است. ابتدا همان پرونده را تعیین تکلیف کنید.");
            return;
        }
        if (!IsAppointmentFormUrl(browser.Source?.ToString()))
        {
            if (browser.CoreWebView2 != null) browser.CoreWebView2.Navigate(OfficialUrl);
            MessageBox.Show("فرم رسمی باز شد. پس از بارگذاری کامل صفحه، دوباره «تکمیل پرونده بعدی» را بزنید.");
            return;
        }
        ApplicantProfile? next = LocalData.LoadProfiles().Where(p => p.Status is "در صف" or "در انتظار")
            .OrderBy(p => p.CreatedAt).FirstOrDefault();
        if (next == null) { MessageBox.Show("پرونده آماده‌ای در صف وجود ندارد."); return; }
        queueProcessingBusy = true;
        try
        {
            next.Status = "در حال تکمیل";
            SaveProfileObject(next);
            SetActiveApplicant(next.Id);
            LocalData.Log("صف", $"پردازش پرونده {next.Get("name")} شروع شد.");
            ReloadQueue(); ReloadProfiles();
            await FillProfileAsync(next);
        }
        finally { queueProcessingBusy = false; }
    }

    private async Task FillSelectedProfileAsync()
    {
        ApplicantProfile? profile = GetSelectedProfile();
        if (profile == null) { MessageBox.Show("ابتدا پرونده متقاضی را در زبانه پرونده‌ها انتخاب کنید."); return; }
        if (queueProcessingBusy) return;
        if (!IsAppointmentFormUrl(browser.Source?.ToString()))
        {
            if (webReady && browser.CoreWebView2 != null) browser.CoreWebView2.Navigate(OfficialUrl);
            MessageBox.Show("ابتدا فرم رسمی باز می‌شود. پس از بارگذاری کامل صفحه، دوباره تکمیل پرونده را اجرا کنید.");
            return;
        }
        if (activeApplicantId.HasValue && activeApplicantId.Value != profile.Id)
        {
            MessageBox.Show("پرونده دیگری فعال است؛ ابتدا همان پرونده را تعیین تکلیف کنید.");
            return;
        }
        queueProcessingBusy = true;
        try
        {
            SetActiveApplicant(profile.Id);
            if (profile.Status is "پیش‌نویس" or "در انتظار" or "در صف") { profile.Status = "در حال تکمیل"; SaveProfileObject(profile); ReloadProfiles(); ReloadQueue(); }
            await FillProfileAsync(profile);
        }
        finally { queueProcessingBusy = false; }
    }

    private async Task FillProfileAsync(ApplicantProfile profile, bool automaticQueue = false)
    {
        ShowPage("browser");
        if (!webReady || browser.CoreWebView2 == null)
        {
            if (!automaticQueue) MessageBox.Show("مرورگر داخلی هنوز آماده نیست.");
            return;
        }
        if (IsReceiptUrl(browser.Source?.ToString()))
        {
            if (!automaticQueue) MessageBox.Show("صفحه رسید باز است؛ ابتدا فرم رسمی را باز کنید.");
            return;
        }

        profile.AttemptCount++;
        profile.LastAttemptAt = DateTime.Now.ToString("O");
        profile.LastError = "";
        profile.LastResult = "در حال تکمیل اطلاعات فرم";
        SaveProfileObject(profile);

        var missing = FormSchema.Fields
            .Where(x => x.Required && string.IsNullOrWhiteSpace(profile.Get(x.Name)))
            .Select(x => x.Caption).ToList();

        string birthDate = profile.Get("date_of_birth").Trim();
        if (!DateTime.TryParseExact(birthDate, "yyyy/MM/dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out _))
            missing.Add("تاریخ تولد با قالب YYYY/MM/DD");

        string returnDate = NormalizeDate(profile.Get("last_return_date_to_afghanistan"));
        if (string.IsNullOrWhiteSpace(returnDate))
            missing.Add("تاریخ آخرین بازگشت به افغانستان (میلادی)");

        if (string.IsNullOrWhiteSpace(profile.DocumentPath) || !File.Exists(profile.DocumentPath))
            missing.Add("فایل معتبر تذکره");

        var values = new Dictionary<string, string>(profile.Values, StringComparer.OrdinalIgnoreCase);
        if (!string.IsNullOrWhiteSpace(returnDate))
            values["last_return_date_to_afghanistan"] = returnDate;

        string json = JsonSerializer.Serialize(values);
        // Use the exact field names exposed by the official form HTML.
        // team2/team3 are option values for the "team" select, not field names.
        string fieldNamesJson = JsonSerializer.Serialize(FormSchema.Fields.Select(x => x.Name).ToArray());
        string script = """
            (function(values, fieldNames) {
              const form = document.querySelector('form.appointment-form');
              if (!form) return 'FORM_NOT_FOUND';
              let count = 0;
              const invalid = [];
              const dispatch = el => {
                el.dispatchEvent(new Event('input', { bubbles: true }));
                el.dispatchEvent(new Event('change', { bubbles: true }));
              };

              // Clear all fields owned by the applicant profile so data from the
              // previous applicant cannot leak into this applicant's form.
              for (const name of fieldNames) {
                const elements = form.querySelectorAll('[name="' + CSS.escape(name) + '"]');
                for (const el of elements) {
                  if (el.type === 'hidden' || el.type === 'file') continue;
                  if (el.tagName === 'SELECT') {
                    const emptyIndex = Array.from(el.options).findIndex(option => option.value === '');
                    el.selectedIndex = emptyIndex;
                  } else if (el.type === 'checkbox' || el.type === 'radio') {
                    el.checked = false;
                  } else if ('value' in el) {
                    el.value = '';
                  }
                  dispatch(el);
                }
              }

              // Clear the previous applicant's document before attempting this upload.
              const fileInput = form.querySelector('[name="document_tazkira"]');
              if (fileInput && fileInput.type === 'file') {
                fileInput.value = '';
                dispatch(fileInput);
              }

              // Activate the correct conditional document selector before filling it.
              const teamInput = form.querySelector('[name="team"]');
              if (teamInput && values.team) {
                teamInput.value = String(values.team);
                dispatch(teamInput);
                if (typeof window.showSubOptions === 'function') window.showSubOptions();
              }

              // FormSchema names match the site's actual [name] attributes.
              const normalizeOptionText = value => String(value ?? '')
                .normalize('NFKC')
                .replace(/[\u064A\u0649]/g, 'ی')
                .replace(/[آأإٱ]/g, 'ا')
                .replace(/\u0643/g, 'ک')
                .replace(/[\u200c\u200f\ufeff]/g, '')
                .replace(/\s+/g, ' ')
                .trim()
                .toLocaleLowerCase();

              for (const [name, value] of Object.entries(values)) {
                if (name.startsWith('__label:')) {
                  const fieldName = name.substring(8);
                  const siteName = fieldName;
                  const select = form.elements.namedItem(siteName);
                  if (!select || !select.options) {
                    invalid.push(siteName + ':SELECT_NOT_FOUND');
                    continue;
                  }
                  const rawValue = values[fieldName] ?? values[siteName] ?? '';
                  // Older applicant records may contain the shorter label used by v2.4.0.
                  // Resolve that known legacy label to the exact label present in the portal.
                  const legacyLabelAliases = {
                    team2_detail: { 'پاسپورت خانوار': 'پاسپورت خانوار (دارای نوبت کفالت)' },
                    team3_detail: { 'پاسپورت خانوار': 'پاسپورت خانوار (دارای نوبت کفالت)' }
                  };
                  const legacyLabel = legacyLabelAliases[fieldName]?.[String(value).trim()];
                  const wanted = normalizeOptionText(legacyLabel || value);
                  const options = Array.from(select.options);
                  // Labels are authoritative when option values are duplicated (e.g. all
                  // document types on the portal use value="foreign").
                  const option = options.find(o => normalizeOptionText(o.textContent) === wanted)
                    || options.find(o => normalizeOptionText(o.label) === wanted)
                    || (() => {
                      const sameValue = options.filter(o =>
                        String(o.value) === String(rawValue) && String(rawValue).trim() !== '');
                      return sameValue.length === 1 ? sameValue[0] : null;
                    })();
                  if (option) {
                    select.value = option.value;
                    dispatch(select);
                    if (select.value !== String(option.value))
                      invalid.push(siteName + ':OPTION_SELECTION_FAILED');
                  } else {
                    invalid.push(siteName + ':OPTION_NOT_FOUND');
                  }
                  continue;
                }

                const siteName = name;
                const el = form.querySelector('[name="' + CSS.escape(siteName) + '"]');
                if (!el) {
                  if (String(value).trim()) invalid.push(siteName + ':FIELD_NOT_FOUND');
                  continue;
                }
                if (el.type === 'file' || el.type === 'hidden') continue;
                if (el.disabled) {
                  if (String(value).trim()) invalid.push(name + ':FIELD_DISABLED');
                  continue;
                }
                if (el.type === 'date' && value && !/^\d{4}-\d{2}-\d{2}$/.test(value)) {
                  invalid.push(name + ':DATE_FORMAT');
                  continue;
                }
                el.value = String(value);
                if (el.tagName === 'SELECT' && el.value !== String(value)) {
                  const normalizedValue = normalizeOptionText(value);
                  const matchedOption = Array.from(el.options).find(option =>
                    normalizeOptionText(option.value) === normalizedValue ||
                    normalizeOptionText(option.textContent) === normalizedValue ||
                    normalizeOptionText(option.label) === normalizedValue);
                  if (matchedOption) {
                    el.value = matchedOption.value;
                    dispatch(el);
                  }
                  if (el.value !== String(value) && (!matchedOption || el.value !== String(matchedOption.value))) {
                    invalid.push(siteName + ':OPTION_VALUE_NOT_FOUND');
                    continue;
                  }
                }
                dispatch(el);
                if (['team', 'team2_detail', 'team3_detail', 'team2', 'team3'].includes(name) && typeof window.showSubOptions === 'function')
                  window.showSubOptions();
                count++;
              }

              if (typeof window.showSubOptions === 'function') window.showSubOptions();
              const dateInput = form.querySelector('[name="last_return_date_to_afghanistan"]');
              const birthInput = form.querySelector('[name="date_of_birth"]');
              return JSON.stringify({
                status: 'OK',
                count,
                dateValue: dateInput?.value || '',
                birthValue: birthInput?.value || '',
                invalid
              });
            })(__DATA__, __FIELDS__);
            """.Replace("__DATA__", json).Replace("__FIELDS__", fieldNamesJson);

        try
        {
            string result = await browser.CoreWebView2.ExecuteScriptAsync(script);
            if (result.Contains("FORM_NOT_FOUND", StringComparison.Ordinal))
            {
                profile.LastError = ShortError($"آدرس جاری: {browser.Source} | فرم appointment-form در صفحه جاری پیدا نشد.");
                profile.LastResult = "آماده‌سازی انجام نشد؛ فرم دوباره بررسی می‌شود.";
                if (automaticQueue)
                {
                    profile.Status = "در صف";
                    SaveProfileObject(profile);
                    SetActiveApplicant(null);
                    browserStatus.Text = "صف خودکار: فرم هنوز آماده نیست؛ دوباره بررسی می‌شود.";
                }
                else MessageBox.Show("فرم نوبت پیدا نشد. دکمه بازکردن فرم رسمی را بزنید و دوباره تلاش کنید.");
                return;
            }

            string? fillSummaryJson = JsonSerializer.Deserialize<string>(result);
            if (string.IsNullOrWhiteSpace(fillSummaryJson))
                throw new InvalidOperationException("نتیجه انتقال فیلدهای فرم قابل خواندن نیست.");

            using (JsonDocument fillSummary = JsonDocument.Parse(fillSummaryJson))
            {
                JsonElement root = fillSummary.RootElement;
                if (!root.TryGetProperty("status", out JsonElement fillStatus) ||
                    !string.Equals(fillStatus.GetString(), "OK", StringComparison.Ordinal))
                    throw new InvalidOperationException("فرم نتیجه معتبر برای انتقال اطلاعات برنگرداند.");

                if (root.TryGetProperty("invalid", out JsonElement invalidFields) &&
                    invalidFields.ValueKind == JsonValueKind.Array)
                {
                    foreach (JsonElement invalidField in invalidFields.EnumerateArray())
                    {
                        string? fieldName = invalidField.GetString();
                        if (!string.IsNullOrWhiteSpace(fieldName))
                            missing.Add("فیلد فرم قابل تکمیل نبود: " + fieldName);
                    }
                }

                string actualReturnDate = root.TryGetProperty("dateValue", out JsonElement dateElement)
                    ? dateElement.GetString() ?? ""
                    : "";
                string actualBirthDate = root.TryGetProperty("birthValue", out JsonElement birthElement)
                    ? birthElement.GetString() ?? ""
                    : "";
                if (!string.Equals(actualReturnDate, returnDate, StringComparison.Ordinal))
                    missing.Add("تاریخ آخرین بازگشت به فرم منتقل نشد یا مقدار آن با پرونده مطابقت ندارد");
                if (!string.Equals(actualBirthDate, birthDate, StringComparison.Ordinal))
                    missing.Add("تاریخ تولد به فرم منتقل نشد یا مقدار آن با پرونده مطابقت ندارد");
            }

            bool fileUploaded = false;
            string uploadMessage;
            if (!string.IsNullOrWhiteSpace(profile.DocumentPath) && File.Exists(profile.DocumentPath))
            {
                try
                {
                    await UploadDocumentToCurrentFormAsync(profile.DocumentPath);
                    fileUploaded = true;
                    uploadMessage = "فایل تذکره به ورودی فایل فرم متصل شد.";
                }
                catch (Exception uploadError)
                {
                    uploadMessage = "بارگذاری خودکار فایل انجام نشد؛ فایل را با دکمه انتخاب فایل در خود فرم انتخاب کنید. جزئیات: " + uploadError.Message;
                    LocalData.Log("بارگذاری مدرک", $"بارگذاری فایل برای پرونده {profile.Id} ناموفق بود: {uploadError.Message}");
                }
            }
            else uploadMessage = "فایل تذکره انتخاب نشده است.";

            if (!fileUploaded && !missing.Any(x => x.Contains("تذکره", StringComparison.Ordinal)))
                missing.Add(uploadMessage);

            bool profileReady = missing.Count == 0 && fileUploaded;
            profile.LastError = profileReady ? "" : ShortError(string.Join(" | ", missing));
            profile.LastResult = profileReady ? "اطلاعات و فایل آماده؛ منتظر مرحله بعدی سامانه" : "آماده‌سازی ناموفق؛ پرونده برای بررسی ثبت شد.";
            if (profileReady)
            {
                // Filling a profile is preparation only. The official Submit button must
                // never be activated by the background queue; the operator reviews the
                // data and explicitly starts the security/submit step from the UI.
                profile.Status = "آماده تأیید";
                profile.LastResult = "اطلاعات و مدرک آماده است؛ برای بازبینی و اقدام نهایی کاربر منتظر می‌ماند.";
                SaveProfileObject(profile);
                SetActiveApplicant(profile.Id);
                LocalData.Log("صف", $"پرونده {profile.Get("name")} آماده شد؛ هیچ کلیک یا ارسالی در مرحله نهایی انجام نشد و تأیید کاربر لازم است.");
            }
            else
            {
                profile.Status = "نیازمند بررسی";
                SaveProfileObject(profile);
                SetActiveApplicant(null);
                LocalData.Log("صف", $"پرونده {profile.Get("name")} به دلیل نقص اطلاعات یا فایل به بررسی دستی منتقل شد.");
            }

            LocalData.Log("فرم", $"انتقال فیلدهای پرونده {profile.Get("name")} انجام شد؛ فایل: {(fileUploaded ? "بارگذاری شد" : "نیازمند انتخاب دستی")}.");
            string message = "اطلاعات متنی پرونده به فرم منتقل شد.\n" + uploadMessage + "\n\n";
            if (missing.Count > 0)
                message += "مواردی که باید اصلاح یا تکمیل شوند:\n" + string.Join("، ", missing) + "\n\n";
            message += !profileReady
                ? "این پرونده کامل نیست و به وضعیت «نیازمند بررسی» منتقل شد. پس از اصلاح، دوباره آن را به صف اضافه کنید."
                : "پرونده آماده بازبینی است. صف خودکار دکمه Submit را کلیک نمی‌کند و هیچ ارسال نهایی انجام نمی‌دهد؛ پس از بررسی اطلاعات و مدرک، خودتان مرحله تأیید امنیتی و ارسال را آغاز کنید.";

            browserStatus.Text = profileReady
                ? "اطلاعات و مدرک آماده است؛ ارسال نهایی فقط با اقدام صریح شما انجام می‌شود."
                : "پرونده نیازمند بررسی است؛ علت در پرونده ذخیره شد.";
            ReloadQueue(); ReloadProfiles(); RefreshDashboardIfVisible();
            if (!automaticQueue)
                MessageBox.Show(message, "نتیجه تکمیل فرم", MessageBoxButtons.OK,
                    profileReady ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
            else
            {
                ShowBalloon(profileReady ? "پرونده آماده مرحله امنیتی است" : "پرونده نیازمند بررسی است",
                    profileReady
                        ? "فرم آماده شد؛ دکمه رسمی ثبت یک‌بار برای نمایش CAPTCHA فعال می‌شود. حل و تأیید CAPTCHA فقط توسط اپراتور انجام می‌شود."
                        : "علت نقص یا خطا در پرونده ذخیره شد.");
                // The queue may click the portal's official Submit button once per
                // prepared attempt to request the portal's capacity/CAPTCHA response.
                // CAPTCHA completion and all security confirmation remain manual.
                if (profileReady)
                    await OpenCaptchaForCurrentFormAsync(requireOperatorApproval: true);
            }
        }
        catch (Exception ex)
        {
            LocalData.Log("خطا", "انتقال اطلاعات فرم ناموفق بود: " + ex.Message);
            profile.Status = "نیازمند بررسی";
            profile.LastError = ShortError($"آدرس جاری: {browser.Source} | {ex.Message}");
            profile.LastResult = "خطا هنگام تکمیل فرم؛ پرونده بعدی در چرخه صف بررسی می‌شود.";
            SaveProfileObject(profile);
            SetActiveApplicant(null);
            browserStatus.Text = "تکمیل پرونده ناموفق بود؛ پرونده به بررسی دستی منتقل شد.";
            ReloadQueue(); ReloadProfiles();
            if (!automaticQueue) MessageBox.Show(ex.Message, "خطا", MessageBoxButtons.OK, MessageBoxIcon.Error);
            else ShowBalloon("خطا در تکمیل پرونده", "پرونده به وضعیت نیازمند بررسی منتقل شد.");
        }
    }

    private static string NormalizeDate(string value)
    {
        if (string.IsNullOrWhiteSpace(value)) return "";
        string[] formats = ["yyyy-MM-dd", "yyyy/MM/dd", "yyyy-M-d", "yyyy/M/d"];
        return DateTime.TryParseExact(value.Trim(), formats, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime parsed)
            ? parsed.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
            : "";
    }

    private async Task UploadDocumentToCurrentFormAsync(string filePath)
    {
        if (browser.CoreWebView2 == null) throw new InvalidOperationException("مرورگر داخلی آماده نیست.");
        string fullPath = Path.GetFullPath(filePath);
        if (!File.Exists(fullPath)) throw new FileNotFoundException("فایل تذکره پیدا نشد.", fullPath);

        await browser.CoreWebView2.CallDevToolsProtocolMethodAsync("DOM.enable", "{}");
        string documentResult = await browser.CoreWebView2.CallDevToolsProtocolMethodAsync("DOM.getDocument", "{}");
        using JsonDocument document = JsonDocument.Parse(documentResult);
        int rootNodeId = document.RootElement.GetProperty("root").GetProperty("nodeId").GetInt32();

        string queryPayload = JsonSerializer.Serialize(new
        {
            nodeId = rootNodeId,
            selector = "form.appointment-form input[type='file'][name='document_tazkira']"
        });
        string queryResult = await browser.CoreWebView2.CallDevToolsProtocolMethodAsync("DOM.querySelector", queryPayload);
        using JsonDocument query = JsonDocument.Parse(queryResult);
        int nodeId = query.RootElement.GetProperty("nodeId").GetInt32();
        if (nodeId == 0)
            throw new InvalidOperationException("ورودی فایل document_tazkira در فرم فعلی پیدا نشد.");

        string setFilesPayload = JsonSerializer.Serialize(new { nodeId, files = new[] { fullPath } });
        await browser.CoreWebView2.CallDevToolsProtocolMethodAsync("DOM.setFileInputFiles", setFilesPayload);

        const string verifyScript = "(() => { const el=document.querySelector('form.appointment-form input[type=file][name=document_tazkira]'); if(!el) return 'MISSING'; if(!el.files || el.files.length===0) return 'EMPTY'; el.dispatchEvent(new Event('input',{bubbles:true})); el.dispatchEvent(new Event('change',{bubbles:true})); return 'OK:' + el.files[0].name; })()";
        string verifyResult = await browser.CoreWebView2.ExecuteScriptAsync(verifyScript);
        string? verification = JsonSerializer.Deserialize<string>(verifyResult);
        if (verification == null || !verification.StartsWith("OK:", StringComparison.Ordinal))
            throw new InvalidOperationException("سامانه فایل انتخاب‌شده را در ورودی تذکره تأیید نکرد.");
    }

    private void MarkActiveApplicantForReview(string issue, string result)
    {
        if (!activeApplicantId.HasValue) return;

        ApplicantProfile? profile = LocalData.LoadProfiles().FirstOrDefault(p => p.Id == activeApplicantId.Value);
        if (profile == null)
        {
            SetActiveApplicant(null);
            return;
        }

        profile.Status = "نیازمند بررسی";
        profile.LastError = ShortError(issue, 900);
        profile.LastResult = result;
        SaveProfileObject(profile);
        SetActiveApplicant(null);
        submissionFlowOpenedUtc = DateTime.MinValue;
        submissionResultWaitStartedUtc = DateTime.MinValue;
        LocalData.Log("اعتبارسنجی پرونده", $"پرونده با شناسه {profile.Id} به علت نقص اطلاعات فرم به بررسی دستی منتقل شد.");
        ReloadQueue();
        ReloadProfiles();
        RefreshDashboardIfVisible();
    }

    private async Task<bool> OpenCaptchaForCurrentFormAsync(bool requireOperatorApproval = true)
    {
        // Prevent a second official Submit click while the current attempt is
        // awaiting CAPTCHA completion or a portal result, even if no profile is selected.
        if (submissionFlowOpenedUtc != DateTime.MinValue)
        {
            browserStatus.Text = "تلاش جاری هنوز تعیین تکلیف نشده است؛ ارسال دوباره مسدود شد.";
            if (requireOperatorApproval)
                ShowBalloon("تلاش قبلی هنوز فعال است", "تا دریافت نتیجه CAPTCHA یا پاسخ ظرفیت، Submit دیگری انجام نمی‌شود.");
            return false;
        }

        if (!webReady || browser.CoreWebView2 == null)
        {
            browserStatus.Text = "مرورگر داخلی آماده نیست؛ دکمه رسمی زده نشد.";
            if (requireOperatorApproval) MessageBox.Show("مرورگر داخلی آماده نیست.");
            return false;
        }

        // No extra operator confirmation dialog: this action is explicitly initiated
        // by the user or queue workflow. CAPTCHA remains human-completed by the operator.
        const string script = """
            (() => {
              const form = document.querySelector('form.appointment-form');
              const button = document.querySelector('#submitAppointment');
              if (!form || !button) return 'FORM_NOT_FOUND';
              const birth = form.querySelector('[name="date_of_birth"]');
              const birthPattern = /^(20\d{2}|19\d{2})\/(0[1-9]|1[0-2])\/(0[1-9]|[12]\d|3[01])$/;
              if (!birth || !birthPattern.test(birth.value || '')) return 'INVALID_BIRTH_DATE';
              const file = form.querySelector('[name="document_tazkira"]');
              if (!file || !file.files || file.files.length === 0) return 'FILE_REQUIRED';
              if (!form.reportValidity()) {
                const invalidNames = Array.from(form.querySelectorAll(':invalid'))
                  .map(el => el.name || el.id || el.getAttribute('aria-label') || el.tagName)
                  .filter(Boolean);
                return 'INVALID_FIELDS:' + invalidNames.join(',');
              }

              // Click only the portal's official Submit button. CAPTCHA widgets may
              // be inserted asynchronously by its handler, so detect them afterwards.
              button.click();
              return 'SUBMIT_CLICKED_CHECK_CAPTCHA';
            })()
            """;

        try
        {
            string raw = await browser.CoreWebView2.ExecuteScriptAsync(script);
            string? result = JsonSerializer.Deserialize<string>(raw);
            switch (result)
            {
                case "SUBMIT_CLICKED_CHECK_CAPTCHA":
                {
                    // Start the operator's eight-second wake-up window immediately
                    // after the official click, before the best-effort DOM detection.
                    submissionFlowOpenedUtc = DateTime.UtcNow;
                    captchaTimeoutNotified = false;
                    submissionResultWaitStartedUtc = DateTime.MinValue;

                    // Give the portal time to create/show its CAPTCHA modal after
                    // the official click, then launch the user's notification script.
                    bool captchaVisible = false;
                    const string captchaVisibilityScript = """
                        (() => {
                          const visible = el => !!el
                            && getComputedStyle(el).display !== 'none'
                            && getComputedStyle(el).visibility !== 'hidden'
                            && el.getBoundingClientRect().width > 0
                            && el.getBoundingClientRect().height > 0;
                          const modal = document.getElementById('captchaModal');
                          if (visible(modal)) return 'VISIBLE';
                          const widget = document.querySelector(
                            '.g-recaptcha, iframe[src*="recaptcha"], #g-recaptcha-response'
                          );
                          return visible(widget) ? 'VISIBLE' : 'WAIT';
                        })()
                        """;
                    for (int attempt = 0; attempt < 60; attempt++)
                    {
                        await Task.Delay(150);
                        string visibilityRaw = await browser.CoreWebView2.ExecuteScriptAsync(captchaVisibilityScript);
                        if (JsonSerializer.Deserialize<string>(visibilityRaw) == "VISIBLE")
                        {
                            captchaVisible = true;
                            break;
                        }
                    }

                    if (captchaVisible)
                    {
                        screenshotHelperLaunchedForCurrentCaptcha = false;
                        if (activeApplicantId.HasValue)
                        {
                            ApplicantProfile? active = LocalData.LoadProfiles().FirstOrDefault(p => p.Id == activeApplicantId.Value);
                            if (active != null)
                            {
                                active.Status = "در حال تکمیل";
                                active.LastResult = "دکمه رسمی یک‌بار فعال شد؛ منتظر تکمیل CAPTCHA توسط اپراتور هستیم.";
                                SaveProfileObject(active);
                                ReloadQueue(); ReloadProfiles();
                            }
                        }
                        browserStatus.Text = "پنجره CAPTCHA باز شد؛ منتظر تکمیل و تأیید انسانی هستیم.";
                        LocalData.Log("تأیید امنیتی", "پنجره CAPTCHA پس از کلیک رسمی شناسایی شد.");
                        await RunScreenshotHelperForCaptchaAsync();
                        return true;
                    }
                    screenshotHelperLaunchedForCurrentCaptcha = false;
                    submissionResultWaitStartedUtc = DateTime.UtcNow;
                    if (activeApplicantId.HasValue)
                    {
                        ApplicantProfile? active = LocalData.LoadProfiles().FirstOrDefault(p => p.Id == activeApplicantId.Value);
                        if (active != null)
                        {
                            active.Status = "در حال تکمیل";
                            active.LastResult = "اقدام رسمی آغاز شد؛ منتظر پاسخ سامانه هستیم.";
                            SaveProfileObject(active);
                            ReloadQueue(); ReloadProfiles();
                        }
                    }
                    browserStatus.Text = "پس از اقدام کاربر، پنجره CAPTCHA شناسایی نشد؛ نتیجه سامانه پایش می‌شود.";
                    LocalData.Log("ارسال رسمی", "دکمه رسمی فعال شد؛ CAPTCHA طی ۹ ثانیه ظاهر نشد و نتیجه سامانه پایش می‌شود.");
                    return true;
                }
                case "SUBMIT_CLICKED_NO_CAPTCHA":
                    screenshotHelperLaunchedForCurrentCaptcha = false;
                    submissionFlowOpenedUtc = DateTime.UtcNow;
                    submissionResultWaitStartedUtc = DateTime.UtcNow;
                    if (activeApplicantId.HasValue)
                    {
                        ApplicantProfile? active = LocalData.LoadProfiles().FirstOrDefault(p => p.Id == activeApplicantId.Value);
                        if (active != null)
                        {
                            active.Status = "در حال تکمیل";
                            active.LastResult = "اقدام نهایی با تأیید کاربر آغاز شد؛ منتظر پاسخ سامانه هستیم.";
                            SaveProfileObject(active);
                            ReloadQueue(); ReloadProfiles();
                        }
                    }
                    browserStatus.Text = "CAPTCHA شناسایی نشد؛ نتیجه اقدام رسمی پایش می‌شود.";
                    LocalData.Log("ارسال رسمی", "اقدام رسمی انجام شد؛ CAPTCHA شناسایی نشد و نتیجه سامانه پایش می‌شود.");
                    return true;
                case "CAPTCHA_PRESENT_PAUSE":
                    browserStatus.Text = "CAPTCHA در صفحه وجود دارد اما پنجره آن باز نشد؛ ادامه خودکار متوقف شد.";
                    LocalData.Log("تأیید امنیتی", "CAPTCHA شناسایی شد اما پنجره آن باز نشد؛ برای جلوگیری از دورزدن کنترل، پرونده متوقف شد.");
                    if (requireOperatorApproval) MessageBox.Show("CAPTCHA در صفحه شناسایی شد، اما پنجره تأیید باز نشد. صفحه را بررسی کنید.");
                    break;
                case "INVALID_BIRTH_DATE":
                    MarkActiveApplicantForReview("تاریخ تولد در فرم رسمی نامعتبر است؛ قالب مورد انتظار YYYY/MM/DD است.", "تاریخ تولد نامعتبر بود؛ پرونده برای اصلاح به بررسی منتقل شد.");
                    browserStatus.Text = "تاریخ تولد نامعتبر است؛ دکمه نهایی زده نشد و پرونده برای اصلاح ثبت شد.";
                    if (requireOperatorApproval) MessageBox.Show("تاریخ تولد باید با قالب YYYY/MM/DD و تاریخ معتبر وارد شود.");
                    break;
                case "FILE_REQUIRED":
                    MarkActiveApplicantForReview("فایل تذکره در فرم رسمی انتخاب نشده یا قابل خواندن نیست.", "مدرک در ورودی فرم موجود نبود؛ پرونده برای اصلاح به بررسی منتقل شد.");
                    browserStatus.Text = "فایل تذکره در فرم انتخاب نشده است؛ دکمه نهایی زده نشد و پرونده برای اصلاح ثبت شد.";
                    if (requireOperatorApproval) MessageBox.Show("فایل تذکره در فرم انتخاب نشده است. ابتدا پرونده را دوباره تکمیل کنید یا فایل را دستی انتخاب کنید.");
                    break;
                case "INVALID_FIELDS":
                    MarkActiveApplicantForReview("یک یا چند فیلد اجباری فرم رسمی خالی یا نامعتبر است.", "اعتبارسنجی فرم ناموفق بود؛ پرونده برای اصلاح به بررسی منتقل شد.");
                    browserStatus.Text = "فرم هنوز فیلد اجباری خالی یا نامعتبر دارد؛ دکمه نهایی زده نشد و پرونده ثبت شد.";
                    if (requireOperatorApproval) MessageBox.Show("فرم هنوز فیلد اجباری خالی یا نامعتبر دارد. پیام خود سامانه را بررسی کنید.");
                    break;
                case string invalidFields when invalidFields.StartsWith("INVALID_FIELDS:", StringComparison.Ordinal):
                    string fieldNames = invalidFields.Substring("INVALID_FIELDS:".Length);
                    MarkActiveApplicantForReview("فیلدهای نامعتبر فرم: " + fieldNames, "اعتبارسنجی فرم ناموفق بود؛ نام فیلدهای نیازمند اصلاح در پرونده ذخیره شد.");
                    browserStatus.Text = "فیلدهای نامعتبر فرم: " + ShortError(fieldNames, 220);
                    LocalData.Log("اعتبارسنجی فرم", "فیلدهای مانع کلیک نهایی: " + fieldNames);
                    if (requireOperatorApproval) MessageBox.Show("این فیلدها باید تکمیل یا اصلاح شوند؛ دکمه نهایی زده نشد:\n" + fieldNames);
                    break;
                case "MODAL_NOT_OPENED":
                    browserStatus.Text = "دکمه Submit فراخوانی شد، اما پنجره CAPTCHA ظاهر نشد.";
                    LocalData.Log("خطای دکمه نهایی", "کلیک رسمی انجام شد ولی captchaModal قابل مشاهده نشد.");
                    if (requireOperatorApproval) MessageBox.Show("دکمه Submit اجرا شد، اما پنجره تأیید امنیتی باز نشد. صفحه را بررسی کنید.");
                    break;
                default:
                    browserStatus.Text = "فرم یا دکمه #submitAppointment پیدا نشد.";
                    if (requireOperatorApproval) MessageBox.Show("فرم یا دکمه Submit در صفحه جاری پیدا نشد. ابتدا فرم رسمی را باز کنید.");
                    break;
            }
        }
        catch (Exception ex)
        {
            LocalData.Log("خطا", "کلیک دکمه رسمی Submit ناموفق بود: " + ex.Message);
            browserStatus.Text = "کلیک دکمه رسمی Submit ناموفق بود: " + ShortError(ex.Message, 180);
            if (requireOperatorApproval)
                MessageBox.Show("بازکردن پنجره تأیید امنیتی ناموفق بود:\n" + ex.Message, "خطا", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        return false;
    }

    private async Task InitializeBrowserAsync()
    {
        try
        {
            await browser.EnsureCoreWebView2Async();
            browser.CoreWebView2.Settings.AreDevToolsEnabled = false;
            browser.CoreWebView2.NavigationStarting += OnNavigationStarting;
            browser.CoreWebView2.NavigationCompleted += OnNavigationCompleted;
            browser.CoreWebView2.SourceChanged += (_, _) => UpdateBrowserAddress();
            webReady = true;
            globalStatus.Text = "● مرورگر آماده";
            dashboardBrowserStatus.Text = "● مرورگر داخلی آماده است";
            dashboardBrowserStatus.ForeColor = AppTheme.Green;
            LocalData.Log("برنامه", "مرورگر داخلی WebView2 آماده شد.");
            await NavigateOfficialAsync();
        }
        catch (Exception ex)
        {
            webReady = false;
            globalStatus.Text = "● مرورگر در دسترس نیست";
            dashboardBrowserStatus.Text = "● مرورگر داخلی در دسترس نیست";
            dashboardBrowserStatus.ForeColor = AppTheme.Red;
            LocalData.Log("خطا", "راه‌اندازی WebView2 ناموفق بود: " + ex.Message);
            MessageBox.Show("Microsoft Edge WebView2 Runtime برای مرورگر داخلی لازم است.\n\n" + ex.Message, "خطای مرورگر", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private async Task NavigateOfficialAsync()
    {
        ShowPage("browser");
        if (!webReady || browser.CoreWebView2 == null) { browserStatus.Text = "مرورگر هنوز آماده نیست."; return; }
        browserStatus.Text = "در حال بازکردن سامانه رسمی...";
        browser.CoreWebView2.Navigate(OfficialUrl);
        LocalData.Log("سامانه", "صفحه فرم رسمی باز شد.");
        await Task.CompletedTask;
    }

    private static bool IsReceiptUrl(string? address)
    {
        if (!Uri.TryCreate(address, UriKind.Absolute, out Uri? uri)) return false;
        bool officialHost = uri.Host.Equals("ivsf.gsia.gov.af", StringComparison.OrdinalIgnoreCase);
        string path = uri.AbsolutePath.TrimEnd('/');
        return officialHost && (
            path.Equals(ReceiptPath, StringComparison.OrdinalIgnoreCase) ||
            path.Equals("/appointment_success", StringComparison.OrdinalIgnoreCase));
    }

    private void OnNavigationStarting(object? sender, CoreWebView2NavigationStartingEventArgs e)
    {
        if (IsReceiptUrl(e.Uri))
        {
            receiptSavedForCurrentPage = false;
            lastSavedUrl = null;
            receiptRetryAfter = DateTime.MinValue;
            browserStatus.Text = "صفحه رسید شناسایی شد؛ ذخیره خودکار پس از بارگذاری انجام می‌شود.";
        }
        else receiptSavedForCurrentPage = false;
    }

    private async void OnNavigationCompleted(object? sender, CoreWebView2NavigationCompletedEventArgs e)
    {
        UpdateBrowserAddress();
        if (!e.IsSuccess)
        {
            browserStatus.Text = "بارگذاری صفحه کامل نشد: " + e.WebErrorStatus;
            if (receiptReturnNavigationPending)
            {
                receiptReturnNavigationPending = false;
                receiptSavedForCurrentPage = true;
                lastAvailabilityProbeUtc = DateTime.UtcNow;
                LocalData.Log("پایش سامانه", "بازگشت از صفحه رسید به فرم رسمی ناموفق شد؛ تلاش مجدد پس از فاصله کنترل‌شده انجام می‌شود.");
            }
            if (activeApplicantId.HasValue && submissionFlowOpenedUtc != DateTime.MinValue)
            {
                ApplicantProfile? failed = LocalData.LoadProfiles().FirstOrDefault(p => p.Id == activeApplicantId.Value);
                if (failed != null)
                {
                    failed.Status = "نیازمند بررسی";
                    failed.LastError = ShortError($"آدرس جاری: {browser.Source} | خطای بارگذاری/ارسال صفحه: {e.WebErrorStatus}");
                    failed.LastResult = "نتیجه ارسال نامشخص؛ برای جلوگیری از ارسال تکراری بررسی لازم است.";
                    SaveProfileObject(failed);
                    LocalData.Log("خطای ثبت", $"خطای ناوبری برای پرونده {failed.Get("name")}: {e.WebErrorStatus}");
                }
                SetActiveApplicant(null);
                submissionFlowOpenedUtc = DateTime.MinValue;
                submissionResultWaitStartedUtc = DateTime.MinValue;
                ReloadQueue(); ReloadProfiles();
            }
            else if (appSettings.AutoQueueEnabled && activeApplicantId.HasValue)
            {
                ApplicantProfile? waiting = LocalData.LoadProfiles().FirstOrDefault(p => p.Id == activeApplicantId.Value);
                if (waiting?.Status == "در انتظار ظرفیت")
                {
                    string address = browser.Source?.ToString() ?? OfficialUrl;
                    if (Uri.TryCreate(address, UriKind.Absolute, out Uri? uri))
                        address = uri.GetLeftPart(UriPartial.Path);
                    string error = ShortError($"خطای شبکه در پایش: {e.WebErrorStatus} | آدرس: {address}");
                    if (!string.Equals(waiting.LastError, error, StringComparison.Ordinal))
                    {
                        waiting.LastError = error;
                        waiting.LastResult = "خطای موقت شبکه هنگام پایش ثبت شد؛ پرونده در انتظار ظرفیت حفظ می‌شود.";
                        SaveProfileObject(waiting);
                        LocalData.Log("خطای پایش", $"خطای شبکه برای پرونده {waiting.Get("name")} ثبت شد؛ پایش با فاصله کنترل‌شده ادامه می‌یابد.");
                        ReloadQueue(); ReloadProfiles();
                    }
                }
            }
            return;
        }
        await CheckReceiptRouteAsync();
        if (receiptReturnNavigationPending)
        {
            receiptReturnNavigationPending = false;
            lastAvailabilityProbeUtc = DateTime.MinValue;
        }
        string currentUrl = browser.Source?.ToString() ?? string.Empty;
        if (!IsReceiptUrl(currentUrl) && submissionFlowOpenedUtc != DateTime.MinValue)
            await HandleUnexpectedSubmissionNavigationAsync(currentUrl);
    }

    private void UpdateBrowserAddress()
    {
        if (!webReady || browser.CoreWebView2 == null) return;
        string url = browser.Source?.ToString() ?? "";
        if (IsReceiptUrl(url)) browserStatus.Text = "صفحه رسید شناسایی شد؛ بایگانی خودکار فعال است.";
        else if (Uri.TryCreate(url, UriKind.Absolute, out Uri? uri)) browserStatus.Text = "صفحه جاری: " + uri.Host + uri.AbsolutePath;
    }

    private async Task CheckReceiptRouteAsync()
    {
        if (!webReady || browser.CoreWebView2 == null || isSavingReceipt) return;
        string? url = browser.Source?.ToString();
        if (!IsReceiptUrl(url) || receiptSavedForCurrentPage || DateTime.Now < receiptRetryAfter || string.Equals(lastSavedUrl, url, StringComparison.OrdinalIgnoreCase)) return;
        await SaveReceiptAsync(url!);
    }

    private async Task SaveReceiptAsync(string url)
    {
        if (isSavingReceipt || receiptSavedForCurrentPage || browser.CoreWebView2 == null) return;
        isSavingReceipt = true;
        string folder = Path.Combine(LocalData.ReceiptsFolder, DateTime.Now.ToString("yyyyMMdd-HHmmss-fff"));
        try
        {
            Directory.CreateDirectory(folder);
            string htmlResult = await browser.CoreWebView2.ExecuteScriptAsync("document.documentElement ? document.documentElement.outerHTML : ''");
            string textResult = await browser.CoreWebView2.ExecuteScriptAsync("document.body ? document.body.innerText : ''");
            string html = JsonSerializer.Deserialize<string>(htmlResult) ?? "";
            string bodyText = JsonSerializer.Deserialize<string>(textResult) ?? "";
            if (string.IsNullOrWhiteSpace(html)) throw new InvalidOperationException("محتوای HTML صفحه رسید خالی است.");
            await File.WriteAllTextAsync(Path.Combine(folder, "receipt.html"), html, new UTF8Encoding(false));
            await File.WriteAllTextAsync(Path.Combine(folder, "receipt.txt"), "URL: " + url + Environment.NewLine + "Saved: " + DateTime.Now.ToString("O") + Environment.NewLine + Environment.NewLine + bodyText, new UTF8Encoding(false));

            bool pngSaved = false;
            try
            {
                await using var stream = new FileStream(Path.Combine(folder, "receipt.png"), FileMode.Create, FileAccess.Write, FileShare.None);
                await browser.CoreWebView2.CapturePreviewAsync(CoreWebView2CapturePreviewImageFormat.Png, stream);
                pngSaved = true;
            }
            catch (Exception ex) { LocalData.Log("رسید", "ذخیره PNG ناموفق بود: " + ex.Message); }

            bool pdfSaved = false;
            try { pdfSaved = await browser.CoreWebView2.PrintToPdfAsync(Path.Combine(folder, "receipt.pdf")); }
            catch (Exception ex) { LocalData.Log("رسید", "ذخیره PDF ناموفق بود: " + ex.Message); }

            await File.WriteAllTextAsync(Path.Combine(folder, "receipt-info.txt"),
                "Yar Bot Nobat receipt archive" + Environment.NewLine + "URL: " + url + Environment.NewLine + "Saved: " + DateTime.Now.ToString("O") + Environment.NewLine +
                "HTML: yes" + Environment.NewLine + "TXT: yes" + Environment.NewLine + "PNG: " + (pngSaved ? "yes" : "no") + Environment.NewLine + "PDF: " + (pdfSaved ? "yes" : "no"), new UTF8Encoding(false));

            receiptSavedForCurrentPage = true; lastSavedUrl = url; receiptRetryAfter = DateTime.MinValue;
            receiptReturnNavigationPending = false;
            if (activeApplicantId.HasValue)
            {
                ApplicantProfile? active = LocalData.LoadProfiles().FirstOrDefault(p => p.Id == activeApplicantId.Value);
                if (active != null)
                {
                    active.Status = "رسید ذخیره شد";
                    active.ReceiptFolder = folder;
                    active.LastError = "";
                    active.LastResult = "ثبت موفق؛ رسید در پوشه بایگانی ذخیره شد.";
                    SaveProfileObject(active);
                }
                SetActiveApplicant(null);
            }
            submissionFlowOpenedUtc = DateTime.MinValue;
            submissionResultWaitStartedUtc = DateTime.MinValue;
            lastAvailabilityProbeUtc = DateTime.MinValue;
            unavailableCheckCount = 0;
            LocalData.Log("رسید", "رسید از مسیر رسمی ذخیره شد: " + folder);
            if (appSettings.AutoQueueEnabled)
                LocalData.Log("صف خودکار", "رسید ذخیره شد؛ آماده‌سازی پرونده بعدی در چرخه بعدی صف آغاز می‌شود.");
            browserStatus.Text = "رسید ذخیره شد: " + folder;
            ShowBalloon("رسید صفحه ذخیره شد", "HTML و متن ذخیره شدند" + (pngSaved ? "؛ PNG" : "") + (pdfSaved ? "؛ PDF" : ""));
            ReloadReceipts(); ReloadProfiles(); ReloadQueue(); RefreshDashboardIfVisible();
        }
        catch (Exception ex)
        {
            receiptRetryAfter = DateTime.Now.AddMinutes(1);
            browserStatus.Text = "ذخیره رسید با خطا روبه‌رو شد؛ تلاش مجدد یک دقیقه بعد.";
            LocalData.Log("خطا", "ذخیره خودکار رسید ناموفق بود: " + ex.Message);
            ShowBalloon("خطا در ذخیره رسید", "صفحه رسید شناسایی شد اما بایگانی کامل نشد.");
        }
        finally { isSavingReceipt = false; }
    }

    private async Task SaveCurrentPageManuallyAsync()
    {
        string? url = browser.Source?.ToString();
        if (string.IsNullOrWhiteSpace(url) || browser.CoreWebView2 == null) { MessageBox.Show("صفحه‌ای برای ذخیره باز نیست."); return; }
        if (!IsReceiptUrl(url)) { MessageBox.Show("صفحه جاری مسیر رسید رسمی نیست."); return; }
        receiptSavedForCurrentPage = false; lastSavedUrl = null;
        await SaveReceiptAsync(url);
    }

    private void ShowSubmitGuidance()
    {
        MessageBox.Show("۱) اطلاعات را با اصل مدارک تطبیق دهید.\n۲) پس از انتخاب پرونده، دکمه «تکمیل پرونده انتخاب‌شده» تاریخ و فیلدها را منتقل می‌کند و فایل تذکره را در ورودی document_tazkira قرار می‌دهد.\n۳) اگر همه فیلدهای اجباری کامل بود، دکمه «بازکردن تأیید امنیتی» را بزنید. برنامه فقط دکمه Submit خود سامانه را برای نمایش پنجره CAPTCHA فعال می‌کند.\n۴) CAPTCHA را شخصاً تکمیل کنید. پس از تأیید معتبر، کد خود سامانه فرم را ارسال می‌کند.\n۵) با انتقال مرورگر داخلی به مسیر appointmetn_teckit، بایگانی رسید به‌طور خودکار آغاز می‌شود.\n\nبرنامه CAPTCHA را حل یا دور نمی‌زند و درخواست‌های متعدد را به‌صورت موازی ارسال نمی‌کند.", "راهنمای ارسال", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    private void ReloadReceipts()
    {
        var rows = new List<ReceiptGridRow>();
        if (Directory.Exists(LocalData.ReceiptsFolder))
        {
            foreach (string folder in Directory.GetDirectories(LocalData.ReceiptsFolder).OrderByDescending(x => x))
            {
                string[] files = Directory.GetFiles(folder).Select(Path.GetFileName).Where(x => x != null).Cast<string>().ToArray();
                rows.Add(new ReceiptGridRow { Folder = folder, Saved = Directory.GetCreationTime(folder).ToString("yyyy/MM/dd HH:mm:ss"), Files = string.Join("، ", files) });
            }
        }
        receiptsGrid.DataSource = new BindingList<ReceiptGridRow>(rows);
    }

    private void OpenReceiptFolder()
    {
        Directory.CreateDirectory(LocalData.ReceiptsFolder);
        Process.Start(new ProcessStartInfo("explorer.exe", LocalData.ReceiptsFolder) { UseShellExecute = true });
    }

    private void OpenSelectedReceipt()
    {
        if (receiptsGrid.CurrentRow == null) { MessageBox.Show("یک رسید را انتخاب کنید."); return; }
        string? folder = receiptsGrid.CurrentRow.Cells["Folder"]?.Value?.ToString();
        if (string.IsNullOrWhiteSpace(folder) || !Directory.Exists(folder)) return;
        string path = new[] { "receipt.pdf", "receipt.html", "receipt.png", "receipt.txt" }.Select(x => Path.Combine(folder, x)).FirstOrDefault(File.Exists) ?? folder;
        Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
    }

    private void ReloadLogs()
    {
        var rows = LocalData.ReadRecentLogs().Select(line =>
        {
            string[] parts = line.Split('\t', 3);
            return new LogGridRow { Time = parts.ElementAtOrDefault(0) ?? "", Category = parts.ElementAtOrDefault(1) ?? "", Message = parts.ElementAtOrDefault(2) ?? line };
        }).ToList();
        logsGrid.DataSource = new BindingList<LogGridRow>(rows);
    }

    private void OpenLogFile()
    {
        string path = Path.Combine(LocalData.RootFolder, "activity.log");
        if (!File.Exists(path)) LocalData.Log("برنامه", "فایل گزارش ایجاد شد.");
        Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
    }

    private void RefreshDashboardIfVisible()
    {
        if (currentPage == "dashboard") ShowPage("dashboard");
    }

    private void ConfigureTray()
    {
        var menu = new ContextMenuStrip();
        menu.Items.Add("بازکردن یار بات نوبت", null, (_, _) => RestoreFromTray());
        menu.Items.Add("بازکردن پوشه رسیدها", null, (_, _) => OpenReceiptFolder());
        menu.Items.Add("خروج کامل", null, (_, _) => { exitRequested = true; tray.Visible = false; Close(); });
        tray.ContextMenuStrip = menu;
        tray.DoubleClick += (_, _) => RestoreFromTray();
    }

    private void RestoreFromTray()
    {
        Show(); WindowState = FormWindowState.Normal; Activate();
    }

    private void ShowBalloon(string title, string message)
    {
        tray.BalloonTipTitle = title; tray.BalloonTipText = message; tray.BalloonTipIcon = ToolTipIcon.Info; tray.ShowBalloonTip(7000);
    }

    private bool IsStartupEnabled()
    {
        try { using RegistryKey? key = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Run", false); return key?.GetValue("YarBotNobat") != null; }
        catch { return false; }
    }

    private void SetWindowsStartupRegistration(bool enabled)
    {
        using RegistryKey? key = Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Windows\CurrentVersion\Run");
        if (key == null) throw new InvalidOperationException("کلید اجرای خودکار ویندوز در دسترس نیست.");
        if (enabled)
        {
            string? exe = Environment.ProcessPath;
            if (string.IsNullOrWhiteSpace(exe)) throw new InvalidOperationException("مسیر فایل اجرایی پیدا نشد.");
            key.SetValue("YarBotNobat", "\"" + exe + "\" --background");
        }
        else key.DeleteValue("YarBotNobat", false);
    }

    private void StartupCheckChanged(object? sender, EventArgs e)
    {
        try
        {
            SetWindowsStartupRegistration(startupCheck.Checked);
            appSettings.StartWithWindows = startupCheck.Checked;
            AppSettingsStore.Save(appSettings);
            LocalData.Log("تنظیمات", startupCheck.Checked ? "اجرای خودکار هنگام ورود ویندوز فعال شد." : "اجرای خودکار هنگام ورود ویندوز غیرفعال شد.");
        }
        catch (Exception ex)
        {
            MessageBox.Show("تغییر اجرای خودکار ناموفق بود:\n" + ex.Message);
            startupCheck.CheckedChanged -= StartupCheckChanged; startupCheck.Checked = IsStartupEnabled(); startupCheck.CheckedChanged += StartupCheckChanged;
        }
    }

    private void KeepWindowsAwake()
    {
        // ES_CONTINUOUS keeps the system awake until explicitly cleared on full exit.
        uint result = SetThreadExecutionState(EsContinuous | EsSystemRequired);
        if (result == 0) LocalData.Log("خطا", "درخواست جلوگیری از Sleep ویندوز ناموفق بود.");
        lastPowerRequestUtc = DateTime.UtcNow;
    }

    private void ReleaseWindowsAwake()
    {
        SetThreadExecutionState(EsContinuous);
        lastPowerRequestUtc = DateTime.MinValue;
    }

    private void UpdateClock()
    {
        if (globalStatus.IsDisposed) return;
        if (appSettings.AutoQueueEnabled)
        {
            if (DateTime.UtcNow - lastPowerRequestUtc > TimeSpan.FromMinutes(1)) KeepWindowsAwake();
        }
        else if (lastPowerRequestUtc != DateTime.MinValue)
        {
            ReleaseWindowsAwake();
        }
        string mode = appSettings.AutoQueueEnabled ? "حالت ۲۴ ساعته فعال" : "پایش دستی";
        globalStatus.Text = (webReady ? "● مرورگر آماده" : "● آماده‌سازی مرورگر") + " | " + mode + " | " + DateTime.Now.ToString("HH:mm:ss");
    }

    private void OnFormClosing(object? sender, FormClosingEventArgs e)
    {
        if (e.CloseReason != CloseReason.UserClosing)
        {
            exitRequested = true;
            routeTimer.Stop();
            clockTimer.Stop();
            queueTimer.Stop();
            mashhadScheduleTimer.Stop();
            captchaAlarmTimer.Stop();
            SetThreadExecutionState(EsContinuous);
            return;
        }
        if (!exitRequested)
        {
            e.Cancel = true; Hide();
            tray.BalloonTipTitle = "یار بات نوبت فعال است";
            tray.BalloonTipText = "برنامه در نوار اعلان‌ها باز می‌ماند. برای خروج کامل از منوی آیکون استفاده کنید.";
            tray.ShowBalloonTip(5000);
            return;
        }
        routeTimer.Stop(); clockTimer.Stop(); queueTimer.Stop(); mashhadScheduleTimer.Stop(); captchaAlarmTimer.Stop(); SetThreadExecutionState(EsContinuous);
        LocalData.Log("برنامه", "برنامه به‌طور کامل بسته شد.");
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            routeTimer.Dispose(); clockTimer.Dispose(); queueTimer.Dispose(); mashhadScheduleTimer.Dispose(); captchaAlarmTimer.Dispose(); SetThreadExecutionState(EsContinuous);
            tray.Visible = false; tray.Dispose(); browser.Dispose();
        }
        base.Dispose(disposing);
    }

    private sealed class ProfileGridRow
    {
        public string Id { get; set; } = "";
        public string Name { get; set; } = "";
        public string Surname { get; set; } = "";
        public string Phone { get; set; } = "";
        public string Place { get; set; } = "";
        public string Document { get; set; } = "";
        public string Status { get; set; } = "";
        public string Error { get; set; } = "";
        public string Note { get; set; } = "";
    }
    private sealed class ReceiptGridRow { public string Folder { get; set; } = ""; public string Saved { get; set; } = ""; public string Files { get; set; } = ""; }
    private sealed class LogGridRow { public string Time { get; set; } = ""; public string Category { get; set; } = ""; public string Message { get; set; } = ""; }
}
