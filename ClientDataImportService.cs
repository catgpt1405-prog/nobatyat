using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

namespace NetYarMohajer;

/// <summary>
/// Imports applicant rows from Excel Open XML workbooks, CSV/TSV, or text copied from Notepad.
/// The source file is read locally and is never uploaded or copied into the repository.
/// </summary>
public static class ClientDataImportService
{
    private static readonly Dictionary<string, string> HeaderAliases = BuildAliases();

    public static List<Dictionary<string, string>> ReadFile(string path)
    {
        string extension = Path.GetExtension(path).ToLowerInvariant();
        return extension switch
        {
            ".xlsx" => RowsToRecords(ReadXlsx(path)),
            ".csv" => ReadDelimitedFile(path, ','),
            ".tsv" => ReadDelimitedFile(path, '\t'),
            ".txt" => ParseText(File.ReadAllText(path, Encoding.UTF8)),
            _ => throw new NotSupportedException("فرمت فایل پشتیبانی نمی‌شود. از XLSX، CSV، TSV یا TXT استفاده کنید.")
        };
    }

    private static List<Dictionary<string, string>> ReadDelimitedFile(string path, char fallback)
    {
        string text = File.ReadAllText(path, Encoding.UTF8);
        string firstLine = text.Replace("\r\n", "\n").Split('\n').FirstOrDefault() ?? "";
        return ParseDelimitedText(text, DetectDelimiter(firstLine) ?? fallback);
    }

    public static List<Dictionary<string, string>> ParseText(string text)
    {
        if (string.IsNullOrWhiteSpace(text))
            throw new InvalidDataException("متن ورودی خالی است.");

        string[] lines = text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
        string first = lines.FirstOrDefault(x => !string.IsNullOrWhiteSpace(x)) ?? "";
        char? delimiter = DetectDelimiter(first);
        if (delimiter is char separator)
        {
            List<Dictionary<string, string>> table = ParseDelimitedText(text, separator, throwOnNoHeader: false);
            if (table.Count > 0) return table;
        }

        var records = new List<Dictionary<string, string>>();
        var current = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (string rawLine in lines)
        {
            string line = rawLine.Trim();
            if (line.Length == 0)
            {
                if (current.Count > 0)
                {
                    records.Add(current);
                    current = new Dictionary<string, string>(StringComparer.Ordinal);
                }
                continue;
            }

            int split = line.IndexOfAny(new[] { ':', '：', '=' });
            if (split <= 0) continue;
            string key = MapHeader(line[..split]);
            if (key.Length == 0) continue;
            current[key] = line[(split + 1)..].Trim();
        }

        if (current.Count > 0) records.Add(current);
        if (records.Count == 0)
            throw new InvalidDataException("ستون یا برچسب قابل‌شناسایی پیدا نشد. در متن از قالب «نام: علی» یا جدول دارای سرستون استفاده کنید.");
        return records;
    }

    private static List<Dictionary<string, string>> ParseDelimitedText(string text, char delimiter, bool throwOnNoHeader = true)
    {
        List<List<string>> rows = ParseDelimitedRows(text, delimiter);
        int headerIndex = rows.FindIndex(r => r.Any(v => !string.IsNullOrWhiteSpace(v)));
        if (headerIndex < 0) return new();

        List<string> headers = rows[headerIndex];
        string[] mapped = headers.Select(MapHeader).ToArray();
        if (mapped.Count(x => x.Length > 0) == 0)
        {
            if (throwOnNoHeader) throw new InvalidDataException("در ردیف اول، سرستون شناخته‌شده‌ای مانند «نام»، «تخلص» یا «شماره تماس» پیدا نشد.");
            return new();
        }

        var result = new List<Dictionary<string, string>>();
        for (int r = headerIndex + 1; r < rows.Count; r++)
        {
            var record = new Dictionary<string, string>(StringComparer.Ordinal);
            for (int c = 0; c < Math.Min(mapped.Length, rows[r].Count); c++)
            {
                if (mapped[c].Length == 0) continue;
                string value = rows[r][c].Trim();
                if (value.Length > 0) record[mapped[c]] = NormalizeImportedValue(mapped[c], value);
            }
            if (record.Count > 0) result.Add(record);
        }

        if (result.Count == 0 && throwOnNoHeader)
            throw new InvalidDataException("سرستون‌ها پیدا شدند، اما هیچ ردیف اطلاعاتی برای ورود وجود ندارد.");
        return result;
    }

    private static List<Dictionary<string, string>> RowsToRecords(List<List<string>> rows)
    {
        int headerIndex = rows.FindIndex(r => r.Any(v => !string.IsNullOrWhiteSpace(v)));
        if (headerIndex < 0) throw new InvalidDataException("فایل Excel خالی است.");

        string[] mapped = rows[headerIndex].Select(MapHeader).ToArray();
        if (mapped.Count(x => x.Length > 0) == 0)
            throw new InvalidDataException("سرستون شناخته‌شده‌ای در ردیف اول Excel پیدا نشد.");

        var result = new List<Dictionary<string, string>>();
        for (int r = headerIndex + 1; r < rows.Count; r++)
        {
            var record = new Dictionary<string, string>(StringComparer.Ordinal);
            for (int c = 0; c < Math.Min(mapped.Length, rows[r].Count); c++)
            {
                if (mapped[c].Length == 0) continue;
                string value = rows[r][c].Trim();
                if (value.Length > 0) record[mapped[c]] = NormalizeImportedValue(mapped[c], value);
            }
            if (record.Count > 0) result.Add(record);
        }

        if (result.Count == 0) throw new InvalidDataException("در فایل Excel ردیف اطلاعاتی برای ورود پیدا نشد.");
        return result;
    }

    private static List<List<string>> ParseDelimitedRows(string text, char delimiter)
    {
        var rows = new List<List<string>>();
        var row = new List<string>();
        var cell = new StringBuilder();
        bool quoted = false;

        for (int i = 0; i < text.Length; i++)
        {
            char ch = text[i];
            if (ch == '"')
            {
                if (quoted && i + 1 < text.Length && text[i + 1] == '"')
                {
                    cell.Append('"');
                    i++;
                }
                else quoted = !quoted;
            }
            else if (ch == delimiter && !quoted)
            {
                row.Add(cell.ToString());
                cell.Clear();
            }
            else if ((ch == '\r' || ch == '\n') && !quoted)
            {
                if (ch == '\r' && i + 1 < text.Length && text[i + 1] == '\n') i++;
                row.Add(cell.ToString());
                cell.Clear();
                if (row.Any(x => x.Length > 0)) rows.Add(row);
                row = new List<string>();
            }
            else cell.Append(ch);
        }

        row.Add(cell.ToString());
        if (row.Any(x => x.Length > 0)) rows.Add(row);
        return rows;
    }

    private static List<List<string>> ReadXlsx(string path)
    {
        using ZipArchive archive = ZipFile.OpenRead(path);
        XDocument workbook = LoadXml(archive, "xl/workbook.xml");
        XDocument relationships = LoadXml(archive, "xl/_rels/workbook.xml.rels");
        XElement? firstSheet = workbook.Descendants().FirstOrDefault(x => x.Name.LocalName == "sheet");
        string relationshipId = firstSheet?.Attributes().FirstOrDefault(a => a.Name.LocalName == "id")?.Value
            ?? throw new InvalidDataException("در فایل Excel برگه‌ای پیدا نشد.");
        XElement? relation = relationships.Descendants().FirstOrDefault(x =>
            x.Name.LocalName == "Relationship" && (string?)x.Attribute("Id") == relationshipId);
        string target = (string?)relation?.Attribute("Target")
            ?? throw new InvalidDataException("مسیر برگه Excel قابل خواندن نیست.");
        string sheetPath = target.StartsWith("/", StringComparison.Ordinal)
            ? target.TrimStart('/')
            : target.StartsWith("xl/", StringComparison.Ordinal) ? target : "xl/" + target;
        XDocument sheet = LoadXml(archive, sheetPath);

        var sharedStrings = new List<string>();
        ZipArchiveEntry? stringsEntry = archive.GetEntry("xl/sharedStrings.xml");
        if (stringsEntry is not null)
        {
            using Stream stream = stringsEntry.Open();
            XDocument stringsDoc = XDocument.Load(stream);
            foreach (XElement item in stringsDoc.Descendants().Where(x => x.Name.LocalName == "si"))
                sharedStrings.Add(string.Concat(item.Descendants().Where(x => x.Name.LocalName == "t").Select(x => x.Value)));
        }

        var rows = new List<List<string>>();
        foreach (XElement rowElement in sheet.Descendants().Where(x => x.Name.LocalName == "row"))
        {
            var cells = new SortedDictionary<int, string>();
            foreach (XElement cell in rowElement.Elements().Where(x => x.Name.LocalName == "c"))
            {
                string reference = (string?)cell.Attribute("r") ?? "";
                int column = ColumnIndex(reference);
                string type = (string?)cell.Attribute("t") ?? "";
                string value = cell.Elements().FirstOrDefault(x => x.Name.LocalName == "v")?.Value ?? "";

                if (type == "s" && int.TryParse(value, out int sharedIndex) &&
                    sharedIndex >= 0 && sharedIndex < sharedStrings.Count)
                    value = sharedStrings[sharedIndex];
                else if (type == "inlineStr")
                    value = string.Concat(cell.Descendants().Where(x => x.Name.LocalName == "t").Select(x => x.Value));

                cells[column] = value;
            }

            if (cells.Count == 0) continue;
            var values = new List<string>(Enumerable.Repeat("", cells.Keys.Max() + 1));
            foreach (var item in cells) values[item.Key] = item.Value;
            rows.Add(values);
        }
        return rows;
    }

    private static XDocument LoadXml(ZipArchive archive, string path)
    {
        ZipArchiveEntry entry = archive.GetEntry(path)
            ?? throw new InvalidDataException("ساختار فایل Excel ناقص است: " + path);
        using Stream stream = entry.Open();
        return XDocument.Load(stream);
    }

    private static int ColumnIndex(string cellReference)
    {
        int value = 0;
        foreach (char ch in cellReference)
        {
            if (!char.IsLetter(ch)) break;
            value = (value * 26) + (char.ToUpperInvariant(ch) - 'A' + 1);
        }
        return Math.Max(0, value - 1);
    }

    private static char? DetectDelimiter(string firstLine)
    {
        char[] candidates = { '\t', ',', ';' };
        return candidates.Select(c => (Delimiter: c, Count: firstLine.Count(ch => ch == c)))
            .Where(x => x.Count > 0)
            .OrderByDescending(x => x.Count)
            .Select(x => (char?)x.Delimiter)
            .FirstOrDefault();
    }

    private static string MapHeader(string header)
    {
        string normalized = NormalizeHeader(header);
        return HeaderAliases.GetValueOrDefault(normalized, "");
    }

    private static string NormalizeHeader(string value)
    {
        value = value.Trim().ToLowerInvariant().Replace('ي', 'ی').Replace('ك', 'ک');
        return new string(value.Where(char.IsLetterOrDigit).ToArray());
    }

    private static Dictionary<string, string> BuildAliases()
    {
        var result = new Dictionary<string, string>(StringComparer.Ordinal);
        void Add(string key, params string[] aliases)
        {
            result[NormalizeHeader(key)] = key;
            foreach (string alias in aliases) result[NormalizeHeader(alias)] = key;
        }

        Add("name", "نام", "نام متقاضی", "first name", "given name");
        Add("surname", "تخلص", "نام خانوادگی", "نام فامیلی", "last name", "family name");
        Add("fathers_name", "نام پدر", "ولد", "father name", "fathers name");
        Add("grandfathers_name", "نام پدرکلان", "نام پدر کلان", "ولدیت", "grandfather name");
        Add("mothers_name", "نام مادر", "mother name");
        Add("date_of_birth", "تاریخ تولد", "تولد", "birth date", "date of birth");
        Add("gender", "جنسیت", "sex");
        Add("occupation", "وظیفه", "شغل", "occupation", "job");
        Add("religion", "دین", "religion");
        Add("country", "کشور محل تولد", "کشور تولد", "country");
        Add("province", "ولایت محل تولد", "ولایت", "province");
        Add("city", "شهر", "ولسوالی", "شهر ولسوالی", "city", "district");
        Add("duration_of_residence_abroad", "مدت زندگی در خارج", "مدت اقامت در خارج", "duration abroad");
        Add("last_return_date_to_afghanistan", "آخرین بازگشت به افغانستان", "تاریخ بازگشت", "last return date");
        Add("current_residenced", "محل سکونت فعلی", "آدرس فعلی", "current residence", "current address");
        Add("Number_of_children", "تعداد اعضای فامیل", "تعداد فرزندان", "تعداد اطفال", "number of children");
        Add("Ch_names", "نام‌های اعضای فامیل", "نام اعضای فامیل", "children names", "family members");
        Add("marital_status", "حالت مدنی", "وضعیت تأهل", "marital status");
        Add("mother_tongue", "زبان مادری", "زبان", "mother tongue");
        Add("thumbprint", "قوم", "قومیت", "ethnicity");
        Add("phone_number", "شماره تماس", "شماره تلفن", "موبایل", "تلفن", "phone", "phone number", "mobile");
        Add("email_address", "ایمیل", "پست الکترونیک", "email", "email address");
        Add("post_address", "آدرس پوستی", "آدرس پستی", "نشانی", "postal address", "address");
        Add("team", "محل ثبت‌نام", "محل ثبت نام", "مرکز ثبت نام", "مرکز", "team", "center");
        Add("team_detail_label", "نوع سند خارجی", "نوع مدرک", "نوع سند", "document type");
        Add("foreign_document_number", "شماره سند خارجی", "شماره مدرک", "شماره سند", "document number");
        return result;
    }

    private static string NormalizeImportedValue(string key, string value)
    {
        if ((key is "date_of_birth" or "last_return_date_to_afghanistan") &&
            double.TryParse(value, System.Globalization.NumberStyles.Float,
                System.Globalization.CultureInfo.InvariantCulture, out double serial) &&
            serial > 1 && serial < 100000)
        {
            try { value = DateTime.FromOADate(serial).ToString("yyyy/MM/dd", System.Globalization.CultureInfo.InvariantCulture); }
            catch (ArgumentException) { }
        }
        return NormalizeChoice(key, value);
    }

    private static string NormalizeChoice(string key, string value)
    {
        string normalized = NormalizeHeader(value);
        return key switch
        {
            "gender" when normalized is "مرد" or "male" => "Male",
            "gender" when normalized is "زن" or "female" => "Female",
            "marital_status" when normalized is "متاهل" or "married" => "Married",
            "marital_status" when normalized is "مجرد" or "unmarried" or "single" => "Unmarried",
            "team" when normalized.Contains("مشهد") || normalized == "team3" => "team3",
            "team" when normalized.Contains("زاهدان") || normalized == "team2" => "team2",
            "occupation" when normalized.Contains("آزاد") || normalized == "selfemployed" => "self-employed",
            "occupation" when normalized.Contains("کارگر") || normalized == "skilledworker" => "skilledworker",
            "occupation" when normalized.Contains("بیکار") || normalized == "unemployed" => "Unemployed",
            _ => value.Trim()
        };
    }
}