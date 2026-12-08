using System.Drawing;
using System.Drawing.Text;
using System.Text.Json;
using System.Windows.Forms;

namespace NetYarMohajer.V3;

public enum AppTheme { Light, Dark }

public static class ThemeManager
{
    private sealed record ThemeSettings(AppTheme Mode);
    private static readonly string SettingsPath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "NetYarMohajer", "settings.json");

    private static readonly string PersianFontFamily = FindPersianFontFamily();
    private static readonly ToolTip OverflowToolTip = new() { ShowAlways = true, InitialDelay = 350 };

    public static AppTheme Current { get; private set; } = Load();

    public static Font CreatePersianFont(float size, FontStyle style = FontStyle.Regular) =>
        new(PersianFontFamily, size, style, GraphicsUnit.Point);

    public static AppTheme Toggle()
    {
        Current = Current == AppTheme.Light ? AppTheme.Dark : AppTheme.Light;
        Save();
        return Current;
    }

    public static void Apply(Control root, AppTheme? mode = null)
    {
        bool dark = (mode ?? Current) == AppTheme.Dark;
        Color surface = dark ? Color.FromArgb(30, 41, 55) : Color.White;
        Color canvas = dark ? Color.FromArgb(17, 25, 38) : Color.FromArgb(241, 245, 249);
        Color text = dark ? Color.FromArgb(232, 238, 245) : Color.FromArgb(30, 43, 58);
        Color muted = dark ? Color.FromArgb(169, 183, 199) : Color.FromArgb(105, 121, 139);
        ApplyRecursive(root, surface, canvas, text, muted, dark);
    }

    private static void ApplyRecursive(Control control, Color surface, Color canvas, Color text, Color muted, bool dark)
    {
        if (!string.Equals(control.Font.Name, PersianFontFamily, StringComparison.OrdinalIgnoreCase))
        {
            control.Font = new Font(PersianFontFamily, control.Font.Size, control.Font.Style, GraphicsUnit.Point);
        }

        if (control is Form || control is UserControl || control is TabPage)
            control.BackColor = canvas;
        else if (control is TableLayoutPanel || control is FlowLayoutPanel)
            control.BackColor = control.Parent is Form ? canvas : control.BackColor;

        if (control is TextBoxBase || control is ComboBox || control is ListBox || control is DateTimePicker)
        {
            control.BackColor = surface;
            control.ForeColor = text;
        }
        else if (control is Label label)
        {
            label.ForeColor = label.Font.Bold ? text : muted;
            label.AutoEllipsis = true;
            OverflowToolTip.SetToolTip(label, label.Text);
        }
        else if (control is DataGridView grid)
        {
            grid.BackgroundColor = canvas;
            grid.DefaultCellStyle.BackColor = surface;
            grid.DefaultCellStyle.ForeColor = text;
            grid.ColumnHeadersDefaultCellStyle.BackColor = dark
                ? Color.FromArgb(43, 57, 74)
                : Color.FromArgb(226, 233, 241);
            grid.ColumnHeadersDefaultCellStyle.ForeColor = text;
            grid.AlternatingRowsDefaultCellStyle.BackColor = dark
                ? Color.FromArgb(37, 50, 66)
                : Color.FromArgb(247, 249, 252);
            grid.DefaultCellStyle.Font = control.Font;
            grid.ColumnHeadersDefaultCellStyle.Font = new Font(PersianFontFamily, control.Font.Size, FontStyle.Bold);
            grid.RowHeadersDefaultCellStyle.Font = control.Font;
        }
        else if (control is Button button)
        {
            button.AutoEllipsis = true;
            OverflowToolTip.SetToolTip(button, button.Text);
        }
        else if (control is Panel panel && panel.Dock == DockStyle.Fill)
        {
            panel.BackColor = surface;
        }

        foreach (Control child in control.Controls)
            ApplyRecursive(child, surface, canvas, text, muted, dark);
    }

    private static string FindPersianFontFamily()
    {
        try
        {
            string[] preferred = { "Tahoma", "Vazirmatn", "Arial" };
            var installed = new InstalledFontCollection().Families
                .Select(x => x.Name)
                .ToHashSet(StringComparer.OrdinalIgnoreCase);
            return preferred.FirstOrDefault(installed.Contains) ?? SystemFonts.MessageBoxFont.FontFamily.Name;
        }
        catch
        {
            return "Tahoma";
        }
    }

    private static AppTheme Load()
    {
        try
        {
            if (File.Exists(SettingsPath))
                return JsonSerializer.Deserialize<ThemeSettings>(File.ReadAllText(SettingsPath))?.Mode ?? AppTheme.Light;
        }
        catch { }
        return AppTheme.Light;
    }

    private static void Save()
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(SettingsPath)!);
            string temp = SettingsPath + ".tmp";
            File.WriteAllText(temp, JsonSerializer.Serialize(new ThemeSettings(Current)));
            File.Move(temp, SettingsPath, true);
        }
        catch { }
    }
}