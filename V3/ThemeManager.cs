using System.Drawing;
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

    public static AppTheme Current { get; private set; } = Load();

    public static AppTheme Toggle()
    {
        Current = Current == AppTheme.Light ? AppTheme.Dark : AppTheme.Light;
        Save();
        return Current;
    }

    public static void Apply(Control root, AppTheme? mode = null)
    {
        var dark = (mode ?? Current) == AppTheme.Dark;
        var surface = dark ? Color.FromArgb(30, 41, 55) : Color.FromArgb(255, 255, 255);
        var canvas = dark ? Color.FromArgb(17, 25, 38) : Color.FromArgb(241, 245, 249);
        var text = dark ? Color.FromArgb(232, 238, 245) : Color.FromArgb(30, 43, 58);
        var muted = dark ? Color.FromArgb(169, 183, 199) : Color.FromArgb(105, 121, 139);
        ApplyRecursive(root, surface, canvas, text, muted, dark);
    }

    private static void ApplyRecursive(Control control, Color surface, Color canvas, Color text, Color muted, bool dark)
    {
        if (control is Form || control is Panel || control is UserControl)
            control.BackColor = control.Dock == DockStyle.Fill ? canvas : surface;
        else if (control is TextBoxBase || control is ListControl || control is DateTimePicker)
        {
            control.BackColor = surface;
            control.ForeColor = text;
        }
        else if (control is Label)
            control.ForeColor = control.Font.Bold ? text : muted;
        else if (control is DataGridView grid)
        {
            grid.BackgroundColor = canvas;
            grid.DefaultCellStyle.BackColor = surface;
            grid.DefaultCellStyle.ForeColor = text;
            grid.ColumnHeadersDefaultCellStyle.BackColor = darkHeader(surface);
            grid.ColumnHeadersDefaultCellStyle.ForeColor = text;
        }
        else if (control is Button button)
        {
            // Preserve semantic accent backgrounds and their intentionally chosen contrast colors.
            if (button.FlatStyle != FlatStyle.Flat) button.BackColor = surface;
        }

        foreach (Control child in control.Controls)
            ApplyRecursive(child, surface, canvas, text, muted, dark);
    }

    private static Color darkHeader(Color surface) =>
        surface.R < 60 ? Color.FromArgb(43, 57, 74) : Color.FromArgb(226, 233, 241);

    private static AppTheme Load()
    {
        try
        {
            if (File.Exists(SettingsPath))
                return JsonSerializer.Deserialize<ThemeSettings>(File.ReadAllText(SettingsPath))?.Mode ?? AppTheme.Light;
        }
        catch { /* Invalid preferences fall back safely to the light theme. */ }
        return AppTheme.Light;
    }

    private static void Save()
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(SettingsPath)!);
            var temp = SettingsPath + ".tmp";
            File.WriteAllText(temp, JsonSerializer.Serialize(new ThemeSettings(Current)));
            File.Move(temp, SettingsPath, true);
        }
        catch { /* Theme persistence must never prevent the application from starting. */ }
    }
}
