using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;

namespace NetYarMohajer.V3;

/// <summary>
/// Manages twenty isolated Chrome user-data directories. Google credentials stay inside Chrome.
/// Process monitoring and recovery are best-effort while this desktop application remains open.
/// </summary>
public sealed class ChromeProfileManager
{
    public const int ProfileCount = 20;
    private readonly string _rootDirectory;
    private string _chromePath;
    private readonly Process?[] _processes = new Process?[ProfileCount];
    private readonly bool[] _desiredOpen = new bool[ProfileCount];

    public ChromeProfileManager()
    {
        _rootDirectory = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "NetYarMohajer", "ChromeProfiles");
        Directory.CreateDirectory(_rootDirectory);
        string? savedPath = null;
        try { savedPath = File.ReadAllText(ChromePathFile).Trim(); } catch { }
        _chromePath = !string.IsNullOrWhiteSpace(savedPath) && File.Exists(savedPath)
            ? savedPath
            : FindChromeExecutable();
        LoadDesiredState();
    }

    public string RootDirectory => _rootDirectory;
    public bool IsChromeInstalled => File.Exists(_chromePath);
    public string ChromeExecutable => _chromePath;

    public void SetChromeExecutable(string path)
    {
        if (string.IsNullOrWhiteSpace(path) || !File.Exists(path) ||
            !string.Equals(Path.GetFileName(path), "chrome.exe", StringComparison.OrdinalIgnoreCase))
            throw new FileNotFoundException("فایل انتخاب‌شده باید chrome.exe باشد.");

        _chromePath = Path.GetFullPath(path);
        Directory.CreateDirectory(Path.GetDirectoryName(ChromePathFile)!);
        File.WriteAllText(ChromePathFile, _chromePath);
    }

    public string GetProfileDirectory(int slot)
    {
        ValidateSlot(slot);
        return Path.Combine(_rootDirectory, $"Browser{slot:00}");
    }

    public bool IsRunning(int slot)
    {
        ValidateSlot(slot);
        Process? process = _processes[slot - 1];
        if (process is null) return false;

        try
        {
            if (!process.HasExited) return true;
        }
        catch (InvalidOperationException) { }
        catch (System.ComponentModel.Win32Exception) { }

        process.Dispose();
        _processes[slot - 1] = null;
        return false;
    }

    public bool IsExpectedToRun(int slot)
    {
        ValidateSlot(slot);
        return _desiredOpen[slot - 1];
    }

    public void Open(int slot, string? url = null)
    {
        ValidateSlot(slot);
        if (!IsChromeInstalled)
            throw new FileNotFoundException("Google Chrome در مسیرهای استاندارد پیدا نشد. ابتدا Chrome را نصب کنید.");

        if (IsRunning(slot))
        {
            _desiredOpen[slot - 1] = true;
            SaveDesiredState();
            return;
        }

        string profileDirectory = GetProfileDirectory(slot);
        Directory.CreateDirectory(profileDirectory);
        var start = new ProcessStartInfo
        {
            FileName = _chromePath,
            UseShellExecute = false,
            WorkingDirectory = Path.GetDirectoryName(_chromePath)!
        };
        start.ArgumentList.Add($"--user-data-dir={profileDirectory}");
        start.ArgumentList.Add("--profile-directory=Default");
        start.ArgumentList.Add("--no-first-run");
        start.ArgumentList.Add("--new-window");
        start.ArgumentList.Add("--no-default-browser-check");
        start.ArgumentList.Add(string.IsNullOrWhiteSpace(url) ? "https://accounts.google.com/" : url);

        Process process = Process.Start(start) ?? throw new InvalidOperationException("Chrome شروع نشد.");
        process.EnableRaisingEvents = true;
        _processes[slot - 1]?.Dispose();
        _processes[slot - 1] = process;
        _desiredOpen[slot - 1] = true;
        SaveDesiredState();
    }

    /// <summary>Attempts every profile and returns per-profile failures rather than stopping at the first error.</summary>
    public IReadOnlyList<string> OpenAll(string? url = null)
    {
        var errors = new List<string>();
        for (int slot = 1; slot <= ProfileCount; slot++)
        {
            try { Open(slot, url); }
            catch (Exception ex) { errors.Add($"مرورگر {slot:00}: {ex.Message}"); }
        }
        return errors;
    }

    public void Close(int slot)
    {
        ValidateSlot(slot);
        _desiredOpen[slot - 1] = false;
        SaveDesiredState();
        Process? process = _processes[slot - 1];
        if (process is null) return;

        try
        {
            if (!process.HasExited)
                process.CloseMainWindow(); // Graceful request only; never kill unrelated Chrome processes.
            else
            {
                process.Dispose();
                _processes[slot - 1] = null;
            }
        }
        catch (InvalidOperationException)
        {
            process.Dispose();
            _processes[slot - 1] = null;
        }
    }

    public void CloseAll()
    {
        for (int slot = 1; slot <= ProfileCount; slot++) Close(slot);
    }

    /// <summary>Restarts only slots explicitly opened by the operator and only when recovery is enabled.</summary>
    public IReadOnlyList<string> RecoverUnexpectedExits()
    {
        var errors = new List<string>();
        for (int slot = 1; slot <= ProfileCount; slot++)
        {
            if (!_desiredOpen[slot - 1] || IsRunning(slot)) continue;
            try { Open(slot); }
            catch (Exception ex) { errors.Add($"مرورگر {slot:00}: {ex.Message}"); }
        }
        return errors;
    }

    /// <summary>
    /// Tiles visible top-level windows owned by Chrome processes launched by this manager.
    /// On Windows, this arranges up to twenty independent profile windows in a 5x4 layout.
    /// </summary>
    public int ArrangeWindows()
    {
        var processIds = new HashSet<uint>();
        for (int slot = 1; slot <= ProfileCount; slot++)
        {
            if (!IsRunning(slot)) continue;
            try { processIds.Add((uint)_processes[slot - 1]!.Id); }
            catch (InvalidOperationException) { }
        }
        if (processIds.Count == 0) return 0;

        var windows = new List<IntPtr>();
        EnumWindows((handle, _) =>
        {
            if (!IsWindowVisible(handle) || GetWindowTextLength(handle) == 0) return true;
            GetWindowThreadProcessId(handle, out uint processId);
            if (processIds.Contains(processId)) windows.Add(handle);
            return true;
        }, IntPtr.Zero);

        if (windows.Count == 0) return 0;
        Rectangle area = Screen.PrimaryScreen?.WorkingArea ?? new Rectangle(0, 0, 1280, 720);
        int columns = Math.Min(5, windows.Count);
        int rows = (int)Math.Ceiling(windows.Count / (double)columns);
        int width = Math.Max(240, area.Width / columns);
        int height = Math.Max(180, area.Height / rows);

        for (int i = 0; i < windows.Count; i++)
        {
            int col = i % columns;
            int row = i / columns;
            int x = area.Left + col * width;
            int y = area.Top + row * height;
            int w = col == columns - 1 ? area.Right - x : width;
            int h = row == rows - 1 ? area.Bottom - y : height;
            SetWindowPos(windows[i], IntPtr.Zero, x, y, w, h, 0x0004 | 0x0040); // NOZORDER | SHOWWINDOW
        }
        return windows.Count;
    }


    private static string ChromePathFile => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "NetYarMohajer", "chrome-path.txt");

    private string DesiredStateFile => Path.Combine(_rootDirectory, "desired-profiles.txt");

    private void LoadDesiredState()
    {
        try
        {
            if (!File.Exists(DesiredStateFile)) return;
            foreach (string line in File.ReadAllLines(DesiredStateFile))
                if (int.TryParse(line, out int slot) && slot is >= 1 and <= ProfileCount)
                    _desiredOpen[slot - 1] = true;
        }
        catch { }
    }

    private void SaveDesiredState()
    {
        try
        {
            File.WriteAllLines(DesiredStateFile,
                Enumerable.Range(1, ProfileCount)
                    .Where(slot => _desiredOpen[slot - 1])
                    .Select(slot => slot.ToString(System.Globalization.CultureInfo.InvariantCulture)));
        }
        catch { }
    }

    private static void ValidateSlot(int slot)
    {
        if (slot is < 1 or > ProfileCount)
            throw new ArgumentOutOfRangeException(nameof(slot), "شماره مرورگر باید بین ۱ تا ۲۰ باشد.");
    }

    private static string FindChromeExecutable()
    {
        string[] candidates =
        {
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "Google", "Chrome", "Application", "chrome.exe"),
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), "Google", "Chrome", "Application", "chrome.exe"),
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Google", "Chrome", "Application", "chrome.exe")
        };
        return candidates.FirstOrDefault(File.Exists) ?? candidates[0];
    }

    private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

    [DllImport("user32.dll")]
    private static extern bool EnumWindows(EnumWindowsProc callback, IntPtr lParam);

    [DllImport("user32.dll")]
    private static extern bool IsWindowVisible(IntPtr hWnd);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetWindowTextLength(IntPtr hWnd);

    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool SetWindowPos(IntPtr hWnd, IntPtr insertAfter, int x, int y, int width, int height, uint flags);
}