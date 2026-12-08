using System.Diagnostics;

namespace NetYarMohajer.V3;

/// <summary>
/// Manages twenty isolated Google Chrome user-data directories.
/// Google credentials are entered only in Chrome's own sign-in UI and are never read by this app.
/// </summary>
public sealed class ChromeProfileManager
{
    public const int ProfileCount = 20;
    private readonly string _rootDirectory;
    private readonly string _chromePath;
    private readonly Dictionary<int, Process> _processes = new();

    public ChromeProfileManager()
    {
        _rootDirectory = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "NetYarMohajer", "ChromeProfiles");
        _chromePath = FindChromeExecutable();
        Directory.CreateDirectory(_rootDirectory);
    }

    public string RootDirectory => _rootDirectory;
    public bool IsChromeInstalled => File.Exists(_chromePath);
    public string GetProfileDirectory(int slot)
    {
        ValidateSlot(slot);
        return Path.Combine(_rootDirectory, $"Browser{slot:00}");
    }

    public bool IsRunning(int slot)
    {
        ValidateSlot(slot);
        return _processes.TryGetValue(slot, out var process) && !process.HasExited;
    }

    public void Open(int slot, string? url = null)
    {
        ValidateSlot(slot);
        if (!IsChromeInstalled)
            throw new FileNotFoundException("Google Chrome در مسیرهای استاندارد پیدا نشد. ابتدا Chrome را نصب کنید.");

        if (IsRunning(slot))
        {
            _processes[slot]!.Refresh();
            return;
        }

        var profileDirectory = GetProfileDirectory(slot);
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
        start.ArgumentList.Add(string.IsNullOrWhiteSpace(url) ? "https://accounts.google.com/" : url);

        var process = Process.Start(start) ?? throw new InvalidOperationException("Chrome شروع نشد.");
        _processes[slot] = process;
    }

    public void OpenAll(string? url = null)
    {
        for (var slot = 1; slot <= ProfileCount; slot++)
            Open(slot, url);
    }

    public void Close(int slot)
    {
        ValidateSlot(slot);
        if (!_processes.TryGetValue(slot, out var process) || process.HasExited)
        {
            _processes.Remove(slot);
            return;
        }

        // Request a graceful close; do not kill Chrome or unrelated user windows.
        process.CloseMainWindow();
    }

    public void CloseAll()
    {
        for (var slot = 1; slot <= ProfileCount; slot++)
            Close(slot);
    }

    private static void ValidateSlot(int slot)
    {
        if (slot is < 1 or > ProfileCount)
            throw new ArgumentOutOfRangeException(nameof(slot), "شماره مرورگر باید بین ۱ تا ۲۰ باشد.");
    }

    private static string FindChromeExecutable()
    {
        var candidates = new[]
        {
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "Google", "Chrome", "Application", "chrome.exe"),
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), "Google", "Chrome", "Application", "chrome.exe"),
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Google", "Chrome", "Application", "chrome.exe")
        };
        return candidates.FirstOrDefault(File.Exists) ?? candidates[0];
    }
}
