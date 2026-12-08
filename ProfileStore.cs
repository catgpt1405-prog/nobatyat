using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text.Json;

namespace NetYarMohajer;

/// <summary>
/// Stores customer profiles encrypted with Windows DPAPI for the current Windows user.
/// The file cannot normally be decrypted by another Windows account.
/// </summary>
internal static class ProfileStore
{
    private const uint CryptprotectUiForbidden = 0x1;
    private static readonly JsonSerializerOptions JsonOptions = new() { WriteIndented = false };

    [StructLayout(LayoutKind.Sequential)]
    private struct DataBlob
    {
        public int Length;
        public IntPtr Data;
    }

    [DllImport("Crypt32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool CryptProtectData(
        ref DataBlob input,
        string? description,
        IntPtr optionalEntropy,
        IntPtr reserved,
        IntPtr prompt,
        uint flags,
        out DataBlob output);

    [DllImport("Crypt32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool CryptUnprotectData(
        ref DataBlob input,
        out IntPtr description,
        IntPtr optionalEntropy,
        IntPtr reserved,
        IntPtr prompt,
        uint flags,
        out DataBlob output);

    [DllImport("Kernel32.dll", SetLastError = true)]
    private static extern IntPtr LocalFree(IntPtr memory);

    public static List<ClientProfile> Load(string path)
    {
        if (!File.Exists(path)) return new List<ClientProfile>();

        try
        {
            byte[] encrypted = File.ReadAllBytes(path);
            byte[] clear = Unprotect(encrypted);
            return JsonSerializer.Deserialize<List<ClientProfile>>(clear, JsonOptions) ?? new List<ClientProfile>();
        }
        catch (Exception ex)
        {
            throw new InvalidOperationException(
                "فایل پرونده‌ها باز نشد. ممکن است با حساب کاربری ویندوز دیگری ساخته شده باشد یا فایل آسیب دیده باشد.", ex);
        }
    }

    public static void Save(string path, IReadOnlyCollection<ClientProfile> profiles)
    {
        string? directory = Path.GetDirectoryName(path);
        if (!string.IsNullOrWhiteSpace(directory)) Directory.CreateDirectory(directory);

        byte[] clear = JsonSerializer.SerializeToUtf8Bytes(profiles, JsonOptions);
        byte[] encrypted = Protect(clear);

        string tempPath = path + ".tmp";
        File.WriteAllBytes(tempPath, encrypted);
        if (File.Exists(path))
            File.Replace(tempPath, path, null);
        else
            File.Move(tempPath, path);
    }

    private static byte[] Protect(byte[] data)
    {
        IntPtr inputMemory = IntPtr.Zero;
        DataBlob output = default;
        try
        {
            inputMemory = Marshal.AllocHGlobal(data.Length);
            Marshal.Copy(data, 0, inputMemory, data.Length);
            DataBlob input = new() { Length = data.Length, Data = inputMemory };

            if (!CryptProtectData(ref input, "NetYarMohajer client records", IntPtr.Zero,
                    IntPtr.Zero, IntPtr.Zero, CryptprotectUiForbidden, out output))
                throw new Win32Exception(Marshal.GetLastWin32Error());

            byte[] result = new byte[output.Length];
            Marshal.Copy(output.Data, result, 0, output.Length);
            return result;
        }
        finally
        {
            if (output.Data != IntPtr.Zero) LocalFree(output.Data);
            if (inputMemory != IntPtr.Zero) Marshal.FreeHGlobal(inputMemory);
        }
    }

    private static byte[] Unprotect(byte[] data)
    {
        IntPtr inputMemory = IntPtr.Zero;
        IntPtr description = IntPtr.Zero;
        DataBlob output = default;
        try
        {
            inputMemory = Marshal.AllocHGlobal(data.Length);
            Marshal.Copy(data, 0, inputMemory, data.Length);
            DataBlob input = new() { Length = data.Length, Data = inputMemory };

            if (!CryptUnprotectData(ref input, out description, IntPtr.Zero,
                    IntPtr.Zero, IntPtr.Zero, CryptprotectUiForbidden, out output))
                throw new Win32Exception(Marshal.GetLastWin32Error());

            byte[] result = new byte[output.Length];
            Marshal.Copy(output.Data, result, 0, output.Length);
            return result;
        }
        finally
        {
            if (output.Data != IntPtr.Zero) LocalFree(output.Data);
            if (description != IntPtr.Zero) LocalFree(description);
            if (inputMemory != IntPtr.Zero) Marshal.FreeHGlobal(inputMemory);
        }
    }
}
