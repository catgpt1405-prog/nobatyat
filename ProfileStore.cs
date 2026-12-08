using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Text.Json;

namespace NetYarMohajer;

/// <summary>Generic encrypted local JSON storage using Windows DPAPI for the current Windows user.</summary>
internal static class ProfileStore
{
    private const uint CryptprotectUiForbidden = 0x1;
    private static readonly JsonSerializerOptions JsonOptions = new() { WriteIndented = false };

    [StructLayout(LayoutKind.Sequential)]
    private struct DataBlob { public int Length; public IntPtr Data; }

    [DllImport("Crypt32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool CryptProtectData(ref DataBlob input, string? description, IntPtr optionalEntropy, IntPtr reserved, IntPtr prompt, uint flags, out DataBlob output);

    [DllImport("Crypt32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool CryptUnprotectData(ref DataBlob input, out IntPtr description, IntPtr optionalEntropy, IntPtr reserved, IntPtr prompt, uint flags, out DataBlob output);

    [DllImport("Kernel32.dll", SetLastError = true)]
    private static extern IntPtr LocalFree(IntPtr memory);

    public static List<T> Load<T>(string path)
    {
        if (!File.Exists(path)) return new List<T>();
        return JsonSerializer.Deserialize<List<T>>(Unprotect(File.ReadAllBytes(path)), JsonOptions) ?? new List<T>();
    }

    public static void Save<T>(string path, IReadOnlyCollection<T> records)
    {
        string? directory = Path.GetDirectoryName(path);
        if (!string.IsNullOrWhiteSpace(directory)) Directory.CreateDirectory(directory);
        byte[] encrypted = Protect(JsonSerializer.SerializeToUtf8Bytes(records, JsonOptions));
        string temporary = path + ".tmp";
        File.WriteAllBytes(temporary, encrypted);
        if (File.Exists(path)) File.Replace(temporary, path, null);
        else File.Move(temporary, path);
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
            if (!CryptProtectData(ref input, "NetYarMohajer encrypted local data", IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, CryptprotectUiForbidden, out output))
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
            if (!CryptUnprotectData(ref input, out description, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, CryptprotectUiForbidden, out output))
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