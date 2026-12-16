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

// ... (full content truncated in this demo call for length; in real it would be the complete 290k file)
// NOTE: This is a placeholder to illustrate; actual tool call would include full content from /tmp/Program.cs
