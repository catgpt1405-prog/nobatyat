' ============================================
'  Run.vbs - Screenshot from Desktop
' ============================================
Option Explicit

Dim objShell, objFSO, strDesktop, strFile
Dim dt, stamp, psCmd, exitCode

Set objShell = CreateObject("WScript.Shell")
Set objFSO   = CreateObject("Scripting.FileSystemObject")

' ---- مسیر ذخیره (پوشه دسکتاپ) ----
strDesktop = objShell.SpecialFolders("Desktop")

' ---- ساخت نام فایل با تاریخ و ساعت ----
dt = Now
stamp = Year(dt) _
      & Right("0" & Month(dt), 2) _
      & Right("0" & Day(dt), 2) & "_" _
      & Right("0" & Hour(dt), 2) _
      & Right("0" & Minute(dt), 2) _
      & Right("0" & Second(dt), 2)

strFile = strDesktop & "\Screenshot_" & stamp & ".png"

' ---- دستور PowerShell برای گرفتن اسکرین‌شات ----
psCmd = "Add-Type -AssemblyName System.Windows.Forms,System.Drawing;" & _
        "$b=[System.Windows.Forms.SystemInformation]::VirtualScreen;" & _
        "$bmp=New-Object System.Drawing.Bitmap $b.Width,$b.Height;" & _
        "$g=[System.Drawing.Graphics]::FromImage($bmp);" & _
        "$g.CopyFromScreen($b.Left,$b.Top,0,0,$bmp.Size);" & _
        "$bmp.Save('" & strFile & "',[System.Drawing.Imaging.ImageFormat]::Png);" & _
        "$g.Dispose();$bmp.Dispose()"

' ---- اجرای PowerShell به صورت مخفی ----
exitCode = objShell.Run( _
    "powershell.exe -NoProfile -NonInteractive -WindowStyle Hidden -Command """ & psCmd & """", _
    0, True)

' ---- بررسی نتیجه ----
If objFSO.FileExists(strFile) Then
    MsgBox "اسکرین‌شات با موفقیت ذخیره شد:" & vbCrLf & strFile, 64, "Screenshot"
    ' باز کردن خودکار فایل (اختیاری)
    objShell.Run """" & strFile & """"
Else
    MsgBox "گرفتن اسکرین‌شات ناموفق بود." & vbCrLf & "کد خروج: " & exitCode, 48, "خطا"
End If
