Option Explicit

Dim shell
Set shell = CreateObject("WScript.Shell")

' هشدار صوتی
On Error Resume Next
shell.Run "powershell.exe -NoProfile -WindowStyle Hidden -Command ""[console]::beep(1000,500); Start-Sleep -Milliseconds 150; [console]::beep(1300,500)""", 0, False
On Error GoTo 0

' پیام نمایش کپچا
shell.Popup "پنجره CAPTCHA باز شده است." & vbCrLf & _
            "لطفاً به برنامه یار بات نوبت مراجعه کنید و کپچا را تکمیل کنید.", _
            0, "هشدار یار بات نوبت", 64
