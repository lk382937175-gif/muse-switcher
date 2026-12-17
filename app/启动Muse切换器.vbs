' Muse 账号切换器 —— 静默启动器
Option Explicit
Dim fso, sh, dir, ps1, cmd
Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")
dir = fso.GetParentFolderName(WScript.ScriptFullName)
ps1 = dir & "\MuseSwitcher.ps1"
If Not fso.FileExists(ps1) Then
    MsgBox "MuseSwitcher.ps1 not found next to this launcher.", 16, "Muse"
    WScript.Quit
End If
cmd = "powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -File """ & ps1 & """"
sh.Run cmd, 0, False
