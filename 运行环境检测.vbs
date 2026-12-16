' 真实的文件碎纸机 v1.0.0 · 运行环境检测工具（可选，非主启动入口）
' 版权：我方拥有版权
'
' 用途：双击本文件，检测本机是否已安装 .NET Framework 4.8，并给出安装引导。
' 重要：本工具只做检测，不启动软件、不替代主程序。
'       环境正常时，请双击 RealFileShredder.exe 启动软件。
'
' 为什么需要它：主程序是 .NET 程序。如果电脑完全没装 .NET Framework，
' 双击 EXE 只会弹一个含糊的系统错误，根本没机会运行"程序内的检测"。
' VBS 由 Windows 自带的脚本宿主执行、零依赖，能在 EXE 启动前先把话说明白。

Option Explicit

Const NET48_RELEASE = 528040          ' .NET Framework 4.8 的 Release 下限
Const REG_KEY = "HKLM\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full\Release"
Const DOWNLOAD_URL = "https://dotnet.microsoft.com/download/dotnet-framework/net48"

Dim shell, release, installed, errNum
Set shell = CreateObject("WScript.Shell")

installed = False
On Error Resume Next
release = shell.RegRead(REG_KEY)
errNum = Err.Number
On Error GoTo 0

If errNum = 0 Then
    If IsNumeric(release) Then
        If CLng(release) >= NET48_RELEASE Then installed = True
    End If
End If

If installed Then
    MsgBox "运行环境检测通过：" & vbCrLf & _
           "已安装 .NET Framework 4.8（Release=" & CStr(release) & "）。" & vbCrLf & vbCrLf & _
           "软件可以正常启动。" & vbCrLf & _
           "请双击 RealFileShredder.exe 运行。", _
           vbInformation, "真实的文件碎纸机 · 运行环境检测"
Else
    Dim msg, ans
    msg = "未检测到 .NET Framework 4.8，软件无法启动。" & vbCrLf & vbCrLf & _
          "本软件基于 .NET Framework 4.8 运行，请先安装运行环境：" & vbCrLf & _
          "  " & DOWNLOAD_URL & vbCrLf & vbCrLf & _
          "安装后双击 RealFileShredder.exe 即可使用。" & vbCrLf & vbCrLf & _
          "是否现在打开下载页面？"
    ans = MsgBox(msg, vbYesNo + vbExclamation, "真实的文件碎纸机 · 运行环境检测")
    If ans = vbYes Then
        On Error Resume Next
        shell.Run DOWNLOAD_URL, 1, False
        On Error GoTo 0
    End If
End If
