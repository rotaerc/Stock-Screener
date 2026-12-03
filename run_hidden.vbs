' Windows 작업 스케줄러 백그라운드(숨김 창) 실행 래퍼
' 사용법: wscript.exe run_hidden.vbs <us|kr|reports|screener|all>
Option Explicit
Dim shell, fso, baseDir, mode, pyExe, cmd
Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
baseDir = fso.GetParentFolderName(WScript.ScriptFullName)
If WScript.Arguments.Count > 0 Then
  mode = WScript.Arguments(0)
Else
  mode = "kr"
End If

Dim localApp, pyVer, cand
localApp = shell.ExpandEnvironmentStrings("%LOCALAPPDATA%")
pyExe = ""
For Each pyVer In Array("Python313", "Python312", "Python311", "Python310", "Python39")
  cand = localApp & "\Programs\Python\" & pyVer & "\python.exe"
  If fso.FileExists(cand) Then
    pyExe = cand
    Exit For
  End If
Next
If pyExe = "" Then
  pyExe = "python"
End If

shell.CurrentDirectory = baseDir
cmd = """" & pyExe & """ """ & baseDir & "\local_auto_updater.py"" " & mode
shell.Run cmd, 0, True
