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

pyExe = "C:\Users\rotae\AppData\Local\Programs\Python\Python312\python.exe"
If Not fso.FileExists(pyExe) Then
  pyExe = "python"
End If

shell.CurrentDirectory = baseDir
cmd = """" & pyExe & """ """ & baseDir & "\local_auto_updater.py"" " & mode
shell.Run cmd, 0, True
