' Windows 작업 스케줄러 백그라운드(숨김 창) 실행 래퍼
' 사용법: wscript.exe run_hidden.vbs <us|kr|kr_tick|reports|screener|semicon|poll_remote|all>
Option Explicit
Dim shell, fso, baseDir, mode, pyExe, cmd, cfgPath, ts, localApp, pyVer, cand
Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
baseDir = fso.GetParentFolderName(WScript.ScriptFullName)
If WScript.Arguments.Count > 0 Then
  mode = WScript.Arguments(0)
Else
  mode = "kr"
End If

pyExe = ""
' 1순위: 설치 스크립트가 기록한 검증된 실제 python.exe 경로 (_python_path.txt, UTF-16)
cfgPath = baseDir & "\_python_path.txt"
If fso.FileExists(cfgPath) Then
  On Error Resume Next
  Set ts = fso.OpenTextFile(cfgPath, 1, False, -1)
  If Err.Number = 0 Then
    cand = Trim(Replace(Replace(ts.ReadLine, vbCr, ""), vbLf, ""))
    ts.Close
    If cand <> "" And fso.FileExists(cand) Then
      pyExe = cand
    End If
  End If
  Err.Clear
  On Error GoTo 0
End If

' 2순위: 표준 Python 설치 경로 자동 탐색 (WindowsApps 가짜 스텁 제외)
If pyExe = "" Then
  localApp = shell.ExpandEnvironmentStrings("%LOCALAPPDATA%")
  For Each pyVer In Array("Python314", "Python313", "Python312", "Python311", "Python310", "Python39")
    cand = localApp & "\Programs\Python\" & pyVer & "\python.exe"
    If fso.FileExists(cand) Then
      pyExe = cand
      Exit For
    End If
    cand = "C:\Program Files\" & pyVer & "\python.exe"
    If fso.FileExists(cand) Then
      pyExe = cand
      Exit For
    End If
  Next
End If

If pyExe = "" Then
  pyExe = "python"
End If

shell.CurrentDirectory = baseDir
cmd = """" & pyExe & """ """ & baseDir & "\local_auto_updater.py"" " & mode
shell.Run cmd, 0, True
