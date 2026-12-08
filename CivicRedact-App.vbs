Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")

appDir = fso.GetParentFolderName(WScript.ScriptFullName)
shell.CurrentDirectory = appDir

' Check if local offline server is already running
serverRunning = False
On Error Resume Next
http.Open "GET", "http://127.0.0.1:3000/api/health", False
http.SetTimeouts 400, 400, 400, 400
http.Send
If Err.Number = 0 And http.Status = 200 Then
  serverRunning = True
End If
Err.Clear
On Error GoTo 0

If Not serverRunning Then
  ' Start local Node production server completely hidden (no terminal window)
  shell.Run "cmd /c set HOST=127.0.0.1 && set NODE_ENV=production && npm start", 0, False
  ' Wait up to 8 seconds for loopback server readiness
  For i = 1 To 16
    WScript.Sleep 500
    On Error Resume Next
    http.Open "GET", "http://127.0.0.1:3000/api/health", False
    http.Send
    If Err.Number = 0 And http.Status = 200 Then
      Exit For
    End If
    Err.Clear
    On Error GoTo 0
  Next
End If

' Launch in Edge or Chrome standalone app window (no address bar, looks like native software)
edgePaths = Array( _
  shell.ExpandEnvironmentStrings("%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe"), _
  shell.ExpandEnvironmentStrings("%ProgramFiles%\Microsoft\Edge\Application\msedge.exe"), _
  shell.ExpandEnvironmentStrings("%ProgramFiles%\Google\Chrome\Application\chrome.exe"), _
  shell.ExpandEnvironmentStrings("%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe") _
)

launched = False
For Each p In edgePaths
  If fso.FileExists(p) Then
    shell.Run """" & p & """ --app=http://127.0.0.1:3000", 1, False
    launched = True
    Exit For
  End If
Next

If Not launched Then
  shell.Run "http://127.0.0.1:3000", 1, False
End If
