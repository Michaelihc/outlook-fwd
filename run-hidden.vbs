' Launches forward.js auto with no visible console window.
' Waits for Node to exit so Task Scheduler tracks runtime (for IgnoreNew) and exit code.
Option Explicit

Dim fso, shell, scriptDir, nodeExe, fallbackNode, cmd, exitCode
Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")

scriptDir = fso.GetParentFolderName(WScript.ScriptFullName)
shell.CurrentDirectory = scriptDir

nodeExe = "node.exe"
fallbackNode = shell.ExpandEnvironmentStrings("%ProgramFiles%\nodejs\node.exe")
If shell.Run("cmd.exe /c where node.exe >nul 2>&1", 0, True) <> 0 Then
  If fso.FileExists(fallbackNode) Then
    nodeExe = """" & fallbackNode & """"
  End If
End If

cmd = nodeExe & " """ & fso.BuildPath(scriptDir, "forward.js") & """ auto"
exitCode = shell.Run(cmd, 0, True)
WScript.Quit exitCode
