Option Explicit

Dim shell, fso, scriptDir, command, exitCode, logPath

Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")

scriptDir = fso.GetParentFolderName(WScript.ScriptFullName)
logPath = scriptDir & "\launch_project.log"

command = "cmd.exe /c cd /d """ & scriptDir & """ && setup.bat run-watch >> """ & logPath & """ 2>&1"

' 0 = hidden window, True = wait until setup.bat finishes launching the detached watch task.
exitCode = shell.Run(command, 0, True)
