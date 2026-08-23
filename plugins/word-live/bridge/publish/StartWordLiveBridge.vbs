Option Explicit

Dim shell, fso, folder, dotnetPath, command
Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
folder = fso.GetParentFolderName(WScript.ScriptFullName)
dotnetPath = shell.ExpandEnvironmentStrings("%ProgramFiles%") & "\dotnet\dotnet.exe"
command = """" & dotnetPath & """ """ & folder & "\WordLiveBridge.dll"""
shell.Run command, 0, False
