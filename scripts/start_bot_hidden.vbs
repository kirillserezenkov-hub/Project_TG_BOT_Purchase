Dim fso, sh, here
Set fso = CreateObject("Scripting.FileSystemObject")
here = fso.GetParentFolderName(WScript.ScriptFullName)
Set sh = CreateObject("WScript.Shell")
sh.CurrentDirectory = fso.GetParentFolderName(here)
sh.Run "cmd /c """ & here & "\bot_watchdog.bat""", 0, False
