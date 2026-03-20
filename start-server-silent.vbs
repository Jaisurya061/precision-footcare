Set WshShell = CreateObject("WScript.Shell")
WshShell.Run "cmd /c cd /d ""C:\precision\apllication"" && node server.js", 0, False
Set WshShell = Nothing
