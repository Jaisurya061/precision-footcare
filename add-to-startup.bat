@echo off
echo Adding Precision Server to Windows Startup...
echo.

REM Create shortcut in Startup folder
set SCRIPT="%TEMP%\CreateShortcut.vbs"
echo Set oWS = WScript.CreateObject("WScript.Shell") > %SCRIPT%
echo sLinkFile = "%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\PrecisionServer.lnk" >> %SCRIPT%
echo Set oLink = oWS.CreateShortcut(sLinkFile) >> %SCRIPT%
echo oLink.TargetPath = "C:\precision\apllication\start-server-silent.vbs" >> %SCRIPT%
echo oLink.WorkingDirectory = "C:\precision\apllication" >> %SCRIPT%
echo oLink.Description = "Precision Shop Management Server" >> %SCRIPT%
echo oLink.Save >> %SCRIPT%
cscript /nologo %SCRIPT%
del %SCRIPT%

echo.
echo SUCCESS! Precision Server will now start automatically when Windows starts.
echo.
echo To start the server now, run: start-server.bat
echo.
pause
