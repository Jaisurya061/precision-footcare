@echo off
echo Removing Precision Server from Windows Startup...
del "%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\PrecisionServer.lnk" 2>nul
echo.
echo Precision Server removed from startup.
pause
