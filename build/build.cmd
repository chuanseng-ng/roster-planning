@echo off
rem Builds dist\PHRosterPlanner.xlsm from Command Prompt, or by double-clicking this file.
rem It runs build.ps1 (in the same folder) with Windows PowerShell and passes its exit code on.
setlocal

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0build.ps1"
set "BUILD_CODE=%ERRORLEVEL%"

echo.
echo Exit code: %BUILD_CODE%

rem When started by double-click the window would close at once; wait for a key in that case.
echo %CMDCMDLINE% | findstr /i /c:"%~nx0" >nul
if not errorlevel 1 pause

exit /b %BUILD_CODE%
