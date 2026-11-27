@echo off
setlocal
rem Rebuilds the Notebook .exe files into the "dist" folder.
cd /d "%~dp0"

echo Closing any running copy of Notebook...
taskkill /f /im "Notebook.exe" >nul 2>&1
taskkill /f /im "Notebook 1.0.0.exe" >nul 2>&1

where npm >nul 2>&1
if errorlevel 1 (
  echo ERROR: npm was not found. Install Node.js from https://nodejs.org and try again.
  goto :fail
)

echo.
echo === Installing dependencies ===
call npm install
if errorlevel 1 goto :fail

echo.
echo === Building the exe ===
call npm run dist
if errorlevel 1 goto :fail

echo.
echo Done. Your files are in:
echo   %~dp0dist
start "" "%~dp0dist"
goto :end

:fail
echo.
echo BUILD FAILED. See the messages above.

:end
echo.
pause
endlocal
