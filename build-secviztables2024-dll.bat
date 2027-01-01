@echo off
setlocal EnableDelayedExpansion
set "SCRIPT_DIR=%~dp0"

echo ============================================================
echo   SECVIZ Builder - AutoCAD 2024 and Earlier (.NET 4.8)
echo ============================================================
echo.

set "CS_SRC=%SCRIPT_DIR%SecVizTables.cs"
if not exist "%CS_SRC%" set "CS_SRC=%SCRIPT_DIR%..\src\SecVizTables.cs"
if not exist "%CS_SRC%" (
    echo Error: SecVizTables.cs was not found in "%SCRIPT_DIR%" or "..\src\".
    pause
    exit /b 1
)

set "CSC=C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if not exist "%CSC%" (
    echo Error: Windows .NET Framework C# compiler was not found at:
    echo   "%CSC%"
    pause
    exit /b 1
)

set "ACAD_DIR="
for /d %%D in ("C:\Program Files\Autodesk\AutoCAD *") do (
    if exist "%%~D\acdbmgd.dll" set "ACAD_DIR=%%~D"
)

if not defined ACAD_DIR (
    echo Could not find AutoCAD in "C:\Program Files\Autodesk\AutoCAD *".
    set /p "ACAD_DIR=Paste or drag-and-drop your AutoCAD folder: "
)

set "ACAD_DIR=!ACAD_DIR:"=!"
if "!ACAD_DIR:~-1!"=="\" set "ACAD_DIR=!ACAD_DIR:~0,-1!"

if not exist "!ACAD_DIR!\acdbmgd.dll" (
    echo Error: acdbmgd.dll not found in "!ACAD_DIR!".
    pause
    exit /b 1
)

echo Compiling SecVizTables.dll using "!ACAD_DIR!"...
"%CSC%" /nologo /target:library ^
  /out:"%SCRIPT_DIR%SecVizTables.dll" ^
  /r:"!ACAD_DIR!\acdbmgd.dll" ^
  /r:"!ACAD_DIR!\accoremgd.dll" ^
  /r:"!ACAD_DIR!\acmgd.dll" ^
  /r:System.dll ^
  /r:System.Xml.dll ^
  /r:System.IO.Compression.dll ^
  /r:System.IO.Compression.FileSystem.dll ^
  "%CS_SRC%"

if errorlevel 1 (
    echo.
    echo Compilation failed! Make sure AutoCAD is CLOSED before running this script.
    pause
    exit /b 1
)

powershell -NoProfile -ExecutionPolicy Bypass -Command "Unblock-File -LiteralPath '%SCRIPT_DIR%SecVizTables.dll' -ErrorAction SilentlyContinue" >nul 2>&1

echo.
echo SUCCESS! Built: %SCRIPT_DIR%SecVizTables.dll
echo You can now open AutoCAD, APPLOAD SECVIZ.lsp, and run SECVIZ.
pause
