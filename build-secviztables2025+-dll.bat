@echo off
setlocal EnableDelayedExpansion
set "SCRIPT_DIR=%~dp0"

echo ============================================================
echo   SECVIZ Builder - AutoCAD 2025 and Later (.NET 8)
echo ============================================================
echo.

set "CS_SRC=%SCRIPT_DIR%SecVizTables.cs"
if not exist "%CS_SRC%" set "CS_SRC=%SCRIPT_DIR%..\src\SecVizTables.cs"
if not exist "%CS_SRC%" (
    echo Error: SecVizTables.cs was not found in "%SCRIPT_DIR%" or "..\src\".
    pause
    exit /b 1
)

where dotnet >nul 2>&1
if errorlevel 1 (
    echo Error: The .NET 8 SDK is required to build for AutoCAD 2025+.
    echo Open PowerShell or CMD and run:
    echo     winget install Microsoft.DotNet.SDK.8
    echo Then re-run this builder.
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

echo Compiling SecVizTables.dll (.NET 8) using "!ACAD_DIR!"...
set "TMP_BUILD=%TEMP%\secviz_net8_build"
if exist "%TMP_BUILD%" rmdir /s /q "%TMP_BUILD%"
mkdir "%TMP_BUILD%"
copy /y "%CS_SRC%" "%TMP_BUILD%\SecVizTables.cs" >nul

> "%TMP_BUILD%\SecVizTables.csproj" (
    echo ^<Project Sdk="Microsoft.NET.Sdk"^>
    echo   ^<PropertyGroup^>
    echo     ^<TargetFramework^>net8.0-windows^</TargetFramework^>
    echo     ^<UseWindowsForms^>true^</UseWindowsForms^>
    echo     ^<AssemblyName^>SecVizTables^</AssemblyName^>
    echo     ^<EnableDynamicLoading^>true^</EnableDynamicLoading^>
    echo     ^<NoWarn^>CS0618^</NoWarn^>
    echo   ^</PropertyGroup^>
    echo   ^<ItemGroup^>
    echo     ^<Reference Include="acdbmgd"^>^<HintPath^>!ACAD_DIR!\acdbmgd.dll^</HintPath^>^<Private^>false^</Private^>^</Reference^>
    echo     ^<Reference Include="accoremgd"^>^<HintPath^>!ACAD_DIR!\accoremgd.dll^</HintPath^>^<Private^>false^</Private^>^</Reference^>
    echo     ^<Reference Include="acmgd"^>^<HintPath^>!ACAD_DIR!\acmgd.dll^</HintPath^>^<Private^>false^</Private^>^</Reference^>
    echo   ^</ItemGroup^>
    echo ^</Project^>
)

dotnet build "%TMP_BUILD%\SecVizTables.csproj" -c Release -o "%TMP_BUILD%\out" --nologo
if errorlevel 1 (
    echo.
    echo Compilation failed! Make sure AutoCAD is CLOSED and .NET 8 SDK is installed.
    rmdir /s /q "%TMP_BUILD%" >nul 2>&1
    pause
    exit /b 1
)

copy /y "%TMP_BUILD%\out\SecVizTables.dll" "%SCRIPT_DIR%SecVizTables.dll" >nul
rmdir /s /q "%TMP_BUILD%" >nul 2>&1
powershell -NoProfile -ExecutionPolicy Bypass -Command "Unblock-File -LiteralPath '%SCRIPT_DIR%SecVizTables.dll' -ErrorAction SilentlyContinue" >nul 2>&1

echo.
echo SUCCESS! Built: %SCRIPT_DIR%SecVizTables.dll
echo You can now open AutoCAD, APPLOAD SECVIZ.lsp, and run SECVIZ.
pause
