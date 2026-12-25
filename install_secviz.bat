@echo off
setlocal EnableDelayedExpansion
set "SCRIPT_DIR=%~dp0"
set "BUNDLE_DIR=%APPDATA%\Autodesk\ApplicationPlugins\SECVIZ.bundle"
set "CONTENTS_DIR=%BUNDLE_DIR%\Contents"

echo ============================================================
echo   SECVIZ One-Click Installer (AutoCAD Bundle)
echo ============================================================
echo.

rem 1. Verify required source files are in the same folder
for %%F in (SECVIZ.lsp cable_tray_visualizer.py SecVizTables.cs) do (
    if not exist "%SCRIPT_DIR%%%F" (
        echo Error: %%F was not found in "%SCRIPT_DIR%".
        echo Keep Install_SECVIZ.bat in the same folder as your SECVIZ files.
        pause
        exit /b 1
    )
)

rem 2. Friendly Python check (non-blocking warning)
set "HAS_PY=0"
python --version >nul 2>&1 && set "HAS_PY=1"
if "!HAS_PY!"=="0" py -3 --version >nul 2>&1 && set "HAS_PY=1"
if "!HAS_PY!"=="0" (
    echo Note: Python 3 was not detected in PATH.
    echo You will need Python 3 installed before running SECVIZ inside AutoCAD.
    echo.
)

rem 3. Detect AutoCAD 2024-and-earlier and AutoCAD 2025+ separately
set "ACAD24_DIR="
set "ACAD25_DIR="
set "ACAD24_YR=0"
set "ACAD25_YR=0"

for /d %%D in ("C:\Program Files\Autodesk\AutoCAD *") do (
    if exist "%%~D\acdbmgd.dll" (
        set "DNAME=%%~nxD"
        set "YR="
        for %%W in (!DNAME!) do (
            echo %%W| findstr /r "^20[0-9][0-9]$" >nul && set "YR=%%W"
        )
        if defined YR (
            if !YR! LEQ 2024 (
                if !YR! GEQ !ACAD24_YR! (
                    set "ACAD24_YR=!YR!"
                    set "ACAD24_DIR=%%~D"
                )
            ) else (
                if !YR! GEQ !ACAD25_YR! (
                    set "ACAD25_YR=!YR!"
                    set "ACAD25_DIR=%%~D"
                )
            )
        )
    )
)

rem Manual fallback if AutoCAD is installed outside C:\Program Files\Autodesk\
if not defined ACAD24_DIR if not defined ACAD25_DIR (
    echo Could not find AutoCAD in "C:\Program Files\Autodesk\AutoCAD *".
    set /p "MANUAL_DIR=Paste or drag-and-drop your AutoCAD folder: "
    set "MANUAL_DIR=!MANUAL_DIR:"=!"
    if "!MANUAL_DIR:~-1!"=="\" set "MANUAL_DIR=!MANUAL_DIR:~0,-1!"
    if not exist "!MANUAL_DIR!\acdbmgd.dll" (
        echo Error: acdbmgd.dll not found in "!MANUAL_DIR!".
        pause
        exit /b 1
    )
    set /p "IS25=Is this AutoCAD 2025 or later? [Y/N]: "
    if /i "!IS25!"=="Y" (
        set "ACAD25_DIR=!MANUAL_DIR!"
    ) else (
        set "ACAD24_DIR=!MANUAL_DIR!"
    )
)

rem 4. Create clean Autodesk .bundle folder (zero admin rights required)
echo Installing SECVIZ bundle to:
echo   "%BUNDLE_DIR%"
echo.
if not exist "%CONTENTS_DIR%" mkdir "%CONTENTS_DIR%"
copy /y "%SCRIPT_DIR%SECVIZ.lsp" "%CONTENTS_DIR%\SECVIZ.lsp" >nul
copy /y "%SCRIPT_DIR%cable_tray_visualizer.py" "%CONTENTS_DIR%\cable_tray_visualizer.py" >nul
copy /y "%SCRIPT_DIR%SecVizTables.cs" "%CONTENTS_DIR%\SecVizTables.cs" >nul

set "BUILT24=0"
set "BUILT25=0"

rem 5. Build .NET 4.8 DLL for AutoCAD 2024 and earlier
if defined ACAD24_DIR (
    set "CSC=C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
    if not exist "!CSC!" (
        echo Warning: Windows .NET 4.8 compiler not found at "!CSC!".
    ) else (
        echo Building 2024-and-earlier DLL using "!ACAD24_DIR!"...
        if not exist "%CONTENTS_DIR%\2024" mkdir "%CONTENTS_DIR%\2024"
        "!CSC!" /nologo /target:library ^
          /out:"%CONTENTS_DIR%\2024\SecVizTables.dll" ^
          /r:"!ACAD24_DIR!\acdbmgd.dll" ^
          /r:"!ACAD24_DIR!\accoremgd.dll" ^
          /r:"!ACAD24_DIR!\acmgd.dll" ^
          /r:System.dll ^
          /r:System.Xml.dll ^
          /r:System.IO.Compression.dll ^
          /r:System.IO.Compression.FileSystem.dll ^
          "%CONTENTS_DIR%\SecVizTables.cs"
        if errorlevel 1 (
            echo Warning: 2024 DLL compilation failed. Make sure AutoCAD is CLOSED.
        ) else (
            powershell -NoProfile -ExecutionPolicy Bypass -Command "Unblock-File -LiteralPath '%CONTENTS_DIR%\2024\SecVizTables.dll' -ErrorAction SilentlyContinue" >nul 2>&1
            set "BUILT24=1"
            echo   OK - 2024 DLL built.
        )
    )
    echo.
)

rem 6. Build .NET 8 DLL for AutoCAD 2025 and later
if defined ACAD25_DIR (
    where dotnet >nul 2>&1
    if errorlevel 1 (
        echo Warning: .NET 8 SDK is required to build for AutoCAD 2025+.
        echo Open PowerShell or CMD and run:
        echo     winget install Microsoft.DotNet.SDK.8
        echo Then re-run Install_SECVIZ.bat.
    ) else (
        echo Building 2025-and-later DLL (.NET 8) using "!ACAD25_DIR!"...
        if not exist "%CONTENTS_DIR%\2025" mkdir "%CONTENTS_DIR%\2025"
        set "TMP_BUILD=%TEMP%\secviz_net8_build"
        if exist "!TMP_BUILD!" rmdir /s /q "!TMP_BUILD!"
        mkdir "!TMP_BUILD!"
        copy /y "%CONTENTS_DIR%\SecVizTables.cs" "!TMP_BUILD!\SecVizTables.cs" >nul

        > "!TMP_BUILD!\SecVizTables.csproj" (
            echo ^<Project Sdk="Microsoft.NET.Sdk"^>
            echo   ^<PropertyGroup^>
            echo     ^<TargetFramework^>net8.0-windows^</TargetFramework^>
            echo     ^<UseWindowsForms^>true^</UseWindowsForms^>
            echo     ^<AssemblyName^>SecVizTables^</AssemblyName^>
            echo     ^<EnableDynamicLoading^>true^</EnableDynamicLoading^>
            echo     ^<NoWarn^>CS0618^</NoWarn^>
            echo   ^</PropertyGroup^>
            echo   ^<ItemGroup^>
            echo     ^<Reference Include="acdbmgd"^>^<HintPath^>!ACAD25_DIR!\acdbmgd.dll^</HintPath^>^<Private^>false^</Private^>^</Reference^>
            echo     ^<Reference Include="accoremgd"^>^<HintPath^>!ACAD25_DIR!\accoremgd.dll^</HintPath^>^<Private^>false^</Private^>^</Reference^>
            echo     ^<Reference Include="acmgd"^>^<HintPath^>!ACAD25_DIR!\acmgd.dll^</HintPath^>^<Private^>false^</Private^>^</Reference^>
            echo   ^</ItemGroup^>
            echo ^</Project^>
        )

        dotnet build "!TMP_BUILD!\SecVizTables.csproj" -c Release -o "!TMP_BUILD!\out" --nologo
        if errorlevel 1 (
            echo Warning: 2025+ DLL compilation failed. Make sure AutoCAD is CLOSED and .NET 8 SDK is installed.
        ) else (
            copy /y "!TMP_BUILD!\out\SecVizTables.dll" "%CONTENTS_DIR%\2025\SecVizTables.dll" >nul
            powershell -NoProfile -ExecutionPolicy Bypass -Command "Unblock-File -LiteralPath '%CONTENTS_DIR%\2025\SecVizTables.dll' -ErrorAction SilentlyContinue" >nul 2>&1
            set "BUILT25=1"
            echo   OK - 2025+ DLL built.
        )
        rmdir /s /q "!TMP_BUILD!" >nul 2>&1
    )
    echo.
)

if "!BUILT24!"=="0" if "!BUILT25!"=="0" (
    echo Error: No SecVizTables.dll could be built. Check the warnings above and retry.
    pause
    exit /b 1
)

rem 7. Write Autodesk PackageContents.xml so AutoCAD auto-loads SECVIZ on startup
> "%BUNDLE_DIR%\PackageContents.xml" (
    echo ^<?xml version="1.0" encoding="utf-8"?^>
    echo ^<ApplicationPackage SchemaVersion="1.0" AutodeskProduct="AutoCAD" Name="SECVIZ" Description="Cable Tray Sections Visualizer" AppVersion="1.0.0"^>
    echo   ^<CompanyDetails Name="SECVIZ" /^>
    echo   ^<Components^>
    echo     ^<RuntimeRequirements SupportPath="./Contents" OS="Win64" Platform="AutoCAD*" /^>
    echo     ^<ComponentEntry AppName="SECVIZ_LISP" ModuleName="./Contents/SECVIZ.lsp" LoadOnAutoCADStartup="True" LoadOnCommandInvocation="True" /^>
    if "!BUILT24!"=="1" (
        echo     ^<ComponentEntry AppName="SECVIZ_TABLES_2024" ModuleName="./Contents/2024/SecVizTables.dll" LoadOnAutoCADStartup="True" LoadOnCommandInvocation="True"^>
        echo       ^<RuntimeRequirements OS="Win64" Platform="AutoCAD*" SeriesMax="R24.3" /^>
        echo     ^</ComponentEntry^>
    )
    if "!BUILT25!"=="1" (
        echo     ^<ComponentEntry AppName="SECVIZ_TABLES_2025" ModuleName="./Contents/2025/SecVizTables.dll" LoadOnAutoCADStartup="True" LoadOnCommandInvocation="True"^>
        echo       ^<RuntimeRequirements OS="Win64" Platform="AutoCAD*" SeriesMin="R25.0" /^>
        echo     ^</ComponentEntry^>
    )
    echo   ^</Components^>
    echo ^</ApplicationPackage^>
)

echo ============================================================
echo   SUCCESS - SECVIZ installed cleanly.
echo ============================================================
echo   Open AutoCAD and type: SECVIZ
echo   (No APPLOAD, Support Path, or Startup Suite needed.)
echo   To remove later, run Uninstall_SECVIZ.bat.
echo.
pause
