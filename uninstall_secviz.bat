@echo off
setlocal
set "BUNDLE_DIR=%APPDATA%\Autodesk\ApplicationPlugins\SECVIZ.bundle"

echo ============================================================
echo   SECVIZ Uninstaller
echo ============================================================
echo.

if not exist "%BUNDLE_DIR%" (
    echo SECVIZ bundle is not installed at:
    echo   "%BUNDLE_DIR%"
    echo Nothing to remove.
    pause
    exit /b 0
)

rmdir /s /q "%BUNDLE_DIR%"
if exist "%BUNDLE_DIR%" (
    echo Error: Could not remove "%BUNDLE_DIR%".
    echo Please close AutoCAD completely and try again.
    pause
    exit /b 1
)

echo SUCCESS - SECVIZ bundle removed cleanly.
echo Your original source folder was NOT touched.
echo.
pause
