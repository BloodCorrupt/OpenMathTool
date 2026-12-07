@echo off
setlocal enabledelayedexpansion
cd /d "%~dp0"

set "STAGE_DIR=%~dp0.stage_payload"
set "PACKED_DIR=%~dp0.stage_packed"
set "PAYLOAD_ZIP=%~dp0src\OpenMathTool.Installer\payload.zip"
set "DIST_DIR=%~dp0dist"

echo [1/5] Cleaning staging directories...
if exist "%STAGE_DIR%" rmdir /s /q "%STAGE_DIR%"
if exist "%PACKED_DIR%" rmdir /s /q "%PACKED_DIR%"
if exist "%PAYLOAD_ZIP%" del /f /q "%PAYLOAD_ZIP%"
mkdir "%STAGE_DIR%\App"
mkdir "%STAGE_DIR%\WordAddin\x86"
mkdir "%STAGE_DIR%\WordAddin\x64"
mkdir "%STAGE_DIR%\WordTemplate"

echo [2/5] Publishing OpenMathTool.App and OpenMathTool.WordAddin (x86 + x64)...
dotnet publish src\OpenMathTool.App\OpenMathTool.App.csproj -c Release -o "%STAGE_DIR%\App" --no-self-contained
if errorlevel 1 goto :fail

dotnet publish src\OpenMathTool.WordAddin\OpenMathTool.WordAddin.csproj -c Release -r win-x86 --self-contained -o "%STAGE_DIR%\WordAddin\x86"
if errorlevel 1 goto :fail

dotnet publish src\OpenMathTool.WordAddin\OpenMathTool.WordAddin.csproj -c Release -r win-x64 --no-self-contained -o "%STAGE_DIR%\WordAddin\x64"
if errorlevel 1 goto :fail

copy /y "src\OpenMathTool.WordTemplate\OpenMathTool.dotm" "%STAGE_DIR%\WordTemplate\OpenMathTool.dotm" >nul
if errorlevel 1 goto :fail

echo [3/5] Packing payload.zip...
tar.exe -a -c -f "%PAYLOAD_ZIP%" -C "%STAGE_DIR%" App WordAddin WordTemplate
if errorlevel 1 goto :fail

echo [4/5] Publishing single-file self-contained OpenMathTool-Setup.exe...
dotnet publish src\OpenMathTool.Installer\OpenMathTool.Installer.csproj -c Release -r win-x64 --self-contained -p:PublishSingleFile=true -p:EnableCompressionInSingleFile=true -p:DebugType=none -p:DebugSymbols=false -o "%PACKED_DIR%"
if errorlevel 1 goto :fail

echo [5/5] Finalizing dist\OpenMathTool-Setup.exe...
if exist "%DIST_DIR%" rmdir /s /q "%DIST_DIR%"
mkdir "%DIST_DIR%"
move /y "%PACKED_DIR%\OpenMathTool-Setup.exe" "%DIST_DIR%\OpenMathTool-Setup.exe" >nul
if errorlevel 1 goto :fail

if exist "%PAYLOAD_ZIP%" del /f /q "%PAYLOAD_ZIP%"
if exist "%STAGE_DIR%" rmdir /s /q "%STAGE_DIR%"
if exist "%PACKED_DIR%" rmdir /s /q "%PACKED_DIR%"

echo.
echo Packed installer ready: "%DIST_DIR%\OpenMathTool-Setup.exe"
exit /b 0

:fail
if exist "%PAYLOAD_ZIP%" del /f /q "%PAYLOAD_ZIP%"
if exist "%STAGE_DIR%" rmdir /s /q "%STAGE_DIR%"
if exist "%PACKED_DIR%" rmdir /s /q "%PACKED_DIR%"
echo.
echo Packaging failed!
exit /b 1
