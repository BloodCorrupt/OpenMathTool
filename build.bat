@echo off
setlocal enabledelayedexpansion
cd /d "%~dp0"

echo [1/2] Building OpenMathTool.slnx (Release)...
dotnet build OpenMathTool.slnx -c Release
if errorlevel 1 (
    echo Build failed!
    exit /b %errorlevel%
)

echo [2/2] Running all tests...
dotnet test OpenMathTool.slnx -c Release --no-build
if errorlevel 1 (
    echo Tests failed!
    exit /b %errorlevel%
)

echo.
echo Build and tests succeeded!
exit /b 0
