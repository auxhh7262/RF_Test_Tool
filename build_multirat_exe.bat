@echo off
REM Build CMW500_MultiRAT_Tool.exe directly into this folder (no dist subfolder).
REM Usage: double-click, or run "build_multirat_exe.bat RUN" from a console.
REM Pure ASCII on purpose (Chinese Windows cmd reads .bat as GBK).
cd /d "%~dp0"
if "%~1"=="RUN" goto MAIN
start cmd /k "%~nx0" RUN
exit /b

:MAIN
tasklist /FI "IMAGENAME eq CMW500_MultiRAT_Tool.exe" 2>nul | find /I "CMW500_MultiRAT_Tool.exe" >nul
if not errorlevel 1 goto BUSY

REM Build cache stays under temp\ so the project root keeps only runtime data.
if not exist temp mkdir temp

echo [1/3] Building MultiRAT exe into project root ...
".venv38\Scripts\pyinstaller.exe" --noconfirm --clean --distpath . --workpath temp\build_multirat CMW500_MultiRAT_Tool.spec
if errorlevel 1 goto FAIL

echo.
echo [2/3] Running frozen selftest ...
CMW500_MultiRAT_Tool.exe --selftest
if errorlevel 1 goto FAIL

echo.
echo [3/3] Removing build cache under temp\ ...
if exist temp\build_multirat rmdir /s /q temp\build_multirat
if exist temp\selftest_result.txt del /q temp\selftest_result.txt

echo.
echo Build OK: CMW500_MultiRAT_Tool.exe in this folder.
exit /b 0

:BUSY
echo.
echo [ERROR] CMW500_MultiRAT_Tool.exe is running. Close it, then build again.
exit /b 1

:FAIL
echo.
echo [ERROR] Build or selftest failed. See messages above.
exit /b 1
