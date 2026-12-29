@echo off
rem Rebuild Optics_Topics.exe and copy it to the parent folder (data and output are kept).
setlocal
set WORK=%TEMP%\Optics_Topics_build
"%USERPROFILE%\Anaconda3\python.exe" -m PyInstaller --noconfirm --clean --distpath "%WORK%\dist" --workpath "%WORK%\work" "%~dp0Optics_Topics.spec" || exit /b 1
robocopy "%WORK%\dist\Optics_Topics" "%~dp0.." /E /NFL /NDL /NJH /NJS /R:1 /W:1
if errorlevel 8 (echo Copy failed. Close Optics_Topics and try again. & exit /b 1)
echo Done.
exit /b 0
