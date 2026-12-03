@echo off
setlocal
set "HERE=%~dp0"
set "QT_QPA_PLATFORM="

set "GUI_EXE="
set "PY_EXE="

if exist "%HERE%Scripts\reconcilia-studio-gui.exe" (
    set "GUI_EXE=%HERE%Scripts\reconcilia-studio-gui.exe"
) else if exist "%HERE%.venv\Scripts\reconcilia-studio-gui.exe" (
    set "GUI_EXE=%HERE%.venv\Scripts\reconcilia-studio-gui.exe"
) else if exist "%HERE%..\..\.local\test-installed-studio-313\Scripts\reconcilia-studio-gui.exe" (
    set "GUI_EXE=%HERE%..\..\.local\test-installed-studio-313\Scripts\reconcilia-studio-gui.exe"
)

if defined GUI_EXE (
    "%GUI_EXE%" %*
    exit /b %ERRORLEVEL%
)

if exist "%HERE%Scripts\python.exe" (
    set "PY_EXE=%HERE%Scripts\python.exe"
) else if exist "%HERE%.venv\Scripts\python.exe" (
    set "PY_EXE=%HERE%.venv\Scripts\python.exe"
)

if defined PY_EXE (
    "%PY_EXE%" -B -m reconcilia_studio %*
    exit /b %ERRORLEVEL%
)

echo Reconcilia Studio installed environment not found near "%HERE%".
echo Install offline first using: packaging\Install-ReconciliaStudio.ps1 -TargetVenv "%HERE%.venv"
exit /b 1
