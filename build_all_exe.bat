@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion

echo ============================================================
echo   BerRadar - Osszes .py fajl forditasa .exe-re (PyInstaller)
echo ============================================================

set "ROOT_DIR=%~dp0"
cd /d "%ROOT_DIR%"

set "PY_DIR=%ROOT_DIR%py"
set "EXE_OUT=%ROOT_DIR%exe"
set "DIST_ROOT=%ROOT_DIR%dist"
set "SPEC_DIR=%ROOT_DIR%spec"
set "BUILD_TMP=%ROOT_DIR%build_tmp"

if not exist "%EXE_OUT%" mkdir "%EXE_OUT%"
if not exist "%DIST_ROOT%\exe" mkdir "%DIST_ROOT%\exe"
if not exist "%SPEC_DIR%" mkdir "%SPEC_DIR%"

set "SCRIPTS=1_sablon_keszito.py 2_osszefuzo_normal.py 3_osszefuzo_problemas.py 4_struktura_ellenorzo.py 5_nev_elemzes.py 6_koltsegplafon.py 7_atfedes_tobb_projekt.py 8_atfedes_azonos_projekt.py 9_48_oras_limit.py"

for %%S in (%SCRIPTS%) do (
    if exist "%PY_DIR%\%%S" (
        set "NAME=%%~nS"
        echo.
        echo [ALPROGRAM] Forditas: py\%%S -^> exe\!NAME!.exe
        python -m PyInstaller --noconfirm --clean --onefile --console ^
            --distpath "%EXE_OUT%" ^
            --workpath "%BUILD_TMP%\!NAME!" ^
            --specpath "%SPEC_DIR%" ^
            --collect-all openpyxl ^
            --hidden-import pandas ^
            --hidden-import numpy ^
            --hidden-import xlrd ^
            --name "!NAME!" "%PY_DIR%\%%S"
        if errorlevel 1 (
            echo [HIBA] Sikertelen forditas: py\%%S
            pause
            exit /b 1
        )
        copy /y "%EXE_OUT%\!NAME!.exe" "%DIST_ROOT%\exe\!NAME!.exe" >nul
    ) else (
        echo [FIGYELMEZTETES] Hianyzo fajl: %PY_DIR%\%%S
    )
)

echo.
echo [VEZERLOPULT] Forditas: BérRadar.py -^> BérRadar.exe
set "ICON_ARG="
if exist "%ROOT_DIR%img\icon.png" (
    set "ICON_ARG=--add-data "%ROOT_DIR%img\icon.png;img""
)

python -m PyInstaller --noconfirm --clean --onefile --windowed ^
    --distpath "%ROOT_DIR%" ^
    --workpath "%BUILD_TMP%\BerRadar" ^
    --specpath "%SPEC_DIR%" ^
    %ICON_ARG% ^
    --name "BérRadar" "%ROOT_DIR%BérRadar.py"

if errorlevel 1 (
    echo [HIBA] Sikertelen forditas: BérRadar.py
    pause
    exit /b 1
)

copy /y "%ROOT_DIR%BérRadar.exe" "%DIST_ROOT%\BérRadar.exe" >nul

if exist "%ROOT_DIR%img" (
    if not exist "%DIST_ROOT%\img" mkdir "%DIST_ROOT%\img"
    xcopy /s /y /q "%ROOT_DIR%img\*" "%DIST_ROOT%\img\" >nul
)

if exist "%BUILD_TMP%" rmdir /s /q "%BUILD_TMP%"

echo.
echo ============================================================
echo   KESZ! Frissitett fajlok:
echo   - Gyokerben: %ROOT_DIR%BérRadar.exe es %EXE_OUT%\*.exe
echo   - Hordozhato csomag: %DIST_ROOT%\BérRadar.exe
echo ============================================================
pause