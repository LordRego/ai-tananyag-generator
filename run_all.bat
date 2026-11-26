@echo off
setlocal
chcp 65001 >nul
set PYTHONUTF8=1
cd /d "%~dp0"

rem Hasznalat:
rem   run_all.bat                          -> input\transkript.txt alapjan, a settings.json nyelvevel (alap: magyar)
rem   run_all.bat "" en                    -> ugyanez angolul
rem   run_all.bat input\eloadas.mp4 hu     -> eloszor leiratozas a videobol, aztan minden lepes

set "VIDEO_INPUT=%~1"
set "LANG_ARG="
if not "%~2"=="" set "LANG_ARG=--lang %~2"

if "%VIDEO_INPUT%"=="" if not exist "input\transkript.txt" (
    echo HIBA: nincs input\transkript.txt, es videot sem adtal meg.
    goto :error
)

if not "%VIDEO_INPUT%"=="" (
    echo === 0. Leiratozas ===
    python transcribe.py "%VIDEO_INPUT%" --model small
    if errorlevel 1 goto :error
)

echo === 1. Tartalom generalas ===
python generate_content.py %LANG_ARG% --no-pause
if errorlevel 1 goto :error

echo === 2. PPTX generalas ===
python generate_ppt.py
if errorlevel 1 goto :error

echo === 3. Hang generalas ===
python generate_audio.py
if errorlevel 1 goto :error

echo === 4. Video generalas (diak automatikus PNG-exportjaval) ===
python generate_video.py
if errorlevel 1 goto :error

echo.
echo MINDEN KESZ! A video: output\tananyag.mp4
pause
exit /b 0

:error
echo.
echo A FOLYAMAT HIBAVAL MEGALLT!
pause
exit /b 1
