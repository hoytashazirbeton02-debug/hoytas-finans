@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"
echo HOYTAS Finans - Yeni bilgisayar kurulumu
py -3.12 -c "import tkinter" >nul 2>nul
if errorlevel 1 (
    echo Python 3.12 bulunamadi. Windows icin Python 3.12 kurun:
    echo https://www.python.org/downloads/windows/
    echo Kurulumda Python Launcher ve Tcl/Tk secenekleri acik olmali.
    pause
    exit /b 1
)
py -3.12 HOYTAS_Kurulum.py
if errorlevel 1 (
    echo Kurulum tamamlanamadi. Mevcut veriler degistirilmedi.
    pause
    exit /b 1
)
