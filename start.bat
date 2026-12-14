@echo off
title Voltage-Tool
cd /d "%~dp0"

rem --- Erster Start: eigene Python-Umgebung im Projektordner einrichten ---
if not exist ".venv\Scripts\python.exe" (
    echo Erster Start: Umgebung wird eingerichtet, bitte warten ...
    where py >nul 2>nul
    if not errorlevel 1 (
        py -3 -m venv .venv
    ) else (
        python -m venv .venv
    )
    if not exist ".venv\Scripts\python.exe" (
        echo.
        echo FEHLER: Python wurde nicht gefunden.
        echo Bitte Python 3 von https://www.python.org/downloads/ installieren
        echo und dabei "Add python.exe to PATH" anhaken. Danach erneut starten.
        pause
        exit /b 1
    )
    ".venv\Scripts\python.exe" -m pip install --disable-pip-version-check -q -r requirements.txt
    if errorlevel 1 (
        echo.
        echo FEHLER: Pakete konnten nicht installiert werden ^(Internet noetig beim ersten Start^).
        rmdir /s /q .venv
        pause
        exit /b 1
    )
)

rem --- Tool starten (Browser oeffnet sich automatisch) ---
".venv\Scripts\python.exe" app.py
if errorlevel 1 pause
