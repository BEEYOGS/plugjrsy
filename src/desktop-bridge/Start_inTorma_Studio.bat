@echo off
title in.torma Jersey Studio v3.1 - Desktop Bridge
echo.
echo =========================================================
echo   in.torma Jersey Studio v3.1 - CorelDRAW Local Bridge
echo =========================================================
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0inTorma_Bridge.ps1"
if errorlevel 1 (
    echo.
    echo [ERROR] Bridge berhenti dengan error. Pastikan CorelDRAW & macro sudah terpasang.
    pause
)
