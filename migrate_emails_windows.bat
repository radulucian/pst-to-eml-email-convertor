@echo off
setlocal EnableDelayedExpansion
chcp 65001 >nul 2>&1
title Email Migration Wizard v1.0

:: ──────────────────────────────────────────────────────────────────────────────
::  Email Migration Wizard (Windows)
::  Converts a .pst file to individual emails and uploads them via IMAP.
::
::  How to use:
::    1. Place this file in the same folder as your .pst file
::    2. Double-click it
::    3. Follow the on-screen instructions
:: ──────────────────────────────────────────────────────────────────────────────

cd /d "%~dp0"

:: ── Check PowerShell availability ────────────────────────────────────────────
where powershell >nul 2>&1
if errorlevel 1 (
    echo ERROR: PowerShell is required but not found.
    pause
    exit /b 1
)

:: Hand off to PowerShell for the full wizard (colors, progress bars, etc.)
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0migrate_emails_windows.ps1"
if errorlevel 1 (
    echo.
    echo Something went wrong. Check the output above for details.
    echo.
)
pause
exit /b

