@echo off
title Alfie's Budget Tracker
color 0A
echo.
echo  ============================================
echo   Alfie's Budget Transaction Logger
echo  ============================================
echo.
echo  Starting server via PowerShell...
echo.

:: Run Python through PowerShell (which always finds Python correctly on this PC)
powershell -ExecutionPolicy Bypass -NoProfile -Command "python '%~dp0budget_server.py'"

pause
