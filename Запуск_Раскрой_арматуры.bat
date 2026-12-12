@echo off
chcp 65001 >nul
cd /d "%~dp0"
python rebar_cutter.py
if errorlevel 1 pause
