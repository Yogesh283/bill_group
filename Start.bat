@echo off
cd /d "%~dp0"
py AutoCombo.py
if errorlevel 1 python AutoCombo.py
