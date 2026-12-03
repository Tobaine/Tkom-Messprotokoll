@echo off
chcp 65001 >nul
cd /d "%~dp0"
py -m pip install -q openpyxl pypdf
py messprotokoll.py %*
