@echo off
chcp 65001 >nul
python -m pip install openpyxl xlrd
python work_tools.py
pause
