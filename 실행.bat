@echo off
chcp 65001 >nul
cd /d "%~dp0"
py -3 -c "import openpyxl, pyperclip, uiautomation" 2>nul
if errorlevel 1 (
  echo 처음 실행이라 필요한 구성요소를 설치합니다. 잠시 기다려 주세요...
  py -3 -m pip install -r requirements.txt
)
start "" pyw -3 neis_paster.py
