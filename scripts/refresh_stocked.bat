@echo off
chcp 65001 >nul
rem 쿠팡 입고상세내역(정산 > 일반매입계정) 다운로드 → data/stocked/ 변환 → push
cd /d "C:\Users\admin\Desktop\17. claude\po"
echo. >> scripts\refresh_stocked.log
echo === %date% %time% === >> scripts\refresh_stocked.log
ego-browser nodejs -e "await import('file:///C:/Users/admin/Desktop/17. claude/po/scripts/fetch_stocked.mjs')" >> scripts\refresh_stocked.log 2>&1
if errorlevel 1 (
  echo [skip] 다운로드 실패 - 변환 생략 >> scripts\refresh_stocked.log
  exit /b 2
)
python scripts\build_stocked.py --push >> scripts\refresh_stocked.log 2>&1
