@echo off
chcp 65001 >nul
rem 쿠팡 매출 성장 광고 보고서 → data/ads/ → push (이미 저장된 날이면 바로 종료)
cd /d "C:\Users\admin\Desktop\17. claude\po"
echo. >> scripts\refresh_ads.log
echo === %date% %time% === >> scripts\refresh_ads.log
python scripts\refresh_ads.py >> scripts\refresh_ads.log 2>&1
