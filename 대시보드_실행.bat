@echo off
cd /d "%~dp0"
echo ============================================
echo  Cleaning up old dashboard instances...
echo ============================================
powershell -NoProfile -Command "Get-CimInstance Win32_Process | Where-Object { $_.Name -eq 'python.exe' -and $_.CommandLine -like '*app_streamlit*' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }"
echo.
echo ============================================
echo  Starting Brewzen Dashboard...
echo  A browser tab will open in a few seconds.
echo  To STOP: press Ctrl + C in this window.
echo ============================================
python -m streamlit run app_streamlit.py
echo.
echo [Stopped] If it failed, check the red text above.
pause
