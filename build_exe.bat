@echo off
cd /d %~dp0
python -m pip install -U pyinstaller
pyinstaller --noconfirm --onefile --windowed --name LeilaoVIPColetor leilaovip_gui.py
echo.
echo ===== Build finalizado =====
echo Veja a pasta 'dist\' para o LeilaoVIPColetor.exe
pause
