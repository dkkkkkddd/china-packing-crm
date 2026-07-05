@echo off
cd /d "%~dp0"
title Build ChinaCRM.exe
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python -m pip install pyinstaller
pyinstaller --noconfirm --clean --name ChinaCRM --onefile ^
  --add-data "templates;templates" ^
  --add-data "static;static" ^
  --add-data "config.py;." ^
  --hidden-import uvicorn.logging ^
  --hidden-import uvicorn.loops ^
  --hidden-import uvicorn.loops.auto ^
  --hidden-import uvicorn.protocols ^
  --hidden-import uvicorn.protocols.http ^
  --hidden-import uvicorn.protocols.http.auto ^
  --hidden-import uvicorn.protocols.websockets ^
  --hidden-import uvicorn.protocols.websockets.auto ^
  --hidden-import uvicorn.lifespan ^
  --hidden-import uvicorn.lifespan.on ^
  launcher.py
mkdir release 2>nul
copy dist\ChinaCRM.exe release\ChinaCRM.exe
copy crm.db release\crm.db 2>nul
xcopy data release\data\ /E /I /Y
xcopy backups release\backups\ /E /I /Y

echo.
echo ГОТОВО: release\ChinaCRM.exe
echo.
pause
