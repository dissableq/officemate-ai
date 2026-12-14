@echo off
chcp 65001 >nul
cd /d "%~dp0"

if not exist "node_modules\electron\dist\electron.exe" (
  echo [提示] 正在首次安装依赖，请稍候...
  set ELECTRON_MIRROR=https://npmmirror.com/mirrors/electron/
  call npm install --registry=https://registry.npmmirror.com
)

if not exist "dist\index.html" (
  echo [提示] 正在编译「智伴办公 · OfficeMate AI」...
  call npm run build
)

if not exist "dist-electron\main.cjs" (
  echo [提示] 正在编译主进程...
  call npm run build
)

echo [启动] 正在打开「智伴办公 · OfficeMate AI」...
start "" "%~dp0node_modules\electron\dist\electron.exe" "%~dp0."
