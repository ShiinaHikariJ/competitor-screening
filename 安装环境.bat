@echo off
chcp 65001 >nul
title 竞品筛选系统 · 安装运行环境
echo 正在安装运行环境，需要联网，大约 2~5 分钟，请不要关闭这个窗口...
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0app\setup\install.ps1"
echo.
if errorlevel 1 (
  echo 安装没有完成，请看上面的出错信息。网络恢复后重新双击「安装环境.bat」即可，已下载的部分会跳过。
) else (
  echo 可以关闭这个窗口了。
)
pause
