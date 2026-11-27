@echo off
chcp 65001 >nul
title 竞品筛选系统（关闭此窗口 = 停止系统）
call :findpy
if not defined PY (
  echo 找不到运行环境（装有 openpyxl / Pillow / requests / flask 的 Python）。
  echo 请先双击同一文件夹里的「安装环境.bat」，装好后再双击「启动.bat」。
  echo.
  echo ===== 诊断信息（如果已经装过环境还出现这个提示，请把这个窗口截图发给维护人）=====
  echo 系统文件夹：%~dp0
  if exist "%~dp0python\python.exe" (
    echo 找到 python\python.exe，检查依赖库：
    "%~dp0python\python.exe" -c "import sys; print(sys.version); print(sys.path)"
    "%~dp0python\python.exe" -c "import openpyxl, PIL, requests, flask; print('依赖库正常')" || echo 依赖库检查失败，原因见上面的报错
  ) else (
    echo 没有找到 python\python.exe（安装环境.bat 可能装到了别的文件夹，或装完后文件夹被移动/拷贝时漏了 python 子文件夹）
  )
  echo ============================================================
  pause
  exit /b 1
)
"%PY%" "%~dp0app\server.py"
echo.
echo 系统已停止。
pause
exit /b

:findpy
set "PY="
if exist "%~dp0python\python.exe" (
  "%~dp0python\python.exe" -c "import openpyxl, PIL, requests, flask" >nul 2>nul && (set "PY=%~dp0python\python.exe" & exit /b)
)
for %%P in ("D:\Anaconda\python.exe" "%USERPROFILE%\anaconda3\python.exe" "%USERPROFILE%\miniconda3\python.exe") do (
  if exist %%P (
    %%P -c "import openpyxl, PIL, requests, flask" >nul 2>nul && (set "PY=%%~P" & exit /b)
  )
)
for /f "delims=" %%P in ('where python 2^>nul') do (
  "%%P" -c "import openpyxl, PIL, requests, flask" >nul 2>nul && (set "PY=%%P" & exit /b)
)
exit /b
