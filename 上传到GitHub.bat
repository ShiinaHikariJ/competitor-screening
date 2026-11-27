@echo off
chcp 65001 >nul
cd /d "%~dp0"
where git >nul 2>nul || (echo 这台电脑没有装 git，无法上传 & pause & exit /b 1)
git add -A
git diff --cached --quiet && (echo 没有新改动，不用提交)
git diff --cached --quiet && goto push
echo 本次要上传的改动：
git status --short
echo.
set "msg="
set /p "msg=这次改了什么（直接回车用默认说明）: "
if not defined msg set "msg=更新 %date% %time:~0,5%"
git commit -q -m "%msg%" || (echo 提交失败 & pause & exit /b 1)
:push
set n=0
:retry
set /a n+=1
git push -q -u origin main && goto ok
if %n% lss 3 (echo 网络不稳，5 秒后重试第 %n% 次... & timeout /t 5 >nul & goto retry)
echo 上传失败，请检查网络后重新双击（已提交的改动不会丢，下次会一起上传）
pause & exit /b 1
:ok
echo.
echo 上传完成：https://github.com/ShiinaHikariJ/competitor-screening
pause
