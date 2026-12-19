@echo off
chcp 65001 >nul
cd /d "%~dp0"
title 轻阅 · PPT 阅读器

rem 优先用打包好的 exe（不用装 Python）
if exist "dist\轻阅.exe" (
  if "%~1"=="" (
    start "" "dist\轻阅.exe"
  ) else (
    start "" "dist\轻阅.exe" "%~1"
  )
  exit /b
)

rem 没有 exe 就找 pythonw（不弹黑框）
set "PYW="
where pyw >nul 2>nul && set "PYW=pyw"
if not defined PYW (
  where pythonw >nul 2>nul && set "PYW=pythonw"
)
if not defined PYW (
  if exist "%LocalAppData%\Programs\Python\Python314\pythonw.exe" set "PYW=%LocalAppData%\Programs\Python\Python314\pythonw.exe"
)
if not defined PYW goto :console

if "%~1"=="" (
  start "" "%PYW%" "pptreader.py"
) else (
  start "" "%PYW%" "pptreader.py" "%~1"
)
exit /b

:console
echo 没有找到 exe 和 pythonw，改用控制台方式运行。
if "%~1"=="" (
  python "pptreader.py"
) else (
  python "pptreader.py" "%~1"
)
if errorlevel 1 pause
