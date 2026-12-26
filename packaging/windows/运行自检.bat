@echo off
setlocal DisableDelayedExpansion
chcp 65001 >nul 2>&1
if not exist "%~dp0app\winstart.py" goto missing
if not exist "%~dp0app\merge_tool.py" goto missing
if not exist "%~dp0app\Lib\os.py" goto missing
if not exist "%~dp0app\DLLs\_tkinter.pyd" goto missing
if not exist "%~dp0app\tcl\tk8.6\tk.tcl" goto missing
if not exist "%~dp0app\vcruntime140.dll" goto missing
if not exist "%~dp0app\ucrtbase.dll" goto missing
if not exist "%~dp0app\api-ms-win-crt-runtime-l1-1-0.dll" goto missing
if not exist "%~dp0app\python38.dll" goto missing
if not exist "%~dp0app\DLLs\tk86t.dll" goto missing
if not exist "%~dp0app\DLLs\tcl86t.dll" goto missing
if not exist "%~dp0app\tcl\tcl8.6\init.tcl" goto missing
if not exist "%~dp0app\pythonw.exe" goto missing
if not exist "%~dp0app\python.exe" goto missing
"%~dp0app\python.exe" -I -S -B -X utf8 "%~dp0app\winstart.py" --check
if errorlevel 1 goto failed
echo.
echo 自检通过。使用时请双击“启动.bat”。
pause
exit /b 0

:missing
echo 文件不完整。请先把整个 ZIP 解压到本地，再从解压后的文件夹中运行。
pause
exit /b 2
:failed
echo 启动或自检失败。请检查是否完整解压，并保留本窗口的错误信息。
pause
exit /b 1
