@echo off
REM 一键启动本地 Web 界面 (Flask)
REM 双击本文件即可。
setlocal ENABLEDELAYEDEXPANSION

REM 检测 Python
where python >nul 2>nul
if errorlevel 1 (
  echo 未找到 Python，请先安装 Python 3 并确认已加入 PATH。
  pause
  exit /b 1
)

REM 自动安装基础依赖（仅首次会慢一些）
python -c "import pkgutil,sys;missing=[m for m in ['flask','xlrd','openpyxl'] if not pkgutil.find_loader(m)];
print('需要安装:',' '.join(missing)) if missing else None;import subprocess; 
[ subprocess.check_call([sys.executable,'-m','pip','install',m]) for m in missing ]" || goto :end

start "" python web_app.py

REM 等待服务启动简单延时（可粗略）
ping 127.0.0.1 -n 3 >nul
start "" http://127.0.0.1:5000/

echo 已在浏览器打开: http://127.0.0.1:5000/
echo 关闭窗口或 Ctrl+C 可停止服务（需到运行 web 的窗口）。
pause
:end
endlocal
