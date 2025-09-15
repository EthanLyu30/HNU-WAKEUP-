@echo off
REM =============================================================
REM  湖南大学课表 -> WakeUp CSV 快速转换脚本 (拖拽版)
REM  用法：把 个人课表 .xls 或 .xlsx 直接拖到本文件图标上松开
REM  成功后：
REM    1) 在 outputs/ 下生成 CSV
REM    2) 资源管理器自动选中
REM    3) 路径自动复制到剪贴板(若可用)
REM =============================================================
REM 支持 .xls / .xlsx
REM 增强：显示绝对路径、复制到剪贴板、自动定位文件
setlocal ENABLEDELAYEDEXPANSION

if "%~1"=="" (
  echo [提示] 请將課表文件拖放到本批处理上来执行。
  pause
  exit /b 1
)

set INPUT_FILE=%~1
if not exist "%INPUT_FILE%" (
  echo 文件不存在: %INPUT_FILE%
  pause
  exit /b 1
)

for %%I in ("%INPUT_FILE%") do set EXT=%%~xI
if /I not "%EXT%"==".xls" if /I not "%EXT%"==".xlsx" (
  echo 仅支持 .xls / .xlsx: %INPUT_FILE%
  pause
  exit /b 1
)

echo [步骤1] 检测 Python 环境...
where python >nul 2>nul
if errorlevel 1 (
  echo 未找到 Python，请先安装并加入 PATH。
  pause
  exit /b 1
)

echo [步骤2] 检查/安装依赖 (xlrd openpyxl)...
python -c "import pkgutil,sys;missing=[m for m in ['xlrd','openpyxl'] if not pkgutil.find_loader(m)];\
print('需要安装:',' '.join(missing)) if missing else None;import subprocess;[ subprocess.check_call([sys.executable,'-m','pip','install',m]) for m in missing ]" || goto :end

REM 创建 outputs 目录
if not exist outputs mkdir outputs

REM 生成时间戳（兼容上午/下午前导空格）
for /f "tokens=1-4 delims=/:. " %%a in ("%date% %time%") do (
  set _DATE=%date:~0,4%%date:~5,2%%date:~8,2%
  set _H=%time:~0,2%
  set _H=%_H: =0%
  set _M=%time:~3,2%
  set _S=%time:~6,2%
)
set TS=%_DATE%_%_H%%_M%%_S%
set OUT=outputs\wakeup_schedule_%TS%.csv

echo [步骤3] 正在转换: %INPUT_FILE%
python hnu_timetable_converter.py "%INPUT_FILE%" -o "%OUT%"
if errorlevel 1 (
  echo 转换失败。
  pause
  exit /b 1
)

set ABS=%CD%\%OUT%
echo.
echo =============================================================
echo  ✅ 转换成功
echo  输入文件: %INPUT_FILE%
echo  输出 CSV : %ABS%
echo  WakeUp 导入路径: 课程表 -> 导入课表 -> 从文件导入 -> 从CSV
echo =============================================================
echo.

REM 复制绝对路径到剪贴板（需要 powershell 支持）
where powershell >nul 2>nul && (
  echo %ABS% | powershell -noprofile -command "Set-Clipboard" >nul 2>nul
  echo [已复制路径到剪贴板]
) || echo [提示] 未检测到 PowerShell，已跳过自动复制。

REM 打开资源管理器并选中文件
if exist "%OUT%" start "" explorer /select,"%ABS%"

REM 也尝试用默认程序打开一次（可选）
if exist "%OUT%" start "" "%ABS%"

echo 按任意键关闭窗口 (可直接 Ctrl+V 粘贴刚才复制的路径)...
pause >nul
:end
endlocal
