@echo off
chcp 65001 >nul
setlocal

cd /d "%~dp0"

echo [1/4] 激活 Conda 环境...
call conda activate excel_exporter
if errorlevel 1 goto :error

echo [2/4] 安装依赖...
python -m pip install --upgrade pip
if errorlevel 1 goto :error
python -m pip install -r requirements.txt
if errorlevel 1 goto :error

echo [3/4] 运行冒烟测试...
python smoke_test.py
if errorlevel 1 goto :error

echo [4/4] 打包 Windows EXE...
python -m PyInstaller ^
  --noconfirm ^
  --clean ^
  --onefile ^
  --windowed ^
  --name ExcelNOExporter ^
  --collect-all openpyxl ^
  app.py
if errorlevel 1 goto :error

echo.
echo 打包完成：
echo %CD%\dist\ExcelNOExporter.exe
echo.
pause
exit /b 0

:error
echo.
echo 构建失败。请查看上方错误信息。
pause
exit /b 1
