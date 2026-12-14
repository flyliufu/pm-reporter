@echo off
chcp 65001 >nul
echo ============================================
echo   打包 Windows .exe (PySide6 + PyInstaller)
echo ============================================

if not exist .venv_win (
    echo [1/3] 创建 Windows 虚拟环境 .venv_win ...
    python -m venv .venv_win
)

echo [2/3] 安装依赖 PySide6 / openpyxl / pyinstaller ...
.venv_win\Scripts\pip.exe install -r requirements.txt

echo [3/3] 执行 PyInstaller 打包 ...
.venv_win\Scripts\pyinstaller.exe --noconfirm --clean excel_helper.spec

echo.
echo 打包完成！输出目录: dist\合同收入管理工具\合同收入管理工具.exe
echo (运行时会自动在 exe 同级目录生成 data\contracts.db 数据库文件)
pause
