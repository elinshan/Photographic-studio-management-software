@echo off
echo 正在打包照相馆管理系统，请稍候...
pyinstaller --onefile --windowed --name "照相馆管理系统" --add-data "photo.db;." --hidden-import sqlite3 --collect-all ttkbootstrap --collect-all PIL --collect-all qrcode --collect-all barcode photo_studio_system.py
if %errorlevel% equ 0 (
    echo 打包成功！EXE文件位于 dist 文件夹中。
) else (
    echo 打包失败，请检查报错信息。
)
pause