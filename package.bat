@echo off
chcp 65001 > nul
:: 用 spec 打包（含图标；datas 只带 word_icon.ico，不夹带任何数据文件）
pyinstaller --clean --noconfirm "docx批量替换.spec"

echo.
echo 构建完成！可执行文件位于 dist 目录下
echo 文件名称：docx批量替换.exe
echo.
pause
