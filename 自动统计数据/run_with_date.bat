@echo off
cd /d "%~dp0"
echo 正在分析文件: %~1
python data_analyzer.py --input "%~1"
echo.
echo 分析完成！按任意键退出...
pause