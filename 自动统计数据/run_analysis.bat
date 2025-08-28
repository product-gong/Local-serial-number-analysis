@echo off
chcp 65001 >nul

title 设备识别统计分析工具
echo 设备识别统计分析工具
echo =====================
echo.

echo 请输入Excel文件路径(直接回车使用当前目录下的Excel文件):
set /p input_file=

if "%input_file%"=="" (
    for %%f in (*.xlsx) do (
        set input_file=%%f
        goto found_file
    )
    echo 错误: 当前目录下没有找到Excel文件
    goto end
)

:found_file
if not exist "%input_file%" (
    echo 错误: 文件 "%input_file%" 不存在
    goto end
)

echo 正在分析数据: %input_file%
echo.

echo 注意: 如果程序闪退，可能是因为缺少必要的Python库。
echo 请确保已安装pandas和openpyxl库:
echo pip install pandas openpyxl
echo.

echo 正在运行分析脚本...
echo.

REM 使用完整路径运行Python脚本
cmd /k "python "%~dp0data_analyzer.py" -i "%input_file%""
goto exit

:end
echo.
echo 按任意键退出...
pause >nul

:exit