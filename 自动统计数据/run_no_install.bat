@echo off
chcp 936

title 设备识别统计分析工具
setlocal enabledelayedexpansion

echo 设备识别统计分析工具
echo =====================
echo.

:: 检查是否有示例数据，如果没有则生成
if not exist "示例数据.xlsx" (
    echo 未检测到示例数据，正在生成示例数据...
    python sample_data.py
    echo.
)

:: 列出当前目录下的Excel文件
echo 当前目录下的Excel文件：
set count=0
for %%f in (*.xlsx) do (
    set /a count+=1
    echo !count!. %%f
)

if %count%==0 (
    echo 当前目录下没有找到Excel文件
    echo 将使用示例数据...
    set input_file=示例数据.xlsx
) else (
    echo.
    echo 请选择要分析的文件（输入序号或文件名）：
    set /p input_choice=
    
    if "%input_choice%"=="" (
        set input_file=示例数据.xlsx
    ) else if "%input_choice%"=="1" (
        for %%f in (*.xlsx) do (
            set input_file=%%f
            goto found_file
        )
    ) else (
        set input_file=%input_choice%
    )
)

:found_file
if not exist "%input_file%" (
    echo 错误: 文件 "%input_file%" 不存在
    goto end
)

echo.
echo 正在分析数据: %input_file%
echo.

:: 运行分析脚本
cmd /k "python "%~dp0data_analyzer.py" -i "%input_file%""
goto exit

:end
echo.
echo 按任意键退出...
pause >nul

:exit