@echo off
chcp 936

echo 设备识别统计分析工具
echo =====================
echo.

:: 检查必要的库是否安装
echo 检查必要的库...
python check_requirements.py
echo.

:: 检查是否有示例数据，如果没有则生成
if not exist "示例数据.xlsx" (
    echo 未检测到示例数据，正在生成示例数据...
    python sample_data.py
    echo.
)

:: 运行分析脚本
echo 正在分析数据...
python data_analyzer.py -i "示例数据.xlsx"

echo.
echo 分析完成，按任意键退出...
pause