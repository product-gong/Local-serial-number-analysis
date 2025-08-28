@echo off
REM 运行外部路径的数据分析脚本
cd /d "D:\01创益互联\10 AI+产品\自动统计数据"
python data_analyzer.py --input "%1"