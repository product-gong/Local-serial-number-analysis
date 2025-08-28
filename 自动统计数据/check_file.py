#!/usr/bin/env python
# -*- coding: utf-8 -*-

import pandas as pd
import os

# 检查8.15文件的工作表
try:
    file_path = "真实数据/8.15串号次数.xlsx"
    if os.path.exists(file_path):
        excel_file = pd.ExcelFile(file_path)
        print(f"文件存在，工作表: {excel_file.sheet_names}")
        
        # 读取每个工作表的前几行
        for sheet in excel_file.sheet_names:
            df = pd.read_excel(file_path, sheet_name=sheet)
            print(f"\n{sheet}工作表 - 形状: {df.shape}")
            print(f"列名: {list(df.columns)}")
            print(f"前3行数据:")
            print(df.head(3))
    else:
        print("文件不存在")
        
except Exception as e:
    print(f"错误: {e}")