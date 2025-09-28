#!/usr/bin/env python
# -*- coding: utf-8 -*-

"""
生成示例数据脚本

该脚本用于生成示例数据，用于测试data_analyzer.py脚本。
生成的Excel文件包含两个Sheet：识别次数和识别明细。

使用方法：python sample_data.py
"""

import pandas as pd
import numpy as np
import os
from datetime import datetime, timedelta
import random

# 设置随机种子，确保结果可重现
np.random.seed(42)
random.seed(42)

# 定义设备类型（与DEVICE_MAPPING中的前缀匹配）
DEVICE_TYPES = [
    "gm-型号A", "gm-型号B", "zgm-型号C", "zgm-型号D",
    "lyq-型号E", "lyq-型号F", "jdh-型号G", "jdh-型号H",
    "dsryzd", "dsrrzd", "sj-型号I", "sj-型号J",
    "pb-型号K", "pb-型号L", "qt-型号M"
]

# 定义模型名称
MODEL_NAMES = ["Doubao-1.5-vision-lite", "Doubao-1.5-vision-pro", "qwen-vl-max-2025-04-08", "doubao-seed-1-6-flash-250828", "其他模型1", "其他模型2"]

# 定义江苏省地市代码
AREA_CODES = ["3201", "3202", "3203", "3204", "3205", "3206", "3207", "3208", "3209", "3210", "3211", "3212", "3213"]


def generate_apply_ids(count):
    """
    生成唯一的apply_id列表
    
    Args:
        count: 需要生成的ID数量
        
    Returns:
        list: apply_id列表
    """
    return [f"APPLY{i:06d}" for i in range(1, count + 1)]


def generate_count_data(apply_ids):
    """
    生成识别次数数据
    
    Args:
        apply_ids: apply_id列表
        
    Returns:
        DataFrame: 识别次数数据
    """
    # 为每个apply_id分配设备类型和识别次数
    data = []
    for apply_id in apply_ids:
        process_step_org = random.choice(DEVICE_TYPES)
        # 大部分设备识别次数为1-3次，少部分>10次
        count = np.random.choice([1, 2, 3, np.random.randint(4, 15)], p=[0.5, 0.3, 0.15, 0.05])
        
        data.append({
            "apply_id": apply_id,
            "process_step_org": process_step_org,
            "num": count,
            "area_type": random.choice(AREA_CODES)
        })
    
    return pd.DataFrame(data)


def generate_detail_data(count_df):
    """
    生成识别明细数据
    
    Args:
        count_df: 识别次数DataFrame
        
    Returns:
        DataFrame: 识别明细数据
    """
    data = []
    base_time = datetime.now() - timedelta(days=1)
    
    for _, row in count_df.iterrows():
        apply_id = row["apply_id"]
        process_step_org = row["process_step_org"]
        count = row["num"]
        
        # 为每次识别生成明细记录
        for i in range(count):
            # 大部分耗时在1-8秒之间，少部分>8秒
            is_long_time = random.random() < 0.05  # 5%的概率是长耗时
            cost_time = np.random.randint(8000, 15000) if is_long_time else np.random.randint(500, 8000)
            
            # 随机选择模型
            model_name = random.choice(MODEL_NAMES)
            
            # 随机生成时间戳
            timestamp = base_time + timedelta(minutes=random.randint(0, 1440))
            
            data.append({
                "apply_id": apply_id,
                "process_step_org": process_step_org,
                "model_name": model_name,
                "use_time": cost_time,  # 毫秒
                "timestamp": timestamp,
                "area_type": random.choice(AREA_CODES)
            })
    
    return pd.DataFrame(data)


def main():
    """
    主函数
    """
    # 创建输出目录
    output_dir = os.path.dirname(os.path.abspath(__file__))
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
    
    # 生成输出文件路径
    output_file = os.path.join(output_dir, "示例数据.xlsx")
    
    # 生成200个apply_id
    apply_ids = generate_apply_ids(200)
    
    # 生成识别次数数据
    count_df = generate_count_data(apply_ids)
    
    # 生成识别明细数据
    detail_df = generate_detail_data(count_df)
    
    # 写入Excel文件
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        count_df.to_excel(writer, sheet_name="识别次数", index=False)
        detail_df.to_excel(writer, sheet_name="识别明细", index=False)
    
    print(f"示例数据已生成: {output_file}")
    print(f"识别次数: {len(count_df)}行")
    print(f"识别明细: {len(detail_df)}行")


if __name__ == "__main__":
    main()