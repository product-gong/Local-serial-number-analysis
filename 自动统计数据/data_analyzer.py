#!/usr/bin/env python
# -*- coding: utf-8 -*-

"""
设备识别统计分析脚本

该脚本用于分析设备识别数据，生成统计报告。
功能包括：
1. 读取Excel数据（识别次数和识别明细）
2. 按设备类型分类统计
3. 计算识别次数分布、平均识别耗时等指标
4. 输出异常数据
5. 生成统计报告Excel文件

使用方法：python data_analyzer.py -i <输入文件路径>
"""

import pandas as pd
import os
import sys
import argparse
import re
from datetime import datetime
import traceback

# 配置常量
DEVICE_MAPPING = {
    'gmSN': '普通光猫',
    'jdhSN': '机顶盒',
    'lyqSN': '路由器',
    'cgmSN': '从光猫',
    'zgmSN': '主光猫',
    'insfSN': '室内安防',
    'iptvSN': '软终端',
    'cloudPcSN': '云电脑终端',
    'poeSwitch': 'POE交换机'
}

# 识别方式表可能使用的关键字映射
DEVICE_KEYWORDS = {
    'gm': '普通光猫',
    'zgm': '主光猫',
    'jdh': '机顶盒',
    'lyq': '路由器',
    'cgm': '从光猫',
    'insf': '室内安防',
    'iptv': '软终端',
    'cloudpc': '云电脑终端',
    'poeswitch': 'POE交换机'
}

# 设备显示顺序配置（按用户要求的顺序）
DEVICE_DISPLAY_ORDER = [
    '普通光猫',
    '路由器',
    '机顶盒',
    '从光猫',
    '主光猫',
    '室内安防',
    '软终端',
    '云电脑终端',
    'POE交换机'
]

AREA_MAPPING = {
    '3200': '江苏',
    '3201': '南京市',
    '3202': '无锡市',
    '3203': '徐州市',
    '3204': '常州市',
    '3205': '苏州市',
    '3206': '南通市',
    '3207': '连云港市',
    '3208': '淮安市',
    '3209': '盐城市',
    '3210': '扬州市',
    '3211': '镇江市',
    '3212': '泰州市',
    '3213': '宿迁市'
}

MODELS = [
    'doubao-seed-1-6-flash-250828',
    'qwen-vl-max-2025-04-08',
    'qwen-vl-max',
    'doubao-1.5-vision-pro-250328',
    'doubao-1.5-vision-lite-250315'
]


def parse_arguments():
    """解析命令行参数"""
    parser = argparse.ArgumentParser(description='设备识别统计分析工具')
    parser.add_argument('-i', '--input', required=True, help='输入Excel文件路径')
    return parser.parse_args()


def categorize_device(process_step_org):
    """根据process_step_org字段识别设备类别"""
    if not isinstance(process_step_org, str):
        return "未知设备"
    
    if not process_step_org.strip():
        return "未知设备"
    
    normalized = process_step_org.strip()
    lower_value = normalized.lower()

    # 检查SN前缀匹配
    for prefix, device_type in DEVICE_MAPPING.items():
        if normalized.startswith(prefix):
            return device_type

    # 识别方式表可能只包含关键字，尝试基于关键字识别
    for keyword, device_type in DEVICE_KEYWORDS.items():
        if keyword in lower_value:
            return device_type
    
    return "其他设备"


def map_area_code(area_code):
    """将江苏省地市代码映射为中文地市名称"""
    try:
        return AREA_MAPPING.get(str(area_code).strip(), str(area_code))
    except:
        return str(area_code)


def get_time_field(df):
    """获取时间字段名称（兼容use_time或耗时）"""
    for field in ['use_time', '耗时']:
        if field in df.columns:
            return field
    return None


def load_data(file_path):
    """加载Excel数据"""
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"输入文件不存在: {file_path}")
    
    xl_file = pd.ExcelFile(file_path)
    sheet_names = xl_file.sheet_names

    def read_sheet(preferred_name, fallback_index):
        if preferred_name in sheet_names:
            return pd.read_excel(file_path, sheet_name=preferred_name), preferred_name
        if fallback_index < len(sheet_names):
            name = sheet_names[fallback_index]
            return pd.read_excel(file_path, sheet_name=name), name
        raise ValueError(f"未找到 {preferred_name} Sheet，并且无法根据索引 {fallback_index} 获取 Sheet")

    # 读取识别次数
    count_df, count_sheet_name = read_sheet("识别次数", 0)

    # 读取识别明细
    detail_df, detail_sheet_name = read_sheet(
        "识别明细",
        1 if len(sheet_names) > 1 else 0
    )

    # 读取识别方式（新增）
    recognition_df = pd.DataFrame()
    recognition_sheet_name = None
    if "识别方式" in sheet_names:
        recognition_sheet_name = "识别方式"
    elif len(sheet_names) > 2:
        # 避免与前两个 Sheet 重复
        for name in sheet_names:
            if name not in {count_sheet_name, detail_sheet_name}:
                recognition_sheet_name = name
                break

    if recognition_sheet_name:
        recognition_df = pd.read_excel(file_path, sheet_name=recognition_sheet_name)

    print(
        f"成功加载数据: {count_sheet_name}({len(count_df)}行), {detail_sheet_name}({len(detail_df)}行)"
        + (f", {recognition_sheet_name}({len(recognition_df)}行)" if not recognition_df.empty else "")
    )
    return count_df, detail_df, recognition_df


def preprocess_data(count_df, detail_df, recognition_df):
    """预处理数据，添加设备类别和地市名称"""
    # 添加设备类别列
    for df in [count_df, detail_df]:
        df['device_type'] = df['process_step_org'].apply(categorize_device)
    
    # 映射地市代码
    count_df['area_name'] = count_df['area_type'].apply(map_area_code)
    detail_df['area_name'] = detail_df.get('area_type', pd.Series(['未知'] * len(detail_df))).apply(map_area_code)
    
    # 转换时间单位
    time_field = get_time_field(detail_df)
    if time_field:
        detail_df['cost_time_seconds'] = detail_df[time_field] / 1000

    processed_recognition_df = pd.DataFrame()
    if recognition_df is not None and not recognition_df.empty:
        processed_recognition_df = recognition_df.copy()
        required_columns = {'process', 'recognize_type'}
        missing_columns = required_columns - set(processed_recognition_df.columns)
        if missing_columns:
            raise ValueError(f"识别方式表缺少必要字段: {', '.join(sorted(missing_columns))}")

        processed_recognition_df['recognize_type'] = pd.to_numeric(
            processed_recognition_df['recognize_type'], errors='coerce'
        )
        processed_recognition_df = processed_recognition_df[
            processed_recognition_df['recognize_type'].isin([1, 2])
        ].copy()

        processed_recognition_df['device_type'] = processed_recognition_df['process'].apply(categorize_device)
        if 'area_type' in processed_recognition_df.columns:
            processed_recognition_df['area_name'] = processed_recognition_df['area_type'].apply(map_area_code)
        else:
            processed_recognition_df['area_name'] = '未知'

        if processed_recognition_df.empty:
            print("识别方式表中未找到 recognize_type 为 1 或 2 的记录")
    else:
        processed_recognition_df = pd.DataFrame(columns=[
            'apply_id', 'process', 'content', 'result', 'recognize_type',
            'pub_pic_url', 'area_type', 'create_time', 'llmNum', 'device_type', 'area_name'
        ])

    return count_df, detail_df, processed_recognition_df


def calculate_recognition_count_distribution(df, group_by='全体'):
    """计算识别次数分布"""
    groups = _get_groups(df, group_by)
    result = []
    
    for name, group_df in groups:
        counts = {
            1: len(group_df[group_df['num'] == 1]),
            2: len(group_df[group_df['num'] == 2]),
            3: len(group_df[group_df['num'] == 3]),
            '>3': len(group_df[group_df['num'] > 3]),
            '<=3': len(group_df[group_df['num'] <= 3])
        }
        total = len(group_df)
        
        result.append({
            '分组': name,
            '总设备数': total,
            '识别1次数量': counts[1],
            '识别1次占比(%)': _format_percentage(counts[1], total),
            '识别2次数量': counts[2],
            '识别2次占比(%)': _format_percentage(counts[2], total),
            '识别3次数量': counts[3],
            '识别3次占比(%)': _format_percentage(counts[3], total),
            '识别>3次数量': counts['>3'],
            '识别>3次占比(%)': _format_percentage(counts['>3'], total),
            '3次内识别数量': counts['<=3'],
            '3次内识别占比(%)': _format_percentage(counts['<=3'], total),
            '平均识别次数': round(group_df['num'].mean(), 2) if not group_df.empty else 0
        })
    
    return pd.DataFrame(result)


def calculate_average_time(detail_df, group_by='全体'):
    """计算平均识别耗时"""
    groups = _get_groups(detail_df, group_by)
    result = []
    
    time_field = get_time_field(detail_df)
    if not time_field:
        return pd.DataFrame()
    
    for name, group_df in groups:
        avg_time = round(group_df[time_field].mean() / 1000, 2) if not group_df.empty else 0
        
        row = {
            '分组': name,
            '平均识别耗时(秒)': avg_time
        }
        
        # 计算各模型的平均耗时
        for model in MODELS:
            model_df = group_df[group_df['model_name'] == model] if 'model_name' in group_df.columns else pd.DataFrame()
            model_avg_time = round(model_df[time_field].mean() / 1000, 2) if not model_df.empty else 0
            row[f'{model}平均耗时(秒)'] = model_avg_time
        
        result.append(row)
    
    return pd.DataFrame(result)


def calculate_recognition_modes(recognition_df, group_by='全体'):
    """计算识别方式统计数据"""
    if recognition_df is None or recognition_df.empty:
        return pd.DataFrame()

    groups = _get_groups(recognition_df, group_by)
    result = []

    for name, group_df in groups:
        total_recognitions = len(group_df)
        auto_count = len(group_df[group_df['recognize_type'] == 1])

        row = {
            '分组': name,
            '总提交次数': total_recognitions,
            '自动识别次数': auto_count,
            '自动识别占比': _format_percentage(auto_count, total_recognitions)
        }

        result.append(row)

    return pd.DataFrame(result)


def _get_groups(df, group_by):
    """获取分组数据"""
    if group_by == '全体':
        return [('全体', df)]
    elif group_by == 'device_type':
        # 按指定设备顺序分组
        grouped = df.groupby('device_type')
        ordered_groups = []
        
        # 先添加存在的设备类型，按指定顺序
        for device_type in DEVICE_DISPLAY_ORDER:
            if device_type in grouped.groups:
                ordered_groups.append((device_type, grouped.get_group(device_type)))
        
        # 添加未在列表中的设备类型（如"其他设备"等）
        for name, group in grouped:
            if str(name) not in DEVICE_DISPLAY_ORDER:
                ordered_groups.append((str(name), group))
                
        return ordered_groups
    elif group_by == 'area_name':
        return [(str(name), group) for name, group in df.groupby('area_name')]
    return [('全体', df)]


def _format_percentage(numerator, denominator):
    """格式化百分比"""
    if denominator == 0:
        return "0.00%"
    return f"{round((numerator / denominator) * 100, 2)}%"


def find_abnormal_records(count_df, detail_df):
    """查找异常记录：耗时>8秒或识别次数≥5的apply_id"""
    abnormal_records = []
    
    # 识别次数异常
    high_count = count_df[count_df['num'] >= 5]
    for _, row in high_count.iterrows():
        abnormal_records.append({
            'apply_id': row['apply_id'],
            '异常类型': '识别次数过多',
            '识别次数': row['num'],
            '耗时(秒)': None,
            '设备类别': row['device_type'],
            '地市': row['area_name'],
            'process_step_org': row['process_step_org']
        })
    
    # 识别耗时异常
    time_field = get_time_field(detail_df)
    if time_field:
        high_time = detail_df[detail_df[time_field] > 8000]
        for _, row in high_time.iterrows():
            abnormal_records.append({
                'apply_id': row['apply_id'],
                '异常类型': '识别耗时过长',
                '识别次数': None,
                '耗时(秒)': row[time_field] / 1000,
                '设备类别': row['device_type'],
                '地市': row.get('area_name', '未知'),
                'process_step_org': row['process_step_org']
            })
    
    return pd.DataFrame(abnormal_records)


def _append_recognition_statistics(device_stats_df, recognition_stats_by_device, recognition_stats_total):
    """将识别方式统计结果追加到设备识别统计表"""
    df = device_stats_df.copy()

    # 初始化列，确保无论是否有数据都存在
    df['总提交次数'] = 0
    df['自动识别次数'] = 0
    df['自动识别占比'] = "0.00%"

    if recognition_stats_by_device is not None and not recognition_stats_by_device.empty:
        stats_map = recognition_stats_by_device.set_index('分组')
        for idx, row in df.iterrows():
            group_name = row['分组']
            if group_name in stats_map.index:
                stats_row = stats_map.loc[group_name]
                df.at[idx, '总提交次数'] = stats_row['总提交次数']
                df.at[idx, '自动识别次数'] = stats_row['自动识别次数']
                df.at[idx, '自动识别占比'] = stats_row['自动识别占比']

    total_stats = None

    if recognition_stats_total is not None and not recognition_stats_total.empty:
        total_match = recognition_stats_total[recognition_stats_total['分组'] == '全体']
        if not total_match.empty:
            total_row = total_match.iloc[0]
            total_stats = {
                '总提交次数': total_row['总提交次数'],
                '自动识别次数': total_row['自动识别次数'],
                '自动识别占比': total_row['自动识别占比']
            }

    return df, total_stats


def generate_report(count_distribution_by_device, count_distribution_total, 
                    time_stats_by_device, time_stats_total, abnormal,
                    recognition_stats_by_device, recognition_stats_total,
                    output_path):
    """生成Excel报告"""
    # 合并设备识别次数分布和耗时统计
    merged_device_stats = count_distribution_by_device.copy()
    
    # 将耗时数据合并到次数分布表中
    if not time_stats_by_device.empty:
        # 创建耗时数据的映射字典
        time_dict = {}
        for _, row in time_stats_by_device.iterrows():
            device_name = row['分组']
            time_dict[device_name] = {
                '平均识别耗时(秒)': row['平均识别耗时(秒)']
            }
            
            # 添加各模型的耗时数据
            for model in MODELS:
                time_dict[device_name][f'{model}平均耗时(秒)'] = row.get(f'{model}平均耗时(秒)', 0)
        
        # 添加耗时数据到对应的设备行
        for idx, row in merged_device_stats.iterrows():
            device_name = row['分组']
            if device_name in time_dict:
                # 在平均识别次数字段后面添加耗时数据
                merged_device_stats.at[idx, '平均识别耗时(秒)'] = time_dict[device_name]['平均识别耗时(秒)']
                
                # 添加各模型的耗时数据
                for model in MODELS:
                    merged_device_stats.at[idx, f'{model}平均耗时(秒)'] = time_dict[device_name][f'{model}平均耗时(秒)']
            else:
                # 如果没有对应的耗时数据，填充0
                merged_device_stats.at[idx, '平均识别耗时(秒)'] = 0
                for model in MODELS:
                    merged_device_stats.at[idx, f'{model}平均耗时(秒)'] = 0
    
    # 添加自动识别统计数据
    merged_device_stats, recognition_totals = _append_recognition_statistics(
        merged_device_stats,
        recognition_stats_by_device,
        recognition_stats_total
    )

    # 将全体识别次数和耗时数据合并到设备识别统计表中
    if not count_distribution_total.empty and not time_stats_total.empty:
        count_total_row = count_distribution_total[count_distribution_total['分组'] == '全体']
        time_total_row = time_stats_total[time_stats_total['分组'] == '全体']

        if not count_total_row.empty and not time_total_row.empty:
            total_stats_row = {
                '分组': '总计',
                '总设备数': count_total_row.iloc[0]['总设备数'],
                '识别1次数量': count_total_row.iloc[0]['识别1次数量'],
                '识别1次占比(%)': count_total_row.iloc[0]['识别1次占比(%)'],
                '识别2次数量': count_total_row.iloc[0]['识别2次数量'],
                '识别2次占比(%)': count_total_row.iloc[0]['识别2次占比(%)'],
                '识别3次数量': count_total_row.iloc[0]['识别3次数量'],
                '识别3次占比(%)': count_total_row.iloc[0]['识别3次占比(%)'],
                '识别>3次数量': count_total_row.iloc[0]['识别>3次数量'],
                '识别>3次占比(%)': count_total_row.iloc[0]['识别>3次占比(%)'],
                '3次内识别数量': count_total_row.iloc[0]['3次内识别数量'],
                '3次内识别占比(%)': count_total_row.iloc[0]['3次内识别占比(%)'],
                '平均识别次数': count_total_row.iloc[0]['平均识别次数'],
                '平均识别耗时(秒)': time_total_row.iloc[0]['平均识别耗时(秒)'],
                '总提交次数': recognition_totals['总提交次数'] if recognition_totals else 0,
                '自动识别次数': recognition_totals['自动识别次数'] if recognition_totals else 0,
                '自动识别占比': recognition_totals['自动识别占比'] if recognition_totals else "0.00%"
            }

            for model in MODELS:
                total_stats_row[f'{model}平均耗时(秒)'] = time_total_row.iloc[0].get(f'{model}平均耗时(秒)', 0)

            merged_device_stats = pd.concat([merged_device_stats, pd.DataFrame([total_stats_row])], ignore_index=True)
    
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        # 合并后的设备识别统计（包含全体耗时数据）
        merged_device_stats.to_excel(writer, sheet_name='设备识别统计', index=False)
        
        # 异常数据统计 - 只显示异常数据
        if not abnormal.empty:
            abnormal.to_excel(writer, sheet_name='异常数据统计', index=False)
        else:
            # 如果没有异常数据，创建一个空表头
            pd.DataFrame(columns=['apply_id', '异常类型', '识别次数', '耗时(秒)', '设备类别', '地市', 'process_step_org']).to_excel(writer, sheet_name='异常数据统计', index=False)
    
    print(f"报告已生成: {output_path}")


def extract_date_from_filename(filename):
    """从文件名提取日期"""
    filename = os.path.basename(filename)
    
    # 匹配20250814格式
    match = re.search(r'(\d{8})串号\.xlsx$', filename)
    if match:
        return match.group(1)
    
    # 匹配8.14格式
    match = re.search(r'(\d{1,2}\.\d{1,2})串号', filename)
    if match:
        month, day = match.group(1).split('.')
        return f"2025{int(month):02d}{int(day):02d}"
    
    return datetime.now().strftime("%Y%m%d")


def main():
    """主函数"""
    try:
        args = parse_arguments()
        
        # 获取输入文件的目录作为输出目录
        input_dir = os.path.dirname(os.path.abspath(args.input))
        
        # 确保输出目录存在
        os.makedirs(input_dir, exist_ok=True)
        
        date_str = extract_date_from_filename(args.input)
        output_file = os.path.join(input_dir, f"识别统计日报_{date_str}.xlsx")
        
        # 数据处理流程
        count_df, detail_df, recognition_df = load_data(args.input)
        count_df, detail_df, recognition_df = preprocess_data(count_df, detail_df, recognition_df)
        
        # 计算统计数据
        stats = {
            'count_by_device': calculate_recognition_count_distribution(count_df, 'device_type'),
            'count_total': calculate_recognition_count_distribution(count_df, '全体'),
            'time_by_device': calculate_average_time(detail_df, 'device_type'),
            'time_total': calculate_average_time(detail_df, '全体'),
            'abnormal': find_abnormal_records(count_df, detail_df),
            'recognition_by_device': calculate_recognition_modes(recognition_df, 'device_type'),
            'recognition_total': calculate_recognition_modes(recognition_df, '全体')
        }
        
        # 生成报告
        generate_report(
            count_distribution_by_device=stats['count_by_device'],
            count_distribution_total=stats['count_total'],
            time_stats_by_device=stats['time_by_device'],
            time_stats_total=stats['time_total'],
            abnormal=stats['abnormal'],
            recognition_stats_by_device=stats['recognition_by_device'],
            recognition_stats_total=stats['recognition_total'],
            output_path=output_file
        )
        
        print("分析完成!")
        return 0
        
    except Exception as e:
        print(f"错误: {str(e)}")
        traceback.print_exc()
        return 1


if __name__ == "__main__":
    sys.exit(main())