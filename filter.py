#!/usr/bin/env python
# coding=utf-8
"""
@author: xiaxu
@license: MIT
@file: filter.py
@date: 2025/11/21 16:21
@desc: 
"""
import pandas as pd
import re
from pathlib import Path


def extract_chinese(text):
    """提取文本中的中文部分"""
    if not isinstance(text, str):
        return ""
    # 使用正则表达式提取中文字符
    chinese = re.findall(r'[\u4e00-\u9fff]+', text)
    return ' '.join(chinese)


def has_chinese(text):
    """检查文本是否包含中文"""
    if not isinstance(text, str):
        return False
    return bool(re.search(r'[\u4e00-\u9fff]', text))


def process_excel_column(input_file, output_file, sheet_name, column_name):
    """
    处理Excel文件的指定列：
    1. 读取指定sheet的指定列
    2. 找出含有中文的单元格
    3. 提取中文部分
    4. 去重
    5. 保存到新文件
    """
    try:
        # 读取指定sheet的指定列
        df = pd.read_excel(input_file, sheet_name=sheet_name)
        print(f"✓ 成功读取Excel文件")
        print(f"  Sheet: {sheet_name}")
        print(f"  总行数: {len(df)}")

        # 检查列是否存在
        if column_name not in df.columns:
            print(f"❌ 错误：列 '{column_name}' 不存在")
            print(f"   可用的列: {list(df.columns)}")
            return None

        # 获取指定列的数据，转换为字符串，转为list
        column_data = df[column_name].astype(str).tolist()
        print(f"✓ 已读取列 '{column_name}'，共{len(column_data)}条数据")

        # 找出包含中文的单元格
        chinese_rows = []
        for idx, cell_value in enumerate(column_data, 1):
            if has_chinese(cell_value):
                chinese_rows.append((idx, cell_value))

        print(f"✓ 找到{len(chinese_rows)}行包含中文的数据")

        # 提取中文内容和原文
        chinese_content = []
        original_content = []
        for row_idx, text in chinese_rows:
            chinese_text = extract_chinese(text)
            if chinese_text:
                chinese_content.append(chinese_text)
                original_content.append(text)

        print(f"✓ 提取出{len(chinese_content)}条中文内容")

        # 去重（保持顺序）
        unique_content = []
        unique_original = []
        seen = set() #集合内元素唯一
        for text, original in zip(chinese_content, original_content):
            if text not in seen:
                unique_content.append(text)
                unique_original.append(original)
                seen.add(text)

        print(f"✓ 去重后剩余{len(unique_content)}条唯一数据")

        # 创建新的DataFrame并保存
        result_df = pd.DataFrame({
            '提取的中文': unique_content,
            '原文参考': unique_original
        })

        result_df.to_excel(output_file, index=False, engine='openpyxl')
        print(f"✓ 结果已保存到：{output_file}")

        # 打印结果
        print("\n=== 处理结果 ===")
        for i, (content, original) in enumerate(zip(unique_content, unique_original), 1):
            print(f"{i}. 中文: {content}")
            print(f"   原文: {original}\n")

        return result_df

    except FileNotFoundError:
        print(f"❌ 错误：找不到文件 {input_file}")
    except ValueError as e:
        print(f"❌ 错误：Sheet '{sheet_name}' 不存在")
        print(f"   请检查sheet名称是否正确")
    except Exception as e:
        print(f"❌ 错误：{str(e)}")


# 使用示例
if __name__ == "__main__":
    # 修改这里的配置
    input_file = "几内亚英文法文.xlsx"  # 输入Excel文件路径
    output_file = "未翻译统计汇总.xlsx"  # 输出Excel文件路径
    sheet_name = "汇总"  # 指定的sheet名称
    column_name = "英文"  # 指定的列名

    process_excel_column(input_file, output_file, sheet_name, column_name)