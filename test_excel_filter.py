#!/usr/bin/env python
# coding=utf-8
"""
@author: xiaxu
@license: MIT
@file: test_excel_filter.py
@date: 2025/11/21 14:25
@desc: 
"""
import pandas as pd
import re

# 读取 Excel
df = pd.read_excel("几内亚英文法文.xlsx",sheet_name = '工具生成')  # 如果没有表头

# 判断是否包含中文的函数
def contains_chinese(text):
    if not isinstance(text, str):
        return False
    return bool(re.search(r'[\u4e00-\u9fff]', text))

# 过滤出含中文的行
df_chinese = df[df['英文'].apply(contains_chinese)]  #选择‘英文’列，判断是否包含中文，返回[true/false]，df[true/flase]丢弃false行，实现了过滤

print(df_chinese)
