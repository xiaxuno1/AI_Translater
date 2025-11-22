#!/usr/bin/env python
# coding=utf-8
"""
@author: xiaxu
@license: MIT
@file: translation_tool.py
@date: 2025/11/21 11:07
@desc: AI 翻译官
"""
import os
import json
import re

import pandas as pd
from typing import List, Dict, Optional
from openai import OpenAI

# 配置常量
EXCEL_FILE_PATH = "几内亚英文法文.xlsx"
OUTPUT_FILE_PATH = "translations_output.xlsx"
SHEET_NAME = "工具生成"
CHINESE_COLUMN = "中文"
ENGLISH_COLUMN = "英文"
FRENCH_COLUMN = "法文"
BATCH_SIZE = 100  # 每批翻译的数量，可根据LLM限制调整


class TranslationTool:
    """AI翻译工具类，支持中文到英文和法文的批量翻译"""

    def __init__(self, api_key: Optional[str] = None):
        """
        初始化翻译工具

        Args:
            api_key: Claude API密钥，如果为None则从环境变量读取
        """
        self.api_key = api_key if api_key is not None else os.getenv("DASHSCOPE_API_KEY")
        if not self.api_key:
            raise ValueError("API密钥未提供，请设置ANTHROPIC_API_KEY环境变量")
        self.client = OpenAI(
            # 若没有配置环境变量，请用百炼API Key将下行替换为：api_key="sk-xxx"
            api_key=self.api_key,
            base_url="https://dashscope.aliyuncs.com/compatible-mode/v1",
        )

    def read_excel(self, file_path: str) -> pd.DataFrame:
        """
        读取Excel文件

        Args:
            file_path: Excel文件路径

        Returns:
            DataFrame对象
        """
        try:
            df = pd.read_excel(file_path, sheet_name=SHEET_NAME)
            print(f"✓ 成功读取Excel文件: {file_path}")
            return df
        except FileNotFoundError:
            print(f"✗ 文件不存在: {file_path}")
            raise
        except Exception as e:
            print(f"✗ 读取Excel失败: {str(e)}")
            raise

    def filter_untranslated(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        过滤未翻译的内容

        Args:
            df: 输入DataFrame

        Returns:
            包含未翻译内容的DataFrame
        """
        # 检查必要的列是否存在
        if CHINESE_COLUMN not in df.columns:
            raise ValueError(f"Excel中缺少'{CHINESE_COLUMN}'列")

        # 创建英文和法文列（如果不存在）
        if ENGLISH_COLUMN not in df.columns:
            df[ENGLISH_COLUMN] = ""
        if FRENCH_COLUMN not in df.columns:
            df[FRENCH_COLUMN] = ""

        # 过滤出未翻译的行（英文或法文为空），中文可以用正则：[\u4e00-\u9fff]
        untranslated = df[df[ENGLISH_COLUMN].apply(lambda x: bool(re.search(r'[\u4e00-\u9fff]',x)) if isinstance(x,(str,bytes)) else False )]

        print(f"✓ 过滤完成: 共发现 {len(untranslated)} 条未翻译内容")
        return untranslated

    def build_prompt(self, items: List[str]) -> str:
        """
        构建翻译提示词

        Args:
            items: 待翻译的中文列表

        Returns:
            提示词字符串
        """
        items_text = "\n".join([f"{i + 1}. {item}" for i, item in enumerate(items)])

        prompt = f"""你是一名专业的技术翻译员，专门翻译铁路信号和电力系统相关的技术文档。

需要翻译以下中文内容为英文和法文。这些内容通常包含数字、下划线、特殊符号等。
翻译时需要：
1. 保留所有数字、符号和格式（如下划线、连字符等）
2. 准确翻译技术术语
3. 保持专业的语言风
4. 如果是缩写（如TIS），保留原样
5. 英文语法和法文语法正确，翻译的中文内容应该空格隔开
示例内容：中文     英文           法文
10#J1_DB-X1/X2_交流电压(监测)	10#J1_DB-X1/X2_AC voltage(Monitor)	10#J1_DB-X1/X2_Tension AC(Surveillance)


请按照以下JSON格式返回翻译结果，不要添加任何额外说明：

{{"results": [
  {{"chinese": "原始中文", "english": "英文翻译", "french": "法文翻译"}},
  ...
]}}

待翻译内容：
{items_text}

请直接返回JSON格式的翻译结果："""

        return prompt

    def _translate_single_batch(self, batch_items: List[str]) -> Dict[str, Dict[str, str]]:
        """
        翻译单个批次的内容

        Args:
            batch_items: 单个批次的中文列表

        Returns:
            包含翻译结果的字典
        """
        prompt = self.build_prompt(batch_items)

        try:
            completion = self.client.chat.completions.create(
                # 模型列表：https://help.aliyun.com/zh/model-studio/getting-started/models
                model="qwen-plus",
                messages=[
                    {"role": "system", "content": "你是一个铁路系统的信号和通信专业专家，现在正在翻译一些相关设备和术语"},
                    {"role": "user", "content": prompt}
                ]
            )

            response_text =completion.choices[0].message.content

            # 解析JSON响应
            result_dict = json.loads(response_text)

            # 转换为以中文为键的字典
            translations = {}
            for item in result_dict.get("results", []):
                chinese = item.get("chinese", "").strip()
                translations[chinese] = {
                    "english": item.get("english", "").strip(),
                    "french": item.get("french", "").strip()
                }

            return translations

        except json.JSONDecodeError:
            print(f"  ✗ 批次解析失败，返回内容不是有效JSON")
            raise
        except Exception as e:
            print(f"  ✗ API调用失败: {str(e)}")
            raise

    def translate_batch(self, chinese_items: List[str]) -> Dict[str, Dict[str, str]]:
        """
        分批翻译内容，支持大规模数据处理

        Args:
            chinese_items: 待翻译的中文列表

        Returns:
            包含翻译结果的字典
        """
        if not chinese_items:
            print("✗ 没有待翻译的内容")
            return {}

        total_items = len(chinese_items)
        all_translations = {}

        # 计算批次数量
        num_batches = (total_items + BATCH_SIZE - 1) // BATCH_SIZE

        print(f"→ 分批翻译开始，共 {total_items} 条，分为 {num_batches} 批，每批 {BATCH_SIZE} 条")

        # 逐批处理
        for batch_idx in range(num_batches):
            start_idx = batch_idx * BATCH_SIZE
            end_idx = min(start_idx + BATCH_SIZE, total_items)
            batch_items = chinese_items[start_idx:end_idx]

            batch_num = batch_idx + 1
            print(f"\n  [批次 {batch_num}/{num_batches}] 正在翻译第 {start_idx + 1}-{end_idx} 条")

            try:
                batch_translations = self._translate_single_batch(batch_items)
                all_translations.update(batch_translations)
                print(f"  ✓ 批次 {batch_num} 完成: 翻译 {len(batch_translations)} 条内容")

            except Exception as e:
                print(f"  ✗ 批次 {batch_num} 失败: {str(e)}")
                raise

        print(f"\n✓ 分批翻译完成: 共成功翻译 {len(all_translations)} 条内容")
        return all_translations

    def update_excel_with_translations(
            self,
            df: pd.DataFrame,
            untranslated: pd.DataFrame,
            translations: Dict[str, Dict[str, str]]
    ) -> pd.DataFrame:
        """
        将翻译结果更新到DataFrame

        Args:
            df: 原始DataFrame
            untranslated: 未翻译的数据
            translations: 翻译结果字典

        Returns:
            更新后的DataFrame
        """
        for idx, row in untranslated.iterrows():
            chinese_text = row[CHINESE_COLUMN].strip()

            if chinese_text in translations:
                translation = translations[chinese_text]
                df.at[idx, ENGLISH_COLUMN] = translation.get("english", "")
                df.at[idx, FRENCH_COLUMN] = translation.get("french", "")

        return df

    def save_excel(self, df: pd.DataFrame, output_path: str) -> None:
        """
        保存DataFrame到Excel文件

        Args:
            df: 待保存的DataFrame
            output_path: 输出文件路径
        """
        try:
            df.to_excel(output_path, sheet_name=SHEET_NAME, index=False)
            print(f"✓ 文件已保存: {output_path}")
        except Exception as e:
            print(f"✗ 保存文件失败: {str(e)}")
            raise

    def process(
            self,
            input_path: str = EXCEL_FILE_PATH,
            output_path: str = OUTPUT_FILE_PATH
    ) -> None:
        """
        执行完整的翻译流程

        Args:
            input_path: 输入Excel文件路径
            output_path: 输出Excel文件路径
        """
        print("=" * 60)
        print("开始执行翻译任务")
        print("=" * 60)

        # 步骤1：读取Excel
        df = self.read_excel(input_path)
        print(f"  总行数: {len(df)}")

        # 步骤2：过滤未翻译内容
        untranslated = self.filter_untranslated(df)
        print(untranslated,type(untranslated))

        if len(untranslated) == 0:
            print("✓ 所有内容已翻译，无需处理")
            return

        # 步骤3：提取中文内容
        chinese_items = untranslated[CHINESE_COLUMN].tolist()

        # 步骤4：调用API批量翻译
        translations = self.translate_batch(chinese_items)

        # 步骤5：更新DataFrame
        df = self.update_excel_with_translations(df, untranslated, translations)

        # 步骤6：保存结果
        self.save_excel(df, output_path)

        print("=" * 60)
        print("翻译任务完成！")
        print("=" * 60)


def main():
    """主函数"""
    try:
        # 初始化翻译工具
        translator = TranslationTool()

        # 执行翻译流程
        translator.process()

    except KeyboardInterrupt:
        print("\n✗ 用户中断操作")
    except Exception as e:
        print(f"\n✗ 发生错误: {str(e)}")
        raise


if __name__ == "__main__":
    main()