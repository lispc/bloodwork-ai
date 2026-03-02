#!/usr/bin/env python3
"""
step2_extract.py - 数据提取模块：将 OCR 文本转换为结构化 CSV

主要函数:
    extract_from_ocr(ocr_text: str, output_path=None, debug=True) -> str
        从 OCR 文本提取检测指标，返回 CSV 格式字符串
"""

import os
import sys
import csv
import io
from typing import Optional
from dotenv import load_dotenv

# 加载 .env 文件
load_dotenv()

try:
    from openai import OpenAI
    OPENAI_AVAILABLE = True
except ImportError:
    OPENAI_AVAILABLE = False
    print("警告: openai 未安装，LLM 功能不可用")


# 默认提示词模板
DEFAULT_PROMPT_TEMPLATE = """下面内容是一个体检报告的 OCR 结果。你需要把这个半结构化数据，转化成一个 CSV 格式的表格。

要求：
1. 只有三列：检测指标名字、检测结果数字、检测结果单位
2. 检测指标名字只保留名字本身，不带星号等修饰符号
3. 去掉不需要的列和说明文字
4. CSV 不需要带表头
5. 如果某个值是"未见异常"或类似描述，值留空，单位写"正常"
6. 数值和单位要分开，例如 "4.52 10^9/L" 应该分成 "4.52" 和 "10^9/L"

OCR 内容:
{content}
"""


def _call_llm(prompt: str, debug: bool = True) -> str:
    """调用 Kimi LLM 进行提取"""
    if not OPENAI_AVAILABLE:
        raise ImportError("openai 未安装，无法调用 LLM")
    
    api_key = os.getenv("KIMI_KEY")
    if not api_key:
        raise ValueError("KIMI_KEY 未在 .env 文件中设置")
    
    client = OpenAI(
        api_key=api_key,
        base_url="https://api.moonshot.cn/v1",
    )
    
    if debug:
        print(f"  [LLM] 发送请求，prompt 长度: {len(prompt)}")
    
    completion = client.chat.completions.create(
        model="kimi-k2-turbo-preview",
        messages=[
            {"role": "system", "content": "你是 Kimi，由 Moonshot AI 提供的人工智能助手。你会为用户提供安全，有帮助，准确的回答。"},
            {"role": "user", "content": prompt}
        ],
        temperature=0.3,  # 低温度以获得更稳定的输出
    )
    
    result = completion.choices[0].message.content
    
    if debug:
        print(f"  [LLM] 收到响应，长度: {len(result)}")
    
    return result


def _clean_csv_response(response: str) -> str:
    """清理 LLM 返回的 CSV 内容"""
    lines = response.strip().split('\n')
    cleaned_lines = []
    
    for line in lines:
        line = line.strip()
        # 跳过空行和 markdown 代码块标记
        if not line or line.startswith('```'):
            continue
        # 确保是 CSV 格式（至少包含逗号）
        if ',' in line:
            cleaned_lines.append(line)
    
    return '\n'.join(cleaned_lines)


def extract_from_ocr(
    ocr_text: str,
    output_path: Optional[str] = None,
    prompt_template: Optional[str] = None,
    debug: bool = True
) -> str:
    """
    从 OCR 文本提取检测指标数据
    
    Args:
        ocr_text: OCR 识别后的文本内容
        output_path: 可选，CSV 输出文件路径
        prompt_template: 可选，自定义提示词模板
        debug: 是否输出调试信息
    
    Returns:
        CSV 格式字符串（三列：指标名、数值、单位）
    """
    print(f"[Step2] 开始提取结构化数据...")
    
    # 构建提示词
    template = prompt_template or DEFAULT_PROMPT_TEMPLATE
    prompt = template.format(content=ocr_text)
    
    if debug:
        print(f"[Step2] OCR 文本长度: {len(ocr_text)} 字符")
    
    # 调用 LLM
    response = _call_llm(prompt, debug)
    
    # 清理响应
    csv_content = _clean_csv_response(response)
    
    # 统计结果
    lines = [l for l in csv_content.split('\n') if l.strip()]
    print(f"[Step2] 提取完成，共 {len(lines)} 条记录")
    
    # 保存结果
    if output_path or debug:
        save_path = output_path or "step2_extracted.csv"
        with open(save_path, 'w', encoding='utf-8', newline='') as f:
            f.write(csv_content)
        print(f"[Step2] CSV 已保存: {save_path}")
    
    # debug 模式下保存原始 LLM 响应
    if debug:
        debug_path = "step2_debug_llm_response.txt"
        with open(debug_path, 'w', encoding='utf-8') as f:
            f.write(response)
        print(f"[Step2] LLM 原始响应已保存: {debug_path}")
    
    return csv_content


def extract_from_file(
    ocr_file_path: str,
    output_path: Optional[str] = None,
    debug: bool = True
) -> str:
    """
    从 OCR 文件提取检测指标数据
    
    Args:
        ocr_file_path: OCR 文本文件路径
        output_path: 可选，CSV 输出文件路径
        debug: 是否输出调试信息
    
    Returns:
        CSV 格式字符串
    """
    print(f"[Step2] 读取 OCR 文件: {ocr_file_path}")
    with open(ocr_file_path, 'r', encoding='utf-8') as f:
        ocr_text = f.read()
    
    return extract_from_ocr(ocr_text, output_path, debug=debug)


def main():
    """命令行入口"""
    import argparse
    
    parser = argparse.ArgumentParser(description='从 OCR 文本提取结构化数据')
    parser.add_argument('input', help='OCR 文本文件路径')
    parser.add_argument('-o', '--output', help='输出 CSV 文件路径')
    parser.add_argument('--no-debug', action='store_true', help='禁用调试输出')
    
    args = parser.parse_args()
    
    result = extract_from_file(
        ocr_file_path=args.input,
        output_path=args.output,
        debug=not args.no_debug
    )
    
    print("\n" + "="*60)
    print("提取结果预览 (前 10 行):")
    print("="*60)
    lines = result.split('\n')[:10]
    for line in lines:
        print(line)
    if len(result.split('\n')) > 10:
        print("...")


if __name__ == "__main__":
    main()
