#!/usr/bin/env python3
"""
step5_diagnose.py - 诊断报告生成模块：分析超标指标并生成诊断建议

主要函数:
    generate_diagnosis(excel_path: str, output_path=None, dry_run=False, debug=True) -> str
        读取 Excel 数据，生成诊断报告
"""

import os
import sys
import argparse
from typing import Optional, Dict, List
from dotenv import load_dotenv

load_dotenv()

try:
    from openpyxl import load_workbook
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False
    print("警告: openpyxl 未安装")

try:
    from openai import OpenAI
    OPENAI_AVAILABLE = True
except ImportError:
    OPENAI_AVAILABLE = False
    print("警告: openai 未安装，LLM 功能不可用")


# 默认提示词模板
DEFAULT_PROMPT_TEMPLATE = """你是一位专业的健康管理顾问和临床医生。请根据以下体检报告中**超出正常参考范围**的指标，为用户提供详细的分析和建议。

## 超标指标数据

{data_table}

---

## 任务要求

请按照以下结构输出诊断报告：

### 1. 各分类状态描述
对每个 category，分析该类别下超标指标的含义，用通俗易懂的语言描述当前身体状态（2-3句话）。

格式示例：
**[分类名称]**：该分类下的指标... 表明...

### 2. 整体状态描述
综合所有超标指标，给出整体健康状态的评估（3-5句话）。

### 3. 各分类行为建议
针对每个 category，给出具体、可执行的健康改善建议（3-5条）。

格式示例：
**[分类名称]**：
1. ...
2. ...

### 4. 整体行为建议
给出综合性的生活方式调整建议，按优先级排序（5-8条）。

---

## 输出格式要求

请使用 Markdown 格式输出，结构清晰，语言专业但易懂。不要使用医学术语缩写，必要时解释专业词汇。
"""


def _is_out_of_range(value, range_min, range_max) -> bool:
    """判断数值是否超出参考范围"""
    try:
        val = float(value) if value is not None else None
        rmin = float(range_min) if range_min not in (None, '') else None
        rmax = float(range_max) if range_max not in (None, '') else None
        
        if val is None:
            return False
        if rmin is not None and rmax is None:
            return val < rmin
        if rmin is None and rmax is not None:
            return val > rmax
        if rmin is not None and rmax is not None:
            return val < rmin or val > rmax
        return False
    except (ValueError, TypeError):
        return False


def _load_out_of_range_data(excel_path: str) -> Dict[str, List[Dict]]:
    """读取 Excel，提取超标数据，按 category 分组"""
    if not OPENPYXL_AVAILABLE:
        raise ImportError("openpyxl 未安装")
    
    wb = load_workbook(excel_path)
    ws = wb.active
    
    headers = [cell.value for cell in ws[1]]
    col_idx = {h: i for i, h in enumerate(headers)}
    
    out_of_range_by_category = {}
    
    for row in ws.iter_rows(min_row=2, values_only=True):
        normed_value = row[col_idx.get('normed_value')]
        range_min = row[col_idx.get('rangeMin')]
        range_max = row[col_idx.get('rangeMax')]
        
        if not _is_out_of_range(normed_value, range_min, range_max):
            continue
        
        row_data = {
            'cn_name': row[col_idx.get('cn_name')],
            'en_name': row[col_idx.get('en_name')],
            'normed_value': normed_value,
            'units': row[col_idx.get('units')],
            'rangeMin': range_min,
            'rangeMax': range_max,
            'category': row[col_idx.get('category')] or '未分类',
        }
        
        category = row_data['category']
        if category not in out_of_range_by_category:
            out_of_range_by_category[category] = []
        out_of_range_by_category[category].append(row_data)
    
    return out_of_range_by_category


def _build_data_table(out_of_range_data: Dict[str, List[Dict]]) -> str:
    """构建 markdown 格式的数据表格"""
    sections = []
    
    for category, items in sorted(out_of_range_data.items()):
        section = f"\n### {category}\n\n"
        section += "| 中文名 | 英文名 | 检测值 | 参考范围 | 单位 |\n"
        section += "|--------|--------|--------|----------|------|\n"
        
        for item in items:
            range_str = f"{item['rangeMin']} - {item['rangeMax']}"
            section += f"| {item['cn_name']} | {item['en_name']} | {item['normed_value']} | {range_str} | {item['units']} |\n"
        
        sections.append(section)
    
    return "\n".join(sections)


def _call_llm(prompt: str, debug: bool = True) -> str:
    """调用 Kimi LLM 生成诊断报告"""
    if not OPENAI_AVAILABLE:
        raise ImportError("openai 未安装")
    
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
            {"role": "system", "content": "你是 Kimi，由 Moonshot AI 提供的人工智能助手。"},
            {"role": "user", "content": prompt}
        ],
        temperature=0.7,
    )
    
    result = completion.choices[0].message.content
    
    if debug:
        print(f"  [LLM] 收到响应，长度: {len(result)}")
    
    return result


def generate_diagnosis(
    excel_path: str,
    output_path: Optional[str] = None,
    prompt_template: Optional[str] = None,
    dry_run: bool = False,
    debug: bool = True
) -> str:
    """
    生成诊断报告
    
    Args:
        excel_path: 输入 Excel 文件路径
        output_path: 可选，输出报告文件路径
        prompt_template: 可选，自定义提示词模板
        dry_run: 如果为 True，只返回 prompt 不调用 LLM
        debug: 是否输出调试信息
    
    Returns:
        诊断报告内容
    """
    print(f"[Step5] 开始生成诊断报告...")
    
    # 1. 读取超标数据
    print(f"[Step5] 读取 Excel: {excel_path}")
    out_of_range_data = _load_out_of_range_data(excel_path)
    
    if not out_of_range_data:
        print("[Step5] 没有发现超标数据！")
        return "体检指标均在正常范围内，无需特殊建议。"
    
    total_items = sum(len(v) for v in out_of_range_data.values())
    print(f"[Step5] 发现 {total_items} 项超标指标，分布在 {len(out_of_range_data)} 个分类中")
    
    # 2. 构建数据表格
    data_table = _build_data_table(out_of_range_data)
    
    # 3. 构建 prompt
    template = prompt_template or DEFAULT_PROMPT_TEMPLATE
    prompt = template.format(data_table=data_table)
    
    if debug:
        print(f"[Step5] Prompt 长度: {len(prompt)}")
    
    # 4. dry_run 模式
    if dry_run:
        print("[Step5] DRY RUN 模式，跳过 LLM 调用")
        if output_path or debug:
            save_path = output_path or "step5_prompt.md"
            with open(save_path, 'w', encoding='utf-8') as f:
                f.write(prompt)
            print(f"[Step5] Prompt 已保存: {save_path}")
        return prompt
    
    # 5. 调用 LLM
    print(f"[Step5] 调用 LLM 生成诊断...")
    report = _call_llm(prompt, debug)
    
    # 6. 保存报告
    if output_path or debug:
        save_path = output_path or "step5_diagnosis_report.md"
        with open(save_path, 'w', encoding='utf-8') as f:
            f.write(report)
        print(f"[Step5] 诊断报告已保存: {save_path}")
    
    return report


def main():
    """命令行入口"""
    parser = argparse.ArgumentParser(description='生成诊断报告')
    parser.add_argument('input', nargs='?', default='step4_converted.xlsx', help='输入 Excel 文件路径')
    parser.add_argument('-o', '--output', help='输出报告文件路径')
    parser.add_argument('--dry-run', action='store_true', help='只生成 prompt，不调用 LLM')
    parser.add_argument('--no-debug', action='store_true', help='禁用调试输出')
    
    args = parser.parse_args()
    
    report = generate_diagnosis(
        excel_path=args.input,
        output_path=args.output,
        dry_run=args.dry_run,
        debug=not args.no_debug
    )
    
    if not args.dry_run:
        print("\n" + "="*60)
        print("诊断报告")
        print("="*60)
        print(report[:2000] + "..." if len(report) > 2000 else report)
    else:
        print("\n" + "="*60)
        print("Prompt 预览 (前 1000 字符):")
        print("="*60)
        print(report[:1000] + "..." if len(report) > 1000 else report)


if __name__ == "__main__":
    main()
