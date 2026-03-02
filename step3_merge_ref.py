#!/usr/bin/env python3
"""
step3_merge_ref.py - 参考数据合并模块：将检测结果与 biomarker 参考数据合并

主要函数:
    merge_with_reference(csv_data: str, output_path=None, debug=True) -> str
        合并 CSV 数据与参考数据，返回合并后的 CSV 字符串
"""

import os
import sys
import csv
import json
import io
from pathlib import Path
from typing import Optional, Dict, List


# 默认文件路径
DEFAULT_MAPPING_PATH = 'mapping.list'
DEFAULT_TEMPLATE_PATH = 'functional_health_biomarkers.json'


def load_mapping(mapping_path: str) -> Dict[str, str]:
    """
    加载中文名到英文名的映射
    
    Args:
        mapping_path: 映射文件路径
    
    Returns:
        字典：中文名 -> 英文名（NA 表示无对应英文名）
    """
    mapping = {}
    with open(mapping_path, 'r', encoding='utf-8') as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            parts = line.split(',', 1)
            if len(parts) == 2:
                cn_name, en_name = parts
                mapping[cn_name.strip()] = en_name.strip()
    return mapping


def load_biomarker_template(json_path: str) -> Dict[str, Dict]:
    """
    加载 biomarker 参考数据模板
    
    Args:
        json_path: JSON 文件路径
    
    Returns:
        字典：英文名 -> {units, rangeMin, rangeMax, category}
    """
    with open(json_path, 'r', encoding='utf-8') as f:
        data = json.load(f)
    
    template = {}
    for item in data.get('activeBiomarkerResults', []):
        name = item.get('name', '')
        if name:
            # 获取 categoryName
            categories = item.get('categories', [])
            category = categories[0].get('categoryName', '') if categories else ''
            
            template[name] = {
                'units': item.get('units', ''),
                'rangeMin': item.get('rangeMin', ''),
                'rangeMax': item.get('rangeMax', ''),
                'category': category
            }
    return template


def merge_data(
    csv_data: str,
    mapping: Dict[str, str],
    template: Dict[str, Dict],
    debug: bool = True
) -> List[Dict]:
    """
    合并 CSV 数据与参考数据
    
    Args:
        csv_data: CSV 格式字符串（三列：中文名、数值、单位）
        mapping: 中文名到英文名的映射
        template: biomarker 参考数据模板
        debug: 是否输出调试信息
    
    Returns:
        合并后的数据列表，每个元素是一个字典
    """
    rows = []
    reader = csv.reader(io.StringIO(csv_data))
    
    matched_count = 0
    unmatched_items = []
    
    for row in reader:
        if len(row) < 2:
            continue
        
        cn_name = row[0].strip()
        value = row[1] if len(row) > 1 else ''
        unit = row[2] if len(row) > 2 else ''
        
        # 获取英文名
        en_name = mapping.get(cn_name, '')
        
        # 如果英文名是 NA 或不存在，参考数据为空
        if not en_name or en_name == 'NA':
            template_units = ''
            range_min = ''
            range_max = ''
            category = ''
            if en_name == 'NA':
                unmatched_items.append(cn_name)
        else:
            # 从模板中查找
            tmpl = template.get(en_name, {})
            template_units = tmpl.get('units', '')
            range_min = tmpl.get('rangeMin', '')
            range_max = tmpl.get('rangeMax', '')
            category = tmpl.get('category', '')
            matched_count += 1
        
        rows.append({
            'cn_name': cn_name,
            'value': value,
            'unit': unit,
            'en_name': en_name if en_name != 'NA' else '',
            'units': template_units,
            'rangeMin': range_min,
            'rangeMax': range_max,
            'category': category
        })
    
    if debug:
        print(f"[Step3] 匹配成功: {matched_count}/{len(rows)}")
        if unmatched_items:
            print(f"[Step3] 未匹配项目: {', '.join(unmatched_items[:5])}" + 
                  ("..." if len(unmatched_items) > 5 else ""))
    
    return rows


def merge_with_reference(
    csv_data: str,
    output_path: Optional[str] = None,
    mapping_path: str = DEFAULT_MAPPING_PATH,
    template_path: str = DEFAULT_TEMPLATE_PATH,
    debug: bool = True
) -> str:
    """
    合并 CSV 数据与参考数据
    
    Args:
        csv_data: CSV 格式字符串（三列：中文名、数值、单位）
        output_path: 可选，输出 CSV 文件路径
        mapping_path: 中文名到英文名的映射文件路径
        template_path: biomarker 参考数据 JSON 文件路径
        debug: 是否输出调试信息
    
    Returns:
        合并后的 CSV 格式字符串
    """
    print(f"[Step3] 开始合并参考数据...")
    
    # 加载数据
    if debug:
        print(f"[Step3] 加载映射文件: {mapping_path}")
    mapping = load_mapping(mapping_path)
    
    if debug:
        print(f"[Step3] 加载参考数据: {template_path}")
    template = load_biomarker_template(template_path)
    
    print(f"[Step3] 映射表: {len(mapping)} 条，参考数据: {len(template)} 条")
    
    # 合并数据
    merged_rows = merge_data(csv_data, mapping, template, debug)
    
    # 生成 CSV
    output = io.StringIO()
    fieldnames = ['cn_name', 'value', 'unit', 'en_name', 'units', 'rangeMin', 'rangeMax', 'category']
    writer = csv.DictWriter(output, fieldnames=fieldnames)
    writer.writeheader()
    writer.writerows(merged_rows)
    
    csv_content = output.getvalue()
    
    print(f"[Step3] 合并完成，共 {len(merged_rows)} 条记录")
    
    # 保存结果
    if output_path or debug:
        save_path = output_path or "step3_merged.csv"
        with open(save_path, 'w', encoding='utf-8', newline='') as f:
            f.write(csv_content)
        print(f"[Step3] 结果已保存: {save_path}")
    
    return csv_content


def merge_from_file(
    csv_file_path: str,
    output_path: Optional[str] = None,
    mapping_path: str = DEFAULT_MAPPING_PATH,
    template_path: str = DEFAULT_TEMPLATE_PATH,
    debug: bool = True
) -> str:
    """
    从 CSV 文件合并参考数据
    
    Args:
        csv_file_path: 输入 CSV 文件路径
        output_path: 可选，输出 CSV 文件路径
        mapping_path: 中文名到英文名的映射文件路径
        template_path: biomarker 参考数据 JSON 文件路径
        debug: 是否输出调试信息
    
    Returns:
        合并后的 CSV 格式字符串
    """
    print(f"[Step3] 读取 CSV 文件: {csv_file_path}")
    with open(csv_file_path, 'r', encoding='utf-8') as f:
        csv_data = f.read()
    
    return merge_with_reference(
        csv_data=csv_data,
        output_path=output_path,
        mapping_path=mapping_path,
        template_path=template_path,
        debug=debug
    )


def main():
    """命令行入口"""
    import argparse
    
    parser = argparse.ArgumentParser(description='合并检测结果与参考数据')
    parser.add_argument('input', help='输入 CSV 文件路径')
    parser.add_argument('-o', '--output', help='输出 CSV 文件路径')
    parser.add_argument('-m', '--mapping', default=DEFAULT_MAPPING_PATH, help='映射文件路径')
    parser.add_argument('-t', '--template', default=DEFAULT_TEMPLATE_PATH, help='参考数据 JSON 路径')
    parser.add_argument('--no-debug', action='store_true', help='禁用调试输出')
    
    args = parser.parse_args()
    
    result = merge_from_file(
        csv_file_path=args.input,
        output_path=args.output,
        mapping_path=args.mapping,
        template_path=args.template,
        debug=not args.no_debug
    )
    
    print("\n" + "="*60)
    print("合并结果预览 (前 10 行):")
    print("="*60)
    lines = result.split('\n')[:11]
    for line in lines:
        print(line)


if __name__ == "__main__":
    main()
