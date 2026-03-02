#!/usr/bin/env python3
"""
step4_convert_unit.py - 单位转换模块：将检测值转换为标准单位

主要函数:
    convert_units(csv_data: str, output_path=None, debug=True) -> str
        转换单位并生成 Excel 文件，返回输出文件路径
"""

import os
import sys
import csv
import io
import re
from pathlib import Path
from typing import Optional, Dict, Tuple, List

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False
    print("警告: openpyxl 未安装，Excel 输出不可用")


# ==================== 分子量表（g/mol）====================
MOLECULAR_WEIGHTS = {
    'Creatinine': 113.12,
    'Uric Acid': 168.11,
    'Blood Urea Nitrogen (BUN)': 28.02,
    'Glucose': 180.16,
    'Total Cholesterol': 386.65,
    'Triglycerides': 885.43,
    'Calcium': 40.08,
    'Phosphorus': 30.97,
    'Homocysteine': 135.18,
    'Total Bilirubin': 584.66,
    'HDL-Cholesterol': 386.65,
    'LDL-Cholesterol': 386.65,
    'LDL Small': 386.65,
    'Cystatin C': 13315,
    'Albumin': 66400,
    'Globulin': 150000,
    'Total Protein': 70000,
}

# SI 单位前缀
SI_PREFIXES = {
    'p': 1e-12, 'n': 1e-9, 'u': 1e-6, 'μ': 1e-6, 'm': 1e-3,
    'c': 1e-2, 'd': 1e-1, 'h': 1e2, 'k': 1e3, 'M': 1e6,
    'G': 1e9, 'T': 1e12,
}

# 体积单位（统一到 L）
VOLUME_UNITS = {
    'l': 1.0, 'L': 1.0, 'ml': 1e-3, 'mL': 1e-3, 'ul': 1e-6,
    'uL': 1e-6, 'μl': 1e-6, 'μL': 1e-6, 'dl': 1e-1, 'dL': 1e-1,
}

# 质量单位（统一到 g）
MASS_UNITS = {
    'g': 1.0, 'mg': 1e-3, 'ug': 1e-6, 'μg': 1e-6,
    'ng': 1e-9, 'pg': 1e-12, 'kg': 1e3,
}

# 物质的量单位（统一到 mol）
MOLE_UNITS = {
    'mol': 1.0, 'mmol': 1e-3, 'umol': 1e-6, 'μmol': 1e-6, 'nmol': 1e-9, 'pmol': 1e-12,
}


def parse_prefix_and_base(unit_str: str) -> Tuple[float, str, str]:
    """
    解析单位字符串，返回 (前缀系数, 基础单位, 单位类型)
    """
    unit_str = unit_str.strip()
    
    if unit_str == '%':
        return (1.0, '%', 'percent')
    
    # 处理 (calc) 后缀
    unit_str = re.sub(r'\s*\(calc\)\s*', '', unit_str, flags=re.IGNORECASE)
    
    # 分割分子和分母
    if '/' in unit_str:
        parts = unit_str.split('/', 1)
        numerator = parts[0].strip()
        denominator = parts[1].strip()
    else:
        numerator = unit_str.strip()
        denominator = None
    
    # 解析分子
    num_coeff = 1.0
    num_base = numerator
    
    # 检查是否以 *10^ 开头
    if numerator.startswith('*'):
        sci_match = re.match(r'\*?(10\^[\-\d]+)', numerator)
        if sci_match:
            import math
            sci_str = sci_match.group(1)
            exp = int(sci_str.split('^')[1])
            num_coeff = 10 ** exp
            num_base = numerator[len(sci_match.group(0)):].strip()
    
    # 检查文本前缀（如 Thousand, Million）
    TEXT_PREFIXES = {
        'thousand': 1e3, 'million': 1e6, 'billion': 1e9,
    }
    if num_base:
        words = num_base.split()
        if words:
            first_word = words[0].lower()
            if first_word in TEXT_PREFIXES:
                num_coeff *= TEXT_PREFIXES[first_word]
                num_base = ' '.join(words[1:]) if len(words) > 1 else ''
    
    # 确定基础单位和类型
    if not num_base or num_base.lower() in ['cells', 'cell']:
        num_base = 'cells'
        unit_type = 'count'
    elif num_base in MASS_UNITS:
        num_coeff *= MASS_UNITS[num_base]
        num_base = 'g'
        unit_type = 'mass'
    elif num_base in MOLE_UNITS:
        num_coeff *= MOLE_UNITS[num_base]
        num_base = 'mol'
        unit_type = 'mole'
    elif num_base in ['fL', 'fl']:
        num_coeff *= 1e-15
        num_base = 'L'
        unit_type = 'volume'
    else:
        # 检查 SI 前缀
        if len(num_base) >= 2:
            prefix = num_base[0]
            base = num_base[1:]
            if prefix in SI_PREFIXES:
                if base == 'g':
                    num_coeff *= SI_PREFIXES[prefix]
                    num_base = 'g'
                    unit_type = 'mass'
                elif base == 'mol':
                    num_coeff *= SI_PREFIXES[prefix]
                    num_base = 'mol'
                    unit_type = 'mole'
                elif base in ['l', 'L']:
                    num_coeff *= SI_PREFIXES[prefix]
                    num_base = 'L'
                    unit_type = 'volume'
                else:
                    unit_type = 'unknown'
            else:
                unit_type = 'unknown'
        else:
            unit_type = 'unknown'
    
    # 解析分母
    if denominator:
        denom_coeff = 1.0
        denom_base = denominator
        
        if denominator in VOLUME_UNITS:
            denom_coeff = VOLUME_UNITS[denominator]
            denom_base = 'L'
        elif len(denominator) >= 2:
            prefix = denominator[0]
            base = denominator[1:]
            if prefix in SI_PREFIXES and base in ['l', 'L']:
                denom_coeff = SI_PREFIXES[prefix]
                denom_base = 'L'
        
        final_coeff = num_coeff / denom_coeff
        final_base = f"{num_base}/{denom_base}"
        
        if unit_type == 'count':
            final_type = 'count_conc'
        elif unit_type == 'mass':
            final_type = 'mass_conc'
        elif unit_type == 'mole':
            final_type = 'molar'
        else:
            final_type = 'unknown'
        
        return (final_coeff, final_base, final_type)
    else:
        return (num_coeff, num_base, unit_type)


def get_molecular_weight(en_name: str, cn_name: str) -> Optional[float]:
    """获取分子量"""
    if en_name in MOLECULAR_WEIGHTS:
        return MOLECULAR_WEIGHTS[en_name]
    
    for key, weight in MOLECULAR_WEIGHTS.items():
        if key.lower() in en_name.lower() or en_name.lower() in key.lower():
            return weight
    
    cn_to_en = {
        '肌酐': 'Creatinine', '尿酸': 'Uric Acid', '尿素': 'Blood Urea Nitrogen (BUN)',
        '葡萄糖': 'Glucose', '总胆固醇': 'Total Cholesterol', '甘油三酯': 'Triglycerides',
        '总钙': 'Calcium', '无机磷': 'Phosphorus', '同型半胱氨酸': 'Homocysteine',
        '总胆红素': 'Total Bilirubin', '高密度脂蛋白': 'HDL-Cholesterol',
        '低密度脂蛋白': 'LDL-Cholesterol', '小而密低密度脂蛋白': 'LDL Small',
        '胱抑素': 'Cystatin C', '白蛋白': 'Albumin', '球蛋白': 'Globulin',
        '总蛋白': 'Total Protein',
    }
    
    if cn_name in cn_to_en:
        return MOLECULAR_WEIGHTS.get(cn_to_en[cn_name])
    
    return None


def calculate_conversion_coeff(
    unit_from: str, unit_to: str, en_name: str, cn_name: str
) -> Tuple[Optional[float], Optional[str]]:
    """
    计算从 unit_from 到 unit_to 的转换系数
    返回 (coeff, note)
    """
    unit_from = unit_from.strip() if unit_from else ''
    unit_to = unit_to.strip() if unit_to else ''
    
    if unit_from == unit_to:
        return (1.0, None)
    
    if not unit_from or not unit_to:
        return (None, None)
    
    # 特殊处理：小而密低密度脂蛋白
    if '小而密' in cn_name or 'LDL Small' in en_name:
        if 'mmol' in unit_from.lower() and 'nmol' in unit_to.lower():
            return (800, "估算: sdLDL-C->sdLDL-P, 经验系数800")
    
    coeff_from, base_from, type_from = parse_prefix_and_base(unit_from)
    coeff_to, base_to, type_to = parse_prefix_and_base(unit_to)
    
    if base_from == base_to:
        return (coeff_from / coeff_to, None)
    
    if type_from == 'percent' and type_to == 'percent':
        return (1.0, None)
    
    # 质量浓度和摩尔浓度之间的转换
    if (type_from == 'mass_conc' and type_to == 'molar') or \
       (type_from == 'molar' and type_to == 'mass_conc'):
        mw = get_molecular_weight(en_name, cn_name)
        if mw is None:
            return (None, None)
        
        if type_from == 'molar' and type_to == 'mass_conc':
            return (coeff_from / coeff_to * mw, None)
        else:
            return (coeff_from / coeff_to / mw, None)
    
    if type_from == 'count_conc' and type_to == 'count_conc':
        return (coeff_from / coeff_to, None)
    
    return (None, None)


def _is_out_of_range(value: float, range_min: str, range_max: str) -> Tuple[bool, Optional[str]]:
    """判断数值是否超出参考范围"""
    try:
        min_val = float(range_min) if range_min and range_min not in ['', '-Infinity', '-inf'] else float('-inf')
        max_val = float(range_max) if range_max and range_max not in ['', 'Infinity', 'inf'] else float('inf')
        
        if value < min_val:
            return (False, f"低于参考范围 ({range_min} - {range_max})")
        elif value > max_val:
            return (False, f"高于参考范围 ({range_min} - {range_max})")
        return (True, None)
    except (ValueError, TypeError):
        return (True, None)


def convert_units(
    csv_data: str,
    output_path: Optional[str] = None,
    debug: bool = True
) -> str:
    """
    转换单位并生成 Excel 文件
    
    Args:
        csv_data: 输入 CSV 数据字符串
        output_path: 可选，输出 Excel 文件路径
        debug: 是否输出调试信息
    
    Returns:
        输出文件路径
    """
    if not OPENPYXL_AVAILABLE:
        raise ImportError("openpyxl 未安装，无法生成 Excel")
    
    print(f"[Step4] 开始单位转换...")
    
    reader = csv.DictReader(io.StringIO(csv_data))
    rows = list(reader)
    
    output_rows = []
    out_of_range_count = 0
    
    for row in rows:
        cn_name = row.get('cn_name', '').strip()
        value_str = row.get('value', '').strip()
        unit = row.get('unit', '').strip()
        en_name = row.get('en_name', '').strip()
        units = row.get('units', '').strip()
        range_min = row.get('rangeMin', '').strip()
        range_max = row.get('rangeMax', '').strip()
        category = row.get('category', '').strip()
        
        # 转换数值
        try:
            value = float(value_str) if value_str else None
        except ValueError:
            value = None
        
        # 计算转换系数
        coeff = None
        conv_note = None
        if value is not None and unit and units:
            result = calculate_conversion_coeff(unit, units, en_name, cn_name)
            if result:
                coeff, conv_note = result
        
        # 计算转换后的值
        if value is not None and coeff is not None:
            normed_value = value * coeff
        else:
            normed_value = None
        
        # 检查是否在参考范围内
        in_range = True
        if normed_value is not None and (range_min or range_max):
            in_range, _ = _is_out_of_range(normed_value, range_min, range_max)
            if not in_range:
                out_of_range_count += 1
        
        output_rows.append({
            'cn_name': cn_name,
            'value': value_str,
            'unit': unit,
            'en_name': en_name,
            'units': units,
            'rangeMin': range_min,
            'rangeMax': range_max,
            'category': category,
            'norm_coeff': f"{coeff:.6g}" if coeff is not None else '',
            'normed_value': f"{normed_value:.6g}" if normed_value is not None else '',
            'in_range': in_range,
        })
    
    # 按 category 排序
    output_rows.sort(key=lambda x: (x['category'] == '', x['category'], x['cn_name']))
    
    # 生成 Excel
    fieldnames = ['cn_name', 'value', 'unit', 'en_name', 'units', 'rangeMin', 'rangeMax',
                  'category', 'norm_coeff', 'normed_value', 'in_range']
    
    wb = Workbook()
    ws = wb.active
    ws.title = "Biomarker Results"
    
    # 写入表头
    ws.append(fieldnames)
    header_font = Font(bold=True)
    for cell in ws[1]:
        cell.font = header_font
    
    # 红色填充样式（用于超标行）
    red_fill = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
    
    # 写入数据行
    for row_data in output_rows:
        row_values = [row_data.get(fn, '') for fn in fieldnames]
        ws.append(row_values)
        
        if not row_data.get('in_range', True):
            for cell in ws[ws.max_row]:
                cell.fill = red_fill
    
    # 调整列宽
    column_widths = {
        'A': 25, 'B': 10, 'C': 15, 'D': 40, 'E': 15,
        'F': 12, 'G': 12, 'H': 20, 'I': 12, 'J': 15,
    }
    for col, width in column_widths.items():
        ws.column_dimensions[col].width = width
    
    # 保存
    save_path = output_path or "step4_converted.xlsx"
    wb.save(save_path)
    
    print(f"[Step4] 转换完成，共 {len(output_rows)} 条记录，{out_of_range_count} 项超标")
    print(f"[Step4] 结果已保存: {save_path}")
    
    # debug 模式保存 CSV 版本
    if debug:
        csv_path = "step4_converted.csv"
        with open(csv_path, 'w', encoding='utf-8', newline='') as f:
            writer = csv.DictWriter(f, fieldnames=fieldnames)
            writer.writeheader()
            writer.writerows(output_rows)
        print(f"[Step4] CSV 版本已保存: {csv_path}")
    
    return save_path


def convert_from_file(
    csv_file_path: str,
    output_path: Optional[str] = None,
    debug: bool = True
) -> str:
    """
    从 CSV 文件转换单位
    
    Args:
        csv_file_path: 输入 CSV 文件路径
        output_path: 可选，输出 Excel 文件路径
        debug: 是否输出调试信息
    
    Returns:
        输出文件路径
    """
    print(f"[Step4] 读取 CSV 文件: {csv_file_path}")
    with open(csv_file_path, 'r', encoding='utf-8') as f:
        csv_data = f.read()
    
    return convert_units(csv_data, output_path, debug)


def main():
    """命令行入口"""
    import argparse
    
    parser = argparse.ArgumentParser(description='单位转换')
    parser.add_argument('input', help='输入 CSV 文件路径')
    parser.add_argument('-o', '--output', help='输出 Excel 文件路径')
    parser.add_argument('--no-debug', action='store_true', help='禁用调试输出')
    
    args = parser.parse_args()
    
    result_path = convert_from_file(
        csv_file_path=args.input,
        output_path=args.output,
        debug=not args.no_debug
    )
    
    print(f"\n输出文件: {result_path}")


if __name__ == "__main__":
    main()
