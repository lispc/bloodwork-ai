#!/usr/bin/env python3
"""
main.py - 体检报告分析主流程

串联 Step1-5，完成从 PDF 到诊断报告的完整流程：
1. OCR 识别 (PDF -> 文本)
2. 数据提取 (文本 -> CSV)
3. 参考数据合并 (CSV + 参考数据 -> 完整 CSV)
4. 单位转换 (CSV -> Excel)
5. 诊断报告 (Excel -> 诊断建议)

用法:
    python main.py sample.pdf
    python main.py sample.pdf --workers 3 --dry-run
    python main.py sample.pdf -o output/ --no-debug
"""

import os
import sys
import argparse
import tempfile
import shutil
from pathlib import Path
from typing import Optional

# 导入各步骤模块
from step1_ocr_zhipu import process_pdf
from step2_extract import extract_from_ocr
from step3_merge_ref import merge_with_reference
from step4_convert_unit import convert_units
from step5_diagnose import generate_diagnosis


def process_report(
    pdf_path: str,
    output_dir: Optional[str] = None,
    workers: int = 1,
    dpi: int = 150,
    max_size: tuple = (3000, 4000),
    dry_run: bool = False,
    debug: bool = True,
    keep_intermediate: bool = False
) -> str:
    """
    处理体检报告 PDF，生成诊断报告
    
    Args:
        pdf_path: 输入 PDF 文件路径
        output_dir: 输出目录，默认为当前目录
        workers: OCR 并行线程数
        dpi: PDF 转图片 DPI
        max_size: 最大图片尺寸
        dry_run: 如果为 True，只生成 prompt 不调用 LLM
        debug: 是否输出调试信息
        keep_intermediate: 是否保留中间文件
    
    Returns:
        最终诊断报告文件路径
    """
    
    # 设置输出目录
    if output_dir:
        os.makedirs(output_dir, exist_ok=True)
        base_dir = output_dir
    else:
        base_dir = "."
    
    # 创建临时目录（如果不保留中间文件）
    if keep_intermediate:
        temp_dir = base_dir
    else:
        temp_dir = tempfile.mkdtemp(prefix="health_report_")
    
    try:
        print("="*60)
        print("体检报告分析流程")
        print("="*60)
        print(f"输入文件: {pdf_path}")
        print(f"输出目录: {base_dir}")
        print(f"并行度: {workers}")
        print(f"DPI: {dpi}")
        print(f"最大尺寸: {max_size}")
        print(f"Dry run: {dry_run}")
        print("="*60)
        
        # ========== Step 1: OCR ==========
        print("\n>>> Step 1/5: OCR 识别")
        ocr_output = os.path.join(temp_dir, "step1_ocr.md")
        ocr_text = process_pdf(
            pdf_path=pdf_path,
            output_path=ocr_output,
            workers=workers,
            dpi=dpi,
            max_size=max_size,
            debug=debug
        )
        
        # ========== Step 2: Extract ==========
        print("\n>>> Step 2/5: 提取结构化数据")
        extract_output = os.path.join(temp_dir, "step2_extracted.csv")
        csv_data = extract_from_ocr(
            ocr_text=ocr_text,
            output_path=extract_output,
            debug=debug
        )
        
        # ========== Step 3: Merge Reference ==========
        print("\n>>> Step 3/5: 合并参考数据")
        merge_output = os.path.join(temp_dir, "step3_merged.csv")
        merged_csv = merge_with_reference(
            csv_data=csv_data,
            output_path=merge_output,
            debug=debug
        )
        
        # ========== Step 4: Convert Units ==========
        print("\n>>> Step 4/5: 单位转换")
        convert_output = os.path.join(base_dir, "result_converted.xlsx")
        excel_path = convert_units(
            csv_data=merged_csv,
            output_path=convert_output,
            debug=debug
        )
        
        # ========== Step 5: Diagnosis ==========
        print("\n>>> Step 5/5: 生成诊断报告")
        diagnosis_output = os.path.join(base_dir, "diagnosis_report.md")
        
        if dry_run:
            # Dry run 模式下保存 prompt
            prompt = generate_diagnosis(
                excel_path=excel_path,
                output_path=diagnosis_output,
                dry_run=True,
                debug=debug
            )
            print(f"\n[Dry Run] 诊断报告 prompt 已保存: {diagnosis_output}")
            return diagnosis_output
        else:
            report = generate_diagnosis(
                excel_path=excel_path,
                output_path=diagnosis_output,
                dry_run=False,
                debug=debug
            )
            print(f"\n诊断报告已生成: {diagnosis_output}")
            return diagnosis_output
        
    finally:
        # 清理临时文件
        if not keep_intermediate and temp_dir != base_dir:
            if debug:
                print(f"\n[清理] 删除临时目录: {temp_dir}")
            shutil.rmtree(temp_dir, ignore_errors=True)


def main():
    """命令行入口"""
    parser = argparse.ArgumentParser(
        description='体检报告 PDF 分析工具',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  python main.py sample.pdf                    # 基本用法
  python main.py sample.pdf -w 3               # 3 线程并行 OCR
  python main.py sample.pdf --dry-run          # 只生成 prompt
  python main.py sample.pdf -o results/        # 指定输出目录
  python main.py sample.pdf --keep-temp        # 保留中间文件
        """
    )
    
    parser.add_argument('pdf_path', help='体检报告 PDF 文件路径')
    parser.add_argument('-o', '--output', help='输出目录 (默认: 当前目录)')
    parser.add_argument('-w', '--workers', type=int, default=1, 
                        help='OCR 并行线程数 (默认: 1)')
    parser.add_argument('--dpi', type=int, default=150,
                        help='PDF 转图片 DPI，降低可减少内存使用 (默认: 150)')
    parser.add_argument('--max-width', type=int, default=3000,
                        help='最大图片宽度，超过则自动缩放 (默认: 3000)')
    parser.add_argument('--max-height', type=int, default=4000,
                        help='最大图片高度，超过则自动缩放 (默认: 4000)')
    parser.add_argument('--dry-run', action='store_true',
                        help='Dry run 模式：只生成 prompt，不调用 LLM')
    parser.add_argument('--no-debug', action='store_true',
                        help='禁用调试输出')
    parser.add_argument('--keep-temp', action='store_true',
                        help='保留中间文件')
    
    args = parser.parse_args()
    
    # 检查输入文件
    if not os.path.exists(args.pdf_path):
        print(f"错误: 文件不存在: {args.pdf_path}", file=sys.stderr)
        sys.exit(1)
    
    if not args.pdf_path.lower().endswith('.pdf'):
        print(f"错误: 输入文件必须是 PDF 格式", file=sys.stderr)
        sys.exit(1)
    
    # 执行处理
    try:
        result_path = process_report(
            pdf_path=args.pdf_path,
            output_dir=args.output,
            workers=args.workers,
            dpi=args.dpi,
            max_size=(args.max_width, args.max_height),
            dry_run=args.dry_run,
            debug=not args.no_debug,
            keep_intermediate=args.keep_temp
        )
        
        print("\n" + "="*60)
        print("处理完成!")
        print("="*60)
        print(f"输出文件: {result_path}")
        
        if args.dry_run:
            print("\n注意: 这是 Dry Run 模式，未实际调用 LLM 生成诊断报告")
            print("      如需生成完整报告，请去掉 --dry-run 参数重新运行")
        
    except Exception as e:
        print(f"\n错误: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
