#!/usr/bin/env python3
"""
step1_ocr_zhipu.py - OCR 模块：将 PDF 转换为图片并进行 OCR 识别

主要函数:
    process_pdf(pdf_path, output_path=None, workers=1, debug=True) -> str
        处理 PDF 文件，返回合并后的 OCR 文本
"""

import os
import sys
import base64
import tempfile
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import Optional, Tuple
from dotenv import load_dotenv

# 加载 .env 文件
load_dotenv()

# 尝试导入可选依赖
try:
    from pdf2image import convert_from_path
    PDF2IMAGE_AVAILABLE = True
except ImportError:
    PDF2IMAGE_AVAILABLE = False
    print("警告: pdf2image 未安装，PDF 转换功能不可用。安装: pip install pdf2image")

try:
    from zai import ZhipuAiClient
    ZHIPU_AVAILABLE = True
except ImportError:
    ZHIPU_AVAILABLE = False
    print("警告: zai 模块未安装，OCR 功能不可用")

try:
    from PIL import Image
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False

# 解除 PIL 的解压炸弹限制（用于处理高分辨率图片）
if PIL_AVAILABLE:
    Image.MAX_IMAGE_PIXELS = None

# 默认最大图片尺寸（像素）
DEFAULT_MAX_SIZE = (3000, 4000)
# 默认 DPI
DEFAULT_DPI = 150


def _image_to_base64(image_path: str) -> str:
    """将图片转换为 base64 字符串"""
    with open(image_path, "rb") as f:
        image_base64 = base64.b64encode(f.read()).decode("utf-8")
    return f"data:image/jpeg;base64,{image_base64}"


def _ocr_single_image(image_path: str, client: 'ZhipuAiClient', debug: bool = True) -> str:
    """对单张图片进行 OCR 识别"""
    if debug:
        print(f"  [OCR] 处理: {os.path.basename(image_path)}")
    
    image_data = _image_to_base64(image_path)
    
    response = client.layout_parsing.create(
        model="glm-ocr",
        file=image_data
    )
    
    result = response.md_results if hasattr(response, 'md_results') else str(response)
    
    if debug:
        print(f"  [OCR] 完成: {os.path.basename(image_path)} ({len(result)} 字符)")
    
    return result


def _resize_image_if_needed(image: Image.Image, max_size: Tuple[int, int] = DEFAULT_MAX_SIZE) -> Image.Image:
    """
    如果图片超过最大尺寸，按比例缩小
    
    Args:
        image: PIL Image 对象
        max_size: 最大尺寸 (宽, 高)
    
    Returns:
        调整后的 Image 对象
    """
    width, height = image.size
    max_width, max_height = max_size
    
    # 计算缩放比例
    scale_w = max_width / width if width > max_width else 1.0
    scale_h = max_height / height if height > max_height else 1.0
    scale = min(scale_w, scale_h)
    
    if scale < 1.0:
        new_width = int(width * scale)
        new_height = int(height * scale)
        if PIL_AVAILABLE:
            image = image.resize((new_width, new_height), Image.Resampling.LANCZOS)
        print(f"  [PDF] 图片尺寸过大 ({width}x{height})，已缩放至 {new_width}x{new_height}")
    
    return image


def _pdf_to_images(
    pdf_path: str, 
    output_dir: str, 
    dpi: int = DEFAULT_DPI,
    max_size: Tuple[int, int] = DEFAULT_MAX_SIZE
) -> list:
    """
    将 PDF 转换为图片列表，返回图片路径列表
    
    Args:
        pdf_path: PDF 文件路径
        output_dir: 输出目录
        dpi: 转换 DPI，默认 150（降低分辨率以减少内存使用）
        max_size: 最大图片尺寸，超过则缩放
    """
    if not PDF2IMAGE_AVAILABLE:
        raise ImportError("pdf2image 未安装，无法转换 PDF。安装: pip install pdf2image")
    
    print(f"[PDF] 转换 PDF 为图片: {pdf_path} (dpi={dpi})")
    images = convert_from_path(pdf_path, dpi=dpi)
    
    image_paths = []
    for i, image in enumerate(images, 1):
        # 检查并调整图片尺寸
        image = _resize_image_if_needed(image, max_size)
        
        image_path = os.path.join(output_dir, f"page_{i:03d}.jpg")
        # 转换为 RGB 模式
        if image.mode != 'RGB':
            image = image.convert('RGB')
        # 降低 JPEG 质量以减少文件大小
        image.save(image_path, 'JPEG', quality=85, optimize=True)
        image_paths.append(image_path)
        print(f"  [PDF] 生成图片: {os.path.basename(image_path)} ({image.size[0]}x{image.size[1]})")
    
    return image_paths


def process_pdf(
    pdf_path: str,
    output_path: Optional[str] = None,
    workers: int = 1,
    dpi: int = DEFAULT_DPI,
    max_size: Tuple[int, int] = DEFAULT_MAX_SIZE,
    debug: bool = True
) -> str:
    """
    处理 PDF 文件，进行 OCR 识别并返回合并后的文本
    
    Args:
        pdf_path: PDF 文件路径
        output_path: 可选，OCR 结果输出文件路径
        workers: 并行 OCR 的线程数，默认 1
        dpi: PDF 转图片的 DPI，默认 150（降低可减少内存使用）
        max_size: 最大图片尺寸，超过则自动缩放，默认 (3000, 4000)
        debug: 是否输出调试信息并保存中间文件
    
    Returns:
        合并后的 OCR 文本
    """
    if not ZHIPU_AVAILABLE:
        raise ImportError("zai 模块未安装，无法使用 OCR 功能")
    
    # 初始化客户端
    api_key = os.getenv("ZHIPU_KEY")
    if not api_key:
        raise ValueError("ZHIPU_KEY 未在 .env 文件中设置")
    
    client = ZhipuAiClient(api_key=api_key)
    
    # 创建临时目录存放图片
    temp_dir = tempfile.mkdtemp(prefix="ocr_")
    
    try:
        # 1. PDF 转图片
        print(f"[Step1] 开始处理 PDF: {pdf_path}")
        image_paths = _pdf_to_images(pdf_path, temp_dir, dpi=dpi, max_size=max_size)
        print(f"[Step1] 共 {len(image_paths)} 页需要 OCR")
        
        # 2. 并行 OCR
        print(f"[Step1] 开始 OCR (workers={workers})...")
        ocr_results = []
        
        if workers == 1:
            # 串行处理
            for image_path in image_paths:
                result = _ocr_single_image(image_path, client, debug)
                ocr_results.append((image_path, result))
        else:
            # 并行处理
            with ThreadPoolExecutor(max_workers=workers) as executor:
                future_to_path = {
                    executor.submit(_ocr_single_image, path, client, debug): path 
                    for path in image_paths
                }
                for future in as_completed(future_to_path):
                    path = future_to_path[future]
                    try:
                        result = future.result()
                        ocr_results.append((path, result))
                    except Exception as e:
                        print(f"  [OCR] 错误: {os.path.basename(path)} - {e}", file=sys.stderr)
                        ocr_results.append((path, ""))
            
            # 按页码排序
            ocr_results.sort(key=lambda x: x[0])
        
        # 3. 合并结果
        all_text = "\n\n".join([result for _, result in ocr_results])
        
        print(f"[Step1] OCR 完成，共 {len(all_text)} 字符")
        
        # 4. 保存结果（如果指定了输出路径或 debug 模式）
        if output_path or debug:
            save_path = output_path or "step1_ocr_output.md"
            with open(save_path, 'w', encoding='utf-8') as f:
                f.write(all_text)
            print(f"[Step1] OCR 结果已保存: {save_path}")
        
        # 5. debug 模式下保存每页的单独结果
        if debug:
            debug_dir = "step1_debug"
            os.makedirs(debug_dir, exist_ok=True)
            for image_path, result in ocr_results:
                page_name = os.path.splitext(os.path.basename(image_path))[0]
                debug_path = os.path.join(debug_dir, f"{page_name}_ocr.md")
                with open(debug_path, 'w', encoding='utf-8') as f:
                    f.write(result)
            print(f"[Step1] 调试文件已保存到: {debug_dir}/")
        
        return all_text
        
    finally:
        # 清理临时文件（非 debug 模式）
        if not debug:
            import shutil
            shutil.rmtree(temp_dir, ignore_errors=True)
        else:
            print(f"[Step1] 临时文件保留: {temp_dir}")


def main():
    """命令行入口"""
    import argparse
    
    parser = argparse.ArgumentParser(description='PDF OCR 识别')
    parser.add_argument('pdf_path', help='PDF 文件路径')
    parser.add_argument('-o', '--output', help='输出文件路径')
    parser.add_argument('-w', '--workers', type=int, default=1, help='并行 OCR 线程数 (默认: 1)')
    parser.add_argument('--dpi', type=int, default=DEFAULT_DPI, help=f'PDF 转图片 DPI (默认: {DEFAULT_DPI})')
    parser.add_argument('--max-width', type=int, default=DEFAULT_MAX_SIZE[0], help=f'最大图片宽度 (默认: {DEFAULT_MAX_SIZE[0]})')
    parser.add_argument('--max-height', type=int, default=DEFAULT_MAX_SIZE[1], help=f'最大图片高度 (默认: {DEFAULT_MAX_SIZE[1]})')
    parser.add_argument('--no-debug', action='store_true', help='禁用调试输出')
    
    args = parser.parse_args()
    
    result = process_pdf(
        pdf_path=args.pdf_path,
        output_path=args.output,
        workers=args.workers,
        dpi=args.dpi,
        max_size=(args.max_width, args.max_height),
        debug=not args.no_debug
    )
    
    print("\n" + "="*60)
    print("OCR 结果预览 (前 500 字符):")
    print("="*60)
    print(result[:500] + "..." if len(result) > 500 else result)


if __name__ == "__main__":
    main()
