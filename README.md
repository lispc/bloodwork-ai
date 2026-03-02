# 体检报告分析工具

从 PDF 体检报告自动提取数据、分析指标、生成健康建议的完整流程。

## 功能

- **OCR 识别**: 将 PDF 体检报告转换为文本
- **数据提取**: 从文本中提取结构化检测数据
- **参考数据合并**: 与标准 biomarker 数据库匹配
- **单位转换**: 统一转换为标准单位，自动标记超标项
- **诊断报告**: 调用 LLM 生成健康分析和建议

## 快速开始

### 安装依赖

```bash
pip install openpyxl pdf2image openai python-dotenv
# 可选：如果使用智谱 OCR
pip install zai
```

### 配置 API Key

创建 `.env` 文件：

```bash
KIMI_KEY=your_kimi_api_key
ZHIPU_KEY=your_zhipu_api_key
```

### 运行分析

```bash
# 基本用法
python main.py sample.pdf

# 指定输出目录
python main.py sample.pdf -o results/

# 并行 OCR (加快速度)
python main.py sample.pdf -w 3

# Dry run 模式 (不调用 LLM，用于测试)
python main.py sample.pdf --dry-run

# 保留中间文件
python main.py sample.pdf --keep-temp
```

## 处理流程

```
PDF → OCR → 提取 CSV → 合并参考 → 单位转换 → Excel → 诊断报告
```

| 步骤 | 模块 | 输入 | 输出 |
|------|------|------|------|
| 1 | `step1_ocr_zhipu.py` | PDF | Markdown 文本 |
| 2 | `step2_extract.py` | Markdown | CSV (中文名,数值,单位) |
| 3 | `step3_merge_ref.py` | CSV + 参考数据 | 完整 CSV |
| 4 | `step4_convert_unit.py` | CSV | Excel (含单位转换) |
| 5 | `step5_diagnose.py` | Excel | 诊断报告 Markdown |

## 文件说明

### 核心文件

- `main.py` - 主流程入口，串联所有步骤
- `step1_ocr_zhipu.py` - OCR 模块，支持 PDF 转图片、并行处理
- `step2_extract.py` - 使用 LLM 从 OCR 文本提取结构化数据
- `step3_merge_ref.py` - 合并 mapping.list 和 biomarker 参考数据
- `step4_convert_unit.py` - 单位转换，自动识别超标项
- `step5_diagnose.py` - 生成诊断报告

### 数据文件

- `mapping.list` - 中文名到英文名的映射
- `functional_health_biomarkers.json` - 标准 biomarker 参考数据
- `sample.pdf` - 示例体检报告（3页）

## 模块函数接口

每个 step 模块都导出主要函数，支持程序化调用：

```python
from step1_ocr_zhipu import process_pdf
from step2_extract import extract_from_ocr
from step3_merge_ref import merge_with_reference
from step4_convert_unit import convert_units
from step5_diagnose import generate_diagnosis

# Step 1: OCR
ocr_text = process_pdf("report.pdf", workers=2)

# Step 2: 提取
csv_data = extract_from_ocr(ocr_text)

# Step 3: 合并参考
merged_csv = merge_with_reference(csv_data)

# Step 4: 单位转换
excel_path = convert_units(merged_csv)

# Step 5: 诊断报告
report = generate_diagnosis(excel_path)
```

## 高级参数

### OCR 参数

```bash
# 降低 DPI 减少内存使用（默认 150）
python main.py sample.pdf --dpi 100

# 限制图片最大尺寸（默认 3000x4000）
python main.py sample.pdf --max-width 2000 --max-height 3000
```

### 调试模式

所有模块函数都有 `debug=True` 参数：

```python
# 启用 debug 会保存中间文件
process_pdf("report.pdf", debug=True)  # 保存每页 OCR 结果
extract_from_ocr(text, debug=True)     # 保存 LLM 原始响应
```

## 输出文件

默认输出到指定目录（或当前目录）：

```
results/
├── step1_ocr.md              # OCR 原始文本
├── step2_extracted.csv       # 提取的检测数据
├── step3_merged.csv          # 合并参考数据后的 CSV
├── result_converted.xlsx     # 单位转换后的 Excel（超标项标红）
└── diagnosis_report.md       # 最终诊断报告
```

## 常见问题

### 内存不足

如果 PDF 页数多或分辨率高，降低 DPI：

```bash
python main.py large.pdf --dpi 100 --max-width 2000
```

### OCR 识别率低

- 确保 PDF 清晰
- 可以尝试提高 DPI（会增加内存使用）
- 使用 `--keep-temp` 检查中间结果

### 单位转换失败

部分特殊单位可能无法自动转换，会在 Excel 中标记为空。

## License

MIT
