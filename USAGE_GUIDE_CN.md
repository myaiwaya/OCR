# OCR结果清理工具使用指南

## 工具说明

本工具用于清理和格式化OCR识别结果，将原始OCR输出转换为格式优美的PowerPoint演示文稿。

## 功能特点

✨ **智能文本清理**
- 自动移除HTML标签
- 清理多余的空白和换行
- 保留文档结构和格式

📊 **多格式输出**
- PPT文件（格式化的演示文稿）
- 纯文本文件（方便阅读和编辑）
- JSON文件（结构化的清理结果）

🎨 **美观的PPT布局**
- 16:9宽屏比例
- 自动标题识别和格式化
- 页码和总页数显示
- 专业的颜色配置

## 使用方法

### 方法1：处理JSON文件

如果您的OCR结果已保存为JSON文件：

```bash
python clean_ocr_results.py input.json -o output.pptx -t "我的文档标题"
```

### 方法2：使用专用处理脚本

1. 编辑 `process_audit_data.py` 文件
2. 将您的完整JSON数据粘贴到 `ocr_data` 变量中
3. 运行脚本：

```bash
python process_audit_data.py
```

### 方法3：直接保存JSON数据

1. 将您的OCR结果保存为 `my_data.json` 文件
2. 运行处理命令：

```bash
python clean_ocr_results.py my_data.json
```

## 使用示例

### 示例1：基本用法

```bash
# 处理企业审计数据
python clean_ocr_results.py enterprise_audit_raw.json
```

输出文件：
- `cleaned_ppt_20251105_171922.pptx` - PPT文件
- `cleaned_ppt_20251105_171922_cleaned.txt` - 文本文件
- `cleaned_ppt_20251105_171922_cleaned.json` - JSON文件

### 示例2：自定义输出

```bash
# 指定输出文件名和标题
python clean_ocr_results.py data.json -o "企业审计培训.pptx" -t "企业大数据审计"
```

输出文件：
- `企业审计培训.pptx`
- `企业审计培训_cleaned.txt`
- `企业审计培训_cleaned.json`

## JSON数据格式

输入的JSON数据应该是一个数组，每个元素包含：

```json
[
  {
    "image_path": "图片路径",
    "task_id": "任务ID",
    "result": {
      "output": {
        "segments": [
          {
            "index": 0,
            "content": "识别的文字内容"
          }
        ]
      },
      "status": "success"
    },
    "success": true
  }
]
```

## 快速开始

### 第一步：保存您的OCR数据

将您从OCR API获取的JSON结果保存为文件，例如 `my_ocr_data.json`

### 第二步：运行清理脚本

```bash
python clean_ocr_results.py my_ocr_data.json -o result.pptx -t "我的演示文稿"
```

### 第三步：查看结果

- 打开生成的 `result.pptx` 查看演示文稿
- 查看 `result_cleaned.txt` 了解文本内容
- 查看 `result_cleaned.json` 了解清理后的结构化数据

## 高级功能

### 自定义处理脚本

如果您需要重复处理相同类型的数据，可以创建自己的处理脚本：

```python
from clean_ocr_results import OCRResultProcessor

# 您的OCR数据
ocr_data = [...]  # 粘贴您的完整数据

# 创建处理器
processor = OCRResultProcessor()

# 处理数据
processor.process_json_data(
    json_data=ocr_data,
    output_ppt="output.pptx",
    ppt_title="我的标题"
)
```

### 批量处理

如果您有多个JSON文件需要处理：

```bash
# 创建批处理脚本
for file in *.json; do
    python clean_ocr_results.py "$file" -o "${file%.json}.pptx"
done
```

## 常见问题

### Q: 生成的PPT中文字太小怎么办？

A: 您可以编辑 `clean_ocr_results.py` 中的字体大小设置：
- 标题: `Pt(24)` 改为更大的值
- 正文: `Pt(16)` 改为更大的值

### Q: 如何修改PPT的配色方案？

A: 在 `CleanedPPTGenerator` 类中修改 `RGBColor` 值：
```python
# 标题颜色
RGBColor(0, 51, 102)  # 深蓝色
# 修改为其他颜色，例如：
RGBColor(255, 0, 0)   # 红色
```

### Q: 处理大量数据时很慢怎么办？

A: 对于超过100页的文档，建议分批处理：
```python
# 分批处理
batch_size = 50
for i in range(0, len(ocr_data), batch_size):
    batch = ocr_data[i:i+batch_size]
    processor.process_json_data(
        batch,
        f"output_part_{i//batch_size + 1}.pptx"
    )
```

## 技术支持

如遇到问题，请检查：
1. Python版本 >= 3.7
2. 已安装所有依赖：`pip install -r requirements.txt`
3. JSON数据格式正确
4. 有足够的磁盘空间

## 更新日志

### v1.0.0 (2025-11-05)
- ✨ 初始版本
- 支持OCR结果清理
- 生成格式化的PPT
- 输出多种格式文件

---

**提示**: 本工具会自动处理HTML标签、表格、图片链接等复杂格式，确保输出的文本清晰易读。
