# 批量 OCR 图片识别与 PPT 生成工具

这是一个使用 Gitee AI OCR API 批量识别图片中的文字，并自动生成 PowerPoint 演示文稿的 Python 工具集。

## 工具集包含

### 1. 批量OCR工具 (`batch_ocr_ppt.py`)
- 批量识别图片文字
- 自动生成包含原图的PPT
- 适合初次OCR识别

### 2. OCR结果清理工具 (`clean_ocr_results.py`)
- 清理OCR识别结果
- 移除HTML标签和多余格式
- 生成格式优美的纯文本PPT
- 适合二次处理和优化

## 功能特点

- ✨ 批量处理文件夹中的所有图片
- 🔍 使用 PaddleOCR-VL 模型进行高精度 OCR 识别
- 📊 自动生成包含图片和识别文字的 PPT
- 🧹 智能文本清理和格式化
- 📝 支持详细日志记录和结果保存
- 🔄 智能任务轮询和错误处理
- 🎨 美观的 PPT 布局（16:9 比例）
- 📄 多格式输出（PPT、TXT、JSON）

## 支持的图片格式

- JPG/JPEG
- PNG
- BMP
- GIF
- TIFF
- WebP

## 安装

### 1. 克隆项目

```bash
git clone <repository_url>
cd OCR
```

### 2. 安装依赖

```bash
pip install -r requirements.txt
```

## 配置

### 设置 API Token

你需要从 [Gitee AI](https://ai.gitee.com/) 获取 API Token。

有两种方式设置 Token：

**方法 1：修改脚本**
编辑 `batch_ocr_ppt.py` 文件，将 `API_TOKEN` 变量设置为你的实际 Token：

```python
API_TOKEN = "your_actual_token_here"
```

**方法 2：使用命令行参数**
运行时通过 `--token` 参数传递：

```bash
python batch_ocr_ppt.py /path/to/images --token "your_actual_token_here"
```

## 使用方法

### 基本用法

```bash
python batch_ocr_ppt.py /path/to/image/folder
```

这将：
1. 读取指定文件夹中的所有图片
2. 对每张图片进行 OCR 识别
3. 生成一个名为 `ocr_result_YYYYMMDD_HHMMSS.pptx` 的 PPT 文件
4. 保存详细结果到 JSON 文件

### 高级用法

```bash
# 指定输出文件名
python batch_ocr_ppt.py /path/to/images -o my_presentation.pptx

# 自定义 PPT 标题
python batch_ocr_ppt.py /path/to/images -t "我的OCR识别结果"

# 不保存 JSON 结果文件
python batch_ocr_ppt.py /path/to/images --no-save-json

# 指定 API Token
python batch_ocr_ppt.py /path/to/images --token "your_token"

# 组合使用
python batch_ocr_ppt.py /path/to/images -o result.pptx -t "项目文档识别" --token "your_token"
```

### 命令行参数说明

| 参数 | 说明 | 是否必需 | 默认值 |
|------|------|----------|--------|
| `folder` | 图片文件夹路径 | 是 | - |
| `-o, --output` | 输出 PPT 文件名 | 否 | `ocr_result_YYYYMMDD_HHMMSS.pptx` |
| `-t, --title` | PPT 标题 | 否 | `OCR 识别结果` |
| `--token` | API Token | 否 | 脚本中的 `API_TOKEN` 值 |
| `--no-save-json` | 不保存 JSON 结果文件 | 否 | False |

## 输出文件

### PPT 文件结构

生成的 PPT 包含：

1. **标题页**
   - PPT 标题
   - 图片数量
   - 生成时间

2. **内容页**（每张图片一页）
   - 左侧：原始图片
   - 右侧：识别出的文字内容
   - 标题：图片文件名

### JSON 结果文件

包含所有图片的详细处理结果，包括：
- 任务 ID
- OCR 识别结果
- 下载链接
- 错误信息（如果有）

### 日志文件

自动生成日志文件 `ocr_ppt_YYYYMMDD_HHMMSS.log`，记录：
- 处理进度
- API 调用状态
- 错误信息
- 执行时间

## 使用场景

### 场景1：初次OCR识别
使用 `batch_ocr_ppt.py` 批量识别图片：

```bash
python batch_ocr_ppt.py images/ -o raw_result.pptx -t "文档扫描"
```

### 场景2：清理OCR结果
使用 `clean_ocr_results.py` 清理已有的OCR结果：

```bash
python clean_ocr_results.py raw_result.json -o cleaned.pptx -t "清理后的文档"
```

### 场景3：完整工作流

```bash
# 步骤1：批量OCR识别
python batch_ocr_ppt.py images/ -o document.pptx

# 步骤2：清理结果（使用步骤1生成的JSON文件）
python clean_ocr_results.py document.json -o document_cleaned.pptx

# 现在你有两个版本的PPT：
# - document.pptx: 包含原图和OCR结果
# - document_cleaned.pptx: 清理后的纯文本版本
```

## 示例

### 示例1：批量OCR识别

假设你有一个 `images` 文件夹，包含以下图片：

```
images/
├── page1.jpg
├── page2.jpg
├── page3.png
└── page4.jpg
```

运行命令：

```bash
python batch_ocr_ppt.py images -o document.pptx -t "文档扫描结果"
```

输出：
- `document.pptx` - PPT 文件（包含原图）
- `document.json` - 详细OCR结果
- `ocr_ppt_20250101_120000.log` - 日志文件

### 示例2：清理OCR结果

如果你已经有OCR识别结果的JSON文件：

```bash
python clean_ocr_results.py document.json -o clean.pptx -t "清理后的文档"
```

输出：
- `clean.pptx` - 格式化的PPT文件
- `clean_cleaned.txt` - 纯文本文件
- `clean_cleaned.json` - 清理后的JSON数据

## 代码结构

### batch_ocr_ppt.py（批量OCR工具）
```
batch_ocr_ppt.py
├── OCRProcessor         # OCR 处理器类
│   ├── query()          # 提交 OCR 任务
│   ├── poll_task()      # 轮询任务状态
│   └── process_image()  # 处理单张图片
├── PPTGenerator         # PPT 生成器类
│   ├── add_title_slide()    # 添加标题页
│   ├── add_content_slide()  # 添加内容页
│   └── save()              # 保存 PPT
└── BatchOCRPPT          # 主处理类
    ├── get_image_files()        # 获取图片列表
    ├── extract_text_from_result() # 提取文字
    └── process_folder()         # 处理文件夹
```

### clean_ocr_results.py（结果清理工具）
```
clean_ocr_results.py
├── HTMLTextExtractor    # HTML文本提取器
│   └── get_text()       # 提取纯文本
├── OCRResultCleaner     # 结果清理器
│   ├── extract_text_from_segment()  # 从segment提取文本
│   └── clean_ocr_result()           # 清理单条结果
├── CleanedPPTGenerator  # 清理版PPT生成器
│   ├── add_title_slide()    # 添加标题页
│   ├── add_content_slide()  # 添加内容页
│   └── save()              # 保存 PPT
└── OCRResultProcessor   # 结果处理器
    ├── process_json_file()  # 处理JSON文件
    ├── process_json_data()  # 处理JSON数据
    └── _save_cleaned_text() # 保存清理文本
```

## 注意事项

1. **API Token 安全**
   - 不要将 Token 提交到公共代码仓库
   - 建议使用环境变量或配置文件管理 Token

2. **网络连接**
   - 需要稳定的网络连接访问 Gitee AI API
   - API 调用可能需要等待几秒到几分钟

3. **图片大小**
   - 建议单张图片不超过 10MB
   - 过大的图片可能导致处理时间较长

4. **处理时间**
   - 每张图片处理时间取决于图片大小和 API 响应速度
   - 脚本会自动在图片之间添加 2 秒延迟，避免请求过快

5. **错误处理**
   - 单张图片处理失败不会中断整个流程
   - 失败的图片会在 PPT 中标注错误信息

## 故障排查

### 问题：导入错误

```
ModuleNotFoundError: No module named 'xxx'
```

**解决方案**：安装缺失的依赖

```bash
pip install -r requirements.txt
```

### 问题：API Token 错误

```
请设置正确的 API Token!
```

**解决方案**：参考"配置"部分设置正确的 Token

### 问题：找不到图片

```
未找到任何图片文件
```

**解决方案**：
- 检查文件夹路径是否正确
- 确认文件夹中有支持的图片格式

### 问题：任务超时

```
达到最大尝试次数
```

**解决方案**：
- 检查网络连接
- 尝试减小图片大小
- 增加超时时间（修改 `poll_task` 的 `timeout` 参数）

## 许可证

MIT License

## 贡献

欢迎提交 Issue 和 Pull Request！

## 联系方式

如有问题，请提交 Issue 或联系维护者。
