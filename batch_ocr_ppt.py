"""
批量OCR图片识别并生成PPT
使用 Gitee AI OCR API 识别文件夹中的图片，提取文字并生成 PowerPoint 演示文稿
"""

import requests
from requests_toolbelt import MultipartEncoder
import os
import time
import json
import contextlib
import mimetypes
from pathlib import Path
from typing import List, Dict, Optional
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
import logging
from datetime import datetime

# ============================================================================
# 配置区域 - 请在此处修改所有配置项
# ============================================================================

# API 配置
API_TOKEN = "XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX"  # 请替换为你的实际 API Token
API_URL = "https://ai.gitee.com/v1/async/documents/parse"

# 输入输出配置
IMAGE_FOLDER = "./images"  # 图片文件夹路径
OUTPUT_PPT = None  # 输出PPT文件名，None表示自动生成（格式：ocr_result_YYYYMMDD_HHMMSS.pptx）
PPT_TITLE = "OCR 识别结果"  # PPT标题
SAVE_JSON_RESULTS = True  # 是否保存JSON结果文件

# OCR 模型配置
OCR_MODEL = "PaddleOCR-VL"  # OCR模型名称
INCLUDE_IMAGE = True  # 是否在OCR结果中包含图片
INCLUDE_IMAGE_BASE64 = False  # 是否包含base64编码的图片
OUTPUT_FORMAT = "md"  # 输出格式（md/txt/json）

# 任务轮询配置
TASK_TIMEOUT = 1800  # 任务超时时间（秒）
RETRY_INTERVAL = 10  # 重试间隔（秒）
REQUEST_DELAY = 2  # 请求之间的延迟（秒），避免请求过快

# 支持的图片格式
SUPPORTED_IMAGE_FORMATS = {'.jpg', '.jpeg', '.png', '.bmp', '.gif', '.tiff', '.webp'}

# ============================================================================
# 配置区域结束
# ============================================================================

# 配置日志
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler(f'ocr_ppt_{datetime.now().strftime("%Y%m%d_%H%M%S")}.log'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)


class OCRProcessor:
    """OCR 处理器类"""

    def __init__(self, api_token: str, api_url: str = None):
        self.api_url = api_url or API_URL
        self.headers = {
            "Authorization": f"Bearer {api_token}"
        }

    def query(self, filepath: str, model: str = "PaddleOCR-VL",
              include_image: bool = True, include_image_base64: bool = False,
              output_format: str = "md") -> Dict:
        """
        提交 OCR 任务

        Args:
            filepath: 文件路径或 URL
            model: OCR 模型名称
            include_image: 是否包含图片
            include_image_base64: 是否包含 base64 编码的图片
            output_format: 输出格式

        Returns:
            API 响应的 JSON 数据
        """
        logger.info(f"提交 OCR 任务: {filepath}")

        fields = [
            ("model", model),
            ("include_image", str(include_image).lower()),
            ("include_image_base64", str(include_image_base64).lower()),
            ("output_format", output_format),
        ]

        with contextlib.ExitStack() as stack:
            name = os.path.basename(filepath)

            if filepath.startswith(("http://", "https://")):
                response = requests.get(filepath, timeout=30)
                response.raise_for_status()
                fields.append(("file", (name, response.content,
                             response.headers.get("Content-Type", "application/octet-stream"))))
            else:
                if not os.path.exists(filepath):
                    raise FileNotFoundError(f"文件不存在: {filepath}")

                mime_type, _ = mimetypes.guess_type(filepath)
                fields.append(("file", (name, stack.enter_context(open(filepath, "rb")),
                             mime_type or "application/octet-stream")))

            encoder = MultipartEncoder(fields)
            self.headers["Content-Type"] = encoder.content_type

            response = requests.post(self.api_url, headers=self.headers, data=encoder)
            response.raise_for_status()

            return response.json()

    def poll_task(self, task_id: str, timeout: int = 1800, retry_interval: int = 10) -> Dict:
        """
        轮询任务状态直到完成

        Args:
            task_id: 任务 ID
            timeout: 超时时间（秒）
            retry_interval: 重试间隔（秒）

        Returns:
            任务结果
        """
        status_url = f"https://ai.gitee.com/v1/task/{task_id}"
        max_attempts = int(timeout / retry_interval)
        attempts = 0

        logger.info(f"开始轮询任务: {task_id}")

        while attempts < max_attempts:
            attempts += 1

            try:
                response = requests.get(status_url, headers=self.headers, timeout=30)
                response.raise_for_status()
                result = response.json()

                if result.get("error"):
                    error_msg = f"{result['error']}: {result.get('message', 'Unknown error')}"
                    logger.error(error_msg)
                    raise ValueError(error_msg)

                status = result.get("status", "unknown")
                logger.info(f"任务状态 [{attempts}/{max_attempts}]: {status}")

                if status == "success":
                    if "output" in result and "file_url" in result["output"]:
                        file_url = result["output"]["file_url"]
                        duration = (result.get('completed_at', 0) - result.get('started_at', 0)) / 1000
                        logger.info(f"任务完成! 下载链接: {file_url}, 耗时: {duration:.2f}秒")
                        return result
                    else:
                        logger.warning("未找到输出 URL")
                        return result

                elif status in ["failed", "cancelled"]:
                    logger.error(f"任务 {status}")
                    return result

                else:
                    time.sleep(retry_interval)

            except requests.RequestException as e:
                logger.error(f"请求错误: {e}")
                if attempts >= max_attempts:
                    raise
                time.sleep(retry_interval)

        logger.warning(f"达到最大尝试次数 ({max_attempts})")
        return {"status": "timeout", "message": "超过最大等待时间"}

    def process_image(self, image_path: str) -> Optional[Dict]:
        """
        处理单张图片

        Args:
            image_path: 图片路径

        Returns:
            处理结果，包含提取的文字
        """
        try:
            # 提交任务
            result = self.query(image_path)
            task_id = result.get("task_id")

            if not task_id:
                logger.error(f"未找到任务 ID: {image_path}")
                return None

            logger.info(f"任务 ID: {task_id}")

            # 轮询任务状态
            task_result = self.poll_task(task_id)

            if task_result.get("status") == "success":
                return {
                    "image_path": image_path,
                    "task_id": task_id,
                    "result": task_result,
                    "success": True
                }
            else:
                return {
                    "image_path": image_path,
                    "task_id": task_id,
                    "result": task_result,
                    "success": False
                }

        except Exception as e:
            logger.error(f"处理图片失败 {image_path}: {e}")
            return {
                "image_path": image_path,
                "error": str(e),
                "success": False
            }


class PPTGenerator:
    """PPT 生成器类"""

    def __init__(self):
        self.prs = Presentation()
        # 设置幻灯片尺寸为 16:9
        self.prs.slide_width = Inches(13.333)
        self.prs.slide_height = Inches(7.5)

    def add_title_slide(self, title: str, subtitle: str = ""):
        """添加标题幻灯片"""
        slide_layout = self.prs.slide_layouts[0]  # 标题幻灯片布局
        slide = self.prs.slides.add_slide(slide_layout)

        title_shape = slide.shapes.title
        subtitle_shape = slide.placeholders[1]

        title_shape.text = title
        subtitle_shape.text = subtitle

        logger.info(f"添加标题幻灯片: {title}")

    def add_content_slide(self, title: str, content: str, image_path: Optional[str] = None):
        """
        添加内容幻灯片

        Args:
            title: 幻灯片标题
            content: 文字内容
            image_path: 可选的图片路径
        """
        # 使用空白布局
        slide_layout = self.prs.slide_layouts[6]  # 空白布局
        slide = self.prs.slides.add_slide(slide_layout)

        # 添加标题
        left = Inches(0.5)
        top = Inches(0.5)
        width = Inches(12.333)
        height = Inches(1)

        title_box = slide.shapes.add_textbox(left, top, width, height)
        title_frame = title_box.text_frame
        title_frame.text = title

        # 设置标题格式
        title_paragraph = title_frame.paragraphs[0]
        title_paragraph.font.size = Pt(32)
        title_paragraph.font.bold = True
        title_paragraph.alignment = PP_ALIGN.CENTER

        # 如果有图片，添加图片和内容
        if image_path and os.path.exists(image_path):
            # 左侧添加图片
            img_left = Inches(0.5)
            img_top = Inches(2)
            img_width = Inches(6)

            try:
                slide.shapes.add_picture(image_path, img_left, img_top, width=img_width)

                # 右侧添加文本
                text_left = Inches(7)
                text_top = Inches(2)
                text_width = Inches(5.833)
                text_height = Inches(5)
            except Exception as e:
                logger.error(f"添加图片失败 {image_path}: {e}")
                # 如果图片添加失败，使用全宽文本
                text_left = Inches(0.5)
                text_top = Inches(2)
                text_width = Inches(12.333)
                text_height = Inches(5)
        else:
            # 没有图片，使用全宽文本
            text_left = Inches(0.5)
            text_top = Inches(2)
            text_width = Inches(12.333)
            text_height = Inches(5)

        # 添加文本内容
        text_box = slide.shapes.add_textbox(text_left, text_top, text_width, text_height)
        text_frame = text_box.text_frame
        text_frame.text = content
        text_frame.word_wrap = True

        # 设置文本格式
        for paragraph in text_frame.paragraphs:
            paragraph.font.size = Pt(14)

        logger.info(f"添加内容幻灯片: {title}")

    def save(self, output_path: str):
        """保存 PPT"""
        self.prs.save(output_path)
        logger.info(f"PPT 已保存: {output_path}")


class BatchOCRPPT:
    """批量 OCR 和 PPT 生成主类"""

    def __init__(self, api_token: str):
        self.ocr_processor = OCRProcessor(api_token)
        self.ppt_generator = PPTGenerator()

    def get_image_files(self, folder_path: str) -> List[str]:
        """
        获取文件夹中的所有图片文件

        Args:
            folder_path: 文件夹路径

        Returns:
            图片文件路径列表
        """
        folder = Path(folder_path)
        if not folder.exists() or not folder.is_dir():
            raise ValueError(f"文件夹不存在或不是目录: {folder_path}")

        image_files = []
        for file in sorted(folder.iterdir()):
            if file.is_file() and file.suffix.lower() in SUPPORTED_IMAGE_FORMATS:
                image_files.append(str(file))

        logger.info(f"找到 {len(image_files)} 张图片")
        return image_files

    def extract_text_from_result(self, result: Dict) -> str:
        """
        从 OCR 结果中提取文字

        Args:
            result: OCR 任务结果

        Returns:
            提取的文字内容
        """
        try:
            if "output" in result and "file_url" in result["output"]:
                file_url = result["output"]["file_url"]

                # 下载结果文件
                response = requests.get(file_url, timeout=30)
                response.raise_for_status()

                # 假设返回的是 markdown 格式
                content = response.text

                # 移除图片链接等 markdown 标记，保留纯文本
                # 这里可以根据实际返回格式进行调整
                return content.strip()

            # 如果没有文件 URL，尝试从其他字段获取文本
            if "output" in result and "text" in result["output"]:
                return result["output"]["text"]

            return ""

        except Exception as e:
            logger.error(f"提取文字失败: {e}")
            return ""

    def process_folder(self, folder_path: str, output_ppt: str = None,
                      ppt_title: str = "OCR 识别结果", save_results: bool = True):
        """
        处理文件夹中的所有图片并生成 PPT

        Args:
            folder_path: 图片文件夹路径
            output_ppt: 输出 PPT 文件名
            ppt_title: PPT 标题
            save_results: 是否保存中间结果到 JSON
        """
        # 获取所有图片文件
        image_files = self.get_image_files(folder_path)

        if not image_files:
            logger.warning("未找到任何图片文件")
            return

        # 创建 PPT 标题页
        subtitle = f"共 {len(image_files)} 张图片\n生成时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
        self.ppt_generator.add_title_slide(ppt_title, subtitle)

        # 处理每张图片
        all_results = []
        for idx, image_path in enumerate(image_files, 1):
            logger.info(f"\n{'='*60}")
            logger.info(f"处理图片 [{idx}/{len(image_files)}]: {image_path}")
            logger.info(f"{'='*60}")

            result = self.ocr_processor.process_image(image_path)

            if result and result.get("success"):
                # 提取文字
                text_content = self.extract_text_from_result(result["result"])

                # 添加到 PPT
                slide_title = f"图片 {idx}: {Path(image_path).name}"
                self.ppt_generator.add_content_slide(
                    title=slide_title,
                    content=text_content if text_content else "未识别到文字内容",
                    image_path=image_path
                )

                result["extracted_text"] = text_content
            else:
                # 添加错误信息到 PPT
                slide_title = f"图片 {idx}: {Path(image_path).name} (处理失败)"
                error_msg = result.get("error", "未知错误") if result else "处理失败"
                self.ppt_generator.add_content_slide(
                    title=slide_title,
                    content=f"错误信息:\n{error_msg}",
                    image_path=image_path
                )

            all_results.append(result)

            # 避免请求过快
            if idx < len(image_files):
                time.sleep(2)

        # 保存 PPT
        if output_ppt is None:
            output_ppt = f"ocr_result_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pptx"

        self.ppt_generator.save(output_ppt)

        # 保存 JSON 结果
        if save_results:
            json_path = output_ppt.replace('.pptx', '.json')
            with open(json_path, 'w', encoding='utf-8') as f:
                json.dump(all_results, f, ensure_ascii=False, indent=2)
            logger.info(f"详细结果已保存: {json_path}")

        logger.info(f"\n{'='*60}")
        logger.info(f"处理完成! 共处理 {len(image_files)} 张图片")
        logger.info(f"PPT 文件: {output_ppt}")
        logger.info(f"{'='*60}")


def main():
    """主函数"""
    # 检查 API Token
    if API_TOKEN == "XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX":
        logger.error("请设置正确的 API Token!")
        logger.error("请在文件顶部的配置区域中修改 API_TOKEN 变量")
        return

    logger.info("="*60)
    logger.info("批量 OCR 图片识别并生成 PPT")
    logger.info("="*60)
    logger.info(f"配置信息:")
    logger.info(f"  - 图片文件夹: {IMAGE_FOLDER}")
    logger.info(f"  - 输出PPT文件: {OUTPUT_PPT or '自动生成'}")
    logger.info(f"  - PPT标题: {PPT_TITLE}")
    logger.info(f"  - 保存JSON结果: {SAVE_JSON_RESULTS}")
    logger.info("="*60)

    # 创建处理器并执行
    processor = BatchOCRPPT(API_TOKEN)
    processor.process_folder(
        folder_path=IMAGE_FOLDER,
        output_ppt=OUTPUT_PPT,
        ppt_title=PPT_TITLE,
        save_results=SAVE_JSON_RESULTS
    )


if __name__ == "__main__":
    main()
