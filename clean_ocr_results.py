"""
OCR结果清理和格式化工具
处理OCR识别结果，清理文本并生成格式化的PPT
"""

import json
import re
from pathlib import Path
from typing import List, Dict
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
import logging
from datetime import datetime
from html.parser import HTMLParser
import io

# 配置日志
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)


class HTMLTextExtractor(HTMLParser):
    """HTML文本提取器，移除HTML标签保留纯文本"""

    def __init__(self):
        super().__init__()
        self.text_parts = []
        self.in_table = False

    def handle_starttag(self, tag, attrs):
        if tag == 'table':
            self.in_table = True
            self.text_parts.append('\n')

    def handle_endtag(self, tag):
        if tag == 'table':
            self.in_table = False
            self.text_parts.append('\n')
        elif tag in ['tr', 'p', 'div']:
            self.text_parts.append('\n')

    def handle_data(self, data):
        cleaned = data.strip()
        if cleaned:
            self.text_parts.append(cleaned)
            if not self.in_table:
                self.text_parts.append(' ')

    def get_text(self):
        text = ''.join(self.text_parts)
        # 清理多余的空白和换行
        text = re.sub(r'\n\s*\n+', '\n\n', text)
        text = re.sub(r' +', ' ', text)
        return text.strip()


class OCRResultCleaner:
    """OCR结果清理器"""

    @staticmethod
    def extract_text_from_segment(segment: Dict) -> str:
        """从segment中提取纯文本"""
        content = segment.get('content', '')

        # 如果内容包含HTML标签，使用HTMLParser提取
        if '<' in content and '>' in content:
            parser = HTMLTextExtractor()
            parser.feed(content)
            text = parser.get_text()
        else:
            text = content

        # 清理markdown图片链接
        text = re.sub(r'<div[^>]*>.*?</div>', '', text, flags=re.DOTALL)
        text = re.sub(r'!\[.*?\]\(.*?\)', '', text)

        # 清理多余的空白
        text = re.sub(r'\n\s*\n+', '\n\n', text)
        text = re.sub(r' +', ' ', text)

        return text.strip()

    @staticmethod
    def clean_ocr_result(ocr_data: Dict) -> Dict:
        """清理单个OCR结果"""
        cleaned = {
            'image_path': ocr_data.get('image_path', ''),
            'task_id': ocr_data.get('task_id', ''),
            'success': ocr_data.get('success', False),
            'text_content': ''
        }

        if not cleaned['success']:
            return cleaned

        # 提取segments中的文本
        result = ocr_data.get('result', {})
        output = result.get('output', {})
        segments = output.get('segments', [])

        text_parts = []
        for segment in segments:
            text = OCRResultCleaner.extract_text_from_segment(segment)
            if text:
                text_parts.append(text)

        cleaned['text_content'] = '\n\n'.join(text_parts)

        return cleaned


class CleanedPPTGenerator:
    """清理后的PPT生成器"""

    def __init__(self, theme: str = 'default'):
        self.prs = Presentation()
        # 设置幻灯片尺寸为 16:9
        self.prs.slide_width = Inches(13.333)
        self.prs.slide_height = Inches(7.5)
        self.theme = theme

    def add_title_slide(self, title: str, subtitle: str = ""):
        """添加标题幻灯片"""
        slide_layout = self.prs.slide_layouts[0]
        slide = self.prs.slides.add_slide(slide_layout)

        title_shape = slide.shapes.title
        subtitle_shape = slide.placeholders[1]

        title_shape.text = title
        subtitle_shape.text = subtitle

        # 设置标题格式
        title_shape.text_frame.paragraphs[0].font.size = Pt(44)
        title_shape.text_frame.paragraphs[0].font.bold = True
        title_shape.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)

        logger.info(f"添加标题幻灯片: {title}")

    def add_content_slide(self, slide_number: int, content: str,
                         total_slides: int = 0):
        """添加内容幻灯片"""
        # 使用空白布局
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)

        # 添加页码标题
        title_text = f"第 {slide_number} 页"
        if total_slides > 0:
            title_text += f" / 共 {total_slides} 页"

        left = Inches(0.5)
        top = Inches(0.3)
        width = Inches(12.333)
        height = Inches(0.6)

        title_box = slide.shapes.add_textbox(left, top, width, height)
        title_frame = title_box.text_frame
        title_frame.text = title_text

        # 设置标题格式
        title_paragraph = title_frame.paragraphs[0]
        title_paragraph.font.size = Pt(24)
        title_paragraph.font.bold = True
        title_paragraph.font.color.rgb = RGBColor(0, 51, 102)
        title_paragraph.alignment = PP_ALIGN.LEFT

        # 添加分隔线（用形状模拟）
        line_top = Inches(1.0)

        # 添加内容
        content_left = Inches(0.5)
        content_top = Inches(1.2)
        content_width = Inches(12.333)
        content_height = Inches(6)

        content_box = slide.shapes.add_textbox(content_left, content_top,
                                               content_width, content_height)
        content_frame = content_box.text_frame
        content_frame.word_wrap = True
        content_frame.text = content

        # 设置内容格式
        for paragraph in content_frame.paragraphs:
            paragraph.font.size = Pt(16)
            paragraph.font.name = 'Microsoft YaHei'
            paragraph.space_after = Pt(12)

            # 检测是否为标题（##开头）
            if paragraph.text.startswith('##'):
                paragraph.font.size = Pt(22)
                paragraph.font.bold = True
                paragraph.font.color.rgb = RGBColor(0, 51, 102)
            # 检测是否为子标题（以数字开头或特殊标记）
            elif re.match(r'^\d+[.、]|^[一二三四五六七八九十]+[、.]', paragraph.text):
                paragraph.font.size = Pt(18)
                paragraph.font.bold = True
                paragraph.font.color.rgb = RGBColor(51, 51, 51)

        logger.info(f"添加内容幻灯片: 第 {slide_number} 页")

    def save(self, output_path: str):
        """保存PPT"""
        self.prs.save(output_path)
        logger.info(f"PPT 已保存: {output_path}")


class OCRResultProcessor:
    """OCR结果处理主类"""

    def __init__(self):
        self.cleaner = OCRResultCleaner()

    def process_json_file(self, json_path: str, output_ppt: str = None,
                         ppt_title: str = "企业审计培训材料") -> str:
        """
        处理JSON文件并生成清理后的PPT

        Args:
            json_path: JSON文件路径
            output_ppt: 输出PPT文件名
            ppt_title: PPT标题

        Returns:
            输出PPT的路径
        """
        logger.info(f"读取JSON文件: {json_path}")

        # 读取JSON数据
        with open(json_path, 'r', encoding='utf-8') as f:
            ocr_data = json.load(f)

        if not isinstance(ocr_data, list):
            ocr_data = [ocr_data]

        logger.info(f"共有 {len(ocr_data)} 条OCR结果")

        # 清理所有结果
        cleaned_results = []
        for idx, data in enumerate(ocr_data, 1):
            logger.info(f"清理第 {idx}/{len(ocr_data)} 条结果")
            cleaned = self.cleaner.clean_ocr_result(data)
            cleaned_results.append(cleaned)

        # 生成PPT
        ppt_generator = CleanedPPTGenerator()

        # 添加标题页
        subtitle = f"共 {len(cleaned_results)} 页\n处理时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
        ppt_generator.add_title_slide(ppt_title, subtitle)

        # 添加内容页
        for idx, result in enumerate(cleaned_results, 1):
            if result['success'] and result['text_content']:
                ppt_generator.add_content_slide(
                    slide_number=idx,
                    content=result['text_content'],
                    total_slides=len(cleaned_results)
                )
            else:
                # 处理失败的情况
                error_content = "未能识别到有效内容"
                ppt_generator.add_content_slide(
                    slide_number=idx,
                    content=error_content,
                    total_slides=len(cleaned_results)
                )

        # 保存PPT
        if output_ppt is None:
            output_ppt = f"cleaned_ppt_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pptx"

        ppt_generator.save(output_ppt)

        # 保存清理后的文本
        text_output = output_ppt.replace('.pptx', '_cleaned.txt')
        self._save_cleaned_text(cleaned_results, text_output)

        logger.info(f"\n{'='*60}")
        logger.info(f"处理完成!")
        logger.info(f"PPT 文件: {output_ppt}")
        logger.info(f"文本文件: {text_output}")
        logger.info(f"{'='*60}")

        return output_ppt

    def process_json_data(self, json_data: List[Dict], output_ppt: str = None,
                         ppt_title: str = "企业审计培训材料") -> str:
        """
        直接处理JSON数据（列表或字典）并生成清理后的PPT

        Args:
            json_data: JSON数据（列表或字典）
            output_ppt: 输出PPT文件名
            ppt_title: PPT标题

        Returns:
            输出PPT的路径
        """
        if not isinstance(json_data, list):
            json_data = [json_data]

        logger.info(f"处理 {len(json_data)} 条OCR结果")

        # 清理所有结果
        cleaned_results = []
        for idx, data in enumerate(json_data, 1):
            logger.info(f"清理第 {idx}/{len(json_data)} 条结果")
            cleaned = self.cleaner.clean_ocr_result(data)
            cleaned_results.append(cleaned)

        # 生成PPT
        ppt_generator = CleanedPPTGenerator()

        # 添加标题页
        subtitle = f"共 {len(cleaned_results)} 页\n处理时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
        ppt_generator.add_title_slide(ppt_title, subtitle)

        # 添加内容页
        for idx, result in enumerate(cleaned_results, 1):
            if result['success'] and result['text_content']:
                ppt_generator.add_content_slide(
                    slide_number=idx,
                    content=result['text_content'],
                    total_slides=len(cleaned_results)
                )
            else:
                error_content = "未能识别到有效内容"
                ppt_generator.add_content_slide(
                    slide_number=idx,
                    content=error_content,
                    total_slides=len(cleaned_results)
                )

        # 保存PPT
        if output_ppt is None:
            output_ppt = f"cleaned_ppt_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pptx"

        ppt_generator.save(output_ppt)

        # 保存清理后的文本
        text_output = output_ppt.replace('.pptx', '_cleaned.txt')
        self._save_cleaned_text(cleaned_results, text_output)

        # 保存清理后的JSON
        json_output = output_ppt.replace('.pptx', '_cleaned.json')
        with open(json_output, 'w', encoding='utf-8') as f:
            json.dump(cleaned_results, f, ensure_ascii=False, indent=2)
        logger.info(f"清理后的JSON已保存: {json_output}")

        logger.info(f"\n{'='*60}")
        logger.info(f"处理完成!")
        logger.info(f"PPT 文件: {output_ppt}")
        logger.info(f"文本文件: {text_output}")
        logger.info(f"JSON 文件: {json_output}")
        logger.info(f"{'='*60}")

        return output_ppt

    def _save_cleaned_text(self, cleaned_results: List[Dict], output_path: str):
        """保存清理后的纯文本"""
        with open(output_path, 'w', encoding='utf-8') as f:
            f.write("=" * 80 + "\n")
            f.write("企业审计培训材料 - OCR识别文本\n")
            f.write(f"生成时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write("=" * 80 + "\n\n")

            for idx, result in enumerate(cleaned_results, 1):
                f.write(f"\n{'='*80}\n")
                f.write(f"第 {idx} 页\n")
                f.write(f"{'='*80}\n\n")

                if result['success'] and result['text_content']:
                    f.write(result['text_content'])
                else:
                    f.write("未能识别到有效内容")

                f.write("\n\n")

        logger.info(f"清理后的文本已保存: {output_path}")


def main():
    """主函数"""
    import argparse

    parser = argparse.ArgumentParser(description='清理OCR结果并生成格式化的PPT')
    parser.add_argument('input', help='输入JSON文件路径')
    parser.add_argument('-o', '--output', help='输出PPT文件名', default=None)
    parser.add_argument('-t', '--title', help='PPT标题', default='企业审计培训材料')

    args = parser.parse_args()

    # 创建处理器并执行
    processor = OCRResultProcessor()
    processor.process_json_file(
        json_path=args.input,
        output_ppt=args.output,
        ppt_title=args.title
    )


if __name__ == "__main__":
    main()
