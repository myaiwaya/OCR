"""
使用示例

这个文件展示了如何在代码中使用批量 OCR 和 PPT 生成功能
"""

from batch_ocr_ppt import BatchOCRPPT

# 示例 1: 基本使用
def example_basic():
    """基本使用示例"""
    # 替换为你的 API Token
    api_token = "your_api_token_here"

    # 创建处理器
    processor = BatchOCRPPT(api_token)

    # 处理文件夹
    processor.process_folder(
        folder_path="path/to/your/images",
        output_ppt="result.pptx",
        ppt_title="我的 OCR 识别结果"
    )


# 示例 2: 自定义处理
def example_custom():
    """自定义处理示例"""
    from batch_ocr_ppt import OCRProcessor, PPTGenerator
    from pathlib import Path

    # 替换为你的 API Token
    api_token = "your_api_token_here"

    # 创建 OCR 处理器
    ocr = OCRProcessor(api_token)

    # 创建 PPT 生成器
    ppt = PPTGenerator()

    # 添加标题页
    ppt.add_title_slide("自定义 PPT", "这是一个自定义的示例")

    # 处理单张图片
    image_path = "path/to/image.jpg"
    result = ocr.process_image(image_path)

    if result and result.get("success"):
        # 提取文字（这里需要根据实际 API 返回格式调整）
        text = "这里是识别的文字内容"

        # 添加到 PPT
        ppt.add_content_slide(
            title="图片 1",
            content=text,
            image_path=image_path
        )

    # 保存 PPT
    ppt.save("custom_result.pptx")


# 示例 3: 处理特定图片列表
def example_specific_images():
    """处理特定图片列表"""
    from batch_ocr_ppt import OCRProcessor, PPTGenerator

    api_token = "your_api_token_here"

    # 指定要处理的图片
    image_list = [
        "image1.jpg",
        "image2.png",
        "image3.jpg"
    ]

    ocr = OCRProcessor(api_token)
    ppt = PPTGenerator()

    ppt.add_title_slide("特定图片处理", f"共 {len(image_list)} 张图片")

    for idx, image_path in enumerate(image_list, 1):
        print(f"处理图片 {idx}/{len(image_list)}: {image_path}")

        result = ocr.process_image(image_path)

        if result and result.get("success"):
            # 这里添加提取文字和生成幻灯片的逻辑
            pass

    ppt.save("specific_images.pptx")


if __name__ == "__main__":
    print("请查看代码中的示例函数，并根据需要修改后运行")
    print("\n可用的示例:")
    print("1. example_basic() - 基本使用")
    print("2. example_custom() - 自定义处理")
    print("3. example_specific_images() - 处理特定图片列表")

    # 取消注释以运行示例
    # example_basic()
