"""
处理企业审计OCR数据的专用脚本
"""

from clean_ocr_results import OCRResultProcessor

# 用户提供的完整OCR数据
ocr_data = [
  {
    "image_path": "C:\\Users\\15635\\Desktop\\企业审计文曦\\1\\IMG_20250522_204759.jpg",
    "task_id": "3YTCLHYZIKEFW6T2CPC2WUUPOJL5AMO7",
    "result": {
      "task_id": "3YTCLHYZIKEFW6T2CPC2WUUPOJL5AMO7",
      "output": {
        "segments": [
          {
            "index": 0,
            "content": "审计署企业司 文曦\n\n13810821560\n\n## 企业大数据审计简介\n\n2025年5月15日"
          }
        ]
      },
      "status": "success"
    },
    "success": True
  },
  {
    "image_path": "C:\\Users\\15635\\Desktop\\企业审计文曦\\1\\IMG_20250522_204802.jpg",
    "task_id": "SLHUQV8XXNMEAYVGDMM54BKHZBEIAV3S",
    "result": {
      "task_id": "SLHUQV8XXNMEAYVGDMM54BKHZBEIAV3S",
      "output": {
        "segments": [
          {
            "index": 0,
            "content": "## 目录 CONTENTS\n\nA 企业审计简介  \n  \nB 企业大数据审计  \n  \nC 企业审计数据采集和标准化  \n  \nD 企业大数据审计分析方法  \n  \nE 企业大数据审计分析案例"
          }
        ]
      },
      "status": "success"
    },
    "success": True
  }
]

def main():
    print("="*80)
    print("企业审计OCR数据清理工具")
    print("="*80)

    processor = OCRResultProcessor()

    output_ppt = "enterprise_audit_cleaned.pptx"
    ppt_title = "企业大数据审计简介 - 文曦"

    print(f"\n开始处理 {len(ocr_data)} 条OCR结果...")

    result_path = processor.process_json_data(
        json_data=ocr_data,
        output_ppt=output_ppt,
        ppt_title=ppt_title
    )

    print(f"\n✅ 处理完成！")
    print(f"📄 PPT文件: {result_path}")
    print(f"📝 文本文件: {result_path.replace('.pptx', '_cleaned.txt')}")
    print(f"📊 JSON文件: {result_path.replace('.pptx', '_cleaned.json')}")


if __name__ == "__main__":
    main()
