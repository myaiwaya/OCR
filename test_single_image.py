"""
单图OCR测试
测试单张图片的OCR识别功能
"""

import unittest
from unittest.mock import Mock, patch, MagicMock
import os
import tempfile
from pathlib import Path
from PIL import Image
from batch_ocr_ppt import OCRProcessor


class TestSingleImageOCR(unittest.TestCase):
    """单图OCR测试类"""

    def setUp(self):
        """测试前准备"""
        self.api_token = "test_token_12345"
        self.ocr_processor = OCRProcessor(self.api_token)

        # 创建临时测试图片
        self.temp_dir = tempfile.mkdtemp()
        self.test_image_path = os.path.join(self.temp_dir, "test_image.png")
        self._create_test_image()

    def tearDown(self):
        """测试后清理"""
        # 清理临时文件
        if os.path.exists(self.test_image_path):
            os.remove(self.test_image_path)
        os.rmdir(self.temp_dir)

    def _create_test_image(self):
        """创建一个简单的测试图片"""
        # 创建一个100x100的白色图片
        img = Image.new('RGB', (100, 100), color='white')
        img.save(self.test_image_path)

    @patch('batch_ocr_ppt.requests.post')
    @patch('batch_ocr_ppt.requests.get')
    def test_process_single_image_success(self, mock_get, mock_post):
        """测试成功处理单张图片"""
        # Mock API 响应
        mock_post_response = Mock()
        mock_post_response.json.return_value = {
            "task_id": "test_task_123",
            "status": "pending"
        }
        mock_post_response.raise_for_status = Mock()
        mock_post.return_value = mock_post_response

        # Mock 任务状态查询响应
        mock_get_response = Mock()
        mock_get_response.json.return_value = {
            "status": "success",
            "task_id": "test_task_123",
            "output": {
                "file_url": "https://example.com/result.md",
                "text": "这是测试文字内容"
            },
            "started_at": 1000,
            "completed_at": 2000
        }
        mock_get_response.raise_for_status = Mock()
        mock_get_response.text = "# 测试标题\n\n这是测试文字内容"
        mock_get.return_value = mock_get_response

        # 执行测试
        result = self.ocr_processor.process_image(self.test_image_path)

        # 验证结果
        self.assertIsNotNone(result)
        self.assertTrue(result.get("success"))
        self.assertEqual(result.get("task_id"), "test_task_123")
        self.assertEqual(result.get("image_path"), self.test_image_path)

    @patch('batch_ocr_ppt.requests.post')
    def test_process_image_file_not_found(self, mock_post):
        """测试处理不存在的图片文件"""
        non_existent_path = "/path/to/non_existent_image.jpg"

        result = self.ocr_processor.process_image(non_existent_path)

        # 应该返回失败结果
        self.assertIsNotNone(result)
        self.assertFalse(result.get("success"))
        self.assertIn("error", result)

    @patch('batch_ocr_ppt.requests.post')
    @patch('batch_ocr_ppt.requests.get')
    def test_process_image_task_failed(self, mock_get, mock_post):
        """测试OCR任务失败的情况"""
        # Mock API 响应
        mock_post_response = Mock()
        mock_post_response.json.return_value = {
            "task_id": "test_task_456",
            "status": "pending"
        }
        mock_post_response.raise_for_status = Mock()
        mock_post.return_value = mock_post_response

        # Mock 任务失败响应 - API返回错误
        mock_get_response = Mock()
        mock_get_response.json.return_value = {
            "status": "failed",
            "task_id": "test_task_456",
            "error": "OCR processing failed",
            "message": "Unknown error"
        }
        mock_get_response.raise_for_status = Mock()
        mock_get.return_value = mock_get_response

        # 执行测试 - 当API返回error字段时，会抛出异常并被捕获
        result = self.ocr_processor.process_image(self.test_image_path)

        # 验证结果
        self.assertIsNotNone(result)
        self.assertFalse(result.get("success"))
        # 由于异常被捕获，结果包含error信息但可能不包含task_id
        self.assertIn("error", result)

    @patch('batch_ocr_ppt.requests.post')
    def test_query_method(self, mock_post):
        """测试query方法"""
        # Mock API 响应
        mock_response = Mock()
        mock_response.json.return_value = {
            "task_id": "test_task_789",
            "status": "pending"
        }
        mock_response.raise_for_status = Mock()
        mock_post.return_value = mock_response

        # 执行测试
        result = self.ocr_processor.query(self.test_image_path)

        # 验证结果
        self.assertIsNotNone(result)
        self.assertIn("task_id", result)
        self.assertEqual(result["task_id"], "test_task_789")

        # 验证API调用
        mock_post.assert_called_once()


class TestRealImageOCR(unittest.TestCase):
    """真实图片OCR测试（需要有效的API Token）"""

    def setUp(self):
        """测试前准备"""
        # 从环境变量读取API Token
        self.api_token = os.environ.get('GITEE_AI_TOKEN', None)

        if self.api_token and self.api_token != "XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX":
            self.ocr_processor = OCRProcessor(self.api_token)
            self.skip_real_test = False
        else:
            self.skip_real_test = True

    @unittest.skipIf(
        os.environ.get('GITEE_AI_TOKEN') is None or
        os.environ.get('GITEE_AI_TOKEN') == "XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX",
        "需要设置有效的GITEE_AI_TOKEN环境变量才能运行真实API测试"
    )
    def test_real_image_ocr(self):
        """测试真实图片OCR（可选测试）"""
        # 创建一个测试图片
        temp_dir = tempfile.mkdtemp()
        test_image_path = os.path.join(temp_dir, "test_real.png")

        try:
            # 创建一个带文字的图片（实际应用中应该使用真实的测试图片）
            img = Image.new('RGB', (200, 100), color='white')
            img.save(test_image_path)

            # 执行OCR
            result = self.ocr_processor.process_image(test_image_path)

            # 验证结果
            self.assertIsNotNone(result)
            self.assertIn("success", result)

            if result.get("success"):
                print(f"\n真实OCR测试成功!")
                print(f"任务ID: {result.get('task_id')}")
            else:
                print(f"\n真实OCR测试失败: {result.get('error')}")

        finally:
            # 清理
            if os.path.exists(test_image_path):
                os.remove(test_image_path)
            os.rmdir(temp_dir)


def run_tests():
    """运行所有测试"""
    # 创建测试套件
    loader = unittest.TestLoader()
    suite = unittest.TestSuite()

    # 添加测试
    suite.addTests(loader.loadTestsFromTestCase(TestSingleImageOCR))
    suite.addTests(loader.loadTestsFromTestCase(TestRealImageOCR))

    # 运行测试
    runner = unittest.TextTestRunner(verbosity=2)
    result = runner.run(suite)

    return result


if __name__ == "__main__":
    print("=" * 70)
    print("单图OCR测试")
    print("=" * 70)
    print("\n提示:")
    print("- Mock测试: 使用模拟数据测试，不需要真实API")
    print("- 真实API测试: 需要设置环境变量 GITEE_AI_TOKEN")
    print(f"  当前GITEE_AI_TOKEN状态: {'已设置' if os.environ.get('GITEE_AI_TOKEN') else '未设置'}")
    print("\n运行方式:")
    print("  python test_single_image.py")
    print("  或")
    print("  GITEE_AI_TOKEN=your_token python test_single_image.py")
    print("=" * 70)
    print()

    # 运行测试
    result = run_tests()

    # 输出结果统计
    print("\n" + "=" * 70)
    print("测试结果统计:")
    print(f"  运行测试数: {result.testsRun}")
    print(f"  成功: {result.testsRun - len(result.failures) - len(result.errors)}")
    print(f"  失败: {len(result.failures)}")
    print(f"  错误: {len(result.errors)}")
    print(f"  跳过: {len(result.skipped)}")
    print("=" * 70)

    # 如果有失败或错误，返回非零退出码
    exit(0 if result.wasSuccessful() else 1)
