"""
测试脚本 - 测试PDF转Word转换器的基本功能
"""

import unittest
import os
import tempfile
from pdf_converter import PDFToWordConverter
from docx import Document
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter

class TestPDFConverter(unittest.TestCase):
    def setUp(self):
        """测试前准备"""
        self.converter = PDFToWordConverter()
        self.temp_dir = tempfile.mkdtemp()
    
    def create_test_pdf(self, filename):
        """创建测试用的PDF文件"""
        pdf_path = os.path.join(self.temp_dir, filename)
        
        # 使用reportlab创建简单的PDF文件
        c = canvas.Canvas(pdf_path, pagesize=letter)
        c.drawString(100, 750, "这是一个测试PDF文档")
        c.drawString(100, 730, "第一行测试文本")
        c.drawString(100, 710, "第二行测试文本")
        c.showPage()
        
        c.drawString(100, 750, "这是第二页内容")
        c.drawString(100, 730, "更多测试文本")
        c.save()
        
        return pdf_path
    
    def test_pdf_text_extraction(self):
        """测试PDF文本提取功能"""
        # 创建测试PDF
        pdf_path = self.create_test_pdf("test.pdf")
        
        # 提取文本
        text_content = self.converter.extract_text_from_pdf(pdf_path)
        
        # 验证结果
        self.assertIsInstance(text_content, list)
        self.assertGreater(len(text_content), 0)
        
        # 清理
        os.remove(pdf_path)
    
    def test_word_document_creation(self):
        """测试Word文档创建功能"""
        # 准备测试数据
        test_content = [
            {'page': 1, 'text': '这是第一页的内容'},
            {'page': 2, 'text': '这是第二页的内容'}
        ]
        
        word_path = os.path.join(self.temp_dir, "test_output.docx")
        
        # 创建Word文档
        self.converter.create_word_document(test_content, word_path)
        
        # 验证文件存在
        self.assertTrue(os.path.exists(word_path))
        
        # 验证文档内容
        doc = Document(word_path)
        self.assertGreater(len(doc.paragraphs), 0)
        
        # 清理
        os.remove(word_path)
    
    def test_file_validation(self):
        """测试文件验证功能"""
        # 测试空路径
        errors = self.converter.validate_files("", "")
        self.assertGreater(len(errors), 0)
        
        # 测试无效文件扩展名
        errors = self.converter.validate_files("test.txt", "output.txt")
        self.assertGreater(len(errors), 0)
        
        # 测试不存在的文件
        errors = self.converter.validate_files("nonexistent.pdf", "output.docx")
        self.assertGreater(len(errors), 0)
    
    def test_full_conversion_process(self):
        """测试完整转换流程"""
        # 创建测试PDF
        pdf_path = self.create_test_pdf("full_test.pdf")
        word_path = os.path.join(self.temp_dir, "full_test_output.docx")
        
        # 执行转换
        success = self.converter.convert_pdf_to_word(pdf_path, word_path)
        
        # 验证结果
        self.assertTrue(success)
        self.assertTrue(os.path.exists(word_path))
        
        # 验证Word文档内容
        doc = Document(word_path)
        self.assertGreater(len(doc.paragraphs), 0)
        
        # 清理
        os.remove(pdf_path)
        os.remove(word_path)

def run_tests():
    """运行所有测试"""
    print("=== PDF转Word转换器 测试 ===\n")
    
    # 创建测试套件
    suite = unittest.TestLoader().loadTestsFromTestCase(TestPDFConverter)
    
    # 运行测试
    runner = unittest.TextTestRunner(verbosity=2)
    result = runner.run(suite)
    
    # 输出结果摘要
    print(f"\n=== 测试完成 ===")
    print(f"运行测试数: {result.testsRun}")
    print(f"失败: {len(result.failures)}")
    print(f"错误: {len(result.errors)}")
    
    if result.failures:
        print("\n失败的测试:")
        for test, traceback in result.failures:
            print(f"  - {test}: {traceback}")
    
    if result.errors:
        print("\n错误的测试:")
        for test, traceback in result.errors:
            print(f"  - {test}: {traceback}")
    
    return result.wasSuccessful()

if __name__ == "__main__":
    success = run_tests()
    if not success:
        exit(1)