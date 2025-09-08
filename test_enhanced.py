"""测试增强版PDF转换器的效果"""

import os
import tempfile
from pdf_converter_enhanced import PDFToWordConverter
from docx import Document
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

def create_test_pdf_with_format():
    """创建包含格式的测试PDF"""
    temp_dir = tempfile.mkdtemp()
    pdf_path = os.path.join(temp_dir, "format_test.pdf")
    
    # 创建PDF
    c = canvas.Canvas(pdf_path, pagesize=letter)
    
    # 第一页 - 标题和正文
    c.setFont("Helvetica-Bold", 16)
    c.drawString(100, 750, "第一章 测试文档")
    
    c.setFont("Helvetica-Bold", 14) 
    c.drawString(100, 720, "1.1 测试段落")
    
    c.setFont("Helvetica", 12)
    c.drawString(100, 690, "这是第一个正文段落，用于测试文本提取和格式保持功能。")
    c.drawString(100, 670, "这里有一些连续的文本内容，应该被正确识别为段落。")
    
    c.setFont("Helvetica", 12)
    c.drawString(120, 640, "• 这是一个列表项")
    c.drawString(120, 620, "• 这是另一个列表项")
    c.drawString(140, 600, "- 这是缩进的子项")
    
    c.setFont("Helvetica-Oblique", 11)
    c.drawString(150, 570, '"这是一段引用文本，应该被识别为引用。"')
    
    c.showPage()
    
    # 第二页 - 更多内容
    c.setFont("Helvetica-Bold", 16)
    c.drawString(100, 750, "第二章 功能测试")
    
    c.setFont("Helvetica", 12)
    c.drawString(100, 720, "这一页包含了更复杂的内容结构：")
    
    c.drawString(100, 690, "1. 编号列表项目一")
    c.drawString(100, 670, "2. 编号列表项目二") 
    c.drawString(100, 650, "3. 编号列表项目三")
    
    c.setFont("Helvetica", 10)
    c.drawString(100, 620, "这里是小字体的备注信息，测试字体大小识别。")
    
    c.save()
    return pdf_path, temp_dir

def test_enhanced_converter():
    """测试增强版转换器"""
    print("=== 增强版PDF转Word转换器测试 ===\n")
    
    # 创建测试PDF
    print("1. 创建测试PDF文件...")
    pdf_path, temp_dir = create_test_pdf_with_format()
    
    # 初始化转换器
    converter = PDFToWordConverter()
    
    # 设置输出文件
    word_path = os.path.join(temp_dir, "enhanced_output.docx")
    
    # 进度回调函数
    def progress_callback(progress, message):
        print(f"   进度 {progress}%: {message}")
    
    try:
        print("2. 开始转换...")
        success = converter.convert_pdf_to_word(pdf_path, word_path, progress_callback)
        
        if success:
            print("3. 转换成功! 分析输出文档...")
            
            # 分析输出的Word文档
            doc = Document(word_path)
            print(f"   - 生成段落数: {len(doc.paragraphs)}")
            
            # 统计不同类型的内容
            heading_count = 0
            paragraph_count = 0
            
            for para in doc.paragraphs:
                if para.style.name.startswith('Heading'):
                    heading_count += 1
                else:
                    paragraph_count += 1
            
            print(f"   - 标题数量: {heading_count}")
            print(f"   - 段落数量: {paragraph_count}")
            
            # 显示前几个段落的内容
            print("\n4. 转换结果预览:")
            for i, para in enumerate(doc.paragraphs[:10]):
                if para.text.strip():
                    content_type = "标题" if para.style.name.startswith('Heading') else "段落"
                    print(f"   [{content_type}] {para.text[:50]}...")
            
            print(f"\n5. 输出文件保存在: {word_path}")
            print("   可以打开查看转换效果!")
            
        else:
            print("转换失败!")
            
    except Exception as e:
        print(f"转换出错: {str(e)}")
    
    finally:
        # 清理临时文件（可选）
        print(f"\n临时文件目录: {temp_dir}")
        print("测试完成后可手动删除临时文件")

def compare_with_old_version():
    """与旧版本对比"""
    print("\n=== 与原版本对比测试 ===")
    
    try:
        from pdf_converter import PDFToWordConverter as OldConverter
        
        pdf_path, temp_dir = create_test_pdf_with_format()
        
        # 旧版本转换
        old_converter = OldConverter()
        old_word_path = os.path.join(temp_dir, "old_output.docx")
        
        # 新版本转换
        new_converter = PDFToWordConverter()
        new_word_path = os.path.join(temp_dir, "new_output.docx")
        
        print("转换中...")
        old_converter.convert_pdf_to_word(pdf_path, old_word_path)
        new_converter.convert_pdf_to_word(pdf_path, new_word_path)
        
        # 对比结果
        old_doc = Document(old_word_path)
        new_doc = Document(new_word_path)
        
        print(f"旧版本段落数: {len(old_doc.paragraphs)}")
        print(f"新版本段落数: {len(new_doc.paragraphs)}")
        
        print(f"旧版本输出: {old_word_path}")
        print(f"新版本输出: {new_word_path}")
        
    except ImportError:
        print("原版本转换器不可用，跳过对比测试")

if __name__ == "__main__":
    test_enhanced_converter()
    compare_with_old_version()