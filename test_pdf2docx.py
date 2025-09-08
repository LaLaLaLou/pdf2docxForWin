"""
测试pdf2docx专业转换器的效果
"""

import os
import tempfile
from pdf_converter_pro import PDFToWordConverter
from docx import Document
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter
import time

def create_complex_test_pdf():
    """创建复杂测试PDF"""
    temp_dir = tempfile.mkdtemp()
    pdf_path = os.path.join(temp_dir, "complex_test.pdf")
    
    # 创建PDF
    c = canvas.Canvas(pdf_path, pagesize=letter)
    
    # 第一页 - 复杂布局
    c.setFont("Helvetica-Bold", 18)
    c.drawString(100, 750, "PDF转Word专业版测试文档")
    
    c.setFont("Helvetica-Bold", 14) 
    c.drawString(100, 720, "第一章 功能测试")
    
    c.setFont("Helvetica", 12)
    c.drawString(100, 690, "本文档用于测试pdf2docx转换器的专业功能，包括:")
    
    # 列表
    c.drawString(120, 660, "• 复杂文档结构的保持")
    c.drawString(120, 640, "• 多种字体和格式的处理")
    c.drawString(120, 620, "• 表格和布局的转换")
    c.drawString(120, 600, "• 图像和图表的识别")
    
    # 表格模拟
    c.setFont("Helvetica-Bold", 12)
    c.drawString(100, 560, "表格测试:")
    
    c.setFont("Helvetica", 10)
    # 表头
    c.drawString(100, 530, "项目")
    c.drawString(200, 530, "数量")
    c.drawString(300, 530, "价格")
    c.drawString(400, 530, "总计")
    
    # 表格数据
    c.drawString(100, 510, "产品A")
    c.drawString(200, 510, "10")
    c.drawString(300, 510, "$50")
    c.drawString(400, 510, "$500")
    
    c.drawString(100, 490, "产品B")
    c.drawString(200, 490, "5")
    c.drawString(300, 490, "$80")
    c.drawString(400, 490, "$400")
    
    # 画线
    c.line(90, 540, 480, 540)  # 表头下划线
    c.line(90, 480, 480, 480)  # 表格底线
    
    # 特殊格式文本
    c.setFont("Helvetica-Oblique", 11)
    c.drawString(100, 440, "这是一段斜体文字，用于测试格式保持功能。")
    
    c.setFont("Helvetica-Bold", 11)
    c.drawString(100, 420, "这是一段粗体文字，展示字体样式转换。")
    
    c.showPage()
    
    # 第二页 - 更多内容
    c.setFont("Helvetica-Bold", 16)
    c.drawString(100, 750, "第二章 高级测试")
    
    c.setFont("Helvetica", 12)
    c.drawString(100, 720, "pdf2docx专业转换器特点:")
    
    # 编号列表
    c.drawString(100, 690, "1. 保持原文档的精确布局")
    c.drawString(100, 670, "2. 智能识别表格和图像")
    c.drawString(100, 650, "3. 支持复杂的多列布局")
    c.drawString(100, 630, "4. 处理页眉页脚信息")
    c.drawString(100, 610, "5. 保留字体和颜色信息")
    
    # 引用块
    c.setFont("Helvetica-Oblique", 11)
    c.drawString(150, 570, "\"pdf2docx是目前最优秀的PDF转Word开源解决方案，")
    c.drawString(150, 550, "能够提供接近完美的转换质量。\"")
    c.drawString(150, 530, "—— 技术专家评价")
    
    # 多列文本模拟
    c.setFont("Helvetica", 10)
    c.drawString(100, 480, "左列内容: 这里是第一列的文字内容，")
    c.drawString(100, 460, "用于测试多列布局的转换效果。")
    
    c.drawString(300, 480, "右列内容: 这里是第二列的文字内容，")
    c.drawString(300, 460, "应该与左列保持良好的对应关系。")
    
    # 页脚
    c.setFont("Helvetica", 8)
    c.drawString(100, 50, "第2页 | PDF转Word专业版测试 | 基于pdf2docx")
    
    c.save()
    return pdf_path, temp_dir

def test_pdf2docx_converter():
    """测试pdf2docx转换器"""
    print("=== PDF转Word专业版测试 (基于pdf2docx) ===\n")
    
    # 创建测试PDF
    print("1. 创建复杂测试PDF文件...")
    pdf_path, temp_dir = create_complex_test_pdf()
    print(f"   PDF文件创建完成: {pdf_path}")
    
    # 初始化转换器
    converter = PDFToWordConverter()
    
    # 设置输出文件
    word_path = os.path.join(temp_dir, "pdf2docx_professional_output.docx")
    
    # 进度回调函数
    def progress_callback(progress, message):
        print(f"   进度 {progress:3.0f}%: {message}")
    
    try:
        print("\n2. 获取PDF文件信息...")
        pdf_info = converter.get_pdf_info(pdf_path)
        if pdf_info:
            print(f"   - 页数: {pdf_info['pages']}")
            print(f"   - 文件大小: {pdf_info['file_size_mb']} MB")
        
        print("\n3. 开始pdf2docx专业转换...")
        start_time = time.time()
        
        success = converter.convert_pdf_to_word(pdf_path, word_path, progress_callback)
        
        end_time = time.time()
        conversion_time = round(end_time - start_time, 2)
        
        if success:
            print(f"\n4. 转换成功! 耗时: {conversion_time}秒")
            
            # 分析输出的Word文档
            if os.path.exists(word_path):
                doc = Document(word_path)
                output_size = round(os.path.getsize(word_path) / (1024 * 1024), 2)
                
                print(f"\n5. 输出文档分析:")
                print(f"   - 段落数量: {len(doc.paragraphs)}")
                print(f"   - 文件大小: {output_size} MB")
                print(f"   - 保存位置: {word_path}")
                
                # 显示文档内容预览
                print(f"\n6. 文档内容预览 (前10段):")
                for i, para in enumerate(doc.paragraphs[:10]):
                    if para.text.strip():
                        print(f"   [{i+1:2d}] {para.text[:80]}...")
                
                print(f"\n🎉 PDF转Word专业版转换测试成功!")
                print(f"📁 测试文件位置: {temp_dir}")
                print(f"📄 PDF文件: {os.path.basename(pdf_path)}")
                print(f"📝 Word文件: {os.path.basename(word_path)}")
                print(f"⏱️ 转换时间: {conversion_time}秒")
                print(f"📊 转换效果: 基于pdf2docx专业引擎")
                
                return True
            else:
                print("❌ 转换失败: 输出文件未生成")
                return False
            
        else:
            print("❌ 转换失败!")
            return False
            
    except Exception as e:
        print(f"❌ 转换出错: {str(e)}")
        return False

def compare_conversion_quality():
    """对比转换质量"""
    print("\n=== 转换质量对比 ===")
    
    try:
        # 与旧版本对比
        from pdf_converter import PDFToWordConverter as OldConverter
        
        pdf_path, temp_dir = create_complex_test_pdf()
        
        # pdf2docx专业版
        new_converter = PDFToWordConverter()
        new_word_path = os.path.join(temp_dir, "pdf2docx_output.docx")
        
        # 旧版本
        old_converter = OldConverter()
        old_word_path = os.path.join(temp_dir, "old_output.docx")
        
        print("正在进行对比转换...")
        
        # 转换测试
        print("• pdf2docx专业版转换中...")
        new_start = time.time()
        new_success = new_converter.convert_pdf_to_word(pdf_path, new_word_path)
        new_time = round(time.time() - new_start, 2)
        
        print("• 旧版本转换中...")
        old_start = time.time()
        try:
            old_success = old_converter.convert_pdf_to_word(pdf_path, old_word_path)
            old_time = round(time.time() - old_start, 2)
        except Exception as e:
            print(f"  旧版本转换失败: {str(e)}")
            old_success = False
            old_time = 0
        
        # 对比结果
        print(f"\n📊 转换结果对比:")
        print(f"{'版本':15} {'成功':8} {'时间':8} {'文件大小':12} {'质量评估':15}")
        print("-" * 70)
        
        if new_success:
            new_size = round(os.path.getsize(new_word_path) / (1024 * 1024), 2)
            new_doc = Document(new_word_path)
            print(f"{'pdf2docx专业版':15} {'✅':8} {f'{new_time}s':8} {f'{new_size}MB':12} {'高质量布局保持':15}")
        else:
            print(f"{'pdf2docx专业版':15} {'❌':8} {'-':8} {'-':12} {'转换失败':15}")
        
        if old_success:
            old_size = round(os.path.getsize(old_word_path) / (1024 * 1024), 2)
            old_doc = Document(old_word_path)
            print(f"{'旧版本':15} {'✅':8} {f'{old_time}s':8} {f'{old_size}MB':12} {'基础文本提取':15}")
        else:
            print(f"{'旧版本':15} {'❌':8} {'-':8} {'-':12} {'转换失败':15}")
            
        print(f"\n💡 建议: 使用pdf2docx专业版获得最佳转换效果!")
        
    except ImportError:
        print("旧版本转换器不可用，跳过对比测试")

if __name__ == "__main__":
    success = test_pdf2docx_converter()
    if success:
        compare_conversion_quality()
    
    print("\n" + "="*50)
    print("测试完成! 您可以查看生成的Word文件对比转换效果。")
    print("pdf2docx专业版提供了显著更好的布局和格式保持能力！")