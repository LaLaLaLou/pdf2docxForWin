"""PDF转Word核心转换模块 - 增强版"""

import os
import re
from PyPDF2 import PdfReader
from docx import Document
from docx.shared import Inches, Pt, RGBColor
import logging

class PDFToWordConverter:
    def __init__(self):
        self.setup_logging()
        
    def setup_logging(self):
        """设置日志配置"""
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s'
        )
        self.logger = logging.getLogger(__name__)
    
    def analyze_text_structure(self, text):
        """分析文本结构和格式"""
        lines = text.split('\n')
        structured_content = []
        
        for line in lines:
            line = line.strip()
            if not line:
                continue
                
            # 判断文本类型
            content_type = self._detect_content_type(line)
            structured_content.append({
                'text': line,
                'type': content_type,
                'indent': self._detect_indent_from_text(line)
            })
        
        return structured_content
    
    def _detect_content_type(self, line):
        """检测内容类型"""
        # 标题模式检测
        if re.match(r'^[\d一二三四五六七八九十\u3001\uff08\uff09\u300a\u300b\u201c\u201d]{1,50}$', line) and len(line) < 50:
            if any(keyword in line for keyword in ['章', '节', '部分', '附录']):
                return 'heading'
            elif len(line) < 30 and not line.endswith('。'):
                return 'subtitle'
        
        # 列表项检测
        if re.match(r'^[\d\u2022\u25cf\-\*\u00b7]|^\([\d\w]\)|^[\d]+[\.\uff0e]', line):
            return 'list_item'
        
        # 引用或特殊内容
        if line.startswith('"') or line.startswith('"') or line.startswith('「'):
            return 'quote'
            
        # 正文段落
        return 'paragraph'
    
    def _detect_indent_from_text(self, text):
        """从文本内容检测缩进级别"""
        # 基于内容特征判断缩进
        if text.startswith(('    ', '\t')):
            return 2
        elif text.startswith(('  ', '　')):
            return 1
        return 0

    def extract_text_from_pdf(self, pdf_path):
        """从PDF文件中提取文本并分析结构"""
        try:
            reader = PdfReader(pdf_path)
            text_content = []
            
            for page_num, page in enumerate(reader.pages):
                try:
                    # 提取原始文本
                    raw_text = page.extract_text()
                    
                    if raw_text.strip():
                        # 清理和优化文本
                        cleaned_text = self._clean_text(raw_text)
                        
                        # 分析文本结构
                        structured_content = self.analyze_text_structure(cleaned_text)
                        
                        text_content.append({
                            'page': page_num + 1,
                            'raw_text': raw_text,
                            'cleaned_text': cleaned_text,
                            'structured_content': structured_content
                        })
                        
                        self.logger.info(f"已处理第 {page_num + 1} 页 - 提取内容: {len(structured_content)} 个元素")
                    
                except Exception as e:
                    self.logger.warning(f"第 {page_num + 1} 页处理失败: {str(e)}")
                    # 添加空页面记录
                    text_content.append({
                        'page': page_num + 1,
                        'raw_text': '',
                        'cleaned_text': '',
                        'structured_content': [],
                        'error': str(e)
                    })
                    continue
            
            return text_content
            
        except Exception as e:
            self.logger.error(f"PDF读取失败: {str(e)}")
            raise Exception(f"PDF文件读取失败: {str(e)}")
    
    def _clean_text(self, raw_text):
        """清理和优化PDF提取的文本"""
        # 删除多余的空白字符
        text = re.sub(r'\s+', ' ', raw_text)
        
        # 修复断行问题
        text = re.sub(r'(\w)-\s*\n\s*(\w)', r'\1\2', text)
        
        # 修复中文断行
        text = re.sub(r'([\u4e00-\u9fa5])\s*\n\s*([\u4e00-\u9fa5])', r'\1\2', text)
        
        # 保留正常的段落分隔
        text = re.sub(r'\n\s*\n', '\n\n', text)
        
        # 删除开头和结尾的空白
        text = text.strip()
        
        return text

    def create_word_document(self, text_content, output_path):
        """创建增强版Word文档，保持格式和结构"""
        try:
            doc = Document()
            
            # 设置文档样式
            self._setup_document_styles(doc)
            
            # 添加文档标题
            title = doc.add_heading('PDF转换文档', 0)
            
            # 处理每个页面
            for page_idx, page_content in enumerate(text_content):
                page_num = page_content['page']
                
                # 检查是否有错误
                if 'error' in page_content:
                    self._add_error_page(doc, page_num, page_content['error'])
                    continue
                
                # 添加页面标题
                doc.add_heading(f'第 {page_num} 页', level=1)
                
                # 处理结构化内容
                structured_content = page_content.get('structured_content', [])
                
                if not structured_content:
                    # 如果没有结构化内容，使用原始文本
                    raw_text = page_content.get('raw_text', '')
                    if raw_text.strip():
                        self._add_simple_content(doc, raw_text)
                    else:
                        para = doc.add_paragraph('[此页无文本内容或无法识别]')
                        self._set_gray_style(para)
                else:
                    # 使用结构化内容
                    self._add_structured_content(doc, structured_content)
                
                # 添加分页符（除了最后一页）
                if page_idx < len(text_content) - 1:
                    doc.add_page_break()
            
            # 添加文档尾部信息
            self._add_document_footer(doc)
            
            # 保存文档
            doc.save(output_path)
            self.logger.info(f"Word文档已保存到: {output_path}")
            
        except Exception as e:
            self.logger.error(f"Word文档创建失败: {str(e)}")
            raise Exception(f"Word文档创建失败: {str(e)}")
    
    def _setup_document_styles(self, doc):
        """设置文档基本样式"""
        try:
            # 设置默认字体和段落格式
            style = doc.styles['Normal']
            font = style.font
            font.name = '宋体'
            font.size = Pt(12)
            
            # 设置段落格式
            paragraph_format = style.paragraph_format
            paragraph_format.space_after = Pt(6)
            
            self.logger.info("文档样式设置完成")
            
        except Exception as e:
            self.logger.warning(f"样式设置警告: {str(e)}")
    
    def _add_structured_content(self, doc, structured_content):
        """添加结构化内容到文档"""
        for item in structured_content:
            text = item['text']
            content_type = item['type']
            indent = item.get('indent', 0)
            
            try:
                if content_type == 'heading':
                    # 标题
                    doc.add_heading(text, level=2)
                    
                elif content_type == 'subtitle':
                    # 副标题 - 使用粗体段落
                    para = doc.add_paragraph(text)
                    if para.runs:
                        para.runs[0].bold = True
                        para.runs[0].font.size = Pt(14)
                    
                elif content_type == 'quote':
                    # 引用 - 使用斜体和缩进
                    para = doc.add_paragraph(text)
                    if para.runs:
                        para.runs[0].italic = True
                        para.runs[0].font.color.rgb = RGBColor(102, 102, 102)
                    para.paragraph_format.left_indent = Inches(0.5)
                    
                elif content_type == 'list_item':
                    # 列表项 - 使用缩进
                    para = doc.add_paragraph(text)
                    if indent > 0:
                        para.paragraph_format.left_indent = Inches(0.25 + indent * 0.25)
                    else:
                        para.paragraph_format.left_indent = Inches(0.25)
                        
                else:
                    # 正文段落
                    para = doc.add_paragraph(text)
                    if indent > 0:
                        para.paragraph_format.left_indent = Inches(indent * 0.25)
                        
            except Exception as e:
                # 如果添加失败，使用默认样式
                self.logger.warning(f"添加内容失败: {str(e)}，使用默认样式")
                doc.add_paragraph(text)
    
    def _add_simple_content(self, doc, raw_text):
        """添加简单内容（当结构化分析失败时使用）"""
        # 按段落分割
        paragraphs = raw_text.split('\n\n')
        for paragraph in paragraphs:
            if paragraph.strip():
                # 简单检测是否为标题
                if len(paragraph.strip()) < 50 and not paragraph.strip().endswith('。'):
                    doc.add_heading(paragraph.strip(), level=3)
                else:
                    doc.add_paragraph(paragraph.strip())
    
    def _add_error_page(self, doc, page_num, error_message):
        """添加错误页面信息"""
        doc.add_heading(f'第 {page_num} 页 - 处理错误', level=2)
        para = doc.add_paragraph(f"错误信息：{error_message}")
        self._set_gray_style(para)
    
    def _add_document_footer(self, doc):
        """添加文档尾部信息"""
        doc.add_paragraph()  # 空行
        footer = doc.add_paragraph('——————————————')
        self._set_gray_style(footer)
        
        info = doc.add_paragraph('本文档由PDF转换器生成，格式已优化。')
        self._set_gray_style(info)
    
    def _set_gray_style(self, paragraph):
        """设置灰色样式"""
        if paragraph.runs:
            paragraph.runs[0].font.color.rgb = RGBColor(128, 128, 128)
            paragraph.runs[0].italic = True
    
    def convert_pdf_to_word(self, pdf_path, word_path, progress_callback=None):
        """
        将PDF转换为Word文档 - 增强版
        
        Args:
            pdf_path: PDF文件路径
            word_path: Word文件保存路径
            progress_callback: 进度回调函数
        """
        try:
            # 验证输入文件
            if not os.path.exists(pdf_path):
                raise Exception("PDF文件不存在")
            
            if not pdf_path.lower().endswith('.pdf'):
                raise Exception("请选择有效的PDF文件")
            
            # 验证输出路径
            output_dir = os.path.dirname(word_path)
            if not os.path.exists(output_dir):
                os.makedirs(output_dir)
            
            # 更新进度
            if progress_callback:
                progress_callback(5, "开始分析PDF文件...")
            
            # 提取PDF文本
            text_content = self.extract_text_from_pdf(pdf_path)
            
            if not text_content:
                raise Exception("PDF文件中未找到可提取的文本内容")
            
            # 更新进度
            if progress_callback:
                progress_callback(30, "文本提取完成，正在分析结构...")
            
            # 统计提取结果
            total_pages = len(text_content)
            valid_pages = len([p for p in text_content if p.get('structured_content')])
            
            self.logger.info(f"共处理 {total_pages} 页，有效页面 {valid_pages} 页")
            
            # 更新进度
            if progress_callback:
                progress_callback(60, f"正在创建高质量Word文档... ({valid_pages}/{total_pages}页有效)")
            
            # 创建Word文档
            self.create_word_document(text_content, word_path)
            
            # 更新进度
            if progress_callback:
                progress_callback(100, "转换完成！格式已优化")
            
            return True
            
        except Exception as e:
            self.logger.error(f"转换失败: {str(e)}")
            if progress_callback:
                progress_callback(0, f"转换失败: {str(e)}")
            raise e
    
    def validate_files(self, pdf_path, word_path):
        """验证文件路径有效性"""
        errors = []
        
        # 验证PDF文件
        if not pdf_path:
            errors.append("请选择PDF文件")
        elif not os.path.exists(pdf_path):
            errors.append("PDF文件不存在")
        elif not pdf_path.lower().endswith('.pdf'):
            errors.append("请选择有效的PDF文件")
        
        # 验证Word文件路径
        if not word_path:
            errors.append("请选择Word文件保存位置")
        elif not word_path.lower().endswith(('.docx', '.doc')):
            errors.append("请选择有效的Word文件路径")
        
        return errors