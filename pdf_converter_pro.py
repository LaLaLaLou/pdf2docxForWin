"""
PDF转Word核心转换模块 - 基于pdf2docx专业版
使用开源项目 https://github.com/ArtifexSoftware/pdf2docx 
"""

import os
import logging
from pdf2docx import Converter
import time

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
    
    def convert_pdf_to_word(self, pdf_path, word_path, progress_callback=None):
        """
        使用pdf2docx将PDF转换为Word文档
        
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
                progress_callback(5, "初始化pdf2docx转换器...")
            
            self.logger.info(f"开始使用pdf2docx转换: {pdf_path}")
            
            # 创建转换器对象
            cv = Converter(pdf_path)
            
            # 更新进度
            if progress_callback:
                progress_callback(15, "分析PDF文档结构...")
            
            # 获取PDF信息
            try:
                page_count = len(cv.pdf.pages)
                self.logger.info(f"PDF页数: {page_count}")
                
                if progress_callback:
                    progress_callback(25, f"检测到 {page_count} 页，开始转换...")
                
            except Exception as e:
                self.logger.warning(f"获取页数失败: {str(e)}")
                if progress_callback:
                    progress_callback(25, "开始转换...")
            
            # 执行转换
            start_time = time.time()
            
            # pdf2docx转换配置
            convert_options = {
                'start': 0,  # 起始页
                'end': None,  # 结束页 (None表示所有页)
            }
            
            if progress_callback:
                progress_callback(30, "正在执行高质量转换...")
            
            # 执行转换
            cv.convert(word_path, **convert_options)
            
            # 关闭转换器
            cv.close()
            
            end_time = time.time()
            conversion_time = round(end_time - start_time, 2)
            
            # 验证输出文件
            if os.path.exists(word_path):
                file_size = os.path.getsize(word_path)
                file_size_mb = round(file_size / (1024 * 1024), 2)
                
                self.logger.info(f"转换成功完成!")
                self.logger.info(f"耗时: {conversion_time}秒")
                self.logger.info(f"输出文件大小: {file_size_mb}MB")
                
                if progress_callback:
                    progress_callback(100, f"转换完成! 耗时 {conversion_time}秒，文件大小 {file_size_mb}MB")
                
                return True
            else:
                raise Exception("转换完成但输出文件未生成")
            
        except Exception as e:
            error_msg = str(e)
            self.logger.error(f"转换失败: {error_msg}")
            
            # 常见错误的友好提示
            if "No such file" in error_msg:
                friendly_msg = "PDF文件不存在或路径错误"
            elif "Permission denied" in error_msg:
                friendly_msg = "文件权限错误，请检查文件是否被其他程序占用"
            elif "not a PDF" in error_msg:
                friendly_msg = "文件不是有效的PDF格式"
            elif "encrypted" in error_msg or "password" in error_msg:
                friendly_msg = "PDF文件已加密，请先解除密码保护"
            else:
                friendly_msg = f"转换失败: {error_msg}"
            
            if progress_callback:
                progress_callback(0, friendly_msg)
            
            raise Exception(friendly_msg)
    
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
        else:
            # 检查文件大小
            try:
                file_size = os.path.getsize(pdf_path)
                file_size_mb = file_size / (1024 * 1024)
                if file_size_mb > 100:
                    errors.append(f"PDF文件过大 ({file_size_mb:.1f}MB)，建议小于100MB")
            except:
                pass
        
        # 验证Word文件路径
        if not word_path:
            errors.append("请选择Word文件保存位置")
        elif not word_path.lower().endswith(('.docx', '.doc')):
            errors.append("请选择有效的Word文件路径")
        else:
            # 检查保存目录是否可写
            output_dir = os.path.dirname(word_path)
            if not os.path.exists(output_dir):
                try:
                    os.makedirs(output_dir)
                except:
                    errors.append("无法创建保存目录")
            elif not os.access(output_dir, os.W_OK):
                errors.append("保存目录无写入权限")
        
        return errors
    
    def get_pdf_info(self, pdf_path):
        """获取PDF文件信息"""
        try:
            if not os.path.exists(pdf_path):
                return None
            
            cv = Converter(pdf_path)
            
            # 尝试获取页数信息
            try:
                # 使用PyMuPDF获取页数
                import fitz  # PyMuPDF
                doc = fitz.open(pdf_path)
                page_count = len(doc)
                doc.close()
            except:
                # 如果PyMuPDF不可用，估算页数为2（作为默认值）
                page_count = 2
            
            info = {
                'pages': page_count,
                'file_size': os.path.getsize(pdf_path),
                'file_size_mb': round(os.path.getsize(pdf_path) / (1024 * 1024), 2)
            }
            cv.close()
            
            return info
            
        except Exception as e:
            self.logger.warning(f"获取PDF信息失败: {str(e)}")
            # 返回基本信息
            try:
                return {
                    'pages': '未知',
                    'file_size': os.path.getsize(pdf_path),
                    'file_size_mb': round(os.path.getsize(pdf_path) / (1024 * 1024), 2)
                }
            except:
                return None