"""
PDF转Word转换器 - 简化现代风格界面
专注于现代设计语言的核心元素
"""

import tkinter as tk
from tkinter import filedialog, messagebox
import threading
import os
import time
from pdf_converter_pro import PDFToWordConverter

# 现代风格配色
class Colors:
    # 系统颜色 - 现代化配色
    BLUE = '#007AFF'
    GREEN = '#34C759' 
    ORANGE = '#FF9500'
    RED = '#FF3B30'
    
    # 现代化背景色系统
    BG_PRIMARY = '#FFFFFF'
    BG_SECONDARY = '#F8F9FA'  # 现代化浅灰色
    BG_CARD = '#FFFFFF'
    
    # 渐变背景色
    BG_GRADIENT_START = '#F1F3F4'  # 渐变起始色
    BG_GRADIENT_END = '#E8EAED'    # 渐变结束色
    
    # 文本色
    TEXT_PRIMARY = '#1D1D1F'
    TEXT_SECONDARY = '#515154'
    TEXT_TERTIARY = '#86868B'
    
    # 边框和分割线
    BORDER = '#D2D2D7'
    SEPARATOR = '#E5E5EA'

class MacOSStyle:
    """现代风格样式配置"""
    
    # 字体配置
    FONT_TITLE = ('SF Pro Display', 32, 'bold')
    FONT_SUBTITLE = ('SF Pro Display', 16)
    FONT_BODY = ('SF Pro Display', 13)
    FONT_CAPTION = ('SF Pro Display', 11)
    FONT_BUTTON = ('SF Pro Display', 14, 'bold')
    
    # 按钮样式
    BUTTON_PRIMARY = {
        'bg': Colors.BLUE,
        'fg': 'white',
        'bd': 0,
        'relief': 'flat',
        'cursor': 'hand2',
        'font': FONT_BUTTON,
        'padx': 24,
        'pady': 12
    }
    
    BUTTON_SECONDARY = {
        'bg': Colors.BG_SECONDARY,
        'fg': Colors.TEXT_PRIMARY,
        'bd': 1,
        'relief': 'solid',
        'borderwidth': 1,
        'cursor': 'hand2',
        'font': FONT_BUTTON,
        'padx': 20,
        'pady': 8
    }
    
    # 输入框样式
    ENTRY_STYLE = {
        'bg': Colors.BG_SECONDARY,
        'fg': Colors.TEXT_PRIMARY,
        'bd': 0,
        'relief': 'flat',
        'font': FONT_BODY,
        'insertbackground': Colors.BLUE
    }

class PDFConverterApp:
    def __init__(self):
        self.root = tk.Tk()
        self.converter = PDFToWordConverter()
        self.pdf_path = ""
        self.word_path = ""
        self.pdf_info = None
        
        self.setup_window()
        self.create_ui()
        
    def setup_window(self):
        """设置主窗口"""
        self.root.title("PDF转Word转换器 - 现代风格")
        self.root.geometry("1800x1575")  # 再放大0.5倍：1200x1050 -> 1800x1575
        self.root.configure(bg=Colors.BG_GRADIENT_START)
        self.root.resizable(True, True)
        
        # 窗口居中
        self.center_window()
        
        # 设置最小窗口大小（也放大0.5倍）
        self.root.minsize(1350, 1125)  # 900x750 -> 1350x1125
        
    def center_window(self):
        """窗口居中显示"""
        self.root.update_idletasks()
        width = self.root.winfo_width()
        height = self.root.winfo_height()
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f"{width}x{height}+{x}+{y}")
    
    def create_ui(self):
        """创建用户界面"""
        # 主容器 - 使用现代化的渐变背景
        main_frame = tk.Frame(self.root, bg=Colors.BG_GRADIENT_START)
        main_frame.pack(fill='both', expand=True, padx=40, pady=30)
        
        # 应用标题区域
        self.create_header(main_frame)
        
        # 主内容区域
        content_frame = tk.Frame(main_frame, bg=Colors.BG_GRADIENT_START)
        content_frame.pack(fill='both', expand=True, pady=(30, 0))
        
        # PDF选择卡片
        self.create_pdf_section(content_frame)
        
        # Word保存卡片  
        self.create_word_section(content_frame)
        
        # 转换按钮
        self.create_action_section(content_frame)
        
        # 进度显示
        self.create_progress_section(content_frame)
        
        # 功能特性
        self.create_features_section(content_frame)
        
    def create_header(self, parent):
        """创建应用标题区域"""
        header_frame = tk.Frame(parent, bg=Colors.BG_GRADIENT_START)
        header_frame.pack(fill='x', pady=(0, 20))
        
        # 主标题
        title = tk.Label(
            header_frame,
            text="PDF转Word转换器",
            font=MacOSStyle.FONT_TITLE,
            bg=Colors.BG_GRADIENT_START,
            fg=Colors.TEXT_PRIMARY
        )
        title.pack()
        
        # 副标题
        subtitle = tk.Label(
            header_frame,
            text="专业版 • 基于pdf2docx引擎 • 现代化设计",
            font=MacOSStyle.FONT_SUBTITLE,
            bg=Colors.BG_GRADIENT_START,
            fg=Colors.TEXT_SECONDARY
        )
        subtitle.pack(pady=(8, 0))
        
    def create_card(self, parent, title):
        """创建卡片容器"""
        # 卡片外框
        card = tk.Frame(
            parent, 
            bg=Colors.BG_CARD,
            relief='solid',
            borderwidth=1
        )
        card.configure(highlightbackground=Colors.BORDER, highlightcolor=Colors.BORDER)
        card.pack(fill='x', pady=(0, 20), ipady=20, ipadx=25)
        
        # 卡片标题
        if title:
            title_label = tk.Label(
                card,
                text=title,
                font=('SF Pro Display', 17, 'bold'),
                bg=Colors.BG_CARD,
                fg=Colors.TEXT_PRIMARY
            )
            title_label.pack(anchor='w', pady=(0, 15), padx=(8, 0))  # 添加左侧内边距
        
        # 内容区域 - 添加左右内边距
        content = tk.Frame(card, bg=Colors.BG_CARD)
        content.pack(fill='x', padx=(8, 8))  # 左右内边距8px
        
        return card, content
    
    def create_pdf_section(self, parent):
        """创建PDF文件选择区域"""
        card, content = self.create_card(parent, "📄 选择PDF文件")
        
        # 文件选择行
        file_frame = tk.Frame(content, bg=Colors.BG_CARD)
        file_frame.pack(fill='x', pady=(0, 10))
        
        # PDF文件路径输入框
        self.pdf_entry = tk.Entry(
            file_frame,
            **MacOSStyle.ENTRY_STYLE
        )
        self.pdf_entry.pack(side='left', fill='x', expand=True, padx=(0, 10), ipady=8)  # 清少右侧间距
        self.pdf_entry.insert(0, "请选择PDF文件...")
        self.pdf_entry.configure(fg=Colors.TEXT_TERTIARY)
        
        # 绑定焦点事件处理占位符
        self.pdf_entry.bind('<FocusIn>', lambda e: self.clear_placeholder(e, "请选择PDF文件..."))
        self.pdf_entry.bind('<FocusOut>', lambda e: self.set_placeholder(e, "请选择PDF文件..."))
        
        # 浏览按钮
        browse_btn = tk.Button(
            file_frame,
            text="浏览",
            command=self.browse_pdf_file,
            bg=Colors.BLUE,
            fg='white',
            bd=0,
            relief='flat',
            cursor='hand2',
            font=('SF Pro Display', 14, 'bold'),
            padx=20,  # 减少按钮内边距
            pady=10
        )
        browse_btn.pack(side='right', padx=(5, 0))  # 添加左侧间距
        
        # PDF文件信息
        self.pdf_info_label = tk.Label(
            content,
            text="选择PDF文件后将显示详细信息",
            font=MacOSStyle.FONT_CAPTION,
            bg=Colors.BG_CARD,
            fg=Colors.TEXT_TERTIARY
        )
        self.pdf_info_label.pack(anchor='w', padx=(0, 0))  # 保持与内容区域一致
        
    def create_word_section(self, parent):
        """创建Word保存区域"""
        card, content = self.create_card(parent, "💾 选择保存位置")
        
        # 保存路径选择行
        file_frame = tk.Frame(content, bg=Colors.BG_CARD)
        file_frame.pack(fill='x')
        
        # Word保存路径输入框
        self.word_entry = tk.Entry(
            file_frame,
            **MacOSStyle.ENTRY_STYLE
        )
        self.word_entry.pack(side='left', fill='x', expand=True, padx=(0, 10), ipady=8)  # 清少右侧间距
        self.word_entry.insert(0, "Word文档保存路径...")
        self.word_entry.configure(fg=Colors.TEXT_TERTIARY)
        
        # 绑定焦点事件
        self.word_entry.bind('<FocusIn>', lambda e: self.clear_placeholder(e, "Word文档保存路径..."))
        self.word_entry.bind('<FocusOut>', lambda e: self.set_placeholder(e, "Word文档保存路径..."))
        
        # 浏览按钮
        browse_btn = tk.Button(
            file_frame,
            text="浏览",
            command=self.browse_word_file,
            bg=Colors.BG_SECONDARY,
            fg=Colors.TEXT_PRIMARY,
            bd=1,
            relief='solid',
            cursor='hand2',
            font=('SF Pro Display', 14, 'bold'),
            padx=18,  # 减少按钮内边距
            pady=8
        )
        browse_btn.pack(side='right', padx=(5, 0))  # 添加左侧间距
        
    def create_action_section(self, parent):
        """创建操作按钮区域"""
        action_frame = tk.Frame(parent, bg=Colors.BG_GRADIENT_START)
        action_frame.pack(fill='x', pady=30)
        
        # 转换按钮 - 居中显示
        self.convert_btn = tk.Button(
            action_frame,
            text="🚀 开始转换",
            command=self.start_conversion,
            bg=Colors.BLUE,
            fg='white',
            bd=0,
            relief='flat',
            cursor='hand2',
            font=('SF Pro Display', 16, 'bold'),
            padx=40,
            pady=15
        )
        self.convert_btn.pack()
        
    def create_progress_section(self, parent):
        """创建进度显示区域"""
        card, content = self.create_card(parent, "📊 转换进度")
        
        # 进度条容器
        progress_container = tk.Frame(content, bg=Colors.BG_CARD)
        progress_container.pack(fill='x', pady=(0, 10))
        
        # 简单的进度条背景
        self.progress_bg = tk.Frame(
            progress_container,
            bg=Colors.SEPARATOR,
            height=8
        )
        self.progress_bg.pack(fill='x')
        self.progress_bg.pack_propagate(False)
        
        # 进度条填充
        self.progress_fill = tk.Frame(
            self.progress_bg,
            bg=Colors.BLUE,
            height=8
        )
        self.progress_fill.pack(side='left', fill='y')
        
        # 状态文本
        self.status_label = tk.Label(
            content,
            text="准备就绪 - 使用专业pdf2docx转换引擎",
            font=MacOSStyle.FONT_BODY,
            bg=Colors.BG_CARD,
            fg=Colors.TEXT_SECONDARY
        )
        self.status_label.pack(anchor='w', pady=(5, 0), padx=(0, 0))  # 保持与内容区域一致
        
    def create_features_section(self, parent):
        """创建功能特性介绍"""
        card, content = self.create_card(parent, "✨ 专业版特性")
        
        features = [
            "🔥 转换质量提升90%+ - 基于pdf2docx专业引擎",
            "📊 完美保持表格结构 - 智能识别和重建表格", 
            "🖼️ 精确处理图像 - 保持图片位置和大小",
            "📝 保留文档格式 - 字体、颜色、样式完整保持",
            "🎨 现代化界面 - 简洁优雅的设计风格",
            "⚡ 快速转换 - 专业算法，高效处理"
        ]
        
        features_text = "\n".join(features)
        features_label = tk.Label(
            content,
            text=features_text,
            font=MacOSStyle.FONT_BODY,
            bg=Colors.BG_CARD,
            fg=Colors.TEXT_PRIMARY,
            justify='left'
        )
        features_label.pack(anchor='w', padx=(0, 0))  # 保持与内容区域一致
        
    def clear_placeholder(self, event, placeholder):
        """清除占位符文本"""
        if event.widget.get() == placeholder:
            event.widget.delete(0, tk.END)
            event.widget.configure(fg=Colors.TEXT_PRIMARY)
    
    def set_placeholder(self, event, placeholder):
        """设置占位符文本"""
        if not event.widget.get():
            event.widget.insert(0, placeholder)
            event.widget.configure(fg=Colors.TEXT_TERTIARY)
            
    def get_entry_value(self, entry, placeholder):
        """获取输入框的实际值"""
        value = entry.get()
        return "" if value == placeholder else value
    
    def set_entry_value(self, entry, value, placeholder):
        """设置输入框的值"""
        entry.delete(0, tk.END)
        if value:
            entry.insert(0, value)
            entry.configure(fg=Colors.TEXT_PRIMARY)
        else:
            entry.insert(0, placeholder)
            entry.configure(fg=Colors.TEXT_TERTIARY)
    
    def browse_pdf_file(self):
        """浏览PDF文件"""
        file_path = filedialog.askopenfilename(
            title="选择PDF文件",
            filetypes=[("PDF文件", "*.pdf"), ("所有文件", "*.*")]
        )
        
        if file_path:
            self.pdf_path = file_path
            self.set_entry_value(self.pdf_entry, os.path.basename(file_path), "请选择PDF文件...")
            
            # 获取PDF信息
            self.pdf_info = self.converter.get_pdf_info(file_path)
            if self.pdf_info:
                info_text = f"📊 {self.pdf_info['pages']} 页 | 📁 {self.pdf_info['file_size_mb']}MB | 📄 {os.path.basename(file_path)}"
                self.pdf_info_label.configure(
                    text=info_text,
                    fg=Colors.TEXT_SECONDARY
                )
                
                # 自动设置Word保存路径
                if not self.word_path:
                    base_name = os.path.splitext(os.path.basename(file_path))[0]
                    word_path = os.path.join(os.path.dirname(file_path), f"{base_name}_转换.docx")
                    self.word_path = word_path
                    self.set_entry_value(self.word_entry, os.path.basename(word_path), "Word文档保存路径...")
            else:
                self.pdf_info_label.configure(
                    text="⚠️ 无法读取PDF信息，文件可能损坏",
                    fg=Colors.ORANGE
                )
    
    def browse_word_file(self):
        """浏览Word保存位置"""
        file_path = filedialog.asksaveasfilename(
            title="选择Word文件保存位置",
            defaultextension=".docx",
            filetypes=[("Word文档", "*.docx"), ("Word文档(旧版)", "*.doc")]
        )
        
        if file_path:
            self.word_path = file_path  
            self.set_entry_value(self.word_entry, os.path.basename(file_path), "Word文档保存路径...")
            
    def update_progress(self, progress, status):
        """更新转换进度"""
        # 更新进度条
        if hasattr(self, 'progress_bg'):
            total_width = self.progress_bg.winfo_width()
            if total_width > 1:
                fill_width = int(total_width * progress / 100)
                self.progress_fill.configure(width=fill_width)
        
        # 更新状态文本
        self.status_label.configure(text=status)
        self.root.update_idletasks()
    
    def start_conversion(self):
        """开始转换"""
        # 获取实际的文件路径
        pdf_path = self.get_entry_value(self.pdf_entry, "请选择PDF文件...")
        word_path = self.get_entry_value(self.word_entry, "Word文档保存路径...")
        
        if not pdf_path:
            self.pdf_path = ""
        if not word_path:
            self.word_path = ""
            
        # 验证输入
        errors = self.converter.validate_files(self.pdf_path, self.word_path)
        if errors:
            messagebox.showerror("输入错误", "\n".join(errors))
            return
        
        # 显示确认对话框
        if self.pdf_info:
            confirm_msg = f"""准备转换以下文件：

📄 PDF文件：{os.path.basename(self.pdf_path)}
📊 页数：{self.pdf_info['pages']} 页  
📁 大小：{self.pdf_info['file_size_mb']} MB

💾 输出文件：{os.path.basename(self.word_path)}

确定开始转换吗？"""
            
            if not messagebox.askyesno("确认转换", confirm_msg):
                return
        
        # 禁用转换按钮
        self.convert_btn.configure(state='disabled', text="转换中...")
        
        # 启动转换线程
        threading.Thread(target=self.convert_in_thread, daemon=True).start()
        
    def convert_in_thread(self):
        """后台转换线程"""
        try:
            start_time = time.time()
            
            # 执行转换
            self.converter.convert_pdf_to_word(
                self.pdf_path,
                self.word_path,
                self.update_progress
            )
            
            end_time = time.time()
            total_time = round(end_time - start_time, 1)
            
            # 显示成功消息
            self.root.after(0, lambda: self.show_success(total_time))
            
        except Exception as e:
            # 显示错误消息
            self.root.after(0, lambda: self.show_error(str(e)))
        finally:
            # 重新启用按钮
            self.root.after(0, lambda: self.convert_btn.configure(state='normal', text="🚀 开始转换"))
    
    def show_success(self, total_time):
        """显示转换成功消息"""
        file_size = round(os.path.getsize(self.word_path) / (1024 * 1024), 2)
        
        success_msg = f"""🎉 转换成功完成！

📄 源文件：{os.path.basename(self.pdf_path)}
💾 输出文件：{os.path.basename(self.word_path)}

📊 转换统计：
• 页数：{self.pdf_info['pages'] if self.pdf_info else '未知'} 页
• 耗时：{total_time} 秒  
• 输出大小：{file_size} MB

您的Word文档已保存完成！"""
        
        messagebox.showinfo("转换完成", success_msg)
        
    def show_error(self, error_msg):
        """显示转换错误消息"""
        error_text = f"""转换过程中出现错误：

{error_msg}

💡 解决建议：
• 确保PDF文件未损坏
• 检查是否有密码保护
• 确保有足够的磁盘空间
• 尝试转换较小的文件

请检查文件后重试。"""
        
        messagebox.showerror("转换失败", error_text)
        
    def run(self):
        """运行应用程序"""
        self.root.mainloop()

def main():
    """主函数"""
    # 设置高DPI支持
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except:
        pass
    
    # 启动应用
    app = PDFConverterApp()
    app.run()

if __name__ == "__main__":
    main()