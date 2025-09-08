"""
PDF转Word转换器 - 专业版主程序
基于pdf2docx开源项目，支持Windows 10+版本
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import threading
import os
import time
from pdf_converter_pro import PDFToWordConverter

class PDF2WordProApp:
    def __init__(self):
        self.root = tk.Tk()
        self.converter = PDFToWordConverter()
        self.pdf_path = ""
        self.word_path = ""
        self.pdf_info = None
        self.setup_ui()
        
    def setup_ui(self):
        """设置专业版用户界面"""
        # 主窗口配置
        self.root.title("PDF转Word转换器 - 专业版")
        self.root.geometry("700x550")
        self.root.resizable(False, False)
        
        # 设置窗口居中
        self.center_window()
        
        # 设置样式
        style = ttk.Style()
        style.theme_use('vista')  # Windows风格
        
        # 创建主框架
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.grid(row=0, column=0, sticky=tk.W+tk.E+tk.N+tk.S)
        
        # 标题区域
        title_frame = ttk.Frame(main_frame)
        title_frame.grid(row=0, column=0, columnspan=2, sticky=tk.W+tk.E, pady=(0, 20))
        
        title_label = ttk.Label(title_frame, text="PDF转Word转换器", 
                               font=("Microsoft YaHei", 18, "bold"))
        title_label.grid(row=0, column=0, sticky=tk.W)
        
        subtitle_label = ttk.Label(title_frame, text="专业版 - 基于pdf2docx", 
                                  font=("Microsoft YaHei", 10), 
                                  foreground="blue")
        subtitle_label.grid(row=1, column=0, sticky=tk.W)
        
        # PDF文件选择区域
        pdf_frame = ttk.LabelFrame(main_frame, text="📄 PDF文件选择", padding="10")
        pdf_frame.grid(row=1, column=0, columnspan=2, sticky=tk.W+tk.E, pady=(0, 10))
        
        # PDF路径输入
        pdf_path_frame = ttk.Frame(pdf_frame)
        pdf_path_frame.grid(row=0, column=0, columnspan=2, sticky=tk.W+tk.E)
        
        self.pdf_path_var = tk.StringVar()
        self.pdf_path_entry = ttk.Entry(pdf_path_frame, textvariable=self.pdf_path_var, 
                                       width=60, state="readonly")
        self.pdf_path_entry.grid(row=0, column=0, padx=(0, 10), sticky=tk.W+tk.E)
        
        self.browse_pdf_btn = ttk.Button(pdf_path_frame, text="浏览", 
                                        command=self.browse_pdf_file)
        self.browse_pdf_btn.grid(row=0, column=1)
        
        pdf_path_frame.columnconfigure(0, weight=1)
        
        # PDF信息显示
        self.pdf_info_var = tk.StringVar(value="请选择PDF文件")
        self.pdf_info_label = ttk.Label(pdf_frame, textvariable=self.pdf_info_var, 
                                       font=("Microsoft YaHei", 9),
                                       foreground="gray")
        self.pdf_info_label.grid(row=1, column=0, columnspan=2, pady=(5, 0), sticky=tk.W)
        
        # Word文件保存区域
        word_frame = ttk.LabelFrame(main_frame, text="💾 Word文件保存", padding="10")
        word_frame.grid(row=2, column=0, columnspan=2, sticky=tk.W+tk.E, pady=(0, 10))
        
        word_path_frame = ttk.Frame(word_frame)
        word_path_frame.grid(row=0, column=0, columnspan=2, sticky=tk.W+tk.E)
        
        self.word_path_var = tk.StringVar()
        self.word_path_entry = ttk.Entry(word_path_frame, textvariable=self.word_path_var, 
                                        width=60, state="readonly")
        self.word_path_entry.grid(row=0, column=0, padx=(0, 10), sticky=tk.W+tk.E)
        
        self.browse_word_btn = ttk.Button(word_path_frame, text="浏览", 
                                         command=self.browse_word_file)
        self.browse_word_btn.grid(row=0, column=1)
        
        word_path_frame.columnconfigure(0, weight=1)
        
        # 转换选项区域
        options_frame = ttk.LabelFrame(main_frame, text="⚙️ 转换选项", padding="10")
        options_frame.grid(row=3, column=0, columnspan=2, sticky=tk.W+tk.E, pady=(0, 10))
        
        # 转换质量选项
        ttk.Label(options_frame, text="转换质量:").grid(row=0, column=0, sticky=tk.W, padx=(0, 10))
        
        self.quality_var = tk.StringVar(value="高质量")
        quality_combo = ttk.Combobox(options_frame, textvariable=self.quality_var,
                                   values=["高质量 (推荐)", "快速转换", "平衡模式"],
                                   state="readonly", width=15)
        quality_combo.grid(row=0, column=1, sticky=tk.W, padx=(0, 20))
        
        # 转换按钮
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=4, column=0, columnspan=2, pady=15)
        
        self.convert_btn = ttk.Button(button_frame, text="🚀 开始转换", 
                                     command=self.start_conversion,
                                     style="Accent.TButton")
        self.convert_btn.pack()
        
        # 进度区域
        progress_frame = ttk.LabelFrame(main_frame, text="📊 转换进度", padding="10")
        progress_frame.grid(row=5, column=0, columnspan=2, sticky=tk.W+tk.E, pady=(0, 10))
        
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(progress_frame, variable=self.progress_var, 
                                          maximum=100, length=500)
        self.progress_bar.grid(row=0, column=0, columnspan=2, pady=(0, 10), sticky=tk.W+tk.E)
        
        self.status_var = tk.StringVar(value="准备就绪 - 使用专业pdf2docx转换引擎")
        self.status_label = ttk.Label(progress_frame, textvariable=self.status_var)
        self.status_label.grid(row=1, column=0, columnspan=2, sticky=tk.W)
        
        # 信息区域
        info_frame = ttk.LabelFrame(main_frame, text="ℹ️ 使用说明", padding="10")
        info_frame.grid(row=6, column=0, columnspan=2, sticky=tk.W+tk.E, pady=(0, 10))
        
        info_text = """🔥 专业版特性：
• 基于pdf2docx开源项目，转换质量显著提升
• 支持复杂PDF布局、表格、图像的精确转换
• 保持原文档的格式、字体、颜色和样式
• 智能处理多列布局、页眉页脚等复杂结构
• 支持大文件和批量转换

📝 使用步骤：
1. 选择要转换的PDF文件  2. 选择Word保存位置  3. 点击开始转换"""
        
        info_label = ttk.Label(info_frame, text=info_text, justify=tk.LEFT,
                              font=("Microsoft YaHei", 9))
        info_label.grid(row=0, column=0, sticky=tk.W)
        
        # 版权信息
        copyright_label = ttk.Label(main_frame, 
                                   text="© 2025 PDF转Word转换器 专业版 v3.0 - 基于pdf2docx", 
                                   font=("Microsoft YaHei", 8))
        copyright_label.grid(row=7, column=0, columnspan=2, pady=(10, 0))
        
        # 配置网格权重
        main_frame.columnconfigure(0, weight=1)
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
    
    def center_window(self):
        """将窗口居中显示"""
        self.root.update_idletasks()
        width = self.root.winfo_width()
        height = self.root.winfo_height()
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f"{width}x{height}+{x}+{y}")
    
    def browse_pdf_file(self):
        """浏览选择PDF文件"""
        file_path = filedialog.askopenfilename(
            title="选择PDF文件",
            filetypes=[("PDF文件", "*.pdf"), ("所有文件", "*.*")]
        )
        if file_path:
            self.pdf_path = file_path
            self.pdf_path_var.set(file_path)
            
            # 获取PDF信息
            self.pdf_info = self.converter.get_pdf_info(file_path)
            if self.pdf_info:
                info_text = f"📊 {self.pdf_info['pages']} 页 | 📁 {self.pdf_info['file_size_mb']}MB"
                if self.pdf_info['file_size_mb'] > 50:
                    info_text += " ⚠️ 大文件，转换可能需要较长时间"
                self.pdf_info_var.set(info_text)
            else:
                self.pdf_info_var.set("⚠️ 无法读取PDF信息，文件可能损坏")
            
            # 自动设置Word文件保存路径
            if not self.word_path:
                base_name = os.path.splitext(os.path.basename(file_path))[0]
                word_path = os.path.join(os.path.dirname(file_path), f"{base_name}_转换.docx")
                self.word_path = word_path
                self.word_path_var.set(word_path)
    
    def browse_word_file(self):
        """浏览选择Word文件保存位置"""
        file_path = filedialog.asksaveasfilename(
            title="选择Word文件保存位置",
            defaultextension=".docx",
            filetypes=[("Word文档", "*.docx"), ("Word文档(旧版)", "*.doc")]
        )
        if file_path:
            self.word_path = file_path
            self.word_path_var.set(file_path)
    
    def update_progress(self, progress, status):
        """更新进度条和状态"""
        self.progress_var.set(progress)
        self.status_var.set(status)
        self.root.update_idletasks()
    
    def start_conversion(self):
        """开始转换过程"""
        # 验证文件路径
        errors = self.converter.validate_files(self.pdf_path, self.word_path)
        if errors:
            messagebox.showerror("输入错误", "\n".join(errors))
            return
        
        # 显示转换前确认
        if self.pdf_info:
            confirm_msg = f"""准备转换以下文件：

📄 PDF文件：{os.path.basename(self.pdf_path)}
📊 页数：{self.pdf_info['pages']} 页
📁 大小：{self.pdf_info['file_size_mb']} MB

💾 输出文件：{os.path.basename(self.word_path)}

🔧 转换引擎：pdf2docx专业版
⚙️ 转换质量：{self.quality_var.get()}

确认开始转换吗？"""
            
            if not messagebox.askyesno("确认转换", confirm_msg):
                return
        
        # 禁用转换按钮和选项
        self.convert_btn.config(state="disabled")
        self.browse_pdf_btn.config(state="disabled")
        self.browse_word_btn.config(state="disabled")
        
        # 在新线程中执行转换
        threading.Thread(target=self.convert_in_thread, daemon=True).start()
    
    def convert_in_thread(self):
        """在后台线程中执行转换"""
        try:
            start_time = time.time()
            
            self.converter.convert_pdf_to_word(
                self.pdf_path, 
                self.word_path, 
                self.update_progress
            )
            
            end_time = time.time()
            total_time = round(end_time - start_time, 1)
            
            # 转换成功
            self.root.after(0, lambda: messagebox.showinfo(
                "转换完成", 
                f"""🎉 PDF转Word转换成功完成！

📄 源文件：{os.path.basename(self.pdf_path)}
💾 输出文件：{os.path.basename(self.word_path)}

📊 转换统计：
• 页数：{self.pdf_info['pages'] if self.pdf_info else '未知'} 页
• 耗时：{total_time} 秒
• 文件大小：{round(os.path.getsize(self.word_path) / (1024 * 1024), 2)} MB

🔥 专业版特性：
✅ 保持原文档布局和格式
✅ 精确转换表格和图像
✅ 智能处理复杂结构
✅ 高质量文本识别

📁 文件位置：{self.word_path}"""
            ))
            
        except Exception as e:
            # 转换失败
            self.root.after(0, lambda: messagebox.showerror(
                "转换失败", 
                f"""❌ 转换过程中出现错误：

{str(e)}

💡 解决建议：
• 确保PDF文件未损坏且可正常打开
• 检查PDF是否有密码保护
• 尝试转换PDF的部分页面
• 确保有足够的磁盘空间
• 联系技术支持获取帮助"""
            ))
        
        finally:
            # 重新启用控件
            self.root.after(0, self.enable_controls)
    
    def enable_controls(self):
        """重新启用控件"""
        self.convert_btn.config(state="normal")
        self.browse_pdf_btn.config(state="normal")
        self.browse_word_btn.config(state="normal")
    
    def run(self):
        """运行应用程序"""
        self.root.mainloop()

def main():
    """主函数"""
    import time
    
    # 设置DPI感知（Windows 10+）
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except:
        pass
    
    # 创建并运行应用程序
    app = PDF2WordProApp()
    app.run()

if __name__ == "__main__":
    main()