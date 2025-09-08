"""
PDF转Word转换器 - 主应用程序
支持Windows 10+版本
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import threading
import os
from pdf_converter import PDFToWordConverter

class PDF2WordApp:
    def __init__(self):
        self.root = tk.Tk()
        self.converter = PDFToWordConverter()
        self.pdf_path = ""
        self.word_path = ""
        self.setup_ui()
        
    def setup_ui(self):
        """设置用户界面"""
        # 主窗口配置
        self.root.title("PDF转Word转换器")
        self.root.geometry("600x450")
        self.root.resizable(False, False)
        
        # 设置窗口居中
        self.center_window()
        
        # 设置样式
        style = ttk.Style()
        style.theme_use('vista')  # Windows风格
        
        # 创建主框架
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.grid(row=0, column=0, sticky=tk.W+tk.E+tk.N+tk.S)
        
        # 标题
        title_label = ttk.Label(main_frame, text="PDF转Word转换器", 
                               font=("Microsoft YaHei", 16, "bold"))
        title_label.grid(row=0, column=0, columnspan=2, pady=(0, 20))
        
        # PDF文件选择区域
        pdf_frame = ttk.LabelFrame(main_frame, text="选择PDF文件", padding="10")
        pdf_frame.grid(row=1, column=0, columnspan=2, sticky=tk.W+tk.E, pady=(0, 10))
        
        self.pdf_path_var = tk.StringVar()
        self.pdf_path_entry = ttk.Entry(pdf_frame, textvariable=self.pdf_path_var, 
                                       width=50, state="readonly")
        self.pdf_path_entry.grid(row=0, column=0, padx=(0, 10))
        
        self.browse_pdf_btn = ttk.Button(pdf_frame, text="浏览", 
                                        command=self.browse_pdf_file)
        self.browse_pdf_btn.grid(row=0, column=1)
        
        # Word文件保存区域
        word_frame = ttk.LabelFrame(main_frame, text="选择保存位置", padding="10")
        word_frame.grid(row=2, column=0, columnspan=2, sticky=tk.W+tk.E, pady=(0, 10))
        
        self.word_path_var = tk.StringVar()
        self.word_path_entry = ttk.Entry(word_frame, textvariable=self.word_path_var, 
                                        width=50, state="readonly")
        self.word_path_entry.grid(row=0, column=0, padx=(0, 10))
        
        self.browse_word_btn = ttk.Button(word_frame, text="浏览", 
                                         command=self.browse_word_file)
        self.browse_word_btn.grid(row=0, column=1)
        
        # 转换按钮
        self.convert_btn = ttk.Button(main_frame, text="开始转换", 
                                     command=self.start_conversion,
                                     style="Accent.TButton")
        self.convert_btn.grid(row=3, column=0, columnspan=2, pady=20)
        
        # 进度区域
        progress_frame = ttk.LabelFrame(main_frame, text="转换进度", padding="10")
        progress_frame.grid(row=4, column=0, columnspan=2, sticky=tk.W+tk.E, pady=(0, 10))
        
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(progress_frame, variable=self.progress_var, 
                                          maximum=100, length=400)
        self.progress_bar.grid(row=0, column=0, columnspan=2, pady=(0, 10))
        
        self.status_var = tk.StringVar(value="准备就绪")
        self.status_label = ttk.Label(progress_frame, textvariable=self.status_var)
        self.status_label.grid(row=1, column=0, columnspan=2)
        
        # 信息区域
        info_frame = ttk.LabelFrame(main_frame, text="使用说明", padding="10")
        info_frame.grid(row=5, column=0, columnspan=2, sticky=tk.W+tk.E, pady=(0, 10))
        
        info_text = """1. 点击"浏览"按钮选择要转换的PDF文件
2. 选择Word文档的保存位置和文件名
3. 点击"开始转换"按钮进行转换
4. 转换完成后会显示成功提示

✨ 增强功能：
• 智能格式识别（标题、列表、引用等）
• 优化文本布局和段落结构
• 改进的字体和样式处理"""
        
        info_label = ttk.Label(info_frame, text=info_text, justify=tk.LEFT)
        info_label.grid(row=0, column=0, sticky=tk.W)
        
        # 版权信息
        copyright_label = ttk.Label(main_frame, 
                                   text="© 2025 PDF转Word转换器 v2.0 - 增强版", 
                                   font=("Microsoft YaHei", 8))
        copyright_label.grid(row=6, column=0, columnspan=2, pady=(10, 0))
        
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
            
            # 自动设置Word文件保存路径
            if not self.word_path:
                base_name = os.path.splitext(os.path.basename(file_path))[0]
                word_path = os.path.join(os.path.dirname(file_path), f"{base_name}.docx")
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
        
        # 禁用转换按钮
        self.convert_btn.config(state="disabled")
        
        # 在新线程中执行转换
        threading.Thread(target=self.convert_in_thread, daemon=True).start()
    
    def convert_in_thread(self):
        """在后台线程中执行转换"""
        try:
            self.converter.convert_pdf_to_word(
                self.pdf_path, 
                self.word_path, 
                self.update_progress
            )
            
            # 转换成功
            self.root.after(0, lambda: messagebox.showinfo(
                "转换完成", 
                f"PDF文件已成功转换为高质量Word文档！\n\n保存位置: {self.word_path}\n\n✨ 增强功能：\n• 智能格式识别\n• 优化文本布局\n• 改进样式处理"
            ))
            
        except Exception as e:
            # 转换失败
            self.root.after(0, lambda: messagebox.showerror(
                "转换失败", 
                f"转换过程中出现错误:\n{str(e)}\n\n请检查PDF文件是否损坏或包含可提取的文本。"
            ))
        
        finally:
            # 重新启用转换按钮
            self.root.after(0, lambda: self.convert_btn.config(state="normal"))
    
    def run(self):
        """运行应用程序"""
        self.root.mainloop()

def main():
    """主函数"""
    # 设置DPI感知（Windows 10+）
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except:
        pass
    
    # 创建并运行应用程序
    app = PDF2WordApp()
    app.run()

if __name__ == "__main__":
    main()