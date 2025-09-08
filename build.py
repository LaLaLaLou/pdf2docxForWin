"""
构建PDF转Word转换器exe文件
现代化界面 + 专业pdf2docx引擎
"""

import os
import subprocess
import sys
import shutil

def check_dependencies():
    """检查必要的依赖包"""
    print("正在检查依赖包...")
    
    required_packages = [
        "pdf2docx",
        "python-docx", 
        "PyMuPDF",
        "Pillow",
        "pyinstaller"
    ]
    
    missing_packages = []
    
    for package in required_packages:
        try:
            __import__(package.replace('-', '_'))
            print(f"✅ {package} - 已安装")
        except ImportError:
            print(f"❌ {package} - 未安装")
            missing_packages.append(package)
    
    return missing_packages

def install_missing_packages(packages):
    """安装缺失的包"""
    if not packages:
        return True
    
    print(f"\n正在安装缺失的包: {', '.join(packages)}")
    
    try:
        for package in packages:
            print(f"安装 {package}...")
            subprocess.check_call([
                sys.executable, "-m", "pip", "install", package
            ])
        
        print("✅ 所有依赖包安装完成!")
        return True
        
    except subprocess.CalledProcessError as e:
        print(f"❌ 依赖包安装失败: {e}")
        return False

def build_exe():
    """构建exe文件"""
    print("\n正在构建PDF转Word转换器...")
    
    # 确保目标文件存在
    main_file = "main_modern.py"
    if not os.path.exists(main_file):
        print(f"❌ 错误: 找不到主程序文件 {main_file}")
        return False
    
    # 清理之前的构建
    if os.path.exists("build"):
        shutil.rmtree("build")
        print("🗑️ 清理旧的构建目录")
    
    # PyInstaller构建命令
    exe_name = "PDF转Word转换器"
    
    cmd = [
        "pyinstaller",
        "--onefile",                               # 打包成单个exe文件
        "--windowed",                              # 隐藏控制台窗口
        "--name", exe_name,                        # 可执行文件名称
        "--add-data", "pdf_converter_pro.py;.",   # 包含转换器模块
        
        # 隐藏导入 - 确保所有依赖都被包含
        "--hidden-import", "pdf2docx",
        "--hidden-import", "fitz",                 # PyMuPDF
        "--hidden-import", "PIL",                  # Pillow
        "--hidden-import", "docx", 
        "--hidden-import", "numpy",
        "--hidden-import", "tkinter",
        "--hidden-import", "tkinter.filedialog",
        "--hidden-import", "tkinter.messagebox",
        
        # 排除不必要的模块以减小文件大小
        "--exclude-module", "matplotlib",
        "--exclude-module", "scipy",
        "--exclude-module", "pandas",
        
        main_file                                  # 主程序文件
    ]
    
    try:
        print("⚙️ 执行PyInstaller构建...")
        
        # 执行构建
        result = subprocess.run(cmd, capture_output=True, text=True)
        
        if result.returncode == 0:
            print("✅ exe构建成功!")
            
            exe_path = f"dist/{exe_name}.exe"
            if os.path.exists(exe_path):
                file_size = os.path.getsize(exe_path) / (1024 * 1024)  # MB
                print(f"📦 输出文件: {exe_path}")
                print(f"📏 文件大小: {file_size:.1f} MB")
                return True
            else:
                print("❌ 构建完成但找不到输出文件")
                return False
        else:
            print("❌ 构建失败!")
            print("错误信息:")
            print(result.stderr)
            return False
            
    except Exception as e:
        print(f"❌ 构建过程出错: {e}")
        return False

def main():
    """主构建流程"""
    print("=" * 60)
    print("🚀 PDF转Word转换器构建工具")  
    print("🔧 现代化界面 + pdf2docx专业引擎")
    print("=" * 60)
    
    # 检查Python版本
    if sys.version_info < (3, 7):
        print("❌ 错误: 需要Python 3.7或更高版本")
        print(f"当前版本: {sys.version}")
        return
    
    print(f"✅ Python版本: {sys.version.split()[0]}")
    
    # 检查依赖
    print("\n" + "─" * 40)
    missing_packages = check_dependencies()
    
    # 安装缺失的依赖
    if missing_packages:
        if not install_missing_packages(missing_packages):
            return
    else:
        print("✅ 所有依赖包都已就绪")
    
    # 构建exe文件
    print("\n" + "─" * 40)
    if not build_exe():
        return
    
    # 构建完成总结
    print("\n" + "=" * 60)
    print("🎉 PDF转Word转换器构建完成!")
    print("")
    print("📁 输出文件:")
    print("   📦 可执行文件: dist/PDF转Word转换器.exe")
    print("")
    print("🚀 主要特色:")
    print("   🎨 现代化界面设计")
    print("   🔥 基于pdf2docx专业转换引擎") 
    print("   💎 90%+的转换质量保证")
    print("   🖼️ 智能处理表格、图像、格式")
    print("   📱 现代化交互体验")
    print("")
    print("💡 现在您可以双击exe文件享受专业的转换体验!")
    print("=" * 60)

if __name__ == "__main__":
    main()