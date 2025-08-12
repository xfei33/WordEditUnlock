import os
import ttkbootstrap as ttk
from ttkbootstrap.constants import *
from ttkbootstrap import Style
from tkinter import filedialog, messagebox
import zipfile
import tempfile
import shutil
import xml.etree.ElementTree as ET
import re
from tkinterdnd2 import DND_FILES, TkinterDnD
import ctypes
import webbrowser  # 添加导入webbrowser模块

class WordUnprotectApp:
    def __init__(self, root):
        self.root = root
        # 启用高DPI缩放
        self.enable_dpi_scaling()
        
        # 设置主题样式
        self.style = Style(theme='cosmo')
        
        self.root.title("Word文档解除编辑保护工具")
        self.root.geometry("600x450")
        self.root.resizable(True, True)
        self.root.resizable(False, False)
        
        # 创建主框架
        self.main_frame = ttk.Frame(self.root, padding=20)
        self.main_frame.pack(fill=BOTH, expand=YES)
        
        self.create_widgets()
    
    def enable_dpi_scaling(self):
        """启用高DPI缩放"""
        try:
            # Windows系统高DPI适配
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except:
            pass
        
    def create_widgets(self):
        # 标题标签 - 使用大号字体和主题色
        title_frame = ttk.Frame(self.main_frame)
        title_frame.pack(fill=X, pady=(0, 20))
        
        title_label = ttk.Label(
            title_frame,
            text="Word文档解除编辑保护工具",
            font=('Microsoft YaHei UI', 24, 'bold'),
            bootstyle="primary"
        )
        title_label.pack()
        
        # 说明标签 - 使用次要颜色
        desc_label = ttk.Label(
            self.main_frame,
            text="选择或拖放Word文档(.docx)到下方区域，解除其编辑保护",
            font=('Microsoft YaHei UI', 12),
            bootstyle="secondary",
            wraplength=500
        )
        desc_label.pack(pady=(0, 20))
        
        # 文件拖放区域 - 使用圆角边框和淡色背景
        self.drop_frame = ttk.Frame(
            self.main_frame,
            bootstyle="light",
            padding=20
        )
        self.drop_frame.pack(fill=BOTH, expand=YES, pady=(0, 20))
        
        # 添加虚线边框效果
        style = ttk.Style()
        style.configure('DropZone.TFrame', borderwidth=2, relief='solid')
        self.drop_frame['style'] = 'DropZone.TFrame'
        
        self.file_path_var = ttk.StringVar()
        self.drop_label = ttk.Label(
            self.drop_frame,
            text="将Word文档拖放到这里，或点击下方按钮选择文件",
            font=('Microsoft YaHei UI', 14),
            bootstyle="secondary"
        )
        self.drop_label.pack(pady=30)
        
        # 注册拖放事件
        self.drop_frame.drop_target_register(DND_FILES)
        self.drop_frame.dnd_bind('<<Drop>>', self.handle_drop)
        
        # 文件路径显示 - 使用只读输入框
        path_frame = ttk.Frame(self.drop_frame)
        path_frame.pack(fill=X, pady=(0, 20))
        
        self.file_path_entry = ttk.Entry(
            path_frame,
            textvariable=self.file_path_var,
            state='readonly',
            font=('Microsoft YaHei UI', 10)
        )
        self.file_path_entry.pack(side=LEFT, fill=X, expand=YES, padx=(0, 10))
        
        # 按钮区域
        button_frame = ttk.Frame(self.drop_frame)
        button_frame.pack(pady=10)
        
        # 自定义按钮样式 - 增加高度
        button_style = ttk.Style()
        button_style.configure('Tall.TButton', padding=(10, 8))
        
        # 浏览按钮 - 使用轮廓样式
        browse_button = ttk.Button(
            button_frame,
            text="浏览文件",
            command=self.browse_file,
            bootstyle="outline-primary",
            width=15,
            style='Tall.TButton'  # 应用自定义高度样式
        )
        browse_button.pack(side=LEFT, padx=10)
        
        # 解除保护按钮 - 使用主要样式
        unprotect_button = ttk.Button(
            button_frame,
            text="解除保护",
            command=self.unprotect_document,
            bootstyle="primary",
            width=15,
            style='Tall.TButton'  # 应用自定义高度样式
        )
        unprotect_button.pack(side=LEFT, padx=5)
        
        # 添加查看帮助按钮
        help_button = ttk.Button(
            button_frame,
            text="查看帮助",
            command=self.open_help_document,
            bootstyle="info",
            width=15,
            style='Tall.TButton'  # 应用自定义高度样式
        )
        help_button.pack(side=LEFT, padx=10)
        
        # 状态区域
        status_frame = ttk.Frame(self.main_frame)
        status_frame.pack(fill=X, pady=(0, 10))
        
        self.status_var = ttk.StringVar(value="准备就绪")
        self.status_label = ttk.Label(
            status_frame,
            textvariable=self.status_var,
            font=('Microsoft YaHei UI', 10),
            bootstyle="secondary"
        )
        self.status_label.pack(side=LEFT)

    # 添加打开帮助文档的方法
    def open_help_document(self):
        help_file_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Word文档编辑保护解除工具 使用文档.html")
        if os.path.exists(help_file_path):
            webbrowser.open(help_file_path)
            self.status_var.set("已打开使用文档")
        else:
            messagebox.showerror("错误", "找不到使用文档文件")

    def handle_drop(self, event):
        file_path = event.data
        if file_path.startswith('{') and file_path.endswith('}'):
            file_path = file_path[1:-1]
        if '} {' in file_path:
            file_path = file_path.split('} {')[0]
            if file_path.startswith('{'):
                file_path = file_path[1:]
        
        if file_path.lower().endswith('.docx'):
            self.file_path_var.set(file_path)
            self.status_var.set(f"已选择文件: {os.path.basename(file_path)}")
            self.drop_label.configure(
                text="文件已选择，点击'解除保护'按钮处理文件",
                bootstyle="success"
            )
        else:
            messagebox.showwarning("警告", "请选择Word文档(.docx)文件")
    
    def browse_file(self):
        file_path = filedialog.askopenfilename(
            title="选择Word文档",
            filetypes=[("Word文档", "*.docx")]
        )
        if file_path:
            self.file_path_var.set(file_path)
            self.status_var.set(f"已选择文件: {os.path.basename(file_path)}")
            self.drop_label.configure(
                text="文件已选择，点击'解除保护'按钮处理文件",
                bootstyle="success"
            )
    
    def unprotect_document(self):
        docx_path = self.file_path_var.get()
        
        if not docx_path or not os.path.exists(docx_path):
            messagebox.showerror("错误", "请选择有效的Word文档(.docx)文件")
            return
        
        try:
            self.status_var.set("正在处理...")
            self.root.update()
            
            # 创建临时目录
            temp_dir = tempfile.mkdtemp()
            
            try:
                # 解压docx文件
                with zipfile.ZipFile(docx_path, 'r') as zip_ref:
                    zip_ref.extractall(temp_dir)
                
                # 查找并修改settings.xml文件
                settings_path = os.path.join(temp_dir, 'word', 'settings.xml')
                
                if not os.path.exists(settings_path):
                    raise FileNotFoundError("无法找到settings.xml文件")
                
                # 修改XML文件
                with open(settings_path, 'r', encoding='utf-8') as f:
                    content = f.read()
                
                # 使用正则表达式查找并删除documentProtection标签
                pattern = r'<w:documentProtection[^>]*?/>|<w:documentProtection.*?</w:documentProtection>'
                new_content = re.sub(pattern, '', content, flags=re.DOTALL)
                
                if new_content != content:
                    with open(settings_path, 'w', encoding='utf-8') as f:
                        f.write(new_content)
                    self.status_var.set("已找到并删除文档保护设置")
                else:
                    self.status_var.set("未找到文档保护设置，文件可能未被保护")
                
                # 创建新的docx文件名
                file_dir, file_name = os.path.split(docx_path)
                base_name, ext = os.path.splitext(file_name)
                new_file_path = os.path.join(file_dir, f"{base_name}_已解除保护{ext}")
                
                # 重新打包文件
                self.create_new_docx(temp_dir, new_file_path)
                
                messagebox.showinfo("成功", f"文档保护已解除，新文件已保存为:\n{new_file_path}")
                self.status_var.set(f"处理完成: {os.path.basename(new_file_path)}")
                self.drop_label.configure(text="将Word文档拖放到这里，或点击浏览按钮选择文件")
                self.file_path_var.set("")
                
            finally:
                # 清理临时目录
                shutil.rmtree(temp_dir, ignore_errors=True)
                
        except Exception as e:
            messagebox.showerror("错误", f"处理文件时出错:\n{str(e)}")
            self.status_var.set("处理失败")
    
    def create_new_docx(self, source_dir, target_path):
        # 创建新的docx文件
        with zipfile.ZipFile(target_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
            for root, _, files in os.walk(source_dir):
                for file in files:
                    file_path = os.path.join(root, file)
                    arcname = os.path.relpath(file_path, source_dir)
                    zipf.write(file_path, arcname)

if __name__ == "__main__":
    root = TkinterDnD.Tk()
    app = WordUnprotectApp(root)
    root.mainloop()