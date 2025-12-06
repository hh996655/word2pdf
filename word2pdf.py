import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os
import win32com.client as win32
from win32com.client import constants


class WordToPdfConverter:
    def __init__(self, root):
        self.root = root
        self.root.title("Word转PDF工具")
        self.root.geometry("600x500")
        self.root.resizable(True, True)

        # 初始化变量
        self.word_files = []
        self.output_folder = ""
        self.word_app = None

        # 创建UI组件
        self.create_widgets()

        # 启用拖放功能
        self.enable_drag_and_drop()

    def create_widgets(self):
        # 顶部按钮区域
        top_frame = tk.Frame(self.root, padx=10, pady=10)
        top_frame.pack(fill=tk.X)

        # 选择文件按钮
        select_file_btn = tk.Button(
            top_frame,
            text="选择文件",
            command=self.select_files,
            padx=15,
            pady=5
        )
        select_file_btn.pack(side=tk.LEFT, padx=5)

        # 选择输出文件夹按钮
        select_folder_btn = tk.Button(
            top_frame,
            text="选择输出文件夹",
            command=self.select_output_folder,
            padx=15,
            pady=5
        )
        select_folder_btn.pack(side=tk.LEFT, padx=5)

        # 清空列表按钮
        clear_btn = tk.Button(
            top_frame,
            text="清空列表",
            command=self.clear_list,
            padx=15,
            pady=5
        )
        clear_btn.pack(side=tk.RIGHT, padx=5)

        # 文件列表区域
        list_frame = tk.Frame(self.root, padx=10, pady=5)
        list_frame.pack(fill=tk.BOTH, expand=True)

        # 列表框
        self.file_listbox = tk.Listbox(
            list_frame,
            selectmode=tk.MULTIPLE,
            width=80
        )
        scrollbar = tk.Scrollbar(list_frame, orient=tk.VERTICAL)
        self.file_listbox.config(yscrollcommand=scrollbar.set)
        scrollbar.config(command=self.file_listbox.yview)

        self.file_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 拖放提示标签
        drag_label = tk.Label(
            list_frame,
            text="或拖拽文件到此处",
            fg="gray",
            font=("Arial", 10)
        )
        drag_label.pack(side=tk.BOTTOM, pady=10)

        # 进度条区域
        progress_frame = tk.Frame(self.root, padx=10, pady=10)
        progress_frame.pack(fill=tk.X, side=tk.BOTTOM)

        # 当前文件标签
        self.current_file_label = tk.Label(
            progress_frame,
            text="准备就绪",
            fg="blue"
        )
        self.current_file_label.pack(side=tk.TOP, padx=5, pady=5)

        # 进度条
        self.progress_bar = ttk.Progressbar(
            progress_frame,
            orient=tk.HORIZONTAL,
            length=500,
            mode='determinate'
        )
        self.progress_bar.pack(side=tk.TOP, padx=5, pady=5)

        # 开始转换按钮
        convert_btn = tk.Button(
            progress_frame,
            text="开始转换",
            command=self.start_conversion,
            bg="green",
            fg="white",
            padx=20,
            pady=8,
            font=("Arial", 12)
        )
        convert_btn.pack(side=tk.TOP, padx=5, pady=10)

    def enable_drag_and_drop(self):
        # 启用拖放功能（Windows平台的实现方式）
        try:
            self.root.drop_target_register('*')
            self.root.dnd_bind('<<Drop>>', self.on_drop)

            # 为列表框添加拖放视觉反馈
            self.file_listbox.bind('<Enter>', self.on_enter)
            self.file_listbox.bind('<Leave>', self.on_leave)
        except Exception as e:
            # 如果拖放功能不可用，静默处理
            pass

    def on_enter(self, event):
        # 鼠标进入列表框时的视觉反馈
        self.file_listbox.config(bg="#f0f0f0")

    def on_leave(self, event):
        # 鼠标离开列表框时恢复颜色
        self.file_listbox.config(bg="white")

    def on_drop(self, event):
        # 处理拖放的文件
        try:
            # 获取拖放的文件列表
            if hasattr(event, 'data'):
                files = self.root.tk.splitlist(event.data)
            else:
                # 某些平台可能使用不同的方式获取数据
                files = []

            for file in files:
                # 处理Windows平台的文件路径格式
                if file.startswith('{') and file.endswith('}'):
                    file = file[1:-1]
                if self.is_valid_word_file(file):
                    if file not in self.word_files:
                        self.word_files.append(file)
                        self.update_file_list()
        except Exception as e:
            messagebox.showerror("拖放错误", f"处理拖放文件时发生错误: {str(e)}")

    def select_files(self):
        # 打开文件选择对话框
        files = filedialog.askopenfilenames(
            title="选择Word文档",
            filetypes=(
                ("Word文档", "*.doc;*.docx"),
                ("所有文件", "*.*")
            )
        )

        for file in files:
            if file not in self.word_files:
                self.word_files.append(file)
                self.update_file_list()

    def select_output_folder(self):
        # 选择输出文件夹
        folder = filedialog.askdirectory(title="选择输出文件夹")
        if folder:
            self.output_folder = folder

    def clear_list(self):
        # 清空文件列表
        self.word_files.clear()
        self.file_listbox.delete(0, tk.END)
        self.current_file_label.config(text="准备就绪")
        self.progress_bar["value"] = 0

    def update_file_list(self):
        # 更新文件列表框
        self.file_listbox.delete(0, tk.END)
        for file in self.word_files:
            self.file_listbox.insert(tk.END, os.path.basename(file))

    def is_valid_word_file(self, file_path):
        # 检查是否为有效的Word文件
        valid_extensions = ['.doc', '.docx']
        return os.path.isfile(file_path) and os.path.splitext(file_path)[1].lower() in valid_extensions


    def check_word_via_registry(self):
        import winreg
        office_key_path = r"SOFTWARE\Microsoft\Office"
        try:
            with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, office_key_path) as office_key:
                i = 0
                while True:
                    try:
                        subkey_name = winreg.EnumKey(office_key, i)
                        # 检查是否为数字版本（如 16.0）
                        if "." in subkey_name and subkey_name.replace(".", "").replace("0", "").isdigit():
                            word_path = f"{office_key_path}\\{subkey_name}\\Word"
                            try:
                                with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, word_path):
                                    return True  # 找到 Word 注册表项
                            except FileNotFoundError:
                                pass
                        i += 1
                    except OSError:
                        break
        except FileNotFoundError:
            pass
        return False


    def start_conversion(self):
        # 开始转换过程
        if not self.word_files:
            messagebox.showwarning("警告", "请先添加要转换的Word文件")
            return

        # 检查是否安装了Microsoft Word
        if not self.check_word_via_registry():
            messagebox.showerror("错误", "未检测到Microsoft Word，请先安装Word软件。")
        # try:
        #     import winreg
        #     # 尝试打开Word的注册表项
        #     key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE,
        #                          r"SOFTWARE\Microsoft\Office\Word",
        #                          0, winreg.KEY_READ)
        #     winreg.CloseKey(key)
        # except Exception as e:
        #     messagebox.showerror("错误", "未检测到Microsoft Word，请先安装Word软件。")
        #     return

        # 初始化Word应用
        try:
            # 使用Dispatch而不是EnsureDispatch，避免生成缓存
            self.word_app = win32.Dispatch('Word.Application')
            self.word_app.Visible = False
            self.word_app.DisplayAlerts = 0  # 不显示任何警告
        except Exception as e:
            messagebox.showerror("错误", f"无法启动Word应用: {str(e)}\n\n请确保Microsoft Word已正确安装，并且没有被其他程序占用。")
            return

        # 执行转换
        try:
            self.convert_files()
        except Exception as e:
            messagebox.showerror("错误", f"转换过程中发生错误: {str(e)}")
        finally:
            # 关闭Word应用
            if self.word_app:
                try:
                    self.word_app.Quit()
                except Exception as e:
                    pass  # 如果关闭失败，忽略错误
                self.word_app = None

    def convert_files(self):
        # 转换文件
        total_files = len(self.word_files)
        self.progress_bar["maximum"] = total_files
        successful_conversions = 0

        for i, file_path in enumerate(self.word_files):
            try:
                # 更新进度
                current_file = os.path.basename(file_path)
                self.current_file_label.config(text=f"正在处理: {current_file}")
                self.progress_bar["value"] = i + 1
                self.root.update_idletasks()

                # 检查文件是否存在
                if not os.path.exists(file_path):
                    raise Exception("文件不存在")

                # 检查文件权限
                if not os.access(file_path, os.R_OK):
                    raise Exception("无读取文件权限")

                # 打开文档，使用绝对路径和只读模式
                doc = self.word_app.Documents.Open(
                    FileName=os.path.abspath(file_path),
                    ReadOnly=True,
                    AddToRecentFiles=False,
                    PasswordDocument="",
                    PasswordTemplate="",
                    Revert=False,
                    WritePasswordDocument="",
                    WritePasswordTemplate="",
                    Format=1  # wdOpenFormatAuto
                )

                # 确定输出文件名
                if self.output_folder:
                    # 确保输出文件夹存在
                    os.makedirs(self.output_folder, exist_ok=True)
                    file_name = os.path.basename(file_path)
                    pdf_file_name = os.path.splitext(file_name)[0] + ".pdf"
                    pdf_path = os.path.join(self.output_folder, pdf_file_name)
                else:
                    # 使用原文件目录
                    pdf_path = os.path.splitext(file_path)[0] + ".pdf"

                # 检查输出路径是否可写
                output_dir = os.path.dirname(pdf_path)
                if not os.access(output_dir, os.W_OK):
                    raise Exception("无写入输出文件夹权限")

                # 转换为PDF，使用简化的参数
                # 使用SaveAs方法而不是ExportAsFixedFormat，兼容性更好
                doc.SaveAs(
                    FileName=os.path.abspath(pdf_path),
                    FileFormat=17  # 17 代表 PDF 格式
                )

                # 关闭文档
                doc.Close(SaveChanges=False)

                successful_conversions += 1

            except Exception as e:
                error_msg = f"转换文件失败: {os.path.basename(file_path)}\n错误信息: {str(e)}"
                # 使用warning而不是error，让用户可以继续转换其他文件
                messagebox.showwarning("转换警告", error_msg)
                continue

        # 转换完成
        self.progress_bar["value"] = total_files
        self.current_file_label.config(text="转换完成")

        # 显示转换结果
        if successful_conversions > 0:
            result_msg = f"成功转换 {successful_conversions} 个文件\n"
            if successful_conversions != total_files:
                result_msg += f"转换失败 {total_files - successful_conversions} 个文件\n"

            if self.output_folder:
                result_msg += f"\nPDF文件保存在: {self.output_folder}"
                open_folder = messagebox.askyesno("转换完成", result_msg + "\n\n是否打开输出文件夹?")
                if open_folder:
                    try:
                        os.startfile(self.output_folder)
                    except Exception as e:
                        messagebox.showwarning("警告", f"无法打开文件夹: {str(e)}")
            else:
                result_msg += "\nPDF文件保存在原文件所在目录"
                messagebox.showinfo("转换完成", result_msg)
        else:
            messagebox.showwarning("转换完成", f"所有 {total_files} 个文件转换失败，请检查文件是否损坏或权限是否足够。")


def main():
    # 创建主窗口
    root = tk.Tk()

    # 设置窗口图标（可选）
    try:
        # 如果有图标文件，可以设置
        # root.iconbitmap('icon.ico')
        pass
    except Exception as e:
        pass

    # 创建应用实例
    app = WordToPdfConverter(root)

    # 运行主循环
    root.mainloop()


if __name__ == "__main__":
    main()