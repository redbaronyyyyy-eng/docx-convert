import tkinter as tk
from tkinter import filedialog, messagebox
import zipfile
import os
import shutil

def swap_styles(source_path, target_path):
    """
    核心逻辑：读取源文件的样式XML，注入到目标文件生成新文件
    """
    # 定义输出文件的名称
    dir_name = os.path.dirname(target_path)
    base_name = os.path.basename(target_path)
    output_path = os.path.join(dir_name, f"【已套用样式】_{base_name}")

    # 需要替换的核心样式文件
    # styles.xml 控制段落、字体样式
    # theme1.xml 控制主题颜色和字体方案（可选，为了更彻底的套用，建议替换）
    files_to_replace = ['word/styles.xml', 'word/theme/theme1.xml']
    
    # 存储源文件的样式数据
    source_data = {}

    try:
        # 1. 从源文件（模板）中读取样式数据
        with zipfile.ZipFile(source_path, 'r') as source_zip:
            all_source_files = source_zip.namelist()
            for filename in files_to_replace:
                if filename in all_source_files:
                    source_data[filename] = source_zip.read(filename)
                else:
                    print(f"提示：源文件中未找到 {filename}，将跳过此项。")

        # 2. 创建新文件：复制目标文件内容，但替换样式文件
        with zipfile.ZipFile(target_path, 'r') as target_zip:
            with zipfile.ZipFile(output_path, 'w') as output_zip:
                # 遍历目标文件中的每一个小文件
                for item in target_zip.infolist():
                    # 如果这个文件是我们想要替换的样式文件，并且源文件里也有这个样式
                    if item.filename in source_data:
                        # 写入源文件的样式数据
                        output_zip.writestr(item.filename, source_data[item.filename])
                    else:
                        # 否则，照搬目标文件原有的内容（正文、图片等）
                        output_zip.writestr(item, target_zip.read(item.filename))
        
        return output_path, True, ""

    except Exception as e:
        return None, False, str(e)

def main():
    # 创建一个隐藏的主窗口，用于弹窗
    root = tk.Tk()
    root.withdraw() # 隐藏主窗口
    
    #这是为了让弹窗在macOS上能显示在最前面
    root.lift()
    root.attributes('-topmost', True)
    
    # 1. 弹出第一个窗口：选择模板文件（Source）
    messagebox.showinfo("步骤 1/2", "请选择【包含正确样式】的 Word 文档 (.docx)")
    source_file = filedialog.askopenfilename(
        title="选择样式模板文件",
        filetypes=[("Word 文档", "*.docx")]
    )
    
    if not source_file:
        print("用户取消了操作")
        return

    # 2. 弹出第二个窗口：选择需要修改的文件（Target）
    root.attributes('-topmost', True) # 再次置顶，防止窗口跑后面去
    messagebox.showinfo("步骤 2/2", "请选择【需要修改】的 Word 文档 (.docx)")
    target_file = filedialog.askopenfilename(
        title="选择需要套用样式的目标文件",
        filetypes=[("Word 文档", "*.docx")]
    )

    if not target_file:
        print("用户取消了操作")
        return

    # 3. 执行样式替换
    print("正在处理...")
    output_path, success, error_msg = swap_styles(source_file, target_file)

    # 4. 结果反馈
    root.attributes('-topmost', True)
    if success:
        messagebox.showinfo("成功", f"样式套用完成！\n新文件已保存为：\n{os.path.basename(output_path)}\n\n位置与原文件相同。")
        # 自动在 Finder 中选中新文件 (macOS 特有命令)
        os.system(f"open -R '{output_path}'")
    else:
        messagebox.showerror("错误", f"处理过程中出错：\n{error_msg}")

    root.destroy()

if __name__ == "__main__":
    main()