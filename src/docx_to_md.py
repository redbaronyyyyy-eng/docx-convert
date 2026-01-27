import tkinter as tk
from tkinter import filedialog, messagebox
import subprocess
import os
import re
import shutil

def convert_docx_to_md_no_images():
    # 1. 检查是否安装了 Pandoc
    if not shutil.which("pandoc"):
        messagebox.showerror("错误", "未检测到 Pandoc！\n请先安装 Pandoc 并添加到系统环境变量。")
        return

    # 2. 初始化 Tkinter 窗口（隐藏主窗口，只显示对话框）
    root = tk.Tk()
    root.withdraw()

    # 3. 弹出文件选择窗口
    file_path = filedialog.askopenfilename(
        title="请选择要转换的 Word 文档 (.docx)",
        filetypes=[("Word 文档", "*.docx")]
    )

    # 如果用户点击取消
    if not file_path:
        print("未选择文件，操作取消。")
        return

    try:
        # 4. 构建输出路径 (与原文件同目录，同名，后缀改为 .md)
        output_path = os.path.splitext(file_path)[0] + ".md"

        # 5. 调用 Pandoc 进行转换
        # 我们不直接让 Pandoc 输出文件，而是通过 stdout 获取内容，
        # 这样我们可以拦截内容并在 Python 中删除图片标签。
        cmd = [
            'pandoc',
            file_path,
            '-f', 'docx',      # 输入格式
            '-t', 'markdown'   # 输出格式
        ]

        # 执行命令 (注意：Windows下可能需要指定 encoding='utf-8')
        result = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8')

        if result.returncode != 0:
            raise Exception(f"Pandoc 转换出错:\n{result.stderr}")

        raw_md = result.stdout

        # 6. 后处理：使用正则删除图片标签
        # 匹配模式：![任意文字](任意链接)
        # re.DOTALL 确保它可以跨行匹配（虽然图片标签通常在同一行）
        clean_md = re.sub(r'!\[.*?\]\(.*?\)', '', raw_md)
        
        # 可选：清理因此产生的多余空行（连续3个以上换行变成2个）
        clean_md = re.sub(r'\n{3,}', '\n\n', clean_md)

        # 7. 写入最终的 .md 文件
        with open(output_path, 'w', encoding='utf-8') as f:
            f.write(clean_md)

        # 8. 成功提示
        messagebox.showinfo("成功", f"转换完成！\n\n已保存为：\n{output_path}")

    except Exception as e:
        messagebox.showerror("错误", f"发生错误：\n{str(e)}")

if __name__ == "__main__":
    convert_docx_to_md_no_images()
