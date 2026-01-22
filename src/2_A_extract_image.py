import tkinter as tk
from tkinter import filedialog
import zipfile
import os

def extract_images_from_docx():
    # 1. 创建并隐藏主窗口（用于弹窗，不显示主界面）
    root = tk.Tk()
    root.withdraw()

    print("正在等待用户选择 Word 文档...")
    
    # 2. 弹出窗口：选择要提取图片的 Word 文档 (.docx)
    docx_path = filedialog.askopenfilename(
        title="请选择要提取图片的 Word 文档",
        filetypes=[("Word Documents", "*.docx")]
    )

    if not docx_path:
        print("未选择文件，程序已取消。")
        return

    print(f"已选择文件: {docx_path}")
    print("正在等待用户选择保存位置...")

    # 3. 弹出窗口：选择图片保存的文件夹
    save_dir = filedialog.askdirectory(
        title="请选择图片保存的文件夹"
    )

    if not save_dir:
        print("未选择保存位置，程序已取消。")
        return

    print(f"图片将保存到: {save_dir}")

    # 4. 开始提取图片
    image_count = 0
    try:
        # docx 本质是 zip 文件，直接打开读取
        with zipfile.ZipFile(docx_path, 'r') as z:
            # 获取所有文件列表
            all_files = z.namelist()
            
            # Word 文档中的图片通常存储在 word/media/ 目录下
            media_files = [f for f in all_files if f.startswith('word/media/')]

            for media in media_files:
                # 获取文件名（例如 image1.png）
                filename = os.path.basename(media)
                
                # 如果文件名不为空（过滤掉文件夹路径）
                if filename:
                    # 构建目标保存路径
                    target_path = os.path.join(save_dir, filename)
                    
                    # 读取并写入文件
                    with open(target_path, "wb") as f_out:
                        f_out.write(z.read(media))
                    
                    image_count += 1
                    print(f"已保存: {filename}")

        print("-" * 30)
        print(f"处理完成！")
        print(f"共提取了 {image_count} 张图片。")
        print(f"保存位置: {save_dir}")
        
    except Exception as e:
        print(f"发生错误: {e}")
        # 如果不是 docx 文件或者文件损坏，可能会报错
        if not zipfile.is_zipfile(docx_path):
            print("错误提示：该文件似乎不是有效的 .docx 格式（请确保不是 .doc）。")

if __name__ == "__main__":
    extract_images_from_docx()