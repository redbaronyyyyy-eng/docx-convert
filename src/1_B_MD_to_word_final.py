import os
import sys
import subprocess
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from pathlib import Path
import re
import threading

# 尝试导入 python-docx
try:
    from docx import Document
    from docx.oxml.ns import qn
    HAS_DOCX_LIB = True
except ImportError:
    HAS_DOCX_LIB = False

# ==============================================================================
# 模块 1: Word 标点/字体修复逻辑 (v1.3)
# ==============================================================================

def set_font(run, font_name):
    """锁定 Run 的字体槽位"""
    run.font.name = font_name
    r = run._element
    rPr = r.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn('w:ascii'), font_name)
    rFonts.set(qn('w:hAnsi'), font_name)
    rFonts.set(qn('w:eastAsia'), font_name)

def is_chinese_char(char):
    return '\u4e00' <= char <= '\u9fa5'

def is_pure_english(text):
    return not any(is_chinese_char(c) for c in text)

def smart_punc_convert(text, mode):
    """
    智能标点转换逻辑 v1.3：
    1. [URL保护] 保护 http/www。
    2. [缩写保护] 保护 U.S.A. / T.S. Eliot (单字母+点)。
    3. [夹心保护] 保护 Vue.js / GlobalSecurity.org (字母+点+字母)。
    4. [数字保护] 保护 1.1 / 2026. (数字+点)。
    5. 其余转中文标点。
    """
    
    # --- 1. URL 保护 ---
    url_pattern = re.compile(r'(https?://[\w\-\./?=&%:+@#~]+|www\.[\w\-\./?=&%:+@#~]+)')
    urls = []
    def save_url(match):
        urls.append(match.group(0))
        return f"_URL_PROTECTED_{len(urls)-1}_"
    text = url_pattern.sub(save_url, text)

    # --- 2. 缩写词保护 (U.S.A. / A.B.C. / T.S. Eliot) ---
    # 逻辑：匹配 "单字母 + 点"，且该字母前面不能是字母。
    # 例如：
    # "U.S.A." -> "U." 匹配 (前面是空或非字母), "S." 匹配 (前面是点), "A." 匹配。
    # "end." -> "d." 不匹配 (因为d前面是n)。
    text = re.sub(r'(?<![a-zA-Z])([a-zA-Z])\.', r'\1_DOT_ACRO_RESERVED_', text)

    # --- 3. 英文夹心点保护 (GlobalSecurity.org) ---
    # 逻辑：点左右都是字母 (处理上一步没覆盖到的长单词内部点)
    text = re.sub(r'([a-zA-Z])\.([a-zA-Z])', r'\1_DOT_EN_RESERVED_\2', text)

    # --- 4. 常规标点转换 ---
    if mode == 'en':
        cn_to_en = {'，': ',', '！': '!', '？': '?', '：': ':', '；': ';', '（': '(', '）': ')'}
        for k, v in cn_to_en.items():
            text = text.replace(k, v)
        text = text.replace('。', '.')
    else:
        # 基础标点转中文
        en_to_cn_basic = {',': '，', '!': '！', '?': '？', ':': '：', ';': '；', '(': '（', ')': '）'}
        for k, v in en_to_cn_basic.items():
            text = text.replace(k, v)
        
        # --- 5. 数字点保护 ---
        # 保护数字后的点（序号或小数，如 1.1 或 2017.）
        text = re.sub(r'(\d)\.', r'\1_DOT_DIGIT_RESERVED_', text)
        
        # --- 6. 剩余点转中文句号 ---
        text = text.replace('.', '。')
        
        # 还原数字点
        text = text.replace('_DOT_DIGIT_RESERVED_', '.')

    # --- 7. 还原被保护的内容 ---
    # 还原缩写点 (U.S.A.)
    text = text.replace('_DOT_ACRO_RESERVED_', '.')
    # 还原夹心点 (GlobalSecurity.org)
    text = text.replace('_DOT_EN_RESERVED_', '.')
    
    # 还原 URL
    def restore_url(match):
        idx = int(match.group(1))
        return urls[idx]
    text = re.sub(r'_URL_PROTECTED_(\d+)_', restore_url, text)

    return text

def process_mixed_quotes(text):
    # 统一标准化引号
    text = re.sub(r'[“”"]', '"', text)
    text = re.sub(r"[‘’']", "'", text)
    
    # 保护英文撇号 (It's, users')
    text = re.sub(r"([a-zA-Z])'([a-zA-Z])", r"\1_EN_RSQ_\2", text)
    text = re.sub(r"([a-zA-Z])'(\s|[\u4e00-\u9fa5]|[,。！？：；（）]|$)", r"\1_EN_RSQ_\2", text)

    # 处理双引号
    def double_quote_replacer(match):
        inner = match.group(1)
        return f"EN_Q_START{inner}EN_Q_END" if is_pure_english(inner) else f"“{inner}”"
    text = re.sub(r'"([^"]*)"', double_quote_replacer, text)

    # 处理单引号
    def single_quote_replacer(match):
        inner = match.group(1)
        return f"EN_SQ_START{inner}EN_SQ_END" if is_pure_english(inner) else f"‘{inner}’"
    text = re.sub(r"'([^']*)'", single_quote_replacer, text)

    text = text.replace("_EN_RSQ_", "EN_RSQ_ONLY")
    return text

def process_paragraph_ultimate(paragraph):
    full_text = "".join([run.text for run in paragraph.runs])
    if not full_text.strip(): return

    has_chinese = any(is_chinese_char(c) for c in full_text)
    has_alpha = bool(re.search(r'[a-zA-Z]', full_text))

    if has_chinese and not has_alpha: mode = 'cn'
    elif has_alpha and not has_chinese: mode = 'en'
    else: mode = 'mix'

    processed_text = smart_punc_convert(full_text, mode)
    
    if mode == 'mix' or mode == 'en':
        processed_text = process_mixed_quotes(processed_text)
    else:
        processed_text = re.sub(r'["“”]', '"', processed_text)
        while '"' in processed_text:
            processed_text = processed_text.replace('"', '“', 1).replace('"', '”', 1)
        processed_text = re.sub(r"['‘’]", "'", processed_text)
        while "'" in processed_text:
            processed_text = processed_text.replace("'", "‘", 1).replace("'", "’", 1)

    paragraph.clear()
    i = 0
    while i < len(processed_text):
        if processed_text.startswith("EN_Q_START", i):
            run, i = paragraph.add_run("“"), i + 10
            set_font(run, "Times New Roman")
        elif processed_text.startswith("EN_Q_END", i):
            run, i = paragraph.add_run("”"), i + 8
            set_font(run, "Times New Roman")
        elif processed_text.startswith("EN_SQ_START", i):
            run, i = paragraph.add_run("‘"), i + 11
            set_font(run, "Times New Roman")
        elif processed_text.startswith("EN_SQ_END", i):
            run, i = paragraph.add_run("’"), i + 9
            set_font(run, "Times New Roman")
        elif processed_text.startswith("EN_RSQ_ONLY", i):
            run, i = paragraph.add_run("’"), i + 11
            set_font(run, "Times New Roman")
        else:
            char = processed_text[i]
            run = paragraph.add_run(char)
            # 字体策略
            if char.isdigit() or char == '.' or (not is_chinese_char(char) and mode == 'en'):
                set_font(run, "Times New Roman")
            elif mode == 'cn':
                set_font(run, "宋体")
            else:
                if is_chinese_char(char) or char in '，。！？：；（）——“”‘’':
                    set_font(run, "宋体")
                else:
                    set_font(run, "Times New Roman")
            i += 1

def run_fix_word_logic(parent_window):
    if not HAS_DOCX_LIB:
        messagebox.showerror("缺少依赖", "需要 python-docx 库。\npip install python-docx")
        return

    file_path = filedialog.askopenfilename(
        parent=parent_window,
        title="选择 Word 文档", 
        filetypes=[("Word 文档", "*.docx")]
    )
    if not file_path: return
    
    try:
        doc = Document(file_path)
        for para in doc.paragraphs: process_paragraph_ultimate(para)
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs: process_paragraph_ultimate(para)
        
        output_path = os.path.join(os.path.dirname(file_path), f"精修最终版_{os.path.basename(file_path)}")
        doc.save(output_path)
        messagebox.showinfo("成功", f"处理完成！\n\n已完美修复 U.S.A. 及各类网址格式。\n文件：{os.path.basename(output_path)}", parent=parent_window)
    except Exception as e:
        messagebox.showerror("错误", f"处理失败: {str(e)}", parent=parent_window)


# ==============================================================================
# 模块 2: MD/DOCX 转论文格式 (保持不变)
# ==============================================================================

def check_pandoc_installed():
    try:
        result = subprocess.run(['pandoc', '--version'], capture_output=True, text=True)
        return result.returncode == 0
    except FileNotFoundError:
        return False

def get_script_directory():
    if getattr(sys, 'frozen', False):
        return Path(sys.executable).parent
    else:
        return Path(__file__).parent

def find_style_template():
    script_dir = get_script_directory()
    possible_names = ['thesis-style.docx', 'my-style.docx', 'reference.docx']
    for name in possible_names:
        template_path = script_dir / name
        if template_path.exists(): return template_path
    return None

def get_file_type(file_path):
    suffix = Path(file_path).suffix.lower()
    if suffix in ['.md', '.markdown']: return 'markdown'
    elif suffix == '.docx': return 'docx'
    return 'unknown'

def convert_md_to_docx(md_path, style_template, options=None):
    md_path = Path(md_path)
    style_template = Path(style_template)
    output_path = md_path.parent / f"{md_path.stem}_论文格式.docx"
    
    cmd = [
        'pandoc', str(md_path), '-o', str(output_path),
        f'--reference-doc={style_template}',
        '-f', 'markdown+east_asian_line_breaks', '--wrap=none',
    ]
    if options:
        if options.get('toc'): cmd.extend(['--toc', '--toc-depth=3'])
        if options.get('numbering'): cmd.append('--number-sections')
    
    try:
        result = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8')
        if result.returncode == 0: return True, output_path
        return False, result.stderr or result.stdout or '未知错误'
    except Exception as e:
        return False, str(e)

def convert_docx_to_docx(docx_path, style_template, options=None):
    docx_path = Path(docx_path)
    style_template = Path(style_template)
    if docx_path.resolve() == style_template.resolve(): return False, "输入文件不能与样式模板是同一个文件"
    
    output_path = docx_path.parent / f"{docx_path.stem}_论文格式.docx"
    if output_path.exists() and output_path.resolve() == docx_path.resolve():
        output_path = docx_path.parent / f"{docx_path.stem}_论文格式_new.docx"
    
    cmd = [
        'pandoc', str(docx_path), '-o', str(output_path),
        f'--reference-doc={style_template}',
        '-f', 'docx', '-t', 'docx', '--wrap=none',
    ]
    if options:
        if options.get('toc'): cmd.extend(['--toc', '--toc-depth=3'])
        if options.get('numbering'): cmd.append('--number-sections')
    
    try:
        result = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8')
        if result.returncode == 0: return True, output_path
        return False, result.stderr or result.stdout or '未知错误'
    except Exception as e:
        return False, str(e)

def convert_file(file_path, style_template, options=None):
    file_type = get_file_type(file_path)
    if file_type == 'markdown': return convert_md_to_docx(file_path, style_template, options)
    elif file_type == 'docx': return convert_docx_to_docx(file_path, style_template, options)
    return False, f"不支持的文件格式: {Path(file_path).suffix}"

def show_options_dialog(parent_window):
    options = {'toc': True, 'numbering': True}
    dialog = tk.Toplevel(parent_window)
    dialog.title('转换选项')
    dialog.geometry('350x220')
    dialog.attributes('-topmost', True)
    
    toc_var = tk.BooleanVar(value=True)
    numbering_var = tk.BooleanVar(value=True)
    
    tk.Label(dialog, text='MD/DOCX 转论文格式配置', font=('微软雅黑', 12, 'bold')).pack(pady=10)
    options_frame = tk.Frame(dialog)
    options_frame.pack(pady=10)
    
    tk.Checkbutton(options_frame, text='生成目录 (--toc)', variable=toc_var).pack(anchor='w', padx=20)
    tk.Checkbutton(options_frame, text='章节自动编号 (--number-sections)', variable=numbering_var).pack(anchor='w', padx=20)
    
    result = {'confirmed': False}
    def on_confirm():
        options['toc'] = toc_var.get()
        options['numbering'] = numbering_var.get()
        result['confirmed'] = True
        dialog.destroy()
    
    tk.Button(dialog, text='开始转换', command=on_confirm, width=12).pack(pady=10)
    parent_window.wait_window(dialog)
    return options if result['confirmed'] else None

def show_progress_window(parent_window, files, style_template, options):
    progress_win = tk.Toplevel(parent_window)
    progress_win.title('转换进度')
    progress_win.geometry('500x350')
    progress_win.attributes('-topmost', True)
    
    tk.Label(progress_win, text='正在转换...', font=('微软雅黑', 12, 'bold')).pack(pady=10)
    progress_var = tk.DoubleVar()
    progress_bar = ttk.Progressbar(progress_win, variable=progress_var, maximum=len(files), length=400)
    progress_bar.pack(pady=10)
    
    current_file_var = tk.StringVar(value='准备中...')
    tk.Label(progress_win, textvariable=current_file_var, font=('微软雅黑', 9)).pack(pady=5)
    
    result_text = tk.Text(progress_win, height=10, font=('Consolas', 9), state='disabled')
    result_text.pack(fill='both', expand=True, padx=20, pady=10)
    result_text.tag_config('success', foreground='green')
    result_text.tag_config('error', foreground='red')

    def append_result(text, success=True):
        result_text.configure(state='normal')
        tag = 'success' if success else 'error'
        result_text.insert('end', text + '\n', tag)
        result_text.see('end')
        result_text.configure(state='disabled')

    def do_convert():
        for i, file_path in enumerate(files):
            file_name = Path(file_path).name
            current_file_var.set(f'[{i+1}/{len(files)}] 正在处理: {file_name}')
            progress_win.update()
            
            success, info = convert_file(file_path, style_template, options)
            if success: append_result(f'✓ {file_name} -> {Path(info).name}', True)
            else: append_result(f'✗ {file_name}: {info}', False)
            
            progress_var.set(i + 1)
        
        current_file_var.set('所有任务已完成')
        tk.Button(progress_win, text='关闭', command=progress_win.destroy).pack(pady=5)

    progress_win.after(100, do_convert)
    parent_window.wait_window(progress_win)

def run_md_to_thesis_logic(parent_window):
    if not check_pandoc_installed():
        messagebox.showerror('错误', 'Pandoc未安装！\n请访问 https://pandoc.org/installing.html 下载安装。', parent=parent_window)
        return
    style_template = find_style_template()
    if not style_template:
        response = messagebox.askyesno('未找到样式模板', 
            '未在脚本目录找到 thesis-style.docx 样式模板。\n是否手动选择？', parent=parent_window)
        if response:
            style_template = filedialog.askopenfilename(
                title='选择论文样式模板文件 (thesis-style.docx)',
                filetypes=[('Word文档', '*.docx')],
                parent=parent_window
            )
            if not style_template: return
        else: return
    file_paths = filedialog.askopenfilenames(
        title='选择文件', filetypes=[('支持的文件', '*.md *.markdown *.docx')], parent=parent_window
    )
    if not file_paths: return
    options = show_options_dialog(parent_window)
    if not options: return
    show_progress_window(parent_window, list(file_paths), style_template, options)

# ==============================================================================
# 主界面
# ==============================================================================

class MainApp:
    def __init__(self, root):
        self.root = root
        self.root.title("论文排版辅助工具箱")
        self.root.geometry("500x350")
        self.root.resizable(False, False)
        
        style = ttk.Style()
        style.configure("Big.TButton", font=("微软雅黑", 12), padding=10)

        tk.Label(root, text="论文排版辅助工具箱", font=("微软雅黑", 18, "bold")).pack(pady=20)
        tk.Label(root, text="请选择要执行的操作：", font=("微软雅黑", 10)).pack(pady=5)
        
        btn_frame = tk.Frame(root)
        btn_frame.pack(expand=True, fill='both', padx=50, pady=20)
        
        self.btn_convert = ttk.Button(btn_frame, text="① 格式转换 (MD/Docx → 论文排版)", style="Big.TButton", command=self.launch_converter)
        self.btn_convert.pack(fill='x', pady=10)
        
        self.btn_fix = ttk.Button(btn_frame, text="② 精修 Word (智能修复标点/引号/字体)", style="Big.TButton", command=self.launch_fixer)
        self.btn_fix.pack(fill='x', pady=10)

        tk.Label(root, text="作者：Claude | v1.3 | U.S.A./网址/GlobalSecurity.org 完美修复版", fg="gray", font=("Arial", 8)).pack(side='bottom', pady=5)

    def launch_converter(self):
        run_md_to_thesis_logic(self.root)

    def launch_fixer(self):
        run_fix_word_logic(self.root)

def main():
    root = tk.Tk()
    w, h = 500, 350
    ws, hs = root.winfo_screenwidth(), root.winfo_screenheight()
    root.geometry(f"{w}x{h}+{int((ws/2)-(w/2))}+{int((hs/2)-(h/2))}")
    app = MainApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()