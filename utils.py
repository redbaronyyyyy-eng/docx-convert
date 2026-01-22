import os
import re
import zipfile
import subprocess
import shutil
import tempfile
from io import BytesIO
from pathlib import Path
from docx import Document
from docx.oxml.ns import qn

# ==============================================================================
# Helper: Save UploadedFile to Temp
# ==============================================================================
def save_uploaded_file_to_temp(uploaded_file):
    """Saves a Streamlit UploadedFile to a temporary file and returns the path."""
    try:
        suffix = Path(uploaded_file.name).suffix
        with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
            tmp.write(uploaded_file.getvalue())
            return tmp.name
    except Exception as e:
        print(f"Error saving temp file: {e}")
        return None

# ==============================================================================
# Feature 1: Swap Styles (1_A_word_form.py)
# ==============================================================================
def swap_styles_logic(source_file, target_file):
    """
    Source: file-like object (the template)
    Target: file-like object (the content)
    Returns: BytesIO of the new docx
    """
    files_to_replace = ['word/styles.xml', 'word/theme/theme1.xml']
    source_data = {}
    
    # Read source styles
    try:
        with zipfile.ZipFile(source_file, 'r') as source_zip:
            all_source_files = source_zip.namelist()
            for filename in files_to_replace:
                if filename in all_source_files:
                    source_data[filename] = source_zip.read(filename)
    except Exception as e:
        return None, f"Error reading source file: {str(e)}"

    output_buffer = BytesIO()
    
    try:
        with zipfile.ZipFile(target_file, 'r') as target_zip:
            with zipfile.ZipFile(output_buffer, 'w') as output_zip:
                for item in target_zip.infolist():
                    if item.filename in source_data:
                        output_zip.writestr(item.filename, source_data[item.filename])
                    else:
                        output_zip.writestr(item, target_zip.read(item.filename))
    except Exception as e:
        return None, f"Error processing target file: {str(e)}"
        
    output_buffer.seek(0)
    return output_buffer, None


# ==============================================================================
# Feature 2: Fix Punctuation & Fonts (1_B_MD_to_word_final.py)
# ==============================================================================
def set_font(run, font_name):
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
    # 1. URL Protection
    url_pattern = re.compile(r'(https?://[\w\-\./?=&%:+@#~]+|www\.[\w\-\./?=&%:+@#~]+)')
    urls = []
    def save_url(match):
        urls.append(match.group(0))
        return f"_URL_PROTECTED_{len(urls)-1}_"
    text = url_pattern.sub(save_url, text)

    # 2. Abbreviation Protection (e.g. U.S.A.)
    text = re.sub(r'(?<![a-zA-Z])([a-zA-Z])\.', r'\1_DOT_ACRO_RESERVED_', text)

    # 3. Inner Dot Protection (e.g. GlobalSecurity.org)
    text = re.sub(r'([a-zA-Z])\.([a-zA-Z])', r'\1_DOT_EN_RESERVED_\2', text)

    # 4. Conversion
    if mode == 'en':
        cn_to_en = {'，': ',', '！': '!', '？': '?', '：': ':', '；': ';', '（': '(', '）': ')'}
        for k, v in cn_to_en.items():
            text = text.replace(k, v)
        text = text.replace('。', '.')
    else:
        en_to_cn_basic = {',': '，', '!': '！', '?': '？', ':': '：', ';': '；', '(': '（', ')': '）'}
        for k, v in en_to_cn_basic.items():
            text = text.replace(k, v)
        
        # Digit Dot Protection (1.1)
        text = re.sub(r'(\d)\.', r'\1_DOT_DIGIT_RESERVED_', text)
        text = text.replace('.', '。')
        text = text.replace('_DOT_DIGIT_RESERVED_', '.')

    # 5. Restoration
    text = text.replace('_DOT_ACRO_RESERVED_', '.')
    text = text.replace('_DOT_EN_RESERVED_', '.')
    
    def restore_url(match):
        idx = int(match.group(1))
        return urls[idx]
    text = re.sub(r'_URL_PROTECTED_(\d+)_', restore_url, text)
    return text

def process_mixed_quotes(text):
    text = re.sub(r'[“”"]', '"', text)
    text = re.sub(r"[‘’']", "'", text)
    text = re.sub(r"([a-zA-Z])'([a-zA-Z])", r"\1_EN_RSQ_\2", text)
    text = re.sub(r"([a-zA-Z])'(\s|[\u4e00-\u9fa5]|[,。！？：；（）]|$)", r"\1_EN_RSQ_\2", text)

    def double_quote_replacer(match):
        inner = match.group(1)
        return f"EN_Q_START{inner}EN_Q_END" if is_pure_english(inner) else f"“{inner}”"
    text = re.sub(r'"([^"]*)"', double_quote_replacer, text)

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

def correct_punctuation_logic(uploaded_file):
    """
    Refines punctuation/fonts in the docx.
    Returns BytesIO.
    """
    try:
        doc = Document(uploaded_file)
        for para in doc.paragraphs:
            process_paragraph_ultimate(para)
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        process_paragraph_ultimate(para)
        
        output_buffer = BytesIO()
        doc.save(output_buffer)
        output_buffer.seek(0)
        return output_buffer, None
    except Exception as e:
        return None, str(e)


# ==============================================================================
# Feature 3: Image Extraction (2_A_extract_image.py)
# ==============================================================================
def extract_images_logic(uploaded_file):
    """
    Returns a BytesIO containing a zip file of all images.
    """
    output_zip_buffer = BytesIO()
    count = 0
    
    try:
        with zipfile.ZipFile(uploaded_file, 'r') as z_in:
            all_files = z_in.namelist()
            media_files = [f for f in all_files if f.startswith('word/media/')]
            
            with zipfile.ZipFile(output_zip_buffer, 'w', zipfile.ZIP_DEFLATED) as z_out:
                for media in media_files:
                    filename = os.path.basename(media)
                    if filename:
                        image_data = z_in.read(media)
                        z_out.writestr(filename, image_data)
                        count += 1
                        
        output_zip_buffer.seek(0)
        return output_zip_buffer, count, None
    except Exception as e:
        return None, 0, str(e)


# ==============================================================================
# Feature 4: Pandoc Conversions (1_B_MD_to_word_final.py & 9_A_docx_to_MD.py)
# ==============================================================================
def run_pandoc_conversion(input_path, output_path, reference_doc=None, to_format='docx', options=None):
    cmd = ['pandoc', input_path, '-o', output_path]
    
    if reference_doc:
        cmd.append(f'--reference-doc={reference_doc}')
    
    if to_format == 'docx':
        # Check source type for appropriate flag
        if input_path.endswith('.md'):
            cmd.extend(['-f', 'markdown+east_asian_line_breaks', '--wrap=none'])
        else: # docx -> docx (reformatting)
             cmd.extend(['-f', 'docx', '-t', 'docx', '--wrap=none'])

        # Options
        if options and options.get('toc'):
            cmd.extend(['--toc', '--toc-depth=3'])
        if options and options.get('numbering'):
            cmd.append('--number-sections')
            
    elif to_format == 'markdown':
        cmd.extend(['-f', 'docx', '-t', 'markdown'])

    try:
        result = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8')
        if result.returncode == 0:
            return True, ""
        return False, result.stderr or result.stdout
    except Exception as e:
        return False, str(e)

def convert_to_thesis_logic(uploaded_input, uploaded_style, options):
    """
    MD/DOCX -> Thesis styled DOCX
    """
    # Create temp files
    in_tmp = save_uploaded_file_to_temp(uploaded_input)
    style_tmp = save_uploaded_file_to_temp(uploaded_style) if uploaded_style else None
    
    if not in_tmp: return None, "Failed to save input file."
    
    out_tmp = in_tmp + "_output.docx"
    
    # Needs absolute path for pandoc mostly
    success, msg = run_pandoc_conversion(in_tmp, out_tmp, reference_doc=style_tmp, to_format='docx', options=options)
    
    result_data = None
    if success and os.path.exists(out_tmp):
        with open(out_tmp, 'rb') as f:
            result_data = BytesIO(f.read())
            
    # Cleanup
    try:
        if os.path.exists(in_tmp): os.remove(in_tmp)
        if style_tmp and os.path.exists(style_tmp): os.remove(style_tmp)
        if os.path.exists(out_tmp): os.remove(out_tmp)
    except:
        pass
        
    return result_data, msg

def docx_to_md_logic(uploaded_file):
    """
    DOCX -> Markdown (Strip Images)
    """
    in_tmp = save_uploaded_file_to_temp(uploaded_file)
    if not in_tmp: return None, "Failed to save input file."
    
    # Pandoc output to stdout to strip images
    cmd = ['pandoc', in_tmp, '-f', 'docx', '-t', 'markdown']
    
    try:
        result = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8')
        if result.returncode != 0:
            return None, f"Pandoc Error: {result.stderr}"
        
        raw_md = result.stdout
        # Strip images: ![maybe text](maybe link)
        clean_md = re.sub(r'!\[.*?\]\(.*?\)', '', raw_md)
        clean_md = re.sub(r'\n{3,}', '\n\n', clean_md)
        
        output_buffer = BytesIO(clean_md.encode('utf-8'))
        
        # Cleanup
        try:
            os.remove(in_tmp)
        except: pass
        
        return output_buffer, None
        
    except Exception as e:
        return None, str(e)
