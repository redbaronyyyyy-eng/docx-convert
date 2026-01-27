"""
MD to Docx Perfect Converter
=============================
High-quality Markdown to Docx conversion with:
- Formula (LaTeX/Math) support via Pandoc
- Smart punctuation and font fixing (v1.6)
- Math element preservation

Usage:
    python md_to_docx.py input.md [-r reference.docx]
"""

import os
import re
import subprocess
import shutil
import tempfile
from pathlib import Path
from copy import deepcopy

try:
    from docx import Document
    from docx.oxml.ns import qn
    from docx.text.run import Run
except ImportError:
    Document = None

# ==============================================================================
# Module 1: Logic from word_refiner.py (v1.6) + Math Safety Structure
# ==============================================================================

def set_font(run, font_name):
    """Set the font for a run (Western, East Asia, etc.)"""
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
    Smart punctuation conversion logic v1.6:
    1. Protect URLs and abbreviations.
    2. [NEW] Force convert digit separators to English (2020:10 -> 2020:10).
    3. Regular punctuation conversion.
    """

    # --- 1. URL Protection ---
    url_pattern = re.compile(r'(https?://[\w\-\./?=&%:+@#~]+|www\.[\w\-\./?=&%:+@#~]+)')
    urls = []
    def save_url(match):
        urls.append(match.group(0))
        return f"_URL_PROTECTED_{len(urls)-1}_"
    text = url_pattern.sub(save_url, text)

    # --- 2. Abbreviation Protection (U.S.A. / T.S. Eliot) ---
    text = re.sub(r'(?<![a-zA-Z])([a-zA-Z])\.', r'\1_DOT_ACRO_RESERVED_', text)

    # --- 3. Inner Dot Protection (GlobalSecurity.org) ---
    text = re.sub(r'([a-zA-Z])\.([a-zA-Z])', r'\1_DOT_EN_RESERVED_\2', text)

    # --- 4. [NEW] Digit separator forced to English (2020:10 -> 2020:10) ---
    digit_sep_map = {
        ':': ':', ',': ',', '.': '.', ';': ';', '?': '?', '!': '!',
        '-': '-', '~': '~', '-': '-', '~': '~'
    }

    def fix_digit_sep(match):
        d1 = match.group(1)
        sym = match.group(2)
        new_sym = digit_sep_map.get(sym, sym)
        return f"{d1}_DIG_SEP_{ord(new_sym)}_"

    text = re.sub(r'(\d)([：，。；？！—～－:;,?!~.\-])(?=\d)', fix_digit_sep, text)

    # --- 5. Regular Conversion ---
    if mode == 'en':
        cn_to_en = {',': ',', '!': '!', '?': '?', ':': ':', ';': ';', '(': '(', ')': ')'}
        for k, v in cn_to_en.items():
            text = text.replace(k, v)
        text = text.replace('.', '.')
    else:
        en_to_cn_basic = {',': ',', '!': '!', '?': '?', ':': ':', ';': ';', '(': '(', ')': ')'}
        for k, v in en_to_cn_basic.items():
            text = text.replace(k, v)

        # --- 6. Digit Dot Protection (1.) ---
        text = re.sub(r'(\d)\.', r'\1_DOT_DIGIT_RESERVED_', text)
        text = text.replace('.', '.')
        text = text.replace('_DOT_DIGIT_RESERVED_', '.')

    # --- 8. Restore Protected Content ---
    text = re.sub(r'_DIG_SEP_(\d+)_', lambda m: chr(int(m.group(1))), text)
    text = text.replace('_DOT_ACRO_RESERVED_', '.')
    text = text.replace('_DOT_EN_RESERVED_', '.')

    def restore_url(match):
        idx = int(match.group(1))
        return urls[idx]
    text = re.sub(r'_URL_PROTECTED_(\d+)_', restore_url, text)

    return text

def process_mixed_quotes(text):
    """
    Quote processing v2.0: Prioritize matching paired quotes, then handle remaining.
    """
    # 1. Normalize to straight quotes
    text = re.sub(r'["""]', '"', text)
    text = re.sub(r"[''']", "'", text)

    # 2. Protect apostrophes in contractions (It's)
    text = re.sub(r"([a-zA-Z])'([a-zA-Z])", r"\1_EN_RSQ_\2", text)

    # 3. Process double quote pairs
    def double_quote_replacer(match):
        inner = match.group(1)
        return f"EN_Q_START{inner}EN_Q_END" if is_pure_english(inner) else "\u201c" + inner + "\u201d"
    text = re.sub(r'"([^"]*)"', double_quote_replacer, text)

    # 4. Process single quote pairs
    def single_quote_replacer(match):
        inner = match.group(1)
        return f"EN_SQ_START{inner}EN_SQ_END" if is_pure_english(inner) else "\u2018" + inner + "\u2019"
    text = re.sub(r"'([^']*)'", single_quote_replacer, text)

    # 5. Fallback for remaining single quotes
    text = re.sub(r"(^|[\s(\[])'", r"\1EN_SQ_START", text)
    text = text.replace("'", "EN_RSQ_ONLY")

    # Restore protected markers
    text = text.replace("_EN_RSQ_", "EN_RSQ_ONLY")
    return text

def process_english_parentheses(text):
    """
    Detect: If parentheses contain only ASCII characters, force to English format marker.
    """
    def repl(match):
        content = match.group(1)
        return f"EN_PAR_L{content}EN_PAR_R"

    text = re.sub(r'[(\uff08]([\x00-\x7f]*?)[)\uff09]', repl, text)
    return text

# Helper to generate run elements
_TEMP_DOC = None
def get_temp_run_element(text, font_name):
    global _TEMP_DOC
    if _TEMP_DOC is None:
        _TEMP_DOC = Document()
    p = _TEMP_DOC.add_paragraph()
    run = p.add_run(text)
    set_font(run, font_name)
    return deepcopy(run._element)

def process_paragraph_ultimate(paragraph):
    """
    Apply punctuation/font fixing while PRESERVING Math (OMath) elements.
    """
    # 1. Analyze Mode
    full_text = paragraph.text
    if not full_text.strip(): return

    has_chinese = any(is_chinese_char(c) for c in full_text)
    has_alpha = bool(re.search(r'[a-zA-Z]', full_text))

    if has_chinese and not has_alpha: mode = 'cn'
    elif has_alpha and not has_chinese: mode = 'en'
    else: mode = 'mix'

    # 2. Iterate and Rebuild Children
    p_element = paragraph._element
    new_children = []
    current_run_group = []

    def flush_run_group():
        if not current_run_group:
            return

        group_text = "".join([Run(child, paragraph).text for child in current_run_group])
        if not group_text:
            return

        # --- Apply v1.6 Logic ---
        processed_text = smart_punc_convert(group_text, mode)

        if mode == 'mix' or mode == 'en':
            processed_text = process_mixed_quotes(processed_text)
        else:
            processed_text = re.sub(r'["""]', '"', processed_text)
            while '"' in processed_text:
                processed_text = processed_text.replace('"', '"', 1).replace('"', '"', 1)
            processed_text = re.sub(r"[''']", "'", processed_text)
            while "'" in processed_text:
                processed_text = processed_text.replace("'", "'", 1).replace("'", "'", 1)

        processed_text = process_english_parentheses(processed_text)

        # Build new runs
        token_markers = [
            ("EN_PAR_L", "(", 8, "Times New Roman"),
            ("EN_PAR_R", ")", 8, "Times New Roman"),
            ("EN_Q_START", """, 10, "Times New Roman"),
            ("EN_Q_END", """, 8, "Times New Roman"),
            ("EN_SQ_START", "'", 11, "Times New Roman"),
            ("EN_SQ_END", "'", 9, "Times New Roman"),
            ("EN_RSQ_ONLY", "'", 11, "Times New Roman")
        ]

        i = 0
        while i < len(processed_text):
            token_found = False
            for token, repl, jump, font in token_markers:
                if processed_text.startswith(token, i):
                    new_children.append(get_temp_run_element(repl, font))
                    i += jump
                    token_found = True
                    break

            if token_found: continue

            char = processed_text[i]

            # Font Strategy (v1.6): ASCII < 128 -> TNR
            target_font = None
            if ord(char) < 128:
                target_font = "Times New Roman"
            elif mode == 'cn':
                target_font = "宋体"
            else:
                if is_chinese_char(char) or char in '，。！？：；（）——""''':
                    target_font = "宋体"
                else:
                    target_font = "Times New Roman"

            # Optimization: Accumulate characters with same font
            j = i + 1
            while j < len(processed_text):
                is_token = False
                for tm in token_markers:
                    if processed_text.startswith(tm[0], j):
                        is_token = True
                        break
                if is_token: break

                next_char = processed_text[j]
                next_font = None
                if ord(next_char) < 128:
                    next_font = "Times New Roman"
                elif mode == 'cn':
                    next_font = "宋体"
                else:
                    if is_chinese_char(next_char) or next_char in '，。！？：；（）——""''':
                        next_font = "宋体"
                    else:
                        next_font = "Times New Roman"

                if next_font != target_font: break
                j += 1

            chunk = processed_text[i:j]
            new_children.append(get_temp_run_element(chunk, target_font))
            i = j

        current_run_group.clear()

    for child in p_element:
        if child.tag == qn('w:r'):
            current_run_group.append(child)
        else:
            flush_run_group()
            new_children.append(child)

    flush_run_group()

    # 3. Replace Children
    p_element[:] = new_children

# ==============================================================================
# Main Conversion Logic
# ==============================================================================

def check_pandoc():
    """Verify Pandoc is installed."""
    try:
        subprocess.run(['pandoc', '--version'], capture_output=True, check=True)
        return True
    except (FileNotFoundError, subprocess.CalledProcessError):
        return False

def convert_md_to_docx_perfect(input_path, output_path=None, reference_doc=None):
    """
    Converts Markdown to Docx using Pandoc, then applies smart punctuation/font finishing.
    reference_doc: Optional path to a reference docx for styles.
    returns: (success: bool, message: str)
    """
    if not check_pandoc():
        return False, "Pandoc not found. Please install Pandoc."

    if not Document:
        return False, "python-docx not installed. Please pip install python-docx."

    input_path = Path(input_path).resolve()
    if output_path:
        output_path = Path(output_path).resolve()
    else:
        output_path = input_path.with_name(f"{input_path.stem}_perfect.docx")

    # Step 1: Pandoc Conversion
    with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tmp:
        temp_docx = Path(tmp.name)
    temp_docx.unlink()

    cmd = [
        'pandoc', str(input_path), '-o', str(temp_docx),
        '-f', 'markdown+tex_math_dollars+tex_math_single_backslash+east_asian_line_breaks',
        '-t', 'docx',
        '--wrap=none'
    ]

    if reference_doc:
        ref_path = Path(reference_doc).resolve()
        if ref_path.exists():
            cmd.append(f'--reference-doc={ref_path}')
        else:
            return False, f"Reference document not found: {reference_doc}"

    try:
        subprocess.run(cmd, check=True, capture_output=True)
    except subprocess.CalledProcessError as e:
        return False, f"Pandoc conversion failed: {e.stderr.decode()}"

    # Step 2: Post-processing with python-docx
    try:
        doc = Document(temp_docx)

        # Process Body
        for para in doc.paragraphs:
            process_paragraph_ultimate(para)

        # Process Tables
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        process_paragraph_ultimate(para)

        doc.save(output_path)
    except Exception as e:
        import traceback
        return False, f"Post-processing failed: {str(e)}\n{traceback.format_exc()}"
    finally:
        if temp_docx.exists():
            temp_docx.unlink()

    return True, str(output_path)

if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description="Convert MD to Docx with perfect punctuation & math support.")
    parser.add_argument("input_file", help="Input Markdown file")
    parser.add_argument("--reference", "-r", help="Optional reference docx for styles", default=None)

    args = parser.parse_args()

    print(f"Converting {args.input_file}...")
    if args.reference:
        print(f"Using reference: {args.reference}")

    ok, msg = convert_md_to_docx_perfect(args.input_file, reference_doc=args.reference)
    print(msg)
