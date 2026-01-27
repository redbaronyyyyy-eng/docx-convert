import os
import re
import subprocess
import shutil
import tempfile
from pathlib import Path

try:
    from docx import Document
    from docx.oxml.ns import qn
except ImportError:
    Document = None

# ==============================================================================
# Punctuation & Format Logic (Ported from 1_B_MD_to_word_final.py)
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
    Smart Punctuation Conversion:
    1. Protects URLs
    2. Protects Abbreviations (U.S.A.)
    3. Protects Inner Dots (GlobalSecurity.org)
    4. Converts punctuation based on mode (en/cn)
    5. Protects Decimal Points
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

    # --- 4. Conversion ---
    # Protect 'et al.' and 'et al.,'
    text = re.sub(r'(?i)(et\s+al)\.,', r'\1_DOT_COMMA_RESERVED_', text)
    text = re.sub(r'(?i)(et\s+al)\.', r'\1_DOT_RESERVED_', text)

    # --- 4. Conversion ---
    if mode == 'en':
        cn_to_en = {'，': ',', '！': '!', '？': '?', '：': ':', '；': ';', '（': '(', '）': ')'}
        for k, v in cn_to_en.items():
            text = text.replace(k, v)
        text = text.replace('。', '.')
    else:
        # Basic EN -> CN
        en_to_cn_basic = {',': '，', '!': '！', '?': '？', ':': '：', ';': '；', '(': '（', ')': '）'}
        for k, v in en_to_cn_basic.items():
            text = text.replace(k, v)
        
        # --- 5. Digit/Decimal Protection ---
        text = re.sub(r'(\d)\.', r'\1_DOT_DIGIT_RESERVED_', text)
        
        # --- 6. Remaining Dots -> Chinese Period ---
        text = text.replace('.', '。')
        
        # Restore Digits
        text = text.replace('_DOT_DIGIT_RESERVED_', '.')

    # --- 7. Restoration ---
    text = text.replace('_DOT_ACRO_RESERVED_', '.')
    text = text.replace('_DOT_EN_RESERVED_', '.')
    text = text.replace('_DOT_COMMA_RESERVED_', '.,')
    text = text.replace('_DOT_RESERVED_', '.')
    
    def restore_url(match):
        idx = int(match.group(1))
        return urls[idx]
    text = re.sub(r'_URL_PROTECTED_(\d+)_', restore_url, text)

    return text

def process_mixed_quotes(text):
    """Normalize quotes and handle English quotes in Chinese text"""
    text = re.sub(r'[“”"]', '"', text)
    text = re.sub(r"[‘’']", "'", text)
    
    # Protect apostrophes (It's, users')
    text = re.sub(r"([a-zA-Z])'([a-zA-Z])", r"\1_EN_RSQ_\2", text)
    text = re.sub(r"([a-zA-Z])'(\s|[\u4e00-\u9fa5]|[,。！？：；（）]|$)", r"\1_EN_RSQ_\2", text)

    # Double Quotes
    def double_quote_replacer(match):
        inner = match.group(1)
        return f"EN_Q_START{inner}EN_Q_END" if is_pure_english(inner) else f"“{inner}”"
    text = re.sub(r'"([^"]*)"', double_quote_replacer, text)

    # Single Quotes
    def single_quote_replacer(match):
        inner = match.group(1)
        return f"EN_SQ_START{inner}EN_SQ_END" if is_pure_english(inner) else f"‘{inner}’"
    text = re.sub(r"'([^']*)'", single_quote_replacer, text)

    text = text.replace("_EN_RSQ_", "EN_RSQ_ONLY")
    return text

from copy import deepcopy
from docx.text.run import Run

# Helper to generate run elements
_TEMP_DOC = None
def get_temp_run_element(text, font_name):
    global _TEMP_DOC
    if _TEMP_DOC is None:
        _TEMP_DOC = Document()
    p = _TEMP_DOC.add_paragraph()
    run = p.add_run(text)
    set_font(run, font_name)
    # Return a copy of the element so it can be inserted elsewhere
    return deepcopy(run._element)

def process_paragraph_ultimate(paragraph):
    """
    Apply punctuation/font fixing while PRESERVING Math (OMath) elements.
    We iterate over the raw XML children.
    """
    # 1. Analyze Mode (using all text, excluding math text usually fits)
    full_text = paragraph.text
    if not full_text.strip(): return

    has_chinese = any(is_chinese_char(c) for c in full_text)
    has_alpha = bool(re.search(r'[a-zA-Z]', full_text))

    if has_chinese and not has_alpha: mode = 'cn'
    elif has_alpha and not has_chinese: mode = 'en'
    else: mode = 'mix'

    # 2. Iterate and Rebuild Children
    # We cannot use paragraph.clear() because it kills Math.
    # We must replace w:r children with processed versions, keeping others.
    
    p_element = paragraph._element
    new_children = []
    
    for child in p_element:
        if child.tag == qn('w:r'):
            # It's a run, process it
            run = Run(child, paragraph)
            text = run.text
            if not text:
                new_children.append(child)
                continue
            
            # Apply Smart Punctuation to this segment
            # Note: Splitting runs might break cross-run regexes (like quote pairs),
            # but it is necessary to preserve Math in between.
            processed_text = smart_punc_convert(text, mode)
            
            if mode == 'mix' or mode == 'en':
                processed_text = process_mixed_quotes(processed_text)
            else:
                processed_text = re.sub(r'["“”]', '"', processed_text)
                # Naive quote toggle for local run
                # We can't maintain global state easily without multi-pass, 
                # but valid for most cases.
                temp_res = ""
                # Simple heuristic: if we have paired quotes in this run, fix them.
                # If not, naive replacement might be needed or leave simplified.
                # Re-using the logic from original but it relies on "while"
                s = processed_text
                while '"' in s:
                    s = s.replace('"', '“', 1).replace('"', '”', 1)
                s = re.sub(r"['‘’]", "'", s)
                while "'" in s:
                    s = s.replace("'", "‘", 1).replace("'", "’", 1)
                processed_text = s

            # Now build the new runs (segments)
            i = 0
            while i < len(processed_text):
                # Check for marker tokens
                token_found = False
                for token, repl, jump, font in [
                    ("EN_Q_START", "“", 10, "Times New Roman"),
                    ("EN_Q_END", "”", 8, "Times New Roman"),
                    ("EN_SQ_START", "‘", 11, "Times New Roman"),
                    ("EN_SQ_END", "’", 9, "Times New Roman"),
                    ("EN_RSQ_ONLY", "’", 11, "Times New Roman")
                ]:
                    if processed_text.startswith(token, i):
                        new_children.append(get_temp_run_element(repl, font))
                        i += jump
                        token_found = True
                        break
                
                if token_found: continue
                
                # Normal character
                char = processed_text[i]
                
                # Font Strategy
                target_font = None
                if char.isdigit() or char == '.' or (not is_chinese_char(char) and mode == 'en'):
                    target_font = "Times New Roman"
                elif mode == 'cn':
                    target_font = "宋体"
                else:
                    if is_chinese_char(char) or char in '，。！？：；（）——“”‘’':
                        target_font = "宋体"
                    else:
                        target_font = "Times New Roman"
                
                # Optimization: Accumulate characters with same font?
                # For now, character-by-character run generation is safest but verbose xml.
                # Let's try to group contiguous similar-font chars to avoid XML bloat.
                # Look ahead
                j = i + 1
                while j < len(processed_text):
                    # Check if next char is a special token
                    is_token = False
                    for t in ["EN_Q_START", "EN_Q_END", "EN_SQ_START", "EN_SQ_END", "EN_RSQ_ONLY"]:
                        if processed_text.startswith(t, j):
                            is_token = True
                            break
                    if is_token: break
                    
                    next_char = processed_text[j]
                    # Check font match
                    next_font = None
                    if next_char.isdigit() or next_char == '.' or (not is_chinese_char(next_char) and mode == 'en'):
                        next_font = "Times New Roman"
                    elif mode == 'cn':
                        next_font = "宋体"
                    else:
                        if is_chinese_char(next_char) or next_char in '，。！？：；（）——“”‘’':
                            next_font = "宋体"
                        else:
                            next_font = "Times New Roman"
                            
                    if next_font != target_font: break
                    j += 1
                
                chunk = processed_text[i:j]
                new_children.append(get_temp_run_element(chunk, target_font))
                i = j

        else:
            # Preserve Math, hyper links, proof errors, etc.
            new_children.append(child)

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
    # We use temporary file for the raw pandoc output to ensure we don't mess up if logic fails halfway
    temp_docx = input_path.parent / f".temp_{input_path.stem}.docx"
    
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
        return False, f"Post-processing failed: {str(e)}"
    finally:
        # Cleanup temp file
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
