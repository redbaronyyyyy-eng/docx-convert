import streamlit as st
import utils
import os

st.set_page_config(page_title="Docx Conversion Toolkit", page_icon="📄", layout="wide")

st.title("📄 Docx Conversion Toolkit")
st.markdown("A unified interface for document processing utilities.")

# Sidebar Navigation
tool_selection = st.sidebar.radio(
    "Select Tool",
    [
        "Home",
        "1. Style Swapper",
        "2. Thesis Formatter (Pandoc)",
        "3. Word Refiner (Fix Punctuation)",
        "4. Image Extractor",
        "5. Docx -> Markdown",
        "6. MD (Perfect) -> Docx",
        "7. PDF -> Images"
    ]
)

st.sidebar.markdown("---")
st.sidebar.markdown(f"Current Working Directory: `{os.getcwd()}`")

# ==============================================================================
# Home
# ==============================================================================
if tool_selection == "Home":
    st.markdown("""
    ### Welcome!
    Select a tool from the sidebar to get started.

    **Available Tools:**
    1. **Style Swapper**: Inject styles (styles.xml, theme1.xml) from a template Docx into another Docx.
    2. **Thesis Formatter**: Convert Markdown or Docx to a Thesis-formatted Docx using Pandoc and a reference template.
    3. **Word Refiner**: Fix mixed Chinese/English punctuation, fonts, and protect special patterns (e.g. U.S.A., URLs).
    4. **Image Extractor**: Extract all images from a Docx file into a Zip archive.
    5. **Docx -> Markdown**: Convert Docx to Markdown text, stripping images.
    6. **MD (Perfect) -> Docx**: High-quality Markdown to Docx conversion with correct formula support and smart punctuation.
    7. **PDF -> Images**: Convert each page of a PDF to a separate image (PNG/JPEG).
    """)

# ==============================================================================
# 1. Style Swapper
# ==============================================================================
elif tool_selection == "1. Style Swapper":
    st.header("1. Style Swapper")
    st.markdown("Inject styles from a **Source Template** into a **Target Document**.")

    col1, col2 = st.columns(2)
    with col1:
        source_file = st.file_uploader("Upload Template (Source Styles)", type=['docx'])
    with col2:
        target_file = st.file_uploader("Upload Content (Target to Apply)", type=['docx'])

    if source_file and target_file:
        if st.button("Swap Styles"):
            with st.spinner("Swapping styles..."):
                result_buffer, error_msg = utils.swap_styles_logic(source_file, target_file)

                if result_buffer:
                    st.success("Styles swapped successfully!")
                    st.download_button(
                        label="Download Result",
                        data=result_buffer,
                        file_name=f"Styled_{target_file.name}",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                    )
                else:
                    st.error(f"Error: {error_msg}")

# ==============================================================================
# 2. Thesis Formatter (Pandoc)
# ==============================================================================
elif tool_selection == "2. Thesis Formatter (Pandoc)":
    st.header("2. Thesis Formatter")
    st.markdown("Convert Markdown or Docx to Thesis Format using Pandoc.")

    if not os.path.exists('/usr/local/bin/pandoc') and not os.path.exists('/usr/bin/pandoc') and not os.path.exists('/opt/homebrew/bin/pandoc'):
         st.warning("⚠️ Warning: Pandoc might not be found. Ensure it is installed in system path.")

    input_file = st.file_uploader("Upload File (MD/Docx)", type=['md', 'markdown', 'docx'])
    style_file = st.file_uploader("Upload Style Template (Reference Docx)", type=['docx'])

    st.write("Options:")
    toc = st.checkbox("Generate Table of Contents", value=True)
    numbering = st.checkbox("Number Sections", value=True)

    if input_file and style_file:
        if st.button("Convert to Thesis Format"):
            with st.spinner("Converting..."):
                options = {'toc': toc, 'numbering': numbering}
                result_data, error_msg = utils.convert_to_thesis_logic(input_file, style_file, options)

                if result_data:
                    st.success("Conversion successful!")
                    st.download_button(
                        label="Download Thesis Docx",
                        data=result_data,
                        file_name=f"Thesis_{os.path.splitext(input_file.name)[0]}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                    )
                else:
                    st.error(f"Conversion Failed: {error_msg}")

# ==============================================================================
# 3. Word Refiner
# ==============================================================================
elif tool_selection == "3. Word Refiner (Fix Punctuation)":
    st.header("3. Word Refiner")
    st.markdown("Automatically fix punctuation (including digit separators like 2020:10), unify fonts (ASCII -> TNR), and protect special terms (e.g. U.S.A., URLs).")

    input_file = st.file_uploader("Upload Docx", type=['docx'])

    if input_file:
        if st.button("Refine Document"):
            with st.spinner("Processing... paragraphs and tables..."):
                result_buffer, error_msg = utils.correct_punctuation_logic(input_file)

                if result_buffer:
                    st.success("Refinement complete!")
                    st.download_button(
                        label="Download Refined Docx",
                        data=result_buffer,
                        file_name=f"Refined_{input_file.name}",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                    )
                else:
                    st.error(f"Error: {error_msg}")

# ==============================================================================
# 4. Image Extractor
# ==============================================================================
elif tool_selection == "4. Image Extractor":
    st.header("4. Image Extractor")
    st.markdown("Extract all images from a Word document into a Zip file.")

    input_file = st.file_uploader("Upload Docx", type=['docx'])

    if input_file:
        if st.button("Extract Images"):
            with st.spinner("Extracting..."):
                zip_buffer, count, error_msg = utils.extract_images_logic(input_file)

                if zip_buffer and count > 0:
                    st.success(f"Extracted {count} images!")
                    st.download_button(
                        label="Download Images (Zip)",
                        data=zip_buffer,
                        file_name=f"Images_{os.path.splitext(input_file.name)[0]}.zip",
                        mime="application/zip"
                    )
                elif zip_buffer and count == 0:
                     st.warning("No images found in document.")
                else:
                    st.error(f"Error: {error_msg}")

# ==============================================================================
# 5. Docx -> Markdown
# ==============================================================================
elif tool_selection == "5. Docx -> Markdown":
    st.header("5. Docx -> Markdown")
    st.markdown("Convert Docx to Markdown (stripping images).")

    input_file = st.file_uploader("Upload Docx", type=['docx'])

    if input_file:
        if st.button("Convert to Markdown"):
            with st.spinner("Converting..."):
                result_buffer, error_msg = utils.docx_to_md_logic(input_file)

                if result_buffer:
                    st.success("Converted successfully!")
                    st.download_button(
                        label="Download Markdown",
                        data=result_buffer,
                        file_name=f"{os.path.splitext(input_file.name)[0]}.md",
                        mime="text/markdown"
                    )
                else:
                    st.error(f"Error: {error_msg}")

# ==============================================================================
# 6. MD (Perfect) -> Docx
# ==============================================================================
elif tool_selection == "6. MD (Perfect) -> Docx":
    st.header("6. MD (Perfect) -> Docx")
    st.markdown("Convert Markdown to Docx with **Formula Support** and **Smart Punctuation**.")

    input_file = st.file_uploader("Upload Markdown", type=['md', 'markdown'])
    reference_file = st.file_uploader("Upload Reference Style Template (Optional)", type=['docx'])

    if input_file:
        if st.button("Convert to Docx"):
            with st.spinner("Converting and Refining..."):
                # Save uploaded file
                temp_input = utils.save_uploaded_file_to_temp(input_file)
                temp_ref = None
                if reference_file:
                    temp_ref = utils.save_uploaded_file_to_temp(reference_file)

                if temp_input:
                    try:
                        # Import the script dynamically
                        import importlib.util
                        spec = importlib.util.spec_from_file_location("MD_Convert", os.path.join("src", "md_to_docx.py"))
                        md_convert_module = importlib.util.module_from_spec(spec)
                        if spec and spec.loader:
                            spec.loader.exec_module(md_convert_module)

                            success, result_path = md_convert_module.convert_md_to_docx_perfect(temp_input, reference_doc=temp_ref)

                            if success and os.path.exists(result_path):
                                with open(result_path, "rb") as f:
                                    data = f.read()

                                st.success("Conversion successful!")
                                st.download_button(
                                    label="Download Final Docx",
                                    data=data,
                                    file_name=f"{os.path.splitext(input_file.name)[0]}.docx",
                                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                                )
                                # Clean up output
                                try:
                                    os.remove(result_path)
                                except: pass
                            else:
                                st.error(f"Conversion failed: {result_path}")
                        else:
                            st.error("Failed to load conversion module.")
                    except Exception as e:
                        st.error(f"Error: {str(e)}")
                    finally:
                        try:
                            os.remove(temp_input)
                        except: pass
                        if temp_ref:
                            try:
                                os.remove(temp_ref)
                            except: pass
                else:
                    st.error("Failed to save input file.")

# ==============================================================================
# 7. PDF -> Images
# ==============================================================================
elif tool_selection == "7. PDF -> Images":
    st.header("7. PDF -> Images")
    st.markdown("Convert each page of a PDF file into a separate image.")

    input_file = st.file_uploader("Upload PDF", type=['pdf'])

    col1, col2 = st.columns(2)
    with col1:
        dpi = st.selectbox("Resolution (DPI)", [150, 200, 300], index=1)
    with col2:
        fmt = st.selectbox("Image Format", ["png", "jpeg"], index=0)

    st.info("⚠️ Note: This feature requires **poppler** to be installed. On macOS: `brew install poppler`")

    if input_file:
        if st.button("Convert to Images"):
            with st.spinner("Converting PDF pages to images..."):
                zip_buffer, count, error_msg = utils.pdf_to_images_logic(input_file, dpi=dpi, fmt=fmt)

                if zip_buffer and count > 0:
                    st.success(f"Successfully converted {count} pages to images!")
                    st.download_button(
                        label="Download Images (Zip)",
                        data=zip_buffer,
                        file_name=f"{os.path.splitext(input_file.name)[0]}_images.zip",
                        mime="application/zip"
                    )
                elif count == 0 and not error_msg:
                    st.warning("The PDF appears to be empty.")
                else:
                    st.error(f"Error: {error_msg}")
