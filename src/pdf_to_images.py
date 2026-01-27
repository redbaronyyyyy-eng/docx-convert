"""
PDF to Images Converter
=======================
Convert each page of a PDF file to a separate image.

Features:
- Supports PNG and JPEG formats
- Adjustable DPI (resolution)
- Provides both GUI file picker and programmatic interface

Requirements:
- pdf2image: pip install pdf2image
- poppler: brew install poppler (macOS)
"""

import tkinter as tk
from tkinter import filedialog
import os


def convert_pdf_to_images(pdf_path: str, output_dir: str, fmt: str = 'png', dpi: int = 200) -> tuple:
    """
    Convert PDF to images (programmatic interface).

    Args:
        pdf_path: PDF file path
        output_dir: Image output directory
        fmt: Image format ('png' or 'jpeg')
        dpi: Resolution (default 200)

    Returns:
        tuple: (success: bool, result: list of image paths or error message)
    """
    try:
        from pdf2image import convert_from_path
    except ImportError:
        return False, "Missing pdf2image library. Please run: pip install pdf2image"

    if not os.path.exists(pdf_path):
        return False, f"File not found: {pdf_path}"

    if not os.path.exists(output_dir):
        os.makedirs(output_dir)

    try:
        # Convert PDF to image list
        images = convert_from_path(pdf_path, dpi=dpi)

        saved_paths = []
        base_name = os.path.splitext(os.path.basename(pdf_path))[0]

        for i, image in enumerate(images, start=1):
            # Generate filename: original_name_page_number.format
            filename = f"{base_name}_page_{i:03d}.{fmt}"
            save_path = os.path.join(output_dir, filename)

            # Save image
            if fmt.lower() == 'jpeg':
                image.save(save_path, 'JPEG', quality=95)
            else:
                image.save(save_path, 'PNG')

            saved_paths.append(save_path)

        return True, saved_paths

    except Exception as e:
        error_msg = str(e)
        if "poppler" in error_msg.lower() or "pdftoppm" in error_msg.lower():
            return False, "Poppler is required. On macOS, run: brew install poppler"
        return False, f"Conversion failed: {error_msg}"


def pdf_to_images():
    """
    GUI version: Pop up file picker to select PDF and output directory.
    """
    # 1. Create and hide main window
    root = tk.Tk()
    root.withdraw()

    print("Waiting for user to select PDF file...")

    # 2. Select PDF file
    pdf_path = filedialog.askopenfilename(
        title="Select PDF file to convert",
        filetypes=[("PDF Files", "*.pdf")]
    )

    if not pdf_path:
        print("No file selected. Operation cancelled.")
        return

    print(f"Selected file: {pdf_path}")
    print("Waiting for user to select output folder...")

    # 3. Select output directory
    output_dir = filedialog.askdirectory(
        title="Select folder to save images"
    )

    if not output_dir:
        print("No folder selected. Operation cancelled.")
        return

    print(f"Images will be saved to: {output_dir}")
    print("Converting...")

    # 4. Execute conversion
    success, result = convert_pdf_to_images(pdf_path, output_dir)

    if success:
        print("-" * 30)
        print(f"Conversion complete!")
        print(f"Generated {len(result)} images.")
        print(f"Save location: {output_dir}")
        for path in result:
            print(f"  - {os.path.basename(path)}")
    else:
        print(f"Conversion failed: {result}")


if __name__ == "__main__":
    pdf_to_images()
