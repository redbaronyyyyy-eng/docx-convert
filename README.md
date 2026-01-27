# Docx Conversion Toolkit

A unified document conversion toolkit with a Streamlit web interface.

---

## Features

1. **Style Swapper** - Extract styles from a template document and inject into target document
2. **Thesis Formatter (Pandoc)** - Convert Markdown/Docx to thesis format
3. **Word Refiner** - Smart fix for Chinese/English mixed punctuation and fonts (v1.6)
4. **Image Extractor** - Batch extract images from Word documents
5. **Docx -> Markdown** - Convert Word to Markdown (strip images)
6. **MD (Perfect) -> Docx** - High-quality Markdown to Docx (supports LaTeX formulas)
7. **PDF -> Images** - Convert each page of a PDF to separate images

---

## Installation

### 1. Clone or Download

```bash
git clone https://github.com/YOUR_USERNAME/docx-convert.git
cd docx-convert
```

### 2. Create Virtual Environment

**macOS / Linux:**
```bash
python3 -m venv venv
source venv/bin/activate
```

**Windows (CMD):**
```cmd
python -m venv venv
venv\Scripts\activate.bat
```

**Windows (PowerShell):**
```powershell
python -m venv venv
.\venv\Scripts\Activate.ps1
```

### 3. Install Dependencies

```bash
pip install -r requirements.txt
```

### 4. Install Pandoc (Optional, for format conversion)

Visit [Pandoc Official Website](https://pandoc.org/installing.html) to download and install.

### 5. Install Poppler (Required for PDF -> Images)

**macOS:**
```bash
brew install poppler
```

**Ubuntu/Debian:**
```bash
sudo apt-get install poppler-utils
```

**Windows:**
1. Download from: https://github.com/oschwartz10612/poppler-windows/releases
2. Extract to a folder (e.g., `C:\poppler`)
3. Add `C:\poppler\Library\bin` to your system PATH

---

## Usage

### Method 1: Terminal / Command Line

**macOS / Linux:**
```bash
cd /path/to/docx-convert
source venv/bin/activate
streamlit run app.py
```

**Windows (CMD):**
```cmd
cd C:\path\to\docx-convert
venv\Scripts\activate.bat
streamlit run app.py
```

**Windows (PowerShell):**
```powershell
cd C:\path\to\docx-convert
.\venv\Scripts\Activate.ps1
streamlit run app.py
```

---

### Method 2: One-Click Launch Scripts

#### macOS: `ClickMe.command`

1. **Configure Path**: Edit `ClickMe.command` and change the path:
   ```bash
   cd /YOUR/PROJECT/PATH/HERE  # Change to your actual path
   ```

2. **Grant Permission**: Open Terminal and run:
   ```bash
   chmod +x /path/to/docx-convert/ClickMe.command
   ```

3. **Run**: Double-click `ClickMe.command`

> **Note**: On first run, macOS may show a security prompt. Go to "System Settings -> Privacy & Security" to allow.

---

#### Windows: `ClickMe.bat` (Recommended)

1. **Configure Path**: Right-click `ClickMe.bat` -> Edit, and change the path:
   ```batch
   cd /d "C:\YOUR\PROJECT\PATH\HERE"
   ```
   Change to your actual project folder path, e.g.:
   ```batch
   cd /d "C:\Users\YourName\Documents\docx-convert"
   ```

2. **Run**: Double-click `ClickMe.bat`

---

#### Windows: `ClickMe.ps1` (PowerShell)

1. **Enable Script Execution** (one-time, run as Administrator):
   ```powershell
   Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
   ```

2. **Configure Path**: Edit `ClickMe.ps1` and change the path:
   ```powershell
   $ProjectPath = "C:\YOUR\PROJECT\PATH\HERE"
   ```

3. **Run**: Right-click `ClickMe.ps1` -> "Run with PowerShell"

---

## Project Structure

```
docx-convert/
├── app.py                  # Streamlit Web app main entry
├── utils.py                # Core utility functions
├── requirements.txt        # Python dependencies
├── ClickMe.command         # macOS one-click launch script
├── ClickMe.bat             # Windows CMD one-click launch script
├── ClickMe.ps1             # Windows PowerShell one-click launch script
├── .gitignore              # Git ignore rules
├── LICENSE                 # MIT License
├── README.md               # Documentation
└── src/                    # Core feature scripts
    ├── style_swapper.py    # Style injection tool
    ├── md_to_thesis.py     # MD/Docx to thesis format
    ├── image_extractor.py  # Extract images from Docx
    ├── md_to_docx.py       # Perfect MD to Docx converter
    ├── md_to_docx_legacy.py # Legacy MD to Docx converter
    ├── docx_to_md.py       # Docx to Markdown converter
    └── pdf_to_images.py    # PDF to images converter
```

---

## Dependencies

### Python Packages
- Python 3.11+
- streamlit
- python-docx
- watchdog
- pdf2image
- Pillow

### System Dependencies
- **Pandoc** - For MD/Docx format conversion
- **Poppler** - For PDF to images conversion

---

## Troubleshooting

### Windows: "python is not recognized"
Make sure Python is added to your system PATH during installation.

### Windows: PowerShell script execution error
Run this command as Administrator:
```powershell
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
```

### PDF conversion error: "poppler not found"
Make sure Poppler is installed and added to your system PATH.

### macOS: "App can't be opened because it is from an unidentified developer"
Go to System Settings -> Privacy & Security -> Allow the app.

---

## License

MIT License
