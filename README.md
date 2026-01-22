# Docx Conversion Toolkit

📄 一站式文档转换工具箱 | All-in-one Document Conversion Toolkit

---

## ✨ 功能特性 | Features

1. **Style Swapper** - 从模板文档提取样式，注入到目标文档
2. **Thesis Formatter (Pandoc)** - Markdown/Docx 转论文格式
3. **Word Refiner** - 智能修复中英文混排标点、字体
4. **Image Extractor** - 批量提取 Word 文档中的图片
5. **Docx → Markdown** - Word 转 Markdown（去除图片）
6. **MD (Perfect) → Docx** - 高质量 Markdown 转 Docx（支持 LaTeX 公式）

---

## 📦 安装 | Installation

### 1. 克隆或下载项目

```bash
git clone https://github.com/redbaronyyyyy-eng/docx-convert.git
cd docx-convert
```

### 2. 创建虚拟环境

```bash
python3 -m venv venv
source venv/bin/activate  # macOS/Linux
```

### 3. 安装依赖

```bash
python3 -m pip install -r requirements.txt
```

### 4. 安装 Pandoc（可选，用于格式转换功能）

访问 [Pandoc 官网](https://pandoc.org/installing.html) 下载安装。

---

## 🚀 使用方法 | Usage

### 方法一：终端启动

```bash
cd /你的项目路径/docx-convert
source venv/bin/activate
streamlit run app.py
```

### 方法二：双击 ClickMe.command（macOS）

#### 步骤 1：配置路径

编辑 `ClickMe.command` 文件，将路径改为你的实际项目路径：

```bash
# ⚠️ 请将下面的路径改成你本机的项目文件夹路径
cd /YOUR/PROJECT/PATH/HERE  # ← 改成你的路径，如 /Users/yourname/docx-convert
```

#### 步骤 2：赋予执行权限

打开 **终端（Terminal）** 应用，执行以下命令：

```bash
chmod +x /你的路径/docx-convert/ClickMe.command
```

**示例：**

```bash
chmod +x /Users/yourname/docx-convert/ClickMe.command
```

#### 步骤 3：双击运行

完成上述配置后，双击 `ClickMe.command` 文件即可自动启动应用。

> 💡 **提示**：首次运行时，macOS 可能会弹出安全提示。请前往「系统设置 → 隐私与安全性」中允许运行。

---

## 📁 项目结构 | Project Structure

```
docx-convert/
├── app.py              # Streamlit Web 应用主入口
├── utils.py            # 核心工具函数
├── requirements.txt    # Python 依赖
├── ClickMe.command     # macOS 一键启动脚本
├── .gitignore          # Git 忽略规则
├── README.md           # 说明文档
└── src/                # 核心功能脚本
    ├── 1_A_word_form.py
    ├── 1_B_MD_to_word_final.py
    ├── 2_A_extract_image.py
    ├── 3_MD_sin_to_docx.py
    └── 9_A_docx_to_MD.py
```

---

## 📝 依赖 | Dependencies

- Python 3.11+
- streamlit
- python-docx
- watchdog
- Pandoc（系统级，用于 MD/Docx 转换）

---

## 📜 License

MIT License
