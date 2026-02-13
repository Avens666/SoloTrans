# SoloTrans - Full-Format Document Translation Tool / 全格式文档翻译工具

[English](#english) | [中文](#chinese)

---

<a name="english"></a>
## 🇬🇧 English

### Introduction
**SoloTrans** is a powerful, privacy-focused document translation tool designed for seamless full-format document translation. It supports local AI model deployment, ensuring your data remains private and accessible offline. Whether you are translating technical manuals, academic papers, or business presentations, SoloTrans maintains the original layout and formatting of your documents.

### Key Features
*   **Local AI Model Support**: Runs entirely offline using local LLMs (default: HY-MT1.5-1.8B), protecting your privacy and data security. Supports GPU acceleration with automatic CPU fallback.
*   **Multi-Model Support**: In addition to local models, it supports third-party APIs like OpenAI and compatible services (e.g., Qwen/Dashscope).
*   **Comprehensive Format Support**:
    *   **Office Documents**: PowerPoint (`.pptx`), Word (`.docx`), Excel (`.xlsx`, `.xls`).
    *   **E-books & Papers**: PDF (`.pdf`), EPUB (`.epub`).
    *   **Text & Code**: Markdown (`.md`), Subtitle (`.srt`), Plain Text (`.txt`).
*   **Bilingual Output**:
    *   **PDF/Excel**: Option to generate bilingual comparison documents (e.g., original text and translation side-by-side or interleaved).
*   **Advanced Tools**:
    *   **PPT Correction**: Dedicated interface for manually reviewing and fixing PPT translations.
    *   **Direct Translator**: Quick text-to-text translation and AI chat interface.
*   **Cross-Platform**: Built with Python, compatible with Windows (tested).

### Installation & Usage
1.  **Environment**: Requires Python 3.8+ (or use the bundled environment if provided).
2.  **Dependencies**: Install required packages using pip:
    ```bash
    pip install -r config/requirements.txt
    ```
3.  **Run**:
    ```bash
    python SoloTrans.py
    ```

### Open Source Credits
SoloTrans is built upon the shoulders of giants. We gratefully acknowledge and reference the following open-source projects, especially those whose codebases have been directly integrated:

*   **[LinguaHaru](https://github.com/YANG-Haruka/LinguaHaru)**: Core codebase integration for translation workflow.
*   **[PDFMathTranslate](https://github.com/PDFMathTranslate/PDFMathTranslate)**: Integrated for advanced PDF parsing and translation capabilities.
*   **[Transformers](https://github.com/huggingface/transformers)** & **[PyTorch](https://pytorch.org/)**: For powering the local AI models.
*   **[ONNX Runtime](https://github.com/microsoft/onnxruntime)**: For efficient model inference.
*   **[python-pptx](https://github.com/scanny/python-pptx)**: For creating and updating PowerPoint files.
*   **[openpyxl](https://openpyxl.readthedocs.io/)** & **[xlwings](https://www.xlwings.org/)**: For Excel file manipulation.
*   **[PyMuPDF (fitz)](https://github.com/pymupdf/PyMuPDF)** & **[pdfminer.six](https://github.com/pdfminer/pdfminer.six)**: For robust PDF processing.
*   **[Beautiful Soup 4](https://www.crummy.com/software/BeautifulSoup/)**: For parsing HTML/XML content in EPUB and other formats.
*   **[OpenAI Python Library](https://github.com/openai/openai-python)**: For API integration.
*   **[Pmw (Python MegaWidgets)](http://pmw.sourceforge.net/)**: For enhancing the Tkinter GUI.

---

<a name="chinese"></a>
## 🇨🇳 中文

### 项目简介
**SoloTrans** 是一款功能强大的全格式文档翻译工具，专为保护隐私和离线使用而设计。它支持本地 AI 模型部署，无需联网即可完成高质量翻译，确保您的数据安全。无论是技术手册、学术论文还是商业演示文稿，SoloTrans 都能在保持原有排版和格式的基础上进行精准翻译。

### 核心功能
*   **本地 AI 模型支持**：完全离线运行本地大语言模型（默认搭载 HY-MT1.5-1.8B），保障隐私安全。支持 GPU 加速，并具备自动切换 CPU 的回退机制。
*   **多模型支持**：除了本地模型，还支持 OpenAI 及兼容的第三方 API 服务（如通义千问等）。
*   **全格式支持**：
    *   **Office 文档**：PowerPoint (`.pptx`), Word (`.docx`), Excel (`.xlsx`, `.xls`)。
    *   **电子书与论文**：PDF (`.pdf`), EPUB (`.epub`)。
    *   **文本与代码**：Markdown (`.md`), 字幕文件 (`.srt`), 纯文本 (`.txt`)。
*   **双语对照输出**：
    *   **PDF/Excel**：支持生成双语对照文档（例如：PDF 原文页与译文页交错，Excel 原文与译文同单元格或对照）。
*   **高级工具**：
    *   **PPT 修正模式**：提供专门的界面，用于人工校对和批量修正 PPT 翻译结果。
    *   **直接翻译工具**：提供快速文本翻译和 AI 对话功能。
*   **跨平台**：基于 Python 开发，兼容 Windows 系统。

### 安装与使用
1.  **环境要求**：需要 Python 3.11+ 环境（或使用提供的打包环境）。
2.  **安装依赖**：
    ```bash
    pip install -r config/requirements.txt
    有可能没有覆盖完整，需要手动安装缺失的包
    ```
3.  **运行软件**：
    ```bash
    python SoloTrans.py
    ```
    或 run.bat （Windows 用户）

4.  网盘链接提供免安装配置的傻瓜包下载，包含所有依赖库和 AI 模型文件。

### 开源致谢
SoloTrans 的诞生离不开开源社区的贡献。我们诚挚感谢并引用了以下优秀的开源项目，特别是部分工程代码直接集成自：

*   **[LinguaHaru](https://github.com/YANG-Haruka/LinguaHaru)**: 核心代码集成，为本项目提供了基础翻译流程架构。
*   **[PDFMathTranslate](https://github.com/PDFMathTranslate/PDFMathTranslate)**: 核心代码集成，提供了强大的 PDF 解析与翻译支持。
*   **[Transformers](https://github.com/huggingface/transformers)** & **[PyTorch](https://pytorch.org/)**: 为本地 AI 模型提供核心支持。
*   **[ONNX Runtime](https://github.com/microsoft/onnxruntime)**: 用于高效的模型推理。
*   **[python-pptx](https://github.com/scanny/python-pptx)**: 用于处理 PowerPoint 文件。
*   **[openpyxl](https://openpyxl.readthedocs.io/)** & **[xlwings](https://www.xlwings.org/)**: 用于 Excel 文件的读写与操作。
*   **[PyMuPDF (fitz)](https://github.com/pymupdf/PyMuPDF)** & **[pdfminer.six](https://github.com/pdfminer/pdfminer.six)**: 提供强大的 PDF 解析与处理能力。
*   **[Beautiful Soup 4](https://www.crummy.com/software/BeautifulSoup/)**: 用于解析 EPUB 等格式中的 HTML/XML 内容。
*   **[OpenAI Python Library](https://github.com/openai/openai-python)**: 用于接入 OpenAI 及其兼容的 API 服务。
*   **[Pmw (Python MegaWidgets)](http://pmw.sourceforge.net/)**: 用于增强 Tkinter 图形界面体验。
