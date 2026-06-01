# anymd

> 万能文件转 Markdown — 任意文件一键转为 LLM 可读格式

[![Python](https://img.shields.io/badge/Python-3.8+-blue)](https://python.org)

**anymd** 是一款命令行工具，可以将几乎所有常见文件格式转换为大模型（LLM）可直接读取的 Markdown 文本。

## 支持格式

| 类型 | 格式 | 提取能力 |
|------|------|---------|
| 📄 Word | .docx .doc .docm .dot .rtf | 段落、标题、**表格**、**图表数据** |
| 📊 Excel | .xlsx .xls .csv .tsv | 多工作表、Markdown 表格 |
| 📽️ PowerPoint | .pptx .ppt | 文字、**表格**、**图表数据** |
| 📕 PDF | .pdf | 文字、**表格提取** |
| 🌐 网页 | .html .htm | 清洗后纯文本 |
| 🖼️ 图片 | .png .jpg .gif .bmp .webp | EXIF 元信息 + **OCR 文字识别**（多语言） |
| 📖 ePub | .epub | 全文提取 |
| 📝 文本 | .txt .md .json .yaml .log | 直接读取，代码高亮标记 |

## 快速开始

### 安装

```bash
# 克隆仓库
git clone https://github.com/loop-zer0/anymd.git
cd anymd

# 一键安装所有 Python 依赖
python anymd.py --install
```

### Linux / macOS 用户

```bash
# 给启动脚本加执行权限
chmod +x anymd

# 添加到 PATH（可选，之后任何目录都能用）
sudo ln -s "$(pwd)/anymd" /usr/local/bin/anymd

# 使用
anymd report.pdf
```

### Windows 用户

直接双击 `anymd.bat`，或用 PowerShell：

```powershell
python anymd.py report.pdf
```

### 使用示例

```bash
# 转换到终端（直接喂给 LLM）
anymd report.pdf
python anymd.py report.pdf   # 如果没加 PATH

# 保存为 Markdown 文件
anymd data.xlsx -o data.md

# 批量转换
anymd *.pdf *.docx -o ./output/

# 图片 OCR（支持多语言）
anymd scan.png --ocr-lang jpn

# 查看文件信息
anymd large_file.pdf --info

# 限制输出长度
anymd huge.docx -n 8000
```

## 核心特性

- **多层降级**：每种格式 2-4 种解析策略，一种失败自动切换
- **图表提取**：`.docx` 和 `.pptx` 中的图表数据自动提取为 Markdown 表格
- **多语言 OCR**：默认中英双语，`--ocr-lang` 自由切换
- **零配置**：大部分格式开箱即用，Windows 下自动调用已安装的 WPS/Office
- **大文件友好**：`-n` 截断、`--info` 预览，不会撑爆 LLM 上下文

## 命令行参数

```
python anymd.py [文件路径] [选项]

选项:
  -o, --output PATH    输出文件路径
  --txt                纯文本模式（去除 Markdown 格式）
  --json               JSON 结构化输出（含元信息）
  --info               仅显示文件信息，不转换
  -n N, --max-chars N  限制输出字符数
  -c, --clipboard      同时复制到剪贴板
  --ocr-lang LANG      OCR 语言（默认 chi_sim+eng）
  --ocr-list           列出已安装的 Tesseract 语言包
  --install            一键安装所有依赖
  --check              检查依赖状态
  --types              列出支持的文件格式
```

## 依赖

| 库 | 用途 | 必需 |
|---|------|------|
| python-docx | Word .docx 解析 | 推荐 |
| mammoth | Word → Markdown | 推荐 |
| pdfplumber | PDF 表格提取 | 推荐 |
| PyPDF2 | PDF 文字提取 | 推荐 |
| openpyxl | Excel .xlsx 解析 | 推荐 |
| xlrd | Excel .xls 旧版 | 可选 |
| python-pptx | PowerPoint 解析 | 推荐 |
| beautifulsoup4 | HTML 解析 | 可选 |
| markdownify | HTML → Markdown | 可选 |
| pytesseract + Pillow | 图片 OCR | 可选（需安装 Tesseract） |
| ebooklib | ePub 解析 | 可选 |
| striprtf | RTF 解析 | 可选 |

```bash
# 一键安装所有
python anymd.py --install
```

## 使用场景

- 🤖 **喂给 ChatGPT/Claude**：把 PDF/Word/Excel 转成 Markdown，直接粘贴
- 🔍 **代码审查**：把需求文档转成文本，让 AI 对照代码检查
- 📋 **文档归档**：批量把 Office 文档统一转成 Markdown
- 🧠 **知识库构建**：为 RAG 系统准备结构化文本数据

## License

MIT
