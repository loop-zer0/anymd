#!/usr/bin/env python3
"""
anymd — 万能文件转 Markdown 转换器
将任意文件转换为大模型可读的 Markdown 格式。

用法:
    python anymd.py 文件.xxx                    # 自动检测类型，Markdown 输出
    python anymd.py 文件.xxx  -o 输出.md        # 保存到文件
    python anymd.py 文件.xxx  --json             # JSON 结构化输出
    python anymd.py 文件.xxx  --txt              # 纯文本输出
    python anymd.py --install                    # 一键安装所有依赖
    python anymd.py --check                      # 检查各格式依赖状态
    python anymd.py --types                      # 列出支持的文件类型

支持的文件格式:
    文档:   .docx .doc .docm .dot .dotx .rtf .odt .epub
    表格:   .xlsx .xls .xlsm .csv .tsv
    演示:   .pptx .ppt .pptm
    PDF:    .pdf
    网页:   .html .htm .xml
    图片:   .png .jpg .jpeg .gif .bmp .webp .tiff
    文本:   .txt .md .json .yaml .yml .log .ini .cfg .toml
    代码:   .py .js .ts .java .c .cpp .h .rs .go .sh .bat .ps1
"""

from __future__ import annotations

import argparse
import base64
import csv
import io
import json
import os
import re
import struct
import subprocess
import sys
import tempfile
from pathlib import Path

# ── 安全输出（避免 Windows GBK 终端乱码崩溃）──────────────────

def safe_print(*args, **kwargs):
    """安全的 print，自动处理 Windows GBK 终端无法编码的字符。"""
    file = kwargs.get("file", sys.stdout)
    sep = kwargs.get("sep", " ")
    end = kwargs.get("end", "\n")
    text = sep.join(str(a) for a in args) + end
    try:
        file.write(text)
    except UnicodeEncodeError:
        # 降级：替换无法编码的字符
        file.write(text.encode(file.encoding or "utf-8", errors="replace").decode(file.encoding or "utf-8", errors="replace"))
    file.flush()

# ══════════════════════════════════════════════════════════════════
# 依赖清单
# ══════════════════════════════════════════════════════════════════

ALL_DEPS: dict[str, list[str]] = {
    "Word (.docx)":       ["docx", "python-docx"],
    "Word (.doc 旧版)":    ["olefile", "olefile"],
    "Word (Markdown)":     ["mammoth", "mammoth"],
    "PDF":                 ["PyPDF2", "PyPDF2"],
    "PDF (高级表格)":      ["pdfplumber", "pdfplumber"],
    "Excel (.xlsx)":       ["openpyxl", "openpyxl"],
    "Excel (.xls 旧版)":   ["xlrd", "xlrd"],
    "PowerPoint":          ["pptx", "python-pptx"],
    "HTML":                ["bs4", "beautifulsoup4"],
    "HTML→Markdown":       ["markdownify", "markdownify"],
    "图片 (OCR)":          ["pytesseract", "pytesseract"],
    "图片 (处理)":         ["PIL", "Pillow"],
    "ePub":                ["ebooklib", "ebooklib"],
    "RTF":                 ["striprtf", "striprtf"],
}


def has_module(import_name: str) -> bool:
    try:
        __import__(import_name)
        return True
    except ImportError:
        return False


def install_deps(verbose: bool = True) -> int:
    """安装所有依赖，返回新安装的数量。"""
    count = 0
    for label, (imp, pkg) in ALL_DEPS.items():
        if has_module(imp):
            if verbose:
                safe_print(f"  ✓ {label:22s} ({pkg})")
            continue
        if verbose:
            safe_print(f"  ⏳ {label:22s} ({pkg}) …", end=" ", flush=True)
        try:
            subprocess.check_call(
                [sys.executable, "-m", "pip", "install", "-q", pkg],
                stdout=subprocess.DEVNULL if not verbose else None,
                stderr=subprocess.DEVNULL if not verbose else None,
            )
            if verbose:
                safe_print("完成")
            count += 1
        except Exception:
            if verbose:
                safe_print("失败（跳过）")
    if verbose and count:
        safe_print(f"\n  新安装 {count} 个包")
    return count


# ══════════════════════════════════════════════════════════════════
# 各格式转换器
# ══════════════════════════════════════════════════════════════════

# ── Word .docx ──────────────────────────────────────────────────

def convert_docx_python(file_path: str) -> str | None:
    if not has_module("docx"):
        return None
    from docx import Document
    doc = Document(file_path)
    parts: list[str] = []

    for para in doc.paragraphs:
        text = para.text
        if not text.strip():
            parts.append("")
            continue
        style_name = (para.style.name if para.style else "").lower()
        if "heading 1" in style_name or "标题 1" in style_name:
            parts.append(f"# {text}")
        elif "heading 2" in style_name or "标题 2" in style_name:
            parts.append(f"## {text}")
        elif "heading 3" in style_name or "标题 3" in style_name:
            parts.append(f"### {text}")
        elif "heading" in style_name or "标题" in style_name:
            parts.append(f"#### {text}")
        else:
            formatted = ""
            for run in para.runs:
                t = run.text
                if run.bold and run.italic:
                    formatted += f"***{t}***"
                elif run.bold:
                    formatted += f"**{t}**"
                elif run.italic:
                    formatted += f"*{t}*"
                else:
                    formatted += t
            parts.append(formatted or text)

    for table in doc.tables:
        parts.append("")
        for i, row in enumerate(table.rows):
            cells = [cell.text.strip().replace("\n", " ") for cell in row.cells]
            parts.append("| " + " | ".join(cells) + " |")
            if i == 0:
                parts.append("| " + " | ".join("---" for _ in cells) + " |")
        parts.append("")

    # 提取图表
    chart_md = _extract_docx_charts(file_path)
    if chart_md:
        parts.append("")
        parts.append("---")
        parts.append("")
        parts.append(chart_md)

    return "\n".join(parts)


def convert_docx_mammoth(file_path: str) -> str | None:
    if not has_module("mammoth"):
        return None
    import mammoth
    with open(file_path, "rb") as f:
        result = mammoth.convert_to_markdown(f)
    return result.value


# ── 全局 OCR 配置 ─────────────────────────────────────────────────

_OCR_LANG = "chi_sim+eng"


def set_ocr_lang(lang: str):
    global _OCR_LANG
    _OCR_LANG = lang


def list_tesseract_langs() -> list[str]:
    """获取已安装的 Tesseract 语言包列表。"""
    try:
        result = subprocess.run(
            ["tesseract", "--list-langs"],
            capture_output=True, timeout=15,
        )
        output = result.stdout.decode("utf-8", errors="replace")
        return [l.strip() for l in output.splitlines()[1:] if l.strip()]
    except Exception:
        return []


# ── Word / PowerPoint 图表提取 ───────────────────────────────────

def _extract_docx_charts(file_path: str) -> str | None:
    """从 .docx 文件中提取图表数据（解析 OPC 包中的 chart XML）。
    提取图表标题、类别和各系列数值，输出为 Markdown 表格。
    """
    import zipfile
    from xml.etree import ElementTree as ET

    ns = {
        "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    }

    parts: list[str] = []

    try:
        with zipfile.ZipFile(file_path) as z:
            chart_files = sorted(
                f for f in z.namelist()
                if f.startswith("word/charts/") and f.endswith(".xml")
            )

            if not chart_files:
                return None

            for idx, chart_file in enumerate(chart_files, 1):
                chart_xml = z.read(chart_file)
                root = ET.fromstring(chart_xml)

                # 图表标题
                title_els = root.findall(".//c:title/c:tx/c:rich/a:p/a:r/a:t", ns)
                title = "".join(t.text or "" for t in title_els) or f"图表 {idx}"
                parts.append(f"\n### 📊 {title}\n")

                # 类别（跨系列共享）
                cat_els = root.findall(".//c:cat/c:strRef/c:strCache/c:pt/c:v", ns)
                categories = [el.text or "" for el in cat_els]

                # 每个系列
                for si, ser in enumerate(root.findall(".//c:ser", ns)):
                    # 系列名称
                    name_els = ser.findall(
                        ".//c:tx/c:strRef/c:strCache/c:pt/c:v", ns
                    )
                    if not name_els:
                        name_els = ser.findall(".//c:tx//a:t", ns)
                    ser_name = name_els[0].text if name_els else f"系列 {si+1}"

                    # 数值
                    val_els = ser.findall(
                        ".//c:val/c:numRef/c:numCache/c:pt/c:v", ns
                    )
                    values = [el.text or "" for el in val_els]

                    if not values:
                        continue

                    parts.append(f"**{ser_name}**\n")

                    if categories and values:
                        parts.append("| 类别 | 值 |")
                        parts.append("| --- | --- |")
                        for cat, val in zip(categories, values):
                            parts.append(f"| {cat} | {val} |")
                    elif values:
                        parts.append("| 序号 | 值 |")
                        parts.append("| --- | --- |")
                        for vi, val in enumerate(values, 1):
                            parts.append(f"| {vi} | {val} |")
                    parts.append("")

    except Exception:
        return None

    return "\n".join(parts) if parts else None


# ── Word .doc（旧版二进制）──────────────────────────────────────

def convert_doc_ole(file_path: str) -> str | None:
    return _extract_doc_binary(file_path)


def _extract_doc_binary(file_path: str) -> str | None:
    with open(file_path, "rb") as f:
        data = f.read()

    results: list[str] = []
    current: list[str] = []
    i = 0x600

    while i < len(data) - 1:
        try:
            char_code = struct.unpack_from("<H", data, i)[0]
        except struct.error:
            break
        if char_code == 0x000D:
            if current:
                results.append("".join(current))
                current = []
        elif 0x0020 <= char_code <= 0xFFFD or char_code in (0x0009, 0x000A):
            current.append(chr(char_code))
        elif char_code == 0x0000 and current and len(current) > 1:
            results.append("".join(current))
            current = []
        i += 2

    if current:
        results.append("".join(current))

    cleaned = [line.strip() for line in results if line.strip() and len(line.strip()) >= 2]
    text = "\n".join(cleaned) if cleaned else ""

    # 严格质量检查：识别有意义的中文/英文文本 vs 二进制噪音
    if text:
        valid = 0
        noise = 0
        for c in text:
            if c.isalnum() or c.isspace() or '一' <= c <= '鿿':
                valid += 1
            elif c in '，。！？；：""''（）【】《》…—·、／＠＃￥％＆×＋－＝,:;.!?()[]{}':
                valid += 1
            elif '\x00' <= c < '\x20' and c not in '\n\r\t':
                noise += 3  # 控制字符惩罚加重
            elif '\ud800' <= c <= '\udfff':
                noise += 5  # 代理字符严重惩罚
            elif ord(c) < 0x80:
                valid += 0.5  # ASCII 字符
            else:
                noise += 1

        if valid > noise * 3 and valid > 100:
            return text

    return None


# ── PDF ─────────────────────────────────────────────────────────

def convert_pdf_pypdf(file_path: str) -> str | None:
    if not has_module("PyPDF2"):
        return None
    from PyPDF2 import PdfReader
    reader = PdfReader(file_path)
    parts: list[str] = [f"# {Path(file_path).name}\n"]
    total_pages = len(reader.pages)
    parts.append(f"*共 {total_pages} 页*\n")
    for i, page in enumerate(reader.pages):
        text = page.extract_text()
        if text and text.strip():
            parts.append(f"## 第 {i + 1} 页\n")
            parts.append(text.strip())
            parts.append("")
    content = "\n".join(parts)
    return content if len(content) > 50 else None


def convert_pdf_pdfplumber(file_path: str) -> str | None:
    """pdfplumber 对表格支持更好。"""
    if not has_module("pdfplumber"):
        return None
    import pdfplumber
    parts: list[str] = [f"# {Path(file_path).name}\n"]
    with pdfplumber.open(file_path) as pdf:
        parts.append(f"*共 {len(pdf.pages)} 页*\n")
        for i, page in enumerate(pdf.pages):
            parts.append(f"## 第 {i + 1} 页\n")
            text = page.extract_text()
            if text:
                parts.append(text.strip())
                parts.append("")
            # 提取表格为 Markdown
            tables = page.extract_tables()
            for table in tables:
                if table:
                    parts.append("")
                    for row_idx, row in enumerate(table):
                        cells = [c or "" for c in row]
                        parts.append("| " + " | ".join(cells) + " |")
                        if row_idx == 0:
                            parts.append("| " + " | ".join("---" for _ in cells) + " |")
                    parts.append("")
    content = "\n".join(parts)
    return content if len(content) > 50 else None


# ── Excel ───────────────────────────────────────────────────────

def convert_excel_openpyxl(file_path: str) -> str | None:
    if not has_module("openpyxl"):
        return None
    import openpyxl
    wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
    parts: list[str] = [f"# {Path(file_path).name}\n"]
    parts.append(f"*工作表: {', '.join(wb.sheetnames)}*\n")
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        parts.append(f"## {sheet_name}\n")
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue
        # 找到实际有数据的行列范围
        max_cols = max(len(row) for row in rows if any(c is not None for c in row))
        for row_idx, row in enumerate(rows):
            if all(c is None or str(c).strip() == "" for c in row):
                continue  # 跳过完全空行
            cells = [str(c) if c is not None else "" for c in row[:max_cols]]
            parts.append("| " + " | ".join(cells) + " |")
            if row_idx == 0:
                parts.append("| " + " | ".join("---" for _ in range(len(cells))) + " |")
        parts.append("")
    wb.close()
    return "\n".join(parts)


def convert_excel_xlrd(file_path: str) -> str | None:
    if not has_module("xlrd"):
        return None
    import xlrd
    wb = xlrd.open_workbook(file_path)
    parts: list[str] = [f"# {Path(file_path).name}\n"]
    parts.append(f"*工作表: {', '.join(wb.sheet_names())}*\n")
    for sheet in wb.sheets():
        parts.append(f"## {sheet.name}\n")
        for row_idx in range(sheet.nrows):
            cells = [str(sheet.cell_value(row_idx, c)) for c in range(sheet.ncols)]
            parts.append("| " + " | ".join(cells) + " |")
            if row_idx == 0:
                parts.append("| " + " | ".join("---" for _ in cells) + " |")
        parts.append("")
    return "\n".join(parts)


def convert_csv_markdown(file_path: str) -> str:
    """CSV/TSV 直接转为 Markdown 表格。"""
    delimiter = "\t" if file_path.endswith(".tsv") else ","
    with open(file_path, encoding="utf-8-sig", errors="replace", newline="") as f:
        reader = csv.reader(f, delimiter=delimiter)
        rows = list(reader)
    if not rows:
        return f"# {Path(file_path).name}\n\n*空文件*"
    parts: list[str] = [f"# {Path(file_path).name}\n"]
    for i, row in enumerate(rows):
        parts.append("| " + " | ".join(row) + " |")
        if i == 0:
            parts.append("| " + " | ".join("---" for _ in row) + " |")
    return "\n".join(parts)


# ── PowerPoint ──────────────────────────────────────────────────

def convert_pptx(file_path: str) -> str | None:
    if not has_module("pptx"):
        return None
    from pptx import Presentation
    prs = Presentation(file_path)
    parts: list[str] = [f"# {Path(file_path).name}\n"]
    parts.append(f"*共 {len(prs.slides)} 张幻灯片*\n")
    for i, slide in enumerate(prs.slides):
        parts.append(f"## 幻灯片 {i + 1}\n")
        for shape in slide.shapes:
            if shape.has_text_frame:
                for para in shape.text_frame.paragraphs:
                    text = para.text.strip()
                    if text:
                        parts.append(text)
                        parts.append("")
            if shape.has_table:
                table = shape.table
                parts.append("")
                for row_idx, row in enumerate(table.rows):
                    cells = [cell.text.strip().replace("\n", " ") for cell in row.cells]
                    parts.append("| " + " | ".join(cells) + " |")
                    if row_idx == 0:
                        parts.append("| " + " | ".join("---" for _ in cells) + " |")
                parts.append("")
            if shape.has_chart:
                chart = shape.chart
                title = chart.chart_title.text_frame.text if chart.has_title else "无标题"
                parts.append(f"\n### 📊 图表: {title}\n")
                try:
                    categories = [str(c) for c in chart.categories]
                except Exception:
                    categories = []
                for si, series in enumerate(chart.series):
                    ser_name = series.name or f"系列 {si+1}"
                    try:
                        values = list(series.values)
                    except Exception:
                        values = []
                    if not values:
                        continue
                    parts.append(f"**{ser_name}**\n")
                    if categories and values:
                        parts.append("| 类别 | 值 |")
                        parts.append("| --- | --- |")
                        for cat, val in zip(categories, values):
                            parts.append(f"| {cat} | {val} |")
                    elif values:
                        parts.append("| 序号 | 值 |")
                        parts.append("| --- | --- |")
                        for vi, val in enumerate(values, 1):
                            parts.append(f"| {vi} | {val} |")
                    parts.append("")
        parts.append("")
    return "\n".join(parts)


# ── HTML ────────────────────────────────────────────────────────

def convert_html(file_path: str) -> str | None:
    text = Path(file_path).read_text(encoding="utf-8", errors="replace")
    if has_module("markdownify"):
        from markdownify import markdownify
        return markdownify(text, heading_style="ATX", strip=["script", "style"])
    if has_module("bs4"):
        from bs4 import BeautifulSoup
        soup = BeautifulSoup(text, "html.parser")
        for tag in soup(["script", "style", "nav", "footer"]):
            tag.decompose()
        return soup.get_text("\n")
    # 纯正则降级
    text = re.sub(r"<script[^>]*>.*?</script>", "", text, flags=re.DOTALL | re.IGNORECASE)
    text = re.sub(r"<style[^>]*>.*?</style>", "", text, flags=re.DOTALL | re.IGNORECASE)
    text = re.sub(r"<br\s*/?>", "\n", text, flags=re.IGNORECASE)
    text = re.sub(r"</?(?:p|div|h\d|li|tr)[^>]*>", "\n", text, flags=re.IGNORECASE)
    text = re.sub(r"<[^>]+>", "", text)
    text = re.sub(r"\n\s*\n", "\n\n", text)
    return text.strip() or None


# ── 图片 ────────────────────────────────────────────────────────

def convert_image(file_path: str) -> str | None:
    """提取图片元信息 + 可选的 OCR。"""
    if not has_module("PIL"):
        return f"[图片] {Path(file_path).name}\n*无法解析: 缺少 Pillow 库*"

    from PIL import Image
    from PIL.ExifTags import TAGS as EXIF_TAGS

    try:
        img = Image.open(file_path)
    except Exception as e:
        return f"[图片] {Path(file_path).name}\n*无法打开: {e}*"

    info_lines = [
        f"# [图片] {Path(file_path).name}\n",
        f"- **格式**: {img.format}",
        f"- **尺寸**: {img.width} × {img.height} 像素",
        f"- **模式**: {img.mode}",
        f"- **文件大小**: {Path(file_path).stat().st_size / 1024:.1f} KB",
    ]

    # EXIF 信息
    exif_data = img.getexif()
    if exif_data:
        for tag_id, value in exif_data.items():
            tag_name = EXIF_TAGS.get(tag_id, tag_id)
            if tag_name in ("DateTime", "Make", "Model", "Software", "ImageDescription"):
                info_lines.append(f"- **{tag_name}**: {value}")

    # OCR
    if has_module("pytesseract"):
        try:
            import pytesseract
            ocr_text = pytesseract.image_to_string(img, lang=_OCR_LANG)
            if ocr_text.strip():
                info_lines.append(f"\n## OCR 识别文字\n")
                info_lines.append(ocr_text.strip())
        except Exception:
            pass

    return "\n".join(info_lines)


# ── RTF ─────────────────────────────────────────────────────────

def convert_rtf(file_path: str) -> str | None:
    if has_module("striprtf"):
        from striprtf.striprtf import rtf_to_text
        return rtf_to_text(Path(file_path).read_text(encoding="utf-8", errors="replace"))
    # 简易 RTF 解析
    text = Path(file_path).read_text(encoding="utf-8", errors="replace")
    text = re.sub(r"\\\*?\\[a-z]+\d*\s?", "", text)
    text = re.sub(r"\\par\b", "\n", text)
    text = re.sub(r"\\tab\b", "\t", text)
    text = re.sub(r"\\'([0-9a-fA-F]{2})", lambda m: chr(int(m.group(1), 16)), text)
    text = re.sub(r"\{[^}]*\}", "", text)
    text = re.sub(r"\\([a-z]+)\d*\s?", "", text)
    return text.strip() or None


# ── ePub ────────────────────────────────────────────────────────

def convert_epub(file_path: str) -> str | None:
    if not has_module("ebooklib"):
        return None
    from ebooklib import epub
    book = epub.read_epub(file_path)
    parts: list[str] = [f"# {book.get_metadata('DC', 'title')[0][0] if book.get_metadata('DC', 'title') else Path(file_path).name}\n"]
    for item in book.get_items_of_type(9):  # ITEM_DOCUMENT = 9
        if has_module("bs4"):
            from bs4 import BeautifulSoup
            soup = BeautifulSoup(item.get_body_content(), "html.parser")
            text = soup.get_text("\n")
        else:
            text = re.sub(r"<[^>]+>", "", item.get_body_content().decode("utf-8", errors="replace"))
        if text.strip():
            parts.append(text.strip())
            parts.append("")
    return "\n".join(parts)


# ── 纯文本 / JSON / 代码 ────────────────────────────────────────

TEXT_EXTENSIONS = {
    ".txt", ".md", ".markdown", ".rst", ".org",
    ".py", ".js", ".ts", ".jsx", ".tsx", ".vue", ".svelte",
    ".java", ".kt", ".scala", ".groovy",
    ".c", ".cpp", ".h", ".hpp", ".cc",
    ".rs", ".go", ".rb", ".php", ".pl", ".lua", ".r",
    ".swift", ".m", ".cs", ".fs", ".vb",
    ".sh", ".bash", ".zsh", ".ps1", ".bat", ".cmd",
    ".sql", ".r", ".dart", ".ex", ".exs", ".erl", ".hrl",
    ".toml", ".ini", ".cfg", ".conf", ".env", ".properties",
    ".yaml", ".yml", ".xml", ".svg",
    ".log", ".text",
    ".css", ".scss", ".sass", ".less",
    ".html", ".htm",
}


def convert_text(file_path: str) -> str:
    """直接读取文本/代码文件，加代码块标记。"""
    path = Path(file_path)
    try:
        text = path.read_text(encoding="utf-8")
    except UnicodeDecodeError:
        text = path.read_text(encoding="gbk", errors="replace")

    ext = path.suffix.lower()
    # JSON 格式化
    if ext == ".json":
        try:
            data = json.loads(text)
            text = json.dumps(data, ensure_ascii=False, indent=2)
        except json.JSONDecodeError:
            pass

    lang_map = {
        ".py": "python", ".js": "javascript", ".ts": "typescript",
        ".java": "java", ".cpp": "cpp", ".c": "c", ".h": "c",
        ".rs": "rust", ".go": "go", ".sh": "bash", ".sql": "sql",
        ".html": "html", ".css": "css", ".yaml": "yaml", ".yml": "yaml",
        ".xml": "xml", ".json": "json", ".md": "markdown",
        ".rb": "ruby", ".php": "php", ".swift": "swift", ".kt": "kotlin",
    }
    lang = lang_map.get(ext, "")

    header = f"# {path.name}\n*{path.stat().st_size / 1024:.1f} KB | {len(text.splitlines())} 行*\n"
    if lang:
        header += f"```{lang}\n"
        footer = "\n```"
    else:
        footer = ""

    return header + text + footer


# ══════════════════════════════════════════════════════════════════
# 格式路由表
# ══════════════════════════════════════════════════════════════════

def get_format_handlers(ext: str) -> list[tuple[str, callable]]:
    """根据扩展名返回策略链。"""
    ext = ext.lower()

    if ext in (".docx", ".docm", ".dotx"):
        return [
            ("python-docx",     convert_docx_python),
            ("mammoth",         convert_docx_mammoth),
        ]
    if ext in (".doc", ".dot"):
        return [
            ("WPS-COM",           convert_via_wps_com),
            ("Word-COM",          convert_via_word_com),
            ("mammoth",           convert_docx_mammoth),
            ("olefile-heuristic", convert_doc_ole),
        ]
    if ext == ".pdf":
        return [
            ("pdfplumber",  convert_pdf_pdfplumber),
            ("PyPDF2",      convert_pdf_pypdf),
        ]
    if ext in (".xlsx", ".xlsm"):
        return [
            ("openpyxl", convert_excel_openpyxl),
        ]
    if ext in (".xls",):
        return [
            ("xlrd",    convert_excel_xlrd),
            ("openpyxl", convert_excel_openpyxl),
        ]
    if ext in (".csv", ".tsv"):
        return [
            ("csv-parser", convert_csv_markdown),
        ]
    if ext in (".pptx", ".pptm"):
        return [
            ("python-pptx", convert_pptx),
        ]
    if ext in (".ppt",):
        return [
            ("python-pptx", convert_pptx),  # 尝试用 pptx 读
        ]
    if ext in (".html", ".htm"):
        return [
            ("html-parser", convert_html),
        ]
    if ext in (".rtf",):
        return [
            ("rtf-parser", convert_rtf),
        ]
    if ext in (".epub",):
        return [
            ("ebooklib", convert_epub),
        ]
    if ext in (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp", ".tiff", ".tif"):
        return [
            ("PIL", convert_image),
        ]

    # 文本/代码兜底
    if ext in TEXT_EXTENSIONS:
        return [
            ("text-reader", convert_text),
        ]

    return []


# ══════════════════════════════════════════════════════════════════
# 外部工具兜底
# ══════════════════════════════════════════════════════════════════

def convert_via_libreoffice(file_path: str) -> str | None:
    """用 LibreOffice 做通用兜底。"""
    try:
        with tempfile.TemporaryDirectory() as tmpdir:
            subprocess.run(
                ["libreoffice", "--headless", "--convert-to", "txt:Text",
                 "--outdir", tmpdir, file_path],
                capture_output=True, timeout=120,
            )
            for f in os.listdir(tmpdir):
                if f.endswith(".txt"):
                    return Path(tmpdir, f).read_text(encoding="utf-8", errors="replace")
    except Exception:
        pass
    return None


def convert_via_word_com(file_path: str) -> str | None:
    """Windows 下通过 COM 调用 Microsoft Word 转换（.doc / .docx 均支持）。"""
    if sys.platform != "win32":
        return None
    try:
        txt_path = Path(tempfile.gettempdir()) / f"_anymd_{os.getpid()}.txt"
        ps_script = rf"""
$ErrorActionPreference = 'Stop'
try {{
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0  # wdAlertsNone
    $doc = $word.Documents.Open("{file_path}", $false, $true)  # ConfirmConversions=false, ReadOnly=true
    $doc.SaveAs("{txt_path}", 2)  # 2 = wdFormatText
    $doc.Close($false)
    $word.Quit($false)
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($doc) | Out-Null
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
    Write-Output 'OK'
}} catch {{
    Write-Output "ERROR: $($_.Exception.Message)"
    if ($word) {{ $word.Quit($false) }}
}}
"""
        result = subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps_script],
            capture_output=True, timeout=60,
        )
        output = result.stdout.decode("utf-8", errors="replace").strip()
        if output.startswith("ERROR:"):
            return None
        if txt_path.exists():
            raw = txt_path.read_bytes()
            content = _decode_text(raw)
            txt_path.unlink()
            if content.strip():
                return content
    except Exception:
        pass
    return None


def convert_via_wps_com(file_path: str) -> str | None:
    """Windows 下通过 COM 调用 WPS Office Writer 转换 .doc/.docx。"""
    if sys.platform != "win32":
        return None
    try:
        txt_path = Path(tempfile.gettempdir()) / f"_anymd_{os.getpid()}.txt"
        ps_script = rf"""
$ErrorActionPreference = 'Stop'
try {{
    $wps = New-Object -ComObject KWPS.Application
    $wps.Visible = $false
    $doc = $wps.Documents.Open("{file_path}")
    $doc.SaveAs("{txt_path}", 2)  # 2 = wdFormatText
    $doc.Close()
    $wps.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($doc) | Out-Null
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($wps) | Out-Null
    Write-Output 'OK'
}} catch {{
    Write-Output "ERROR: $($_.Exception.Message)"
    try {{ $wps.Quit() }} catch {{}}
}}
"""
        result = subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps_script],
            capture_output=True, timeout=60,
        )
        output = result.stdout.decode("utf-8", errors="replace").strip()
        if output.startswith("ERROR:"):
            return None
        if txt_path.exists():
            # WPS 输出编码可能为 GBK / UTF-16LE / UTF-8，逐一尝试
            raw = txt_path.read_bytes()
            content = _decode_text(raw)
            txt_path.unlink()
            if content.strip():
                return content
    except Exception:
        pass
    return None


def _decode_text(raw: bytes) -> str:
    """尝试多种编码解码文本。"""
    for enc in ["utf-8", "gbk", "gb2312", "utf-16-le", "utf-16-be"]:
        try:
            decoded = raw.decode(enc)
            # 简单的中文检测：如果包含常见中文字符，说明编码正确
            if any("一" <= c <= "鿿" for c in decoded[:200]):
                return decoded
        except (UnicodeDecodeError, UnicodeError):
            continue
    # 都没检测到中文，用 UTF-8 兜底
    return raw.decode("utf-8", errors="replace")


def convert_via_excel_com(file_path: str) -> str | None:
    """Windows 下通过 COM 调用 Excel 转换 xls。"""
    if sys.platform != "win32":
        return None
    try:
        txt_path = Path(tempfile.gettempdir()) / f"_anymd_{os.getpid()}.txt"
        # 用 PowerShell 调用 Excel 导出为 CSV
        ps_script = f"""
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$wb = $excel.Workbooks.Open("{file_path}")
$wb.SaveAs("{txt_path}", 6)  # 6 = xlCSV
$wb.Close()
$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
"""
        subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps_script],
            capture_output=True, timeout=60,
        )
        if txt_path.exists():
            content = convert_csv_markdown(str(txt_path))
            txt_path.unlink()
            return content
    except Exception:
        pass
    return None


# ══════════════════════════════════════════════════════════════════
# 主转换逻辑
# ══════════════════════════════════════════════════════════════════

def convert(file_path: str, mode: str = "markdown") -> dict:
    """自动检测文件类型，多策略转换，返回 {success, content, method, errors, meta}。"""
    path = Path(file_path)
    if not path.exists():
        return {"success": False, "content": "", "method": "none",
                "errors": [f"文件不存在: {file_path}"], "meta": {}}

    ext = path.suffix.lower()
    size_kb = round(path.stat().st_size / 1024, 1)

    meta = {
        "file": str(path.absolute()),
        "size_kb": size_kb,
        "format": ext,
        "filename": path.name,
    }

    errors: list[str] = []
    content: str | None = None
    method: str = "none"

    # 获取格式对应的策略链
    handlers = get_format_handlers(ext)

    # 执行策略链
    for name, func in handlers:
        try:
            content = func(file_path)
            if content and len(content.strip()) > 10:
                method = name
                break
            if content:
                errors.append(f"{name}: 内容过短 ({len(content)} 字符)")
                content = None
        except Exception as e:
            errors.append(f"{name}: {type(e).__name__} - {e}")

    # 外部工具兜底
    if content is None:
        for fallback_name, fallback_func in [
            ("Word-COM", convert_via_word_com),
            ("Excel-COM", convert_via_excel_com),
            ("LibreOffice", convert_via_libreoffice),
        ]:
            try:
                content = fallback_func(file_path)
                if content and len(content.strip()) > 10:
                    method = fallback_name
                    break
            except Exception as e:
                errors.append(f"{fallback_name}: {type(e).__name__} - {e}")

    # 仍然失败：二进制兜底
    if content is None:
        try:
            raw = path.read_bytes()
            try:
                fallback = raw.decode("utf-8", errors="replace")
            except Exception:
                fallback = raw.decode("utf-16-le", errors="replace")
            fallback = re.sub(r"[^\x20-\x7E\xA0-\xFF一-鿿　-〿＀-￯\n\r\t]", "", fallback)
            if len(fallback.strip()) > 10:
                content = fallback
                method = "binary-fallback"
        except Exception as e:
            errors.append(f"binary-fallback: {e}")

    if content is None:
        return {"success": False, "content": "", "method": "none",
                "errors": errors, "meta": meta}

    # 后处理
    content = _post_process(content, mode, meta)

    return {
        "success": True,
        "content": content,
        "method": method,
        "errors": errors,
        "meta": meta,
    }


def _post_process(text: str, mode: str, meta: dict) -> str:
    """统一后处理。"""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = text.replace("\x0c", "\n--- 分页 ---\n")
    text = re.sub(r"\n{4,}", "\n\n\n", text)

    # 清理 Unicode 代理字符和损坏编码（.doc 二进制提取常见问题）
    text = re.sub(r'[\ud800-\udfff]', '�', text)
    # 清理其他无法编码为 UTF-8 的字符
    text = text.encode("utf-8", errors="replace").decode("utf-8")

    if mode == "txt":
        text = re.sub(r"^#{1,6}\s+", "", text, flags=re.MULTILINE)
        text = text.replace("**", "").replace("*", "")

    return text.strip()


# ══════════════════════════════════════════════════════════════════
# 批量转换
# ══════════════════════════════════════════════════════════════════

def convert_batch(file_paths: list[str], output_dir: str | None = None,
                  mode: str = "markdown") -> list[dict]:
    """批量转换多个文件。"""
    results = []
    out_dir = Path(output_dir) if output_dir else None
    if out_dir:
        out_dir.mkdir(parents=True, exist_ok=True)
    for fp in file_paths:
        result = convert(fp, mode)
        if result["success"] and out_dir:
            out_name = Path(fp).stem + ".md"
            out_path = out_dir / out_name
            out_path.write_text(result["content"], encoding="utf-8")
            result["output"] = str(out_path)
        results.append(result)
    return results


# ══════════════════════════════════════════════════════════════════
# CLI
# ══════════════════════════════════════════════════════════════════

def clipboard_copy(text: str) -> bool:
    """将文本复制到系统剪贴板。跨平台实现。"""
    if sys.platform == "win32":
        try:
            # PowerShell 是最可靠的 Windows 剪贴板方式
            # 需要转义特殊字符
            escaped = text.replace('"', '`"').replace('$', '`$')
            subprocess.run(
                ["powershell", "-NoProfile", "-Command", f"Set-Clipboard -Value @\"\n{escaped}\n\"@"],
                capture_output=True, timeout=10,
            )
            return True
        except Exception:
            pass
        # 备选：clip.exe
        try:
            p = subprocess.Popen(["clip"], stdin=subprocess.PIPE, shell=True)
            p.communicate(input=text.encode("utf-16-le", errors="replace"), timeout=10)
            return True
        except Exception:
            pass
    else:
        # Linux/macOS
        for cmd in [["xclip", "-selection", "clipboard"], ["pbcopy"]]:
            try:
                p = subprocess.Popen(cmd, stdin=subprocess.PIPE)
                p.communicate(input=text.encode("utf-8"), timeout=10)
                return True
            except Exception:
                continue
    return False


def show_file_info(file_path: str) -> str:
    """显示文件基本信息，不做完整转换。"""
    path = Path(file_path)
    if not path.exists():
        return f"文件不存在: {file_path}"

    ext = path.suffix.lower()
    size = path.stat().st_size
    info = [
        f"文件:   {path.absolute()}",
        f"大小:   {size:,} 字节 ({size / 1024:.1f} KB)",
        f"格式:   {ext or '无扩展名'}",
    ]

    # 对已知格式提供额外信息
    if ext in (".docx", ".docm", ".dotx"):
        if has_module("docx"):
            from docx import Document
            try:
                doc = Document(file_path)
                paragraphs = len(doc.paragraphs)
                tables = len(doc.tables)
                info.append(f"类型:   Word 文档")
                info.append(f"段落:   {paragraphs}")
                info.append(f"表格:   {tables}")
            except Exception:
                info.append("类型:   Word 文档（无法读取详情）")
        else:
            info.append("类型:   Word 文档（python-docx 未安装）")
    elif ext in (".pdf",):
        if has_module("PyPDF2"):
            from PyPDF2 import PdfReader
            try:
                reader = PdfReader(file_path)
                info.append(f"页数:   {len(reader.pages)}")
            except Exception:
                pass
    elif ext in (".xlsx", ".xlsm"):
        if has_module("openpyxl"):
            import openpyxl
            try:
                wb = openpyxl.load_workbook(file_path, read_only=True)
                info.append(f"工作表: {', '.join(wb.sheetnames)}")
                wb.close()
            except Exception:
                pass
    elif ext in (".pptx",):
        if has_module("pptx"):
            from pptx import Presentation
            try:
                prs = Presentation(file_path)
                info.append(f"幻灯片: {len(prs.slides)} 张")
            except Exception:
                pass

    return "\n".join(info)


def truncate_content(content: str, max_chars: int) -> str:
    """截断内容到 max_chars，在合适的位置断开并加提示。"""
    if max_chars <= 0 or len(content) <= max_chars:
        return content
    # 在稍小于限制的位置找最近的换行
    cutoff = max_chars - 200  # 留 200 字符写提示
    if cutoff < 0:
        cutoff = max(0, max_chars - 100)
    truncated = content[:cutoff]
    # 找到最后一个完整行
    last_nl = truncated.rfind("\n")
    if last_nl > cutoff // 3:
        truncated = truncated[:last_nl]
    remaining = len(content) - len(truncated)
    return f"{truncated}\n\n---\n[已截断，省略 {remaining:,} 字符。使用 -n 0 查看完整内容]"


def print_supported_types():
    safe_print("支持的文件格式:\n")
    safe_print("  📄 文档:  .docx .doc .docm .dot .dotx .rtf .odt .epub")
    safe_print("  📊 表格:  .xlsx .xls .xlsm .csv .tsv")
    safe_print("  📽️  演示:  .pptx .ppt .pptm")
    safe_print("  📕 PDF:   .pdf")
    safe_print("  🌐 网页:  .html .htm .xml")
    safe_print("  🖼️  图片:  .png .jpg .jpeg .gif .bmp .webp .tiff")
    safe_print("  📝 文本:  .txt .md .json .yaml .yml .log .ini .cfg .toml")
    safe_print("  💻 代码:  .py .js .ts .java .c .cpp .h .rs .go .sh .bat .ps1 等")
    safe_print()


def main():
    parser = argparse.ArgumentParser(
        description="万能文件 → LLM 转换器 — 任意文件转大模型可读的 Markdown",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  python anymd.py report.pdf                    # PDF → Markdown
  python anymd.py data.xlsx -o data.md          # Excel → Markdown 文件
  python anymd.py slides.pptx --json            # PPT → JSON
  python anymd.py image.png --txt               # 图片 → 纯文本（含 OCR）
  python anymd.py folder/*.pdf -o ./output/     # 批量转换
  python anymd.py --install                     # 安装所有依赖
  python anymd.py --types                       # 列出支持的文件类型
        """,
    )
    parser.add_argument("files", nargs="*", help="要转换的文件路径（支持多个）")
    parser.add_argument("-o", "--output", help="输出路径：单文件时输出文件，多文件时输出目录")
    parser.add_argument("--txt", action="store_true", help="输出纯文本（默认 Markdown）")
    parser.add_argument("--json", action="store_true", help="JSON 格式输出（含元信息）")
    parser.add_argument("--install", action="store_true", help="安装所有依赖后退出")
    parser.add_argument("--check", action="store_true", help="检查各格式的依赖状态")
    parser.add_argument("--types", action="store_true", help="列出支持的文件类型")
    parser.add_argument("--batch-dir", action="store_true",
                        help="把 -o 路径当作输出目录（多文件时自动启用）")
    parser.add_argument("-c", "--clipboard", action="store_true",
                        help="转换结果自动复制到剪贴板")
    parser.add_argument("-n", "--max-chars", type=int, default=0, metavar="N",
                        help="限制输出字符数（超出截断，0=不限制）")
    parser.add_argument("--info", action="store_true",
                        help="仅显示文件信息，不转换内容")
    parser.add_argument("--ocr-lang", type=str, default="chi_sim+eng", metavar="LANG",
                        help="OCR 语言，默认 chi_sim+eng（如 jpn、kor+eng、chi_sim+eng）")
    parser.add_argument("--ocr-list", action="store_true",
                        help="列出已安装的 Tesseract 语言包后退出")

    args = parser.parse_args()

    # --install
    if args.install:
        safe_print("安装 万能文件→LLM 转换器 依赖...\n")
        install_deps(verbose=True)
        safe_print("\n完成！运行 python anymd.py --check 查看状态。")
        return

    # --check
    if args.check:
        safe_print("依赖检测:\n")
        for label, (imp, pkg) in ALL_DEPS.items():
            status = "[OK] 已安装" if has_module(imp) else "[--] 未安装"
            safe_print(f"  {status:10s}  {label:22s} ({pkg})")
        # OCR 状态
        safe_print(f"\n[OCR]")
        if has_module("pytesseract"):
            safe_print(f"  [OK] 已安装    pytesseract（当前语言: {_OCR_LANG}）")
            installed_langs = list_tesseract_langs()
            if installed_langs:
                safe_print(f"        可用语言包: {', '.join(installed_langs)}")
            else:
                safe_print(f"        未检测到 Tesseract 语言包，请安装 tesseract-ocr")
        else:
            safe_print(f"  [--] 未安装    pytesseract（OCR 不可用）")
        safe_print(f"\n运行 python anymd.py --install 安装所有缺失依赖")
        safe_print(f"运行 python anymd.py --ocr-list 查看可用 OCR 语言")
        return

    # --types
    if args.types:
        print_supported_types()
        return

    # --ocr-list
    if args.ocr_list:
        safe_print("Tesseract 可用语言包:\n")
        langs = list_tesseract_langs()
        if langs:
            for lang in langs:
                safe_print(f"  • {lang}")
            safe_print(f"\n当前默认: {_OCR_LANG}")
            safe_print(f"使用 --ocr-lang LANG 切换语言")
        else:
            safe_print("  (未检测到已安装的语言包)")
            safe_print("  请安装 Tesseract OCR 及对应语言包:")
            safe_print("    https://github.com/tesseract-ocr/tesseract")
        return

    # 需要文件参数
    if not args.files:
        parser.print_help()
        safe_print()
        print_supported_types()
        return

    # --info 模式：仅显示文件信息，不转换
    if args.info:
        for f in args.files:
            safe_print(show_file_info(f))
            if len(args.files) > 1:
                safe_print()
        return

    # 设置 OCR 语言
    set_ocr_lang(args.ocr_lang)

    # 静默安装缺失依赖
    install_deps(verbose=False)

    mode = "txt" if args.txt else "markdown"

    # 批量模式
    if len(args.files) > 1 or args.batch_dir:
        output_dir = args.output if args.output else None
        results = convert_batch(args.files, output_dir, mode)
        success_count = sum(1 for r in results if r["success"])
        fail_count = len(results) - success_count
        safe_print(f"转换完成: {success_count} 成功, {fail_count} 失败")
        for r in results:
            if r["success"]:
                out_info = f" -> {r.get('output', 'stdout')}" if r.get("output") else ""
                safe_print(f"  [OK] {r['meta']['filename']} ({r['method']}){out_info}")
            else:
                safe_print(f"  [FAIL] {r['meta']['filename']}: {r['errors'][0] if r['errors'] else '未知错误'}")
        return

    # 单文件模式
    result = convert(args.files[0], mode)

    if args.json:
        output = {
            "success": result["success"],
            "method": result["method"],
            "meta": result["meta"],
            "content": result["content"],
            "errors": result["errors"],
        }
        json_str = json.dumps(output, ensure_ascii=False, indent=2)
        if args.output:
            Path(args.output).write_text(json_str, encoding="utf-8")
            safe_print(f"已保存到 {args.output}")
        else:
            safe_print(json_str)
        return

    if not result["success"]:
        safe_print("转换失败：", file=sys.stderr)
        for e in result["errors"]:
            safe_print(f"  • {e}", file=sys.stderr)
        safe_print(f"\n提示: 运行 python anymd.py --install 安装所有依赖", file=sys.stderr)
        sys.exit(1)

    out = result["content"]

    # 截断输出
    if args.max_chars > 0 and len(out) > args.max_chars:
        out = truncate_content(out, args.max_chars)
        safe_print(f"[提示: 输出已截断至 {args.max_chars} 字符]", file=sys.stderr)

    if args.output:
        Path(args.output).write_text(out, encoding="utf-8")
        safe_print(f"[OK] 已保存到 {args.output}（方法: {result['method']}）")
    else:
        if result["errors"]:
            for e in result["errors"]:
                safe_print(f"  [!] {e}", file=sys.stderr)
        safe_print(out)

    # 复制到剪贴板
    if args.clipboard:
        if clipboard_copy(out):
            safe_print(f"[OK] 已复制到剪贴板 ({len(out):,} 字符)", file=sys.stderr)
        else:
            safe_print(f"[!] 剪贴板复制失败", file=sys.stderr)


if __name__ == "__main__":
    main()
