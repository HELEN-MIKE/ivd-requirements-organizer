#!/usr/bin/env python3
"""
IVD需求文档提取工具
支持 .docx / .pdf / .xlsx / .png / .jpg / .jpeg
输出结构化 JSON

依赖检查：
  - docx/pdf/xlsx: python-docx, PyMuPDF(fitz), openpyxl
  - image OCR:     pytesseract (优先) 或 cnocr (fallback)
安装命令：
  pip install python-docx PyMuPDF openpyxl Pillow pytesseract
  # 中文OCR额外安装：
  brew install tesseract          # macOS
  sudo apt install tesseract-ocr  # Ubuntu/Debian
  # 或：pip install cnocr          # 纯Python中文OCR，无需tesseract
"""

import sys
import json
import os
import shutil
import subprocess
from pathlib import Path

# ══════════════════════════════════════════════════════════════════
# 依赖检测
# ══════════════════════════════════════════════════════════════════
_deps_status = None

def check_dependencies() -> dict:
    """检测各模块依赖是否可用，返回详细状态"""
    global _deps_status
    if _deps_status is not None:
        return _deps_status

    status = {
        "docx": False,
        "pdf": False,
        "xlsx": False,
        "ocr": None,        # None / "tesseract" / "cnocr" / "none"
        "ocr_lang": [],      # 可用语言
        "tesseract_path": None,
        "missing": [],
        "suggestions": [],
    }

    # 1. docx
    try:
        import docx
        status["docx"] = True
    except ImportError:
        status["missing"].append("python-docx")

    # 2. pdf
    try:
        import fitz
        status["pdf"] = True
    except ImportError:
        status["missing"].append("PyMuPDF")

    # 3. xlsx
    try:
        import openpyxl
        status["xlsx"] = True
    except ImportError:
        status["missing"].append("openpyxl")

    # 4. OCR 引擎检测
    ocr_ok = False

    # 4a. 优先：tesseract
    tesseract_path = None
    try:
        tesseract_path = shutil.which("tesseract")
    except Exception:
        pass

    if tesseract_path is None:
        for p in ["/usr/bin/tesseract", "/usr/local/bin/tesseract",
                  "/opt/homebrew/bin/tesseract"]:
            if os.path.isfile(p) and os.access(p, os.X_OK):
                tesseract_path = p
                break

    if tesseract_path:
        try:
            result = subprocess.run(
                [tesseract_path, "--version"],
                capture_output=True, text=True, timeout=10
            )
            version = result.stdout.split("\n")[0][:40]
            # 检查语言包：搜索标准路径
            tessdata_paths = [
                "/opt/homebrew/share/tessdata",
                "/usr/share/tesseract-ocr/5/tessdata",
                "/usr/share/tessdata",
            ]
            langs_ok = []
            for tdir in tessdata_paths:
                if os.path.isdir(tdir):
                    for lang in ["chi_sim", "eng"]:
                        if os.path.exists(os.path.join(tdir, f"{lang}.traineddata")):
                            if lang not in langs_ok:
                                langs_ok.append(lang)
                    break
            # 若标准路径都没找到，假设基础英文可用
            if not langs_ok:
                langs_ok = ["eng"]
            status["ocr"] = "tesseract"
            status["ocr_engine"] = "tesseract"
            status["tesseract_path"] = tesseract_path
            status["ocr_lang"] = langs_ok
            status["ocr_version"] = version
            ocr_ok = True
        except Exception:
            pass

    # 4b. fallback：cnocr（纯 Python 中文 OCR）
    if not ocr_ok:
        try:
            from cnocr import CnOcr
            # 测试能否实际运行
            test = CnOcr()
            status["ocr"] = "cnocr"
            status["ocr_engine"] = "cnocr"
            status["ocr_lang"] = ["chi_sim+eng (auto)"]
            status["ocr_version"] = cnocr_version()
            ocr_ok = True
        except Exception:
            pass

    # 4c. 仍不可用
    if not ocr_ok:
        status["ocr"] = "none"
        status["missing"].append("pytesseract 或 cnocr")

    # 建议
    if "python-docx" in status["missing"]:
        status["suggestions"].append("pip install python-docx")
    if "PyMuPDF" in status["missing"]:
        status["suggestions"].append("pip install PyMuPDF")
    if "openpyxl" in status["missing"]:
        status["suggestions"].append("pip install openpyxl")
    if status["ocr"] == "none":
        status["suggestions"].append("pip install pytesseract  # 图片OCR")
        status["suggestions"].append("brew install tesseract    # macOS")
        status["suggestions"].append("sudo apt install tesseract-ocr  # Ubuntu")

    _deps_status = status
    return status

def cnocr_version() -> str:
    try:
        import cnocr
        return getattr(cnocr, "__version__", "unknown")
    except Exception:
        return "unknown"

# ══════════════════════════════════════════════════════════════════
# 文档提取函数
# ══════════════════════════════════════════════════════════════════

def extract_docx(path: str) -> dict:
    """提取 Word 文档（.docx）"""
    from docx import Document
    doc = Document(path)
    paragraphs = []
    tables = []
    for i, para in enumerate(doc.paragraphs):
        if para.text.strip():
            paragraphs.append({
                "index": i,
                "style": para.style.name,
                "text": para.text.strip()
            })
    for t_idx, table in enumerate(doc.tables):
        rows = []
        for row in table.rows:
            cells = [cell.text.strip() for cell in row.cells]
            rows.append(cells)
        tables.append({"index": t_idx, "rows": rows})
    return {"type": "docx", "paragraphs": paragraphs, "tables": tables}


def extract_pdf(path: str) -> dict:
    """提取 PDF 文档"""
    import fitz
    pages = []
    doc = fitz.open(path)
    for pno, page in enumerate(doc):
        text = page.get_text("text").strip()
        blocks = page.get_text("blocks")
        block_list = []
        for b in blocks:
            x0, y0, x1, y1, content, *_ = b
            if content.strip():
                block_list.append({
                    "type": "text" if b[5] == 0 else "image",
                    "text": content.strip()
                })
        pages.append({"page": pno + 1, "text": text, "blocks": block_list})
    return {"type": "pdf", "pages": pages, "page_count": len(doc)}


def extract_xlsx(path: str) -> dict:
    """提取 Excel 文档（.xlsx）"""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    sheets = []
    for sname in wb.sheetnames:
        ws = wb[sname]
        rows = []
        for row in ws.iter_rows(values_only=True):
            if any(c is not None for c in row):
                rows.append([str(c) if c is not None else "" for c in row])
        sheets.append({
            "name": sname,
            "rows": rows,
            "max_row": ws.max_row,
            "max_col": ws.max_column
        })
    return {"type": "xlsx", "sheets": sheets, "sheet_count": len(wb.sheetnames)}


def extract_image(path: str) -> dict:
    """提取图片文字（OCR）"""
    from PIL import Image
    import pytesseract

    img = Image.open(path)
    result = {
        "type": "image",
        "image_size": img.size,
        "ocr_engine": None,
        "ocr_lang": None,
        "text": "",
        "lines": [],
    }

    # ── 策略1：tesseract（优先）────────────────────────────
    if shutil.which("tesseract"):
        try:
            # 优先中文+英文，失败则降级英文
            for lang in ["chi_sim+eng", "eng"]:
                try:
                    text = pytesseract.image_to_string(img, lang=lang)
                    if text.strip():
                        result["text"] = text.strip()
                        result["lines"] = [ln.strip() for ln in text.split("\n") if ln.strip()]
                        result["ocr_engine"] = "tesseract"
                        result["ocr_lang"] = lang
                        return result
                except Exception:
                    continue
        except Exception:
            pass

    # ── 策略2：cnocr fallback（纯 Python）─────────────────
    try:
        from cnocr import CnOcr
        cn = CnOcr()
        ocr_result = cn.ocr(img)
        text = "\n".join(item["text"] for item in ocr_result)
        result["text"] = text
        result["lines"] = [ln.strip() for ln in text.split("\n") if ln.strip()]
        result["ocr_engine"] = "cnocr"
        result["ocr_lang"] = "chi_sim+eng (auto)"
        return result
    except Exception:
        pass

    # ── 全部失败 ──────────────────────────────────────────
    result["error"] = (
        "OCR 引擎均不可用。"
        "请安装：pip install pytesseract && brew install tesseract"
    )
    return result


# ══════════════════════════════════════════════════════════════════
# 主入口
# ══════════════════════════════════════════════════════════════════

EXTRACTORS = {
    ".docx": extract_docx,
    ".pdf":  extract_pdf,
    ".xlsx": extract_xlsx,
    ".xls":  extract_xlsx,
    ".png":  extract_image,
    ".jpg":  extract_image,
    ".jpeg": extract_image,
    ".gif":  extract_image,
    ".bmp":  extract_image,
    ".webp": extract_image,
}

def extract_file(path: str) -> dict:
    ext = Path(path).suffix.lower()
    if ext not in EXTRACTORS:
        return {"type": "unsupported", "path": path, "error": f"不支持的格式: {ext}"}
    try:
        return EXTRACTORS[ext](path)
    except Exception as e:
        return {"type": "error", "path": path, "error": str(e)}


def main():
    # ── 参数解析 ──────────────────────────────────────────
    if len(sys.argv) < 2:
        print("用法: python3 extract_doc.py <文件路径> [文件路径2 ...]")
        print("      python3 extract_doc.py --check     # 检查依赖状态")
        sys.exit(1)

    if sys.argv[1] == "--check":
        deps = check_dependencies()
        print(json.dumps(deps, ensure_ascii=False, indent=2))
        return

    if sys.argv[1] == "--help":
        print(__doc__)
        return

    results = []
    for fpath in sys.argv[1:]:
        if not os.path.exists(fpath):
            print(f"[WARN] 文件不存在: {fpath}", file=sys.stderr)
            continue
        result = extract_file(fpath)
        result["_meta"] = {
            "source": os.path.abspath(fpath),
            "size_bytes": os.path.getsize(fpath)
        }
        results.append(result)
        print(f"[OK] {fpath}")

    output = {"files": results, "file_count": len(results)}
    print(json.dumps(output, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
