#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Office 文件转换工具 v3
支持 PPTX/PPT、PDF、Excel（xlsx/xls）转换为带 YAML Frontmatter 的 Markdown
- convert: 扫描源目录，提取文本转为 Markdown，按主题分类输出
- locate:  从 MD 文件的指纹元数据反向定位原始文件
"""

import argparse
import hashlib
import json
import os
import re
import shutil
import sys
import zipfile
import xml.etree.ElementTree as ET
from concurrent.futures import ProcessPoolExecutor, ThreadPoolExecutor, as_completed
from datetime import datetime
from pathlib import Path

import yaml

# 可选依赖
try:
    from pptx import Presentation
    HAS_PPTX = True
except ImportError:
    HAS_PPTX = False

try:
    import pdfplumber
    HAS_PDF = True
except ImportError:
    HAS_PDF = False

try:
    import openpyxl
    HAS_EXCEL = True
except ImportError:
    HAS_EXCEL = False


# ============================================================
# 支持的文件格式
# ============================================================
SUPPORTED_EXTENSIONS = {".pptx", ".ppt", ".pdf", ".xlsx", ".xls"}

# ============================================================
# 分类关键词映射
# ============================================================
CATEGORY_RULES = [
    ("01-解决方案", ["解决方案", "Agent", "集成", "开放", "平台", "AI+技术", "AI服务"]),
    ("02-产品资料", ["产品蓝图", "产品介绍", "苍穹8.0", "苍穹V8", "产品培训", "产品册"]),
    ("03-项目支持", ["项目支持", "客户接待", "项目"]),
    ("04-市场活动", ["峰会", "大会", "直播", "市场活动", "论坛", "邀请函"]),
    ("05-客户案例", ["案例", "标杆"]),
    ("06-培训材料", ["培训", "考核", "学习", "新员工"]),
    ("07-招投标",   ["招标", "投标", "评标", "招投标"]),
]


# ============================================================
# 工具函数
# ============================================================
def compute_md5(filepath: str, chunk_size: int = 8192) -> str:
    h = hashlib.md5()
    with open(filepath, "rb") as f:
        while True:
            chunk = f.read(chunk_size)
            if not chunk:
                break
            h.update(chunk)
    return h.hexdigest()


def get_file_times(filepath: str):
    stat = os.stat(filepath)
    created = datetime.fromtimestamp(stat.st_ctime).strftime("%Y-%m-%d %H:%M:%S")
    modified = datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M:%S")
    return created, modified


def sanitize_filename(name: str) -> str:
    return re.sub(r'[<>:"/\\|?*]', '_', name)


def classify_file(filepath: str) -> str:
    """基于文件路径和文件名自动分类"""
    text = filepath.replace("\\", "/")
    fname = Path(filepath).stem

    product_fname_keywords = ["产品蓝图", "产品培训", "竞争分析", "竞品分析",
                              "全产品资料", "汇总特性", "产品介绍册"]
    for kw in product_fname_keywords:
        if kw in fname:
            return "02-产品资料"

    dir_priority_rules = [
        ("03-项目支持", ["项目支持", "项目支持/"]),
        ("04-市场活动", ["市场活动", "峰会/", "大会/", "直播/",
                         "苍穹520峰会", "创建者大会", "峰会素材"]),
        ("06-培训材料", ["/培训/"]),
        ("07-招投标",   ["招投标", "招标"]),
    ]
    for category, dir_keywords in dir_priority_rules:
        for dk in dir_keywords:
            if dk in text:
                return category

    if "苍穹8.0资料" in text or "苍穹V8" in text:
        return "02-产品资料"

    for category, keywords in CATEGORY_RULES:
        for kw in keywords:
            if kw in fname:
                return category
    return "08-其他"


# ============================================================
# 子目录细分
# ============================================================
def extract_year_from_path(filepath: str, input_dirs: list) -> str:
    for inp in input_dirs:
        inp_path = Path(inp)
        inp_name = inp_path.name
        m = re.search(r"(\d{4})", inp_name)
        if m and filepath.replace("\\", "/").startswith(inp_path.as_posix()):
            return m.group(1)
    return "其他"


def extract_event_subdir(filepath: str, input_dirs: list) -> str:
    fp = Path(filepath)
    for inp in input_dirs:
        inp_path = Path(inp)
        try:
            rel = fp.relative_to(inp_path)
            if len(rel.parts) >= 2:
                folder = rel.parts[0]
                dm = re.match(r"(\d{4})\d{4}\s*(.+)", folder)
                if dm:
                    return f"{dm.group(1)}-{sanitize_filename(dm.group(2).strip())}"
                dm2 = re.match(r"(\d{4})\s*(.+)", folder)
                if dm2:
                    name = dm2.group(2).strip()
                    inp_name = inp_path.name
                    ym = re.search(r"(\d{4})", inp_name)
                    year = ym.group(1) if ym else ""
                    if year:
                        return f"{year}-{sanitize_filename(name)}"
                    return sanitize_filename(name)
        except ValueError:
            continue
    text = filepath.replace("\\", "/")
    if "苍穹520峰会" in text:
        return "2025-苍穹520峰会"
    if "2026" in filepath and "峰会" in filepath:
        return "2026-苍穹峰会"
    return ""


def get_product_subdir(filepath: str) -> str:
    text = filepath.replace("\\", "/")
    if "产品蓝图" in text:
        return "产品蓝图"
    if "产品培训" in text:
        return "产品培训"
    if "竞争分析" in text or "竞品分析" in text:
        return "竞争分析"
    if "产品册" in text or "产品介绍册" in text:
        return "产品介绍册"
    if "全产品资料" in text or "汇总特性" in text:
        return "产品特性"
    if "产品介绍" in text or "数栖" in text or "澜寻" in text or "金钥" in text:
        return "产品介绍"
    return "其他"


def get_solution_subdir(filepath: str) -> str:
    fname = Path(filepath).stem
    if "Agent" in fname and ("开发" in fname or "平台" in fname or "平台" in filepath):
        return "Agent开发"
    if "集成" in fname or "开放" in fname:
        return "集成与开放"
    if "数据云" in fname or "数据分析" in fname or "数据治理" in fname or "BI" in fname:
        return "数据方案"
    if "安全" in fname or "信创" in fname:
        return "安全与信创"
    if "AI平台" in fname or "AI原生" in fname or "PaaS" in fname or "企业级AI" in fname:
        return "AI平台方案"
    if "AI+平台" in fname or "AI平台" in filepath:
        return "AI平台方案"
    if "应用开发" in fname or "低代码" in fname or "开发平台" in fname:
        return "应用开发"
    if any(kw in fname for kw in ["银行", "项目解决方案", "场景化", "星瀐", "东鹏"]):
        return "行业方案"
    if "解决方案" in fname and any(kw in fname for kw in ["项目", "客户", "行业"]):
        return "行业方案"
    return "其他"


def extract_client_name(filepath: str, input_dirs: list) -> str:
    fp = Path(filepath)
    for inp in input_dirs:
        inp_path = Path(inp)
        try:
            rel = fp.relative_to(inp_path)
            parts = rel.parts
            if len(parts) >= 2:
                folder = parts[0]
                m = re.match(r"(\d{2})(\d{2})\s*(.+)$", folder)
                if m:
                    month = m.group(1)
                    name = m.group(3).strip()
                    name = re.sub(r"(AI项目|AI综合|AI交流|交流|项目)$", "", name).strip()
                    if name:
                        return sanitize_filename(f"{month}月-{name}")
                return sanitize_filename(folder)
        except ValueError:
            continue
    return ""


def compute_target_path(filepath: str, output_dir: str, input_dirs: list) -> tuple:
    fname = Path(filepath).stem
    category = classify_file(filepath)
    sub_dir = ""
    if category == "03-项目支持":
        year = extract_year_from_path(filepath, input_dirs)
        client = extract_client_name(filepath, input_dirs)
        parts = [year]
        if client:
            parts.append(sanitize_filename(client))
        sub_dir = "/".join(parts)
    elif category == "04-市场活动":
        event = extract_event_subdir(filepath, input_dirs)
        if event:
            sub_dir = event
    elif category == "02-产品资料":
        sub_dir = get_product_subdir(filepath)
    elif category == "01-解决方案":
        sub_dir = get_solution_subdir(filepath)

    out_subdir = Path(output_dir) / category
    if sub_dir:
        out_subdir = out_subdir / sub_dir
    out_filename = sanitize_filename(fname) + ".md"
    return category, str(out_subdir / out_filename)


# ============================================================
# 文本提取器：PPTX
# ============================================================
def extract_pptx(filepath: str) -> dict:
    """提取 PPTX 文本，支持 python-pptx 和 zipfile 降级"""
    if not HAS_PPTX:
        raise RuntimeError("缺少 python-pptx 依赖: pip install python-pptx")

    slides_text = []
    slide_count = 0

    try:
        prs = Presentation(filepath)
        slide_count = len(prs.slides)
        for i, slide in enumerate(prs.slides, 1):
            texts = []
            for shape in slide.shapes:
                if shape.has_text_frame:
                    for para in shape.text_frame.paragraphs:
                        line = para.text.strip()
                        if line:
                            texts.append(line)
                if shape.has_table:
                    table = shape.table
                    header = [cell.text.strip() for cell in table.rows[0].cells]
                    texts.append("| " + " | ".join(header) + " |")
                    texts.append("| " + " | ".join(["---"] * len(header)) + " |")
                    for row in list(table.rows)[1:]:
                        cells = [cell.text.strip() for cell in row.cells]
                        texts.append("| " + " | ".join(cells) + " |")
            slides_text.append((i, texts))
    except Exception as pptx_err:
        # 降级：zipfile 绕过损坏媒体
        try:
            with zipfile.ZipFile(filepath, 'r') as z:
                slide_files = sorted(
                    [n for n in z.namelist() if re.match(r'ppt/slides/slide\d+\.xml$', n)],
                    key=lambda x: int(re.search(r'slide(\d+)', x).group(1))
                )
                slide_count = len(slide_files)
                for slide_name in slide_files:
                    slide_num = int(re.search(r'slide(\d+)', slide_name).group(1))
                    try:
                        xml_data = z.read(slide_name)
                        root = ET.fromstring(xml_data)
                        texts = []
                        for t_elem in root.iter('{http://schemas.openxmlformats.org/drawingml/2006/main}t'):
                            line = (t_elem.text or '').strip()
                            if line:
                                texts.append(line)
                        slides_text.append((slide_num, texts))
                    except Exception:
                        slides_text.append((slide_num, []))
        except Exception:
            raise RuntimeError(f"PPTX解析失败: {pptx_err}")

    # 组装 Markdown
    md_lines = []
    for slide_num, texts in slides_text:
        if texts:
            md_lines.append(f"## Slide {slide_num}")
            md_lines.append("")
            for t in texts:
                md_lines.append(t)
            md_lines.append("")

    return {
        "page_count": slide_count,
        "page_label": "slide_count",
        "body": "\n".join(md_lines),
        "extractor": "python-pptx" if slides_text else "zipfile-fallback",
    }


# ============================================================
# 文本提取器：PDF
# ============================================================
def extract_pdf(filepath: str) -> dict:
    """提取 PDF 文本"""
    if not HAS_PDF:
        raise RuntimeError("缺少 pdfplumber 依赖: pip install pdfplumber")

    import warnings
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")

        pages_text = []
        page_count = 0

        with pdfplumber.open(filepath) as pdf:
            page_count = len(pdf.pages)
            for i, page in enumerate(pdf.pages, 1):
                text = page.extract_text() or ""
                tables = page.extract_tables() or []
                page_lines = []
                if text.strip():
                    page_lines.append(text.strip())
                for table in tables:
                    if table and len(table) > 0:
                        header = [str(cell or "").strip() for cell in table[0]]
                        page_lines.append("")
                        page_lines.append("| " + " | ".join(header) + " |")
                        page_lines.append("| " + " | ".join(["---"] * len(header)) + " |")
                        for row in table[1:]:
                            cells = [str(cell or "").strip() for cell in row]
                            page_lines.append("| " + " | ".join(cells) + " |")
                pages_text.append((i, page_lines))

        md_lines = []
        for page_num, lines in pages_text:
            if lines:
                md_lines.append(f"## Page {page_num}")
                md_lines.append("")
                md_lines.extend(lines)
                md_lines.append("")

        return {
            "page_count": page_count,
            "page_label": "page_count",
            "body": "\n".join(md_lines),
            "extractor": "pdfplumber",
        }


# ============================================================
# 文本提取器：Excel
# ============================================================
def extract_excel(filepath: str) -> dict:
    """提取 Excel 文本"""
    if not HAS_EXCEL:
        raise RuntimeError("缺少 openpyxl 依赖: pip install openpyxl")

    import warnings
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
        sheet_count = len(wb.sheetnames)
        md_lines = []

        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                continue
            md_lines.append(f"## Sheet: {sheet_name}")
            md_lines.append("")

            non_empty_rows = [r for r in rows if any(cell is not None for cell in r)]
            if not non_empty_rows:
                continue

            max_cols = max(len(r) for r in non_empty_rows)
            if max_cols == 0:
                continue

            header_row = rows[0]
            header = [str(cell or "").strip() for cell in header_row]
            while len(header) < max_cols:
                header.append("")
            md_lines.append("| " + " | ".join(header) + " |")
            md_lines.append("| " + " | ".join(["---"] * max_cols) + " |")

            for row in rows[1:]:
                if not any(cell is not None for cell in row):
                    continue
                cells = [str(cell or "").strip() for cell in row]
                while len(cells) < max_cols:
                    cells.append("")
                md_lines.append("| " + " | ".join(cells) + " |")
            md_lines.append("")

        wb.close()

    return {
        "page_count": sheet_count,
        "page_label": "sheet_count",
        "body": "\n".join(md_lines),
        "extractor": "openpyxl",
    }


# ============================================================
# 提取器注册表
# ============================================================
EXTRACTORS = {
    ".pptx": extract_pptx,
    ".ppt":  extract_pptx,   # .ppt 旧格式尝试用 pptx 解析
    ".pdf":  extract_pdf,
    ".xlsx": extract_excel,
    ".xls":  extract_excel,  # .xls 旧格式尝试用 xlsx 解析
}


# ============================================================
# 单文件转换
# ============================================================
def convert_single_file(args_tuple):
    filepath, output_dir, input_dirs = args_tuple
    try:
        ext = Path(filepath).suffix.lower()
        extractor = EXTRACTORS.get(ext)
        if not extractor:
            return {"success": False, "source_path": filepath, "error": f"不支持的格式: {ext}"}

        file_hash = compute_md5(filepath)
        file_size = os.path.getsize(filepath)
        created_time, modified_time = get_file_times(filepath)
        converted_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        # 提取内容
        result = extractor(filepath)
        page_count = result["page_count"]
        body = result["body"]
        extractor_name = result["extractor"]

        category = classify_file(filepath)

        # 构建输出子目录
        sub_dir = ""
        if category == "03-项目支持":
            year = extract_year_from_path(filepath, input_dirs)
            client = extract_client_name(filepath, input_dirs)
            parts = [year]
            if client:
                parts.append(sanitize_filename(client))
            sub_dir = "/".join(parts)
        elif category == "04-市场活动":
            event = extract_event_subdir(filepath, input_dirs)
            if event:
                sub_dir = event
        elif category == "02-产品资料":
            sub_dir = get_product_subdir(filepath)
        elif category == "01-解决方案":
            sub_dir = get_solution_subdir(filepath)

        # Tags
        fname = Path(filepath).stem
        path_text = filepath.replace("\\", "/")
        tags = []
        all_keywords = set()
        for _, kws in CATEGORY_RULES:
            all_keywords.update(kws)
        for kw in all_keywords:
            if kw in path_text:
                tags.append(kw)
        for word in re.findall(r'[\u4e00-\u9fff]+|[A-Za-z]{3,}', fname):
            if len(word) >= 2 and word not in tags and word not in ("pptx", "ppt", "pdf", "xlsx", "xls", "V0", "V1", "V2"):
                tags.append(word)
        tags = list(dict.fromkeys(tags))[:10]

        frontmatter = {
            "source_path": filepath,
            "source_name": Path(filepath).name,
            "file_type": ext.lstrip("."),
            "file_hash_md5": file_hash,
            "file_size": file_size,
            "created_time": created_time,
            "modified_time": modified_time,
            "converted_time": converted_time,
            result["page_label"]: page_count,
            "category": category,
            "tags": tags,
            "extractor": extractor_name,
        }

        md_lines = ["---"]
        md_lines.append(yaml.dump(frontmatter, allow_unicode=True, default_flow_style=False).strip())
        md_lines.append("---")
        md_lines.append("")
        md_lines.append(f"# {fname}")
        md_lines.append("")
        md_lines.append(body)

        md_content = "\n".join(md_lines)

        out_subdir = Path(output_dir) / category
        if sub_dir:
            out_subdir = out_subdir / sub_dir
        out_subdir.mkdir(parents=True, exist_ok=True)

        out_filename = sanitize_filename(fname) + ".md"
        out_path = out_subdir / out_filename
        out_path.write_text(md_content, encoding="utf-8")

        return {
            "success": True,
            "source_path": filepath,
            "md_path": str(out_path),
            "file_type": ext.lstrip("."),
            "file_hash_md5": file_hash,
            "file_size": file_size,
            "created_time": created_time,
            "modified_time": modified_time,
            "converted_time": converted_time,
            "page_count": page_count,
            "page_label": result["page_label"],
            "category": category,
            "extractor": extractor_name,
        }

    except Exception as e:
        return {"success": False, "source_path": filepath, "error": str(e)}


# ============================================================
# 状态管理
# ============================================================
def load_state(output_dir: str) -> dict:
    state_path = Path(output_dir) / ".scan_state.json"
    if state_path.exists():
        with open(state_path, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}


def save_state(output_dir: str, state: dict):
    state_path = Path(output_dir) / ".scan_state.json"
    with open(state_path, "w", encoding="utf-8") as f:
        json.dump(state, f, ensure_ascii=False, indent=2)


def clean_output_dirs(output_dir: str):
    out = Path(output_dir)
    if not out.exists():
        return
    for category_dir in out.iterdir():
        if category_dir.is_dir() and category_dir.name.startswith(("0",)):
            shutil.rmtree(category_dir, ignore_errors=True)
    for f in [".scan_state.json", ".errors.log", "INDEX.md"]:
        p = out / f
        if p.exists():
            p.unlink()


# ============================================================
# 索引生成
# ============================================================
def generate_index(output_dir: str, state: dict):
    index_path = Path(output_dir) / "INDEX.md"
    active = [v for v in state.values() if not v.get("orphaned")]
    lines = [
        "# 文件知识库索引",
        "",
        f"生成时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        f"总文件数: {len(active)}",
        "",
    ]

    # 按文件类型统计
    type_counts = {}
    for info in active:
        ft = info.get("file_type", "unknown")
        type_counts[ft] = type_counts.get(ft, 0) + 1
    if type_counts:
        lines.append("**文件类型统计:**")
        lines.append("")
        for ft, cnt in sorted(type_counts.items()):
            lines.append(f"- {ft.upper()}: {cnt} 个")
        lines.append("")

    categories = {}
    for file_hash, info in state.items():
        if info.get("orphaned"):
            continue
        cat = info.get("category", "08-其他")
        if cat not in categories:
            categories[cat] = []
        categories[cat].append(info)

    for cat in sorted(categories.keys()):
        lines.append(f"## {cat}")
        lines.append("")
        lines.append("| 文件名 | 类型 | 原始路径 | 页数 | MD5 |")
        lines.append("|--------|------|----------|------|-----|")
        for info in sorted(categories[cat], key=lambda x: x.get("converted_time", "")):
            name = Path(info.get("md_path", "")).name
            ftype = info.get("file_type", "")
            source = info.get("source_path", "")
            pages = info.get("page_count", 0)
            md5_short = info.get("file_hash_md5", "")[:12]
            lines.append(f"| {name} | {ftype} | {source} | {pages} | {md5_short} |")
        lines.append("")

    orphaned = [info for info in state.values() if info.get("orphaned")]
    if orphaned:
        lines.append("## 孤立文件（原始文件已删除或移动）")
        lines.append("")
        for info in orphaned:
            lines.append(f"- {info.get('source_path', '未知')}")
        lines.append("")

    index_path.write_text("\n".join(lines), encoding="utf-8")


# ============================================================
# 并行整理（reorganize）
# ============================================================
def _reorganize_one(fp, source_index, output_dir, input_dirs):
    category, new_path = compute_target_path(fp, output_dir, input_dirs)
    entry = source_index.get(fp)
    if entry is None:
        fhash = compute_md5(fp)
        entry = source_index.get(f"__hash__{fhash}")
    if entry and not entry.get("orphaned"):
        fhash = entry["file_hash_md5"]
        old_path = entry.get("md_path", "")
        if old_path and os.path.exists(old_path) and os.path.abspath(old_path) == os.path.abspath(new_path):
            return ("keep", fp, {"hash": fhash, "info": entry, "category": category})
        if old_path and os.path.exists(old_path):
            return ("move", fp, {"hash": fhash, "old_path": old_path, "new_path": new_path, "category": category})
        return ("convert", fp, {"category": category})
    return ("convert", fp, {"category": category})


def _do_move(task):
    _, fp, details = task
    old_path = details["old_path"]
    new_path = details["new_path"]
    Path(new_path).parent.mkdir(parents=True, exist_ok=True)
    try:
        if os.path.exists(old_path):
            # 目标已存在且不是同一个文件则跳过
            if os.path.exists(new_path) and os.path.abspath(old_path) != os.path.abspath(new_path):
                return (details["hash"], old_path, new_path, details["category"], "skip")
            shutil.move(old_path, new_path)
            return (details["hash"], old_path, new_path, details["category"], "moved")
        return (details["hash"], old_path, new_path, details["category"], "missing")
    except (FileNotFoundError, PermissionError):
        return (details["hash"], old_path, new_path, details["category"], "error")


def reorganize_files(all_files, output_dir, input_dirs, state):
    source_index = {}
    for fhash, info in state.items():
        sp = info.get("source_path", "")
        if sp:
            source_index[sp] = {**info, "file_hash_md5": fhash}
            source_index[f"__hash__{fhash}"] = {**info, "file_hash_md5": fhash}

    move_tasks = []
    to_convert = []
    new_state = {}

    with ThreadPoolExecutor(max_workers=min(18, os.cpu_count() * 2 or 8)) as pool:
        futures = {pool.submit(_reorganize_one, fp, source_index, output_dir, input_dirs): fp for fp in all_files}
        for fut in as_completed(futures):
            action, fp, details = fut.result()
            if action == "keep":
                new_state[details["hash"]] = details["info"]
            elif action == "move":
                move_tasks.append((action, fp, details))
            else:
                to_convert.append(fp)

    moved = 0
    with ThreadPoolExecutor(max_workers=16) as pool:
        futures = {pool.submit(_do_move, task): task for task in move_tasks}
        for fut in as_completed(futures):
            fhash, old_path, new_path, category, status = fut.result()
            if status == "moved":
                moved += 1
                if moved <= 5 or moved % 20 == 0:
                    print(f"  MOVE: {Path(old_path).name} -> {category}/")
            elif status == "skip":
                # 目标已存在，保留新的那个
                pass
            # 更新状态
            old_info = state.get(fhash, {})
            info = dict(old_info)
            info["md_path"] = new_path
            info["category"] = category
            new_state[fhash] = info
    if moved > 5:
        print(f"  ... 共移动 {moved} 个文件")

    return moved, to_convert, new_state


def clean_empty_dirs(output_dir: str):
    out = Path(output_dir)
    for category_dir in out.iterdir():
        if category_dir.is_dir() and category_dir.name.startswith(("0",)):
            _remove_empty_recursive(category_dir)


def _remove_empty_recursive(d: Path):
    for sub in list(d.iterdir()):
        if sub.is_dir():
            _remove_empty_recursive(sub)
    try:
        if not any(d.iterdir()):
            d.rmdir()
    except OSError:
        pass


# ============================================================
# convert 子命令
# ============================================================
def cmd_convert(args):
    input_dirs = args.input
    output_dir = args.output
    workers = args.workers or os.cpu_count() or 4
    force = args.force
    reorganize = args.reorganize

    print(f"[INFO] 源目录: {input_dirs}")
    print(f"[INFO] 输出目录: {output_dir}")
    print(f"[INFO] 支持格式: {', '.join(sorted(SUPPORTED_EXTENSIONS))}")
    print(f"[INFO] 并行数: {workers}")
    print(f"[INFO] 强制重转: {force}")
    print(f"[INFO] 整理模式: {reorganize}")

    # 依赖检查
    deps = []
    if not HAS_PPTX:
        deps.append("python-pptx (PPTX)")
    if not HAS_PDF:
        deps.append("pdfplumber (PDF)")
    if not HAS_EXCEL:
        deps.append("openpyxl (Excel)")
    if deps:
        print(f"[WARN] 缺少依赖: {', '.join(deps)}")
        print(f"[WARN] 安装: pip install python-pptx pdfplumber openpyxl pyyaml")
    print()

    Path(output_dir).mkdir(parents=True, exist_ok=True)

    if force:
        print("[INFO] --force 模式：清理旧输出文件...")
        clean_output_dirs(output_dir)
        print("[INFO] 清理完成")
        print()

    # 扫描
    all_files = []
    type_counts = {}
    for inp in input_dirs:
        inp_path = Path(inp)
        if not inp_path.exists():
            print(f"[WARN] 源目录不存在，跳过: {inp}")
            continue
        for ext in SUPPORTED_EXTENSIONS:
            for f in inp_path.rglob(f"*{ext}"):
                if f.name.startswith("~$"):
                    continue
                if f.stat().st_size == 0:
                    continue
                all_files.append(str(f))
                type_counts[ext] = type_counts.get(ext, 0) + 1

    print(f"[INFO] 扫描到 {len(all_files)} 个文件:")
    for ext, cnt in sorted(type_counts.items()):
        print(f"  {ext}: {cnt}")

    state = load_state(output_dir)

    if reorganize and not force:
        print("[INFO] --reorganize 模式：整理目录结构...")
        moved, pending, new_state = reorganize_files(all_files, output_dir, input_dirs, state)
        state = new_state
        print(f"[INFO] 移动文件: {moved} 个")
        print(f"[INFO] 新文件需转换: {len(pending)} 个")
        clean_empty_dirs(output_dir)
        print()
        if not pending:
            save_state(output_dir, state)
            generate_index(output_dir, state)
            print("[完成] 目录整理完成，无需转换新文件")
            return
    else:
        pending = []
        skipped = 0
        for fp in all_files:
            if not force:
                fhash = compute_md5(fp)
                if fhash in state and not state[fhash].get("orphaned"):
                    skipped += 1
                    continue
            pending.append(fp)

        print(f"[INFO] 跳过已处理: {skipped} 个")
        print(f"[INFO] 待处理: {len(pending)} 个")
        print()

    if not pending:
        print("[INFO] 没有需要处理的文件")
        generate_index(output_dir, state)
        return

    # 并行转换
    tasks = [(fp, output_dir, input_dirs) for fp in pending]
    success_count = 0
    error_count = 0
    errors = []

    t0 = datetime.now()
    with ProcessPoolExecutor(max_workers=workers) as executor:
        futures = {executor.submit(convert_single_file, t): t[0] for t in tasks}
        total = len(futures)
        done = 0
        for future in as_completed(futures):
            done += 1
            result = future.result()
            if result["success"]:
                success_count += 1
                state[result["file_hash_md5"]] = result
                pcount = result.get("page_count", 0)
                print(f"  [{done}/{total}] OK: {Path(result['source_path']).name} -> {result['category']} ({pcount}页)")
            else:
                error_count += 1
                errors.append(result)
                print(f"  [{done}/{total}] FAIL: {Path(result['source_path']).name} - {result['error']}")

    elapsed = (datetime.now() - t0).total_seconds()
    save_state(output_dir, state)

    if errors:
        error_log = Path(output_dir) / ".errors.log"
        with open(error_log, "w", encoding="utf-8") as f:
            for e in errors:
                f.write(f"[{datetime.now().isoformat()}] {e['source_path']}: {e['error']}\n")

    generate_index(output_dir, state)

    print()
    print(f"[完成] 成功: {success_count}, 失败: {error_count}, 耗时: {elapsed:.1f}s")
    print(f"[完成] 输出目录: {output_dir}")


# ============================================================
# locate 子命令
# ============================================================
def cmd_locate(args):
    output_dir = args.output
    scan_dirs = args.scan or args.input or []
    keyword = args.keyword

    if not keyword:
        print("[ERROR] locate 模式需要 --keyword 参数")
        sys.exit(1)
    if not scan_dirs:
        print("[ERROR] locate 模式需要 --scan 或 --input 指定扫描目录")
        sys.exit(1)

    print(f"[INFO] 关键词: {keyword}")
    print(f"[INFO] 扫描目录: {scan_dirs}")

    state = load_state(output_dir)
    if not state:
        print("[WARN] 没有找到状态文件，请先运行 convert")
        return

    matched = []
    for file_hash, info in state.items():
        source = info.get("source_path", "")
        source_name = info.get("source_name", "")
        if keyword.lower() in source.lower() or keyword.lower() in source_name.lower():
            matched.append(info)

    if not matched:
        print(f"[INFO] 没有匹配 '{keyword}' 的记录")
        return

    print(f"\n[INFO] 找到 {len(matched)} 个匹配记录:\n")
    for info in matched:
        print(f"  MD文件: {info.get('md_path', '')}")
        print(f"  原始路径: {info.get('source_path', '')}")
        print(f"  类型: {info.get('file_type', 'unknown')}")
        print(f"  MD5: {info.get('file_hash_md5', '')}")
        print(f"  大小: {info.get('file_size', 0)} bytes")
        print()


# ============================================================
# 主入口
# ============================================================
def main():
    parser = argparse.ArgumentParser(description="Office 文件转换工具 (PPTX/PDF/Excel -> Markdown)")
    subparsers = parser.add_subparsers(dest="command", help="子命令")

    p_convert = subparsers.add_parser("convert", help="转换文件为 Markdown")
    p_convert.add_argument("--input", "-i", nargs="+", required=True, help="源目录列表")
    p_convert.add_argument("--output", "-o", required=True, help="输出目录")
    p_convert.add_argument("--workers", "-w", type=int, default=None, help="并行 worker 数")
    p_convert.add_argument("--force", action="store_true", help="强制重新转换")
    p_convert.add_argument("--reorganize", action="store_true", help="整理模式：已转换文件只移动不重转")

    p_locate = subparsers.add_parser("locate", help="定位原始文件")
    p_locate.add_argument("--input", "-i", nargs="+", help="源目录列表")
    p_locate.add_argument("--output", "-o", required=True, help="输出目录")
    p_locate.add_argument("--scan", nargs="+", help="额外扫描目录")
    p_locate.add_argument("--keyword", "-k", required=True, help="搜索关键词")

    args = parser.parse_args()

    if args.command == "convert":
        cmd_convert(args)
    elif args.command == "locate":
        cmd_locate(args)
    else:
        parser.print_help()


if __name__ == "__main__":
    main()
