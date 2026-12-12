"""Word 格式迁移工具 —— 核心逻辑（一比一复刻）

四个功能：
  analyze  分析模板样式，输出 JSON 报告
  blank    按模板生成空白格式文档（可选示例段落 / 清空页眉页脚）
  fill     Markdown 内容套模板样式生成成稿
  extract  提取图片 / 表格 / 公式（表格支持 xlsx / docx / csv）

设计要点：
- 样式复制靠“打开模板再清空正文”，这样 styles.xml、页眉页脚、节设置原样保留；
- 表格和公式导出用“打开原文档 → 只留目标元素 → 另存”，关系（图片、OMML）天然不丢；
- 图注/表注按段落就近匹配，支持子图（主图注-子图注）合并。
"""
from __future__ import annotations

import csv
import io
import json
import os
import re
import shutil
import sys
import zipfile
from datetime import datetime

# 可选的第三方包（openpyxl）装在 pylib 里，必须提前加入搜索路径
_LIB = r"D:\千问\tools\pylib"
if os.path.isdir(_LIB) and _LIB not in sys.path:
    sys.path.insert(0, _LIB)

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.paragraph import Paragraph

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
SAFE = re.compile(r'[\\/:*?"<>|\r\n\t]+')

HEADING_CANDIDATES = {
    1: ["标题 1", "Heading 1", "标题1", "heading 1"],
    2: ["标题 2", "Heading 2", "标题2", "heading 2"],
    3: ["标题 3", "Heading 3", "标题3", "heading 3"],
    4: ["标题 4", "Heading 4", "标题4", "heading 4"],
}
TITLE_CANDIDATES = ["标题", "Title", "title"]
BODY_CANDIDATES = ["正文", "Body Text", "Normal", "body text"]
LIST_CANDIDATES = ["列表段落", "List Paragraph", "列表文本"]

FIGURE_RE = re.compile(r"^图\s*\d+")
TABLE_RE = re.compile(r"^表\s*\d+")
SUB_RE = re.compile(r"^[（(]\s*([a-zA-Z0-9]+)\s*[)）]")


# ---------------------------------------------------------------- 工具
def safe_name(text, fallback="未命名"):
    text = SAFE.sub("_", (text or "").strip()).strip(" ._")[:80]
    return text or fallback


def stamp():
    return datetime.now().strftime("%H%M%S")


def desktop_dir():
    return os.path.join(os.path.expanduser("~"), "Desktop")


def writable_dir(preferred):
    """优先用首选目录，不可写就退回桌面。返回 (目录, 是否退回)。"""
    for cand in (preferred, desktop_dir()):
        try:
            os.makedirs(cand, exist_ok=True)
            probe = os.path.join(cand, f".w_{os.getpid()}")
            with open(probe, "w") as fh:
                fh.write("x")
            os.remove(probe)
            return cand, cand != preferred
        except Exception:  # noqa: BLE001
            continue
    raise PermissionError("首选目录和桌面都不可写")


def pick_style(doc, candidates):
    names = {s.name for s in doc.styles}
    for name in candidates:
        if name in names:
            return name
    return None


def clear_body(doc):
    """保留样式表、页眉页脚、节属性，只清空正文。"""
    body = doc.element.body
    for child in list(body):
        if not child.tag.endswith("}sectPr"):
            body.remove(child)


# ---------------------------------------------------------------- analyze
def analyze(path):
    doc = Document(path)
    styles = []
    for s in doc.styles:
        if s.type is None:
            continue
        font = getattr(s, "font", None)
        pf = getattr(s, "paragraph_format", None)
        styles.append({
            "名称": s.name,
            "类型": {1: "段落", 2: "字符", 3: "表格", 4: "列表"}.get(int(s.type), str(s.type)),
            "字体": getattr(font, "name", None),
            "字号": round(font.size.pt, 1) if getattr(font, "size", None) else None,
            "加粗": getattr(font, "bold", None),
            "斜体": getattr(font, "italic", None),
            "对齐": str(pf.alignment) if pf is not None and pf.alignment is not None else None,
            "首行缩进": round(pf.first_line_indent.pt, 1) if pf is not None and pf.first_line_indent else None,
            "段前": round(pf.space_before.pt, 1) if pf is not None and pf.space_before else None,
            "段后": round(pf.space_after.pt, 1) if pf is not None and pf.space_after else None,
        })

    used, seen = [], set()
    for p in doc.paragraphs:
        name = p.style.name if p.style is not None else None
        if name and name not in seen:
            seen.add(name)
            used.append(name)

    sec = doc.sections[0]
    report = {
        "文件": os.path.basename(path),
        "生成时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "概况": {
            "段落数": len(doc.paragraphs),
            "表格数": len(doc.tables),
            "图片数": len(doc.inline_shapes),
            "节数": len(doc.sections),
            "页面": f"{round(sec.page_width.cm, 1)} × {round(sec.page_height.cm, 1)} cm",
            "页边距(cm)": {
                "上": round(sec.top_margin.cm, 2),
                "下": round(sec.bottom_margin.cm, 2),
                "左": round(sec.left_margin.cm, 2),
                "右": round(sec.right_margin.cm, 2),
            },
            "页眉": "有内容" if any(p.text.strip() for p in sec.header.paragraphs) else "空",
            "页脚": "有内容" if any(p.text.strip() for p in sec.footer.paragraphs) else "空",
        },
        "实际用到的样式": used,
        "样式": styles,
    }
    return report


# ---------------------------------------------------------------- blank
def blank(template, out=None, skeleton=False, clear_hf=False):
    doc = Document(template)
    clear_body(doc)

    if clear_hf:
        for sec in doc.sections:
            for part in (sec.header, sec.footer):
                for p in list(part.paragraphs):
                    p._element.getparent().remove(p._element)

    if skeleton:
        title_style = pick_style(doc, TITLE_CANDIDATES)
        h1 = pick_style(doc, HEADING_CANDIDATES[1])
        h2 = pick_style(doc, HEADING_CANDIDATES[2])
        body = pick_style(doc, BODY_CANDIDATES)

        p = doc.add_paragraph("文档标题（示例）")
        if title_style:
            p.style = doc.styles[title_style]
        else:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in p.runs:
                run.bold, run.font.size = True, Pt(22)
        if h1:
            doc.add_paragraph("一级标题（示例）", style=h1)
        if h2:
            doc.add_paragraph("二级标题（示例）", style=h2)
        if body:
            doc.add_paragraph("这是正文段落示例。直接输入或粘贴内容，格式会跟随模板的“正文”样式。", style=body)

    if out is None:
        folder, fell_back = writable_dir(os.path.dirname(os.path.abspath(template)))
        name = f"{os.path.splitext(os.path.basename(template))[0]}_空白格式.docx"
        out = os.path.join(folder, safe_name(name))
    doc.save(out)
    return out


# ---------------------------------------------------------------- fill
def markdown_blocks(text):
    blocks = []
    for raw in text.splitlines():
        line = raw.rstrip()
        if not line.strip():
            continue
        m = re.match(r"^(#{1,6})\s+(.*)$", line)
        if m:
            blocks.append((f"h{len(m.group(1))}", m.group(2).strip()))
            continue
        if re.match(r"^\s*[-*+]\s+", line):
            blocks.append(("li", re.sub(r"^\s*[-*+]\s+", "", line).strip()))
            continue
        if re.match(r"^\s*\d+[.)]\s+", line):
            blocks.append(("li", re.sub(r"^\s*\d+[.)]\s+", "", line).strip()))
            continue
        blocks.append(("p", line.strip()))
    return blocks


def fill(template, markdown_text, title="", out=None):
    doc = Document(template)
    clear_body(doc)

    if title.strip():
        title_style = pick_style(doc, TITLE_CANDIDATES)
        p = doc.add_paragraph(title.strip())
        if title_style:
            p.style = doc.styles[title_style]
        else:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in p.runs:
                run.bold, run.font.size = True, Pt(22)

    body_style = pick_style(doc, BODY_CANDIDATES)
    list_style = pick_style(doc, LIST_CANDIDATES)
    missing = set()

    for kind, text in markdown_blocks(markdown_text):
        if kind.startswith("h"):
            level = int(kind[1])
            style = pick_style(doc, HEADING_CANDIDATES.get(level, HEADING_CANDIDATES[4]))
            if style:
                doc.add_paragraph(text, style=style)
            else:
                missing.add(f"标题 {level}")
                p = doc.add_paragraph(text)
                for run in p.runs:
                    run.bold = True
        elif kind == "li":
            if list_style:
                doc.add_paragraph(text, style=list_style)
            else:
                missing.add("列表段落")
                p = doc.add_paragraph(text)
                if body_style:
                    p.style = doc.styles[body_style]
        else:
            p = doc.add_paragraph(text)
            if body_style:
                p.style = doc.styles[body_style]

    if out is None:
        folder, _ = writable_dir(os.path.dirname(os.path.abspath(template)))
        out = os.path.join(folder, safe_name(f"{os.path.splitext(os.path.basename(template))[0]}_成稿.docx"))
    doc.save(out)
    return out, sorted(missing)


# ---------------------------------------------------------------- extract
def iter_block_items(doc):
    """按文档顺序产出段落和表格。"""
    from docx.table import Table
    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, doc)
        elif child.tag == qn("w:tbl"):
            yield Table(child, doc)


def list_captions(doc):
    """返回 [(段落索引, 文本)]，用来做就近匹配。"""
    caps = []
    for i, p in enumerate(doc.paragraphs):
        t = p.text.strip()
        if FIGURE_RE.match(t) or TABLE_RE.match(t) or SUB_RE.match(t):
            caps.append((i, t))
    return caps


def caption_for(caps, para_index, pattern):
    """在给定段落附近找匹配 pattern 的图注/表注。"""
    best = None
    best_dist = 99
    for idx, text in caps:
        if not pattern.match(text):
            continue
        dist = abs(idx - para_index)
        if dist < best_dist:
            best, best_dist = text, dist
    return best or ""


def group_caption(caps, sub_text):
    """子图找主图注：取子图注之前最近的一个图注。"""
    sub_idx = next((i for i, t in caps if t == sub_text), None)
    if sub_idx is None:
        return ""
    candidates = [(i, t) for i, t in caps if FIGURE_RE.match(t) and i < sub_idx]
    return candidates[-1][1] if candidates else ""


def isolate_and_save(src, keep_element, dst):
    """打开原文档，只保留指定元素，另存——关系（图片/公式）不丢。"""
    d = Document(src)
    body = d.element.body
    for child in list(body):
        if child.tag.endswith("}sectPr") or child is keep_element:
            continue
        body.remove(child)
    d.save(dst)


def export_table_xlsx(table, path):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "表格"
    for r, row in enumerate(table.rows, 1):
        for c, cell in enumerate(row.cells, 1):
            ws.cell(row=r, column=c, value=cell.text)
    # 合并单元格
    for r, row in enumerate(table.rows, 1):
        for c, cell in enumerate(row.cells, 1):
            span = cell._tc.tcPr.grid_span if cell._tc.tcPr is not None else None
            if span and span > 1:
                ws.merge_cells(f"{get_column_letter(c)}{r}:{get_column_letter(c + span - 1)}{r}")
    for col in range(1, len(table.columns) + 1):
        ws.column_dimensions[get_column_letter(col)].width = 18
    wb.save(path)


def export_table_csv(table, path):
    with open(path, "w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.writer(fh)
        for row in table.rows:
            writer.writerow([c.text.replace("\n", " ").strip() for c in row.cells])


def extract(docx_path, out_dir=None, table_format="xlsx", vision=None, describe_uncaptioned=True):
    """返回 (zip路径, 清单, 警告)。vision 为可调用的 describe(path)->str，可为 None。"""
    doc = Document(docx_path)
    folder, fell_back = writable_dir(out_dir or os.path.join(os.path.dirname(os.path.abspath(docx_path)), "提取素材"))
    warnings = []
    manifest = []

    dirs = {k: os.path.join(folder, k) for k in ("图片", "表格", "公式")}
    for d in dirs.values():
        os.makedirs(d, exist_ok=True)

    caps = list_captions(doc)

    # --- 图片 ---
    para_index = {}
    for i, p in enumerate(doc.paragraphs):
        for el in p._element.iter():
            para_index[id(el)] = i

    for n, shape in enumerate(doc.inline_shapes, 1):
        try:
            blip = None
            for el in shape._inline.iter():
                if el.tag.endswith("}blip"):
                    blip = el
                    break
            rid = blip.get(f"{{{R_NS}}}embed") if blip is not None else None
            part = doc.part.related_parts[rid]
            ext = os.path.splitext(str(part.partname))[1] or ".png"

            holder = para_index.get(id(shape._inline), -1)
            caption = caption_for(caps, holder, FIGURE_RE) if holder >= 0 else ""
            sub = caption_for(caps, holder, SUB_RE) if holder >= 0 else ""

            if sub:
                main = group_caption(caps, sub)
                label = f"{main}-{sub}" if main else sub
            elif caption:
                label = caption
            else:
                label = f"图{n}"

            name = safe_name(label, f"图{n}") + ext
            path = os.path.join(dirs["图片"], name)
            with open(path, "wb") as fh:
                fh.write(part.blob)

            source = label
            if vision is not None and describe_uncaptioned and not caption and not sub:
                try:
                    desc = vision(path)
                    if desc:
                        new_name = safe_name(f"图{n} {desc}", f"图{n}") + ext
                        new_path = os.path.join(dirs["图片"], new_name)
                        os.replace(path, new_path)
                        name, path = new_name, new_path
                        source = f"模型生成：{desc}"
                except Exception as exc:  # noqa: BLE001
                    warnings.append(f"第 {n} 张图片视觉描述失败：{exc}")

            manifest.append([name, "图片", source, "内嵌图片"])
        except Exception as exc:  # noqa: BLE001
            warnings.append(f"第 {n} 张图片提取失败：{exc}")

    # --- 表格 ---
    table_caps = []
    for i, block in enumerate(iter_block_items(doc)):
        if hasattr(block, "rows"):
            table_caps.append((i, block))

    for n, (block_index, table) in enumerate(table_caps, 1):
        try:
            holder_para = block_index
            caption = caption_for(caps, holder_para, TABLE_RE)
            label = caption or f"表{n}"
            base = safe_name(label, f"表{n}")

            if table_format == "xlsx":
                name = base + ".xlsx"
                export_table_xlsx(table, os.path.join(dirs["表格"], name))
            elif table_format == "csv":
                name = base + ".csv"
                export_table_csv(table, os.path.join(dirs["表格"], name))
            else:  # docx：保留原格式、表内图片和公式
                name = base + ".docx"
                dst = os.path.join(dirs["表格"], name)
                d2 = Document(docx_path)
                target = d2.tables[n - 1]._element
                isolate_and_save(docx_path, target, dst)
            manifest.append([name, "表格", label, f"{len(table.rows)} 行 × {len(table.columns)} 列"])
        except Exception as exc:  # noqa: BLE001
            warnings.append(f"第 {n} 个表格导出失败：{exc}")

    # --- 公式 ---
    math_nodes = list(doc.element.body.iter(f"{{{M_NS}}}oMath"))
    for n, node in enumerate(math_nodes, 1):
        try:
            name = f"公式{n}.docx"
            dst = os.path.join(dirs["公式"], name)
            # 找到包含该公式的段落元素，整段保留导出
            parent = node
            while parent is not None and not parent.tag.endswith("}p"):
                parent = parent.getparent()
            if parent is None:
                raise RuntimeError("公式不在段落内")
            isolate_and_save(docx_path, parent, dst)
            manifest.append([name, "公式", f"公式{n}", "OMML，可在 Word 中编辑"])
        except Exception as exc:  # noqa: BLE001
            warnings.append(f"第 {n} 个公式导出失败：{exc}")

    # --- 清单 ---
    with open(os.path.join(folder, "提取清单.csv"), "w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.writer(fh)
        writer.writerow(["文件名", "类型", "来源标注", "备注"])
        writer.writerows(manifest)

    zip_path = os.path.join(os.path.dirname(folder), safe_name(f"{os.path.basename(folder)}_{os.path.splitext(os.path.basename(docx_path))[0]}") + ".zip")
    shutil.make_archive(zip_path[:-4], "zip", folder)

    return {
        "zip": zip_path,
        "folder": folder,
        "manifest": manifest,
        "warnings": warnings,
        "fell_back": fell_back,
    }