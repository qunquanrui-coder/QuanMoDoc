# -*- coding: utf-8 -*-
"""
QuanMoDoc PDF 书签（大纲）批量整理、页码偏移与自动生成引擎（纯本地离线）
1. 读取 PDF 书签树为可编辑的缩进文本格式 (read_pdf_bookmarks)；
2. 一键导出着色 Excel 目录索引表（含层级 / 标题 / 起止页码 / 页数，防公式注入）(export_pdf_bookmarks_excel)；
3. 按缩进文本批量重写书签、整体平移页码 (+N / -N)、或从无书签 PDF 智能推断章节标题自动生成多级书签 (run_pdf_bookmark_apply)，
   安全另存为 *_已整理书签.pdf，绝不覆盖原文件。
"""

from __future__ import annotations

import math
import re
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

import fitz

import bridge
from safe_output import publish_output

try:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

_XML_ILLEGAL_CHAR_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")

# 标书常见多级章节正则（用于无书签 PDF 自动生成目录大纲）
_AUTO_H1_RE = re.compile(r"^(?:第[一二三四五六七八九十百零\d]+[章篇部]\s*\S|[一二三四五六七八九十]+、\s*\S)")
_AUTO_H2_RE = re.compile(r"^(?:第[一二三四五六七八九十百零\d]+节\s*\S|[（(][一二三四五六七八九十]+[）)]\s*\S|[1-9]\d?\.[1-9]\d?(?!\.\d)\s+\S)")
_AUTO_H3_RE = re.compile(r"^(?:[1-9]\d?\.[1-9]\d?\.[1-9]\d?(?!\.\d)\s+\S)")
_SENTENCE_END_RE = re.compile(r"[。！？；，!?;,]$")
_DOT_LEADER_RE = re.compile(r"[.…·]{3,}\s*\d+\s*$")
_PIPE_LINE_RE = re.compile(r"^(\d+)\|(.+)\|(-?\d+)$")


def sanitize_pdf_toc_for_set_toc(
    src_doc,
    raw_toc: Sequence[Sequence[Any]],
    total_pages: int,
    page_offset: int = 0,
) -> List[List[Any]]:
    """
    将 get_toc(simple=False) 或 get_toc(simple=True) 规范化为 PyMuPDF set_toc(..., collapse=0) 100% 安全的富书签列表：
    - 将 Microsoft Word / WPS 导出的 LINK_NAMED 书签无损转为显式 LINK_GOTO（防止 PyMuPDF getDestStr 静默置为 kind=0, page=-1）；
    - 规范层级连续性（防止跳级导致 ValueError: bad hierarchy level）；
    - 正确按父级栈传递 collapse 属性，并安全处理 LINK_URI / LINK_GOTOR（避免 tuple.x 崩溃）。
    """
    out: List[List[Any]] = []
    prev_lvl = 0
    parent_stack: List[Tuple[int, bool]] = []

    for entry in (raw_toc or []):
        if len(entry) < 3:
            continue
        raw_lvl = entry[0]
        try:
            lvl_i = 1 if isinstance(raw_lvl, bool) else max(1, int(raw_lvl or 1))
        except (TypeError, ValueError):
            lvl_i = 1
        lvl = 1 if prev_lvl == 0 else max(1, min(prev_lvl + 1, lvl_i))
        prev_lvl = lvl

        while parent_stack and parent_stack[-1][0] >= lvl:
            parent_stack.pop()

        title = _XML_ILLEGAL_CHAR_RE.sub("", str(entry[1] or "")).strip() or "(未命名书签)"
        raw_dest = entry[3] if len(entry) >= 4 and isinstance(entry[3], dict) else {}
        kind = raw_dest.get("kind")

        raw_p = entry[2]
        try:
            p1 = -1 if isinstance(raw_p, bool) else int(raw_p if raw_p is not None else -1)
        except (TypeError, ValueError):
            p1 = -1

        dest: Dict[str, Any] = {}
        page_out = -1

        if kind == fitz.LINK_URI and str(raw_dest.get("uri") or "").strip():
            dest["kind"] = fitz.LINK_URI
            dest["uri"] = str(raw_dest["uri"]).strip()
            page_out = -1
        elif kind == fitz.LINK_GOTOR and str(raw_dest.get("file") or "").strip():
            file_str = str(raw_dest["file"]).strip()
            gp = raw_dest.get("page", -1)
            if isinstance(gp, int) and not isinstance(gp, bool) and gp >= 0:
                # PyMuPDF utils.getDestStr 要求 LINK_GOTOR(page>=0) 必含 zoom 字段且不能传 tuple to
                dest["kind"] = fitz.LINK_GOTOR
                dest["file"] = file_str
                dest["page"] = gp
                z = raw_dest.get("zoom")
                dest["zoom"] = (
                    float(z)
                    if isinstance(z, (int, float)) and not isinstance(z, bool) and math.isfinite(float(z)) and float(z) >= 0.0
                    else 0.0
                )
            else:
                # 无有效页码的外链跳转降级为 LINK_LAUNCH，避免 PyMuPDF getDestStr 缺 page/to 崩溃
                dest["kind"] = fitz.LINK_LAUNCH
                dest["file"] = file_str
            page_out = -1
        elif kind == fitz.LINK_LAUNCH and str(raw_dest.get("file") or "").strip():
            dest["kind"] = fitz.LINK_LAUNCH
            dest["file"] = str(raw_dest["file"]).strip()
            page_out = -1
        else:
            # LINK_GOTO / LINK_NAMED / 简易 3 元组统一转为显式 LINK_GOTO
            if p1 < 1 and kind == fitz.LINK_NAMED and src_doc is not None:
                named = str(raw_dest.get("nameddest") or raw_dest.get("name") or "").strip()
                if named:
                    try:
                        resolved = src_doc.resolve_link(f"#nameddest={named}")
                        if isinstance(resolved, (tuple, list)) and len(resolved) >= 1 and isinstance(resolved[0], int) and resolved[0] >= 0:
                            p1 = int(resolved[0]) + 1
                    except Exception:
                        pass
            if p1 < 1 and isinstance(raw_dest.get("page"), int) and not isinstance(raw_dest.get("page"), bool) and raw_dest["page"] >= 0:
                p1 = int(raw_dest["page"]) + 1

            if p1 >= 1 and total_pages >= 1:
                adj_p = max(1, min(total_pages, p1 + page_offset))
                dest["kind"] = fitz.LINK_GOTO
                dest["page"] = adj_p - 1
                to_val = raw_dest.get("to")
                if isinstance(to_val, fitz.Point):
                    dest["to"] = to_val
                elif isinstance(to_val, (tuple, list)) and len(to_val) >= 2:
                    try:
                        tx, ty = float(to_val[0]), float(to_val[1])
                        if math.isfinite(tx) and math.isfinite(ty):
                            dest["to"] = fitz.Point(tx, ty)
                    except (TypeError, ValueError):
                        pass
                z = raw_dest.get("zoom")
                if isinstance(z, (int, float)) and not isinstance(z, bool) and math.isfinite(float(z)) and float(z) >= 0.0:
                    dest["zoom"] = float(z)
                page_out = adj_p
            else:
                dest["kind"] = fitz.LINK_NONE
                page_out = -1

        if parent_stack and parent_stack[-1][1]:
            dest["collapse"] = True
        for style_key in ("bold", "italic", "color"):
            if style_key in raw_dest and raw_dest[style_key] is not None:
                dest[style_key] = raw_dest[style_key]

        parent_stack.append((lvl, raw_dest.get("collapse") is True))
        out.append([lvl, title, page_out, dest])

    return out


def _clean_excel_text(text: Any) -> str:
    cleaned = _XML_ILLEGAL_CHAR_RE.sub("", str(text or ""))
    if len(cleaned) > 32700:
        cleaned = cleaned[:32680] + "...[已截断]"
    return cleaned


def _mark_safe_excel_text_cell(cell) -> None:
    val = cell.value
    if isinstance(val, str):
        cell.data_type = "s"
        if val and val[0] in ("=", "+", "-", "@", "\t", "\r"):
            try:
                cell.quotePrefix = True
            except Exception:
                pass


def _parse_int_offset(val: Any) -> int:
    if val is None or (isinstance(val, str) and not val.strip()):
        return 0
    if isinstance(val, bool):
        raise ValueError("页码偏移量必须是整数")
    try:
        f = float(val)
        if not math.isfinite(f) or not f.is_integer():
            raise ValueError("非整数")
        n = int(f)
    except (TypeError, ValueError, OverflowError) as exc:
        raise ValueError("页码偏移量格式无效") from exc
    if not (-5000 <= n <= 5000):
        raise ValueError("页码偏移量必须在 -5000 ~ 5000 之间")
    return n


def _toc_to_editable_text(toc: Sequence[Sequence[Any]]) -> str:
    """将 PyMuPDF get_toc(simple=True) 列表序列化为直观的缩进文本：`  二级标题\t5`。"""
    lines: List[str] = []
    for item in toc:
        if len(item) < 3:
            continue
        lvl = max(1, int(item[0] or 1))
        title = re.sub(r"[\r\n\t]+", " ", str(item[1] or "")).strip()
        page = int(item[2] or 1)
        indent = "  " * (lvl - 1)
        lines.append(f"{indent}{title}\t{page}")
    return "\n".join(lines)


def _parse_bookmark_text(text: str, total_pages: int, page_offset: int = 0) -> List[List[Any]]:
    """
    解析用户编辑的缩进书签文本：
    支持以下每行格式：
    - `第一章 总则\t1` 或 `  1.1 项目背景\t5`（每 2 空格或 1 Tab 为一级缩进）
    - `## 1.1 项目背景 5`（Markdown 井号层级 + 末尾页码）
    - `2|1.1 项目背景|5`（竖线分隔：层级|标题|页码）
    自动规范化跳级层级（防止 PyMuPDF set_toc 报 hierarchy error），并将页码钳制在 1..total_pages。
    """
    toc: List[List[Any]] = []
    prev_lvl = 0
    indent_stack: List[int] = []

    for raw_line in str(text or "").replace("\r\n", "\n").split("\n"):
        if not raw_line.strip():
            continue
        # 仅当不含制表符时才将 `//` 视为注释行（避免导出含 `//` 的合法书签往返丢失）
        if raw_line.lstrip().startswith("//") and "\t" not in raw_line:
            continue

        lvl = 1
        title = ""
        page_num = 1
        stripped = raw_line.strip()
        lead_len = len(raw_line) - len(raw_line.lstrip(" \t"))
        lead_width = len(raw_line[:lead_len].replace("\t", "  "))

        # 格式 A: `层级|标题|页码`（仅在不含 Tab 时匹配，支持标题内部含 `|`）
        m_pipe = _PIPE_LINE_RE.fullmatch(stripped) if "\t" not in stripped else None
        if m_pipe:
            lvl = max(1, min(9, int(m_pipe.group(1))))
            title = m_pipe.group(2).strip()
            page_num = int(m_pipe.group(3))
            indent_stack.clear()
        else:
            # 格式 B: 顶格 `# 标题` 或 缩进空格/Tab（使用缩进栈精确保留 2/4 空格及 Tab 的同级与父子关系）
            m_hash = re.match(r"^(#{1,6})\s+(.+)$", stripped) if lead_len == 0 else None
            if m_hash:
                lvl = len(m_hash.group(1))
                body = m_hash.group(2).strip()
                indent_stack.clear()
            else:
                if not indent_stack:
                    indent_stack.append(lead_width)
                    lvl = 1
                else:
                    while len(indent_stack) > 1 and lead_width < indent_stack[-1]:
                        indent_stack.pop()
                    if lead_width > indent_stack[-1]:
                        indent_stack.append(lead_width)
                    lvl = len(indent_stack)
                body = stripped

            # 优先使用 `\t` 作为权威页码分隔符，再回退行尾带标识或合理范围的空格页码（防止截断 ISO 9001 / 2025）
            if "\t" in body:
                left_t, right_t = body.rsplit("\t", 1)
                m_tab_pg = re.fullmatch(r"\s*(?:[Pp]\.?|第)?\s*(-?\d{1,5})\s*页?\s*", right_t)
                if m_tab_pg and left_t.strip():
                    title = left_t.strip()
                    page_num = int(m_tab_pg.group(1))
                else:
                    title = body
                    page_num = 1
            else:
                m_marked = re.search(r"\s+(?:[Pp]\.?|第)\s*(\d{1,5})\s*页?\s*$", body)
                m_bare = re.search(r"\s+(\d{1,5})\s*$", body)
                if m_marked and body[:m_marked.start()].strip():
                    cand_p = int(m_marked.group(1))
                    if 1 <= cand_p <= max(total_pages, 1):
                        title = body[:m_marked.start()].strip()
                        page_num = cand_p
                    else:
                        title = body
                        page_num = 1
                elif m_bare and body[:m_bare.start()].strip():
                    cand_p = int(m_bare.group(1))
                    if 1 <= cand_p <= max(total_pages, 1):
                        title = body[:m_bare.start()].strip()
                        page_num = cand_p
                    else:
                        title = body
                        page_num = 1
                else:
                    title = body
                    page_num = 1

        title = _XML_ILLEGAL_CHAR_RE.sub("", title).strip()
        if not title:
            continue

        # 规范层级连续性（PyMuPDF 要求首个书签为 level 1，后续每次最多递增 1 级）
        if prev_lvl == 0:
            lvl = 1
        else:
            lvl = max(1, min(prev_lvl + 1, lvl))
        prev_lvl = lvl

        adj_page = max(1, min(total_pages, page_num + page_offset))
        toc.append([lvl, title, adj_page])

    return toc


def _auto_detect_pdf_bookmarks(doc) -> List[List[Any]]:
    """从无书签 PDF 的文本行中结合章节编号正则与显著字号自动推断 1~3 级目录书签，自动过滤页眉页脚与目录页。"""
    total_pages = len(doc)
    page_entries_list: List[Tuple[int, float, List[Tuple[str, float, float, float]]]] = []
    margin_text_counts: Dict[str, int] = {}

    for p_idx in range(total_pages):
        if p_idx % 20 == 0 and bridge.is_cancelled():
            raise InterruptedError("书签扫描已由用户中止")
        page = doc[p_idx]
        page_h = max(float(page.rect.height), 1.0)
        try:
            d = page.get_text("dict")
        except Exception:
            continue

        sizes: List[float] = []
        line_entries: List[Tuple[str, float, float, float]] = []
        seen_margin_on_page: set = set()
        for blk in d.get("blocks", []):
            if blk.get("type") != 0:
                continue
            for ln in blk.get("lines", []):
                spans = ln.get("spans", [])
                if not spans:
                    continue
                txt = "".join(str(sp.get("text") or "") for sp in spans).strip()
                if not txt:
                    continue
                max_sz = max(float(sp.get("size") or 0.0) for sp in spans)
                bbox = ln.get("bbox") or (0.0, 0.0, 0.0, 0.0)
                y0, y1 = float(bbox[1]), float(bbox[3])
                if max_sz > 0:
                    sizes.append(max_sz)
                clean_tmp = re.sub(r"\s+", " ", txt).strip()
                line_entries.append((clean_tmp, max_sz, y0, y1))
                if y0 < page_h * 0.09 or y1 > page_h * 0.91:
                    if clean_tmp not in seen_margin_on_page:
                        seen_margin_on_page.add(clean_tmp)
                        margin_text_counts[clean_tmp] = margin_text_counts.get(clean_tmp, 0) + 1

        if not line_entries:
            continue
        sizes.sort()
        median_sz = sizes[len(sizes) // 2] if sizes else 10.5
        dot_leader_cnt = sum(1 for t, _, _, _ in line_entries if _DOT_LEADER_RE.search(t))
        if dot_leader_cnt >= 2:
            continue
        page_entries_list.append((p_idx, median_sz, line_entries))

    # 跨页在页眉/页脚区域重复出现 >= 2 次的文本视为运行页眉/页脚，过滤不误抓
    running_hf_texts = {t for t, cnt in margin_text_counts.items() if cnt >= 2}

    detected: List[List[Any]] = []
    seen_titles: set = set()
    prev_lvl = 0
    for p_idx, median_sz, line_entries in page_entries_list:
        page_h = max(float(doc[p_idx].rect.height), 1.0)
        for clean, max_sz, y0, y1 in line_entries:
            if not (2 <= len(clean) <= 52) or _SENTENCE_END_RE.search(clean) or _DOT_LEADER_RE.search(clean):
                continue
            in_margin = (y0 < page_h * 0.09) or (y1 > page_h * 0.91)
            if in_margin and clean in running_hf_texts:
                continue
            lvl: Optional[int] = None
            if _AUTO_H1_RE.match(clean):
                lvl = 1
            elif _AUTO_H2_RE.match(clean):
                lvl = 2
            elif _AUTO_H3_RE.match(clean):
                lvl = 3
            elif max_sz >= median_sz * 1.38 and len(clean) <= 30 and not clean.isdigit() and not in_margin:
                lvl = 1

            if lvl is None:
                continue
            key = (p_idx + 1, clean)
            if key in seen_titles:
                continue
            seen_titles.add(key)
            eff_lvl = 1 if prev_lvl == 0 else max(1, min(prev_lvl + 1, lvl))
            prev_lvl = eff_lvl
            detected.append([eff_lvl, clean, p_idx + 1])

    return detected


@bridge.expose
def read_pdf_bookmarks(pdf_path: str) -> Dict[str, Any]:
    """只读读取 PDF 当前书签树，返回结构化书签列表及可编辑缩进文本。"""
    if not pdf_path or not str(pdf_path).strip():
        return {"status": "error", "msg": "请选择 PDF 文件"}
    p = Path(str(pdf_path).strip()).resolve()
    if not p.is_file() or p.suffix.lower() != ".pdf":
        return {"status": "error", "msg": "请选择有效的单个 PDF 文件"}

    try:
        with fitz.open(str(p)) as doc:
            if getattr(doc, "needs_pass", False):
                return {"status": "error", "msg": "PDF 已加密保护，请先解密"}
            total_pages = len(doc)
            toc = doc.get_toc(simple=True) or []
            items = [
                {"level": int(it[0]), "title": str(it[1]), "page": int(it[2])}
                for it in toc
                if len(it) >= 3
            ]
            editable = _toc_to_editable_text(toc)
        msg = f"已读取 {len(items)} 条目录书签（共 {total_pages} 页）" if items else f"该 PDF 暂无目录书签（共 {total_pages} 页，可点击「智能识别生成」）"
        return {
            "status": "success",
            "msg": msg,
            "data": {
                "file_name": p.name,
                "total_pages": total_pages,
                "count": len(items),
                "items": items,
                "editable_text": editable,
            },
        }
    except Exception as exc:
        return {"status": "error", "msg": f"读取书签失败: {exc}"}


@bridge.expose
def export_pdf_bookmarks_excel(pdf_path: str) -> Dict[str, Any]:
    """将 PDF 目录书签导出为带起止页码与章节页数统计的着色 Excel 目录索引表。"""
    if not OPENPYXL_AVAILABLE:
        return {"status": "error", "msg": "缺少 openpyxl 依赖"}
    if not pdf_path or not str(pdf_path).strip():
        return {"status": "error", "msg": "请选择 PDF 文件"}
    p = Path(str(pdf_path).strip()).resolve()
    if not p.is_file() or p.suffix.lower() != ".pdf":
        return {"status": "error", "msg": "请选择有效的单个 PDF 文件"}

    try:
        with fitz.open(str(p)) as doc:
            if getattr(doc, "needs_pass", False):
                return {"status": "error", "msg": "PDF 已加密保护，请先解密"}
            total_pages = len(doc)
            toc = [it for it in (doc.get_toc(simple=True) or []) if len(it) >= 3]

        if not toc:
            return {"status": "error", "msg": "该 PDF 不包含任何书签，请先生成或编辑书签后再导出"}

        desired = p.parent / f"{p.stem}_目录书签索引.xlsx"
        with tempfile.TemporaryDirectory(prefix=".pdfbm_xl_", dir=str(p.parent), ignore_cleanup_errors=True) as td:
            tmp_xl = Path(td) / "bookmarks.xlsx"
            wb = openpyxl.Workbook()
            try:
                ws = wb.active
                ws.title = "目录书签索引"
                hdr_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
                hdr_font = Font(name="Microsoft YaHei", size=11, bold=True, color="FFFFFF")
                l1_font = Font(name="Microsoft YaHei", size=10, bold=True, color="0F172A")
                body_font = Font(name="Microsoft YaHei", size=10, color="334155")
                wrap_l = Alignment(wrap_text=True, vertical="center", horizontal="left")
                center_m = Alignment(wrap_text=True, vertical="center", horizontal="center")

                ws.append(["序号", "层级", "书签标题", "起始页", "结束页", "页数"])
                for c_i in range(1, 7):
                    c = ws.cell(1, c_i)
                    c.fill = hdr_fill
                    c.font = hdr_font
                    c.alignment = center_m

                for idx, it in enumerate(toc):
                    lvl = max(1, int(it[0] or 1))
                    title = str(it[1] or "").strip()
                    raw_start = int(it[2] if isinstance(it[2], int) and not isinstance(it[2], bool) else -1)
                    disp_title = ("    " * (lvl - 1)) + title
                    if raw_start < 1:
                        # 非页码书签（如外链 LINK_URI 或空锚点），不虚构页码范围
                        ws.append([idx + 1, f"{lvl}级", _clean_excel_text(disp_title), "-", "-", "-"])
                    else:
                        start_p = max(1, min(total_pages, raw_start))
                        # 查找下一个有效页码的同级或更高级书签计算结束页（跳过无页码的外链项）
                        end_p = total_pages
                        for nxt in toc[idx + 1:]:
                            nxt_lvl = int(nxt[0] or 1)
                            nxt_raw = int(nxt[2] if isinstance(nxt[2], int) and not isinstance(nxt[2], bool) else -1)
                            if nxt_lvl <= lvl and nxt_raw >= 1:
                                nxt_p = max(1, min(total_pages, nxt_raw))
                                end_p = max(start_p, nxt_p - 1 if nxt_p > start_p else start_p)
                                break
                        page_span = max(1, end_p - start_p + 1)
                        ws.append([idx + 1, f"{lvl}级", _clean_excel_text(disp_title), start_p, end_p, page_span])
                    r = ws.max_row
                    for c_i in range(1, 7):
                        cell = ws.cell(r, c_i)
                        _mark_safe_excel_text_cell(cell)
                        cell.font = l1_font if lvl == 1 else body_font
                        cell.alignment = wrap_l if c_i == 3 else center_m

                ws.freeze_panes = "A2"
                for col, w in (("A", 8), ("B", 10), ("C", 48), ("D", 12), ("E", 12), ("F", 10)):
                    ws.column_dimensions[col].width = w
                wb.save(str(tmp_xl))
            finally:
                wb.close()
            published = publish_output(tmp_xl, desired)

        bridge.update_terminal(f"[√] 已导出 PDF 书签索引表：{published.name}（共 {len(toc)} 条）")
        return {
            "status": "success",
            "msg": f"已导出目录书签表：{published.name}（共 {len(toc)} 条）",
            "data": {"output_path": str(published), "count": len(toc)},
        }
    except Exception as exc:
        return {"status": "error", "msg": str(exc)}


@bridge.expose
def run_pdf_bookmark_apply(
    pdf_path: str,
    bookmark_text: str = "",
    page_offset: Any = 0,
    auto_generate: bool = False,
) -> Dict[str, Any]:
    """
    批量写入/校准 PDF 目录书签：
    - auto_generate=True：从 PDF 文本自动识别章节生成多级书签；
    - bookmark_text 非空：按编辑后的缩进文本重写书签（同时应用 page_offset 整体偏移）；
    - bookmark_text 为空且 page_offset != 0：保留原富书签属性（坐标/颜色/粗斜体），仅整体平移页码。
    """
    if not pdf_path or not str(pdf_path).strip():
        return {"status": "error", "msg": "请选择目标 PDF 文件"}
    p = Path(str(pdf_path).strip()).resolve()
    if not p.is_file() or p.suffix.lower() != ".pdf":
        return {"status": "error", "msg": "请选择有效的单个 PDF 文件"}

    try:
        offset = _parse_int_offset(page_offset)
    except ValueError as ve:
        return {"status": "error", "msg": str(ve)}

    text_val = str(bookmark_text or "").strip()
    if not auto_generate and not text_val and offset == 0:
        return {"status": "error", "msg": "请编辑书签内容、设置非零页码偏移，或选择「智能识别生成书签」"}

    try:
        bridge.update_terminal(f"▶ 正在处理 PDF 书签：{p.name}")
        bridge.update_progress(20, 100, f"打开 {p.name}")

        with fitz.open(str(p)) as doc:
            if getattr(doc, "needs_pass", False):
                return {"status": "error", "msg": "PDF 已加密保护，请先解密"}
            total_pages = len(doc)
            if total_pages == 0:
                return {"status": "error", "msg": "PDF 不包含任何页面"}

            if auto_generate:
                bridge.update_progress(45, 100, "自动识别章节标题...")
                new_toc = _auto_detect_pdf_bookmarks(doc)
                if not new_toc:
                    return {
                        "status": "error",
                        "msg": "未自动识别到明显章节标题（若是纯图像扫描件请先执行「PDF OCR 增强」，或手工输入书签文本）",
                    }
                if offset != 0:
                    for row in new_toc:
                        row[2] = max(1, min(total_pages, int(row[2]) + offset))
                doc.set_toc(new_toc, collapse=0)
                final_count = len(new_toc)
                editable_out = _toc_to_editable_text(new_toc)
            elif text_val:
                bridge.update_progress(45, 100, "解析并写入书签树...")
                new_toc = _parse_bookmark_text(bookmark_text, total_pages, page_offset=offset)
                if not new_toc:
                    return {"status": "error", "msg": "未解析到有效书签行，请按「标题<Tab>页码」格式填写"}
                doc.set_toc(new_toc, collapse=0)
                final_count = len(new_toc)
                editable_out = _toc_to_editable_text(new_toc)
            else:
                # 仅整体平移现有富书签页码：规范转换 Word/WPS LINK_NAMED -> LINK_GOTO、保留样式/外链并修正层级
                bridge.update_progress(45, 100, f"整体平移书签页码 ({offset:+d})...")
                rich_toc = doc.get_toc(simple=False) or []
                if not rich_toc:
                    return {"status": "error", "msg": "该 PDF 暂无书签可偏移，请先填写或自动生成书签"}
                shifted = sanitize_pdf_toc_for_set_toc(doc, rich_toc, total_pages, page_offset=offset)
                try:
                    doc.set_toc(shifted, collapse=0)
                except Exception:
                    simple_shifted = [[r[0], r[1], r[2] if r[2] >= 1 else 1] for r in shifted if len(r) >= 3]
                    doc.set_toc(simple_shifted, collapse=0)
                final_count = len(shifted)
                editable_out = _toc_to_editable_text(doc.get_toc(simple=True) or [])

            bridge.update_progress(80, 100, "安全保存 PDF...")
            desired = p.parent / f"{p.stem}_已整理书签.pdf"
            with tempfile.TemporaryDirectory(prefix=".pdfbm_", dir=str(p.parent), ignore_cleanup_errors=True) as td:
                tmp_pdf = Path(td) / desired.name
                try:
                    doc.save(str(tmp_pdf), garbage=3, deflate=True)
                except Exception:
                    doc.save(str(tmp_pdf))
                published = publish_output(tmp_pdf, desired)

        bridge.update_progress(100, 100, "完成")
        bridge.update_terminal(f"[√] 书签整理完成：{published.name}（共 {final_count} 条书签）")
        return {
            "status": "success",
            "msg": f"书签整理完成：{published.name}（共 {final_count} 条书签）",
            "data": {
                "output_path": str(published),
                "count": final_count,
                "editable_text": editable_out,
            },
        }
    except InterruptedError as ie:
        return {"status": "cancelled", "msg": str(ie)}
    except Exception as exc:
        return {"status": "error", "msg": str(exc)}
