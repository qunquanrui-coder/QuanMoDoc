# -*- coding: utf-8 -*-
"""
QuanMoDoc 评标索引表 / “详见第 XX 页”自动定位、核验与校准引擎（纯本地离线）
直击标书定稿前最耗时的“核对评审标准索引页码”痛点：
1. 关键词清单自动定位 (run_tender_index_locate)：
   - 输入定稿 PDF（支持原生电子 PDF 或 OCR 后的双层 PDF）+ 评审条目/资质关键词清单；
   - 支持「条目名 :: 关键词1|同义词2」及「关键词A+关键词B」同页组合检索；
   - 优先匹配 PDF 目录书签并叠加跨行折行全文检索，支持逻辑页码偏移（跳过封面/目录），
     导出着色防公式注入 Excel 索引表，前端可一键复制「条目 → 页码」。
2. 已有 Word / Excel 评标索引表页码自动核验与一键校准 (run_tender_index_verify)：
   - 读取含「详见第 XX 页 / PXX / 详见第 ___ 页」的 .docx / .xlsx 资格审查或评分响应索引表；
   - 自动识别条目列与页码列，核查每一行所填页码在 PDF 对应物理页是否真的包含该条目证据：
     ✅ 页码准确 / ❌ 页码错位（并给出实际命中页）/ 🔧 待填占位符（并建议页码）/ ⚠️ 全文未检出；
   - 可选「自动校准回填」：仅修改页码单元格数字或占位符（严格保留原表格样式，另存为 *_页码已校准，绝不覆盖原文件）。
"""

from __future__ import annotations

import math
import re
import tempfile
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

import fitz

import bridge
from safe_output import publish_output

try:
    from docx import Document as DocxDocument
    from docx.oxml.ns import qn
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False

try:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.cell.cell import MergedCell
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False
    MergedCell = None

_OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_XML_ILLEGAL_CHAR_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
_XML_SPACE_ATTR = "{http://www.w3.org/XML/1998/namespace}space"

# 识别索引表页码列的表头关键词与单元格模式（显式页码列优先于通用“位置”）
_PAGE_COL_EXPLICIT_HEADER_RE = re.compile(r"(页码|页次|所在页|对应页|详见页|页数|page)", re.IGNORECASE)
_PAGE_COL_FALLBACK_HEADER_RE = re.compile(r"(位置)", re.IGNORECASE)
_PAGE_COL_HEADER_RE = re.compile(r"(页码|页次|所在页|对应页|详见页|页数|page|位置)", re.IGNORECASE)
_PAGE_REF_NUM_RE = re.compile(
    r"(?:详见|见|在)?\s*第?\s*(\d{1,4})\s*(?:[-–—~～－至]\s*(\d{1,4})\s*)?页"
    r"|(?<![A-Za-z0-9])[Pp]\.?\s*(\d{1,4})(?:\s*[-–—~～－]\s*(\d{1,4}))?(?![A-Za-z0-9])"
    r"|^\s*(\d{1,4})(?:\s*[-–—~～－]\s*(\d{1,4}))?\s*$"
)
_PAGE_PLACEHOLDER_RE = re.compile(r"(?:详见|见)?\s*第?\s*([_＿Xx?？\s]{1,12}|待填\S*|待补\S*)\s*页|^\s*(?:待填|待补充|待定|[_＿]{2,}|X{2,})\s*$", re.IGNORECASE)
_PURE_NUM_OR_SCORE_RE = re.compile(r"^(?:\d+(?:\.\d+)*|\d+(?:\.\d+)?分|第?\d+项)$")
_ASCII_HYPHEN_WRAP_RE = re.compile(r"(?<=[A-Za-z0-9])-\s*[\r\n]+\s*(?=[A-Za-z0-9])")


def _parse_bool(val: Any, default: bool = False) -> bool:
    if val is None:
        return default
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return bool(val)
    s = str(val).strip().lower()
    if s in ("1", "true", "yes", "on"):
        return True
    if s in ("0", "false", "no", "off", ""):
        return False
    return default

# 停用词/通用修饰词（用于从自然语言评审条目提取高区分度检索短语）
_STOP_PHRASES = {
    "提供", "附", "详见", "见", "复印件", "扫描件", "加盖公章", "加盖", "公章",
    "有效", "有效的", "相关", "证明材料", "证明", "材料", "文件", "资料", "响应",
    "完全响应", "无偏离", "满足", "符合", "要求", "得分", "每提供", "一份", "及以上",
    "投标人", "供应商", "须提供", "应提供", "需提供", "不少于", "不低于", "详见投标文件",
}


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
    if not (-500 <= n <= 500):
        raise ValueError("页码偏移量必须在 -500 ~ 500 之间")
    return n


def _make_snippet(text: str, start: int, end: int, radius: int = 22) -> str:
    s = max(0, start - radius)
    e = min(len(text), end + radius)
    body = re.sub(r"\s+", " ", text[s:e]).strip()
    return ("…" if s > 0 else "") + body + ("…" if e < len(text) else "")


def _load_pdf_search_index(pdf_path: Path) -> Dict[str, Any]:
    """一次读取 PDF 书签与逐页折行归一化文本视图，供多条目极速检索。"""
    pages: List[Dict[str, str]] = []
    bookmarks: List[Tuple[int, str, str, int]] = []  # (level, title, tight_lower, page_1based)
    total_chars = 0

    with fitz.open(str(pdf_path)) as doc:
        if getattr(doc, "needs_pass", False):
            raise ValueError("PDF 已加密保护，请先使用「PDF 权限解密」解除限制")
        total_pages = len(doc)
        if total_pages == 0:
            raise ValueError("PDF 不包含任何页面")

        try:
            for item in (doc.get_toc(simple=True) or []):
                if len(item) >= 3:
                    lvl, title, p1 = int(item[0]), str(item[1] or "").strip(), int(item[2])
                    if title and 1 <= p1 <= total_pages:
                        t_low = re.sub(r"\s+", "", title).lower()
                        bookmarks.append((lvl, title, t_low, p1))
        except Exception:
            pass

        for idx in range(total_pages):
            if idx % 20 == 0 and bridge.is_cancelled():
                raise InterruptedError("索引检索任务已由用户中止")
            raw = doc[idx].get_text("text") or ""
            stripped = raw.strip()
            total_chars += len(stripped)
            dehyp = _ASCII_HYPHEN_WRAP_RE.sub("", raw)
            tight = re.sub(r"[ \t]*[\r\n]+[ \t]*", "", dehyp)
            no_ws = re.sub(r"\s+", "", dehyp)
            space = re.sub(r"\s+", " ", dehyp)
            pages.append({
                "raw": raw,
                "tight": tight,
                "tight_low": tight.lower(),
                "no_ws": no_ws,
                "no_ws_low": no_ws.lower(),
                "space": space,
                "space_low": space.lower(),
            })

    return {
        "total_pages": total_pages,
        "total_chars": total_chars,
        "bookmarks": bookmarks,
        "pages": pages,
    }


def _match_single_term_on_page(page_data: Dict[str, str], term: str) -> Optional[str]:
    """在单页检查单个词是否命中（兼容 PDF 换行折行、行尾连字符与分散对齐空格），命中返回上下文片段。"""
    t = term.strip()
    if not t:
        return None
    t_tight = re.sub(r"\s+", "", t).lower()
    t_space = re.sub(r"\s+", " ", t).lower()

    idx = page_data["tight_low"].find(t_tight)
    if idx != -1:
        return _make_snippet(page_data["tight"], idx, idx + len(t_tight))
    idx2 = page_data["space_low"].find(t_space)
    if idx2 != -1:
        return _make_snippet(page_data["space"], idx2, idx2 + len(t_space))
    idx3 = page_data["no_ws_low"].find(t_tight)
    if idx3 != -1:
        return _make_snippet(page_data["no_ws"], idx3, idx3 + len(t_tight))
    return None


def _match_expr_on_page(page_data: Dict[str, str], or_groups: Sequence[Sequence[str]]) -> Optional[str]:
    """支持 `A+B | C` 表达：任一 OR 组内全部 AND 词在同一页同时命中即算命中。"""
    for and_terms in or_groups:
        first_snip: Optional[str] = None
        ok = True
        for term in and_terms:
            snip = _match_single_term_on_page(page_data, term)
            if snip is None:
                ok = False
                break
            if first_snip is None:
                first_snip = snip
        if ok and first_snip is not None:
            return first_snip
    return None


def _parse_query_line(line: str) -> Optional[Tuple[str, List[List[str]]]]:
    """
    解析一行查询：
    - `营业执照 :: 营业执照|统一社会信用代码` -> label="营业执照", or_groups=[["营业执照"], ["统一社会信用代码"]]
    - `ISO9001+质量管理体系` -> label="ISO9001+质量管理体系", or_groups=[["ISO9001", "质量管理体系"]]
    """
    ln = line.strip()
    if not ln or ln.startswith("#"):
        return None
    if "::" in ln:
        lbl, expr = ln.split("::", 1)
        label = lbl.strip() or expr.strip()
    elif "：" in ln and any(s in ln for s in ("|", "｜", "+", "＋")):
        lbl, expr = ln.split("：", 1)
        label = lbl.strip() or expr.strip()
    else:
        label = ln
        expr = ln

    or_groups: List[List[str]] = []
    # 仅使用显式 | / ｜ 与 + / ＋ 切分，不误拆 GB/T、B/S、R&D 等专有名词
    for part in re.split(r"[|｜]+", expr):
        and_terms = [t.strip() for t in re.split(r"[+＋]+", part) if t.strip()]
        if and_terms:
            or_groups.append(and_terms)
    if not or_groups:
        return None
    return label, or_groups


def _locate_query_in_index(
    pdf_index: Dict[str, Any],
    or_groups: Sequence[Sequence[str]],
    page_offset: int,
) -> Dict[str, Any]:
    """结合书签优先 + 正文优先于前页目录 + 全文折行检索定位页码，返回物理页码与逻辑页码。"""
    bm_pages: List[int] = []
    bm_titles: List[str] = []
    for _lvl, title, t_low, p1 in pdf_index["bookmarks"]:
        for and_terms in or_groups:
            if all(re.sub(r"\s+", "", t).lower() in t_low for t in and_terms):
                if p1 not in bm_pages:
                    bm_pages.append(p1)
                    bm_titles.append(title)
                break

    text_pages: List[int] = []
    page_snippets: Dict[int, str] = {}
    for p_idx, pdata in enumerate(pdf_index["pages"]):
        snip = _match_expr_on_page(pdata, or_groups)
        if snip is not None:
            p1 = p_idx + 1
            text_pages.append(p1)
            page_snippets[p1] = snip

    # 若设置了封面/目录前页偏移量 (page_offset > 0)，优先选用正文区 (phys > page_offset) 命中，避免落入目录页
    all_pages_sorted = sorted(set(bm_pages) | set(text_pages))
    bm_body = [p for p in bm_pages if page_offset <= 0 or p > page_offset]
    text_body = [p for p in text_pages if page_offset <= 0 or p > page_offset]
    first_snippet = ""
    if bm_body:
        primary_phys = bm_body[0]
        source = "书签+正文" if primary_phys in text_pages else "书签命中"
        first_snippet = page_snippets.get(primary_phys) or f"[书签] {bm_titles[bm_pages.index(primary_phys)]}"
    elif text_body:
        primary_phys = text_body[0]
        source = "正文命中"
        first_snippet = page_snippets.get(primary_phys, "")
    elif bm_pages:
        primary_phys = bm_pages[0]
        source = "书签+正文" if primary_phys in text_pages else "书签命中"
        first_snippet = page_snippets.get(primary_phys) or f"[书签] {bm_titles[0]}"
    elif text_pages:
        primary_phys = text_pages[0]
        source = "正文命中"
        first_snippet = page_snippets.get(primary_phys, "")
    else:
        primary_phys = 0
        source = "未命中"

    def _fmt_logical(phys: int) -> str:
        if phys <= 0:
            return "-"
        logical = phys - page_offset
        return str(logical) if logical >= 1 else f"封面/前页(物理P{phys})"

    return {
        "found": primary_phys > 0,
        "first_phys_page": primary_phys,
        "display_page": _fmt_logical(primary_phys),
        "all_phys_pages": all_pages_sorted[:30],
        "all_display_pages": [_fmt_logical(p) for p in all_pages_sorted[:20]],
        "bookmark_pages": bm_pages[:10],
        "hit_source": source,
        "snippet": first_snippet,
    }


def _export_index_locate_xlsx(dst_path: Path, pdf_name: str, rows: List[Dict[str, Any]], page_offset: int) -> None:
    if not OPENPYXL_AVAILABLE:
        raise ValueError("缺少 openpyxl 依赖，无法导出 Excel 索引表")

    wb = openpyxl.Workbook()
    try:
        ws = wb.active
        ws.title = "评标索引定位"
        hdr_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
        hdr_font = Font(name="Microsoft YaHei", size=11, bold=True, color="FFFFFF")
        body_font = Font(name="Microsoft YaHei", size=10, color="1E293B")
        ok_fill = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
        ok_font = Font(name="Microsoft YaHei", size=10, bold=True, color="15803D")
        miss_fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
        miss_font = Font(name="Microsoft YaHei", size=10, bold=True, color="B91C1C")
        wrap_top = Alignment(wrap_text=True, vertical="top", horizontal="left")
        center_mid = Alignment(wrap_text=True, vertical="center", horizontal="center")

        headers = [
            "序号", "评审/资质条目", "命中状态",
            "首选页码" if page_offset == 0 else f"逻辑页码(偏移-{page_offset})",
            "物理页码", "全部命中页码", "命中上下文 / 书签",
        ]
        ws.append(headers)
        for c_i in range(1, len(headers) + 1):
            c = ws.cell(1, c_i)
            c.fill = hdr_fill
            c.font = hdr_font
            c.alignment = center_mid

        for idx, it in enumerate(rows, 1):
            all_p = ", ".join(f"P{p}" for p in it["all_phys_pages"]) if it["all_phys_pages"] else "-"
            ws.append([
                idx,
                _clean_excel_text(it["label"]),
                _clean_excel_text(it["hit_source"]),
                _clean_excel_text(it["display_page"]),
                it["first_phys_page"] if it["first_phys_page"] > 0 else "-",
                _clean_excel_text(all_p),
                _clean_excel_text(it["snippet"]),
            ])
            r = ws.max_row
            for c_i in range(1, 8):
                cell = ws.cell(r, c_i)
                _mark_safe_excel_text_cell(cell)
                cell.font = body_font
                cell.alignment = center_mid if c_i in (1, 3, 4, 5) else wrap_top
            st_cell = ws.cell(r, 3)
            if it["found"]:
                st_cell.fill = ok_fill
                st_cell.font = ok_font
            else:
                st_cell.fill = miss_fill
                st_cell.font = miss_font

        ws.freeze_panes = "A2"
        for col, w in (("A", 8), ("B", 30), ("C", 14), ("D", 16), ("E", 12), ("F", 24), ("G", 48)):
            ws.column_dimensions[col].width = w
        wb.save(str(dst_path))
    finally:
        wb.close()


@bridge.expose
def run_tender_index_locate(
    pdf_path: str,
    keywords_text: str,
    page_offset: Any = 0,
    export_excel: bool = True,
) -> Dict[str, Any]:
    """根据定稿 PDF + 关键词清单自动定位每一项评分点/资质的真实页码并可选导出 Excel 索引表。"""
    if not pdf_path or not str(pdf_path).strip():
        return {"status": "error", "msg": "请选择已定稿的 PDF 标书文件"}
    p = Path(str(pdf_path).strip()).resolve()
    if not p.is_file() or p.suffix.lower() != ".pdf":
        return {"status": "error", "msg": "请选择有效的单个 PDF 文件"}

    try:
        offset = _parse_int_offset(page_offset)
    except ValueError as ve:
        return {"status": "error", "msg": str(ve)}

    queries: List[Tuple[str, List[List[str]]]] = []
    for raw_line in str(keywords_text or "").replace("\r\n", "\n").split("\n"):
        parsed = _parse_query_line(raw_line)
        if parsed is not None:
            queries.append(parsed)
    if not queries:
        return {"status": "error", "msg": "请输入至少 1 行评审条目或资质关键词（每行一条，同义词用 | 分隔）"}

    bridge.update_terminal(f"▶ 正在解析定稿 PDF 索引：{p.name}（共 {len(queries)} 条检索项）")
    bridge.update_progress(15, 100, f"读取 PDF 文本与书签：{p.name}")
    try:
        pdf_index = _load_pdf_search_index(p)
    except InterruptedError as ie:
        return {"status": "cancelled", "msg": str(ie)}
    except Exception as exc:
        return {"status": "error", "msg": str(exc)}

    scan_warning = ""
    if pdf_index["total_chars"] < 15 and not pdf_index["bookmarks"]:
        scan_warning = "该 PDF 几乎无文本层，建议先使用「PDF OCR 增强」生成可搜索双层 PDF 后再定位页码"
        bridge.update_terminal(f"  ├─ ⚠️ {scan_warning}")

    results: List[Dict[str, Any]] = []
    found_cnt = 0
    for idx, (label, or_groups) in enumerate(queries, 1):
        if bridge.is_cancelled():
            return {"status": "cancelled", "msg": "索引定位已由用户中止"}
        loc_info = _locate_query_in_index(pdf_index, or_groups, offset)
        if loc_info["found"]:
            found_cnt += 1
        results.append({"label": label, **loc_info})
        bridge.update_progress(15 + int(75 * idx / len(queries)), 100, f"定位条目 {idx}/{len(queries)}")

    out_path_str = ""
    if bool(export_excel) and OPENPYXL_AVAILABLE:
        try:
            desired = p.parent / f"{p.stem}_评标索引表.xlsx"
            with tempfile.TemporaryDirectory(prefix=".tidx_", dir=str(p.parent), ignore_cleanup_errors=True) as td:
                tmp_xl = Path(td) / "index.xlsx"
                _export_index_locate_xlsx(tmp_xl, p.name, results, offset)
                published = publish_output(tmp_xl, desired)
                out_path_str = str(published)
                bridge.update_terminal(f"[√] 已导出评标索引表：{published.name}")
        except Exception as rep_err:
            bridge.update_terminal(f"[!] 导出索引 Excel 失败：{rep_err}")

    miss_cnt = len(results) - found_cnt
    msg = f"索引定位完成（共 {len(results)} 条）：命中 {found_cnt} 条 · 未命中 {miss_cnt} 条"
    if scan_warning:
        msg += "（提示：PDF 几乎无文本层）"
    bridge.update_progress(100, 100, "定位完成")

    return {
        "status": "success",
        "msg": msg,
        "data": {
            "output_path": out_path_str,
            "pdf_pages": pdf_index["total_pages"],
            "bookmark_count": len(pdf_index["bookmarks"]),
            "found_count": found_cnt,
            "missing_count": miss_cnt,
            "scan_warning": scan_warning,
            "rows": results,
        },
    }


# ==============================================================================
# 模式二：已有 Word / Excel 评标索引表页码自动核验与一键校准回填
# ==============================================================================

def _extract_docx_cell_text(tc) -> str:
    p_tag = qn("w:p")
    t_tag = qn("w:t")
    r_tag = qn("w:r")
    instr_tag = qn("w:instrText")
    del_tags = {qn("w:del"), qn("w:moveFrom")}
    parts: List[str] = []

    def _walk(node):
        for ch in list(node):
            if ch.tag in del_tags:
                continue
            if ch.tag == r_tag:
                if ch.find(instr_tag) is not None:
                    continue
                for t in ch.findall(t_tag):
                    if t.text:
                        parts.append(t.text)
            else:
                _walk(ch)

    for p in tc.findall(p_tag):
        _walk(p)
        parts.append(" ")
    return re.sub(r"\s+", " ", "".join(parts)).strip()


def _extract_candidate_keywords_from_row(texts: Sequence[str]) -> List[List[str]]:
    """逐列解析索引表行描述，提取按精准度降序排列的独立检索短语组（OR 组），不把无关列粘连成一整串。"""
    cells = [t.strip() for t in texts if t and t.strip()]
    if not cells:
        return []
    or_groups: List[List[str]] = []
    seen: Set[str] = set()

    def _push(term: str):
        s = term.strip(" ：:，,。.;；、()（）【】[]《》\"'“”")
        if len(s) < 2 or _PURE_NUM_OR_SCORE_RE.match(s) or s in _STOP_PHRASES:
            return
        k = s.lower()
        if k not in seen:
            seen.add(k)
            or_groups.append([s])

    # 1) 优先提取书名号/引号/方括号内专有名词（如《营业执照》）
    for cell in cells:
        for m in re.finditer(r"[《「“【\[]([^》」”】\]]{2,30})[》」”】\]]", cell):
            _push(m.group(1))
    # 2) 提取英文标准/证书型号（兼容紧邻中文，如 ISO9001质量管理体系认证）
    for cell in cells:
        for m in re.finditer(r"(?<![A-Za-z0-9])[A-Za-z][A-Za-z0-9\-/]{2,20}(?![A-Za-z0-9])", cell):
            _push(m.group(0))
    # 3) 逐列按标点拆分并清洗通用动词前缀，保留核心短语（跳过纯序号、分值、通用响应词）
    for cell in cells:
        if _PURE_NUM_OR_SCORE_RE.match(cell) or cell in _STOP_PHRASES:
            continue
        for seg in re.split(r"[\r\n，,。.;；、：:（）()]+", cell):
            seg_clean = seg.strip()
            if not seg_clean or len(seg_clean) < 2 or _PURE_NUM_OR_SCORE_RE.match(seg_clean):
                continue
            for stop in ("投标人须提供", "供应商须提供", "须提供", "应提供", "需提供", "提供有效的", "提供", "详见", "加盖公章的", "加盖公章", "复印件", "扫描件"):
                seg_clean = seg_clean.replace(stop, "")
            seg_clean = seg_clean.strip(" 的和及与")
            if 2 <= len(seg_clean) <= 28:
                _push(seg_clean)
            elif len(seg_clean) > 28:
                _push(seg_clean[:16])

    return or_groups[:8]


def _parse_page_cell(cell_text: str) -> Tuple[str, List[int]]:
    """
    解析页码单元格内容，返回 (kind, page_numbers):
    - ("numbered", [12]) 或 ("numbered", [12, 15])
    - ("placeholder", []) -> 如 详见第___页 / 待填 / 空
    - ("other", [])
    """
    s = (cell_text or "").strip()
    if not s:
        return "placeholder", []
    m = _PAGE_REF_NUM_RE.search(s)
    if m:
        nums: List[int] = []
        for g in (m.group(1), m.group(2), m.group(3), m.group(4), m.group(5), m.group(6)):
            if g and g.isdigit():
                v = int(g)
                if v >= 1:
                    nums.append(v)
        if nums:
            return "numbered", nums
    if _PAGE_PLACEHOLDER_RE.search(s):
        return "placeholder", []
    return "other", []


def _format_corrected_page_cell(orig_text: str, new_display_page: int) -> str:
    """在尽量保留原单元格措辞模板（如「详见第 XX 页」「PXX」「XX」）的前提下替换页码数字或占位符。"""
    s = (orig_text or "").strip()
    if not s:
        return f"详见第 {new_display_page} 页"
    if _PAGE_REF_NUM_RE.search(s):
        # 仅替换首个页码（含区间则替换为精确单页，避免遗留旧尾页误导）
        def _sub_num(m: re.Match) -> str:
            txt = m.group(0)
            if "页" in txt:
                prefix = "详见" if "详见" in txt else ("见" if "见" in txt else "")
                return f"{prefix}第 {new_display_page} 页"
            if re.search(r"[Pp]", txt):
                return f"P{new_display_page}"
            return str(new_display_page)
        return _PAGE_REF_NUM_RE.sub(_sub_num, s, count=1)
    if _PAGE_PLACEHOLDER_RE.search(s):
        if "详见" in s:
            return f"详见第 {new_display_page} 页"
        if "页" in s:
            return f"第 {new_display_page} 页"
        return str(new_display_page)
    return f"详见第 {new_display_page} 页"


def _write_docx_cell_preserve_style(tc, new_text: str) -> None:
    """保留单元格首段首 run 原字体格式，遍历含 hyperlink/ins/sdt 在内的全部可见 <w:t> 安全写入更新后的页码文字。"""
    p_tag = qn("w:p")
    r_tag = qn("w:r")
    t_tag = qn("w:t")
    instr_tag = qn("w:instrText")
    del_tags = {qn("w:del"), qn("w:moveFrom")}
    paras = tc.findall(p_tag)
    if not paras:
        return
    p0 = paras[0]
    visible_t_nodes: List[Any] = []

    def _collect_t(node, depth: int = 0):
        if depth > 14:
            return
        for ch in list(node):
            if ch.tag in del_tags:
                continue
            if ch.tag == r_tag:
                if ch.find(instr_tag) is not None:
                    continue
                for t_el in ch.findall(t_tag):
                    visible_t_nodes.append(t_el)
            else:
                _collect_t(ch, depth + 1)

    _collect_t(p0)
    if visible_t_nodes:
        visible_t_nodes[0].text = new_text
        visible_t_nodes[0].set(_XML_SPACE_ATTR, "preserve")
        for extra_t in visible_t_nodes[1:]:
            extra_t.text = ""
    else:
        from docx.oxml import OxmlElement
        r_el = OxmlElement("w:r")
        t_el = OxmlElement("w:t")
        t_el.set(_XML_SPACE_ATTR, "preserve")
        t_el.text = new_text
        r_el.append(t_el)
        p0.append(r_el)
    # 清除同一单元格后续多余段落中的可见文本（不误删修订删除节点与域代码）
    for extra_p in paras[1:]:
        for t_el in extra_p.iter(t_tag):
            anc = t_el.getparent()
            skip_node = False
            while anc is not None and anc is not extra_p:
                if anc.tag in del_tags or (anc.tag == r_tag and anc.find(instr_tag) is not None):
                    skip_node = True
                    break
                anc = anc.getparent()
            if not skip_node:
                t_el.text = ""


def _detect_page_col_and_header(rows_texts: List[List[str]]) -> Tuple[Optional[int], int]:
    """
    自动识别页码列下标及表头行索引（支持首行为合并标题横幅、第 2 行为表头的表格）：
    两轮扫描表头：显式页码关键词（页码/页次/所在页/page）严格优先于通用「位置」。
    """
    if not rows_texts:
        return None, 0
    max_hdr_scan = min(4, len(rows_texts))
    # 第一轮：优先匹配显式页码表头
    for r_i in range(max_hdr_scan):
        for ci, cell_txt in enumerate(rows_texts[r_i]):
            if _PAGE_COL_EXPLICIT_HEADER_RE.search(cell_txt or ""):
                return ci, r_i
    # 第二轮：回退匹配“位置”表头
    for r_i in range(max_hdr_scan):
        for ci, cell_txt in enumerate(rows_texts[r_i]):
            if _PAGE_COL_FALLBACK_HEADER_RE.search(cell_txt or ""):
                return ci, r_i
    # 第三轮：无表头命中时统计数据行页码模式得分
    col_scores: Dict[int, int] = {}
    for row in rows_texts[1:]:
        for ci, txt in enumerate(row):
            kind, _ = _parse_page_cell(txt)
            if kind == "numbered" and ("页" in txt or re.search(r"(?<![A-Za-z0-9])[Pp]\.?\d", txt)):
                col_scores[ci] = col_scores.get(ci, 0) + 2
            elif kind == "placeholder" and ("页" in txt or "待" in txt or "_" in txt):
                col_scores[ci] = col_scores.get(ci, 0) + 2
    if col_scores:
        best_col, score = max(col_scores.items(), key=lambda kv: kv[1])
        if score >= 2:
            return best_col, 0
    return None, 0


def _detect_page_col_index(rows_texts: List[List[str]]) -> Optional[int]:
    col, _ = _detect_page_col_and_header(rows_texts)
    return col


def _expand_docx_table_logical_grid(tbl_el) -> Tuple[List[List[str]], List[List[Tuple[Any, bool]]]]:
    """
    按 <w:gridSpan> 展开 Word 表格逻辑列，并标记 <w:vMerge/> 延续单元格为不可写 (writable=False)，
    避免合并单元格导致页码列错位覆写相邻评审标准列。
    """
    tr_tag = qn("w:tr")
    tc_tag = qn("w:tc")
    tcpr_tag = qn("w:tcPr")
    gridspan_tag = qn("w:gridSpan")
    vmerge_tag = qn("w:vMerge")
    val_attr = qn("w:val")
    sdt_tag = qn("w:sdt")
    sdt_content_tag = qn("w:sdtContent")

    def _iter_children_tag(container, target_tag: str, depth: int = 0):
        if depth > 8:
            return
        for ch in list(container):
            if ch.tag == target_tag:
                yield ch
            elif ch.tag == sdt_tag:
                sc = ch.find(sdt_content_tag)
                if sc is not None:
                    yield from _iter_children_tag(sc, target_tag, depth + 1)

    grid_txts: List[List[str]] = []
    grid_cells: List[List[Tuple[Any, bool]]] = []
    for tr in _iter_children_tag(tbl_el, tr_tag):
        row_t: List[str] = []
        row_c: List[Tuple[Any, bool]] = []
        for tc in _iter_children_tag(tr, tc_tag):
            span = 1
            is_vmerge_cont = False
            tcpr = tc.find(tcpr_tag)
            if tcpr is not None:
                gs = tcpr.find(gridspan_tag)
                if gs is not None:
                    try:
                        span = max(1, min(64, int(gs.get(val_attr) or 1)))
                    except ValueError:
                        span = 1
                vm = tcpr.find(vmerge_tag)
                if vm is not None:
                    vval = (vm.get(val_attr) or "").strip().lower()
                    if vval != "restart":
                        is_vmerge_cont = True
            txt = "" if is_vmerge_cont else _extract_docx_cell_text(tc)
            for s_i in range(span):
                # 仅首列跨度且非 vMerge 延续、且非整行大合并标题横幅时标记可写
                row_t.append(txt if s_i == 0 else "")
                row_c.append((tc, (s_i == 0 and not is_vmerge_cont)))
        grid_txts.append(row_t)
        grid_cells.append(row_c)
    return grid_txts, grid_cells


def _export_verify_report_xlsx(dst_path: Path, verify_rows: List[Dict[str, Any]]) -> None:
    if not OPENPYXL_AVAILABLE:
        raise ValueError("缺少 openpyxl 依赖")

    wb = openpyxl.Workbook()
    try:
        ws = wb.active
        ws.title = "索引页码核验"
        hdr_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
        hdr_font = Font(name="Microsoft YaHei", size=11, bold=True, color="FFFFFF")
        body_font = Font(name="Microsoft YaHei", size=10, color="1E293B")
        wrap_top = Alignment(wrap_text=True, vertical="top", horizontal="left")
        center_mid = Alignment(wrap_text=True, vertical="center", horizontal="center")

        fills = {
            "准确": (PatternFill("solid", fgColor="DCFCE7"), Font(name="Microsoft YaHei", size=10, bold=True, color="15803D")),
            "错位": (PatternFill("solid", fgColor="FEE2E2"), Font(name="Microsoft YaHei", size=10, bold=True, color="B91C1C")),
            "待回填": (PatternFill("solid", fgColor="FEF3C7"), Font(name="Microsoft YaHei", size=10, bold=True, color="B45309")),
            "未检出": (PatternFill("solid", fgColor="E2E8F0"), Font(name="Microsoft YaHei", size=10, bold=True, color="475569")),
        }

        headers = ["序号", "表格位置", "条目摘要", "原填页码", "核验状态", "PDF 实测页码", "说明 / 命中上下文"]
        ws.append(headers)
        for c_i in range(1, 8):
            c = ws.cell(1, c_i)
            c.fill = hdr_fill
            c.font = hdr_font
            c.alignment = center_mid

        for idx, it in enumerate(verify_rows, 1):
            ws.append([
                idx,
                _clean_excel_text(it["table_loc"]),
                _clean_excel_text(it["item_label"]),
                _clean_excel_text(it["orig_page_cell"]),
                _clean_excel_text(it["status"]),
                _clean_excel_text(it["actual_page"]),
                _clean_excel_text(it["detail"]),
            ])
            r = ws.max_row
            for c_i in range(1, 8):
                cell = ws.cell(r, c_i)
                _mark_safe_excel_text_cell(cell)
                cell.font = body_font
                cell.alignment = center_mid if c_i in (1, 4, 5, 6) else wrap_top
            st = it["status"]
            if st in fills:
                ws.cell(r, 5).fill = fills[st][0]
                ws.cell(r, 5).font = fills[st][1]

        ws.freeze_panes = "A2"
        for col, w in (("A", 8), ("B", 16), ("C", 34), ("D", 16), ("E", 12), ("F", 16), ("G", 48)):
            ws.column_dimensions[col].width = w
        wb.save(str(dst_path))
    finally:
        wb.close()


@bridge.expose
def run_tender_index_verify(
    pdf_path: str,
    table_path: str,
    page_offset: Any = 0,
    auto_fix: bool = False,
    export_excel: bool = True,
) -> Dict[str, Any]:
    """
    核验已有 Word(.docx) / Excel(.xlsx) 评标索引表中的“详见第 XX 页”是否与定稿 PDF 一致，
    可选一键生成校准后的新文档（*_页码已校准，原文件零改动）。
    """
    if not pdf_path or not str(pdf_path).strip():
        return {"status": "error", "msg": "请选择定稿 PDF 标书文件"}
    if not table_path or not str(table_path).strip():
        return {"status": "error", "msg": "请选择包含评标索引表的 Word (.docx) 或 Excel (.xlsx) 文件"}

    p_pdf = Path(str(pdf_path).strip()).resolve()
    p_tbl = Path(str(table_path).strip()).resolve()
    if not p_pdf.is_file() or p_pdf.suffix.lower() != ".pdf":
        return {"status": "error", "msg": "定稿标书必须是有效的 PDF 文件"}
    if not p_tbl.is_file() or p_tbl.suffix.lower() not in (".docx", ".xlsx"):
        return {"status": "error", "msg": "索引表文件仅支持 .docx 或 .xlsx 格式"}

    try:
        offset = _parse_int_offset(page_offset)
    except ValueError as ve:
        return {"status": "error", "msg": str(ve)}

    do_auto_fix = _parse_bool(auto_fix, False)
    do_export_excel = _parse_bool(export_excel, True)

    bridge.update_terminal(f"▶ 正在加载定稿 PDF：{p_pdf.name}")
    bridge.update_progress(10, 100, "提取 PDF 文本与书签...")
    try:
        pdf_index = _load_pdf_search_index(p_pdf)
    except InterruptedError as ie:
        return {"status": "cancelled", "msg": str(ie)}
    except Exception as exc:
        return {"status": "error", "msg": str(exc)}

    total_pages = pdf_index["total_pages"]
    verify_rows: List[Dict[str, Any]] = []
    ok_cnt = mismatch_cnt = fill_cnt = missing_cnt = fixed_cnt = 0
    calibrated_path_str = ""
    report_path_str = ""

    def _verify_one_row(table_loc: str, row_texts: List[str], page_col: int) -> Tuple[Dict[str, Any], Optional[int]]:
        nonlocal ok_cnt, mismatch_cnt, fill_cnt, missing_cnt
        orig_cell = row_texts[page_col] if page_col < len(row_texts) else ""
        other_texts = [t for i, t in enumerate(row_texts) if i != page_col and t and not t.strip().isdigit()]
        item_label = " / ".join(other_texts)[:60] or "(空白条目)"
        or_groups = _extract_candidate_keywords_from_row(other_texts)
        kind, orig_nums = _parse_page_cell(orig_cell)

        if not or_groups:
            return (
                {
                    "table_loc": table_loc,
                    "item_label": item_label,
                    "orig_page_cell": orig_cell or "(空)",
                    "status": "跳过",
                    "actual_page": "-",
                    "detail": "未提取到有效检索关键词",
                },
                None,
            )

        # 先验证原填页码（加上偏移量换算物理页）是否真的命中关键词
        orig_hit = False
        orig_snip = ""
        if kind == "numbered" and orig_nums:
            p_start = orig_nums[0] + offset
            p_end = (orig_nums[1] if len(orig_nums) >= 2 else orig_nums[0]) + offset
            lo = max(1, min(p_start, p_end))
            hi = min(total_pages, max(p_start, p_end))
            for phys in range(lo, hi + 1):
                snip = _match_expr_on_page(pdf_index["pages"][phys - 1], or_groups)
                if snip is not None:
                    orig_hit = True
                    orig_snip = snip
                    break
            # 也检查该页是否命中书签
            if not orig_hit:
                for _lvl, title, t_low, bm_p in pdf_index["bookmarks"]:
                    if lo <= bm_p <= hi and any(all(re.sub(r"\s+", "", t).lower() in t_low for t in g) for g in or_groups):
                        orig_hit = True
                        orig_snip = f"[书签] {title}"
                        break

        if orig_hit:
            ok_cnt += 1
            return (
                {
                    "table_loc": table_loc,
                    "item_label": item_label,
                    "orig_page_cell": orig_cell,
                    "status": "准确",
                    "actual_page": str(orig_nums[0]),
                    "detail": f"原填页码核验通过：{orig_snip}",
                },
                None,
            )

        # 全文/书签重定位
        loc = _locate_query_in_index(pdf_index, or_groups, offset)
        if loc["found"]:
            actual_logical = loc["first_phys_page"] - offset
            actual_disp = str(actual_logical) if actual_logical >= 1 else f"封面/前页(物理P{loc['first_phys_page']})"
            # 若命中位置仍在封面/前页区域 (logical < 1)，绝不把物理页码误写入逻辑页码表
            fix_target: Optional[int] = actual_logical if actual_logical >= 1 else None
            if kind == "numbered":
                mismatch_cnt += 1
                return (
                    {
                        "table_loc": table_loc,
                        "item_label": item_label,
                        "orig_page_cell": orig_cell,
                        "status": "错位",
                        "actual_page": actual_disp,
                        "detail": f"原填页未找到证据，实际位于 {actual_disp}（{loc['hit_source']}：{loc['snippet']}）",
                    },
                    fix_target,
                )
            elif kind == "placeholder":
                fill_cnt += 1
                return (
                    {
                        "table_loc": table_loc,
                        "item_label": item_label,
                        "orig_page_cell": orig_cell or "(待填)",
                        "status": "待回填",
                        "actual_page": actual_disp,
                        "detail": f"已定位到 {actual_disp}（{loc['hit_source']}：{loc['snippet']}）",
                    },
                    fix_target,
                )
            else:
                # 单元格为“不适用/无需提供/见附件”等非页码说明，仅展示参考页码，绝不自动覆写
                return (
                    {
                        "table_loc": table_loc,
                        "item_label": item_label,
                        "orig_page_cell": orig_cell,
                        "status": "跳过",
                        "actual_page": actual_disp,
                        "detail": f"非页码单元格已跳过自动覆写（参考位置：{actual_disp}）",
                    },
                    None,
                )

        if kind == "other":
            return (
                {
                    "table_loc": table_loc,
                    "item_label": item_label,
                    "orig_page_cell": orig_cell,
                    "status": "跳过",
                    "actual_page": "-",
                    "detail": "非页码单元格已跳过",
                },
                None,
            )

        missing_cnt += 1
        return (
            {
                "table_loc": table_loc,
                "item_label": item_label,
                "orig_page_cell": orig_cell or "(空)",
                "status": "未检出",
                "actual_page": "-",
                "detail": "定稿 PDF 中未检索到对应关键词（请核实是否漏放附件或扫描件未 OCR）",
            },
            None,
        )

    try:
        if p_tbl.suffix.lower() == ".docx":
            if not DOCX_AVAILABLE:
                return {"status": "error", "msg": "缺少 python-docx 依赖"}
            if not zipfile.is_zipfile(str(p_tbl)):
                return {"status": "error", "msg": "无效或已加密的 .docx 索引表文件"}
            doc = DocxDocument(str(p_tbl))
            tbl_tag = qn("w:tbl")
            sdt_tag = qn("w:sdt")
            sdt_content_tag = qn("w:sdtContent")
            top_tbls: List[Any] = []

            def _collect_top_tbls(container, depth: int = 0):
                if container is None or depth > 10:
                    return
                for ch in list(container):
                    if ch.tag == tbl_tag:
                        top_tbls.append(ch)
                    elif ch.tag == sdt_tag:
                        sc = ch.find(sdt_content_tag)
                        if sc is not None:
                            _collect_top_tbls(sc, depth + 1)

            _collect_top_tbls(doc.element.body)
            if not top_tbls:
                return {"status": "error", "msg": "该 Word 文档中未检测到表格"}

            matched_tables = 0
            for t_idx, tbl_el in enumerate(top_tbls, 1):
                grid_txts, grid_cells = _expand_docx_table_logical_grid(tbl_el)
                if len(grid_txts) < 2:
                    continue
                page_col, hdr_row = _detect_page_col_and_header(grid_txts)
                if page_col is None:
                    continue
                matched_tables += 1
                for r_idx in range(hdr_row + 1, len(grid_txts)):
                    if bridge.is_cancelled():
                        return {"status": "cancelled", "msg": "核验任务已由用户中止"}
                    row_txts = grid_txts[r_idx]
                    row_cells = grid_cells[r_idx]
                    if page_col >= len(row_txts):
                        continue
                    tc_el, is_writable = row_cells[page_col]
                    if not is_writable:
                        continue
                    # 跳过重复表头行（如跨页手动重复的表头）
                    if _PAGE_COL_EXPLICIT_HEADER_RE.search(row_txts[page_col] or ""):
                        continue
                    rec, fix_val = _verify_one_row(f"表{t_idx}第{r_idx + 1}行", row_txts, page_col)
                    if rec["status"] != "跳过":
                        verify_rows.append(rec)
                    if do_auto_fix and fix_val is not None:
                        new_cell_txt = _format_corrected_page_cell(row_txts[page_col], fix_val)
                        _write_docx_cell_preserve_style(tc_el, new_cell_txt)
                        fixed_cnt += 1

            if matched_tables == 0:
                return {"status": "error", "msg": "未在 Word 表格中识别到页码列（表头需含「页码/页次/所在页/位置」或单元格含「详见第X页」）"}

            if do_auto_fix and fixed_cnt > 0:
                desired_doc = p_tbl.parent / f"{p_tbl.stem}_页码已校准.docx"
                with tempfile.TemporaryDirectory(prefix=".tidx_doc_", dir=str(p_tbl.parent), ignore_cleanup_errors=True) as td:
                    tmp_doc = Path(td) / "fixed.docx"
                    doc.save(str(tmp_doc))
                    pub_doc = publish_output(tmp_doc, desired_doc)
                    calibrated_path_str = str(pub_doc)
                    bridge.update_terminal(f"[√] 已生成页码校准 Word：{pub_doc.name}（自动校准 {fixed_cnt} 行）")

        else:
            if not OPENPYXL_AVAILABLE:
                return {"status": "error", "msg": "缺少 openpyxl 依赖"}
            if not zipfile.is_zipfile(str(p_tbl)):
                return {"status": "error", "msg": "无效或已加密的 .xlsx 索引表文件（加密表格请先解除密码）"}
            wb = None
            wb_vals = None
            try:
                wb = openpyxl.load_workbook(str(p_tbl))
                wb_vals = openpyxl.load_workbook(str(p_tbl), data_only=True)
                matched_sheets = 0
                for s_name in wb.sheetnames:
                    ws = wb[s_name]
                    ws_v = wb_vals[s_name]
                    max_r = min(ws.max_row or 0, 5000)
                    max_c = min(ws.max_column or 0, 50)
                    if max_r < 2 or max_c < 2:
                        continue
                    rows_txts: List[List[str]] = []
                    for r_i in range(1, max_r + 1):
                        row_vals: List[str] = []
                        for c_i in range(1, max_c + 1):
                            raw_v = ws_v.cell(r_i, c_i).value
                            if raw_v is None:
                                orig_v = ws.cell(r_i, c_i).value
                                raw_v = orig_v if not (isinstance(orig_v, str) and orig_v.startswith("=")) else ""
                            row_vals.append(str(raw_v if raw_v is not None else "").strip())
                        rows_txts.append(row_vals)
                    page_col, hdr_row = _detect_page_col_and_header(rows_txts)
                    if page_col is None:
                        continue
                    matched_sheets += 1
                    for r_idx in range(hdr_row + 1, len(rows_txts)):
                        if bridge.is_cancelled():
                            return {"status": "cancelled", "msg": "核验任务已由用户中止"}
                        c_obj = ws.cell(r_idx + 1, page_col + 1)
                        # 跳过合并单元格子格与公式单元格，防止抛出 MergedCell 只读异常或破坏公式
                        if MergedCell is not None and isinstance(c_obj, MergedCell):
                            continue
                        if isinstance(c_obj.value, str) and c_obj.value.startswith("="):
                            continue
                        row_txts = rows_txts[r_idx]
                        if _PAGE_COL_EXPLICIT_HEADER_RE.search(row_txts[page_col] or ""):
                            continue
                        rec, fix_val = _verify_one_row(f"{s_name} 第{r_idx + 1}行", row_txts, page_col)
                        if rec["status"] != "跳过":
                            verify_rows.append(rec)
                        if do_auto_fix and fix_val is not None:
                            new_cell_txt = _format_corrected_page_cell(row_txts[page_col], fix_val)
                            c_obj.value = new_cell_txt
                            _mark_safe_excel_text_cell(c_obj)
                            fixed_cnt += 1

                if matched_sheets == 0:
                    return {"status": "error", "msg": "未在 Excel 表格中识别到页码列（表头需含「页码/页次/所在页/位置」或单元格含「详见第X页」）"}

                if do_auto_fix and fixed_cnt > 0:
                    desired_xl = p_tbl.parent / f"{p_tbl.stem}_页码已校准.xlsx"
                    with tempfile.TemporaryDirectory(prefix=".tidx_xl_", dir=str(p_tbl.parent), ignore_cleanup_errors=True) as td:
                        tmp_xl = Path(td) / "fixed.xlsx"
                        wb.save(str(tmp_xl))
                        pub_xl = publish_output(tmp_xl, desired_xl)
                        calibrated_path_str = str(pub_xl)
                        bridge.update_terminal(f"[√] 已生成页码校准 Excel：{pub_xl.name}（自动校准 {fixed_cnt} 行）")
            finally:
                if wb is not None:
                    wb.close()
                if wb_vals is not None:
                    wb_vals.close()

        if do_export_excel and OPENPYXL_AVAILABLE and verify_rows:
            desired_rep = p_tbl.parent / f"{p_tbl.stem}_页码核验报告.xlsx"
            with tempfile.TemporaryDirectory(prefix=".tidx_rep_", dir=str(p_tbl.parent), ignore_cleanup_errors=True) as td:
                tmp_rep = Path(td) / "verify.xlsx"
                _export_verify_report_xlsx(tmp_rep, verify_rows)
                pub_rep = publish_output(tmp_rep, desired_rep)
                report_path_str = str(pub_rep)
                bridge.update_terminal(f"[√] 已导出页码核验报告：{pub_rep.name}")

    except Exception as exc:
        return {"status": "error", "msg": str(exc)}

    bridge.update_progress(100, 100, "核验完成")
    msg = f"页码核验完成（共 {len(verify_rows)} 行）：准确 {ok_cnt} · 错位 {mismatch_cnt} · 待回填 {fill_cnt} · 未检出 {missing_cnt}"
    if fixed_cnt > 0:
        msg += f" · 已自动校准 {fixed_cnt} 行"

    return {
        "status": "success",
        "msg": msg,
        "data": {
            "output_path": calibrated_path_str or report_path_str,
            "calibrated_path": calibrated_path_str,
            "report_path": report_path_str,
            "ok_count": ok_cnt,
            "mismatch_count": mismatch_cnt,
            "fill_count": fill_cnt,
            "missing_count": missing_cnt,
            "fixed_count": fixed_cnt,
            "rows": verify_rows[:250],
        },
    }
