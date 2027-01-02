# -*- coding: utf-8 -*-
"""
QuanMoDoc 标书多文档安全批量替换引擎（OOXML 跨 Run 字符级无损替换）
专为“拿历史标书套新项目”场景打造，与「标书防废标体检」形成闭环：
1. 支持单文档或文件夹批量替换（支持多组「旧值 -> 新值」映射规则，单次联合扫描杜绝链式串改）；
2. 解决 Word 底层 XML 把同一个词拆进多个 <w:r><w:t> 导致普通脚本漏换的顽疾，
   精准写回首命中 <w:t> 并保留原有字体、字号、加粗、颜色、图片、书签与超链接；
3. 全域覆盖正文、块级 <w:sdt> 封面控件、表格及嵌套表格（直读 <w:tr>/<w:tc> 免疫孤儿 vMerge）、
   现有页眉/页脚（不懒创建空部件）、文本框（同步更新 mc:Choice 与 mc:Fallback 防止旧词残留）及脚注/尾注；
4. 提供「零写盘只读演练预览 (preview_word_replace)」与「安全防覆盖执行 (run_word_replace)」，
   可选导出防公式注入 Excel 替换明细对照表。
"""

from __future__ import annotations

import re
import tempfile
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

import bridge
from safe_output import new_output_directory, publish_output

try:
    from docx import Document as DocxDocument
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.oxml import parse_xml
    from docx.oxml.ns import qn
    from lxml import etree as lxml_etree
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False
    RT = None
    parse_xml = None
    lxml_etree = None

try:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

_OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_XML_ILLEGAL_CHAR_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
_XML_SPACE_ATTR = "{http://www.w3.org/XML/1998/namespace}space"
_MC_FALLBACK_TAG = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"
_BLANKBAK_RE = re.compile(r"\.blankbak(?:_\d+)?(?: \(\d+\))?$", re.IGNORECASE)
_REPLACED_RE = re.compile(r"_已替换(?: \(\d+\))?$", re.IGNORECASE)
_REPORT_RE = re.compile(r"_(?:体检报告|替换明细)(?: \(\d+\))?$", re.IGNORECASE)


def _natural_key(name: str):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", name)]


def _parse_bool(val: Any, default: bool) -> bool:
    if val is None:
        return default
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return bool(val)
    s = str(val).strip().lower()
    if not s:
        return default
    if s in ("0", "false", "no", "off", "n"):
        return False
    if s in ("1", "true", "yes", "on", "y"):
        return True
    return default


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


def _make_snippet(text: str, start: int, end: int, radius: int = 22) -> str:
    s = max(0, start - radius)
    e = min(len(text), end + radius)
    body = re.sub(r"\s+", " ", text[s:e]).strip()
    return ("…" if s > 0 else "") + body + ("…" if e < len(text) else "")


_REPLACED_DIR_RE = re.compile(r"^已替换(?: \(\d+\))?$")


def _normalize_rules(raw_rules: Any, case_sensitive: bool = False) -> List[Tuple[str, str]]:
    """规范化替换规则列表，支持 [{find, replace}] 或 [(find, replace)] 或 '旧词 => 新词' 文本行。"""
    parsed: List[Tuple[str, str]] = []
    if isinstance(raw_rules, str):
        for line in raw_rules.replace("\r\n", "\n").split("\n"):
            ln = line.strip()
            if not ln or ln.startswith("#"):
                continue
            for sep in ("=>", "->", "→", "\t"):
                if sep in ln:
                    k, v = ln.split(sep, 1)
                    parsed.append((k.strip(), v.strip()))
                    break
    elif isinstance(raw_rules, (list, tuple)):
        for item in raw_rules:
            if isinstance(item, dict):
                f = str(item.get("find") if item.get("find") is not None else item.get("old", ""))
                r = str(item.get("replace") if item.get("replace") is not None else item.get("new", ""))
                parsed.append((f, r))
            elif isinstance(item, (list, tuple)) and len(item) >= 2:
                parsed.append((str(item[0] or ""), str(item[1] or "")))

    cleaned: List[Tuple[str, str]] = []
    seen_find: Dict[str, str] = {}
    for f_raw, r_raw in parsed:
        f = _XML_ILLEGAL_CHAR_RE.sub("", f_raw)
        r = _XML_ILLEGAL_CHAR_RE.sub("", r_raw)
        if not f:
            continue
        if f == r:
            continue
        dedup_key = f if case_sensitive else f.casefold()
        if dedup_key in seen_find and seen_find[dedup_key] != r:
            raise ValueError(f"存在重复冲突的查找词「{f}」，请保留唯一替换目标")
        if dedup_key not in seen_find:
            seen_find[dedup_key] = r
            cleaned.append((f, r))

    if not cleaned:
        raise ValueError("请至少填写 1 组有效的「查找原词 -> 替换为」规则（查找词不能为空且不能与新词完全相同）")
    return cleaned


def _compile_replace_plan(
    rules: List[Tuple[str, str]],
    case_sensitive: bool = False,
) -> Tuple[re.Pattern, Dict[str, Tuple[str, str]], List[Tuple[str, str]]]:
    """
    将多组规则编译为单次联合正则（按查找词长度降序排列防短词抢匹配长词），
    确保单次遍历同步替换，绝不发生 A->B 后又被 B->C 二次误替换。
    """
    ordered = sorted(rules, key=lambda kv: len(kv[0]), reverse=True)
    lookup: Dict[str, Tuple[str, str]] = {}
    for f, r in ordered:
        key = f if case_sensitive else f.casefold()
        if key not in lookup:
            lookup[key] = (f, r)
    flags = 0 if case_sensitive else re.IGNORECASE
    pattern = re.compile("|".join(re.escape(f) for f, _ in ordered), flags)
    return pattern, lookup, ordered


def _resolve_rule_for_match(
    matched_str: str,
    lookup: Dict[str, Tuple[str, str]],
    ordered: List[Tuple[str, str]],
    case_sensitive: bool,
) -> Tuple[str, str]:
    """解析正则命中文本对应的原始规则；兜底处理 Unicode IGNORECASE 折叠差异（如 μ vs µ、s vs ſ）。"""
    key = matched_str if case_sensitive else matched_str.casefold()
    hit = lookup.get(key)
    if hit is not None:
        return hit
    flags = 0 if case_sensitive else re.IGNORECASE
    for f, r in ordered:
        if re.fullmatch(re.escape(f), matched_str, flags):
            return f, r
    return matched_str, matched_str


def _open_docx_safe(path: Path):
    if not DOCX_AVAILABLE:
        raise ValueError("缺少 python-docx 依赖")
    if not zipfile.is_zipfile(str(path)):
        try:
            with open(path, "rb") as f:
                head = f.read(8)
        except OSError as exc:
            raise ValueError(f"无法读取文件 {path.name}: {exc}") from exc
        if head.startswith(_OLE2_MAGIC):
            raise ValueError("该文件已加密或为旧版 .doc 格式，请先另存为未加密 .docx 后重试")
        raise ValueError("无效或已损坏的 .docx 文件")
    try:
        return DocxDocument(str(path))
    except Exception as exc:
        raise ValueError(f"解析 .docx 失败: {exc}") from exc


def _collect_para_text_spans(p_el) -> Tuple[str, List[Tuple[Any, int, int]]]:
    """
    收集单个 <w:p> 中所有可见正文 <w:t> 节点及其字符切片区间 [(t_el, start, end), ...]。
    跳过删除修订 (<w:del>/<w:moveFrom>)、域指令 (<w:instrText>) 与内嵌文本框 (<w:txbxContent>)，
    并在 <w:br>/<w:cr>/<w:tab>/<w:drawing>/<w:pict>/<w:fldChar> 处插入不可匹配哨兵隔断，防止跨结构换行/制表符误替换。
    """
    t_tag = qn("w:t")
    r_tag = qn("w:r")
    instr_tag = qn("w:instrText")
    skip_tags = {qn("w:del"), qn("w:moveFrom"), qn("w:txbxContent"), qn("w:pPr")}
    barrier_tags = {qn("w:br"), qn("w:cr"), qn("w:tab"), qn("w:drawing"), qn("w:pict"), qn("w:fldChar")}
    parts: List[str] = []
    spans: List[Tuple[Any, int, int]] = []
    cursor = 0

    def _walk(node, depth: int = 0):
        nonlocal cursor
        if depth > 16:
            return
        for ch in list(node):
            tag = ch.tag
            if tag in skip_tags:
                continue
            if tag == r_tag:
                if ch.find(instr_tag) is not None:
                    parts.append("\x00")
                    cursor += 1
                    continue
                for sub in list(ch):
                    st = sub.tag
                    if st == t_tag:
                        txt = sub.text or ""
                        if txt:
                            start = cursor
                            cursor += len(txt)
                            parts.append(txt)
                            spans.append((sub, start, cursor))
                    elif st in barrier_tags:
                        parts.append("\x00")
                        cursor += 1
            elif tag in barrier_tags:
                parts.append("\x00")
                cursor += 1
            else:
                _walk(ch, depth + 1)

    _walk(p_el)
    return "".join(parts), spans


def _replace_in_paragraph_el(
    p_el,
    pattern: re.Pattern,
    lookup: Dict[str, Tuple[str, str]],
    ordered: List[Tuple[str, str]],
    case_sensitive: bool,
    dry_run: bool,
) -> List[Dict[str, str]]:
    """
    在单个段落元素上执行跨 <w:r> 无损替换：
    保留首个命中 <w:t> 所在 <w:r> 的原字体/字号/加粗/颜色，清空被跨切片吞并的尾段字符，绝不删除任何 <w:r> 或锚点。
    """
    full_text, spans = _collect_para_text_spans(p_el)
    if not full_text:
        return []

    effective_matches: List[Tuple[re.Match, str, str]] = []
    hit_records: List[Dict[str, str]] = []
    display_full = full_text.replace("\x00", " ")
    for m in pattern.finditer(full_text):
        matched_str = m.group(0)
        orig_rule, repl_val = _resolve_rule_for_match(matched_str, lookup, ordered, case_sensitive)
        if matched_str == repl_val:
            continue
        effective_matches.append((m, orig_rule, repl_val))
        hit_records.append({
            "find": orig_rule,
            "matched": matched_str,
            "replace": repl_val,
            "before": _make_snippet(display_full, m.start(), m.end()),
            "after": _make_snippet(
                display_full[:m.start()] + repl_val + display_full[m.end():],
                m.start(),
                m.start() + len(repl_val),
            ),
        })

    if not effective_matches or dry_run:
        return hit_records

    span_texts = [t_el.text or "" for t_el, _, _ in spans]
    for m, _orig_rule, repl_val in reversed(effective_matches):
        m_start, m_end = m.start(), m.end()
        first_written = False
        for idx, (_t_el, s_start, s_end) in enumerate(spans):
            if s_end <= m_start or s_start >= m_end:
                continue
            local_start = max(0, m_start - s_start)
            local_end = min(s_end - s_start, m_end - s_start)
            cur_txt = span_texts[idx]
            if not first_written:
                span_texts[idx] = cur_txt[:local_start] + repl_val + cur_txt[local_end:]
                first_written = True
            else:
                span_texts[idx] = cur_txt[:local_start] + cur_txt[local_end:]

    for (t_el, _, _), new_txt in zip(spans, span_texts):
        if (t_el.text or "") != new_txt:
            t_el.text = new_txt
            if new_txt and (new_txt[0].isspace() or new_txt[-1].isspace()):
                t_el.set(_XML_SPACE_ATTR, "preserve")

    return hit_records


def _is_inside_mc_fallback(el, stop_root) -> bool:
    cur = el.getparent()
    while cur is not None and cur is not stop_root:
        if cur.tag == _MC_FALLBACK_TAG:
            return True
        cur = cur.getparent()
    return False


def _iter_existing_hf_elements(doc) -> List[Tuple[str, Any]]:
    results: List[Tuple[str, Any]] = []
    if RT is None:
        return results
    seen = set()
    hdr_idx = 0
    ftr_idx = 0
    for rel in doc.part.rels.values():
        if rel.is_external:
            continue
        if rel.reltype == RT.HEADER:
            el = getattr(rel.target_part, "element", None)
            if el is not None and el not in seen:
                seen.add(el)
                hdr_idx += 1
                results.append((f"页眉 #{hdr_idx}", el))
        elif rel.reltype == RT.FOOTER:
            el = getattr(rel.target_part, "element", None)
            if el is not None and el not in seen:
                seen.add(el)
                ftr_idx += 1
                results.append((f"页脚 #{ftr_idx}", el))
    return results


def _process_story_root(
    root,
    scope_prefix: str,
    pattern: re.Pattern,
    lookup: Dict[str, Tuple[str, str]],
    ordered: List[Tuple[str, str]],
    case_sensitive: bool,
    dry_run: bool,
    include_tables: bool,
    include_textboxes: bool,
) -> Tuple[int, List[Dict[str, str]]]:
    """遍历故事根元素内的正文、内容控件、表格与文本框，返回 (可见替换次数, 明细记录)。"""
    if root is None:
        return 0, []

    p_tag = qn("w:p")
    tbl_tag = qn("w:tbl")
    tr_tag = qn("w:tr")
    tc_tag = qn("w:tc")
    sdt_tag = qn("w:sdt")
    sdt_content_tag = qn("w:sdtContent")
    txbx_tag = qn("w:txbxContent")

    total_hits = 0
    details: List[Dict[str, str]] = []
    para_no = 0
    tbl_no = 0

    def _record_hits(loc: str, hits: List[Dict[str, str]], count_visible: bool = True):
        nonlocal total_hits
        if not hits or not count_visible:
            return
        total_hits += len(hits)
        for h in hits:
            if len(details) < 5000:
                details.append({"location": loc, **h})

    def _iter_direct_or_sdt(container, target_tag: str, depth: int = 0):
        if depth > 10:
            return
        for ch in list(container):
            if ch.tag == target_tag:
                yield ch
            elif ch.tag == sdt_tag:
                sc = ch.find(sdt_content_tag)
                if sc is not None:
                    yield from _iter_direct_or_sdt(sc, target_tag, depth + 1)

    def _walk_table(tbl_el, t_label: str, count_visible: bool = True):
        seen_tc: Set[Any] = set()
        for r_i, tr in enumerate(_iter_direct_or_sdt(tbl_el, tr_tag), 1):
            for c_i, tc in enumerate(_iter_direct_or_sdt(tr, tc_tag), 1):
                if tc in seen_tc:
                    continue
                seen_tc.add(tc)
                _walk_container(tc, f"{t_label} R{r_i}C{c_i}", is_cell=True, count_visible=count_visible)

    def _walk_container(container, loc_label: str, is_cell: bool = False, count_visible: bool = True, depth: int = 0):
        nonlocal para_no, tbl_no
        if depth > 14:
            return
        sub_tbl_idx = 0
        for ch in list(container):
            tag = ch.tag
            if tag == p_tag:
                if is_cell:
                    cur_loc = loc_label
                else:
                    para_no += 1
                    cur_loc = f"{scope_prefix}第 {para_no} 段" if scope_prefix else f"正文第 {para_no} 段"
                hits = _replace_in_paragraph_el(ch, pattern, lookup, ordered, case_sensitive, dry_run)
                _record_hits(cur_loc, hits, count_visible=count_visible)
            elif tag == tbl_tag and include_tables:
                if is_cell:
                    sub_tbl_idx += 1
                    _walk_table(ch, f"{loc_label}-表{sub_tbl_idx}", count_visible=count_visible)
                else:
                    tbl_no += 1
                    t_lbl = f"{scope_prefix}表{tbl_no}" if scope_prefix else f"表{tbl_no}"
                    _walk_table(ch, t_lbl, count_visible=count_visible)
            elif tag == sdt_tag:
                sc = ch.find(sdt_content_tag)
                if sc is not None:
                    _walk_container(sc, loc_label, is_cell=is_cell, count_visible=count_visible, depth=depth + 1)

    _walk_container(root, scope_prefix, is_cell=False, count_visible=True)

    # 文本框遍历：去重嵌套文本框段落；mc:Choice 计入统计，mc:Fallback 同步静默替换避免旧版 Word/WPS 残留旧词
    if include_textboxes:
        tb_idx = 0
        visited_tb_paras: Set[Any] = set()
        for txbx in root.iter(txbx_tag):
            in_fb = _is_inside_mc_fallback(txbx, root)
            if not in_fb:
                tb_idx += 1
            tb_loc = f"{scope_prefix}文本框 #{tb_idx}" if scope_prefix else f"文本框 #{tb_idx}"
            for p_el in txbx.findall(f".//{p_tag}"):
                if p_el in visited_tb_paras:
                    continue
                visited_tb_paras.add(p_el)
                p_in_fb = in_fb or _is_inside_mc_fallback(p_el, txbx)
                hits = _replace_in_paragraph_el(p_el, pattern, lookup, ordered, case_sensitive, dry_run)
                _record_hits(tb_loc, hits, count_visible=(not p_in_fb))

    return total_hits, details


def _replace_notes_in_zip(
    src_zip: Path,
    dst_zip: Optional[Path],
    pattern: re.Pattern,
    lookup: Dict[str, Tuple[str, str]],
    ordered: List[Tuple[str, str]],
    case_sensitive: bool,
    dry_run: bool,
) -> Tuple[int, List[Dict[str, str]]]:
    """同步扫描或替换 word/footnotes.xml 与 word/endnotes.xml 内的段落（兼容 mc:Fallback 不重复计数）。"""
    note_hits = 0
    note_details: List[Dict[str, str]] = []
    if parse_xml is None or lxml_etree is None:
        if not dry_run and dst_zip is not None:
            dst_zip.write_bytes(src_zip.read_bytes())
        return 0, []

    p_tag = qn("w:p")
    with zipfile.ZipFile(str(src_zip), "r") as zin:
        note_parts = {
            nm: nm
            for nm in zin.namelist()
            if nm.lower() in ("word/footnotes.xml", "word/endnotes.xml")
        }
        if not note_parts:
            if not dry_run and dst_zip is not None:
                dst_zip.write_bytes(src_zip.read_bytes())
            return 0, []

        rewritten: Dict[str, bytes] = {}
        for nm in note_parts:
            label = "脚注" if "footnote" in nm.lower() else "尾注"
            raw = zin.read(nm)
            try:
                root = parse_xml(raw)
                changed = False
                for p_i, p_el in enumerate(root.iter(p_tag), 1):
                    in_fb = _is_inside_mc_fallback(p_el, root)
                    hits = _replace_in_paragraph_el(p_el, pattern, lookup, ordered, case_sensitive, dry_run)
                    if hits:
                        changed = True
                        if not in_fb:
                            note_hits += len(hits)
                            for h in hits:
                                if len(note_details) < 500:
                                    note_details.append({"location": f"{label} #{p_i}", **h})
                if changed and not dry_run:
                    rewritten[nm] = lxml_etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            except Exception:
                continue

        if not dry_run and dst_zip is not None:
            with zipfile.ZipFile(str(dst_zip), "w", compression=zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    data = rewritten.get(item.filename, zin.read(item.filename))
                    ni = zipfile.ZipInfo(item.filename, date_time=item.date_time)
                    ni.compress_type = zipfile.ZIP_DEFLATED
                    zout.writestr(ni, data)

    return note_hits, note_details


def _process_single_docx(
    src_docx: Path,
    dst_docx: Optional[Path],
    pattern: re.Pattern,
    lookup: Dict[str, Tuple[str, str]],
    ordered: List[Tuple[str, str]],
    opts: Dict[str, Any],
    dry_run: bool,
) -> Dict[str, Any]:
    doc = _open_docx_safe(src_docx)
    case_sensitive = opts["case_sensitive"]
    include_tables = opts["include_tables"]
    include_hf = opts["include_headers_footers"]
    include_tb = opts["include_textboxes"]

    total_hits = 0
    all_details: List[Dict[str, str]] = []

    h_body, d_body = _process_story_root(
        doc.element.body,
        "",
        pattern,
        lookup,
        ordered,
        case_sensitive,
        dry_run,
        include_tables,
        include_tb,
    )
    total_hits += h_body
    all_details.extend(d_body)

    if include_hf:
        for hf_label, hf_el in _iter_existing_hf_elements(doc):
            h_hf, d_hf = _process_story_root(
                hf_el,
                f"{hf_label}-",
                pattern,
                lookup,
                ordered,
                case_sensitive,
                dry_run,
                include_tables,
                include_tb,
            )
            total_hits += h_hf
            all_details.extend(d_hf)

    if dry_run:
        h_notes, d_notes = _replace_notes_in_zip(src_docx, None, pattern, lookup, ordered, case_sensitive, dry_run=True)
        total_hits += h_notes
        all_details.extend(d_notes)
    else:
        assert dst_docx is not None
        with tempfile.TemporaryDirectory(prefix=".wrep_mid_", dir=str(dst_docx.parent), ignore_cleanup_errors=True) as td:
            mid = Path(td) / "mid.docx"
            doc.save(str(mid))
            h_notes, d_notes = _replace_notes_in_zip(mid, dst_docx, pattern, lookup, ordered, case_sensitive, dry_run=False)
            total_hits += h_notes
            all_details.extend(d_notes)

    rule_counts: Dict[str, int] = {}
    for d in all_details:
        f_key = d["find"]
        rule_counts[f_key] = rule_counts.get(f_key, 0) + 1

    return {
        "file": src_docx.name,
        "hits": total_hits,
        "details": all_details,
        "rule_counts": rule_counts,
    }


def _export_replace_report_xlsx(
    dst_path: Path,
    file_summaries: List[Dict[str, Any]],
    details: List[Dict[str, Any]],
) -> None:
    if not OPENPYXL_AVAILABLE:
        raise ValueError("缺少 openpyxl 依赖，无法导出替换明细表")

    wb = openpyxl.Workbook()
    try:
        hdr_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
        hdr_font = Font(name="Microsoft YaHei", size=11, bold=True, color="FFFFFF")
        body_font = Font(name="Microsoft YaHei", size=10, color="1E293B")
        wrap_top = Alignment(wrap_text=True, vertical="top", horizontal="left")
        center_mid = Alignment(wrap_text=True, vertical="center", horizontal="center")
        ok_fill = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
        ok_font = Font(name="Microsoft YaHei", size=10, bold=True, color="15803D")

        ws1 = wb.active
        ws1.title = "替换汇总"
        ws1.append(["文件名", "替换处数", "输出文件", "状态"])
        for c_i in range(1, 5):
            c = ws1.cell(1, c_i)
            c.fill = hdr_fill
            c.font = hdr_font
            c.alignment = center_mid

        for fs in file_summaries:
            ws1.append([
                _clean_excel_text(fs["file"]),
                int(fs["hits"]),
                _clean_excel_text(fs.get("output_name", "")),
                _clean_excel_text(fs.get("status", "已完成")),
            ])
            r = ws1.max_row
            for c_i in range(1, 5):
                cell = ws1.cell(r, c_i)
                _mark_safe_excel_text_cell(cell)
                cell.font = body_font
                cell.alignment = center_mid if c_i in (2, 4) else wrap_top
            if fs["hits"] > 0:
                ws1.cell(r, 4).fill = ok_fill
                ws1.cell(r, 4).font = ok_font

        ws1.freeze_panes = "A2"
        for col, w in (("A", 34), ("B", 12), ("C", 34), ("D", 14)):
            ws1.column_dimensions[col].width = w

        ws2 = wb.create_sheet(title="替换明细")
        ws2.append(["序号", "文件名", "位置", "原词", "替换为", "替换前上下文", "替换后上下文"])
        for c_i in range(1, 8):
            c = ws2.cell(1, c_i)
            c.fill = hdr_fill
            c.font = hdr_font
            c.alignment = center_mid

        for idx, it in enumerate(details, 1):
            ws2.append([
                idx,
                _clean_excel_text(it.get("file", "")),
                _clean_excel_text(it.get("location", "")),
                _clean_excel_text(it.get("find", "")),
                _clean_excel_text(it.get("replace", "")),
                _clean_excel_text(it.get("before", "")),
                _clean_excel_text(it.get("after", "")),
            ])
            r = ws2.max_row
            for c_i in range(1, 8):
                cell = ws2.cell(r, c_i)
                _mark_safe_excel_text_cell(cell)
                cell.font = body_font
                cell.alignment = center_mid if c_i == 1 else wrap_top

        ws2.freeze_panes = "A2"
        for col, w in (("A", 8), ("B", 26), ("C", 20), ("D", 22), ("E", 22), ("F", 40), ("G", 40)):
            ws2.column_dimensions[col].width = w

        wb.save(str(dst_path))
    finally:
        wb.close()


def _normalize_options(options: Optional[Dict[str, Any]]) -> Dict[str, Any]:
    raw = options if isinstance(options, dict) else {}
    return {
        "case_sensitive": _parse_bool(raw.get("case_sensitive"), False),
        "include_tables": _parse_bool(raw.get("include_tables"), True),
        "include_headers_footers": _parse_bool(raw.get("include_headers_footers"), True),
        "include_textboxes": _parse_bool(raw.get("include_textboxes"), True),
        "recursive": _parse_bool(raw.get("recursive"), False),
        "export_report": _parse_bool(raw.get("export_report"), True),
    }


def _collect_docx_targets(target_path: str, recursive: bool) -> Tuple[List[Path], bool, Path]:
    p = Path(str(target_path).strip()).resolve()
    if not p.exists():
        raise FileNotFoundError("指定的 Word 文件或文件夹不存在")
    if p.is_file():
        if p.suffix.lower() != ".docx":
            raise ValueError("标书批量替换仅支持 .docx 文档（旧版 .doc 请先转为 .docx）")
        return [p], False, p.parent
    if p.is_dir():
        it = p.rglob("*.docx") if recursive else p.glob("*.docx")
        files = sorted(
            [
                f for f in it
                if f.is_file()
                and not f.name.startswith("~$")
                and "_流水线产出" not in f.stem
                and not _BLANKBAK_RE.search(f.stem)
                and not _REPLACED_RE.search(f.stem)
                and not _REPORT_RE.search(f.stem)
                and not any(_REPLACED_DIR_RE.match(part) for part in f.relative_to(p).parts[:-1])
            ],
            key=lambda x: _natural_key(str(x.relative_to(p))),
        )
        return files, True, p
    raise ValueError("无效的路径类型")


def _execute_word_replace(
    target_path: str,
    rules: Any,
    options: Optional[Dict[str, Any]],
    dry_run: bool,
) -> Dict[str, Any]:
    if not DOCX_AVAILABLE:
        return {"status": "error", "msg": "缺少 python-docx 依赖"}
    if not target_path or not str(target_path).strip():
        return {"status": "error", "msg": "请选择要替换的 Word (.docx) 文件或文件夹"}

    try:
        opts = _normalize_options(options)
        norm_rules = _normalize_rules(rules, case_sensitive=opts["case_sensitive"])
        targets, is_folder, base_dir = _collect_docx_targets(target_path, opts["recursive"])
    except (ValueError, FileNotFoundError) as ve:
        return {"status": "error", "msg": str(ve)}

    if not targets:
        return {"status": "error", "msg": "未找到可处理的 .docx 文档"}

    pattern, lookup, ordered = _compile_replace_plan(norm_rules, case_sensitive=opts["case_sensitive"])
    mode_lbl = "只读预演" if dry_run else "安全批量替换"
    bridge.update_terminal(f"▶ 启动标书{mode_lbl}（{len(targets)} 份文档 · {len(norm_rules)} 组规则）")

    file_summaries: List[Dict[str, Any]] = []
    all_details: List[Dict[str, Any]] = []
    failed: List[str] = []
    total_hits = 0
    modified_files = 0
    last_published: Optional[Path] = None
    batch_out_dir: Optional[Path] = None

    try:
        if dry_run:
            for idx, item in enumerate(targets, 1):
                if bridge.is_cancelled():
                    return {"status": "cancelled", "msg": f"预演已中止（已完成 {idx - 1}/{len(targets)} 份）"}
                bridge.update_progress(idx - 1, len(targets), f"预演扫描 ({idx}/{len(targets)}): {item.name}")
                try:
                    st = _process_single_docx(item, None, pattern, lookup, ordered, opts, dry_run=True)
                    total_hits += st["hits"]
                    if st["hits"] > 0:
                        modified_files += 1
                    file_summaries.append({
                        "file": item.name,
                        "hits": st["hits"],
                        "output_name": "",
                        "status": f"预计替换 {st['hits']} 处" if st["hits"] > 0 else "无命中",
                    })
                    for d in st["details"]:
                        if len(all_details) < 300:
                            all_details.append({"file": item.name, **d})
                    bridge.update_terminal(f"  ├─ {item.name}：预计替换 {st['hits']} 处")
                except Exception as exc:
                    failed.append(f"{item.name}: {exc}")
                    bridge.update_terminal(f"  └─ [x] 预演失败 ({item.name}): {exc}")
                    if not is_folder:
                        return {"status": "error", "msg": str(exc)}
                bridge.update_progress(idx, len(targets), f"已完成 {idx}/{len(targets)}")

            return {
                "status": "partial" if failed else "success",
                "msg": f"只读预演完成（未改动任何文件）：{modified_files}/{len(targets)} 份文档命中，共 {total_hits} 处待替换",
                "data": {
                    "dry_run": True,
                    "file_count": len(file_summaries),
                    "modified_files": modified_files,
                    "total_hits": total_hits,
                    "file_summaries": file_summaries,
                    "details": all_details[:200],
                    "truncated": total_hits > len(all_details[:200]),
                },
            }

        with tempfile.TemporaryDirectory(prefix=".wrep_", dir=str(base_dir), ignore_cleanup_errors=True) as td:
            tmp_dir = Path(td)
            for idx, item in enumerate(targets, 1):
                if bridge.is_cancelled():
                    return {
                        "status": "cancelled",
                        "msg": f"替换任务已中止（已完成 {idx - 1}/{len(targets)} 份）",
                        "data": {"output_path": str(batch_out_dir or last_published) if (batch_out_dir or last_published) else ""},
                    }
                bridge.update_progress(idx - 1, len(targets), f"批量替换 ({idx}/{len(targets)}): {item.name}")
                bridge.update_terminal(f"[*] 正在替换 ({idx}/{len(targets)}): {item.name}")
                staged = tmp_dir / f"rep_{idx:04d}.docx"
                try:
                    st = _process_single_docx(item, staged, pattern, lookup, ordered, opts, dry_run=False)
                    total_hits += st["hits"]
                    if st["hits"] > 0:
                        if is_folder:
                            if batch_out_dir is None:
                                batch_out_dir = new_output_directory(base_dir / "已替换")
                            rel_sub = item.relative_to(base_dir)
                            desired = batch_out_dir / rel_sub
                            desired.parent.mkdir(parents=True, exist_ok=True)
                        else:
                            desired = item.parent / f"{item.stem}_已替换.docx"
                        published = publish_output(staged, desired)
                        last_published = published
                        modified_files += 1
                        out_name = published.name
                        status_txt = f"已替换 {st['hits']} 处"
                        bridge.update_terminal(f"  └─ [√] {published.name}（替换 {st['hits']} 处）")
                    else:
                        out_name = ""
                        status_txt = "无命中(未生成副本)"
                        bridge.update_terminal(f"  └─ [·] {item.name}：未命中任何查找词，已跳过")
                    file_summaries.append({
                        "file": item.name,
                        "hits": st["hits"],
                        "output_name": out_name,
                        "status": status_txt,
                    })
                    for d in st["details"]:
                        if len(all_details) < 5000:
                            all_details.append({"file": item.name, **d})
                except Exception as exc:
                    failed.append(f"{item.name}: {exc}")
                    bridge.update_terminal(f"  └─ [x] 失败 ({item.name}): {exc}")
                    if not is_folder:
                        return {"status": "error", "msg": str(exc)}
                bridge.update_progress(idx, len(targets), f"已完成 {idx}/{len(targets)}")

        report_path_str = ""
        if opts["export_report"] and OPENPYXL_AVAILABLE and total_hits > 0:
            rep_parent = batch_out_dir if batch_out_dir is not None else base_dir
            rep_name = f"{targets[0].stem}_替换明细.xlsx" if not is_folder else "批量替换明细.xlsx"
            try:
                with tempfile.TemporaryDirectory(prefix=".wrep_xl_", dir=str(rep_parent), ignore_cleanup_errors=True) as td:
                    tmp_xl = Path(td) / "report.xlsx"
                    _export_replace_report_xlsx(tmp_xl, file_summaries, all_details)
                    rep_pub = publish_output(tmp_xl, rep_parent / rep_name)
                    report_path_str = str(rep_pub)
                    bridge.update_terminal(f"[√] 已导出替换明细表：{rep_pub.name}")
            except Exception as rep_err:
                bridge.update_terminal(f"[!] 导出替换明细表失败：{rep_err}")

        if not file_summaries:
            return {"status": "error", "msg": f"全部文档处理失败：{failed[0] if failed else '未知错误'}"}

        out_ref = str(batch_out_dir or last_published) if (batch_out_dir or last_published) else ""
        if total_hits == 0:
            msg = f"扫描完成（{len(file_summaries)} 份文档）：未命中任何查找词，未改动原文件"
        else:
            msg = f"批量替换完成：{modified_files}/{len(file_summaries)} 份文档共替换 {total_hits} 处"
        if failed:
            msg += f"（另有 {len(failed)} 份失败）"

        return {
            "status": "partial" if failed else "success",
            "msg": msg,
            "data": {
                "dry_run": False,
                "output_path": out_ref,
                "report_path": report_path_str,
                "file_count": len(file_summaries),
                "modified_files": modified_files,
                "total_hits": total_hits,
                "file_summaries": file_summaries,
                "details": all_details[:200],
                "truncated": total_hits > len(all_details[:200]),
            },
        }
    except Exception as exc:
        return {"status": "error", "msg": str(exc)}


@bridge.expose
def preview_word_replace(
    target_path: str,
    rules: Any,
    options: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """零写盘只读演练：统计多文档替换命中数与前后对照片段。"""
    return _execute_word_replace(target_path, rules, options, dry_run=True)


@bridge.expose
def run_word_replace(
    target_path: str,
    rules: Any,
    options: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """正式执行标书多文档跨 Run 无损安全批量替换，原文件零改动。"""
    return _execute_word_replace(target_path, rules, options, dry_run=False)
