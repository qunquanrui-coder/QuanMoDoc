# -*- coding: utf-8 -*-
"""
QuanMoDoc 标书防废标体检与脱敏清理引擎（纯本地离线）
1. 防废标体检 (run_tender_check)：
   - 串标/旧项目黑名单词全量扫描（Word 正文/表格/页眉页脚/文本框/脚注/批注 + PDF 全文，带精准位置与上下文）
   - 本次核心信息必需项核验（检查项目名称、招标编号、甲方名称等是否遗漏）
   - 未填占位符扫描（XXX、____、待补充、待填写、TODO、TBD、202X、【请填写...】等）
   - 未接受修订痕迹、批注、隐藏文字与 PDF 审阅注释检测
   - 文档底层元数据隐私残留检测（Author / LastModifiedBy / Company / Manager / Template / PDF Info / XMP）
   - 低清模糊图片预警（按页面实际显示尺寸计算有效 DPI，自动忽略小装饰图标）
   - PDF 空白页检查 + 导出结构化着色 Excel 体检报告
2. 一键防串标脱敏清理 (run_tender_sanitize)：
   - .docx 纯 OOXML 清理：清空核心属性、app.xml(Company/Manager/Template)、删除 custom.xml，
     接受全部修订痕迹（展开 w:ins/w:moveTo、移除 w:del/w:moveFrom 及 *PrChange），
     移除全部批注锚点与 comments*.xml 部件（不依赖 Word COM，原图/表格/样式零损）
   - .pdf 脱敏清理：清空 /Info 字典与 XMP 元数据，移除审阅批注注释（严格保留 /Link 超链接、/Widget 表单与目录书签）
"""

from __future__ import annotations

from decimal import Decimal, InvalidOperation
import io
import math
import re
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Set, Tuple

import fitz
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

try:
    from PIL import Image
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False

_OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_XML_ILLEGAL_CHAR_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
_BLANKBAK_RE = re.compile(r"\.blankbak(?:_\d+)?(?: \(\d+\))?$", re.IGNORECASE)
_SANITIZED_RE = re.compile(r"_已脱敏(?: \(\d+\))?$", re.IGNORECASE)
_REPORT_RE = re.compile(r"_体检报告(?: \(\d+\))?$", re.IGNORECASE)

# 未完成占位符正则（兼顾精准度，排除尺寸 1200x800 / 200x200mm 与型号 S205X）
_PLACEHOLDER_PATTERNS: Tuple[Tuple[str, re.Pattern], ...] = (
    ("未填 XXX 占位", re.compile(r"(?<![A-Za-z0-9])X{3,}(?![A-Za-z0-9])", re.IGNORECASE)),
    ("未填下划线占位", re.compile(r"_{4,}|＿{3,}")),
    ("待补充/待填写标记", re.compile(r"待补充|待填写|待确认|待完善|待定|此处填写|此处插入|请在此填写|请填写")),
    ("TODO/TBD 标记", re.compile(r"(?<![A-Za-z0-9])(?:TODO|TBD|FIXME)(?![A-Za-z0-9])", re.IGNORECASE)),
    ("未填年份占位", re.compile(r"(?<![A-Za-z0-9])(?:(?:20[1-3][Xx]|20[Xx]{2})年|(?:20[1-3]X|20XX)(?![A-Za-z0-9]))")),
    ("括号提示占位", re.compile(r"[【\[\(（]\s*(?:请填写|填写|此处|如实填写|按实际)[^】\]\)）]{0,24}[】\]\)）]")),
)

# PDF 审阅批注类型（严禁删除 Link 超链接、Widget 表单、Stamp 公章/正副本章、Ink 手写签字）
_PDF_REVIEW_ANNOT_TYPES = {
    "Text",
    "FreeText",
    "Popup",
    "Highlight",
    "Underline",
    "StrikeOut",
    "Squiggly",
    "Caret",
    "Note",
}

_MC_FALLBACK_TAG = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"
_WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_EP_NS = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
_CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

_PR_CHANGE_TAGS = (
    {
        qn("w:rPrChange"),
        qn("w:pPrChange"),
        qn("w:tblPrChange"),
        qn("w:trPrChange"),
        qn("w:tcPrChange"),
        qn("w:sectPrChange"),
        qn("w:tblGridChange"),
        qn("w:numberingChange"),
        qn("w:tblPrExChange"),
    }
    if DOCX_AVAILABLE
    else set()
)

_CELL_REV_TAGS = (
    {
        qn("w:cellIns"),
        qn("w:cellDel"),
        qn("w:cellMerge"),
    }
    if DOCX_AVAILABLE
    else set()
)

_RANGE_REV_TAGS = (
    {
        qn("w:moveFromRangeStart"),
        qn("w:moveFromRangeEnd"),
        qn("w:moveToRangeStart"),
        qn("w:moveToRangeEnd"),
        qn("w:customXmlInsRangeStart"),
        qn("w:customXmlInsRangeEnd"),
        qn("w:customXmlDelRangeStart"),
        qn("w:customXmlDelRangeEnd"),
        qn("w:customXmlMoveFromRangeStart"),
        qn("w:customXmlMoveFromRangeEnd"),
        qn("w:customXmlMoveToRangeStart"),
        qn("w:customXmlMoveToRangeEnd"),
    }
    if DOCX_AVAILABLE
    else set()
)

_COMMENT_ANCHOR_TAGS = (
    {
        qn("w:commentRangeStart"),
        qn("w:commentRangeEnd"),
        qn("w:commentReference"),
    }
    if DOCX_AVAILABLE
    else set()
)


_CN_RMB_DIGITS: Dict[str, int] = {
    "零": 0, "〇": 0,
    "壹": 1, "贰": 2, "貳": 2, "叁": 3, "參": 3, "肆": 4,
    "伍": 5, "陆": 6, "陸": 6, "柒": 7, "捌": 8, "玖": 9,
}
_CN_RMB_SMALL_UNITS: Dict[str, int] = {"拾": 10, "佰": 100, "仟": 1000}
_CN_RMB_BIG_UNITS: Dict[str, int] = {"万": 10000, "萬": 10000, "亿": 100000000, "億": 100000000}

_CN_RMB_CHAR_CLS = r"零〇壹贰貳叁參肆伍陆陸柒捌玖拾佰仟万萬亿億"
_CN_RMB_WRAP_RE = re.compile(
    rf"(?<=[{_CN_RMB_CHAR_CLS}元圆圓角分])[ \t]*[\r\n]+[ \t]*(?=[{_CN_RMB_CHAR_CLS}元圆圓角分整正])"
)

# 匹配正式中文大写金额（排除简体小写数词前导，支持 零伍角/零角伍分/伍角零分 及独立 角/分，避免匹配末尾孤零或“壹号楼/三亿元”）
_CN_RMB_RE = re.compile(
    r"(?<![一二三四五六七八九十百千两零〇壹贰貳叁參肆伍陆陸柒捌玖拾佰仟万萬亿億])"
    r"("
    r"[零〇壹贰貳叁參肆伍陆陸柒捌玖拾佰仟万萬亿億]{1,24}[元圆圓]"
    r"(?:(?:[零〇]?[壹贰貳叁參肆伍陆陸柒捌玖]|[零〇])角(?:[零〇]?[壹贰貳叁參肆伍陆陸柒捌玖]分|[零〇]分)?"
    r"|[零〇]?[壹贰貳叁參肆伍陆陸柒捌玖]分)?[整正]?"
    r"|[零〇壹贰貳叁參肆伍陆陸柒捌玖]角(?:[零〇]?[壹贰貳叁參肆伍陆陸柒捌玖]分|[零〇]分)?[整正]?"
    r"|[壹贰貳叁參肆伍陆陸柒捌玖]分[整正]?"
    r")"
)

# 匹配大写金额附近的小写阿拉伯金额（严谨边界：防千分位/小数回溯截断、防单价 ¥100.00元/套 与 12.50万元/年、防负数与跨词误抓年份）
_ARABIC_AMT_RE = re.compile(
    r"(?:(?:[¥￥]|RMB|人民币|小写)[:：\s¥￥(（]{0,4}((?:[0-9]{1,3}(?:,[0-9]{3})+|[0-9]+))(?:\.(\d{1,4}))?(?!\d|[.,]\d)(?!\s*(?:万元|万|元)\s*/)\s*(?:(万元|万(?!元)|元)(?!\s*/))?(?![年月日%折倍项包套台个次人/]))"
    r"|(?:(?<![0-9A-Za-z._\-,，-])((?:[0-9]{1,3}(?:,[0-9]{3})+|[0-9]+))(?:\.(\d{1,4}))?(?!\d|[.,]\d)\s*(万元|元)(?!\s*/))",
    re.IGNORECASE,
)

# 标书核心参数抽取正则（带明确业务标签；支持 | 表格列分隔、千分位含小数、排除单价 100万元/年 与公历年份）
_PARAM_PATTERNS: Tuple[Tuple[str, re.Pattern], ...] = (
    (
        "投标总价",
        re.compile(
            r"(?:投标总报价|投标总价|总报价|投标报价合计|报价总计|合同总价)"
            r"(?:[^0-9\n]{0,20}?)"
            r"(?:[¥￥]|RMB)?\s*((?:[0-9]{1,3}(?:,[0-9]{3})+|[0-9]+)(?:\.\d{1,4})?)(?!\d|[.,]\d)\s*(万元|万(?!元)|元)(?!\s*/)",
            re.IGNORECASE,
        ),
    ),
    (
        "工期/交货期",
        re.compile(
            r"(?:总工期|计划工期|施工工期|供货期|交货期|交付期|工期)"
            r"(?:\s*[：:为是|]\s*|\s+)"
            r"(?:不超过|不高于|≤|<=)?\s*(\d+(?:\.\d+)?)\s*(个?日历天|个?工作日|天|日|个月|月|年(?!\s*\d{1,2}月))"
        ),
    ),
    (
        "质保期/维保期",
        re.compile(
            r"(?:免费质保期|质量保证期|免费维保期|质保期|维保期|保修期)"
            r"(?:\s*[：:为是|]\s*|\s+)"
            r"(?:不少于|不低于|≥|>=)?\s*(\d+(?:\.\d+)?)\s*(年(?!\s*\d{1,2}月)|个月|月|天|日)"
        ),
    ),
    (
        "投标有效期",
        re.compile(
            r"(?:投标有效期)"
            r"(?:\s*[：:为是|]\s*|\s+)"
            r"(?:不少于|不低于|≥|>=)?\s*(\d+)\s*(个?日历天|个?工作日|天|日|个月|月)"
        ),
    ),
)


def _fmt_dec(d: Decimal) -> str:
    """将 Decimal 格式化为不带科学计数法与冗余尾零的标准十进制字符串。"""
    s = format(d, "f")
    return s.rstrip("0").rstrip(".") if "." in s else s


def _parse_chinese_rmb(raw_text: str) -> Optional[Decimal]:
    """将中文财务大写金额精准解析为 Decimal（单位：元，精确到分），非法语法返回 None。"""
    s = re.sub(r"\s+", "", str(raw_text or ""))
    if s.startswith("人民币"):
        s = s[3:]
    if not s:
        return None
    while s.endswith(("整", "正")):
        s = s[:-1]
    if not s:
        return None

    m_split = re.split(r"[元圆圓]", s, maxsplit=1)
    if len(m_split) == 2:
        int_part, frac_part = m_split[0], m_split[1]
        if not int_part:
            return None
    else:
        if "角" in s or "分" in s:
            int_part, frac_part = "", s
        else:
            return None

    small_ranks = {"仟": 3, "佰": 2, "拾": 1}
    total = Decimal("0")
    if int_part:
        section = Decimal("0")
        num: Optional[int] = None
        seen_any = False
        seen_zero = False
        seen_yi = False
        seen_wan = False
        prev_small_rank = 4
        for ch in int_part:
            if ch in _CN_RMB_DIGITS:
                d = _CN_RMB_DIGITS[ch]
                if d == 0:
                    if num is not None:
                        # 如“壹零伍元”“壹零万元”缺少位权，判非法
                        return None
                    seen_zero = True
                    seen_any = True
                else:
                    if num is not None:
                        return None
                    num = d
                    seen_zero = False
                    seen_any = True
            elif ch in _CN_RMB_SMALL_UNITS:
                unit = Decimal(_CN_RMB_SMALL_UNITS[ch])
                rank = small_ranks[ch]
                if rank >= prev_small_rank:
                    # 同一节内位权必须严格递减（拒绝 贰拾叁仟、壹佰贰佰）
                    return None
                if num is None:
                    # 仅允许整个金额最开头省略“壹”的“拾”（如 拾万元整，拒绝 零拾元）
                    if ch == "拾" and not seen_any:
                        num = 1
                    else:
                        return None
                section += Decimal(num) * unit
                num = None
                seen_zero = False
                prev_small_rank = rank
                seen_any = True
            elif ch in _CN_RMB_BIG_UNITS:
                big = Decimal(_CN_RMB_BIG_UNITS[ch])
                if num is not None:
                    section += Decimal(num)
                    num = None
                if big == Decimal("100000000"):
                    if seen_yi or (section == 0 and total == 0):
                        return None
                    total = (total + section) * big
                    section = Decimal("0")
                    seen_yi = True
                    seen_wan = False
                    prev_small_rank = 4
                else:
                    if seen_wan or section == 0:
                        return None
                    total += section * big
                    section = Decimal("0")
                    seen_wan = True
                    prev_small_rank = 4
                seen_zero = False
                seen_any = True
            else:
                return None
        if not seen_any:
            return None
        if seen_zero and int_part not in ("零", "〇"):
            return None
        if num is not None:
            section += Decimal(num)
        total += section

    if frac_part:
        jiao_seen = False
        fen_seen = False
        pending: Optional[int] = None
        zero_lead = False
        for ch in frac_part:
            if ch in _CN_RMB_DIGITS:
                d = _CN_RMB_DIGITS[ch]
                if d == 0:
                    if pending is not None or zero_lead:
                        return None
                    zero_lead = True
                else:
                    if pending is not None:
                        return None
                    pending = d
                    zero_lead = False
            elif ch == "角":
                if jiao_seen or fen_seen:
                    return None
                if pending is not None:
                    total += Decimal(pending) * Decimal("0.1")
                    pending = None
                elif zero_lead:
                    zero_lead = False
                else:
                    return None
                jiao_seen = True
            elif ch == "分":
                if fen_seen:
                    return None
                if pending is not None:
                    total += Decimal(pending) * Decimal("0.01")
                    pending = None
                elif zero_lead:
                    zero_lead = False
                else:
                    return None
                fen_seen = True
            else:
                return None
        if pending is not None or zero_lead:
            return None

    return total.quantize(Decimal("0.01"))


def _extract_arabic_amounts_in_window(window_text: str) -> List[Tuple[Decimal, str, int]]:
    """从局部文本窗口提取阿拉伯数字金额列表，返回 [(元值 Decimal, 原始串, 匹配位置), ...]。"""
    out: List[Tuple[Decimal, str, int]] = []
    for m in _ARABIC_AMT_RE.finditer(window_text):
        if m.group(1) is not None:
            int_s, dec_s, unit_s = m.group(1), m.group(2), m.group(3) or "元"
        else:
            int_s, dec_s, unit_s = m.group(4), m.group(5), m.group(6) or "元"
        raw_num = int_s.replace(",", "") + (f".{dec_s}" if dec_s else "")
        try:
            val = Decimal(raw_num)
        except InvalidOperation:
            continue
        if unit_s in ("万元", "万"):
            val = val * Decimal("10000")
        val = val.quantize(Decimal("0.01"))
        out.append((val, m.group(0).strip(), m.start()))
    return out


def _normalize_param_value(category: str, num_str: str, unit_raw: str) -> Optional[Tuple[str, str]]:
    """将提取到的关键参数归一化为 (规范键, 展示值)，确保等价表述（如 1年 vs 12个月、90天 vs 90日历天）不误报。"""
    clean_num = num_str.replace(",", "")
    try:
        dec = Decimal(clean_num)
    except InvalidOperation:
        return None
    if dec <= 0:
        return None

    unit = unit_raw.strip()
    if category == "投标总价":
        yuan = dec * Decimal("10000") if unit in ("万元", "万") else dec
        if yuan < Decimal("100"):
            return None
        yuan_q = yuan.quantize(Decimal("0.01"))
        return f"{yuan_q:.2f}元", f"{yuan_q:,.2f} 元"

    if category == "质保期/维保期":
        if unit == "年":
            if dec >= Decimal("100"):
                return None
            months_s = _fmt_dec(dec * Decimal("12"))
            return f"{months_s}个月", f"{_fmt_dec(dec)}年（{months_s}个月）"
        if unit in ("个月", "月"):
            m_s = _fmt_dec(dec)
            return f"{m_s}个月", f"{m_s}个月"
        d_s = _fmt_dec(dec)
        return f"{d_s}天", f"{d_s}天"

    # 工期 / 投标有效期
    if unit.endswith("工作日"):
        d_s = _fmt_dec(dec)
        return f"{d_s}工作日", f"{d_s}个工作日"
    if unit in ("日历天", "个日历天", "天", "日"):
        d_s = _fmt_dec(dec)
        return f"{d_s}日历天", f"{d_s}日历天"
    if unit in ("个月", "月"):
        m_s = _fmt_dec(dec)
        return f"{m_s}个月", f"{m_s}个月"
    if unit == "年":
        if dec >= Decimal("100"):
            return None
        months_s = _fmt_dec(dec * Decimal("12"))
        return f"{months_s}个月", f"{_fmt_dec(dec)}年（{months_s}个月）"
    return f"{_fmt_dec(dec)}{unit}", f"{_fmt_dec(dec)}{unit}"


def _run_amount_and_param_checks(
    file_name: str,
    content_blocks: Sequence[Tuple[str, str]],
    check_amounts: bool,
    check_params: bool,
    add_issue_fn,
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    """
    执行：
    1) 中文大写金额与相邻小写金额的精确换算核验（严格按 0.01 元精度比对，不符即报高危）；
    2) 标书核心参数（投标总价 / 工期 / 质保期 / 投标有效期）全文前后一致性核查。
    """
    amount_pairs: List[Dict[str, Any]] = []
    param_records: List[Dict[str, Any]] = []

    if check_amounts:
        for b_idx, (loc, raw_txt) in enumerate(content_blocks):
            if b_idx % 200 == 0 and bridge.is_cancelled():
                raise InterruptedError("体检任务已由用户中止")
            if not any(ch in raw_txt for ch in ("元", "圆", "圓", "角", "分")):
                continue
            # 折叠跨行折断的大写中文金额，防止 PDF 断行后半截误判为差额
            txt = _CN_RMB_WRAP_RE.sub("", raw_txt)
            for m in _CN_RMB_RE.finditer(txt):
                cn_raw = m.group(1)
                cn_val = _parse_chinese_rmb(cn_raw)
                if cn_val is None:
                    continue
                # 排除仅出现“零元”且周围无财务语境的词
                if cn_val == Decimal("0") and not any(k in txt[max(0, m.start() - 12): m.end() + 12] for k in ("人民币", "大写", "小写", "¥", "￥")):
                    continue

                # 优先在同行内查找相邻小写金额，再回退前后 80 字符邻近窗口（用 \n 隔断已匹配大写串防止“人民币”跨空抓年份）
                line_start = txt.rfind("\n", 0, m.start()) + 1
                line_end = txt.find("\n", m.end())
                if line_end == -1:
                    line_end = len(txt)
                same_line_masked = txt[line_start:m.start()] + "\n" + txt[m.end():line_end]
                cands = _extract_arabic_amounts_in_window(same_line_masked)
                used_offset = m.start() - line_start
                if not cands:
                    w_start = max(0, m.start() - 80)
                    w_end = min(len(txt), m.end() + 80)
                    win_masked = txt[w_start:m.start()] + "\n" + txt[m.end():w_end]
                    cands = _extract_arabic_amounts_in_window(win_masked)
                    used_offset = m.start() - w_start

                if not cands:
                    continue

                exact = [c for c in cands if abs(c[0] - cn_val) == Decimal("0.00")]
                if exact:
                    matched_val, matched_raw, _ = exact[0]
                    amount_pairs.append({
                        "file": file_name,
                        "category": "大小写金额核验",
                        "norm_value": f"{cn_val:,.2f} 元",
                        "raw_text": f"大写：{cn_raw} ｜ 小写：{matched_raw}",
                        "status": "一致",
                        "location": loc,
                        "snippet": _make_snippet(txt, m.start(), m.end()),
                    })
                else:
                    # 选取距离大写金额最近的候选小写金额报高危不一致
                    nearest_val, nearest_raw, _ = min(cands, key=lambda c: abs(c[2] - used_offset))
                    diff = abs(cn_val - nearest_val)
                    amount_pairs.append({
                        "file": file_name,
                        "category": "大小写金额核验",
                        "norm_value": f"大写 {cn_val:,.2f} 元 ≠ 小写 {nearest_val:,.2f} 元",
                        "raw_text": f"大写：{cn_raw} ｜ 小写：{nearest_raw}",
                        "status": "不一致(高危)",
                        "location": loc,
                        "snippet": _make_snippet(txt, m.start(), m.end()),
                    })
                    add_issue_fn(
                        "高危",
                        "大小写金额不一致",
                        loc,
                        f"大写「{cn_raw}」(= {cn_val:,.2f} 元) 与相邻小写「{nearest_raw}」(= {nearest_val:,.2f} 元) 不符，差额 {diff:,.2f} 元",
                        "请立即核对开标一览表/报价表大小写金额，严防因大小写不符导致唱标纠偏或废标",
                    )

    if check_params:
        grouped: Dict[str, Dict[str, List[Dict[str, Any]]]] = {}
        for b_idx, (loc, txt) in enumerate(content_blocks):
            if b_idx % 200 == 0 and bridge.is_cancelled():
                raise InterruptedError("体检任务已由用户中止")
            # 去除块内折行空白方便跨行标签+数值匹配
            compact = re.sub(r"[ \t]*[\r\n]+[ \t]*", " ", txt)
            for cat, pat in _PARAM_PATTERNS:
                for m in pat.finditer(compact):
                    norm = _normalize_param_value(cat, m.group(1), m.group(2))
                    if norm is None:
                        continue
                    norm_key, disp_val = norm
                    rec = {
                        "file": file_name,
                        "category": cat,
                        "norm_key": norm_key,
                        "norm_value": disp_val,
                        "raw_text": m.group(0).strip(),
                        "location": loc,
                        "snippet": _make_snippet(compact, m.start(), m.end()),
                        "status": "一致",
                    }
                    grouped.setdefault(cat, {}).setdefault(norm_key, []).append(rec)

        for cat, val_map in grouped.items():
            is_conflict = len(val_map) >= 2
            if is_conflict:
                summary_vals = " vs ".join(
                    f"{recs[0]['norm_value']}({recs[0]['location']}" + (f" 等{len(recs)}处)" if len(recs) > 1 else ")")
                    for recs in val_map.values()
                )
                sev = "高危" if cat in ("工期/交货期", "质保期/维保期", "投标有效期") else "预警"
                hint = (
                    "核对开标一览表与正文各章节承诺是否一致，防止前后冲突导致废标"
                    if cat != "投标总价"
                    else "全文检测到多个不同总价表述（若包含最高限价/分包报价请人工复核确认无旧版残留）"
                )
                add_issue_fn(
                    sev,
                    "关键参数前后不一致",
                    f"{cat} ({len(val_map)} 种取值)",
                    f"全文检测到「{cat}」存在多处不同数值：{summary_vals}",
                    hint,
                )
            for recs in val_map.values():
                for rec in recs:
                    rec["status"] = "存在冲突" if is_conflict else "一致"
                    param_records.append(rec)

    return amount_pairs, param_records


def _natural_key(name: str):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", name)]


def _clean_excel_text(text: Any) -> str:
    cleaned = _XML_ILLEGAL_CHAR_RE.sub("", str(text or ""))
    if len(cleaned) > 32700:
        cleaned = cleaned[:32680] + "...[已截断]"
    return cleaned


def _mark_safe_excel_text_cell(cell) -> None:
    """防止 Excel 将文档原文中的 =/+/-/@ 开头字符串解析为公式或注入执行。"""
    val = cell.value
    if isinstance(val, str):
        cell.data_type = "s"
        if val and val[0] in ("=", "+", "-", "@", "\t", "\r"):
            try:
                cell.quotePrefix = True
            except Exception:
                pass


def _parse_bool(val: Any, default: bool) -> bool:
    if val is None:
        return default
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        if isinstance(val, float) and not math.isfinite(val):
            return default
        return bool(val)
    s = str(val).strip().lower()
    if not s:
        return default
    if s in ("0", "false", "no", "off", "n"):
        return False
    if s in ("1", "true", "yes", "on", "y"):
        return True
    return default


def _parse_term_list(raw: Any) -> List[str]:
    if raw is None:
        return []
    items: List[str] = []
    if isinstance(raw, str):
        parts = re.split(r"[\r\n,，;；]+", raw)
        items.extend(parts)
    elif isinstance(raw, (list, tuple, set)):
        for it in raw:
            if isinstance(it, str):
                items.extend(re.split(r"[\r\n,，;；]+", it))
            elif it is not None:
                items.append(str(it))
    else:
        items.append(str(raw))

    cleaned: List[str] = []
    seen = set()
    for it in items:
        s = it.strip()
        if not s:
            continue
        k = s.lower()
        if k not in seen:
            seen.add(k)
            cleaned.append(s)
    return cleaned


def _make_snippet(text: str, start: int, end: int, radius: int = 24) -> str:
    # 先在原文坐标切片，再对窗口内空白归一化，避免换行/多空格压缩导致索引偏移或空片段
    s = max(0, start - radius)
    e = min(len(text), end + radius)
    body = re.sub(r"\s+", " ", text[s:e]).strip()
    prefix = "…" if s > 0 else ""
    suffix = "…" if e < len(text) else ""
    return f"{prefix}{body}{suffix}"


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
            raise ValueError("该 .docx 文件已加密（受密码保护）或实际为旧版 .doc 格式")
        raise ValueError("无效或已损坏的 .docx 文件")
    try:
        return DocxDocument(str(path))
    except Exception as exc:
        raise ValueError(f"解析 .docx 失败: {exc}") from exc


def _extract_para_text_from_el(p_el) -> str:
    """提取段落中除 w:del / w:moveFrom / w:instrText 外的文本（保留制表符与软回车为空白分隔）。"""
    parts: List[str] = []
    t_tag = qn("w:t")
    tab_tag = qn("w:tab")
    br_tags = {qn("w:br"), qn("w:cr")}
    del_tags = {qn("w:del"), qn("w:moveFrom")}
    instr_tag = qn("w:instrText")

    def _walk(node):
        for ch in list(node):
            tag = ch.tag
            if tag in del_tags:
                continue
            if tag == qn("w:r"):
                if ch.find(instr_tag) is not None:
                    continue
                for sub in list(ch):
                    st = sub.tag
                    if st == t_tag and sub.text:
                        parts.append(sub.text)
                    elif st == tab_tag:
                        parts.append(" ")
                    elif st in br_tags:
                        parts.append("\n")
            elif tag == qn("w:txbxContent"):
                # 文本框文本单独收集，避免与宿主段重复拼接
                continue
            else:
                _walk(ch)

    _walk(p_el)
    return "".join(parts)


def _iter_existing_hf_elements(doc) -> List[Tuple[str, Any]]:
    """仅返回文档中实际已存在的页眉/页脚底层 XML 元素，绝不触发 python-docx 懒创建空白页眉/页脚部件。"""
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


def _iter_txbx_contents_no_fallback(root) -> Iterable[Any]:
    """遍历文本框内容并跳过 <mc:Fallback>，避免 Word 2010+ mc:AlternateContent 双重计数。"""
    txbx_tag = qn("w:txbxContent")

    def _walk(node):
        for ch in list(node):
            if ch.tag == _MC_FALLBACK_TAG:
                continue
            if ch.tag == txbx_tag:
                yield ch
            else:
                yield from _walk(ch)

    if root is not None:
        yield from _walk(root)


def _iter_docx_text_blocks(doc) -> Iterable[Tuple[str, str]]:
    """
    遍历 .docx 全部可读文本块，返回 (位置标签, 文本)：
    涵盖正文段落（含块级 <w:sdt> 封面/控件段落）、表格单元格（直读 <w:tr>/<w:tc> 避免孤儿 <w:vMerge/> 崩溃且合并单元格去重）、
    文本框(去 mc:Fallback 重复)与现有页眉/页脚（含其内表格、内容控件与文本框）。
    """
    p_tag = qn("w:p")
    tbl_tag = qn("w:tbl")
    tr_tag = qn("w:tr")
    tc_tag = qn("w:tc")
    sdt_tag = qn("w:sdt")
    sdt_content_tag = qn("w:sdtContent")
    body_el = doc.element.body

    para_idx = 0
    top_tbl_idx = 0

    def _walk_table_el(tbl_el, t_label: str):
        seen_tc: Set[Any] = set()
        for r_idx, tr in enumerate(tbl_el.findall(tr_tag), 1):
            for c_idx, tc in enumerate(tr.findall(tc_tag), 1):
                if tc in seen_tc:
                    continue
                seen_tc.add(tc)
                cell_texts: List[str] = []
                nested_tbls: List[Any] = []

                def _collect_cell_children(container, depth: int = 0):
                    if depth > 12:
                        return
                    for ch in list(container):
                        tag = ch.tag
                        if tag == p_tag:
                            ct = _extract_para_text_from_el(ch).strip()
                            if ct:
                                cell_texts.append(ct)
                        elif tag == tbl_tag:
                            nested_tbls.append(ch)
                        elif tag == sdt_tag:
                            sc = ch.find(sdt_content_tag)
                            if sc is not None:
                                _collect_cell_children(sc, depth + 1)

                _collect_cell_children(tc)
                if cell_texts:
                    yield f"{t_label} R{r_idx}C{c_idx}", " ".join(cell_texts)
                for sub_i, sub_tbl in enumerate(nested_tbls, 1):
                    yield from _walk_table_el(sub_tbl, f"{t_label}-表{sub_i}")

    def _walk_body_blocks(container, depth: int = 0):
        nonlocal para_idx, top_tbl_idx
        if container is None or depth > 12:
            return
        for ch in list(container):
            tag = ch.tag
            if tag == p_tag:
                para_idx += 1
                txt = _extract_para_text_from_el(ch).strip()
                if txt:
                    yield f"正文第 {para_idx} 段", txt
            elif tag == tbl_tag:
                top_tbl_idx += 1
                yield from _walk_table_el(ch, f"表{top_tbl_idx}")
            elif tag == sdt_tag:
                sc = ch.find(sdt_content_tag)
                if sc is not None:
                    yield from _walk_body_blocks(sc, depth + 1)

    # 1) & 2) 正文段落、块级内容控件 <w:sdt> 与表格（含嵌套表格）
    if body_el is not None:
        yield from _walk_body_blocks(body_el)

    # 3) 正文文本框 (跳过 mc:Fallback 避免重复报告)
    if body_el is not None:
        for tb_idx, txbx in enumerate(_iter_txbx_contents_no_fallback(body_el), 1):
            tb_parts = []
            for p_el in txbx.findall(f".//{p_tag}"):
                pt = _extract_para_text_from_el(p_el).strip()
                if pt:
                    tb_parts.append(pt)
            if tb_parts:
                yield f"文本框 #{tb_idx}", " ".join(tb_parts)

    # 4) 仅扫描现有页眉/页脚（含块级 <w:sdt>、表格与文本框，不触发空白页眉/页脚部件创建）
    for hf_label, hf_el in _iter_existing_hf_elements(doc):
        hf_parts: List[str] = []
        seen_hf_p: Set[Any] = set()
        for p_el in hf_el.iter(p_tag):
            if p_el in seen_hf_p:
                continue
            seen_hf_p.add(p_el)
            # 跳过 mc:Fallback 内的重复段落
            anc = p_el.getparent()
            in_fallback = False
            while anc is not None and anc is not hf_el:
                if anc.tag == _MC_FALLBACK_TAG:
                    in_fallback = True
                    break
                anc = anc.getparent()
            if in_fallback:
                continue
            t = _extract_para_text_from_el(p_el).strip()
            if t:
                hf_parts.append(t)
        if hf_parts:
            yield hf_label, " ".join(hf_parts)


def _inspect_docx_zip_extras(path: Path) -> Dict[str, Any]:
    """直接读取 ZIP 内 docProps/app.xml、docProps/custom.xml、word/people.xml、comments.xml 与脚注/尾注。"""
    info: Dict[str, Any] = {
        "app_props": {},
        "has_custom_props": False,
        "has_people_xml": False,
        "comment_texts": [],
        "comment_count": 0,
        "note_blocks": [],
        "note_roots": [],
    }
    try:
        with zipfile.ZipFile(str(path), "r") as zf:
            names = set(zf.namelist())
            name_map = {n.lower(): n for n in names}
            if "docprops/app.xml" in name_map:
                try:
                    root = ET.fromstring(zf.read(name_map["docprops/app.xml"]))
                    check_tags = {"Company", "Manager", "Template", "HyperlinkBase"}
                    for el in root:
                        tag = el.tag.split("}")[-1] if "}" in el.tag else el.tag
                        if tag in check_tags and (el.text or "").strip():
                            val = el.text.strip()
                            if tag == "Template" and val.lower() in ("normal", "normal.dotm", "normal.dot"):
                                continue
                            info["app_props"][tag] = val
                except Exception:
                    pass
            if "docprops/custom.xml" in name_map:
                try:
                    croot = ET.fromstring(zf.read(name_map["docprops/custom.xml"]))
                    if len(list(croot)) > 0:
                        info["has_custom_props"] = True
                except Exception:
                    info["has_custom_props"] = True
            if "word/people.xml" in name_map:
                try:
                    proot = ET.fromstring(zf.read(name_map["word/people.xml"]))
                    if len(list(proot)) > 0:
                        info["has_people_xml"] = True
                except Exception:
                    info["has_people_xml"] = True
            if "word/comments.xml" in name_map:
                try:
                    croot = ET.fromstring(zf.read(name_map["word/comments.xml"]))
                    comments = croot.findall(f"{{{_W_NS}}}comment")
                    info["comment_count"] = len(comments)
                    for idx, cm in enumerate(comments, 1):
                        author = cm.get(f"{{{_W_NS}}}author") or ""
                        txt = "".join(t.text or "" for t in cm.iter(f"{{{_W_NS}}}t")).strip()
                        info["comment_texts"].append((f"批注 #{idx}" + (f"({author})" if author else ""), txt))
                except Exception:
                    pass
            for note_part, note_label in (("word/footnotes.xml", "脚注"), ("word/endnotes.xml", "尾注")):
                if note_part in name_map:
                    raw_note = zf.read(name_map[note_part])
                    try:
                        nroot = ET.fromstring(raw_note)
                        for idx, item in enumerate(list(nroot), 1):
                            nid = item.get(f"{{{_W_NS}}}id") or ""
                            if nid in ("-1", "0"):
                                continue
                            txt = "".join(t.text or "" for t in item.iter(f"{{{_W_NS}}}t")).strip()
                            if txt:
                                info["note_blocks"].append((f"{note_label} #{nid or idx}", txt))
                    except Exception:
                        pass
                    if parse_xml is not None:
                        try:
                            info["note_roots"].append(parse_xml(raw_note))
                        except Exception:
                            pass
    except Exception:
        pass
    return info


def _check_docx_file(path: Path, cfg: Dict[str, Any]) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    issues: List[Dict[str, Any]] = []
    stats: Dict[str, Any] = {"blocks_scanned": 0, "images_checked": 0, "amount_pairs": [], "param_records": []}
    doc = _open_docx_safe(path)
    zip_extras = _inspect_docx_zip_extras(path)

    # 正文内容块与批注块分离：黑名单全量排查，必需项仅查正文（避免内部批注误满足必需项）
    content_blocks: List[Tuple[str, str]] = list(_iter_docx_text_blocks(doc))
    content_blocks.extend(zip_extras["note_blocks"])
    comment_blocks: List[Tuple[str, str]] = [(cm_loc, cm_txt) for cm_loc, cm_txt in zip_extras["comment_texts"] if cm_txt]
    all_blocks: List[Tuple[str, str]] = content_blocks + comment_blocks
    stats["blocks_scanned"] = len(all_blocks)

    def _add(severity: str, category: str, location: str, detail: str, suggestion: str) -> None:
        issues.append(
            {
                "file": path.name,
                "severity": severity,
                "category": category,
                "location": location,
                "detail": detail,
                "suggestion": suggestion,
            }
        )

    # 1) 黑名单词 / 旧项目残留扫描
    blacklist = cfg["blacklist_terms"]
    if blacklist:
        bl_patterns = [(term, re.compile(re.escape(term), re.IGNORECASE)) for term in blacklist]
        for b_idx, (loc, txt) in enumerate(all_blocks):
            if b_idx % 200 == 0 and bridge.is_cancelled():
                raise InterruptedError("体检任务已由用户中止")
            for term, pat in bl_patterns:
                m = pat.search(txt)
                if m:
                    _add(
                        "高危",
                        "黑名单/旧项目残留",
                        loc,
                        f"命中禁忌词「{term}」：{_make_snippet(txt, m.start(), m.end())}",
                        "核实并替换为本次项目信息，严防串标/废标",
                    )

    # 2) 本次必需核心信息缺失核验（严格仅核验正文内容，不含批注）
    required = cfg["required_terms"]
    if required:
        full_joined = "\n".join(txt for _, txt in content_blocks).lower()
        for term in required:
            if term.lower() not in full_joined:
                _add(
                    "高危",
                    "必需信息缺失",
                    "全文",
                    f"全文未检测到必需信息「{term}」",
                    "核对项目名称、招标编号或甲方名称是否漏填或拼写错误",
                )

    # 3) 未填占位符检查（遍历全部模式类别，避免下划线遮蔽同块内的高危待补充/TODO）
    if cfg["check_placeholders"]:
        for b_idx, (loc, txt) in enumerate(content_blocks):
            if b_idx % 200 == 0 and bridge.is_cancelled():
                raise InterruptedError("体检任务已由用户中止")
            for label, pat in _PLACEHOLDER_PATTERNS:
                m = pat.search(txt)
                if m:
                    _add(
                        "高危" if label in ("未填 XXX 占位", "待补充/待填写标记") else "预警",
                        "未填占位符",
                        loc,
                        f"{label}（{m.group(0)}）：{_make_snippet(txt, m.start(), m.end())}",
                        "补全实际响应内容后再提交",
                    )

    # 4) 未接受修订（含格式修订/单元格修订/脚注尾注）、批注与隐藏文字
    if cfg["check_markup"]:
        if bridge.is_cancelled():
            raise InterruptedError("体检任务已由用户中止")
        ins_cnt = 0
        del_cnt = 0
        move_cnt = 0
        fmt_rev_cnt = 0
        vanish_samples: List[str] = []
        story_roots = [doc.element.body] + [el for _, el in _iter_existing_hf_elements(doc)] + list(zip_extras["note_roots"])

        ins_tag = qn("w:ins")
        del_tag = qn("w:del")
        mf_tag = qn("w:moveFrom")
        mt_tag = qn("w:moveTo")
        r_tag = qn("w:r")
        rpr_tag = qn("w:rPr")
        van_tag = qn("w:vanish")
        t_tag = qn("w:t")
        instr_tag = qn("w:instrText")
        fld_tag = qn("w:fldChar")

        for root in story_roots:
            if root is None:
                continue
            ins_cnt += sum(1 for _ in root.iter(ins_tag))
            del_cnt += sum(1 for _ in root.iter(del_tag))
            move_cnt += sum(1 for _ in root.iter(mf_tag)) + sum(1 for _ in root.iter(mt_tag))
            for ch in root.iter():
                if ch.tag in _PR_CHANGE_TAGS or ch.tag in _CELL_REV_TAGS:
                    fmt_rev_cnt += 1
            for r_el in root.iter(r_tag):
                rpr = r_el.find(rpr_tag)
                if rpr is None:
                    continue
                van = rpr.find(van_tag)
                if van is None:
                    continue
                vval = (van.get(qn("w:val")) or "").strip().lower()
                if vval in ("0", "false", "off"):
                    continue
                if r_el.find(instr_tag) is not None or r_el.find(fld_tag) is not None:
                    continue
                txt = "".join(t.text or "" for t in r_el.findall(t_tag)).strip()
                if txt and len(vanish_samples) < 5:
                    vanish_samples.append(txt[:30])

        total_rev = ins_cnt + del_cnt + move_cnt + fmt_rev_cnt
        if total_rev > 0:
            _add(
                "高危",
                "未接受修订痕迹",
                "文档结构",
                f"检测到 {total_rev} 处未接受修订（插入 {ins_cnt} / 删除 {del_cnt} / 移动 {move_cnt} / 格式与表格修订 {fmt_rev_cnt}）",
                "使用「一键防串标脱敏清理」自动接受全部修订，避免修改痕迹外泄",
            )
        if zip_extras["comment_count"] > 0:
            _add(
                "高危",
                "残留 Word 批注",
                "批注区",
                f"检测到 {zip_extras['comment_count']} 条未删除的内部审阅批注",
                "使用「一键防串标脱敏清理」彻底清除批注及作者信息",
            )
        if vanish_samples:
            _add(
                "预警",
                "隐藏文字风险",
                "正文/页眉页脚",
                f"检测到隐藏文字（w:vanish），样例：{' | '.join(vanish_samples[:3])}",
                "核实是否为无意残留的隐藏草稿文字",
            )

    # 5) 元数据隐私残留
    if cfg["check_metadata"]:
        cp = doc.core_properties
        found_meta: List[str] = []
        for label, val in (
            ("作者", cp.author),
            ("最后修改人", cp.last_modified_by),
            ("标题", cp.title),
            ("主题", cp.subject),
            ("关键词", cp.keywords),
            ("备注", cp.comments),
            ("类别", cp.category),
        ):
            if val and str(val).strip():
                found_meta.append(f"{label}={str(val).strip()[:40]}")
        for k, v in zip_extras["app_props"].items():
            found_meta.append(f"{k}={v[:40]}")
        if zip_extras["has_custom_props"]:
            found_meta.append("包含自定义文档属性(custom.xml)")
        if zip_extras["has_people_xml"]:
            found_meta.append("包含协作作者记录(people.xml)")
        if found_meta:
            _add(
                "预警",
                "元数据隐私残留",
                "文件属性",
                "检测到可能触发围串标关联预警的底层属性：" + "；".join(found_meta),
                "执行「一键防串标脱敏清理」清空作者/公司/修改人/协作人员等属性",
            )

    # 6) 嵌入式低清图片预警（按触发去重、缓存像素尺寸、排除细长分隔条、兼容 90°/270° 旋转图）
    if cfg["check_low_res_images"] and PIL_AVAILABLE:
        min_dpi = cfg["min_dpi"]
        warned_rids: Set[str] = set()
        img_dim_cache: Dict[str, Tuple[int, int]] = {}
        body_el = doc.element.body
        xfrm_tag = f".//{{{_A_NS}}}xfrm"
        if body_el is not None:
            for d_idx, drawing in enumerate(body_el.iter(qn("w:drawing"))):
                if d_idx % 20 == 0 and bridge.is_cancelled():
                    raise InterruptedError("体检任务已由用户中止")
                ext_el = drawing.find(f".//{{{_WP_NS}}}extent")
                blip = drawing.find(f".//{{{_A_NS}}}blip")
                if ext_el is None or blip is None:
                    continue
                rid = blip.get(f"{{{_R_NS}}}embed")
                if not rid or rid in warned_rids:
                    continue
                try:
                    cx = int(ext_el.get("cx") or 0)
                    cy = int(ext_el.get("cy") or 0)
                    w_in = cx / 914400.0
                    h_in = cy / 914400.0
                    # 忽略小图标与细长分隔装饰条（宽或高不足 0.25 英寸 ≈ 6.3mm）
                    if (w_in < 0.6 and h_in < 0.6) or min(w_in, h_in) < 0.25:
                        continue
                    rel = doc.part.rels.get(rid)
                    if rel is None or rel.is_external:
                        continue
                    dims = img_dim_cache.get(rid)
                    if dims is None:
                        blob = rel.target_part.blob
                        with Image.open(io.BytesIO(blob)) as im:
                            dims = im.size
                        img_dim_cache[rid] = dims
                    pw, ph = dims
                    xfrm = drawing.find(xfrm_tag)
                    if xfrm is not None and xfrm.get("rot"):
                        try:
                            rot_val = int(xfrm.get("rot") or 0) % 10800000
                            if abs(rot_val - 5400000) < 900000:
                                pw, ph = ph, pw
                        except ValueError:
                            pass
                    stats["images_checked"] += 1
                    eff_dpi = min(pw / max(w_in, 0.01), ph / max(h_in, 0.01))
                    if eff_dpi < min_dpi:
                        warned_rids.add(rid)
                        _add(
                            "预警",
                            "低清模糊图片",
                            f"插图 ({rel.target_part.partname.split('/')[-1]})",
                            f"有效清晰度仅约 {int(round(eff_dpi))} DPI（原图 {pw}×{ph}px，显示尺寸 {w_in * 2.54:.1f}×{h_in * 2.54:.1f}cm，低于阈值 {min_dpi} DPI）",
                            "核实是否为关键资质/合同扫描件，建议更换高清扫描图防止评标看不清",
                        )
                except Exception:
                    continue

    # 7) 金额大小写核验 & 标书关键参数前后一致性核查（合并同表同行单元格支持“工期 | 90日历天”“大写 | 小写”双列开标表）
    if cfg.get("check_amount_consistency") or cfg.get("check_param_consistency"):
        merged_blocks: List[Tuple[str, str]] = []
        row_key_re = re.compile(r"^(.*)\s+R(\d+)C\d+$")
        cur_row_key: Optional[Tuple[str, str]] = None
        cur_row_cells: List[str] = []

        def _flush_row():
            nonlocal cur_row_key, cur_row_cells
            if cur_row_key is not None and cur_row_cells:
                merged_blocks.append((f"{cur_row_key[0]} 第{cur_row_key[1]}行", " | ".join(cur_row_cells)))
            cur_row_key = None
            cur_row_cells = []

        for loc, txt in content_blocks:
            m_rc = row_key_re.match(loc)
            if m_rc:
                rk = (m_rc.group(1), m_rc.group(2))
                if rk == cur_row_key:
                    cur_row_cells.append(txt)
                else:
                    _flush_row()
                    cur_row_key = rk
                    cur_row_cells = [txt]
            else:
                _flush_row()
                merged_blocks.append((loc, txt))
        _flush_row()

        amt_pairs, param_recs = _run_amount_and_param_checks(
            path.name,
            merged_blocks,
            bool(cfg.get("check_amount_consistency")),
            bool(cfg.get("check_param_consistency")),
            _add,
        )
        stats["amount_pairs"] = amt_pairs
        stats["param_records"] = param_recs

    return issues, stats


def _check_pdf_file(path: Path, cfg: Dict[str, Any]) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    issues: List[Dict[str, Any]] = []
    stats: Dict[str, Any] = {"blocks_scanned": 0, "images_checked": 0, "amount_pairs": [], "param_records": []}
    pdf_text_blocks: List[Tuple[str, str]] = []

    def _add(severity: str, category: str, location: str, detail: str, suggestion: str) -> None:
        issues.append(
            {
                "file": path.name,
                "severity": severity,
                "category": category,
                "location": location,
                "detail": detail,
                "suggestion": suggestion,
            }
        )

    with fitz.open(str(path)) as doc:
        if getattr(doc, "needs_pass", False):
            _add("高危", "加密受限", "整份文件", "PDF 已加密保护，无法执行内容体检", "请先使用「PDF 权限解密」解除限制")
            return issues, stats

        total_pages = len(doc)
        stats["blocks_scanned"] = total_pages
        blacklist = cfg["blacklist_terms"]
        bl_patterns = [
            (
                term,
                re.compile(re.escape(term), re.IGNORECASE),
                re.compile(re.escape(re.sub(r"\s+", " ", term).strip()), re.IGNORECASE),
            )
            for term in blacklist
        ]
        required = cfg["required_terms"]
        required_norm = [
            (term, term.lower(), re.sub(r"\s+", " ", term).strip().lower())
            for term in required
        ]
        required_found = {term.lower(): False for term in required}
        review_annot_pages: List[str] = []
        stamp_annot_pages: List[int] = []
        blank_pages: List[int] = []
        low_dpi_count = 0
        total_text_chars = 0

        # 元数据检查
        if cfg["check_metadata"]:
            meta = doc.metadata or {}
            found_meta: List[str] = []
            for label, key in (
                ("作者", "author"),
                ("创建程序", "creator"),
                ("生成引擎", "producer"),
                ("标题", "title"),
                ("主题", "subject"),
                ("关键词", "keywords"),
            ):
                val = str(meta.get(key) or "").strip()
                if val:
                    found_meta.append(f"{label}={val[:40]}")
            try:
                xmp = doc.get_xml_metadata() or ""
                if xmp.strip():
                    found_meta.append("含 XMP 扩展元数据")
            except Exception:
                pass
            if found_meta:
                _add(
                    "预警",
                    "元数据隐私残留",
                    "PDF 属性",
                    "检测到底层属性残留：" + "；".join(found_meta),
                    "执行「一键防串标脱敏清理」清空 PDF Info 与 XMP 属性",
                )

        for p_idx in range(total_pages):
            if bridge.is_cancelled():
                raise InterruptedError("任务已由用户中止")
            page = doc[p_idx]
            page_no = p_idx + 1
            loc = f"第 {page_no} 页"
            txt = page.get_text("text") or ""
            stripped = txt.strip()
            total_text_chars += len(stripped)

            if stripped:
                pdf_text_blocks.append((loc, txt))
                # 兼容 PDF 折行换行导致的项目名/单位名断行（仅拼接换行符，不合并同行内正常词间空格）
                tight_txt = re.sub(r"[ \t]*[\r\n]+[ \t]*", "", txt)
                space_txt = re.sub(r"[ \t]*[\r\n]+[ \t]*", " ", txt)

                # 1) 黑名单
                for term, pat, pat_sp in bl_patterns:
                    m = pat.search(txt)
                    matched_src = txt
                    if m is None:
                        m = pat.search(tight_txt)
                        matched_src = tight_txt
                    if m is None:
                        m = pat_sp.search(space_txt)
                        matched_src = space_txt
                    if m:
                        _add(
                            "高危",
                            "黑名单/旧项目残留",
                            loc,
                            f"命中禁忌词「{term}」：{_make_snippet(matched_src, m.start(), m.end())}",
                            "核实并修改对应页面内容，严防串标/废标",
                        )
                # 2) 必需项标记
                if required_norm:
                    low_txt = txt.lower()
                    low_tight = tight_txt.lower()
                    low_space = space_txt.lower()
                    for _orig, k_low, k_sp in required_norm:
                        if not required_found[k_low] and (
                            k_low in low_txt or k_low in low_tight or k_sp in low_space
                        ):
                            required_found[k_low] = True
                # 3) 未填占位符（遍历全部类别，避免签名下划线遮蔽同页待补充/TODO）
                if cfg["check_placeholders"]:
                    for label, pat in _PLACEHOLDER_PATTERNS:
                        m = pat.search(txt)
                        if m:
                            _add(
                                "高危" if label in ("未填 XXX 占位", "待补充/待填写标记") else "预警",
                                "未填占位符",
                                loc,
                                f"{label}（{m.group(0)}）：{_make_snippet(txt, m.start(), m.end())}",
                                "补全实际内容后重新导出 PDF",
                            )

            # 4) 审阅批注检查（单独识别 Stamp 图章作为提示，脱敏时自动保护不删除）
            if cfg["check_markup"]:
                try:
                    found_rev = False
                    found_stamp = False
                    for annot in (page.annots() or []):
                        atype = annot.type[1] if annot.type and len(annot.type) > 1 else ""
                        if not found_rev and atype in _PDF_REVIEW_ANNOT_TYPES:
                            review_annot_pages.append(f"P{page_no}({atype})")
                            found_rev = True
                        elif not found_stamp and atype == "Stamp":
                            stamp_annot_pages.append(page_no)
                            found_stamp = True
                except Exception:
                    pass

            # 5) 空白页检查（纯结构空页）
            if cfg["check_blank_pages"]:
                if not stripped:
                    has_imgs = bool(page.get_images(full=False))
                    has_draws = bool(page.get_drawings())
                    has_widgets = bool(list(page.widgets() or []))
                    if not has_imgs and not has_draws and not has_widgets:
                        blank_pages.append(page_no)

            # 6) 低清图片预警
            if cfg["check_low_res_images"]:
                min_dpi = cfg["min_dpi"]
                try:
                    for info in page.get_image_info(xrefs=True):
                        pw = int(info.get("width") or 0)
                        ph = int(info.get("height") or 0)
                        bbox = info.get("bbox")
                        if pw <= 0 or ph <= 0 or not bbox or len(bbox) < 4:
                            continue
                        transform = info.get("transform")
                        if isinstance(transform, (tuple, list)) and len(transform) >= 4:
                            a, b, c, d = (float(transform[0]), float(transform[1]), float(transform[2]), float(transform[3]))
                            w_pt = math.hypot(a, b)
                            h_pt = math.hypot(c, d)
                        else:
                            w_pt = abs(float(bbox[2]) - float(bbox[0]))
                            h_pt = abs(float(bbox[3]) - float(bbox[1]))
                        # 忽略小图标与细长分隔装饰条（< 18pt ≈ 6.3mm）
                        if (w_pt < 45.0 and h_pt < 45.0) or min(w_pt, h_pt) < 18.0:
                            continue
                        stats["images_checked"] += 1
                        eff_dpi = min(pw / max(w_pt / 72.0, 0.01), ph / max(h_pt / 72.0, 0.01))
                        if eff_dpi < min_dpi:
                            low_dpi_count += 1
                            if low_dpi_count <= 20:
                                _add(
                                    "预警",
                                    "低清模糊图片",
                                    loc,
                                    f"图片有效清晰度仅约 {int(round(eff_dpi))} DPI（原图 {pw}×{ph}px，低于阈值 {min_dpi} DPI）",
                                    "确认是否为重要资质/报价扫描件，避免压缩过度导致模糊",
                                )
                except Exception:
                    pass

        if required:
            if total_pages > 0 and total_text_chars < 15:
                _add(
                    "预警",
                    "纯图像扫描件提示",
                    "全文",
                    "该 PDF 几乎不含可提取文本层，黑名单词/必需项/占位符扫描可能无法覆盖扫描图像内容",
                    "建议先执行「PDF OCR 增强」生成双层可搜索 PDF 后再体检",
                )
            else:
                for term in required:
                    if not required_found.get(term.lower(), False):
                        _add(
                            "高危",
                            "必需信息缺失",
                            "全文",
                            f"全文未检测到必需信息「{term}」",
                            "核对项目名称、招标编号或甲方名称是否遗漏",
                        )
        elif (blacklist or cfg["check_placeholders"]) and total_pages > 0 and total_text_chars < 15:
            _add(
                "提示",
                "纯图像扫描件提示",
                "全文",
                "该 PDF 几乎无文本层，文字类体检项（黑名单/占位符）无法检查图像中的文字",
                "如需检查扫描件文字，请先运行「PDF OCR 增强」后再体检",
            )

        if review_annot_pages:
            sample_str = "、".join(review_annot_pages[:10]) + (" 等" if len(review_annot_pages) > 10 else "")
            _add(
                "高危",
                "残留审阅批注",
                f"共 {len(review_annot_pages)} 页",
                f"检测到未清理的 PDF 审阅注释/高亮（{sample_str}）",
                "执行「一键防串标脱敏清理」移除审阅批注（保留目录书签、超链接与图章签字）",
            )
        if stamp_annot_pages:
            st_str = "、".join(f"P{x}" for x in stamp_annot_pages[:10]) + (" 等" if len(stamp_annot_pages) > 10 else "")
            _add(
                "提示",
                "未扁平化图章注释",
                f"共 {len(stamp_annot_pages)} 页（{st_str}）",
                "检测到 PDF 图章注释（可能为公章/正副本章），脱敏清理将自动保留不删除",
                "如招采平台要求电子图章不可移动，建议先固化转图再提交",
            )
        if blank_pages:
            pg_str = "、".join(str(x) for x in blank_pages[:15]) + (" 等" if len(blank_pages) > 15 else "")
            _add(
                "提示",
                "疑似空白页",
                f"第 {pg_str} 页",
                f"检测到 {len(blank_pages)} 个结构空白页",
                "可使用「空白页智能清理」预览确认并移除",
            )
        if low_dpi_count > 20:
            _add(
                "预警",
                "低清模糊图片",
                "其余页面",
                f"另有 {low_dpi_count - 20} 处低清图片已折叠汇总",
                "请复核文档图片压缩清晰度",
            )

        # 7) 金额大小写核验 & 关键参数前后一致性核查
        if pdf_text_blocks and (cfg.get("check_amount_consistency") or cfg.get("check_param_consistency")):
            amt_pairs, param_recs = _run_amount_and_param_checks(
                path.name,
                pdf_text_blocks,
                bool(cfg.get("check_amount_consistency")),
                bool(cfg.get("check_param_consistency")),
                _add,
            )
            stats["amount_pairs"] = amt_pairs
            stats["param_records"] = param_recs

    return issues, stats


def _export_tender_report_xlsx(
    dst_path: Path,
    issues: List[Dict[str, Any]],
    file_summaries: List[Dict[str, Any]],
    amount_pairs: Optional[List[Dict[str, Any]]] = None,
    param_records: Optional[List[Dict[str, Any]]] = None,
) -> None:
    if not OPENPYXL_AVAILABLE:
        raise ValueError("缺少 openpyxl 依赖，无法导出 Excel 体检报告")

    wb = openpyxl.Workbook()
    try:
        ws_sum = wb.active
        ws_sum.title = "体检汇总"

        hdr_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
        hdr_font = Font(name="Microsoft YaHei", size=11, bold=True, color="FFFFFF")
        body_font = Font(name="Microsoft YaHei", size=10, color="1E293B")
        wrap_top = Alignment(wrap_text=True, vertical="top", horizontal="left")
        center_mid = Alignment(wrap_text=True, vertical="center", horizontal="center")

        sev_fills = {
            "高危": PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid"),
            "预警": PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid"),
            "提示": PatternFill(start_color="E0F2FE", end_color="E0F2FE", fill_type="solid"),
            "通过": PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid"),
        }
        sev_fonts = {
            "高危": Font(name="Microsoft YaHei", size=10, bold=True, color="B91C1C"),
            "预警": Font(name="Microsoft YaHei", size=10, bold=True, color="B45309"),
            "提示": Font(name="Microsoft YaHei", size=10, bold=True, color="0369A1"),
            "通过": Font(name="Microsoft YaHei", size=10, bold=True, color="15803D"),
        }

        sum_headers = ["文件名", "体检结论", "高危项", "预警项", "提示项", "合计问题"]
        ws_sum.append(sum_headers)
        for col_idx in range(1, len(sum_headers) + 1):
            c = ws_sum.cell(row=1, column=col_idx)
            c.fill = hdr_fill
            c.font = hdr_font
            c.alignment = center_mid

        for fs in file_summaries:
            verdict = "高危" if fs["high"] > 0 else ("预警" if fs["medium"] > 0 else ("提示" if fs["low"] > 0 else "通过"))
            ws_sum.append([
                _clean_excel_text(fs["file"]),
                verdict,
                fs["high"],
                fs["medium"],
                fs["low"],
                fs["high"] + fs["medium"] + fs["low"],
            ])
            r = ws_sum.max_row
            for c_idx in range(1, 7):
                cell = ws_sum.cell(row=r, column=c_idx)
                _mark_safe_excel_text_cell(cell)
                cell.font = body_font
                cell.alignment = center_mid if c_idx >= 2 else wrap_top
            v_cell = ws_sum.cell(row=r, column=2)
            v_cell.fill = sev_fills[verdict]
            v_cell.font = sev_fonts[verdict]

        ws_sum.freeze_panes = "A2"
        for col_letter, width in (("A", 36), ("B", 14), ("C", 12), ("D", 12), ("E", 12), ("F", 12)):
            ws_sum.column_dimensions[col_letter].width = width

        ws_det = wb.create_sheet(title="风险明细")
        det_headers = ["序号", "文件名", "风险级别", "检查类别", "定位", "问题详情", "整改建议"]
        ws_det.append(det_headers)
        for col_idx in range(1, len(det_headers) + 1):
            c = ws_det.cell(row=1, column=col_idx)
            c.fill = hdr_fill
            c.font = hdr_font
            c.alignment = center_mid

        if not issues:
            ws_det.append([1, "全部文档", "通过", "合规预检", "全文", "未发现任何高危、预警或提示项", "可直接进入归档交付"])
            ws_det.cell(row=2, column=3).fill = sev_fills["通过"]
            ws_det.cell(row=2, column=3).font = sev_fonts["通过"]
        else:
            for idx, it in enumerate(issues, 1):
                sev = _clean_excel_text(it["severity"])
                ws_det.append([
                    idx,
                    _clean_excel_text(it["file"]),
                    sev,
                    _clean_excel_text(it["category"]),
                    _clean_excel_text(it["location"]),
                    _clean_excel_text(it["detail"]),
                    _clean_excel_text(it["suggestion"]),
                ])
                r = ws_det.max_row
                for c_idx in range(1, 8):
                    cell = ws_det.cell(row=r, column=c_idx)
                    _mark_safe_excel_text_cell(cell)
                    cell.font = body_font
                    cell.alignment = center_mid if c_idx in (1, 3) else wrap_top
                if sev in sev_fills:
                    ws_det.cell(row=r, column=3).fill = sev_fills[sev]
                    ws_det.cell(row=r, column=3).font = sev_fonts[sev]

        ws_det.freeze_panes = "A2"
        for col_letter, width in (("A", 8), ("B", 28), ("C", 12), ("D", 18), ("E", 18), ("F", 56), ("G", 40)):
            ws_det.column_dimensions[col_letter].width = width

        # 关键参数与大小写金额核对清单（有数据时自动生成第 3 个工作表）
        combined_checks = list(amount_pairs or []) + list(param_records or [])
        if combined_checks:
            ws_param = wb.create_sheet(title="关键参数核对")
            p_headers = ["序号", "文件名", "核对类别", "标准化取值", "状态", "定位", "原始表述 / 上下文"]
            ws_param.append(p_headers)
            for col_idx in range(1, len(p_headers) + 1):
                c = ws_param.cell(row=1, column=col_idx)
                c.fill = hdr_fill
                c.font = hdr_font
                c.alignment = center_mid

            for idx, rec in enumerate(combined_checks, 1):
                st = _clean_excel_text(rec.get("status", "一致"))
                raw_info = _clean_excel_text(rec.get("raw_text", ""))
                snip = _clean_excel_text(rec.get("snippet", ""))
                ctx = f"{raw_info}\n{snip}".strip() if (raw_info and snip and raw_info != snip) else (raw_info or snip)
                ws_param.append([
                    idx,
                    _clean_excel_text(rec.get("file", "")),
                    _clean_excel_text(rec.get("category", "")),
                    _clean_excel_text(rec.get("norm_value", "")),
                    st,
                    _clean_excel_text(rec.get("location", "")),
                    ctx,
                ])
                r = ws_param.max_row
                for c_idx in range(1, 8):
                    cell = ws_param.cell(row=r, column=c_idx)
                    _mark_safe_excel_text_cell(cell)
                    cell.font = body_font
                    cell.alignment = center_mid if c_idx in (1, 5) else wrap_top
                st_cell = ws_param.cell(row=r, column=5)
                if "不一致" in st or "冲突" in st:
                    st_cell.fill = sev_fills["高危"]
                    st_cell.font = sev_fonts["高危"]
                else:
                    st_cell.fill = sev_fills["通过"]
                    st_cell.font = sev_fonts["通过"]

            ws_param.freeze_panes = "A2"
            for col_letter, width in (("A", 8), ("B", 26), ("C", 18), ("D", 28), ("E", 14), ("F", 18), ("G", 52)):
                ws_param.column_dimensions[col_letter].width = width

        wb.save(str(dst_path))
    finally:
        wb.close()


def _normalize_check_config(config: Optional[Dict[str, Any]]) -> Dict[str, Any]:
    raw = config if isinstance(config, dict) else {}
    min_dpi_raw = raw.get("min_dpi", 100)
    if min_dpi_raw is None or (isinstance(min_dpi_raw, str) and not min_dpi_raw.strip()):
        min_dpi_raw = 100
    if isinstance(min_dpi_raw, bool):
        raise ValueError("低清图片 DPI 阈值必须是有效数字")
    try:
        min_dpi_f = float(min_dpi_raw)
        if not math.isfinite(min_dpi_f):
            raise ValueError("非有限数字")
        min_dpi = int(round(min_dpi_f))
    except (TypeError, ValueError, OverflowError) as exc:
        raise ValueError("低清图片 DPI 阈值格式无效") from exc
    if not (36 <= min_dpi <= 600):
        raise ValueError("低清图片 DPI 阈值必须在 36 ~ 600 之间")

    return {
        "blacklist_terms": _parse_term_list(raw.get("blacklist_terms")),
        "required_terms": _parse_term_list(raw.get("required_terms")),
        "check_placeholders": _parse_bool(raw.get("check_placeholders"), True),
        "check_markup": _parse_bool(raw.get("check_markup"), True),
        "check_metadata": _parse_bool(raw.get("check_metadata"), True),
        "check_low_res_images": _parse_bool(raw.get("check_low_res_images"), True),
        "check_blank_pages": _parse_bool(raw.get("check_blank_pages"), True),
        "check_amount_consistency": _parse_bool(raw.get("check_amount_consistency"), True),
        "check_param_consistency": _parse_bool(raw.get("check_param_consistency"), True),
        "min_dpi": min_dpi,
        "export_report": _parse_bool(raw.get("export_report"), True),
    }


def _collect_tender_targets(path: Path, for_sanitize: bool = False) -> Tuple[List[Path], bool]:
    if path.is_file():
        return [path], False
    allowed = {".docx", ".pdf"} if for_sanitize else {".docx", ".doc", ".pdf"}
    files = sorted(
        [
            f for f in path.iterdir()
            if f.is_file()
            and f.suffix.lower() in allowed
            and not f.name.startswith("~$")
            and "_流水线产出" not in f.stem
            and not _BLANKBAK_RE.search(f.stem)
            and not _REPORT_RE.search(f.stem)
            and not (for_sanitize and _SANITIZED_RE.search(f.stem))
        ],
        key=lambda x: _natural_key(x.name),
    )
    return files, True


@bridge.expose
def run_tender_check(target_path: str, config: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    """对单个标书文件或文件夹执行防废标全项体检，并导出 Excel 风险报告。"""
    if not target_path or not str(target_path).strip():
        return {"status": "error", "msg": "请选择要体检的标书文件（.docx / .pdf）或文件夹"}
    try:
        cfg = _normalize_check_config(config)
    except ValueError as ve:
        return {"status": "error", "msg": str(ve)}

    any_check = (
        bool(cfg["blacklist_terms"])
        or bool(cfg["required_terms"])
        or cfg["check_placeholders"]
        or cfg["check_markup"]
        or cfg["check_metadata"]
        or cfg["check_low_res_images"]
        or cfg["check_blank_pages"]
        or cfg["check_amount_consistency"]
        or cfg["check_param_consistency"]
    )
    if not any_check:
        return {"status": "error", "msg": "请至少勾选 1 项检查内容，或填写黑名单/必需信息词条"}

    p = Path(str(target_path).strip()).resolve()
    if not p.exists():
        return {"status": "error", "msg": "指定的路径不存在"}

    if p.is_file() and p.suffix.lower() not in (".docx", ".doc", ".pdf"):
        return {"status": "error", "msg": "标书体检仅支持 .docx / .pdf 文件（旧版 .doc 请先转为 .docx）"}

    targets, is_folder = _collect_tender_targets(p, for_sanitize=False)
    if not targets:
        return {"status": "error", "msg": "未找到可体检的 .docx / .pdf 标书文档"}

    bridge.update_terminal(f"▶ 启动标书防废标体检（共 {len(targets)} 份文档）")
    all_issues: List[Dict[str, Any]] = []
    all_amount_pairs: List[Dict[str, Any]] = []
    all_param_records: List[Dict[str, Any]] = []
    file_summaries: List[Dict[str, Any]] = []
    failed_files: List[str] = []

    try:
        for idx, item in enumerate(targets, 1):
            if bridge.is_cancelled():
                return {"status": "cancelled", "msg": f"体检已中止（已完成 {idx - 1}/{len(targets)} 份）"}
            bridge.update_progress(idx - 1, len(targets), f"体检 ({idx}/{len(targets)}): {item.name}")
            bridge.update_terminal(f"[*] 正在扫描 ({idx}/{len(targets)}): {item.name}")

            ext = item.suffix.lower()
            doc_stats: Dict[str, Any] = {}
            if ext == ".doc":
                doc_issues = [{
                    "file": item.name,
                    "severity": "预警",
                    "category": "旧版格式提示",
                    "location": "整份文件",
                    "detail": "旧版二进制 .doc 无法免 COM 深度解析元数据/修订/占位符",
                    "suggestion": "请先用「Word 排版规整」或 Word 另存为 .docx 后再体检",
                }]
            else:
                try:
                    if ext == ".docx":
                        doc_issues, doc_stats = _check_docx_file(item, cfg)
                    else:
                        doc_issues, doc_stats = _check_pdf_file(item, cfg)
                except InterruptedError:
                    return {"status": "cancelled", "msg": f"体检已中止（已完成 {idx - 1}/{len(targets)} 份）"}
                except Exception as exc:
                    failed_files.append(f"{item.name}: {exc}")
                    bridge.update_terminal(f"  └─ [x] 体检失败 ({item.name}): {exc}")
                    if not is_folder:
                        return {"status": "error", "msg": str(exc)}
                    continue

            all_amount_pairs.extend(doc_stats.get("amount_pairs") or [])
            all_param_records.extend(doc_stats.get("param_records") or [])
            h_cnt = sum(1 for x in doc_issues if x["severity"] == "高危")
            m_cnt = sum(1 for x in doc_issues if x["severity"] == "预警")
            l_cnt = sum(1 for x in doc_issues if x["severity"] == "提示")
            file_summaries.append({"file": item.name, "high": h_cnt, "medium": m_cnt, "low": l_cnt})
            all_issues.extend(doc_issues)
            bridge.update_terminal(f"  └─ 检出：高危 {h_cnt} 项 / 预警 {m_cnt} 项 / 提示 {l_cnt} 项")
            bridge.update_progress(idx, len(targets), f"已完成 {idx}/{len(targets)}")
    except Exception as exc:
        return {"status": "error", "msg": str(exc)}

    if not file_summaries:
        return {"status": "error", "msg": f"全部文档体检失败：{failed_files[0] if failed_files else '未知错误'}"}

    # 按严重程度排序：高危 -> 预警 -> 提示
    sev_order = {"高危": 0, "预警": 1, "提示": 2}
    all_issues.sort(key=lambda x: (sev_order.get(x["severity"], 9), x["file"], x["category"]))

    total_high = sum(f["high"] for f in file_summaries)
    total_med = sum(f["medium"] for f in file_summaries)
    total_low = sum(f["low"] for f in file_summaries)
    report_path_str = ""

    if cfg["export_report"] and OPENPYXL_AVAILABLE:
        base_dir = p if is_folder else p.parent
        rep_name = f"{p.name}_体检报告.xlsx" if is_folder else f"{p.stem}_体检报告.xlsx"
        try:
            with tempfile.TemporaryDirectory(prefix=".tchk_", dir=str(base_dir), ignore_cleanup_errors=True) as td:
                tmp_xlsx = Path(td) / "report.xlsx"
                _export_tender_report_xlsx(
                    tmp_xlsx,
                    all_issues,
                    file_summaries,
                    amount_pairs=all_amount_pairs,
                    param_records=all_param_records,
                )
                published = publish_output(tmp_xlsx, base_dir / rep_name)
                report_path_str = str(published)
                bridge.update_terminal(f"[√] 已导出 Excel 体检报告：{published.name}")
        except Exception as rep_err:
            bridge.update_terminal(f"[!] 导出 Excel 报告失败（不影响前端结果展示）：{rep_err}")

    if total_high == 0 and total_med == 0 and total_low == 0:
        msg = f"体检通过（共 {len(file_summaries)} 份文档）：未发现废标风险项"
    else:
        msg = f"体检完成（{len(file_summaries)} 份文档）：高危 {total_high} 项 · 预警 {total_med} 项 · 提示 {total_low} 项"
    if failed_files:
        msg += f"（另有 {len(failed_files)} 份解析失败）"

    return {
        "status": "partial" if failed_files else "success",
        "msg": msg,
        "data": {
            "output_path": report_path_str,
            "file_count": len(file_summaries),
            "high_count": total_high,
            "medium_count": total_med,
            "low_count": total_low,
            "total_issues": len(all_issues),
            "truncated": len(all_issues) > 200,
            "issues": all_issues[:200],
            "file_summaries": file_summaries,
            "amount_pairs": all_amount_pairs[:100],
            "param_records": all_param_records[:150],
        },
    }


# ==============================================================================
# 一键防串标脱敏清理引擎（.docx 纯 OOXML + .pdf 元数据/批注清理）
# ==============================================================================

def _accept_revisions_in_element(root) -> Dict[str, int]:
    """
    在单个 OOXML 故事根元素（body / header / footer / footnotes / endnotes）内执行完整修订接受：
    - 移除被整行删除的 <w:tr>（<w:trPr>/<w:del>）与被删除的 <w:tc>（<w:tcPr>/<w:cellDel>）
    - 展开 <w:ins> 与 <w:moveTo>，移除 <w:del> 与 <w:moveFrom>
    - 清理带作者属性的范围/单元格/格式修订标记（*PrChange / move*RangeStart / cellIns / cellMerge / customXml*Range）
    - 处理段落尾标记删除（<w:pPr>/<w:rPr>/<w:del|moveFrom>）：移除幽灵空段或合并残余内容至下一段
    """
    counts = {"ins": 0, "del": 0, "pr_change": 0}
    if root is None:
        return counts

    unwrap_tags = {qn("w:ins"), qn("w:moveTo")}
    remove_tags = {qn("w:del"), qn("w:moveFrom")} | _RANGE_REV_TAGS | {qn("w:cellIns"), qn("w:cellMerge")}
    p_tag = qn("w:p")
    ppr_tag = qn("w:pPr")
    rpr_tag = qn("w:rPr")
    sectpr_tag = qn("w:sectPr")
    tbl_tag = qn("w:tbl")
    tr_tag = qn("w:tr")
    trpr_tag = qn("w:trPr")
    tc_tag = qn("w:tc")
    tcpr_tag = qn("w:tcPr")
    del_tag = qn("w:del")
    mf_tag = qn("w:moveFrom")
    cell_del_tag = qn("w:cellDel")
    deleted_mark_paras: Set[Any] = set()

    # 1) 预先标记段落尾修订删除的段落（<w:pPr>/<w:rPr>/<w:del|moveFrom>）
    for p_el in root.iter(p_tag):
        ppr = p_el.find(ppr_tag)
        rpr = ppr.find(rpr_tag) if ppr is not None else None
        if rpr is not None and (rpr.find(del_tag) is not None or rpr.find(mf_tag) is not None):
            deleted_mark_paras.add(p_el)

    # 2) 递归深度优先清理：含整行删除/整格删除/内联修订/格式修订
    def _clean_node(parent):
        idx = 0
        while idx < len(parent):
            child = parent[idx]
            tag = child.tag

            # 整行被修订删除的 <w:tr>
            if tag == tr_tag:
                trpr = child.find(trpr_tag)
                if trpr is not None and trpr.find(del_tag) is not None:
                    parent.remove(child)
                    counts["del"] += 1
                    continue

            # 单元格被修订删除的 <w:tc>
            if tag == tc_tag:
                tcpr = child.find(tcpr_tag)
                if tcpr is not None and tcpr.find(cell_del_tag) is not None:
                    parent.remove(child)
                    counts["del"] += 1
                    continue

            if tag in remove_tags:
                parent.remove(child)
                counts["del"] += 1
                continue
            if tag in _PR_CHANGE_TAGS:
                parent.remove(child)
                counts["pr_change"] += 1
                continue

            _clean_node(child)

            # 如果表格所有行均被删空，一并移除空表格
            if tag == tbl_tag and not child.findall(tr_tag):
                parent.remove(child)
                continue
            # 如果行内所有单元格均被删空，移除空行
            if tag == tr_tag and not child.findall(tc_tag):
                parent.remove(child)
                continue

            if tag in unwrap_tags:
                sub_children = list(child)
                parent.remove(child)
                for offset, sc in enumerate(sub_children):
                    parent.insert(idx + offset, sc)
                counts["ins"] += 1
                idx += len(sub_children)
                continue
            idx += 1

    _clean_node(root)

    # 3) 合并或清理段落尾标记被删除的段落（保护含 sectPr 或任意 OOXML 块级容器的唯一段落，防止生成非法空容器 XML）
    must_keep_one_para_parents = {
        tc_tag,
        qn("w:txbxContent"),
        qn("w:hdr"),
        qn("w:ftr"),
        qn("w:footnote"),
        qn("w:endnote"),
        qn("w:body"),
    }

    def _cleanup_deleted_para_marks(parent):
        idx = 0
        while idx < len(parent):
            ch = parent[idx]
            if ch.tag == p_tag and ch in deleted_mark_paras:
                ppr = ch.find(ppr_tag)
                has_sect = ppr is not None and ppr.find(sectpr_tag) is not None
                content_children = [sub for sub in list(ch) if sub.tag != ppr_tag]
                is_sole_container_para = (
                    parent.tag in must_keep_one_para_parents
                    and len(parent.findall(p_tag)) <= 1
                )
                if not has_sect and not is_sole_container_para:
                    if not content_children:
                        parent.remove(ch)
                        continue
                    # 尝试将残余内联内容并入紧邻的下一同级段落
                    if idx + 1 < len(parent) and parent[idx + 1].tag == p_tag:
                        nxt = parent[idx + 1]
                        insert_pos = 1 if (len(nxt) > 0 and nxt[0].tag == ppr_tag) else 0
                        for offset, sub in enumerate(content_children):
                            ch.remove(sub)
                            nxt.insert(insert_pos + offset, sub)
                        parent.remove(ch)
                        continue
            _cleanup_deleted_para_marks(ch)
            idx += 1

    _cleanup_deleted_para_marks(root)
    return counts


def _strip_comments_in_element(root) -> int:
    """移除故事根元素内的批注范围标记与批注引用，并清理因此变空的纯批注 <w:r>。"""
    removed = 0
    if root is None:
        return removed
    r_tag = qn("w:r")
    rpr_tag = qn("w:rPr")

    def _clean(parent):
        nonlocal removed
        idx = 0
        while idx < len(parent):
            ch = parent[idx]
            if ch.tag in _COMMENT_ANCHOR_TAGS:
                parent.remove(ch)
                removed += 1
                continue
            _clean(ch)
            # 若 <w:r> 原先仅包含 <w:commentReference>（可能带 <w:rPr>），清理空 run 避免垃圾节点
            if ch.tag == r_tag:
                remaining_non_rpr = [sub for sub in ch if sub.tag != rpr_tag]
                if not remaining_non_rpr and ch.attrib.get("_quanmo_had_cref") == "1":
                    parent.remove(ch)
                    continue
            idx += 1

    # 预先标记包含 commentReference 的 run
    cref_tag = qn("w:commentReference")
    for r_el in root.iter(r_tag):
        if r_el.find(cref_tag) is not None:
            r_el.set("_quanmo_had_cref", "1")

    _clean(root)

    # 清除临时属性，绝不写入最终 XML
    for r_el in root.iter(r_tag):
        if "_quanmo_had_cref" in r_el.attrib:
            del r_el.attrib["_quanmo_had_cref"]
    return removed


def _postprocess_docx_zip_sanitize(
    src_zip: Path,
    dst_zip: Path,
    clear_metadata: bool,
    accept_revisions: bool,
    remove_comments: bool,
) -> Dict[str, Any]:
    """
    对保存后的 .docx ZIP 执行底层部件清理：
    - 清空 docProps/app.xml 中的 Company / Manager / Template / HyperlinkBase / TotalTime / Application
    - 移除 docProps/custom.xml 与 word/people.xml（作者/协作人员列表）及其关系和 Content_Types 覆盖项
    - 同步清理 word/footnotes.xml 与 word/endnotes.xml 内的修订痕迹及批注引用（避免删除 comments.xml 后悬空引用损坏文档）
    - 当 remove_comments=True 时移除 word/comments*.xml 及其关系与 Content_Types 覆盖项
    """
    stats = {
        "app_cleaned": False,
        "custom_removed": False,
        "comment_parts_removed": 0,
        "note_revisions_cleaned": 0,
        "note_comments_cleaned": 0,
    }
    drop_parts_lower: Set[str] = set()
    if clear_metadata:
        drop_parts_lower.add("docprops/custom.xml")
        drop_parts_lower.add("word/people.xml")

    with zipfile.ZipFile(str(src_zip), "r") as zin:
        all_names = zin.namelist()
        if remove_comments:
            for nm in all_names:
                low = nm.lower()
                if low.startswith("word/comments") and low.endswith(".xml"):
                    drop_parts_lower.add(low)
                    stats["comment_parts_removed"] += 1
                if low.startswith("word/_rels/comments") and low.endswith(".rels"):
                    drop_parts_lower.add(low)

        with zipfile.ZipFile(str(dst_zip), "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                nm = item.filename
                low = nm.lower()
                if low in drop_parts_lower:
                    if low == "docprops/custom.xml":
                        stats["custom_removed"] = True
                    continue

                data = zin.read(nm)
                if clear_metadata and low == "docprops/app.xml":
                    try:
                        ET.register_namespace("", _EP_NS)
                        ET.register_namespace("vt", "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes")
                        root = ET.fromstring(data)
                        drop_app_tags = {"Company", "Manager", "Template", "HyperlinkBase", "TotalTime"}
                        for el in list(root):
                            local = el.tag.split("}")[-1] if "}" in el.tag else el.tag
                            if local in drop_app_tags:
                                root.remove(el)
                                stats["app_cleaned"] = True
                            elif local == "Application" and (el.text or "").strip():
                                el.text = ""
                                stats["app_cleaned"] = True
                        data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                    except Exception:
                        pass
                elif (accept_revisions or remove_comments) and low in ("word/footnotes.xml", "word/endnotes.xml") and parse_xml is not None and lxml_etree is not None:
                    try:
                        n_el = parse_xml(data)
                        if accept_revisions:
                            rc = _accept_revisions_in_element(n_el)
                            stats["note_revisions_cleaned"] += rc["ins"] + rc["del"] + rc["pr_change"]
                        if remove_comments:
                            stats["note_comments_cleaned"] += _strip_comments_in_element(n_el)
                        data = lxml_etree.tostring(n_el, xml_declaration=True, encoding="UTF-8", standalone=True)
                    except Exception:
                        pass
                elif low == "[content_types].xml" and (clear_metadata or remove_comments):
                    try:
                        ET.register_namespace("", _CT_NS)
                        ct_root = ET.fromstring(data)
                        for ov in list(ct_root.findall(f"{{{_CT_NS}}}Override")):
                            pn = (ov.get("PartName") or "").lstrip("/").lower()
                            if pn in drop_parts_lower:
                                ct_root.remove(ov)
                        data = ET.tostring(ct_root, encoding="utf-8", xml_declaration=True)
                    except Exception:
                        pass
                elif low.endswith(".rels") and (clear_metadata or remove_comments):
                    try:
                        ET.register_namespace("", _REL_NS)
                        rel_root = ET.fromstring(data)
                        changed = False
                        for rel in list(rel_root.findall(f"{{{_REL_NS}}}Relationship")):
                            tgt = (rel.get("Target") or "").replace("\\", "/").lstrip("/").lower()
                            rtype = (rel.get("Type") or "").lower()
                            if clear_metadata and (
                                tgt == "docprops/custom.xml"
                                or "custom-properties" in rtype
                                or tgt in ("people.xml", "word/people.xml")
                                or "/people" in rtype
                            ):
                                rel_root.remove(rel)
                                changed = True
                            elif remove_comments and ("comments" in rtype or re.match(r"^(?:word/)?comments[^/]*\.xml$", tgt, re.IGNORECASE)):
                                rel_root.remove(rel)
                                changed = True
                        if changed:
                            data = ET.tostring(rel_root, encoding="utf-8", xml_declaration=True)
                    except Exception:
                        pass

                new_info = zipfile.ZipInfo(nm, date_time=item.date_time)
                new_info.compress_type = zipfile.ZIP_DEFLATED
                zout.writestr(new_info, data)

    return stats


def _sanitize_single_docx(src_docx: Path, dst_docx: Path, cfg: Dict[str, Any]) -> Dict[str, Any]:
    doc = _open_docx_safe(src_docx)
    clear_meta = cfg["clear_metadata"]
    accept_rev = cfg["accept_revisions"]
    rm_comments = cfg["remove_comments"]

    rev_total = 0
    comment_anchors = 0

    if clear_meta:
        cp = doc.core_properties
        for attr in ("author", "last_modified_by", "title", "subject", "keywords", "comments", "category", "content_status", "version", "identifier"):
            try:
                setattr(cp, attr, "")
            except Exception:
                pass
        try:
            cp.revision = 1
        except Exception:
            pass

    # 关闭 settings.xml 中的修订追踪开关，避免后续打开编辑立即产生新修订
    if accept_rev:
        try:
            settings_el = doc.settings.element
            for tr in list(settings_el.findall(qn("w:trackRevisions"))):
                settings_el.remove(tr)
        except Exception:
            pass

    # 仅清理正文与已存在的页眉/页脚，绝不懒创建空白页眉/页脚部件
    story_roots = [doc.element.body] + [el for _, el in _iter_existing_hf_elements(doc)]
    for root in story_roots:
        if accept_rev:
            rc = _accept_revisions_in_element(root)
            rev_total += rc["ins"] + rc["del"] + rc["pr_change"]
        if rm_comments:
            comment_anchors += _strip_comments_in_element(root)

    with tempfile.TemporaryDirectory(prefix=".san_docx_", dir=str(dst_docx.parent), ignore_cleanup_errors=True) as td:
        mid_docx = Path(td) / "mid.docx"
        doc.save(str(mid_docx))
        zstats = _postprocess_docx_zip_sanitize(mid_docx, dst_docx, clear_meta, accept_rev, rm_comments)

    return {
        "revisions_cleaned": rev_total + zstats["note_revisions_cleaned"],
        "comments_cleaned": comment_anchors + zstats["comment_parts_removed"] + zstats["note_comments_cleaned"],
        "metadata_cleaned": clear_meta,
    }


def _sanitize_single_pdf(src_pdf: Path, dst_pdf: Path, cfg: Dict[str, Any]) -> Dict[str, Any]:
    clear_meta = cfg["clear_metadata"]
    rm_annots = cfg["remove_pdf_annotations"]
    removed_annots = 0

    with fitz.open(str(src_pdf)) as doc:
        if getattr(doc, "needs_pass", False):
            raise ValueError("PDF 已加密，请先使用「PDF 权限解密」解除限制后再脱敏")

        if clear_meta:
            doc.set_metadata({
                "title": "",
                "author": "",
                "subject": "",
                "keywords": "",
                "creator": "",
                "producer": "",
                "creationDate": "",
                "modDate": "",
            })
            try:
                doc.del_xml_metadata()
            except Exception:
                pass

        if rm_annots:
            for page in doc:
                if bridge.is_cancelled():
                    raise InterruptedError("任务已由用户中止")
                to_del = []
                for annot in (page.annots() or []):
                    atype = annot.type[1] if annot.type and len(annot.type) > 1 else ""
                    if atype in _PDF_REVIEW_ANNOT_TYPES:
                        to_del.append(annot)
                for annot in to_del:
                    try:
                        page.delete_annot(annot)
                        removed_annots += 1
                    except Exception:
                        pass

        try:
            doc.save(str(dst_pdf), garbage=4, deflate=True, clean=False)
        except Exception:
            doc.save(str(dst_pdf), deflate=True)

    return {
        "revisions_cleaned": 0,
        "comments_cleaned": removed_annots,
        "metadata_cleaned": clear_meta,
    }


def _normalize_sanitize_config(config: Optional[Dict[str, Any]]) -> Dict[str, Any]:
    raw = config if isinstance(config, dict) else {}
    return {
        "clear_metadata": _parse_bool(raw.get("clear_metadata"), True),
        "accept_revisions": _parse_bool(raw.get("accept_revisions"), True),
        "remove_comments": _parse_bool(raw.get("remove_comments"), True),
        "remove_pdf_annotations": _parse_bool(raw.get("remove_pdf_annotations"), True),
    }


@bridge.expose
def run_tender_sanitize(target_path: str, config: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    """对单个或文件夹内 .docx / .pdf 执行一键防串标脱敏清理（清空元数据、接受修订、删除批注/审阅注释）。"""
    if not target_path or not str(target_path).strip():
        return {"status": "error", "msg": "请选择要脱敏清理的文档（.docx / .pdf）或文件夹"}

    cfg = _normalize_sanitize_config(config)
    if not any(cfg.values()):
        return {"status": "error", "msg": "请至少勾选 1 项脱敏清理内容"}

    p = Path(str(target_path).strip()).resolve()
    if not p.exists():
        return {"status": "error", "msg": "指定的路径不存在"}

    if p.is_file() and p.suffix.lower() not in (".docx", ".pdf"):
        return {"status": "error", "msg": "脱敏清理支持 .docx 与 .pdf 文档（旧版 .doc 请先转为 .docx）"}

    targets, is_folder = _collect_tender_targets(p, for_sanitize=True)
    if not targets:
        return {"status": "error", "msg": "未找到可脱敏处理的 .docx / .pdf 文档"}

    bridge.update_terminal(f"▶ 启动标书防串标脱敏清理（共 {len(targets)} 份文档）")
    tmp_base = p if is_folder else p.parent
    succeeded = 0
    failed: List[str] = []
    total_rev = 0
    total_cm = 0
    last_published: Optional[Path] = None
    batch_out_dir: Optional[Path] = None

    try:
        with tempfile.TemporaryDirectory(prefix=".tsan_", dir=str(tmp_base), ignore_cleanup_errors=True) as td:
            tmp_dir = Path(td)
            for idx, item in enumerate(targets, 1):
                if bridge.is_cancelled():
                    return {
                        "status": "cancelled",
                        "msg": f"脱敏清理已中止（已完成 {succeeded}/{len(targets)} 份）",
                        "data": {"output_path": str(batch_out_dir or last_published or p)},
                    }
                bridge.update_progress(idx - 1, len(targets), f"脱敏 ({idx}/{len(targets)}): {item.name}")
                bridge.update_terminal(f"[*] 正在脱敏 ({idx}/{len(targets)}): {item.name}")
                ext = item.suffix.lower()
                staged = tmp_dir / f"san_{idx:03d}{ext}"
                try:
                    if ext == ".docx":
                        st = _sanitize_single_docx(item, staged, cfg)
                    else:
                        st = _sanitize_single_pdf(item, staged, cfg)

                    if is_folder:
                        if batch_out_dir is None:
                            batch_out_dir = new_output_directory(p / "已脱敏")
                        desired = batch_out_dir / item.name
                    else:
                        desired = p.parent / f"{item.stem}_已脱敏{ext}"

                    published = publish_output(staged, desired)
                    last_published = published
                    succeeded += 1
                    total_rev += st["revisions_cleaned"]
                    total_cm += st["comments_cleaned"]
                    bridge.update_terminal(
                        f"  └─ [√] {published.name}（已清元数据 · 清理修订 {st['revisions_cleaned']} 处 · 清理批注/注释 {st['comments_cleaned']} 处）"
                    )
                except InterruptedError:
                    return {
                        "status": "cancelled",
                        "msg": f"脱敏清理已中止（已完成 {succeeded}/{len(targets)} 份）",
                        "data": {"output_path": str(batch_out_dir or last_published or p)},
                    }
                except Exception as exc:
                    failed.append(f"{item.name}: {exc}")
                    bridge.update_terminal(f"  └─ [x] 失败 ({item.name}): {exc}")
                    if not is_folder:
                        return {"status": "error", "msg": str(exc)}
                bridge.update_progress(idx, len(targets), f"已完成 {idx}/{len(targets)}")
    except Exception as exc:
        return {"status": "error", "msg": str(exc)}

    if succeeded == 0:
        return {"status": "error", "msg": f"全部脱敏失败：{failed[0] if failed else '未知错误'}"}

    detail = f"已清空底层元数据，清理修订 {total_rev} 处、批注/注释 {total_cm} 处"
    if not is_folder and last_published is not None:
        return {
            "status": "success",
            "msg": f"脱敏完成：{last_published.name}（{detail}）",
            "data": {"output_path": str(last_published), "revisions_cleaned": total_rev, "comments_cleaned": total_cm},
        }
    out_ref = str(batch_out_dir or p)
    if failed:
        return {
            "status": "partial",
            "msg": f"批量脱敏部分完成：成功 {succeeded}/{len(targets)} 份，失败 {len(failed)} 份（{detail}）",
            "data": {"output_path": out_ref},
        }
    return {
        "status": "success",
        "msg": f"批量脱敏完成：共处理 {succeeded} 份（{detail}）-> {batch_out_dir.name if batch_out_dir else p.name}",
        "data": {"output_path": out_ref},
    }
