# -*- coding: utf-8 -*-
"""
PDF 外部超链接相对路径一键修复与断链体检引擎 (core_pdf_link_fix.py)

相比原始独立脚本的全面审计加固与功能升级：
1. 严格保护网页链接 (http/https/mailto/tel/ftp 等) 与 PDF 内部页码跳转 (LINK_GOTO / LINK_NAMED)，
   彻底修复原脚本用 `:` 误伤 https:// 图片/PDF 网址的严重缺陷。
2. 精准按路径段边界匹配目标文件夹（支持自定义目录名、多级相对目录或留空同级目录），
   兼容 file:///、Windows 盘符 C:\\、Acrobat POSIX 盘符 /C/...、UNC 网络路径、相对路径及二次 URL 编码。
3. 严禁将可执行脚本/程序（.exe/.bat/.ps1/.vbs 等）改写为 /Launch 动作；
   支持 PDF 1.7 标准 /Filespec（/F UTF-8 十六进制 + /UF UTF-16BE <FEFF...>），防特殊字符注入并兼容 Acrobat/WPS/福昕。
4. 针对 .pdf 外链可选生成 /GoToR 站内跳转（避免 Acrobat 弹出外部程序安全警告，并保留 #page=N 页码锚点）。
5. 幂等校验：已规范且编码正确的相对链接自动跳过，不重复改写与冗余存盘。
6. 目标文件存在性校验 + 智能子目录重定位（Smart Relocate）：自动定位子目录中的唯一同名文件并标记断链与重名冲突。
7. 默认原文件零覆盖（同目录另存 *_已修链接.pdf 使相对路径即开即用），可选「覆盖原文件名并备份原版至原版PDF备份」模式，
   并支持前置扫描预览与导出着色 Excel 链接体检报告。
"""

from __future__ import annotations

import os
import re
import shutil
import tempfile
import urllib.parse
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


# 网页 / 非本地文件协议（严禁改写为本地相对路径）
_NON_FILE_SCHEMES = (
    "http://",
    "https://",
    "mailto:",
    "tel:",
    "ftp://",
    "ftps://",
    "javascript:",
    "data:",
    "blob:",
    "about:",
    "sms:",
)

# 禁止改写为 /Launch 的高危可执行文件扩展名
_DANGEROUS_EXTS = {
    ".exe", ".bat", ".cmd", ".ps1", ".psm1", ".vbs", ".vbe",
    ".js", ".jse", ".wsf", ".wsh", ".msi", ".msp", ".scr",
    ".com", ".pif", ".lnk", ".hta", ".reg", ".dll", ".cpl", ".jar",
}

# 默认允许修复为本地相对路径的安全附件/图片/文档扩展名
_ALLOWED_EXTS = {
    # 图像
    ".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".tiff", ".webp", ".svg",
    # 文档
    ".pdf", ".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx", ".txt", ".rtf", ".csv",
    # 音视频与压缩包
    ".mp4", ".mov", ".avi", ".mkv", ".mp3", ".wav", ".zip", ".rar", ".7z",
}

_WIN_DRIVE_RE = re.compile(r"^[A-Za-z]:[\\/]")
_POSIX_DRIVE_RE = re.compile(r"^/[A-Za-z]/")
_UNC_PATH_RE = re.compile(r"^//[^/]+/[^/]+")
_PAGE_FRAG_RE = re.compile(r"(?:^|[&#])page=(\d+)", re.IGNORECASE)
_FIXED_OUTPUT_RE = re.compile(r"_已修链接(?: \(\d+\))?$", re.IGNORECASE)
_CONTROL_CHAR_RE = re.compile(r"[\x00-\x1f\x7f]")
_XML_ILLEGAL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
_ILLEGAL_FOLDER_CHARS_RE = re.compile(r'[\x00-\x1f<>:"|?*]')

BACKUP_DIR_NAME = "原版PDF备份"
_MAX_INDEX_FILES = 20000
_MAX_INDEX_DEPTH = 4
_MAX_PREVIEW_ITEMS = 300


def _natural_key(name: str):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", name)]


def _sanitize_xml(text: Any) -> str:
    return _XML_ILLEGAL_RE.sub("", str(text or ""))


def _to_pdf_utf16_hex(text: str) -> str:
    """将路径转换为 PDF 1.7 /UF 标准的 UTF-16BE 十六进制字符串 (<FEFF...>)。"""
    return "<FEFF" + text.encode("utf-16-be").hex().upper() + ">"


def _to_pdf_utf8_hex(text: str) -> str:
    """将路径转换为无转义风险的 UTF-8/ASCII 十六进制字节串，供 /Filespec /F 键使用。"""
    return "<" + text.encode("utf-8").hex().upper() + ">"


def _safe_unquote(raw: str) -> str:
    """安全解码 URL 百分号编码（最多两轮以兼容 Office 导出二次编码），不破坏普通 % 字符。"""
    cur = raw
    for _ in range(2):
        nxt = urllib.parse.unquote(cur)
        if nxt == cur:
            break
        cur = nxt
    return cur


def _normalize_target_folder(target_folder: Optional[str]) -> Tuple[str, List[str]]:
    raw = str(target_folder if target_folder is not None else "商品图片").strip()
    if not raw:
        return "", []
    if _ILLEGAL_FOLDER_CHARS_RE.search(raw):
        raise ValueError("目标相对目录名称包含非法字符（不可包含 : * ? \" < > | 或控制字符）")
    norm = raw.replace("\\", "/").strip("/")
    segs = [s.strip() for s in norm.split("/") if s.strip() and s.strip() != "."]
    if any(s == ".." for s in segs):
        raise ValueError("目标相对目录不可包含上级目录跳转 (..)")
    return "/".join(segs), segs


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


_PDF_LINK_ANNOT_TYPE = getattr(fitz, "PDF_ANNOT_LINK", 1)
_GOTOR_DEST_PAGE_RE = re.compile(r"^\[\s*(\d+)\b")


def _xref_get_str(doc: fitz.Document, xref: int, key: str) -> str:
    """使用 MuPDF 原生解析读取嵌套 PDF 字典键的字符串值（自动解 UTF-16BE / 转义 / 间接引用）。"""
    try:
        ktype, kval = doc.xref_get_key(xref, key)
        if ktype == "string" and kval is not None:
            return str(kval)
    except Exception:
        pass
    return ""


def _parse_link_action(doc: fitz.Document, xref: int) -> Tuple[str, str, int]:
    """
    通过 MuPDF 原生字典解析读取单个 Link 注释的外部动作信息，彻底规避 page.get_links()
    在含 /Win 动作时整页 xref 丢失为 0 的底层缺陷。
    返回 (action_name: 'URI'|'Launch'|'GoToR'|'INTERNAL', raw_path, explicit_page_idx)。
    """
    try:
        s_type, s_val = doc.xref_get_key(xref, "A/S")
    except Exception:
        return "INTERNAL", "", 0

    if s_type != "name" or not s_val:
        return "INTERNAL", "", 0

    act = str(s_val).lstrip("/")
    if act == "URI":
        uri = _xref_get_str(doc, xref, "A/URI").strip()
        return "URI", uri, 0

    if act in ("Launch", "GoToR"):
        # 优先读取标准 /Filespec 的 Unicode /UF，其次 /F，其次直接字符串 /A/F，最后兼容旧版 /A/Win/F
        raw_path = (
            _xref_get_str(doc, xref, "A/F/UF").strip()
            or _xref_get_str(doc, xref, "A/F/F").strip()
            or _xref_get_str(doc, xref, "A/F").strip()
            or _xref_get_str(doc, xref, "A/Win/F").strip()
        )
        page_idx = 0
        if act == "GoToR":
            try:
                d_type, d_val = doc.xref_get_key(xref, "A/D")
                if d_type == "array" and d_val:
                    m = _GOTOR_DEST_PAGE_RE.match(str(d_val).strip())
                    if m:
                        page_idx = max(0, int(m.group(1)))
            except Exception:
                pass
        return act, raw_path, page_idx

    return "INTERNAL", "", 0


def _extract_relative_candidate(
    raw_str: str,
    target_segs: List[str],
    search_base_dir: Optional[Path] = None,
) -> Tuple[Optional[str], int, str]:
    """
    分析单条外部链接路径，返回 (目标相对POSIX路径或None, 可选PDF目标0基页码, 分类原因):
    - 网页链接返回 (None, 0, "web")
    - 高危可执行文件返回 (None, 0, "dangerous")
    - 非支持扩展名或无效路径返回 (None, 0, "skip")
    - 可修复本地文件链接返回 (rel_path, page_idx, "ok")
    """
    if not raw_str:
        return None, 0, "skip"

    stripped = raw_str.strip()
    low = stripped.lower()
    if any(low.startswith(scheme) for scheme in _NON_FILE_SCHEMES) or low.startswith("www."):
        return None, 0, "web"

    is_file_uri = low.startswith("file:")
    work = stripped
    page_idx = 0

    if is_file_uri:
        # 剥离 file://localhost/、file:/// 或 file://
        if low.startswith("file://localhost/"):
            work = stripped[len("file://localhost/"):]
        elif low.startswith("file:///"):
            work = stripped[len("file:///"):]
        elif low.startswith("file://"):
            # 可能是 UNC: file://server/share/path
            work = "//" + stripped[len("file://"):]
        else:
            work = stripped[len("file:"):].lstrip("/")

    # 仅当末尾 # 片段不含路径分隔符且 # 前已是合法附件后缀时，才视为 URL 片段（保护 1#楼、1#机组.jpg、C#手册.pdf）
    if "#" in work:
        base_part, frag_part = work.rsplit("#", 1)
        if "/" not in frag_part and "\\" not in frag_part:
            base_ext = Path(_safe_unquote(base_part).strip()).suffix.lower()
            if base_ext in _ALLOWED_EXTS:
                pm = _PAGE_FRAG_RE.search(frag_part)
                if pm:
                    try:
                        page_idx = max(0, int(pm.group(1)) - 1)
                    except ValueError:
                        page_idx = 0
                work = base_part
    if is_file_uri and "?" in work:
        work = work.split("?", 1)[0]

    decoded = _safe_unquote(work).strip()
    if not decoded or _CONTROL_CHAR_RE.search(decoded):
        return None, 0, "skip"

    # 再次防御解码后暴露的网页协议或无协议 www 网址
    dec_low = decoded.lower()
    if any(dec_low.startswith(scheme) for scheme in _NON_FILE_SCHEMES) or dec_low.startswith("www."):
        return None, 0, "web"

    norm = decoded.replace("\\", "/")
    # MuPDF 解析 file:///C:/... 后常在 link["file"] 中保留前导斜杠 "/C:/..."
    if re.match(r"^/[A-Za-z]:/", norm):
        norm = norm[1:]
        is_file_uri = True

    # 识别常见本机路径特征（含 Windows C:/...、Acrobat POSIX /C/...、UNC //server/share、任何绝对前导 /、相对 ../）
    is_win_drive = bool(_WIN_DRIVE_RE.match(norm))
    is_posix_drive = bool(_POSIX_DRIVE_RE.match(norm))
    is_unc = bool(_UNC_PATH_RE.match(norm))
    is_abs_posix = norm.startswith("/")
    is_parent_rel = norm.startswith("../") or norm.startswith("./")
    is_local_hint = (
        is_file_uri
        or is_win_drive
        or is_posix_drive
        or is_unc
        or is_abs_posix
        or is_parent_rel
    )

    # 切分路径段（过滤空段与 '.'）
    raw_parts = [p for p in norm.split("/") if p and p != "."]
    if not raw_parts:
        return None, 0, "skip"

    filename = raw_parts[-1]
    if filename in (".", "..") or ":" in filename:
        return None, 0, "skip"

    ext = Path(filename).suffix.lower()
    if not ext:
        return None, 0, "skip"
    if ext in _DANGEROUS_EXTS:
        return None, 0, "dangerous"
    if ext not in _ALLOWED_EXTS:
        return None, 0, "skip"

    # 1) 优先按精确路径段匹配 target_segs（取最后一次出现，防止父目录重名截断）
    if target_segs:
        t_len = len(target_segs)
        t_low = [s.lower() for s in target_segs]
        parts_low = [p.lower() for p in raw_parts]
        match_start = -1
        for i in range(0, len(raw_parts) - t_len):
            # 要求匹配段后面至少还有 1 个文件名段，且后续段不含 ".."
            if parts_low[i:i + t_len] == t_low:
                tail = raw_parts[i + t_len:]
                if tail and all(seg != ".." for seg in tail):
                    match_start = i
        if match_start >= 0:
            tail = raw_parts[match_start + t_len:]
            rel = "/".join(target_segs + tail)
            return rel, page_idx, "ok"

        # 未命中目录名，但属于本机绝对路径/file URI/上级相对路径 -> 归入 target_folder/文件名
        if is_local_hint:
            rel = "/".join(target_segs + [filename])
            return rel, page_idx, "ok"

        # 裸文件名（无目录前缀）也作为候选归入 target_folder/文件名
        if len(raw_parts) == 1:
            rel = "/".join(target_segs + [filename])
            return rel, page_idx, "ok"

        # 其余非本机绝对路径的已有相对子目录（例如 "附件/xxx.jpg"）保持不强改，除非不含 ..
        if all(seg != ".." for seg in raw_parts):
            return "/".join(raw_parts), page_idx, "ok"
        return None, 0, "skip"

    # 2) target_folder 留空（相对 PDF 同级目录）
    # 以 ./ 开头的同级相对路径直接保留子目录结构（不按 Path.cwd() 误解析）
    if norm.startswith("./") and not (is_file_uri or is_win_drive or is_posix_drive or is_unc):
        if all(seg != ".." for seg in raw_parts):
            return "/".join(raw_parts), page_idx, "ok"
        return None, 0, "skip"

    if is_local_hint:
        # 尝试相对于 search_base_dir 计算相对路径（若真实落在该目录下）
        if search_base_dir is not None:
            cand_abs = norm
            if is_posix_drive:
                cand_abs = f"{norm[1]}:/{norm[3:]}"
            try:
                p_abs = Path(cand_abs).resolve()
                rel_to_base = p_abs.relative_to(search_base_dir.resolve())
                rel_posix = rel_to_base.as_posix()
                if rel_posix and not rel_posix.startswith(".."):
                    return rel_posix, page_idx, "ok"
            except Exception:
                pass
        return filename, page_idx, "ok"

    if all(seg != ".." for seg in raw_parts):
        return "/".join(raw_parts), page_idx, "ok"
    return None, 0, "skip"


class _DirFileIndex:
    """惰性按需索引目标目录内文件名 -> 相对路径列表，用于存在性校验与子目录唯一同名自动重定位。"""

    def __init__(self, base_dir: Path, target_segs: List[str]):
        self.base_dir = base_dir
        self.target_segs = target_segs
        self.search_root = base_dir.joinpath(*target_segs) if target_segs else base_dir
        self.root_exists = self.search_root.is_dir()
        self._built = False
        self._by_name: Dict[str, List[str]] = {}

    def _ensure_built(self) -> None:
        if self._built:
            return
        self._built = True
        if not self.root_exists:
            return
        count = 0
        base_resolved = self.base_dir.resolve()
        root_resolved = self.search_root.resolve()
        root_depth = len(root_resolved.parts)
        for dirpath, dirnames, filenames in os.walk(str(root_resolved)):
            cur = Path(dirpath)
            depth = len(cur.parts) - root_depth
            # 跳过备份目录和隐藏目录，限制深度防止误选盘符根目录卡死
            dirnames[:] = [
                d for d in dirnames
                if d != BACKUP_DIR_NAME and not d.startswith(".")
            ] if depth < _MAX_INDEX_DEPTH else []
            for fn in filenames:
                if fn.startswith("~$"):
                    continue
                count += 1
                if count > _MAX_INDEX_FILES:
                    return
                try:
                    rel = (cur / fn).resolve().relative_to(base_resolved).as_posix()
                except Exception:
                    continue
                self._by_name.setdefault(fn.lower(), []).append(rel)

    def verify_or_relocate(self, rel_path: str, auto_relocate: bool) -> Tuple[str, str, str]:
        """
        返回 (最终相对路径, 状态码, 提示说明):
        - exists: 目标文件已存在
        - relocated: 目标路径不存在，但在子目录找到唯一同名文件并自动重定位
        - ambiguous: 存在多个同名候选，保留原相对路径并预警
        - missing: 目标目录存在但未找到该文件（断链）
        - unchecked: 本机未找到目标文件夹，跳过存在性校验
        """
        direct = self.base_dir / Path(*rel_path.split("/"))
        if direct.is_file():
            return rel_path, "exists", "目标文件存在"

        if not self.root_exists:
            return rel_path, "unchecked", f"当前目录未发现「{'/'.join(self.target_segs) or self.base_dir.name}」，仅改写路径"

        if not auto_relocate:
            return rel_path, "missing", "目标文件不存在（断链）"

        self._ensure_built()
        fname = rel_path.rsplit("/", 1)[-1].lower()
        hits = self._by_name.get(fname, [])
        if len(hits) == 1:
            return hits[0], "relocated", f"已自动重定位至子目录: {hits[0]}"
        if len(hits) > 1:
            return rel_path, "ambiguous", f"目录下存在 {len(hits)} 个同名文件，未自动猜测"
        return rel_path, "missing", "目标文件不存在（断链）"


def _build_pdf_action_dict(rel_path: str, use_gotor: bool, page_idx: int = 0) -> Tuple[str, str]:
    """构造标准 PDF 1.7 /Filespec 动作字典（同时写 /F UTF-8 与 /UF UTF-16BE），返回 (action_type, pdf_dict_str)。"""
    f_hex = _to_pdf_utf8_hex(rel_path)
    uf_hex = _to_pdf_utf16_hex(rel_path)
    if use_gotor and Path(rel_path).suffix.lower() == ".pdf":
        p_i = max(0, int(page_idx))
        action_dict = (
            f"<< /Type /Action /S /GoToR "
            f"/F << /Type /Filespec /F {f_hex} /UF {uf_hex} >> "
            f"/D [ {p_i} /Fit ] /NewWindow true >>"
        )
        return "GoToR", action_dict

    action_dict = (
        f"<< /Type /Action /S /Launch "
        f"/F << /Type /Filespec /F {f_hex} /UF {uf_hex} >> >>"
    )
    return "Launch", action_dict


def _is_link_already_compliant(
    doc: fitz.Document,
    xref: int,
    raw_path: str,
    target_rel: str,
    target_action: str,
) -> bool:
    """判断现有链接是否已完全符合目标相对路径、目标动作类型与 Unicode /UF 编码（保证幂等）。"""
    # 严禁将带前导 /、\ 或 file: 协议的链接误判为已规范相对路径
    if not raw_path or raw_path.startswith(("/", "\\")) or raw_path.lower().startswith("file:"):
        return False
    if raw_path != target_rel:
        return False
    try:
        s_type, s_val = doc.xref_get_key(xref, "A/S")
        if s_type != "name" or str(s_val).lstrip("/") != target_action:
            return False
        win_type, _ = doc.xref_get_key(xref, "A/Win")
        if win_type != "null":
            return False
        # 必须为标准 /Filespec 字典（含 /F 与 /UF）
        f_val = _xref_get_str(doc, xref, "A/F/F")
        uf_val = _xref_get_str(doc, xref, "A/F/UF")
        if f_val != target_rel or uf_val != target_rel:
            return False
    except Exception:
        return False
    return True


def _collect_target_pdfs(
    target_path: str,
    recursive: bool,
    skip_fixed_suffix: bool,
) -> Tuple[List[Path], bool, Path]:
    p = Path(str(target_path or "").strip()).resolve()
    if not p.exists():
        raise FileNotFoundError(f"路径不存在: {p}")
    if p.is_file():
        if p.suffix.lower() != ".pdf":
            raise ValueError("仅支持处理 PDF 文件或包含 PDF 的文件夹")
        return [p], True, p.parent

    pdfs: List[Path] = []
    if recursive:
        for dirpath, dirnames, filenames in os.walk(str(p)):
            dirnames[:] = sorted(
                [d for d in dirnames if d != BACKUP_DIR_NAME and not d.startswith(".")],
                key=_natural_key,
            )
            cur = Path(dirpath)
            for fn in sorted(filenames, key=_natural_key):
                if not fn.lower().endswith(".pdf") or fn.startswith("~$"):
                    continue
                fp = cur / fn
                if skip_fixed_suffix and _FIXED_OUTPUT_RE.search(fp.stem):
                    continue
                pdfs.append(fp)
    else:
        for child in sorted(p.iterdir(), key=lambda x: _natural_key(x.name)):
            if not child.is_file() or child.suffix.lower() != ".pdf" or child.name.startswith("~$"):
                continue
            if skip_fixed_suffix and _FIXED_OUTPUT_RE.search(child.stem):
                continue
            pdfs.append(child)
    return pdfs, False, p


def _process_single_pdf(
    pdf_path: Path,
    target_segs: List[str],
    *,
    dry_run: bool,
    in_place_backup: bool,
    pdf_use_gotor: bool,
    auto_relocate: bool,
    dir_index_cache: Dict[str, _DirFileIndex],
    search_base_override: Optional[Path] = None,
) -> Dict[str, Any]:
    """扫描或修复单个 PDF 文件内的所有外部文件链接。"""
    base_dir = search_base_override if search_base_override is not None else pdf_path.parent
    idx_key = str(base_dir.resolve()).lower()
    dir_index = dir_index_cache.get(idx_key)
    if dir_index is None:
        dir_index = _DirFileIndex(base_dir, target_segs)
        dir_index_cache[idx_key] = dir_index

    records: List[Dict[str, Any]] = []
    counts = {
        "total_links": 0,
        "fixable": 0,
        "fixed": 0,
        "already_ok": 0,
        "relocated": 0,
        "missing": 0,
        "ambiguous": 0,
        "unchecked": 0,
        "web_skipped": 0,
        "internal_skipped": 0,
        "dangerous_skipped": 0,
    }
    output_path: Optional[Path] = None
    backup_path: Optional[Path] = None

    tmp_dir_obj: Optional[tempfile.TemporaryDirectory] = None
    tmp_out: Optional[Path] = None
    saved_tmp = False

    try:
        with fitz.open(str(pdf_path)) as doc:
            if getattr(doc, "needs_pass", False):
                raise ValueError("PDF 受打开密码保护，请先使用「PDF 权限解密」解除限制")

            for p_idx in range(len(doc)):
                if bridge.is_cancelled():
                    raise InterruptedError("任务已由用户中止")
                page = doc[p_idx]
                link_xrefs = [
                    ax[0] for ax in (page.annot_xrefs() or [])
                    if len(ax) >= 2 and ax[1] == _PDF_LINK_ANNOT_TYPE and ax[0] > 0
                ]
                for xref in link_xrefs:
                    counts["total_links"] += 1
                    act_name, raw_path, explicit_page = _parse_link_action(doc, xref)
                    if act_name == "INTERNAL":
                        counts["internal_skipped"] += 1
                        continue

                    rel_cand, tgt_page_idx, reason = _extract_relative_candidate(
                        raw_path, target_segs, search_base_dir=base_dir
                    )
                    if reason == "web":
                        counts["web_skipped"] += 1
                        continue
                    if reason == "dangerous":
                        counts["dangerous_skipped"] += 1
                        records.append({
                            "file": pdf_path.name,
                            "page": p_idx + 1,
                            "action": "SKIP",
                            "op_state": "blocked",
                            "raw_path": raw_path,
                            "new_path": "",
                            "target_status": "dangerous",
                            "note": "已拦截可执行程序链接（安全保护）",
                        })
                        continue
                    if not rel_cand:
                        continue

                    # 若原链接本身是 /GoToR 且带有显式目标页码，保留其目标页码
                    if tgt_page_idx == 0 and act_name == "GoToR" and explicit_page > 0:
                        tgt_page_idx = explicit_page

                    final_rel, tgt_status, note = dir_index.verify_or_relocate(rel_cand, auto_relocate)
                    if tgt_status == "relocated":
                        counts["relocated"] += 1
                    elif tgt_status == "missing":
                        counts["missing"] += 1
                    elif tgt_status == "ambiguous":
                        counts["ambiguous"] += 1
                    elif tgt_status == "unchecked":
                        counts["unchecked"] += 1

                    action_type, action_dict = _build_pdf_action_dict(final_rel, pdf_use_gotor, tgt_page_idx)
                    already_ok = _is_link_already_compliant(doc, xref, raw_path, final_rel, action_type)

                    if already_ok:
                        counts["already_ok"] += 1
                        op_state = "already_ok"
                    else:
                        counts["fixable"] += 1
                        op_state = "fixable"
                        if not dry_run:
                            doc.xref_set_key(xref, "A", action_dict)
                            counts["fixed"] += 1
                            op_state = "fixed"

                    records.append({
                        "file": pdf_path.name,
                        "page": p_idx + 1,
                        "action": action_type,
                        "op_state": op_state,
                        "raw_path": raw_path,
                        "new_path": final_rel,
                        "target_status": tgt_status,
                        "note": note,
                    })

            # 仅在非只读且确实发生修改时才延迟创建临时目录，确保只读扫描绝不触碰磁盘
            if not dry_run and counts["fixed"] > 0:
                tmp_dir_obj = tempfile.TemporaryDirectory(
                    prefix=".pdflinkfix_", dir=str(pdf_path.parent), ignore_cleanup_errors=True
                )
                tmp_out = Path(tmp_dir_obj.name) / pdf_path.name
                try:
                    doc.save(str(tmp_out), garbage=2, deflate=True)
                except Exception:
                    doc.save(str(tmp_out))
                saved_tmp = True

        # 已离开 fitz.open 上下文，文件句柄彻底释放后再执行发布或原地原子替换
        if saved_tmp and tmp_out is not None:
            if not tmp_out.is_file() or tmp_out.stat().st_size == 0:
                raise RuntimeError("保存修复后的 PDF 失败（输出文件为空）")

            if in_place_backup:
                backup_dir = pdf_path.parent / BACKUP_DIR_NAME
                backup_dir.mkdir(parents=True, exist_ok=True)
                bp = backup_dir / pdf_path.name
                if not bp.exists():
                    shutil.copy2(pdf_path, bp)
                backup_path = bp
                os.replace(str(tmp_out), str(pdf_path))
                output_path = pdf_path
            else:
                desired = pdf_path.with_name(f"{pdf_path.stem}_已修链接.pdf")
                output_path = publish_output(tmp_out, desired)
    finally:
        if tmp_dir_obj is not None:
            tmp_dir_obj.cleanup()

    return {
        "file": pdf_path.name,
        "counts": counts,
        "records": records,
        "output_path": str(output_path) if output_path else "",
        "backup_path": str(backup_path) if backup_path else "",
        "folder_exists": dir_index.root_exists,
    }


def _safe_excel_text(text: Any) -> str:
    """清理 XML 非法控制字符并防范 Excel 公式注入（禁止以 =/+/-/@ 开头的原链接被解析为公式）。"""
    cleaned = _sanitize_xml(text)
    if cleaned and cleaned[0] in ("=", "+", "-", "@", "\t", "\r"):
        return "'" + cleaned
    return cleaned


def _export_excel_report(records: Sequence[Dict[str, Any]], report_dir: Path, stem: str) -> Optional[Path]:
    if not OPENPYXL_AVAILABLE:
        return None
    wb = openpyxl.Workbook()
    try:
        ws = wb.active
        ws.title = "PDF超链接修复报告"

        headers = ["文件名", "页码", "处理状态", "动作类型", "原链接路径", "修复后相对路径", "目标校验状态", "说明"]
        ws.append(headers)

        header_fill = PatternFill("solid", fgColor="1E293B")
        header_font = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
        for col_idx in range(1, len(headers) + 1):
            c = ws.cell(1, col_idx)
            c.fill = header_fill
            c.font = header_font
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        status_labels = {
            "exists": ("已存在", "DCFCE7", "166534"),
            "relocated": ("已智能重定位", "DBEAFE", "1E40AF"),
            "missing": ("目标缺失(断链)", "FEE2E2", "991B1B"),
            "ambiguous": ("同名冲突", "FEF3C7", "92400E"),
            "unchecked": ("未发现目标目录", "F1F5F9", "475569"),
            "dangerous": ("高危已拦截", "FEE2E2", "991B1B"),
        }
        op_labels = {
            "fixed": "已修复",
            "fixable": "待修复",
            "already_ok": "已规范",
            "blocked": "安全拦截",
        }

        body_font = Font(name="Microsoft YaHei", size=9.5)
        for r_idx, rec in enumerate(records, 2):
            st_lbl, bg_hex, fg_hex = status_labels.get(
                rec.get("target_status", ""), ("未知", "FFFFFF", "1E293B")
            )
            row_vals = [
                _safe_excel_text(rec.get("file", "")),
                rec.get("page", ""),
                op_labels.get(rec.get("op_state", ""), "已跳过"),
                _safe_excel_text(rec.get("action", "")),
                _safe_excel_text(rec.get("raw_path", "")),
                _safe_excel_text(rec.get("new_path", "")),
                st_lbl,
                _safe_excel_text(rec.get("note", "")),
            ]
            for c_i, val in enumerate(row_vals, 1):
                cell = ws.cell(r_idx, c_i, val)
                if isinstance(val, str):
                    cell.data_type = "s"
                cell.font = body_font
                cell.alignment = Alignment(
                    horizontal="center" if c_i in (2, 3, 4, 7) else "left",
                    vertical="center",
                    wrap_text=True,
                )
                if c_i == 7:
                    cell.fill = PatternFill("solid", fgColor=bg_hex)
                    cell.font = Font(name="Microsoft YaHei", size=9.5, bold=True, color=fg_hex)

        col_widths = [24, 8, 12, 11, 44, 34, 16, 28]
        for i, w in enumerate(col_widths, 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
        ws.freeze_panes = "A2"

        desired = report_dir / f"{stem}_PDF超链接报告.xlsx"
        with tempfile.TemporaryDirectory(prefix=".linkrep_", dir=str(report_dir), ignore_cleanup_errors=True) as td:
            tmp_xlsx = Path(td) / desired.name
            wb.save(str(tmp_xlsx))
            return publish_output(tmp_xlsx, desired)
    finally:
        try:
            wb.close()
        except Exception:
            pass


@bridge.expose
def scan_pdf_links(
    target_path: str,
    target_folder: str = "商品图片",
    recursive: bool = False,
    pdf_use_gotor: bool = True,
    auto_relocate: bool = True,
) -> Dict[str, Any]:
    """只读预扫描 PDF 外部链接，展示待修复项、子目录自动重定位结果与断链风险，不修改任何文件。"""
    try:
        folder_norm, target_segs = _normalize_target_folder(target_folder)
        rec_flag = _parse_bool(recursive, False)
        gotor_flag = _parse_bool(pdf_use_gotor, True)
        reloc_flag = _parse_bool(auto_relocate, True)

        pdfs, is_single, root_dir = _collect_target_pdfs(target_path, rec_flag, skip_fixed_suffix=True)
        if not pdfs:
            return {"status": "error", "msg": "未找到可扫描的 PDF 文件"}

        dir_index_cache: Dict[str, _DirFileIndex] = {}
        totals = {
            "files": len(pdfs),
            "total_links": 0,
            "fixable": 0,
            "already_ok": 0,
            "relocated": 0,
            "missing": 0,
            "ambiguous": 0,
            "unchecked": 0,
            "web_skipped": 0,
            "internal_skipped": 0,
            "dangerous_skipped": 0,
        }
        all_records: List[Dict[str, Any]] = []
        failed_files: List[str] = []

        for idx, pdf_path in enumerate(pdfs, 1):
            if bridge.is_cancelled():
                return {"status": "cancelled", "msg": "链接扫描已由用户中止"}
            try:
                res = _process_single_pdf(
                    pdf_path,
                    target_segs,
                    dry_run=True,
                    in_place_backup=False,
                    pdf_use_gotor=gotor_flag,
                    auto_relocate=reloc_flag,
                    dir_index_cache=dir_index_cache,
                )
            except InterruptedError:
                return {"status": "cancelled", "msg": "链接扫描已由用户中止"}
            except Exception as exc:
                failed_files.append(f"{pdf_path.name}: {exc}")
                if is_single:
                    return {"status": "error", "msg": str(exc)}
                continue

            for k in totals:
                if k in res["counts"]:
                    totals[k] += res["counts"][k]
            all_records.extend(res["records"])

        if len(failed_files) == len(pdfs):
            return {"status": "error", "msg": failed_files[0]}

        summary_msg = (
            f"扫描 {len(pdfs)} 份 PDF：待修复 {totals['fixable']} 处，"
            f"已规范 {totals['already_ok']} 处，"
            f"断链/缺失 {totals['missing']} 处"
        )
        if totals["relocated"] > 0:
            summary_msg += f"，自动重定位 {totals['relocated']} 处"

        return {
            "status": "partial" if failed_files else "success",
            "msg": summary_msg,
            "data": {
                "target_folder": folder_norm,
                "summary": totals,
                "items": all_records[:_MAX_PREVIEW_ITEMS],
                "truncated": len(all_records) > _MAX_PREVIEW_ITEMS,
                "total_items": len(all_records),
                "failed": failed_files,
            },
        }
    except Exception as exc:
        return {"status": "error", "msg": str(exc)}


@bridge.expose
def run_pdf_link_fix(
    target_path: str,
    target_folder: str = "商品图片",
    recursive: bool = False,
    in_place_backup: bool = False,
    pdf_use_gotor: bool = True,
    auto_relocate: bool = True,
    export_report: bool = False,
    search_base_dir: str = "",
) -> Dict[str, Any]:
    """
    批量将 PDF 中的本机绝对路径外部超链接修复为跨电脑通用的相对路径（支持中文 UTF-16BE /UF），
    可选子目录智能重定位、PDF 站内 GoToR 跳转、原地备份模式及导出 Excel 链接体检报告。
    """
    try:
        folder_norm, target_segs = _normalize_target_folder(target_folder)
        rec_flag = _parse_bool(recursive, False)
        inplace_flag = _parse_bool(in_place_backup, False)
        gotor_flag = _parse_bool(pdf_use_gotor, True)
        reloc_flag = _parse_bool(auto_relocate, True)
        report_flag = _parse_bool(export_report, False)

        base_override: Optional[Path] = None
        if str(search_base_dir or "").strip():
            cand = Path(str(search_base_dir).strip()).resolve()
            if cand.is_dir():
                base_override = cand

        pdfs, is_single, root_dir = _collect_target_pdfs(
            target_path, rec_flag, skip_fixed_suffix=(not inplace_flag)
        )
        if not pdfs:
            return {"status": "error", "msg": "未找到可处理的 PDF 文件"}

        bridge.update_terminal(
            f"▶ 启动 PDF 外部超链接相对路径修复（共 {len(pdfs)} 份，目标目录：{folder_norm or 'PDF 同级目录'}）"
        )

        dir_index_cache: Dict[str, _DirFileIndex] = {}
        totals = {
            "files": len(pdfs),
            "files_fixed": 0,
            "total_links": 0,
            "fixed": 0,
            "already_ok": 0,
            "relocated": 0,
            "missing": 0,
            "ambiguous": 0,
            "unchecked": 0,
            "web_skipped": 0,
            "internal_skipped": 0,
            "dangerous_skipped": 0,
        }
        all_records: List[Dict[str, Any]] = []
        failed_files: List[str] = []
        last_output: Optional[Path] = None
        folder_missing_warned = False

        for idx, pdf_path in enumerate(pdfs, 1):
            if bridge.is_cancelled():
                return {
                    "status": "cancelled",
                    "msg": f"任务已中止（已处理 {idx - 1}/{len(pdfs)} 个文件）",
                    "data": {"output_path": str(root_dir)},
                }

            bridge.update_progress(idx - 1, len(pdfs), f"修复链接 ({idx}/{len(pdfs)}): {pdf_path.name}")
            bridge.update_terminal(f"[*] 扫描 ({idx}/{len(pdfs)}): {pdf_path.name}")

            try:
                res = _process_single_pdf(
                    pdf_path,
                    target_segs,
                    dry_run=False,
                    in_place_backup=inplace_flag,
                    pdf_use_gotor=gotor_flag,
                    auto_relocate=reloc_flag,
                    dir_index_cache=dir_index_cache,
                    search_base_override=base_override,
                )
            except InterruptedError:
                return {
                    "status": "cancelled",
                    "msg": f"任务已中止（已处理 {idx - 1}/{len(pdfs)} 个文件）",
                    "data": {"output_path": str(root_dir)},
                }
            except Exception as exc:
                failed_files.append(f"{pdf_path.name}: {exc}")
                bridge.update_terminal(f"  └─ [x] 失败: {pdf_path.name} - {exc}")
                if is_single:
                    return {"status": "error", "msg": str(exc)}
                continue

            if not res["folder_exists"] and folder_norm and not folder_missing_warned:
                folder_missing_warned = True
                bridge.update_terminal(
                    f"  ├─ [提示] 当前目录下未发现「{folder_norm}」文件夹，仍已按相对路径规范修正链接"
                )

            c = res["counts"]
            for k in totals:
                if k in c:
                    totals[k] += c[k]
            all_records.extend(res["records"])

            if c["fixed"] > 0:
                totals["files_fixed"] += 1
                if res["output_path"]:
                    last_output = Path(res["output_path"])
                extra = []
                if c["relocated"] > 0:
                    extra.append(f"自动重定位 {c['relocated']} 处")
                if c["missing"] > 0:
                    extra.append(f"断链缺失 {c['missing']} 处")
                extra_txt = f"（{'，'.join(extra)}）" if extra else ""
                out_label = Path(res["output_path"]).name if res["output_path"] else pdf_path.name
                bridge.update_terminal(f"  └─ ✅ 修复 {c['fixed']} 处链接{extra_txt} -> {out_label}")
            else:
                bridge.update_terminal(
                    f"  └─ 无需修改（已规范 {c['already_ok']} 处，忽略网页/内链 {c['web_skipped'] + c['internal_skipped']} 处）"
                )

            bridge.update_progress(idx, len(pdfs), f"已完成 {idx}/{len(pdfs)}")

        if len(failed_files) == len(pdfs):
            return {"status": "error", "msg": failed_files[0]}

        report_path: Optional[Path] = None
        if report_flag and all_records:
            stem = pdfs[0].stem if is_single else root_dir.name
            try:
                report_path = _export_excel_report(all_records, root_dir, stem)
                if report_path:
                    bridge.update_terminal(f"[√] 已导出链接体检报告: {report_path.name}")
            except Exception as rep_err:
                bridge.update_terminal(f"[!] 导出 Excel 报告失败: {rep_err}")

        if totals["fixed"] > 0:
            msg = f"成功修复 {totals['files_fixed']}/{len(pdfs)} 个 PDF，累计修正 {totals['fixed']} 处外链"
            if totals["relocated"] > 0:
                msg += f"（含子目录重定位 {totals['relocated']} 处）"
            if totals["missing"] > 0:
                msg += f"，⚠️ 发现 {totals['missing']} 处目标缺失断链"
            if inplace_flag:
                msg += f"；原版已备份至「{BACKUP_DIR_NAME}」"
        else:
            msg = f"扫描 {len(pdfs)} 个 PDF：所有外部文件链接均已规范或无待修复绝对路径"
            if totals["missing"] > 0:
                msg += f"（⚠️ 注意：{totals['missing']} 处目标文件不存在）"

        # 单文件且有修改 -> 返回精确新文件；单文件无修改 -> 不返回原文件以免接力误覆盖（但若仅导出报告可打开报告）
        if is_single:
            out_ref = str(last_output) if last_output else (str(report_path) if report_path else "")
        else:
            out_ref = str(root_dir)

        data_payload: Dict[str, Any] = {
            "summary": totals,
            "items": all_records[:_MAX_PREVIEW_ITEMS],
            "truncated": len(all_records) > _MAX_PREVIEW_ITEMS,
            "total_items": len(all_records),
            "failed": failed_files,
        }
        if out_ref:
            data_payload["output_path"] = out_ref
        if report_path:
            data_payload["report_path"] = str(report_path)

        return {
            "status": "partial" if failed_files else "success",
            "msg": msg,
            "data": data_payload,
        }
    except Exception as exc:
        return {"status": "error", "msg": str(exc)}
