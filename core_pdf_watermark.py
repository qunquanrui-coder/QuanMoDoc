# -*- coding: utf-8 -*-

import io
import math
import os
import re
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple, Union

import fitz
from PIL import Image, ImageDraw, ImageFont, ImageOps

import bridge
from safe_output import publish_output

_WIN_FONTS_DIR = Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts"
_FONT_CANDIDATES = (
    _WIN_FONTS_DIR / "msyh.ttc",
    _WIN_FONTS_DIR / "msyhbd.ttc",
    _WIN_FONTS_DIR / "simhei.ttf",
    _WIN_FONTS_DIR / "simsun.ttc",
    _WIN_FONTS_DIR / "arial.ttf",
)


def _load_cjk_font(px_size: int) -> ImageFont.FreeTypeFont:
    for path in _FONT_CANDIDATES:
        if path.is_file():
            try:
                return ImageFont.truetype(str(path), max(12, px_size))
            except Exception:
                continue
    return ImageFont.load_default()


def _compute_uniform_canvas(page_w: float, page_h: float) -> Tuple[int, int, float]:
    """按统一缩放比计算水印画布尺寸，避免大图或窄长页面发生宽高比拉伸变形。"""
    pw = max(1.0, float(page_w))
    ph = max(1.0, float(page_h))
    long_side = max(pw, ph)
    scale = min(2.0, 2400.0 / long_side)
    if long_side * scale < 200.0:
        scale = 200.0 / long_side
    canvas_w = max(16, int(round(pw * scale)))
    canvas_h = max(16, int(round(ph * scale)))
    return canvas_w, canvas_h, scale


def _parse_hex_color(color_str: str) -> Tuple[int, int, int]:
    raw = str(color_str or "#64748b").strip().lstrip("#")
    if len(raw) == 6:
        try:
            return int(raw[0:2], 16), int(raw[2:4], 16), int(raw[4:6], 16)
        except ValueError:
            pass
    return (100, 116, 139)


_VALID_STAMP_POSITIONS = {"center", "top_right", "bottom_right", "top_left", "bottom_left"}


def _is_ascii_digits(s: str) -> bool:
    return bool(s) and s.isascii() and s.isdigit()


def _parse_page_range_set(spec: str, total_pages: int, validate_only: bool = False) -> Optional[Set[int]]:
    """
    解析用户输入的页码范围（支持 `1,3,5-8,10-` 开区间），返回 0-based 页面索引集合；留空返回 None 表示不限。
    validate_only=True 时仅校验语法，不分配大页码集合。
    """
    raw = str(spec or "").strip()
    if not raw:
        return None
    norm = (
        raw.replace("，", ",")
        .replace("、", ",")
        .replace("；", ",")
        .replace(";", ",")
        .replace("—", "-")
        .replace("–", "-")
        .replace("－", "-")
        .replace("~", "-")
        .replace("～", "-")
    )
    tokens = [p.strip() for p in norm.split(",") if p.strip()]
    if not tokens:
        raise ValueError(f"页码范围格式无效: {raw}")

    result: Set[int] = set()
    for tok in tokens:
        if "-" in tok:
            ab = tok.split("-", 1)
            left_s, right_s = ab[0].strip(), ab[1].strip()
            if not _is_ascii_digits(left_s):
                raise ValueError(f"页码范围格式无效: {tok}")
            a = int(left_s)
            if a < 1:
                raise ValueError(f"页码必须大于等于 1: {tok}")
            if right_s == "":
                # 支持开区间 `10-` 表示第 10 页至末页
                if not validate_only and a <= total_pages:
                    for pno in range(a, total_pages + 1):
                        result.add(pno - 1)
            else:
                if not _is_ascii_digits(right_s):
                    raise ValueError(f"页码范围格式无效: {tok}")
                b = int(right_s)
                if b < 1 or a > b:
                    raise ValueError(f"页码范围顺序无效: {tok}")
                if not validate_only:
                    for pno in range(a, min(b, total_pages) + 1):
                        result.add(pno - 1)
        else:
            if not _is_ascii_digits(tok):
                raise ValueError(f"页码格式无效: {tok}")
            pno = int(tok)
            if pno < 1:
                raise ValueError(f"页码必须大于等于 1: {tok}")
            if not validate_only and pno <= total_pages:
                result.add(pno - 1)
    return None if validate_only else result


def _prepare_cross_seal_rgba(image_path: Path, opacity: float) -> Image.Image:
    """
    加载公章图并处理透明背景：
    - 若原图无有效透明像素（如白底红章 JPG 或全不透明白底 PNG 截图），自动将近白背景抠成透明，防止白框遮挡正文；
    - 裁掉四周多余透明留白；若裁剪后无有效图案则抛出明确错误；
    - 按指定 opacity 缩放 Alpha 通道。
    """
    import numpy as np

    with Image.open(image_path) as raw:
        im = ImageOps.exif_transpose(raw)
        had_alpha = im.mode in ("RGBA", "LA", "PA") or (im.mode == "P" and "transparency" in im.info)
        rgba = im.convert("RGBA")

    arr = np.array(rgba)
    has_real_alpha = had_alpha and bool(np.any(arr[:, :, 3] < 250))
    if not has_real_alpha:
        # 对白底图（含全不透明白底 PNG 截图）执行柔和去白底
        r, g, b = arr[:, :, 0], arr[:, :, 1], arr[:, :, 2]
        white_bg = (r >= 235) & (g >= 235) & (b >= 235)
        arr[white_bg, 3] = 0
        near_white = (~white_bg) & (r >= 215) & (g >= 215) & (b >= 215)
        if np.any(near_white):
            min_rgb = np.minimum(np.minimum(r[near_white], g[near_white]), b[near_white]).astype(np.float32)
            fade = np.clip((235.0 - min_rgb) / 20.0, 0.0, 1.0)
            arr[near_white, 3] = (arr[near_white, 3].astype(np.float32) * fade).astype(np.uint8)

    # 裁剪透明边缘，并拦截全白/全透明空印章图
    alpha_nz = np.argwhere(arr[:, :, 3] > 8)
    if alpha_nz.size == 0:
        raise ValueError("公章图片未检测到有效印章图案（全白或全透明），请更换清晰的红章图片")
    y0, x0 = alpha_nz.min(axis=0)
    y1, x1 = alpha_nz.max(axis=0) + 1
    arr = arr[y0:y1, x0:x1]

    if opacity < 0.999:
        arr[:, :, 3] = np.clip(np.round(arr[:, :, 3].astype(np.float32) * opacity), 0, 255).astype(np.uint8)

    return Image.fromarray(arr, mode="RGBA")


def _build_cross_seal_slices(seal_rgba: Image.Image, num_slices: int) -> List[bytes]:
    """将一枚公章按参与页数 num_slices 竖向等分为 num_slices 条高清 PNG 切片（高度有界防 OOM）。"""
    n = max(2, int(num_slices))
    sw, sh = seal_rgba.size
    # 确保每页切片至少 6 px 宽，防止厚标书切片宽度归零；同时将高度上限钳制在 2048px 防止极窄印章/巨厚文档内存溢出
    min_total_w = n * 6
    work = seal_rgba
    if sw < min_total_w:
        scale = min_total_w / float(max(1, sw))
        new_w = max(min_total_w, int(round(sw * scale)))
        new_h = max(16, min(2048, max(sh, int(round(sh * scale)))))
        work = seal_rgba.resize((new_w, new_h), Image.Resampling.LANCZOS)
    elif sh > 2048:
        work = seal_rgba.resize((sw, 2048), Image.Resampling.LANCZOS)
    w, h = work.size
    slices: List[bytes] = []
    for i in range(n):
        x0 = int(round(i * w / float(n)))
        x1 = int(round((i + 1) * w / float(n)))
        if x1 <= x0:
            x1 = min(w, x0 + 1)
        crop = work.crop((x0, 0, x1, h))
        buf = io.BytesIO()
        crop.save(buf, format="PNG", optimize=True)
        slices.append(buf.getvalue())
    return slices


def _map_visual_rect_to_insert_rect(page, vis_rect: fitz.Rect) -> fitz.Rect:
    """
    将视觉坐标系 (page.rect: [0..w, 0..h]) 的任意子矩形精确映射到 page.insert_image 所需矩形，
    实测兼容 0°/90°/180°/270° 旋转、内缩 CropBox 与非零原点 MediaBox。
    """
    cb, mb = page.cropbox, page.mediabox
    unrot_local = (vis_rect * page.derotation_matrix).normalize()
    mb_r = fitz.Rect(
        unrot_local.x0 + cb.x0,
        unrot_local.y0 + cb.y0,
        unrot_local.x1 + cb.x0,
        unrot_local.y1 + cb.y0,
    )
    pdf_r = fitz.Rect(mb_r.x0, mb.y1 - mb_r.y1, mb_r.x1, mb.y1 - mb_r.y0)
    return (pdf_r * page.transformation_matrix).normalize()


def _compute_single_stamp_dest(canvas_w: int, canvas_h: int, rw: int, rh: int, position: str) -> Tuple[int, int]:
    pad_x = max(24, int(canvas_w * 0.045))
    pad_y = max(24, int(canvas_h * 0.045))
    if position == "top_right":
        return max(0, canvas_w - rw - pad_x), pad_y
    if position == "bottom_right":
        return max(0, canvas_w - rw - pad_x), max(0, canvas_h - rh - pad_y)
    if position == "top_left":
        return pad_x, pad_y
    if position == "bottom_left":
        return pad_x, max(0, canvas_h - rh - pad_y)
    return (canvas_w - rw) // 2, (canvas_h - rh) // 2


def _build_text_watermark_png(
    text: str,
    font_size: int,
    opacity: float,
    angle: float,
    color_hex: str,
    page_w: float,
    page_h: float,
    tiled: bool,
    stamp_position: str = "center",
) -> bytes:
    """
    通过 Pillow 渲染抗锯齿半透明文字水印 PNG（支持任意角度与中英文），
    兼容所有 PDF 阅读器且不会受 insert_text 仅支持 90° 整数倍限制。
    """
    canvas_w, canvas_h, eff_scale = _compute_uniform_canvas(page_w, page_h)

    font = _load_cjk_font(int(round(font_size * eff_scale)))
    r, g, b = _parse_hex_color(color_hex)
    alpha_val = max(8, min(255, int(round(opacity * 255))))

    # 先测量单条水印文字尺寸
    dummy = Image.new("RGBA", (10, 10), (0, 0, 0, 0))
    draw_d = ImageDraw.Draw(dummy)
    bbox = draw_d.textbbox((0, 0), text, font=font)
    tw = max(16, bbox[2] - bbox[0] + 16)
    th = max(16, bbox[3] - bbox[1] + 16)

    stamp = Image.new("RGBA", (tw, th), (0, 0, 0, 0))
    draw_s = ImageDraw.Draw(stamp)
    draw_s.text((8 - bbox[0], 8 - bbox[1]), text, font=font, fill=(r, g, b, alpha_val))

    rotated = stamp.rotate(angle, expand=True, resample=Image.Resampling.BICUBIC)
    rw, rh = rotated.size

    layer = Image.new("RGBA", (canvas_w, canvas_h), (0, 0, 0, 0))
    if tiled:
        step_x = max(rw + int(60 * eff_scale), int(canvas_w / 3))
        step_y = max(rh + int(60 * eff_scale), int(canvas_h / 4))
        row_idx = 0
        for y in range(-rh // 2, canvas_h + rh, step_y):
            x_offset = (step_x // 2) if (row_idx % 2 == 1) else 0
            for x in range(-rw // 2 + x_offset, canvas_w + rw, step_x):
                layer.alpha_composite(rotated, dest=(x, y))
            row_idx += 1
    else:
        cx, cy = _compute_single_stamp_dest(canvas_w, canvas_h, rw, rh, stamp_position)
        layer.alpha_composite(rotated, dest=(cx, cy))

    buf = io.BytesIO()
    layer.save(buf, format="PNG", optimize=True)
    return buf.getvalue()


def _build_image_watermark_png(
    image_path: Path,
    opacity: float,
    angle: float,
    page_w: float,
    page_h: float,
    tiled: bool,
    stamp_position: str = "center",
) -> bytes:
    """将 PNG/JPG/WebP 印章/Logo 水印按指定透明度与角度铺设为透明叠加层。"""
    canvas_w, canvas_h, _ = _compute_uniform_canvas(page_w, page_h)

    with Image.open(image_path) as im:
        im = ImageOps.exif_transpose(im).convert("RGBA")
        target_max = int(min(canvas_w, canvas_h) * (0.28 if tiled else 0.45))
        if max(im.size) > 0:
            ratio = min(1.0, target_max / float(max(im.size)))
            if ratio < 1.0:
                im = im.resize(
                    (max(1, int(im.width * ratio)), max(1, int(im.height * ratio))),
                    Image.Resampling.LANCZOS,
                )
        # 调整透明度
        r_ch, g_ch, b_ch, a_ch = im.split()
        a_ch = a_ch.point(lambda v: int(round(v * opacity)))
        stamp = Image.merge("RGBA", (r_ch, g_ch, b_ch, a_ch))

    rotated = stamp.rotate(angle, expand=True, resample=Image.Resampling.BICUBIC)
    rw, rh = rotated.size

    layer = Image.new("RGBA", (canvas_w, canvas_h), (0, 0, 0, 0))
    if tiled:
        step_x = max(rw + 80, canvas_w // 3)
        step_y = max(rh + 80, canvas_h // 4)
        for r_idx, y in enumerate(range(-rh // 3, canvas_h + rh, step_y)):
            x_off = (step_x // 2) if (r_idx % 2 == 1) else 0
            for x in range(-rw // 3 + x_off, canvas_w + rw, step_x):
                layer.alpha_composite(rotated, dest=(x, y))
    else:
        cx, cy = _compute_single_stamp_dest(canvas_w, canvas_h, rw, rh, stamp_position)
        layer.alpha_composite(rotated, dest=(cx, cy))

    buf = io.BytesIO()
    layer.save(buf, format="PNG", optimize=True)
    return buf.getvalue()


def _draw_page_number(
    page,
    page_num: int,
    total_display: int,
    fmt: str,
    position: str,
    font_size: float = 10.5,
) -> None:
    """在页面指定位置写入清晰矢量页码（兼容旋转页与偏移 CropBox）。"""
    rect = page.rect
    derot = page.derotation_matrix
    page_rot = int(getattr(page, "rotation", 0) or 0) % 360

    label = (fmt or "第 {n} 页 / 共 {total} 页").replace("{n}", str(page_num)).replace("{total}", str(total_display))
    try:
        est_w = float(fitz.get_text_length(label, fontname="china-ss", fontsize=font_size))
        if not math.isfinite(est_w) or est_w <= 0:
            raise ValueError("invalid length")
    except Exception:
        est_units = sum(0.55 if ord(ch) < 128 else 1.0 for ch in label)
        est_w = est_units * font_size

    margin_x = 34.0
    margin_y = 24.0
    if position == "bottom_left":
        vx, vy = rect.x0 + margin_x, rect.y1 - margin_y
    elif position == "bottom_right":
        vx, vy = max(rect.x0 + margin_x, rect.x1 - margin_x - est_w), rect.y1 - margin_y
    elif position == "top_center":
        vx, vy = rect.x0 + max(margin_x, (rect.width - est_w) / 2.0), rect.y0 + margin_y + font_size
    elif position == "top_right":
        vx, vy = max(rect.x0 + margin_x, rect.x1 - margin_x - est_w), rect.y0 + margin_y + font_size
    else:  # bottom_center
        vx, vy = rect.x0 + max(margin_x, (rect.width - est_w) / 2.0), rect.y1 - margin_y

    pt = fitz.Point(vx, vy) * derot
    page.insert_text(
        pt,
        label,
        fontname="china-ss",
        fontsize=font_size,
        color=(0.28, 0.33, 0.41),
        rotate=page_rot,
        overlay=True,
    )


def _collect_target_pdfs(target_path: Union[str, Sequence[str]]) -> Tuple[List[Path], bool, Path]:
    if isinstance(target_path, (list, tuple)):
        pdfs = [Path(str(p).strip()).resolve() for p in target_path if str(p or "").strip()]
        pdfs = [p for p in pdfs if p.is_file() and p.suffix.lower() == ".pdf"]
        if not pdfs:
            return [], False, Path.cwd()
        is_single = len(pdfs) == 1
        return pdfs, is_single, (pdfs[0].parent if is_single else pdfs[0].parent / "已加印")

    raw = str(target_path or "").strip()
    if not raw:
        return [], False, Path.cwd()
    p = Path(raw).resolve()
    if p.is_file():
        return ([p] if p.suffix.lower() == ".pdf" else []), True, p.parent
    if p.is_dir():
        pdfs = sorted(
            [
                f for f in p.iterdir()
                if f.is_file()
                and f.suffix.lower() == ".pdf"
                and not f.name.startswith("~$")
                and not f.stem.endswith("_已加印")
            ],
            key=lambda x: x.name.lower(),
        )
        return pdfs, False, p / "已加印"
    return [], False, Path.cwd()


@bridge.expose
def run_pdf_watermark(
    target_path: Union[str, Sequence[str]],
    mode: str = "text",
    text: str = "内部资料 严禁外传",
    image_path: str = "",
    opacity: Any = 0.18,
    font_size: Any = 30,
    angle: Any = 35,
    color_hex: str = "#64748b",
    tiled: bool = True,
    add_page_num: bool = False,
    page_num_pos: str = "bottom_center",
    page_num_fmt: str = "第 {n} 页 / 共 {total} 页",
    start_num: Any = 1,
    skip_first: bool = False,
    skip_pages: Any = 0,
    skip_watermark_on_skipped: bool = False,
    stamp_position: str = "center",
    page_num_font_size: Any = 10.5,
    underlay: bool = False,
    page_range: str = "",
    cross_seal_edge: str = "right",
    cross_seal_y_pct: Any = 50,
    cross_seal_diameter_mm: Any = 42,
    cross_seal_per_batch: Any = 0,
) -> Dict[str, Any]:
    """为 PDF 添加文字/图片水印、骑缝章自动切片及自动页码装订，支持指定页码范围、跳过前 N 页与旋转页精准贴边。"""
    try:
        chosen_mode = str(mode or "text").strip().lower()
        if chosen_mode not in ("text", "image", "pagenum", "cross_seal"):
            return {"status": "error", "msg": f"不支持的水印模式: {mode}"}

        chosen_stamp_pos = str(stamp_position or "center").strip().lower()
        if chosen_stamp_pos not in _VALID_STAMP_POSITIONS:
            chosen_stamp_pos = "center"

        seal_edge = str(cross_seal_edge or "right").strip().lower()
        if seal_edge not in ("right", "left"):
            seal_edge = "right"

        seal_y_pct, seal_dia_mm, seal_batch_n = 50.0, 42.0, 0
        if chosen_mode == "cross_seal":
            try:
                if isinstance(cross_seal_y_pct, bool) or isinstance(cross_seal_diameter_mm, bool) or isinstance(cross_seal_per_batch, bool):
                    raise ValueError("布尔值不可作为骑缝章数值参数")
                seal_y_pct = float(cross_seal_y_pct if cross_seal_y_pct not in (None, "") else 50)
                seal_dia_mm = float(cross_seal_diameter_mm if cross_seal_diameter_mm not in (None, "") else 42)
                sb_f = float(cross_seal_per_batch if cross_seal_per_batch not in (None, "") else 0)
                if not (math.isfinite(seal_y_pct) and math.isfinite(seal_dia_mm) and math.isfinite(sb_f) and sb_f.is_integer()):
                    raise ValueError("骑缝章参数无效")
                seal_batch_n = int(sb_f)
            except (TypeError, ValueError, OverflowError):
                return {"status": "error", "msg": "骑缝章垂直位置、公章直径或分册页数格式无效"}
            if not (15.0 <= seal_y_pct <= 85.0):
                return {"status": "error", "msg": "骑缝章垂直位置必须在 15% ~ 85% 之间"}
            if not (18.0 <= seal_dia_mm <= 90.0):
                return {"status": "error", "msg": "骑缝章直径必须在 18 ~ 90 mm 之间"}
            if seal_batch_n < 0 or seal_batch_n == 1:
                return {"status": "error", "msg": "骑缝章分册页数需为 0（全本合一）或大于等于 2"}

        # 前置校验 page_range 语法（仅非纯页码模式生效；validate_only 避免分配超大集合）
        page_range_str = str(page_range or "").strip() if chosen_mode != "pagenum" else ""
        if page_range_str:
            _parse_page_range_set(page_range_str, 0, validate_only=True)

        do_page_num = bool(add_page_num) or chosen_mode == "pagenum"

        try:
            if isinstance(skip_pages, bool):
                raise ValueError("布尔值不可作为跳过页数")
            sp_f = 0.0 if (skip_pages is None or (isinstance(skip_pages, str) and not skip_pages.strip())) else float(skip_pages)
            if not math.isfinite(sp_f) or not sp_f.is_integer():
                raise ValueError("跳过页数非整数")
            skip_n = int(sp_f)
        except (TypeError, ValueError, OverflowError):
            return {"status": "error", "msg": "跳过前 N 页必须为有效非负整数"}
        if not (0 <= skip_n <= 500):
            return {"status": "error", "msg": "跳过前 N 页必须在 0 ~ 500 之间"}
        effective_skip = max(skip_n, 1 if skip_first else 0)

        op, fs, ang, s_num, pn_fs = 0.18, 30, 35.0, 1, 10.5
        if chosen_mode != "pagenum":
            try:
                if isinstance(opacity, bool) or (chosen_mode != "cross_seal" and isinstance(angle, bool)) or (chosen_mode == "text" and isinstance(font_size, bool)):
                    raise ValueError("布尔值不可作为数值参数")
                op = float(opacity)
                if chosen_mode != "cross_seal":
                    ang = float(angle)
                if chosen_mode == "text":
                    fs_f = float(font_size)
                    if not math.isfinite(fs_f):
                        raise ValueError("字号非有限数")
                    fs = int(fs_f)
            except (TypeError, ValueError, OverflowError):
                return {"status": "error", "msg": "透明度、字号或旋转角度格式无效"}
            if not (math.isfinite(op) and 0.03 <= op <= 1.0):
                return {"status": "error", "msg": "透明度必须在 0.03 ~ 1.0 之间"}
            if chosen_mode == "text" and not (8 <= fs <= 140):
                return {"status": "error", "msg": "水印字号必须在 8 ~ 140 之间"}
            if chosen_mode != "cross_seal" and not (math.isfinite(ang) and -180.0 <= ang <= 180.0):
                return {"status": "error", "msg": "旋转角度必须在 -180 ~ 180 度之间"}

        if do_page_num:
            try:
                if isinstance(start_num, bool) or isinstance(page_num_font_size, bool):
                    raise ValueError("布尔值不可作为页码参数")
                s_num_f = float(start_num)
                if not math.isfinite(s_num_f) or not s_num_f.is_integer():
                    raise ValueError("起始页码非整数")
                s_num = int(s_num_f)
                pn_fs = float(page_num_font_size if page_num_font_size not in (None, "") else 10.5)
                if not math.isfinite(pn_fs):
                    raise ValueError("页码字号非有限数")
            except (TypeError, ValueError, OverflowError):
                return {"status": "error", "msg": "起始页码或页码字号格式无效"}
            if s_num < 1:
                return {"status": "error", "msg": "起始页码必须大于等于 1"}
            if not (6.0 <= pn_fs <= 36.0):
                return {"status": "error", "msg": "页码字号必须在 6 ~ 36 磅之间"}

        wm_text = str(text or "").strip()
        wm_img: Optional[Path] = None
        if chosen_mode == "text" and not wm_text and not add_page_num:
            return {"status": "error", "msg": "请输入水印文字内容"}
        if chosen_mode in ("image", "cross_seal"):
            raw_img = str(image_path or "").strip()
            if not raw_img:
                return {"status": "error", "msg": "请选择公章/印章图片文件（推荐透明 PNG）"}
            wm_img = Path(raw_img).resolve()
            if not wm_img.is_file():
                return {"status": "error", "msg": "水印/公章图片文件不存在"}

        prepared_seal_rgba: Optional[Image.Image] = None
        if chosen_mode == "cross_seal" and wm_img is not None:
            prepared_seal_rgba = _prepare_cross_seal_rgba(wm_img, op)

        pdfs, is_single, output_dir = _collect_target_pdfs(target_path)
        if not pdfs:
            return {"status": "error", "msg": "未找到可处理的 PDF 文件"}

        if not is_single:
            output_dir.mkdir(parents=True, exist_ok=True)

        bridge.update_terminal(f"[*] 启动 PDF 水印/页码引擎，共 {len(pdfs)} 个文件...")
        succeeded = 0
        failed: List[str] = []
        last_output: Optional[Path] = None

        for idx, pdf_path in enumerate(pdfs, 1):
            if bridge.is_cancelled():
                return {
                    "status": "cancelled",
                    "msg": f"任务已中止（已完成 {succeeded}/{len(pdfs)} 个）",
                    "data": {"output_path": str(output_dir)},
                }

            bridge.update_progress(idx - 1, len(pdfs), f"处理水印/页码 ({idx}/{len(pdfs)}): {pdf_path.name}")
            bridge.update_terminal(f"[*] 正在处理 ({idx}/{len(pdfs)}): {pdf_path.name}")

            desired_out = (
                pdf_path.with_name(f"{pdf_path.stem}_已加印.pdf")
                if is_single
                else (output_dir / pdf_path.name)
            )
            try:
                with fitz.open(str(pdf_path)) as doc:
                    if getattr(doc, "needs_pass", False):
                        raise ValueError("PDF 受打开密码保护，请先解密")
                    total_pages = len(doc)
                    if total_pages == 0:
                        raise ValueError("PDF 不包含任何页面")

                    # 按页面尺寸缓存水印 PNG，同一文档常见 A4 页面只生成一次
                    wm_cache: Dict[Tuple[int, int], bytes] = {}
                    actual_skip = min(effective_skip, total_pages)
                    if effective_skip >= total_pages:
                        bridge.update_terminal(
                            f"  ├─ ⚠️ 跳过前 {effective_skip} 页已覆盖全部 {total_pages} 页"
                        )
                    numbered_total = max(1, total_pages - actual_skip)
                    wm_overlay = not bool(underlay)
                    watermarked_pages = 0
                    numbered_pages = 0
                    underlay_scan_warned = False
                    allowed_wm_pages = _parse_page_range_set(page_range_str, total_pages) if page_range_str else None

                    # 骑缝章切片预计算：收集所有参与骑缝的页码下标，支持全本合一或每 K 页一轮分册骑缝
                    cross_seal_map: Dict[int, Tuple[bytes, int]] = {}
                    if chosen_mode == "cross_seal" and prepared_seal_rgba is not None:
                        eligible = [
                            pi for pi in range(total_pages)
                            if (allowed_wm_pages is None or pi in allowed_wm_pages)
                            and not (pi < actual_skip and skip_watermark_on_skipped)
                        ]
                        if len(eligible) < 2:
                            raise ValueError(f"骑缝章至少需要 2 页参与盖章（当前有效页数仅 {len(eligible)} 页）")
                        batch_sz = seal_batch_n if (seal_batch_n >= 2 and seal_batch_n < len(eligible)) else len(eligible)
                        slice_cache_by_n: Dict[int, List[bytes]] = {}
                        for b_start in range(0, len(eligible), batch_sz):
                            group = eligible[b_start:b_start + batch_sz]
                            # 尾批若恰好只剩 1 页，并入前一批避免孤立 1 页整章，但仅当总页数 >= 2 且前批存在时
                            if len(group) == 1 and b_start > 0:
                                prev_start = b_start - batch_sz
                                merged_group = eligible[prev_start:b_start + 1]
                                gn = len(merged_group)
                                sl = slice_cache_by_n.get(gn)
                                if sl is None:
                                    sl = _build_cross_seal_slices(prepared_seal_rgba, gn)
                                    slice_cache_by_n[gn] = sl
                                for k_i, pi in enumerate(merged_group):
                                    # 右缘展开：第 1 页在左、末页在右 -> 正序切片；左缘展开：末页在左、第 1 页在右 -> 逆序切片才能拼合完整公章
                                    sl_idx = (gn - 1 - k_i) if seal_edge == "left" else k_i
                                    cross_seal_map[pi] = (sl[sl_idx], gn)
                                continue
                            gn = len(group)
                            sl = slice_cache_by_n.get(gn)
                            if sl is None:
                                sl = _build_cross_seal_slices(prepared_seal_rgba, gn)
                                slice_cache_by_n[gn] = sl
                            for k_i, pi in enumerate(group):
                                sl_idx = (gn - 1 - k_i) if seal_edge == "left" else k_i
                                cross_seal_map[pi] = (sl[sl_idx], gn)

                    for p_idx in range(total_pages):
                        if bridge.is_cancelled():
                            return {
                                "status": "cancelled",
                                "msg": f"任务已中止（已完成 {succeeded}/{len(pdfs)} 个）",
                                "data": {"output_path": str(output_dir)},
                            }
                        page = doc[p_idx]
                        is_skipped_page = p_idx < actual_skip
                        if is_skipped_page and skip_watermark_on_skipped and not do_page_num:
                            continue

                        try:
                            page.wrap_contents()
                        except Exception:
                            pass
                        rect = page.rect
                        page_rot = int(getattr(page, "rotation", 0) or 0) % 360
                        # 通过 PDF 空间 CropBox 经 transformation_matrix 映射，精准适配旋转页 + 非零 CropBox/MediaBox
                        cb, mb = page.cropbox, page.mediabox
                        pdf_cb = fitz.Rect(cb.x0, mb.y1 - cb.y1, cb.x1, mb.y1 - cb.y0)
                        draw_rect = (pdf_cb * page.transformation_matrix).normalize()
                        size_key = (int(round(rect.width)), int(round(rect.height)))
                        in_wm_scope = (allowed_wm_pages is None or p_idx in allowed_wm_pages) and not (
                            is_skipped_page and skip_watermark_on_skipped
                        )

                        if in_wm_scope:
                            # 必须在 insert_image 之前检测原页是否含全页扫描底图，避免把刚插入的水印图误判为扫描件
                            page_has_full_scan = False
                            if underlay and not underlay_scan_warned and (
                                (chosen_mode == "text" and wm_text)
                                or (chosen_mode == "image" and wm_img is not None)
                            ):
                                try:
                                    page_area = max(float(rect.width) * float(rect.height), 1.0)
                                    for img_info in page.get_images(full=True):
                                        img_rects = page.get_image_rects(img_info[0])
                                        if any((abs(r.width * r.height) / page_area) >= 0.85 for r in img_rects):
                                            page_has_full_scan = True
                                            break
                                except Exception:
                                    pass

                            applied_wm = False
                            if chosen_mode == "cross_seal" and p_idx in cross_seal_map and prepared_seal_rgba is not None:
                                slice_png, group_n = cross_seal_map[p_idx]
                                seal_h_pt = min(rect.height * 0.65, seal_dia_mm * 72.0 / 25.4)
                                aspect = prepared_seal_rgba.width / float(max(1, prepared_seal_rgba.height))
                                seal_total_w_pt = seal_h_pt * aspect
                                slice_w_pt = max(1.5, seal_total_w_pt / float(max(2, group_n)))
                                cy = rect.y0 + rect.height * (seal_y_pct / 100.0)
                                vy0 = max(rect.y0, min(rect.y1 - seal_h_pt, cy - seal_h_pt / 2.0))
                                vy1 = vy0 + seal_h_pt
                                if seal_edge == "left":
                                    vis_r = fitz.Rect(rect.x0, vy0, min(rect.x1, rect.x0 + slice_w_pt), vy1)
                                else:
                                    vis_r = fitz.Rect(max(rect.x0, rect.x1 - slice_w_pt), vy0, rect.x1, vy1)
                                ins_r = _map_visual_rect_to_insert_rect(page, vis_r)
                                page.insert_image(
                                    ins_r, stream=slice_png, overlay=True, keep_proportion=False, rotate=page_rot
                                )
                                applied_wm = True
                            elif chosen_mode == "text" and wm_text:
                                png_bytes = wm_cache.get(size_key)
                                if png_bytes is None:
                                    if chosen_stamp_pos == "center":
                                        png_bytes = _build_text_watermark_png(
                                            wm_text, fs, op, ang, color_hex, rect.width, rect.height, bool(tiled)
                                        )
                                    else:
                                        png_bytes = _build_text_watermark_png(
                                            wm_text, fs, op, ang, color_hex, rect.width, rect.height, bool(tiled), stamp_position=chosen_stamp_pos
                                        )
                                    wm_cache[size_key] = png_bytes
                                page.insert_image(
                                    draw_rect, stream=png_bytes, overlay=wm_overlay, keep_proportion=False, rotate=page_rot
                                )
                                applied_wm = True
                            elif chosen_mode == "image" and wm_img is not None:
                                png_bytes = wm_cache.get(size_key)
                                if png_bytes is None:
                                    if chosen_stamp_pos == "center":
                                        png_bytes = _build_image_watermark_png(
                                            wm_img, op, ang, rect.width, rect.height, bool(tiled)
                                        )
                                    else:
                                        png_bytes = _build_image_watermark_png(
                                            wm_img, op, ang, rect.width, rect.height, bool(tiled), stamp_position=chosen_stamp_pos
                                        )
                                    wm_cache[size_key] = png_bytes
                                page.insert_image(
                                    draw_rect, stream=png_bytes, overlay=wm_overlay, keep_proportion=False, rotate=page_rot
                                )
                                applied_wm = True

                            if applied_wm:
                                watermarked_pages += 1
                                if page_has_full_scan and not underlay_scan_warned:
                                    underlay_scan_warned = True
                                    bridge.update_terminal(
                                        "  ├─ ⚠️ 检测到扫描件/全页大图：已开启「置于内容底层」，底层水印可能被页面不透明图像遮挡，建议取消底层模式"
                                    )

                        if do_page_num:
                            if is_skipped_page:
                                continue
                            logical_idx = p_idx - actual_skip
                            display_no = s_num + logical_idx
                            display_total = s_num + numbered_total - 1
                            _draw_page_number(page, display_no, display_total, page_num_fmt, page_num_pos, font_size=pn_fs)
                            numbered_pages += 1

                    if watermarked_pages == 0 and numbered_pages == 0:
                        if allowed_wm_pages is not None and not allowed_wm_pages:
                            raise ValueError(f"指定的页码范围「{page_range_str}」超出文档总页数（{total_pages} 页）")
                        raise ValueError(
                            f"跳过前 {effective_skip} 页已覆盖全部 {total_pages} 页，未产生任何水印或页码变更"
                        )

                    with tempfile.TemporaryDirectory(prefix=".pdfwm_", dir=str(desired_out.parent), ignore_cleanup_errors=True) as tmp_dir:
                        tmp_out = Path(tmp_dir) / desired_out.name
                        try:
                            doc.save(str(tmp_out), garbage=3, deflate=True)
                        except Exception:
                            doc.save(str(tmp_out))
                        final_out = publish_output(tmp_out, desired_out)

                succeeded += 1
                last_output = final_out
                bridge.update_terminal(f"  └─ ✅ 已保存: {final_out.name}")
            except Exception as file_err:
                failed.append(f"{pdf_path.name}: {file_err}")
                bridge.update_terminal(f"  └─ [x] 失败: {pdf_path.name} - {file_err}")
                if is_single:
                    return {"status": "error", "msg": str(file_err)}
            bridge.update_progress(idx, len(pdfs), f"已完成 {idx}/{len(pdfs)}")

        if succeeded == 0:
            return {"status": "error", "msg": failed[0] if failed else "处理失败"}

        output_ref = str(last_output if (is_single and last_output) else output_dir)
        if failed:
            return {
                "status": "partial",
                "msg": f"部分完成：成功 {succeeded}/{len(pdfs)} 个，失败 {len(failed)} 个",
                "data": {"output_path": output_ref},
            }
        return {
            "status": "success",
            "msg": f"共处理 {succeeded} 个 PDF 文件",
            "data": {"output_path": output_ref},
        }
    except Exception as exc:
        return {"status": "error", "msg": str(exc)}
