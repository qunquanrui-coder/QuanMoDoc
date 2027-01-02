# -*- coding: utf-8 -*-
import bridge
import fitz  # PyMuPDF
import cv2
import io
import math
import numpy as np
from pathlib import Path
import time
import tempfile
from PIL import Image
from safe_output import publish_output

_VALID_WHITEN_MODES = {"none", "light", "standard", "strong"}
_SUPPORTED_IMG_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".webp", ".tif", ".tiff"}


def whiten_scan_bgr_preserve_red_seal(bgr: np.ndarray, strength: str = "standard") -> np.ndarray:
    """
    扫描件去灰底漂白（严格保护红色公章与红头文件）：
    1) 在 HSV 空间提取红色/朱红/暗红公章区域掩膜并柔和羽化，防止漂白把红章漂淡或变黑；
    2) 通过低分辨大核形态学背景估计消除纸张发黄、灰底阴影与折痕；
    3) 对非红章区域执行平滑对比度拉伸（保留文字抗锯齿，不作粗暴 1-bit 二值化），
       再将受保护的红章按羽化权重无损合回雪白背景上。
    """
    mode = str(strength or "standard").strip().lower()
    if mode not in ("light", "standard", "strong"):
        return bgr
    if bgr is None or bgr.size == 0 or bgr.ndim != 3 or bgr.shape[2] < 3:
        return bgr

    img_bgr = bgr[:, :, :3]
    h, w = img_bgr.shape[:2]
    if h < 8 or w < 8:
        return img_bgr

    # 1) 提取红章/红头掩膜（OpenCV HSV: H in [0..179]）
    hsv = cv2.cvtColor(img_bgr, cv2.COLOR_BGR2HSV)
    h_ch, s_ch, v_ch = hsv[:, :, 0], hsv[:, :, 1], hsv[:, :, 2]
    b_ch, g_ch, r_ch = img_bgr[:, :, 0], img_bgr[:, :, 1], img_bgr[:, :, 2]
    # 红章特征：色相偏红 + 足够饱和度 + 红色通道明显高于绿蓝通道（排除暗灰发红噪声）
    red_bin = (
        ((h_ch <= 14) | (h_ch >= 164))
        & (s_ch >= 42)
        & (v_ch >= 38)
        & (r_ch.astype(np.int16) - np.maximum(g_ch, b_ch).astype(np.int16) >= 24)
    ).astype(np.uint8) * 255
    has_red = bool(np.any(red_bin))
    if has_red:
        k_close = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (3, 3))
        red_bin = cv2.morphologyEx(red_bin, cv2.MORPH_CLOSE, k_close)
        red_alpha = cv2.GaussianBlur(red_bin, (5, 5), 0).astype(np.float32) / 255.0
    else:
        red_alpha = None

    # 2) 光照背景估计（降采样 1/4 后形态学闭运算 -> 滤波 -> 上采样，兼顾速度与大范围阴影消除）
    ds_w = max(16, w // 4)
    ds_h = max(16, h // 4)
    small_gray = cv2.cvtColor(cv2.resize(img_bgr, (ds_w, ds_h), interpolation=cv2.INTER_AREA), cv2.COLOR_BGR2GRAY)
    k_sz = max(11, min(61, (min(ds_w, ds_h) // 12) | 1))
    kernel_bg = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (k_sz, k_sz))
    bg_small = cv2.morphologyEx(small_gray, cv2.MORPH_CLOSE, kernel_bg)
    bg_small = cv2.GaussianBlur(bg_small, (k_sz, k_sz), 0)
    bg_full = cv2.resize(bg_small, (w, h), interpolation=cv2.INTER_LINEAR).astype(np.float32)
    bg_full = np.maximum(bg_full, 40.0)

    # 3) 对灰度正文做光照归一化 + 柔和白场/黑场拉伸（避免锯齿，去灰底保留文字清晰度）
    gray = cv2.cvtColor(img_bgr, cv2.COLOR_BGR2GRAY).astype(np.float32)
    norm_gray = np.clip((gray / bg_full) * 255.0, 0.0, 255.0)

    if mode == "light":
        white_cut, black_cut = 232.0, 18.0
    elif mode == "strong":
        white_cut, black_cut = 205.0, 52.0
    else:  # standard
        white_cut, black_cut = 218.0, 34.0

    stretched = np.clip((norm_gray - black_cut) * (255.0 / max(1.0, white_cut - black_cut)), 0.0, 255.0)
    clean_u8 = stretched.astype(np.uint8)
    out_bgr = cv2.cvtColor(clean_u8, cv2.COLOR_GRAY2BGR)

    # 4) 叠加受保护的红色公章/红头区域（同时基于背景亮度微调红章底色，消除章边灰晕）
    if has_red and red_alpha is not None:
        # 将红章区域同样去除背景灰暗偏移，并适度增强红色饱和度，保持印章鲜红通透
        scale_bg = np.clip(255.0 / bg_full, 1.0, 1.45)[:, :, None]
        red_lifted = np.clip(img_bgr.astype(np.float32) * scale_bg, 0.0, 255.0)
        alpha3 = red_alpha[:, :, None]
        blended = red_lifted * alpha3 + out_bgr.astype(np.float32) * (1.0 - alpha3)
        out_bgr = np.clip(blended, 0.0, 255.0).astype(np.uint8)

    return out_bgr


def _detect_clean_border_rects(gray: np.ndarray, rx0: float, ry0: float, rx1: float, ry1: float, scale: float):
    """基于灰度图像检测扫描黑边，返回待涂白的 4 个视觉 Rect（无法确定边界时返回 None）。"""
    rw = max(float(rx1 - rx0), 1.0)
    rh = max(float(ry1 - ry0), 1.0)
    ratio = scale / 2.0
    block_sz = max(11, int(round(51 * ratio)) | 1)
    min_cnt_area = max(4.0, 15.0 * ratio * ratio)

    thresh = cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY_INV, block_sz, 15)
    contours, _ = cv2.findContours(thresh, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

    h_img, w_img = thresh.shape
    edge_dist_x = int(w_img * 0.03)
    edge_dist_y = int(h_img * 0.03)

    valid_x, valid_y = [], []
    has_edge_frame = False

    for cnt in contours:
        x, y, w, h = cv2.boundingRect(cnt)
        if w * h < min_cnt_area:
            continue
        touches_edge = (
            x <= edge_dist_x or (x + w) >= (w_img - edge_dist_x)
            or y <= edge_dist_y or (y + h) >= (h_img - edge_dist_y)
        )
        if touches_edge:
            if w >= w_img * 0.45 and h >= h_img * 0.25:
                touch_l = x <= edge_dist_x
                touch_r = (x + w) >= (w_img - edge_dist_x)
                touch_t = y <= edge_dist_y
                touch_b = (y + h) >= (h_img - edge_dist_y)
                has_interior_side = (
                    (not touch_l and x > w_img * 0.06)
                    or (not touch_r and (x + w) < w_img * 0.94)
                    or (not touch_t and y > h_img * 0.06)
                    or (not touch_b and (y + h) < h_img * 0.94)
                )
                if has_interior_side:
                    has_edge_frame = True
            continue
        valid_x.extend([x, x + w])
        valid_y.extend([y, y + h])

    if not (valid_x and valid_y and not has_edge_frame):
        return None

    min_x, max_x = min(valid_x), max(valid_x)
    min_y, max_y = min(valid_y), max(valid_y)

    pdf_min_x = max(rx0, rx0 + min_x / scale - 5)
    pdf_max_x = min(rx1, rx0 + max_x / scale + 5)
    pdf_min_y = max(ry0, ry0 + min_y / scale - 5)
    pdf_max_y = min(ry1, ry0 + max_y / scale + 5)

    clean_min_x = min(pdf_min_x, rx0 + rw * 0.15)
    clean_max_x = max(pdf_max_x, rx1 - rw * 0.15)
    clean_min_y = min(pdf_min_y, ry0 + rh * 0.15)
    clean_max_y = max(pdf_max_y, ry1 - rh * 0.15)

    return (
        fitz.Rect(rx0, ry0, rx1, clean_min_y),
        fitz.Rect(rx0, clean_max_y, rx1, ry1),
        fitz.Rect(rx0, clean_min_y, clean_min_x, clean_max_y),
        fitz.Rect(clean_max_x, clean_min_y, rx1, clean_max_y),
    ), (
        max(0, int(round((clean_min_x - rx0) * scale))),
        max(0, int(round((clean_min_y - ry0) * scale))),
        min(w_img, int(round((clean_max_x - rx0) * scale))),
        min(h_img, int(round((clean_max_y - ry0) * scale))),
    )


@bridge.expose
def run_pdf_cleaner(path_str: str, whiten_mode: str = "none", whiten_dpi: int = 180):
    """
    PDF 扫描件智能去黑边核心逻辑 (接入 bridge 终端版)。
    支持可选保红章去灰底漂白 (whiten_mode: none / light / standard / strong)，
    默认 none 完全保持原有矢量遮边无损模式；开启漂白后自动去除纸张灰底阴影并完整保留红色公章与 PDF 目录书签。
    """
    try:
        if not (path_str or "").strip():
            return {"status": "error", "msg": "请选择要去黑边的 PDF 文件或文件夹"}

        w_mode = str(whiten_mode or "none").strip().lower()
        if w_mode not in _VALID_WHITEN_MODES:
            return {"status": "error", "msg": f"不支持的漂白强度模式: {whiten_mode}"}
        dpi_val = 180
        if w_mode != "none":
            try:
                if isinstance(whiten_dpi, bool):
                    raise ValueError("布尔值不可作为 DPI")
                dpi_f = float(whiten_dpi if whiten_dpi not in (None, "") else 180)
                if not math.isfinite(dpi_f):
                    raise ValueError("非有限数字")
                dpi_val = max(100, min(300, int(round(dpi_f))))
            except (TypeError, ValueError, OverflowError):
                return {"status": "error", "msg": "漂白渲染 DPI 必须为 100 ~ 300 之间的数字"}

        target_path = Path(path_str.strip()).resolve()
        pdf_files = []

        if target_path.is_file() and target_path.suffix.lower() == '.pdf':
            pdf_files = [target_path]
            output_dir = target_path.parent
        elif target_path.is_dir():
            pdf_files = sorted(
                (
                    p for p in target_path.glob("*.pdf")
                    if p.is_file()
                    and not p.name.startswith("~$")
                    and not re.search(r"_(?:去边|去边漂白)(?: \(\d+\))?$", p.stem)
                ),
                key=lambda x: x.name.lower(),
            )
            output_dir = target_path / ("已去边漂白" if w_mode != "none" else "已去边")
            if pdf_files and not output_dir.exists():
                output_dir.mkdir()
        else:
            return {"status": "error", "msg": "无效的路径，请选择 PDF 文件或包含 PDF 的文件夹"}

        if not pdf_files:
            return {"status": "error", "msg": "未找到任何 PDF 文件！"}

        mode_desc = f" + 保红章漂白({w_mode}, {dpi_val} DPI)" if w_mode != "none" else ""
        bridge.update_terminal(f"[*] 共找到 {len(pdf_files)} 个 PDF 文件，准备执行去黑边{mode_desc}...")

        success_count = 0
        failed_files = []
        last_output_path = None
        for idx, pdf_path in enumerate(pdf_files):
            if bridge.is_cancelled():
                return {
                    "status": "cancelled",
                    "msg": f"任务已中止（已完成 {success_count}/{len(pdf_files)} 个）",
                    "data": {"output_path": str(output_dir)},
                }
            bridge.update_progress(idx, len(pdf_files), f"处理 {pdf_path.name} ({idx + 1}/{len(pdf_files)})")
            bridge.update_terminal(f"[*] 正在处理 ({idx + 1}/{len(pdf_files)}): {pdf_path.name}")

            if target_path.is_file():
                suffix_tag = "_去边漂白" if w_mode != "none" else "_去边"
                out_name = f"{pdf_path.stem}{suffix_tag}{pdf_path.suffix}"
                out_path = output_dir / out_name
            else:
                out_path = output_dir / pdf_path.name

            doc = None
            out_doc = None
            try:
                doc = fitz.open(str(pdf_path))
                if getattr(doc, "needs_pass", False):
                    raise ValueError("PDF 已加密，请先解密后再去黑边")
                total_pages = len(doc)
                if total_pages == 0:
                    raise ValueError("PDF 不包含任何页面")

                if w_mode != "none":
                    # 保红章漂白模式：逐页彩色渲染 -> 去黑边 -> 去灰底保红章 -> 重建干净 PDF 并完整保留原书签
                    orig_toc = []
                    try:
                        orig_toc = doc.get_toc(simple=False) or []
                    except Exception:
                        orig_toc = []
                    out_doc = fitz.open()
                    for page_num in range(total_pages):
                        if bridge.is_cancelled():
                            return {
                                "status": "cancelled",
                                "msg": f"任务已中止（已完成 {success_count}/{len(pdf_files)} 个）",
                                "data": {"output_path": str(output_dir)},
                            }
                        if page_num % 5 == 0 or page_num == total_pages - 1:
                            if len(pdf_files) == 1:
                                bridge.update_progress(
                                    page_num + 1,
                                    total_pages,
                                    f"去边漂白 {pdf_path.name}: {page_num + 1}/{total_pages} 页",
                                )
                            if page_num % 5 == 0:
                                bridge.update_terminal(f"  └─ 正在去边漂白 {page_num + 1}/{total_pages}...")

                        page = doc[page_num]
                        rx0, ry0, rx1, ry1 = page.rect
                        rw = max(float(rx1 - rx0), 1.0)
                        rh = max(float(ry1 - ry0), 1.0)
                        scale = min(dpi_val / 72.0, 2600.0 / max(rw, rh))
                        pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), colorspace=fitz.csRGB, alpha=False)
                        rgb = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.h, pix.w, 3)
                        bgr = cv2.cvtColor(rgb, cv2.COLOR_RGB2BGR)
                        gray = cv2.cvtColor(bgr, cv2.COLOR_BGR2GRAY)

                        detected = _detect_clean_border_rects(gray, rx0, ry0, rx1, ry1, scale)
                        if detected is not None:
                            _rects, (px0, py0, px1, py1) = detected
                            if py0 > 0:
                                bgr[:py0, :] = 255
                            if py1 < bgr.shape[0]:
                                bgr[py1:, :] = 255
                            if px0 > 0:
                                bgr[:, :px0] = 255
                            if px1 < bgr.shape[1]:
                                bgr[:, px1:] = 255

                        whitened_bgr = whiten_scan_bgr_preserve_red_seal(bgr, strength=w_mode)
                        whitened_rgb = cv2.cvtColor(whitened_bgr, cv2.COLOR_BGR2RGB)
                        buf = io.BytesIO()
                        Image.fromarray(whitened_rgb).save(buf, format="JPEG", quality=88, optimize=True)
                        new_pg = out_doc.new_page(width=rw, height=rh)
                        new_pg.insert_image(new_pg.rect, stream=buf.getvalue(), keep_proportion=False)

                    if orig_toc:
                        try:
                            import core_pdf_bookmark
                            safe_toc = core_pdf_bookmark.sanitize_pdf_toc_for_set_toc(doc, orig_toc, len(out_doc), page_offset=0)
                            if safe_toc:
                                out_doc.set_toc(safe_toc, collapse=0)
                        except Exception:
                            try:
                                simple_toc = [[max(1, int(r[0] or 1)), str(r[1] or ""), max(1, min(len(out_doc), int(r[2] or 1)))] for r in orig_toc if len(r) >= 3]
                                out_doc.set_toc(simple_toc, collapse=0)
                            except Exception:
                                pass
                    save_target_doc = out_doc
                else:
                    for page_num in range(total_pages):
                        if bridge.is_cancelled():
                            return {
                                "status": "cancelled",
                                "msg": f"任务已中止（已完成 {success_count}/{len(pdf_files)} 个）",
                                "data": {"output_path": str(output_dir)},
                            }
                        if page_num % 10 == 0 or page_num == total_pages - 1:
                            if len(pdf_files) == 1:
                                bridge.update_progress(page_num + 1, total_pages, f"去黑边 {pdf_path.name}: {page_num + 1}/{total_pages} 页")
                            if page_num % 10 == 0:
                                bridge.update_terminal(f"  └─ 正在扫描页面 {page_num + 1}/{total_pages}...")

                        page = doc[page_num]
                        rx0, ry0, rx1, ry1 = page.rect
                        rw = max(float(rx1 - rx0), 1.0)
                        rh = max(float(ry1 - ry0), 1.0)
                        scale = min(2.0, 2400.0 / max(rw, rh))

                        pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), colorspace=fitz.csGRAY, alpha=False)
                        gray = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.h, pix.w)

                        detected = _detect_clean_border_rects(gray, rx0, ry0, rx1, ry1, scale)
                        if detected is not None:
                            rects, _px_box = detected
                            try:
                                page.wrap_contents()
                            except Exception:
                                pass
                            derot = page.derotation_matrix
                            cb, mb = page.cropbox, page.mediabox
                            t_mat = page.transformation_matrix
                            for r in rects:
                                if r.width > 0 and r.height > 0:
                                    # 严格映射视觉坐标 -> MediaBox -> PDF 坐标 -> transformation_matrix，兼容旋转 + 内缩 CropBox + 非零原点 MediaBox
                                    unrot_local = (r * derot).normalize()
                                    mb_r = fitz.Rect(
                                        unrot_local.x0 + cb.x0,
                                        unrot_local.y0 + cb.y0,
                                        unrot_local.x1 + cb.x0,
                                        unrot_local.y1 + cb.y0,
                                    )
                                    pdf_r = fitz.Rect(mb_r.x0, mb.y1 - mb_r.y1, mb_r.x1, mb.y1 - mb_r.y0)
                                    draw_r = (pdf_r * t_mat).normalize()
                                    if draw_r.width > 0 and draw_r.height > 0:
                                        page.draw_rect(draw_r, color=None, fill=(1, 1, 1))
                        else:
                            bridge.update_terminal(f"  └─ ⚠️ 第 {page_num + 1} 页无法确定内容边界，保留原页面")
                    save_target_doc = doc

                with tempfile.TemporaryDirectory(dir=str(output_dir), ignore_cleanup_errors=True) as tmpdir:
                    temporary_pdf = Path(tmpdir) / "result.pdf"
                    try:
                        save_target_doc.save(str(temporary_pdf), deflate=True, garbage=3)
                    except Exception:
                        save_target_doc.save(str(temporary_pdf))
                    out_path = publish_output(temporary_pdf, out_path)

                success_count += 1
                last_output_path = out_path
                bridge.update_progress(idx + 1, len(pdf_files), f"已完成 {idx + 1}/{len(pdf_files)}")
                bridge.update_terminal(f"  └─ ✅ 保存成功: {out_path.name}")
            except Exception as file_err:
                failed_files.append(f"{pdf_path.name}: {file_err}")
                bridge.update_terminal(f"  └─ [x] 处理失败: {pdf_path.name} - {file_err}")
                if target_path.is_file():
                    return {"status": "error", "msg": str(file_err)}
            finally:
                if out_doc is not None:
                    out_doc.close()
                if doc is not None:
                    doc.close()

        if success_count == 0:
            return {"status": "error", "msg": f"全部文件去边失败：{failed_files[0] if failed_files else '未知错误'}"}

        output_ref = str(last_output_path if target_path.is_file() else output_dir)
        if failed_files:
            return {
                "status": "partial",
                "msg": f"部分完成：成功去边 {success_count}/{len(pdf_files)} 个，失败 {len(failed_files)} 个。",
                "data": {"output_path": output_ref},
            }

        return {
            "status": "success",
            "msg": f"执行完毕！成功去边 {success_count}/{len(pdf_files)} 个文件。",
            "data": {"output_path": output_ref},
        }
    except Exception as e:
        import traceback
        traceback.print_exc()
        return {"status": "error", "msg": str(e)}
