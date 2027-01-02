# -*- coding: utf-8 -*-
import bridge, io, math, re, time, threading, img2pdf, os, tempfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from PIL import Image, ImageOps, ImageSequence
from safe_output import publish_output


def _start_heartbeat(label, state, interval=5):
    stop_event = threading.Event()
    start_time = time.time()

    def worker():
        while not stop_event.wait(interval):
            stage = state.get("stage", "处理中")
            current = state.get("current")
            total = state.get("total")
            elapsed = int(time.time() - start_time)
            if current is not None and total:
                bridge.update_terminal(f"⏳ [{label}] {stage}: {current}/{total}，已耗时 {elapsed}s")
            else:
                bridge.update_terminal(f"⏳ [{label}] {stage}，已耗时 {elapsed}s")

    thread = threading.Thread(target=worker, daemon=True)
    thread.start()
    return stop_event, thread


def _stop_heartbeat(stop_event, thread):
    stop_event.set()
    try:
        thread.join(timeout=1)
    except Exception:
        pass


# 透明 PNG / WebP / BMP / 多页 TIFF 补白转 JPEG 逻辑（保留原图 DPI，避免 300-DPI 扫描件被按 96 DPI 放大 3.125 倍）
def _extract_valid_dpi(info_dict):
    raw_dpi = (info_dict or {}).get("dpi")
    if isinstance(raw_dpi, (tuple, list)) and len(raw_dpi) >= 2:
        try:
            dx, dy = float(raw_dpi[0]), float(raw_dpi[1])
            if math.isfinite(dx) and math.isfinite(dy) and 10.0 <= dx <= 2400.0 and 10.0 <= dy <= 2400.0:
                return (round(dx), round(dy))
        except (TypeError, ValueError):
            pass
    return None


def _pil_frame_to_jpeg_bytes(frame, dpi_override=None) -> io.BytesIO:
    dpi_val = dpi_override or _extract_valid_dpi(getattr(frame, "info", None))
    im = ImageOps.exif_transpose(frame)
    if dpi_val is None:
        dpi_val = _extract_valid_dpi(getattr(im, "info", None))
    if im.mode in ("RGBA", "LA", "PA") or (im.mode == "P" and "transparency" in im.info):
        rgba = im.convert("RGBA")
        bg = Image.new("RGB", rgba.size, (255, 255, 255))
        bg.paste(rgba, mask=rgba.split()[-1])
        out = bg
    else:
        out = im.convert("RGB")
    buf = io.BytesIO()
    save_kw = {"format": "JPEG", "quality": 95}
    if dpi_val is not None:
        save_kw["dpi"] = dpi_val
    out.save(buf, **save_kw)
    buf.seek(0)
    return buf


def _png_to_white_jpeg_bytes(p):
    with Image.open(p) as im:
        return _pil_frame_to_jpeg_bytes(im)


def _image_to_pdf_inputs(p: Path):
    ext = p.suffix.lower()
    if ext in (".tif", ".tiff"):
        frames = []
        with Image.open(p) as im:
            base_dpi = _extract_valid_dpi(getattr(im, "info", None))
            for frame in ImageSequence.Iterator(im):
                f_dpi = _extract_valid_dpi(getattr(frame, "info", None)) or base_dpi
                frames.append(_pil_frame_to_jpeg_bytes(frame.copy(), dpi_override=f_dpi))
        return frames
    if ext in _CONVERT_VIA_PIL_EXTS:
        return [_png_to_white_jpeg_bytes(p)]
    return [str(p)]


_SUPPORTED_IMG_EXTS = (".jpg", ".jpeg", ".png", ".bmp", ".webp", ".tif", ".tiff")
_CONVERT_VIA_PIL_EXTS = (".png", ".webp", ".bmp", ".tif", ".tiff")
_VALID_LAYOUT_MODES = {"original", "a4_1up", "a4_2up", "a4_4up"}
_VALID_WHITEN_MODES = {"none", "light", "standard", "strong"}

# 标准 A4 @ 200 DPI 画布（1654 x 2339 px，对应精确 595.44 x 842.04 pt，兼顾打印清晰度与文件体积）
_A4_DPI = 200
_A4_W_PX = 1654
_A4_H_PX = 2339


def _get_a4_grid_geometry(layout_mode: str):
    if layout_mode == "a4_2up":
        cols, rows = 1, 2
    elif layout_mode == "a4_4up":
        cols, rows = 2, 2
    else:
        cols, rows = 1, 1
    margin_x = 95
    margin_y = 105
    gap_x = 56
    gap_y = 64
    cell_w = (_A4_W_PX - 2 * margin_x - gap_x * (cols - 1)) // cols
    cell_h = (_A4_H_PX - 2 * margin_y - gap_y * (rows - 1)) // rows
    return cols, rows, margin_x, margin_y, gap_x, gap_y, cell_w, cell_h


def _resize_to_fit_cell(im: Image.Image, cell_w: int, cell_h: int, close_src: bool = True) -> Image.Image:
    iw, ih = max(1, im.width), max(1, im.height)
    scale = min(cell_w / float(iw), cell_h / float(ih), 2.5)
    nw = max(1, int(round(iw * scale)))
    nh = max(1, int(round(ih * scale)))
    if nw != iw or nh != ih:
        resized = im.resize((nw, nh), Image.Resampling.LANCZOS)
        if close_src:
            try:
                im.close()
            except Exception:
                pass
        return resized
    return im


def _pil_to_rgb_normalized(frame, whiten_mode: str = "none", dpi_override=None, fit_cell=None):
    dpi_val = dpi_override or _extract_valid_dpi(getattr(frame, "info", None))
    im = ImageOps.exif_transpose(frame)
    if dpi_val is None:
        dpi_val = _extract_valid_dpi(getattr(im, "info", None))
    if im.mode in ("RGBA", "LA", "PA") or (im.mode == "P" and "transparency" in im.info):
        rgba = im.convert("RGBA")
        bg = Image.new("RGB", rgba.size, (255, 255, 255))
        bg.paste(rgba, mask=rgba.split()[-1])
        rgb = bg
    else:
        rgb = im.convert("RGB")
    if whiten_mode != "none":
        import cv2
        import numpy as np
        import core_pdf_cleaner

        bgr = cv2.cvtColor(np.array(rgb), cv2.COLOR_RGB2BGR)
        clean_bgr = core_pdf_cleaner.whiten_scan_bgr_preserve_red_seal(bgr, strength=whiten_mode)
        try:
            rgb.close()
        except Exception:
            pass
        rgb = Image.fromarray(cv2.cvtColor(clean_bgr, cv2.COLOR_BGR2RGB))
    if fit_cell is not None:
        rgb = _resize_to_fit_cell(rgb, fit_cell[0], fit_cell[1])
    return rgb, dpi_val


def _load_images_as_rgb_list(p: Path, whiten_mode: str = "none", fit_cell=None):
    ext = p.suffix.lower()
    frames_rgb = []
    with Image.open(p) as im:
        base_dpi = _extract_valid_dpi(getattr(im, "info", None))
        if ext in (".tif", ".tiff"):
            for frame in ImageSequence.Iterator(im):
                f_dpi = _extract_valid_dpi(getattr(frame, "info", None)) or base_dpi
                frames_rgb.append(
                    _pil_to_rgb_normalized(frame.copy(), whiten_mode=whiten_mode, dpi_override=f_dpi, fit_cell=fit_cell)
                )
        else:
            frames_rgb.append(
                _pil_to_rgb_normalized(im, whiten_mode=whiten_mode, dpi_override=base_dpi, fit_cell=fit_cell)
            )
    return frames_rgb


def _load_whitened_original_jpegs(p: Path, whiten_mode: str) -> list:
    """原图模式漂白：逐帧即时压为带原始 DPI 的 JPEG BytesIO 并释放 PIL 对象，避免大目录内存峰值。"""
    out_bufs = []
    for rgb, dpi_val in _load_images_as_rgb_list(p, whiten_mode=whiten_mode, fit_cell=None):
        try:
            buf = io.BytesIO()
            save_kw = {"format": "JPEG", "quality": 92, "optimize": True}
            if dpi_val is not None:
                save_kw["dpi"] = dpi_val
            rgb.save(buf, **save_kw)
            buf.seek(0)
            out_bufs.append(buf)
        finally:
            try:
                rgb.close()
            except Exception:
                pass
    return out_bufs


def _compose_single_a4_chunk(
    chunk_images,
    layout_mode: str,
    pre_fitted: bool = False,
    close_inputs: bool = False,
) -> io.BytesIO:
    cols, _rows, margin_x, margin_y, gap_x, gap_y, cell_w, cell_h = _get_a4_grid_geometry(layout_mode)
    canvas = Image.new("RGB", (_A4_W_PX, _A4_H_PX), (255, 255, 255))
    try:
        for slot_idx, im in enumerate(chunk_images):
            r = slot_idx // cols
            c = slot_idx % cols
            box_x = margin_x + c * (cell_w + gap_x)
            box_y = margin_y + r * (cell_h + gap_y)
            resized = im if pre_fitted else _resize_to_fit_cell(im, cell_w, cell_h, close_src=False)
            try:
                nw, nh = resized.size
                px = box_x + (cell_w - nw) // 2
                py = box_y + (cell_h - nh) // 2
                canvas.paste(resized, (px, py))
            finally:
                if resized is not im:
                    try:
                        resized.close()
                    except Exception:
                        pass
        buf = io.BytesIO()
        canvas.save(buf, format="JPEG", quality=92, dpi=(_A4_DPI, _A4_DPI), optimize=True)
        buf.seek(0)
        return buf
    finally:
        try:
            canvas.close()
        except Exception:
            pass
        if close_inputs:
            for im in chunk_images:
                try:
                    im.close()
                except Exception:
                    pass


def _compose_a4_grid_pages(rgb_images, layout_mode: str):
    """
    将多张 RGB 图片按标准 A4 网格等比居中拼版，输出带 200 DPI 元数据的 JPEG BytesIO 列表：
    - a4_1up: 1 张/页（标准 A4 统一页面尺寸）
    - a4_2up: 2 张/页（竖向 1 列 × 2 行，适合身份证正反面 / 资质证书正副本）
    - a4_4up: 4 张/页（2 列 × 2 行，适合社保/小票/执业证批量汇总）
    """
    cols, rows, *_ = _get_a4_grid_geometry(layout_mode)
    per_page = cols * rows
    pages_buf = []
    for start in range(0, len(rgb_images), per_page):
        if bridge.is_cancelled():
            return None
        chunk = rgb_images[start:start + per_page]
        pages_buf.append(_compose_single_a4_chunk(chunk, layout_mode, pre_fitted=False, close_inputs=False))
    return pages_buf


@bridge.expose
def run_img2pdf(path, recursive, include_root, layout_mode="original", whiten_mode="none"):
    try:
        if not str(path or "").strip():
            return {"status": "error", "msg": "请选择有效的图片文件夹"}
        l_mode = str(layout_mode or "original").strip().lower()
        if l_mode not in _VALID_LAYOUT_MODES:
            return {"status": "error", "msg": f"不支持的拼版模式: {layout_mode}"}
        w_mode = str(whiten_mode or "none").strip().lower()
        if w_mode not in _VALID_WHITEN_MODES:
            return {"status": "error", "msg": f"不支持的漂白强度模式: {whiten_mode}"}

        root_folder = Path(path).resolve()
        if not root_folder.is_dir():
            return {"status": "error", "msg": "请选择有效的图片文件夹"}

        targets = [d for d in root_folder.rglob("*") if d.is_dir()] if recursive else [root_folder]
        if recursive and include_root:
            targets.insert(0, root_folder)

        converted_count = 0
        failed_folders = []
        last_output = None
        for folder_idx, folder in enumerate(targets, 1):
            if bridge.is_cancelled():
                return {
                    "status": "cancelled",
                    "msg": f"任务已中止（已生成 {converted_count} 个 PDF）",
                    "data": {"output_path": str(root_folder)},
                }
            imgs = sorted(
                [p for p in folder.iterdir() if p.is_file() and p.suffix.lower() in _SUPPORTED_IMG_EXTS],
                key=lambda p: [int(t) if t.isdigit() else t.lower() for t in re.split(r"([0-9]+)", p.name)],
            )
            if not imgs:
                continue
            bridge.update_progress(folder_idx - 1, len(targets), f"打包图片目录 {folder.name}")

            state = {"stage": "准备图片", "current": 0, "total": len(imgs)}
            stop_event, heartbeat_thread = _start_heartbeat(folder.name, state)
            inputs = []
            try:
                layout_lbl = {
                    "original": "原图 1 页 1 张",
                    "a4_1up": "标准 A4 单图居中",
                    "a4_2up": "证照 A4 2合1 拼版",
                    "a4_4up": "证照 A4 4合1 拼版",
                }[l_mode]
                whiten_lbl = f" + 保红章漂白({w_mode})" if w_mode != "none" else ""
                bridge.update_terminal(f"[*] 正在打包目录: {folder.name}（{len(imgs)} 张 · {layout_lbl}{whiten_lbl}）")

                if l_mode != "original" or w_mode != "none":
                    workers = min(4, max(1, os.cpu_count() or 2))
                    if l_mode == "original":
                        # 流式处理：每张图漂白后立即压成带 DPI 的 JPEG 字节并释放 PIL 内存
                        if workers > 1 and len(imgs) >= 4:
                            Image.init()
                            ex = ThreadPoolExecutor(max_workers=workers)
                            try:
                                def _whiten_one(im_p: Path):
                                    if bridge.is_cancelled():
                                        return None
                                    return _load_whitened_original_jpegs(im_p, w_mode)

                                futs = [ex.submit(_whiten_one, im_p) for im_p in imgs]
                                for idx, fut in enumerate(futs, 1):
                                    if bridge.is_cancelled():
                                        for f in futs:
                                            f.cancel()
                                        return {
                                            "status": "cancelled",
                                            "msg": f"任务已中止（已生成 {converted_count} 个 PDF）",
                                            "data": {"output_path": str(root_folder)},
                                        }
                                    part = fut.result()
                                    if part is None:
                                        return {
                                            "status": "cancelled",
                                            "msg": f"任务已中止（已生成 {converted_count} 个 PDF）",
                                            "data": {"output_path": str(root_folder)},
                                        }
                                    inputs.extend(part)
                                    state.update({"stage": "保红章漂白", "current": idx, "total": len(imgs)})
                            finally:
                                ex.shutdown(wait=True, cancel_futures=True)
                        else:
                            for idx, im_p in enumerate(imgs, 1):
                                if bridge.is_cancelled():
                                    return {
                                        "status": "cancelled",
                                        "msg": f"任务已中止（已生成 {converted_count} 个 PDF）",
                                        "data": {"output_path": str(root_folder)},
                                    }
                                inputs.extend(_load_whitened_original_jpegs(im_p, w_mode))
                                state.update({"stage": "保红章漂白", "current": idx, "total": len(imgs)})
                    else:
                        # A4 网格拼版：工作线程内即预缩放到格位尺寸，满 per_page 立即合帧落盘字节并释放 PIL 图像防 OOM
                        cols, rows, _mx, _my, _gx, _gy, cell_w, cell_h = _get_a4_grid_geometry(l_mode)
                        per_page = cols * rows
                        pending_frames = []

                        def _flush_pending(force_tail: bool = False):
                            while len(pending_frames) >= per_page or (force_tail and pending_frames):
                                chunk = pending_frames[:per_page]
                                del pending_frames[:per_page]
                                inputs.append(_compose_single_a4_chunk(chunk, l_mode, pre_fitted=True, close_inputs=True))

                        try:
                            if workers > 1 and len(imgs) >= 4:
                                Image.init()
                                ex = ThreadPoolExecutor(max_workers=workers)
                                try:
                                    def _load_fit(im_p: Path):
                                        if bridge.is_cancelled():
                                            return None
                                        return [im for im, _ in _load_images_as_rgb_list(im_p, whiten_mode=w_mode, fit_cell=(cell_w, cell_h))]

                                    futs = [ex.submit(_load_fit, im_p) for im_p in imgs]
                                    for idx, fut in enumerate(futs, 1):
                                        if bridge.is_cancelled():
                                            for f in futs:
                                                f.cancel()
                                            return {
                                                "status": "cancelled",
                                                "msg": f"任务已中止（已生成 {converted_count} 个 PDF）",
                                                "data": {"output_path": str(root_folder)},
                                            }
                                        part = fut.result()
                                        if part is None:
                                            return {
                                                "status": "cancelled",
                                                "msg": f"任务已中止（已生成 {converted_count} 个 PDF）",
                                                "data": {"output_path": str(root_folder)},
                                            }
                                        pending_frames.extend(part)
                                        _flush_pending(force_tail=False)
                                        state.update({"stage": "处理/拼版图片", "current": idx, "total": len(imgs)})
                                finally:
                                    ex.shutdown(wait=True, cancel_futures=True)
                            else:
                                for idx, im_p in enumerate(imgs, 1):
                                    if bridge.is_cancelled():
                                        return {
                                            "status": "cancelled",
                                            "msg": f"任务已中止（已生成 {converted_count} 个 PDF）",
                                            "data": {"output_path": str(root_folder)},
                                        }
                                    pending_frames.extend(
                                        im for im, _ in _load_images_as_rgb_list(im_p, whiten_mode=w_mode, fit_cell=(cell_w, cell_h))
                                    )
                                    _flush_pending(force_tail=False)
                                    state.update({"stage": "处理/拼版图片", "current": idx, "total": len(imgs)})

                            if bridge.is_cancelled():
                                return {
                                    "status": "cancelled",
                                    "msg": f"任务已中止（已生成 {converted_count} 个 PDF）",
                                    "data": {"output_path": str(root_folder)},
                                }
                            _flush_pending(force_tail=True)
                        finally:
                            for rem_im in pending_frames:
                                try:
                                    rem_im.close()
                                except Exception:
                                    pass
                            pending_frames.clear()
                else:
                    pil_count = sum(1 for im_p in imgs if im_p.suffix.lower() in _CONVERT_VIA_PIL_EXTS)
                    workers = min(4, max(1, os.cpu_count() or 2))
                    if workers > 1 and pil_count >= 4:
                        # 主线程预初始化 Pillow 插件表，防止多线程 Image.init() 无锁竞态
                        Image.init()
                        ex = ThreadPoolExecutor(max_workers=workers)
                        try:
                            def _prep_one(im_path: Path):
                                if bridge.is_cancelled():
                                    return None
                                return _image_to_pdf_inputs(im_path)

                            futs = [ex.submit(_prep_one, im_p) for im_p in imgs]
                            for idx, fut in enumerate(futs, 1):
                                if bridge.is_cancelled():
                                    for f in futs:
                                        f.cancel()
                                    return {
                                        "status": "cancelled",
                                        "msg": f"任务已中止（已生成 {converted_count} 个 PDF）",
                                        "data": {"output_path": str(root_folder)},
                                    }
                                part = fut.result()
                                if part is None:
                                    return {
                                        "status": "cancelled",
                                        "msg": f"任务已中止（已生成 {converted_count} 个 PDF）",
                                        "data": {"output_path": str(root_folder)},
                                    }
                                inputs.extend(part)
                                state.update({"stage": "整理图片", "current": idx, "total": len(imgs)})
                                if idx % 20 == 0 or idx == len(imgs):
                                    bridge.update_terminal(f"  └─ 已准备图片 {idx}/{len(imgs)}")
                        finally:
                            ex.shutdown(wait=True, cancel_futures=True)
                    else:
                        for idx, img in enumerate(imgs, 1):
                            if bridge.is_cancelled():
                                return {
                                    "status": "cancelled",
                                    "msg": f"任务已中止（已生成 {converted_count} 个 PDF）",
                                    "data": {"output_path": str(root_folder)},
                                }
                            state.update({"stage": "整理图片", "current": idx, "total": len(imgs)})
                            if idx % 20 == 0 or idx == len(imgs):
                                bridge.update_terminal(f"  └─ 已准备图片 {idx}/{len(imgs)}")
                            inputs.extend(_image_to_pdf_inputs(img))

                state.update({"stage": "写入 PDF", "current": None, "total": None})
                out_file = folder / f"{folder.name}.pdf"
                fd, tmp_name = tempfile.mkstemp(prefix=".img2pdf_", suffix=".pdf", dir=str(folder))
                try:
                    with os.fdopen(fd, "wb") as f:
                        img2pdf.convert(inputs, outputstream=f, rotation=img2pdf.Rotation.ifvalid)
                    out_file = publish_output(Path(tmp_name), out_file)
                finally:
                    Path(tmp_name).unlink(missing_ok=True)
                bridge.update_terminal(f"  └─ ✅ 已生成: {out_file.name}")
                converted_count += 1
                last_output = out_file
                bridge.update_progress(folder_idx, len(targets), f"已完成目录 {folder_idx}/{len(targets)}")
            except Exception as folder_err:
                failed_folders.append(f"{folder.name}: {folder_err}")
                bridge.update_terminal(f"  └─ [x] 打包失败 ({folder.name}): {folder_err}")
            finally:
                for item in inputs:
                    if hasattr(item, "close"):
                        try:
                            item.close()
                        except Exception:
                            pass
                _stop_heartbeat(stop_event, heartbeat_thread)

        if converted_count == 0:
            if failed_folders:
                return {"status": "error", "msg": failed_folders[0]}
            return {"status": "error", "msg": "未找到可转换的图片文件"}

        output_ref = str(last_output if converted_count == 1 and not failed_folders and last_output else root_folder)
        if failed_folders:
            return {
                "status": "partial",
                "msg": f"部分完成：成功生成 {converted_count} 个 PDF，失败 {len(failed_folders)} 个目录",
                "data": {"output_path": output_ref},
            }
        return {"status": "success", "msg": f"共生成 {converted_count} 个 PDF", "data": {"output_path": output_ref}}
    except Exception as e:
        return {"status": "error", "msg": str(e)}
