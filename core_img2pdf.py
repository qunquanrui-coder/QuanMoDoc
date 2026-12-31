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


@bridge.expose
def run_img2pdf(path, recursive, include_root):
    try:
        if not str(path or "").strip():
            return {"status": "error", "msg": "请选择有效的图片文件夹"}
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
                bridge.update_terminal(f"[*] 正在打包目录: {folder.name}，共 {len(imgs)} 张图片")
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
