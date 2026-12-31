# -*- coding: utf-8 -*-

import multiprocessing
import os
import re
import tempfile
from concurrent.futures import ProcessPoolExecutor, as_completed, wait as futures_wait
from concurrent.futures.process import BrokenProcessPool
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple, Union

import cv2
import fitz
import numpy as np
from docx import Document
from PIL import Image, ImageOps, ImageSequence

import bridge
import core_ocr
from safe_output import publish_output

_SUPPORTED_IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".webp", ".tif", ".tiff"}
_SUPPORTED_ALL_EXTS = _SUPPORTED_IMAGE_EXTS | {".pdf"}
_XML_ILLEGAL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")


def _sanitize_xml_text(text: str) -> str:
    return _XML_ILLEGAL_RE.sub("", str(text or ""))


def _natural_key(name: str):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", name)]


def _sort_ocr_lines_reading_order(items: List[Any]) -> List[str]:
    """按自然阅读顺序（同行合并、自上而下、自左向右）整理 RapidOCR 输出文本。"""
    entries: List[Tuple[float, float, float, str]] = []
    for item in items:
        if not item or len(item) < 3:
            continue
        box, raw_txt, conf = item[0], item[1], item[2]
        txt = str(raw_txt or "").strip()
        try:
            score = float(conf)
        except Exception:
            score = 0.0
        if not txt or not (score >= 0.35) or not box or len(box) < 4:
            continue
        xs = [float(pt[0]) for pt in box]
        ys = [float(pt[1]) for pt in box]
        y_center = (min(ys) + max(ys)) / 2.0
        h = max(8.0, max(ys) - min(ys))
        entries.append((y_center, min(xs), h, txt))

    if not entries:
        return []

    entries.sort(key=lambda e: (e[0], e[1]))
    grouped: List[List[Tuple[float, float, float, str]]] = []
    for entry in entries:
        if not grouped:
            grouped.append([entry])
            continue
        last_line = grouped[-1]
        # 锚定首元素与当前行中位 y，避免漂移连锁合并错位双栏
        anchor_y = last_line[0][0]
        ref_h = sum(x[2] for x in last_line) / len(last_line)
        if abs(entry[0] - anchor_y) <= max(4.0, ref_h * 0.50):
            last_line.append(entry)
        else:
            grouped.append([entry])

    lines: List[str] = []
    for row in grouped:
        row.sort(key=lambda x: x[1])
        lines.append("  ".join(x[3] for x in row))
    return lines


def _pil_frame_to_bgr(im: Image.Image):
    """EXIF 方向校正 + 透明补白 + 超大长边限幅防 OOM，输出 BGR 数组。"""
    im = ImageOps.exif_transpose(im)
    max_edge = getattr(core_ocr, "_RAPIDOCR_MAX_LONG_EDGE", 4200)
    if max(im.size) > max_edge:
        scale = float(max_edge) / float(max(im.size))
        im = im.resize(
            (max(1, int(round(im.width * scale))), max(1, int(round(im.height * scale)))),
            Image.Resampling.LANCZOS,
        )
    if im.mode in ("RGBA", "LA", "PA") or (im.mode == "P" and "transparency" in im.info):
        rgba = im.convert("RGBA")
        bg = Image.new("RGB", rgba.size, (255, 255, 255))
        bg.paste(rgba, mask=rgba.split()[-1])
        rgb = bg
    else:
        rgb = im.convert("RGB")
    arr = np.array(rgb)
    return cv2.cvtColor(arr, cv2.COLOR_RGB2BGR)


def _load_image_frame_bgr_at(img_path: Path, frame_idx: int):
    """按帧懒加载单张或指定 TIFF 帧为 BGR，避免多页大 TIFF 一次性解码撑爆内存。"""
    with Image.open(img_path) as im:
        if frame_idx > 0:
            im.seek(frame_idx)
        return _pil_frame_to_bgr(im.copy() if frame_idx > 0 else im)


def _load_image_frames_bgr(img_path: Path) -> List[Any]:
    """兼容中文路径、EXIF 方向与多页 TIFF 的图像帧读取。"""
    frames: List[Any] = []
    with Image.open(img_path) as im:
        n_frames = getattr(im, "n_frames", 1)
        if n_frames > 1 and img_path.suffix.lower() in (".tif", ".tiff"):
            for frame in ImageSequence.Iterator(im):
                frames.append(_pil_frame_to_bgr(frame.copy()))
        else:
            frames.append(_pil_frame_to_bgr(im))
    return frames


def _load_image_bgr(img_path: Path):
    """兼容单图调用方，返回首帧 BGR 数组。"""
    return _load_image_frame_bgr_at(img_path, 0)


_MP_EXTRACT_MIN_UNITS = 12


def _ocr_extract_mp_worker(
    task: Tuple[int, str, str, int, int, str, bool],
) -> Tuple[int, List[str], bool]:
    """子进程独立按路径打开指定页/帧并执行 RapidOCR，仅通过 IPC 回传轻量文本行。"""
    unit_idx, kind, file_path_str, sub_idx, dpi, enhance_mode, auto_deskew = task
    engine = core_ocr._MP_WORKER_ENGINE
    if engine is None:
        raise RuntimeError("子进程 RapidOCR 引擎初始化失败")
    p = Path(file_path_str)
    if kind == "pdf":
        with fitz.open(file_path_str) as doc:
            bgr = core_ocr._render_pdf_page_bgr(doc[sub_idx], dpi)
    else:
        bgr = _load_image_frame_bgr_at(p, sub_idx)
    items, _, used_enh = core_ocr._recognize_page_with_enhancement(
        engine, bgr, enhance_mode=enhance_mode, auto_deskew=auto_deskew
    )
    lines = _sort_ocr_lines_reading_order(items)
    return unit_idx, lines, used_enh


def _collect_extract_targets(target_paths: Union[str, Sequence[str]]) -> Tuple[List[Path], Path]:
    raw_list: List[str] = []
    if isinstance(target_paths, str):
        for line in target_paths.replace("\r\n", "\n").split("\n"):
            if line.strip():
                raw_list.append(line.strip())
    elif isinstance(target_paths, (list, tuple)):
        for item in target_paths:
            if str(item or "").strip():
                raw_list.append(str(item).strip())

    files: List[Path] = []
    seen = set()
    base_dir: Optional[Path] = None
    for raw in raw_list:
        p = Path(raw).resolve()
        if not p.exists():
            continue
        if p.is_file() and p.suffix.lower() in _SUPPORTED_ALL_EXTS:
            key = str(p).lower()
            if key not in seen:
                seen.add(key)
                files.append(p)
                if base_dir is None:
                    base_dir = p.parent
        elif p.is_dir():
            added_from_dir = False
            for f in sorted(p.iterdir(), key=lambda x: _natural_key(x.name)):
                if f.is_file() and f.suffix.lower() in _SUPPORTED_ALL_EXTS and not f.name.startswith("~$"):
                    key = str(f.resolve()).lower()
                    if key not in seen:
                        seen.add(key)
                        files.append(f.resolve())
                        added_from_dir = True
            if added_from_dir and base_dir is None:
                base_dir = p
    return files, (base_dir if base_dir is not None else Path.cwd())


@bridge.expose
def run_ocr_extract(
    target_paths: Union[str, Sequence[str]],
    output_format: str = "txt",
    enhance_mode: str = "auto",
    dpi: Any = 220,
    auto_deskew: bool = False,
    detect_inverted: bool = False,
) -> Dict[str, Any]:
    """批量识别图片或扫描版 PDF 中的文字，导出为 TXT / Markdown / Word，并返回预览文本。"""
    try:
        fmt = str(output_format or "txt").strip().lower()
        if fmt not in ("txt", "md", "docx"):
            return {"status": "error", "msg": f"不支持的导出格式: {output_format}"}

        enh = str(enhance_mode or "auto").strip().lower()
        if enh not in ("auto", "blur", "fast"):
            return {"status": "error", "msg": f"不支持的图像增强模式: {enhance_mode}"}

        try:
            resolved_dpi = core_ocr._parse_dpi(dpi)
        except ValueError as ve:
            return {"status": "error", "msg": str(ve)}

        files, base_dir = _collect_extract_targets(target_paths)
        if not files:
            return {"status": "error", "msg": "未找到可识别的图片或 PDF 文件"}

        engine = core_ocr.get_shared_rapidocr_engine(use_cls=bool(detect_inverted))
        if engine is None:
            return {"status": "error", "msg": "RapidOCR AI 引擎不可用，请检查依赖安装"}

        backend_name = getattr(engine, "backend_label", "RapidOCR AI")

        # 轻量预扫描文件头（不解码像素），汇总总识别单元数以决定是否启用多进程并发
        # unit tuple: (unit_idx, kind, file_path, sub_idx, sec_title)
        work_units: List[Tuple[int, str, Path, int, str]] = []
        failed: List[str] = []
        failed_paths: set = set()

        for file_path in files:
            if bridge.is_cancelled():
                return {"status": "cancelled", "msg": "提取任务已由用户中止"}
            try:
                ext = file_path.suffix.lower()
                if ext == ".pdf":
                    with fitz.open(str(file_path)) as doc:
                        if getattr(doc, "needs_pass", False):
                            raise ValueError("PDF 受打开密码保护，请先解密")
                        n_pages = len(doc)
                    for p_i in range(n_pages):
                        work_units.append((len(work_units), "pdf", file_path, p_i, f"{file_path.name} · 第 {p_i + 1} 页"))
                elif ext in (".tif", ".tiff"):
                    with Image.open(file_path) as im:
                        n_frames = max(1, int(getattr(im, "n_frames", 1)))
                    for f_i in range(n_frames):
                        title = f"{file_path.name} · 第 {f_i + 1} 页" if n_frames > 1 else file_path.name
                        work_units.append((len(work_units), "tiff", file_path, f_i, title))
                else:
                    work_units.append((len(work_units), "img", file_path, 0, file_path.name))
            except Exception as scan_err:
                fp_key = str(file_path)
                if fp_key not in failed_paths:
                    failed_paths.add(fp_key)
                    failed.append(f"{file_path.name}: {scan_err}")
                bridge.update_terminal(f"  └─ [x] 失败: {file_path.name} - {scan_err}")
                if len(files) == 1:
                    return {"status": "error", "msg": str(scan_err)}

        if not work_units:
            return {"status": "error", "msg": failed[0] if failed else "未能提取任何文本"}

        total_units = len(work_units)
        workers = (
            core_ocr._compute_ocr_workers(total_units)
            if (total_units >= _MP_EXTRACT_MIN_UNITS and isinstance(engine, core_ocr._RapidOCRAdapter))
            else 1
        )
        use_mp = workers > 1
        mode_tag = f"（{workers} 进程并发）" if use_mp else ""
        bridge.update_terminal(f"▶ 启动 {backend_name} 文字提取{mode_tag}，共 {len(files)} 个文件 / {total_units} 页(图)...")

        unit_results: Dict[int, List[str]] = {}
        completed_units = 0

        def _run_unit_single(unit_tuple: Tuple[int, str, Path, int, str]) -> Optional[Tuple[List[str], bool]]:
            _uid, kind, fp, sub_idx, _title = unit_tuple
            if kind == "pdf":
                with fitz.open(str(fp)) as doc:
                    bgr = core_ocr._render_pdf_page_bgr(doc[sub_idx], resolved_dpi)
            else:
                bgr = _load_image_frame_bgr_at(fp, sub_idx)
            items, _, used_enh = core_ocr._recognize_page_with_enhancement(
                engine, bgr, enhance_mode=enh, auto_deskew=bool(auto_deskew)
            )
            return _sort_ocr_lines_reading_order(items), used_enh

        if use_mp:
            cpu_cnt = os.cpu_count() or 4
            per_worker_threads = max(1, min(2, cpu_cnt // workers))
            ctx = multiprocessing.get_context("spawn")
            executor = ProcessPoolExecutor(
                max_workers=workers,
                mp_context=ctx,
                initializer=core_ocr._ocr_mp_worker_init,
                initargs=(bool(detect_inverted), per_worker_threads),
            )

            def _kill_extract_procs() -> None:
                procs = list((getattr(executor, "_processes", None) or {}).values())
                for proc in procs:
                    try:
                        if proc.is_alive():
                            proc.terminate()
                    except Exception:
                        pass
                for proc in procs:
                    try:
                        proc.join(timeout=0.5)
                    except Exception:
                        pass

            if hasattr(bridge, "register_process"):
                bridge.register_process(_kill_extract_procs)

            aborted_or_broken = False
            pool_broken = False
            fut_to_unit: Dict[Any, Tuple[int, str, Path, int, str]] = {}
            try:
                for u in work_units:
                    uid, kind, fp, sub_idx, _title = u
                    fut = executor.submit(
                        _ocr_extract_mp_worker,
                        (uid, kind, str(fp), sub_idx, resolved_dpi, enh, bool(auto_deskew)),
                    )
                    fut_to_unit[fut] = u

                for fut in as_completed(fut_to_unit):
                    if bridge.is_cancelled():
                        aborted_or_broken = True
                        for f in fut_to_unit:
                            f.cancel()
                        _kill_extract_procs()
                        return {"status": "cancelled", "msg": f"提取任务已中止（已识别 {completed_units}/{total_units} 页）"}

                    u = fut_to_unit[fut]
                    uid, _kind, fp, _sub_idx, sec_title = u
                    try:
                        _r_uid, lines, used_enh = fut.result()
                        unit_results[uid] = lines
                        completed_units += 1
                        bridge.update_progress(
                            completed_units, total_units, f"并发识别进度: {completed_units}/{total_units} 页"
                        )
                        enh_tag = " [模糊增强]" if used_enh else ""
                        bridge.update_terminal(f"  ├─ {sec_title} 提取 {len(lines)} 行{enh_tag}")
                    except BrokenProcessPool as bpe:
                        aborted_or_broken = True
                        for f in fut_to_unit:
                            f.cancel()
                        _kill_extract_procs()
                        if bridge.is_cancelled():
                            return {"status": "cancelled", "msg": f"提取任务已中止（已识别 {completed_units}/{total_units} 页）"}
                        pool_broken = True
                        bridge.update_terminal(f"⚠️ 多进程提取池异常 ({bpe})，自动回退单进程续跑剩余页面...")
                        break
                    except Exception as unit_err:
                        fp_key = str(fp)
                        if fp_key not in failed_paths:
                            failed_paths.add(fp_key)
                            failed.append(f"{fp.name}: {unit_err}")
                        bridge.update_terminal(f"  └─ [x] 失败: {sec_title} - {unit_err}")
                        if len(files) == 1:
                            aborted_or_broken = True
                            for f in fut_to_unit:
                                f.cancel()
                            futures_wait(list(fut_to_unit.keys()))
                            return {"status": "error", "msg": str(unit_err)}
            finally:
                if hasattr(bridge, "unregister_process"):
                    bridge.unregister_process(_kill_extract_procs)
                if aborted_or_broken:
                    _kill_extract_procs()
                executor.shutdown(wait=True, cancel_futures=True)

            # 若进程池崩溃，单进程补齐未完成单元
            if pool_broken:
                for u in work_units:
                    uid, _kind, fp, _sub_idx, sec_title = u
                    if uid in unit_results or str(fp) in failed_paths:
                        continue
                    if bridge.is_cancelled():
                        return {"status": "cancelled", "msg": "提取任务已由用户中止"}
                    try:
                        lines, used_enh = _run_unit_single(u)
                        unit_results[uid] = lines
                        completed_units += 1
                        bridge.update_progress(completed_units, total_units, f"识别进度: {completed_units}/{total_units} 页")
                        enh_tag = " [模糊增强]" if used_enh else ""
                        bridge.update_terminal(f"  ├─ {sec_title} 提取 {len(lines)} 行{enh_tag}")
                    except Exception as unit_err:
                        fp_key = str(fp)
                        if fp_key not in failed_paths:
                            failed_paths.add(fp_key)
                            failed.append(f"{fp.name}: {unit_err}")
                        if len(files) == 1:
                            return {"status": "error", "msg": str(unit_err)}
        else:
            # 单进程路径：PDF 复用已打开文档、多页 TIFF 逐帧懒加载省内存
            open_pdf_path: Optional[Path] = None
            open_pdf_doc = None
            try:
                for u in work_units:
                    if bridge.is_cancelled():
                        return {"status": "cancelled", "msg": f"提取任务已中止（已识别 {completed_units}/{total_units} 页）"}
                    uid, kind, fp, sub_idx, sec_title = u
                    if str(fp) in failed_paths:
                        continue
                    bridge.update_progress(completed_units, total_units, f"识别 {sec_title} ({completed_units + 1}/{total_units})")
                    try:
                        if kind == "pdf":
                            if open_pdf_path != fp:
                                if open_pdf_doc is not None:
                                    open_pdf_doc.close()
                                open_pdf_doc = fitz.open(str(fp))
                                open_pdf_path = fp
                            bgr = core_ocr._render_pdf_page_bgr(open_pdf_doc[sub_idx], resolved_dpi)
                        else:
                            bgr = _load_image_frame_bgr_at(fp, sub_idx)
                        items, _, used_enh = core_ocr._recognize_page_with_enhancement(
                            engine, bgr, enhance_mode=enh, auto_deskew=bool(auto_deskew)
                        )
                        lines = _sort_ocr_lines_reading_order(items)
                        unit_results[uid] = lines
                        completed_units += 1
                        enh_tag = " [模糊增强]" if used_enh else ""
                        bridge.update_terminal(f"  ├─ {sec_title} 提取 {len(lines)} 行{enh_tag}")
                    except Exception as file_err:
                        fp_key = str(fp)
                        if fp_key not in failed_paths:
                            failed_paths.add(fp_key)
                            failed.append(f"{fp.name}: {file_err}")
                        bridge.update_terminal(f"  └─ [x] 失败: {fp.name} - {file_err}")
                        if len(files) == 1:
                            return {"status": "error", "msg": str(file_err)}
                    bridge.update_progress(completed_units, total_units, f"已识别 {completed_units}/{total_units} 页")
            finally:
                if open_pdf_doc is not None:
                    try:
                        open_pdf_doc.close()
                    except Exception:
                        pass

        if bridge.is_cancelled():
            return {"status": "cancelled", "msg": "提取任务已由用户中止"}

        # 严格按原文件与页码/帧顺序组装输出
        sections: List[Tuple[str, List[str]]] = [
            (sec_title, unit_results[uid])
            for uid, _kind, _fp, _sub_idx, sec_title in work_units
            if uid in unit_results
        ]

        if not sections:
            return {"status": "error", "msg": failed[0] if failed else "未能提取任何文本"}

        folder_label = base_dir.name or "批量文档"
        stem = files[0].stem if len(files) == 1 else f"{folder_label}_批量"
        ext_map = {"txt": ".txt", "md": ".md", "docx": ".docx"}
        desired_out = base_dir / f"{stem}_OCR提取{ext_map[fmt]}"

        plain_blocks: List[str] = []
        md_blocks: List[str] = []
        for title, lines in sections:
            body = "\n".join(lines) if lines else "（未检测到文字）"
            plain_blocks.append(f"=== {title} ===\n{body}")
            md_blocks.append(f"## {title}\n\n{body}")

        plain_text = "\n\n".join(plain_blocks)
        md_text = "\n\n".join(md_blocks)

        with tempfile.TemporaryDirectory(prefix=".ocrextract_", dir=str(base_dir), ignore_cleanup_errors=True) as tmp_dir:
            tmp_out = Path(tmp_dir) / desired_out.name
            if fmt == "txt":
                tmp_out.write_text(plain_text, encoding="utf-8")
            elif fmt == "md":
                tmp_out.write_text(md_text, encoding="utf-8")
            else:
                doc = Document()
                for title, lines in sections:
                    doc.add_heading(_sanitize_xml_text(title), level=2)
                    if lines:
                        for ln in lines:
                            doc.add_paragraph(_sanitize_xml_text(ln))
                    else:
                        doc.add_paragraph("（未检测到文字）")
                doc.save(str(tmp_out))
            final_out = publish_output(tmp_out, desired_out)

        total_lines = sum(len(lines) for _, lines in sections)
        preview = (md_text if fmt == "md" else plain_text)[:15000]
        status = "partial" if failed else "success"
        msg = f"提取完成（{backend_name}）：共 {total_lines} 行，已保存至 {final_out.name}"
        if failed:
            msg += f"（另有 {len(failed)} 个文件失败）"

        bridge.update_terminal(f"[√] {msg}")
        return {
            "status": status,
            "msg": msg,
            "data": {
                "output_path": str(final_out),
                "preview_text": preview,
                "total_lines": total_lines,
            },
        }
    except Exception as exc:
        return {"status": "error", "msg": str(exc)}
