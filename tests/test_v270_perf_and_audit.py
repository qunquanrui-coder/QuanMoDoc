# -*- coding: utf-8 -*-
"""
v2.7.0 全项目 3-Agent 审计 Bug 修复与性能优化回归测试套件。
"""

import io
import os
import tempfile
import threading
import time
import unittest
import zipfile
from concurrent.futures.process import BrokenProcessPool
from pathlib import Path
from unittest.mock import MagicMock, patch

import fitz
import numpy as np
import openpyxl
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches
from PIL import Image, ImageDraw

import app_api
import bridge
import build_modern
import com_office
import core_blank_page
import core_compress
import core_diff
import core_img2pdf
import core_invoice
import core_ocr
import core_ocr_extract
import core_pdf_cleaner
import core_pdf_link_fix
import core_pdf_replace
import core_pdf_watermark
import core_pipeline
import core_tender_check
import core_unlock
import core_word_format
import core_word_split


def _make_noisy_rgb_image(width: int, height: int, seed: int = 42) -> Image.Image:
    rng = np.random.default_rng(seed)
    arr = rng.integers(30, 230, size=(height, width, 3), dtype=np.uint8)
    return Image.fromarray(arr, mode="RGB")


def _inject_orphaned_top_vmerge(tbl) -> None:
    """在表格第 0 行第 0 个单元格注入孤儿 <w:vMerge/>（无 restart），复现 python-docx row.cells IndexError。"""
    tr0 = tbl._tbl.findall(qn("w:tr"))[0]
    tc0 = tr0.findall(qn("w:tc"))[0]
    tcPr = tc0.find(qn("w:tcPr"))
    if tcPr is None:
        tcPr = OxmlElement("w:tcPr")
        tc0.insert(0, tcPr)
    tcPr.append(OxmlElement("w:vMerge"))


class V270PerfAndAuditRegressionTests(unittest.TestCase):
    def setUp(self) -> None:
        bridge.reset_cancel()

    def tearDown(self) -> None:
        bridge.reset_cancel()

    def test_compress_preserves_decode_array_docx_exif_png_cache_and_legacy_doc_upgrade(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)

            # 1) PDF /Decode [1 0] 反相灰度图在智能压缩和深度压缩下均不得反转为全黑
            inv_pdf = root / "decode_inv.pdf"
            doc = fitz.open()
            page = doc.new_page(width=400, height=400)
            # 创建全 255 像素灰度图，再挂 /Decode [1 0] -> 渲染结果应为黑色(0)；若设像素为 0 + /Decode [1 0] -> 渲染结果应为白色(255)
            # 我们放 0 像素灰度图 + /Decode [1 0]（页面背景纯白，图像区渲染也应为亮白 ~255；若 /Decode 被丢弃则会变黑 0！）
            img_arr = np.zeros((300, 300), dtype=np.uint8)
            buf = io.BytesIO()
            Image.fromarray(img_arr, mode="L").save(buf, format="PNG")
            page.insert_image(fitz.Rect(50, 50, 350, 350), stream=buf.getvalue())
            img_xref = page.get_images(full=True)[0][0]
            doc.xref_set_key(img_xref, "Decode", "[1 0]")
            doc.save(str(inv_pdf))
            doc.close()

            with fitz.open(str(inv_pdf)) as d_before:
                pix_b = d_before[0].get_pixmap(clip=fitz.Rect(100, 100, 300, 300), colorspace=fitz.csGRAY)
                mean_before = float(np.frombuffer(pix_b.samples, dtype=np.uint8).mean())
            self.assertGreater(mean_before, 240.0)

            deep_tmp = root / "tmp_deep"
            deep_tmp.mkdir()
            cands = core_compress._pymupdf_deep_compress_pdf_pass(
                inv_pdf, inv_pdf.stat().st_size, 100.0, deep_tmp, lambda b: f"{b}B"
            )
            # 含 /Decode [1 0] 的图像被跳过重编码，不应产出任何错误反相候选
            self.assertEqual(cands, [])

            # 同时验证智能压缩路径保留 /Decode [1 0] 不变黑
            r_smart = core_compress.run_compress(str(inv_pdf), 0.001, "MB", smart_mode=True)
            if r_smart["status"] == "success" and r_smart.get("data", {}).get("output_path"):
                with fitz.open(r_smart["data"]["output_path"]) as d_after:
                    pix_a = d_after[0].get_pixmap(clip=fitz.Rect(100, 100, 300, 300), colorspace=fitz.csGRAY)
                    mean_after = float(np.frombuffer(pix_a.samples, dtype=np.uint8).mean())
                self.assertGreater(mean_after, 240.0, f"/Decode [1 0] image inverted! mean={mean_after}")

            # 2) DOCX EXIF Orientation=6 (90° 旋转) 压缩后应校正为竖图且不倒转
            exif_jpg = root / "exif_rot.jpg"
            raw_im = _make_noisy_rgb_image(1200, 600, seed=7)
            exif = raw_im.getexif()
            exif[274] = 6  # Rotate 90 CW -> 视觉为 600x1200 竖图
            raw_im.save(exif_jpg, format="JPEG", quality=95, exif=exif.tobytes())

            src_docx = root / "exif_doc.docx"
            d = Document()
            d.add_paragraph("EXIF 照片测试")
            d.add_picture(str(exif_jpg), width=Inches(4))
            d.save(str(src_docx))

            res_docx = core_compress.run_compress(str(src_docx), 0.08, "MB", smart_mode=True)
            self.assertEqual(res_docx["status"], "success", res_docx)
            out_docx = Path(res_docx["data"]["output_path"])
            with zipfile.ZipFile(out_docx, "r") as zf:
                media = [n for n in zf.namelist() if n.startswith("word/media/")]
                self.assertEqual(len(media), 1)
                with Image.open(io.BytesIO(zf.read(media[0]))) as out_im:
                    ow, oh = out_im.size
                    self.assertLess(ow, oh, f"Expected portrait after EXIF transpose, got {ow}x{oh}")

            # 3) PNG 编码缓存键忽略 quality 且归一化 scale >= 0.995（二分多轮压力仅对唯一 scale/quantize 编码一次）
            png_file = root / "panel.png"
            _make_noisy_rgb_image(700, 700, seed=9).save(png_file, format="PNG")
            png_docx = root / "png_cache.docx"
            dp = Document()
            dp.add_picture(str(png_file), width=Inches(5))
            dp.save(str(png_docx))
            png_calls = []
            orig_enc = core_compress._encode_image_bytes

            def _counting_enc(*args, **kwargs):
                png_calls.append((kwargs.get("target_format"), kwargs.get("scale"), kwargs.get("quantize_png")))
                return orig_enc(*args, **kwargs)

            with patch.object(core_compress, "_encode_image_bytes", side_effect=_counting_enc):
                r_png = core_compress.run_compress(str(png_docx), 0.35, "MB", smart_mode=True)
            self.assertEqual(r_png["status"], "success", r_png)
            # 若没有 PNG quality=0 归一化缓存，6 轮二分+边界探测会重复编码同一 scale 多次
            unique_png_keys = {
                (fmt, 1000 if (sc or 1.0) >= 0.995 else int(round(sc * 1000)), bool(qp))
                for fmt, sc, qp in png_calls
                if fmt == "PNG"
            }
            self.assertEqual(len(png_calls), len(unique_png_keys), f"Redundant PNG re-encodes occurred: {png_calls}")

            # 4) 旧版 .doc 升级为 .docx 后若体积已 <= target_b，应正常发布 .docx 而不是返回原 .doc 跳过
            fake_doc = root / "legacy.doc"
            fake_doc.write_bytes(b"\xd0\xcf\x11\xe0" + b"0" * (2 * 1024 * 1024))  # 2MB 假 .doc

            fake_word = MagicMock()
            fake_wdoc = MagicMock()

            def _fake_save_as(dst_path, FileFormat=16):
                dd = Document()
                dd.add_paragraph("升级后的小体积 DOCX")
                dd.save(str(dst_path))

            fake_wdoc.SaveAs.side_effect = _fake_save_as
            fake_word.Documents.Open.return_value = fake_wdoc

            import win32com.client as _w32c
            with patch.object(_w32c, "DispatchEx", return_value=fake_word), \
                 patch.object(com_office, "open_word_document", wraps=com_office.open_word_document) as m_open:
                r_leg = core_compress.run_compress(str(fake_doc), 1.0, "MB", smart_mode=True)
            self.assertEqual(r_leg["status"], "success", r_leg)
            m_open.assert_called_once()
            leg_out = Path(r_leg["data"]["output_path"])
            self.assertEqual(leg_out.suffix.lower(), ".docx")
            self.assertTrue(leg_out.is_file())

    def test_ocr_lazy_ocrmypdf_shared_pool_and_extract_tiff_stream(self):
        # 1) PEP 562 延迟加载 ocrmypdf 且保持 mock.patch.object 兼容
        self.assertIsNotNone(core_ocr.ocrmypdf)
        with patch.object(core_ocr.ocrmypdf, "ocr", return_value=None) as m_ocr:
            core_ocr.ocrmypdf.ocr("a.pdf", "b.pdf")
            m_ocr.assert_called_once()

        # 2) _SharedOcrPool 跨多份 PDF 复用单一进程池；单份业务异常不毁池，BrokenProcessPool 才销毁
        fake_pool = MagicMock()
        with patch.object(core_ocr, "ProcessPoolExecutor", return_value=fake_pool) as m_ppe, \
             patch.object(core_ocr, "_compute_ocr_workers", return_value=2), \
             patch.object(core_ocr.bridge, "register_process"):
            sp = core_ocr._SharedOcrPool(detect_inverted=False)
            p1 = sp.ensure_started(4)
            p2 = sp.ensure_started(4)
            self.assertIs(p1, p2)
            self.assertEqual(m_ppe.call_count, 1)
            sp.close()
            fake_pool.shutdown.assert_called_once()

        # 3) _run_single_rapidocr 遇到 BrokenProcessPool 标记共享池损坏并回退单进程完成
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            pdf = root / "scan_mp.pdf"
            d = fitz.open()
            for i in range(4):
                p = d.new_page(width=300, height=300)
                p.insert_text((40, 60), f"Page {i + 1}", fontsize=14)
            d.save(str(pdf))
            d.close()

            broken_exec = MagicMock()
            broken_fut = MagicMock()
            broken_fut.result.side_effect = BrokenProcessPool("worker died")
            broken_exec.submit.return_value = broken_fut

            sp = core_ocr._SharedOcrPool(detect_inverted=False)
            sp.executor = broken_exec
            sp.workers = 2

            fake_engine = MagicMock(spec=core_ocr._RapidOCRAdapter)
            fake_engine.name = "RapidOCR-Fake"
            fake_engine.return_value = (
                [([[10, 10], [80, 10], [80, 30], [10, 30]], "测试识别文本", 0.99)],
                None,
            )

            with patch.object(core_ocr, "_compute_ocr_workers", return_value=2), \
                 patch.object(core_ocr, "as_completed", return_value=[broken_fut]), \
                 patch.object(core_ocr, "_get_rapidocr_engine", return_value=fake_engine):
                r_mp = core_ocr._run_single_rapidocr(
                    pdf,
                    enhance_mode="auto",
                    dpi=150,
                    skip_existing_text=False,
                    parallel=True,
                    shared_pool=sp,
                )

            self.assertEqual(r_mp["status"], "success", r_mp)
            self.assertTrue(sp.broken)
            out_pdf = Path(r_mp["data"] if isinstance(r_mp["data"], str) else r_mp["data"]["output_path"])
            self.assertTrue(out_pdf.is_file())
            with fitz.open(str(out_pdf)) as od:
                self.assertEqual(len(od), 4)
                self.assertIn("测试识别文本", od[0].get_text())

            # 4) core_ocr_extract 多页 TIFF 按帧流式加载 + 顺序不乱
            tiff_path = root / "multi.tif"
            frames = []
            for idx, col in enumerate(((255, 240, 240), (240, 255, 240), (240, 240, 255))):
                im = Image.new("RGB", (200, 120), col)
                draw = ImageDraw.Draw(im)
                draw.rectangle((20 + idx * 10, 20, 100, 80), fill=(10, 10, 10))
                frames.append(im)
            frames[0].save(tiff_path, format="TIFF", save_all=True, append_images=frames[1:])

            f0 = core_ocr_extract._load_image_frame_bgr_at(tiff_path, 0)
            f2 = core_ocr_extract._load_image_frame_bgr_at(tiff_path, 2)
            self.assertEqual(f0.shape[:2], (120, 200))
            self.assertNotEqual(int(f0[0, 0, 0]), int(f2[0, 0, 0]))  # 不同底色帧

            call_seq = []

            class _SeqEngine:
                name = "SeqFake"

                def __call__(self, bgr):
                    call_seq.append(len(call_seq) + 1)
                    return [([[10, 10], [80, 10], [80, 30], [10, 30]], f"帧{len(call_seq)}文本", 0.99)], None

            with patch.object(core_ocr, "_get_rapidocr_engine", return_value=_SeqEngine()):
                r_ext = core_ocr_extract.run_ocr_extract(str(tiff_path), output_format="txt")
            self.assertEqual(r_ext["status"], "success", r_ext)
            txt_out = Path(r_ext["data"]["output_path"]).read_text(encoding="utf-8")
            self.assertLess(txt_out.find("帧1文本"), txt_out.find("帧2文本"))
            self.assertLess(txt_out.find("帧2文本"), txt_out.find("帧3文本"))

    def test_pdf_replace_named_bookmarks_rotated_links_and_jpeg_direct_embed(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            src_pdf = root / "orig.pdf"
            doc = fitz.open()
            p1 = doc.new_page(width=595, height=842)
            p1.set_rotation(90)
            p1.insert_text((60, 60), "Rotated TOC Page")
            p2 = doc.new_page(width=595, height=842)
            p2.insert_text((60, 60), "Target Page 2")
            p3 = doc.new_page(width=595, height=842)
            p3.insert_text((60, 60), "Page 3")

            # 在 90° 旋转页添加指向第 2 页的链接（注意 new_page 后重新取 doc[0] 避免旧 Page 句柄失效）
            p1_cur = doc[0]
            p2_xref = doc[1].xref
            orig_vis_rect = fitz.Rect(80, 100, 260, 140)
            p1_cur.insert_link({
                "kind": fitz.LINK_GOTO,
                "from": (orig_vis_rect * p1_cur.derotation_matrix).normalize(),
                "page": 1,
                "to": fitz.Point(0, 72),
            })
            # 写入 /Names/Dests 命名目标并挂 LINK_NAMED 书签指向第 2 页
            names_xref = doc.get_new_xref()
            doc.update_object(names_xref, f"<< /Dests << /Names [ (Sec2) [{p2_xref} 0 R /XYZ 0 800 null] ] >> >>")
            doc.xref_set_key(doc.pdf_catalog(), "Names", f"{names_xref} 0 R")
            outlines_xref = doc.get_new_xref()
            item_xref = doc.get_new_xref()
            doc.update_object(
                item_xref,
                f"<< /Title (Chapter2) /Parent {outlines_xref} 0 R /A << /S /GoTo /D (Sec2) >> >>",
            )
            doc.update_object(
                outlines_xref,
                f"<< /Type /Outlines /First {item_xref} 0 R /Last {item_xref} 0 R /Count 1 >>",
            )
            doc.xref_set_key(doc.pdf_catalog(), "Outlines", f"{outlines_xref} 0 R")
            doc.save(str(src_pdf))
            doc.close()

            # 准备高质量 JPEG 换页图
            rep_jpg = root / "rep2.jpg"
            _make_noisy_rgb_image(1200, 1600, seed=11).save(rep_jpg, format="JPEG", quality=85)
            jpg_size = rep_jpg.stat().st_size

            res = core_pdf_replace.run_pdf_replace(str(src_pdf), "2", str(rep_jpg))
            self.assertEqual(res["status"], "success", res)
            out_pdf = Path(res["data"]["output_path"])

            # 1) JPEG 直嵌不膨胀（不得膨胀成 6x~35x PNG）
            self.assertLess(
                out_pdf.stat().st_size,
                jpg_size * 2.5 + 40_000,
                f"JPEG replace bloated! jpg={jpg_size}, pdf={out_pdf.stat().st_size}",
            )

            with fitz.open(str(out_pdf)) as od:
                # 2) 原 LINK_NAMED 书签已转为有效 LINK_GOTO 并指向第 2 页 (page=2 1-based in toc)
                toc = od.get_toc(simple=False)
                self.assertTrue(toc, "TOC lost after replace")
                self.assertEqual(toc[0][1], "Chapter2")
                self.assertEqual(toc[0][2], 2)
                self.assertEqual(toc[0][3].get("kind"), fitz.LINK_GOTO)

                # 3) 90° 旋转页链接还原后视觉坐标精确一致（无双重旋转错位）
                links = od[0].get_links()
                self.assertEqual(len(links), 1)
                restored_rect = fitz.Rect(links[0]["from"])
                for attr in ("x0", "y0", "x1", "y1"):
                    self.assertAlmostEqual(
                        getattr(restored_rect, attr),
                        getattr(orig_vis_rect, attr),
                        delta=2.0,
                        msg=f"Rotated link drifted: orig={orig_vis_rect}, got={restored_rect}",
                    )
                self.assertEqual(links[0]["page"], 1)

            # 4) 误命名为 .jpg 的 WebP 与透明 RGBA PNG 不得导致 MuPDF FzErrorFormat 崩溃或透明区变黑
            webp_as_jpg = root / "misnamed_webp.jpg"
            Image.new("RGB", (200, 200), (200, 220, 240)).save(webp_as_jpg, format="WEBP")
            r_webp = core_pdf_replace.run_pdf_replace(str(src_pdf), "2", str(webp_as_jpg))
            self.assertEqual(r_webp["status"], "success", r_webp)

            rgba_png_as_jpg = root / "misnamed_rgba.jpg"
            rgba_im = Image.new("RGBA", (200, 200), (0, 0, 0, 0))
            ImageDraw.Draw(rgba_im).rectangle((60, 60, 140, 140), fill=(20, 20, 20, 255))
            rgba_im.save(rgba_png_as_jpg, format="PNG")
            r_rgba = core_pdf_replace.run_pdf_replace(str(src_pdf), "2", str(rgba_png_as_jpg))
            self.assertEqual(r_rgba["status"], "success", r_rgba)
            with fitz.open(r_rgba["data"]["output_path"]) as od_rgba:
                pix_corner = od_rgba[1].get_pixmap(clip=fitz.Rect(5, 5, 30, 30), colorspace=fitz.csGRAY)
                self.assertGreater(
                    float(np.frombuffer(pix_corner.samples, dtype=np.uint8).mean()),
                    240.0,
                    "Transparent RGBA PNG misnamed as .jpg turned black instead of white!",
                )

    def test_pdf_cleaner_nonzero_mediabox_and_bordered_table_protection(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)

            # 1) 非零原点 MediaBox + CropBox 不再抛 ValueError
            nz_pdf = root / "nonzero_mb.pdf"
            doc = fitz.open()
            p = doc.new_page(width=595, height=842)
            p.insert_text((100, 200), "Nonzero Origin Content", fontsize=18)
            doc.xref_set_key(p.xref, "MediaBox", "[0 100 595 942]")
            doc.xref_set_key(p.xref, "CropBox", "[20 120 575 922]")
            doc.save(str(nz_pdf))
            doc.close()

            r_nz = core_pdf_cleaner.run_pdf_cleaner(str(nz_pdf))
            self.assertEqual(r_nz["status"], "success", r_nz)
            with fitz.open(r_nz["data"]["output_path"]) as od:
                self.assertIn("Nonzero Origin Content", od[0].get_text())

            # 2) 满幅带框标书表格（边框贴近边缘 + 底部页码）不被去黑边引擎涂白销毁
            tbl_pdf = root / "bordered_table.pdf"
            im = Image.new("RGB", (1190, 1684), (255, 255, 255))
            dr = ImageDraw.Draw(im)
            # 贴左边缘的粗边框大表格（宽度占 90%，高度占 75%）
            dr.rectangle((0, 180, 1080, 1450), outline=(0, 0, 0), width=6)
            for gy in range(300, 1450, 120):
                dr.line((0, gy, 1080, gy), fill=(0, 0, 0), width=3)
            dr.rectangle((120, 420, 420, 500), fill=(0, 0, 0))  # 模拟表格内文字块
            dr.rectangle((560, 1580, 630, 1610), fill=(0, 0, 0))  # 模拟底部页码
            img_b = io.BytesIO()
            im.save(img_b, format="PNG")
            doc = fitz.open()
            pg = doc.new_page(width=595, height=842)
            pg.insert_image(pg.rect, stream=img_b.getvalue())
            doc.save(str(tbl_pdf))
            doc.close()

            r_tbl = core_pdf_cleaner.run_pdf_cleaner(str(tbl_pdf))
            self.assertEqual(r_tbl["status"], "success", r_tbl)
            with fitz.open(r_tbl["data"]["output_path"]) as od:
                # 表格内黑色文字区（页面坐标 60..210, 210..250）必须完整保留，未被整框涂白
                pix = od[0].get_pixmap(clip=fitz.Rect(70, 215, 200, 245), colorspace=fitz.csGRAY)
                mean_ink = float(np.frombuffer(pix.samples, dtype=np.uint8).mean())
                self.assertLess(mean_ink, 60.0, f"Bordered table content was wiped white! mean={mean_ink}")

    def test_img2pdf_preserves_300dpi_rgba_bmp_and_threaded_order(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)

            # 1) 300 DPI PNG (2480x3508 -> 标准 A4 595x842pt，而非 1860x2631pt)
            p1 = root / "01_a4_300dpi.png"
            Image.new("RGB", (2480, 3508), (245, 245, 245)).save(p1, format="PNG", dpi=(300, 300))

            # 2) 标准 BITMAPV4HEADER 32-bit BGRA BMP（含真实 Alpha 通道，透明外框应合成白底而非黑底）
            import struct
            p2 = root / "02_rgba.bmp"
            bw, bh = 100, 100
            pixels = bytearray()
            for y in range(bh):
                for x in range(bw):
                    if 30 <= x < 70 and 30 <= y < 70:
                        pixels.extend((20, 20, 20, 255))  # 不透明黑方块 (BGRA)
                    else:
                        pixels.extend((0, 0, 0, 0))       # 全透明背景
            dib_hdr = struct.pack(
                "<IiiHHIIiiII4I52s",
                108, bw, -bh, 1, 32, 3, len(pixels), 2835, 2835, 0, 0,
                0x00FF0000, 0x0000FF00, 0x000000FF, 0xFF000000,
                b"\x00" * 52,
            )
            file_hdr = struct.pack("<2sIHHI", b"BM", 14 + len(dib_hdr) + len(pixels), 0, 0, 14 + len(dib_hdr))
            p2.write_bytes(file_hdr + dib_hdr + bytes(pixels))
            with Image.open(p2) as check_bmp:
                self.assertEqual(check_bmp.mode, "RGBA")

            # 3) 再补 3 张 PNG 触发 >=4 张并行转换路径并验证排序
            for idx, val in ((3, 210), (4, 150), (5, 90)):
                Image.new("RGB", (200, 200), (val, val, val)).save(root / f"0{idx}_gray.png", format="PNG", dpi=(150, 150))

            res = core_img2pdf.run_img2pdf(str(root), False, True)
            self.assertEqual(res["status"], "success", res)
            out_pdf = Path(res["data"]["output_path"])
            with fitz.open(str(out_pdf)) as doc:
                self.assertEqual(len(doc), 5)
                # 验证第 1 页 A4 物理尺寸（约 595x842pt）
                self.assertAlmostEqual(doc[0].rect.width, 595.2, delta=5.0)
                self.assertAlmostEqual(doc[0].rect.height, 841.9, delta=5.0)
                # 验证第 2 页 RGBA BMP 透明角渲染为白底（>240），而非黑底（0）
                corner_pix = doc[1].get_pixmap(clip=fitz.Rect(2, 2, 20, 20), colorspace=fitz.csGRAY)
                self.assertGreater(float(np.frombuffer(corner_pix.samples, dtype=np.uint8).mean()), 240.0)
                # 验证第 3~5 页灰度递增暗度严格按文件名自然顺序排列
                means = [
                    float(np.frombuffer(doc[k].get_pixmap(colorspace=fitz.csGRAY).samples, dtype=np.uint8).mean())
                    for k in (2, 3, 4)
                ]
                self.assertGreater(means[0], means[1] + 20)
                self.assertGreater(means[1], means[2] + 20)

    def test_invoice_exempt_zero_tax_fitz_fastpath_and_cancel_guard(self):
        # 1) 多明细免税发票不得凭空伪造税额
        exempt_text = (
            "电子发票（普通发票）\n"
            "发票号码：26312000000123456789\n"
            "开票日期：2026年06月18日\n"
            "项目名称 金额 税率 税额\n"
            "*咨询服务*方案评审 800.00 免税 ***\n"
            "*咨询服务*技术支持 200.00 免税 ***\n"
            "合 计 ¥1000.00 ***\n"
            "价税合计（大写）壹仟元整 （小写）¥1000.00\n"
        )
        _code, _num, _dt, rate_str, pre_str, tax_str, tot_str = core_invoice.get_info_strict_code(exempt_text)
        self.assertEqual(tot_str, "1000.00")
        self.assertEqual(rate_str, "免税")
        self.assertEqual(pre_str, "1000.00")
        self.assertEqual(tax_str, "0.00")

        # 2) 数字电子发票 PDF 走 fitz 快速通道（不触发 pdfplumber.open）
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            inv_pdf = root / "einvoice.pdf"
            d = fitz.open()
            p = d.new_page(width=595, height=400)
            p.insert_text((40, 60), "26312000000999888777", fontsize=12)
            p.insert_text((40, 90), "2026-06-18", fontsize=12)
            p.insert_text((40, 120), "1000.00  6%  60.00  1060.00", fontsize=12)
            d.save(str(inv_pdf))
            d.close()

            with patch.object(core_invoice.pdfplumber, "open", side_effect=AssertionError("Should use fitz fast-path")) as m_plumb:
                txt = core_invoice.extract_text_from_pdf(str(inv_pdf))
            self.assertIn("26312000000999888777", txt)
            m_plumb.assert_not_called()

            # 3) 末张发票完成后被取消，必须返回 cancelled 且不写出 errors.txt 或汇总表
            def _extract_then_cancel(_p, _cb=None):
                bridge.request_cancel()
                return ""

            with patch.object(core_invoice, "extract_text_from_pdf", side_effect=_extract_then_cancel):
                r_cancel = core_invoice.run_invoice(str(root), False)
            self.assertEqual(r_cancel["status"], "cancelled")
            self.assertFalse((root / "errors.txt").exists())

    def test_unlock_watermark_linkfix_and_pipeline_fixes(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)

            # 1) core_unlock: 仅设 owner 密码的权限受限 PDF 在 allow_empty=False 下不得无密放行
            locked_pdf = root / "owner_locked.pdf"
            d = fitz.open()
            d.new_page().insert_text((50, 50), "Restricted")
            d.save(
                str(locked_pdf),
                encryption=fitz.PDF_ENCRYPT_AES_256,
                owner_pw="secret_owner",
                user_pw="",
                permissions=fitz.PDF_PERM_ACCESSIBILITY,
            )
            d.close()

            r_deny = core_unlock.run_unlock(str(locked_pdf), "", False, True, 0, False)
            self.assertEqual(r_deny["status"], "error", f"Owner-locked PDF should fail with allow_empty=False: {r_deny}")

            r_ok = core_unlock.run_unlock(str(locked_pdf), "secret_owner", False, True, 0, False)
            self.assertEqual(r_ok["status"], "success", r_ok)

            # 2) core_pdf_watermark: 纯文本 PDF 启用 underlay=True 不得误报扫描件遮挡警告
            txt_pdf = root / "pure_text.pdf"
            d = fitz.open()
            d.new_page().insert_text((60, 80), "Pure Vector Text PDF", fontsize=14)
            d.save(str(txt_pdf))
            d.close()

            logs = []
            with patch.object(core_pdf_watermark.bridge, "update_terminal", side_effect=logs.append):
                rwm = core_pdf_watermark.run_pdf_watermark(
                    str(txt_pdf),
                    mode="text",
                    text="内部资料",
                    underlay=True,
                )
            self.assertEqual(rwm["status"], "success", rwm)
            self.assertFalse(any("扫描件" in m for m in logs), f"False scan warning on pure-text PDF: {logs}")

            # 3) core_pdf_link_fix: target_folder="" 时 ./附件/说明书.pdf 保留相对子目录而非被 Path.cwd() 扭曲
            link_pdf = root / "rel_sub.pdf"
            d = fitz.open()
            pg = d.new_page(width=400, height=400)
            pg.insert_link({"kind": fitz.LINK_LAUNCH, "from": fitz.Rect(20, 20, 120, 50), "file": "./附件/说明书.pdf"})
            d.save(str(link_pdf))
            d.close()

            rlf = core_pdf_link_fix.run_pdf_link_fix(str(link_pdf), target_folder="", pdf_use_gotor=True)
            self.assertEqual(rlf["status"], "success", rlf)
            with fitz.open(rlf["data"]["output_path"]) as od:
                ann = od[0].annot_xrefs()[0][0]
                self.assertEqual(od.xref_get_key(ann, "A/F/UF"), ("string", "附件/说明书.pdf"))

            # 4) core_pipeline: pdfmerge 长文件名直传 bookmark_titles 无拷贝且保书签；unlock 多文件合批单次调用
            long_stem = "超长招投标文件名称测试" * 12  # 132 chars
            p_long1 = root / f"{long_stem}_A.pdf"
            p_long2 = root / f"{long_stem}_B.pdf"
            for lp, label in ((p_long1, "DocA"), (p_long2, "DocB")):
                dd = fitz.open()
                dd.new_page().insert_text((50, 50), label)
                dd.save(str(lp))
                dd.close()

            r_pm = core_pipeline.run_pipeline([str(p_long1), str(p_long2)], ["pdfmerge"])
            self.assertEqual(r_pm["status"], "success", r_pm)
            with fitz.open(r_pm["data"]["output_path"]) as md:
                toc_titles = [t[1] for t in md.get_toc()]
                self.assertIn(p_long1.stem, toc_titles)
                self.assertIn(p_long2.stem, toc_titles)

            # 多文件 unlock 应合并为单次 run_unlock 调用
            unlock_calls = []

            def _fake_unlock(path_arg, pwd, allow_empty, keep_suffix, mode, auto_retry):
                unlock_calls.append(path_arg)
                up = Path(path_arg)
                for f in sorted(up.glob("*.pdf")):
                    (up / f"{f.stem}_unlocked.pdf").write_bytes(f.read_bytes())
                return {"status": "success", "msg": "ok", "data": {"output_path": str(up)}}

            with patch.object(core_unlock, "run_unlock", side_effect=_fake_unlock):
                r_pu = core_pipeline.run_pipeline([str(p_long1), str(p_long2)], ["unlock"])
            self.assertEqual(r_pu["status"], "success", r_pu)
            self.assertEqual(len(unlock_calls), 1, f"Expected 1 batched run_unlock call, got {len(unlock_calls)}")

    def test_word_format_style_cache_vmerge_table_and_even_hf(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            src = root / "complex_wfmt.docx"
            doc = Document()
            doc.settings.odd_and_even_pages_header_footer = True
            doc.add_heading("第一章 总则", level=1)
            doc.add_paragraph("正文段落内容")
            tbl = doc.add_table(rows=2, cols=2)
            tbl.cell(0, 0).text = "表头A"
            tbl.cell(0, 1).text = "表头B"
            tbl.cell(1, 0).text = "值1"
            tbl.cell(1, 1).text = "值2"
            _inject_orphaned_top_vmerge(tbl)

            # 第 2 节：奇数页眉保持 linked，偶数页眉断开继承且带旧内容
            sec2 = doc.add_section()
            sec2.header.is_linked_to_previous = True
            sec2.even_page_header.is_linked_to_previous = False
            sec2.even_page_header.paragraphs[0].text = "旧偶数页眉"
            doc.add_paragraph("第二节正文")
            doc.save(str(src))

            res = core_word_format.run_word_format(
                str(src),
                {
                    "preset": "tender",
                    "body": {"enabled": True, "cn_font": "宋体", "size_pt": 12},
                    "tables": {"enabled": True, "cn_font": "宋体", "size_pt": 10.5, "bold_header": True},
                    "header_footer": {
                        "enabled": True,
                        "header_text": "新统一标书页眉",
                        "header_align": "center",
                        "page_number_format": "x_of_y",
                        "skip_first_page": False,
                    },
                },
            )
            self.assertEqual(res["status"], "success", res)
            out_doc = Document(res["data"]["output_path"])
            self.assertIn("新统一标书页眉", out_doc.sections[1].even_page_header.paragraphs[0].text)
            self.assertEqual(res["data"]["table_para_count"], 4)

    def test_tender_check_formula_safety_pdf_wrap_sdt_vmerge_dpi_and_sanitize_containers(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)

            # 1) Excel 报告不得生成可执行 <f> 公式标签
            rep_xlsx = root / "formula_safe.xlsx"
            core_tender_check._export_tender_report_xlsx(
                rep_xlsx,
                issues=[{
                    "file": "=CMD|' /C calc'!A0.docx",
                    "severity": "高危",
                    "category": "黑名单/旧项目残留",
                    "location": "+SUM(1,2)",
                    "detail": "=HYPERLINK(\"http://evil\",\"click\")",
                    "suggestion": "@dangerous",
                }],
                file_summaries=[{"file": "=CMD|' /C calc'!A0.docx", "high": 1, "medium": 0, "low": 0}],
            )
            with zipfile.ZipFile(rep_xlsx, "r") as zf:
                for nm in zf.namelist():
                    if nm.startswith("xl/worksheets/sheet") and nm.endswith(".xml"):
                        xml_bytes = zf.read(nm)
                        self.assertNotIn(b"<f>", xml_bytes)
                        self.assertNotIn(b"<f ", xml_bytes)
            wb = openpyxl.load_workbook(rep_xlsx, data_only=False)
            try:
                self.assertEqual(wb["风险明细"]["B2"].data_type, "s")
                self.assertEqual(wb["风险明细"]["F2"].data_type, "s")
            finally:
                wb.close()

            # 2) PDF 跨行折行黑名单与必需词准确检出
            wrap_pdf = root / "wrap_tender.pdf"
            d = fitz.open()
            pg = d.new_page(width=595, height=842)
            pg.insert_text((50, 80), "OldCoPartA\nOldCoPartB", fontsize=12)
            pg.insert_text((50, 120), "ReqBid\nProject2026", fontsize=12)
            d.save(str(wrap_pdf))
            d.close()

            r_pdf = core_tender_check.run_tender_check(
                str(wrap_pdf),
                {
                    "blacklist_terms": ["OldCoPartAOldCoPartB"],
                    "required_terms": ["ReqBidProject2026"],
                    "check_placeholders": False,
                    "check_markup": False,
                    "check_metadata": False,
                    "check_low_res_images": False,
                    "check_blank_pages": False,
                    "export_report": False,
                },
            )
            self.assertEqual(r_pdf["status"], "success", r_pdf)
            cats = [it["category"] for it in r_pdf["data"]["issues"]]
            self.assertIn("黑名单/旧项目残留", cats)
            self.assertNotIn("必需信息缺失", cats)

            # 3) DOCX 块级 <w:sdt> 黑名单检出 + 孤儿 vMerge 不崩 + 细分隔条不误报 0 DPI
            sdt_docx = root / "sdt_vmerge.docx"
            doc = Document()
            sdt_xml = (
                f'<w:sdt {nsdecls("w")}><w:sdtContent>'
                f'<w:p><w:r><w:t>封面隐藏旧公司名称</w:t></w:r></w:p>'
                f'</w:sdtContent></w:sdt>'
            )
            doc.element.body.insert(0, parse_xml(sdt_xml))
            tbl = doc.add_table(rows=1, cols=2)
            tbl.cell(0, 0).text = "单元格1"
            _inject_orphaned_top_vmerge(tbl)
            # 细装饰分隔条 (6in x 0.08in, 10x10px) 不应误报低清图
            bar_img = root / "bar.png"
            Image.new("RGB", (10, 10), (30, 80, 160)).save(bar_img, format="PNG")
            doc.add_picture(str(bar_img), width=Inches(6.0), height=Inches(0.08))
            doc.save(str(sdt_docx))

            r_docx = core_tender_check.run_tender_check(
                str(sdt_docx),
                {
                    "blacklist_terms": ["旧公司名称"],
                    "check_placeholders": False,
                    "check_markup": False,
                    "check_metadata": False,
                    "check_low_res_images": True,
                    "check_blank_pages": False,
                    "export_report": False,
                },
            )
            self.assertEqual(r_docx["status"], "success", r_docx)
            cats_d = [it["category"] for it in r_docx["data"]["issues"]]
            self.assertIn("黑名单/旧项目残留", cats_d)
            self.assertNotIn("低清模糊图片", cats_d)

            # 4) _accept_revisions_in_element 绝不清空 w:txbxContent / w:hdr / w:body 唯一 <w:p>
            for container_tag in ("w:txbxContent", "w:hdr", "w:body"):
                el = parse_xml(
                    f'<{container_tag} {nsdecls("w")}>'
                    f'<w:p><w:pPr><w:rPr><w:del w:id="1" w:author="A"/></w:rPr></w:pPr></w:p>'
                    f'</{container_tag}>'
                )
                core_tender_check._accept_revisions_in_element(el)
                self.assertEqual(
                    len(el.findall(qn("w:p"))),
                    1,
                    f"{container_tag} must retain at least 1 <w:p>",
                )

    def test_diff_ins_sdt_vmerge_table_insert_autojunk_and_formula_safety(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            a_docx = root / "a.docx"
            b_docx = root / "b.docx"

            da = Document()
            ta = da.add_table(rows=10, cols=2)
            for i in range(10):
                ta.cell(i, 0).text = f"条款{i + 1}"
                ta.cell(i, 1).text = "无偏离"
            _inject_orphaned_top_vmerge(ta)
            da.save(str(a_docx))

            db = Document()
            # 插入 1 行在表格最前面（原本会触发 10 行连环 replace，现在只能产生 1 处 insert）
            tb = db.add_table(rows=11, cols=2)
            tb.cell(0, 0).text = "新增首行条款"
            tb.cell(0, 1).text = "完全响应"
            for i in range(10):
                tb.cell(i + 1, 0).text = f"条款{i + 1}"
                tb.cell(i + 1, 1).text = "无偏离"
            # 追加 <w:ins> 修订插入 + <w:sdt> 控件文本 + 公式开头文本
            p_ins = db.add_paragraph()
            p_ins._element.append(
                parse_xml(f'<w:ins {nsdecls("w")} w:id="1" w:author="U"><w:r><w:t>=CMD_REV_INSERTED</w:t></w:r></w:ins>')
            )
            db.element.body.append(
                parse_xml(
                    f'<w:sdt {nsdecls("w")}><w:sdtContent><w:p><w:r><w:t>SDT_NEW_VALUE</w:t></w:r></w:p></w:sdtContent></w:sdt>'
                )
            )
            db.save(str(b_docx))

            res = core_diff.run_diff(str(a_docx), str(b_docx), True)
            self.assertEqual(res["status"], "success", res)
            rep_path = Path(res["data"]["output_path"])
            with zipfile.ZipFile(rep_path, "r") as zf:
                sheet_xml = zf.read("xl/worksheets/sheet1.xml")
                self.assertNotIn(b"<f>", sheet_xml)
                self.assertNotIn(b"<f ", sheet_xml)

            wb = openpyxl.load_workbook(rep_path)
            try:
                rows = list(wb.active.values)[1:]
            finally:
                wb.close()
            tags = [r[0] for r in rows]
            all_new_text = "\n".join(str(r[4] or "") for r in rows)
            self.assertNotIn("replace", tags, f"Inserting 1 table row caused cascading replaces: {rows}")
            self.assertIn("新增首行条款", all_new_text)
            self.assertIn("=CMD_REV_INSERTED", all_new_text)
            self.assertIn("SDT_NEW_VALUE", all_new_text)

            # autojunk=False 验证：250 行高频重复「无偏离」+ 中间 1 处改动不塌陷
            lines_a = [("", "无偏离")] * 250
            lines_b = [("", "无偏离")] * 120 + [("", "正偏离")] + [("", "无偏离")] * 129
            changes = core_diff._diff_text(lines_a, lines_b)
            self.assertEqual(len(changes), 1)
            self.assertEqual(changes[0]["类型"], "replace")
            self.assertEqual(changes[0]["修改后"], "正偏离")

    def test_word_split_deep_style_chain_demoted_outline_and_blank_batch_com_reuse(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            doc_path = root / "deep_outline.docx"
            doc = Document()

            # 构建 5 级样式继承链：Heading 1 -> L2 -> L3 -> L4 -> L5
            prev_style = doc.styles["Heading 1"]
            for idx in range(2, 6):
                st = doc.styles.add_style(f"CustomChain{idx}", WD_STYLE_TYPE.PARAGRAPH)
                st.base_style = prev_style
                prev_style = st

            doc.add_paragraph("五级继承标题", style="CustomChain5")
            # 被段落级 w:outlineLvl=9 显式降级为正文的 Heading 1 不应计入标题
            p_demoted = doc.add_paragraph("已降级为正文", style="Heading 1")
            pPr = p_demoted._element.get_or_add_pPr()
            ol = OxmlElement("w:outlineLvl")
            ol.set(qn("w:val"), "9")
            pPr.append(ol)
            doc.save(str(doc_path))

            counts = core_word_split._engine.scan_outline(doc_path)
            self.assertEqual(counts, {1: 1}, f"Expected only the 5-level inherited heading, got {counts}")

            # core_blank_page 批量 Word 复用单个 COM 实例并通过 com_office.open_word_document 打开
            f1 = root / "w1.docx"
            f2 = root / "w2.docx"
            Document().save(str(f1))
            Document().save(str(f2))

            fake_word = MagicMock()
            fake_doc = MagicMock()
            fake_doc.ComputeStatistics.return_value = 1
            fake_range = MagicMock(Start=0, End=5, Text="Non-blank content")
            fake_doc.Range.return_value = fake_range
            fake_doc.GoTo.return_value = MagicMock(Start=0)
            fake_doc.Content.End = 5
            fake_word.Documents.Open.return_value = fake_doc

            with patch.object(core_blank_page.win32com.client, "DispatchEx", return_value=fake_word) as m_disp, \
                 patch.object(com_office, "open_word_document", wraps=com_office.open_word_document) as m_open:
                r_rb = core_blank_page.run_rm_blank(str(root))

            self.assertEqual(r_rb["status"], "success", r_rb)
            self.assertEqual(m_disp.call_count, 1, f"Batch Word blank-page check should reuse 1 COM instance, got {m_disp.call_count}")
            self.assertEqual(m_open.call_count, 3)  # deep_outline.docx + w1.docx + w2.docx
            for call in fake_word.Documents.Open.call_args_list:
                self.assertEqual(call.kwargs.get("PasswordDocument"), "__QUANMO_NO_PWD__")

    def test_app_api_com_lock_rejects_duplicate_immediately_and_v270_contracts(self):
        # 模拟一个 COM 长任务正持有锁，另一个 COM 长任务必须立刻被拒（<0.5s），不得在 _com_lock 上阻塞排队
        started = threading.Event()
        release = threading.Event()

        def _slow_com():
            started.set()
            release.wait(timeout=5.0)
            return {"status": "success", "msg": "done"}

        def _second_com():
            return {"status": "success", "msg": "should not run"}

        with patch.object(app_api, "pythoncom"), \
             patch.object(app_api.bridge, "_exposed_functions", {"run_word2pdf": _slow_com, "run_rm_blank": _second_com}):
            api = app_api.AppApi()
            t1 = threading.Thread(target=api.invoke, args=("run_word2pdf",))
            t1.start()
            self.assertTrue(started.wait(timeout=2.0))
            try:
                t0 = time.perf_counter()
                r2 = api.invoke("run_rm_blank")
                elapsed = time.perf_counter() - t0
            finally:
                release.set()
                t1.join(timeout=3.0)

        self.assertEqual(r2["status"], "error")
        self.assertIn("已有任务正在运行", r2["msg"])
        self.assertLess(elapsed, 0.5, f"Duplicate COM task blocked for {elapsed:.2f}s instead of immediate reject")

        # 版本号与前端契约校验
        self.assertEqual(app_api.APP_VERSION, "2.7.0")
        self.assertEqual(build_modern.APP_VERSION, "2.7.0")
        repo = Path(__file__).resolve().parent.parent
        html = (repo / "web" / "index.html").read_text(encoding="utf-8")
        js = (repo / "web" / "script.js").read_text(encoding="utf-8")
        self.assertIn("v2.7.0", html)
        self.assertNotIn("v2.6.2", html)
        self.assertIn("inflightQueueMeta", js)
        self.assertIn("Word 目录拆解仅支持 .doc / .docx", js)


if __name__ == "__main__":
    unittest.main()
