# -*- coding: utf-8 -*-
"""
v2.8.0 招投标实战全链路工具套件回归测试：
1. 标书金额大小写自动核验 & 关键参数跨章节一致性体检 (core_tender_check)
2. 多文档 OOXML 样式保真批量换皮替换 (core_word_replace)
3. 评标索引自动定位 & Word/Excel 页码核验校准 (core_tender_index)
4. 扫描件保红章去灰底漂白 (core_pdf_cleaner) & 证照 A4 拼版 (core_img2pdf)
5. PDF 骑缝章切片与指定页码范围加印 (core_pdf_watermark)
6. PDF 目录书签批量编辑 / 页码平移 / 自动识别 / Excel 导出 (core_pdf_bookmark)
7. App API / PyInstaller 打包 / 前端 25 工具契约检查
"""

from __future__ import annotations

from decimal import Decimal
import io
import os
from pathlib import Path
import tempfile
import unittest
import zipfile

import cv2
import fitz
import numpy as np
import openpyxl
from PIL import Image
from docx import Document as DocxDocument
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent


def _make_red_seal_rgba_png(path: Path, size: int = 240) -> Path:
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    arr = np.array(img)
    cy, cx = size // 2, size // 2
    yy, xx = np.ogrid[:size, :size]
    dist = np.sqrt((xx - cx) ** 2 + (yy - cy) ** 2)
    ring = (dist >= size * 0.32) & (dist <= size * 0.46)
    center = dist <= size * 0.16
    mask = ring | center
    arr[mask] = [220, 28, 32, 255]
    Image.fromarray(arr, mode="RGBA").save(str(path), format="PNG")
    return path


def _make_white_bg_red_seal_jpg(path: Path, size: int = 220) -> Path:
    arr = np.full((size, size, 3), 255, dtype=np.uint8)
    cy, cx = size // 2, size // 2
    yy, xx = np.ogrid[:size, :size]
    dist = np.sqrt((xx - cx) ** 2 + (yy - cy) ** 2)
    mask = (dist >= size * 0.30) & (dist <= size * 0.45)
    arr[mask] = [220, 25, 30]
    Image.fromarray(arr, mode="RGB").save(str(path), format="JPEG", quality=95)
    return path


def _make_cjk_pdf(path: Path, pages_spec: list[tuple[str, float, str]]) -> Path:
    """
    创建支持中文文本检索的测试 PDF。
    pages_spec: [(text_line, fontsize, sub_text), ...]
    """
    doc = fitz.open()
    try:
        for title_line, fsize, body_text in pages_spec:
            page = doc.new_page(width=595, height=842)
            if title_line:
                page.insert_text(
                    fitz.Point(60, 80),
                    title_line,
                    fontsize=fsize,
                    fontname="china-ss",
                )
            if body_text:
                y = 140
                for line in body_text.split("\n"):
                    page.insert_text(
                        fitz.Point(60, y),
                        line,
                        fontsize=11,
                        fontname="china-ss",
                    )
                    y += 20
        doc.save(str(path))
    finally:
        doc.close()
    return path


class TestTenderAmountAndParams(unittest.TestCase):
    def test_parse_chinese_rmb_edge_cases(self):
        import core_tender_check as tc

        self.assertEqual(tc._parse_chinese_rmb("壹佰贰拾叁万肆仟伍佰元整"), Decimal("1234500.00"))
        self.assertEqual(tc._parse_chinese_rmb("拾万元整"), Decimal("100000.00"))
        self.assertEqual(tc._parse_chinese_rmb("壹亿零伍佰万零叁拾元伍角陆分"), Decimal("105000030.56"))
        self.assertEqual(tc._parse_chinese_rmb("人民币捌拾玖元零肆分"), Decimal("89.04"))
        self.assertEqual(tc._parse_chinese_rmb("零元整"), Decimal("0.00"))
        self.assertEqual(tc._parse_chinese_rmb("伍角整"), Decimal("0.50"))
        self.assertIsNone(tc._parse_chinese_rmb("无金额文本"))
        self.assertIsNone(tc._parse_chinese_rmb("壹贰叁"))

    def test_amount_mismatch_and_param_conflict_in_docx(self):
        import core_tender_check as tc

        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / "bid.docx"
            doc = DocxDocument()
            doc.add_paragraph("一、投标函：本项目投标总价为人民币壹佰贰拾叁万肆仟伍佰元整（小写：¥1,234,000.00元）。")
            doc.add_paragraph("承诺工期：90日历天，免费质保期：1年，投标有效期：90天。")
            doc.add_paragraph("二、商务偏离表：我方承诺施工工期：60日历天，免费质保期：12个月。")
            doc.add_paragraph("公式注入测试 =SUM(A1:A2) 投标总报价：123.45万元，大写：壹佰贰拾叁万肆仟伍佰元整。")
            doc.save(str(p))

            res = tc.run_tender_check(
                str(p),
                {
                    "check_amount_consistency": True,
                    "check_param_consistency": True,
                    "check_placeholders": False,
                    "check_markup": False,
                    "check_metadata": False,
                    "check_low_res_images": False,
                    "check_blank_pages": False,
                    "export_report": True,
                },
            )
            self.assertEqual(res["status"], "success")
            data = res["data"]
            issues = data["issues"]

            amt_issues = [i for i in issues if i["category"] == "大小写金额不一致"]
            self.assertEqual(len(amt_issues), 1)
            self.assertEqual(amt_issues[0]["severity"], "高危")

            # 123.45 万元 与 壹佰贰拾叁万肆仟伍佰元整 必须判为一致
            matched_pairs = [ap for ap in data["amount_pairs"] if ap["status"] == "一致"]
            self.assertGreaterEqual(len(matched_pairs), 1)

            # 工期 90日历天 vs 60日历天 应报高危；质保期 1年 vs 12个月 归一化等价不应误报
            param_issues = [i for i in issues if i["category"] == "关键参数前后不一致"]
            self.assertTrue(any("工期/交货期" in i["detail"] for i in param_issues))
            self.assertFalse(any("质保期/维保期" in i["detail"] for i in param_issues))

            # 校验导出 Excel 含「关键参数核对」工作表且无未转义公式
            xl_path = Path(data["output_path"])
            self.assertTrue(xl_path.is_file())
            wb = openpyxl.load_workbook(str(xl_path), data_only=False)
            try:
                self.assertIn("关键参数核对", wb.sheetnames)
                ws = wb["关键参数核对"]
                self.assertGreaterEqual(ws.max_row, 3)
            finally:
                wb.close()
            with zipfile.ZipFile(str(xl_path), "r") as zf:
                for nm in zf.namelist():
                    if nm.startswith("xl/worksheets/") and nm.endswith(".xml"):
                        self.assertNotIn(b"<f", zf.read(nm))


class TestWordBatchReplace(unittest.TestCase):
    def test_cross_run_style_chain_and_all_ooxml_containers(self):
        import core_word_replace as wr

        with tempfile.TemporaryDirectory() as td:
            src = Path(td) / "old_tender.docx"
            doc = DocxDocument()

            # 1) 跨 run 拆分词（"旧甲方" 被拆到 3 个 run，首 run 红色粗体 14pt）
            p1 = doc.add_paragraph()
            r1 = p1.add_run("致：旧")
            r1.bold = True
            r1.font.size = Pt(14)
            r1.font.color.rgb = RGBColor(0xCC, 0x00, 0x00)
            r2 = p1.add_run("甲方")
            r2.italic = True
            r3 = p1.add_run("（招标编号：OLD-2025）")
            # 模拟书签节点，确保替换不会销毁书签
            bm_s = parse_xml(f'<w:bookmarkStart {nsdecls("w")} w:id="1" w:name="BM_KEEP"/>')
            bm_e = parse_xml(f'<w:bookmarkEnd {nsdecls("w")} w:id="1"/>')
            p1._p.append(bm_s)
            p1._p.append(bm_e)

            # 2) 链式替换测试：A->B 与 B->C 同时执行，不能把原 A 错变成 C
            doc.add_paragraph("链式测试：ALPHA_OLD 与 BETA_OLD 并存，且 旧甲方集团 最长优先。")

            # 3) 表格 + 纵向合并单元格
            tbl = doc.add_table(rows=2, cols=2)
            tbl.cell(0, 0).text = "项目编号"
            tbl.cell(0, 1).text = "OLD-2025"
            tbl.cell(1, 0).text = "招标人"
            tbl.cell(1, 1).text = "旧甲方"

            # 4) 页眉
            hdr = doc.sections[0].header
            hdr.paragraphs[0].text = "页眉-旧甲方-OLD-2025"

            # 5) 含 mc:Choice 与 mc:Fallback 的文本框
            tb_p = doc.add_paragraph()
            tb_xml = parse_xml(
                f'<w:r {nsdecls("w")} '
                f'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
                f'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
                f'xmlns:v="urn:schemas-microsoft-com:vml">'
                f'  <mc:AlternateContent>'
                f'    <mc:Choice Requires="wps">'
                f'      <wps:txbx><w:txbxContent><w:p><w:r><w:t>文本框旧甲方</w:t></w:r></w:p></w:txbxContent></wps:txbx>'
                f'    </mc:Choice>'
                f'    <mc:Fallback>'
                f'      <v:textbox><w:txbxContent><w:p><w:r><w:t>文本框旧甲方</w:t></w:r></w:p></w:txbxContent></v:textbox>'
                f'    </mc:Fallback>'
                f'  </mc:AlternateContent>'
                f'</w:r>'
            )
            tb_p._p.append(tb_xml)
            doc.save(str(src))

            # 注入符合 OPC 规范的 footnotes.xml（含关系与内容类型）验证 ZIP 级脚注替换
            tmp_zip = Path(td) / "with_fn.docx"
            fn_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                '<w:footnote w:id="1"><w:p><w:r><w:t>脚注旧甲方</w:t></w:r></w:p></w:footnote>'
                '</w:footnotes>'
            ).encode("utf-8")
            with zipfile.ZipFile(str(src), "r") as zin, zipfile.ZipFile(str(tmp_zip), "w") as zout:
                for it in zin.infolist():
                    raw = zin.read(it.filename)
                    if it.filename == "word/_rels/document.xml.rels":
                        raw_s = raw.decode("utf-8")
                        rel_tag = (
                            '<Relationship Id="rId999" '
                            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" '
                            'Target="footnotes.xml"/>'
                        )
                        raw = raw_s.replace("</Relationships>", rel_tag + "</Relationships>").encode("utf-8")
                    elif it.filename == "[Content_Types].xml":
                        raw_s = raw.decode("utf-8")
                        ov_tag = (
                            '<Override PartName="/word/footnotes.xml" '
                            'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>'
                        )
                        raw = raw_s.replace("</Types>", ov_tag + "</Types>").encode("utf-8")
                    zout.writestr(it, raw)
                zout.writestr("word/footnotes.xml", fn_xml)
            src.unlink()
            tmp_zip.rename(src)

            rules = [
                {"find": "旧甲方", "replace": "新业主"},
                {"find": "旧甲方集团", "replace": "星辰控股集团"},
                {"find": "OLD-2025", "replace": "NEW-2026"},
                {"find": "ALPHA_OLD", "replace": "BETA_OLD"},
                {"find": "BETA_OLD", "replace": "GAMMA_NEW"},
            ]

            # A) 只读预演不得改动磁盘文件或生成输出
            before_bytes = src.read_bytes()
            pre = wr.preview_word_replace(str(src), rules)
            self.assertEqual(pre["status"], "success")
            self.assertTrue(pre["data"]["dry_run"])
            self.assertGreaterEqual(pre["data"]["total_hits"], 8)
            self.assertEqual(src.read_bytes(), before_bytes)
            self.assertEqual(list(Path(td).glob("*_已替换*")), [])

            # B) 正式执行，生成不覆盖原文件的新文档 + 报告
            res = wr.run_word_replace(str(src), rules, {"export_report": True})
            self.assertEqual(res["status"], "success")
            self.assertEqual(src.read_bytes(), before_bytes)
            out_docx = Path(res["data"]["output_path"])
            self.assertTrue(out_docx.is_file())
            self.assertNotEqual(out_docx.resolve(), src.resolve())

            d_out = DocxDocument(str(out_docx))
            # 验证跨 run 替换后正文正确且首 run 样式与书签完整保留
            self.assertEqual(d_out.paragraphs[0].text, "致：新业主（招标编号：NEW-2026）")
            self.assertTrue(d_out.paragraphs[0].runs[0].bold)
            self.assertEqual(d_out.paragraphs[0].runs[0].font.color.rgb, RGBColor(0xCC, 0x00, 0x00))
            self.assertTrue(any(el.get(qn("w:name")) == "BM_KEEP" for el in d_out.paragraphs[0]._p.iter(qn("w:bookmarkStart"))))

            # 验证无链式串改 + 最长优先
            self.assertEqual(d_out.paragraphs[1].text, "链式测试：BETA_OLD 与 GAMMA_NEW 并存，且 星辰控股集团 最长优先。")
            # 验证表格与页眉
            self.assertEqual(d_out.tables[0].cell(0, 1).text, "NEW-2026")
            self.assertEqual(d_out.tables[0].cell(1, 1).text, "新业主")
            self.assertEqual(d_out.sections[0].header.paragraphs[0].text, "页眉-新业主-NEW-2026")

            # 验证 mc:Choice 与 mc:Fallback 均已替换为新词，脚注亦替换
            with zipfile.ZipFile(str(out_docx), "r") as zf:
                doc_xml = zf.read("word/document.xml").decode("utf-8")
                self.assertEqual(doc_xml.count("文本框新业主"), 2)
                self.assertNotIn("文本框旧甲方", doc_xml)
                fn_out = zf.read("word/footnotes.xml").decode("utf-8")
                self.assertIn("脚注新业主", fn_out)

            # 验证报告导出存在
            rep_path = Path(res["data"]["report_path"])
            self.assertTrue(rep_path.is_file())


class TestTenderIndexLocateAndVerify(unittest.TestCase):
    def test_locate_and_verify_autofix_docx_and_xlsx(self):
        import core_tender_index as ti

        with tempfile.TemporaryDirectory() as td:
            pdf_p = _make_cjk_pdf(
                Path(td) / "final_bid.pdf",
                [
                    ("投标文件封面", 20, "某某采购项目投标文件"),
                    ("目录", 16, "第一章 资格证明材料 ............ 1"),
                    ("第一章 资格证明材料", 16, "附：企业法人营业执照副本扫描件"),
                    ("第二章 质量管理体系", 16, "ISO9001 质量管理体系认证证书\n有效期至 2028 年"),
                    ("第三章 类似项目业绩", 16, "合同名称：智慧政务一期\n中标金额：500万元"),
                ],
            )
            # 写入书签测试书签优先命中
            with fitz.open(str(pdf_p)) as d:
                d.set_toc([[1, "第一章 资格证明材料", 3], [1, "第二章 质量管理体系", 4], [1, "第三章 类似项目业绩", 5]])
                d.saveIncr()

            # 1) 模式一：自动定位（含 OR / AND / 页码偏移）
            kw_text = (
                "营业执照 :: 营业执照|三证合一\n"
                "质量体系 :: ISO9001+质量管理体系\n"
                "类似业绩 :: 智慧政务一期\n"
                "不存在项 :: 绝无此证书XYZ"
            )
            res_loc = ti.run_tender_index_locate(str(pdf_p), kw_text, page_offset=2, export_excel=True)
            self.assertEqual(res_loc["status"], "success")
            d_loc = res_loc["data"]
            self.assertEqual(d_loc["found_count"], 3)
            self.assertEqual(d_loc["missing_count"], 1)
            by_lbl = {r["label"]: r for r in d_loc["rows"]}
            self.assertEqual(by_lbl["营业执照"]["first_phys_page"], 3)
            self.assertEqual(by_lbl["营业执照"]["display_page"], "1")  # 3 - 2 = 1
            self.assertEqual(by_lbl["质量体系"]["first_phys_page"], 4)
            self.assertEqual(by_lbl["类似业绩"]["first_phys_page"], 5)
            self.assertTrue(Path(d_loc["output_path"]).is_file())

            # 2) 模式二：Word 评审索引表核验并自动回填校准
            tbl_docx = Path(td) / "score_index.docx"
            wd = DocxDocument()
            t = wd.add_table(rows=5, cols=3)
            headers = ["序号", "评审项目及证明材料", "对应页码"]
            for ci, h in enumerate(headers):
                t.cell(0, ci).text = h
            rows_data = [
                ("1", "提供有效的《营业执照》扫描件", "详见第 3 页"),     # 准确
                ("2", "具有 ISO9001 质量管理体系认证", "详见第 9 页"),   # 错位 -> 应改 4
                ("3", "提供《智慧政务一期》业绩合同", "详见第___页"),    # 待回填 -> 应改 5
                ("4", "提供绝无此证书XYZ", "详见第 10 页"),             # 未检出
            ]
            for ri, (c0, c1, c2) in enumerate(rows_data, 1):
                t.cell(ri, 0).text = c0
                t.cell(ri, 1).text = c1
                p = t.cell(ri, 2).paragraphs[0]
                run = p.add_run(c2)
                run.bold = True
            wd.save(str(tbl_docx))
            orig_docx_bytes = tbl_docx.read_bytes()

            res_ver = ti.run_tender_index_verify(str(pdf_p), str(tbl_docx), page_offset=0, auto_fix=True, export_excel=True)
            self.assertEqual(res_ver["status"], "success")
            dv = res_ver["data"]
            self.assertEqual(dv["ok_count"], 1)
            self.assertEqual(dv["mismatch_count"], 1)
            self.assertEqual(dv["fill_count"], 1)
            self.assertEqual(dv["missing_count"], 1)
            self.assertEqual(dv["fixed_count"], 2)
            # 原文件零污染
            self.assertEqual(tbl_docx.read_bytes(), orig_docx_bytes)

            fixed_docx = Path(dv["calibrated_path"])
            self.assertTrue(fixed_docx.is_file())
            fd = DocxDocument(str(fixed_docx))
            ft = fd.tables[0]
            self.assertEqual(ft.cell(1, 2).text.strip(), "详见第 3 页")
            self.assertEqual(ft.cell(2, 2).text.strip(), "详见第 4 页")
            self.assertEqual(ft.cell(3, 2).text.strip(), "详见第 5 页")
            self.assertTrue(ft.cell(2, 2).paragraphs[0].runs[0].bold)

            # 3) 模式二 Excel 索引表核验并自动回填校准
            tbl_xlsx = Path(td) / "score_index.xlsx"
            wb_in = openpyxl.Workbook()
            ws_in = wb_in.active
            ws_in.append(["序号", "评审项", "所在页码"])
            ws_in.append([1, "提供《营业执照》", "第 3 页"])
            ws_in.append([2, "提供 ISO9001 质量管理体系", "第 8 页"])
            wb_in.save(str(tbl_xlsx))
            wb_in.close()

            res_xl = ti.run_tender_index_verify(str(pdf_p), str(tbl_xlsx), page_offset=0, auto_fix=True, export_excel=False)
            self.assertEqual(res_xl["status"], "success")
            self.assertEqual(res_xl["data"]["fixed_count"], 1)
            fixed_xl = Path(res_xl["data"]["calibrated_path"])
            self.assertTrue(fixed_xl.is_file())
            wb_out = openpyxl.load_workbook(str(fixed_xl))
            try:
                self.assertEqual(str(wb_out.active.cell(3, 3).value).strip(), "第 4 页")
            finally:
                wb_out.close()


class TestRedSealWhitenAndA4Imposition(unittest.TestCase):
    def test_whiten_scan_preserves_red_seal_and_pdf_bookmarks(self):
        import core_pdf_cleaner as cleaner

        # 构造带灰底阴影(约180) + 黑色正文 + 鲜红公章的扫描图
        h, w = 400, 320
        bgr = np.full((h, w, 3), 182, dtype=np.uint8)
        # 渐变阴影模拟手机拍摄角落发暗
        grad = np.linspace(-25, 10, w, dtype=np.float32)
        bgr = np.clip(bgr.astype(np.float32) + grad[None, :, None], 0, 255).astype(np.uint8)
        # 黑色正文横线
        bgr[80:92, 40:260] = (30, 30, 30)
        # 鲜红公章圆环 (BGR: B=25, G=25, R=215)
        yy, xx = np.ogrid[:h, :w]
        seal_mask = ((xx - 210) ** 2 + (yy - 270) ** 2 <= 42 ** 2) & ((xx - 210) ** 2 + (yy - 270) ** 2 >= 26 ** 2)
        bgr[seal_mask] = (25, 25, 215)

        out = cleaner.whiten_scan_bgr_preserve_red_seal(bgr, strength="standard")
        self.assertEqual(out.shape, bgr.shape)

        # 1) 灰底被漂白至纯白附近 (>= 245)
        bg_mean = float(out[20:50, 20:80].mean())
        self.assertGreaterEqual(bg_mean, 245.0)
        # 2) 红章像素保持高红色通道与强红绿差 (R - max(G,B) >= 90)
        seal_px = out[seal_mask].astype(np.float32)
        red_dominance = float(np.mean(seal_px[:, 2] - np.maximum(seal_px[:, 1], seal_px[:, 0])))
        self.assertGreaterEqual(red_dominance, 90.0)
        # 3) 黑色文字依然清晰深黑 (<= 85)
        text_mean = float(out[83:89, 60:240].mean())
        self.assertLessEqual(text_mean, 85.0)

        # 端到端 PDF 漂白并保留书签
        with tempfile.TemporaryDirectory() as td:
            pdf_p = Path(td) / "gray_scan.pdf"
            img_buf = io.BytesIO()
            Image.fromarray(cv2.cvtColor(bgr, cv2.COLOR_BGR2RGB)).save(img_buf, format="PNG")
            doc = fitz.open()
            page = doc.new_page(width=595, height=842)
            page.insert_image(page.rect, stream=img_buf.getvalue())
            doc.set_toc([[1, "扫描资质页", 1]])
            doc.save(str(pdf_p))
            doc.close()

            res = cleaner.run_pdf_cleaner(str(pdf_p), whiten_mode="standard", whiten_dpi=150)
            self.assertEqual(res["status"], "success")
            out_pdf = Path(res["data"]["output_path"])
            self.assertTrue(out_pdf.is_file())
            with fitz.open(str(out_pdf)) as od:
                self.assertEqual(len(od), 1)
                self.assertEqual(od.get_toc(simple=True), [[1, "扫描资质页", 1]])

    def test_img2pdf_a4_imposition_and_whiten_dpi_preserved(self):
        import core_img2pdf as i2p

        with tempfile.TemporaryDirectory() as td:
            folder = Path(td) / "certs"
            folder.mkdir()
            for idx in range(1, 6):
                arr = np.full((600, 900, 3), 195, dtype=np.uint8)
                arr[100:180, 100:260] = [215, 25, 25]  # RGB 红色印章块
                Image.fromarray(arr).save(str(folder / f"cert_{idx}.png"), format="PNG", dpi=(300, 300))

            # 1) A4 2合1：5 张图 -> 3 页标准 A4 (~595 x 842 pt)
            r2 = i2p.run_img2pdf(str(folder), False, False, layout_mode="a4_2up", whiten_mode="standard")
            self.assertEqual(r2["status"], "success")
            p2 = Path(r2["data"]["output_path"])
            with fitz.open(str(p2)) as d2:
                self.assertEqual(len(d2), 3)
                self.assertAlmostEqual(d2[0].rect.width, 595.44, delta=2.0)
                self.assertAlmostEqual(d2[0].rect.height, 842.04, delta=2.0)

            # 2) A4 4合1：5 张图 -> 2 页标准 A4
            r4 = i2p.run_img2pdf(str(folder), False, False, layout_mode="a4_4up", whiten_mode="none")
            self.assertEqual(r4["status"], "success")
            p4 = Path(r4["data"]["output_path"])
            with fitz.open(str(p4)) as d4:
                self.assertEqual(len(d4), 2)

            # 3) original + whiten：保留 300 DPI（900px / 300 * 72 = 216pt，不能误按 96 DPI 放大）
            ro = i2p.run_img2pdf(str(folder), False, False, layout_mode="original", whiten_mode="light")
            self.assertEqual(ro["status"], "success")
            po = Path(ro["data"]["output_path"])
            with fitz.open(str(po)) as do:
                self.assertEqual(len(do), 5)
                self.assertAlmostEqual(do[0].rect.width, 216.0, delta=3.0)


class TestCrossSealAndPageRange(unittest.TestCase):
    def test_cross_seal_on_rotated_and_inset_cropbox_pages(self):
        import core_pdf_watermark as pwm

        with tempfile.TemporaryDirectory() as td:
            pdf_p = Path(td) / "mixed_rot.pdf"
            seal_jpg = _make_white_bg_red_seal_jpg(Path(td) / "seal_whitebg.jpg")

            doc = fitz.open()
            specs = [
                (0, fitz.Rect(0, 0, 595, 842), None),
                (90, fitz.Rect(0, 0, 595, 842), fitz.Rect(20, 30, 560, 800)),
                (180, fitz.Rect(0, 0, 595, 842), fitz.Rect(15, 25, 575, 815)),
                (270, fitz.Rect(20, 80, 615, 922), fitz.Rect(20, 20, 570, 810)),
                (0, fitz.Rect(0, 0, 595, 842), None),
            ]
            for rot, mb, cb in specs:
                pg = doc.new_page(width=mb.width, height=mb.height)
                if mb.x0 != 0 or mb.y0 != 0:
                    pg.set_mediabox(mb)
                if cb is not None:
                    pg.set_cropbox(cb)
                pg.set_rotation(rot)
            doc.save(str(pdf_p))
            doc.close()

            # 1) 骑缝章右边缘 + 分册页数=3（5页分为一组3+2? 实际按3分余2>=2；测试 batch=4 -> 5页余1应并入前册5页一组）
            res = pwm.run_pdf_watermark(
                str(pdf_p),
                mode="cross_seal",
                image_path=str(seal_jpg),
                opacity=0.88,
                cross_seal_edge="right",
                cross_seal_y_pct=50.0,
                cross_seal_diameter_mm=42.0,
                cross_seal_per_batch=4,
            )
            self.assertEqual(res["status"], "success")
            out_pdf = Path(res["data"]["output_path"])
            with fitz.open(str(out_pdf)) as od:
                self.assertEqual(len(od), 5)
                for idx in range(5):
                    pix = od[idx].get_pixmap(dpi=72)
                    arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
                    # 找出红章像素：R - max(G,B) > 40
                    red_mask = (arr[:, :, 0].astype(np.int16) - np.maximum(arr[:, :, 1], arr[:, :, 2]).astype(np.int16)) > 40
                    ys, xs = np.where(red_mask)
                    self.assertGreater(len(xs), 10, f"Page {idx + 1} missing red cross-seal pixels")
                    # 必须贴紧视觉右边缘（最后 15% 宽度内，且最右红点靠近边缘 4px 内）
                    self.assertGreaterEqual(int(xs.max()), pix.width - 5, f"Page {idx + 1} seal not flush right")
                    # 垂直居中在 50% 附近
                    self.assertAlmostEqual(float(ys.mean()) / pix.height, 0.5, delta=0.08)

            # 2) 指定页码范围加印（仅第 1, 3-4 页加文字水印）
            res_rng = pwm.run_pdf_watermark(
                str(pdf_p),
                mode="text",
                text="仅供评审",
                opacity=0.25,
                page_range="1,3-4",
                add_page_num=False,
            )
            self.assertEqual(res_rng["status"], "success")
            out_rng = Path(res_rng["data"]["output_path"])
            with fitz.open(str(out_rng)) as od2:
                # 第 1, 3, 4 页有水印绘制（非全白），第 2, 5 页保持全白
                for pno in (1, 2, 3, 4, 5):
                    pix = od2[pno - 1].get_pixmap(dpi=72)
                    arr = np.frombuffer(pix.samples, dtype=np.uint8)
                    non_white = int(np.sum(arr < 250))
                    if pno in (1, 3, 4):
                        self.assertGreater(non_white, 50, f"Page {pno} should have watermark")
                    else:
                        self.assertEqual(non_white, 0, f"Page {pno} should NOT have watermark")

            # 3) 少于 2 页符合条件时应友好报错
            res_one = pwm.run_pdf_watermark(
                str(pdf_p),
                mode="cross_seal",
                image_path=str(seal_jpg),
                page_range="1",
            )
            self.assertEqual(res_one["status"], "error")
            self.assertIn("2 页", res_one["msg"])


class TestPdfBookmarkTool(unittest.TestCase):
    def test_auto_generate_edit_offset_and_export_excel(self):
        import core_pdf_bookmark as bm

        with tempfile.TemporaryDirectory() as td:
            pdf_p = _make_cjk_pdf(
                Path(td) / "book_src.pdf",
                [
                    ("封面标题", 22, "某市智慧交通项目投标文件"),
                    ("目录", 16, "第一章 项目概述 ............ 3\n第二章 技术方案 ............ 4"),
                    ("第一章 项目概述", 18, "1.1 建设背景\n本项目面向全市交通治理。"),
                    ("第二章 技术方案", 18, "2.1 总体架构\n采用云边协同架构。"),
                    ("第三章 售后服务", 18, "3.1 响应机制\n提供 7x24 小时驻场服务。"),
                ],
            )

            # 1) 自动识别章节生成书签（应跳过含点状引导线的目录页条目）
            r_auto = bm.run_pdf_bookmark_apply(str(pdf_p), "", 0, auto_generate=True)
            self.assertEqual(r_auto["status"], "success")
            auto_pdf = Path(r_auto["data"]["output_path"])
            r_read = bm.read_pdf_bookmarks(str(auto_pdf))
            self.assertEqual(r_read["status"], "success")
            titles = [it["title"] for it in r_read["data"]["items"]]
            self.assertTrue(any("第一章 项目概述" in t for t in titles))
            self.assertTrue(any("第二章 技术方案" in t for t in titles))
            self.assertFalse(any("...." in t for t in titles))

            # 2) 手工缩进文本重写（含跳级 1 -> 3 应自动钳制为 2，且整体 +1 页）
            custom_txt = (
                "第一部分 商务标\t1\n"
                "    跳级子节\t2\n"
                "  正常二级\t3\n"
                "# 第二部分 技术标\t4\n"
            )
            r_edit = bm.run_pdf_bookmark_apply(str(pdf_p), custom_txt, page_offset=1, auto_generate=False)
            self.assertEqual(r_edit["status"], "success")
            edit_pdf = Path(r_edit["data"]["output_path"])
            with fitz.open(str(edit_pdf)) as ed:
                toc = ed.get_toc(simple=True)
            self.assertEqual(
                toc,
                [
                    [1, "第一部分 商务标", 2],
                    [2, "跳级子节", 3],
                    [2, "正常二级", 4],
                    [1, "第二部分 技术标", 5],
                ],
            )

            # 3) 仅平移偏移（bookmark_text="" + page_offset=-1）
            r_shift = bm.run_pdf_bookmark_apply(str(edit_pdf), "", page_offset=-1, auto_generate=False)
            self.assertEqual(r_shift["status"], "success")
            with fitz.open(str(r_shift["data"]["output_path"])) as sd:
                self.assertEqual([row[2] for row in sd.get_toc(simple=True)], [1, 2, 3, 4])

            # 4) 导出 Excel 目录索引表（含防公式注入验证）
            r_xl = bm.export_pdf_bookmarks_excel(str(edit_pdf))
            self.assertEqual(r_xl["status"], "success")
            xl_p = Path(r_xl["data"]["output_path"])
            self.assertTrue(xl_p.is_file())
            wb = openpyxl.load_workbook(str(xl_p))
            try:
                ws = wb.active
                self.assertEqual(ws.max_row, 5)  # 1 header + 4 bookmarks
                self.assertEqual(ws.cell(2, 4).value, 2)  # 第一部分 起始页 2
                self.assertEqual(ws.cell(2, 5).value, 4)  # 结束页 4（下一同级在第 5 页）
                self.assertEqual(ws.cell(2, 6).value, 3)  # 页数 3
            finally:
                wb.close()


class TestV280ContractsAndPackaging(unittest.TestCase):
    def test_api_build_and_frontend_contracts(self):
        import app_api
        import build_modern
        from webview.util import parse_file_type

        self.assertEqual(app_api.APP_VERSION, "2.8.0")
        self.assertEqual(build_modern.APP_VERSION, "2.8.0")

        expected_lazy = {
            "preview_word_replace": "core_word_replace",
            "run_word_replace": "core_word_replace",
            "run_tender_index_locate": "core_tender_index",
            "run_tender_index_verify": "core_tender_index",
            "read_pdf_bookmarks": "core_pdf_bookmark",
            "export_pdf_bookmarks_excel": "core_pdf_bookmark",
            "run_pdf_bookmark_apply": "core_pdf_bookmark",
        }
        for fn, mod in expected_lazy.items():
            self.assertEqual(app_api.LAZY_MODULE_MAP.get(fn), mod)

        for key in ("docx", "docx_xlsx"):
            self.assertIn(key, app_api._FILE_FILTERS)
            for spec in app_api._FILE_FILTERS[key]["webview"]:
                parsed = parse_file_type(spec)
                self.assertEqual(len(parsed), 2)

        build_src = (ROOT / "build_modern.py").read_text(encoding="utf-8")
        for mod in ("core_word_replace", "core_tender_index", "core_pdf_bookmark"):
            self.assertIn(f"--hidden-import={mod}", build_src)

        html = (ROOT / "web" / "index.html").read_text(encoding="utf-8")
        js = (ROOT / "web" / "script.js").read_text(encoding="utf-8")
        for needle in (
            "v2.8.0",
            "25 工具",
            'data-view="wreplace"',
            'data-view="tenderindex"',
            'data-view="pdfbookmark"',
            'id="view-wreplace"',
            'id="view-tenderindex"',
            'id="view-pdfbookmark"',
            'id="meta-wreplace-path"',
            'id="meta-tenderindex-pdf"',
            'id="meta-tenderindex-table"',
            'id="meta-pdfbookmark-path"',
            'id="tender-chk-amount"',
            'id="tender-chk-param"',
            'id="pdfclean-whiten"',
            'id="i2p-layout"',
            'id="pdfwm-cross-opts"',
        ):
            self.assertIn(needle, html)
        for js_fn in (
            "preview_word_replace",
            "run_word_replace",
            "run_tender_index_locate",
            "run_tender_index_verify",
            "read_pdf_bookmarks",
            "export_pdf_bookmarks_excel",
            "run_pdf_bookmark_apply",
        ):
            self.assertIn(js_fn, js)
        self.assertIn("24 项本地文档引擎", html)
        self.assertIn('id="pipe-clean-whiten"', html)


class TestV280Round1AuditRegressions(unittest.TestCase):
    def test_audit_r1_tender_rmb_and_param_regressions(self):
        import core_tender_check as tc

        # 1) 零角/零分/亿万复合/非法大写严格校验
        self.assertEqual(tc._parse_chinese_rmb("壹万元零角伍分"), Decimal("10000.05"))
        self.assertEqual(tc._parse_chinese_rmb("壹万元伍角零分"), Decimal("10000.50"))
        self.assertEqual(tc._parse_chinese_rmb("零角伍分"), Decimal("0.05"))
        self.assertEqual(tc._parse_chinese_rmb("壹万贰仟亿元"), Decimal("1200000000000.00"))
        for bad in ("亿元", "零亿元", "壹零伍元", "壹零万元", "壹亿亿元", "壹亿零伍亿元", "壹万零伍万元", "贰拾叁仟元", "零拾元"):
            self.assertIsNone(tc._parse_chinese_rmb(bad), f"Expected None for invalid RMB: {bad}")

        # 2) 不应生成科学计数法（9E+1 / 1.2E+2 / 6E+1）
        k1, d1 = tc._normalize_param_value("工期/交货期", "90", "日历天")
        self.assertEqual(k1, "90日历天")
        self.assertNotIn("E", d1)
        k2, d2 = tc._normalize_param_value("质保期/维保期", "5", "年")
        self.assertEqual(k2, "60个月")
        self.assertEqual(d2, "5年（60个月）")
        # 公历年份不应误判为工期/质保期
        self.assertIsNone(tc._normalize_param_value("工期/交货期", "2026", "年"))

        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / "audit_bid.docx"
            doc = DocxDocument()
            # 千分位含小数投标总价冲突（1,200,000.00 vs 1,500,000.00）
            doc.add_paragraph("投标总价：¥1,200,000.00元；分项汇总投标总价：¥1,500,000.00元。")
            # 防止“人民币”跨空抓年份 2026，防止单价 1000元/套 误比对，防止 2026年3月 误当工期
            doc.add_paragraph("保证金人民币壹万元，须在2026年5月1日前缴纳。")
            doc.add_paragraph("单价1000元/套，总价人民币壹万元整（小写：¥10,000.00元）。")
            doc.add_paragraph("计划工期：2026年3月至2026年9月，总工期：180日历天。")
            # 零角伍分一致；0.01 元差额报高危
            doc.add_paragraph("投标报价：人民币壹万元零角伍分（¥10,000.05）。")
            doc.add_paragraph("保证金：人民币壹佰元零壹分（¥100.00）。")
            # 二列 Word 开标一览表（工期 | 180日历天；大写 | 小写）
            tbl = doc.add_table(rows=2, cols=2)
            tbl.cell(0, 0).text = "工期"
            tbl.cell(0, 1).text = "180日历天"
            tbl.cell(1, 0).text = "大写：人民币贰万元整"
            tbl.cell(1, 1).text = "小写：¥20,000.00"
            doc.save(str(p))

            res = tc.run_tender_check(
                str(p),
                {
                    "check_amount_consistency": True,
                    "check_param_consistency": True,
                    "check_placeholders": False,
                    "check_markup": False,
                    "check_metadata": False,
                    "check_low_res_images": False,
                    "check_blank_pages": False,
                    "export_report": False,
                },
            )
            self.assertEqual(res["status"], "success")
            issues = res["data"]["issues"]
            # 仅 100.01 vs 100.00 应报大小写不一致（不得因 2026年 / 1000元/套 / 零角伍分误报）
            amt_issues = [i for i in issues if i["category"] == "大小写金额不一致"]
            self.assertEqual(len(amt_issues), 1, amt_issues)
            self.assertIn("0.01", amt_issues[0]["detail"])
            # 千分位总价冲突检出；工期全部都是 180日历天（2026年3月不误报）
            param_issues = [i for i in issues if i["category"] == "关键参数前后不一致"]
            self.assertTrue(any("投标总价" in i["detail"] for i in param_issues))
            self.assertFalse(any("工期/交货期" in i["detail"] for i in param_issues))
            # 验证两列开标一览表大小写金额已识别一致
            self.assertTrue(any("20,000.00" in ap["norm_value"] and ap["status"] == "一致" for ap in res["data"]["amount_pairs"]))

    def test_audit_r1_word_replace_regressions(self):
        import core_word_replace as wr

        with tempfile.TemporaryDirectory() as td:
            # 1) Unicode IGNORECASE (μ vs µ) 不抛 KeyError + 行内 <w:br/> 隔断不跨换行误替换 + 嵌套文本框不双计
            p = Path(td) / "u.docx"
            doc = DocxDocument()
            doc.add_paragraph("精度为50µm，已规范ISO9001。")
            # <w:t>甲</w:t><w:br/><w:t>方</w:t> 不得被替换
            bp = doc.add_paragraph()
            bp._p.append(parse_xml(f'<w:r {nsdecls("w")}><w:t>甲</w:t><w:br/><w:t>方</w:t></w:r>'))
            # 嵌套文本框不重复替换成 北京市市
            np_p = doc.add_paragraph()
            np_p._p.append(
                parse_xml(
                    f'<w:r {nsdecls("w")}><w:txbxContent><w:p><w:r><w:t>北京</w:t></w:r>'
                    f'<w:txbxContent><w:p><w:r><w:t>北京</w:t></w:r></w:p></w:txbxContent>'
                    f'</w:p></w:txbxContent></w:r>'
                )
            )
            doc.save(str(p))

            res = wr.run_word_replace(
                str(p),
                [
                    {"find": "50μm", "replace": "20μm"},
                    {"find": "iso9001", "replace": "ISO9001"},
                    {"find": "甲方", "replace": "乙方"},
                    {"find": "北京", "replace": "北京市"},
                ],
                {"case_sensitive": False, "export_report": False},
            )
            self.assertEqual(res["status"], "success", res)
            out_d = DocxDocument(res["data"]["output_path"])
            self.assertIn("20μm", out_d.paragraphs[0].text)
            self.assertNotIn("乙方", out_d.paragraphs[1].text)
            with zipfile.ZipFile(res["data"]["output_path"], "r") as zf:
                xml_s = zf.read("word/document.xml").decode("utf-8")
                self.assertNotIn("北京市市", xml_s)

            # 2) 单文件 0 命中时 output_path 必须为空串（不得返回父目录暴露给结果接力）
            res0 = wr.run_word_replace(str(p), [{"find": "iso9001", "replace": "ISO9001"}], {"case_sensitive": False, "export_report": False})
            self.assertEqual(res0["status"], "success")
            self.assertEqual(res0["data"]["total_hits"], 0)
            self.assertEqual(res0["data"]["output_path"], "")

            # 3) 文件夹递归重跑必须跳过 已替换/ 与 已替换 (1)/
            sub = Path(td) / "batch"
            sub.mkdir()
            (sub / "a.docx").write_bytes(p.read_bytes())
            for _ in range(3):
                rb = wr.run_word_replace(str(sub), [{"find": "50μm", "replace": "20μm"}], {"recursive": True, "export_report": False})
                self.assertEqual(rb["status"], "success")
                self.assertEqual(rb["data"]["file_count"], 1)

    def test_audit_r1_tender_index_regressions(self):
        import core_tender_index as ti

        # 1) 多列不粘连 + 英文紧邻中文提取 + GB/T 与 R&D 不拆分 + 显式页码列优先于“安装位置” + 详见P3/en-dash
        grps = ti._extract_candidate_keywords_from_row(["1.1", "ISO9001质量管理体系认证", "3分", "完全响应"])
        flat = [g[0] for g in grps]
        self.assertIn("ISO9001", flat)
        self.assertEqual(ti._parse_query_line("GB/T 19001")[1], [["GB/T 19001"]])
        self.assertEqual(ti._parse_query_line("R&D能力")[1], [["R&D能力"]])
        self.assertEqual(ti._parse_page_cell("详见P3"), ("numbered", [3]))
        self.assertEqual(ti._format_corrected_page_cell("详见第 3–5 页", 8), "详见第 8 页")
        self.assertEqual(ti._detect_page_col_index([["序号", "安装位置", "评分项", "所在页码"]]), 3)

        with tempfile.TemporaryDirectory() as td:
            # 构造前 4 页为封面/目录（第 2 页目录提及营业执照），第 6 页为正文营业执照（page_offset=4 -> 逻辑第 2 页）
            pdf_p = _make_cjk_pdf(
                Path(td) / "offset_bid.pdf",
                [
                    ("封面", 20, "封面"),
                    ("目录", 16, "营业执照 ...... 2"),
                    ("前页3", 14, "说明"),
                    ("前页4", 14, "说明"),
                    ("第一章 投标函", 16, "投标函正文"),
                    ("第二章 资格证明", 16, "企业法人营业执照副本扫描件"),
                ],
            )
            # 定位时 offset=4 应跳过前页目录(P2)优先选中正文(P6 -> 逻辑第 2 页)
            r_loc = ti.run_tender_index_locate(str(pdf_p), "营业执照", page_offset=4, export_excel=False)
            self.assertEqual(r_loc["data"]["rows"][0]["first_phys_page"], 6)
            self.assertEqual(r_loc["data"]["rows"][0]["display_page"], "2")

            # Excel 含合并分隔行 + 公式单元格不应触发 MergedCell 只读崩溃
            xl_p = Path(td) / "merged_idx.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["资格索引表", None, None])
            ws.merge_cells("A1:C1")
            ws.append(["序号", "评审项", "所在页码"])
            ws.append(["一、商务部分", None, None])
            ws.merge_cells("A3:C3")
            ws.append([1, "企业法人营业执照", "详见第 9 页"])
            ws.append([2, "公式行", "=C4"])
            wb.save(str(xl_p))
            wb.close()

            rv_xl = ti.run_tender_index_verify(str(pdf_p), str(xl_p), page_offset=4, auto_fix=True, export_excel=False)
            self.assertEqual(rv_xl["status"], "success", rv_xl)
            self.assertEqual(rv_xl["data"]["fixed_count"], 1)
            wb2 = openpyxl.load_workbook(rv_xl["data"]["calibrated_path"])
            try:
                self.assertEqual(wb2.active["C4"].value, "详见第 2 页")
                self.assertEqual(wb2.active["C5"].value, "=C4")
            finally:
                wb2.close()

            # Word 表格含合并横幅 Row0 + 表头 Row1 + gridSpan + "不适用" + hyperlink 单元格
            wd_p = Path(td) / "complex_idx.docx"
            wd = DocxDocument()
            t = wd.add_table(rows=4, cols=4)
            # Row 0 整行合并横幅
            t.cell(0, 0).merge(t.cell(0, 3))
            t.cell(0, 0).text = "评审索引总表"
            # Row 1 表头：评分项跨 2 列 (gridSpan=2)
            t.cell(1, 0).text = "序号"
            t.cell(1, 1).merge(t.cell(1, 2))
            t.cell(1, 1).text = "评审项及标准"
            t.cell(1, 3).text = "所在页码"
            # Row 2 数据行：含 hyperlink 包裹的页码
            t.cell(2, 0).text = "1"
            t.cell(2, 1).text = "企业资质"
            t.cell(2, 2).text = "提供营业执照"
            hl_p = t.cell(2, 3).paragraphs[0]
            hl_p._p.append(parse_xml(f'<w:hyperlink {nsdecls("w")}><w:r><w:t>详见第 9 页</w:t></w:r></w:hyperlink>'))
            # Row 3 数据行：“不适用” 绝不能被覆写
            t.cell(3, 0).text = "2"
            t.cell(3, 1).text = "其他说明"
            t.cell(3, 2).text = "营业执照补充"
            t.cell(3, 3).text = "不适用"
            wd.save(str(wd_p))

            rv_wd = ti.run_tender_index_verify(str(pdf_p), str(wd_p), page_offset=4, auto_fix=True, export_excel=False)
            self.assertEqual(rv_wd["status"], "success", rv_wd)
            self.assertEqual(rv_wd["data"]["fixed_count"], 1)
            fd = DocxDocument(rv_wd["data"]["calibrated_path"])
            ft = fd.tables[0]
            self.assertEqual(ft.cell(1, 3).text.strip(), "所在页码")
            self.assertEqual(ft.cell(2, 2).text.strip(), "提供营业执照")
            # hyperlink 单元格不得拼出重复文本 "详见第 9 页详见第 2 页"
            self.assertEqual(ti._extract_docx_cell_text(ft.cell(2, 3)._tc), "详见第 2 页")
            self.assertEqual(ft.cell(3, 3).text.strip(), "不适用")

    def test_audit_r1_pdf_bookmark_cleaner_watermark_regressions(self):
        import core_pdf_bookmark as bm
        import core_pdf_cleaner as cleaner
        import core_pdf_watermark as pwm

        # 1) _parse_bookmark_text 不截断 ISO 9001 / 2025，支持含 | 标题、4 空格缩进与 // 往返
        parsed = bm._parse_bookmark_text(
            "ISO 9001\n"
            "    2|技术 | 商务|15\n"
            "第一章 总则\t1\n"
            "    1.1 背景\t2\n"
            "        1.1.1 细节\t3\n"
            "    1.2 目标\t4\n"
            "// 备注说明\t5\n",
            total_pages=50,
            page_offset=0,
        )
        self.assertEqual(parsed[0], [1, "ISO 9001", 1])
        self.assertEqual(parsed[1], [2, "技术 | 商务", 15])
        self.assertEqual(parsed[5], [2, "1.2 目标", 4])
        self.assertEqual(parsed[6], [1, "// 备注说明", 5])

        with tempfile.TemporaryDirectory() as td:
            # 2) Word/WPS LINK_NAMED 书签经 page_offset 平移与保红章漂白后必须依然可点击（LINK_GOTO，非 kind=0, page=-1）
            named_pdf = Path(td) / "word_named_toc.pdf"
            doc = fitz.open()
            for i in range(4):
                pg = doc.new_page(width=595, height=842)
                pg.insert_text(fitz.Point(60, 80), f"Page {i + 1}", fontsize=14)
            # 注入 PDF /Dests 与使用 /Dest (Sec1) 的 Outline 节点（完全复现 Word/WPS LINK_NAMED 书签）
            p0_xref = doc[0].xref
            p1_xref = doc[1].xref
            dests_xref = doc.get_new_xref()
            doc.update_object(dests_xref, f"<< /Sec1 [{p0_xref} 0 R /XYZ 0 842 0] /Sec2 [{p1_xref} 0 R /XYZ 0 842 0] >>")
            doc.xref_set_key(doc.pdf_catalog(), "Dests", f"{dests_xref} 0 R")
            o1 = doc.get_new_xref()
            o2 = doc.get_new_xref()
            outlines = doc.get_new_xref()
            doc.update_object(o1, f"<< /Title (Ch1) /Parent {outlines} 0 R /Next {o2} 0 R /Dest /Sec1 >>")
            doc.update_object(o2, f"<< /Title (Ch2) /Parent {outlines} 0 R /Prev {o1} 0 R /Dest /Sec2 >>")
            doc.update_object(outlines, f"<< /Type /Outlines /First {o1} 0 R /Last {o2} 0 R /Count 2 >>")
            doc.xref_set_key(doc.pdf_catalog(), "Outlines", f"{outlines} 0 R")
            doc.save(str(named_pdf))
            doc.close()

            r_sh = bm.run_pdf_bookmark_apply(str(named_pdf), "", page_offset=2, auto_generate=False)
            self.assertEqual(r_sh["status"], "success", r_sh)
            with fitz.open(r_sh["data"]["output_path"]) as sd:
                rich = sd.get_toc(simple=False)
                self.assertEqual([(r[1], r[2], r[3]["kind"]) for r in rich], [("Ch1", 3, fitz.LINK_GOTO), ("Ch2", 4, fitz.LINK_GOTO)])

            r_cl = cleaner.run_pdf_cleaner(str(named_pdf), whiten_mode="standard", whiten_dpi=120)
            self.assertEqual(r_cl["status"], "success", r_cl)
            with fitz.open(r_cl["data"]["output_path"]) as cd:
                rich_c = cd.get_toc(simple=False)
                self.assertEqual([(r[1], r[2], r[3]["kind"]) for r in rich_c], [("Ch1", 1, fitz.LINK_GOTO), ("Ch2", 2, fitz.LINK_GOTO)])

            # 3) 左侧骑缝章逆序切片 + 不透明白底 RGBA PNG 自动去白 + 开区间 page_range="3-" + pagenum 忽略无效 page_range
            # 制作左右半边不同颜色的非对称不透明白底 RGBA PNG 印章（左半鲜红、右半亮蓝，方便检验左缘逆序）
            asym_seal = Path(td) / "asym_rgba_whitebg.png"
            s_arr = np.full((120, 120, 4), 255, dtype=np.uint8)  # 全不透明白底 alpha=255
            s_arr[20:100, 20:60] = [220, 20, 20, 255]   # 左半红
            s_arr[20:100, 60:100] = [20, 40, 220, 255]  # 右半蓝
            Image.fromarray(s_arr, mode="RGBA").save(str(asym_seal), format="PNG")

            # 左缘 2 页骑缝：第 1 页应分得右半蓝片(sl[1])，第 2 页应分得左半红片(sl[0])
            r_left = pwm.run_pdf_watermark(
                str(named_pdf),
                mode="cross_seal",
                image_path=str(asym_seal),
                opacity=0.95,
                page_range="3-",
                cross_seal_edge="left",
                cross_seal_y_pct=50.0,
                cross_seal_diameter_mm=42.0,
            )
            self.assertEqual(r_left["status"], "success", r_left)
            with fitz.open(r_left["data"]["output_path"]) as ld:
                # 第 3 页（本组第 1 页）左缘应为蓝色；第 4 页（本组第 2 页）左缘应为红色
                p3_pix = ld[2].get_pixmap(dpi=72)
                p3_arr = np.frombuffer(p3_pix.samples, dtype=np.uint8).reshape(p3_pix.h, p3_pix.w, p3_pix.n)
                p3_left = p3_arr[:, :40, :]
                self.assertGreater(int(np.sum((p3_left[:, :, 2].astype(int) - p3_left[:, :, 0].astype(int)) > 60)), 20)

                p4_pix = ld[3].get_pixmap(dpi=72)
                p4_arr = np.frombuffer(p4_pix.samples, dtype=np.uint8).reshape(p4_pix.h, p4_pix.w, p4_pix.n)
                p4_left = p4_arr[:, :40, :]
                self.assertGreater(int(np.sum((p4_left[:, :, 0].astype(int) - p4_left[:, :, 2].astype(int)) > 60)), 20)

            # 全白印章图片应明确报错
            blank_seal = Path(td) / "all_white.jpg"
            Image.new("RGB", (100, 100), (255, 255, 255)).save(str(blank_seal), format="JPEG")
            r_blank = pwm.run_pdf_watermark(str(named_pdf), mode="cross_seal", image_path=str(blank_seal))
            self.assertEqual(r_blank["status"], "error")
            self.assertIn("有效印章图案", r_blank["msg"])

            # pagenum 模式下残留非法 page_range 不得报错
            r_pn = pwm.run_pdf_watermark(str(named_pdf), mode="pagenum", page_range="invalid_range")
            self.assertEqual(r_pn["status"], "success", r_pn)

    def test_audit_r2_release_gate_regressions(self):
        import core_img2pdf as i2p
        import core_pdf_bookmark as bm
        import core_pdf_cleaner as cleaner
        import core_tender_check as tc

        # 1) LINK_GOTOR(page>=0 & page<0) + LINK_URI + 富样式在 page_offset 与漂白后必须完整保留（不得因 KeyError 回退清空样式/URI）
        with tempfile.TemporaryDirectory() as td:
            mixed_pdf = Path(td) / "rich_mixed_toc.pdf"
            doc = fitz.open()
            for i in range(4):
                doc.new_page(width=595, height=842)
            rich_in = [
                [1, "第一章", 1, {"kind": fitz.LINK_GOTO, "page": 0, "bold": True, "color": (1.0, 0.0, 0.0)}],
                [1, "官网链接", -1, {"kind": fitz.LINK_URI, "uri": "https://example.com"}],
                [1, "外部附件页", -1, {"kind": fitz.LINK_GOTOR, "file": "other.pdf", "page": 0, "zoom": 0.0}],
            ]
            doc.set_toc(rich_in, collapse=0)
            doc.save(str(mixed_pdf))
            doc.close()

            r_bm = bm.run_pdf_bookmark_apply(str(mixed_pdf), "", page_offset=1, auto_generate=False)
            self.assertEqual(r_bm["status"], "success", r_bm)
            with fitz.open(r_bm["data"]["output_path"]) as od:
                toc_out = od.get_toc(simple=False)
                self.assertEqual(len(toc_out), 3)
                self.assertEqual(toc_out[0][2], 2)
                self.assertTrue(toc_out[0][3].get("bold"))
                self.assertEqual(toc_out[1][3].get("kind"), fitz.LINK_URI)
                self.assertEqual(toc_out[1][3].get("uri"), "https://example.com")
                self.assertEqual(toc_out[2][3].get("kind"), fitz.LINK_GOTOR)

            r_wh = cleaner.run_pdf_cleaner(str(mixed_pdf), whiten_mode="standard", whiten_dpi=120)
            self.assertEqual(r_wh["status"], "success", r_wh)
            with fitz.open(r_wh["data"]["output_path"]) as wd:
                toc_w = wd.get_toc(simple=False)
                self.assertEqual(toc_w[1][3].get("kind"), fitz.LINK_URI)
                self.assertEqual(toc_w[2][3].get("kind"), fitz.LINK_GOTOR)

            # 2) core_img2pdf：100x100 小图在 a4_1up 下严格遵守 2.5x 放大上限（<=250px，不得二次放大到 625px），且 _compose_a4_grid_pages 不关闭调用方图像
            small_dir = Path(td) / "small"
            small_dir.mkdir()
            sq = Image.new("RGB", (100, 100), (20, 20, 20))
            sq.save(str(small_dir / "tiny.png"), format="PNG")
            r_a4 = i2p.run_img2pdf(str(small_dir), False, False, layout_mode="a4_1up", whiten_mode="none")
            self.assertEqual(r_a4["status"], "success")
            with fitz.open(r_a4["data"]["output_path"]) as ad:
                pix = ad[0].get_pixmap(dpi=200)
                arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.h, pix.w, pix.n)
                dark_ys, dark_xs = np.where(arr[:, :, 0] < 80)
                rendered_w = int(dark_xs.max() - dark_xs.min() + 1)
                self.assertLessEqual(rendered_w, 265, f"Double upscaling regression: rendered width {rendered_w}px > 250px")

            caller_im = Image.new("RGB", (120, 120), (30, 120, 200))
            try:
                pages_buf = i2p._compose_a4_grid_pages([caller_im], "a4_2up")
                self.assertEqual(len(pages_buf), 1)
                # 调用方图像不得被关闭
                self.assertEqual(caller_im.getpixel((10, 10)), (30, 120, 200))
            finally:
                caller_im.close()

            # 3) core_tender_check：不回溯误匹配 ¥100.00元/套、¥1,200.00元/套、¥12.50万元/年 与 100万元/年，且完整匹配 壹万元零伍角
            p_doc = Path(td) / "r2_bid.docx"
            d = DocxDocument()
            d.add_paragraph("单价 ¥100元/套、¥100.00元/套、¥1,200.00元/套，总价人民币壹万元整。")
            d.add_paragraph("年费 ¥12.50万元/年，三年总价人民币叁拾柒万伍仟元整。")
            d.add_paragraph("保证金：人民币壹万元零伍角（小写：¥10,000.50）。")
            d.add_paragraph("投标总价：300万元（折合年服务费，投标总价：100万元/年）。")
            d.save(str(p_doc))
            r_tc = tc.run_tender_check(
                str(p_doc),
                {
                    "check_amount_consistency": True,
                    "check_param_consistency": True,
                    "check_placeholders": False,
                    "check_markup": False,
                    "check_metadata": False,
                    "check_low_res_images": False,
                    "check_blank_pages": False,
                    "export_report": False,
                },
            )
            self.assertEqual(r_tc["status"], "success")
            self.assertEqual(r_tc["data"]["issues"], [], r_tc["data"]["issues"])
            self.assertTrue(any("10,000.50" in ap["norm_value"] and ap["status"] == "一致" for ap in r_tc["data"]["amount_pairs"]))


if __name__ == "__main__":
    unittest.main()
