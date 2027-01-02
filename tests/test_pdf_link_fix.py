# -*- coding: utf-8 -*-
"""
core_pdf_link_fix.py 全面单元测试与回归套件：
覆盖网页/内链保护、多路径形态、二次编码、精确段匹配、高危拦截、
UTF-16BE /UF + UTF-8 /F 标准编码、GoToR 页码跳转、子目录智能重定位、
幂等性、默认防覆盖 vs 原地备份、加密 PDF、Excel 体检报告、只读预览、
自动化流水线联动及前后端/打包契约。
"""

import tempfile
import unittest
import urllib.parse
from pathlib import Path
from unittest.mock import patch

import fitz
import openpyxl

import app_api
import build_modern
import core_pdf_link_fix
import core_pipeline


def _unq(val) -> str:
    return urllib.parse.unquote(str(val or ""))


def _add_uri_link(page: fitz.Page, y: float, uri: str) -> None:
    rect = fitz.Rect(40, y, 360, y + 18)
    page.insert_link({"kind": fitz.LINK_URI, "from": rect, "uri": uri})


def _add_raw_action_link(doc: fitz.Document, page: fitz.Page, y: float, action_dict: str) -> int:
    rect = fitz.Rect(40, y, 360, y + 18)
    page.insert_link({"kind": fitz.LINK_URI, "from": rect, "uri": "http://placeholder.invalid"})
    # PyMuPDF 刚插入的链接在未重载页前可直接从 annot_xrefs 获取 xref
    xref = page.annot_xrefs()[-1][0]
    doc.xref_set_key(xref, "A", action_dict)
    return xref


class PdfLinkFixTests(unittest.TestCase):
    def test_web_urls_internal_goto_and_dangerous_executables_protected(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            img_dir = root / "商品图片"
            img_dir.mkdir()
            (img_dir / "产品A.jpg").write_bytes(b"\xff\xd8\xff\xd9")

            pdf_path = root / "保护测试.pdf"
            with fitz.open() as doc:
                doc.new_page()
                doc.new_page()
                p1 = doc[0]
                # 1) 网页 URL（含 : 和 .jpg/.pdf 和 商品图片 字样）—— 绝不能被误改！
                _add_uri_link(p1, 40, "https://cdn.example.com/商品图片/banner.jpg")
                _add_uri_link(p1, 70, "http://files.example.com/docs/spec.pdf")
                _add_uri_link(p1, 100, "mailto:sales@example.com")
                # 2) 页内书签/页面跳转 LINK_GOTO —— 绝不能被误改！
                p1.insert_link({"kind": fitz.LINK_GOTO, "from": fitz.Rect(40, 130, 200, 148), "page": 1})
                # 3) 高危可执行程序 —— 必须安全拦截！
                _add_uri_link(p1, 160, r"file:///C:/Users/admin/商品图片/malware.exe")
                _add_uri_link(p1, 190, r"file:///D:/tools/run.bat")
                # 4) 后缀误匹配陷阱（.pdf.txt 不应被当成 .pdf，.txt 允许修复为 Launch 而非 GoToR）
                _add_uri_link(p1, 220, r"file:///C:/Users/admin/商品图片/产品A.jpg")
                doc.save(str(pdf_path))

            res = core_pdf_link_fix.run_pdf_link_fix(str(pdf_path), target_folder="商品图片")
            self.assertEqual(res["status"], "success", res)
            s = res["data"]["summary"]
            self.assertEqual(s["fixed"], 1)
            self.assertEqual(s["web_skipped"], 3)
            self.assertEqual(s["internal_skipped"], 1)
            self.assertEqual(s["dangerous_skipped"], 2)

            out_pdf = Path(res["data"]["output_path"])
            self.assertTrue(out_pdf.is_file())
            self.assertEqual(out_pdf.name, "保护测试_已修链接.pdf")

            with fitz.open(str(out_pdf)) as out_doc:
                links = out_doc[0].get_links()
                uris = [l.get("uri", "") for l in links if l.get("kind") == fitz.LINK_URI]
                self.assertIn("https://cdn.example.com/商品图片/banner.jpg", uris)
                self.assertIn("http://files.example.com/docs/spec.pdf", uris)
                self.assertIn("mailto:sales@example.com", uris)
                # 仅安全图片链接被改写为 /S /Launch；高危可执行链接原样保留未被改写为 /S /Launch
                real_launches = [
                    l for l in links
                    if l.get("xref") and "/S /Launch" in out_doc.xref_object(l["xref"])
                ]
                self.assertEqual(len(real_launches), 1)
                self.assertEqual(_unq(real_launches[0].get("file")), "商品图片/产品A.jpg")
                # 确认 malware.exe 与 run.bat 仍为原 /S /URI，绝未被转为 /S /Launch
                exe_objs = [
                    out_doc.xref_object(l["xref"]) for l in links
                    if "malware.exe" in _unq(l.get("file") or l.get("uri"))
                    or "run.bat" in _unq(l.get("file") or l.get("uri"))
                ]
                self.assertEqual(len(exe_objs), 2)
                for obj in exe_objs:
                    self.assertNotIn("/S /Launch", obj)
                # 页内跳转保留
                gotos = [l for l in links if l.get("kind") == fitz.LINK_GOTO]
                self.assertEqual(len(gotos), 1)
                self.assertEqual(gotos[0].get("page"), 1)

    def test_diverse_path_forms_double_encoding_segment_match_and_utf16_roundtrip(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            img_dir = root / "商品图片"
            (img_dir / "二期").mkdir(parents=True)
            (img_dir / "图(1) 成品.jpg").write_bytes(b"1")
            (img_dir / "二期" / "明细.png").write_bytes(b"2")
            (img_dir / "规范.txt").write_bytes(b"3")
            (img_dir / "posix图.jpg").write_bytes(b"4")
            (img_dir / "unc图.png").write_bytes(b"5")
            (img_dir / "win动作.jpg").write_bytes(b"6")

            pdf_path = root / "多形态路径.pdf"
            with fitz.open() as doc:
                p = doc.new_page()
                # 1) 二次百分号编码 + 含括号和空格文件名
                # "商品图片" -> %E5%95%86%E5%93%81%E5%9B%BE%E7%89%87 -> %25E5...
                _add_uri_link(
                    p,
                    30,
                    "file:///D:/%25E5%2595%2586%25E5%2593%2581%25E5%259B%25BE%25E7%2589%2587/%E5%9B%BE(1)%20%E6%88%90%E5%93%81.jpg",
                )
                # 2) 重名父目录取最后匹配段，保留子目录 二期/明细.png
                _add_uri_link(p, 60, r"file:///E:/商品图片/2026项目/商品图片/二期/明细.png")
                # 3) 模糊子串目录名 "旧商品图片备份" 不得误截断成 "商品图片备份/..."
                _add_uri_link(p, 90, r"file:///D:/旧商品图片备份/规范.txt")
                # 4) Acrobat POSIX 盘符路径 /D/报价/posix图.jpg（无冒号无 users）
                _add_raw_action_link(
                    doc,
                    p,
                    120,
                    "<< /Type /Action /S /Launch /F (/D/报价/posix图.jpg) >>",
                )
                # 5) UNC 网络共享路径
                _add_uri_link(p, 150, "file://fileserver/share/产品/unc图.png")
                # 6) 仅存在 /Win << /F ... >> 的旧版 Acrobat Launch 动作
                _add_raw_action_link(
                    doc,
                    p,
                    180,
                    "<< /Type /Action /S /Launch /Win << /F (C:\\\\Users\\\\a\\\\商品图片\\\\win动作.jpg) >> >>",
                )
                doc.save(str(pdf_path))

            res = core_pdf_link_fix.run_pdf_link_fix(str(pdf_path), target_folder="商品图片")
            self.assertEqual(res["status"], "success", res)
            s = res["data"]["summary"]
            self.assertEqual(s["fixed"], 6)
            self.assertEqual(s["missing"], 0)

            out_pdf = Path(res["data"]["output_path"])
            with fitz.open(str(out_pdf)) as out_doc:
                links = out_doc[0].get_links()
                files = [_unq(l.get("file")) for l in links]
                self.assertEqual(
                    files,
                    [
                        "商品图片/图(1) 成品.jpg",
                        "商品图片/二期/明细.png",
                        "商品图片/规范.txt",
                        "商品图片/posix图.jpg",
                        "商品图片/unc图.png",
                        "商品图片/win动作.jpg",
                    ],
                )
                # 验证 /F 使用 UTF-8 十六进制（不含 BOM FEFF）且 /UF 使用 <FEFF...> UTF-16BE
                obj0 = out_doc.xref_object(links[0]["xref"])
                self.assertIn("/UF <FEFF", obj0.upper())
                self.assertNotIn("/F <FEFF", obj0.upper())

            # 幂等性校验：对已修复文件再次运行应修改 0 处、全部命中 already_ok
            res2 = core_pdf_link_fix.run_pdf_link_fix(str(out_pdf), target_folder="商品图片")
            self.assertEqual(res2["status"], "success", res2)
            self.assertEqual(res2["data"]["summary"]["fixed"], 0)
            self.assertEqual(res2["data"]["summary"]["already_ok"], 6)
            self.assertNotIn("output_path", res2["data"])

    def test_pdf_gotor_mode_with_page_fragment_and_launch_toggle(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            att = root / "附件"
            att.mkdir()
            sub_pdf = att / "检测报告.pdf"
            with fitz.open() as d:
                for _ in range(4):
                    d.new_page()
                d.save(str(sub_pdf))

            src_pdf = root / "主标书.pdf"
            with fitz.open() as doc:
                p = doc.new_page()
                _add_uri_link(p, 40, "file:///C:/work/附件/检测报告.pdf#page=3")
                # 同时测一个已是 /GoToR 但绝对路径的链接，保留原 page=2
                _add_raw_action_link(
                    doc,
                    p,
                    80,
                    "<< /Type /Action /S /GoToR /F (D:/old/附件/检测报告.pdf) /D [ 2 /Fit ] /NewWindow true >>",
                )
                doc.save(str(src_pdf))

            # 1) 开启 pdf_use_gotor=True -> /S /GoToR + 保留页码 (0-based page 2)
            r_gotor = core_pdf_link_fix.run_pdf_link_fix(
                str(src_pdf), target_folder="附件", pdf_use_gotor=True
            )
            self.assertEqual(r_gotor["status"], "success", r_gotor)
            out1 = Path(r_gotor["data"]["output_path"])
            with fitz.open(str(out1)) as d1:
                links = d1[0].get_links()
                self.assertEqual(len(links), 2)
                for ln in links:
                    self.assertEqual(d1.xref_get_key(ln["xref"], "A/S"), ("name", "/GoToR"))
                    self.assertEqual(d1.xref_get_key(ln["xref"], "A/F/UF"), ("string", "附件/检测报告.pdf"))
                    self.assertEqual(ln["page"], 2)

            # 2) 关闭 pdf_use_gotor=False -> /S /Launch
            r_launch = core_pdf_link_fix.run_pdf_link_fix(
                str(src_pdf), target_folder="附件", pdf_use_gotor=False
            )
            self.assertEqual(r_launch["status"], "success", r_launch)
            out2 = Path(r_launch["data"]["output_path"])
            with fitz.open(str(out2)) as d2:
                links = d2[0].get_links()
                self.assertEqual(len(links), 2)
                for ln in links:
                    self.assertEqual(d2.xref_get_key(ln["xref"], "A/S"), ("name", "/Launch"))
                    self.assertEqual(d2.xref_get_key(ln["xref"], "A/F/UF"), ("string", "附件/检测报告.pdf"))

    def test_smart_relocate_ambiguous_missing_scan_and_excel_report(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            img = root / "商品图片"
            (img / "A区").mkdir(parents=True)
            (img / "B区").mkdir(parents=True)
            (img / "A区" / "唯一图.jpg").write_bytes(b"1")
            (img / "A区" / "重名图.png").write_bytes(b"2")
            (img / "B区" / "重名图.png").write_bytes(b"3")

            pdf_path = root / "重定位测试.pdf"
            with fitz.open() as doc:
                p = doc.new_page()
                _add_uri_link(p, 40, r"file:///C:/桌面/唯一图.jpg")
                _add_uri_link(p, 70, r"file:///C:/桌面/重名图.png")
                _add_uri_link(p, 100, r"file:///C:/桌面/不存在的图.jpg")
                doc.save(str(pdf_path))

            orig_bytes = pdf_path.read_bytes()

            # 只读预扫描：绝不修改原文件、不产出新 PDF
            scan = core_pdf_link_fix.scan_pdf_links(str(pdf_path), target_folder="商品图片", auto_relocate=True)
            self.assertEqual(scan["status"], "success", scan)
            self.assertEqual(scan["data"]["summary"]["fixable"], 3)
            self.assertEqual(scan["data"]["summary"]["relocated"], 1)
            self.assertEqual(scan["data"]["summary"]["ambiguous"], 1)
            self.assertEqual(scan["data"]["summary"]["missing"], 1)
            self.assertEqual(pdf_path.read_bytes(), orig_bytes)
            self.assertFalse((root / "重定位测试_已修链接.pdf").exists())

            # 正式修复 + 导出 Excel 报告
            res = core_pdf_link_fix.run_pdf_link_fix(
                str(pdf_path), target_folder="商品图片", auto_relocate=True, export_report=True
            )
            self.assertEqual(res["status"], "success", res)
            self.assertEqual(res["data"]["summary"]["relocated"], 1)
            self.assertEqual(res["data"]["summary"]["ambiguous"], 1)
            self.assertEqual(res["data"]["summary"]["missing"], 1)

            out_pdf = Path(res["data"]["output_path"])
            with fitz.open(str(out_pdf)) as out_doc:
                files = [_unq(l.get("file")) for l in out_doc[0].get_links()]
                self.assertEqual(
                    files,
                    [
                        "商品图片/A区/唯一图.jpg",
                        "商品图片/重名图.png",
                        "商品图片/不存在的图.jpg",
                    ],
                )

            rep = Path(res["data"]["report_path"])
            self.assertTrue(rep.is_file())
            wb = openpyxl.load_workbook(str(rep))
            ws = wb.active
            self.assertEqual(ws.max_row, 4)  # 表头 + 3 条链接
            statuses = [ws.cell(r, 7).value for r in range(2, 5)]
            self.assertEqual(statuses, ["已智能重定位", "同名冲突", "目标缺失(断链)"])

    def test_in_place_backup_only_modified_and_folder_rerun_skips_fixed_suffix(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            img = root / "商品图片"
            img.mkdir()
            (img / "x.jpg").write_bytes(b"1")

            dirty = root / "需修复.pdf"
            clean = root / "无外链.pdf"
            with fitz.open() as d1:
                p = d1.new_page()
                _add_uri_link(p, 40, r"file:///D:/旧路径/x.jpg")
                d1.save(str(dirty))
            with fitz.open() as d2:
                d2.new_page().insert_text((50, 50), "plain")
                d2.save(str(clean))

            # 默认安全模式：原文件不动，生成 需修复_已修链接.pdf，且二跑目录自动跳过 *_已修链接.pdf
            r_safe = core_pdf_link_fix.run_pdf_link_fix(str(root), target_folder="商品图片", in_place_backup=False)
            self.assertEqual(r_safe["status"], "success", r_safe)
            self.assertTrue((root / "需修复_已修链接.pdf").is_file())
            self.assertFalse((root / "无外链_已修链接.pdf").exists())
            self.assertFalse((root / core_pdf_link_fix.BACKUP_DIR_NAME).exists())

            r_safe2 = core_pdf_link_fix.run_pdf_link_fix(str(root), target_folder="商品图片", in_place_backup=False)
            self.assertEqual(r_safe2["data"]["summary"]["files"], 2)  # 跳过 *_已修链接.pdf

            # 删掉全部安全模式产物后测试原地替换备份模式：只备份有修改的 需修复.pdf，不备份 无外链.pdf
            for old_fixed in root.glob("*_已修链接*.pdf"):
                old_fixed.unlink()
            dirty_orig_size = dirty.stat().st_size
            r_ip = core_pdf_link_fix.run_pdf_link_fix(str(root), target_folder="商品图片", in_place_backup=True)
            self.assertEqual(r_ip["status"], "success", r_ip)
            bak_dir = root / core_pdf_link_fix.BACKUP_DIR_NAME
            self.assertTrue((bak_dir / "需修复.pdf").is_file())
            self.assertEqual((bak_dir / "需修复.pdf").stat().st_size, dirty_orig_size)
            self.assertFalse((bak_dir / "无外链.pdf").exists())
            with fitz.open(str(dirty)) as chk:
                self.assertEqual(_unq(chk[0].get_links()[0].get("file")), "商品图片/x.jpg")

    def test_encrypted_pdf_illegal_folder_and_pipeline_integration(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            enc_pdf = root / "加密.pdf"
            with fitz.open() as d:
                d.new_page()
                d.save(str(enc_pdf), encryption=fitz.PDF_ENCRYPT_AES_256, user_pw="1234", owner_pw="5678")

            r_enc = core_pdf_link_fix.run_pdf_link_fix(str(enc_pdf))
            self.assertEqual(r_enc["status"], "error")
            self.assertIn("密码", r_enc["msg"])

            r_bad_folder = core_pdf_link_fix.run_pdf_link_fix(str(enc_pdf), target_folder="../bad")
            self.assertEqual(r_bad_folder["status"], "error")
            self.assertIn("..", r_bad_folder["msg"])

            # 流水线集成：在 .pipeline_xxx/ 临时目录内仍能按原文件目录智能重定位子目录图片
            sub_dir = root / "商品图片" / "分类1"
            sub_dir.mkdir(parents=True)
            (sub_dir / "设备图.jpg").write_bytes(b"img")

            src_pdf = root / "流水线外链.pdf"
            with fitz.open() as d:
                p = d.new_page()
                _add_uri_link(p, 40, r"file:///C:/Users/me/Desktop/设备图.jpg")
                d.save(str(src_pdf))

            # 非法目录参数在流水线前置校验阶段即被拦截
            r_pipe_bad = core_pipeline.run_pipeline(
                [str(src_pdf)], ["pdflinkfix"], {"linkfix_folder": "bad:name"}
            )
            self.assertEqual(r_pipe_bad["status"], "error")

            r_pipe = core_pipeline.run_pipeline(
                [str(src_pdf)],
                ["pdflinkfix"],
                {"linkfix_folder": "商品图片", "linkfix_relocate": True, "linkfix_gotor": True},
            )
            self.assertEqual(r_pipe["status"], "success", r_pipe)
            out_pipe = Path(r_pipe["data"]["output_path"])
            self.assertTrue(out_pipe.is_file())
            with fitz.open(str(out_pipe)) as out_d:
                self.assertEqual(_unq(out_d[0].get_links()[0].get("file")), "商品图片/分类1/设备图.jpg")

    def test_audit_regressions_hash_paths_www_readonly_scan_indirect_and_excel_formula(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            # 1) 含 # 的目录与文件名（工程/标书高频：1#楼项目、1#机组.jpg、C#手册.pdf）+ 无协议 www.* + 间接 /A /F 对象
            img_dir = root / "附件" / "商品图片"
            img_dir.mkdir(parents=True)
            (img_dir / "设备.jpg").write_bytes(b"1")
            (img_dir / "1#机组.jpg").write_bytes(b"2")
            (img_dir / "C#手册.pdf").write_bytes(b"%PDF-1.4")
            (img_dir / "间接图.png").write_bytes(b"3")

            pdf_path = root / "审计回归.pdf"
            with fitz.open() as doc:
                pg = doc.new_page()
                # a) 目录含 #
                _add_raw_action_link(
                    doc, pg, 30,
                    "<< /Type /Action /S /Launch /F (D:/1#楼项目/附件/商品图片/设备.jpg) >>",
                )
                # b) 文件名含 #
                _add_raw_action_link(
                    doc, pg, 60,
                    "<< /Type /Action /S /Launch /F (D:/附件/商品图片/1#机组.jpg) >>",
                )
                # c) 文件名含 # 且带 #page=4 锚点
                _add_uri_link(pg, 90, "file:///D:/1#楼/附件/商品图片/C#手册.pdf#page=4")
                # d) 无协议 www.* 网页链接（绝不能被篡改为本地 /Launch 或 /GoToR）
                _add_uri_link(pg, 120, "www.example.com/docs/spec.pdf")
                _add_uri_link(pg, 150, "www.company.com/banner.jpg")
                # e) 间接 /A 与间接 /F Filespec 对象
                f_xref = doc.get_new_xref()
                doc.update_object(
                    f_xref,
                    "<< /Type /Filespec /F (C:/old/附件/商品图片/间接图.png) >>",
                )
                a_xref = doc.get_new_xref()
                doc.update_object(
                    a_xref,
                    f"<< /Type /Action /S /Launch /F {f_xref} 0 R >>",
                )
                pg.insert_link({"kind": fitz.LINK_URI, "from": fitz.Rect(40, 180, 360, 198), "uri": "http://placeholder.invalid"})
                doc.xref_set_key(pg.annot_xrefs()[-1][0], "A", f"{a_xref} 0 R")
                # f) Excel 公式注入防御测试：以 = 开头的危险路径文本
                _add_raw_action_link(
                    doc, pg, 210,
                    "<< /Type /Action /S /Launch /F (=cmd|' /C calc'!A0/附件/商品图片/设备.jpg) >>",
                )
                doc.save(str(pdf_path))

            # 只读扫描绝不可调用 TemporaryDirectory 在目标目录写任何临时文件夹
            with patch.object(
                core_pdf_link_fix.tempfile,
                "TemporaryDirectory",
                side_effect=AssertionError("dry_run 不应创建临时目录"),
            ):
                scan = core_pdf_link_fix.scan_pdf_links(str(pdf_path), target_folder="附件/商品图片")
            self.assertEqual(scan["status"], "success", scan)
            self.assertEqual(scan["data"]["summary"]["web_skipped"], 2)
            self.assertEqual(scan["data"]["summary"]["fixable"], 5)

            # 正式修复（多级 target_folder="附件/商品图片" + 导出 Excel 报告）
            res = core_pdf_link_fix.run_pdf_link_fix(
                str(pdf_path), target_folder="附件/商品图片", export_report=True
            )
            self.assertEqual(res["status"], "success", res)
            self.assertEqual(res["data"]["summary"]["fixed"], 5)
            self.assertEqual(res["data"]["summary"]["web_skipped"], 2)

            out_pdf = Path(res["data"]["output_path"])
            with fitz.open(str(out_pdf)) as out_d:
                annots = [ax[0] for ax in out_d[0].annot_xrefs() if ax[1] == 1]
                self.assertEqual(out_d.xref_get_key(annots[0], "A/F/UF"), ("string", "附件/商品图片/设备.jpg"))
                self.assertEqual(out_d.xref_get_key(annots[1], "A/F/UF"), ("string", "附件/商品图片/1#机组.jpg"))
                self.assertEqual(out_d.xref_get_key(annots[2], "A/S"), ("name", "/GoToR"))
                self.assertEqual(out_d.xref_get_key(annots[2], "A/F/UF"), ("string", "附件/商品图片/C#手册.pdf"))
                self.assertEqual(out_d.xref_get_key(annots[2], "A/D"), ("array", "[3/Fit]"))
                # www.* 仍保持 /URI 原样未改
                self.assertEqual(out_d.xref_get_key(annots[3], "A/S"), ("name", "/URI"))
                self.assertEqual(out_d.xref_get_key(annots[3], "A/URI"), ("string", "www.example.com/docs/spec.pdf"))
                self.assertEqual(out_d.xref_get_key(annots[4], "A/S"), ("name", "/URI"))
                # 间接对象已成功重写
                self.assertEqual(out_d.xref_get_key(annots[5], "A/F/UF"), ("string", "附件/商品图片/间接图.png"))

            # 验证 Excel 报告无公式单元格（data_type 必须为字符串 's'）
            rep_path = Path(res["data"]["report_path"])
            wb = openpyxl.load_workbook(str(rep_path))
            try:
                ws = wb.active
                for r in range(2, ws.max_row + 1):
                    cell = ws.cell(r, 5)
                    self.assertNotEqual(cell.data_type, "f")
                    if cell.value and "cmd" in str(cell.value):
                        self.assertTrue(str(cell.value).startswith("'="))
            finally:
                wb.close()

            # target_folder="" 同级目录模式
            (root / "同级图.jpg").write_bytes(b"x")
            flat_pdf = root / "同级测试.pdf"
            with fitz.open() as d:
                pg = d.new_page()
                _add_uri_link(pg, 40, "file:///C:/Users/me/Desktop/同级图.jpg")
                d.save(str(flat_pdf))
            r_flat = core_pdf_link_fix.run_pdf_link_fix(str(flat_pdf), target_folder="")
            self.assertEqual(r_flat["status"], "success", r_flat)
            with fitz.open(r_flat["data"]["output_path"]) as fd:
                xr = fd[0].annot_xrefs()[0][0]
                self.assertEqual(fd.xref_get_key(xr, "A/F/UF"), ("string", "同级图.jpg"))

    def test_pipeline_pdflinkfix_preserves_external_links_across_pdf2img_img2pdf(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            att = root / "商品图片"
            att.mkdir()
            (att / "详图.jpg").write_bytes(b"1")
            (att / "证书.pdf").write_bytes(b"%PDF-1.4")

            src_pdf = root / "跨转图外链.pdf"
            with fitz.open() as d:
                pg = d.new_page(width=400, height=500)
                pg.insert_text((50, 50), "Tender Page", fontsize=12)
                _add_uri_link(pg, 80, "file:///C:/Users/me/商品图片/详图.jpg")
                _add_uri_link(pg, 120, "file:///C:/Users/me/商品图片/证书.pdf#page=2")
                d.save(str(src_pdf))

            r = core_pipeline.run_pipeline(
                [str(src_pdf)],
                ["pdflinkfix", "pdf2img", "img2pdf"],
                {"linkfix_folder": "商品图片", "p2i_edge": 800, "p2i_quality": 85},
            )
            self.assertEqual(r["status"], "success", r)
            out_pdf = Path(r["data"]["output_path"])
            self.assertTrue(out_pdf.is_file())
            with fitz.open(str(out_pdf)) as out_d:
                annots = [ax[0] for ax in out_d[0].annot_xrefs() if ax[1] == 1]
                self.assertEqual(len(annots), 2)
                self.assertEqual(out_d.xref_get_key(annots[0], "A/S"), ("name", "/Launch"))
                self.assertEqual(out_d.xref_get_key(annots[0], "A/F/UF"), ("string", "商品图片/详图.jpg"))
                self.assertEqual(out_d.xref_get_key(annots[1], "A/S"), ("name", "/GoToR"))
                self.assertEqual(out_d.xref_get_key(annots[1], "A/F/UF"), ("string", "商品图片/证书.pdf"))
                self.assertEqual(out_d.xref_get_key(annots[1], "A/D"), ("array", "[1/Fit]"))

    def test_v262_api_packaging_and_frontend_contracts(self):
        self.assertEqual(app_api.APP_VERSION, "2.8.0")
        self.assertEqual(build_modern.APP_VERSION, "2.8.0")
        self.assertEqual(app_api.LAZY_MODULE_MAP.get("scan_pdf_links"), "core_pdf_link_fix")
        self.assertEqual(app_api.LAZY_MODULE_MAP.get("run_pdf_link_fix"), "core_pdf_link_fix")
        self.assertIn("scan_pdf_links", app_api.EXCLUSIVE_TASKS)
        self.assertIn("pdflinkfix", core_pipeline.SUPPORTED_PIPELINE_STEPS)

        root_dir = Path(__file__).resolve().parent.parent
        build_src = (root_dir / "build_modern.py").read_text(encoding="utf-8")
        self.assertIn("--hidden-import=core_pdf_link_fix", build_src)

        html = (root_dir / "web" / "index.html").read_text(encoding="utf-8")
        js = (root_dir / "web" / "script.js").read_text(encoding="utf-8")
        self.assertIn('id="view-pdflinkfix"', html)
        self.assertIn('data-view="pdflinkfix"', html)
        self.assertIn('data-step="pdflinkfix"', html)
        self.assertIn("v2.8.0", html)
        self.assertIn("25 工具", html)
        self.assertIn("scanPdfLinksPreview", js)
        self.assertIn("run_pdf_link_fix", js)
        self.assertIn("25 工具", js)


if __name__ == "__main__":
    unittest.main()
