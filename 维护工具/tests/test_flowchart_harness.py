# -*- coding: utf-8 -*-
"""流程图制作 Harness · 自动化测试套件（v2.1.1）。

运行：
  python -B -X utf8 -m unittest discover -s 维护工具/tests -v
"""
from __future__ import annotations

import json
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

TOOLS_DIR = Path(__file__).resolve().parent.parent
ROOT = TOOLS_DIR.parent
sys.path.insert(0, str(TOOLS_DIR))

import build_data as bd  # noqa: E402
import check_pptx as cp  # noqa: E402
import pptx_builder_kit as kit  # noqa: E402
import render_preview as rp  # noqa: E402
import self_check as sc  # noqa: E402


EMU = 360_000


def _make_minimal_pptx(
    path: Path,
    *,
    width_cm: float = 21.0,
    height_cm: float = 29.7,
    bg_hex: str | None = "FCFBF8",
    shapes_xml: str = "",
    extra_parts: dict[str, bytes] | None = None,
) -> Path:
    """用纯标准库 zipfile + OpenXML 生成最小合法 .pptx 测试样本。"""
    cx = int(round(width_cm * EMU))
    cy = int(round(height_cm * EMU))
    bg_block = (
        f'<p:bg><p:bgPr><a:solidFill><a:srgbClr val="{bg_hex}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
        if bg_hex
        else ""
    )
    pres_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        f'<p:sldSz cx="{cx}" cy="{cy}"/>'
        "</p:presentation>"
    )
    slide_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        f"<p:cSld>{bg_block}<p:spTree>"
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
        '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        f"{shapes_xml}"
        "</p:spTree></p:cSld></p:sld>"
    )
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("ppt/presentation.xml", pres_xml.encode("utf-8"))
        zf.writestr("ppt/slides/slide1.xml", slide_xml.encode("utf-8"))
        if extra_parts:
            for name, content in extra_parts.items():
                zf.writestr(name, content)
    return path


def _sp_xml(
    sid: int,
    name: str,
    x: float,
    y: float,
    w: float,
    h: float,
    text: str,
    *,
    fill: str = "E4E9EA",
    stroke: str = "345366",
    font_pt: float = 11.0,
    font_name: str = "Microsoft YaHei",
    vert: str | None = None,
    grad: bool = False,
    sp3d: bool = False,
    prst: str = "roundRect",
) -> str:
    sz = int(round(font_pt * 100))
    fill_block = (
        '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="E4E9EA"/></a:gs></a:gsLst></a:gradFill>'
        if grad
        else f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>'
    )
    sp3d_block = "<a:sp3d/>" if sp3d else ""
    vert_attr = f' vert="{vert}"' if vert else ""
    paras = "".join(
        f'<a:p><a:r><a:rPr lang="zh-CN" sz="{sz}"><a:solidFill><a:srgbClr val="374151"/></a:solidFill>'
        f'<a:latin typeface="{font_name}"/><a:ea typeface="{font_name}"/></a:rPr>'
        f"<a:t>{line}</a:t></a:r></a:p>"
        for line in text.split("\n")
    )
    return (
        f'<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="{name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        f"<p:spPr><a:xfrm><a:off x=\"{int(x*EMU)}\" y=\"{int(y*EMU)}\"/><a:ext cx=\"{int(w*EMU)}\" cy=\"{int(h*EMU)}\"/></a:xfrm>"
        f'<a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>{fill_block}'
        f'<a:ln w="15875"><a:solidFill><a:srgbClr val="{stroke}"/></a:solidFill></a:ln>{sp3d_block}</p:spPr>'
        f"<p:txBody><a:bodyPr{vert_attr}/><a:lstStyle/>{paras}</p:txBody></p:sp>"
    )


def _cxn_xml(
    sid: int,
    name: str,
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    st_id: int | None = 2,
    end_id: int | None = 3,
    arrow: bool = True,
) -> str:
    st_xml = f'<a:stCxn id="{st_id}" idx="2"/>' if st_id is not None else ""
    end_xml = f'<a:endCxn id="{end_id}" idx="0"/>' if end_id is not None else ""
    arr_xml = '<a:tailEnd type="triangle" w="med" len="med"/>' if arrow else ""
    return (
        f'<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="{sid}" name="{name}"/>'
        f"<p:cNvCxnSpPr>{st_xml}{end_xml}</p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>"
        f"<p:spPr><a:xfrm><a:off x=\"{int(x*EMU)}\" y=\"{int(y*EMU)}\"/><a:ext cx=\"{int(w*EMU)}\" cy=\"{int(h*EMU)}\"/></a:xfrm>"
        f'<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>'
        f'<a:ln w="15875"><a:solidFill><a:srgbClr val="345366"/></a:solidFill>{arr_xml}</a:ln>'
        "</p:spPr></p:cxnSp>"
    )


class TestHarnessIntegrity(unittest.TestCase):
    def test_self_check_passes(self):
        res = sc.run_self_check(check_upstream=True)
        self.assertTrue(res["ok"], f"self_check failed: {res['issues']}")
        self.assertEqual(res["stats"]["styles"], 18)
        self.assertEqual(res["stats"]["palettes"], 30)
        self.assertEqual(res["stats"]["roleColors"], 7)

    def test_viewer_html_fixes_present(self):
        html = (ROOT / "可视化浏览.html").read_text(encoding="utf-8")
        self.assertIn("color-scheme:dark", html)
        self.assertIn("color-scheme:light", html)
        self.assertIn("animation:dashFlow", html)
        self.assertNotIn("flowDash", html)
        self.assertIn("人民币·真实数据奶白版", html)
        self.assertIn("#FCFBF8", html)
        self.assertIn("信息密度", html)
        self.assertIn("闭环靠首末框文字呼应完成", html)
        self.assertIn("canvasHintForPurpose", html)

    def test_palette_overview_svg_exists_and_valid(self):
        svg = (ROOT / "参考资料" / "配色参考" / "30套精选配色总览.svg").read_text(encoding="utf-8")
        self.assertTrue(svg.startswith("<svg "))
        for no in ("P01", "P19", "P20", "P30"):
            self.assertIn(no, svg)

    def test_kit_palette_role_colors_and_font_math(self):
        p01 = kit.load_palette("P01")
        self.assertEqual(p01["no"], "P01")
        self.assertEqual(p01["paper"], "#FCFBF8")
        self.assertEqual(p01["text"], "#374151")
        self.assertIn("奶白", p01["name"])
        rc = kit.load_role_colors()
        self.assertEqual(rc["inhibit"], "#FFCDD2")
        self.assertEqual(rc["activate"], "#C8E6C9")
        self.assertAlmostEqual(kit.effective_font_pt(12.0, 29.7, 17.5), 7.07, places=2)
        self.assertAlmostEqual(kit.effective_font_pt(11.0, 21.0, 21.0), 11.0, places=2)
        self.assertGreaterEqual(kit.effective_font_pt(kit.required_ppt_pt(10.0, 21.0, 16.0), 21.0, 16.0), 10.0)
        self.assertGreater(kit.estimate_text_height_cm("单细胞转录组与空间转录组整合解析", 4.0, 12.0), 1.0)


class TestCheckPptxEngine(unittest.TestCase):
    def test_clean_a4_flowchart_passes_all_checks(self):
        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / "clean.pptx"
            shapes = (
                _sp_xml(2, "S01_根节点", 5.0, 1.5, 11.0, 1.6, "提出科学假说", fill="CDD6DB")
                + _sp_xml(3, "S02_细胞模型", 2.0, 5.0, 7.5, 1.6, "细胞表型与通路验证", fill="E4E9EA")
                + _sp_xml(4, "S02_动物模型", 11.5, 5.0, 7.5, 1.6, "动物造模与药效评价", fill="E0E8E3")
                + _sp_xml(5, "S03_总结论", 5.0, 9.0, 11.0, 1.8, "验证假说并揭示机制", fill="EBD6D6", stroke="674C58")
                + _cxn_xml(6, "C01_根到细胞", 6.0, 3.1, 0.2, 1.9, st_id=2, end_id=3)
                + _cxn_xml(7, "C02_根到动物", 14.0, 3.1, 0.2, 1.9, st_id=2, end_id=4)
                + _cxn_xml(8, "C03_细胞到结论", 6.0, 6.6, 0.2, 2.4, st_id=3, end_id=5)
                + _cxn_xml(9, "C04_动物到结论", 14.0, 6.6, 0.2, 2.4, st_id=4, end_id=5)
            )
            _make_minimal_pptx(p, shapes_xml=shapes)
            res = cp.inspect_pptx(p, style="式1", palette="P01", target_width_cm=21.0)
            self.assertTrue(res["passed"], cp.format_report(res))
            self.assertEqual(res["vetoFailCount"], 0)
            self.assertEqual(res["warnCount"], 0)
            self.assertEqual(res["summary"]["redFocusBoxes"], 1)

    def test_reddish_detection_covers_soft_palettes_and_role_red(self):
        for hx in ("#EBD6D6", "#E2CCCF", "#E0CDCA", "#E2CECD", "#E0CDD3", "#E6D1CE", "#FFCDD2"):
            self.assertTrue(cp.is_reddish(hx), f"应识别柔化红重点色 {hx}")
        for non_red in ("#FCFBF8", "#E4E4E4", "#E4E9EA", "#E0E8E3", "#F0EADF", "#F8DECC", "#FFF2AE"):
            self.assertFalse(cp.is_reddish(non_red), f"不应误判非红色 {non_red}")

    def test_v1_detects_dark_fill_and_oversized_pic(self):
        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / "v1_fail.pptx"
            pic = (
                '<p:pic><p:nvPicPr><p:cNvPr id="10" name="整页截图"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
                '<p:blipFill/><p:spPr><a:xfrm><a:off x="0" y="0"/>'
                f'<a:ext cx="{int(20*EMU)}" cy="{int(26*EMU)}"/></a:xfrm></p:spPr></p:pic>'
            )
            shapes = _sp_xml(2, "深底块", 2.0, 2.0, 8.0, 3.0, "黑底标题", fill="111827") + pic
            _make_minimal_pptx(p, shapes_xml=shapes)
            res = cp.inspect_pptx(p)
            self.assertFalse(res["passed"])
            v1 = next(c for c in res["checks"] if c["id"] == "V1")
            self.assertEqual(v1["status"], "FAIL")
            self.assertGreaterEqual(len(v1["evidence"]), 2)

    def test_v2_detects_vertical_long_text(self):
        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / "v2_fail.pptx"
            shapes = _sp_xml(2, "S01_竖排长文", 2.0, 2.0, 1.2, 8.0, "这是一段超过四个字的竖排长文内容", vert="eaVert")
            _make_minimal_pptx(p, shapes_xml=shapes)
            res = cp.inspect_pptx(p)
            v2 = next(c for c in res["checks"] if c["id"] == "V2")
            self.assertEqual(v2["status"], "FAIL")

    def test_v3_detects_detached_connector_and_missing_arrow(self):
        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / "v3_fail.pptx"
            shapes = (
                _sp_xml(2, "S01_起点", 2.0, 2.0, 5.0, 1.5, "起始节点")
                + _sp_xml(3, "S02_终点", 2.0, 6.0, 5.0, 1.5, "结束节点")
                + _cxn_xml(4, "C01_悬空线", 4.5, 3.5, 0.1, 2.5, st_id=None, end_id=None, arrow=False)
            )
            _make_minimal_pptx(p, shapes_xml=shapes)
            res = cp.inspect_pptx(p)
            v3 = next(c for c in res["checks"] if c["id"] == "V3")
            self.assertEqual(v3["status"], "FAIL")

    def test_v3_fails_when_only_loose_line_shapes_exist(self):
        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / "v3_loose_line.pptx"
            shapes = (
                _sp_xml(2, "S01_节点A", 2.0, 2.0, 5.0, 1.5, "节点A")
                + _sp_xml(3, "S02_节点B", 2.0, 6.0, 5.0, 1.5, "节点B")
                + _sp_xml(4, "S03_节点C", 9.0, 6.0, 5.0, 1.5, "节点C")
                + _sp_xml(5, "L01_普通直线", 4.5, 3.5, 0.1, 2.5, "", prst="line")
            )
            _make_minimal_pptx(p, shapes_xml=shapes)
            res = cp.inspect_pptx(p)
            v3 = next(c for c in res["checks"] if c["id"] == "V3")
            self.assertEqual(v3["status"], "FAIL")
            self.assertFalse(res["passed"])

    def test_v4_detects_grad_3d_and_smartart(self):
        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / "v4_fail.pptx"
            shapes = _sp_xml(2, "S01_渐变3D", 2.0, 2.0, 6.0, 1.6, "炫酷立体框", grad=True, sp3d=True)
            _make_minimal_pptx(p, shapes_xml=shapes, extra_parts={"ppt/diagrams/data1.xml": b"<dgm/>"})
            res = cp.inspect_pptx(p)
            v4 = next(c for c in res["checks"] if c["id"] == "V4")
            self.assertEqual(v4["status"], "FAIL")
            self.assertGreaterEqual(len(v4["evidence"]), 3)

    def test_v5_detects_prose_and_height_overflow(self):
        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / "v5_fail.pptx"
            long_text = "本研究采用多中心前瞻性队列收集患者外周血样本，随后进行单细胞转录组测序、蛋白免疫印迹与实时荧光定量PCR实验以全面验证下游信号通路的调控机制。"
            shapes = (
                _sp_xml(2, "S01_长文框", 2.0, 2.0, 14.0, 3.0, long_text)
                + _sp_xml(3, "S02_矮框多字", 2.0, 6.5, 3.2, 0.7, "免疫荧光共定位与蛋白互作验证", font_pt=12.0)
            )
            _make_minimal_pptx(p, shapes_xml=shapes)
            res = cp.inspect_pptx(p)
            v5 = next(c for c in res["checks"] if c["id"] == "V5")
            self.assertEqual(v5["status"], "FAIL")
            self.assertTrue(any("溢出" in ev for ev in v5["evidence"]))

    def test_q7_detects_oob_small_font_overlap_and_group_oob(self):
        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / "q7_fail.pptx"
            grp = (
                '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="20" name="G01_右移分组"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                f'<p:grpSpPr><a:xfrm><a:off x="{int(17*EMU)}" y="{int(12*EMU)}"/><a:ext cx="{int(6*EMU)}" cy="{int(3*EMU)}"/>'
                f'<a:chOff x="0" y="0"/><a:chExt cx="{int(6*EMU)}" cy="{int(3*EMU)}"/></a:xfrm></p:grpSpPr>'
                + _sp_xml(21, "S03_组内越界", 1.0, 0.5, 4.5, 1.5, "组内越界框", font_pt=14.0)
                + "</p:grpSp>"
            )
            shapes = (
                _sp_xml(2, "S01_碰撞框A", 2.0, 2.0, 6.0, 2.0, "节点A", font_pt=11.0)
                + _sp_xml(3, "S02_碰撞框B", 5.0, 2.5, 6.0, 2.0, "节点B", font_pt=11.0)
                + grp
            )
            _make_minimal_pptx(p, width_cm=21.0, height_cm=29.7, shapes_xml=shapes)
            res = cp.inspect_pptx(p, target_width_cm=15.0)
            q7 = next(c for c in res["checks"] if c["id"] == "Q7")
            self.assertEqual(q7["status"], "FAIL")
            self.assertTrue(any("组内越界" in ev and "超出" in ev for ev in q7["evidence"]))
            self.assertTrue(any("重叠" in ev for ev in q7["evidence"]))
            self.assertTrue(any("< 10pt" in ev for ev in q7["evidence"]))

    def test_end_to_end_kit_to_checker_and_preview(self):
        try:
            import pptx  # noqa: F401
        except ImportError:
            self.skipTest("python-pptx 未安装，跳过端到端生成测试")

        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / "e2e_flowchart.pptx"
            cv = kit.FlowchartCanvas(width_cm=21.0, height_cm=29.7, palette_no="P01", target_width_cm=16.0)
            cv.add_dashed_group(1.5, 4.4, 18.0, 5.2, "模块一：双轨验证", name="M1", tag_w_cm=5.2)
            n1 = cv.add_node(4.5, 1.2, 12.0, 1.6, "科学假说：靶标 A 调控通路 B", role="title", name="S01_假说", bold=True)
            n2 = cv.add_node(2.2, 5.6, 7.2, 1.8, "细胞功能与通路验证", role="body", name="S02_细胞")
            n3 = cv.add_node(11.6, 5.6, 7.2, 1.8, "动物造模与干预评价", role="activate", name="S02_动物")
            cv.add_busbar(2.5, 10.8, 16.0, label="高脂饮食干预 12 周", name="B01_母线", label_w_cm=6.4)
            n4 = cv.add_node(4.5, 12.2, 12.0, 1.8, "验证靶标 A 调控机制结论", role="focus", name="S03_结论", bold=True)
            cv.connect(n1, n2, label="← WB / qPCR", name="C01_根到细胞", label_offset_cm=(-1.2, -0.95))
            cv.connect(n1, n3, label="尾静脉注射 →", name="C02_根到动物", label_offset_cm=(0.6, -0.95))
            cv.connect(n2, n4, name="C03_细胞到结论")
            cv.connect(n3, n4, name="C04_动物到结论")
            cv.add_legend_footer(15.2, "缩写：WB，蛋白免疫印迹；qPCR，定量聚合酶链反应。")
            cv.save(p)

            # 1) 验证 XML 含东亚字体 <a:ea> 且无默认投影
            with zipfile.ZipFile(p) as zf:
                sxml = ET.fromstring(zf.read("ppt/slides/slide1.xml"))
            eas = sxml.findall(".//a:ea", cp.NS)
            self.assertGreaterEqual(len(eas), 5, "缺少东亚字体 <a:ea> 节点")
            self.assertTrue(all(el.attrib.get("typeface") == "Microsoft YaHei" for el in eas))

            # 2) 验证 check_pptx 在 target_width_cm=16.0 下 0 FAIL 0 WARN
            res = cp.inspect_pptx(p, style="式1", palette="P01", target_width_cm=16.0)
            self.assertTrue(res["passed"], cp.format_report(res))
            self.assertEqual(res["vetoFailCount"], 0, cp.format_report(res))
            self.assertEqual(res["warnCount"], 0, cp.format_report(res))
            self.assertEqual(res["summary"]["redFocusBoxes"], 1)

            # 3) 若本机装有 LibreOffice，验证 PDF/PNG 预览导出成功
            if rp._find_soffice():
                prev = rp.render_preview(p, out_dir=Path(td) / "prev", dpi=120, engine="libreoffice")
                self.assertTrue(prev["pdf"] and Path(prev["pdf"]).exists())
                self.assertGreaterEqual(len(prev["pngs"]), 1)
                self.assertTrue(Path(prev["pngs"][0]).exists())


if __name__ == "__main__":
    unittest.main()
