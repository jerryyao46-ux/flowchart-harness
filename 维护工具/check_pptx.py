# -*- coding: utf-8 -*-
"""流程图制作 Harness · 零依赖 PPTX 九项自检机检引擎（v2.1.1）。

纯 Python 3.10+ 标准库实现（直接解析 .pptx OpenXML zip，不依赖 python-pptx 或 PowerPoint）。
对应《流程图制作.md》第 5 步交付前自检：
  - V1–V5：5 项一票否决（黑底/整页大图、竖排长文、连线未附着/缺箭头、3D/渐变/SmartArt、塞长文/超框）
  - Q6–Q9：4 项质量检查（色相与唯一红、画布尺寸/等效字号≥10pt/越界/节点碰撞与文本溢出、命名与可维护性、交付清单摘要）

用法：
  python 维护工具/check_pptx.py 你的技术路线图.pptx
  python 维护工具/check_pptx.py 你的技术路线图.pptx --style 式1 --palette P01 --target-width-cm 16.0
  python 维护工具/check_pptx.py 你的技术路线图.pptx --json
"""
from __future__ import annotations

import argparse
import colorsys
import json
import math
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

EMU_PER_CM = 360_000.0
PT_TO_CM = 2.54 / 72.0
NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}

SINGLE_FLOW_STYLES = {"式1", "式2", "式3", "式4"}
STANDARD_16_9_SIZES = ((33.87, 19.05), (25.40, 14.29))


def hex_to_rgb(h: str) -> tuple[int, int, int]:
    h = h.strip().lstrip("#")
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def rel_lum(h: str) -> float:
    def ch(v: int) -> float:
        s = v / 255.0
        return s / 12.92 if s <= 0.03928 else ((s + 0.055) / 1.055) ** 2.4

    r, g, b = hex_to_rgb(h)
    return 0.2126 * ch(r) + 0.7152 * ch(g) + 0.0722 * ch(b)


def rgb_hue_bucket(h: str) -> str | None:
    """将非中性色归入 12 色相桶，忽略低饱和中性灰白黑。"""
    r, g, b = [c / 255.0 for c in hex_to_rgb(h)]
    hue, lit, sat = colorsys.rgb_to_hls(r, g, b)
    if sat < 0.10 or lit > 0.96 or lit < 0.12:
        return None
    bucket = int(((hue * 360.0 + 15.0) % 360.0) // 30.0)
    names = [
        "红", "橙", "黄", "黄绿", "绿", "青绿",
        "青", "天蓝", "蓝", "靛紫", "紫", "玫红",
    ]
    return names[bucket]


def is_reddish(h: str) -> bool:
    """识别红色 / 柔化浅红 / 玫红重点底（兼容 P01–P19 柔化浅红及 E 类 #FFCDD2）。"""
    r, g, b = hex_to_rgb(h)
    hue, lit, sat = colorsys.rgb_to_hls(r / 255.0, g / 255.0, b / 255.0)
    deg = hue * 360.0
    in_red_hue = (deg <= 16.0 or deg >= 332.0)
    return in_red_hue and sat >= 0.14 and 0.12 <= lit <= 0.94 and (r - g) >= 14 and r >= b


def _find_srgb(elem: ET.Element | None) -> str | None:
    if elem is None:
        return None
    clr = elem.find(".//a:srgbClr", NS)
    if clr is not None and clr.attrib.get("val"):
        val = clr.attrib["val"].strip().upper()
        if re.fullmatch(r"[0-9A-F]{6}", val):
            return f"#{val}"
    return None


def _read_raw_xfrm_emu(elem: ET.Element, is_group: bool = False) -> dict[str, float] | None:
    xfrm = elem.find("p:grpSpPr/a:xfrm", NS) if is_group else elem.find("p:spPr/a:xfrm", NS)
    if xfrm is None:
        xfrm = elem.find(".//a:xfrm", NS)
    if xfrm is None:
        return None
    off = xfrm.find("a:off", NS)
    ext = xfrm.find("a:ext", NS)
    if off is None or ext is None:
        return None
    try:
        res: dict[str, float] = {
            "x": float(int(off.attrib.get("x", "0"))),
            "y": float(int(off.attrib.get("y", "0"))),
            "cx": float(int(ext.attrib.get("cx", "0"))),
            "cy": float(int(ext.attrib.get("cy", "0"))),
        }
        if is_group:
            ch_off = xfrm.find("a:chOff", NS)
            ch_ext = xfrm.find("a:chExt", NS)
            if ch_off is not None and ch_ext is not None:
                res["chx"] = float(int(ch_off.attrib.get("x", "0")))
                res["chy"] = float(int(ch_off.attrib.get("y", "0")))
                res["chcx"] = float(int(ch_ext.attrib.get("cx", "0")))
                res["chcy"] = float(int(ch_ext.attrib.get("cy", "0")))
        return res
    except ValueError:
        return None


def _compose_group_transform(
    parent_tf: tuple[float, float, float, float],
    grp_raw: dict[str, float] | None,
) -> tuple[float, float, float, float]:
    """将父级仿射变换 (ox, oy, sx, sy) 与当前 grpSp 变换合成为子元素到幻灯片 EMU 的映射。"""
    pox, poy, psx, psy = parent_tf
    if not grp_raw or grp_raw.get("chcx", 0.0) <= 0.0 or grp_raw.get("chcy", 0.0) <= 0.0:
        return parent_tf
    gx = pox + grp_raw["x"] * psx
    gy = poy + grp_raw["y"] * psy
    gsx = psx * (grp_raw["cx"] / grp_raw["chcx"])
    gsy = psy * (grp_raw["cy"] / grp_raw["chcy"])
    ox = gx - grp_raw["chx"] * gsx
    oy = gy - grp_raw["chy"] * gsy
    return (ox, oy, gsx, gsy)


def _get_abs_box_cm(
    elem: ET.Element,
    tf: tuple[float, float, float, float],
) -> tuple[float, float, float, float] | None:
    raw = _read_raw_xfrm_emu(elem, is_group=False)
    if raw is None:
        return None
    ox, oy, sx, sy = tf
    x = (ox + raw["x"] * sx) / EMU_PER_CM
    y = (oy + raw["y"] * sy) / EMU_PER_CM
    w = (raw["cx"] * sx) / EMU_PER_CM
    h = (raw["cy"] * sy) / EMU_PER_CM
    return (x, y, w, h)


def _extract_rpr_meta(rpr: ET.Element | None) -> tuple[float | None, set[str], str | None]:
    if rpr is None:
        return None, set(), None
    pt = None
    if rpr.attrib.get("sz"):
        try:
            pt = int(rpr.attrib["sz"]) / 100.0
        except ValueError:
            pass
    fonts: set[str] = set()
    for ftag in ("a:ea", "a:latin"):
        fe = rpr.find(ftag, NS)
        if fe is not None and fe.attrib.get("typeface"):
            fonts.add(fe.attrib["typeface"])
    tc = _find_srgb(rpr.find("a:solidFill", NS))
    return pt, fonts, tc


def _extract_text_info(sp: ET.Element) -> dict[str, Any]:
    tx = sp.find("p:txBody", NS)
    if tx is None:
        return {
            "text": "",
            "lines": [],
            "min_pt": None,
            "max_pt": None,
            "fonts": [],
            "text_colors": [],
            "vert": None,
            "pad_x_cm": 0.32,
            "pad_y_cm": 0.20,
        }
    body_pr = tx.find("a:bodyPr", NS)
    vert = body_pr.attrib.get("vert") if body_pr is not None else None
    l_ins = int(body_pr.attrib.get("lIns", "91440")) / EMU_PER_CM if body_pr is not None else 0.25
    r_ins = int(body_pr.attrib.get("rIns", "91440")) / EMU_PER_CM if body_pr is not None else 0.25
    t_ins = int(body_pr.attrib.get("tIns", "45720")) / EMU_PER_CM if body_pr is not None else 0.13
    b_ins = int(body_pr.attrib.get("bIns", "45720")) / EMU_PER_CM if body_pr is not None else 0.13

    lst_def_pt, lst_def_fonts, lst_def_tc = _extract_rpr_meta(tx.find("a:lstStyle/a:lvl1pPr/a:defRPr", NS))

    lines: list[str] = []
    pts: list[float] = []
    fonts: set[str] = set()
    tcolors: set[str] = set()

    for p in tx.findall("a:p", NS):
        p_def_pt, p_def_fonts, p_def_tc = _extract_rpr_meta(p.find("a:pPr/a:defRPr", NS))
        p_parts: list[str] = []
        for child in p:
            tag = child.tag.split("}")[-1]
            if tag == "r":
                t_el = child.find("a:t", NS)
                run_txt = t_el.text if (t_el is not None and t_el.text) else ""
                if run_txt:
                    p_parts.append(run_txt)
                if run_txt.strip():
                    rpt, rfonts, rtc = _extract_rpr_meta(child.find("a:rPr", NS))
                    eff_pt = rpt if rpt is not None else (p_def_pt if p_def_pt is not None else lst_def_pt)
                    if eff_pt is not None:
                        pts.append(eff_pt)
                    fonts.update(rfonts or p_def_fonts or lst_def_fonts)
                    eff_tc = rtc or p_def_tc or lst_def_tc
                    if eff_tc:
                        tcolors.add(eff_tc)
            elif tag == "br":
                p_parts.append("\n")
        joined = "".join(p_parts)
        for seg in joined.split("\n"):
            s = seg.strip()
            if s:
                lines.append(s)

    return {
        "text": "\n".join(lines),
        "lines": lines,
        "min_pt": min(pts) if pts else None,
        "max_pt": max(pts) if pts else None,
        "fonts": sorted(fonts),
        "text_colors": sorted(tcolors),
        "vert": vert,
        "pad_x_cm": l_ins + r_ins,
        "pad_y_cm": t_ins + b_ins,
    }


def _estimate_needed_height_cm(text: str, w_cm: float, font_pt: float, pad_x_cm: float, pad_y_cm: float) -> float:
    usable_w = max(w_cm - pad_x_cm, 0.35)
    em_cm = font_pt * PT_TO_CM
    total_lines = 0
    for para in text.split("\n"):
        if not para.strip():
            continue
        cur_w = 0.0
        lines_in_para = 1
        for ch in para:
            cw = (0.56 if ord(ch) < 128 else 1.02) * em_cm
            if cur_w + cw > usable_w and cur_w > 0:
                lines_in_para += 1
                cur_w = cw
            else:
                cur_w += cw
        total_lines += lines_in_para
    return total_lines * em_cm * 1.22 + pad_y_cm


def _iter_slide_elements(parent: ET.Element, tf: tuple[float, float, float, float] = (0.0, 0.0, 1.0, 1.0)):
    """递归遍历普通形状、连接符与图片，精确维护分组 p:grpSp 的仿射坐标映射。"""
    for child in parent:
        tag = child.tag.split("}")[-1]
        if tag in ("sp", "cxnSp", "pic"):
            yield tag, child, tf
        elif tag == "grpSp":
            grp_raw = _read_raw_xfrm_emu(child, is_group=True)
            child_tf = _compose_group_transform(tf, grp_raw)
            yield from _iter_slide_elements(child, child_tf)


def _load_palette_hexes(palette_no: str | None) -> tuple[set[str] | None, set[str]]:
    if not palette_no:
        return None, set()
    data_path = Path(__file__).resolve().parent / "harness_data.json"
    if not data_path.exists():
        return None, set()
    data = json.loads(data_path.read_text(encoding="utf-8"))
    e_role_hexes = {r["hex"].upper() for r in data.get("role_colors", [])}
    for p in data.get("palettes", []):
        if p.get("no", "").upper() == palette_no.upper():
            hexes = {r["hex"].upper() for r in p.get("roles", [])}
            hexes.update({"#FFFFFF", "#374151", "#263D49", "#FCFBF8"})
            hexes.update(e_role_hexes)
            if p.get("bio") and p["bio"].get("paper"):
                hexes.add(p["bio"]["paper"].upper())
            focus_hexes = {
                r["hex"].upper()
                for r in p.get("roles", [])
                if r.get("role", "").startswith("少量重点") and is_reddish(r["hex"])
            }
            return hexes, focus_hexes
    return None, set()


def _detect_overlaps(rects: list[dict[str, Any]]) -> list[str]:
    """检测实体内容框 / 文本标签之间的明显重叠遮挡（排除合理微碰边与同组胶囊标题）。"""
    overlaps: list[str] = []
    n = len(rects)
    for i in range(n):
        a = rects[i]
        ax1, ay1, aw, ah = a["box"]
        ax2, ay2 = ax1 + aw, ay1 + ah
        area_a = max(aw * ah, 1e-6)
        for j in range(i + 1, n):
            b = rects[j]
            bx1, by1, bw, bh = b["box"]
            bx2, by2 = bx1 + bw, by1 + bh
            iw = min(ax2, bx2) - max(ax1, bx1)
            ih = min(ay2, by2) - max(ay1, by1)
            if iw < 0.25 or ih < 0.20:
                continue
            inter = iw * ih
            min_area = min(area_a, max(bw * bh, 1e-6))
            ratio = inter / min_area
            if ratio >= 0.18:
                overlaps.append(
                    f"{a['label']} 与 {b['label']} 重叠 {ratio*100:.0f}% ({iw:.2f}×{ih:.2f}cm)"
                )
    return overlaps


def inspect_pptx(
    pptx_path: Path,
    style: str | None = None,
    palette: str | None = None,
    target_width_cm: float | None = None,
    allow_widescreen: bool = False,
) -> dict[str, Any]:
    if not pptx_path.exists():
        raise FileNotFoundError(f"找不到 PPTX 文件: {pptx_path}")
    if not zipfile.is_zipfile(pptx_path):
        raise ValueError(f"不是有效的 PPTX (zip) 文件: {pptx_path}")

    checks: list[dict[str, Any]] = []

    def add_check(cid: str, title: str, status: str, veto: bool, detail: str, evidence: list[str] | None = None):
        checks.append({
            "id": cid,
            "title": title,
            "status": status,  # PASS | WARN | FAIL
            "veto": veto,
            "detail": detail,
            "evidence": evidence or [],
        })

    with zipfile.ZipFile(pptx_path, "r") as zf:
        names = zf.namelist()
        if "ppt/presentation.xml" not in names:
            raise ValueError("PPTX 缺少 ppt/presentation.xml")

        pres = ET.fromstring(zf.read("ppt/presentation.xml"))
        sld_sz = pres.find("p:sldSz", NS)
        if sld_sz is None:
            raise ValueError("ppt/presentation.xml 缺少 p:sldSz")
        slide_w_cm = round(int(sld_sz.attrib["cx"]) / EMU_PER_CM, 2)
        slide_h_cm = round(int(sld_sz.attrib["cy"]) / EMU_PER_CM, 2)
        slide_area = max(slide_w_cm * slide_h_cm, 0.01)
        orientation = "纵向" if slide_h_cm > slide_w_cm else ("横向" if slide_w_cm > slide_h_cm else "方形")
        scale = (target_width_cm / slide_w_cm) if (target_width_cm and slide_w_cm > 0) else 1.0

        slide_files = sorted(
            [n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)],
            key=lambda s: int(re.search(r"(\d+)\.xml$", s).group(1)),
        )
        smartart_parts = [n for n in names if n.startswith("ppt/diagrams/")]

        dark_items: list[str] = []
        oversized_pics: list[str] = []
        vertical_text_items: list[str] = []
        connector_issues: list[str] = []
        loose_line_shapes: list[str] = []
        effect_3d_grad_items: list[str] = []
        prose_boxes: list[str] = []
        overflow_boxes: list[str] = []
        oob_items: list[str] = []
        overlap_items: list[str] = []
        generic_names: list[str] = []

        total_shapes = 0
        content_boxes = 0
        total_connectors = 0
        attached_connectors = 0
        all_fonts: set[str] = set()
        all_text_colors: set[str] = set()
        fill_hexes: list[str] = []
        red_focus_boxes: list[str] = []
        body_pts: list[tuple[float, str]] = []

        allowed_pal, _ = _load_palette_hexes(palette)

        for sf in slide_files:
            s_root = ET.fromstring(zf.read(sf))
            s_tag = Path(sf).stem
            slide_rects: list[dict[str, Any]] = []

            # 背景深色检查
            bg_fill = _find_srgb(s_root.find("p:cSld/p:bg//a:solidFill", NS))
            if bg_fill and rel_lum(bg_fill) < 0.25:
                dark_items.append(f"{s_tag} 幻灯片背景深色 {bg_fill} (L={rel_lum(bg_fill):.2f})")

            sp_tree = s_root.find("p:cSld/p:spTree", NS)
            if sp_tree is None:
                continue

            for kind, elem, tf in _iter_slide_elements(sp_tree):
                if kind == "sp":
                    nv = elem.find("p:nvSpPr/p:cNvPr", NS)
                    name = nv.attrib.get("name", "") if nv is not None else ""
                elif kind == "cxnSp":
                    nv = elem.find("p:nvCxnSpPr/p:cNvPr", NS)
                    name = nv.attrib.get("name", "") if nv is not None else ""
                else:
                    nv = elem.find("p:nvPicPr/p:cNvPr", NS)
                    name = nv.attrib.get("name", "") if nv is not None else ""

                label = f"{s_tag}:{name or kind}"
                box = _get_abs_box_cm(elem, tf)

                # 越界检查
                if box is not None:
                    bx, by, bw, bh = box
                    tol = 0.08
                    if bx < -tol or by < -tol or (bx + bw) > (slide_w_cm + tol) or (by + bh) > (slide_h_cm + tol):
                        oob_items.append(
                            f"{label} ({bx:.2f},{by:.2f} {bw:.2f}x{bh:.2f}cm 超出 {slide_w_cm}x{slide_h_cm}cm)"
                        )

                if kind == "pic":
                    if box is not None:
                        ratio = (box[2] * box[3]) / slide_area
                        if ratio >= 0.55:
                            oversized_pics.append(f"{label} 占画布 {ratio*100:.0f}%（疑似整页栅格图）")
                    continue

                sp_pr = elem.find("p:spPr", NS)
                if sp_pr is not None:
                    # 3D / 渐变检查
                    if sp_pr.find("a:gradFill", NS) is not None:
                        effect_3d_grad_items.append(f"{label} 使用渐变填充 gradFill")
                    if sp_pr.find("a:sp3d", NS) is not None or sp_pr.find("a:scene3d", NS) is not None:
                        effect_3d_grad_items.append(f"{label} 使用 3D 立体效果")
                    ln = sp_pr.find("a:ln", NS)
                    if ln is not None and ln.find("a:gradFill", NS) is not None:
                        effect_3d_grad_items.append(f"{label} 连线/边框使用渐变")

                if kind == "cxnSp":
                    total_connectors += 1
                    c_nv = elem.find("p:nvCxnSpPr/p:cNvCxnSpPr", NS)
                    st = c_nv.find("a:stCxn", NS) if c_nv is not None else None
                    ed = c_nv.find("a:endCxn", NS) if c_nv is not None else None
                    is_busbar = "母线" in name or "busbar" in name.lower() or "通道" in name
                    if st is not None and ed is not None:
                        attached_connectors += 1
                    elif not is_busbar:
                        missing = []
                        if st is None:
                            missing.append("起点未附着(stCxn)")
                        if ed is None:
                            missing.append("终点未附着(endCxn)")
                        connector_issues.append(f"{label}: {'/'.join(missing)}")

                    ln = sp_pr.find("a:ln", NS) if sp_pr is not None else None
                    tail = ln.find("a:tailEnd", NS) if ln is not None else None
                    head = ln.find("a:headEnd", NS) if ln is not None else None
                    has_arrow = (
                        (tail is not None and tail.attrib.get("type", "none") != "none")
                        or (head is not None and head.attrib.get("type", "none") != "none")
                    )
                    if not has_arrow and not is_busbar:
                        connector_issues.append(f"{label}: 缺少箭头端点(tailEnd/headEnd)")
                    continue

                # 普通形状 p:sp
                total_shapes += 1
                if not name or re.fullmatch(r"(Rectangle|Rounded Rectangle|TextBox|Oval|Shape|Straight Connector)\s*\d*", name, re.I):
                    generic_names.append(label)

                prst_geom = sp_pr.find("a:prstGeom", NS) if sp_pr is not None else None
                prst = prst_geom.attrib.get("prst", "") if prst_geom is not None else ""
                if prst in ("line", "straightConnector1", "bentConnector3"):
                    loose_line_shapes.append(f"{label} 使用普通线条形状而非附着连接符 p:cxnSp")
                    continue

                solid_fill = _find_srgb(sp_pr.find("a:solidFill", NS)) if sp_pr is not None else None
                ln = sp_pr.find("a:ln", NS) if sp_pr is not None else None
                dash_el = ln.find("a:prstDash", NS) if ln is not None else None
                is_dashed_container = dash_el is not None and dash_el.attrib.get("val", "solid") != "solid"
                stroke_hex = _find_srgb(ln.find("a:solidFill", NS)) if ln is not None else None

                if solid_fill:
                    fill_hexes.append(solid_fill)
                    area_cm2 = (box[2] * box[3]) if box else 0.0
                    if rel_lum(solid_fill) < 0.18 and area_cm2 >= 2.0:
                        dark_items.append(f"{label} 深色大块填充 {solid_fill} (L={rel_lum(solid_fill):.2f}, {area_cm2:.1f}cm²)")
                    if is_reddish(solid_fill) and not is_dashed_container:
                        red_focus_boxes.append(f"{label}({solid_fill})")

                tinfo = _extract_text_info(elem)
                all_fonts.update(tinfo["fonts"])
                all_text_colors.update(tinfo["text_colors"])

                txt = tinfo["text"]
                compact_len = len(re.sub(r"\s+", "", txt))
                is_text_only = solid_fill is None and stroke_hex is None

                if tinfo["min_pt"] is not None and compact_len > 0:
                    body_pts.append((tinfo["min_pt"], f"{label}({tinfo['min_pt']}pt)"))

                # 收集用于碰撞检测的实体框与文本标签（排除虚线外框与大型背景横带）
                is_bg_band = box is not None and (box[2] * box[3]) / slide_area >= 0.20 and compact_len == 0
                if box is not None and not is_dashed_container and not is_bg_band and (not is_text_only or compact_len > 0):
                    slide_rects.append({"label": label, "box": box, "is_text_only": is_text_only})

                # 内容框统计（排除无底无框的箭头标签/图注、排除虚线外框）
                if not is_text_only and not is_dashed_container and compact_len > 0:
                    content_boxes += 1

                # V2 竖排长文检查
                if tinfo["vert"] in ("vert", "eaVert", "wordArtVert", "mongolianVert") and compact_len > 4:
                    vertical_text_items.append(f"{label} 竖排文本超过 4 字（{compact_len} 字）")
                elif box is not None and compact_len > 4:
                    _, _, bw, bh = box
                    if bw > 0 and bw < 1.5 and bh / bw >= 2.2:
                        vertical_text_items.append(f"{label} 高窄框疑似竖排断行 ({bw:.2f}x{bh:.2f}cm, {compact_len} 字)")
                if len(tinfo["lines"]) >= 5:
                    single_char_lines = sum(1 for ln_txt in tinfo["lines"] if len(ln_txt) == 1)
                    if single_char_lines >= 5:
                        vertical_text_items.append(f"{label} 含 {single_char_lines} 行单字逐行断行")

                # V5 塞长文检查（排除图注/缩写说明）
                is_legend = any(k in name for k in ("图例", "图注", "缩写", "legend", "footnote"))
                if not is_legend and not is_dashed_container and compact_len > 45:
                    prose_boxes.append(f"{label} 字数过多（{compact_len} 字，建议精简为名词短语并把方法挂箭头）")

                # 文本高度溢出估算（针对带文字的实框，留 25% 容错防误报）
                if box is not None and not is_dashed_container and compact_len > 0 and tinfo["max_pt"]:
                    need_h = _estimate_needed_height_cm(txt, box[2], tinfo["max_pt"], tinfo["pad_x_cm"], tinfo["pad_y_cm"])
                    if need_h > box[3] * 1.25 and (need_h - box[3]) >= 0.25:
                        overflow_boxes.append(
                            f"{label} 文字疑似纵向溢出（估算需 {need_h:.2f}cm > 框高 {box[3]:.2f}cm，字号 {tinfo['max_pt']}pt）"
                        )

            overlap_items.extend(_detect_overlaps(slide_rects))

        # ---------- 汇总 9 项检查 ----------
        # V1 黑底/整页大图
        v1_issues = dark_items + oversized_pics
        add_check(
            "V1",
            "无黑底/深底填充块或整页栅格图",
            "FAIL" if v1_issues else "PASS",
            True,
            "未发现深底色块或整页截图" if not v1_issues else f"发现 {len(v1_issues)} 处深底/整页大图违规",
            v1_issues,
        )

        # V2 竖排长文
        add_check(
            "V2",
            "无高窄框内竖排/逐字断行长文",
            "FAIL" if vertical_text_items else "PASS",
            True,
            "未发现竖排长文或逐字断行" if not vertical_text_items else f"发现 {len(vertical_text_items)} 处竖排/高窄断行风险",
            vertical_text_items,
        )

        # V3 连线附着与箭头（只要抓到普通线条 loose_line_shapes 就直接 FAIL）
        v3_issues = connector_issues + loose_line_shapes
        if v3_issues:
            add_check(
                "V3",
                "连线有箭头且端点附着节点",
                "FAIL",
                True,
                f"发现 {len(v3_issues)} 处连线附着/箭头或非连接符线条违规",
                v3_issues,
            )
        elif total_connectors == 0 and total_shapes >= 3:
            add_check(
                "V3",
                "连线有箭头且端点附着节点",
                "WARN",
                True,
                "未检测到任何 p:cxnSp 连接符（若为矩阵/表格图式可忽略；流程图请使用附着连接符）",
                [],
            )
        else:
            add_check(
                "V3",
                "连线有箭头且端点附着节点",
                "PASS",
                True,
                f"共 {total_connectors} 条连接符，{attached_connectors} 条已两端附着",
                [],
            )

        # V4 无 3D / 渐变 / SmartArt
        v4_issues = list(effect_3d_grad_items)
        if smartart_parts:
            v4_issues.append(f"包含 SmartArt 部件 ({len(smartart_parts)} 个 ppt/diagrams/ 文件)")
        add_check(
            "V4",
            "无 3D 立体、渐变填充与默认 SmartArt",
            "FAIL" if v4_issues else "PASS",
            True,
            "未检出 3D、渐变或 SmartArt 部件" if not v4_issues else f"检出 {len(v4_issues)} 处禁止视觉特效",
            v4_issues,
        )

        # V5 节点精炼度、框数与文本溢出
        v5_status = "PASS"
        v5_notes: list[str] = list(prose_boxes)
        if prose_boxes:
            v5_status = "FAIL"
        if style in SINGLE_FLOW_STYLES and content_boxes > 14:
            v5_notes.append(f"{style} 为单主干类图式，当前内容框 {content_boxes} 个（建议 9–12 框，方法请挂箭头）")
            if v5_status == "PASS":
                v5_status = "WARN"
        if overflow_boxes:
            v5_notes.extend(overflow_boxes)
            if v5_status == "PASS":
                v5_status = "WARN"
        add_check(
            "V5",
            "节点只留名词短语、无溢出且框数受控",
            v5_status,
            True,
            f"内容框 {content_boxes} 个" + ("，文字精炼度与框高匹配达标" if not v5_notes else f"，存在 {len(v5_notes)} 项提醒/违规"),
            v5_notes,
        )

        # Q6 配色色相数、唯一红、色卡一致性与文字深灰
        hue_buckets = sorted({b for h in fill_hexes if (b := rgb_hue_bucket(h))})
        q6_notes: list[str] = []
        if len(hue_buckets) > 5:
            q6_notes.append(f"非中性色相达 {len(hue_buckets)} 种（{', '.join(hue_buckets)}），超出 ≤5 色相铁律")
        if len(red_focus_boxes) > 2:
            q6_notes.append(f"红色系浅底出现 {len(red_focus_boxes)} 处（建议红色只给一个核心对象）：{', '.join(red_focus_boxes[:4])}")
        if allowed_pal:
            unknown_fills = sorted({h for h in fill_hexes if h not in allowed_pal})
            if unknown_fills:
                q6_notes.append(f"与所选色卡 {palette}（含 E 类角色色）不一致的填充色：{', '.join(unknown_fills[:6])}")
        non_std_text = sorted(tc for tc in all_text_colors if tc not in {"#374151", "#263D49"})
        if non_std_text:
            q6_notes.append(f"存在非标准文字色（建议一律 #374151）：{', '.join(non_std_text[:4])}")
        add_check(
            "Q6",
            "配色克制（≤5 低饱和色相 + 唯一红）",
            "WARN" if q6_notes else "PASS",
            False,
            f"检出色相 {len(hue_buckets)} 种（{', '.join(hue_buckets) or '中性'}），红色重点框 {len(red_focus_boxes)} 个",
            q6_notes,
        )

        # Q7 画布尺寸、等效字号 ≥10pt、越界与节点碰撞
        q7_notes: list[str] = list(oob_items)
        if overlap_items:
            q7_notes.extend(overlap_items)
        is_16_9 = any(abs(slide_w_cm - w) < 0.15 and abs(slide_h_cm - h) < 0.15 for w, h in STANDARD_16_9_SIZES)
        if is_16_9 and not allow_widescreen:
            q7_notes.append(f"当前画布为默认 16:9（{slide_w_cm}×{slide_h_cm}cm）；若为标书插图请改为 A4 纵向 21.0×29.7cm")
        min_raw_pt = min((pt for pt, _ in body_pts), default=None)
        min_eff_pt = round(min_raw_pt * scale, 2) if min_raw_pt is not None else None
        if min_eff_pt is not None and min_eff_pt < 10.0:
            worst = [lbl for pt, lbl in body_pts if pt == min_raw_pt][:3]
            q7_notes.append(f"最终阅读等效最小字号 {min_eff_pt}pt < 10pt（缩放系数 {scale:.2f}，原 {min_raw_pt}pt：{', '.join(worst)}）")
        add_check(
            "Q7",
            "画布尺寸合理、无越界/碰撞且等效字号 ≥10pt",
            "FAIL" if oob_items else ("WARN" if q7_notes else "PASS"),
            False,
            f"画布 {slide_w_cm}×{slide_h_cm}cm（{orientation}），缩放系数 {scale:.2f}，等效最小字号 {min_eff_pt if min_eff_pt is not None else '未显式指定'}pt",
            q7_notes,
        )

        # Q8 对象命名可维护性
        named_ratio = 1.0 - (len(generic_names) / total_shapes) if total_shapes else 1.0
        add_check(
            "Q8",
            "对象语义命名与可维护性",
            "PASS" if named_ratio >= 0.7 else "WARN",
            False,
            f"已语义命名形状比例 {named_ratio*100:.0f}%（{total_shapes - len(generic_names)}/{total_shapes}）",
            generic_names[:8] if named_ratio < 0.7 else [],
        )

        # Q9 交付清单摘要
        veto_fails = [c["id"] for c in checks if c["veto"] and c["status"] == "FAIL"]
        warns = [c["id"] for c in checks if c["status"] == "WARN"]
        q7_fail = [c["id"] for c in checks if (not c["veto"]) and c["status"] == "FAIL"]
        passed = (len(veto_fails) == 0) and (len(q7_fail) == 0)
        add_check(
            "Q9",
            "交付说明元数据就绪",
            "PASS",
            False,
            f"页数 {len(slide_files)}，画布 {slide_w_cm}×{slide_h_cm}cm（{orientation}），字体 {', '.join(sorted(all_fonts)) or '默认'}",
            [],
        )

        return {
            "file": str(pptx_path),
            "passed": passed,
            "vetoFailCount": len(veto_fails),
            "warnCount": len(warns),
            "summary": {
                "slides": len(slide_files),
                "canvasCm": [slide_w_cm, slide_h_cm],
                "orientation": orientation,
                "scaleFactor": round(scale, 3),
                "contentBoxes": content_boxes,
                "connectors": total_connectors,
                "attachedConnectors": attached_connectors,
                "redFocusBoxes": len(red_focus_boxes),
                "overlapCount": len(overlap_items),
                "overflowCount": len(overflow_boxes),
                "minEffectivePt": min_eff_pt,
                "fonts": sorted(all_fonts),
                "textColors": sorted(all_text_colors),
                "hueBuckets": hue_buckets,
                "style": style,
                "palette": palette,
            },
            "checks": checks,
        }


def format_report(res: dict[str, Any]) -> str:
    s = res["summary"]
    lines = [
        f"=== PPTX 九项自检报告：{Path(res['file']).name} ===",
        f"总体结论：{'PASS（通过）' if res['passed'] else 'FAIL（存在一票否决或越界问题）'} "
        f"| 一票否决失败 {res['vetoFailCount']} 项 | 警告 {res['warnCount']} 项",
        f"画布：{s['canvasCm'][0]} × {s['canvasCm'][1]} cm（{s['orientation']}） | 内容框：{s['contentBoxes']} | 连接符：{s['attachedConnectors']}/{s['connectors']} 已附着",
        f"字体：{', '.join(s['fonts']) or '未显式指定'} | 等效最小字号：{s['minEffectivePt'] if s['minEffectivePt'] is not None else '—'} pt",
        "",
    ]
    for c in res["checks"]:
        tag = "[VETO]" if c["veto"] else "[QUAL]"
        lines.append(f"  {c['status']:4s} {tag} {c['id']} {c['title']} —— {c['detail']}")
        for ev in c["evidence"][:8]:
            lines.append(f"        · {ev}")
    return "\n".join(lines)


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description="流程图制作 Harness · 零依赖 PPTX 九项自检机检脚本")
    ap.add_argument("pptx", type=Path, help="待检 .pptx 文件路径")
    ap.add_argument("--style", default=None, help="目标图式编号，如 式1、式5")
    ap.add_argument("--palette", default=None, help="目标配色编号，如 P01、P06")
    ap.add_argument("--target-width-cm", type=float, default=None, help="最终插入 Word/论文的实际宽度（cm），用于反推等效字号")
    ap.add_argument("--allow-widescreen", action="store_true", help="汇报演示用途允许 16:9 画布")
    ap.add_argument("--strict", action="store_true", help="严格模式：存在 WARN 也返回非零退出码")
    ap.add_argument("--json", action="store_true", help="以 JSON 格式输出结构化回执")
    args = ap.parse_args()

    res = inspect_pptx(
        args.pptx,
        style=args.style,
        palette=args.palette,
        target_width_cm=args.target_width_cm,
        allow_widescreen=args.allow_widescreen,
    )
    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
    else:
        print(format_report(res))

    if not res["passed"]:
        return 2
    if args.strict and res["warnCount"] > 0:
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
