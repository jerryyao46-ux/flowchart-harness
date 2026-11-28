# -*- coding: utf-8 -*-
"""流程图制作 Harness · 原生可编辑 PPTX 绘图脚手架（v2.1.1）。

特性：
1. 自动从同级 `harness_data.json` 加载全部 30 套配色（默认 P01 人民币·真实数据奶白版）与 7 个 E 类机制角色色；
2. 封装防反模式绘图原语：圆角节点、虚线圆角分组容器、横向汇流母线（add_busbar）、
   自动写入 OpenXML stCxn/endCxn 端点附着的连接箭头、方法挂箭头标签、底部缩写图例；
3. 自动写入东亚字体 `<a:ea>` 与去默认主题阴影，确保 Windows/WPS/LibreOffice 中文严格渲染不跑版；
4. 支持按 `target_width_cm` 自动反推 PPT 内安全字号，并提供中文文本高度估算 `estimate_text_height_cm`；
5. 配色与几何计算部分零外部依赖；仅在真正生成 .pptx 时按需导入 `python-pptx`。
"""
from __future__ import annotations

import json
import math
import sys
from pathlib import Path
from typing import Any

DATA_PATH = Path(__file__).resolve().parent / "harness_data.json"
DEFAULT_TEXT_HEX = "#374151"
PT_TO_CM = 2.54 / 72.0

ROLE_COLOR_ALIASES = {
    "activate": "激活分子",
    "inhibit": "抑制分子",
    "target": "关键靶点",
    "drug": "药物",
    "cell": "细胞",
    "readout": "检测",
    "zone": "通路名称带",
}


def hex_to_rgb_tuple(h: str) -> tuple[int, int, int]:
    h = h.strip().lstrip("#")
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def load_palette(palette_no: str = "P01") -> dict[str, Any]:
    """从 harness_data.json 读取标准 8 角色配色字典。"""
    data = json.loads(DATA_PATH.read_text(encoding="utf-8"))
    target = None
    for p in data.get("palettes", []):
        if p["no"].upper() == palette_no.upper():
            target = p
            break
    if target is None:
        raise KeyError(f"未找到配色方案 {palette_no}（可用 P01–P30）")

    def find_role(prefix: str, fallback_idx: int) -> str:
        for r in target["roles"]:
            if r["role"].startswith(prefix):
                return r["hex"]
        return target["roles"][min(fallback_idx, len(target["roles"]) - 1)]["hex"]

    # P01 采用奶白基底柔化，P02–P30 采用纯白基底柔化适配白纸标书打印
    paper = "#FCFBF8" if target["no"] == "P01" else "#FFFFFF"
    return {
        "no": target["no"],
        "name": target["name"],
        "title": find_role("阶段标题", 0),
        "body": find_role("主体", 1),
        "aux": find_role("辅助", 2),
        "g3": find_role("第三组", 2),
        "focus": find_role("少量重点", 3),
        "zone": find_role("可选分区", 4),
        "line": find_role("结构线", 5),
        "hline": find_role("重点描边", 6),
        "text": DEFAULT_TEXT_HEX,
        "paper": paper,
        "bio": target.get("bio"),
    }


def load_role_colors() -> dict[str, str]:
    """从 harness_data.json 读取 E 类机制通路角色色（同时提供中文名与英文简名键）。"""
    data = json.loads(DATA_PATH.read_text(encoding="utf-8"))
    out: dict[str, str] = {}
    for item in data.get("role_colors", []):
        role_name = item["role"]
        hx = item["hex"].upper()
        out[role_name] = hx
        for alias, prefix in ROLE_COLOR_ALIASES.items():
            if role_name.startswith(prefix):
                out[alias] = hx
    return out


def effective_font_pt(ppt_pt: float, canvas_width_cm: float, target_width_cm: float) -> float:
    """按《流程图绘制审美指南》9.4 节公式反推最终阅读等效字号。"""
    if canvas_width_cm <= 0:
        raise ValueError("canvas_width_cm 必须 > 0")
    return round(ppt_pt * (target_width_cm / canvas_width_cm), 2)


def required_ppt_pt(target_pt: float, canvas_width_cm: float, target_width_cm: float | None = None) -> float:
    """按最终阅读目标字号反推 PPT 内建议字号（向上取整到 0.5pt）。"""
    if canvas_width_cm <= 0:
        raise ValueError("canvas_width_cm 必须 > 0")
    if not target_width_cm or target_width_cm <= 0 or target_width_cm >= canvas_width_cm:
        return round(target_pt, 1)
    raw = target_pt * (canvas_width_cm / target_width_cm)
    return math.ceil(raw * 2.0) / 2.0


def _char_width_units(ch: str) -> float:
    if ord(ch) < 128:
        return 0.56 if not ch.isupper() else 0.66
    return 1.04


def estimate_text_height_cm(
    text: str,
    w_cm: float,
    font_pt: float,
    *,
    pad_x_cm: float = 0.32,
    pad_y_cm: float = 0.20,
    line_spacing: float = 1.28,
) -> float:
    """估算中英文混排在给定宽度与字号下所需的安全框高（cm）。"""
    usable_w = max(w_cm - pad_x_cm, 0.4)
    em_cm = font_pt * PT_TO_CM
    total_lines = 0
    for para in text.split("\n"):
        if not para.strip():
            total_lines += 1
            continue
        cur_w = 0.0
        lines_in_para = 1
        for ch in para:
            cw = _char_width_units(ch) * em_cm
            if cur_w + cw > usable_w and cur_w > 0:
                lines_in_para += 1
                cur_w = cw
            else:
                cur_w += cw
        total_lines += lines_in_para
    return round(total_lines * em_cm * line_spacing + pad_y_cm, 2)


def _require_pptx():
    try:
        import pptx  # noqa: F401
        from pptx import Presentation
        from pptx.dml.color import RGBColor
        from pptx.enum.dml import MSO_LINE_DASH_STYLE
        from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
        from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
        from pptx.oxml import parse_xml
        from pptx.oxml.ns import nsdecls, qn
        from pptx.util import Cm, Pt
    except ImportError as exc:
        raise RuntimeError(
            "绘制 .pptx 需要安装 python-pptx（pip install python-pptx）；"
            "仅做色卡读取与 check_pptx.py 验收无需任何第三方库。"
        ) from exc
    return {
        "Presentation": Presentation,
        "RGBColor": RGBColor,
        "MSO_LINE_DASH_STYLE": MSO_LINE_DASH_STYLE,
        "MSO_CONNECTOR": MSO_CONNECTOR,
        "MSO_SHAPE": MSO_SHAPE,
        "MSO_ANCHOR": MSO_ANCHOR,
        "PP_ALIGN": PP_ALIGN,
        "parse_xml": parse_xml,
        "nsdecls": nsdecls,
        "qn": qn,
        "Cm": Cm,
        "Pt": Pt,
    }


def _connection_point_cm(shape, idx: int) -> tuple[float, float]:
    """计算矩形/圆角矩形常用连接点坐标（0=上中, 1=左中, 2=下中, 3=右中）。"""
    emu = 360_000.0
    x = shape.left / emu
    y = shape.top / emu
    w = shape.width / emu
    h = shape.height / emu
    if idx == 0:
        return x + w / 2.0, y
    if idx == 1:
        return x, y + h / 2.0
    if idx == 2:
        return x + w / 2.0, y + h
    if idx == 3:
        return x + w, y + h / 2.0
    return x + w / 2.0, y + h / 2.0


class FlowchartCanvas:
    """面向标书技术路线图的原生可编辑 PPTX 画布。"""

    def __init__(
        self,
        width_cm: float = 21.0,
        height_cm: float = 29.7,
        palette_no: str = "P01",
        font_name: str = "Microsoft YaHei",
        target_width_cm: float | None = None,
    ):
        self.lib = _require_pptx()
        self.width_cm = width_cm
        self.height_cm = height_cm
        self.target_width_cm = target_width_cm
        self.palette = load_palette(palette_no)
        self.role_colors = load_role_colors()
        self.font_name = font_name
        self.prs = self.lib["Presentation"]()
        self.prs.slide_width = self.lib["Cm"](width_cm)
        self.prs.slide_height = self.lib["Cm"](height_cm)
        self.slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        if self.palette["paper"] != "#FFFFFF":
            bg = self.slide.background
            bg.fill.solid()
            bg.fill.fore_color.rgb = self._rgb(self.palette["paper"])

    def _rgb(self, hex_str: str):
        return self.lib["RGBColor"](*hex_to_rgb_tuple(hex_str))

    def _resolve_pt(self, font_pt: float | None, default_target_pt: float) -> float:
        if font_pt is not None:
            return font_pt
        return required_ppt_pt(default_target_pt, self.width_cm, self.target_width_cm)

    def _disable_default_shadow(self, shape) -> None:
        """移除 python-pptx add_shape 继承的主题投影，保持现代扁平科研风格。"""
        shape.shadow.inherit = False
        sp_pr = shape._element.spPr
        qn = self.lib["qn"]
        eff = sp_pr.find(qn("a:effectLst"))
        if eff is None:
            sp_pr.append(self.lib["parse_xml"](f'<a:effectLst {self.lib["nsdecls"]("a")}/>'))

    def _set_ea_font(self, run, typeface: str) -> None:
        """显式写入东亚字族 <a:ea> 与复杂脚本 <a:cs>，避免中文退回默认宋体/等线。"""
        rpr = run._r.get_or_add_rPr()
        qn = self.lib["qn"]
        ns = self.lib["nsdecls"]("a")
        for tag in ("a:ea", "a:cs"):
            el = rpr.find(qn(tag))
            if el is None:
                rpr.append(self.lib["parse_xml"](f'<{tag} {ns} typeface="{typeface}"/>'))
            else:
                el.set("typeface", typeface)

    def _style_text(
        self,
        tf,
        text: str,
        font_pt: float,
        bold: bool = False,
        color_hex: str | None = None,
        align: str = "center",
    ):
        tf.word_wrap = True
        tf.vertical_anchor = self.lib["MSO_ANCHOR"].MIDDLE
        tf.margin_left = self.lib["Cm"](0.16)
        tf.margin_right = self.lib["Cm"](0.16)
        tf.margin_top = self.lib["Cm"](0.10)
        tf.margin_bottom = self.lib["Cm"](0.10)
        align_map = {
            "center": self.lib["PP_ALIGN"].CENTER,
            "left": self.lib["PP_ALIGN"].LEFT,
            "right": self.lib["PP_ALIGN"].RIGHT,
        }
        lines = text.split("\n")
        for idx, line in enumerate(lines):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.alignment = align_map.get(align, self.lib["PP_ALIGN"].CENTER)
            run = p.add_run()
            run.text = line
            run.font.name = self.font_name
            run.font.size = self.lib["Pt"](font_pt)
            run.font.bold = bold
            run.font.color.rgb = self._rgb(color_hex or self.palette["text"])
            self._set_ea_font(run, self.font_name)

    def _resolve_fill_hex(self, role: str) -> str:
        if role.startswith("#"):
            return role
        if role in self.palette and isinstance(self.palette[role], str):
            return self.palette[role]
        if role in self.role_colors:
            return self.role_colors[role]
        return self.palette["body"]

    def add_node(
        self,
        x_cm: float,
        y_cm: float,
        w_cm: float,
        h_cm: float,
        text: str,
        *,
        role: str = "body",
        name: str = "Node",
        font_pt: float | None = None,
        bold: bool = False,
        highlight_border: bool = False,
        border_pt: float = 1.25,
        radius: float = 0.12,
        align: str = "center",
        auto_height: bool = False,
    ):
        """添加原生圆角节点形状（浅底深字 + 语义描边 + 东亚字体 + 无默认投影）。"""
        Cm, Pt = self.lib["Cm"], self.lib["Pt"]
        actual_pt = self._resolve_pt(font_pt, 11.0)
        if auto_height:
            h_cm = max(h_cm, estimate_text_height_cm(text, w_cm, actual_pt))
        shape = self.slide.shapes.add_shape(
            self.lib["MSO_SHAPE"].ROUNDED_RECTANGLE,
            Cm(x_cm), Cm(y_cm), Cm(w_cm), Cm(h_cm),
        )
        shape.name = name
        self._disable_default_shadow(shape)
        if shape.adjustments:
            shape.adjustments[0] = radius
        fill_hex = self._resolve_fill_hex(role)
        stroke_hex = self.palette["hline"] if (highlight_border or role in ("focus", "inhibit", "target")) else self.palette["line"]
        shape.fill.solid()
        shape.fill.fore_color.rgb = self._rgb(fill_hex)
        shape.line.color.rgb = self._rgb(stroke_hex)
        shape.line.width = Pt(border_pt)
        self._style_text(shape.text_frame, text, font_pt=actual_pt, bold=bold, align=align)
        return shape

    def add_dashed_group(
        self,
        x_cm: float,
        y_cm: float,
        w_cm: float,
        h_cm: float,
        title: str,
        *,
        name: str = "Group",
        tag_w_cm: float = 4.2,
        tag_h_cm: float | None = None,
        font_pt: float | None = None,
    ):
        """添加虚线圆角分组容器 + 左上角标题胶囊。"""
        Cm, Pt = self.lib["Cm"], self.lib["Pt"]
        actual_pt = self._resolve_pt(font_pt, 10.5)
        box = self.slide.shapes.add_shape(
            self.lib["MSO_SHAPE"].ROUNDED_RECTANGLE,
            Cm(x_cm), Cm(y_cm), Cm(w_cm), Cm(h_cm),
        )
        box.name = f"{name}_容器"
        self._disable_default_shadow(box)
        if box.adjustments:
            box.adjustments[0] = 0.06
        box.fill.solid()
        box.fill.fore_color.rgb = self._rgb(self.palette["zone"])
        box.line.color.rgb = self._rgb(self.palette["line"])
        box.line.width = Pt(1.1)
        box.line.dash_style = self.lib["MSO_LINE_DASH_STYLE"].DASH

        th = tag_h_cm or max(0.64, estimate_text_height_cm(title, tag_w_cm, actual_pt, pad_y_cm=0.14))
        tag_y = max(0.15, y_cm - th / 2.0)
        tag = self.add_node(
            x_cm + 0.35, tag_y, tag_w_cm, th, title,
            role="title", name=f"{name}_标题", font_pt=actual_pt, bold=True, border_pt=1.0, radius=0.45,
        )
        return box, tag

    def add_busbar(
        self,
        x_cm: float,
        y_cm: float,
        w_cm: float,
        label: str | None = None,
        *,
        name: str = "横向母线",
        line_width_pt: float = 2.0,
        highlight: bool = False,
        label_w_cm: float = 5.4,
        font_pt: float | None = None,
    ):
        """添加横向汇流母线（可附居中胶囊标签，用于式 1/式 3 统一标注干预与时长）。"""
        Cm, Pt = self.lib["Cm"], self.lib["Pt"]
        cxn = self.slide.shapes.add_connector(
            self.lib["MSO_CONNECTOR"].STRAIGHT,
            Cm(x_cm), Cm(y_cm), Cm(x_cm + w_cm), Cm(y_cm),
        )
        cxn.name = name if ("母线" in name or "busbar" in name.lower()) else f"{name}_母线"
        stroke_hex = self.palette["hline"] if highlight else self.palette["line"]
        cxn.line.color.rgb = self._rgb(stroke_hex)
        cxn.line.width = Pt(line_width_pt)

        pill = None
        if label:
            actual_pt = self._resolve_pt(font_pt, 10.0)
            ph = max(0.62, estimate_text_height_cm(label, label_w_cm, actual_pt, pad_y_cm=0.12))
            pill = self.add_node(
                x_cm + (w_cm - label_w_cm) / 2.0,
                y_cm - ph / 2.0,
                label_w_cm,
                ph,
                label,
                role=self.palette["paper"],
                name=f"{cxn.name}_标签",
                font_pt=actual_pt,
                bold=True,
                highlight_border=highlight,
                border_pt=1.0,
                radius=0.45,
            )
        return cxn, pill

    def connect(
        self,
        src_shape,
        dst_shape,
        *,
        src_idx: int = 2,
        dst_idx: int = 0,
        label: str | None = None,
        elbow: bool = False,
        highlight: bool = False,
        width_pt: float = 1.25,
        name: str = "Connector",
        label_offset_cm: tuple[float, float] = (0.15, -0.32),
        label_w_cm: float = 3.6,
        label_font_pt: float | None = None,
    ):
        """添加真正附着于节点连接点的箭头连接符（拖动节点时连线自动跟随）。
        连接点常用索引（矩形/圆角矩形）：0=上中, 1=左中, 2=下中, 3=右中。
        """
        Pt = self.lib["Pt"]
        qn = self.lib["qn"]
        conn_type = self.lib["MSO_CONNECTOR"].ELBOW if elbow else self.lib["MSO_CONNECTOR"].STRAIGHT
        cxn = self.slide.shapes.add_connector(conn_type, 0, 0, 0, 0)
        cxn.name = name
        cxn.begin_connect(src_shape, src_idx)
        cxn.end_connect(dst_shape, dst_idx)
        stroke_hex = self.palette["hline"] if highlight else self.palette["line"]
        cxn.line.color.rgb = self._rgb(stroke_hex)
        cxn.line.width = Pt(width_pt)
        # 显式写入 tailEnd 箭头（先移除已存在的 tailEnd 防重复）
        ln = cxn.line._get_or_add_ln()
        for old_end in ln.findall(qn("a:tailEnd")):
            ln.remove(old_end)
        ln.append(self.lib["parse_xml"](f'<a:tailEnd {self.lib["nsdecls"]("a")} type="triangle" w="med" len="med"/>'))

        if label:
            sx, sy = _connection_point_cm(src_shape, src_idx)
            dx, dy = _connection_point_cm(dst_shape, dst_idx)
            mx = (sx + dx) / 2.0
            my = (sy + dy) / 2.0
            self.add_arrow_note(
                mx + label_offset_cm[0],
                my + label_offset_cm[1],
                label,
                w_cm=label_w_cm,
                font_pt=label_font_pt,
                name=f"{name}_方法挂箭头",
            )
        return cxn

    def add_arrow_note(
        self,
        x_cm: float,
        y_cm: float,
        text: str,
        *,
        w_cm: float = 3.6,
        h_cm: float | None = None,
        font_pt: float | None = None,
        color_hex: str | None = None,
        name: str = "方法挂箭头",
    ):
        """无底框的“方法挂箭头”文字标签（默认严格使用 #374151）。"""
        Cm = self.lib["Cm"]
        actual_pt = self._resolve_pt(font_pt, 10.0)
        actual_h = h_cm or max(0.65, estimate_text_height_cm(text, w_cm, actual_pt, pad_y_cm=0.14))
        tb = self.slide.shapes.add_textbox(Cm(x_cm), Cm(y_cm), Cm(w_cm), Cm(actual_h))
        tb.name = name
        self._style_text(
            tb.text_frame,
            text,
            font_pt=actual_pt,
            color_hex=color_hex or self.palette["text"],
            align="left",
        )
        return tb

    def add_legend_footer(
        self,
        y_cm: float,
        text: str,
        *,
        margin_cm: float = 0.8,
        h_cm: float | None = None,
        font_pt: float | None = None,
    ):
        """紧贴图正下方的缩写/配色图注。"""
        Cm = self.lib["Cm"]
        actual_pt = self._resolve_pt(font_pt, 10.0)
        w_cm = self.width_cm - margin_cm * 2
        actual_h = h_cm or max(0.85, estimate_text_height_cm(text, w_cm, actual_pt, pad_y_cm=0.16))
        tb = self.slide.shapes.add_textbox(Cm(margin_cm), Cm(y_cm), Cm(w_cm), Cm(actual_h))
        tb.name = "图注_缩写说明"
        self._style_text(tb.text_frame, text, font_pt=actual_pt, color_hex=self.palette["text"], align="left")
        return tb

    def save(self, out_path: str | Path) -> Path:
        out = Path(out_path)
        out.parent.mkdir(parents=True, exist_ok=True)
        self.prs.save(str(out))
        return out


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    pal = load_palette(sys.argv[1] if len(sys.argv) > 1 else "P01")
    print(json.dumps(pal, ensure_ascii=False, indent=2))
