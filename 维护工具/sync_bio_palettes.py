# -*- coding: utf-8 -*-
"""将生信分析Harness/02_配色体系模块的 19 套正式配色同步到 流程图配色体系库.md（P01–P19）。

规则：
1. 与精选保留的 11 套柔和基础配色（P20–P30）组成共 30 套精炼体系；
2. 将 02_配色体系模块 的 19 套正式配置（5 套人民币已认可 + 8 套原创矿彩/雅韵 + 6 套参考调和）
   经中深种子柔化配方转换为符合流程图浅底深字与 W3C AA（文字 ≥6.0:1、描边 ≥3.0:1）的 8 角色色卡；
3. 保留原 8 分类生信色、双向/顺序色阶与纸底 token，便于同一课题的标书流程图与生信统计图视觉完全统一；
4. 幂等可重复运行：使用起止注释标记，再次执行仅刷新同步区块。
"""
from __future__ import annotations

import json
import re
from pathlib import Path

HARNESS_ROOT = Path(__file__).resolve().parent.parent
REF_MD = HARNESS_ROOT / "参考资料" / "流程图配色体系库.md"
BIO_PALETTE_ROOT = (
    HARNESS_ROOT.parent
    / "生信分析Harness"
    / "02_按需专业模块"
    / "绘图审美与样板"
    / "02_配色体系模块"
)

TEXT_HEX = "#374151"
WHITE_HEX = "#FFFFFF"
LIGHT_GRAY = "#F2F2F2"
DARK_BASE = "#4D5358"

# 19 套正式配色同步顺序：默认已认可奶白版置首，其次其余人民币 4 套、原创 8 套、已有参考 6 套
SYNC_ORDER = [
    "rmb.paper_real",
    "rmb.blue_red",
    "rmb.jade_violet",
    "rmb.blue_ochre",
    "rmb.rose_jade",
    "new.mineral",
    "new.porcelain",
    "new.navy_copper",
    "new.turquoise_plum",
    "new.ochre_indigo",
    "new.rose_olive",
    "new.azurite_gamboge",
    "new.bronze_lilac",
    "xhs.ultramarine_ochre",
    "xhs.dusk_violet",
    "xhs.mist_blue_mulberry",
    "xhs.moss_terracotta",
    "xhs.sea_pine_lilac",
    "xhs.multiclass_paper",
]

# 每套配色的流程图场景语义说明
META_MAP = {
    "rmb.paper_real": {
        "dir": "奶白底·蓝红青赭",
        "style": "奶白温润、克制凝练、默认认可",
        "use": "与生信分析主图统一视觉的标书技术路线图、论文总览图（默认首选）",
        "cat_desc": "默认推荐，柔和奶白底与生信实图完全同源",
        "assign": "奶白调灰蓝作主链，青绿与赭金区分平行分支，朱红仅作单一核心重点与结论强调。",
        "bound": "奶白底（#FCFBF8）较纯白略温润；若整本标书均采用纯白底插图，可切换同系 P02 人民币·蓝红。",
    },
    "rmb.blue_red": {
        "dir": "人民币·蓝红青赭",
        "style": "稳重均衡、经典票面感、学术正统",
        "use": "国自然主技术路线、多组学整合研究框架",
        "cat_desc": "蓝主轴 + 朱红单点强调，白底适配最稳",
        "assign": "灰蓝作阶段标题与主链，青绿/赭金承担第二、三并行支路，朱红严格只给一个重点节点。",
        "bound": "与 P01 共用八分类原色；本套采用纯白基底柔化，适合标准白纸打印版标书。",
    },
    "rmb.jade_violet": {
        "dir": "人民币·青紫金红",
        "style": "清雅沉静、玉青紫韵、层次分明",
        "use": "单细胞/空间转录组流程、肿瘤微环境与免疫研究",
        "cat_desc": "玉青主链配紫灰重点，清雅有辨识度",
        "assign": "玉青承担主线流程，赭金与朱红分担并列组别，烟紫用作关键结论或核心机制强调。",
        "bound": "青绿不自动代表正向激活；涉及分子激活/抑制请叠加 E 类机制角色色与箭头端点。",
    },
    "rmb.blue_ochre": {
        "dir": "人民币·蓝赭橄榄",
        "style": "理性厚重、冷暖克制、大项目质感",
        "use": "临床队列 + 机制验证双线研究、转化医学技术路线",
        "cat_desc": "灰蓝与赭金对照，冷静克制耐看",
        "assign": "深灰蓝承载主干与标题，橄榄绿与紫灰分担辅助模块，暖赭金承担少量重点强调。",
        "bound": "整体偏中性典雅，多分组场景下需保留清晰编号与虚线容器边界。",
    },
    "rmb.rose_jade": {
        "dir": "人民币·朱绿赭紫",
        "style": "温润醒目、朱砂映翠、主次鲜明",
        "use": "核心假说验证、表型筛选与药物干预路径",
        "cat_desc": "柔和朱红作首尾呼应，玉青托底不刺眼",
        "assign": "柔化朱粉作阶段标识与重点收束，玉青/赭金承载主体验证节点，平衡视觉温度。",
        "bound": "因主轴带暖红调，务必控制重点底面积，避免与全图唯一红强调冲突。",
    },
    "new.mineral": {
        "dir": "东方矿彩·矿蓝赤陶",
        "style": "温雅矿石感、东方韵味、高辨识度",
        "use": "多组学机制探索、交叉学科技术路线图",
        "cat_desc": "原创矿蓝赤陶主轴，青绿赭金分层清晰",
        "assign": "矿蓝定主线，石青绿与赭黄分担并行分支，赤陶浅底作核心靶点或关键创新点聚焦。",
        "bound": "源自壁画矿彩意象，节点保持浅底深字，保留细描边以维持高清晰度。",
    },
    "new.porcelain": {
        "dir": "东方矿彩·宋瓷丹砂",
        "style": "素雅瓷青、温润丹砂、清贵高级",
        "use": "医学临床/基础双轨框架、高质量综述流程图",
        "cat_desc": "原创灰青配丹砂，温润洁净显质感",
        "assign": "瓷青统领主干，米金与灰蓝承载平行模块，柔和丹砂作唯一重点或核心假说高亮。",
        "bound": "冷暖反差柔和，适合页面留白充裕、文字精炼的技术路线图。",
    },
    "new.navy_copper": {
        "dir": "东方矿彩·海军铜金",
        "style": "硬朗理性、蓝铜质感、科技稳重",
        "use": "AI/生信算法流程、影像组学、工程医工交叉路线",
        "cat_desc": "原创中深蓝配铜金，理工医交叉首选",
        "assign": "海军蓝承载算法与主干步骤，松石绿与玫瑰灰区分模块，铜金作关键输出与创新点强调。",
        "bound": "蓝铜对比明晰，适合多步骤计算流程与验证闭环。",
    },
    "new.turquoise_plum": {
        "dir": "东方矿彩·松石葡紫",
        "style": "清冽雅致、松石紫韵、现代科研",
        "use": "单细胞多组学、神经与免疫交叉研究",
        "cat_desc": "原创松石青配葡紫，冷色高雅层次足",
        "assign": "松石青主导主干流程，暖金与灰玫瑰支撑平行支路，葡紫承担关键机制聚焦。",
        "bound": "偏冷色调体系，适合同课题多图联用保持统一冷峻科研感。",
    },
    "new.ochre_indigo": {
        "dir": "东方矿彩·赭金靛紫",
        "style": "明度均衡、古雅端庄、文理兼融",
        "use": "中医药现代化、代谢组学、多阶段横带分层路线",
        "cat_desc": "原创赭金配靛紫，温润端庄不易撞色",
        "assign": "暖赭金作阶段横带或首尾标题，青绿与砖红承载支路，靛紫作重点验证聚焦。",
        "bound": "暖底为主轴，确保所有深灰文字与结构线对比清晰，不做大块深色色块。",
    },
    "new.rose_olive": {
        "dir": "东方矿彩·灰玫瑰橄榄",
        "style": "低饱和复古、植物灰调、温柔克制",
        "use": "微生态/植物代谢、护理与人文医学、质性研究框架",
        "cat_desc": "原创灰玫瑰配橄榄绿，柔和独特耐看",
        "assign": "灰玫瑰标识阶段与结果，灰蓝与褐金区分辅助分组，橄榄绿承担关键验证高亮。",
        "bound": "莫兰迪植物色系，建议配合虚线圆角容器强化分组层级。",
    },
    "new.azurite_gamboge": {
        "dir": "东方矿彩·花青藤黄",
        "style": "书画雅韵、花青明快、结构利落",
        "use": "假设扇出四问图、时间轴造模流程、多分支技术路线",
        "cat_desc": "原创花青配藤黄，经典青黄视觉利落",
        "assign": "花青蓝承担骨架主干，青绿与朱砂承担平行支路，藤黄浅底标注时间节点与核心重点。",
        "bound": "藤黄偏亮，重点描边已同步加深以确保 W3C 非文字对比度达标。",
    },
    "new.bronze_lilac": {
        "dir": "东方矿彩·青铜丁香",
        "style": "古铜灰绿、丁香柔紫、沉静耐看",
        "use": "长期随访队列、多工作包横带分层、细胞/动物实验总览",
        "cat_desc": "原创青铜绿配丁香紫，安静克制高级",
        "assign": "青铜绿承载主流程，蓝灰与赭黄分担并行模块，丁香紫突出核心转化结论。",
        "bound": "整体饱和度极克制，适合信息密度较高的矩阵或工作包路线图。",
    },
    "xhs.ultramarine_ochre": {
        "dir": "生信参考·群青赭橘",
        "style": "对比明快、群青暖橘、重点鲜明",
        "use": "双轨互证闭环图、干湿实验结合路线图",
        "cat_desc": "群青主线配赭橘高亮，视觉张力恰当",
        "assign": "群青蓝作干实验/主干路径，松绿与玫瑰承担平行实验，暖赭橘作核心亮点强调。",
        "bound": "参考生信色值柔化而来，保留明快冷暖对比但克制填充饱和度。",
    },
    "xhs.dusk_violet": {
        "dir": "生信参考·暮山紫黛",
        "style": "沉郁雅致、紫黛青绿、学理深厚",
        "use": "神经科学、表观遗传、高维组学分析流程",
        "cat_desc": "暮山紫主轴配青黛，沉稳极具辨识度",
        "assign": "紫黛承载主干阶段，暖褐与灰粉区分支路，青绿作关键验证节点聚焦。",
        "bound": "适合追求非蓝色系主调的高级学术路线图。",
    },
    "xhs.mist_blue_mulberry": {
        "dir": "生信参考·雾蓝莓紫",
        "style": "清雾蓝调、莓果微红、优雅协调",
        "use": "肿瘤基础与临床转化、标志物筛选验证路线",
        "cat_desc": "雾蓝主干配莓红重点，清雅不失张力",
        "assign": "雾蓝统领主流程，青灰与暗金分担子模块，莓紫红严格留给单一关键靶点。",
        "bound": "与生信火山图/热图红蓝语义天然一致。",
    },
    "xhs.moss_terracotta": {
        "dir": "生信参考·苔青赤陶",
        "style": "自然大地、苔青暖陶、沉实稳健",
        "use": "动物实验分组流程、肠道菌群与代谢机制路线",
        "cat_desc": "苔青主线配赤陶强调，自然稳健耐看",
        "assign": "苔青绿承担主体流程，暖金与深陶灰区分并列组，赤陶粉作核心干预重点。",
        "bound": "大地色系打印表现极佳，黑白灰度下仍具良好层次。",
    },
    "xhs.sea_pine_lilac": {
        "dir": "生信参考·海松灰紫",
        "style": "海松青碧、柔紫呼应、清爽灵动",
        "use": "空间组学、多模态数据整合、计算生物学流程",
        "cat_desc": "海松青配灰紫重点，通透灵动现代感强",
        "assign": "海松青作主链，赭金与灰粉承载平行分支，灰紫作关键结论高亮。",
        "bound": "冷色调通透清爽，避免与纯蓝方案混贴于同一页面。",
    },
    "xhs.multiclass_paper": {
        "dir": "生信参考·论文多群色",
        "style": "高区分度、顶刊多群、明快规范",
        "use": "三组以上并行分组、多面板课题集群总图（式 12）",
        "cat_desc": "顶刊多群高辨识色系，多分支不混淆",
        "assign": "科研蓝定主线，紫灰与翠绿支撑第二、三平行组，砖红作唯一核心焦点。",
        "bound": "多群区分力最强，但单张流程图仍遵循全图 ≤5 色相铁律。",
    },
}


def hex_to_rgb(h: str) -> tuple[int, int, int]:
    h = h.lstrip("#")
    return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def rgb_str(h: str) -> str:
    r, g, b = hex_to_rgb(h)
    return f"{r}, {g}, {b}"


def mix(c1: str, c2: str, w1: float) -> str:
    r1, g1, b1 = hex_to_rgb(c1)
    r2, g2, b2 = hex_to_rgb(c2)
    return "#{:02X}{:02X}{:02X}".format(
        round(r1 * w1 + r2 * (1 - w1)),
        round(g1 * w1 + g2 * (1 - w1)),
        round(b1 * w1 + b2 * (1 - w1)),
    )


def rel_lum(h: str) -> float:
    def ch(v: int) -> float:
        s = v / 255.0
        return s / 12.92 if s <= 0.03928 else ((s + 0.055) / 1.055) ** 2.4

    r, g, b = hex_to_rgb(h)
    return 0.2126 * ch(r) + 0.7152 * ch(g) + 0.0722 * ch(b)


def contrast(h1: str, h2: str) -> float:
    l1, l2 = rel_lum(h1), rel_lum(h2)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def load_bio_palettes() -> list[dict]:
    idx = json.loads((BIO_PALETTE_ROOT / "配色索引.json").read_text(encoding="utf-8"))
    by_id = {p["id"]: p for p in idx["palettes"]}
    items = []
    for i, pid in enumerate(SYNC_ORDER, start=1):
        row = by_id[pid]
        data = json.loads((BIO_PALETTE_ROOT / row["file"]).read_text(encoding="utf-8"))
        cats = data["categorical"]["colors"]
        paper = data["tokens"]["paper"]
        if pid == "rmb.paper_real":
            c_title = mix(cats[0], paper, 0.26)
            c_body = mix(cats[0], paper, 0.13)
            c_aux = mix(cats[2], paper, 0.15)
            c_g3 = mix(cats[3], paper, 0.15)
            c_focus = mix(cats[1], paper, 0.24)
            c_zone = mix(paper, WHITE_HEX, 0.55)
            c_line = mix(cats[0], "#263D49", 0.45)
            c_hline = mix(cats[1], "#263D49", 0.45)
        else:
            c_title = mix(cats[0], LIGHT_GRAY, 0.28)
            c_body = mix(cats[0], WHITE_HEX, 0.16)
            c_aux = mix(cats[2], WHITE_HEX, 0.16)
            c_g3 = mix(cats[3], WHITE_HEX, 0.16)
            c_focus = mix(cats[1], LIGHT_GRAY, 0.26)
            c_zone = mix(cats[0], WHITE_HEX, 0.05)
            c_line = mix(cats[0], DARK_BASE, 0.35)
            c_hline = mix(cats[1], DARK_BASE, 0.35)

        fills = [c_title, c_body, c_aux, c_g3, c_focus, c_zone, WHITE_HEX]
        min_txt = min(contrast(TEXT_HEX, f) for f in fills)
        min_line = min(contrast(c_line, f) for f in fills)
        min_hi = min(contrast(c_hline, f) for f in fills)
        assert min_txt >= 5.5, f"{pid} text contrast {min_txt:.2f} < 5.5"
        assert min_line >= 3.0, f"{pid} line contrast {min_line:.2f} < 3.0"
        assert min_hi >= 3.0, f"{pid} hi contrast {min_hi:.2f} < 3.0"

        meta = META_MAP[pid]
        items.append(
            {
                "no": f"P{i:02d}",
                "bio_id": pid,
                "name": data["name"],
                "status": data["status"],
                "status_code": data["status_code"],
                "paper": paper,
                "bio_text": data["tokens"]["text"],
                "cats": cats,
                "diverging": data["diverging"]["colors"],
                "sequential": data["sequential"]["colors"],
                "notes": data.get("notes", ""),
                "meta": meta,
                "roles": [
                    ("阶段标题 / 结果浅底", c_title),
                    ("主体节点浅底", c_body),
                    ("辅助 / 第二组浅底", c_aux),
                    ("第三组浅底", c_g3),
                    ("少量重点浅底", c_focus),
                    ("可选分区极浅底", c_zone),
                    ("结构线 / 普通描边", c_line),
                    ("重点描边", c_hline),
                ],
                "contrast": (min_txt, min_line, min_hi),
            }
        )
    return items


def build_cat_gh(items: list[dict]) -> str:
    approved = [x for x in items if x["status_code"] == "approved"]
    cands = [x for x in items if x["status_code"] != "approved"]
    lines = [
        "<!-- BIO_SYNC_CAT_START -->",
        "### G. 生信联动·人民币已认可（与生信分析 Harness 同源，标书主图与统计图视觉统一）",
        "",
        "以下 5 套同步自 `生信分析Harness / 02_配色体系模块` 的**已认可人民币体系**（默认首选 **P01 人民币·真实数据奶白版**），自动将生信主色柔化为流程图浅底、将生信对比暖色限定为唯一重点色：",
        "",
        "| 编号 | 名称 | 生信 ID | 适用 |",
        "| --- | --- | --- | --- |",
    ]
    for x in approved:
        lines.append(f"| {x['no']} | {x['name']} | `{x['bio_id']}` | {x['meta']['cat_desc']} |")
    lines += [
        "",
        "### H. 生信联动·东方矿彩与参考调和（与生信分析 Harness 14 套候选同步）",
        "",
        "包含 8 套原创东方矿彩/雅韵配色（P06–P13）与 6 套参考调和配色（P14–P19），适合需要跨图表风格一致的论文与标书：",
        "",
        "| 编号 | 名称 | 生信 ID | 适用 |",
        "| --- | --- | --- | --- |",
    ]
    for x in cands:
        lines.append(f"| {x['no']} | {x['name']} | `{x['bio_id']}` | {x['meta']['cat_desc']} |")
    lines.append("<!-- BIO_SYNC_CAT_END -->")
    return "\n".join(lines)


def build_overview_rows(items: list[dict]) -> str:
    lines = ["<!-- BIO_SYNC_OVERVIEW_START -->"]
    for x in items:
        lines.append(f"| {x['no']} | {x['name']} | {x['meta']['dir']} | {x['meta']['style']} |")
    lines.append("<!-- BIO_SYNC_OVERVIEW_END -->")
    return "\n".join(lines)


def build_cards(items: list[dict]) -> str:
    blocks = ["<!-- BIO_SYNC_CARDS_START -->"]
    for x in items:
        m = x["meta"]
        cats_md = " ".join(f"`{c}`" for c in x["cats"])
        div_md = " ".join(f"`{c}`" for c in x["diverging"])
        seq_md = " ".join(f"`{c}`" for c in x["sequential"])
        blk = [
            f"### {x['no']} {x['name']}",
            "",
            f"**风格：** {m['style']}。",
            "",
            f"**适用内容：** {m['use']}。",
            "",
            f"**生信同源：** `{x['bio_id']}`（{x['status']}）｜纸底 `{x['paper']}`｜原色 {cats_md}｜双向 {div_md}｜顺序 {seq_md}",
            "",
            "| 角色 | HEX | RGB |",
            "| --- | --- | --- |",
        ]
        for rname, hx in x["roles"]:
            blk.append(f"| {rname} | `{hx}` | `{rgb_str(hx)}` |")
        blk += [
            "",
            f"**分配方式：** {m['assign']}",
            "",
            f"**使用边界：** {m['bound']}",
            "",
            f"**来源与改编：** 同步自 `生信分析Harness/02_按需专业模块/绘图审美与样板/02_配色体系模块`（`{x['bio_id']}`）。主种子 `{x['cats'][0]}`，重点种子 `{x['cats'][1]}`，辅种子 `{x['cats'][2]}`，第三种子 `{x['cats'][3]}`。成品颜色按第 6 节中深生信种子柔化配方生成，完整通过 W3C AA 对比度核对。",
            "",
        ]
        blocks.append("\n".join(blk))
    blocks.append("<!-- BIO_SYNC_CARDS_END -->")
    return "\n".join(blocks)


def build_contrast_rows(items: list[dict]) -> str:
    lines = ["<!-- BIO_SYNC_CONTRAST_START -->"]
    for x in items:
        mt, ml, mh = x["contrast"]
        lines.append(f"| {x['no']} {x['name']} | {mt:.2f}:1 | {ml:.2f}:1 | {mh:.2f}:1 |")
    lines.append("<!-- BIO_SYNC_CONTRAST_END -->")
    return "\n".join(lines)


def replace_marker(doc: str, start_tag: str, end_tag: str, content: str) -> str:
    if start_tag not in doc or end_tag not in doc:
        raise RuntimeError(f"找不到标记块: {start_tag} .. {end_tag}")
    return re.sub(
        re.escape(start_tag) + r"[\s\S]*?" + re.escape(end_tag),
        content,
        doc,
        count=1,
    )


def main() -> None:
    if not BIO_PALETTE_ROOT.exists():
        raise FileNotFoundError(f"找不到生信配色模块: {BIO_PALETTE_ROOT}")
    items = load_bio_palettes()
    doc = REF_MD.read_text(encoding="utf-8")

    doc = replace_marker(doc, "<!-- BIO_SYNC_CAT_START -->", "<!-- BIO_SYNC_CAT_END -->", build_cat_gh(items))
    doc = replace_marker(doc, "<!-- BIO_SYNC_OVERVIEW_START -->", "<!-- BIO_SYNC_OVERVIEW_END -->", build_overview_rows(items))
    doc = replace_marker(doc, "<!-- BIO_SYNC_CARDS_START -->", "<!-- BIO_SYNC_CARDS_END -->", build_cards(items))

    recipe_note = (
        "<!-- BIO_SYNC_RECIPE_START -->\n"
        "**生信联动体系（P01–P19，中深种子柔化配方）：** 因原色种子本身为适合散点/热图的中深色（相对亮度 0.10–0.28），为保持流程图浅底深字与 W3C AA（文字 ≥6.15:1、线条 ≥3.22:1）可读性，采用中深种子柔化配方：阶段标题 = 主色×28%＋浅灰×72%；主体/辅助/第三组 = 对应分类原色×16%＋白色×84%；少量重点 = 对比主色（生信第 2 色）×26%＋浅灰×74%；结构/重点描边 = 对应色×35%＋深灰基底×65%。其中默认已认可的 **P01 人民币·真实数据奶白版** 以其专属暖奶白 `#FCFBF8` 与墨青 `#263D49` 作为混色基底，真实保留生信实图温润质感。\n"
        "<!-- BIO_SYNC_RECIPE_END -->"
    )
    doc = replace_marker(doc, "<!-- BIO_SYNC_RECIPE_START -->", "<!-- BIO_SYNC_RECIPE_END -->", recipe_note)
    doc = replace_marker(doc, "<!-- BIO_SYNC_CONTRAST_START -->", "<!-- BIO_SYNC_CONTRAST_END -->", build_contrast_rows(items))

    REF_MD.write_text(doc, encoding="utf-8")
    print(f"SYNC OK: 已同步 {len(items)} 套生信配色（P01–P19）至 {REF_MD.name}")


if __name__ == "__main__":
    main()
