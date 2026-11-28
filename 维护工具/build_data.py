# -*- coding: utf-8 -*-
"""程序化解析参考资料 md → harness_data.json，供可视化 HTML 嵌入。

数据源（唯一真值）：
  流程图图式库.md          → styles[]（12 主图式 + 6 特殊图式，ASCII 结构图、要点、标杆实图）
  流程图配色体系库.md      → palettes[]（30 套 × 7-8 角色，含 19 套生信联动元数据 + 11 套精选基础）+ role_colors[]（机制通路角色色）+ categories
  中标标书技术路线图实证蒸馏报告.md → antipatterns[]、insights[]、era_evolution[]
解析失败或图片缺失即报错退出，不静默跳过。
"""
import json, re, sys
from pathlib import Path

ROOT = Path(__file__).parent.parent          # harness 根目录（本脚本位于 维护工具/ 内）
REF = ROOT / "参考资料"
OUT = Path(__file__).parent / "harness_data.json"

def read(name):
    return (REF / name).read_text(encoding="utf-8")

# ---------------- 图式库解析 ----------------
def parse_styles():
    doc = read("流程图图式库.md")
    styles = []
    # 主图式：## 式N 标题 ... 直到下一个 ## 式 或 ## 特殊
    main_blocks = re.split(r"\n## (?=式\d+ )", doc)
    for blk in main_blocks[1:]:
        m = re.match(r"式(\d+) ([^\n]+)\n(.*)", blk, re.S)
        if not m:
            continue
        no, title, body = m.group(1), m.group(2).strip(), m.group(3)
        # body 截断到下一个二级标题，防止最后一个主图式吞掉后续全部章节
        body = re.split(r"\n## ", body)[0]
        # 出现频率行（**...**首行）
        freq = ""
        fm = re.search(r"\*\*([^*]+)\*\*", body)
        if fm and "出现频率" in fm.group(1):
            freq = fm.group(1)
        # ASCII 结构图：第一个 ```text 块
        ascii_fig = ""
        am = re.search(r"```text\n(.*?)```", body, re.S)
        if am:
            ascii_fig = am.group(1).rstrip()
        # 画法要点：**画法要点** 节的编号列表
        points = []
        pm = re.search(r"\*\*画法要点\*\*\n(.*?)(?=\n\*\*|\n---|\Z)", body, re.S)
        if pm:
            for line in pm.group(1).strip().splitlines():
                line = line.strip()
                mm = re.match(r"\d+\.\s+(.*)", line)
                if mm:
                    points.append(mm.group(1).strip())
        # 标杆实图链接
        benchmarks = []
        for t, f in re.findall(r"\[([^\]]+)\]\(<\./图式图例/([^>]+)>\)", body):
            benchmarks.append({"label": t, "file": f"参考资料/图式图例/{f}"})
        # 变体 / 警示
        variants = ""
        vm = re.search(r"\*\*变体\*\*：(.+)", body)
        if vm:
            variants = vm.group(1).strip()
        warn = ""
        wm = re.search(r"\*\*警示\*\*：(.+)", body)
        if wm:
            warn = wm.group(1).strip()
        # 一句话识别特征来自总览表
        styles.append({"no": f"式{no}", "title": title, "freq": freq,
                       "ascii": ascii_fig, "points": points,
                       "benchmarks": benchmarks, "variants": variants,
                       "warn": warn, "special": False})
    # 特殊图式表
    tbl = re.search(r"## 特殊图式备查[^\n]*?\n\n?\| 图式 \|[^\n]*?\n\|\s*---\s*\|[^\n]*?\n((?:\|.*\n)+)", doc, re.S)
    if tbl:
        for row in tbl.group(1).strip().splitlines():
            cells = [c.strip() for c in row.strip("|").split("|")]
            if len(cells) >= 4:
                name, feat, bench, note = cells[0], cells[1], cells[2], cells[3]
                bm = re.search(r"\[([^\]]+)\]\(<\./图式图例/([^>]+)>\)", bench)
                benchmarks = []
                if bm:
                    benchmarks.append({"label": bm.group(1), "file": f"参考资料/图式图例/{bm.group(2)}"})
                styles.append({"no": "特殊", "title": name, "freq": "",
                               "ascii": "", "points": [feat, note],
                               "benchmarks": benchmarks, "variants": "",
                               "warn": "", "special": True})
    return styles

# ---------------- 配色库解析 ----------------
def parse_palettes():
    doc = read("流程图配色体系库.md")
    cards = re.split(r"\n### (?=P\d\d )", doc)
    palettes = []
    for blk in cards[1:]:
        m = re.match(r"(P\d\d) ([^\n]+)\n(.*)", blk, re.S)
        if not m:
            continue
        no, name, body = m.group(1), m.group(2).strip(), m.group(3)
        style_m = re.search(r"\*\*风格：\*\* ([^\n]+)", body)
        use_m = re.search(r"\*\*适用内容：\*\* ([^\n]+)", body)
        roles = []
        for rm in re.finditer(r"\| ([^|]+?) \| `(# ?[0-9A-F]{6})` \| `([\d, ]+)` \|", body):
            rname = rm.group(1).strip()
            hexv = rm.group(2).replace(" ", "")
            roles.append({"role": rname, "hex": hexv, "rgb": rm.group(3).strip()})
        # 生信同源元数据（P01–P19）
        bio = None
        bm = re.search(
            r"\*\*生信同源：\*\* `([^`]+)`（([^）]+)）｜纸底 `(#[0-9A-F]{6})`｜原色 ([^｜]+)｜双向 ([^｜]+)｜顺序 ([^\n]+)",
            body,
        )
        if bm:
            bio = {
                "id": bm.group(1),
                "status": bm.group(2),
                "paper": bm.group(3),
                "colors": re.findall(r"#[0-9A-F]{6}", bm.group(4)),
                "diverging": re.findall(r"#[0-9A-F]{6}", bm.group(5)),
                "sequential": re.findall(r"#[0-9A-F]{6}", bm.group(6)),
            }
        # 对比度行（在总表里查）
        contrast = ""
        cm = re.search(rf"\| {no} [^|]+\| ([\d.]+):1 \| ([\d.]+):1 \| ([\d.]+):1 \|", doc)
        if cm:
            contrast = f"文字 {cm.group(1)}:1 / 线 {cm.group(2)}:1 / 重点 {cm.group(3)}:1"
        if roles:
            item = {"no": no, "name": name,
                    "style": style_m.group(1).strip() if style_m else "",
                    "use": use_m.group(1).strip() if use_m else "",
                    "roles": roles, "contrast": contrast}
            if bio:
                item["bio"] = bio
            palettes.append(item)
    # 分类目录（A-D 与 G-H 为色卡目录；E 机制角色色、F 年代实证单列解析）
    cat_m = re.search(r"## 0\. 分类目录.*?(?=\n## 1\. )", doc, re.S)
    categories = []
    if cat_m:
        # 按 "### X." 切段，段内找表格——避免跨段吞行
        segs = re.split(r"\n### (?=[A-H]\. )", cat_m.group(0))
        for seg in segs[1:]:
            hm = re.match(r"([A-H])\. ([^\n（(]*)(?:（([^）)]*)）)?", seg)
            if not hm:
                continue
            letter, cname, csub = hm.group(1), hm.group(2).strip(), (hm.group(3) or "").strip()
            if letter in ("E", "F"):
                continue
            tm = re.search(r"((?:\|[^\n]*\n)+)", seg)
            if not tm:
                continue
            items = []
            for row in tm.group(1).strip().splitlines()[2:]:
                cells = [c.strip() for c in row.strip("|").split("|")]
                if cells and cells[0].startswith("P"):
                    items.append({"no": cells[0], "name": cells[1].strip(), "desc": cells[-1].strip()})
            if items:
                categories.append({"letter": letter, "name": cname, "sub": csub, "items": items})
    # 机制角色色（E类表格）
    role_colors = []
    rm = re.search(r"\| 角色 \| HEX \| RGB \| 用法 \|.*?\n\|\s*---.*?\n((?:\|.*\n)+)", doc)
    if rm:
        for row in rm.group(1).strip().splitlines():
            cells = [c.strip() for c in row.strip("|").split("|")]
            if len(cells) >= 4 and cells[1].startswith("`#"):
                role_colors.append({"role": cells[0], "hex": cells[1].strip("`").replace(" ", ""),
                                    "rgb": cells[2].strip("`"), "usage": cells[3]})
    return palettes, categories, role_colors

# ---------------- 蒸馏报告解析 ----------------
def parse_report():
    doc = read("中标标书技术路线图实证蒸馏报告.md")
    antipatterns = []
    tbl = re.search(r"## 五、高频反模式 TOP5[^\n]*?\n\n?\| 排名 \|[^\n]*?\n\|\s*---\s*\|[^\n]*?\n((?:\|.*\n)+)", doc, re.S)
    if tbl:
        for row in tbl.group(1).strip().splitlines():
            cells = [c.strip() for c in row.strip("|").split("|")]
            if len(cells) >= 4 and cells[0].isdigit():
                ap = re.sub(r"\*\*", "", cells[1])
                ap = re.sub(r"\[([^\]]+)\]\(<[^>]+>\)", r"\1", ap)
                antipatterns.append({"rank": int(cells[0]), "name": ap, "freq": cells[2]})
    insights = []
    im = re.search(r"## 六、对写作者的启示（可直接执行）\n\n(.*?)(?=\n---|\Z)", doc, re.S)
    if im:
        for line in im.group(1).splitlines():
            mm = re.match(r"\d+\.\s+\*\*(.+?)\*\*[：:](.*)", line.strip())
            if mm:
                insights.append({"title": mm.group(1), "body": mm.group(2).strip()})
    eras = []
    em = re.search(r"\| 年代 \| 工具/形状 \| 密度 \| 配色 \|[^\n]*?\n\|\s*---\s*\|[^\n]*?\n((?:\|[\s\S]*?\n)+?)(?=\n[^\|]|\Z)", doc, re.S)
    if em:
        for row in em.group(1).strip().splitlines():
            cells = [c.strip() for c in row.strip("|").split("|")]
            if len(cells) >= 4:
                eras.append({"era": cells[0], "tools": cells[1], "density": cells[2], "color": cells[3]})
    return antipatterns, insights, eras

# ---------------- md 记号清洗（供纯文本渲染） ----------------
def strip_md(s):
    """去掉 **加粗** 与 `代码` 记号，供 HTML 纯文本展示与 JSON 干净输出。"""
    s = re.sub(r"\*\*([^*]+)\*\*", r"\1", s)
    s = s.replace("`", "")
    return s

# ---------------- 校验与输出 ----------------
def main():
    styles = parse_styles()
    palettes, categories, role_colors = parse_palettes()
    antipatterns, insights, eras = parse_report()

    errors = []
    if len(styles) < 12:
        errors.append(f"图式仅解析出 {len(styles)}（应≥12 主图式+特殊）")
    main_styles = [s for s in styles if not s["special"]]
    if len(main_styles) != 12:
        errors.append(f"主图式 {len(main_styles)} != 12")
    if len(palettes) != 30:
        errors.append(f"配色 {len(palettes)} != 30")
    bio_count = sum(1 for p in palettes if p.get("bio"))
    if bio_count != 19:
        errors.append(f"生信联动配色 {bio_count} != 19")
    for p in palettes:
        n_roles = len(p["roles"])
        if n_roles < 7:
            errors.append(f"{p['no']} 角色行仅 {n_roles}")
    if not categories:
        errors.append("分类目录未解析到")
    if len(antipatterns) != 5:
        errors.append(f"反模式 {len(antipatterns)} != 5")
    if len(insights) < 4:
        errors.append(f"启示仅 {len(insights)}")
    if len(eras) != 4:
        errors.append(f"年代 {len(eras)} != 4")

    # 图片引用存在性
    missing_imgs = []
    for s in styles:
        for b in s["benchmarks"]:
            if not (ROOT / b["file"]).exists():
                missing_imgs.append(b["file"])
    if missing_imgs:
        errors.append(f"缺失图片: {missing_imgs}")

    # ASCII 图完整性
    no_ascii = [s["no"] for s in main_styles if not s["ascii"]]
    if no_ascii:
        errors.append(f"主图式缺 ASCII 图: {no_ascii}")

    # 标杆图重复检查
    for s in styles:
        files = [b["file"] for b in s["benchmarks"]]
        if len(files) != len(set(files)):
            errors.append(f"{s['no']} {s['title']} 标杆图重复")

    if errors:
        print("PARSE ERRORS:")
        for e in errors:
            print(" -", e)
        sys.exit(1)

    # md 记号清洗（JSON 是对外发布的数据文件，保持干净）
    def clean_style(s):
        s = dict(s)
        s["title"] = strip_md(s["title"])
        s["freq"] = strip_md(s["freq"])
        s["points"] = [strip_md(x) for x in s["points"]]
        s["variants"] = strip_md(s["variants"])
        s["warn"] = strip_md(s["warn"])
        return s
    styles = [clean_style(s) for s in styles]
    antipatterns = [{**a, "name": strip_md(a["name"])} for a in antipatterns]
    insights = [{**i, "title": strip_md(i["title"]), "body": strip_md(i["body"])} for i in insights]
    eras = [{**e, "tools": strip_md(e["tools"]), "color": strip_md(e["color"]),
             "density": strip_md(e.get("density", ""))} for e in eras]
    categories = [{**c, "name": strip_md(c["name"]),
                   "items": [{**i, "name": strip_md(i["name"]), "desc": strip_md(i["desc"])}
                             for i in c["items"]]} for c in categories]

    data = {
        "version": "2.1",
        "generated": "2026-11-28",
        "styles": styles,
        "palettes": palettes,
        "categories": categories,
        "role_colors": role_colors,
        "antipatterns": antipatterns,
        "insights": insights,
        "eras": eras,
    }
    payload = json.dumps(data, ensure_ascii=False, indent=1)
    OUT.write_text(payload, encoding="utf-8")
    print(f"OK: {len(styles)} styles ({len(main_styles)} main), {len(palettes)} palettes, "
          f"{len(categories)} categories, {len(role_colors)} role-colors, "
          f"{len(antipatterns)} antipatterns, {len(insights)} insights, {len(eras)} eras")
    print(f"size: {OUT.stat().st_size//1024}KB")

    # ---- 生成 30 套精选配色总览矢量图（替代旧版 44 套 PNG，永不漂移） ----
    svg_path = REF / "配色参考" / "30套精选配色总览.svg"
    svg_path.parent.mkdir(parents=True, exist_ok=True)
    svg_path.write_text(build_palette_overview_svg(palettes), encoding="utf-8")
    print(f"SVG rebuilt: {svg_path.relative_to(ROOT)} ({svg_path.stat().st_size//1024}KB)")

    # ---- 重新生成 可视化浏览.html（模板注入，闭合维护链路） ----
    tpl_path = Path(__file__).parent / "可视化浏览.template.html"
    html_path = ROOT / "可视化浏览.html"   # 最终成品输出到根目录，用户双击入口位置不变
    if tpl_path.exists():
        # 防 </script 提前终止：转义 JSON 中可能的 </ 序列
        inline = json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
        tpl = tpl_path.read_text(encoding="utf-8")
        if "__DATA_PLACEHOLDER__" not in tpl:
            print("WARN: 模板缺少 __DATA_PLACEHOLDER__，跳过 HTML 重建")
        else:
            html_path.write_text(tpl.replace("__DATA_PLACEHOLDER__", inline, 1), encoding="utf-8")
            print(f"HTML rebuilt: {html_path.name} ({html_path.stat().st_size//1024}KB)")
    else:
        print("WARN: 找不到 可视化浏览.template.html，仅更新了 JSON")


def _esc_xml(s: str) -> str:
    return (
        str(s)
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def build_palette_overview_svg(palettes: list[dict]) -> str:
    """生成 30 套精选配色矢量总览图（纯标准库，与 md 单源同步）。"""
    cols = 3
    card_w, card_h = 372, 114
    gap_x, gap_y = 18, 14
    pad_x, top_h, bot_h = 28, 76, 36
    rows = (len(palettes) + cols - 1) // cols
    width = pad_x * 2 + cols * card_w + (cols - 1) * gap_x
    height = top_h + rows * card_h + (rows - 1) * gap_y + bot_h

    parts = [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{width}" height="{height}" viewBox="0 0 {width} {height}">',
        '<rect width="100%" height="100%" fill="#FCFBF8"/>',
        '<text x="28" y="34" font-family="Microsoft YaHei UI,PingFang SC,Segoe UI,sans-serif" font-size="20" font-weight="700" fill="#263D49">流程图制作 Harness v2.1 · 30 套精选配色总览</text>',
        '<text x="28" y="56" font-family="Microsoft YaHei UI,PingFang SC,Segoe UI,sans-serif" font-size="12" fill="#5A6C78">P01–P19 生信分析 Harness 同源联动（底色 #FCFBF8，默认 P01 人民币·真实数据奶白版） · P20–P30 精选柔和基础 · 全部通过 W3C AA</text>',
    ]
    for idx, p in enumerate(palettes):
        r, c = divmod(idx, cols)
        x = pad_x + c * (card_w + gap_x)
        y = top_h + r * (card_h + gap_y)
        is_bio = bool(p.get("bio"))
        is_default = p["no"] == "P01"
        stroke = "#B65F6A" if is_default else ("#466E8A" if is_bio else "#CBD5E1")
        bg = "#FFFFFF" if not is_default else "#FCFBF8"
        parts.append(f'<g transform="translate({x},{y})">')
        parts.append(f'<rect x="0" y="0" width="{card_w}" height="{card_h}" rx="10" fill="{bg}" stroke="{stroke}" stroke-width="{1.6 if is_default else 1}"/>')
        badge = "默认认可" if is_default else (p["bio"]["id"] if is_bio else "精选柔和")
        parts.append(f'<text x="12" y="22" font-family="Microsoft YaHei UI,Segoe UI,sans-serif" font-size="13" font-weight="700" fill="#263D49">{_esc_xml(p["no"])} {_esc_xml(p["name"])}</text>')
        parts.append(f'<text x="{card_w - 12}" y="21" text-anchor="end" font-family="Consolas,monospace" font-size="10.5" fill="#64748B">{_esc_xml(badge)}</text>')
        parts.append(f'<text x="12" y="39" font-family="Microsoft YaHei UI,Segoe UI,sans-serif" font-size="10.5" fill="#64748B">{_esc_xml(p.get("style", "")[:26])}</text>')
        roles = p["roles"]
        sw_gap = 4
        sw_w = (card_w - 24 - sw_gap * (len(roles) - 1)) / len(roles)
        for ri, role in enumerate(roles):
            sx = 12 + ri * (sw_w + sw_gap)
            hx = role["hex"]
            parts.append(f'<rect x="{sx:.1f}" y="49" width="{sw_w:.1f}" height="32" rx="4" fill="{hx}" stroke="#334155" stroke-opacity="0.22" stroke-width="0.8"/>')
            parts.append(f'<text x="{sx + sw_w/2:.1f}" y="94" text-anchor="middle" font-family="Consolas,monospace" font-size="8.2" fill="#475569">{hx}</text>')
        parts.append(f'<text x="12" y="107" font-family="Consolas,monospace" font-size="9" fill="#0F766E">{_esc_xml(p.get("contrast", ""))}</text>')
        parts.append("</g>")
    parts.append(f'<text x="{width/2:.0f}" y="{height - 14}" text-anchor="middle" font-family="Microsoft YaHei UI,Segoe UI,sans-serif" font-size="10.5" fill="#64748B">由 维护工具/build_data.py 自动生成 · 唯一数据源：参考资料/流程图配色体系库.md</text>')
    parts.append("</svg>\n")
    return "\n".join(parts)

if __name__ == "__main__":
    main()
