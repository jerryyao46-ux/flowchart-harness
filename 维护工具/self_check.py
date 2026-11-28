# -*- coding: utf-8 -*-
"""流程图制作 Harness · 单命令全域自检工具（v2.1.1）。

检查项目（全部零外部依赖）：
1. Markdown 相对路径链接完整性（0 断链）
2. 图片资源覆盖率（图式图例 / 配色参考 无孤儿残留）
3. 30 套配色 + 7 个 E 类角色色 HEX↔RGB 转换与 W3C AA 对比度重算
4. 分类目录 30/30 完整覆盖
5. 上游生信配色同步漂移检查（当同级 生信分析Harness 存在时）
6. harness_data.json 相对 md 的真实新鲜度 + 30套精选配色总览.svg / 可视化浏览.html 同步校验
7. 无硬编码个人路径（C:\\Users 等）与过时旧版残留（纸灰版 / P41-P59 / 44 套）
"""
from __future__ import annotations

import json
import re
import sys
from pathlib import Path

TOOLS_DIR = Path(__file__).resolve().parent
ROOT = TOOLS_DIR.parent
REF = ROOT / "参考资料"

sys.path.insert(0, str(TOOLS_DIR))
import build_data as bd  # noqa: E402
import sync_bio_palettes as sbp  # noqa: E402


def hex_to_rgb(h: str) -> tuple[int, int, int]:
    h = h.lstrip("#")
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def rel_lum(h: str) -> float:
    def ch(v: int) -> float:
        s = v / 255.0
        return s / 12.92 if s <= 0.03928 else ((s + 0.055) / 1.055) ** 2.4

    r, g, b = hex_to_rgb(h)
    return 0.2126 * ch(r) + 0.7152 * ch(g) + 0.0722 * ch(b)


def contrast(h1: str, h2: str) -> float:
    l1, l2 = rel_lum(h1), rel_lum(h2)
    return (max(l1, l2) + 0.05) / (min(l1, l2) + 0.05)


def _expected_payload_sections() -> dict:
    styles = bd.parse_styles()
    palettes, categories, role_colors = bd.parse_palettes()
    antipatterns, insights, eras = bd.parse_report()

    def clean_style(s):
        s = dict(s)
        s["title"] = bd.strip_md(s["title"])
        s["freq"] = bd.strip_md(s["freq"])
        s["points"] = [bd.strip_md(x) for x in s["points"]]
        s["variants"] = bd.strip_md(s["variants"])
        s["warn"] = bd.strip_md(s["warn"])
        return s

    return {
        "styles": [clean_style(s) for s in styles],
        "palettes": palettes,
        "categories": [
            {
                **c,
                "name": bd.strip_md(c["name"]),
                "items": [{**i, "name": bd.strip_md(i["name"]), "desc": bd.strip_md(i["desc"])} for i in c["items"]],
            }
            for c in categories
        ],
        "role_colors": role_colors,
        "antipatterns": [{**a, "name": bd.strip_md(a["name"])} for a in antipatterns],
        "insights": [{**i, "title": bd.strip_md(i["title"]), "body": bd.strip_md(i["body"])} for i in insights],
        "eras": [
            {
                **e,
                "tools": bd.strip_md(e["tools"]),
                "color": bd.strip_md(e["color"]),
                "density": bd.strip_md(e.get("density", "")),
            }
            for e in eras
        ],
    }


def run_self_check(check_upstream: bool = True) -> dict:
    issues: list[str] = []
    stats: dict[str, int | bool] = {}

    # 1. Markdown 本地链接
    md_files = sorted(ROOT.rglob("*.md"))
    link_count = 0
    for md in md_files:
        txt = re.sub(r"```[\s\S]*?```", "", md.read_text(encoding="utf-8"))
        for m in re.finditer(r"\[([^\]]+)\]\((?:<([^>]+)>|([^)\s]+))\)", txt):
            target = (m.group(2) or m.group(3)).strip()
            if target.startswith(("http://", "https://", "#")):
                continue
            link_count += 1
            t = target.split("#")[0]
            if not (md.parent / t).resolve().exists():
                issues.append(f"断链 [{md.relative_to(ROOT)}]: {target}")
    stats["markdownFiles"] = len(md_files)
    stats["localLinks"] = link_count

    # 2. 图片引用覆盖率
    all_md = "\n".join(p.read_text(encoding="utf-8") for p in md_files)
    img_total = 0
    for sub in ("图式图例", "配色参考"):
        d = REF / sub
        if not d.exists():
            issues.append(f"缺少参考目录: 参考资料/{sub}")
            continue
        for f in sorted(d.iterdir()):
            if f.is_file():
                img_total += 1
                if f.name not in all_md:
                    issues.append(f"未引用图片/孤儿文件: 参考资料/{sub}/{f.name}")
    stats["referenceAssets"] = img_total

    # 3. 配色 HEX↔RGB 与 W3C AA 对比度（30 套主色卡 + 7 个 E 类角色色）
    pal_md = (REF / "流程图配色体系库.md").read_text(encoding="utf-8")
    cards = re.split(r"\n### (?=P\d\d )", pal_md)
    stats["palettes"] = len(cards) - 1
    if len(cards) - 1 != 30:
        issues.append(f"配色卡数量为 {len(cards)-1}，应为 30")
    for blk in cards[1:]:
        m = re.match(r"(P\d\d) ([^\n]+)\n(.*)", blk, re.S)
        if not m:
            continue
        no, _, body = m.group(1), m.group(2).strip(), m.group(3)
        roles = []
        for rm in re.finditer(r"\| ([^|]+?) \| `(# ?[0-9A-Fa-f]{6})` \| `([\d, ]+)` \|", body):
            rname = rm.group(1).strip()
            hx = rm.group(2).replace(" ", "").upper()
            rgbv = rm.group(3).strip()
            exp = "{}, {}, {}".format(*hex_to_rgb(hx))
            if rgbv != exp:
                issues.append(f"RGB 不匹配 {no} {rname}: {hx} -> {rgbv} (应为 {exp})")
            roles.append((rname, hx))
        fills = [h for rn, h in roles if "描边" not in rn and "结构线" not in rn] + ["#FFFFFF"]
        line_hex = [h for rn, h in roles if "结构线" in rn or "普通描边" in rn][0]
        hi_hex = [h for rn, h in roles if "重点描边" in rn][0]
        mt = min(contrast("#374151", f) for f in fills)
        ml = min(contrast(line_hex, f) for f in fills)
        mh = min(contrast(hi_hex, f) for f in fills)
        if mt < 4.5 or ml < 3.0 or mh < 3.0:
            issues.append(f"W3C AA 未达标 {no}: text={mt:.2f}, line={ml:.2f}, hi={mh:.2f}")
        cm = re.search(rf"\| {no} [^|]+\| ([\d.]+):1 \| ([\d.]+):1 \| ([\d.]+):1 \|", pal_md)
        if not cm:
            issues.append(f"对比度总表缺少 {no}")
        else:
            rt, rl, rh = float(cm.group(1)), float(cm.group(2)), float(cm.group(3))
            if abs(rt - mt) > 0.02 or abs(rl - ml) > 0.02 or abs(rh - mh) > 0.02:
                issues.append(f"对比度总表误差 {no}: 表({rt},{rl},{rh}) vs 算({mt:.2f},{ml:.2f},{mh:.2f})")

    # 4. 分类目录、E 类角色色与解析完整性
    exp_sections = _expected_payload_sections()
    styles = exp_sections["styles"]
    palettes = exp_sections["palettes"]
    categories = exp_sections["categories"]
    role_colors = exp_sections["role_colors"]
    antipatterns = exp_sections["antipatterns"]
    insights = exp_sections["insights"]
    eras = exp_sections["eras"]

    stats["styles"] = len(styles)
    stats["roleColors"] = len(role_colors)
    if len(styles) != 18:
        issues.append(f"图式解析数为 {len(styles)}，应为 18")
    cat_pals = [it["no"] for c in categories for it in c["items"]]
    all_pals = [p["no"] for p in palettes]
    if sorted(cat_pals) != sorted(all_pals):
        issues.append(f"分类目录与色卡不一致: 缺 {set(all_pals)-set(cat_pals)} 多 {set(cat_pals)-set(all_pals)}")
    if len(antipatterns) != 5 or len(insights) < 5 or len(eras) != 4 or len(role_colors) != 7:
        issues.append("蒸馏报告/机制角色色解析数量异常")
    for rc in role_colors:
        hx = rc["hex"].upper()
        exp_rgb = "{}, {}, {}".format(*hex_to_rgb(hx))
        if rc["rgb"].strip() != exp_rgb:
            issues.append(f"E类角色色 RGB 不匹配 {rc['role']}: {hx} -> {rc['rgb']} (应为 {exp_rgb})")
        rc_ratio = contrast("#374151", hx)
        if rc_ratio < 4.5:
            issues.append(f"E类角色色 W3C AA 未达标 {rc['role']} ({hx}): {rc_ratio:.2f}:1 < 4.5:1")

    # 5. 上游生信配色漂移检查
    if check_upstream and sbp.BIO_PALETTE_ROOT.exists():
        items = sbp.load_bio_palettes()
        doc_norm = pal_md.replace("\r\n", "\n")
        doc_sync = sbp.replace_marker(doc_norm, "<!-- BIO_SYNC_CAT_START -->", "<!-- BIO_SYNC_CAT_END -->", sbp.build_cat_gh(items))
        doc_sync = sbp.replace_marker(doc_sync, "<!-- BIO_SYNC_OVERVIEW_START -->", "<!-- BIO_SYNC_OVERVIEW_END -->", sbp.build_overview_rows(items))
        doc_sync = sbp.replace_marker(doc_sync, "<!-- BIO_SYNC_CARDS_START -->", "<!-- BIO_SYNC_CARDS_END -->", sbp.build_cards(items))
        doc_sync = sbp.replace_marker(doc_sync, "<!-- BIO_SYNC_CONTRAST_START -->", "<!-- BIO_SYNC_CONTRAST_END -->", sbp.build_contrast_rows(items))
        stats["upstreamBioSynced"] = (doc_norm == doc_sync)
        if doc_norm != doc_sync:
            issues.append("流程图配色体系库.md 落后于上游生信分析Harness，请运行 python 维护工具/sync_bio_palettes.py")

    # 6. JSON（相对 md）/ HTML / SVG 新鲜度
    cur_json_path = TOOLS_DIR / "harness_data.json"
    tpl_path = TOOLS_DIR / "可视化浏览.template.html"
    html_path = ROOT / "可视化浏览.html"
    svg_path = REF / "配色参考" / "30套精选配色总览.svg"
    if not cur_json_path.exists() or not html_path.exists() or not svg_path.exists():
        issues.append("缺少生成产物（harness_data.json / 可视化浏览.html / 30套精选配色总览.svg）")
    else:
        cur_json = json.loads(cur_json_path.read_text(encoding="utf-8"))
        for key, expected_val in exp_sections.items():
            if cur_json.get(key) != expected_val:
                issues.append(f"harness_data.json[{key}] 落后于参考资料 md，请运行 python 维护工具/build_data.py")
        inline = json.dumps(cur_json, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
        exp_html = tpl_path.read_text(encoding="utf-8").replace("__DATA_PLACEHOLDER__", inline, 1)
        if exp_html.replace("\r\n", "\n") != html_path.read_text(encoding="utf-8").replace("\r\n", "\n"):
            issues.append("可视化浏览.html 与模板/JSON 不同步，请运行 python 维护工具/build_data.py")
        exp_svg = bd.build_palette_overview_svg(cur_json["palettes"])
        if exp_svg.replace("\r\n", "\n") != svg_path.read_text(encoding="utf-8").replace("\r\n", "\n"):
            issues.append("30套精选配色总览.svg 与 JSON 不同步，请运行 python 维护工具/build_data.py")

    # 7. 硬编码路径与过时词检查
    forbidden_patterns = [
        (r"C:\\Users\\", "硬编码个人路径"),
        (r"人民币·真实数据纸灰版", "旧版配色名称（应为奶白版）"),
        (r"默认已认可纸灰版", "旧版注释残留（应为奶白版）"),
        (r"P41-P59", "过时色号区间"),
        (r"评审一眼看中！这些技术路线图堪称完美\.html", "已移出的旧微信存档引用"),
        (r"flowDash", "未定义的 CSS 动画名"),
    ]
    for p in sorted(ROOT.rglob("*")):
        if not p.is_file() or p.suffix not in {".md", ".py", ".html", ".json"}:
            continue
        if p.name in {"self_check.py", "CHANGELOG.md"} or "tests" in p.parts:
            continue
        txt = p.read_text(encoding="utf-8", errors="ignore")
        for pat, desc in forbidden_patterns:
            if re.search(pat, txt):
                issues.append(f"残留检查命中 [{p.relative_to(ROOT)}]: {desc}")

    return {
        "ok": len(issues) == 0,
        "issueCount": len(issues),
        "stats": stats,
        "issues": issues,
    }


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    res = run_self_check(check_upstream=("--no-upstream" not in sys.argv))
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0 if res["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())
