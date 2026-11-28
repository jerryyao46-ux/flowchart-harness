# -*- coding: utf-8 -*-
"""流程图制作 Harness · PPTX → PDF / PNG 预览导出工具（v2.1.1）。

用途：
  闭合“静态机检（check_pptx.py）+ 最终尺寸视觉预览验收 + PNG/PDF 交付”链路。
  自动探测本机后端：
    - libreoffice（默认首选）：无头 `soffice --headless --convert-to pdf`，再调用 pypdfium2 / PyMuPDF(fitz) / pdftoppm 渲染高清 PNG；
    - powerpoint：Windows 本机 PowerPoint COM 自动化直接导出 PDF 与高分辨率 PNG。

用法：
  python 维护工具/render_preview.py 你的技术路线图.pptx
  python 维护工具/render_preview.py 你的技术路线图.pptx --out-dir previews --dpi 200 --engine auto --json
"""
from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path
from typing import Any


def _find_soffice() -> str | None:
    for cand in ("soffice", "soffice.com", "soffice.exe", "libreoffice"):
        found = shutil.which(cand)
        if found:
            return found
    win_default = Path("C:/Program Files/LibreOffice/program/soffice.com")
    if win_default.exists():
        return str(win_default)
    return None


def _render_pdf_to_pngs(pdf_path: Path, out_dir: Path, stem: str, dpi: int) -> tuple[list[Path], str]:
    pngs: list[Path] = []
    # 1. pypdfium2
    try:
        import pypdfium2 as pdfium  # type: ignore

        doc = pdfium.PdfDocument(str(pdf_path))
        scale = dpi / 72.0
        for idx in range(len(doc)):
            page = doc[idx]
            pil_img = page.render(scale=scale).to_pil()
            out_png = out_dir / (f"{stem}.png" if len(doc) == 1 else f"{stem}_p{idx + 1}.png")
            pil_img.save(out_png)
            pngs.append(out_png)
        doc.close()
        return pngs, "pypdfium2"
    except Exception:
        pass

    # 2. PyMuPDF (fitz)
    try:
        import fitz  # type: ignore

        doc = fitz.open(str(pdf_path))
        zoom = dpi / 72.0
        mat = fitz.Matrix(zoom, zoom)
        for idx, page in enumerate(doc):
            pix = page.get_pixmap(matrix=mat, alpha=False)
            out_png = out_dir / (f"{stem}.png" if len(doc) == 1 else f"{stem}_p{idx + 1}.png")
            pix.save(str(out_png))
            pngs.append(out_png)
        doc.close()
        return pngs, "pymupdf"
    except Exception:
        pass

    # 3. pdftoppm CLI
    pdftoppm = shutil.which("pdftoppm")
    if pdftoppm:
        prefix = out_dir / stem
        subprocess.run(
            [pdftoppm, "-png", "-r", str(dpi), str(pdf_path), str(prefix)],
            check=True,
            capture_output=True,
        )
        pngs = sorted(out_dir.glob(f"{stem}-*.png"))
        if len(pngs) == 1:
            target = out_dir / f"{stem}.png"
            pngs[0].replace(target)
            pngs = [target]
        return pngs, "pdftoppm"

    return [], "none"


def _render_via_libreoffice(pptx_path: Path, out_dir: Path, dpi: int, export_pdf: bool, export_png: bool) -> dict[str, Any]:
    soffice = _find_soffice()
    if not soffice:
        raise RuntimeError("未找到 LibreOffice (soffice)")

    out_dir.mkdir(parents=True, exist_ok=True)
    stem = pptx_path.stem
    with tempfile.TemporaryDirectory(prefix="fc_lo_prof_") as prof_dir:
        prof_uri = Path(prof_dir).resolve().as_uri()
        cmd = [
            soffice,
            f"-env:UserInstallation={prof_uri}",
            "--headless",
            "--norestore",
            "--convert-to",
            "pdf",
            "--outdir",
            str(out_dir),
            str(pptx_path),
        ]
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
        if proc.returncode != 0:
            raise RuntimeError(f"LibreOffice 转换失败 (exit={proc.returncode}): {proc.stderr.strip() or proc.stdout.strip()}")

    pdf_path = out_dir / f"{stem}.pdf"
    if not pdf_path.exists():
        raise RuntimeError(f"LibreOffice 未生成预期 PDF: {pdf_path}")

    png_paths: list[Path] = []
    rasterizer = "skipped"
    if export_png:
        png_paths, rasterizer = _render_pdf_to_pngs(pdf_path, out_dir, stem, dpi)

    if not export_pdf and pdf_path.exists():
        pdf_path.unlink()
        pdf_out = None
    else:
        pdf_out = str(pdf_path)

    return {
        "engine": "libreoffice",
        "rasterizer": rasterizer,
        "pdf": pdf_out,
        "pngs": [str(p) for p in png_paths],
    }


def _render_via_powerpoint(pptx_path: Path, out_dir: Path, dpi: int, export_pdf: bool, export_png: bool) -> dict[str, Any]:
    try:
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise RuntimeError("使用 PowerPoint 引擎需要 pywin32 (win32com.client)") from exc

    out_dir.mkdir(parents=True, exist_ok=True)
    stem = pptx_path.stem
    pdf_path = (out_dir / f"{stem}.pdf").resolve()
    app = win32com.client.Dispatch("PowerPoint.Application")
    pres = None
    png_paths: list[Path] = []
    try:
        pres = app.Presentations.Open(str(pptx_path.resolve()), WithWindow=False, ReadOnly=True)
        if export_pdf:
            pres.SaveAs(str(pdf_path), 32)  # ppSaveAsPDF = 32
        if export_png:
            # PageSetup 单位为磅（1 in = 72 pt）
            px_w = max(800, int(round(pres.PageSetup.SlideWidth / 72.0 * dpi)))
            px_h = max(600, int(round(pres.PageSetup.SlideHeight / 72.0 * dpi)))
            total = pres.Slides.Count
            for idx in range(1, total + 1):
                out_png = (out_dir / (f"{stem}.png" if total == 1 else f"{stem}_p{idx}.png")).resolve()
                pres.Slides(idx).Export(str(out_png), "PNG", px_w, px_h)
                png_paths.append(out_png)
    finally:
        if pres is not None:
            pres.Close()
        app.Quit()

    return {
        "engine": "powerpoint",
        "rasterizer": "powerpoint-com",
        "pdf": str(pdf_path) if export_pdf and pdf_path.exists() else None,
        "pngs": [str(p) for p in png_paths],
    }


def render_preview(
    pptx_path: Path,
    *,
    out_dir: Path | None = None,
    dpi: int = 200,
    engine: str = "auto",
    export_pdf: bool = True,
    export_png: bool = True,
) -> dict[str, Any]:
    if not pptx_path.exists():
        raise FileNotFoundError(f"找不到 PPTX 文件: {pptx_path}")
    target_dir = out_dir or pptx_path.parent
    t0 = time.perf_counter()

    errors: list[str] = []
    engines = ["libreoffice", "powerpoint"] if engine == "auto" else [engine]
    result: dict[str, Any] | None = None
    for eng in engines:
        try:
            if eng == "libreoffice":
                result = _render_via_libreoffice(pptx_path, target_dir, dpi, export_pdf, export_png)
            elif eng == "powerpoint":
                result = _render_via_powerpoint(pptx_path, target_dir, dpi, export_pdf, export_png)
            else:
                raise ValueError(f"未知渲染引擎: {eng}")
            break
        except Exception as exc:
            errors.append(f"{eng}: {exc}")

    if result is None:
        raise RuntimeError("所有预览渲染引擎均不可用 -> " + " ; ".join(errors))

    result["source"] = str(pptx_path)
    result["dpi"] = dpi
    result["elapsedSec"] = round(time.perf_counter() - t0, 2)
    return result


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description="流程图制作 Harness · PPTX 预览导出工具（PDF / PNG）")
    ap.add_argument("pptx", type=Path, help="源 .pptx 文件路径")
    ap.add_argument("--out-dir", type=Path, default=None, help="输出目录（默认与源文件同目录）")
    ap.add_argument("--dpi", type=int, default=200, help="PNG 渲染分辨率（默认 200 DPI）")
    ap.add_argument("--engine", choices=("auto", "libreoffice", "powerpoint"), default="auto", help="渲染引擎")
    ap.add_argument("--no-pdf", action="store_true", help="仅输出 PNG，不保留 PDF")
    ap.add_argument("--no-png", action="store_true", help="仅输出 PDF，不渲染 PNG")
    ap.add_argument("--json", action="store_true", help="以 JSON 格式输出结果")
    args = ap.parse_args()

    res = render_preview(
        args.pptx,
        out_dir=args.out_dir,
        dpi=args.dpi,
        engine=args.engine,
        export_pdf=not args.no_pdf,
        export_png=not args.no_png,
    )
    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
    else:
        print(f"PREVIEW OK ({res['engine']} / {res['rasterizer']}, {res['elapsedSec']}s)")
        if res["pdf"]:
            print(f"  PDF: {res['pdf']}")
        for png in res["pngs"]:
            print(f"  PNG: {png}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
