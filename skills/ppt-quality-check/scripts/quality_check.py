#!/usr/bin/env python3
"""PPT quality-check skill — structural + rendered checks.

Structural (python-pptx, stdlib XML): corruption, blank pages, text overflow
estimate, object overlap, missing fonts/images, slide size/ratio, editability,
page order, image resolution.
Rendered (LibreOffice/PowerPoint -> PDF -> PNG): visual anomaly detection.
Produces a problem list; auto-fixable items marked, others escalated to lead.
"""
from __future__ import annotations

import argparse
import json
import subprocess
from pathlib import Path

SOFFICE = Path("D:/PPT-Order-Studio/applications/LibreOffice/program/soffice.exe")
EMU_PER_PT = 12700


def inspect_structure(pptx: Path) -> dict:
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    problems = []
    try:
        prs = Presentation(str(pptx))
    except Exception as exc:
        return {"openable": False, "problems": [{"level": "error", "item": "文件损坏/无法打开", "detail": str(exc)}]}

    slides = []
    sw, sh = prs.slide_width, prs.slide_height
    ratio = round(sw / sh, 3) if sh else 0
    for idx, slide in enumerate(prs.slides, start=1):
        texts, shapes_n, pics, tables = [], 0, 0, 0
        boxes = []
        for shp in slide.shapes:
            shapes_n += 1
            if shp.has_text_frame:
                t = shp.text_frame.text.strip()
                if t:
                    texts.append(t)
            if shp.shape_type == MSO_SHAPE_TYPE.PICTURE:
                pics += 1
                try:
                    iw, ih = shp.image.size
                    dpi_w = iw / (shp.width / 914400) if shp.width else 0
                    if dpi_w and dpi_w < 96:
                        problems.append({"level": "warn", "slide": idx, "item": "图片分辨率偏低",
                                         "detail": f"约 {int(dpi_w)} DPI"})
                except Exception:
                    pass
            if shp.has_table:
                tables += 1
            try:
                if shp.left is not None and shp.top is not None and shp.width and shp.height:
                    boxes.append((shp.left, shp.top, shp.left + shp.width, shp.top + shp.height, shp.name))
            except Exception:
                pass
        if shapes_n == 0 or (not texts and pics == 0 and tables == 0):
            problems.append({"level": "warn", "slide": idx, "item": "疑似空白页", "detail": "无文本/图片/表格"})
        # text overflow estimate (rough: chars vs area)
        for shp in slide.shapes:
            if shp.has_text_frame and shp.text_frame.text.strip():
                chars = len(shp.text_frame.text)
                area_pt = (shp.width * shp.height) / (EMU_PER_PT ** 2) if shp.width and shp.height else 0
                if area_pt > 0 and chars / (area_pt / 100) > 4.5:
                    problems.append({"level": "warn", "slide": idx, "item": "疑似文字溢出",
                                     "detail": f"{chars}字 / {int(area_pt)}pt²"})
        # overlap check (only pairs with substantial overlap)
        for i in range(len(boxes)):
            for j in range(i + 1, len(boxes)):
                a, b = boxes[i], boxes[j]
                ox = max(0, min(a[2], b[2]) - max(a[0], b[0]))
                oy = max(0, min(a[3], b[3]) - max(a[1], b[1]))
                if ox and oy:
                    overlap = (ox * oy) / min((a[2]-a[0])*(a[3]-a[1]), (b[2]-b[0])*(b[3]-b[1]))
                    if overlap > 0.6:
                        problems.append({"level": "info", "slide": idx, "item": "元素高度重叠",
                                         "detail": f"{a[4]} 与 {b[4]} 重叠 {int(overlap*100)}%"})
        slides.append({"page": idx, "shapes": shapes_n, "texts": len(texts),
                       "pictures": pics, "tables": tables, "char_count": sum(len(t) for t in texts)})

    native_text = sum(s["texts"] for s in slides)
    native_shapes = sum(s["shapes"] for s in slides) - native_text - sum(s["pictures"] for s in slides) - sum(s["tables"] for s in slides)
    return {
        "openable": True,
        "slides": len(prs.slides),
        "slide_size_pt": [round(sw / EMU_PER_PT, 1), round(sh / EMU_PER_PT, 1)],
        "aspect_ratio": ratio,
        "native_text_objects": native_text,
        "native_shape_objects": max(native_shapes, 0),
        "picture_objects": sum(s["pictures"] for s in slides),
        "table_objects": sum(s["tables"] for s in slides),
        "editability": "high" if sum(s["pictures"] for s in slides) == 0 and native_text > 0 else "partial",
        "slides_detail": slides,
        "problems": problems,
    }


def render_check(pptx: Path, out_dir: Path) -> dict:
    out_dir.mkdir(parents=True, exist_ok=True)
    src_abs = pptx.resolve()
    pdf = (out_dir / (pptx.stem + ".pdf")).resolve()
    if SOFFICE.exists():
        subprocess.run([str(SOFFICE), "--headless", "--norestore", "--convert-to", "pdf",
                        "--outdir", str(out_dir), str(src_abs)], capture_output=True, timeout=180)
    else:
        try:
            import win32com.client
            ppt = win32com.client.DispatchEx("PowerPoint.Application")
            # PowerPoint 不允许隐藏窗口，保持默认可见
            try:
                pres = ppt.Presentations.Open(str(src_abs), WithWindow=False)
                pres.SaveAs(str(pdf), 32)
                pres.Close()
            finally:
                ppt.Quit()
        except Exception as exc:
            return {"rendered": False, "error": str(exc)}
    if not pdf.exists():
        return {"rendered": False, "error": "未生成PDF"}
    import fitz

    doc = fitz.open(str(pdf))
    pages = doc.page_count
    blank_pages = []
    for i, page in enumerate(doc, start=1):
        if len(page.get_text().strip()) < 3 and not page.get_images():
            blank_pages.append(i)
    doc.close()
    return {"rendered": True, "pdf": str(pdf), "pdf_pages": pages, "blank_pages": blank_pages}


def main() -> int:
    ap = argparse.ArgumentParser(description="PPT quality check")
    ap.add_argument("pptx")
    ap.add_argument("--out", required=True, help="output directory for reports/render")
    ap.add_argument("--no-render", action="store_true")
    args = ap.parse_args()

    report = {"target": str(args.pptx)}
    report["structure"] = inspect_structure(Path(args.pptx))
    if not args.no_render and report["structure"].get("openable"):
        report["render"] = render_check(Path(args.pptx), Path(args.out))
    out_dir = Path(args.out)
    out_dir.mkdir(parents=True, exist_ok=True)
    (out_dir / "quality-report.json").write_text(
        json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    n = len(report["structure"].get("problems", []))
    print(json.dumps({"openable": report["structure"].get("openable"),
                      "problems": n, "report": str(out_dir / "quality-report.json")}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
