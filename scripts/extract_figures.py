#!/usr/bin/env python3
"""从论文 PDF 渲染页面或裁剪图/表 PNG。

模式: --render-only | --manifest figures.json | --auto(best-effort, 需复核)。
manifest: [{"paper_ref":"Fig. 3","page":3,"bbox":[x0,y0,x1,y1]}, ...]
bbox 为 PDF 点坐标, 原点左上角, y 向下, 与 pdftotext -bbox 同口径。
manifest/auto 的整页渲染图放 preview/，裁剪图放输出目录根部。
依赖: pdftoppm、pdftotext、Pillow。
"""

import argparse
import json
import os
import re
import subprocess
import sys

try:
    from PIL import Image
    HAS_PIL = True
except ImportError:  # pragma: no cover
    HAS_PIL = False


def render_pages(pdf, out_dir, dpi=150):
    os.makedirs(out_dir, exist_ok=True)
    r = subprocess.run(["pdftoppm", "-png", "-r", str(dpi), pdf, os.path.join(out_dir, "page")],
                       capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=600)
    if r.returncode != 0:
        raise RuntimeError(f"pdftoppm 失败: {r.stderr[:400]}")
    pages = {}
    for filename in sorted(os.listdir(out_dir)):
        match = re.fullmatch(r"page-(\d+)\.png", filename)
        if match:
            pages[int(match.group(1))] = os.path.join(out_dir, filename)
    return pages


def ensure_pages(pdf, out_dir, needed_pages, dpi=150):
    """复用已有 page-*.png，仅对缺失页按需单页渲染，避免重复全量渲染。"""
    preview_dir = os.path.join(out_dir, "preview")
    os.makedirs(preview_dir, exist_ok=True)
    pages = {}
    for search_dir in (preview_dir, out_dir):
        if not os.path.isdir(search_dir):
            continue
        for filename in sorted(os.listdir(search_dir)):
            match = re.fullmatch(r"page-(\d+)\.png", filename)
            if match:
                pages.setdefault(int(match.group(1)), os.path.join(search_dir, filename))
    for page in sorted(needed_pages):
        if page in pages or page < 1:
            continue
        r = subprocess.run(
            ["pdftoppm", "-png", "-r", str(dpi), "-f", str(page), "-l", str(page), pdf,
             os.path.join(preview_dir, "page")],
            capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=300,
        )
        if r.returncode != 0:
            raise RuntimeError(f"pdftoppm 第 {page} 页失败: {r.stderr[:400]}")
        for filename in sorted(os.listdir(preview_dir)):
            match = re.fullmatch(r"page-(\d+)\.png", filename)
            if match:
                pages[int(match.group(1))] = os.path.join(preview_dir, filename)
    return pages


def safe_name(ref):
    s = str(ref or "").strip()
    s = re.sub(r"^图\s*", "Fig_", s)
    s = re.sub(r"^表\s*", "Table_", s)
    return re.sub(r"[^A-Za-z0-9]+", "_", s).strip("_") or "fig"


def crop_one(ref, page, bbox, pages, out_dir, scale, needs_review=False):
    png = pages.get(page)
    if not png:
        return {"paper_ref": ref, "status": "failed", "note": f"page {page} 渲染缺失"}
    filename = safe_name(ref) + ".png"
    try:
        with Image.open(png) as im:
            x0, y0, x1, y1 = [int(round(float(v) * scale)) for v in bbox]
            box = (max(0, x0), max(0, y0), min(im.width, x1), min(im.height, y1))
            if box[2] <= box[0] or box[3] <= box[1]:
                raise ValueError("bbox 裁剪区为空" if not needs_review else "裁剪区为空")
            crop = im.crop(box)
            if needs_review:
                gray = crop.convert("L")
                histogram = gray.histogram()
                nonwhite = sum(histogram[:245]) / max(1, crop.width * crop.height)
                if nonwhite < 0.001:
                    raise ValueError("自动裁剪内容近空白，请改用 --manifest 手动给 bbox")
            crop.save(os.path.join(out_dir, filename))
        result = {"paper_ref": ref, "status": "ok", "path": filename, "page": page}
        if needs_review:
            result["needs_review"] = True
        return result
    except Exception as e:
        return {"paper_ref": ref, "status": "failed", "note": str(e)}


def crop_manifest(pdf, manifest_path, out_dir, dpi=150):
    with open(manifest_path, encoding="utf-8") as f:
        manifest = json.load(f)
    if isinstance(manifest, dict):
        manifest = manifest.get("figures", manifest.get("items", []))
    needed = {
        int(item.get("page", 1))
        for item in manifest
        if (item.get("paper_ref") or item.get("ref")) is not None and item.get("bbox") is not None
    }
    pages = ensure_pages(pdf, out_dir, needed, dpi)
    results = []
    for item in manifest:
        ref, bbox = item.get("paper_ref") or item.get("ref"), item.get("bbox")
        if ref is None or bbox is None:
            results.append({"paper_ref": ref, "status": "skipped", "note": "缺 paper_ref 或 bbox"})
            continue
        page = int(item.get("page", 1))
        if page not in pages:
            results.append({"paper_ref": ref, "status": "failed", "note": f"page {page} 不存在"})
        else:
            results.append(crop_one(ref, page, bbox, pages, out_dir, dpi / 72.0))
    return results


def auto_caption_crop(pdf, out_dir, dpi=150):
    """按图题位置做保守候选裁剪；图裁题注上方，表优先裁题注下方；空白候选直接 failed。"""
    pages = render_pages(pdf, os.path.join(out_dir, "preview"), dpi)
    r = subprocess.run(["pdftotext", "-bbox", pdf, "-"], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=300)
    if r.returncode != 0:
        raise RuntimeError(f"pdftotext -bbox 失败: {r.stderr[:400]}")
    blocks = re.findall(r'<page width="([\d.]+)" height="([\d.]+)">(.*?)</page>', r.stdout, re.S)
    results, seen = [], set()
    for page, (width, height, body) in enumerate(blocks, 1):
        words = re.findall(r'<word xMin="([\d.-]+)" yMin="([\d.-]+)" xMax="([\d.-]+)" yMax="([\d.-]+)">(.*?)</word>', body, re.S)
        captions = []
        for i, (_, y0, _, y1, text) in enumerate(words):
            label = text.strip()
            combined = re.fullmatch(r"(FIG\.?|Fig\.?|Figure|Table|Tab\.?|图|表)\s*([SA]?\d+(?:\.\d+)?)[.:：]?", label, re.I)
            if combined:
                lbl, number = combined.group(1), combined.group(2)
            elif re.fullmatch(r"(?:FIG\.?|Fig\.?|Figure|Table|Tab\.?|图|表)", label, re.I):
                lbl = label
                number = next((m.group(1) for word in words[i + 1:i + 3]
                               if (m := re.fullmatch(r"([SA]?\d+(?:\.\d+)?)[.:：]?", word[4].strip(), re.I))), None)
            else:
                continue
            if number:
                kind = "Table" if (lbl.lower().startswith("tab") or lbl == "表") else "Fig."
                num_norm = number.upper() if number[0].isalpha() else number
                ref = f"{kind} {num_norm}"
                captions.append((float(y0), float(y1), ref, kind))
        sorted_caps = sorted(captions)
        previous_bottom = 0.0
        page_h = float(height)
        for idx, (caption_top, caption_bottom, ref, kind) in enumerate(sorted_caps):
            if ref in seen:
                continue
            seen.add(ref)
            # 同栏上下多图时，用上一题注下沿收窄范围；并列题注不套用此规则。
            top = previous_bottom if previous_bottom < caption_top - 20 else 0.0
            above_bbox = [0, top, float(width), max(top, caption_top - 6)]
            if kind == "Table":
                next_top = next((c[0] - 8 for c in sorted_caps[idx + 1:] if c[0] > caption_bottom + 12), page_h)
                below_bbox = [0, caption_bottom + 4, float(width), max(caption_bottom + 4, next_top)]
                res = crop_one(ref, page, below_bbox, pages, out_dir, dpi / 72.0, True)
                if res.get("status") != "ok":
                    res = crop_one(ref, page, above_bbox, pages, out_dir, dpi / 72.0, True)
                results.append(res)
            else:
                results.append(crop_one(ref, page, above_bbox, pages, out_dir, dpi / 72.0, True))
            previous_bottom = max(previous_bottom, caption_bottom)
    return results


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", required=True)
    ap.add_argument("--out", default="figures")
    ap.add_argument("--render-only", action="store_true")
    ap.add_argument("--manifest")
    ap.add_argument("--auto", action="store_true")
    ap.add_argument("--dpi", type=int, default=150)
    args = ap.parse_args()
    if not HAS_PIL:
        print(json.dumps({"status": "failed", "error": "Pillow 未安装: pip install Pillow"}, ensure_ascii=False))
        sys.exit(2)
    try:
        if args.render_only:
            pages = render_pages(args.pdf, args.out, args.dpi)
            payload = {"status": "ok", "pages": {str(k): v for k, v in pages.items()}}
        elif args.manifest:
            payload = {"status": "ok", "results": crop_manifest(args.pdf, args.manifest, args.out, args.dpi)}
        elif args.auto:
            payload = {"status": "ok", "results": auto_caption_crop(args.pdf, args.out, args.dpi)}
        else:
            print(json.dumps({"status": "error", "error": "指定 --render-only / --manifest / --auto 之一"}, ensure_ascii=False))
            sys.exit(2)
        print(json.dumps(payload, ensure_ascii=False, indent=2))
    except Exception as e:
        print(json.dumps({"status": "failed", "error": str(e)}, ensure_ascii=False))
        sys.exit(1)


if __name__ == "__main__":
    main()
