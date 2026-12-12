#!/usr/bin/env python3
"""deck_plan.json → 可编辑 slides.pptx + PDF/PNG 预览 + layout_report.json。"""
import argparse, hashlib, json, math, os, re, subprocess, sys, unicodedata
try:
    from pptx import Presentation
    from pptx.util import Emu
    from pptx.enum.shapes import PP_PLACEHOLDER
    from pptx.oxml.ns import qn
    from PIL import Image
    HAS_PPTX = True
except ImportError:  # pragma: no cover
    HAS_PPTX, qn = False, None
if HAS_PPTX:
    TITLE_TYPES, CONTENT_TYPES, SUBTITLE, PICTURE_TYPE = (
        (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE),
        (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT),
        PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.PICTURE,
    )
else:
    TITLE_TYPES, CONTENT_TYPES, SUBTITLE, PICTURE_TYPE = (1, 3), (2, 7), 4, 18
def dump_json(path, data):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
def issue(level, note, **extra):
    return {"level": level, "note": note, **extra}
def check_overflow(shape, text):
    """字号/换行感知预检；最终截断由渲染后的 PDF 文本完整性复核。"""
    try:
        tf = shape.text_frame
        width_pt = Emu(shape.width - tf.margin_left - tf.margin_right).pt
        height_pt = Emu(shape.height - tf.margin_top - tf.margin_bottom).pt
    except Exception:
        return None
    if width_pt <= 0 or height_pt <= 0:
        return None
    try:
        is_title = shape.is_placeholder and shape.placeholder_format.type in TITLE_TYPES
    except Exception:
        is_title = False
    used_height = 0.0
    estimated_lines = 0
    for para in tf.paragraphs:
        sizes = [run.font.size.pt for run in para.runs if run.font.size is not None]
        font_size = max(sizes) if sizes else (40 if is_title else 28)
        units = sum(1.0 if ord(c) > 0x2E80 else 0.56 for c in (para.text or ""))
        lines = max(1, math.ceil(units / max(1.0, width_pt / font_size)))
        estimated_lines += lines
        used_height += lines * font_size * 1.18
        if para.space_after is not None:
            used_height += para.space_after.pt
    if used_height <= height_pt:
        return None
    return issue("warn", "文字可能溢出, 建议缩短要点或移入备注",
                 shape=getattr(shape, "name", "?") or "?", text_preview=(text or "")[:60],
                 est_lines=estimated_lines, est_height_pt=round(used_height, 1),
                 available_height_pt=round(height_pt, 1))
def load_presentation(path):
    return Presentation(path) if path and os.path.isfile(path) else Presentation()
def set_ea_font(run, typeface):
    rPr = run._r.get_or_add_rPr()
    for el in rPr.findall(qn("a:ea")):
        rPr.remove(el)
    ea = rPr.makeelement(qn("a:ea"), {"typeface": typeface})
    latin = rPr.find(qn("a:latin"))
    latin.addnext(ea) if latin is not None else rPr.append(ea)
def apply_cjk_font(prs, typeface):
    for slide in prs.slides:
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    if any(ord(c) > 0x2E80 for c in run.text):
                        set_ea_font(run, typeface)
def pick_layout(prs, name, idx=None):
    """返回 (layout, fallback_reason, fallback_level)。安全回退记 warn，缺占位符兜底记 error。"""
    layouts = prs.slide_layouts
    target = str(name or "").strip().lower()
    for partial in (False, True):
        for layout in layouts:
            candidate = (layout.name or "").strip().lower()
            if target and (candidate == target if not partial else target in candidate):
                return layout, None, None
    if isinstance(idx, int) and 0 <= idx < len(layouts):
        return layouts[idx], None, None
    for layout in layouts:
        types = {ph.placeholder_format.type for ph in layout.placeholders}
        if types.intersection(TITLE_TYPES) and types.intersection(CONTENT_TYPES):
            return layout, f"版式 {name!r} 未找到，已回退到 {layout.name!r}（含标题和正文）", "warn"
    return layouts[0], f"版式 {name!r} 未找到，已回退到第一个版式 {layouts[0].name!r}", "error"
def fill_placeholder(slide, types, text, level=0):
    if isinstance(types, int):
        types = (types,)
    for ph in slide.placeholders:
        if ph.placeholder_format.type not in types:
            continue
        tf = ph.text_frame
        if not (tf.text or "").strip():
            tf.clear()
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text, p.level = text, level
        return ph
    return None
def normalize_bullet(bullet):
    if isinstance(bullet, str):
        return bullet, 0
    if isinstance(bullet, dict):
        return str(bullet.get("text", "")), bullet.get("level", 0)
    return str(bullet), 0
def content_placeholders(slide):
    return [ph for ph in slide.placeholders if ph.placeholder_format.type in CONTENT_TYPES]
def resolve_image_path(item, base_dir):
    raw = item.get("image_path") or item.get("path")
    if not raw or not isinstance(raw, str):
        return None
    candidates = [raw] if os.path.isabs(raw) else [raw, os.path.join(base_dir, raw), os.path.join(base_dir, "figures", raw)]
    return next((c for c in candidates if os.path.isfile(c)), None)
def choose_placement(spec, items, base_dir):
    """显式设置优先；竖长图（高/宽>1.6）默认 full，避免 side 下缩得过小。"""
    explicit = spec.get("placement") or items[0].get("placement")
    if explicit:
        return explicit, "explicit"
    path = resolve_image_path(items[0], base_dir)
    if not path:
        return "side", "default"
    try:
        with Image.open(path) as im:
            ratio = im.height / im.width
        if ratio > 1.6:
            return "full", f"auto_aspect_ratio:{ratio:.2f}"
    except (OSError, TypeError, ValueError, ZeroDivisionError, AttributeError):
        pass
    return "side", "default"
def arrange_regions(slide, prs, placement):
    """动态避让标题，兼容底部标题版式，返回图片可用区域 (x,y,w,h)，坐标均为 EMU。"""
    W, H = prs.slide_width, prs.slide_height
    titles = [ph for ph in slide.placeholders
              if ph.placeholder_format.type in TITLE_TYPES and (ph.text or "").strip()]
    bodies = content_placeholders(slide)
    active_bodies = [ph for ph in bodies if (ph.text or "").strip()] or bodies[:1]
    if titles and min(ph.top for ph in titles) > int(H * 0.45):
        top_limit = min(
            [ph.top for ph in titles] + [ph.top for ph in active_bodies if ph.top > int(H * 0.45)]
        )
        return int(W * 0.05), int(H * 0.05), int(W * 0.90), max(int(H * 0.25), top_limit - int(H * 0.08))
    title_bottom = max((ph.top + ph.height for ph in titles), default=int(H * 0.20))
    safe_top = max(int(H * 0.23), min(int(H * 0.40), title_bottom + int(H * 0.02)))
    if placement == "side":
        for ph in active_bodies:
            ph.left, ph.width = int(W * 0.05), int(W * 0.44)
            ph.top = max(ph.top or int(H * 0.25), safe_top)
            max_h = max(int(H * 0.20), H - ph.top - int(H * 0.08))
            ph.height = min(ph.height or max_h, max_h)
        top = max(active_bodies[0].top if active_bodies and active_bodies[0].top else safe_top, safe_top)
        max_region_h = max(int(H * 0.20), H - top - int(H * 0.08))
        height = min(active_bodies[0].height if active_bodies and active_bodies[0].height else max_region_h, max_region_h)
        return int(W * 0.52), top, int(W * 0.43), height
    has_text = any((ph.text or "").strip() for ph in bodies)
    if has_text:
        for ph in active_bodies:
            ph.left, ph.top = int(W * 0.05), int(H * 0.65)
            ph.width, ph.height = int(W * 0.90), int(H * 0.27)
        return int(W * 0.05), safe_top, int(W * 0.90), max(int(H * 0.25), int(H * 0.63) - safe_top)
    return int(W * 0.05), safe_top, int(W * 0.90), max(int(H * 0.25), H - safe_top - int(H * 0.08))
def slots(region, count):
    x, y, w, h = region
    each = h // max(1, count)
    return [(x, y + i * each, w, each if i < count - 1 else y + h - (y + i * each))
            for i in range(count)]
def fit_box(path, box):
    """按真实宽高比把图片 fit 进 box，返回 (left,top,width,height)。"""
    x, y, max_w, max_h = box
    with Image.open(path) as im:
        px_w, px_h = im.size
    scale = min(max_w / px_w, max_h / px_h)
    w, h = max(1, int(px_w * scale)), max(1, int(px_h * scale))
    return x + (max_w - w) // 2, y + (max_h - h) // 2, w, h
def rect(shape):
    return (shape.left, shape.top, shape.left + shape.width, shape.top + shape.height)
def overlap(a, b):
    return max(0, min(a[2], b[2]) - max(a[0], b[0])) * max(0, min(a[3], b[3]) - max(a[1], b[1]))
def check_slide_layout(slide, inserted, slide_index, prs):
    """只检查本脚本插入的图片，避免误报模板自带装饰。"""
    violations = []
    W, H = prs.slide_width, prs.slide_height
    texts = [shape for shape in slide.shapes if shape.has_text_frame and (shape.text or "").strip()]
    for shape, ref in inserted:
        box = rect(shape)
        if box[0] < 0 or box[1] < 0 or box[2] > W or box[3] > H:
            violations.append(issue("error", "图片越出页面边界", slide=slide_index, ref=ref, kind="picture_out_of_bounds", box=box))
        for ph in texts:
            if overlap(box, rect(ph)) > 0:
                violations.append(issue("error", "图片与正文/标题区域重叠", slide=slide_index, ref=ref, kind="picture_text_overlap", other=ph.name))
    for i, (a, ref_a) in enumerate(inserted):
        for b, ref_b in inserted[i + 1:]:
            if overlap(rect(a), rect(b)) > 0:
                violations.append(issue("error", "同页图片互相重叠", slide=slide_index, ref=f"{ref_a} + {ref_b}", kind="picture_picture_overlap"))
    return violations
def add_picture(slide, item, box, prs, base_dir, warnings, use_placeholder=False):
    """返回 (插入的 Picture 或 None, 引用名)。统一等比 fit_box 完整贴图，避免占位符裁切论文图表。"""
    caption = item.get("caption_verbatim") or item.get("paper_ref")
    ref = item.get("paper_ref") or caption or "image"
    path = resolve_image_path(item, base_dir)
    x, y, w, h = box
    if not path:
        tb = slide.shapes.add_textbox(x, y, w, h)
        tb.text_frame.word_wrap = True
        tb.text_frame.text = f"[图/表: {caption or '未提供'} — 图片未提取或缺失]"
        warnings.append(issue("warn", "图片文件缺失, 已写占位框(不静默跳过)", shape=caption or "image", ref=ref, kind="missing_image"))
        return None, ref
    try:
        left, top, width, height = fit_box(path, box)
        return slide.shapes.add_picture(path, left, top, width=width, height=height), ref
    except Exception as e:
        warnings.append(issue("error", f"图片插入失败: {e}", shape=caption or os.path.basename(path), ref=ref))
        return None, ref
def normalize_render_text(text):
    text = unicodedata.normalize("NFKC", text or "").replace("\u00ad", "")
    text = re.sub(r"(\w)-\s*\n\s*(\w)", r"\1\2", text)
    text = text.translate(str.maketrans({"“": '"', "”": '"', "‘": "'", "’": "'", "–": "-", "—": "-"}))
    return re.sub(r"\s+", "", text).strip().lower()
def tool_version(command):
    try:
        r = subprocess.run(command, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=15)
        return (r.stdout or r.stderr).strip().splitlines()[0]
    except (OSError, subprocess.TimeoutExpired, IndexError):
        return "unknown"
def rendered_text_issues(pptx_path, pdf_path, start_index=1):
    """最终 PDF 逐页逐段核对 PPT 文本；可发现预检漏掉的截断/丢字。"""
    r = subprocess.run(["pdftotext", pdf_path, "-"], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=120)
    if r.returncode != 0:
        raise RuntimeError(f"pdftotext 渲染复核失败: {r.stderr[:300]}")
    pages = r.stdout.split("\f")
    issues = []
    for index, slide in enumerate(Presentation(pptx_path).slides, 1):
        if index < start_index:
            continue
        page_text = normalize_render_text(pages[index - 1] if index <= len(pages) else "")
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            for para in shape.text_frame.paragraphs:
                expected = normalize_render_text(para.text)
                if len(expected) < 4:
                    continue
                if expected not in page_text:
                    issues.append({"slide": index, "shape": shape.name, "text_preview": expected[:100],
                                   "note": "PPT 文本段未完整出现在渲染 PDF 对应页"})
    return issues
def pdf_page_count(pdf_path):
    r = subprocess.run(["pdfinfo", pdf_path], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=30)
    if r.returncode != 0:
        raise RuntimeError(f"pdfinfo 失败: {r.stderr[:300]}")
    match = re.search(r"^Pages:\s*(\d+)", r.stdout, re.M)
    if not match:
        raise RuntimeError("pdfinfo 未返回 Pages")
    return int(match.group(1))
def preview_artifact(path, relative):
    with open(path, "rb") as f:
        digest = hashlib.sha256(f.read()).hexdigest()
    record = {"path": relative, "sha256": digest, "bytes": os.path.getsize(path)}
    if path.endswith(".png"):
        with Image.open(path) as im:
            record["width"], record["height"] = im.size
    return record
def render_previews(pptx_path, out_dir, expected_pages, start_index=1):
    preview_dir = os.path.join(out_dir, "preview")
    os.makedirs(preview_dir, exist_ok=True)
    for name in os.listdir(preview_dir):
        if re.fullmatch(r"slide-\d+\.png", name):
            os.remove(os.path.join(preview_dir, name))
    pdf_path = os.path.join(preview_dir, "preview.pdf")
    raw_pdf = os.path.join(preview_dir, "slides.pdf")
    if os.path.isfile(raw_pdf):
        os.remove(raw_pdf)
    command = (f"soffice --headless --convert-to pdf --outdir {preview_dir} {pptx_path}; "
               f"pdftoppm -png -r 150 {pdf_path} {os.path.join(preview_dir, 'slide')}")
    render = {"renderer": "LibreOffice (soffice) + pdftoppm", "command": command,
              "versions": {"soffice": tool_version(["soffice", "--version"]), "pdftoppm": tool_version(["pdftoppm", "-v"]), "pdftotext": tool_version(["pdftotext", "-v"])},
              "checked": False, "pdf": None, "pngs": [], "error": None, "warnings": [],
              "page_counts": {"pptx": expected_pages, "pdf": None, "png": 0},
              "text_check": {"checked": False, "issue_count": 0, "issues": []}, "artifacts": []}
    errors = []
    try:
        r = subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", preview_dir, pptx_path],
                           capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=300)
        if r.returncode != 0:
            raise RuntimeError(f"soffice 退出码 {r.returncode}: {r.stderr[:500]}")
        if not os.path.isfile(raw_pdf):
            raise RuntimeError("soffice 返回成功但未找到 slides.pdf")
        os.replace(raw_pdf, pdf_path)
        render["pdf"] = "preview/preview.pdf"
        render["page_counts"]["pdf"] = pdf_page_count(pdf_path)
        r2 = subprocess.run(["pdftoppm", "-png", "-r", "150", pdf_path, os.path.join(preview_dir, "slide")],
                            capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=300)
        if r2.returncode != 0:
            raise RuntimeError(f"pdftoppm 退出码 {r2.returncode}: {r2.stderr[:500]}")
        numbered = sorted((int(m.group(1)), name) for name in os.listdir(preview_dir)
                          if (m := re.fullmatch(r"slide-(\d+)\.png", name)))
        width = max(2, len(str(len(numbered))))
        for number, name in numbered:
            target = f"slide-{number:0{width}d}.png"
            if name != target:
                os.replace(os.path.join(preview_dir, name), os.path.join(preview_dir, target))
        render["pngs"] = [f"preview/slide-{number:0{width}d}.png" for number, _ in numbered]
        render["page_counts"]["png"] = len(numbered)
        if not (render["page_counts"]["pdf"] == expected_pages == len(numbered)):
            errors.append("PPTX/PDF/PNG 页数不一致")
        if [n for n, _ in numbered] != list(range(1, len(numbered) + 1)):
            errors.append("PNG 页码不连续")
        text_issues = rendered_text_issues(pptx_path, pdf_path, start_index=start_index)
        render["text_check"] = {"checked": True, "issue_count": len(text_issues), "issues": text_issues}
        if text_issues:
            errors.append(f"渲染后 {len(text_issues)} 段 PPT 文本未完整出现，可能截断或字体映射异常")
        render["artifacts"] = [preview_artifact(pdf_path, "preview/preview.pdf")] + [
            preview_artifact(os.path.join(out_dir, rel), rel) for rel in render["pngs"]]
    except FileNotFoundError as e:
        errors.append(f"渲染工具不可用: {e.filename}")
    except (subprocess.TimeoutExpired, RuntimeError, OSError) as e:
        errors.append(str(e))
    render["error"] = "；".join(errors) if errors else None
    render["checked"] = not errors
    return render
def build(deck_plan, options):
    warnings, violations, placement_decisions = [], [], []
    base_path = options.starting_deck or options.template
    prs = load_presentation(base_path)
    existing_count = len(prs.slides)
    slides = deck_plan.get("slides", [])
    if not slides:
        raise ValueError("deck_plan.slides 为空, 无法生成演示文件")
    original_total = existing_count + len(slides)
    if options.max_slides is not None:
        allowed = max(0, options.max_slides - existing_count)
        if len(slides) > allowed:
            dropped = slides[allowed:]
            slides = slides[:allowed]
            warnings.append(issue("warn", f"页数超限: 总上限 {options.max_slides}, 已有 {existing_count} 页, 计划总页数 {original_total}, 已截断",
                                  shape="deck_plan", dropped_slide_titles=[s.get("title", "") for s in dropped]))
    base_dir = os.path.dirname(os.path.abspath(options.deck_plan))
    picture_total = 0
    for pos, spec in enumerate(slides, 1):
        final_slide_no = (spec.get("index") or pos) + existing_count
        layout, fallback, fallback_level = pick_layout(prs, spec.get("layout"), spec.get("layout_index"))
        slide = prs.slides.add_slide(layout)
        if fallback:
            warnings.append(issue(fallback_level or "warn", fallback, slide=final_slide_no, kind="layout_fallback"))
        title = spec.get("title") or spec.get("claim") or ""
        if title and fill_placeholder(slide, TITLE_TYPES, title) is None:
            warnings.append(issue("error", "标题未能写入：版式缺少标题占位符", slide=final_slide_no))
        if spec.get("subtitle") and fill_placeholder(slide, SUBTITLE, spec["subtitle"]) is None:
            warnings.append(issue("warn", "副标题未能写入：版式缺少副标题占位符", slide=final_slide_no))
        bullets = spec.get("bullets") or spec.get("points") or []
        if not bullets and spec.get("claim") and spec.get("claim") != title and not spec.get("subtitle") and content_placeholders(slide):
            bullets = [spec["claim"]]
        for raw in bullets:
            text, level = normalize_bullet(raw)
            if text and fill_placeholder(slide, CONTENT_TYPES, text, level) is None:
                warnings.append(issue("error", "正文要点未能写入：版式缺少正文占位符",
                                      slide=final_slide_no, text_preview=text[:60]))
        items = spec.get("figures", []) + spec.get("tables", [])
        inserted = []
        if items:
            placement, reason = choose_placement(spec, items, base_dir)
            if placement not in ("side", "full", "top"):
                warnings.append(issue("warn", f"未知图片 placement={placement!r}，按 side 处理", slide=final_slide_no))
                placement, reason = "side", "invalid_fallback"
            placement_decisions.append({"slide": final_slide_no, "placement": placement, "reason": reason})
            region = arrange_regions(slide, prs, placement)
            use_ph = len(items) == 1
            for item, box in zip(items, slots(region, len(items))):
                shape, ref = add_picture(slide, item, box, prs, base_dir, warnings, use_placeholder=use_ph)
                if shape is not None:
                    inserted.append((shape, ref))
        picture_total += len(inserted)
        violations.extend(check_slide_layout(slide, inserted, final_slide_no, prs))
        if spec.get("notes"):
            try:
                slide.notes_slide.notes_text_frame.text = spec["notes"]
            except Exception:
                warnings.append(issue("warn", "备注写入失败", slide=final_slide_no))
        for shape in slide.shapes:
            if shape.has_text_frame:
                warning = check_overflow(shape, getattr(shape, "text", "") or "")
                if warning:
                    warning["slide"] = final_slide_no
                    warnings.append(warning)
    warnings.extend(violations)
    os.makedirs(options.out, exist_ok=True)
    cjk_font = options.cjk_font or "Noto Sans CJK SC"
    apply_cjk_font(prs, cjk_font)
    pptx_path = os.path.join(options.out, "slides.pptx")
    prs.save(pptx_path)
    render = render_previews(pptx_path, options.out, len(prs.slides), start_index=existing_count + 1)
    render["warnings"] = [w["note"] for w in warnings]
    return {
        "slides_count": len(slides), "new_slide_count": len(slides), "existing_slide_count": existing_count,
        "total_slide_count": len(prs.slides), "slide_offset": existing_count,
        "starting_deck_used": bool(options.starting_deck and os.path.isfile(options.starting_deck)),
        "template_used": bool(options.template and os.path.isfile(options.template)),
        "template": {"file": base_path if base_path and os.path.isfile(base_path) else None,
                     "master": getattr(prs.slide_master, "name", None) or "default",
                     "font_notes": f"CJK: {cjk_font}; 保留模板母版与版式"},
        "cjk_font": cjk_font, "layout_names_in_template": [lo.name or "(unnamed)" for lo in prs.slide_layouts],
        "pptx": pptx_path, "warnings": warnings, "placement_decisions": placement_decisions,
        "layout_checks": {"checked": True, "picture_count": picture_total,
                          "violation_count": len(violations), "violations": violations},
        "render": render,
    }
def canonical_ref(ref):
    """将 Fig./Figure/FIG/图/Tab./Table/表 等编号变体统一为 'Fig. <id>' 或 'Table <id>'。"""
    if not ref:
        return ref
    s = re.sub(r"\s+", " ", str(ref).strip())
    m = re.match(r"^(?:Fig(?:ure)?s?|FIGs?|图)\.?\s*([SA]?\d+(?:\.\d+)?)(?:\s*\(([a-z])\)|\s*([a-z]))?$", s, re.I)
    if m:
        sub = (m.group(2) or m.group(3) or "").lower()
        return f"Fig. {m.group(1).upper() if m.group(1)[0].isalpha() else m.group(1)}{sub}"
    m = re.match(r"^(?:Tab(?:le)?s?|表)\.?\s*([SA]?\d+(?:\.\d+)?)(?:\s*\(([a-z])\)|\s*([a-z]))?$", s, re.I)
    if m:
        sub = (m.group(2) or m.group(3) or "").lower()
        return f"Table {m.group(1).upper() if m.group(1)[0].isalpha() else m.group(1)}{sub}"
    return s
def base_ref(ref):
    canon = canonical_ref(ref)
    if not canon:
        return canon
    m = re.match(r"^(Fig\.|Table)\s+([SA]?\d+(?:\.\d+)?)[a-z]$", canon)
    return f"{m.group(1)} {m.group(2)}" if m else canon
def known_figure_refs(data):
    """兼容扁平列表、对象列表、{figures:[],tables:[]} 与 ref→元数据字典。"""
    if isinstance(data, list):
        return set().union(*(known_figure_refs(x) for x in data)) if data else set()
    if isinstance(data, dict):
        direct = data.get("paper_ref") or data.get("ref") or data.get("id")
        if isinstance(direct, str):
            return {canonical_ref(direct)}
        nested = [data[k] for k in ("figures", "tables", "items", "references", "figure_list", "table_list") if k in data]
        if nested:
            return set().union(*(known_figure_refs(x) for x in nested))
        return {canonical_ref(k) for k in data if re.match(r"^(?:Fig(?:ure)?s?|Tab(?:le)?s?|图|表)\.?\s*[SA]?\d+", str(k), re.I)}
    return {canonical_ref(str(data))} if data is not None else set()
def validate(deck_plan, figure_list_path):
    try:
        with open(figure_list_path, encoding="utf-8") as f:
            data = json.load(f)
        known = known_figure_refs(data)
    except Exception as e:
        return False, [issue("error", f"figure_list 读取失败: {e}")]
    problems = []
    for slide in deck_plan.get("slides", []):
        evidence = slide.get("evidence", {}) or {}
        refs = (evidence.get("figure_refs", []) + evidence.get("table_refs", [])
                + [x.get("paper_ref") for x in slide.get("figures", []) + slide.get("tables", [])]
                + [(x.get("paper_ref") or x.get("ref")) for x in evidence.get("items", [])])
        for ref in dict.fromkeys(refs):
            if ref:
                canon = canonical_ref(ref)
                if canon not in known and base_ref(canon) not in known:
                    problems.append(issue("error", "引用的图/表号不在论文清单中", slide=slide.get("index"), ref=ref))
    return not problems, problems
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--deck-plan", required=True)
    ap.add_argument("--template", help="母版/版式模板 .pptx")
    ap.add_argument("--starting-deck", help="已有起始 deck, 追加新页(优先于 --template)")
    ap.add_argument("--max-slides", type=int, help="总页数上限(含起始 deck 原页)")
    ap.add_argument("--cjk-font", help="中文字体(默认 Noto Sans CJK SC)")
    ap.add_argument("--out", default="/app/output")
    ap.add_argument("--validate", help="figure_list.json: 论文图/表清单")
    ap.add_argument("--validate-only", action="store_true")
    args = ap.parse_args()
    if not HAS_PPTX:
        print(json.dumps({"status": "failed", "error": "python-pptx/Pillow 未安装: pip install python-pptx Pillow"}, ensure_ascii=False))
        sys.exit(2)
    with open(args.deck_plan, encoding="utf-8") as f:
        deck_plan = json.load(f)
    if args.max_slides is None:
        declared = (deck_plan.get("deck") or {}).get("max_slides")
        if isinstance(declared, int) and declared > 0:
            args.max_slides = declared
    valid, problems = validate(deck_plan, args.validate) if args.validate else (True, [])
    if args.validate_only:
        print(json.dumps({"ok": valid, "problems": problems}, ensure_ascii=False, indent=2))
        sys.exit(0 if valid else 1)
    report = build(deck_plan, args)
    report["validation"] = {"ok": valid, "problems": problems}
    dump_json(os.path.join(args.out, "layout_report.json"), report)
    print(json.dumps({"slides_count": report["total_slide_count"], "new_slides": report["new_slide_count"],
                      "render_checked": report["render"]["checked"], "render_error": report["render"]["error"],
                      "warning_count": len(report["warnings"]), "layout_violations": len(report["layout_checks"]["violations"]),
                      "validation_ok": valid}, ensure_ascii=False))
if __name__ == "__main__":
    main()
