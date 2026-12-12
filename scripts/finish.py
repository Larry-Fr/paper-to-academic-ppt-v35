#!/usr/bin/env python3
"""从 deck_plan 机械生成 result.json、evidence_map.json、change_log.json、finish_report.json。
模型只维护 deck_plan.json；脚本负责单一来源绑定与校验，不伪造契约字段值。
evidence.items[] 可把每个图/表/文本主张分别绑定到 page、anchor、kind。
"""
import argparse
import hashlib
import json
import os
import re
import unicodedata
FIG_PAT = re.compile(
    r"(?:\b(?:Fig(?:ure)?s?|FIGs?)\.?|图)\s*([SA]?\d+(?:\.\d+)?[a-z]?(?:\s*(?:[-–,]|and|&)\s*[SA]?\d+(?:\.\d+)?[a-z]?)*)",
    re.I,
)
TABLE_PAT = re.compile(
    r"(?:\b(?:Tab(?:le)?s?)\.?|表)\s*([SA]?\d+(?:\.\d+)?[a-z]?(?:\s*(?:[-–,]|and|&)\s*[SA]?\d+(?:\.\d+)?[a-z]?)*)",
    re.I,
)
PERCENT_DIFF = re.compile(r"[+＋\-−]\s*\d+(?:\.\d+)?\s*%")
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
    """去掉子图后缀（如 'Fig. 3a' -> 'Fig. 3'），非子图保持原样。"""
    canon = canonical_ref(ref)
    if not canon:
        return canon
    m = re.match(r"^(Fig\.|Table)\s+([SA]?\d+(?:\.\d+)?)[a-z]$", canon)
    return f"{m.group(1)} {m.group(2)}" if m else canon
def normalize(text):
    """统一连字、跨行断词、引号、数学短横与空白，仅用于原文锚点匹配。"""
    text = unicodedata.normalize("NFKC", text or "").replace("\u00ad", "").replace("\u00a0", " ")
    text = re.sub(r"(\w)-\s*\n\s*(\w)", r"\1\2", text)
    text = text.translate(str.maketrans({
        "“": '"', "”": '"', "‘": "'", "’": "'",
        "–": "-", "—": "-", "\u2212": "-", "\u2010": "-", "\u2011": "-",
    }))
    return re.sub(r"\s+", " ", text).strip()
def dump_json(path, data):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
def read_optional_json(path, default):
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, TypeError, ValueError):
        return default
def refs_from(pattern, prefix, text):
    found = set()
    for match in pattern.finditer(text or ""):
        body = match.group(1)
        for part in re.split(r"\s*(?:,|and|&)\s*", body, flags=re.I):
            part = part.strip()
            if not part:
                continue
            rm = re.fullmatch(r"(\d+)\s*[-–]\s*(\d+)", part)
            if rm:
                start, end = int(rm.group(1)), int(rm.group(2))
                if start <= end and (end - start) <= 20:
                    for num in range(start, end + 1):
                        found.add(canonical_ref(prefix + str(num)))
                    continue
            for token in re.split(r"[-–]", part):
                token = token.strip()
                if re.fullmatch(r"[SA]?\d+(?:\.\d+)?[a-z]?", token, re.I):
                    found.add(canonical_ref(prefix + token))
    return found
def extract_refs_from_text(text):
    return refs_from(FIG_PAT, "Fig. ", text), refs_from(TABLE_PAT, "Table ", text)
def slide_refs(slide):
    evidence = slide.get("evidence", {}) or {}
    raw = (evidence.get("figure_refs", []) + evidence.get("table_refs", [])
           + [x.get("paper_ref") for x in slide.get("figures", []) + slide.get("tables", [])]
           + [(x.get("paper_ref") or x.get("ref")) for x in evidence.get("items", [])])
    seen, out = set(), []
    for ref in raw:
        if not ref:
            continue
        canon = canonical_ref(ref)
        if canon not in seen:
            seen.add(canon)
            out.append(ref)
    return out
def page_total(paper_text, external_count=None):
    if isinstance(external_count, int) and external_count > 0:
        return external_count
    return len([p for p in (paper_text or "").split("\f") if p.strip()]) or None
def locate_text(text, paper_text, allowed_pages=None):
    """返回唯一匹配物理页；无匹配或多义时返回 None，不擅自取第一个。"""
    if not text or not paper_text:
        return None
    needle = normalize(text)
    if not needle:
        return None
    pages = paper_text.split("\f")
    candidates = allowed_pages or range(1, len(pages) + 1)
    matches = [p for p in candidates if isinstance(p, int) and 1 <= p <= len(pages)
               and needle in normalize(pages[p - 1])]
    return matches[0] if len(matches) == 1 else None
def matching_visual(slide, ref):
    target = canonical_ref(ref)
    for item in (slide.get("figures", []) + slide.get("tables", [])):
        if canonical_ref(item.get("paper_ref")) == target:
            return item
    return {}
def evidence_page_bounds(evidence, total_pages, slide_index, problems, prefix=""):
    for page in evidence.get("page_numbers", []):
        if total_pages and isinstance(page, int) and not 1 <= page <= total_pages:
            problems.append({"slide": slide_index, "page": page, "level": "warn",
                             "note": f"{prefix}页码 {page} 超出论文总页数 {total_pages}"})
def infer_single_page(ref, paper_text, declared_pages):
    """仅当声明页唯一且该页文本确实出现该图/表号时返回该页码，否则返回 None。"""
    if not ref or not paper_text or not declared_pages or len(declared_pages) != 1:
        return None
    page = declared_pages[0]
    pages = paper_text.split("\f")
    if not isinstance(page, int) or not 1 <= page <= len(pages):
        return None
    figs_p, tabs_p = extract_refs_from_text(pages[page - 1])
    canon = canonical_ref(ref)
    if canon in figs_p or base_ref(canon) in figs_p or canon in tabs_p or base_ref(canon) in tabs_p:
        return page
    return None
def validate_anchor(anchor, declared_pages, paper_text, slide_index, problems, prefix=""):
    if not anchor or not paper_text:
        return
    pages = paper_text.split("\f")
    allowed = declared_pages or list(range(1, len(pages) + 1))
    norm_anchor = normalize(anchor)
    compact_anchor = re.sub(r"\s+", "", norm_anchor)
    # 校验只要求“至少一个声明页包含锚点”；页码映射的唯一性由 locate_text 另行处理。
    if any(isinstance(p, int) and 1 <= p <= len(pages) and norm_anchor in normalize(pages[p - 1]) for p in allowed):
        return
    if len(compact_anchor) >= 4 and any(
        isinstance(p, int) and 1 <= p <= len(pages) and compact_anchor in re.sub(r"\s+", "", normalize(pages[p - 1]))
        for p in allowed
    ):
        return
    anywhere = [p for p in range(1, len(pages) + 1) if norm_anchor in normalize(pages[p - 1])]
    if not anywhere and len(compact_anchor) >= 4:
        anywhere = [p for p in range(1, len(pages) + 1) if compact_anchor in re.sub(r"\s+", "", normalize(pages[p - 1]))]
    if anywhere:
        problems.append({"slide": slide_index, "anchor": anchor, "level": "error",
                         "declared_pages": declared_pages, "actual_pages": anywhere,
                         "note": f"{prefix}锚点不在声明页码内，实际位于 {anywhere}"})
    else:
        problems.append({"slide": slide_index, "anchor": anchor, "level": "error",
                         "note": f"{prefix}verbatim_anchor 未在论文文本中逐字出现(疑似编造引文或双栏文本被打断)"})
def validate(deck_plan, paper_text, external_page_count=None):
    problems = []
    has_text = bool((paper_text or "").replace("\f", "").strip())
    if paper_text is not None and not has_text:
        problems.append({"level": "error", "source": "paper_text",
                         "note": "论文文本层为空（疑似无文本层扫描件），跳过原文图号与锚点校验；请使用 OCR 或标明局限"})
    text_for_check = paper_text if has_text else None
    figures, tables = extract_refs_from_text(text_for_check) if text_for_check else (None, None)
    total_pages = page_total(text_for_check, external_page_count)
    for slide in deck_plan.get("slides", []):
        index = slide.get("index")
        evidence = slide.get("evidence", {}) or {}
        refs = slide_refs(slide)
        if text_for_check:
            for ref in refs:
                canon = canonical_ref(ref)
                if canon.startswith("Fig. ") and canon not in figures and base_ref(canon) not in figures:
                    problems.append({"slide": index, "ref": ref, "level": "error",
                                     "note": "引用的图号不在论文文本的完整图号清单中(可能张冠李戴/编造)"})
                if canon.startswith("Table ") and canon not in tables and base_ref(canon) not in tables:
                    problems.append({"slide": index, "ref": ref, "level": "error",
                                     "note": "引用的表号不在论文文本的完整表号清单中"})
        evidence_page_bounds(evidence, total_pages, index, problems)
        validate_anchor(evidence.get("verbatim_anchor"), evidence.get("page_numbers"), text_for_check, index, problems)
        items = evidence.get("items") or []
        covered = set()
        for item_position, item in enumerate(items, 1):
            # 显式使用新 schema 时严格执行必填；旧 evidence 才允许不可推断字段为 null。
            for required in ("page", "verbatim_anchor", "kind"):
                if item.get(required) in (None, "", []):
                    problems.append({"slide": index, "item": item_position, "field": required, "level": "error",
                                     "note": f"evidence.items[{item_position}] 缺少必填字段 {required}"})
            ref = item.get("paper_ref") or item.get("ref")
            if ref:
                covered.add(canonical_ref(ref))
            if "page" in item and item.get("page") is not None:
                evidence_page_bounds({"page_numbers": [item.get("page")]}, total_pages, index, problems, "evidence.items ")
            evidence_page_bounds(item, total_pages, index, problems, "evidence.items ")
            validate_anchor(item.get("verbatim_anchor"), item.get("page_numbers") or ([item["page"]] if item.get("page") else None),
                            text_for_check, index, problems, "evidence.items ")
        for ref in refs:
            canon = canonical_ref(ref)
            visual = matching_visual(slide, ref)
            item = next((x for x in items if canonical_ref(x.get("paper_ref") or x.get("ref")) == canon), {})
            if not (item.get("kind") or visual.get("kind") or evidence.get("kind")):
                problems.append({"slide": index, "ref": ref, "level": "warn",
                                 "note": "证据 kind 未标注；应区分 experimental_result/schematic/quoted_statement/derived"})
            resolved_page = (
                item.get("page")
                or visual.get("page")
                or locate_text(visual.get("caption_verbatim"), text_for_check, evidence.get("page_numbers"))
                or infer_single_page(ref, text_for_check, evidence.get("page_numbers"))
            )
            if not resolved_page:
                problems.append({"slide": index, "ref": ref, "level": "warn",
                                 "note": "图/表本体页无法从现有字段或题注唯一推断；evidence_map.page 保留 null"})
        if items:
            missing = [r for r in refs if canonical_ref(r) not in covered]
            if missing:
                problems.append({"slide": index, "refs": missing, "level": "warn",
                                 "note": "这些引用未拆入 evidence.items，已按兼容规则补充映射"})
        elif len(refs) > 1 or len(evidence.get("page_numbers", [])) > 1:
            problems.append({"slide": index, "level": "warn",
                             "note": "多图/多页仍使用单个 evidence；建议拆成 evidence.items，避免页码—锚点混义"})
        visible = " ".join([slide.get("title", ""), slide.get("claim", "")] + [
            b.get("text", "") if isinstance(b, dict) else str(b) for b in slide.get("bullets", [])])
        if PERCENT_DIFF.search(visible):
            problems.append({"slide": index, "level": "warn",
                             "note": "检测到带符号的百分比差值；核对是相对百分比还是绝对百分点，并写明比较对象"})
    return problems
def layout_problems(layout_report):
    problems = []
    for warning in layout_report.get("warnings", []):
        if warning.get("level") == "error" or warning.get("kind") == "missing_image":
            problems.append({"slide": warning.get("slide"), "level": "error",
                             "source": "layout_report", "note": warning.get("note")})
    for problem in layout_report.get("validation", {}).get("problems", []):
        problems.append({"slide": problem.get("slide"), "ref": problem.get("ref"),
                         "level": "error", "source": "figure_list", "note": problem.get("note")})
    return problems
def evidence_entry(slide_index, evidence, ref, kind, page, claim_page, anchor, section, page_numbers,
                   origin="paper", preserved=False):
    canon = canonical_ref(ref) if ref else None
    return {
        "slide": slide_index,
        "paper_figure": canon if canon and canon.startswith("Fig. ") else None,
        "paper_table": canon if canon and canon.startswith("Table ") else None,
        "section": section,
        "page": page,
        "claim_page": claim_page,
        "page_numbers": page_numbers,
        "claim_verbatim_anchor": anchor,
        "kind": kind,
        "origin": origin,
        "preserved": preserved,
    }
def build_evidence_map(deck_plan, slide_offset=0, paper_text=None):
    """schema 1.1：图件页 page 与主张锚点页 claim_page 分离；原 deck 页也保留映射。"""
    entries = []
    for original in range(1, slide_offset + 1):
        entries.append(evidence_entry(original, {}, None, "preserved", None, None, None,
                                      "starting_deck", [], "starting_deck", True))
    for position, slide in enumerate(deck_plan.get("slides", []), 1):
        evidence = slide.get("evidence", {}) or {}
        slide_index = (slide.get("index") or position) + slide_offset
        declared_pages = evidence.get("page_numbers", []) or []
        slide_anchor = evidence.get("verbatim_anchor")
        slide_claim_page = locate_text(slide_anchor, paper_text, declared_pages) if slide_anchor else None
        items = evidence.get("items") or []
        covered = set()
        for item in items:
            ref = item.get("paper_ref") or item.get("ref")
            if ref:
                covered.add(canonical_ref(ref))
            visual = matching_visual(slide, ref) if ref else {}
            anchor = item.get("verbatim_anchor") or slide_anchor
            pages = item.get("page_numbers") or ([item["page"]] if item.get("page") else declared_pages)
            claim_page = locate_text(anchor, paper_text, pages) if anchor else None
            page = item.get("page")
            if page is None and ref:
                page = (
                    visual.get("page")
                    or locate_text(visual.get("caption_verbatim"), paper_text, pages)
                    or infer_single_page(ref, paper_text, pages)
                )
            if page is None and not ref:
                page = claim_page
            entries.append(evidence_entry(slide_index, evidence, ref,
                                          item.get("kind") or visual.get("kind") or evidence.get("kind") or (None if ref else "quoted_statement"),
                                          page, claim_page, anchor, item.get("source") or evidence.get("source"), pages))
        # 兼容旧格式：每个 ref 都保留 page/anchor/kind；歧义页写 null，不再取首项冒充定位。
        for ref in slide_refs(slide):
            if canonical_ref(ref) in covered:
                continue
            visual = matching_visual(slide, ref)
            figure_page = (
                visual.get("page")
                or locate_text(visual.get("caption_verbatim"), paper_text, declared_pages)
                or infer_single_page(ref, paper_text, declared_pages)
            )
            entries.append(evidence_entry(slide_index, evidence, ref,
                                          visual.get("kind") or evidence.get("kind"), figure_page,
                                          slide_claim_page, slide_anchor, evidence.get("source"), declared_pages))
        if not slide_refs(slide) and not items:
            entries.append(evidence_entry(slide_index, evidence, None,
                                          evidence.get("kind") or "quoted_statement", slide_claim_page,
                                          slide_claim_page, slide_anchor, evidence.get("source"), declared_pages))
        elif slide_anchor and items and not any((x.get("verbatim_anchor") or slide_anchor) == slide_anchor and not (x.get("paper_ref") or x.get("ref")) for x in items):
            # 图件条目与页面主张分设，防止 page 同时承担两种语义。
            entries.append(evidence_entry(slide_index, evidence, None, evidence.get("kind") or "quoted_statement",
                                          slide_claim_page, slide_claim_page, slide_anchor, evidence.get("source"), declared_pages))
    return {"schema_version": "1.1", "entries": entries}
def result_slides(deck_plan, slide_offset=0):
    slides = []
    for position, spec in enumerate(deck_plan.get("slides", []), 1):
        item = dict(spec)
        item["index"] = (spec.get("index") or position) + slide_offset
        item["bullets"] = [(b.get("text", "") if isinstance(b, dict) else str(b))
                           for b in spec.get("bullets", [])]
        slides.append(item)
    return slides
def normalize_contract_fields(contract):
    if not contract:
        return []
    # 若误传整份 case.json，自动解包其中的契约子对象
    if isinstance(contract, dict):
        for key in ("output_contract", "result_schema", "expected_output", "contract"):
            if isinstance(contract.get(key), (dict, list)):
                contract = contract[key]
                break
        if isinstance(contract, dict) and isinstance(contract.get("schema"), (dict, list)):
            contract = contract["schema"]
    if isinstance(contract, dict):
        for list_key in ("fields", "required_fields"):
            if list_key in contract:
                contract = contract[list_key]
                break
    if isinstance(contract, dict):
        if isinstance(contract.get("properties"), dict):
            return list(contract["properties"].keys())
        if isinstance(contract.get("required"), list) and (
            "$schema" in contract or contract.get("type") == "object"
        ):
            return [x for x in contract["required"] if isinstance(x, str)]
        meta_keys = {"$schema", "type", "title", "description", "additionalProperties"}
        return [k for k in contract.keys() if k not in meta_keys]
    if not isinstance(contract, list):
        return []
    names = []
    for field in contract:
        name = field if isinstance(field, str) else (field.get("name") or field.get("field") or field.get("key")) if isinstance(field, dict) else None
        if name:
            names.append(name)
    return list(dict.fromkeys(names))
def build_result(deck_plan, case_id, layout_report, problems, output_contract, evidence_map, sources, source_artifacts=None):
    deck = dict(deck_plan.get("deck", {}) or {})
    offset = layout_report.get("slide_offset", 0) or 0
    slides = result_slides(deck_plan, offset)
    total_count = layout_report.get("total_slide_count", len(slides))
    deck.update(slide_count_actual=total_count, slides=slides)
    render = dict(layout_report.get("render", {}) or {})
    render.setdefault("renderer", "LibreOffice (soffice) + pdftoppm")
    render.setdefault("command", None)
    render["warnings"] = [w.get("note") for w in layout_report.get("warnings", [])]
    partial = bool(render.get("error")) or any(p.get("level") == "error" for p in problems)
    page_counts = render.get("page_counts") or {}
    has_pdf = bool(render.get("pdf"))
    has_pngs = bool(render.get("pngs")) and (
        page_counts.get("png") in (None, total_count) or len(render.get("pngs", [])) == total_count
    )
    result = {
        "case_id": case_id or deck_plan.get("case_id"),
        "status": "partial" if partial else "success",
        "status_detail": "机械校验发现错误或渲染失败, 见 finish_report" if partial else "完成",
        "deck": deck, "slides": slides, "deck_title": deck.get("title"),
        "slide_count": total_count, "new_slide_count": len(slides), "slide_offset": offset,
        "evidence_map": evidence_map,
        "deliverables": {
            "pptx": "slides.pptx",
            "pdf_preview": render.get("pdf") if has_pdf else None,
            "png_previews": render.get("pngs", []) if has_pngs else [],
            "evidence_map": "evidence_map.json", "change_log": "change_log.json", "layout_report": "layout_report.json",
        },
        "template": layout_report.get("template") or {"file": None, "master": "default", "font_notes": "未提供模板信息"},
        "rendering": render, "sources": sources, "source_artifacts": source_artifacts or [],
        "uncertainty": deck_plan.get("uncertainty", []), "change_records": deck_plan.get("change_records", []),
        "limits": [p for p in problems if p.get("level") == "error"] if partial else [],
    }
    aliases = {"render": render, "deck_metadata": deck, "evidence": evidence_map,
               "pptx_path": "slides.pptx", "total_slides": total_count, "main_line": deck.get("main_line")}
    unmapped = []
    for field in normalize_contract_fields(output_contract):
        if field in result:
            continue
        if field in aliases:
            result[field] = aliases[field]
        else:
            result[field] = None
            unmapped.append(field)
    if unmapped:
        result["_contract_note"] = "以下 output_contract 字段无法从 deck_plan/运行产物派生，已置 null（未伪造）：" + ", ".join(unmapped)
    return result
def file_artifact(path, role):
    try:
        with open(path, "rb") as f:
            digest = hashlib.sha256(f.read()).hexdigest()
        return {"role": role, "path": path, "sha256": digest, "bytes": os.path.getsize(path)}
    except OSError:
        return {"role": role, "path": path, "sha256": None, "bytes": None}
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--deck-plan", required=True)
    ap.add_argument("--paper-pdf", help="原始论文 PDF；缺省尝试 deck.source_paper")
    ap.add_argument("--paper-text", help="pdftotext 提取的论文全文(含 \\f 页码)")
    ap.add_argument("--page-count", type=int, help="PDF 外部真实页数(如 pdfinfo/PyMuPDF)，优先于文本切分")
    ap.add_argument("--layout-report", help="build_pptx.py 产出的 layout_report.json")
    ap.add_argument("--case-id")
    ap.add_argument("--output-contract", help="case.json 的 output_contract 子对象(JSON 文件)，不要传整份 case.json")
    ap.add_argument("--out", default="/app/output")
    args = ap.parse_args()
    with open(args.deck_plan, encoding="utf-8") as f:
        deck_plan = json.load(f)
    paper_text = None
    if args.paper_text and os.path.isfile(args.paper_text):
        with open(args.paper_text, encoding="utf-8", errors="replace") as f:
            paper_text = f.read()
    layout_report = read_optional_json(args.layout_report, {}) if args.layout_report else {}
    contract = read_optional_json(args.output_contract, None) if args.output_contract else None
    runtime_plan = dict(deck_plan)
    new_count = layout_report.get("new_slide_count")
    if isinstance(new_count, int):
        runtime_plan["slides"] = deck_plan.get("slides", [])[:new_count]
    problems = validate(runtime_plan, paper_text, args.page_count) + layout_problems(layout_report)
    render_error = (layout_report.get("render") or {}).get("error")
    if render_error:
        problems.append({"level": "error", "source": "rendering", "note": f"无完整渲染预览：{render_error}"})
    offset = layout_report.get("slide_offset", 0) or 0
    evidence_map = build_evidence_map(runtime_plan, offset, paper_text)
    paper_pdf = args.paper_pdf or (runtime_plan.get("deck") or {}).get("source_paper")
    if paper_pdf and not os.path.isabs(paper_pdf) and not os.path.isfile(paper_pdf):
        paper_pdf = os.path.join(os.path.dirname(os.path.abspath(args.deck_plan)), paper_pdf)
    if paper_pdf and not os.path.isfile(paper_pdf):
        problems.append({"level": "error", "source": "sources", "note": f"原始 PDF 不存在：{paper_pdf}"})
    elif not paper_pdf:
        problems.append({"level": "error", "source": "sources", "note": "未提供原始 PDF 路径；sources 来源链不完整"})
    sources = [paper_pdf, args.deck_plan, args.paper_text, args.layout_report, args.output_contract]
    template_file = (layout_report.get("template") or {}).get("file")
    sources.append(template_file)
    sources = list(dict.fromkeys(p for p in sources if p))
    roles = ["original_paper" if p == paper_pdf else "template" if p == template_file else "derived_or_input" for p in sources]
    artifacts = [file_artifact(p, role) for p, role in zip(sources, roles)]
    result = build_result(runtime_plan, args.case_id, layout_report, problems, contract, evidence_map, sources, artifacts)
    os.makedirs(args.out, exist_ok=True)
    dump_json(os.path.join(args.out, "evidence_map.json"), evidence_map)
    dump_json(os.path.join(args.out, "result.json"), result)
    dump_json(os.path.join(args.out, "change_log.json"), deck_plan.get("change_records", []))
    report = {
        "status": result["status"], "problems": problems,
        "figure_list_extracted": bool(paper_text), "page_count": page_total(paper_text, args.page_count),
        "evidence_entries": len(evidence_map["entries"]), "layout_error_count": len(layout_problems(layout_report)),
        "original_pdf_in_sources": bool(paper_pdf and os.path.isfile(paper_pdf)),
        "result_path": os.path.join(args.out, "result.json"),
    }
    dump_json(os.path.join(args.out, "finish_report.json"), report)
    errors = [p for p in problems if p.get("level") == "error"]
    warnings_list = [p for p in problems if p.get("level") != "error"]
    print(json.dumps({
        "status": result["status"], "problem_count": len(problems), "error_count": len(errors),
        "warning_count": len(warnings_list), "errors": errors[:5],
        "evidence_entries": len(evidence_map["entries"]), "original_pdf_in_sources": report["original_pdf_in_sources"],
    }, ensure_ascii=False))
if __name__ == "__main__":
    main()
