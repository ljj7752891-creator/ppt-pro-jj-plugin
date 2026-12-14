#!/usr/bin/env python3
"""OOXML precision template filler for Mode B.

Updates unpacked slide XML by shape name (or "id:<cNvPr_id>") while preserving:
- <p:spPr> styling, <p:timing> animations, <p:transition> / Morph (!!) names
- Original <a:pPr> paragraph styling, <a:rPr> font/color/weight/bold/sz, and <a:hlinkClick>
- Slide display order via ppt/presentation.xml sldIdLst (also accepts "slideN.xml" keys)

P0-5 & P0-6 protections:
- Explicit `is not None` checks for all lxml Elements (never rely on element truthiness)
- Refuses ambiguous duplicate shape names with explicit slide + shape error (supports "id:<id>")
- In-place run text replacement when possible to preserve mixed run structure & hyperlinks
- Read-only text overflow risk warning (never auto-modifies font size or coordinates)
"""
from __future__ import annotations
import argparse
import copy
import json
import math
import re
import sys
from pathlib import Path
from lxml import etree

EMU_PER_PT = 12700
NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
A_NS = f"{{{NS['a']}}}"
P_NS = f"{{{NS['p']}}}"
R_NS = f"{{{NS['r']}}}"


def configure_utf8_stdio():
    for stream_name in ("stdout", "stderr"):
        stream = getattr(sys, stream_name, None)
        if stream is not None and hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def _resolve_rel(base_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    b = base_part.rsplit("/", 1)[0] if "/" in base_part else ""
    parts = (b + "/" + target).split("/") if b else target.split("/")
    out = []
    for part in parts:
        if part == "..":
            if out:
                out.pop()
        elif part not in (".", ""):
            out.append(part)
    return "/".join(out)


def resolve_slide_path(base: Path, page_key: str) -> Path | None:
    """Resolve slide path by explicit 'slideN.xml' OR 1-based sldIdLst display order."""
    key_str = str(page_key).strip()
    if key_str.lower().endswith(".xml"):
        cand = base / "ppt" / "slides" / Path(key_str).name
        return cand if cand.is_file() else None

    idx = int(key_str)
    pres_xml = base / "ppt" / "presentation.xml"
    pres_rels_xml = base / "ppt" / "_rels" / "presentation.xml.rels"
    if pres_xml.is_file() and pres_rels_xml.is_file():
        pres_root = etree.parse(str(pres_xml)).getroot()
        rels_root = etree.parse(str(pres_rels_xml)).getroot()
        relmap = {rel.get("Id"): rel.get("Target") for rel in rels_root}
        ordered = []
        for sld_id in pres_root.xpath(".//p:sldIdLst/p:sldId", namespaces=NS):
            rid = sld_id.get(f"{R_NS}id")
            tgt = relmap.get(rid)
            if tgt:
                part = _resolve_rel("ppt/presentation.xml", tgt)
                p = base / part
                if p.is_file():
                    ordered.append(p)
        if 1 <= idx <= len(ordered):
            return ordered[idx - 1]
        if ordered:
            return None

    fallback = base / "ppt" / "slides" / f"slide{idx}.xml"
    return fallback if fallback.is_file() else None


def _extract_template_rpr(p_elem):
    """Clone the first <a:rPr> (or <a:endParaRPr>) from a paragraph as style template."""
    for r in p_elem.findall(f"{A_NS}r"):
        rpr = r.find(f"{A_NS}rPr")
        if rpr is not None:
            return copy.deepcopy(rpr)
    end_rpr = p_elem.find(f"{A_NS}endParaRPr")
    if end_rpr is not None:
        rpr = etree.Element(f"{A_NS}rPr", dict(end_rpr.attrib))
        for child in end_rpr:
            rpr.append(copy.deepcopy(child))
        return rpr
    return None


def _build_paragraph(template_p, template_rpr, text: str, font_size_pt=None):
    """Build a clean <a:p> cloned from template_p's pPr/endParaRPr with a single run."""
    new_p = etree.Element(f"{A_NS}p")
    ppr = template_p.find(f"{A_NS}pPr")
    if ppr is not None:
        new_p.append(copy.deepcopy(ppr))

    r = etree.SubElement(new_p, f"{A_NS}r")
    if template_rpr is not None:
        rpr = copy.deepcopy(template_rpr)
    else:
        rpr = etree.Element(f"{A_NS}rPr", {"lang": "zh-CN", "dirty": "0"})
    if font_size_pt is not None:
        rpr.set("sz", str(int(round(float(font_size_pt) * 100))))
    r.append(rpr)

    t = etree.SubElement(r, f"{A_NS}t")
    t.text = text

    end_rpr = template_p.find(f"{A_NS}endParaRPr")
    if end_rpr is not None:
        ep = copy.deepcopy(end_rpr)
        if font_size_pt is not None:
            ep.set("sz", str(int(round(float(font_size_pt) * 100))))
        new_p.append(ep)
    return new_p


def _update_paragraph_inplace(p_elem, fallback_rpr, text: str, font_size_pt=None) -> bool:
    """Update paragraph text in-place while preserving existing <a:r> / <a:rPr> / <a:hlinkClick>.

    Returns True if updated in-place, False if paragraph has no <a:r> runs.
    """
    runs = p_elem.findall(f"{A_NS}r")
    if not runs:
        return False

    first_run = runs[0]
    first_rpr = first_run.find(f"{A_NS}rPr")
    if first_rpr is None and fallback_rpr is not None:
        first_rpr = copy.deepcopy(fallback_rpr)
        first_run.insert(0, first_rpr)
    if first_rpr is not None and font_size_pt is not None:
        first_rpr.set("sz", str(int(round(float(font_size_pt) * 100))))

    t_elem = first_run.find(f"{A_NS}t")
    if t_elem is None:
        t_elem = etree.SubElement(first_run, f"{A_NS}t")
    t_elem.text = text

    # Remove extra runs only if needed, while preserving hyperlink on first_run if it lacked one
    if len(runs) > 1:
        for extra_r in runs[1:]:
            if first_rpr is not None and first_rpr.find(f"{A_NS}hlinkClick") is None:
                extra_rpr = extra_r.find(f"{A_NS}rPr")
                if extra_rpr is not None:
                    hl = extra_rpr.find(f"{A_NS}hlinkClick")
                    if hl is not None:
                        first_rpr.append(copy.deepcopy(hl))
            p_elem.remove(extra_r)

    end_rpr = p_elem.find(f"{A_NS}endParaRPr")
    if end_rpr is not None and font_size_pt is not None:
        end_rpr.set("sz", str(int(round(float(font_size_pt) * 100))))
    return True


def _apply_xfrm(sp_elem, xfrm_spec: dict):
    sp_pr = sp_elem.find(f"{P_NS}spPr")
    if sp_pr is None:
        return
    xfrm = sp_pr.find(f"{A_NS}xfrm")
    if xfrm is None:
        return
    off = xfrm.find(f"{A_NS}off")
    ext = xfrm.find(f"{A_NS}ext")
    if off is not None:
        if "x" in xfrm_spec:
            off.set("x", str(int(round(float(xfrm_spec["x"]) * EMU_PER_PT))))
        if "y" in xfrm_spec:
            off.set("y", str(int(round(float(xfrm_spec["y"]) * EMU_PER_PT))))
        if "dx" in xfrm_spec:
            cur_x = int(off.get("x", 0))
            off.set("x", str(cur_x + int(round(float(xfrm_spec["dx"]) * EMU_PER_PT))))
        if "dy" in xfrm_spec:
            cur_y = int(off.get("y", 0))
            off.set("y", str(cur_y + int(round(float(xfrm_spec["dy"]) * EMU_PER_PT))))
    if ext is not None:
        if "cx" in xfrm_spec:
            ext.set("cx", str(int(round(float(xfrm_spec["cx"]) * EMU_PER_PT))))
        if "cy" in xfrm_spec:
            ext.set("cy", str(int(round(float(xfrm_spec["cy"]) * EMU_PER_PT))))


def _check_overflow_risk(sp_elem, paras: list[str], font_size_pt, shape_label: str) -> str | None:
    """Read-only overflow risk check; never mutates font size or geometry."""
    sp_pr = sp_elem.find(f"{P_NS}spPr")
    if sp_pr is None:
        return None
    xfrm = sp_pr.find(f"{A_NS}xfrm")
    if xfrm is None:
        return None
    ext = xfrm.find(f"{A_NS}ext")
    if ext is None:
        return None
    try:
        cx_pt = int(ext.get("cx", 0)) / EMU_PER_PT
        cy_pt = int(ext.get("cy", 0)) / EMU_PER_PT
    except ValueError:
        return None
    if cx_pt <= 0 or cy_pt <= 0:
        return None

    sz_pt = float(font_size_pt) if font_size_pt is not None else None
    if sz_pt is None:
        for rpr in sp_elem.findall(f".//{A_NS}rPr"):
            sz_attr = rpr.get("sz")
            if sz_attr and sz_attr.isdigit():
                sz_pt = int(sz_attr) / 100.0
                break
    if sz_pt is None or sz_pt <= 0:
        sz_pt = 18.0

    usable_w = max(10.0, cx_pt - 14.0)
    usable_h = max(10.0, cy_pt - 10.0)
    est_lines = 0
    for line in paras:
        # CJK chars ~ 1.0 * sz_pt, ASCII ~ 0.55 * sz_pt
        line_w = sum(sz_pt * (1.0 if ord(ch) > 127 else 0.55) for ch in line)
        est_lines += max(1, int(math.ceil(line_w / usable_w)))
    est_h = est_lines * sz_pt * 1.25
    if est_h > usable_h * 1.15:
        return f"{shape_label}: 估算文本高度 {est_h:.1f}pt 超出框高 {cy_pt:.1f}pt（存在溢出风险，请人工核对预览）"
    return None


def _normalize_spec(raw_spec):
    if isinstance(raw_spec, str):
        return {"paragraphs": raw_spec.split("\n"), "font_size_pt": None, "xfrm": None}
    if isinstance(raw_spec, list):
        return {"paragraphs": [str(x) for x in raw_spec], "font_size_pt": None, "xfrm": None}
    if isinstance(raw_spec, dict):
        paras = None
        if "paragraphs" in raw_spec and raw_spec["paragraphs"] is not None:
            paras = [str(x) for x in raw_spec["paragraphs"]]
        elif "text" in raw_spec and raw_spec["text"] is not None:
            paras = str(raw_spec["text"]).split("\n")
        return {
            "paragraphs": paras,
            "font_size_pt": raw_spec.get("font_size_pt"),
            "xfrm": raw_spec.get("xfrm"),
        }
    raise ValueError(f"Unsupported mapping value type: {type(raw_spec)}")


def _find_target_shapes(tree, selector: str):
    """Lookup shapes by 'id:<id>' or exact cNvPr/@name."""
    if selector.startswith("id:"):
        sid = selector[3:].strip()
        return tree.xpath("//p:sp[p:nvSpPr/p:cNvPr[@id=$sid]]", namespaces=NS, sid=sid)
    return tree.xpath("//p:sp[p:nvSpPr/p:cNvPr[@name=$n]]", namespaces=NS, n=selector)


def fill_slide(slide_path: Path, mapping: dict, dry_run=False, max_chars=None, page_label: str = ""):
    tree = etree.parse(str(slide_path))
    changed, missing, ambiguous, warnings = [], [], [], []

    for shape_selector, raw_spec in mapping.items():
        nodes = _find_target_shapes(tree, shape_selector)
        if not nodes:
            missing.append(shape_selector)
            continue
        if len(nodes) > 1:
            ids = []
            for n in nodes:
                cnv = n.find(f"{P_NS}nvSpPr/{P_NS}cNvPr")
                ids.append(cnv.get("id") if cnv is not None else "?")
            msg = f"Slide {page_label or slide_path.name}: 重名 Shape '{shape_selector}' 出现 {len(nodes)} 次 (ids={ids})，已拒绝静默覆盖，请改用 'id:<编号>'"
            ambiguous.append(msg)
            print(f"ERROR: {msg}", file=sys.stderr)
            continue

        sp = nodes[0]
        spec = _normalize_spec(raw_spec)
        paras = spec["paragraphs"]
        font_size_pt = spec["font_size_pt"]
        xfrm_spec = spec["xfrm"]

        if paras is not None:
            tx_body = sp.find(f"{P_NS}txBody")
            if tx_body is None:
                missing.append(shape_selector)
                continue
            existing_ps = tx_body.findall(f"{A_NS}p")
            if not existing_ps:
                missing.append(shape_selector)
                continue

            total_len = sum(len(p) for p in paras)
            if max_chars and total_len > max_chars:
                w = f"{shape_selector}: {total_len} chars > limit {max_chars}"
                warnings.append(w)
                print(f"  ! {w}", file=sys.stderr)

            ov_warn = _check_overflow_risk(sp, paras, font_size_pt, f"Slide {page_label or slide_path.name} {shape_selector}")
            if ov_warn:
                warnings.append(ov_warn)
                print(f"  ! WARN: {ov_warn}", file=sys.stderr)

            if not dry_run:
                default_rpr = None
                for ep in existing_ps:
                    cand_rpr = _extract_template_rpr(ep)
                    if cand_rpr is not None:
                        default_rpr = cand_rpr
                        break

                last_tpl_p = copy.deepcopy(existing_ps[-1])
                last_tpl_rpr = _extract_template_rpr(last_tpl_p)
                if last_tpl_rpr is None:
                    last_tpl_rpr = default_rpr

                # Update overlapping paragraphs in-place to preserve run attributes & hyperlinks
                common_n = min(len(paras), len(existing_ps))
                for i in range(common_n):
                    ep = existing_ps[i]
                    ep_rpr = _extract_template_rpr(ep)
                    if ep_rpr is None:
                        ep_rpr = default_rpr
                    updated = _update_paragraph_inplace(ep, ep_rpr, paras[i], font_size_pt)
                    if not updated:
                        # No <a:r> existed (empty placeholder paragraph): replace cleanly
                        new_p = _build_paragraph(ep, ep_rpr, paras[i], font_size_pt)
                        idx_in_parent = list(tx_body).index(ep)
                        tx_body.remove(ep)
                        tx_body.insert(idx_in_parent, new_p)

                # Remove surplus paragraphs if new text has fewer paragraphs
                if len(existing_ps) > len(paras):
                    for extra_p in existing_ps[len(paras):]:
                        tx_body.remove(extra_p)

                # Append extra paragraphs cloned from last template paragraph
                if len(paras) > len(existing_ps):
                    for i in range(len(existing_ps), len(paras)):
                        tx_body.append(_build_paragraph(last_tpl_p, last_tpl_rpr, paras[i], font_size_pt))

        elif font_size_pt is not None and not dry_run:
            sz_val = str(int(round(float(font_size_pt) * 100)))
            for rpr in sp.findall(f".//{A_NS}rPr"):
                rpr.set("sz", sz_val)
            for ep in sp.findall(f".//{A_NS}endParaRPr"):
                ep.set("sz", sz_val)

        if xfrm_spec and not dry_run:
            _apply_xfrm(sp, xfrm_spec)

        changed.append(shape_selector)

    if changed and not dry_run:
        tree.write(
            str(slide_path),
            xml_declaration=True,
            encoding="UTF-8",
            standalone=True,
        )
    return changed, missing, ambiguous, warnings


def main():
    configure_utf8_stdio()
    ap = argparse.ArgumentParser(description="Precision OOXML template filler")
    ap.add_argument("--unpacked", required=True, help="Unpacked .pptx scratch directory")
    ap.add_argument("--map", required=True, help="JSON mapping file {slideNum: {shapeName: spec}}")
    ap.add_argument("--dry-run", action="store_true", help="Validate shape lookup without writing")
    ap.add_argument("--max-chars", type=int, default=None, help="Warn when shape char count exceeds limit")
    args = ap.parse_args()

    base = Path(args.unpacked)
    mapping = json.loads(Path(args.map).read_text(encoding="utf-8"))
    ok = True
    for page, shapes in mapping.items():
        sp = resolve_slide_path(base, page)
        if sp is None or not sp.exists():
            print(f"slide {page}: NOT FOUND")
            ok = False
            continue
        changed, missing, ambiguous, _warns = fill_slide(
            sp, shapes, args.dry_run, args.max_chars, page_label=str(page)
        )
        print(f"slide {page} ({sp.name}): changed={changed} missing={missing} ambiguous={ambiguous}")
        if missing or ambiguous:
            ok = False
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    main()
