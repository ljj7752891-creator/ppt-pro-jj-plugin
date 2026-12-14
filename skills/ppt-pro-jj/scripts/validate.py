#!/usr/bin/env python3
"""PPTX structural & per-slide fidelity validator.

Checks:
- ZIP CRC integrity
- [Content_Types].xml completeness
- All .rels relationships target closure (including root _rels/.rels)
- ppt/presentation.xml sldIdLst integrity + unreferenced slide warning
- Chart, notes, and orphan media relationship checks
- Placeholder residue scan (请输入 / 点击添加 / 单击此处 / XXX / Lorem ipsum / TODO / 待填;
  optional --allow-residue opt-out)
- With --original: per-slide structural fidelity comparison (retained-slide Morph !! objects
  and <p:timing> nodes; deleted slides emit WARN without false-positive ERRORs, while any
  retained slide losing Morph/timing fails with exact slide number & missing names)
"""
import argparse
import json
import re
import sys
import zipfile
from xml.etree import ElementTree as ET

RESIDUE = re.compile(r"请输入|点击添加|单击此处|XXX|Lorem ipsum|TODO|待填")
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def configure_utf8_stdio():
    for stream_name in ("stdout", "stderr"):
        stream = getattr(sys, stream_name, None)
        if stream is not None and hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def resolve(owner_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    base_dir = owner_part.rsplit("/", 1)[0] if "/" in owner_part else ""
    parts = (base_dir + "/" + target).split("/") if base_dir else target.split("/")
    out = []
    for part in parts:
        if part == "..":
            if out:
                out.pop()
        elif part not in (".", ""):
            out.append(part)
    return "/".join(out)


def rels_owner(rels_path: str) -> str:
    if rels_path == "_rels/.rels":
        return ""
    parts = rels_path.split("/")
    idx = parts.index("_rels")
    owner_dir = "/".join(parts[:idx])
    owner_file = parts[idx + 1][:-len(".rels")]
    return f"{owner_dir}/{owner_file}" if owner_dir else owner_file


def structural_stats(path: str) -> dict:
    """Count active slides, per-slide Morph (!!) names, and <p:timing> nodes."""
    with zipfile.ZipFile(path, "r") as z:
        names = set(z.namelist())
        pres = ET.fromstring(z.read("ppt/presentation.xml"))
        sld_ids = [e.get(f"{{{NS_R}}}id") for e in pres.iter() if e.tag.endswith("}sldId")]
        relmap = {
            r.get("Id"): r.get("Target")
            for r in ET.fromstring(z.read("ppt/_rels/presentation.xml.rels"))
        }
        active_slides = []
        for sid in sld_ids:
            t = relmap.get(sid)
            if t:
                p = resolve("ppt/presentation.xml", t)
                if p in names:
                    active_slides.append(p)

        per_slide = {}
        total_morph = 0
        total_timing = 0
        for idx, s in enumerate(active_slides, start=1):
            root = ET.fromstring(z.read(s))
            morph_names = []
            timing = 0
            for elem in root.iter():
                if elem.tag.endswith("}cNvPr") and (elem.get("name") or "").startswith("!!"):
                    morph_names.append(elem.get("name"))
                elif elem.tag.endswith("}timing"):
                    timing += 1
            total_morph += len(morph_names)
            total_timing += timing
            per_slide[s] = {
                "index": idx,
                "morph_names": morph_names,
                "timing": timing,
            }
    return {
        "slides": len(active_slides),
        "morph": total_morph,
        "timing": total_timing,
        "per_slide": per_slide,
    }


def main():
    configure_utf8_stdio()
    ap = argparse.ArgumentParser(description="PPTX structural & OOXML fidelity validator")
    ap.add_argument("pptx", help="Target .pptx file to validate")
    ap.add_argument("--original", default=None, help="Optional original template .pptx for fidelity comparison")
    ap.add_argument("--allow-residue", action="store_true", help="Downgrade placeholder residue hits from ERROR to WARN")
    args = ap.parse_args()

    errors, warns = [], []
    with zipfile.ZipFile(args.pptx, "r") as z:
        names = set(z.namelist())
        bad = z.testzip()
        if bad:
            errors.append(f"zip CRC 损坏: {bad}")

        if "[Content_Types].xml" not in names:
            errors.append("缺失 [Content_Types].xml")
        else:
            ct = ET.fromstring(z.read("[Content_Types].xml"))
            overrides = {(e.get("PartName") or "").lstrip("/") for e in ct if e.tag.endswith("Override")}
            defaults = {(e.get("Extension") or "").lower() for e in ct if e.tag.endswith("Default")}
            for n in names:
                if n.endswith("/") or n.startswith("_rels/") or "/_rels/" in n:
                    continue
                if n in overrides:
                    continue
                if "." not in n or n.rsplit(".", 1)[-1].lower() not in defaults:
                    errors.append(f"缺 Content-Type: {n}")

        used = set()
        for n in sorted(names):
            if not n.endswith(".rels"):
                continue
            owner = rels_owner(n)
            for rel in ET.fromstring(z.read(n)):
                if rel.get("TargetMode") == "External":
                    continue
                target = rel.get("Target", "")
                t = resolve(owner, target)
                used.add(t)
                if t not in names:
                    errors.append(f"断链: {n} -> {t}")

        pres = ET.fromstring(z.read("ppt/presentation.xml"))
        sld_ids = [e.get(f"{{{NS_R}}}id") for e in pres.iter() if e.tag.endswith("}sldId")]
        relmap = {
            r.get("Id"): r.get("Target")
            for r in ET.fromstring(z.read("ppt/_rels/presentation.xml.rels"))
        }
        in_deck = []
        for sid in sld_ids:
            t = relmap.get(sid)
            if not t:
                errors.append(f"sldIdLst 引用了不存在的 rel: {sid}")
                continue
            p = resolve("ppt/presentation.xml", t)
            if p not in names:
                errors.append(f"sldIdLst 指向缺失文件: {p}")
            else:
                in_deck.append(p)

        all_slides = sorted(n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", n))
        for s in sorted(set(all_slides) - set(in_deck)):
            warns.append(f"未被引用的幻灯片: {s}")
        print(f"slides in deck: {len(in_deck)} / files: {len(all_slides)}")

        for m in sorted(n for n in names if n.startswith("ppt/media/")):
            if m not in used:
                warns.append(f"孤儿媒体: {m}")
        for c in sorted(n for n in names if n.startswith("ppt/charts/chart") and n.endswith(".xml")):
            if c not in used:
                warns.append(f"孤儿图表: {c}")
        for ns in sorted(n for n in names if n.startswith("ppt/notesSlides/notesSlide") and n.endswith(".xml")):
            if ns not in used:
                warns.append(f"孤儿备注: {ns}")

        for idx, s in enumerate(in_deck, start=1):
            txt = "".join(e.text or "" for e in ET.fromstring(z.read(s)).iter() if e.tag.endswith("}t"))
            for hit in RESIDUE.findall(txt):
                msg = f"第 {idx} 页 ({s}) 残留占位符: {hit}"
                if args.allow_residue:
                    warns.append(msg)
                else:
                    errors.append(msg)

    if args.original:
        try:
            new_stats = structural_stats(args.pptx)
            old_stats = structural_stats(args.original)
        except Exception as ex:
            errors.append(f"--original 无法读取: {ex}")
        else:
            print(f"original: {json.dumps({'slides': old_stats['slides'], 'morph': old_stats['morph'], 'timing': old_stats['timing']}, ensure_ascii=False)}")
            print(f"current : {json.dumps({'slides': new_stats['slides'], 'morph': new_stats['morph'], 'timing': new_stats['timing']}, ensure_ascii=False)}")
            if new_stats["slides"] != old_stats["slides"]:
                warns.append(f"页数变化: {old_stats['slides']} -> {new_stats['slides']}")

            # Per-slide comparison on retained slides
            for part, cur in new_stats["per_slide"].items():
                orig = old_stats["per_slide"].get(part)
                if orig is None:
                    continue
                orig_morph = set(orig["morph_names"])
                cur_morph = set(cur["morph_names"])
                lost_morph = sorted(orig_morph - cur_morph)
                if lost_morph:
                    errors.append(f"第 {cur['index']} 页 ({part}) Morph 命名对象丢失: {lost_morph}")
                if cur["timing"] < orig["timing"]:
                    errors.append(f"第 {cur['index']} 页 ({part}) timing 节点丢失: {orig['timing']} -> {cur['timing']}")

    for e in errors:
        print("ERROR", e)
    for w in warns:
        print("WARN ", w)
    print(json.dumps({"ok": not errors, "errors": len(errors), "warnings": len(warns)}, ensure_ascii=False))
    print("All validations PASSED!" if not errors else "VALIDATION FAILED")
    sys.exit(0 if not errors else 1)


if __name__ == "__main__":
    main()
