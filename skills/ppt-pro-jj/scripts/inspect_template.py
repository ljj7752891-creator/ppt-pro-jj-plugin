#!/usr/bin/env python3
"""Read-only OOXML template inspector for Mode B.

Scans a .pptx without modifying it and reports:
- Canvas dimensions and aspect ratio (16:9, 4:3, custom)
- Active slides in sldIdLst order + unreferenced slide warning
- Shapes (<p:sp>), pictures (<p:pic>), Morph (!!) names, coordinates (pt), text
- Charts / Tables / SmartArt (<p:graphicFrame>, dgm:) with mandatory warning
  plus chart data formula/cache & embedded workbook inspection
- <p:timing>, <p:transition> (incl. Morph), speaker notes, hyperlinks
- Cross-platform font audit (Windows registry / macOS font dirs / Linux fc-list)
  strictly distinguishing YES / NO / UNKNOWN
"""
from __future__ import annotations
import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

EMU_PER_PT = 12700.0

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "dgm": "http://schemas.openxmlformats.org/drawingml/2006/diagram",
}

COMMON_CROSS_MACHINE_FONTS = {
    "arial", "calibri", "cambria", "candara", "comic sans ms", "consolas",
    "constantia", "corbel", "courier new", "georgia", "segoe ui", "tahoma",
    "times new roman", "trebuchet ms", "verdana", "simsun", "simhei",
    "microsoft yahei", "microsoft yahei ui", "dengxian", "kaiti", "fangsong",
    "pingfang sc", "heiti sc", "songti sc", "宋体", "黑体", "微软雅黑",
    "等线", "楷体", "仿宋",
}


def configure_utf8_stdio():
    for stream_name in ("stdout", "stderr"):
        stream = getattr(sys, stream_name, None)
        if stream is not None and hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def resolve_rel(base_part: str, target: str) -> str:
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


def _normalize_font_tokens(raw_name: str) -> set[str]:
    tokens = set()
    clean = re.sub(r"\s*\((TrueType|OpenType|All res)\)\s*$", "", raw_name, flags=re.I)
    for part in clean.split("&"):
        p = part.strip().lower()
        if not p:
            continue
        tokens.add(p)
        base = re.sub(
            r"[\s_-]+(regular|bold|italic|light|medium|semibold|demibold|black|thin|heavy).*$",
            "",
            p,
            flags=re.I,
        ).strip()
        if base:
            tokens.add(base)
    return tokens


def get_installed_windows_fonts():
    """Return lowercase set of installed font names from Windows registry, or None if unavailable."""
    if sys.platform != "win32":
        return None
    try:
        import winreg
    except ImportError:
        return None
    installed = set()
    reg_paths = [
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
        (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
    ]
    for hive, subkey in reg_paths:
        try:
            with winreg.OpenKey(hive, subkey) as k:
                idx = 0
                while True:
                    try:
                        name, _val, _typ = winreg.EnumValue(k, idx)
                        idx += 1
                    except OSError:
                        break
                    installed.update(_normalize_font_tokens(name))
        except OSError:
            continue
    return installed if installed else None


def get_installed_fonts(platform_name: str = None):
    """Cross-platform installed font lookup. Returns lowercase set or None (UNKNOWN)."""
    plat = platform_name or sys.platform
    if plat == "win32":
        return get_installed_windows_fonts()

    if plat == "darwin":
        font_dirs = [
            Path("/System/Library/Fonts"),
            Path("/Library/Fonts"),
            Path(os.path.expanduser("~/Library/Fonts")),
        ]
        installed = set()
        for d in font_dirs:
            if not d.is_dir():
                continue
            try:
                for p in d.rglob("*"):
                    if p.is_file() and p.suffix.lower() in (".ttf", ".otf", ".ttc", ".dfont"):
                        installed.update(_normalize_font_tokens(p.stem))
            except OSError:
                continue
        return installed if installed else None

    # Linux / other POSIX: try fc-list first, then standard font directories
    fc_list = shutil.which("fc-list")
    if fc_list:
        try:
            proc = subprocess.run([fc_list, ":", "family"], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=10)
            if proc.returncode == 0 and proc.stdout.strip():
                installed = set()
                for line in proc.stdout.splitlines():
                    for fam in line.split(","):
                        f = fam.strip().lower()
                        if f:
                            installed.add(f)
                if installed:
                    return installed
        except Exception:
            pass

    installed = set()
    for d in (Path("/usr/share/fonts"), Path("/usr/local/share/fonts"), Path(os.path.expanduser("~/.local/share/fonts"))):
        if not d.is_dir():
            continue
        try:
            for p in d.rglob("*"):
                if p.is_file() and p.suffix.lower() in (".ttf", ".otf", ".ttc"):
                    installed.update(_normalize_font_tokens(p.stem))
        except OSError:
            continue
    return installed if installed else None


def parse_xfrm_pt(elem):
    xfrm = elem.find(".//p:spPr/a:xfrm", NS)
    if xfrm is None:
        xfrm = elem.find("./p:xfrm", NS)
    if xfrm is None:
        return None
    off = xfrm.find("a:off", NS)
    ext = xfrm.find("a:ext", NS)
    if off is None or ext is None:
        return None
    try:
        return {
            "x": round(int(off.get("x", 0)) / EMU_PER_PT, 1),
            "y": round(int(off.get("y", 0)) / EMU_PER_PT, 1),
            "w": round(int(ext.get("cx", 0)) / EMU_PER_PT, 1),
            "h": round(int(ext.get("cy", 0)) / EMU_PER_PT, 1),
        }
    except ValueError:
        return None


def collect_fonts(root, font_set):
    for elem in root.iter():
        tag = elem.tag
        if tag.endswith("}latin") or tag.endswith("}ea") or tag.endswith("}cs"):
            tf = (elem.get("typeface") or "").strip()
            if tf and not tf.startswith("+"):
                font_set.add(tf)


def _inspect_chart_part(z: zipfile.ZipFile, names: set[str], slide_part: str, chart_rid: str | None) -> dict:
    info = {
        "chart_part": None,
        "formulas": [],
        "has_cached_values": False,
        "embedded_workbooks": [],
        "readable": False,
        "warning": None,
    }
    if not chart_rid:
        info["warning"] = "图表缺少 relationship id，无法读取图表数据"
        return info
    rels_part = slide_part.replace("ppt/slides/", "ppt/slides/_rels/") + ".rels"
    if rels_part not in names:
        info["warning"] = f"缺少幻灯片关系文件 {rels_part}，无法读取图表"
        return info
    chart_part = None
    try:
        for rel in ET.fromstring(z.read(rels_part)):
            if rel.get("Id") == chart_rid:
                chart_part = resolve_rel(slide_part, rel.get("Target", ""))
                break
    except Exception as ex:
        info["warning"] = f"解析关系文件失败: {ex}"
        return info

    if not chart_part or chart_part not in names:
        info["warning"] = f"图表 XML 缺失: {chart_part}"
        return info
    info["chart_part"] = chart_part

    try:
        c_root = ET.fromstring(z.read(chart_part))
        formulas = []
        has_cache = False
        for el in c_root.iter():
            if el.tag.endswith("}f") and (el.text or "").strip():
                formulas.append((el.text or "").strip())
            elif el.tag.endswith("}numCache") or el.tag.endswith("}strCache"):
                has_cache = True
        info["formulas"] = formulas[:12]
        info["has_cached_values"] = has_cache
        info["readable"] = True

        # Check embedded workbook via chart rels
        c_rels_part = chart_part.replace("ppt/charts/", "ppt/charts/_rels/") + ".rels"
        if c_rels_part in names:
            for rel in ET.fromstring(z.read(c_rels_part)):
                tgt = rel.get("Target", "")
                rtype = rel.get("Type", "")
                if "package" in rtype or "embeddings" in tgt:
                    emb_part = resolve_rel(chart_part, tgt)
                    info["embedded_workbooks"].append(emb_part)
    except Exception as ex:
        info["warning"] = f"无法读取图表 {chart_part}: {ex}"
    return info


def inspect_pptx(pptx_path: Path) -> dict:
    warnings = []
    fonts_used = set()
    slides_info = []

    with zipfile.ZipFile(pptx_path, "r") as z:
        names = set(z.namelist())
        pres_root = ET.fromstring(z.read("ppt/presentation.xml"))

        # Canvas size
        sld_sz = pres_root.find("p:sldSz", NS)
        sw_pt = round(int(sld_sz.get("cx", 0)) / EMU_PER_PT, 2) if sld_sz is not None else 0.0
        sh_pt = round(int(sld_sz.get("cy", 0)) / EMU_PER_PT, 2) if sld_sz is not None else 0.0
        ratio_label = "unknown"
        if sh_pt > 0:
            ar = sw_pt / sh_pt
            if abs(ar - 16.0 / 9.0) < 0.02:
                ratio_label = "16:9"
            elif abs(ar - 4.0 / 3.0) < 0.02:
                ratio_label = "4:3"
            else:
                ratio_label = f"{ar:.2f}:1"

        # Theme fonts
        for n in sorted(names):
            if re.fullmatch(r"ppt/theme/theme\d+\.xml", n):
                collect_fonts(ET.fromstring(z.read(n)), fonts_used)

        # Ordered active slides from sldIdLst
        pres_rels = {}
        if "ppt/_rels/presentation.xml.rels" in names:
            for rel in ET.fromstring(z.read("ppt/_rels/presentation.xml.rels")):
                pres_rels[rel.get("Id")] = rel.get("Target")

        r_id_attr = f"{{{NS['r']}}}id"
        active_slides = []
        for sld_id in pres_root.findall(".//p:sldIdLst/p:sldId", NS):
            rid = sld_id.get(r_id_attr)
            target = pres_rels.get(rid)
            if target:
                part = resolve_rel("ppt/presentation.xml", target)
                if part in names:
                    active_slides.append(part)

        all_slide_files = sorted(
            n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)
        )
        unreferenced = sorted(set(all_slide_files) - set(active_slides))
        if unreferenced:
            warnings.append(f"存在未被引用的幻灯片文件: {unreferenced}")

        for idx, slide_part in enumerate(active_slides, start=1):
            raw_bytes = z.read(slide_part)
            root = ET.fromstring(raw_bytes)
            collect_fonts(root, fonts_used)

            shapes = []
            pics = []
            graphic_frames = []
            morph_names = []

            for sp in root.findall(".//p:sp", NS):
                cnv = sp.find("p:nvSpPr/p:cNvPr", NS)
                sid = cnv.get("id") if cnv is not None else ""
                sname = cnv.get("name", "") if cnv is not None else ""
                is_morph = sname.startswith("!!")
                if is_morph:
                    morph_names.append(sname)
                paras = []
                for p_elem in sp.findall(".//p:txBody/a:p", NS):
                    ptxt = "".join(t.text or "" for t in p_elem.findall(".//a:t", NS))
                    if ptxt.strip():
                        paras.append(ptxt)
                shapes.append({
                    "id": sid,
                    "name": sname,
                    "is_morph": is_morph,
                    "xfrm_pt": parse_xfrm_pt(sp),
                    "paragraph_count": len(paras),
                    "text": "\n".join(paras),
                })

            for pic in root.findall(".//p:pic", NS):
                cnv = pic.find("p:nvPicPr/p:cNvPr", NS)
                sid = cnv.get("id") if cnv is not None else ""
                sname = cnv.get("name", "") if cnv is not None else ""
                is_morph = sname.startswith("!!")
                if is_morph:
                    morph_names.append(sname)
                pics.append({
                    "id": sid,
                    "name": sname,
                    "is_morph": is_morph,
                    "xfrm_pt": parse_xfrm_pt(pic),
                })

            for gf in root.findall(".//p:graphicFrame", NS):
                cnv = gf.find("p:nvGraphicFramePr/p:cNvPr", NS)
                sid = cnv.get("id") if cnv is not None else ""
                sname = cnv.get("name", "") if cnv is not None else ""
                chart_el = gf.find(".//c:chart", NS)
                has_chart = chart_el is not None
                has_table = gf.find(".//a:tbl", NS) is not None
                has_smartart = gf.find(".//dgm:relIds", NS) is not None
                kind = (
                    "chart" if has_chart
                    else "table" if has_table
                    else "smartart" if has_smartart
                    else "graphicFrame"
                )
                gf_entry = {
                    "id": sid,
                    "name": sname,
                    "kind": kind,
                    "xfrm_pt": parse_xfrm_pt(gf),
                }
                if has_chart:
                    c_info = _inspect_chart_part(z, names, slide_part, chart_el.get(r_id_attr))
                    gf_entry["chart_details"] = c_info
                    if c_info.get("warning"):
                        warnings.append(f"第 {idx} 页图表异常: {c_info['warning']}")
                graphic_frames.append(gf_entry)

            if graphic_frames:
                kinds = ", ".join(sorted({g["kind"] for g in graphic_frames}))
                warnings.append(
                    f"第 {idx} 页 ({slide_part}) 含 {kinds} ({len(graphic_frames)} 处) — "
                    f"此页图表/表格/SmartArt 未自动更新数据，请显式更新或告知用户！"
                )

            timing_count = sum(1 for e in root.iter() if e.tag.endswith("}timing"))
            has_transition = any(e.tag.endswith("}transition") for e in root.iter())
            has_morph_transition = b"morph" in raw_bytes.lower()
            hyperlinks = sum(1 for e in root.iter() if e.tag.endswith("}hlinkClick"))

            rels_part = slide_part.replace("ppt/slides/", "ppt/slides/_rels/") + ".rels"
            has_notes = False
            if rels_part in names:
                for rel in ET.fromstring(z.read(rels_part)):
                    if "notesSlide" in (rel.get("Type") or ""):
                        notes_part = resolve_rel(slide_part, rel.get("Target", ""))
                        if notes_part in names:
                            ntxt = "".join(
                                e.text or ""
                                for e in ET.fromstring(z.read(notes_part)).iter()
                                if e.tag.endswith("}t")
                            ).strip()
                            if ntxt:
                                has_notes = True

            slides_info.append({
                "index": idx,
                "part": slide_part,
                "shapes": shapes,
                "pictures": pics,
                "graphic_frames": graphic_frames,
                "morph_names": morph_names,
                "timing_nodes": timing_count,
                "has_transition": has_transition,
                "has_morph_transition": has_morph_transition,
                "has_notes": has_notes,
                "hyperlinks": hyperlinks,
            })

    # Font audit (strictly YES / NO / UNKNOWN)
    installed_fonts = get_installed_fonts()
    font_audit = []
    for f in sorted(fonts_used):
        fl = f.lower()
        locally_installed = None
        local_status = "UNKNOWN"
        if installed_fonts is not None:
            locally_installed = any(fl == inst or fl in inst for inst in installed_fonts)
            local_status = "YES" if locally_installed else "NO"
        cross_machine_safe = fl in COMMON_CROSS_MACHINE_FONTS
        risk = None
        if local_status == "NO":
            risk = "本机未安装（将触发 PowerPoint 静默字体回退）"
            warnings.append(f"字体缺失（本机未安装）: {f}")
        elif local_status == "UNKNOWN" and not cross_machine_safe:
            risk = "无法枚举本机字体且非系统通用字体（存在回退风险，请人工核对）"
        elif not cross_machine_safe:
            risk = "非系统通用字体（目标播放设备若未安装可能触发排版回退）"
        font_audit.append({
            "font": f,
            "locally_installed": locally_installed,
            "local_status": local_status,
            "cross_machine_safe": cross_machine_safe,
            "risk": risk,
        })

    return {
        "file": str(pptx_path),
        "canvas": {
            "width_pt": sw_pt,
            "height_pt": sh_pt,
            "aspect_ratio": ratio_label,
        },
        "slide_count": len(slides_info),
        "unreferenced_slides": unreferenced,
        "fonts": font_audit,
        "warnings": warnings,
        "slides": slides_info,
    }


def print_summary(report: dict):
    c = report["canvas"]
    print(f"File   : {report['file']}")
    print(f"Canvas : {c['width_pt']} x {c['height_pt']} pt ({c['aspect_ratio']})")
    print(f"Slides : {report['slide_count']}")
    print("\n[Font Audit]")
    if not report["fonts"]:
        print("  (no explicit fonts found)")
    for f in report["fonts"]:
        inst = f.get("local_status", "UNKNOWN")
        risk = f" | RISK: {f['risk']}" if f["risk"] else ""
        print(f"  - {f['font']} (local={inst}, common={f['cross_machine_safe']}){risk}")

    print("\n[Slides]")
    for s in report["slides"]:
        flags = []
        if s["morph_names"]:
            flags.append(f"morph={s['morph_names']}")
        if s["timing_nodes"]:
            flags.append(f"timing={s['timing_nodes']}")
        if s["graphic_frames"]:
            flags.append(f"graphicFrames={[g['kind'] for g in s['graphic_frames']]}")
        if s["has_notes"]:
            flags.append("notes=YES")
        if s["hyperlinks"]:
            flags.append(f"links={s['hyperlinks']}")
        flag_str = " | " + ", ".join(flags) if flags else ""
        print(f"  Slide {s['index']:02d} ({s['part']}){flag_str}")
        for sp in s["shapes"]:
            preview = sp["text"].replace("\n", " / ")
            if len(preview) > 50:
                preview = preview[:47] + "..."
            print(f"    [sp] name={sp['name']!r} xfrm={sp['xfrm_pt']} paras={sp['paragraph_count']} text={preview!r}")
        for gf in s["graphic_frames"]:
            extra = ""
            if gf.get("chart_details"):
                cd = gf["chart_details"]
                extra = f" formulas={len(cd['formulas'])} cache={cd['has_cached_values']} embeddings={cd['embedded_workbooks']}"
            print(f"    [{gf['kind']}] name={gf['name']!r} xfrm={gf['xfrm_pt']}{extra}  <-- WARN: 未自动更新数据")

    if report["warnings"]:
        print("\n[Warnings]")
        for w in report["warnings"]:
            print(f"  ! {w}")


def main():
    configure_utf8_stdio()
    ap = argparse.ArgumentParser(description="Read-only OOXML template inspector")
    ap.add_argument("pptx", help="Path to source .pptx (read-only)")
    ap.add_argument("--json", dest="json_out", default=None, help="Optional path to save full JSON report")
    args = ap.parse_args()

    pptx_path = Path(args.pptx)
    if not pptx_path.is_file():
        print(f"ERROR: file not found: {pptx_path}", file=sys.stderr)
        sys.exit(1)

    report = inspect_pptx(pptx_path)
    print_summary(report)
    if args.json_out:
        out_p = Path(args.json_out)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"\nSaved JSON report to: {out_p}")


if __name__ == "__main__":
    main()
