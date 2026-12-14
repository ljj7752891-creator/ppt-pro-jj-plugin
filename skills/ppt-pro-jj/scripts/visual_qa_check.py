#!/usr/bin/env python3
"""Read-only PPTX visual quality & layout risk checker (P2).

STRICTLY READ-ONLY: NEVER modifies font size, color, font, position, spacing, layout, or theme.
Outputs structured risk warnings and explicit manual QA prompts across slide archetypes:
(title, TOC, content, data, chart, comparison, timeline, flowchart, case study, summary).
"""
import argparse
import io
import json
import math
import re
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from PIL import Image

EMU_PER_PT = 12700.0
NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
}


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


def _xfrm_pt(elem):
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
        return (
            int(off.get("x", 0)) / EMU_PER_PT,
            int(off.get("y", 0)) / EMU_PER_PT,
            int(ext.get("cx", 0)) / EMU_PER_PT,
            int(ext.get("cy", 0)) / EMU_PER_PT,
        )
    except ValueError:
        return None


def _classify_slide_archetype(idx: int, total: int, texts: list[str], has_chart: bool, has_table: bool) -> str:
    joined = " ".join(texts).lower()
    if idx == 1:
        return "标题页"
    if any(k in joined for k in ("目录", "contents", "agenda")):
        return "目录页"
    if idx == total and any(k in joined for k in ("总结", "谢谢", "thanks", "summary", "q&a")):
        return "总结页"
    if has_chart:
        return "图表页"
    if has_table or any(k in joined for k in ("同比", "环比", "%", "roi", "kpi")):
        return "数据分析页"
    if any(k in joined for k in ("对比", "vs", "优劣", "方案a", "方案b")):
        return "对比页"
    if any(k in joined for k in ("时间轴", "里程碑", "q1", "q2", "2025", "2026", "timeline")):
        return "时间轴"
    if any(k in joined for k in ("流程", "步骤", "step", "闭环", "链路")):
        return "流程图"
    if any(k in joined for k in ("案例", "实践", "case")):
        return "案例分析页"
    return "普通内容页"


def _boxes_overlap(b1, b2, pad=2.0) -> bool:
    x1, y1, w1, h1 = b1
    x2, y2, w2, h2 = b2
    if w1 <= 0 or h1 <= 0 or w2 <= 0 or h2 <= 0:
        return False
    return not (x1 + w1 - pad <= x2 or x2 + w2 - pad <= x1 or y1 + h1 - pad <= y2 or y2 + h2 - pad <= y1)


def inspect_visual_risks(pptx_path: Path) -> dict:
    script_dir = Path(__file__).resolve().parent
    if str(script_dir) not in sys.path:
        sys.path.insert(0, str(script_dir))
    from inspect_template import COMMON_CROSS_MACHINE_FONTS, get_installed_fonts

    risks = []
    slide_reports = []
    all_fonts = set()
    all_colors = set()

    with zipfile.ZipFile(pptx_path, "r") as z:
        names = set(z.namelist())
        pres = ET.fromstring(z.read("ppt/presentation.xml"))
        sld_sz = pres.find("p:sldSz", NS)
        cw = int(sld_sz.get("cx", 0)) / EMU_PER_PT if sld_sz is not None else 960.0
        ch = int(sld_sz.get("cy", 0)) / EMU_PER_PT if sld_sz is not None else 540.0

        pres_rels = {}
        if "ppt/_rels/presentation.xml.rels" in names:
            for rel in ET.fromstring(z.read("ppt/_rels/presentation.xml.rels")):
                pres_rels[rel.get("Id")] = rel.get("Target")
        r_id_attr = f"{{{NS['r']}}}id"
        active_slides = []
        for sld_id in pres.findall(".//p:sldIdLst/p:sldId", NS):
            tgt = pres_rels.get(sld_id.get(r_id_attr))
            if tgt:
                p = _resolve_rel("ppt/presentation.xml", tgt)
                if p in names:
                    active_slides.append(p)

        installed_fonts = get_installed_fonts()
        total = len(active_slides)

        for idx, spath in enumerate(active_slides, start=1):
            root = ET.fromstring(z.read(spath))
            slide_risks = []
            texts = []
            fg_boxes = []
            has_chart = root.find(".//c:chart", NS) is not None
            has_table = root.find(".//a:tbl", NS) is not None

            # Collect fonts & colors for consistency check
            for el in root.iter():
                if el.tag.endswith("}latin") or el.tag.endswith("}ea"):
                    tf = (el.get("typeface") or "").strip()
                    if tf and not tf.startswith("+"):
                        all_fonts.add(tf)
                elif el.tag.endswith("}srgbClr") and el.get("val"):
                    all_colors.add(el.get("val").upper())

            # 1. Text overflow & margin & density
            total_chars = 0
            for sp in root.findall(".//p:sp", NS):
                cnv = sp.find("p:nvSpPr/p:cNvPr", NS)
                sname = cnv.get("name", "") if cnv is not None else ""
                box = _xfrm_pt(sp)
                paras = [
                    "".join(t.text or "" for t in p_el.findall(".//a:t", NS))
                    for p_el in sp.findall(".//p:txBody/a:p", NS)
                ]
                paras = [p for p in paras if p.strip()]
                if paras:
                    texts.extend(paras)
                    total_chars += sum(len(p) for p in paras)

                if box:
                    x, y, w, h = box
                    is_bg = (w >= cw * 0.9 and h >= ch * 0.9)
                    if not is_bg and x >= 0 and y >= 0:
                        if x + w > cw + 2 or y + h > ch + 2:
                            slide_risks.append({"type": "canvas_overflow", "detail": f"元素 '{sname}' 超出画布边界 ({x:.0f},{y:.0f},{w:.0f},{h:.0f})"})
                        elif x < 12 or y < 12 or (cw - (x + w)) < 12 or (ch - (y + h)) < 12:
                            if paras:
                                slide_risks.append({"type": "margin_anomaly", "detail": f"文本框 '{sname}' 边距过窄 (<12pt)"})
                    if paras and not is_bg:
                        fg_boxes.append((sname, box))
                        sz_pt = 18.0
                        for rpr in sp.findall(".//a:rPr", NS):
                            if rpr.get("sz") and rpr.get("sz").isdigit():
                                sz_pt = int(rpr.get("sz")) / 100.0
                                break
                        usable_w = max(10.0, w - 12.0)
                        lines = sum(max(1, int(math.ceil(sum(sz_pt * (1.0 if ord(c) > 127 else 0.55) for c in p) / usable_w))) for p in paras)
                        if lines * sz_pt * 1.25 > h * 1.15:
                            slide_risks.append({"type": "text_overflow", "detail": f"文本框 '{sname}' 存在文字溢出风险"})

            # 2. Element overlap check (among foreground text shapes)
            for i in range(len(fg_boxes)):
                for j in range(i + 1, len(fg_boxes)):
                    n1, b1 = fg_boxes[i]
                    n2, b2 = fg_boxes[j]
                    if _boxes_overlap(b1, b2):
                        slide_risks.append({"type": "element_overlap", "detail": f"元素 '{n1}' 与 '{n2}' 边框重叠"})

            # 3. Page text density
            if total_chars > 320:
                slide_risks.append({"type": "page_density", "detail": f"单页文字密度过高 ({total_chars} 字符)，建议精简或拆分"})

            # 4. Embedded image resolution & aspect ratio stretch check
            rels_part = spath.replace("ppt/slides/", "ppt/slides/_rels/") + ".rels"
            rel_map = {}
            if rels_part in names:
                for rel in ET.fromstring(z.read(rels_part)):
                    rel_map[rel.get("Id")] = _resolve_rel(spath, rel.get("Target", ""))
            for pic in root.findall(".//p:pic", NS):
                cnv = pic.find("p:nvPicPr/p:cNvPr", NS)
                pname = cnv.get("name", "") if cnv is not None else ""
                box = _xfrm_pt(pic)
                blip = pic.find(".//a:blip", NS)
                rid = blip.get(r_id_attr) if blip is not None else None
                media_part = rel_map.get(rid)
                if media_part and media_part in names and box:
                    try:
                        with Image.open(io.BytesIO(z.read(media_part))) as im:
                            iw, ih = im.size
                        if iw < 400 or ih < 300:
                            slide_risks.append({"type": "image_resolution", "detail": f"图片 '{pname}' 分辨率偏低 ({iw}x{ih})"})
                        if box[2] > 0 and box[3] > 0 and ih > 0:
                            box_ar = box[2] / box[3]
                            img_ar = iw / ih
                            if abs(box_ar - img_ar) / img_ar > 0.25:
                                slide_risks.append({"type": "image_stretch", "detail": f"图片 '{pname}' 存在比例拉伸失真风险 (框 {box_ar:.2f} vs 图 {img_ar:.2f})"})
                    except Exception:
                        pass

            # 5. Chart crowding / label risk
            for gf in root.findall(".//p:graphicFrame", NS):
                chart_el = gf.find(".//c:chart", NS)
                if chart_el is not None:
                    c_part = rel_map.get(chart_el.get(r_id_attr))
                    if c_part and c_part in names:
                        try:
                            c_root = ET.fromstring(z.read(c_part))
                            ser_cnt = sum(1 for e in c_root.iter() if e.tag.endswith("}ser"))
                            if ser_cnt >= 5:
                                slide_risks.append({"type": "chart_label_risk", "detail": f"图表系列数较多 ({ser_cnt})，存在标签遮挡风险，需人工核对"})
                        except Exception:
                            pass

            archetype = _classify_slide_archetype(idx, total, texts, has_chart, has_table)
            for sr in slide_risks:
                risks.append({"slide": idx, "archetype": archetype, **sr})
            slide_reports.append({"slide": idx, "archetype": archetype, "risk_count": len(slide_risks), "risks": slide_risks})

    # Font fallback risk & style consistency risk
    font_risks = []
    for f in sorted(all_fonts):
        fl = f.lower()
        if installed_fonts is not None and not any(fl == inst or fl in inst for inst in installed_fonts):
            font_risks.append(f"字体缺失（本机未安装）: {f}")
        elif fl not in COMMON_CROSS_MACHINE_FONTS:
            font_risks.append(f"非通用字体（跨机播放存在字体回退风险）: {f}")
    if len(all_fonts) > 4:
        risks.append({"slide": 0, "archetype": "全套", "type": "style_consistency", "detail": f"全套使用字体种类过多 ({len(all_fonts)} 种: {sorted(all_fonts)})"})
    if len(all_colors) > 14:
        risks.append({"slide": 0, "archetype": "全套", "type": "style_consistency", "detail": f"全套显式 RGB 颜色过多 ({len(all_colors)} 种)，注意统一色板"})

    manual_qa_required = [
        "人工验收必查 1：视觉层级、留白呼吸感与品牌审美统一性（工具无法替代主观视觉判断）",
        "人工验收必查 2：<p:transition>、Morph 平滑切换与 <p:timing> 动画需在本地 PowerPoint 放映模式下核验",
        "人工验收必查 3：图表数据标签碰撞、细微文字压图对比度及中英文混排美感",
    ]

    return {
        "ok": True,
        "read_only": True,
        "file": str(pptx_path),
        "slide_count": len(slide_reports),
        "font_risks": font_risks,
        "total_risks": len(risks) + len(font_risks),
        "risks": risks,
        "slides": slide_reports,
        "manual_qa_required": manual_qa_required,
    }


def main():
    configure_utf8_stdio()
    ap = argparse.ArgumentParser(description="Read-only PPTX visual quality & layout risk checker (P2)")
    ap.add_argument("pptx", help="Path to .pptx file (strictly read-only)")
    ap.add_argument("--json", dest="json_out", default=None, help="Optional JSON output path")
    args = ap.parse_args()

    pptx_path = Path(args.pptx)
    if not pptx_path.is_file():
        print(f"ERROR: file not found: {pptx_path}", file=sys.stderr)
        sys.exit(1)

    report = inspect_visual_risks(pptx_path)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    if args.json_out:
        Path(args.json_out).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")


if __name__ == "__main__":
    main()
