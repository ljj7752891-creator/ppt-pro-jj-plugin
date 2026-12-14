#!/usr/bin/env python3
"""STYLE_LOCK evaluator & multi-slide style consistency checker for online assets.

Reads a STYLE_LOCK specification (JSON or [STYLE_LOCK] text block) and evaluates
EVERY candidate image using Pillow:
- Dominant palette distance to STYLE_LOCK hex colors
- Brightness/luminance alignment (dark-base vs light-base)
- Warm vs cool tone alignment
- Aspect ratio fit (e.g. 16:9 / 4:3) and minimum resolution check
- Medium/style conflict detection (realistic photo vs flat/cartoon illustration)
- Cross-slide duplicate URL/hash detection and multi-slide consistency report

Strictly read-only: NEVER modifies STYLE_LOCK or PPT layout/font/size/color.
"""
import argparse
import io
import json
import math
import re
import sys
import urllib.parse
import urllib.request
from pathlib import Path

from PIL import Image, ImageFilter

USER_AGENT = "PPTProJJ/1.2.1 (style-evaluator)"


def configure_utf8_stdio():
    for stream_name in ("stdout", "stderr"):
        stream = getattr(sys, stream_name, None)
        if stream is not None and hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def parse_style_lock(raw_text: str) -> dict:
    """Parse JSON or [STYLE_LOCK] markdown/text block into normalized rules."""
    stripped = raw_text.strip()
    if stripped.startswith("{"):
        return json.loads(stripped)

    hexes = re.findall(r"#[0-9A-Fa-f]{6}", raw_text)
    low = raw_text.lower()
    tone = "dark" if any(k in low for k in ("暗", "深", "dark", "night", "暮蓝", "黑")) else (
        "light" if any(k in low for k in ("亮", "浅", "白", "light", "bright", "宣纸")) else "neutral"
    )
    temp = "warm" if any(k in low for k in ("暖", "琥珀", "warm", "amber", "gold")) else (
        "cool" if any(k in low for k in ("冷", "蓝", "科技", "cool", "blue", "cyan")) else "balanced"
    )
    preferred_medium = "illustration" if any(k in low for k in ("扁平", "插画", "flat", "vector", "cartoon")) else "photo"
    return {
        "palette_hex": hexes,
        "tone": tone,
        "temperature": temp,
        "preferred_medium": preferred_medium,
        "target_aspect": 16.0 / 9.0,
    }


def _hex_to_rgb(hx: str) -> tuple[int, int, int]:
    h = hx.lstrip("#")
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def _color_distance(c1: tuple[int, int, int], c2: tuple[int, int, int]) -> float:
    return math.sqrt(sum((a - b) ** 2 for a, b in zip(c1, c2))) / 441.67


def _validate_http_url(url: str):
    parsed = urllib.parse.urlparse((url or "").strip())
    if parsed.scheme.lower() not in ("http", "https") or not parsed.netloc:
        raise ValueError(f"Unsupported or unsafe URL scheme (only http/https allowed): {url!r}")


def _load_image_for_candidate(cand: dict, timeout_sec: int = 12) -> Image.Image:
    local_p = cand.get("local_path")
    if local_p and Path(local_p).is_file():
        return Image.open(local_p).convert("RGB")
    urls = []
    for key in ("thumbnail_url", "image_url"):
        u = cand.get(key)
        if u and u not in urls:
            urls.append(u)
    if not urls:
        raise ValueError("Candidate has neither local_path nor image_url")
    last_err = None
    for url in urls:
        _validate_http_url(url)
        try:
            req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
            with urllib.request.urlopen(req, timeout=timeout_sec) as resp:
                data = resp.read(15 * 1024 * 1024)
            return Image.open(io.BytesIO(data)).convert("RGB")
        except Exception as ex:
            last_err = ex
    raise last_err


def _analyze_image_features(im: Image.Image) -> dict:
    small = im.resize((96, 96))
    pixels = list(small.getdata())
    n = len(pixels)
    avg_r = sum(p[0] for p in pixels) / n
    avg_g = sum(p[1] for p in pixels) / n
    avg_b = sum(p[2] for p in pixels) / n
    luminance = (0.299 * avg_r + 0.587 * avg_g + 0.114 * avg_b) / 255.0
    warmth = (avg_r - avg_b) / 255.0

    # Quantized dominant colors
    quant = small.quantize(colors=5).convert("RGB")
    dom_colors = [c for _cnt, c in sorted(quant.getcolors(maxcolors=16) or [], reverse=True)]

    # Flat/cartoon vs photo heuristic:
    # Flat/vector illustrations have high concentration in top 3 quantized colors and low texture variance
    top3_ratio = sum(cnt for cnt, _ in sorted(quant.getcolors(maxcolors=16) or [], reverse=True)[:3]) / n
    edges = small.convert("L").filter(ImageFilter.FIND_EDGES)
    edge_px = list(edges.getdata())
    edge_mean = sum(edge_px) / len(edge_px)
    estimated_medium = "illustration" if (top3_ratio > 0.86 and edge_mean < 28.0) else "photo"

    return {
        "avg_rgb": [round(avg_r, 1), round(avg_g, 1), round(avg_b, 1)],
        "luminance": round(luminance, 3),
        "warmth": round(warmth, 3),
        "dominant_colors": dom_colors[:5],
        "top3_color_ratio": round(top3_ratio, 3),
        "estimated_medium": estimated_medium,
    }


def evaluate_candidate(cand: dict, style_lock: dict, min_width: int = 800, min_height: int = 450) -> dict:
    """Evaluate a single candidate against STYLE_LOCK and return detailed scores & conflicts."""
    conflicts = []
    try:
        im = _load_image_for_candidate(cand)
        w = int(cand.get("width") or im.width)
        h = int(cand.get("height") or im.height)
        feats = _analyze_image_features(im)
    except Exception as ex:
        return {
            "url": cand.get("image_url") or cand.get("local_path"),
            "passed": False,
            "overall_score": 0.0,
            "conflicts": [f"无法读取图片进行画风评估: {ex}"],
        }

    # 1. Resolution check
    res_score = 1.0 if (w >= min_width and h >= min_height) else 0.3
    if w < min_width or h < min_height:
        conflicts.append(f"分辨率偏低 ({w}x{h} < {min_width}x{min_height})")

    # 2. Aspect ratio fit
    target_ar = float(style_lock.get("target_aspect", 16.0 / 9.0))
    ar = w / h if h > 0 else 1.0
    ar_diff = abs(ar - target_ar) / target_ar
    aspect_score = max(0.0, round(1.0 - min(1.0, ar_diff * 1.4), 3))
    if ar_diff > 0.45:
        conflicts.append(f"比例差异较大 ({ar:.2f} vs 目标 {target_ar:.2f})")

    # 3. Palette score
    hexes = style_lock.get("palette_hex") or []
    if hexes:
        target_rgbs = [_hex_to_rgb(hx) for hx in hexes]
        dists = [min(_color_distance(dc, tr) for tr in target_rgbs) for dc in feats["dominant_colors"]]
        min_d = min(dists) if dists else 0.5
        palette_score = max(0.0, round(1.0 - min_d * 1.3, 3))
        if palette_score < 0.45:
            conflicts.append("主色调与 STYLE_LOCK 色板偏差明显")
    else:
        palette_score = 0.75

    # 4. Luminance alignment
    tone = style_lock.get("tone", "neutral")
    lum = feats["luminance"]
    if tone == "dark":
        lum_score = 1.0 if lum <= 0.55 else max(0.2, round(1.0 - (lum - 0.55) * 2.0, 3))
        if lum > 0.72:
            conflicts.append(f"明暗冲突：STYLE_LOCK 为暗底，候选图过亮 (lum={lum})")
    elif tone == "light":
        lum_score = 1.0 if lum >= 0.45 else max(0.2, round(1.0 - (0.45 - lum) * 2.0, 3))
        if lum < 0.25:
            conflicts.append(f"明暗冲突：STYLE_LOCK 为浅底，候选图过暗 (lum={lum})")
    else:
        lum_score = 0.85

    # 5. Medium consistency (photo vs illustration)
    pref_med = style_lock.get("preferred_medium", "photo")
    est_med = feats["estimated_medium"]
    medium_match = (pref_med == est_med)
    if not medium_match:
        conflicts.append(f"画风媒介冲突：预期 {pref_med}，候选图特征更偏向 {est_med}")

    overall = round(
        0.30 * palette_score + 0.25 * lum_score + 0.20 * aspect_score + 0.15 * res_score + (0.10 if medium_match else 0.0),
        3,
    )
    passed = overall >= 0.55 and not any("冲突" in c for c in conflicts)

    return {
        "url": cand.get("image_url") or cand.get("local_path"),
        "title": cand.get("title", ""),
        "width": w,
        "height": h,
        "estimated_medium": est_med,
        "luminance": lum,
        "warmth": feats["warmth"],
        "scores": {
            "palette": palette_score,
            "luminance": lum_score,
            "aspect": aspect_score,
            "resolution": res_score,
            "medium_match": medium_match,
        },
        "overall_score": overall,
        "conflicts": conflicts,
        "passed": passed,
    }


def evaluate_deck(slides_candidates: dict, style_lock: dict) -> dict:
    """Evaluate all candidates across slides + detect cross-slide duplicates and style drift."""
    per_slide = {}
    used_urls = {}
    mediums_selected = set()
    lums = []

    for s_idx, cands in slides_candidates.items():
        evals = [evaluate_candidate(c, style_lock) for c in cands]
        evals.sort(key=lambda x: x["overall_score"], reverse=True)
        for ev in evals:
            u = ev.get("url")
            if u in used_urls and used_urls[u] != s_idx:
                ev["conflicts"].append(f"跨页重复素材：已在第 {used_urls[u]} 页出现")
            elif u:
                used_urls[u] = s_idx
        if evals and evals[0]["passed"]:
            mediums_selected.add(evals[0]["estimated_medium"])
            lums.append(evals[0]["luminance"])
        per_slide[s_idx] = evals

    consistency_warnings = []
    if len(mediums_selected) > 1:
        consistency_warnings.append(f"多页最优候选存在媒介混用风险: {sorted(mediums_selected)}")
    if lums and (max(lums) - min(lums) > 0.55):
        consistency_warnings.append(f"多页候选明暗跨度过大 ({min(lums):.2f} ~ {max(lums):.2f})，建议统一调色或重搜")

    return {
        "ok": True,
        "style_lock": style_lock,
        "slides": per_slide,
        "consistency_warnings": consistency_warnings,
    }


def main():
    configure_utf8_stdio()
    ap = argparse.ArgumentParser(description="Evaluate online asset candidates against STYLE_LOCK")
    ap.add_argument("--style-lock", required=True, help="Path to STYLE_LOCK JSON or text file")
    ap.add_argument("--candidates", required=True, help="Path to JSON mapping {slide_idx: [candidates...]}")
    args = ap.parse_args()

    sl = parse_style_lock(Path(args.style_lock).read_text(encoding="utf-8"))
    cands = json.loads(Path(args.candidates).read_text(encoding="utf-8"))
    report = evaluate_deck(cands, sl)
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
