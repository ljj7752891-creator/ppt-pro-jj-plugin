#!/usr/bin/env python3
"""Independent AI online asset search, analysis, and safe download module.

Features:
- Strictly gated by config.json -> asset_search.enabled (default false; --force-enable for on-demand)
- Real online open-license providers: Openverse API & Wikimedia Commons API (zero hardcoded keys)
- Per-slide asset need extraction (CN + EN keywords, skips slides that need no images)
- Watermark/low-res/duplicate filtering + explicit license & copyright notice preservation
- Safe download verification (magic bytes + Pillow verify(), rejects scripts/executables)
- Per-slide manifest management (confirm / reject / replace without affecting other slides)
"""
import argparse
import hashlib
import io
import json
import os
import re
import sys
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

USER_AGENT = "PPTProJJ/1.2.1 (https://github.com/ppt-pro-jj; open-asset-search)"
WATERMARK_DOMAINS = (
    "shutterstock.com", "gettyimages.com", "istockphoto.com", "alamy.com",
    "dreamstime.com", "123rf.com", "depositphotos.com", "vecteezy.com",
    "vcg.com", "nipic.com", "58pic.com", "ibaotu.com",
)
WATERMARK_PATH_HINTS = ("/image_1300/", "watermark", "preview_wm")

# Lightweight CN -> EN visual topic dictionary for international image search
CN_EN_MAP = {
    "人工智能": "artificial intelligence",
    "大模型": "large language model neural network",
    "云计算": "cloud computing server",
    "数据中心": "data center server room",
    "数据分析": "data analytics dashboard",
    "制造业": "modern smart manufacturing factory",
    "智能制造": "industrial automation robotics factory",
    "供应链": "global logistics supply chain",
    "新能源": "renewable energy solar wind",
    "光伏": "solar power panels",
    "医疗": "modern healthcare medical technology",
    "教育": "modern classroom university learning",
    "金融": "modern finance architecture",
    "团队": "business team collaboration office",
    "架构": "system architecture technology abstract",
    "城市": "modern city skyline",
    "乡村": "countryside landscape nature",
    "农业": "modern agriculture farm",
    "芯片": "semiconductor microchip macro",
    "安全": "cybersecurity digital protection",
    "增长": "business growth upward",
    "效率": "productivity workflow minimal",
}


def configure_utf8_stdio():
    for stream_name in ("stdout", "stderr"):
        stream = getattr(sys, stream_name, None)
        if stream is not None and hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def load_asset_config(config_override: str = None) -> dict:
    plugin_root = Path(__file__).resolve().parents[3]
    cfg_path = Path(config_override) if config_override else (plugin_root / "config.json")
    defaults = {
        "enabled": False,
        "providers": ["openverse", "wikimedia"],
        "max_candidates_per_slide": 5,
        "min_width": 800,
        "min_height": 450,
        "timeout_sec": 15,
        "require_user_confirm": True,
    }
    if cfg_path.is_file():
        try:
            cfg = json.loads(cfg_path.read_text(encoding="utf-8"))
            defaults.update(cfg.get("asset_search", {}))
        except Exception:
            pass
    return defaults


def _is_watermarked_url(url: str) -> bool:
    low = (url or "").lower()
    if any(dom in low for dom in WATERMARK_DOMAINS):
        return True
    if any(hint in low for hint in WATERMARK_PATH_HINTS):
        return True
    return False


def _extract_keywords_for_slide(topic: str, slide: dict) -> tuple[bool, str, list[str], list[str], str]:
    """Determine if slide needs an asset, its type, and CN/EN keywords."""
    role = str(slide.get("role", "")).lower()
    title = str(slide.get("title", "")).strip()
    body = str(slide.get("content", "") or slide.get("body", "")).strip()
    explicit_no = slide.get("needs_asset") is False or role in ("toc", "divider_text_only", "pure_table")
    if explicit_no:
        return False, "none", [], [], "页面定位无需配图（纯目录/纯表格/留白页）"

    combined = f"{title} {body}".strip()
    if not combined:
        combined = topic

    # Asset type inference from slide role/content
    if any(k in combined for k in ("图标", "icon", "符号", "矢量")):
        asset_type = "icon"
    elif any(k in combined for k in ("插画", "illustration", "手绘", "扁平", "3D")):
        asset_type = "illustration"
    elif role in ("cover", "title", "section", "closing", "summary"):
        asset_type = "background"
    else:
        asset_type = "photo"

    # Extract CN tokens (2-6 char phrases / words) and map to EN
    cn_terms = []
    en_terms = []
    for cn_k, en_v in CN_EN_MAP.items():
        if cn_k in combined:
            cn_terms.append(cn_k)
            en_terms.append(en_v)

    # Also keep explicit ASCII/English words from slide text
    ascii_words = re.findall(r"[A-Za-z][A-Za-z0-9_-]{2,}", combined)
    for w in ascii_words:
        if w.lower() not in ("the", "and", "for", "with", "ppt", "slide"):
            en_terms.append(w)

    if not cn_terms and re.search(r"[\u4e00-\u9fff]", title):
        cn_terms.append(title[:12])
    if not en_terms:
        # Fallback to topic mapping or clean topic words
        for cn_k, en_v in CN_EN_MAP.items():
            if cn_k in topic:
                en_terms.append(en_v)
        if not en_terms:
            en_terms.append("modern minimal business technology" if asset_type != "icon" else "minimal vector icon")

    # Deduplicate preserving order
    cn_terms = list(dict.fromkeys(cn_terms))[:4]
    en_terms = list(dict.fromkeys(en_terms))[:4]
    return True, asset_type, cn_terms, en_terms, f"基于本页内容({title or role})匹配 {asset_type}"


def analyze_outline(outline: dict) -> dict:
    topic = str(outline.get("topic", "")).strip()
    audience = str(outline.get("audience", "")).strip()
    slides = outline.get("slides", [])
    results = []
    for idx, sl in enumerate(slides, start=1):
        needs, atype, kw_zh, kw_en, reason = _extract_keywords_for_slide(topic, sl)
        results.append({
            "slide_index": sl.get("index", idx),
            "title": sl.get("title", ""),
            "needs_asset": needs,
            "asset_type": atype,
            "keywords_zh": kw_zh,
            "keywords_en": kw_en,
            "search_query": " ".join(kw_en[:2]) if kw_en else " ".join(kw_zh[:2]),
            "reason": reason,
        })
    return {"ok": True, "topic": topic, "audience": audience, "slides": results}


def _validate_http_url(url: str):
    parsed = urllib.parse.urlparse((url or "").strip())
    if parsed.scheme.lower() not in ("http", "https") or not parsed.netloc:
        raise ValueError(f"Unsupported or unsafe URL scheme (only http/https allowed): {url!r}")


def _http_get_json(url: str, headers: dict = None, timeout_sec: int = 15) -> dict:
    _validate_http_url(url)
    hdrs = {"User-Agent": USER_AGENT, "Accept": "application/json"}
    if headers:
        hdrs.update(headers)
    req = urllib.request.Request(url, headers=hdrs)
    with urllib.request.urlopen(req, timeout=timeout_sec) as resp:
        raw = resp.read().decode("utf-8", errors="replace")
        return json.loads(raw)


def search_openverse(query: str, limit: int = 8, timeout_sec: int = 15) -> list[dict]:
    params = urllib.parse.urlencode({"q": query, "page_size": max(limit, 10)})
    url = f"https://api.openverse.org/v1/images/?{params}"
    data = _http_get_json(url, timeout_sec=timeout_sec)
    out = []
    for item in data.get("results", []):
        img_url = item.get("url") or ""
        if not img_url or _is_watermarked_url(img_url):
            continue
        out.append({
            "provider": "openverse",
            "source_site": item.get("source") or "openverse",
            "title": item.get("title") or "",
            "image_url": img_url,
            "thumbnail_url": item.get("thumbnail") or img_url,
            "landing_url": item.get("foreign_landing_url") or img_url,
            "width": item.get("width") or 0,
            "height": item.get("height") or 0,
            "license": f"{item.get('license', 'unknown')} {item.get('license_version', '')}".strip(),
            "attribution": item.get("creator") or "Unknown",
            "copyright_notice": "请在使用前核对原网页授权条款（CC0/CC-BY 等需按要求署名或确认商用范围）",
        })
    return out


def search_wikimedia(query: str, limit: int = 8, timeout_sec: int = 15) -> list[dict]:
    params = urllib.parse.urlencode({
        "action": "query",
        "generator": "search",
        "gsrsearch": query,
        "gsrnamespace": "6",
        "gsrlimit": str(max(limit, 10)),
        "prop": "imageinfo",
        "iiprop": "url|size|mime|extmetadata",
        "format": "json",
    })
    url = f"https://commons.wikimedia.org/w/api.php?{params}"
    data = _http_get_json(url, timeout_sec=timeout_sec)
    pages = (data.get("query") or {}).get("pages") or {}
    out = []
    for _pid, page in pages.items():
        infos = page.get("imageinfo") or []
        if not infos:
            continue
        ii = infos[0]
        mime = (ii.get("mime") or "").lower()
        if mime not in ("image/jpeg", "image/png", "image/webp"):
            continue
        img_url = ii.get("url") or ""
        if not img_url or _is_watermarked_url(img_url):
            continue
        meta = ii.get("extmetadata") or {}
        lic = (meta.get("LicenseShortName") or {}).get("value") or "Wikimedia Commons"
        artist = re.sub(r"<[^>]+>", "", (meta.get("Artist") or {}).get("value") or "Unknown").strip()
        out.append({
            "provider": "wikimedia",
            "source_site": "commons.wikimedia.org",
            "title": (page.get("title") or "").replace("File:", ""),
            "image_url": img_url,
            "thumbnail_url": ii.get("thumburl") or img_url,
            "landing_url": ii.get("descriptionurl") or img_url,
            "width": ii.get("width") or 0,
            "height": ii.get("height") or 0,
            "license": lic,
            "attribution": artist[:120],
            "copyright_notice": "请在使用前核对 Wikimedia Commons 授权条款（如 CC0/CC-BY-SA）",
        })
    return out


def search_online(
    query: str,
    providers: list[str],
    max_candidates: int = 5,
    min_width: int = 800,
    min_height: int = 450,
    timeout_sec: int = 15,
    rejected_urls: set[str] = None,
) -> dict:
    rejected = rejected_urls or set()
    candidates = []
    seen_urls = set()
    provider_errors = []

    for prov in providers:
        try:
            if prov == "openverse":
                rows = search_openverse(query, limit=max_candidates * 2, timeout_sec=timeout_sec)
            elif prov == "wikimedia":
                rows = search_wikimedia(query, limit=max_candidates * 2, timeout_sec=timeout_sec)
            else:
                continue
            for r in rows:
                u = r["image_url"]
                if u in seen_urls or u in rejected:
                    continue
                w, h = int(r.get("width") or 0), int(r.get("height") or 0)
                if (w and w < min_width) or (h and h < min_height):
                    continue
                seen_urls.add(u)
                candidates.append(r)
        except Exception as ex:
            provider_errors.append({"provider": prov, "error": f"{type(ex).__name__}: {ex}"})

    candidates = candidates[:max_candidates]
    if not candidates and provider_errors:
        return {
            "ok": False,
            "query": query,
            "candidates": [],
            "provider_errors": provider_errors,
            "fallback": "网络搜索不可用或超时，请继续使用原有 PPT 生成流程或离线渐变成底。",
        }
    return {
        "ok": True,
        "query": query,
        "count": len(candidates),
        "candidates": candidates,
        "provider_errors": provider_errors,
    }


def download_and_verify_asset(url: str, out_dir: Path, filename_stem: str, timeout_sec: int = 15) -> dict:
    """Download image safely and verify magic bytes + Pillow integrity (no scripts/executables)."""
    from PIL import Image

    try:
        _validate_http_url(url)
    except ValueError as ex:
        return {"ok": False, "url": url, "error": str(ex)}

    out_dir.mkdir(parents=True, exist_ok=True)
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    try:
        with urllib.request.urlopen(req, timeout=timeout_sec) as resp:
            if resp.status != 200:
                return {"ok": False, "url": url, "error": f"HTTP {resp.status}"}
            ctype = (resp.headers.get("Content-Type") or "").lower()
            if "html" in ctype or "javascript" in ctype or "text/" in ctype:
                return {"ok": False, "url": url, "error": f"Unexpected Content-Type: {ctype}"}
            data = resp.read(25 * 1024 * 1024)
    except Exception as ex:
        return {"ok": False, "url": url, "error": f"Download failed: {type(ex).__name__}: {ex}"}

    if len(data) < 1024:
        return {"ok": False, "url": url, "error": f"Downloaded file too small ({len(data)} bytes)"}

    # Verify real image via Pillow
    try:
        with Image.open(io.BytesIO(data)) as im:
            fmt = (im.format or "").upper()
            im.verify()
        with Image.open(io.BytesIO(data)) as im2:
            w, h = im2.size
    except Exception as ex:
        return {"ok": False, "url": url, "error": f"Corrupted or non-image file rejected: {ex}"}

    ext = ".jpg" if fmt == "JPEG" else f".{fmt.lower()}" if fmt in ("PNG", "WEBP") else ".png"
    safe_stem = re.sub(r"[^A-Za-z0-9_-]+", "_", filename_stem).strip("_") or "asset"
    out_path = out_dir / f"{safe_stem}{ext}"
    out_path.write_bytes(data)
    sha256 = hashlib.sha256(data).hexdigest()
    return {
        "ok": True,
        "url": url,
        "local_path": str(out_path),
        "format": fmt,
        "width": w,
        "height": h,
        "size_bytes": len(data),
        "sha256": sha256,
    }


def _load_manifest(path: Path) -> dict:
    if path.is_file():
        return json.loads(path.read_text(encoding="utf-8"))
    return {"version": 1, "slides": {}, "rejected_urls_by_slide": {}}


def _save_manifest(path: Path, data: dict):
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(f"{path.name}.{os.getpid()}.tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    os.replace(tmp, path)


def main():
    configure_utf8_stdio()
    ap = argparse.ArgumentParser(description="Independent AI online asset search module")
    ap.add_argument("--config", default=None, help="Optional override config.json")
    ap.add_argument("--force-enable", action="store_true", help="Run even when config.json asset_search.enabled is false")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p_an = sub.add_parser("analyze", help="Analyze slide outline and extract per-slide asset needs & keywords")
    p_an.add_argument("--input", required=True, help="Input outline JSON path")

    p_se = sub.add_parser("search", help="Run real online image search")
    p_se.add_argument("--query", required=True, help="Search query")
    p_se.add_argument("--max-candidates", type=int, default=None)
    p_se.add_argument("--manifest", default=None, help="Optional manifest JSON to exclude rejected URLs for --slide")
    p_se.add_argument("--slide", default=None, help="Slide index for rejected-URL filtering")

    p_dl = sub.add_parser("download", help="Download and verify a user-confirmed image")
    p_dl.add_argument("--url", required=True, help="Confirmed image URL")
    p_dl.add_argument("--fallback-url", default=None, help="Optional fallback URL if primary fails")
    p_dl.add_argument("--out-dir", required=True, help="Destination directory")
    p_dl.add_argument("--name", default="asset", help="Output filename stem")

    p_mf = sub.add_parser("manifest", help="Confirm, reject, or replace per-slide asset selection")
    p_mf.add_argument("--path", required=True, help="Path to asset_manifest.json")
    p_mf.add_argument("--action", choices=["confirm", "reject", "replace", "show"], required=True)
    p_mf.add_argument("--slide", required=True, help="Slide index (e.g. 1)")
    p_mf.add_argument("--url", default=None, help="Candidate image URL")
    p_mf.add_argument("--source", default="", help="Source site / landing URL")
    p_mf.add_argument("--license", default="", help="License string")
    p_mf.add_argument("--local-path", default="", help="Verified local file path")

    args = ap.parse_args()
    cfg = load_asset_config(args.config)
    if not cfg.get("enabled", False) and not args.force_enable:
        print(json.dumps({
            "ok": True,
            "enabled": False,
            "fallback": "asset_search is disabled in config.json; continue with original Mode A/B/C workflow.",
        }, ensure_ascii=False, indent=2))
        sys.exit(0)

    if args.cmd == "analyze":
        outline = json.loads(Path(args.input).read_text(encoding="utf-8"))
        print(json.dumps(analyze_outline(outline), ensure_ascii=False, indent=2))
        return

    if args.cmd == "search":
        rejected = set()
        if args.manifest and args.slide:
            mf = _load_manifest(Path(args.manifest))
            rejected = set(mf.get("rejected_urls_by_slide", {}).get(str(args.slide), []))
        res = search_online(
            args.query,
            providers=cfg.get("providers", ["openverse", "wikimedia"]),
            max_candidates=args.max_candidates or int(cfg.get("max_candidates_per_slide", 5)),
            min_width=int(cfg.get("min_width", 800)),
            min_height=int(cfg.get("min_height", 450)),
            timeout_sec=int(cfg.get("timeout_sec", 15)),
            rejected_urls=rejected,
        )
        print(json.dumps(res, ensure_ascii=False, indent=2))
        sys.exit(0 if res.get("ok") else 2)

    if args.cmd == "download":
        res = download_and_verify_asset(args.url, Path(args.out_dir), args.name, timeout_sec=int(cfg.get("timeout_sec", 15)))
        if not res.get("ok") and args.fallback_url:
            res = download_and_verify_asset(args.fallback_url, Path(args.out_dir), args.name, timeout_sec=int(cfg.get("timeout_sec", 15)))
        print(json.dumps(res, ensure_ascii=False, indent=2))
        sys.exit(0 if res.get("ok") else 1)

    if args.cmd == "manifest":
        mf_path = Path(args.path)
        mf = _load_manifest(mf_path)
        skey = str(args.slide)
        if args.action == "show":
            print(json.dumps(mf, ensure_ascii=False, indent=2))
            return
        if args.action == "reject":
            if not args.url:
                sys.exit("ERROR: --url required for reject")
            rej = mf["rejected_urls_by_slide"].setdefault(skey, [])
            if args.url not in rej:
                rej.append(args.url)
            _save_manifest(mf_path, mf)
            print(json.dumps({"ok": True, "action": "rejected", "slide": skey, "url": args.url}, ensure_ascii=False))
            return
        if args.action in ("confirm", "replace"):
            if not args.url:
                sys.exit("ERROR: --url required")
            mf["slides"][skey] = {
                "status": "confirmed",
                "url": args.url,
                "source": args.source,
                "license": args.license,
                "local_path": args.local_path,
            }
            _save_manifest(mf_path, mf)
            print(json.dumps({"ok": True, "action": args.action, "slide": skey, "entry": mf["slides"][skey]}, ensure_ascii=False))


if __name__ == "__main__":
    main()
