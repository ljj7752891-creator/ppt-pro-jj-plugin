#!/usr/bin/env python3
"""Cross-platform PPTX slide renderer router.

Backend selection (configurable via plugin root config.json -> render):
- Windows (auto / powerpoint-com): delegates to scripts/render.ps1 (PowerPoint COM).
  * Honors render.refuse_if_running (default true -> exit code 2 when POWERPNT is running).
  * Preserves exact PageSetup aspect ratio (16:9, 4:3, custom) at default width 1920px.
- Non-Windows or Windows without PowerPoint (auto / libreoffice):
  * Converts via LibreOffice headless (soffice --convert-to pdf) + pdftoppm / PyMuPDF / pypdfium2
    into an isolated render_<ts>_<pid> directory with {0:D3} naming and exact aspect ratio.
- No backend available: exits with code 3 and structured JSON so callers degrade gracefully.
"""
import argparse
import importlib.util
import json
import os
import platform
import shutil
import subprocess
import sys
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path
from xml.etree import ElementTree as ET

EMU_PER_PT = 12700.0
NS_P = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main"}


def configure_utf8_stdio():
    for stream_name in ("stdout", "stderr"):
        stream = getattr(sys, stream_name, None)
        if stream is not None and hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def safe_emit_json(obj: dict):
    payload = json.dumps(obj, ensure_ascii=False, indent=2)
    out = getattr(sys, "stdout", None)
    if out is None:
        return
    try:
        out.write(payload + "\n")
        out.flush()
    except UnicodeEncodeError:
        buf = getattr(out, "buffer", None)
        if buf is not None:
            buf.write((payload + "\n").encode("utf-8", errors="replace"))
            buf.flush()
        else:
            print(json.dumps(obj, ensure_ascii=True, indent=2))


def load_render_config() -> dict:
    plugin_root = Path(__file__).resolve().parents[3]
    cfg_path = plugin_root / "config.json"
    defaults = {"backend": "auto", "width": 1920, "refuse_if_running": True, "timeout_sec": 120}
    if cfg_path.is_file():
        try:
            cfg = json.loads(cfg_path.read_text(encoding="utf-8"))
            defaults.update(cfg.get("render", {}))
        except Exception:
            pass
    return defaults


def read_pptx_page_setup(pptx_path: Path) -> tuple:
    """Return (width_pt, height_pt, aspect_label)."""
    try:
        with zipfile.ZipFile(pptx_path, "r") as z:
            pres = ET.fromstring(z.read("ppt/presentation.xml"))
            sld_sz = pres.find("p:sldSz", NS_P)
            if sld_sz is not None:
                sw = round(int(sld_sz.get("cx", 0)) / EMU_PER_PT, 2)
                sh = round(int(sld_sz.get("cy", 0)) / EMU_PER_PT, 2)
                if sh > 0:
                    ar = sw / sh
                    if abs(ar - 16.0 / 9.0) < 0.02:
                        label = "16:9"
                    elif abs(ar - 4.0 / 3.0) < 0.02:
                        label = "4:3"
                    else:
                        label = f"{ar:.2f}:1"
                    return sw, sh, label
    except Exception:
        pass
    return 960.0, 540.0, "16:9"


def has_windows_powerpoint() -> bool:
    if sys.platform != "win32":
        return False
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"PowerPoint.Application\CLSID") as k:
            val, _ = winreg.QueryValueEx(k, "")
            return bool(val)
    except OSError:
        return False


def find_soffice():
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if not found and sys.platform == "darwin":
        for cand in (
            "/Applications/LibreOffice.app/Contents/MacOS/soffice",
            os.path.expanduser("~/Applications/LibreOffice.app/Contents/MacOS/soffice"),
            "/opt/homebrew/bin/soffice",
            "/usr/local/bin/soffice",
        ):
            if os.path.isfile(cand):
                found = cand
                break
    if not found and sys.platform == "win32":
        for cand in (
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ):
            if os.path.isfile(cand):
                found = cand
                break
    if not found and sys.platform not in ("win32", "darwin"):
        for cand in ("/usr/bin/soffice", "/usr/local/bin/soffice", "/snap/bin/libreoffice"):
            if os.path.isfile(cand):
                found = cand
                break
    return found


def run_powerpoint_com(pptx_path: Path, out_dir: Path, width: int, prefix: str, reuse_running: bool, timeout_sec: int) -> int:
    ps1 = Path(__file__).resolve().parent / "render.ps1"
    shell = shutil.which("powershell") or shutil.which("pwsh")
    if not shell:
        safe_emit_json({"ok": False, "backend": "powerpoint-com", "error": "PowerShell executable not found"})
        return 1

    cmd = [
        shell, "-NoProfile", "-ExecutionPolicy", "Bypass",
        "-File", str(ps1),
        "-PptxPath", str(pptx_path),
        "-OutDir", str(out_dir),
        "-Width", str(width),
        "-Prefix", prefix,
    ]
    if reuse_running:
        cmd.append("-ReuseRunning")

    try:
        proc = subprocess.run(
            cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=timeout_sec
        )
    except subprocess.TimeoutExpired:
        safe_emit_json({
            "ok": False,
            "backend": "powerpoint-com",
            "error": f"PowerPoint COM rendering timed out after {timeout_sec}s",
        })
        return 1

    if proc.stdout.strip():
        try:
            parsed = json.loads(proc.stdout.strip())
            safe_emit_json(parsed)
        except json.JSONDecodeError:
            print(proc.stdout.strip())
    elif proc.stderr.strip():
        safe_emit_json({
            "ok": False,
            "backend": "powerpoint-com",
            "error": proc.stderr.strip(),
        })
    return proc.returncode


def run_libreoffice(pptx_path: Path, out_dir: Path, width: int, prefix: str, timeout_sec: int) -> int:
    soffice = find_soffice()
    if not soffice:
        safe_emit_json({
            "ok": False,
            "skipped": True,
            "backend": "none",
            "error": "LibreOffice (soffice) not installed.",
        })
        return 3

    out_dir.mkdir(parents=True, exist_ok=True)
    run_dir = out_dir / f"render_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{os.getpid()}"
    run_dir.mkdir(parents=True, exist_ok=True)

    sw_pt, sh_pt, ar_label = read_pptx_page_setup(pptx_path)
    target_h = int(round(width * (sh_pt / sw_pt))) if sw_pt > 0 else int(round(width * 9.0 / 16.0))
    dpi = max(72, int(round(width / (sw_pt / 72.0)))) if sw_pt > 0 else 150

    result = {
        "ok": False,
        "backend": "libreoffice",
        "refused": False,
        "reused_instance": False,
        "width": width,
        "height": target_h,
        "slide_width_pt": sw_pt,
        "slide_height_pt": sh_pt,
        "aspect_ratio": ar_label,
        "count": 0,
        "dir": str(run_dir),
        "files": [],
        "error": None,
    }

    try:
        with tempfile.TemporaryDirectory(prefix="ppt_lo_") as tmp_dir:
            tmp_p = Path(tmp_dir)
            profile_uri = (tmp_p / "lo_profile").as_uri()
            cmd = [
                soffice,
                f"-env:UserInstallation={profile_uri}",
                "--headless",
                "--norestore",
                "--convert-to", "pdf",
                "--outdir", str(tmp_p),
                str(pptx_path),
            ]
            try:
                proc = subprocess.run(
                    cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=timeout_sec
                )
            except subprocess.TimeoutExpired:
                result["error"] = f"LibreOffice PDF conversion timed out after {timeout_sec}s"
                safe_emit_json(result)
                shutil.rmtree(run_dir, ignore_errors=True)
                return 1

            pdf_path = tmp_p / f"{pptx_path.stem}.pdf"
            if proc.returncode != 0 or not pdf_path.is_file():
                result["error"] = f"LibreOffice PDF conversion failed: {proc.stderr.strip() or proc.stdout.strip()}"
                safe_emit_json(result)
                shutil.rmtree(run_dir, ignore_errors=True)
                return 1

            pdftoppm = shutil.which("pdftoppm")
            exported = []
            if pdftoppm:
                raw_prefix = tmp_p / "page"
                p2 = subprocess.run(
                    [pdftoppm, "-png", "-r", str(dpi), str(pdf_path), str(raw_prefix)],
                    capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=timeout_sec
                )
                if p2.returncode != 0:
                    raise RuntimeError(f"pdftoppm failed: {p2.stderr.strip()}")
                raw_pngs = sorted(tmp_p.glob("page-*.png"))
                for idx, src_png in enumerate(raw_pngs, start=1):
                    dst = run_dir / f"{prefix}_{idx:03d}.png"
                    shutil.move(str(src_png), str(dst))
                    exported.append(dst)
            elif importlib.util.find_spec("fitz") is not None:
                import fitz
                doc = fitz.open(str(pdf_path))
                for idx, page in enumerate(doc, start=1):
                    scale = width / page.rect.width if page.rect.width > 0 else 2.0
                    pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale))
                    dst = run_dir / f"{prefix}_{idx:03d}.png"
                    pix.save(str(dst))
                    exported.append(dst)
                doc.close()
            elif importlib.util.find_spec("pypdfium2") is not None:
                import pypdfium2 as pdfium
                pdf = pdfium.PdfDocument(str(pdf_path))
                for idx in range(len(pdf)):
                    page = pdf[idx]
                    pw = page.get_width()
                    scale = width / pw if pw > 0 else 2.0
                    bm = page.render(scale=scale)
                    dst = run_dir / f"{prefix}_{idx + 1:03d}.png"
                    bm.to_pil().save(str(dst))
                    exported.append(dst)
                pdf.close()
            else:
                result["skipped"] = True
                result["error"] = "LibreOffice produced PDF, but no PDF-to-PNG backend found (install poppler/pdftoppm, pymupdf, or pypdfium2)."
                safe_emit_json(result)
                shutil.rmtree(run_dir, ignore_errors=True)
                return 3

            valid_files = []
            for p in exported:
                if not p.is_file() or p.stat().st_size <= 1024:
                    raise RuntimeError(f"Exported PNG missing or empty: {p}")
                valid_files.append(str(p))

            result["files"] = valid_files
            result["count"] = len(valid_files)
            result["ok"] = len(valid_files) > 0
            if not result["ok"]:
                result["error"] = "Zero slides rendered"
    except Exception as ex:
        result["error"] = str(ex)
        shutil.rmtree(run_dir, ignore_errors=True)

    safe_emit_json(result)
    return 0 if result["ok"] else 1


def main():
    configure_utf8_stdio()
    cfg = load_render_config()
    ap = argparse.ArgumentParser(description="Cross-platform PPTX slide renderer")
    ap.add_argument("pptx", help="Path to input .pptx file")
    ap.add_argument("--out-dir", required=True, help="Output directory for isolated render subdir")
    ap.add_argument("--width", type=int, default=int(cfg.get("width", 1920)), help="Output PNG width in px")
    ap.add_argument("--prefix", default="slide", help="Filename prefix")
    ap.add_argument("--backend", choices=["auto", "powerpoint-com", "libreoffice"], default=cfg.get("backend", "auto"))
    ap.add_argument("--reuse-running", action="store_true", help="Windows COM only: reuse running POWERPNT safely without Quit()")
    ap.add_argument("--timeout", type=int, default=int(cfg.get("timeout_sec", 120)), help="Render timeout in seconds")
    args = ap.parse_args()

    pptx_path = Path(args.pptx).resolve()
    if not pptx_path.is_file():
        safe_emit_json({"ok": False, "error": f"File not found: {pptx_path}"})
        sys.exit(1)
    out_dir = Path(args.out_dir).resolve()

    reuse_running = bool(args.reuse_running) or (not bool(cfg.get("refuse_if_running", True)))

    backend = args.backend
    if backend == "powerpoint-com":
        sys.exit(run_powerpoint_com(pptx_path, out_dir, args.width, args.prefix, reuse_running, args.timeout))
    if backend == "libreoffice":
        sys.exit(run_libreoffice(pptx_path, out_dir, args.width, args.prefix, args.timeout))

    if has_windows_powerpoint():
        rc = run_powerpoint_com(pptx_path, out_dir, args.width, args.prefix, reuse_running, args.timeout)
        sys.exit(rc)

    if find_soffice():
        sys.exit(run_libreoffice(pptx_path, out_dir, args.width, args.prefix, args.timeout))

    safe_emit_json({
        "ok": False,
        "skipped": True,
        "backend": "none",
        "os": platform.system(),
        "error": "No supported render backend found (Windows PowerPoint COM or LibreOffice + pdftoppm/PyMuPDF). Skip static PNG QA and ask the user to inspect locally in PowerPoint/Keynote.",
    })
    sys.exit(3)


if __name__ == "__main__":
    main()
