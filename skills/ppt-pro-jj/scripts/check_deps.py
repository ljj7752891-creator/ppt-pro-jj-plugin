#!/usr/bin/env python3
"""Zero-dependency pre-flight environment checker & consent-gated installer.

ALWAYS run without --install first to inspect the host environment.
NEVER invoke --install until the user has been explicitly informed of the missing
packages and exact pip command and has approved the download.
"""
from __future__ import annotations
import argparse
import importlib.util
import json
import os
import platform
import shutil
import subprocess
import sys
from pathlib import Path

PACKAGES = [
    {
        "import_name": "lxml",
        "pip_name": "lxml>=4.9",
        "modes": ["a", "b", "c"],
        "purpose": "Mode B/C OOXML 精确读写与保留动画/Morph 属性",
    },
    {
        "import_name": "PIL",
        "pip_name": "Pillow>=10.0",
        "modes": ["a", "b", "c"],
        "purpose": "羽化渐变遮罩、统一调色兜底与渲染图尺寸校验",
    },
    {
        "import_name": "pptx",
        "pip_name": "python-pptx>=0.6.23",
        "modes": ["a"],
        "purpose": "Mode A 从零生成 .pptx 与 Smoke 回归测试样本",
    },
]

_SHELL_UNSAFE_CHARS = set(' \t><|&^();"\'')


def configure_utf8_stdio():
    """Safely configure stdout/stderr to UTF-8; tolerate None streams (e.g. pythonw)."""
    for stream_name in ("stdout", "stderr"):
        stream = getattr(sys, stream_name, None)
        if stream is not None and hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def safe_emit_json(obj: dict):
    """Emit UTF-8 JSON reliably even when stdout is redirected or None."""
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


def format_cmd_arg(arg: str) -> str:
    """Quote an argument safely for Windows CMD, PowerShell, and POSIX shells."""
    if not arg or any(ch in _SHELL_UNSAFE_CHARS for ch in arg):
        escaped = arg.replace('"', '\\"')
        return f'"{escaped}"'
    return arg


def format_command_display(argv: list[str]) -> str | None:
    if not argv:
        return None
    return " ".join(format_cmd_arg(a) for a in argv)


def has_module(mod_name: str) -> bool:
    return importlib.util.find_spec(mod_name) is not None


def detect_windows_powerpoint(platform_name: str = None) -> dict:
    plat = platform_name or sys.platform
    if plat != "win32":
        return {"available": False, "reason": f"Non-Windows OS ({plat})"}
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"PowerPoint.Application\CLSID") as k:
            clsid, _ = winreg.QueryValueEx(k, "")
        return {"available": bool(clsid), "clsid": clsid}
    except OSError:
        return {"available": False, "reason": "PowerPoint.Application COM ProgID not registered"}


def detect_libreoffice(platform_name: str = None, path_exists_fn=None, which_fn=None) -> dict:
    plat = platform_name or sys.platform
    exists = path_exists_fn or os.path.isfile
    which = which_fn or shutil.which

    candidates = []
    for name in ("soffice", "libreoffice"):
        w = which(name)
        if w:
            candidates.append(w)

    if plat == "darwin":
        mac_candidates = [
            "/Applications/LibreOffice.app/Contents/MacOS/soffice",
            os.path.expanduser("~/Applications/LibreOffice.app/Contents/MacOS/soffice"),
            "/opt/homebrew/bin/soffice",
            "/usr/local/bin/soffice",
        ]
        for cand in mac_candidates:
            if exists(cand):
                candidates.append(cand)
    elif plat == "win32":
        for cand in (
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ):
            if exists(cand):
                candidates.append(cand)
    else:
        for cand in ("/usr/bin/soffice", "/usr/local/bin/soffice", "/snap/bin/libreoffice"):
            if exists(cand):
                candidates.append(cand)

    # Deduplicate preserving order
    detected_paths = []
    seen = set()
    for c in candidates:
        norm = os.path.normpath(c)
        if norm not in seen:
            seen.add(norm)
            detected_paths.append(c)

    soffice = detected_paths[0] if detected_paths else None

    pdftoppm = which("pdftoppm")
    has_fitz = has_module("fitz")
    has_pypdfium2 = has_module("pypdfium2")
    pdf_converter = (
        "pdftoppm" if pdftoppm
        else "pymupdf" if has_fitz
        else "pypdfium2" if has_pypdfium2
        else None
    )

    install_hint = None
    if not soffice:
        if plat == "darwin":
            install_hint = "macOS 可运行 `brew install --cask libreoffice poppler` 或从 libreoffice.org 安装 LibreOffice"
        elif plat == "win32":
            install_hint = "Windows 可安装 Microsoft PowerPoint 或 LibreOffice"
        else:
            install_hint = "Linux 可运行 `sudo apt install libreoffice poppler-utils`（或对应发行版包管理器）"
    elif not pdf_converter:
        install_hint = "已检测到 LibreOffice，但缺少 PDF 转 PNG 工具：请安装 poppler（pdftoppm）或 `pip install pymupdf`"

    return {
        "available": bool(soffice and pdf_converter),
        "soffice": soffice,
        "detected_paths": detected_paths,
        "pdf_converter": pdf_converter,
        "install_hint": install_hint,
        "reason": None if (soffice and pdf_converter) else (
            "soffice not found" if not soffice else "soffice found, but no PDF-to-PNG tool (pdftoppm / pymupdf / pypdfium2)"
        ),
    }


def check_environment(mode: str = "all", simulate_missing=None) -> dict:
    sim_set = {s.strip().lower() for s in (simulate_missing or []) if s.strip()}
    py_ver = ".".join(str(x) for x in sys.version_info[:3])
    py_ok = sys.version_info >= (3, 9)
    pip_ok = has_module("pip")

    pkg_status = []
    missing_required = []
    missing_optional = []

    for spec in PACKAGES:
        installed = has_module(spec["import_name"])
        if spec["import_name"].lower() in sim_set or spec["pip_name"].split(">=")[0].lower() in sim_set:
            installed = False

        required = (mode == "all") or (mode in spec["modes"])
        item = {
            "import": spec["import_name"],
            "pip": spec["pip_name"],
            "installed": installed,
            "required_for_mode": required,
            "purpose": spec["purpose"],
        }
        pkg_status.append(item)
        if not installed:
            if required:
                missing_required.append(item)
            else:
                missing_optional.append(item)

    to_install = [p["pip"] for p in missing_required]
    install_cmd = (
        [sys.executable, "-m", "pip", "install", *to_install]
        if to_install
        else []
    )

    ppt_com = detect_windows_powerpoint()
    lo_info = detect_libreoffice()
    if ppt_com["available"]:
        recommended_render = "powerpoint-com"
    elif lo_info["available"]:
        recommended_render = "libreoffice"
    else:
        recommended_render = "none"

    warnings = []
    if not py_ok:
        warnings.append(f"Python {py_ver} < 3.9，建议升级 Python 3.9+")
    if missing_required and not pip_ok:
        warnings.append("缺失必需依赖但当前 Python 环境未安装 pip，请先配置 pip 或虚拟环境")
    if recommended_render == "none":
        hint = lo_info.get("install_hint") or ""
        warnings.append(
            f"未检测到可用渲染后端（Windows PowerPoint COM 或 LibreOffice+pdftoppm/PyMuPDF）；静态 PNG 质检将跳过，需用户本地打开验收。{hint}".strip()
        )

    return {
        "ok": py_ok and (len(missing_required) == 0),
        "mode": mode,
        "os": platform.system(),
        "python": {"version": py_ver, "executable": sys.executable, "ok": py_ok, "pip_available": pip_ok},
        "packages": pkg_status,
        "missing_required": missing_required,
        "missing_optional": missing_optional,
        "needs_user_consent_to_install": len(missing_required) > 0,
        "install_command_display": format_command_display(install_cmd),
        "install_argv": install_cmd,
        "render_backends": {
            "powerpoint_com": ppt_com,
            "libreoffice": lo_info,
            "recommended": recommended_render,
        },
        "warnings": warnings,
    }


def main():
    configure_utf8_stdio()
    ap = argparse.ArgumentParser(description="Pre-flight dependency check & consent-gated installer")
    ap.add_argument("--mode", choices=["all", "a", "b", "c"], default="all", help="Check dependencies for mode")
    ap.add_argument(
        "--install",
        action="store_true",
        help="Install missing required Python packages via pip (ONLY use after explicit user confirmation!)",
    )
    ap.add_argument(
        "--include-optional",
        action="store_true",
        help="With --install, also install optional packages missing for other modes",
    )
    ap.add_argument(
        "--simulate-missing",
        default="",
        help="Comma-separated package names to simulate missing (for self-testing only; never installs)",
    )
    args = ap.parse_args()

    sim = [s for s in args.simulate_missing.split(",") if s.strip()]
    report = check_environment(args.mode, simulate_missing=sim)

    if args.install:
        if sim:
            safe_emit_json({"ok": False, "error": "--install cannot be combined with --simulate-missing"})
            sys.exit(1)
        targets = [p["pip"] for p in report["missing_required"]]
        if args.include_optional:
            targets.extend(p["pip"] for p in report["missing_optional"])
        if not targets:
            report["install_result"] = {"ran": False, "message": "All target Python dependencies are already installed."}
            safe_emit_json(report)
            sys.exit(0 if report["ok"] else 1)
        if not report["python"]["pip_available"]:
            report["install_result"] = {"ran": False, "error": "pip is not available in current Python environment."}
            safe_emit_json(report)
            sys.exit(1)

        cmd = [sys.executable, "-m", "pip", "install", *targets]
        proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
        post = check_environment(args.mode)
        post["install_result"] = {
            "ran": True,
            "command": format_command_display(cmd),
            "argv": cmd,
            "returncode": proc.returncode,
            "stdout_tail": "\n".join(proc.stdout.splitlines()[-15:]),
            "stderr_tail": "\n".join(proc.stderr.splitlines()[-15:]),
        }
        safe_emit_json(post)
        sys.exit(0 if (proc.returncode == 0 and post["ok"]) else 1)

    safe_emit_json(report)
    sys.exit(0 if report["ok"] else 2)


if __name__ == "__main__":
    main()
