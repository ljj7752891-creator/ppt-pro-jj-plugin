#!/usr/bin/env python3
"""Pack an unpacked OOXML directory into a valid .pptx archive.

P1-3 & P1-4 protections:
- Validates input directory structure and output path (refuses collision inside input dir)
- Excludes .DS_Store, Thumbs.db, __MACOSX, __pycache__, *.pyc, *.tmp
- Forces forward-slash '/' ZIP internal paths with [Content_Types].xml placed first
- Re-opens packed ZIP to verify CRC integrity, zero backslash entries, and entry count
"""
import sys
import zipfile
from pathlib import Path

SKIP_NAMES = {".DS_Store", "Thumbs.db", "desktop.ini"}
SKIP_DIR_PARTS = {"__MACOSX", "__pycache__"}
SKIP_SUFFIXES = {".pyc", ".pyo", ".tmp"}


def configure_utf8_stdio():
    for stream_name in ("stdout", "stderr"):
        stream = getattr(sys, stream_name, None)
        if stream is not None and hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def _should_skip(rel_parts: tuple[str, ...], name: str, suffix: str) -> bool:
    if name in SKIP_NAMES:
        return True
    if suffix.lower() in SKIP_SUFFIXES:
        return True
    if any(part in SKIP_DIR_PARTS for part in rel_parts):
        return True
    return False


def pack_pptx(src: Path, out: Path) -> int:
    src_resolved = src.resolve()
    out_resolved = out.resolve()
    if not src_resolved.is_dir():
        raise FileNotFoundError(f"Source directory not found: {src}")
    if out_resolved == src_resolved or src_resolved in out_resolved.parents:
        raise ValueError(f"Output path {out_resolved} must not reside inside source directory {src_resolved}")
    if not (src_resolved / "ppt" / "presentation.xml").is_file():
        raise ValueError(f"Invalid unpacked PPTX (missing ppt/presentation.xml): {src_resolved}")

    files = sorted(
        p for p in src_resolved.rglob("*")
        if p.is_file() and not _should_skip(p.relative_to(src_resolved).parts, p.name, p.suffix)
    )
    head = [p for p in files if p.relative_to(src_resolved).as_posix() == "[Content_Types].xml"]
    rest = [p for p in files if p.relative_to(src_resolved).as_posix() != "[Content_Types].xml"]
    if not head:
        raise ValueError("missing [Content_Types].xml")

    out_resolved.parent.mkdir(parents=True, exist_ok=True)
    tmp_out = out_resolved.with_name(f"{out_resolved.name}.tmp")
    try:
        with zipfile.ZipFile(tmp_out, "w", zipfile.ZIP_DEFLATED) as z:
            for p in head + rest:
                arcname = p.relative_to(src_resolved).as_posix()
                if "\\" in arcname:
                    raise ValueError(f"Backslash detected in ZIP arcname: {arcname}")
                z.write(p, arcname)

        # Post-pack verification
        with zipfile.ZipFile(tmp_out, "r") as z_chk:
            bad = z_chk.testzip()
            if bad is not None:
                raise RuntimeError(f"ZIP CRC verification failed at entry: {bad}")
            names = z_chk.namelist()
            if any("\\" in n for n in names):
                raise RuntimeError("Backslash found in packed ZIP entries")
            if "[Content_Types].xml" not in names or len(names) != len(files):
                raise RuntimeError("Packed ZIP entry count mismatch")

        tmp_out.replace(out_resolved)
    except Exception:
        try:
            tmp_out.unlink(missing_ok=True)
        except OSError:
            pass
        raise
    return len(files)


def main():
    configure_utf8_stdio()
    if len(sys.argv) < 3:
        sys.exit("Usage: pack.py <unpacked_dir> <out.pptx>")
    src = Path(sys.argv[1])
    out = Path(sys.argv[2])
    try:
        count = pack_pptx(src, out)
    except Exception as ex:
        sys.exit(f"ERROR: {ex}")
    print(f"packed {out} ({count} entries)")


if __name__ == "__main__":
    main()
