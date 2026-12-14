#!/usr/bin/env python3
"""Clean unreferenced slides, orphan rels, orphan media/notes, and stale Content-Types
from an unpacked .pptx scratch directory (Mode B).

P1-2 safety protections:
- Validates unpacked directory structure before touching any files
- Creates a recoverable temporary snapshot before mutation and auto-restores on failure
- Verifies zero active references before deleting any resource
- Recomputes references after removing orphan slides/notes/charts
- Outputs exact list of every removed file
"""
import argparse
import json
import re
import shutil
import sys
import tempfile
from pathlib import Path
from lxml import etree

NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"


def configure_utf8_stdio():
    for stream_name in ("stdout", "stderr"):
        stream = getattr(sys, stream_name, None)
        if stream is not None and hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def resolve_rel(owner_part: str, target: str) -> str:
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


def rels_owner(rels_posix: str) -> str:
    if rels_posix == "_rels/.rels":
        return ""
    parts = rels_posix.split("/")
    idx = parts.index("_rels")
    owner_dir = "/".join(parts[:idx])
    owner_file = parts[idx + 1][:-len(".rels")]
    return f"{owner_dir}/{owner_file}" if owner_dir else owner_file


def _collect_referenced(root_dir: Path) -> set[str]:
    referenced = set()
    for rp in root_dir.rglob("*.rels"):
        rel_posix = rp.relative_to(root_dir).as_posix()
        owner = rels_owner(rel_posix)
        rt = etree.parse(str(rp))
        for rel in rt.getroot():
            if rel.get("TargetMode") == "External":
                continue
            target = rel.get("Target", "")
            if target:
                referenced.add(resolve_rel(owner, target))
    return referenced


def _restore_snapshot(snapshot_dir: Path, root_dir: Path):
    for item in list(root_dir.iterdir()):
        if item.is_dir():
            shutil.rmtree(item)
        else:
            item.unlink()
    for item in snapshot_dir.iterdir():
        dst = root_dir / item.name
        if item.is_dir():
            shutil.copytree(item, dst)
        else:
            shutil.copy2(item, dst)


def clean_unpacked(root_dir: Path, simulate_error: bool = False) -> dict:
    removed = {"slides": [], "rels_removed": [], "media": [], "notes": [], "charts": [], "embeddings": [], "content_types": []}

    pres_xml = root_dir / "ppt" / "presentation.xml"
    pres_rels_xml = root_dir / "ppt" / "_rels" / "presentation.xml.rels"
    ct_path = root_dir / "[Content_Types].xml"
    if not pres_xml.is_file() or not pres_rels_xml.is_file() or not ct_path.is_file():
        raise FileNotFoundError("Invalid unpacked pptx: missing presentation.xml, presentation.xml.rels, or [Content_Types].xml")

    with tempfile.TemporaryDirectory(prefix="ppt_clean_snap_") as snap_tmp:
        snap_dir = Path(snap_tmp) / "snapshot"
        shutil.copytree(root_dir, snap_dir)
        try:
            pres_tree = etree.parse(str(pres_xml))
            rels_tree = etree.parse(str(pres_rels_xml))
            rels_root = rels_tree.getroot()

            active_rids = {
                el.get(f"{{{NS_R}}}id")
                for el in pres_tree.getroot().iter()
                if el.tag == f"{{{NS_P}}}sldId" and el.get(f"{{{NS_R}}}id")
            }

            active_slides = set()
            stale_rel_nodes = []
            for rel in list(rels_root):
                rid = rel.get("Id")
                rtype = rel.get("Type", "")
                target = rel.get("Target", "")
                if rtype.endswith("/slide"):
                    part = resolve_rel("ppt/presentation.xml", target)
                    if rid in active_rids:
                        active_slides.add(part)
                    else:
                        stale_rel_nodes.append((rel, part))

            if stale_rel_nodes:
                for rel, part in stale_rel_nodes:
                    rels_root.remove(rel)
                    removed["rels_removed"].append(part)
                rels_tree.write(str(pres_rels_xml), xml_declaration=True, encoding="UTF-8", standalone=True)

            slides_dir = root_dir / "ppt" / "slides"
            if slides_dir.exists():
                for sp in sorted(slides_dir.glob("slide*.xml")):
                    if not re.fullmatch(r"slide\d+\.xml", sp.name):
                        continue
                    rel_posix = f"ppt/slides/{sp.name}"
                    if rel_posix not in active_slides:
                        sp.unlink()
                        removed["slides"].append(rel_posix)
                        s_rels = slides_dir / "_rels" / f"{sp.name}.rels"
                        if s_rels.exists():
                            s_rels.unlink()
                            removed["rels_removed"].append(f"ppt/slides/_rels/{sp.name}.rels")

            if simulate_error:
                raise RuntimeError("Simulated mid-clean failure")

            referenced = _collect_referenced(root_dir)

            notes_dir = root_dir / "ppt" / "notesSlides"
            if notes_dir.exists():
                for np in sorted(notes_dir.glob("notesSlide*.xml")):
                    part = f"ppt/notesSlides/{np.name}"
                    if part not in referenced:
                        np.unlink()
                        removed["notes"].append(part)
                        n_rels = notes_dir / "_rels" / f"{np.name}.rels"
                        if n_rels.exists():
                            n_rels.unlink()
                            removed["rels_removed"].append(f"ppt/notesSlides/_rels/{np.name}.rels")

            charts_dir = root_dir / "ppt" / "charts"
            if charts_dir.exists():
                for cp in sorted(charts_dir.glob("chart*.xml")):
                    part = f"ppt/charts/{cp.name}"
                    if part not in referenced:
                        cp.unlink()
                        removed["charts"].append(part)
                        c_rels = charts_dir / "_rels" / f"{cp.name}.rels"
                        if c_rels.exists():
                            c_rels.unlink()
                            removed["rels_removed"].append(f"ppt/charts/_rels/{cp.name}.rels")

            # Recompute references after removing orphan notesSlides & charts
            referenced = _collect_referenced(root_dir)

            emb_dir = root_dir / "ppt" / "embeddings"
            if emb_dir.exists():
                for ep in sorted(emb_dir.iterdir()):
                    if ep.is_file():
                        part = f"ppt/embeddings/{ep.name}"
                        if part not in referenced:
                            ep.unlink()
                            removed["embeddings"].append(part)

            media_dir = root_dir / "ppt" / "media"
            if media_dir.exists():
                for mp in sorted(media_dir.iterdir()):
                    if mp.is_file():
                        part = f"ppt/media/{mp.name}"
                        if part not in referenced:
                            mp.unlink()
                            removed["media"].append(part)

            ct_tree = etree.parse(str(ct_path))
            ct_root = ct_tree.getroot()
            ct_changed = False
            for ov in list(ct_root):
                if ov.tag == f"{{{NS_CT}}}Override":
                    part_name = (ov.get("PartName") or "").lstrip("/")
                    if part_name and not (root_dir / part_name).exists():
                        ct_root.remove(ov)
                        removed["content_types"].append(part_name)
                        ct_changed = True
            if ct_changed:
                ct_tree.write(str(ct_path), xml_declaration=True, encoding="UTF-8", standalone=True)
        except Exception:
            _restore_snapshot(snap_dir, root_dir)
            raise

    return removed


def main():
    configure_utf8_stdio()
    ap = argparse.ArgumentParser(description="Clean orphan slides/media/content-types in unpacked .pptx")
    ap.add_argument("unpacked_dir", help="Path to unpacked .pptx scratch directory")
    ap.add_argument("--simulate-error", action="store_true", help=argparse.SUPPRESS)
    args = ap.parse_args()
    root_dir = Path(args.unpacked_dir)
    if not root_dir.is_dir():
        print(f"ERROR: directory not found: {root_dir}", file=sys.stderr)
        sys.exit(1)
    summary = clean_unpacked(root_dir, simulate_error=args.simulate_error)
    print(json.dumps({"ok": True, "removed": summary}, ensure_ascii=False))


if __name__ == "__main__":
    main()
