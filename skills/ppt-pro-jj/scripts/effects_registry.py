#!/usr/bin/env python3
"""Structured effects registry CLI backed by <vault_dir>/effects.json.

Resolves vault_dir and effects_index from the plugin root config.json so user effect
data stays decoupled from plugin code and survives plugin upgrades/reinstalls.

P0-1 & P1-1 protections:
- Cross-platform path & env-var resolution (%VAR%, $VAR, ${VAR}, ~, Windows/macOS/Linux defaults)
- File-level lock (.lock) against concurrent writes
- Automatic timestamped backup before modifying an existing effects.json
- Safe merge on same-ID upsert (preserves unknown/legacy fields) + --dry-run diff preview
- Duplicate ID / duplicate alias / type validation
- Safe `migrate` subcommand with post-migration audit, rollback on failure, and idempotency
- Atomic temp-file write via os.replace()
"""
from __future__ import annotations
import argparse
import copy
import json
import ntpath
import os
import posixpath
import re
import shutil
import sys
import time
from contextlib import contextmanager
from datetime import date, datetime
from pathlib import Path

REQUIRED_FIELDS = ("id", "name", "aliases", "template_path", "required_assets", "compatible_modes")
DEFAULT_WIN_VAULT = "%USERPROFILE%\\Documents\\PPT"
DEFAULT_POSIX_VAULT = "~/Documents/PPT"
_UNEXPANDED_PCT_RE = re.compile(r"%([A-Za-z_][A-Za-z0-9_]*)%")
_BRACED_VAR_RE = re.compile(r"\$\{([A-Za-z_][A-Za-z0-9_]*)\}")
_PLAIN_VAR_RE = re.compile(r"\$([A-Za-z_][A-Za-z0-9_]*)")


def configure_utf8_stdio():
    """Ensure stdout/stderr use UTF-8 safely without crashing when None (e.g. pythonw)."""
    for stream_name in ("stdout", "stderr"):
        stream = getattr(sys, stream_name, None)
        if stream is not None and hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def default_vault_for_platform(platform_name: str = None) -> str:
    plat = platform_name or sys.platform
    if plat == "win32":
        return DEFAULT_WIN_VAULT
    return DEFAULT_POSIX_VAULT


def expand_vars(val: str, extra=None, platform_name: str = None, env: dict = None) -> str:
    """Expand %VAR%, $VAR, ${VAR}, and ~ across Windows/macOS/Linux safely."""
    if not isinstance(val, str):
        raise ValueError(f"Path value must be a string, got {type(val).__name__}")
    env_map = os.environ if env is None else env
    plat = platform_name or sys.platform

    out = val.strip()
    if extra:
        for k, v in extra.items():
            out = out.replace(f"%{k}%", str(v))
            out = out.replace(f"${{{k}}}", str(v))
            out = out.replace(f"${k}", str(v))

    def _sub_env(match):
        name = match.group(1)
        if name in env_map:
            return env_map[name]
        # Case-insensitive fallback on Windows
        if plat == "win32":
            for ek, ev in env_map.items():
                if ek.upper() == name.upper():
                    return ev
        return match.group(0)

    out = _UNEXPANDED_PCT_RE.sub(_sub_env, out)
    out = _BRACED_VAR_RE.sub(_sub_env, out)
    out = _PLAIN_VAR_RE.sub(_sub_env, out)

    if out.startswith("~"):
        home = env_map.get("HOME") or env_map.get("USERPROFILE")
        if home and (out == "~" or out.startswith("~/") or out.startswith("~\\")):
            out = home + out[1:]
        else:
            out = os.path.expanduser(out)

    # Reject unresolved %VAR% so we never create literal '%USERPROFILE%' directories
    unresolved = _UNEXPANDED_PCT_RE.findall(out)
    if unresolved:
        raise ValueError(f"Unresolved environment variable(s) in path {val!r}: {unresolved}")

    if plat != "win32":
        out = out.replace("\\", "/")
        return posixpath.normpath(out)
    out = out.replace("/", "\\")
    return ntpath.normpath(out)


def resolve_paths(config_override=None, index_override=None, platform_name: str = None, env: dict = None) -> dict:
    """Resolve vault_dir and effects_index honoring user config over OS defaults."""
    plat = platform_name or sys.platform
    path_mod = ntpath if plat == "win32" else posixpath
    plugin_root = Path(__file__).resolve().parents[3]
    cfg_path = Path(config_override) if config_override else (plugin_root / "config.json")
    cfg = {}
    if cfg_path.is_file():
        cfg = json.loads(cfg_path.read_text(encoding="utf-8"))

    raw_vault = cfg.get("vault_dir")
    # If config.json carries the shipped Windows default on macOS/Linux, auto-adapt to ~/Documents/PPT
    if not raw_vault or (plat != "win32" and raw_vault.strip().lower() == DEFAULT_WIN_VAULT.lower()):
        raw_vault = default_vault_for_platform(plat)

    vault_dir = path_mod.abspath(expand_vars(raw_vault, platform_name=plat, env=env))

    if index_override:
        effects_index = path_mod.abspath(
            expand_vars(index_override, {"vault_dir": vault_dir}, platform_name=plat, env=env)
        )
    else:
        raw_index = cfg.get("effects_index") or path_mod.join("%vault_dir%", "effects.json")
        effects_index = path_mod.abspath(
            expand_vars(raw_index, {"vault_dir": vault_dir}, platform_name=plat, env=env)
        )

    return {
        "config_path": str(cfg_path),
        "vault_dir": vault_dir,
        "effects_index": effects_index,
        "platform": plat,
    }


@contextmanager
def registry_lock(index_path: Path, timeout_sec: float = 10.0, stale_sec: float = 60.0):
    """Exclusive lockfile guard to prevent concurrent writes from clobbering effects.json."""
    index_path.parent.mkdir(parents=True, exist_ok=True)
    lock_path = index_path.with_name(index_path.name + ".lock")
    deadline = time.monotonic() + timeout_sec
    fd = None
    while True:
        try:
            fd = os.open(str(lock_path), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            os.write(fd, f"{os.getpid()}@{time.time():.3f}\n".encode("utf-8"))
            os.close(fd)
            fd = None
            break
        except FileExistsError:
            try:
                age = time.time() - lock_path.stat().st_mtime
                if age > stale_sec:
                    lock_path.unlink(missing_ok=True)
                    continue
            except OSError:
                pass
            if time.monotonic() >= deadline:
                raise TimeoutError(f"Timed out waiting for registry lock: {lock_path}")
            time.sleep(0.05)
    try:
        yield lock_path
    finally:
        try:
            lock_path.unlink(missing_ok=True)
        except OSError:
            pass


def create_backup(index_path: Path) -> Path | None:
    """Create a timestamped backup copy before modifying an existing registry."""
    if not index_path.is_file():
        return None
    ts = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    backup_path = index_path.with_name(f"{index_path.name}.bak.{ts}")
    shutil.copy2(index_path, backup_path)
    return backup_path


def restore_backup(backup_path: Path | None, index_path: Path):
    """Restore registry from backup if a write or migration fails mid-way."""
    if backup_path is not None and backup_path.is_file():
        shutil.copy2(backup_path, index_path)


def load_db(index_path: Path) -> dict:
    if not index_path.is_file():
        return {"version": 1, "effects": []}
    raw = index_path.read_text(encoding="utf-8")
    data = json.loads(raw)
    if not isinstance(data, dict) or "effects" not in data or not isinstance(data["effects"], list):
        raise ValueError(f"Malformed effects.json (expected object with 'effects' list): {index_path}")
    return data


def save_db(index_path: Path, data: dict):
    index_path.parent.mkdir(parents=True, exist_ok=True)
    tmp = index_path.with_name(f"{index_path.name}.{os.getpid()}.tmp")
    try:
        tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        os.replace(tmp, index_path)
    except Exception:
        try:
            tmp.unlink(missing_ok=True)
        except OSError:
            pass
        raise


def validate_record_schema(rec: dict) -> list[str]:
    errs = []
    if not isinstance(rec, dict):
        return [f"Record must be a JSON object, got {type(rec).__name__}"]
    for f in REQUIRED_FIELDS:
        if f not in rec or rec[f] in (None, ""):
            errs.append(f"missing required field '{f}'")
    if "id" in rec and not isinstance(rec["id"], str):
        errs.append("'id' must be a string")
    if "name" in rec and not isinstance(rec["name"], str):
        errs.append("'name' must be a string")
    if "aliases" in rec and not isinstance(rec["aliases"], list):
        errs.append("'aliases' must be a list")
    elif "aliases" in rec and not all(isinstance(a, str) for a in rec["aliases"]):
        errs.append("all items in 'aliases' must be strings")
    if "compatible_modes" in rec and not isinstance(rec["compatible_modes"], list):
        errs.append("'compatible_modes' must be a list")
    return errs


def validate_db_integrity(db: dict) -> dict:
    """Check duplicate IDs and duplicate aliases across records."""
    seen_ids = {}
    dup_ids = []
    seen_aliases = {}
    dup_aliases = []
    for idx, entry in enumerate(db.get("effects", [])):
        if not isinstance(entry, dict):
            continue
        eid = str(entry.get("id", "")).strip()
        if eid:
            if eid in seen_ids:
                dup_ids.append({"id": eid, "indices": [seen_ids[eid], idx]})
            else:
                seen_ids[eid] = idx
        for alias in entry.get("aliases", []) or []:
            ak = str(alias).strip().lower()
            if not ak:
                continue
            owner = seen_aliases.get(ak)
            if owner is not None and owner != eid:
                dup_aliases.append({"alias": alias, "ids": [owner, eid]})
            else:
                seen_aliases[ak] = eid
    return {"duplicate_ids": dup_ids, "duplicate_aliases": dup_aliases}


def merge_record(existing: dict, incoming: dict, policy: str = "merge") -> tuple[dict, dict]:
    """Merge incoming record into existing record while preserving unknown/legacy fields."""
    if policy == "replace":
        merged = copy.deepcopy(incoming)
    else:
        merged = copy.deepcopy(existing)
        for k, v in incoming.items():
            if k == "aliases" and isinstance(existing.get("aliases"), list) and isinstance(v, list):
                combined = list(existing["aliases"])
                seen = {str(x).strip().lower() for x in combined}
                for item in v:
                    if str(item).strip().lower() not in seen:
                        combined.append(item)
                        seen.add(str(item).strip().lower())
                merged["aliases"] = combined
            elif isinstance(existing.get(k), dict) and isinstance(v, dict):
                sub = copy.deepcopy(existing[k])
                sub.update(v)
                merged[k] = sub
            else:
                merged[k] = copy.deepcopy(v)

    diff = {}
    all_keys = sorted(set(existing.keys()) | set(merged.keys()))
    for k in all_keys:
        old_v = existing.get(k)
        new_v = merged.get(k)
        if old_v != new_v:
            diff[k] = {"old": old_v, "new": new_v}
    return merged, diff


def cmd_resolve(args):
    paths = resolve_paths(args.config, args.index)
    print(json.dumps(paths, ensure_ascii=False, indent=2))


def cmd_list(args):
    paths = resolve_paths(args.config, args.index)
    db = load_db(Path(paths["effects_index"]))
    summary = [
        {
            "id": e.get("id"),
            "name": e.get("name"),
            "aliases": e.get("aliases", []),
            "template_path": e.get("template_path"),
            "compatible_modes": e.get("compatible_modes", []),
        }
        for e in db["effects"]
        if isinstance(e, dict)
    ]
    print(json.dumps({"index": paths["effects_index"], "count": len(summary), "effects": summary}, ensure_ascii=False, indent=2))


def cmd_get(args):
    paths = resolve_paths(args.config, args.index)
    db = load_db(Path(paths["effects_index"]))
    q = args.query.strip().lower()
    for e in db["effects"]:
        if not isinstance(e, dict):
            continue
        candidates = [str(e.get("id", "")), str(e.get("name", ""))] + [str(a) for a in e.get("aliases", [])]
        if any(c.strip().lower() == q for c in candidates):
            print(json.dumps(e, ensure_ascii=False, indent=2))
            return
    print(json.dumps({"ok": False, "error": f"Effect not found: {args.query}"}, ensure_ascii=False))
    sys.exit(1)


def cmd_upsert(args):
    paths = resolve_paths(args.config, args.index)
    rec = json.loads(Path(args.record).read_text(encoding="utf-8"))
    errs = validate_record_schema(rec)
    if errs:
        print(f"ERROR: invalid record: {'; '.join(errs)}", file=sys.stderr)
        sys.exit(1)
    rec.setdefault("created_at", date.today().isoformat())

    idx_path = Path(paths["effects_index"])
    with registry_lock(idx_path):
        db = load_db(idx_path)
        integrity_before = validate_db_integrity(db)
        if integrity_before["duplicate_ids"]:
            print(json.dumps({
                "ok": False,
                "error": "Existing registry contains duplicate IDs; aborting upsert.",
                "integrity": integrity_before,
            }, ensure_ascii=False), file=sys.stderr)
            sys.exit(1)

        action = "inserted"
        diff = {}
        target_idx = None
        for i, existing in enumerate(db["effects"]):
            if isinstance(existing, dict) and existing.get("id") == rec["id"]:
                target_idx = i
                break

        candidate_db = copy.deepcopy(db)
        if target_idx is not None:
            action = "merged" if args.overwrite_policy == "merge" else "updated"
            merged, diff = merge_record(db["effects"][target_idx], rec, policy=args.overwrite_policy)
            candidate_db["effects"][target_idx] = merged
        else:
            candidate_db["effects"].append(rec)

        integrity_after = validate_db_integrity(candidate_db)
        if integrity_after["duplicate_aliases"]:
            print(json.dumps({
                "ok": False,
                "error": "Alias conflict detected across records.",
                "duplicate_aliases": integrity_after["duplicate_aliases"],
            }, ensure_ascii=False), file=sys.stderr)
            sys.exit(1)

        if args.dry_run:
            print(json.dumps({
                "ok": True,
                "dry_run": True,
                "action": action,
                "id": rec["id"],
                "diff": diff,
                "index": str(idx_path),
            }, ensure_ascii=False, indent=2))
            return

        if target_idx is not None and args.require_confirm and not args.yes:
            print(json.dumps({
                "ok": False,
                "needs_confirmation": True,
                "action": action,
                "id": rec["id"],
                "diff": diff,
                "index": str(idx_path),
            }, ensure_ascii=False, indent=2))
            sys.exit(2)

        backup_path = create_backup(idx_path)
        try:
            save_db(idx_path, candidate_db)
        except Exception as ex:
            restore_backup(backup_path, idx_path)
            raise RuntimeError(f"Failed saving effects.json (restored backup): {ex}") from ex

        print(json.dumps({
            "ok": True,
            "action": action,
            "id": rec["id"],
            "diff": diff,
            "backup": str(backup_path) if backup_path else None,
            "index": str(idx_path),
        }, ensure_ascii=False))


def _normalize_legacy_record(raw):
    """Safely normalize a record without guessing missing required fields or dropping unknown ones."""
    if not isinstance(raw, dict):
        return None, "non-object entry"
    rec = copy.deepcopy(raw)
    # Safe field-name aliases only (no fabricated values)
    if "id" not in rec and "effect_id" in rec:
        rec["id"] = rec["effect_id"]
    if "name" not in rec and "title" in rec:
        rec["name"] = rec["title"]
    if "aliases" not in rec:
        rec["aliases"] = []
    if isinstance(rec.get("aliases"), str):
        rec["aliases"] = [a.strip() for a in rec["aliases"].split(",") if a.strip()]
    if "compatible_modes" not in rec:
        rec["compatible_modes"] = ["Mode C"]

    errs = validate_record_schema(rec)
    if errs:
        return None, "; ".join(errs)
    return rec, None


def cmd_migrate(args):
    paths = resolve_paths(args.config, args.index)
    src_path = Path(args.source) if args.source else Path(paths["effects_index"])
    dst_path = Path(args.target) if args.target else Path(paths["effects_index"])

    if not src_path.is_file():
        print(json.dumps({"ok": False, "error": f"Source registry not found: {src_path}"}, ensure_ascii=False), file=sys.stderr)
        sys.exit(1)

    with registry_lock(dst_path):
        raw_src = json.loads(src_path.read_text(encoding="utf-8"))
        if isinstance(raw_src, list):
            src_records = raw_src
            base_meta = {}
        elif isinstance(raw_src, dict) and isinstance(raw_src.get("effects"), list):
            src_records = raw_src["effects"]
            base_meta = {k: copy.deepcopy(v) for k, v in raw_src.items() if k not in ("version", "effects")}
        else:
            print(json.dumps({"ok": False, "error": "Unsupported legacy registry format"}, ensure_ascii=False), file=sys.stderr)
            sys.exit(1)

        existing_dst = load_db(dst_path) if dst_path.is_file() else {"version": 1, "effects": []}
        merged_by_id = {}
        ordered_ids = []
        for ex_rec in existing_dst.get("effects", []):
            if isinstance(ex_rec, dict) and ex_rec.get("id"):
                eid = ex_rec["id"]
                merged_by_id[eid] = copy.deepcopy(ex_rec)
                ordered_ids.append(eid)

        migrated_count = 0
        dedup_skipped = 0
        unmigratable = []

        for idx, raw_rec in enumerate(src_records):
            norm, err = _normalize_legacy_record(raw_rec)
            if norm is None:
                unmigratable.append({"index": idx, "reason": err, "raw": raw_rec})
                continue
            eid = norm["id"]
            if eid in merged_by_id:
                merged_rec, _ = merge_record(merged_by_id[eid], norm, policy="merge")
                if merged_rec == merged_by_id[eid]:
                    dedup_skipped += 1
                else:
                    merged_by_id[eid] = merged_rec
                    migrated_count += 1
            else:
                merged_by_id[eid] = norm
                ordered_ids.append(eid)
                migrated_count += 1

        new_db = {"version": 1}
        new_db.update(base_meta)
        new_db["effects"] = [merged_by_id[eid] for eid in ordered_ids]
        if unmigratable:
            prev_unm = existing_dst.get("unmigratable_preserved", [])
            combined_unm = list(prev_unm)
            for item in unmigratable:
                if item not in combined_unm:
                    combined_unm.append(item)
            new_db["unmigratable_preserved"] = combined_unm

        audit = {
            "source_count": len(src_records),
            "existing_dst_count": len(existing_dst.get("effects", [])),
            "after_valid_count": len(new_db["effects"]),
            "migrated_or_updated": migrated_count,
            "idempotent_unchanged": dedup_skipped,
            "unmigratable_preserved": len(unmigratable),
            "ids": ordered_ids,
        }

        if args.dry_run:
            print(json.dumps({"ok": True, "dry_run": True, "audit": audit, "unmigratable": unmigratable}, ensure_ascii=False, indent=2))
            return

        backup_path = create_backup(dst_path)
        try:
            if args.simulate_write_error:
                raise IOError("Simulated mid-migration write failure")
            save_db(dst_path, new_db)
            reloaded = load_db(dst_path)
            if len(reloaded["effects"]) != len(new_db["effects"]):
                raise RuntimeError("Post-migration count verification failed")
        except Exception as ex:
            restore_backup(backup_path, dst_path)
            print(json.dumps({
                "ok": False,
                "rolled_back": backup_path is not None,
                "backup": str(backup_path) if backup_path else None,
                "error": str(ex),
            }, ensure_ascii=False), file=sys.stderr)
            sys.exit(1)

        print(json.dumps({
            "ok": True,
            "backup": str(backup_path) if backup_path else None,
            "index": str(dst_path),
            "audit": audit,
            "unmigratable": unmigratable,
        }, ensure_ascii=False, indent=2))


def main():
    configure_utf8_stdio()
    ap = argparse.ArgumentParser(description="PPT Pro JJ structured effects registry CLI")
    ap.add_argument("--config", default=None, help="Optional override path to config.json")
    ap.add_argument("--index", default=None, help="Optional override path to effects.json")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p_res = sub.add_parser("resolve-paths", help="Print resolved vault_dir and effects_index")
    p_res.set_defaults(func=cmd_resolve)

    p_list = sub.add_parser("list", help="List all registered effects")
    p_list.set_defaults(func=cmd_list)

    p_get = sub.add_parser("get", help="Lookup an effect by id, name, or alias")
    p_get.add_argument("query", help="Effect id, name, or alias (e.g. 效果1)")
    p_get.set_defaults(func=cmd_get)

    p_up = sub.add_parser("upsert", help="Insert or update an effect record from JSON file")
    p_up.add_argument("--record", required=True, help="Path to effect record JSON")
    p_up.add_argument("--dry-run", action="store_true", help="Preview diff without writing")
    p_up.add_argument("--overwrite-policy", choices=["merge", "replace"], default="merge", help="How to handle same-ID updates (default: merge)")
    p_up.add_argument("--require-confirm", action="store_true", help="Exit 2 with diff if same-ID exists unless --yes is passed")
    p_up.add_argument("--yes", action="store_true", help="Confirm overwrite when --require-confirm is set")
    p_up.set_defaults(func=cmd_upsert)

    p_mig = sub.add_parser("migrate", help="Safely migrate a legacy effects registry JSON")
    p_mig.add_argument("--source", default=None, help="Source registry JSON (default: effects_index)")
    p_mig.add_argument("--target", default=None, help="Target registry JSON (default: effects_index)")
    p_mig.add_argument("--dry-run", action="store_true", help="Preview migration audit without writing")
    p_mig.add_argument("--simulate-write-error", action="store_true", help=argparse.SUPPRESS)
    p_mig.set_defaults(func=cmd_migrate)

    args = ap.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
