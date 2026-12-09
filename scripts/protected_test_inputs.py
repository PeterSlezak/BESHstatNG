"""Verify or explicitly provision only the authenticated original test inputs.

Default verification never creates input files. Provisioning is opt-in and uses
exclusive creation after all source/destination observations have been frozen.
No expected data is generated; no existing input or receipt is overwritten.
"""
from __future__ import annotations
from dataclasses import dataclass
from pathlib import Path
import argparse
import hashlib
import json
import os
import re
import stat
import sys
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
APPROVED_PLAN_BYTES = 376_162


@dataclass(frozen=True)
class PlanAuthority:
    sha256: str
    count: int
    total_bytes: int


APPROVED_AUTHORITY = PlanAuthority(
    "942b8a203a5b4200369023f2432d3cf8afa12d5f25d9b9031c937ec26328b270",
    437,
    6_002_676,
)


@dataclass(frozen=True)
class InputSpec:
    path: str
    bytes: int
    sha256: str
    reason: str


@dataclass(frozen=True)
class ApprovedPlan:
    authority: PlanAuthority
    original_source_root: Path
    original_destination_root: str
    files: tuple[InputSpec, ...]


class PreflightError(ValueError):
    def __init__(self, code: str, message: str, receipt_dir: Path | None = None):
        super().__init__(message)
        self.code = code
        self.receipt_dir = receipt_dir


def _sha(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def _relative(value: Any) -> str:
    if not isinstance(value, str) or not value:
        raise PreflightError("UNSAFE_PATH", "Input path must be a nonempty string")
    if value.startswith("/") or "\\" in value or ":" in value:
        raise PreflightError("UNSAFE_PATH", "Input path must use relative slash-separated components")
    for part in value.split("/"):
        if (part in ("", ".", "..") or part.endswith((" ", "."))
                or any(ord(c) < 32 for c in part)
                or re.fullmatch(r"(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\..*)?", part, re.I)):
            raise PreflightError("UNSAFE_PATH", "Unsafe input path component")
    return value


def _decode_plan(raw: bytes, authority: PlanAuthority) -> ApprovedPlan:
    """Policy-parameterized parser for deterministic synthetic engine tests.

    The real CLI always uses APPROVED_AUTHORITY; there is no CLI hash override.
    """
    if _sha(raw) != authority.sha256:
        raise PreflightError("PLAN_SHA256", "Plan bytes do not match approved authority")
    try:
        document = json.loads(raw)
    except (UnicodeDecodeError, json.JSONDecodeError) as exc:
        raise PreflightError("PLAN_JSON", "Approved plan is not valid UTF-8 JSON") from exc
    if not isinstance(document, dict) or not isinstance(document.get("files"), list):
        raise PreflightError("PLAN_SCHEMA", "Plan requires a files array")
    source = document.get("source_root_readonly")
    destination = document.get("destination_root")
    if not isinstance(source, str) or not Path(source).is_absolute():
        raise PreflightError("PLAN_ROOT", "Plan source authority must be absolute")
    if not isinstance(destination, str) or not Path(destination).is_absolute():
        raise PreflightError("PLAN_ROOT", "Historical destination authority must be absolute")
    source_root = Path(source).resolve()
    old_destination = Path(destination).resolve()
    files = []
    seen = set()
    for row in document["files"]:
        if not isinstance(row, dict):
            raise PreflightError("PLAN_SCHEMA", "Input record must be an object")
        path = _relative(row.get("path"))
        key = path.casefold()
        if key in seen:
            raise PreflightError("DUPLICATE_PATH", "Duplicate or case-colliding input paths")
        seen.add(key)
        size = row.get("bytes")
        digest = row.get("sha256")
        reason = row.get("reason")
        if (type(size) is not int or size < 0 or not isinstance(digest, str)
                or re.fullmatch("[0-9a-f]{64}", digest) is None
                or not isinstance(reason, str) or not reason):
            raise PreflightError("PLAN_SCHEMA", "Invalid input size, SHA256 or provenance reason")
        for field, root in [("source_path", source_root), ("destination_path", old_destination)]:
            original = row.get(field)
            if (not isinstance(original, str) or not Path(original).is_absolute()
                    or Path(original).resolve() != (root / path).resolve()):
                raise PreflightError("PLAN_PATH_AUTHORITY", "Original path does not match its root/path authority")
        files.append(InputSpec(path, size, digest, reason))
    if len(files) != authority.count or sum(x.bytes for x in files) != authority.total_bytes:
        raise PreflightError("PLAN_POPULATION", "Plan count or total byte authority differs")
    return ApprovedPlan(authority, source_root, destination, tuple(files))


def load_approved_plan(path: Path) -> ApprovedPlan:
    # Bound unauthenticated metadata by the observed exact pinned-plan size.
    # The SHA256 authority still authenticates every byte; no CLI override exists.
    path = Path(path)
    if path.stat().st_size != APPROVED_PLAN_BYTES:
        raise PreflightError("PLAN_SIZE", "Plan size differs from authenticated original metadata")
    with path.open("rb") as stream:
        raw = stream.read(APPROVED_PLAN_BYTES + 1)
    if len(raw) != APPROVED_PLAN_BYTES:
        raise PreflightError("PLAN_SIZE", "Plan size changed during bounded metadata read")
    return _decode_plan(raw, APPROVED_AUTHORITY)


def _reparse(info: os.stat_result) -> bool:
    return stat.S_ISLNK(info.st_mode) or bool(getattr(info, "st_file_attributes", 0) & 0x400)


def _root(path: Path) -> Path:
    path = Path(path).absolute()
    try:
        info = path.lstat()
    except OSError as exc:
        raise PreflightError("ROOT_UNAVAILABLE", "Declared root is unavailable") from exc
    if _reparse(info) or not stat.S_ISDIR(info.st_mode):
        raise PreflightError("ROOT_REPARSE", "Declared root must be a plain directory")
    return path.resolve()


def _guard(root: Path, relative: str) -> Path:
    _relative(relative)
    if _reparse(root.lstat()):
        raise PreflightError("ROOT_REPARSE", "Declared root became a reparse point")
    target = root / relative
    if not target.resolve().is_relative_to(root):
        raise PreflightError("PATH_ESCAPE", "Resolved input escapes declared root")
    cursor = root
    for part in relative.split("/"):
        cursor /= part
        try:
            info = cursor.lstat()
        except FileNotFoundError:
            continue
        if _reparse(info):
            raise PreflightError("PATH_REPARSE", "Input path contains a symlink or reparse component")
    return target


def _observe(root: Path, item: InputSpec) -> tuple[dict[str, Any], bytes | None]:
    path = _guard(root, item.path)
    if not path.exists():
        return {"exists": False, "path": str(path), "bytes": None, "sha256": None}, None
    before = path.stat()
    if not stat.S_ISREG(before.st_mode):
        raise PreflightError("INPUT_TYPE", "Input destination/source is not a regular file")
    if before.st_size != item.bytes:
        return {"exists": True, "path": str(path), "bytes": before.st_size,
                "sha256": None, "hash_scope": "NOT_READ_DIFFERENT_SIZE"}, None
    with path.open("rb") as stream:
        data = stream.read(item.bytes + 1)
    after = path.stat()
    if ((before.st_dev, before.st_ino, before.st_size, before.st_mtime_ns)
            != (after.st_dev, after.st_ino, after.st_size, after.st_mtime_ns)):
        raise PreflightError("INPUT_CHANGED", "Input changed during its bounded observation")
    _guard(root, item.path)
    return {"exists": True, "path": str(path), "bytes": len(data), "sha256": _sha(data)}, data


def _equal(observation: dict[str, Any], item: InputSpec) -> bool:
    return observation["exists"] and observation["bytes"] == item.bytes and observation["sha256"] == item.sha256


def _save_new(path: Path, value: Any) -> None:
    raw = json.dumps(value, indent=2, ensure_ascii=False, allow_nan=False).encode("utf-8") + b"\n"
    with path.open("xb") as stream:
        stream.write(raw)


def _write_new_input(path: Path, data: bytes) -> None:
    with path.open("xb") as stream:
        if stream.write(data) != len(data):
            raise OSError("Incomplete exclusive input write")


def run_preflight(plan: ApprovedPlan, source_root: Path, destination_root: Path,
                  receipt_dir: Path, *, provision_missing: bool = False) -> dict[str, Any]:
    source = _root(source_root)
    destination = _root(destination_root)
    if source != plan.original_source_root:
        raise PreflightError("SOURCE_ROOT_AUTHORITY", "Source root differs from authenticated original authority")
    receipt = Path(receipt_dir).absolute()
    allowed = [source / ".beshstat-review", destination / ".beshstat-review"]
    if not any(receipt.resolve().is_relative_to(x) for x in allowed):
        raise PreflightError("RECEIPT_SCOPE", "Receipts must stay inside a declared root's local review directory")
    if source.is_relative_to(receipt.resolve()) or destination.is_relative_to(receipt.resolve()):
        raise PreflightError("RECEIPT_SCOPE", "Receipt directory cannot contain an input root")
    owner = next(root for root in [source, destination] if receipt.is_relative_to(root))
    _guard(owner, receipt.relative_to(owner).as_posix())
    receipt.mkdir(parents=True, exist_ok=False)
    _guard(owner, receipt.relative_to(owner).as_posix())
    rows = []
    errors = []
    payloads: dict[str, bytes] = {}
    for item in plan.files:
        row = {"relative_path": item.path, "approved_bytes": item.bytes,
               "approved_sha256": item.sha256, "original_reason": item.reason}
        for role, root in [("source", source), ("destination", destination)]:
            try:
                observation, data = _observe(root, item)
                row[role] = observation
                if role == "source" and _equal(observation, item):
                    assert data is not None
                    payloads[item.path] = data
                elif not _equal(observation, item):
                    if role == "source" or observation["exists"] or not provision_missing:
                        code = "SOURCE_MISSING_OR_DIFFERENT" if role == "source" else "DESTINATION_MISSING_OR_DIFFERENT"
                        errors.append({"path": item.path, "role": role, "code": code})
            except (OSError, PreflightError) as exc:
                code = exc.code if isinstance(exc, PreflightError) else "INPUT_IO"
                row[role] = {"error": code}
                errors.append({"path": item.path, "role": role, "code": code})
        rows.append(row)
    before = {"format": "protected-test-input-observations-v1", "plan_sha256": plan.authority.sha256,
              "source_root": str(source), "destination_root": str(destination),
              "historical_destination_lineage_only": plan.original_destination_root,
              "mode": "PROVISION_EXACT_MISSING" if provision_missing else "VERIFY_ONLY",
              "observations": rows, "errors": errors,
              "qualification": "Actual observations from this attempt; no historical absence reconstructed."}
    _save_new(receipt / "before.json", before)
    result: dict[str, Any] = {"format": "protected-test-input-result-v1", "status": "PREFLIGHT_ERROR",
                              "plan_sha256": plan.authority.sha256, "files": len(plan.files),
                              "input_bytes": plan.authority.total_bytes, "copied": [], "errors": errors}
    if errors:
        _save_new(receipt / "result.json", result)
        raise PreflightError("INPUT_PREFLIGHT", "Original input preflight failed before any copy", receipt)
    assert sum(map(len, payloads.values())) == plan.authority.total_bytes
    try:
        for item, observed in zip(plan.files, rows, strict=True):
            if observed["destination"]["exists"]:
                continue
            target = _guard(destination, item.path)
            target.parent.mkdir(parents=True, exist_ok=True)
            target = _guard(destination, item.path)
            action = {"path": item.path, "status": "COPY_ATTEMPTED"}
            result["copied"].append(action)
            _write_new_input(target, payloads[item.path])
            action["status"] = "COPIED_EXCLUSIVELY"
        after = []
        for item in plan.files:
            record = {"path": item.path}
            for role, root in [("source", source), ("destination", destination)]:
                observation, _ = _observe(root, item)
                record[role] = observation
                if not _equal(observation, item):
                    raise PreflightError("POSTFLIGHT_DIFFERENT", "Input differs after preflight/copy")
            after.append(record)
        _save_new(receipt / "after.json", after)
    except (OSError, PreflightError) as exc:
        code = exc.code if isinstance(exc, PreflightError) else "COPY_OR_POSTFLIGHT_IO"
        result["errors"].append({"code": code, "message": str(exc)})
        result["qualification"] = "Any approved newly created/partial input is retained; no overwrite, rollback or deletion performed."
        _save_new(receipt / "result.json", result)
        raise PreflightError(code, "Input copy/postflight failed; preserve this attempt and created files", receipt) from exc
    result["status"] = "PASS_EXACT_ORIGINAL_INPUTS"
    result["copied_count"] = len(result["copied"])
    result["all_source_and_destination_hashes_exact"] = True
    _save_new(receipt / "result.json", result)
    return result


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--plan", type=Path, required=True)
    parser.add_argument("--source-root", type=Path, required=True)
    parser.add_argument("--receipt-dir", type=Path, required=True)
    parser.add_argument("--provision-missing", action="store_true")
    args = parser.parse_args(argv)
    try:
        plan = load_approved_plan(args.plan)
        result = run_preflight(plan, args.source_root, ROOT, args.receipt_dir,
                               provision_missing=args.provision_missing)
    except (OSError, PreflightError) as exc:
        code = exc.code if isinstance(exc, PreflightError) else "PREFLIGHT_IO"
        print(json.dumps({"status": "PREFLIGHT_ERROR", "code": code, "message": str(exc),
                          "receipt_dir": str(exc.receipt_dir) if isinstance(exc, PreflightError) and exc.receipt_dir else None}), file=sys.stderr)
        return 2
    print(json.dumps({"status": result["status"], "files": result["files"],
                      "input_bytes": result["input_bytes"], "copied_count": result["copied_count"],
                      "receipt_dir": str(args.receipt_dir)}))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
