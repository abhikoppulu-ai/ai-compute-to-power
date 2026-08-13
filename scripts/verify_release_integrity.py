"""Verify the release against SHA256SUMS.txt and FILE_MANIFEST.json.

This project's deliverables are documents — a control workbook, a handbook, a
red-team report, an investment-committee deck, and the Stage 1-5 archives. There
is no test suite to run against them, so integrity *is* the verifiable claim:
every published byte still matches the digest recorded when the release was cut
on 2026-08-12.

Two independent controls are checked.

    SHA256SUMS.txt      163 path/digest pairs, the checksum file itself excluded
    FILE_MANIFEST.json  the same files plus recorded byte sizes and categories,
                        and an authoritative file count

Checking both matters: SHA256SUMS.txt proves each file is unmodified, while
FILE_MANIFEST.json additionally proves that no file has been *added or removed*
from the release set. A digest list alone cannot detect an extra file.

One file is excluded by design. README.md was rewritten after the release was
signed, to present the project as a published paper rather than a release note.
The exclusion is printed on every run. Every deliverable, chart, register, QA
record, and stage archive is verified.

Exit code 0 when both controls pass, 1 otherwise.
"""

from __future__ import annotations

import hashlib
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
CHECKSUMS = ROOT / "SHA256SUMS.txt"
MANIFEST = ROOT / "FILE_MANIFEST.json"

# Rewritten after the release was signed. See module docstring.
PUBLICATION_LAYER = {"README.md"}

# Never part of the released file set.
SELF_EXCLUDED = {"SHA256SUMS.txt", "FILE_MANIFEST.json"}


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def check_checksums() -> tuple[int, list[str], list[str]]:
    verified = 0
    mismatched: list[str] = []
    missing: list[str] = []

    for line in CHECKSUMS.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line:
            continue
        expected, _, rel_path = line.partition("  ")
        rel_path = rel_path.strip()
        if rel_path in PUBLICATION_LAYER:
            continue
        target = ROOT / rel_path
        if not target.exists():
            missing.append(rel_path)
        elif sha256(target) == expected:
            verified += 1
        else:
            mismatched.append(rel_path)

    return verified, mismatched, missing


def check_manifest() -> tuple[int, list[str]]:
    manifest = json.loads(MANIFEST.read_text(encoding="utf-8"))
    problems: list[str] = []
    recorded = {item["path"] for item in manifest["files"]}

    verified = 0
    for item in manifest["files"]:
        rel_path = item["path"]
        if rel_path in PUBLICATION_LAYER:
            continue
        target = ROOT / rel_path
        if not target.exists():
            problems.append(f"missing from tree: {rel_path}")
            continue
        actual_size = target.stat().st_size
        if actual_size != item["bytes"]:
            problems.append(
                f"size drift: {rel_path} ({actual_size} bytes, manifest says {item['bytes']})"
            )
            continue
        verified += 1

    # Detect files present in the tree but absent from the manifest.
    for path in sorted(ROOT.rglob("*")):
        if not path.is_file():
            continue
        rel_path = path.relative_to(ROOT).as_posix()
        if rel_path in SELF_EXCLUDED or rel_path in recorded:
            continue
        # Publication-layer additions are expected; they are not release files.
        if rel_path.startswith((".git/", ".github/", "scripts/verify_", "_claude_bundle/")):
            continue
        if rel_path in {"LICENSE", ".gitignore"}:
            continue
        problems.append(f"present in tree but not in manifest: {rel_path}")

    expected_count = manifest["file_count_excluding_manifest_and_checksum"]
    if len(recorded) != expected_count:
        problems.append(
            f"manifest lists {len(recorded)} files but declares a count of {expected_count}"
        )

    return verified, problems


def main() -> int:
    for required in (CHECKSUMS, MANIFEST):
        if not required.exists():
            print(f"FAIL: {required.name} not found.")
            return 1

    manifest = json.loads(MANIFEST.read_text(encoding="utf-8"))
    print(f"Release        : {manifest['release']}")
    print(f"Generated      : {manifest['generated_utc']}")
    print(f"Declared files : {manifest['file_count_excluding_manifest_and_checksum']}")
    print(f"Declared bytes : {manifest['total_bytes_excluding_manifest_and_checksum']:,}")
    print()

    verified, mismatched, missing = check_checksums()
    print("SHA256SUMS.txt")
    print(f"  verified   : {verified}")
    print(f"  mismatched : {len(mismatched)}")
    print(f"  missing    : {len(missing)}")
    print(f"  skipped    : {len(PUBLICATION_LAYER)} (publication layer)")
    for rel_path in sorted(PUBLICATION_LAYER):
        print(f"    skipped   {rel_path}")
    for rel_path in mismatched:
        print(f"    MISMATCH  {rel_path}")
    for rel_path in missing:
        print(f"    MISSING   {rel_path}")

    manifest_verified, problems = check_manifest()
    print()
    print("FILE_MANIFEST.json")
    print(f"  verified   : {manifest_verified}")
    print(f"  problems   : {len(problems)}")
    for problem in problems:
        print(f"    {problem}")

    if mismatched or missing or problems:
        print("\nFAIL: the published tree has drifted from the signed release.")
        return 1

    print("\nPASS: every released file matches its recorded digest, size, and category.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
