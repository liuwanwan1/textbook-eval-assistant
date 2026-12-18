#!/usr/bin/env python3
"""Build a Windows-friendly zip with ASCII entry names and correct encodings.

Usage (from the repository root):
    python scripts/build_windows_package.py

Only Python's standard library is required.
"""

from __future__ import annotations

import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
VERSION = "2.2"
ZIP_NAME = f"textbook-eval-assistant-v{VERSION}-windows.zip"
TOP = "eval_auto_v2"

# destination name -> source path
FILES = {
    "eval_auto_v2.ps1": ROOT / "eval_auto_v2.ps1",
    "student_eval.cmd": ROOT / "student_eval.cmd",
    "teacher_eval.cmd": ROOT / "teacher_eval.cmd",
    "diagnose_page.cmd": ROOT / "diagnose_page.cmd",
    "teacher_scores.example.csv": ROOT / "teacher_scores.example.csv",
    "docs/evaluation-flow.md": ROOT / "docs/evaluation-flow.md",
    "docs/TROUBLESHOOTING.md": ROOT / "docs/TROUBLESHOOTING.md",
    "legacy/eval_auto.ps1": ROOT / "legacy/eval_auto.ps1",
    "legacy/start_v1.cmd": ROOT / "legacy/start_v1.cmd",
    "legacy/README_v1.txt": ROOT / "legacy/README_v1.txt",
    "scripts/build_windows_package.py": ROOT / "scripts/build_windows_package.py",
    "CHANGELOG.md": ROOT / "CHANGELOG.md",
    "SECURITY.md": ROOT / "SECURITY.md",
    "CONTRIBUTING.md": ROOT / "CONTRIBUTING.md",
    "LICENSE": ROOT / "LICENSE",
}


def to_crlf(text: str) -> str:
    return text.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "\r\n")


def main() -> int:
    dist = ROOT / "dist"
    dist.mkdir(exist_ok=True)
    out = dist / ZIP_NAME

    for src in FILES.values():
        if not src.is_file():
            print(f"missing source file: {src}", file=sys.stderr)
            return 1

    # README.md is stored as a plain-text Windows readme with BOM + CRLF.
    readme = (ROOT / "README.md").read_text(encoding="utf-8-sig")
    readme_bytes = b"\xef\xbb\xbf" + to_crlf(readme).encode("utf-8")

    with zipfile.ZipFile(out, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=9) as zf:
        for name, src in FILES.items():
            data = src.read_bytes()
            # PowerShell and CSV keep UTF-8 BOM; cmd files stay ASCII; Markdown is BOM + CRLF for Windows.
            if name.endswith((".ps1", ".csv")):
                if not data.startswith(b"\xef\xbb\xbf"):
                    data = b"\xef\xbb\xbf" + data
                data = data.decode("utf-8-sig").encode("utf-8-sig")  # validate UTF-8
            elif name.endswith(".cmd"):
                data = to_crlf(data.decode("ascii")).encode("ascii")
            elif name.endswith((".md", ".txt")):
                text = data.decode("utf-8-sig")
                data = b"\xef\xbb\xbf" + to_crlf(text).encode("utf-8")
            elif name.endswith(".py"):
                text = data.decode("utf-8-sig")
                data = to_crlf(text).encode("utf-8")
            info = zipfile.ZipInfo(f"{TOP}/{name}", date_time=(2026, 12, 18, 0, 0, 0))
            info.external_attr = 0o100644 << 16
            info.compress_type = zipfile.ZIP_DEFLATED
            zf.writestr(info, data)

        info = zipfile.ZipInfo(f"{TOP}/README.txt", date_time=(2026, 12, 18, 0, 0, 0))
        info.external_attr = 0o100644 << 16
        info.compress_type = zipfile.ZIP_DEFLATED
        zf.writestr(info, readme_bytes)

    with zipfile.ZipFile(out) as zf:
        bad = zf.testzip()
        if bad is not None:
            print(f"zip verification failed: {bad}", file=sys.stderr)
            return 1
        names = zf.namelist()
    if any(not n.isascii() for n in names):
        print("zip entry names must be ASCII", file=sys.stderr)
        return 1
    print(f"built {out} ({out.stat().st_size} bytes)")
    for name in names:
        print(" ", name)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
