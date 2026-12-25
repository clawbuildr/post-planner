#!/usr/bin/env python3
"""Pack the skill as NAME.zip and NAME.skill (the same archive with two names).

Fixed dates and file modes keep the archive identical from one run to the next.
"""
from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
NAME = re.search(r"^name: (.+)$", (ROOT / "SKILL.md").read_text(encoding="utf-8"), re.M).group(1)


def pack() -> bytes:
    """The skill as a zip, inside a folder with its own name."""
    files = [ROOT / "SKILL.md", *(ROOT / "references").rglob("*"), *(ROOT / "scripts").rglob("*")]
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as z:
        for f in sorted(files):
            if f.is_file() and "__pycache__" not in f.parts and f.name != ".DS_Store":
                info = zipfile.ZipInfo(f"{NAME}/{f.relative_to(ROOT).as_posix()}", (2026, 1, 1, 0, 0, 0))
                info.external_attr = 0o644 << 16
                info.create_system = 3
                info.compress_type = zipfile.ZIP_DEFLATED
                z.writestr(info, f.read_bytes())
    return buffer.getvalue()


if __name__ == "__main__":
    for ending in ("zip", "skill"):
        (ROOT / f"{NAME}.{ending}").write_bytes(pack())
    print(f"Packed {NAME}.zip and {NAME}.skill")
