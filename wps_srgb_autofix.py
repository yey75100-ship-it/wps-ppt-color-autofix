#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
wps_srgb_autofix.py — WPS 12.0 PPTX Color Byte-Order Auto-Fixer

Background:
When generating PPTX files programmatically via WPS Presentation COM
(`KWPP.Application`), `Fill.ForeColor.RGB` uses BGR during live rendering,
but writing `srgbClr` to XML on disk can exhibit inconsistent byte order
(RGB vs BGR) across sessions.

This tool inspects `ppt/slides/*.xml` and `ppt/notesSlides/*.xml`, compares
extracted `srgbClr` values against your expected design color tokens, detects
whether byte reversal occurred, and deterministically fixes the PPTX in place
(or writes to a target output path).
"""

import argparse
import re
import shutil
import zipfile
from pathlib import Path

DEFAULT_TOKENS = {
    "0F2544", "1E3A5F", "3BA7E0", "8FD0F2",
    "D4AF37", "F0D98C", "9FB3C8", "D7E3F0",
    "5E7FA0", "C9A227", "2A4A6E",
}


def reverse_hex_bytes(hex6: str) -> str:
    return hex6[4:6] + hex6[2:4] + hex6[0:2]


def autofix_pptx(src: Path, dst: Path | None, tokens: set[str], force: bool = False) -> bool:
    if not src.exists():
        raise FileNotFoundError(f"Input PPTX not found: {src}")

    target_pattern = re.compile(r"ppt/(slides|notesSlides)/.*\.xml$")
    color_pattern = re.compile(r'srgbClr val="([0-9A-Fa-f]{6})"')

    with zipfile.ZipFile(src, "r") as zin:
        xml_names = [n for n in zin.namelist() if target_pattern.match(n)]
        found_colors: set[str] = set()
        for name in xml_names:
            text = zin.read(name).decode("utf-8", errors="ignore")
            found_colors.update(c.upper() for c in color_pattern.findall(text))

        forward_hits = sum(1 for c in found_colors if c in tokens)
        reversed_hits = sum(1 for c in found_colors if reverse_hex_bytes(c) in tokens)
        need_reverse = force or (reversed_hits > forward_hits)

        print(
            f"[Scan] unique srgbClr={len(found_colors)} | "
            f"forward_hits={forward_hits} | reversed_hits={reversed_hits} | "
            f"need_reverse={need_reverse}"
        )

        if not need_reverse and (dst is None or dst.resolve() == src.resolve()):
            print("[OK] Color byte order already matches design tokens. No modification needed.")
            return False

        tmp_path = (dst or src).with_suffix(".tmp.pptx")
        with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename in xml_names and need_reverse:
                    xml_text = data.decode("utf-8")
                    xml_text = color_pattern.sub(
                        lambda m: f'srgbClr val="{reverse_hex_bytes(m.group(1))}"',
                        xml_text,
                    )
                    data = xml_text.encode("utf-8")
                zout.writestr(item, data)

    final_dst = dst or src
    shutil.move(str(tmp_path), str(final_dst))
    print(f"[Fixed] Wrote {final_dst} ({final_dst.stat().st_size} bytes)")
    return need_reverse


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Detect and fix WPS 12.0 COM PPTX srgbClr RGB/BGR byte-order drift."
    )
    parser.add_argument("input", type=Path, help="Path to source .pptx file")
    parser.add_argument("-o", "--output", type=Path, default=None, help="Optional output .pptx path (defaults to in-place)")
    parser.add_argument(
        "--tokens",
        type=str,
        default="",
        help="Comma-separated 6-digit hex design color tokens (e.g. 0F2544,3BA7E0,D4AF37)",
    )
    parser.add_argument("--force", action="store_true", help="Force byte reversal regardless of token detection")
    args = parser.parse_args()

    tokens = (
        {t.strip().lstrip("#").upper() for t in args.tokens.split(",") if len(t.strip().lstrip("#")) == 6}
        if args.tokens.strip()
        else DEFAULT_TOKENS
    )
    autofix_pptx(args.input, args.output, tokens, force=args.force)


if __name__ == "__main__":
    main()
