#!/usr/bin/env python3
"""Band OCR dump for card-photo evidence: NON-SENSITIVE fields only.

Usage:
    /opt/data/.venvs/ocr/bin/python ocr_band_dump.py <image> [y0 y1]

Prints JSON blocks whose vertical center falls in [y0, y1] (whole image when
omitted), with EVERY 6+ digit run replaced by [长数字] so pickup codes,
passwords, hotline numbers and QR payloads never reach stdout.

Use when a tight crop returns no OCR blocks, or when vision and local OCR
disagree on a card ID: read the full image in bands and take the consistent
majority across independent passes (whole image + cropped/processed variants)
before recording any card ID. Never add raw digit strings to this output.
"""
import json
import re
import sys

from rapidocr_onnxruntime import RapidOCR

MASK = re.compile(r"\d{6,}")


def main() -> int:
    if len(sys.argv) < 2:
        print("usage: ocr_band_dump.py <image> [y0 y1]")
        return 2
    image = sys.argv[1]
    band = None
    if len(sys.argv) > 3:
        band = (int(sys.argv[2]), int(sys.argv[3]))
    engine = RapidOCR()
    result, _ = engine(image)
    out = []
    for box, text, conf in (result or []):
        cleaned = re.sub(r"\s+", "", text or "")
        if not cleaned:
            continue
        ys = [p[1] for p in box]
        cy = round(sum(ys) / len(ys))
        if band and not (band[0] <= cy <= band[1]):
            continue
        out.append({"cy": cy, "text": MASK.sub("[长数字]", cleaned)})
    print(json.dumps(out, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
