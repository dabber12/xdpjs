"""Compare static PDF renders page by page. Never uploads files or runs XFA."""
import argparse
import json
from pathlib import Path

import fitz
from PIL import Image, ImageChops


def render(page, dpi):
    pixmap = page.get_pixmap(dpi=dpi, colorspace=fitz.csRGB, alpha=False)
    return Image.frombytes("RGB", (pixmap.width, pixmap.height), pixmap.samples)


def compare(reference, candidate, output, dpi=144, tolerance=0, limit=0.0):
    output.mkdir(parents=True, exist_ok=True)
    pages = []
    with fitz.open(reference) as left, fitz.open(candidate) as right:
        for pdf in (left, right):
            if pdf.is_form_pdf or pdf.xref_get_key(pdf.pdf_catalog(), "AcroForm/XFA")[0] != "null":
                raise ValueError("Print or export a flattened, static PDF first.")
        for i in range(max(len(left), len(right))):
            result = {"page": i + 1, "passed": False}
            pages.append(result)
            if i >= min(len(left), len(right)):
                result["missing"] = "reference" if i >= len(left) else "candidate"
                continue
            a, b = left[i], right[i]
            if a.rect != b.rect:
                result.update(reference_box=list(a.rect), candidate_box=list(b.rect))
                continue
            original, actual = render(a, dpi), render(b, dpi)
            delta = ImageChops.difference(original, actual)
            red, green, blue = delta.split()
            maximum = ImageChops.lighter(red, ImageChops.lighter(green, blue))
            mask = maximum.point(lambda p: 255 if p > tolerance else 0)
            ratio = mask.histogram()[255] / (mask.width * mask.height)
            result.update(changed_fraction=ratio, passed=ratio <= limit)
            if ratio:
                filename = f"page-{i+1:03d}.png"
                overlay = Image.new("RGB", original.size, "#ea1748")
                Image.composite(overlay, original.convert("L").convert("RGB"), mask).save(output / filename)
                result["overlay"] = filename
    report = dict(passed=bool(pages) and all(p["passed"] for p in pages),
                  reference=str(reference), candidate=str(candidate), dpi=dpi,
                  channel_tolerance=tolerance, max_changed_fraction=limit, pages=pages)
    (output / "report.json").write_text(json.dumps(report, indent=2), encoding="utf-8")
    return report


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("reference", type=Path)
    parser.add_argument("candidate", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--dpi", type=int, default=144)
    parser.add_argument("--tolerance", type=int, default=0)
    parser.add_argument("--limit", type=float, default=0.0)
    args = parser.parse_args()
    if not (36 <= args.dpi <= 600 and 0 <= args.tolerance <= 255 and 0 <= args.limit <= 1):
        parser.error("Use 36–600 dpi, 0–255 tolerance and a 0–1 changed fraction.")
    outcome = compare(**vars(args))
    print(args.output / "report.json")
    raise SystemExit(0 if outcome["passed"] else 1)
