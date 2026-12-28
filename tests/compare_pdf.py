"""Compare a Word PDF with the PDF of the converted form. Never uploads files or runs XFA.

Words are compared first: a missing, added or changed word always fails, and every
matching word reports how far it moved. Pixel differences are a second check.
"""
import argparse
import json
from difflib import SequenceMatcher
from pathlib import Path

import pymupdf
from PIL import Image, ImageChops


def words(pdf):
    """Words in reading order as (page, text, x, vertical centre)."""
    return [(page.number + 1, w[4], w[0], (w[1] + w[3]) / 2)
            for page in pdf for w in page.get_text("words", sort=True)]


def compare_words(reference, candidate, max_shift):
    left, right = words(reference), words(candidate)
    matcher = SequenceMatcher(None, [w[1] for w in left], [w[1] for w in right], autojunk=False)
    missing, added, moved, shifts = [], [], [], []
    for kind, a, b, c, d in matcher.get_opcodes():
        if kind != "equal":
            missing += [{"page": w[0], "text": w[1]} for w in left[a:b]]
            added += [{"page": w[0], "text": w[1]} for w in right[c:d]]
            continue
        for old, new in zip(left[a:b], right[c:d]):
            shift = max(abs(old[2] - new[2]), abs(old[3] - new[3]))
            if old[0] == new[0]:
                shifts.append(shift)
            if old[0] != new[0] or shift > max_shift:
                moved.append({"text": old[1], "page": old[0], "candidate_page": new[0],
                              "dx": round(new[2] - old[2], 1), "dy": round(new[3] - old[3], 1)})
    shifts.sort()
    return {"reference_words": len(left), "candidate_words": len(right), "missing": missing, "added": added,
            "moved": moved, "median_shift": round(shifts[len(shifts) // 2], 2) if shifts else 0,
            "largest_shift": round(shifts[-1], 2) if shifts else 0,
            "passed": not (missing or added or moved)}


def render(page, dpi):
    pixmap = page.get_pixmap(dpi=dpi, colorspace=pymupdf.csRGB, alpha=False)
    return Image.frombytes("RGB", (pixmap.width, pixmap.height), pixmap.samples)


def compare(reference, candidate, output, dpi=144, tolerance=0, limit=0.0, max_shift=2.0):
    output.mkdir(parents=True, exist_ok=True)
    pages = []
    with pymupdf.open(reference) as left, pymupdf.open(candidate) as right:
        for pdf in (left, right):
            if pdf.is_form_pdf or pdf.xref_get_key(pdf.pdf_catalog(), "AcroForm/XFA")[0] != "null":
                raise ValueError("Print or export a flattened, static PDF first.")
        text = compare_words(left, right, max_shift)
        for i in range(max(len(left), len(right))):
            result = {"page": i + 1, "passed": False}
            pages.append(result)
            if i >= min(len(left), len(right)):
                result["missing"] = "reference" if i >= len(left) else "candidate"
                continue
            a, b = left[i], right[i]
            # Producers round page sizes differently. Half a point is not a different page.
            if abs(a.rect.width - b.rect.width) > 0.5 or abs(a.rect.height - b.rect.height) > 0.5:
                result.update(reference_box=list(a.rect), candidate_box=list(b.rect))
                continue
            original, actual = render(a, dpi), render(b, dpi)
            if actual.size != original.size:
                # Compare the area both pages have. A crop beyond the edge would add black pixels.
                common = (0, 0, min(original.width, actual.width), min(original.height, actual.height))
                original, actual = original.crop(common), actual.crop(common)
            red, green, blue = ImageChops.difference(original, actual).split()
            maximum = ImageChops.lighter(red, ImageChops.lighter(green, blue))
            mask = maximum.point(lambda p: 255 if p > tolerance else 0)
            ratio = mask.histogram()[255] / (mask.width * mask.height)
            result.update(changed_fraction=ratio, passed=ratio <= limit)
            if ratio:
                filename = f"page-{i+1:03d}.png"
                overlay = Image.new("RGB", original.size, "#ea1748")
                Image.composite(overlay, original.convert("L").convert("RGB"), mask).save(output / filename)
                result["overlay"] = filename
    report = dict(passed=text["passed"] and bool(pages) and all(p["passed"] for p in pages),
                  reference=str(reference), candidate=str(candidate), dpi=dpi, channel_tolerance=tolerance,
                  max_changed_fraction=limit, max_shift_pt=max_shift, text=text, pages=pages)
    (output / "report.json").write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8")
    return report


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("reference", type=Path)
    parser.add_argument("candidate", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--dpi", type=int, default=144)
    parser.add_argument("--tolerance", type=int, default=0)
    parser.add_argument("--limit", type=float, default=0.0, help="changed pixels allowed per page, as a fraction")
    parser.add_argument("--max-shift", type=float, default=2.0, help="points a word may move")
    args = parser.parse_args()
    if not (36 <= args.dpi <= 600 and 0 <= args.tolerance <= 255 and 0 <= args.limit <= 1 and args.max_shift >= 0):
        parser.error("Use 36–600 dpi, 0–255 tolerance, a 0–1 changed fraction and a positive shift.")
    outcome = compare(**vars(args))
    text = outcome["text"]
    print(f"{text['reference_words']} words, {len(text['missing'])} missing, {len(text['added'])} added, "
          f"{len(text['moved'])} moved more than {args.max_shift:g} pt (median shift {text['median_shift']} pt)")
    print(args.output / "report.json")
    raise SystemExit(0 if outcome["passed"] else 1)
