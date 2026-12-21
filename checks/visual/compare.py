"""Compare two trusted local Word PDF exports. No Word session required."""
import argparse
from collections import Counter
from difflib import SequenceMatcher
import json
from pathlib import Path
import re
import sys
from tempfile import TemporaryDirectory

from PIL import Image, ImageChops, ImageOps
import pypdfium2 as pdf

DPI = 144


def line_starts(text):
    # PDFium character indices include generated line endings.
    starts = {}
    prefix = ""
    for i in range(text.count_chars()):
        c = chr(pdf.raw.FPDFText_GetUnicode(text, i))
        if c in "\r\n":
            prefix = ""
        elif len(prefix) < 12 and not (c.isspace() and not prefix):
            if not prefix:
                box = text.get_charbox(i)
            prefix += c
            if len(prefix) == 12:
                starts.setdefault(prefix, []).append((box[0], box[1]))
    return starts


def horizontal_shifts(left, right):
    shifts = []
    for prefix, points in left.items():
        targets = right.get(prefix, [])
        if len(points) == len(targets) == 1:
            x, y = points[0]
            u, v = targets[0]
            if abs(v-y) <= 1 and abs(u-x) >= 3:
                shifts.append(round(u-x, 1))
    return shifts


def render(source, folder, name):
    pages = []
    document = pdf.PdfDocument(source)
    try:
        if not len(document):
            raise ValueError("Empty PDF")
        for number, page in enumerate(document, 1):
            text = page.get_textpage()
            contents = text.get_text_bounded()
            starts = line_starts(text)
            text.close()
            bitmap = page.render(scale=DPI/72)
            image = bitmap.to_pil().convert("RGB")
            bitmap.close()
            page.close()
            image.save(folder/f"{name}{number}.png")
            pages.append({
                "starts": starts,
                "words": re.findall(r"\w+", contents.casefold()),
                "figureLines": len(re.findall(r"(?im)^[ \t]*Figure\s+\S", contents)),
                "tableLines": len(re.findall(r"(?im)^[ \t]*Table\s+\S", contents)),
            })
    finally:
        document.close()
    return pages


def pair_pages(a, b):
    # Align the entire reading order so a chapter that moves across a
    # page break can contribute to more than one pair.
    def tokens(pages):
        return [(word, i) for i, page in enumerate(pages, 1) for word in page["words"]]
    left, right = tokens(a), tokens(b)
    matches = SequenceMatcher(None, [w for w,_ in left], [w for w,_ in right], autojunk=False)
    scores = Counter()
    for x,y,length in matches.get_matching_blocks():
        for k in range(length):
            scores[left[x+k][1], right[y+k][1]] += 1
    pairs = {(i,j) for (i,j), count in scores.items()
             if count >= max(4, min(len(a[i-1]["words"]), len(b[j-1]["words"])) * .2)}
    # Always include every page, including scans and blank sheets.
    for side, pages, other in [(0,a,b), (1,b,a)]:
        for n in range(1,len(pages)+1):
            if any(pair[side] == n for pair in pairs):
                continue
            fallback = min(n, len(other))
            choices = [pair for pair in scores if pair[side] == n]
            best = max(choices, key=lambda pair: scores[pair], default=None)
            if best and scores[best] >= 3:
                pairs.add(best)
            else:
                pairs.add((n,fallback) if side == 0 else (fallback,n))
    return sorted(pairs)


def difference(folder, i, j):
    with Image.open(folder/f"Original{i}.png") as left, Image.open(folder/f"Reconstructed{j}.png") as right:
        size = tuple(map(max, left.size, right.size))
        def pad(image):
            result = Image.new("RGB", size, "white")
            result.paste(image)
            return result
        x, y = pad(left), pad(right)
        delta = ImageChops.difference(x, y)
        bounds = delta.getbbox()
        old, new = x.convert("L"), y.convert("L")
        shared = ImageChops.lighter(old, new).point(lambda v: 115 + v*140/255)
        red = ImageChops.subtract(new, old)
        blue = ImageChops.subtract(old, new)
        overlay = Image.merge("RGB", (ImageChops.subtract(shared, blue),
                                      ImageChops.subtract(shared, ImageChops.add(red, blue)),
                                      ImageChops.subtract(shared, red)))
        overlay.save(folder/f"Diff{i}-{j}.png")
        return {"identical": bounds is None and left.size == right.size,
                "bounds": bounds, "sizes": [left.size, right.size]}


def compare(first, second, folder):
    a = render(first, folder, "Original")
    b = render(second, folder, "Reconstructed")
    pairs = []
    for i, j in pair_pages(a,b):
        row = {"original": i, "rebuilt": j, **difference(folder, i, j)}
        for key in ("figureLines", "tableLines"):
            row[key] = [a[i-1][key], b[j-1][key]]
        row["horizontalShiftsPt"] = horizontal_shifts(a[i-1]["starts"], b[j-1]["starts"])
        pairs.append(row)
    identical = len(a) == len(b) and all(p["identical"] and p["original"] == p["rebuilt"] for p in pairs)
    summary = {"dpi": DPI, "pageCounts": [len(a),len(b)], "pairs": pairs,
               "status": "identical" if identical else "review"}
    (folder/"summary.json").write_text(json.dumps(summary, indent=2), encoding="utf8")
    template = Path(__file__).with_name("viewer.html").read_text(encoding="utf8")
    (folder/"index.html").write_text(template.replace("REPORT_DATA", json.dumps(summary)), encoding="utf8")
    return int(not identical)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    for key in ("original", "rebuilt", "output"):
        parser.add_argument(key, type=Path)
    args = parser.parse_args()
    try:
        if args.output.exists() or args.output.is_symlink():
            raise FileExistsError("Choose a fresh output folder")
        with TemporaryDirectory(dir=args.output.parent) as temp:
            stage = Path(temp)/"review"
            stage.mkdir()
            code = compare(args.original, args.rebuilt, stage)
            stage.rename(args.output)
        print("Review differences" if code else "Identical images")
        return code
    except Exception as error:
        print("Comparison failed:", error, file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
