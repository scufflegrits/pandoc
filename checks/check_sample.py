"""Check fixtures/sample.md against fixtures/expected.md.

Counts headings, captions, and references independently, using Pandoc only to
parse the Markdown. It does not test the converter or Word.

Run from anywhere:  python3 checks/check_sample.py
Set PANDOC to the Pandoc executable if it is not found automatically.
"""
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FIXTURES = ROOT / "fixtures"
FORMAT = "markdown-table_captions-implicit_figures-auto_identifiers+mark"
CAPTION = re.compile(r"(Table|Figure): (.*?)(?: \{#([\w-]+)\})?$")
NEW_TABLE = "Table: New\n\n| a | b |\n| - | - |\n| 1 | 2 |\n\n"


def find_pandoc():
    local = sorted(ROOT.glob("private/tools/pandoc-*/**/bin/pandoc"))
    found = os.environ.get("PANDOC") or (str(local[-1]) if local else shutil.which("pandoc"))
    if not found:
        sys.exit("Pandoc not found. Set the PANDOC environment variable.")
    return found


PANDOC = find_pandoc()


def parse(markdown):
    done = subprocess.run([PANDOC, "-f", FORMAT, "-t", "json"], input=markdown,
                          text=True, encoding="utf-8", capture_output=True, check=True)
    return json.loads(done.stdout)["blocks"]


def text(node):
    if isinstance(node, list):
        return "".join(map(text, node))
    if isinstance(node, dict):
        if node["t"] == "Str":
            return node["c"]
        if node["t"] in ("Space", "SoftBreak", "LineBreak"):
            return " "
        return text(node.get("c", ""))
    return ""


def links(node):
    if isinstance(node, list):
        for item in node:
            yield from links(item)
    elif isinstance(node, dict):
        if node.get("t") == "Link":
            yield node
        else:
            yield from links(node.get("c", []))


def slug(heading):
    return re.sub(r"[^\w\- ]", "", heading.lower()).replace(" ", "-")


def without_contents(blocks):
    skipping = False
    for block in blocks:
        raw = block["c"][1] if block["t"] == "RawBlock" else ""
        if "toc:start" in raw:
            skipping = True
        if not skipping:
            yield block
        if "toc:end" in raw:
            skipping = False


def number(markdown):
    """Return headings, captions by type, and resolved references."""
    blocks = list(without_contents(parse(markdown)))
    headings, captions, ids, references = [], {"Table": [], "Figure": []}, {}, []
    chapter = section = sub = 0
    appendix, prefix, current, counts = None, "", "", {}

    def add_id(name, value):
        if name in ids:
            raise ValueError(f"Duplicate ID: {name}")
        ids[name] = value

    for i, block in enumerate(blocks):
        if block["t"] == "Header":
            level, (_, _, attributes), inlines = block["c"]
            attributes = dict(attributes)
            current = text(inlines)
            marker = "".join(f" {{{k}={v}}}" for k, v in attributes.items())
            if "appendix-title" in attributes:
                appendix, section = attributes["appendix-title"], 0
                shown = f"Appendix {appendix} title"
            elif level == 1:
                sub, counts = 0, {}
                if attributes.get("appendix") != appendix:
                    raise ValueError(f"Wrong or missing appendix marker: {current}")
                if appendix:
                    section += 1
                    prefix = f"{appendix}{section}"
                else:
                    chapter += 1
                    prefix = str(chapter)
                shown = prefix + "."
            elif level == 2:
                sub += 1
                shown = f"{prefix}.{sub}"
            else:
                raise ValueError("This check supports heading levels 1 and 2 only")
            headings.append((current, shown))
            add_id(slug(current + marker), "Section " + shown.rstrip("."))
        elif block["t"] == "Para":
            caption = CAPTION.match(text(block["c"]))
            neighbor = None
            if caption:
                at = i + 1 if caption[1] == "Table" else i - 1
                neighbor = blocks[at] if 0 <= at < len(blocks) else None
            fits = neighbor and (neighbor["t"] == "Table" if caption[1] == "Table" else
                                 neighbor["t"] == "Para" and neighbor["c"][0]["t"] == "Image")
            if fits:
                kind = caption[1]
                counts[kind] = counts.get(kind, 0) + 1
                shown = f"{kind} {prefix}-{counts[kind]}"
                captions[kind].append((shown, caption[2]))
                if caption[3]:
                    add_id(caption[3], shown)
        if block["t"] not in ("Header", "RawBlock"):
            for link in links(block.get("c", [])):
                target = link["c"][2][0]
                if target.startswith("#"):
                    references.append((current, text(link["c"][1]), target[1:]))

    tables = sum(b["t"] == "Table" for b in blocks)
    uncaptioned = sum(b["t"] == "RawBlock" and "no caption" in b["c"][1] for b in blocks)
    if tables != len(captions["Table"]) + uncaptioned:
        raise ValueError("A table has no caption and no marker, or a caption has no table")
    resolved = []
    for where, kind, target in references:
        if not ids[target].startswith(kind):
            raise ValueError(f"Reference type does not match its target: {target}")
        resolved.append((where, ids[target]))
    return headings, captions, resolved


def expected_rows(document, title):
    part = document.split(f"## {title}\n")[1].split("\n## ")[0]
    rows = [line for line in part.splitlines() if line.startswith("|")][2:]
    return [tuple(cell.strip() for cell in row.strip("|").split("|")) for row in rows]


def cut(source, start, end):
    i = source.index(start)
    j = source.index(end, i)
    return source[:i], source[i:j], source[j:]


def main():
    source = (FIXTURES / "sample.md").read_text(encoding="utf-8")
    answers = (FIXTURES / "expected.md").read_text(encoding="utf-8")
    failed = 0

    def check(name, actual, wanted):
        nonlocal failed
        good = actual == wanted
        failed += not good
        print(("PASS  " if good else "FAIL  ") + name)
        if not good:
            print(f"      expected: {wanted}\n      actual:   {actual}")

    headings, captions, references = number(source)
    check("Heading numbers", headings, expected_rows(answers, "Headings"))
    check("List of tables", captions["Table"], expected_rows(answers, "List of Tables"))
    check("List of figures", captions["Figure"], expected_rows(answers, "List of Figures"))
    wanted = [(where, item) for where, items in expected_rows(answers, "Cross-references")
              for item in items.split(", then ")]
    check("Cross-references", sorted(references), sorted(wanted))

    contents = re.findall(r"^( *)- \[(.*?)\]\(#(.*?)\)", source.split("<!-- toc:end -->")[0], re.M)
    found = re.findall(r"^(#+) (.*)$", source, re.M)
    check("Contents list matches headings",
          [(len(indent) // 2 + 1, name, link) for indent, name, link in contents],
          [(len(marks), re.sub(r" \{.*", "", name), slug(name)) for marks, name in found])

    # The five edits described in expected.md.
    before, parts, after = cut(source, "Table: Parts list", "Table: Tool list")
    tools, after = after[:after.index("## Layout")], after[after.index("## Layout"):]
    _, edited, refs = number(before + tools + parts + after)
    check("Edit 1: move Tool list up", (edited["Table"][:2], refs.count(("Parts and Tools", "Table 2-2")),
                                         refs.count(("Measured Results", "Table 2-2"))),
          ([("Table 2-1", "Tool list"), ("Table 2-2", "Parts list")], 1, 1))

    before, _, after = cut(source, "The results are in", "## Raw Readings")
    _, edited, _ = number(before + after)
    check("Edit 2: delete first appendix table", [t for t in edited["Table"] if t[0].startswith("Table A")],
          [("Table A1-1", "Raw readings"), ("Table A2-1", "Calibration dates")])

    heading = "# Calibration Records {appendix=A}\n\n"
    _, edited, _ = number(source.replace(heading, heading + NEW_TABLE))
    check("Edit 3: insert before first caption", [t for t in edited["Table"] if t[0].startswith("Table A2")],
          [("Table A2-1", "New"), ("Table A2-2", "Calibration dates")])

    heading = "# Site Information {appendix-title=B}"
    added, edited, _ = number(source.replace(heading, "# Spare Parts {appendix=A}\n\n" + NEW_TABLE + heading))
    check("Edit 4: add appendix section", (dict(added)["Spare Parts"], edited["Table"][-2:]),
          ("A3.", [("Table A3-1", "New"), ("Table B2-1", "Contact roles")]))

    before, equipment, after = cut(source, "# Equipment\n", "# Procedures\n")
    _, procedures, after = cut(after, "# Procedures\n", "# Supplementary Information\n")
    _, edited, refs = number(before + procedures + equipment + after)
    check("Edit 5: swap two chapters", ([t[0] for t in edited["Table"][:6]], ("Schedule", "Section 2.2") in refs,
                                         ("Referenced Documents", "Section 3.2") in refs),
          ([f"Table {c}-{n}" for c in (2, 3) for n in (1, 2, 3)], True, True))

    for folder in ("errors", "warnings"):
        readme = (FIXTURES / folder / "README.md").read_text(encoding="utf-8")
        listed = sorted(re.findall(r"^\| `([^`]+\.md)`", readme, re.M))
        actual = sorted(p.name for p in (FIXTURES / folder).glob("*.md") if p.name != "README.md")
        check(f"Every file in {folder}/ is listed", actual, listed)

    print(f"\n{failed} check(s) failed" if failed else "\nAll checks passed")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
