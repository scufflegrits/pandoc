"""Exercise finding ownership across all four lint outputs."""
import argparse
from collections import Counter
import json
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from lxml import etree as ET, html as HTML
from check_appendix_captions import fixture
from check_assembly import ROOT, invoke
from check_reconstruction import DOC, W, save


def check(cli, root, mode, expected):
    folder = root/mode
    folder.mkdir()
    src = fixture(folder, "wrong" if mode == "wrong" else "normal")
    os.environ["ROUNDTRIP_STYLES"] = ""
    if mode == "comments":
        result = invoke(cli, folder, ["lint", src, "--annotate", "prior.docx"])
        assert result.returncode == 0, result.stderr
        src = folder/"prior.docx"
    if mode == "profile":
        profile = folder/"styles.json"
        profile.write_text('{"SupplementTitle":"MissingStyle"}')
        os.environ["ROUNDTRIP_STYLES"] = str(profile)
    if mode == "bookmark":
        with ZipFile(src) as z:
            parts = {k: z.read(k) for k in z.namelist()}
        tree = ET.fromstring(parts[DOC])
        tree[0][8].addnext(ET.Element(W+"bookmarkEnd", {W+"id": "999"}))
        parts[DOC] = ET.tostring(tree)
        src = folder/"orphan.docx"
        save(parts, src)
    before = src.read_bytes()
    result = invoke(cli, folder, ["lint", src, "--report", "review.json",
                                  "--report", "review.html", "--annotate", "review.docx"])
    assert result.returncode == int(mode not in ("normal", "comments")), result.stderr
    assert before == src.read_bytes()
    report = json.loads((folder/"review.json").read_bytes())
    findings = report["findings"]
    counts = Counter((f["severity"], f["code"], f["title"]) for f in findings)
    ordered = sorted(counts, key=lambda k: (["Error","Warning","Info"].index(k[0]), -counts[k], k[1]))
    assert report["countsByCode"] == [
        dict(severity=s, code=c, title=t, count=counts[s,c,t]) for s,c,t in ordered]
    assert sum(counts.values()) == report["errors"] + report["warnings"] + report["info"]
    for severity, code, title in ordered:
        assert f"{severity} | {code} | {counts[severity,code,title]} | {title}" in result.stdout
    html = (folder/"review.html").read_text(encoding="utf8")
    with ZipFile(folder/"review.docx") as z:
        comments = "".join(ET.fromstring(z.read("word/comments.xml")).itertext())
    catalog = {tuple(row[:2]): row[2:] for row in
               (line.split("\t") for line in (ROOT/"src/RoundTrip/Lint/rules.tsv").read_text(encoding="utf8").splitlines())}
    page = HTML.fromstring(html)
    assert [[cell.text_content() for cell in row] for row in page.xpath("//main/table/tbody/tr")] == [
        [s,c,str(counts[s,c,t]),t] for s,c,t in ordered]
    articles = page.xpath("//article")
    for row, article in zip(findings, articles, strict=True):
        title, category, owner, why, fix, impact = catalog[row["code"], row["severity"]]
        assert row.get("title") == title, row
        assert (row["category"], row["owner"]) == (category, owner)
        assert title in result.stdout and title in article.text_content()
        if row["severity"] != "Info":
            assert title in comments
        summary = article.xpath("./details/summary")
        assert len(summary) == 1 and row["code"] in summary[0].text_content()
        assert all(s in article.xpath("./details")[0].text_content() for s in (why, fix, impact))
    for code, category, owner, action in expected:
        rows = [f for f in findings if f["code"] == code]
        assert rows, findings
        for row in rows:
            assert (row["category"], row["owner"]) == (category, owner), row
            assert row["section"] and row["location"] and row["issue"] and action in row["fix"], row
            for text in (result.stdout, html, comments):
                assert all(value in text for value in (code, category, owner, action)), text
    print("PASS", mode)


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--exe", type=Path)
    args = parser.parse_args()
    cli = [args.exe.resolve()] if args.exe else ["dotnet", ROOT/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"]
    with TemporaryDirectory() as temp:
        root = Path(temp).resolve()
        check(cli, root, "comments", [("DOCX202", "Author decision", "Author", "archive")])
        check(cli, root, "normal", [("DOCX024", "Safe automatic correction", "RoundTrip", "Refresh")])
        check(cli, root, "wrong", [("DOCX012", "Author decision", "Author", "missing appendix title"),
                                   ("DOCX024", "Author decision", "Author", "numbered heading")])
        check(cli, root, "profile", [("DOCX002", "Template configuration", "Template maintainer", "styles.json")])
        check(cli, root, "bookmark", [("DOCX005", "Converter limitation", "Developer", "original")])
