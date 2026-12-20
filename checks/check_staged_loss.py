"""Damage a header, table or chart in a disposable test build, never in the distributed program."""
import argparse
import json
import os
from pathlib import Path
import shutil
import subprocess
from tempfile import TemporaryDirectory

from check_cover import check_cover
from check_modular_content import check_content
from check_assembly import ROOT, Case, arrange, digest, invoke, prepare, require, snapshot, write

# Inject only into a temporary source copy, after conversion and before the
# normal package verifier. No flag or environment variable in the shipping CLI.
FAULT = """
    if (modular != null)
    {
        using var damaged = WordprocessingDocument.Open(scratch, true);
        var main = damaged.MainDocumentPart!;
        if (main.HeaderParts.FirstOrDefault(h => h.Header.Descendants<W.Tag>().Any()) is {} header)
        {
            header.Header.Descendants<W.Text>().First().Text = "BAD TITLE";
            header.Header.Save();
        }
        else if (main.ChartParts.SingleOrDefault() is {} chart)
        {
            var point = chart.ChartSpace.Descendants<DocumentFormat.OpenXml.Drawing.Charts.NumericValue>().First();
            point.Text = "999";
            chart.ChartSpace.Save();
        }
        else main.Document.Body!.Elements<W.Table>().Single().Remove();
    }
"""


def test(build, base, directory, mode):
    project = directory / mode
    inventory = prepare(project, os.getenv("PANDOC") or "pandoc")
    source = project/".roundtrip/source.docx"
    shutil.copyfile(base, source)
    inventory["sourceSha256"] = digest(source.read_bytes())
    write(source.with_suffix(".sha256"), inventory["sourceSha256"])
    write(source.with_name("document.map.json"), json.dumps(inventory))
    arrange(Case("3", "unexpected-loss", mode=mode), project, inventory)
    before = snapshot(project)
    output = directory/(mode+".docx")
    result = invoke(["dotnet", build], directory, ["import", project, output, "-Final"])
    require(result.returncode == 1 and "tbl-parts" in result.stderr, result.stderr)
    require(not output.exists() and not list(directory.glob(".roundtrip-*.tmp")), "Output or stage survived")
    require(before == snapshot(project), "Project changed")
    report = output.with_suffix(".report.md").read_text(encoding="utf8")
    require("Blocked" in report and "unresolved tbl-parts" in report, "Loss missing from report")
    print("PASS staged table deletion blocked in", mode)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("review_dir", type=Path, help="Output directory from check_reconstruction.py --review-dir")
    args = parser.parse_args()
    with TemporaryDirectory() as tmp:
        directory = Path(tmp)
        src = directory/"test-build"
        shutil.copytree(ROOT/"src/RoundTrip", src, ignore=shutil.ignore_patterns("bin", "obj"))
        entry = src/"Program.cs"
        program = entry.read_text(encoding="utf8")
        call = "    if (modular != null) modular.Publish(scratch,profile);"
        require(program.count(call) == 1, "Update the test injection point")
        write(entry, program.replace(call, FAULT+call))
        subprocess.run(["dotnet", "build", src, "-p:NuGetAudit=false", "-p:UseSharedCompilation=false"],
                       check=True, timeout=90)
        check_content(["dotnet", src/"bin/Debug/net10.0/RoundTrip.dll"], damaged=True)
        check_cover(["dotnet", src/"bin/Debug/net10.0/RoundTrip.dll"], damaged=True)
        for mode in ("normalize", "restructure"):
            test(src/"bin/Debug/net10.0/RoundTrip.dll", args.review_dir/f"unchanged-{mode}.docx", directory, mode)


if __name__ == "__main__":
    main()
