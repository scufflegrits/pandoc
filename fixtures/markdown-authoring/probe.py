"""Print observed CLI outcomes. A passing check alone does not verify Word output."""
import os
from pathlib import Path
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory

here = Path(__file__).resolve().parent
repo = here.parents[1]
cli = ["dotnet", str(repo/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll")]
sample = here/"software-installation-procedure-r1.0.3.md"

def probe(name, *args):
    run = subprocess.run([*cli, *args], cwd=repo, capture_output=True, text=True)
    output = (run.stderr or run.stdout).strip().splitlines()
    reason = next((line for line in output if "Unsupported" in line), output[0] if output else "")
    print(f"{name}: {run.returncode} {reason}")
    return run.returncode

if not Path(cli[1]).is_file() or not shutil.which(os.getenv("PANDOC", "pandoc")):
    sys.exit("Build the Debug CLI and provide Pandoc on PATH or set PANDOC.")
with TemporaryDirectory(prefix="authoring-") as temp:
    root = Path(temp)
    edit = root/"edit"
    probe("No snapshot", "import", here, root/"new.docx")
    subprocess.run([sys.executable, "checks/make_thin.py", root/"pump.docx"], cwd=repo, check=True)
    if probe("Synthetic control", "export", root/"pump.docx", edit):
        sys.exit("Could not create the control export.")
    shutil.copytree(here/"images", edit/"images")
    shutil.copy(here/"revision-history.md", edit)
    shutil.copy(sample, edit/"body.md")
    probe("Full sample in control", "check", edit, edit/"body.md")
    for file in sorted((here/"invalid").glob("*.md")):
        probe(file.name, "check", edit, file)
    pieces = {
        "manual": "<!-- page-break -->",
        "legacy": "<!-- section:start orientation=landscape -->\n\nWide\n\n<!-- section:end -->",
        "short": "<!-- landscape:start -->\n\nWide\n\n<!-- landscape:end -->",
        "comment": "<!-- Training team comment -->",
        "underline": "<u>Next</u>",
        "highlight": "<mark>Review</mark>",
        "color": '<span style="color:#FF0000">Review</span>',
        "superscript": "m<sup>2</sup>",
        "subscript": "CO<sub>2</sub>",
        "basic": "**Bold** *italic* ~~retired~~ `command`",
        "notice": "⚠️ **Warning:** Save a copy.",
        "lists": "Have these ready.\n\n- Worksheet\n- Cable\n\nUse the first that applies.\n\n1. Worksheet profile\n2. Sensor profile",
        "footnote": "Allow 20 minutes.[^time]\n\n[^time]: Excludes repairs.",
    }
    for name, piece in pieces.items():
        file = edit/(name+".md")
        file.write_text("# Preparation\n\n"+piece+"\n\nContinue.\n", encoding="utf-8")
        probe(name, "check", edit, file)
    if probe("Control rebuild", "import", edit, root/"rebuilt.docx") == 0:
        probe("Control re-export", "export", root/"rebuilt.docx", root/"again")
    # An isolated control exercises the features that current check accepts.
    small = ("# Preparation\n\n" + "\n\n".join(pieces[k] for k in
             ("color", "notice", "basic", "lists", "footnote", "manual")) + "\n\nEnd\n")
    (edit/"body.md").write_text(small, encoding="utf-8")
    if probe("Subset rebuild", "import", edit, root/"subset.docx") == 0:
        if probe("Subset re-export", "export", root/"subset.docx", root/"subset") == 0:
            print((root/"subset/body.md").read_text(encoding="utf-8"))
