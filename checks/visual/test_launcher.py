"""Run the actual PowerShell launcher on generated PDF pairs."""
import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
from test_compare import pdf

script = Path(__file__).with_name("Compare-WordDocuments.ps1").resolve()
with TemporaryDirectory() as tmp:
    root = Path(tmp).resolve()
    a, b = root/"original [1].pdf", root/"review copy.pdf"
    pdf(a, [["Start"], ["Finish"]])
    pdf(b, [["Start"], ["Revised"]])
    before = (a.read_bytes(), b.read_bytes())

    def run(left, right, *extra, ok=True):
        result = subprocess.run(["pwsh", "-NoProfile", "-File", script, left, right,
                                 "-Python", sys.executable, "-NoOpen", *extra],
                                cwd=root, capture_output=True, text=True, timeout=60)
        assert (result.returncode == 0) == ok, result.stdout + result.stderr
        return result.stdout

    out = root/"split comparison"
    run(a, b, "-Output", out)
    index = (out/"index.html").read_bytes()
    assert (out/"Diff1-1.png").exists()
    assert json.loads((out/"summary.json").read_bytes())["status"] == "review"
    run(a, a, "-Output", out, ok=False)
    assert (out/"index.html").read_bytes() == index
    for _ in range(2):
        run(a, a)
    assert sum(json.loads(p.read_bytes())["status"]=="identical" for p in root.glob("*/summary.json")) == 2
    bad = root/"bad.pdf"
    bad.write_bytes(b"invalid")
    run(a, bad, "-Output", root/"failed", ok=False)
    run(a, root/"missing.pdf", ok=False)
    assert not (root/"failed").exists()
    assert (a.read_bytes(), b.read_bytes()) == before
    print("PASS PDF launcher, repeat runs, review status, fresh paths and failure handling")
