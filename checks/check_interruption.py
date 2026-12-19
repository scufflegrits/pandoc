"""Exercise the last publication boundary in an isolated .NET build."""
import os
from pathlib import Path
import shutil
import subprocess
from tempfile import TemporaryDirectory

from check_assembly import ROOT, Case, arrange, require, snapshot, write
from check_publication import control

# Test-only changes to a temporary source copy. Keep the real converter free of fault switches.
FAULT = """
            if (output.EndsWith("interrupt.docx")) Environment.Exit(73);
            if (output.EndsWith("full.docx")) throw new IOException("Simulated disk full");
            if (output.EndsWith("race.docx")) File.WriteAllText(output, "Existing work");
"""


def main():
    with TemporaryDirectory() as tmp:
        root = Path(tmp)
        src = root/"instrumented"
        shutil.copytree(ROOT/"src/RoundTrip", src, ignore=shutil.ignore_patterns("bin", "obj"))
        entry = src/"Outline/ModularImport.cs"
        code = entry.read_text(encoding="utf8")
        boundary = "File.Move(stage, output, false);"
        require(code.count(boundary) == 1, "Check the publication boundary in the test harness")
        write(entry, code.replace(boundary, FAULT+boundary))
        subprocess.run(["dotnet", "build", src, "-p:NuGetAudit=false", "-p:UseSharedCompilation=false"],
                       check=True, timeout=90)
        project, data = control(root)
        arrange(Case("3E", "control"), project, data)
        before = snapshot(project)
        for case in ("interrupt", "full", "race"):
            folder = root/case
            folder.mkdir()
            output = folder/(case+".docx")
            result = subprocess.run(["dotnet", src/"bin/Debug/net10.0/RoundTrip.dll", "import", project,
                                     output, "-Final"], cwd=folder, stdin=subprocess.DEVNULL, timeout=60,
                                    env=dict(os.environ, TMPDIR=tmp, TEMP=tmp, TMP=tmp), capture_output=True)
            require(snapshot(project) == before, "Modified source")
            require(result.returncode == (73 if case == "interrupt" else 1), str(result.stderr))
            if case == "race":
                require(output.read_bytes() == b"Existing work", "Overwrote competing document")
            else:
                require(not output.exists(), "Published failed output")
            report = output.with_suffix(".report.md")
            if case == "interrupt":
                require(not report.exists(), "Premature success report after interruption")
            else:
                require("Blocked" in report.read_text(encoding="utf8"), "Missing failure report")
                require(not list(folder.glob(".roundtrip-*.tmp")), "Temporary files left after handled failure")
            print("PASS", case)


if __name__ == "__main__":
    main()
