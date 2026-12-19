"""Compare the converter's first diagnostic with each fixture's expected line."""
import re
import subprocess
import sys
from pathlib import Path

root = Path(__file__).resolve().parents[1]
errors = root / "fixtures/errors"
converter = root / "src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"
cli = sys.argv[2:] or ["dotnet", converter]
expected = dict(re.findall(r"\x60([0-9].*?md)\x60 \| (\d+)", (errors / "README.md").read_text()))
if not expected or set(expected) != {p.name for p in errors.glob("[0-9]*.md")}:
    sys.exit("Expected lines and fixture files disagree")

failed = False
for name, line in expected.items():
    result = subprocess.run(
        [*cli, "check", sys.argv[1], errors / name],
        capture_output=True, text=True,
    )
    ok = result.returncode == 1 and result.stderr.startswith(f"Line {line}:")
    failed |= not ok
    print("PASS" if ok else "FAIL", name, result.stderr.strip())
sys.exit(int(failed))
