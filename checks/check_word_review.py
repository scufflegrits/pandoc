"""Compare saved Word COM reports with the public pump sample answer key."""
import json
import re
import sys
from pathlib import Path

key = (Path(__file__).resolve().parents[1] / "fixtures/expected.md").read_text(encoding="utf-8")
expected = re.findall(r"^\| ((?:Table|Figure) [A-Z]?\d+-\d+) \|", key, re.M)
references = key.split("## Cross-references")[1].split("## Other checks")[0]
expected_refs = re.findall(r"(?:Table|Figure) [A-Z]?\d+-\d+|(?<=Section )[A-Z]?\d+(?:\.\d+)?", references)
if not sys.argv[1:] or len(expected)!=15 or len(expected_refs)!=10:
    sys.exit("Supply one or more full pump sample DOCX JSON reports with the matching answer key.")

def compare(path):
    report = json.loads(path.read_text(encoding="utf-8-sig"))
    if report["status"] != "Updated":
        print(path.name, report.get("failure","Incomplete run"))
        return False
    captions, refs = [], []
    heading = ""
    for field in report["passes"][-1]["fields"]:
        code = field["code"].split()
        value = (field["value"] or "").strip().replace("\x1e","-").replace("‑","-")
        if not code:
            continue
        if code[0] == "STYLEREF":
            heading = value
        elif code[0] == "SEQ" and r"\h" not in code:
            captions.append(f"{code[1]} {heading}-{value}")
        elif code[0] == "REF":
            refs.append(value)
    ok = sorted(captions)==sorted(expected) and refs==expected_refs
    print(path.name, "PASS" if ok else "FAIL", len(captions), "captions,", len(refs), "references")
    if not ok:
        print("Caption numbers", captions)
        print("References", refs)
    return ok

sys.exit(0 if all([compare(Path(arg)) for arg in sys.argv[1:]]) else 1)
