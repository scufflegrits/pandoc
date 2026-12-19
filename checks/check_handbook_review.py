"""Validate the synthetic Phase 3 Word navigation and footer record."""
import json
from pathlib import Path
import sys


def check(report, maintenance):
    data = json.loads(Path(report).read_text(encoding="utf-8-sig"))
    assert data["status"] == "Updated" and len(data["passes"]) >= 2
    last = data["passes"][-1]
    assert last["contents"] == 1 and last["pages"] >= 4
    fields = {f["code"].split()[1]: f["value"].replace("\x1e", "-").replace("‑", "-")
              for f in last["fields"] if f["code"].startswith("REF ")}
    assert fields["Rt_maintenance"] == maintenance and fields["Rt_tbl_parts"] == "Table B1-1", fields
    targets = {b["name"]: b["target"] for b in data["navigation"]}
    assert "Maintenance" in targets["Rt_maintenance"] and "Table" in targets["Rt_tbl_parts"], targets
    assert all(b["page"] > 0 for b in data["navigation"])
    assert not any("Error!" in (f["value"] or "") for f in last["fields"]+data["footers"])
    if maintenance == "3":
        assert any("PilotRevision" in f["code"] and f["value"] == "02" for f in data["footers"])
    assert Path(str(report).removesuffix(".json")+".pdf").read_bytes().startswith(b"%PDF")
    print("PASS Windows Word review", Path(report).name, last["pages"], "pages")


if __name__ == "__main__":
    check(sys.argv[1], "3")
    check(sys.argv[2], "4")
