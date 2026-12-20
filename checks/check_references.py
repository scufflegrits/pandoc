"""Additional modular target checks without Word or a snapshot."""
import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory


def main(cli):
    with TemporaryDirectory() as temp:
        root = Path(temp)
        (root/"document.md").write_text(
            "# Chapters\n\n- [Intro](intro.md)\n\n# Excluded\n\n- [Draft](draft.md)\n", encoding="utf8")
        (root/"draft.md").write_text(
            "# Draft\n\n~~~md\n## Sample {#sample}\n~~~\n", encoding="utf8")

        def check(body, code):
            (root/"intro.md").write_text("# Intro\n\n" + body, encoding="utf8")
            report = root / (str(len(list(root.glob("*.json")))) + ".json")
            result = subprocess.run([*cli, "check", root, "--report", report],
                                    capture_output=True, timeout=30)
            assert result.returncode == bool(code), result.stderr
            findings = json.loads(report.read_bytes())["findings"]
            errors = [f for f in findings if f["severity"] == "error"]
            assert [f["code"] for f in errors] == ([code] if code else []), findings
            return errors

        check("[Section](#intro) and `[Section](#missing)`", "")
        print("PASS legacy title and inline code")
        repeated = "## Same {#first}\n\n## Same {#second}\n\n[Section](#same)"
        assert len(check(repeated, "REF003")[0]["related"]) == 2
        print("PASS ambiguous title")
        check(repeated.replace("{#first}", "{#same}"), "")
        print("PASS explicit ID identical to a repeated title")
        prefix = "a" * 37
        check("## A {#" + prefix + "1}\n\n## B {#" + prefix + "2}", "REF001")
        print("PASS truncated bookmark conflict")
        assert not check("[Section](#sample)", "REF002")[0]["related"]
        print("PASS excluded code cannot supply a target")


if __name__ == "__main__":
    main(sys.argv[1:] or ["dotnet", Path(__file__).resolve().parents[1] /
                         "src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"])
