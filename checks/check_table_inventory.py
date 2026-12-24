"""P0.6 independent expectations for stored captions, images and grid coordinates."""
import argparse
from copy import deepcopy
import json
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from lxml import etree as E, html
from check_preparation_diagnostics import DOC, ROOT, W, fixture, invoke, para, save


def check(cli, folder, case):
    source = folder/"sample.docx"
    fixture({"geometry": "commands", "missing": "commands"}.get(case, case), source)
    with ZipFile(source) as package:
        parts = {k: package.read(k) for k in package.namelist()}
    tree = E.fromstring(parts[DOC])
    body = tree[0]
    table = body[25]
    if case == "geometry":
        grid = table.find(W+"tblGrid")
        for _ in range(2):
            grid.append(deepcopy(grid[0]))
        for row in table.findall(W+"tr"):
            table.remove(row)
        # One combined rectangle, one vertical span, one horizontal span
        # after an omitted leading column, and a legacy horizontal pair.
        for i, specs in enumerate([[(2,"restart"),(1,""),(1,"restart")],
                                   [(2,"continue"),(1,""),(1,"continue")],
                                   [(2,""),(1,"")],
                                   [(1,"left"),(1,"right"),(1,""),(1,"")]]):
            row = E.SubElement(table,W+"tr")
            if i == 2:
                E.SubElement(E.SubElement(row,W+"trPr"),W+"gridBefore",{W+"val":"1"})
            for span, kind in specs:
                cell = E.SubElement(row,W+"tc")
                props = E.SubElement(cell,W+"tcPr")
                if span > 1:
                    E.SubElement(props,W+"gridSpan",{W+"val":str(span)})
                if kind in ("left","right"):
                    E.SubElement(props,W+"hMerge",{W+"val":"restart" if kind=="left" else "continue"})
                elif kind:
                    E.SubElement(props,W+"vMerge",{W+"val":"restart"} if kind=="restart" else {})
                cell.append(para("Normal","Part"))
        body[24].append(deepcopy(para("Normal"," <sample>")[1]))
    elif case == "missing":
        body.remove(body[24])
        for i, cell in enumerate(table.findall(W+"tr")[0].findall(W+"tc")):
            change = E.SubElement(cell.find(W+"p"), W+"ins", {W+"id":str(618+i), W+"author":"Tester"})
            E.SubElement(E.SubElement(change,W+"r"),W+"t").text = " revised"
    elif case == "nested":
        nested = table.find(".//"+W+"tbl")
        nested.find(".//"+W+"tc").append(deepcopy(body[10]))
    parts[DOC] = E.tostring(tree)
    save(parts,source)
    before = source.read_bytes()
    result = invoke(cli,folder,["lint",source,"--report","lint.json","--report","lint.html"])
    assert result.returncode in (0,1) and source.read_bytes()==before, result.stderr
    report = json.loads((folder/"lint.json").read_bytes())
    assert "tableInventory" in report, "missing table inventory"
    stats, tables = report["statistics"], report["tableInventory"]
    assert stats["tables"] == len(tables) == (20 if case=="blank" else 3 if case=="nested" else 2)
    assert stats["nestedTables"] == int(case=="nested")
    assert stats["images"] == 2 + {"two-images":2,"nested":1}.get(case,0)
    assert stats["imagesInTables"] == sum(t["images"] for t in tables) == stats["images"]-2
    assert stats["affectedBlocks"] == len({f["block"] for f in report["findings"] if f["block"]})
    assert stats["tablesWithFindings"] == len({t["block"] for t in tables} & {f["block"] for f in report["findings"]})
    assert tables[0]["section"] == "Front matter"
    assert "Table inventory" in result.stdout
    page = html.fromstring((folder/"lint.html").read_bytes())
    rows = page.xpath("//section[@id='inventory']//tbody/tr")
    assert len(rows)==len(tables)
    assert "inferred" in page.get_element_by_id("inventory").text_content().lower()
    item=tables[1]
    if case=="blank":
        item=tables[-2]
        assert item["caption"].startswith("Table 4-1") and "4.1.1 Installation 3" in item["section"], item
        assert "Table 3-17" in rows[-3].text_content()
        assert not report["findings"]
    elif case=="geometry":
        assert "Spare parts <sample>" in rows[1].text_content() and not page.xpath("//sample")
        assert "Inventory" in item["section"] and "Appendix B" in item["section"]
        regions=[(m["row"],m["column"],m["rows"],m["columns"],m["type"]) for m in item["mergedRegions"]]
        assert regions==[(1,1,2,2,"Combined"),(1,4,2,1,"Vertical"),(3,2,1,2,"Horizontal"),(4,1,1,2,"Horizontal")], regions
        assert stats["mergedRegions"]==4 and stats["tablesWithMerges"]==1
        assert rows[1].xpath(".//details") and "2 columns" in rows[1].text_content()
    elif case=="nested":
        assert tables[2]["images"]==1 and item["images"]==0
        assert "row 2, cell 1" in tables[2]["location"] and tables[2]["caption"] is None
        assert "Spare parts" in rows[2].text_content()
    elif case=="missing":
        assert item["caption"] is None and "Inventory" in item["section"]
        assert "No caption" in rows[1].text_content()
        # Removing the caption also breaks a REF in a different paragraph.
        assert sorted(f["code"] for f in report["findings"])==["DOCX035","DOCX107","DOCX201","DOCX201"]
        assert stats["affectedBlocks"]==2 and stats["tablesWithFindings"]==1
        assert "Table 1 in section" in item["location"]
    elif case=="two-images":
        assert item["images"]==2 and stats["tablesWithImages"]==1
    print("PASS", case)


if __name__ == "__main__":
    parser=argparse.ArgumentParser()
    parser.add_argument("--exe",type=Path)
    args=parser.parse_args()
    cli=[args.exe.resolve()] if args.exe else ["dotnet",ROOT/"src/RoundTrip/bin/Debug/net10.0/RoundTrip.dll"]
    os.environ.pop("ROUNDTRIP_STYLES",None)
    for case in ("blank","geometry","missing","nested","two-images"):
        with TemporaryDirectory() as tmp:
            check(cli,Path(tmp).resolve(),case)
