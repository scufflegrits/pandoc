"""Verify the hand-authored input contract without generating a Word document."""
from pathlib import Path
import re
import struct

root = Path(__file__).resolve().parent
body = (root / "software-installation-procedure.md").read_text(encoding="utf-8")
def require(ok, message):
    if not ok:
        raise SystemExit(message)

require(body.startswith("---\n"), "Missing frontmatter")
_, metadata, prose = body.split("---\n", 2)
for field in ('mode: create', 'document_number: "SIP-0001"', 'cage_code: "00123"',
              'revision: "A"', 'revision_date: "2026-12-24"', 'marking: "SAMPLE"',
              'header_marking: "SAMPLE"', 'footer_marking: "PUBLIC"',
              'revision_history: "revision-history.md"', 'corporate_logo: "images/company-logo.png"'):
    require(field in metadata.splitlines(), field)
for name in ('table_of_contents', 'list_of_tables', 'list_of_figures'):
    require(f'  {name}: true' in metadata.splitlines(), name)
directives = re.findall(r'^<!-- (landscape:[^ ]+|page-break) -->$', prose, re.M)
require(directives == ['landscape:start', 'landscape:end', 'page-break'], "Directive sequence")
require('roundtrip:' not in prose and '<!-- page-break -->\n\n# Verification' in prose, "Page break position")
region = prose.split('<!-- landscape:start -->')[1].split('<!-- landscape:end -->')[0]
require('Table: Hardware requirements {#tbl-hardware}' in region, "Landscape table")
rows = [row for row in region.splitlines() if row.startswith('|')]
require(len(rows) == 5 and all(row.count('|') == 7 for row in rows), "Six columns and three sites")
require(prose.count('::: ') == 5 and prose.splitlines().count(':::') == 5, "Notice blocks")
targets = re.findall(r'^(Table|Figure): .*? \{#([\w-]+)\}$', prose, re.M)
require(targets == [('Table','tbl-hardware'), ('Figure','fig-install'), ('Figure','fig-config'),
                    ('Table','tbl-checks')], "Caption order")
refs = re.findall(r'\[(Table|Figure|Section)\]\(#([\w-]+)\)', prose)
require(sorted(refs) == sorted(targets + [('Section','verification')]), "Reference targets")
require('Verification {#verification}' in prose and '{appendix-title=A}' in prose and
        '{appendix=A}' in prose, "Heading targets")
require(re.findall(r'!\[.*?\]\((.*?)\)', prose) ==
        ['images/installation-screen.png', 'images/configuration-screen.png'], "Body images")
for name in ('company-logo','installation-screen','configuration-screen'):
    data = (root / 'images' / (name+'.png')).read_bytes()
    require(data.startswith(b'\x89PNG\r\n\x1a\n') and min(struct.unpack('>II', data[16:24])) >= 100, name)
for token in ('<mark>Confirm the maintenance window.</mark>',
              '<span style="color:#FF0000">Replace the temporary site code.</span>',
              '<u>', '<sup>', '<sub>', '***', '~~', '```powershell', '⚠️', '🟠', '📝', '💡', '💻'):
    require(token in prose, token)
require('| A ' in (root / 'revision-history.md').read_text(encoding='utf-8'), "Revision record")
for name, token, count in [('unmatched-landscape','<!-- landscape:start -->',1),
                           ('nested-landscape','<!-- landscape:start -->',2),
                           ('unsupported-html','font-size:',1),('invalid-directive','landscape:begin',1)]:
    case = (root / 'invalid' / (name+'.md')).read_text(encoding='utf-8')
    require(case.count(token) == count, name)
    if name.startswith('unmatched'):
        require('landscape:end' not in case, name)
print('PASS Markdown authoring inputs only. Word acceptance is separate.')
