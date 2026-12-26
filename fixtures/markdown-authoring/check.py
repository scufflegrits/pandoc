"""Verify the hand-authored input contract without generating a Word document."""
from pathlib import Path
import re
import struct

root = Path(__file__).resolve().parent
body = (root / "software-installation-procedure-r1.0.3.md").read_text(encoding="utf-8")
def require(ok, message):
    if not ok:
        raise SystemExit(message)

require(body.startswith("---\n"), "Missing frontmatter")
_, metadata, prose = body.split("---\n", 2)
for field in ('mode: create', 'document_number: "SIP-0001"', 'cage_code: "00123"',
              'revision: "A"', 'revision_date: "2026-12-24"', 'marking: "SAMPLE"',
              'footer_marking: "PUBLIC"',
              'revision_history: "revision-history.md"', 'corporate_logo: "images/company-logo.png"'):
    require(field in metadata.splitlines(), field)
for name in ('table_of_contents', 'list_of_tables', 'list_of_figures'):
    require(f'  {name}: true' in metadata.splitlines(), name)
require('header_marking' not in metadata, "Omit an override that repeats the default marking")
directives = re.findall(r'^<!-- (landscape:[^ ]+|page-break) -->$', prose, re.M)
require(directives == ['landscape:start', 'landscape:end', 'page-break'], "Directive sequence")
require('roundtrip:' not in prose and '<!-- page-break -->\n\n# Verification' in prose, "Page break position")
region = prose.split('<!-- landscape:start -->')[1].split('<!-- landscape:end -->')[0]
require('Table: Hardware requirements {#tbl-hardware}' in region, "Landscape table")
rows = [row for row in region.splitlines() if row.startswith('|')]
require(len(rows) == 5 and all(row.count('|') == 7 for row in rows), "Six columns and three sites")
require(not re.search(r'^\s*:::', prose, re.M), "Visible notice fences in VS Code")
for label in ('⚠️ **Warning:** ', '🟠 **Caution:** ', '📝 **Note:** ', '💡 **Tip:** ', '💻 **Command**\n'):
    require(prose.count('\n\n'+label) == 1, label)
require('💻 **Command**\n\n```powershell' in prose, "Keep the label outside the command")
require(re.search(r'\| 5 \| .*run the command below.*\|\n\n💻 \*\*Command\*\*', prose), "Command directly below its step table")
# The navigation lists are typed by hand. Compare them with the body so they cannot drift.
require(prose.count('<!-- toc:start -->') == prose.count('<!-- toc:end -->') == 1, "One contents block")
before, rest = prose.split('<!-- toc:start -->\n')
navigation, content = rest.split('<!-- toc:end -->\n')
require(not before.strip(), "Contents block comes first")
headings, tables, figures, contents, step_tables = [], [], [], [], []
anchor, fenced = None, False
lines = [line for line in content.splitlines() if line.strip()]
for i, line in enumerate(lines):
    if line.startswith('```'):
        fenced = not fenced
    if fenced:
        continue
    heading = re.match(r'(#+) (.*?)( \{.*\})?$', line)
    if heading:
        level, title, marker = heading.groups()
        # VS Code includes the appendix marker in the heading anchor.
        anchor = re.sub(r'[^\w -]', '', (title + (marker or '')).lower()).replace(' ', '-')
        contents.append('  ' * (len(level) - 1) + f'- [{title}](#{anchor})')
    caption = re.match(r'(Table|Figure): (.+?)( \{#[\w-]+\})?$', line)
    if caption:
        (tables if caption[1] == 'Table' else figures).append(f'- [{caption[2]}](#{anchor})')
        require(not re.match(r'\d', caption[2]) and caption[2][-1] not in '.,', "Caption wording: " + line)
    if line.startswith('|') and not lines[i-1].startswith('|'):
        require(lines[i-1].startswith('Table: '), "Table needs a caption directly above: " + line)
        if line == '| Step | Procedure |':
            rows = []
            for row in lines[i+2:]:
                if not row.startswith('|'):
                    break
                rows.append(row.split('|')[1].strip())
            require(rows == [str(n+1) for n in range(len(rows))], "Step numbers")
            step_tables.append(len(rows))
    if line.startswith('!['):
        require(lines[i+1].startswith('Figure: '), "Figure needs a caption directly below: " + line)
require(step_tables == [3, 4, 5, 3, 20, 4], "Six step tables, one of them long")
# A numbered list outside a table ranks choices. Actions belong in a step table.
require(re.findall(r'^\s*(\d+)\. ', content, re.M) == ['1', '2', '3'] and
        'use the first one\nthat applies.\n\n1. ' in content, "One ranked list and no steps outside tables")
require(len(re.findall(r'^- ', content, re.M)) == 3 and
        'Have these items ready.\n\n- ' in content, "One plain bulleted list")
notes = re.findall(r'\[\^([\w-]+)\](?!:)', content)
require(notes == ['duration'] and re.findall(r'^\[\^([\w-]+)\]: \S', content, re.M) == notes, "One footnote and its text")
extended = content.split('## Extended sensor check\n')[1].split('\n# ')[0]
require('| 7 | Compare the screen with [Figure](#fig-sensor)' in extended and
        re.search(r'\| 20 \| .*\|\n\n!\[', extended), "Mid-procedure figure directly below the unbroken step table")
appendix = content.split('{appendix-title=A}')[1]
require(appendix.count('{appendix=A}') == 2 and '\nTable: Recovery records {#tbl-records}' in appendix and
        '\nFigure: Restored configuration {#fig-restore}' in appendix, "Appendix table and figure")
expected = ['**Contents**', *contents, '**List of Tables**', *tables, '**List of Figures**', *figures]
require([line for line in navigation.splitlines() if line.strip()] == expected, "Contents lists differ from the body")
require(len(tables) == 9 and len(figures) == 4, "Caption counts")
require(prose.index("🟠 **Caution:**") < prose.index("| 2 | Choose **Local installation**"), "Caution before choice")
require(prose.index("📝 **Note:**") < prose.index("Replace the temporary site code.") <
        prose.index("| 4 | Choose **Save**."), "Site code before Save")
targets = re.findall(r'^(Table|Figure): .*? \{#([\w-]+)\}$', prose, re.M)
require(targets == [('Table','tbl-hardware'), ('Figure','fig-install'), ('Figure','fig-config'),
                    ('Table','tbl-checks'), ('Figure','fig-sensor'), ('Figure','fig-restore'),
                    ('Table','tbl-records')], "Caption order")
refs = re.findall(r'\[(Table|Figure|Section)\]\(#([\w-]+)\)', prose)
require(sorted(refs) == sorted(targets + [('Section','verification')]), "Reference targets")
# A bare "Figure" tells a preview reader nothing, so each reference repeats its target's title.
names = {key: title for title, key in re.findall(r'^(?:Table|Figure): (.*?) \{#([\w-]+)\}$', prose, re.M)}
names['verification'] = 'Verification'
for kind, key in refs:
    require(f'[{kind}](#{key}): {names[key]}' in prose, f"Name the target after [{kind}](#{key})")
require('\n# Verification\n' in prose and '{appendix-title=A}' in prose and
        '{appendix=A}' in prose, "Heading targets")
require(re.findall(r'!\[.*?\]\((.*?)\)', prose) ==
        ['images/installation-screen.png', 'images/configuration-screen.png',
         'images/sensor-screen.png', 'images/restore-screen.png'], "Body images")
for name in ('company-logo','installation-screen','configuration-screen','sensor-screen','restore-screen'):
    data = (root / 'images' / (name+'.png')).read_bytes()
    require(data.startswith(b'\x89PNG\r\n\x1a\n') and min(struct.unpack('>II', data[16:24])) >= 100, name)
for token in ('<mark>Confirm the maintenance window.</mark>',
              '<span style="color:#FF0000">Replace the temporary site code.</span>',
              '<sup>', '<sub>', '~~', '```powershell', '⚠️', '🟠', '📝', '💡', '💻'):
    require(token in prose, token)
for token in ('<u>', '***'):
    require(token not in prose, "Use bold alone for interface labels: " + token)
require('| A ' in (root / 'revision-history.md').read_text(encoding='utf-8'), "Revision record")
for name, token, count in [('unmatched-landscape','<!-- landscape:start -->',1),
                           ('nested-landscape','<!-- landscape:start -->',2),
                           ('unsupported-html','font-size:',1),('invalid-directive','landscape:begin',1)]:
    case = (root / 'invalid' / (name+'.md')).read_text(encoding='utf-8')
    require(case.count(token) == count, name)
    if name.startswith('unmatched'):
        require('landscape:end' not in case, name)
print('PASS Markdown authoring inputs only. Word acceptance is separate.')
