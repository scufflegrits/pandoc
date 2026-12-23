# Template profiles

**Decision for Release 1.0** — A template maintainer should be able to change
a supported convention without rebuilding RoundTrip. A new Word structure
may require engine work. [Phase 5B](../phase-5b.md) tests this distinction
using the existing style map.

## Who changes what?

| Change | Who handles it | Where it belongs |
| --- | --- | --- |
| Revise instructions | Author | Markdown body |
| Change a title, marking or local logo | Author | Supported document settings in frontmatter |
| Rename an appendix style | Template maintainer | Local style map |
| Change caption separators, warning labels or emojis | Template maintainer | Proposed profile settings once supported |
| Recognize another cover field using a known mechanism | Template maintainer | [Supported cover roles](#styled-covers) in the local map |
| Transform content that configuration cannot describe | Advanced maintainer | Possible future Lua export filter if Pandoc exposes the content |
| Preserve a new kind of Word object or bookmark range | Developer | C# and Open XML |

Pandoc converts the prepared document. C# interprets the profile, protects
Word structures and verifies the result. See [how to choose a conversion
rule](lua-export-filters.md#when-to-use-style-mapping-lua-or-c).

## Today — one local style map

The work PC runner looks for an optional `styles.json` beside each sample
and sets `ROUNDTRIP_STYLES` for that case. Use Word style IDs as values.
This synthetic example maps two existing roles.

```json
{
  "SupplementTitle": "ExampleAppendixTitle",
  "SupplementALevel1": "ExampleAppendixHeading"
}
```

If the template renames the title style ID to `NewAppendixTitle`, change
only the first value. Keep the role name. Run lint and a full round trip
with the same executable. Confirm Word uses the new style and the same
headings, captions and links still work. A mapping can identify a role
only if the engine supports it throughout the conversion.

Use `SupplementTitle` for the title shared by all appendices. Use
`SupplementALevel1` through `SupplementALevel6` for the six numbered
levels below Appendix A. Substitute the correct letter for each additional
appendix. Map only roles that differ from the built-in IDs. Each appendix
role needs a distinct paragraph style. Word supplies its numbering rules.
The builder uses the mapped level-one style's display name in the caption
field and the mapped ID on the heading itself.

The local lint JSON reports `profileLoaded` and `mappingCount`. The count
is the number of validated entries, including roles unused by the document.
An absent profile reports false and zero. A rejected profile also reports
DOCX002. Fix the map before interpreting results, since the remaining
source checks require valid mappings. See the [profile tests](../../fixtures/modular/README.md#template-style-profiles).

## Figure captions and first paragraphs

If a refreshed List of Figures is empty, check the style named by the Word
list field. Map `FigureCaption` to that paragraph style's ID. For the
List of Tables, map `TableCaption` to the table caption paragraph style.
These roles control caption style warnings and reconstruction. To restore
indentation below headings, map `FirstParagraph` to the body paragraph
style used in the source. Merge these example entries into the local map.

```json
{
  "FigureCaption": "ExamplePictureTitle",
  "TableCaption": "ExampleTableTitle",
  "FirstParagraph": "ExampleIndentedBody"
}
```

Use your template's actual IDs. For example, the
[tested caption map](../../checks/work-pc/captions.example.json) uses
`Caption-Table` for the style Word displays as `Caption - Table`.
The two caption roles are independent. If the template lacks the standard
`TableCaption` ID and the map omits that role, reconstruction falls back
to `Caption`. Check the paragraph style even if the list looks correct.
Rebuild with the same profile, refresh the fields twice in desktop Word
and verify the entries and destinations. The [visual comparison](../../checks/visual/README.md)
can flag changes in the number of figure lines and the first-line indent.

A generic table style alone cannot reproduce borders drawn directly on cells.
See [table layout](../../src/RoundTrip/README.md#table-layout) for the source
properties RoundTrip reuses on import.

## Styled covers

For split export, add the applicable entries to the local style map.
Use paragraph style IDs from the source. These examples are synthetic.

```json
{
  "CoverTitle": "ExampleDocumentTitle",
  "CoverColumnLabels": "ExampleLabel",
  "HeaderIdentifier": "ExampleNumberAndRevision",
  "HeaderMarking": "ExampleHeader",
  "FooterMarking": "ExampleFooter",
  "AlternateFooterMarking": "ExampleFirstFooter"
}
```

- **CoverTitle** identifies one plain title paragraph before the front
  matter boundary. Choose the document title, even if another line above
  it looks like a title. When edited, the first text run supplies formatting.
- **CoverColumnLabels** identifies the label paragraphs for Document Number
  and Release/Revision. Case and a trailing colon are optional. The values
  must be directly below their labels in aligned, unmerged cells.
- **HeaderIdentifier** names the complete plain paragraph containing
  `number, Rev value`. Map it together with CoverColumnLabels. DOCX118
  flags stale header copies. Both workflows rebuild all matching nonblank
  lines from the cover and verify them after reopening. Split projects
  remember this mapping. Use the same profile for every single-file command.
  A date needs its own style. Fields, mixed text regions and unsupported
  identifier formats need author review.
- **HeaderMarking**, **FooterMarking** and **AlternateFooterMarking**
  identify plain paragraphs in referenced stories. Alignment tabs and
  drawings outside the text remain in place. If copyright and marking
  paragraphs use the same style, replace FooterMarking with
  **LastFooterMarking** only after confirming that the last matching
  paragraph in each applicable footer is the marking. Keep the designation
  block separate. Do not map the same paragraph twice.

### Independent page markings

The first section's first-page header and footer belong to the cover.
Running headers and footers are separate groups. In a split export,
`marking` defaults to the running header when available. Only differing
locations need overrides. For example, a mapped project can contain

~~~yaml
marking: "EXAMPLE"
footer_marking: "EXAMPLE FOOTER"
cover_header_marking: "EXAMPLE COVER"
cover_footer_marking: "EXAMPLE COVER FOOTER"
~~~

To change a location, use `mode: restructure`. A mapped running header
can also have a `header_marking` override. Missing settings inherit their
source values. To replace an existing override with the default, explicitly
set both values equal. Verify every section after a change. If equivalent
copies disagree, DOCX119 identifies the group. The draft preserves them,
omits marking settings and stops final import. Resolve conflicts on an
authorized source copy first. RoundTrip cannot choose approved wording.

Tagged Handbook controls take precedence. Without cover roles, an untagged
source keeps its existing behavior. Use the same map for repeat exports.
To edit mapped values, set `mode: restructure`. Inspect the rebuilt
cover, first page and each section in Word before release.

Run `python checks/check_styled_cover.py` after a Debug build with Pandoc
on PATH. The [test](../../checks/check_styled_cover.py) checks renamed
styles, moved columns, duplicate titles, conflicting markings, final
import and a second export.

## Future proposal — one profile per template version

Start with one optional `profile.yaml` per template version. This example
illustrates the design. The current CLI does not read it.

```yaml
profile:
  name: example-handbook
  version: "2.0"
  minimum_roundtrip_version: "1.0"
styles:
  SupplementTitle: NewAppendixTitle
  SupplementALevel1: ExampleAppendixHeading
```

- Keep defaults for optional settings and preserve the workflow without
  a profile. Keep existing compatible maps working across upgrades.
- Maintain one authoritative definition. Provide a migration path from
  JSON and flag conflicting inputs. Avoid inheritance between profiles.
- Validate required roles, missing styles and version compatibility before
  conversion. Tell the maintainer which setting to correct and why.
- Add settings only for demonstrated needs. Split files only when doing
  so makes maintenance easier. Keep document values in frontmatter.
- A team can version profiles separately in its authorized private repository.
  A future local web form could edit and validate the same profile.
- Prefer settings over scripting. Consider explicitly selected, trusted Lua
  filters only after repeatable examples and regression tests justify them.
  Avoid a general plugin system.

Revisit the format after 1.0 when a recurring template change exceeds the
current map. Review the need for each setting before implementing it.

## Table paragraph checks

Add either or both entries to the existing local style map. Substitute
paragraph style IDs from the template for these examples.

~~~json
{
  "TableHeaderText": "ExampleHeader",
  "TableBodyText": "ExampleBody"
}
~~~

These entries guide lint only. DOCX116 compares nonempty cell paragraphs
with the mapped role. The first row is the header unless a recognized
marking row comes first or the table continues directly with data.
DOCX117 asks you to check repeating headers when a header mapping is
present. Word determines whether the table actually spans pages.
Keep intentional column differences. Neither check forces a new style,
column width or alignment on the rebuilt table.
