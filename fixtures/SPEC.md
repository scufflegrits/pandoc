# Fixture Specification

Status: OUTDATED. Written for the earlier paragraph-patching design; it must be
revised to match the current `pandoc-plan.md` before any fixture is built.

## Rules

- All text, style names, authors, and metadata are invented.
- Each fixture isolates one feature. Interaction fixtures combine two.
- Every fixture starts and ends with an ordinary paragraph, so changes outside
  the feature are detectable.
- Generation is deterministic: fixed timestamps, IDs, and ZIP entry order.
- Each fixture has two variants: `generated/` (written by Python) and
  `word-saved/` (opened and saved by Word for Mac). Word-saved files are not
  reproducible byte for byte, so they are kept as files, not rebuilt in tests.
- Word-saved files must be checked for the user's name and other personal
  metadata before they are committed.

## Outcomes

- **E** `editable`: an edit changes only the mapped paragraph.
- **O** `preserved-opaque`: not editable; unchanged after rebuild.
- **R** `rejected-in-edit-region`: an edit introducing it fails before output.
- **N** `normalized`: a reported, documented change.

The outcome applies to version 1. `E*` starts opaque and becomes editable only
after its spike passes. Every fixture must also pass a byte-identical no-edit
rebuild.

## Set 1: Core (build first)

| ID | Contents | Outcome | Proves |
| --- | --- | --- | --- |
| 001-paragraphs | Three different plain paragraphs | E | Basic one-paragraph patch |
| 002-identical | Four identical adjacent paragraphs | E | Identity does not depend on text |
| 003-empty | Empty paragraphs between text | O | Empty paragraphs keep their position |
| 004-headings | Heading levels 1-6, unnumbered | E | Heading level and style survive |
| 005-inline | Bold, italic, code, line break | E | Supported inline formatting |
| 006-direct-format | Manual font, color, and spacing | N | Loss of direct formatting is reported |
| 007-marker-text | Text that looks like an anchor marker | E | Scanner ignores lookalike text |
| 008-unicode | Accents, combining marks, emoji, non-breaking spaces, right-to-left text | E | Characters are not normalized |

## Set 2: Styles and links

| ID | Contents | Outcome | Proves |
| --- | --- | --- | --- |
| 101-para-style | Custom paragraph styles with inheritance | E* | Style ID and parent survive |
| 102-char-style | Custom and linked character styles | E* | Character style survives |
| 103-style-spaces | `Example Style` and `Example  Style` | E* | Names are compared exactly |
| 104-external-link | Web hyperlinks | E* | Relationship handling |
| 105-internal-link | Link to a bookmark | O | Bookmark link is untouched |

Fixture 104 covers `http`, `https`, and `mailto` links, which the default
preflight policy allows.

### Headings with numbering or bookmarks

| ID | Contents | Outcome | Proves |
| --- | --- | --- | --- |
| 106-heading-numbered | Headings numbered directly by their style | E* | Text changes; number and paragraph properties do not |
| 107-heading-inherited | Heading numbered through a parent style | E* | Inherited numbering is detected and kept |
| 108-heading-bookmarked | Numbered headings fully wrapped in `_Toc` and `_Ref` bookmarks, with a TOC | E* | Bookmarks stay around the edited text; stale TOC is reported |
| 109-heading-direct-num | Heading with its own numbering | O | Direct numbering stays protected |
| 110-heading-partial-mark | Bookmark around part of a heading | O | Partial bookmarks stay protected |

106 and 107 depend on Spike F step 1; 108 depends on step 2.

## Set 3: Protected content

| ID | Contents | Outcome |
| --- | --- | --- |
| 201-lists-direct | Bulleted, numbered, nested, and restarted lists | O |
| 202-lists-style | Numbering inherited through a parent style | O |
| 203-notes | Footnotes and endnotes | O |
| 204-table-simple | Plain table with a custom table style | O |
| 205-table-merged | Horizontal, vertical, and combined merges | O |
| 206-captions | Captions above and below, with SEQ and REF fields | O |
| 207-image-inline | Inline PNG | O |
| 208-image-floating | Floating PNG with text wrapping | O |
| 209-shapes | Text box and drawing shape | O |
| 210-equation | Inline and display equations | O |
| 211-comments | Simple and threaded comments | O |
| 212-revisions | Insertion, deletion, and move | O |
| 213-fields | TOC, PAGEREF, DATE, and a nested field | O |
| 214-bookmarks | Hidden `_Toc`/`_Ref` and multi-paragraph bookmarks | O |
| 215-controls | Block and inline content controls | O |
| 216-custom-xml | Custom XML parts and document properties | O |
| 217-sections | Four sections: portrait, landscape, linked and unlinked headers/footers, different first page | O |

## Set 4: Interactions

| ID | Contents | Outcome |
| --- | --- | --- |
| 301-next-to-table | Editable paragraphs directly around a table | E around O |
| 302-next-to-section | Editable paragraph beside a section-ending paragraph | E around O |
| 303-range-across | Comment and bookmark spanning several paragraphs | O for the whole range |
| 304-shared-image | One image file used twice | O |
| 305-mixed | Short document combining sets 1-3 | Per block |

## Set 5: Invalid Markdown edits

These are edited Markdown files based on 001, not DOCX files. All must fail
before any output is written.

| ID | Edit |
| --- | --- |
| 401 | Marker deleted |
| 402 | Marker duplicated |
| 403 | Two anchors swapped |
| 404 | Anchors nested |
| 405 | Unknown or stale ID |
| 406 | Text added outside an anchor |
| 407 | Paragraph split in two |
| 408 | List, table, image, or raw HTML added inside an anchor |

## Set 6: Hostile or restricted packages

All must be rejected by preflight under the default policy. Samples are inert,
small, and generated during tests rather than committed.

| ID | Package |
| --- | --- |
| 501 | Not a ZIP, or truncated |
| 502 | Duplicate or case-colliding entry names |
| 503 | Path traversal in an entry name |
| 504 | XML with a DTD |
| 505 | Over a size, count, or ratio limit (using low test limits) |
| 506 | External image or template relationship, or a hyperlink using a scheme other than `http`, `https`, or `mailto` |
| 507 | Placeholder macro, ActiveX, OLE, or signature part |

## Decisions

1. Web hyperlinks (`http`, `https`, `mailto`) are allowed by default. Every
   other external relationship is rejected.
2. Empty paragraphs stay protected in version 1.
3. The first build is 001-008 plus 217.
4. Heading text becomes editable in two steps: style-numbered headings, then
   fully bookmarked headings.
