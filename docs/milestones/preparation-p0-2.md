# P0.2 — Protected table diagnostics

**23 December 2026 · P0.2 passed.** The [standalone preparation plan](../word-document-preparation.md#diagnostic-plan)
continues with P0.3. Run `p02` used revision `7f644eb` plus these changes,
.NET SDK 10.0.405, Pandoc 3.13 and Windows desktop Word 16.0.20625.
Windows x64 RoundTrip.exe SHA-256
`787dead62f46cd2171f77a43d8148af3091b363cbb007ad4512b2636b592aea0`.

## What changed

DOCX301 now describes the content that makes a table a protected object.
DOCX006 identifies conflicting markup and locations within that object.
Read the [protected table guide](../../src/RoundTrip/Lint/README.md#protected-tables)
before changing a working copy. The same protection rules still apply on
export. No automatic corrections or Word dependency were introduced.

## Checks

| Check | Outcome |
| --- | --- |
| Initial failure | The previous linter reported a locked placeholder without locating the image. Its generic conflict message did not identify caption fields. |
| macOS and packaged Windows CLI | All 23 [synthetic controls](../../checks/check_preparation_diagnostics.py) passed using the [baseline commands](preparation-p0-1.md#reproduce). Verified input bytes, codes, exit status and evidence in console, HTML, JSON and applicable Word comments. |
| Table cases | Plain command text and URLs stayed clean. Images alone remained informational. Tested multiple images, nested tables, REF, bookmarks, internal hyperlinks, combined conflicts and a live figure caption. |
| Desktop Word | Word opened the synthetic annotated file read-only. Its single DOCX006 comment covered both live fields in the caption cell. |
| Independent synthetic handbook | Confirmed the image-only and caption-conflict cases, the exact annotation paragraph and unchanged original checksum. |
| Other regressions | Lint guidance, locations, caption mappings and review cleanup passed on both systems. Locked-object preservation, the rule catalog and HTML count filters passed on macOS. Windows package checksums passed. |
| Skipped | No work PC acceptance, full release checkout or visual pagination comparison. This change affects diagnostic text and comment placement. |

Seven cases still report missing details under `--targets`. Three concern
captions, two concern section breaks and two concern formatting revisions.
These are P0.3–P0.5 targets. Explicitly test the original and prepared
documents on the work PC in P2 before drawing conclusions about their
14 remaining DOCX006 findings.
