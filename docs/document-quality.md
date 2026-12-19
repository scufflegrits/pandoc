# 1.2 · Document quality and standards

[Release roadmap](roadmap.md) · Proposed brief

Give reviewers a useful result even when they only have a Word file and
never intend to convert it.

1. Extend the [source linter](../src/RoundTrip/Lint/README.md) with a health
   summary and a small set of configurable checks for required sections,
   heading depth, captions, markings and document settings. Link each issue
   to its heading, location and suggested correction.
2. Preview proposed edits and automatic corrections before generating Word.
   Reuse the 1.0 conversion report categories so reviewers can compare
   planned changes with the actual result.
3. Pilot migration between one legacy and one approved template. Show
   unmapped styles and unresolved cover, header or footer fields. Require
   review before publishing changes that affect content or identity.

**Review exercise** — Run a known problem document through two rule profiles.
Explain every difference, locate the offending passages and verify the
approved corrections against the rebuilt document.

## Follow-up candidates

Prioritize these after the core review exercise. They can ship independently.

- Substitute declared site values such as installation paths into shared
  procedures. Block missing values and test for leakage between sites.
- Identify guides affected by a changed procedure. Later, preview inbound
  references and protected objects before excluding a section.
- Extend permanent IDs beyond reference targets where real comparisons
  show that matching by existing identity is unreliable.

### Optional section prerequisites

Low-priority backlog idea. Keep this outside the release acceptance checks.
An author could list the procedures a section directly relies on, even if
the instructions never mention them. Use paired comments like the Markdown
TOC so the links render in a Markdown preview and the markers stay hidden.

```markdown
# Install the application

<!-- requires:start -->
**Requires**

- [Configure networking](../network/configure.md)
- [Prepare storage](../hardware/storage.md)
<!-- requires:end -->

Run the installer.
```

The block belongs to the heading immediately above it. Omit the entire block
from Word before processing ordinary cross-references. Keep the authored
links in Markdown. A section without a block needs no special handling.

An optional completeness check would compare each included section's direct
prerequisites against the selected site outline. A file on disk can still
be missing from the guide. Report the referring section, its location and
the missing or excluded prerequisite. Never add sections automatically or
block document generation based on these declarations.

Check one level deep. If installation requires networking and networking
requires OS setup, installation lists only networking. When networking is
included, check its own declaration separately. When it is absent, report
the missing networking step without following its chain. The check covers
only declared prerequisites.
