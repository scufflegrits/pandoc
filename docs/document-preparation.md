# Prepare a Word document for Markdown

Use a trusted copy in a private folder outside Git. Keep the original,
including comments and tracked changes. Preparation can accept edits and
remove comments from a working copy. The original remains the review record.

## Available today

1. Run the [source linter](../src/RoundTrip/Lint/README.md). Use the
   annotated copy to locate findings. Keep review comments out of the
   conversion input.
2. Decide which changes the author must make using the
   [authoring standard](document-authoring-standard.md). Resolve structural
   problems even if the current linter only warns or preserves the object.
3. For a preparation trial, use the [two-pass Windows procedure](../checks/document-preparation/README.md#prepare-and-compare-a-fresh-copy).
   It runs all eight operations on a copy and then repeats them. The
   `Review file` line points to `comparison.txt`. Keep both DOCX outputs,
   JSON reports and logs for comparison. Repeatable counts alone cannot
   establish readiness.
4. Correct a fresh working copy. Replace incomplete captions, check
   cross-references and run lint again. Review remaining warnings.
   Use the [current Word export and import workflow](../README.md#try-the-sample)
   once source problems are resolved.
5. Review the rebuilt Word document in Windows. Record source readiness,
   content fidelity and [corporate compliance](corporate-template-requirements.md)
   separately. Verify generated lists, links and pagination after saving.

## Planned review improvements

The target workflow identifies each unsupported structure and the correction,
adds optional Word-verified locations, and reports highlighted text, author
colors and manual breaks as possible corrections. Existing lint annotations
are available now. Complete coverage and automated compliance validation
are future work. See the [investigation and test history](word-document-preparation.md).
