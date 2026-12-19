# 1.3 · Team distribution

[Release roadmap](roadmap.md) · Proposed brief

Let a teammate rebuild an approved guide on a disconnected machine.
Start with a portable package containing the selected outlines, Markdown,
media, template, required snapshots, provenance and an integrity manifest.
Record tool versions. Show the complete file list and markings before sharing.
A source snapshot may contain material excluded from the published guide.

**Handoff test** — Package on macOS, unpack into a fresh Windows directory
and validate every dependency offline. Compare the resulting content,
references and numbering with the approved guide. A missing or changed
asset must be identified before publishing. Repeat in the other direction.

Document ordinary Git and Bitbucket workflows for teams that adopt them.
Use a previous release or tag to draft a revision summary for human approval.
Keep direct hosting-service integration optional. Consider batch validation
after single-project handoff is reliable.
