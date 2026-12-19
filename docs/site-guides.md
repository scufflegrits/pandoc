# 1.1 · Site installation guides

[Release roadmap](roadmap.md) · Proposed brief

A technician should receive one installation guide in execution order,
even when the procedures come from several controlled Word documents.
The author selects whole sections in a site outline. A shared procedure
has one maintained copy. Each site keeps its own title, number and revision.

## Pilot

Use three source manuals covering hardware, application installation and
verification. Build a small library of reviewed Markdown sections, then
assemble three outputs with the same destination template.

| Order | Site A | Site B | Site C |
| --- | --- | --- | --- |
| 1 | Common prerequisites | Common prerequisites | Common prerequisites |
| 2 | Dell server setup | Virtual machine setup | HP server setup |
| 3 | Network configuration | Guest networking | Network configuration |
| 4 | Application installation | Application installation | Application installation |
| 5 | Physical checks | Virtual checks | Physical checks |

For example, a proposed `sites/site-b.md` could contain

```markdown
---
title: "Site B Installation Guide"
document_number: "SII-002"
revision: "01"
---

# Chapters

- [Prerequisites](../library/common/prerequisites.md)
- [Virtual machine setup](../library/hardware/virtual-machine.md)
- [Guest networking](../library/network/guest.md)
- [Application installation](../library/application/install.md)
- [Virtual checks](../library/verification/virtual.md)
```

The shared project root contains `sites/` and `library/`. Resolve links
relative to their file and reject paths outside that root. Resolve each
image from its procedure file. Keep protected objects tied to their source
snapshot. Stop if an object cannot be transferred safely.

## Evidence for each guide

Record each output section's source document, revision, original section
and content identity. Record the destination template version. Check
markings, duplicate IDs, assets and cross-references independently for each
site. A reference to a procedure absent from that site requires a decision.
Never silently pull in another site's procedure.

**Pilot passes** when all three guides contain only their selected steps,
a shared application edit reaches all three on rebuild, and a guest
networking edit changes only Site B. Verify that removing a required target
blocks the affected guide and identifies the referring procedure.

Start with whole sections. Defer site variables and impact analysis to the
[quality brief](document-quality.md). Use the same [semantic formatting](markdown-specification.md#semantic-formatting)
for shared procedures as it becomes available. Keep [creation from Markdown](create-mode.md)
outside the pilot acceptance criteria.
