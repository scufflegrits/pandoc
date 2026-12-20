# RoundTrip architecture

Start with [how RoundTrip builds a Word document](../../src/RoundTrip/README.md#how-roundtrip-builds-a-word-document)
for the current conversion flow. The [roadmap](../roadmap.md) tracks scheduled work.

## Proposals

| Proposal | Status | When to revisit | First question |
| --- | --- | --- | --- |
| [Template profiles](template-profiles.md) | Local JSON maps today, broader format proposed | After 1.0 when a recurring change exceeds the map | Can a maintainer update the template without rebuilding RoundTrip? |
| [Lua export filters](lua-export-filters.md) | Proposed | After Release 1.0 acceptance | Which custom Word styles can a Pandoc Lua filter identify reliably? |

Keep each proposal in its own Markdown file. Record its status, the question
it addresses and when to revisit it. When preserving a discussion verbatim,
put later decisions and clarifications outside the original text.
