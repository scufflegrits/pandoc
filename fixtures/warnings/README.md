# Warning Files

After the [sample setup](../README.md), run this example from the project root.

```sh
dotnet run --project src/RoundTrip --no-build -- check private/demo/full fixtures/warnings/02-leftover-instruction.md
```

Substitute the other filenames to check their diagnostics. The report is
`private/demo/full/warnings.txt`. Each check rewrites it. To try import,
use a disposable export and put the chosen example in its `body.md`.
Append `-Final` after the output filename to exercise refusal.

The `check` command must report a warning at each line shown. Import still writes
the Word file in draft mode. `-Final` refuses.

The portion marks `(PUBLIC)` and `(SAMPLE)` are invented. The real list of marks is
configurable through `ROUNDTRIP_MARKS`, a comma-separated list without parentheses. The checker only finds text with no mark; a person decides what the
mark should be.

| File | Lines | Expected warning |
| --- | --- | --- |
| `01-incomplete-portion-marking.md` | 1, 5, 11 | Portion marks are used, but this text has none |
| `02-leftover-instruction.md` | 3 | Highlighted text may be a leftover instruction |
| `03-empty-standard-section.md` | 3 | Standard section is empty; complete it or enter `Not Applicable` |
