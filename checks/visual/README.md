# Compare Word documents side by side

Use this optional [Windows review](../../docs/windows-review.md) to spot layout changes.
Keep the report private. It contains images of every page.
The converter and work PC runner work without this Python environment.

## One-time setup

From the repository root in PowerShell 7.4 or later, install the dependencies
from an approved package source.

~~~powershell
py -3.13 -m venv .\private\visual-env
$python = ".\private\visual-env\Scripts\python.exe"
& $python -m pip install --only-binary=:all: -r .\checks\visual\requirements.txt
& $python .\checks\visual\test_compare.py
~~~

## Compare a pair

Sign in to Windows with desktop Word installed. Substitute the paths to
two trusted local documents, original first.

~~~powershell
.\checks\visual\Compare-WordDocuments.ps1 .\original.docx .\rebuilt.docx
~~~

Word repaginates read-only temporary copies and exports them to PDF.
The launcher removes the copies and opens the local report in your browser.
Complete any required field updates before comparing. The launcher skips
the separate field refresh and acceptance checks. Either input can also be
a PDF. Use two PDFs exported with matching settings to skip Word entirely.

Each run creates a fresh `split-comparison-<id>` folder beside the second file.
Use `-Output` to choose a new folder under an existing directory, `-NoOpen`
to print the report path without opening it and `-Python` to choose another
interpreter. Differences count as a successful review run. Check the
`status` in `summary.json` for `identical` or `review`.

## Direct PDF comparison for automation

The Python command reports differences through its exit code.

~~~powershell
$folder = 'C:\PrivateReview\VisualReview\A'
$out = Join-Path $folder 'Comparison-01'
& $python .\checks\visual\compare.py "$folder\Original.pdf" "$folder\Reconstructed.pdf" $out
$result = $LASTEXITCODE
if ($result -eq 2) { throw 'Comparison failed. Read the diagnostic.' }
Start-Process "$out\index.html"
~~~

| Exit | Meaning |
| --- | --- |
| 0 | Page images match at 144 dpi. |
| 1 | Review differences. Intentional edits can produce this result. |
| 2 | Comparison failed. Check the input PDFs and choose a new output folder. |

## Read the results

1. Open a numbered pair. Page matches use shared words in reading order.
   A page can appear more than once when content moves across a page break.
   Repeated text, scans and empty pages may need manual matching. All pages
   are included. Use the individual PNGs to check uncertain matches.
2. Switch to the overlay. Red shows darker original content, blue shows
   darker rebuilt content and gray shows shared ink. Compare colors in the
   side-by-side view. The overlay uses brightness, while the exact pixel
   check compares RGB values and dimensions.
3. Review changes in English lines beginning with Figure or Table. These
   counts include captions and ordinary prose. Check list entries and links
   in Word before accepting a document.
4. Check reported horizontal shifts. The tool matches unique 12-character
   line prefixes at nearly the same height and reports moves of at least
   three points. Negative values mean left. A 36-point move is half an inch.
5. Keep `summary.json` with the local review. It records page numbers,
   dimensions, pixel difference bounds, line counts and shifts. It excludes
   document text. The PNGs expose the full document. Keep the entire folder
   out of Git and shared logs.

Pixel differences can result from fonts, field updates, wrapping or page
settings. The tool cannot certify the meaning of a change or verify that a
Word field remains live. Record accepted changes separately from defects.
