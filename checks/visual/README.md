# Compare two Word PDF exports

Use this optional check during [Windows acceptance](../../docs/windows-review.md).
It compares saved PDFs without opening Word or changing either input.
The converter and the work PC runner still work without Python.

## Run on Windows

1. In desktop Word, export a disposable source copy and the refreshed rebuild
   to PDF using the same print settings. Use all pages and the same markup
   visibility. Keep both PDFs and the comparison folder private.
2. From the repository root, use a local Python environment. Install the
   dependencies once using an approved package source. The comparison
   itself runs offline. These examples use Python 3.13.
3. Run the comparison in PowerShell. Change the two PDF paths if necessary.
   Use a fresh output name on each run.

~~~powershell
py -3.13 -m venv .\private\visual-env
$python = ".\private\visual-env\Scripts\python.exe"
& $python -m pip install --only-binary=:all: -r .\checks\visual\requirements.txt
& $python .\checks\visual\test_compare.py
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
