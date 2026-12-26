# 2.0 · Local web application

[Release roadmap](roadmap.md) · Proposed brief

The first graphical interface will run on the user's Windows computer.
The user opens a launcher, provisionally named `RoundTripUI.exe`. It starts
a local Python web server and opens the default browser. Documents stay
on the workstation. Normal use should work with the network disconnected.

## First user journey

1. Open a local project or choose a Word document to check and export.
2. Select library procedures for the [Site B guide](site-guides.md), drag
   them into order, edit document settings and preview the numbering.
3. Select a warning to find the affected section. Fix it, run the checks
   again and review the proposed changes.
4. Optionally select **Add DRAFT watermark** for a [review copy](create-mode.md#draft-watermark).
   The choice leaves the Markdown unchanged and clears when another project
   is opened. Explain that a Draft status always adds the watermark.
5. Build the Word document and open the saved file and report. Keep the
   Markdown project editable in a text editor after the browser closes.
6. Choose Quit to stop the local server and end the session.

## How the parts fit together

```text
Browser on the workstation
    ↕ local requests
Python web server
    ↕ command arguments, exit codes and JSON results
RoundTrip.exe
    ↕
Pandoc and Open XML → Word document and report
```

Python handles browser pages, local file selection and running jobs. The
existing .NET program owns document conversion, validation, comparison and
reporting. Use the [command-line interface](modular-markdown.md#calling-roundtrip-from-another-program)
to start a separate process for each job. Read structured results so changes
to console wording do not break the interface. Word automation remains a
separate, optional desktop operation.

The proposed stack is FastAPI with Uvicorn for the local server, Jinja2
for page templates, HTMX for interactive updates and Bootstrap for layout.
Bundle Python, dependencies, browser assets and the Windows conversion
tools with the application. Keep projects on disk. Users should need no
separate Python, Node.js or database installation.

## Local access and recovery

- Listen only on the loopback interface. Open the browser on the port the
  launcher actually acquired. Refuse connections from other machines.
- Use a fresh session secret at launch, validate the requesting host and
  origin, and protect actions that change files against forged requests.
  An unrelated browser tab must not be able to start jobs or read documents.
- Limit file access to user-selected projects and destinations. Resolve
  paths before checking boundaries, including links and Windows junctions.
  Render document content as untrusted input. Keep private logs local.
- Run the bundled executable with a fixed list of supported operations and
  separate arguments. Give each job a fresh workspace. Prevent simultaneous
  edits to the same output. On cancellation or failure, preserve the original
  documents and explain how to retry.

## Pilot acceptance

Develop on macOS with the same Python pages and a local .NET build. Follow
the [Windows testing strategy](testing-strategy.md) for final acceptance.
On a clean Windows workstation, use a standard account with no development
tools and disconnect the network. Complete the Site B exercise in the
browser. Compare the document content, numbering, references and findings
with a direct command-line run on the same inputs. Check an invalid guide,
a blocked file operation and a restart after quitting.

## Later option for 2.x

Consider shared hosting only if the team needs central access. First plan
authentication, project permissions, concurrent edits, storage and retention.
Treat this as a separate deployment decision. Keep real-time collaboration
and hosted Git integration outside the local pilot.
