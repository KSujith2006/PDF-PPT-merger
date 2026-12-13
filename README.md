# SlideJoin

SlideJoin is a small Flask app for merging PowerPoint presentations and PDFs. It has a browser UI for drag-and-drop uploads, ordering, reversing the sequence, and downloading the merged result.

## Features

- Merge `.ppt` and `.pptx` files into a `.pptx` file.
- Merge PDF files into one PDF.
- Reorder files by dragging individual items or reverse the full order.
- Optionally skip slides with matching content fingerprints. This is off by default because automatic similarity is heuristic and can remove slides that look alike but are intentionally repeated.
- Copy slide package relationships and dependencies, including source layouts, masters, themes, images, charts, and embedded parts where those dependencies are represented in the presentation package.
- Convert legacy `.ppt` files using PowerPoint COM on Windows or LibreOffice when installed.

## Run Locally

```powershell
cd "c:\Sujith\Extra Projects\PDF+PPT merger"
python -m pip install -r requirements.txt
python app.py
```

Open <http://127.0.0.1:5000>.

The local Flask server is single-threaded and runs with debug mode disabled. To stop it, focus its terminal and press `Ctrl+C`.

## Test

```powershell
python -m unittest discover -s tests -v
```

Current tests cover reordered slide relationships, preservation of a source layout/master, picture package relationships, deduplication default/opt-in behavior, PDF output, malformed PPTX rejection, encrypted PDF rejection, and single-merge concurrency behavior.

## Deployment

The project includes a Dockerfile and Render blueprint. The Docker image installs LibreOffice Impress and runs as a non-root account. Gunicorn is configured for one synchronous worker, a single merge slot, a 300-second worker timeout, and a 30-second graceful shutdown timeout. Legacy `.ppt` conversion has a 120-second per-conversion timeout and uses a unique LibreOffice profile directory. The `Procfile` is for buildpack-style deployments; the Render blueprint uses Docker, so the launch definitions are alternatives.

The Render `rootDir` is relative to the Git root. It was checked in this workspace: Git root is `C:/Sujith`, and `Extra Projects/PDF+PPT merger` is the project path from that root.

The app accepts up to 100 MB per request and 80 files. Each PPTX is capped at 300 MB expanded, each archive entry at 100 MB, each XML package part at 25 MB, and combined PowerPoint XML at 100 MB. Combined expanded inputs are capped at 500 MB; PDFs are capped at 2,500 pages each and 10,000 pages per merge. It allows only one merge at a time per application process and returns `429` while that slot is occupied. The output is streamed from disk; temporary files and the merge slot are released when the stream completes or is closed. These limits reduce accidental or malicious resource exhaustion; they are not a substitute for OS/container CPU and memory limits, network isolation, authentication, and platform-level rate limiting on a public service.

## Formats and Limitations

- `.ppt` conversion requires PowerPoint or LibreOffice. `.pptx` merging does not require either converter.
- The merged output is `.pptx`; it does not preserve VBA macros. Macro-enabled files need a separate, explicit macro-aware workflow and should not be treated as ordinary `.pptx`.
- PDF merging rejects encrypted or unreadable files.
- Speaker notes are currently omitted.
- Output page size is based on the first presentation. Slides from other page sizes are not scaled.
- The package merger clones each slide's relationship graph and its layouts, masters, and themes. Automated tests currently cover basic image and layout/master cases, not every PowerPoint feature. Video/audio playback, SmartArt, OLE/ActiveX, charts with embedded workbooks, comments, and PowerPoint repair behavior still need a varied real-file test corpus before claiming full fidelity.
- Deduplication is opt-in. Its fingerprint compares shape types and geometry, text, table contents, images, and basic chart series values. It cannot prove visual equivalence for all Office object types.
- The merge endpoint is designed for modest private use. Public hosting should add platform-level CPU/memory constraints and rate limiting, and run untrusted document conversion in a restricted environment.

## Project History: Decisions, Mistakes, and Fixes

This section records the development history from the initial Python merger through the current browser app. It is an engineering log, not a claim that every Office feature is already supported.

1. **Started with a Python PowerPoint merger.** The first implementation used `python-pptx` and copied shape XML. It initially accepted only `.pptx`; a dependency file and CLI were added.
2. **Added legacy `.ppt` support.** Because `python-pptx` does not read binary `.ppt`, conversion was added through PowerPoint COM or LibreOffice. Early COM cleanup errors could override a successful conversion; cleanup was made non-fatal, and LibreOffice conversion was given a unique profile and timeout. PowerPoint conversion was later moved to a timeout-bound child process.
3. **Added a browser application.** Flask routes accept uploads and return a merged file. An early response used a temporary path that was deleted before the browser finished downloading; the response now streams from a file generator and releases its temporary directory and merge lock when streaming completes or is closed.
4. **Fixed `python-pptx` relationship API incompatibility.** The first slide copier called an API that does not exist in current `python-pptx`; using its private replacement exposed version-sensitive behavior and duplicate package entries. That custom shape-only copier was removed.
5. **Added PDF merging.** A separate browser mode and `pypdf` backend were added so PDF and presentation inputs are never mixed in one merge.
6. **Added reverse ordering.** A control reverses the complete file sequence while individual files can still be reordered by drag-and-drop.
7. **Initially enabled slide deduplication implicitly.** This could silently remove intentionally repeated slides. Deduplication is now disabled by default and available as an explicit PowerPoint-mode checkbox/CLI option.
8. **Found slide order cannot be inferred from `slideN.xml` names.** Reordered presentations store display order through relationships in `ppt/presentation.xml`. The merger now reads that ordered relationship list and maps each slide to its actual package part. A regression test covers a reordered deck.
9. **Found media disappeared with shape-only copies.** Copying slide XML without all referenced package parts broke images and other content. The merger now recursively copies internal OPC relationship targets, rewrites relative targets, preserves source slide XML and package relationship IDs, registers cloned masters, and adds content-type entries. Package writes stream media parts rather than storing the entire output ZIP in a Python dictionary.
10. **Hardened the web upload path.** The request cap was reduced from 500 MB to 100 MB; archive entry counts, per-entry sizes, and aggregate expanded size are checked; signatures are checked; encrypted PDFs and excessive page counts are rejected; filenames do not determine saved paths; concurrent merges are serialized; download responses stream from disk; and raw exception details are no longer returned to clients.
11. **Hardened deployment defaults.** Flask debug mode is disabled. The Docker image runs as a non-root user, excludes local caches and test files from the build context, and Gunicorn has a single worker/merge slot and explicit timeouts. The Render root path was verified against the repository root rather than guessed.
12. **Fixed frontend filename injection.** Uploaded names were initially interpolated into `innerHTML`. The file list now uses DOM text nodes/textContent so filenames are displayed as text.

## Next Steps

1. Build a test corpus containing reordered/deleted slides, custom masters/themes, video/audio, chart workbooks, SmartArt, OLE objects, speaker notes, and mixed slide sizes; validate outputs in PowerPoint and LibreOffice.
2. Add an end-to-end file-integrity check for every internal OPC relationship and verify package content-type coverage before download.
3. Add a sandboxed conversion worker with CPU/memory limits and no network access for public deployments; add platform-level rate limiting/authentication where the service is exposed publicly.
4. Pin dependencies with a lock file, add CI, and use a production test matrix for supported Python/LibreOffice versions.
5. Decide whether to preserve speaker notes, support slide scaling, and offer macro-aware output. These need explicit product decisions because each changes fidelity and security tradeoffs.
