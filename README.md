# SlideJoin

SlideJoin is a small Flask app for merging PowerPoint presentations and PDFs. It has a browser UI for drag-and-drop uploads, ordering, reversing the sequence, and downloading the merged result.

## Features

- Merge `.ppt` and `.pptx` files into a `.pptx` file.
- Merge PDF files into one PDF.
- Reorder files by dragging individual items on desktop, or reverse the full order.
- Optionally skip slides with matching content fingerprints. This is off by default because automatic similarity is heuristic and can remove slides that look alike but are intentionally repeated.
- Copy slide package relationships and dependencies, including source layouts, masters, themes, images, charts, and embedded parts where those dependencies are represented in the presentation package.
- Convert legacy `.ppt` files using PowerPoint COM on Windows or LibreOffice when installed.

## Run Locally

```powershell
cd "c:\Sujith\Extra Projects\PDF+PPT merger"
python -m pip install -r requirements.lock.txt
python app.py
```

Open <http://127.0.0.1:5000>.

The local Flask server is single-threaded and runs with debug mode disabled. To stop it, focus its terminal and press `Ctrl+C`.

## Test

```powershell
python -m unittest discover -s tests -v
```

Current tests cover reordered slide relationships, internal slide links, markup-compatibility prefixes, unique master/layout IDs, sharing identical master/layout graphs, custom table-style preservation and conflict remapping, unused-master removal, mixed-size slide scaling including inherited placeholders and grouped/table/chart text metrics, speaker-note retention, Windows converter child-process cleanup, LibreOffice legacy conversion output and shared timeout budgets, deduplication reports, PDF output, malformed PPTX rejection, configurable limits, fail-closed authentication, rate limiting, encrypted PDF rejection, and single-merge concurrency behavior. GitHub Actions runs the suite on Windows, Linux, and macOS with Python 3.13.

The checked-in `requirements.lock.txt` pins the resolved dependency set for reproducible installs; `requirements.txt` records the supported direct-dependency ranges. Regenerate the cross-platform lock after changing direct dependencies with `uv pip compile --universal --generate-hashes --output-file requirements.lock.txt requirements.txt`.

## Deployment

The project includes a Dockerfile and Render blueprint. The Docker image installs LibreOffice Impress and runs as a non-root account. Docker and the Procfile share `gunicorn.conf.py`: one `gthread` worker preserves the process-local single merge slot, while `SLIDEJOIN_GUNICORN_THREADS`, `SLIDEJOIN_GUNICORN_TIMEOUT`, and `SLIDEJOIN_GUNICORN_GRACEFUL_TIMEOUT` configure the request threads and shutdown limits. Legacy `.ppt` conversion is limited to 120 seconds per file and 180 seconds total per merge; timed-out converter process trees are terminated on POSIX process groups and Windows Job Objects. The `Procfile` is for buildpack-style deployments; the Render blueprint uses Docker, so the launch definitions are alternatives.

The Render blueprint is at the repository root, so its Dockerfile and build context use the repository root directly.

Render is configured with HTTP Basic authentication using an automatically generated password, and trusts one forwarded proxy hop for client IP reporting. The app rate-limits merges to 5 requests per client and 30 total requests per minute, in addition to allowing only one merge at a time. Retrieve the generated `SLIDEJOIN_PASSWORD` from the Render service environment settings and share it only with intended users. Docker and Procfile deployments set `SLIDEJOIN_REQUIRE_AUTH=true` and fail startup if `SLIDEJOIN_PASSWORD` is missing. Direct local development with `python app.py` remains unauthenticated unless a password is configured. Configure `TRUST_PROXY_HEADERS=true` only when the app is behind exactly one trusted proxy.

Default limits are 100 MiB per request, 80 files, 10,000 archive entries, 100 MiB per archive entry, 25 MiB per XML part, 300 MiB expanded per PPTX, 500 MiB expanded per request, 100 MiB total PowerPoint XML, 2,500 PDF pages per file, and 10,000 PDF pages per request. Positive-integer environment variables can configure these caps: `SLIDEJOIN_MAX_CONTENT_LENGTH` (bytes), `SLIDEJOIN_MAX_FILES`, `SLIDEJOIN_MAX_ARCHIVE_ENTRIES`, `SLIDEJOIN_MAX_ARCHIVE_ENTRY_SIZE` (bytes), `SLIDEJOIN_MAX_XML_ENTRY_SIZE` (bytes), `SLIDEJOIN_MAX_ARCHIVE_EXPANDED_SIZE` (bytes), `SLIDEJOIN_MAX_REQUEST_EXPANDED_SIZE` (bytes), `SLIDEJOIN_MAX_REQUEST_XML_SIZE` (bytes), `SLIDEJOIN_MAX_PDF_PAGES`, and `SLIDEJOIN_MAX_REQUEST_PDF_PAGES`. Rate limits default to 5 merges per client, 30 per minute overall, a 60-second window, and 4,096 tracked clients; configure them with `SLIDEJOIN_MAX_MERGES_PER_CLIENT`, `SLIDEJOIN_MAX_MERGES_PER_MINUTE`, `SLIDEJOIN_RATE_LIMIT_WINDOW_SECONDS`, and `SLIDEJOIN_MAX_RATE_LIMIT_CLIENTS`. The duplicate-slide report cap is configurable with `SLIDEJOIN_MAX_DEDUPE_REPORT_ENTRIES` (default 200). Invalid or non-positive values fail startup.

The browser shows an indeterminate activity bar while uploading and merging; it does not report percentage completion. Requests remain synchronous, with a 429 response when the single merge slot is occupied. The output is streamed from disk; temporary files and the merge slot are released when the stream completes or is closed. Host-level CPU and memory limits cannot be imposed by a Docker image or Render blueprint field; Render's selected service plan provides those resource limits. For a local Docker run, pass runtime limits such as `--cpus=1 --memory=512m`. These controls reduce accidental or malicious resource exhaustion; they are not a substitute for network isolation or sandboxing untrusted document conversion.

## Formats and Limitations

- `.ppt` conversion requires desktop PowerPoint on Windows or LibreOffice on Linux/macOS. `.pptx` merging does not require either converter. The CI suite tests package merging and web functionality on all three operating systems; PowerPoint/LibreOffice-specific conversion needs the corresponding desktop converter installed.
- The merged output is `.pptx`; it does not preserve VBA macros. Macro-enabled files need a separate, explicit macro-aware workflow and should not be treated as ordinary `.pptx`.
- PDF merging rejects encrypted or unreadable files.
- The browser UI is responsive and can be used from a phone without installing a native app. Touch file selection, upload, merge, download, and reversing the sequence use standard browser controls; individually dragging files to reorder them is not supported on touch screens.
- Speaker notes are retained and their notes-slide relationships are rewritten to the corresponding merged slide.
- Output page size is based on the first presentation. Other slides are proportionally scaled and centered to fit that canvas without cropping. Slide geometry, inherited layout/master placeholders, table dimensions, chart/group text, font sizes, line spacing, text insets, tabs, and line widths are scaled as well. XML serialization preserves source namespace prefixes used in markup-compatibility attributes.
- The package merger copies each slide's relationship graph and shares layout/master graphs only when their package content and relationship graph match exactly. Custom table styles are merged, with conflicting style IDs remapped in the corresponding slides. Automated tests cover images, notes, and basic layout/master cases, not every PowerPoint feature. Video/audio playback, SmartArt, OLE/ActiveX, charts with embedded workbooks, comments, and cross-version PowerPoint repair behavior still need a varied real-file test corpus before claiming full fidelity.
- Deduplication is opt-in. Its fingerprint compares shape types and geometry, text, table contents, images, and basic chart series values. It cannot prove visual equivalence for all Office object types. When duplicates are skipped, the browser reports the source file and slide number (up to 200 entries).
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
11. **Hardened deployment defaults.** Flask debug mode is disabled. The Docker image runs as a non-root user, excludes local caches and test files from the build context, and Gunicorn has a single worker/merge slot and explicit timeouts. Render uses a generated Basic Auth password; merge requests are rate-limited.
12. **Fixed frontend filename injection.** Uploaded names were initially interpolated into `innerHTML`. The file list now uses DOM text nodes/textContent so filenames are displayed as text.

## Next Steps

1. Build a test corpus containing reordered/deleted slides, custom masters/themes, video/audio, chart workbooks, SmartArt, OLE objects, speaker notes, and mixed slide sizes; validate outputs in PowerPoint and LibreOffice.
2. Add an end-to-end file-integrity check for every internal OPC relationship and verify package content-type coverage before download.
3. Add a sandboxed conversion worker with no network access for public deployments, and select/monitor an appropriate host resource plan for CPU and memory limits.
