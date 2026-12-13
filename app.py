"""Browser interface for merging PowerPoint and PDF documents."""

import logging
from pathlib import Path
import struct
import tempfile
import threading
import zipfile

from flask import Flask, Response, jsonify, render_template, request
from pypdf import PdfReader
from werkzeug.utils import secure_filename

from main import merge_pdfs, merge_presentations


logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)
app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024
POWERPOINT_EXTENSIONS = {".ppt", ".pptx"}
PDF_EXTENSIONS = {".pdf"}
MAX_FILES = 80
MAX_ARCHIVE_ENTRIES = 10000
MAX_ARCHIVE_ENTRY_SIZE = 100 * 1024 * 1024
MAX_XML_ENTRY_SIZE = 25 * 1024 * 1024
MAX_ARCHIVE_EXPANDED_SIZE = 300 * 1024 * 1024
MAX_REQUEST_EXPANDED_SIZE = 500 * 1024 * 1024
MAX_REQUEST_XML_SIZE = 100 * 1024 * 1024
MAX_PDF_PAGES = 2500
MAX_REQUEST_PDF_PAGES = 10000
MERGE_LOCK = threading.Lock()
OLE_SIGNATURE = bytes.fromhex("D0CF11E0A1B11AE1")


def validate_upload(path, extension):
    """Check signatures and bound archive expansion before parsing uploaded files."""
    with path.open("rb") as file_handle:
        signature = file_handle.read(8)

    if extension == ".pdf":
        if not signature.startswith(b"%PDF-"):
            raise ValueError("A file does not have a valid PDF signature.")
        try:
            reader = PdfReader(path, strict=True)
            if reader.is_encrypted:
                raise ValueError("Encrypted PDFs are not supported.")
            if len(reader.pages) > MAX_PDF_PAGES:
                raise ValueError("A PDF contains more than the 2,500 page limit.")
        except ValueError:
            raise
        except Exception as error:
            raise ValueError("A file is not a readable PDF.") from error
        return path.stat().st_size, len(reader.pages), 0
    if extension == ".ppt":
        if signature != OLE_SIGNATURE:
            raise ValueError("A file does not have a valid legacy PowerPoint signature.")
        return path.stat().st_size, 0, 0
    if extension != ".pptx" or not zipfile.is_zipfile(path):
        raise ValueError("A file is not a valid PowerPoint document.")

    try:
        with zipfile.ZipFile(path, "r") as archive:
            entries = archive.infolist()
            if len(entries) > MAX_ARCHIVE_ENTRIES:
                raise ValueError("A presentation contains too many internal package files.")
            total_size = 0
            xml_size = 0
            for entry in entries:
                if entry.file_size > MAX_ARCHIVE_ENTRY_SIZE:
                    raise ValueError("A presentation contains an oversized internal file.")
                if entry.filename.lower().endswith((".xml", ".rels")):
                    if entry.file_size > MAX_XML_ENTRY_SIZE:
                        raise ValueError("A presentation contains an oversized XML package part.")
                    xml_size += entry.file_size
                total_size += entry.file_size
                if total_size > MAX_ARCHIVE_EXPANDED_SIZE:
                    raise ValueError("A presentation expands beyond the allowed size.")
            names = set(archive.namelist())
            if "[Content_Types].xml" not in names or "ppt/presentation.xml" not in names:
                raise ValueError("A PPTX package is missing required presentation parts.")
    except (zipfile.BadZipFile, OSError) as error:
        raise ValueError("A file is not a readable PPTX package.") from error
    return total_size, 0, xml_size


@app.get("/")
def index():
    return render_template("index.html")


@app.get("/health")
def health():
    return {"status": "ok"}


@app.post("/merge")
def merge():
    uploaded_files = request.files.getlist("files")
    if not uploaded_files or all(not item.filename for item in uploaded_files):
        return jsonify(error="Choose at least one file."), 400
    if len(uploaded_files) > MAX_FILES:
        return jsonify(error=f"Choose no more than {MAX_FILES} files per merge."), 413

    merge_type = request.form.get("type", "powerpoint")
    if merge_type not in {"powerpoint", "pdf"}:
        return jsonify(error="Select a supported merge mode."), 400
    allowed_extensions = PDF_EXTENSIONS if merge_type == "pdf" else POWERPOINT_EXTENSIONS
    extensions = [Path(item.filename or "").suffix.lower() for item in uploaded_files]
    if any(extension not in allowed_extensions for extension in extensions):
        return jsonify(error="Files must match the selected merge mode."), 400

    if not MERGE_LOCK.acquire(blocking=False):
        return jsonify(error="Another merge is in progress. Please retry shortly."), 429

    temporary_directory = tempfile.TemporaryDirectory(prefix="slidejoin-")
    cleanup_done = False
    def cleanup_request():
        nonlocal cleanup_done
        if cleanup_done:
            return
        cleanup_done = True
        try:
            temporary_directory.cleanup()
        except OSError:
            logger.exception("Temporary merge files could not be removed immediately")
        finally:
            MERGE_LOCK.release()

    try:
        working_directory = Path(temporary_directory.name)
        input_paths = []
        total_expanded_size = 0
        total_pdf_pages = 0
        total_xml_size = 0
        for index, (uploaded_file, extension) in enumerate(zip(uploaded_files, extensions)):
            safe_original_name = secure_filename(uploaded_file.filename or "")
            input_path = working_directory / f"input_{index:03d}{extension}"
            uploaded_file.save(input_path)
            expanded_size, page_count, xml_size = validate_upload(input_path, extension)
            total_expanded_size += expanded_size
            total_pdf_pages += page_count
            total_xml_size += xml_size
            if total_expanded_size > MAX_REQUEST_EXPANDED_SIZE:
                raise ValueError("The combined expanded file size exceeds the 500 MB limit.")
            if total_pdf_pages > MAX_REQUEST_PDF_PAGES:
                raise ValueError("The combined PDF page count exceeds the 10,000 page limit.")
            if total_xml_size > MAX_REQUEST_XML_SIZE:
                raise ValueError("The combined PowerPoint XML size exceeds the 100 MB limit.")
            logger.info("Accepted upload %s (%s bytes)", safe_original_name or f"input {index + 1}", input_path.stat().st_size)
            input_paths.append(input_path)

        if merge_type == "pdf":
            output_path = working_directory / "merged.pdf"
            merge_pdfs(input_paths, output_path)
            download_name = "merged.pdf"
            mimetype = "application/pdf"
        else:
            output_path = working_directory / "merged.pptx"
            deduplicate = request.form.get("deduplicate", "false").lower() == "true"
            merge_presentations(input_paths, output_path, deduplicate=deduplicate)
            download_name = "merged.pptx"
            mimetype = "application/vnd.openxmlformats-officedocument.presentationml.presentation"

        def stream_output():
            try:
                with output_path.open("rb") as output_file:
                    while chunk := output_file.read(64 * 1024):
                        yield chunk
            finally:
                cleanup_request()

        return Response(
            stream_output(),
            mimetype=mimetype,
            headers={"Content-Disposition": f'attachment; filename="{download_name}"'},
        )
    except ValueError as error:
        cleanup_request()
        logger.info("Rejected merge request: %s", error)
        return jsonify(error=str(error)), 400
    except RuntimeError as error:
        cleanup_request()
        logger.warning("Merge conversion failed: %s", error)
        return jsonify(error="PowerPoint conversion failed. Check that PowerPoint or LibreOffice is installed and retry."), 422
    except Exception:
        cleanup_request()
        logger.exception("Merge request failed")
        return jsonify(error="The files could not be merged. Check that they are valid and try again."), 500


@app.errorhandler(413)
def request_too_large(_error):
    return jsonify(error="The upload exceeds the 100 MB request limit."), 413


if __name__ == "__main__":
    app.run(debug=False, threaded=False)
