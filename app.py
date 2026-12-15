"""Browser interface for merging PowerPoint and PDF documents."""

from collections import deque
import hmac
import logging
import os
from pathlib import Path
import struct
import tempfile
import threading
import time
import zipfile
import xml.etree.ElementTree as ET

from flask import Flask, Response, jsonify, render_template, request
from pypdf import PdfReader
from werkzeug.middleware.proxy_fix import ProxyFix
from werkzeug.utils import secure_filename

from main import merge_pdfs, merge_presentations


logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)
app = Flask(__name__)


def positive_int_setting(name, default):
    raw_value = os.environ.get(name)
    if raw_value is None:
        return default
    try:
        value = int(raw_value)
    except ValueError as error:
        raise RuntimeError(f"{name} must be a positive integer.") from error
    if value < 1:
        raise RuntimeError(f"{name} must be a positive integer.")
    return value


MIB = 1024 * 1024
MAX_CONTENT_LENGTH = positive_int_setting("SLIDEJOIN_MAX_CONTENT_LENGTH", 100 * MIB)
app.config["MAX_CONTENT_LENGTH"] = MAX_CONTENT_LENGTH
POWERPOINT_EXTENSIONS = {".ppt", ".pptx"}
PDF_EXTENSIONS = {".pdf"}
MAX_FILES = positive_int_setting("SLIDEJOIN_MAX_FILES", 80)
MAX_ARCHIVE_ENTRIES = positive_int_setting("SLIDEJOIN_MAX_ARCHIVE_ENTRIES", 10000)
MAX_ARCHIVE_ENTRY_SIZE = positive_int_setting(
    "SLIDEJOIN_MAX_ARCHIVE_ENTRY_SIZE", 100 * MIB
)
MAX_XML_ENTRY_SIZE = positive_int_setting(
    "SLIDEJOIN_MAX_XML_ENTRY_SIZE", 25 * MIB
)
MAX_ARCHIVE_EXPANDED_SIZE = positive_int_setting(
    "SLIDEJOIN_MAX_ARCHIVE_EXPANDED_SIZE", 300 * MIB
)
MAX_REQUEST_EXPANDED_SIZE = positive_int_setting(
    "SLIDEJOIN_MAX_REQUEST_EXPANDED_SIZE", 500 * MIB
)
MAX_REQUEST_XML_SIZE = positive_int_setting(
    "SLIDEJOIN_MAX_REQUEST_XML_SIZE", 100 * MIB
)
MAX_PDF_PAGES = positive_int_setting("SLIDEJOIN_MAX_PDF_PAGES", 2500)
MAX_REQUEST_PDF_PAGES = positive_int_setting(
    "SLIDEJOIN_MAX_REQUEST_PDF_PAGES", 10000
)
MAX_MERGES_PER_CLIENT = positive_int_setting(
    "SLIDEJOIN_MAX_MERGES_PER_CLIENT", 5
)
MAX_MERGES_PER_MINUTE = positive_int_setting(
    "SLIDEJOIN_MAX_MERGES_PER_MINUTE", 30
)
RATE_LIMIT_WINDOW_SECONDS = positive_int_setting(
    "SLIDEJOIN_RATE_LIMIT_WINDOW_SECONDS", 60
)
MAX_RATE_LIMIT_CLIENTS = positive_int_setting(
    "SLIDEJOIN_MAX_RATE_LIMIT_CLIENTS", 4096
)
MAX_DEDUPE_REPORT_ENTRIES = positive_int_setting(
    "SLIDEJOIN_MAX_DEDUPE_REPORT_ENTRIES", 200
)
AUTH_USERNAME = os.environ.get("SLIDEJOIN_USERNAME", "slidejoin")
AUTH_PASSWORD = os.environ.get("SLIDEJOIN_PASSWORD", "")
AUTH_REQUIRED = os.environ.get("SLIDEJOIN_REQUIRE_AUTH", "").lower() == "true"
RATE_LIMIT_LOCK = threading.Lock()
MERGE_ATTEMPTS = {}
GLOBAL_MERGE_ATTEMPTS = deque()
MERGE_LOCK = threading.Lock()
OLE_SIGNATURE = bytes.fromhex("D0CF11E0A1B11AE1")
if os.environ.get("TRUST_PROXY_HEADERS", "").lower() == "true":
    app.wsgi_app = ProxyFix(app.wsgi_app, x_for=1, x_proto=1)


def validate_auth_configuration(auth_required, password):
    if auth_required and not password:
        raise RuntimeError("SLIDEJOIN_PASSWORD must be set when SLIDEJOIN_REQUIRE_AUTH is enabled.")


validate_auth_configuration(AUTH_REQUIRED, AUTH_PASSWORD)


def rate_limit_retry_after(client_address):
    now = time.monotonic()
    cutoff = now - RATE_LIMIT_WINDOW_SECONDS
    with RATE_LIMIT_LOCK:
        while GLOBAL_MERGE_ATTEMPTS and GLOBAL_MERGE_ATTEMPTS[0] <= cutoff:
            GLOBAL_MERGE_ATTEMPTS.popleft()
        for address, attempts in list(MERGE_ATTEMPTS.items()):
            while attempts and attempts[0] <= cutoff:
                attempts.popleft()
            if not attempts:
                del MERGE_ATTEMPTS[address]

        attempts = MERGE_ATTEMPTS.get(client_address, deque())
        limited_buckets = []
        if len(attempts) >= MAX_MERGES_PER_CLIENT:
            limited_buckets.append(attempts)
        if len(GLOBAL_MERGE_ATTEMPTS) >= MAX_MERGES_PER_MINUTE:
            limited_buckets.append(GLOBAL_MERGE_ATTEMPTS)
        if limited_buckets:
            oldest_attempt = min(bucket[0] for bucket in limited_buckets)
            return max(1, int(RATE_LIMIT_WINDOW_SECONDS - (now - oldest_attempt)))

        if client_address not in MERGE_ATTEMPTS and len(MERGE_ATTEMPTS) >= MAX_RATE_LIMIT_CLIENTS:
            oldest_address = min(MERGE_ATTEMPTS, key=lambda address: MERGE_ATTEMPTS[address][0])
            del MERGE_ATTEMPTS[oldest_address]
        MERGE_ATTEMPTS.setdefault(client_address, deque()).append(now)
        GLOBAL_MERGE_ATTEMPTS.append(now)
    return 0


@app.before_request
def enforce_access_and_rate_limits():
    if request.endpoint == "health":
        return None

    if AUTH_PASSWORD:
        authorization = request.authorization
        if (
            authorization is None
            or not hmac.compare_digest(
                (authorization.username or "").encode("utf-8"),
                AUTH_USERNAME.encode("utf-8"),
            )
            or not hmac.compare_digest(
                (authorization.password or "").encode("utf-8"),
                AUTH_PASSWORD.encode("utf-8"),
            )
        ):
            return Response(
                "Authentication required.",
                401,
                headers={"WWW-Authenticate": 'Basic realm="SlideJoin"'},
                mimetype="text/plain",
            )

    if request.endpoint == "merge":
        retry_after = rate_limit_retry_after(request.remote_addr or "unknown")
        if retry_after:
            response = jsonify(error="Merge rate limit exceeded. Please retry shortly.")
            response.headers["Retry-After"] = str(retry_after)
            return response, 429
    return None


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
                raise ValueError(
                    f"A PDF contains more than the {MAX_PDF_PAGES:,} page limit."
                )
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
                    try:
                        ET.fromstring(archive.read(entry))
                    except ET.ParseError as error:
                        raise ValueError("A presentation contains malformed XML.") from error
                    xml_size += entry.file_size
                total_size += entry.file_size
                if total_size > MAX_ARCHIVE_EXPANDED_SIZE:
                    raise ValueError(
                        "A presentation expands beyond the "
                        f"{MAX_ARCHIVE_EXPANDED_SIZE / MIB:g} MB limit."
                    )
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
                raise ValueError(
                    "The combined expanded file size exceeds the "
                    f"{MAX_REQUEST_EXPANDED_SIZE / MIB:g} MB limit."
                )
            if total_pdf_pages > MAX_REQUEST_PDF_PAGES:
                raise ValueError(
                    "The combined PDF page count exceeds the "
                    f"{MAX_REQUEST_PDF_PAGES:,} page limit."
                )
            if total_xml_size > MAX_REQUEST_XML_SIZE:
                raise ValueError(
                    "The combined PowerPoint XML size exceeds the "
                    f"{MAX_REQUEST_XML_SIZE / MIB:g} MB limit."
                )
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
            skipped_slides = merge_presentations(
                input_paths, output_path, deduplicate=deduplicate
            )
            download_name = "merged.pptx"
            mimetype = "application/vnd.openxmlformats-officedocument.presentationml.presentation"

        def stream_output():
            try:
                with output_path.open("rb") as output_file:
                    while chunk := output_file.read(64 * 1024):
                        yield chunk
            finally:
                cleanup_request()

        headers = {"Content-Disposition": f'attachment; filename="{download_name}"'}
        if merge_type == "powerpoint" and deduplicate and skipped_slides:
            reported_slides = skipped_slides[:MAX_DEDUPE_REPORT_ENTRIES]
            headers["X-SlideJoin-Skipped-Count"] = str(len(skipped_slides))
            headers["X-SlideJoin-Skipped-Slides"] = ",".join(
                f"{file_index}:{slide_index}"
                for file_index, slide_index in reported_slides
            )

        return Response(
            stream_output(),
            mimetype=mimetype,
            headers=headers,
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
    return jsonify(
        error=(
            "The upload exceeds the "
            f"{MAX_CONTENT_LENGTH / MIB:g} MB request limit."
        )
    ), 413


if __name__ == "__main__":
    app.run(debug=False, threaded=False)
