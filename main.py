"""PDF classifier and renamer for Windows (Python 3.11+; pip install pdfplumber).

Preview (default):  python main.py --source "D:/Staging" --destination "D:/Archive"
Move files:         python main.py --source ... --destination ... --apply
Keep scanning:      python main.py --source ... --destination ... --watch --apply

Folders can also come from settings.local.json beside this script (see
settings.example.json); command-line options override it. Destination defaults
to source. Only direct-child PDFs are scanned. Unknown text documents go to
Other Files; missing details and unreadable PDFs stay in staging for review.
Exit codes: 0 = clean pass/user stop, 1 = review or retry needed, 2 = startup failure.

Signed PDF bytes are preserved. Transfers create and verify new destination
files before removing originals. Logs and recovery records are kept outside the
repository, in %LOCALAPPDATA%/pdf-classifier by default (--runtime-dir).

Run only one applying worker per staging folder. The lock coordinates Python
workers under the same Windows user, not other tools or computers.

For OneDrive-synced folders add --release-to-cloud with --apply. After successful
moves, attrib +U -P asks OneDrive to free local copies; failed requests are
retried on later applying scans. Preview never runs attrib.
"""

import pdfplumber as pdfp
from pathlib import Path
import re
import hashlib
import os
import argparse
import time
import tempfile
import logging
import sys
import subprocess
import json
import shutil
from logging.handlers import RotatingFileHandler
from contextlib import contextmanager, nullcontext

SCRIPT_FOLDER = Path(__file__).resolve().parent
SETTINGS_FILE = SCRIPT_FOLDER / "settings.local.json"
# Logs and journals contain real filenames, so they live outside the repository.
RUNTIME_FOLDER = Path(os.environ.get("LOCALAPPDATA", Path.home())) / "pdf-classifier"


def has_phrase(text, phrase):
    """Tolerate capitalization and line wrapping in PDF document headings."""
    pattern = r"\s+".join(re.escape(word) for word in phrase.split())
    return re.search(pattern, text, re.IGNORECASE) is not None


def extract_change_order(pages):
    """Read job details from the form page rather than unrelated cover pages."""
    candidates = set()
    for text in pages:
        if not has_phrase(text, "Description of Change Order"):
            continue
        number = re.search(r"Job Number:[ \t]*(\d+)", text, re.IGNORECASE)
        name = re.search(
            r"Job Name:[ \t]*([^\r\n]*?)(?=[ \t]*(?:Original Contract Date|"
            r"Project Type|Address|City|Change Order Date|Processed By):|\r?$)",
            text, re.MULTILINE | re.IGNORECASE,
        )
        customer = name.group(1).strip() if name else ""
        # A colon separates the customer's name from appended project descriptions.
        customer = customer.split(":", 1)[0].strip()
        if number and customer:
            # Phase suffixes are excluded to preserve the existing naming convention.
            candidates.add((customer, number.group(1)))
    if len(candidates) != 1:
        reason = "Conflicting job details" if candidates else "Missing job name or number"
        raise ValueError(reason)
    return candidates.pop()


def safe_customer_name(name):
    """Remove characters Windows cannot store in a filename."""
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name).strip(" .")
    if not name:
        raise ValueError("Customer name has no usable characters")
    # Leave room for the job number, document label, and collision suffix.
    return name[:140].rstrip(" .")


def document_name(pages, original_name):
    """Return the destination folder and filename, without touching the PDF."""
    full_text = "\n".join(pages)
    if has_phrase(full_text, "Description of Change Order"):
        customer, number = extract_change_order(pages)
        return "Change Orders", f"{safe_customer_name(customer)}_{number}_Change Order.pdf"
    if has_phrase(full_text, "Release of Liability"):
        # The upstream flow names staged files after the full customer name.
        # Preserve underscores, which can replace invalid filename characters.
        customer = Path(original_name).stem.strip()
        # Recognize copies that were already named by an earlier flow.
        customer = re.sub(r"(?:\.pdf)?_Release of Liability$", "", customer,
                          flags=re.IGNORECASE).strip()
        if not customer or customer.casefold() == "release of liability":
            raise ValueError("Release filename is missing its customer prefix")
        return "Release of Liability", f"{safe_customer_name(customer)}_Release of Liability.pdf"
    if not full_text.strip():
        raise ValueError("No readable text; OCR or manual review required")
    return "Other Files", original_name


def available_destination(folder, filename, reserved):
    """Reserve names case-insensitively, including earlier previews in this scan."""
    names = reserved.setdefault(folder, set())
    if folder.exists():
        names.update(path.name.casefold() for path in folder.iterdir())
    candidate = folder / filename
    number = 2
    while candidate.name.casefold() in names:
        candidate = folder / f"{Path(filename).stem}_{number}.pdf"
        number += 1
    names.add(candidate.name.casefold())
    return candidate


def file_signature(path):
    """Detect files that are still being downloaded or modified."""
    stat = path.stat()
    return stat.st_size, stat.st_mtime_ns


def file_hash(path):
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def copy_verified_pdf(source, destination, expected_signature, expected_hash):
    """Create a fresh file, without preserving the old synced-file identity."""
    if file_signature(source) != expected_signature or file_hash(source) != expected_hash:
        raise OSError("Source changed before copying")
    destination.parent.mkdir(parents=True, exist_ok=True)
    # Exclusive creation refuses collisions. Do not use copy2: fresh timestamps matter.
    with destination.open("xb") as target, source.open("rb") as original:
        shutil.copyfileobj(original, target, length=1024 * 1024)
        target.flush()
        os.fsync(target.fileno())
    if file_hash(destination) != expected_hash:
        raise OSError("Destination verification failed; staging original retained")
    if file_signature(source) != expected_signature or file_hash(source) != expected_hash:
        raise OSError("Source changed while copying; staging original retained")


def transfer_record(source):
    key = hashlib.sha256(os.path.normcase(str(source.resolve())).encode()).hexdigest()
    return RUNTIME_FOLDER / "transfers" / f"{key}.json"


def finish_transfer(record, payload):
    """Resume a verified copy without uploading a second file after a restart."""
    source, destination = Path(payload["source"]), Path(payload["destination"])
    signature, fingerprint = tuple(payload["signature"]), payload["sha256"]
    if not destination.exists():
        copy_verified_pdf(source, destination, signature, fingerprint)
    if file_hash(destination) != fingerprint:
        raise ValueError("Incomplete or changed destination; original retained for review")
    if source.exists():
        if file_signature(source) != signature or file_hash(source) != fingerprint:
            raise ValueError("Staging original changed; both copies retained for review")
        # The new destination is closed and byte-for-byte verified before removal.
        source.unlink()
    record.unlink()
    logging.info("Verified transfer completed: %s", destination)


def move_pdf(source, destination, expected_signature, expected_hash):
    """Create a new destination file, then remove the verified staging original."""
    if destination.exists():
        raise FileExistsError(destination)
    record = transfer_record(source)
    if record.exists():
        raise ValueError("Pending transfer requires recovery before another copy")
    record.parent.mkdir(parents=True, exist_ok=True)
    payload = {"source": str(source.resolve()), "destination": str(destination.resolve()),
               "signature": expected_signature, "sha256": expected_hash}
    with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", suffix=".tmp",
                                     dir=record.parent, delete=False) as stream:
        json.dump(payload, stream)
        stream.flush()
        os.fsync(stream.fileno())
        temporary = Path(stream.name)
    os.replace(temporary, record)
    try:
        copy_verified_pdf(source, destination, expected_signature, expected_hash)
    except FileExistsError:
        # Another writer won the filename race; never adopt or remove its file.
        record.unlink()
        raise
    # Other failures keep the journal and original for safe recovery/manual review.
    finish_transfer(record, payload)


def recover_transfers(staging_folder):
    folder = transfer_record(staging_folder / "placeholder").parent
    if not folder.exists():
        return
    for record in folder.glob("*.json"):
        try:
            payload = json.loads(record.read_text(encoding="utf-8"))
            if Path(payload["source"]).parent != staging_folder.resolve():
                continue
            finish_transfer(record, payload)
        except Exception as error:
            logging.warning("Transfer recovery needs attention: %s (%s)", record.name, error)


def release_to_cloud(path):
    """Ask OneDrive to free the local copy; never delete the synced file."""
    if os.name != "nt":
        raise OSError("Cloud-only cleanup requires Windows")
    attrib = Path(os.environ.get("SystemRoot", "C:/Windows")) / "System32" / "attrib.exe"
    result = subprocess.run(
        [str(attrib), "+U", "-P", str(path)],
        capture_output=True, text=True, errors="replace", timeout=30,
        creationflags=subprocess.CREATE_NO_WINDOW,
    )
    if result.returncode:
        detail = (result.stderr or result.stdout).strip()
        raise OSError(f"attrib failed ({result.returncode}): {detail}")
    logging.info("Requested online-only storage: %s", path)


def cloud_release_folder():
    return RUNTIME_FOLDER / "cloud-releases"


def queue_cloud_release(source, destination, fingerprint):
    """Persist cleanup before moving, so a restart cannot lose the request."""
    folder = cloud_release_folder()
    folder.mkdir(parents=True, exist_ok=True)
    payload = {"source": str(source.resolve()), "destination": str(destination.resolve()),
               "sha256": fingerprint}
    # Publish complete JSON atomically; partial writes are never treated as work.
    with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", suffix=".tmp",
                                     dir=folder, delete=False) as stream:
        json.dump(payload, stream)
        stream.flush()
        os.fsync(stream.fileno())
        temporary = Path(stream.name)
    ticket = temporary.with_suffix(".json")
    os.replace(temporary, ticket)
    return ticket


def retry_cloud_releases():
    """Retry cleanup independently of classification, without moving files again."""
    folder = cloud_release_folder()
    if not folder.exists():
        return 0
    for ticket in folder.glob("*.json"):
        try:
            payload = json.loads(ticket.read_text(encoding="utf-8"))
            source, destination = Path(payload["source"]), Path(payload["destination"])
            if source.exists():
                # A crash before rename, or a reused staging filename: wait.
                logging.warning("Cloud cleanup waiting for source move: %s", source.name)
                continue
            if not destination.is_file():
                raise OSError("Destination is not available yet")
            if file_hash(destination) != payload["sha256"]:
                raise ValueError("Destination changed; manual cleanup review required")
            release_to_cloud(destination)
            ticket.unlink()
        except Exception as error:
            # Keep the local ticket for the next scan or process restart.
            logging.warning("Cloud cleanup pending: %s (%s)", ticket.name, error)
    return sum(1 for _ in folder.glob("*.json"))


def process_pdf(pdf_file, output_folder, reserved_names, apply=False, release_cloud=False):
    """Plan a filename first; only --apply will permit the final move."""
    if apply and transfer_record(pdf_file).exists():
        raise ValueError("Previous transfer is pending; resolve it before reprocessing")
    signature = file_signature(pdf_file)
    fingerprint = file_hash(pdf_file)
    with pdfp.open(pdf_file) as pdf:
        if not pdf.pages:
            raise ValueError("PDF has no pages")
        page_texts = [page.extract_text() or "" for page in pdf.pages]
    folder, filename = document_name(page_texts, pdf_file.name)
    destination = available_destination(output_folder / folder, filename, reserved_names)
    if file_signature(pdf_file) != signature or file_hash(pdf_file) != fingerprint:
        raise OSError("PDF changed while being read; retry after it settles")
    if apply:
        ticket = queue_cloud_release(pdf_file, destination, fingerprint) if release_cloud else None
        try:
            move_pdf(pdf_file, destination, signature, fingerprint)
        except Exception:
            if ticket and not transfer_record(pdf_file).exists():
                ticket.unlink(missing_ok=True)
            raise
    return destination


def scan_folder(staging_folder, output_folder, apply=False, settle_seconds=10, release_cloud=False):
    """Check a shared snapshot so downloads get time to finish before processing."""
    if apply:
        recover_transfers(staging_folder)
    snapshots = {}
    counts = {"processed": 0, "review": 0, "retry": 0}
    for path in sorted(staging_folder.iterdir()):
        if path.suffix.casefold() != ".pdf":
            continue
        try:
            if path.is_file():
                snapshots[path] = file_signature(path)
        except OSError:
            counts["retry"] += 1
            logging.warning("Waiting for file access: %s", path.name)
    if snapshots:
        time.sleep(settle_seconds)
    reserved_names = {}
    for path, signature in snapshots.items():
        try:
            if file_signature(path) != signature:
                raise OSError("PDF is still changing")
            destination = process_pdf(path, output_folder, reserved_names, apply, release_cloud)
            action = "Moved" if apply else "Preview"
            logging.info("%s: %s -> %s", action, path.name, destination)
            counts["processed"] += 1
        except ValueError as error:
            counts["review"] += 1
            logging.warning("Needs review: %s (%s)", path.name, error)
        except Exception as error:
            # Locked, corrupt, or partially synced files do not stop other documents.
            counts["retry"] += 1
            logging.error("Retry later: %s (%s)", path.name, error)
    if apply and release_cloud:
        # PDFs are closed and final paths are known before OneDrive frees local copies.
        counts["cloud_pending"] = retry_cloud_releases()
    logging.info("Summary: %s", counts)
    return counts


@contextmanager
def source_lock(source):
    """Allow only one applying worker for this source under the current user."""
    import msvcrt
    key = hashlib.sha256(os.path.normcase(str(source)).encode()).hexdigest()
    lock_folder = Path(tempfile.gettempdir()) / "pdf-classifier-locks"
    lock_folder.mkdir(parents=True, exist_ok=True)
    with (lock_folder / f"{key}.lock").open("a+b") as lock:
        if lock.tell() == 0:
            lock.write(b"0")
            lock.flush()
        lock.seek(0)
        try:
            msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
        except OSError as error:
            raise RuntimeError("Another worker already owns this source folder") from error
        # Closing the handle releases the lock even after exceptions or a crash.
        yield


def configure_logging():
    """Keep operational logs local and bounded; never record extracted PDF text."""
    RUNTIME_FOLDER.mkdir(parents=True, exist_ok=True)
    handlers = [RotatingFileHandler(
        RUNTIME_FOLDER / "worker.log", maxBytes=5_000_000, backupCount=3, encoding="utf-8")]
    # pythonw has no console streams; file logging must work independently.
    if sys.stderr is not None:
        handlers.append(logging.StreamHandler())
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
        handlers=handlers,
    )


def load_settings(parser):
    """Apply machine-specific defaults from an untracked settings.local.json."""
    if not SETTINGS_FILE.exists():
        return
    try:
        settings = json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
    except (OSError, ValueError) as error:
        parser.error(f"Cannot read {SETTINGS_FILE.name}: {error}")
    known = {action.dest for action in parser._actions}
    unknown = set(settings) - known
    if not isinstance(settings, dict) or unknown:
        parser.error(f"Unknown settings in {SETTINGS_FILE.name}: {sorted(unknown)}")
    parser.set_defaults(**settings)


def main():
    global RUNTIME_FOLDER
    parser = argparse.ArgumentParser(
        description="Classify and rename PDFs. Preview is the default.",
        epilog="Example: python main.py --source D:/Staging --destination D:/Archive --apply",
    )
    parser.add_argument("--source", type=Path,
                        help="Folder containing incoming PDFs (required here or in settings)")
    parser.add_argument("--destination", type=Path,
                        help="Parent of Change Orders, Release of Liability, and Other Files")
    parser.add_argument("--apply", action="store_true", help="Actually rename and move PDFs")
    parser.add_argument("--release-to-cloud", action="store_true",
                        help="With --apply, request online-only storage after moves; retry failures locally")
    parser.add_argument("--settle-seconds", type=int, default=10,
                        help="Seconds to confirm files are unchanged before reading (default: 10)")
    parser.add_argument("--watch", action="store_true", help="Keep scanning until stopped")
    parser.add_argument("--interval", type=int, default=30,
                        help="Seconds between scans in watch mode (default: 30)")
    parser.add_argument("--runtime-dir", type=Path, default=RUNTIME_FOLDER,
                        help="Folder for logs and recovery records (default: %%LOCALAPPDATA%%/pdf-classifier)")
    load_settings(parser)
    args = parser.parse_args()
    if args.source is None:
        parser.error(f"--source is required (or set \"source\" in {SETTINGS_FILE.name})")
    if args.interval < 1:
        parser.error("--interval must be at least 1")
    if args.settle_seconds < 1:
        parser.error("--settle-seconds must be at least 1")
    staging_folder = args.source.expanduser().resolve()
    output_folder = (args.destination or staging_folder).expanduser().resolve()
    if not staging_folder.is_dir():
        parser.error(f"Source folder does not exist: {staging_folder}")
    if output_folder.exists() and not output_folder.is_dir():
        parser.error("Destination must be a folder")
    RUNTIME_FOLDER = args.runtime_dir.expanduser().resolve()
    configure_logging()
    logging.info("Mode: %s | Source: %s | Destination: %s",
                 "APPLY" if args.apply else "PREVIEW", staging_folder, output_folder)
    try:
        # Preview can run alongside another worker; two applying workers cannot.
        with source_lock(staging_folder) if args.apply else nullcontext():
            while True:
                try:
                    counts = scan_folder(staging_folder, output_folder, args.apply, args.settle_seconds, args.release_to_cloud)
                except OSError:
                    if not args.watch:
                        raise
                    logging.exception("Source unavailable; retrying on the next scan")
                else:
                    if not args.watch:
                        return 1 if counts["retry"] or counts["review"] or counts.get("cloud_pending") else 0
                time.sleep(args.interval)
    except KeyboardInterrupt:
        logging.info("Stopped by user")
        return 0
    except (OSError, RuntimeError) as error:
        logging.error("Worker stopped: %s", error)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
