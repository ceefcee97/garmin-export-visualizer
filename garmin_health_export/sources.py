"""Discover Garmin JSON and stream FIT members without extracting the export."""

from collections import Counter
from contextlib import contextmanager
from dataclasses import dataclass, field
from pathlib import Path, PurePosixPath
import os
import shutil
import tempfile
import zipfile

JSON_LIMIT = 128 * 1024**2
FIT_LIMIT = 64 * 1024**2
ARCHIVE_LIMIT = 1024**3
MAX_NESTING = 8

SECTIONS = {
    "di-connect-aggregator": "daily",
    "di-connect-wellness": "sleep",
    "di-connect-metrics": "vo2",
    "di-connect-fitness": "fitness",
}


@dataclass
class Report:
    counts: Counter = field(default_factory=Counter)
    types: Counter = field(default_factory=Counter)
    notices: list[str] = field(default_factory=list)
    examples: list[str] = field(default_factory=list)

    def failed(self, item, error):
        self.counts[f"{item.kind}_errors"] += 1
        if len(self.examples) < 15:
            self.examples.append(f"{item.label} ({type(error).__name__})")


@dataclass
class Source:
    kind: str
    label: str
    size: int
    path: Path | None = None
    owner: zipfile.ZipFile | None = None
    member: zipfile.ZipInfo | None = None
    auto: bool = False

    def open(self):
        return self.owner.open(self.member) if self.owner else self.path.open("rb")


def json_kind(name):
    path = PurePosixPath(name.casefold())
    section = next((SECTIONS[p] for p in path.parts[:-1] if p in SECTIONS), None)
    patterns = {
        "daily": ("udsfile_", ".json"),
        "sleep": ("", "sleepdata.json"),
        "vo2": ("metricsmaxmetdata_", ".json"),
        "activities": ("", "summarizedactivities.json"),
        "auto": ("", "autodetectedactivity.json"),
    }
    for kind, (prefix, suffix) in patterns.items():
        if (section in (None, kind) or section == "fitness" and kind in ("activities", "auto")):
            if path.name.startswith(prefix) and path.name.endswith(suffix):
                return kind
    return None


def signature(head):
    if head.startswith((b"PK\x03\x04", b"PK\x05\x06", b"PK\x07\x08")):
        return "zip"
    if len(head) >= 12 and head[0] >= 12 and head[8:12] == b".FIT":
        return "fit"
    return None


def detect(name, open_file, probe):
    suffix = PurePosixPath(name).suffix.casefold()
    if (kind := json_kind(name)) is not None:
        return kind
    if suffix in (".zip", ".fit"):
        return suffix[1:]
    if suffix in {".xlsx", ".xlsm", ".docx", ".pptx", ".jar", ".epub"}:
        return None
    if probe or not suffix:
        with open_file() as stream:
            return signature(stream.read(12))
    return None


@contextmanager
def open_archive(source, scratch):
    if source.path:
        with zipfile.ZipFile(source.path) as archive:
            yield archive
        return
    if source.size > ARCHIVE_LIMIT:
        raise ValueError("nested ZIP size limit")
    # ZipFile needs random access. Spool the inner archive once to avoid repeated
    # decompression of the outer archive on every backward seek.
    with tempfile.SpooledTemporaryFile(max_size=8 * 1024**2, dir=scratch) as spool:
        with source.open() as stream:
            shutil.copyfileobj(stream, spool, length=1024**2)
        spool.seek(0)
        with zipfile.ZipFile(spool) as archive:
            yield archive


def ordered(name):
    lower = name.casefold()
    if "autodetectedactivity" in lower:
        return (2, lower, name)
    if "uploadedfiles" in lower:
        return (0, lower, name)
    return (1, lower, name)


def discover(root, scratch, report, excluded):
    """Yield each source while the archive that owns it is open."""
    def archive_sources(source, depth):
        if depth >= MAX_NESTING:
            report.failed(source, ValueError())
            return
        try:
            with open_archive(source, scratch) as archive:
                report.counts["archives"] += 1
                members = sorted(enumerate(archive.infolist(), 1), key=lambda pair: ordered(pair[1].filename))
                for member_index, member in members:
                    if member.is_dir():
                        continue
                    item = Source("member", "", member.file_size, owner=archive, member=member)
                    prefix = f"{source.label} / member {member_index}"
                    item.label = prefix
                    try:
                        item.kind = detect(member.filename, item.open, probe=True)
                    except (OSError, EOFError, RuntimeError, NotImplementedError, zipfile.BadZipFile) as error:
                        report.failed(item, error)
                        continue
                    item.auto = source.auto or "autodetectedactivity" in member.filename.casefold()
                    if item.kind == "zip":
                        yield from archive_sources(item, depth + 1)
                    elif item.kind:
                        yield item
        except (OSError, EOFError, RuntimeError, NotImplementedError, zipfile.BadZipFile, ValueError) as error:
            report.failed(source, error)

    def paths_under_root():
        scratch_path = Path(scratch).resolve()
        for directory, subdirs, filenames in os.walk(root):
            base = Path(directory)
            subdirs[:] = [name for name in subdirs if name not in {".venv", ".git", "__pycache__"}
                         and not (base / name).is_symlink() and (base / name).resolve() != scratch_path]
            for filename in filenames:
                path = base / filename
                if not path.is_symlink():
                    yield path

    paths = [root] if root.is_file() else sorted(paths_under_root(),
                                               key=lambda p: ordered(p.relative_to(root).as_posix()))
    for ordinal, path in enumerate(paths, 1):
        if path.resolve() in excluded:
            continue
        item = Source("file", f"Input file {ordinal}", 0, path=path)
        try:
            item.size = path.stat().st_size
            item.kind = detect(path.as_posix(), item.open, probe=True)
        except (OSError, EOFError) as error:
            report.failed(item, error)
            continue
        item.auto = "autodetectedactivity" in path.name.casefold()
        if item.kind == "zip":
            yield from archive_sources(item, 0)
        elif item.kind:
            yield item
