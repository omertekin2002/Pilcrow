"""Files that are not DOCX packages: encrypted Office files, legacy .doc, other OLE
compound files, Git LFS pointers and empty files get read errors that name them.

OLE compound files are generated here, with just a header, a FAT and a directory.
Run with ``python -m unittest discover -s tests -v`` from the project root.
"""

from __future__ import annotations

import io
import os
import random
import shutil
import struct
import subprocess
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch

from pilcrow import summary
from pilcrow.extract import OLE_SIGNATURE, extract, not_a_package

try:
    from .test_cli import PROJECT, make_docx, paragraph
    from .test_textconv import tree
except ImportError:  # discovered with -s tests: the directory itself is on sys.path
    from test_cli import PROJECT, make_docx, paragraph  # type: ignore[no-redef]
    from test_textconv import tree  # type: ignore[no-redef]

FREE, END, FAT_SECTOR = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD

ENCRYPTED = ("cannot read DOCX: it is a password-protected (encrypted) Office file; Pilcrow can't read encrypted "
             "documents. Save a copy without a password and export that")
LEGACY = ("cannot read DOCX: it is a legacy Word 97-2003 .doc file with a .docx name; save it in Word Document "
          "(.docx) format")
OLE = "cannot read DOCX: it is an OLE compound file (such as a legacy Office file), not a DOCX package"
LFS_WORK_TREE = 'cannot read DOCX: it is a Git LFS pointer, not the document; run "git lfs pull" and retry'
LFS_HISTORY = ("cannot read DOCX: it is a Git LFS pointer, not the document; Pilcrow reads committed documents "
               "without Git LFS, so documents stored in Git LFS can't be reviewed from history")
EMPTY = "cannot read DOCX: the file is empty; if it is still being saved, finish saving and retry"
NOT_ZIP = "cannot read DOCX: not a ZIP-based DOCX package; finish saving, check permissions, and retry"


def entry(name: str, kind: int, *, left: int = FREE, right: int = FREE, child: int = FREE) -> bytes:
    """One 128-byte directory entry: a storage (1), stream (2) or root (5) with sibling/child links."""
    encoded = (name + "\0").encode("utf-16-le")
    return (encoded.ljust(64, b"\0") + struct.pack("<HBB3I", len(encoded), kind, 1, left, right, child)).ljust(128, b"\0")


def header(version: int, first_directory: int, difat: list[int], first_difat: int = END, difat_sectors: int = 0) -> bytes:
    shift = 9 if version == 3 else 12
    fields = struct.pack("<8s16sHHHHH6sIIIIIIIII", OLE_SIGNATURE, bytes(16), 0x3E, version, 0xFFFE, shift, 6,
                         bytes(6), 0, len(difat), first_directory, 0, 4096, END, 0, first_difat, difat_sectors)
    return (fields + struct.pack("<109I", *difat, *[FREE] * (109 - len(difat)))).ljust(1 << shift, b"\0")


def ole_entries(entries: list[bytes], *, version: int = 3, skip: int = 0) -> bytes:
    """A minimal OLE compound file whose directory holds ``entries``.

    The FAT is sector 0; the directory starts ``skip`` empty sectors later and
    spans as many chained sectors as its entries need.
    """
    sector = 512 if version == 3 else 4096
    per_sector = sector // 128
    count = max(1, -(-len(entries) // per_sector))
    first = 1 + skip
    fat = [FREE] * (sector // 4)
    fat[0] = FAT_SECTOR
    for i in range(count):
        fat[first + i] = first + i + 1 if i < count - 1 else END
    directory = b"".join(entries).ljust(count * sector, b"\0")
    return header(version, first, [0]) + struct.pack(f"<{sector // 4}I", *fat) + bytes(skip * sector) + directory


def ole(*streams: str, version: int = 3, skip: int = 0) -> bytes:
    """A minimal OLE compound file whose root storage lists ``streams`` in its sibling tree."""
    entries = [entry("Root Entry", 5, child=1 if streams else FREE)]
    for i, name in enumerate(streams, start=1):
        entries.append(entry(name, 2, right=i + 1 if i < len(streams) else FREE))
    return ole_entries(entries, version=version, skip=skip)


def ole_with_difat() -> bytes:
    """A version 3 file whose directory is past what the header's 109 FAT locations cover, so the
    FAT sector that chains its two sectors is found through a DIFAT sector."""
    directory = 109 * 128 + 5
    data = bytearray((directory + 3) * 512)
    data[:512] = header(3, directory, list(range(2, 111)), first_difat=0, difat_sectors=1)
    # Sector 0 is the DIFAT sector: the 110th FAT sector is sector 1.
    data[512:1024] = struct.pack("<128I", 1, *[FREE] * 126, END)
    fat = [FREE] * 128
    fat[directory - 109 * 128] = directory + 1
    fat[directory + 1 - 109 * 128] = END
    data[1024:1536] = struct.pack("<128I", *fat)
    start = (directory + 1) * 512
    # Four entries fill the first directory sector; the Word stream is in the second.
    first = (entry("Root Entry", 5, child=1)
             + b"".join(entry(f"Stream{i}", 2, right=i + 2) for i in range(3)))
    data[start:start + 1024] = (first + entry("WordDocument", 2)).ljust(1024, b"\0")
    return bytes(data)


LFS_TEXT = (b"version https://git-lfs.github.com/spec/v1\n"
            b"oid sha256:4d7a214614ab2935c943f9e0ff69d22eadbb8f32b1258daaa5e2ca24d17e2393\nsize 12345\n")
ENCRYPTED_FILE = ole("\x06DataSpaces", "EncryptionInfo", "EncryptedPackage")
LEGACY_FILE = ole("\x01CompObj", "WordDocument", "1Table", "\x05SummaryInformation", "\x05DocumentSummaryInformation")
# name -> (bytes, message read from the work tree, message read from history)
CASES = {
    "encrypted.docx": (ENCRYPTED_FILE, ENCRYPTED, ENCRYPTED),
    "legacy.docx": (LEGACY_FILE, LEGACY, LEGACY),
    "other-ole.docx": (ole("Workbook"), OLE, OLE),
    "lfs.docx": (LFS_TEXT, LFS_WORK_TREE, LFS_HISTORY),
    "empty.docx": (b"", EMPTY, EMPTY),
    "random.docx": (bytes(random.Random(124).randrange(256) for _ in range(2048)), NOT_ZIP, NOT_ZIP),
}


def classify(data: bytes, committed: bool = True) -> str | None:
    problem, _ = not_a_package(io.BytesIO(data), committed)
    return problem


class DetectionTests(unittest.TestCase):
    def test_names_what_each_file_is(self) -> None:
        for name, (data, worktree, history) in CASES.items():
            with self.subTest(name=name):
                expected = None if name == "random.docx" else worktree.removeprefix("cannot read DOCX: ")
                self.assertEqual(classify(data, committed=False), expected)
                expected = None if name == "random.docx" else history.removeprefix("cannot read DOCX: ")
                self.assertEqual(classify(data, committed=True), expected)

    def test_reads_the_directory_wherever_it_is(self) -> None:
        legacy = LEGACY.removeprefix("cannot read DOCX: ")
        cases = {
            "version 4": ole("WordDocument", version=4),
            "directory after other sectors": ole("WordDocument", skip=20),
            # Five entries per 512-byte sector: the stream is in the directory's third sector.
            "chained directory": ole(*(f"Stream{i}" for i in range(10)), "WordDocument"),
            "FAT found through the DIFAT": ole_with_difat(),
        }
        for label, data in cases.items():
            with self.subTest(label=label):
                self.assertEqual(classify(data), legacy)

    def test_encrypted_wins_over_a_word_stream(self) -> None:
        self.assertEqual(classify(ole("WordDocument", "EncryptedPackage")), ENCRYPTED.removeprefix("cannot read DOCX: "))

    def test_only_streams_directly_under_the_root_storage_classify(self) -> None:
        # An Excel file with an embedded Word document holds WordDocument inside a nested storage,
        # not under the root storage, so it stays a general OLE compound file.
        embedded_word = ole_entries([
            entry("Root Entry", 5, child=1),
            entry("Workbook", 2, right=2),
            entry("MBD00000001", 1, child=3),
            entry("WordDocument", 2),
        ])
        self.assertEqual(classify(embedded_word), OLE.removeprefix("cannot read DOCX: "))
        # A storage directly under root named WordDocument is not a WordDocument stream.
        word_storage = ole_entries([
            entry("Root Entry", 5, child=1),
            entry("WordDocument", 1, right=2),
            entry("Workbook", 2),
        ])
        self.assertEqual(classify(word_storage), OLE.removeprefix("cannot read DOCX: "))
        # Sibling streams past a root-level storage (such as \x06DataSpaces) are still reached.
        past_storage = ole_entries([
            entry("Root Entry", 5, child=1),
            entry("\x06DataSpaces", 1, left=2, right=3, child=4),
            entry("EncryptionInfo", 2),
            entry("EncryptedPackage", 2),
            entry("WordDocument", 2),
        ])
        self.assertEqual(classify(past_storage), ENCRYPTED.removeprefix("cannot read DOCX: "))

    def test_hostile_and_truncated_files_fall_back(self) -> None:
        """Every truncation and many corruptions of the fixtures classify without raising."""
        ole_messages = {m.removeprefix("cannot read DOCX: ") for m in (ENCRYPTED, LEGACY, OLE)}
        fixtures = [ENCRYPTED_FILE, LEGACY_FILE, ole("WordDocument", version=4), ole("WordDocument", skip=3)]
        for data in fixtures:
            for length in range(len(data) + 1):
                problem = classify(data[:length])
                if length == 0:
                    self.assertEqual(problem, EMPTY.removeprefix("cannot read DOCX: "))
                elif length < len(OLE_SIGNATURE):
                    self.assertIsNone(problem)
                else:
                    self.assertIn(problem, ole_messages)
        # A directory that cut off early still names the file in general.
        self.assertEqual(classify(LEGACY_FILE[:1024]), OLE.removeprefix("cannot read DOCX: "))
        chooser = random.Random(124)
        for _ in range(2000):
            data = bytearray(chooser.choice(fixtures))
            for _ in range(chooser.randint(1, 8)):
                # Mostly the header and the first sectors, where the structure is.
                position = chooser.randrange(len(OLE_SIGNATURE), min(len(data), 2048))
                data[position] = chooser.randrange(256)
            self.assertIn(classify(bytes(data)), ole_messages)

    def test_a_directory_loop_stops(self) -> None:
        # Five entries force reading a second directory sector; loop sector 1 back to itself.
        data = bytearray(ole("Stream0", "Stream1", "Stream2", "Stream3", skip=0))
        struct.pack_into("<I", data, 512 + 4, 1)
        self.assertEqual(classify(bytes(data)), OLE.removeprefix("cannot read DOCX: "))
        # A cycle in the root storage's sibling tree also stops.
        sibling_loop = ole_entries([
            entry("Root Entry", 5, child=1),
            entry("First", 2, right=2),
            entry("Second", 2, left=1),
        ])
        self.assertEqual(classify(sibling_loop), OLE.removeprefix("cannot read DOCX: "))

    def test_a_readable_document_reads_the_same_from_a_file_and_from_bytes(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "report.docx"
            make_docx(path, paragraph("A sentence."))
            self.assertEqual(extract(path).outputs(), extract(path.read_bytes()).outputs())


class CommandTests(unittest.TestCase):
    """Each command reports the same named error, exits 2, prints no traceback and writes nothing."""

    def setUp(self) -> None:
        if shutil.which("git") is None:
            self.skipTest("git is not installed")
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-unreadable-")
        self.addCleanup(self.temp.cleanup)
        base = Path(self.temp.name)
        self.repo = base / "repo"
        self.repo.mkdir()
        self.output = base / "out" / "summary.md"
        self.output.parent.mkdir()
        self.env = {**os.environ, "GIT_CEILING_DIRECTORIES": str(base)}
        self.env["PYTHONPATH"] = os.pathsep.join((str(PROJECT / "src"), self.env.get("PYTHONPATH", "")))
        patcher = patch.dict(os.environ, {"GIT_CEILING_DIRECTORIES": str(base)})
        patcher.start()
        self.addCleanup(patcher.stop)
        for args in (("init", "-q", "-b", "main"), ("config", "user.name", "Pilcrow Test"),
                     ("config", "user.email", "pilcrow@example.invalid"), ("config", "commit.gpgsign", "false"),
                     ("config", "maintenance.auto", "false"), ("config", "gc.auto", "0")):
            self.git(*args)
        make_docx(self.repo / "good.docx", paragraph("A sentence."))
        for name in CASES:
            make_docx(self.repo / name, paragraph(f"Before {name}."))
        self.commit("readable")
        for name, (data, _, _) in CASES.items():
            (self.repo / name).write_bytes(data)
        self.commit("unreadable")

    def git(self, *args: str) -> str:
        result = subprocess.run(["git", *args], cwd=self.repo, env=self.env, capture_output=True, timeout=60)
        self.assertEqual(result.returncode, 0, result.stderr)
        return result.stdout.decode("utf-8")

    def commit(self, message: str) -> None:
        self.git("add", "-A")
        self.git("commit", "-q", "-m", message)

    def pilcrow(self, *args: str, writes: bool = False) -> str:
        """Run a command that must fail with exit 2 and, unless it ``writes``, write nothing; return its stderr.

        Its stdout is kept in ``self.stdout``.
        """
        before = tree(self.repo)
        result = subprocess.run([sys.executable, "-m", "pilcrow", *args], cwd=self.repo, env=self.env,
                                capture_output=True, timeout=120)
        self.assertEqual(result.returncode, 2, f"args={args!r}\nstdout={result.stdout!r}\nstderr={result.stderr!r}")
        self.assertNotIn(b"Traceback", result.stderr)
        if not writes:
            self.assertEqual(tree(self.repo), before)
        self.stdout = result.stdout.decode("utf-8")
        return result.stderr.decode("utf-8").replace("\r\n", "\n")  # Windows consoles end lines with CRLF

    def test_export_check_review_and_textconv_name_a_work_tree_file(self) -> None:
        for name, (_, worktree, _) in CASES.items():
            with self.subTest(name=name):
                for command in ("export", "check"):
                    self.assertIn(f"error: {name}: {worktree}\n", self.pilcrow(command, name, "--root", "."))
                self.assertIn(f"error: {name}: {worktree}\n", self.pilcrow("review", name, "good.docx"))
                self.assertIn(f"error: {name}: {worktree}\n", self.pilcrow("textconv", name))

    def test_export_all_reports_each_document(self) -> None:
        stderr = self.pilcrow("export", "--all", "--root", ".", writes=True)
        for name, (_, worktree, _) in CASES.items():
            self.assertIn(f"error: {name}: {worktree}\n", stderr)
        # Only the readable document has companions.
        self.assertEqual(sorted(p.name for p in (self.repo / ".pilcrow").iterdir() if p.is_file()),
                         ["good.docx.meta.json", "good.docx.prose.md"])

    def test_review_rev_names_a_committed_blob(self) -> None:
        for name, (_, worktree, history) in CASES.items():
            with self.subTest(name=name):
                stderr = self.pilcrow("review", "--rev", "HEAD", "--rev", "HEAD", name)
                self.assertIn(f"error: HEAD:{name}: {history}\n", stderr)
                # Against the work tree, the work-tree side gets the work-tree advice.
                stderr = self.pilcrow("review", "--rev", "HEAD", name)
                self.assertIn(f"error: HEAD:{name}: {history}\n", stderr)
                self.assertIn(f"error: {name}: {worktree}\n", stderr)

    def test_review_all(self) -> None:
        stderr = self.pilcrow("review", "--rev", "HEAD~1", "--rev", "HEAD", "--all")
        for name, (_, _, history) in CASES.items():
            self.assertIn(f"error: HEAD:{name}: {history}\n", stderr)
        # Every document that could not be read is also named in the report, in path order.
        self.assertEqual(self.stdout, "\n".join(f"Could not be read: HEAD:{name}: {history}\n"
                                                for name, (_, _, history) in sorted(CASES.items())))
        stderr = self.pilcrow("review", "--rev", "HEAD~1", "--all")
        for name, (_, worktree, _) in CASES.items():
            self.assertIn(f"error: {name}: {worktree}\n", stderr)
        self.assertEqual(self.stdout, "\n".join(f"Could not be read: {name}: {worktree}\n"
                                                for name, (_, worktree, _) in sorted(CASES.items())))

    def test_action_summary(self) -> None:
        printed = io.StringIO()
        with redirect_stdout(printed):
            code = summary.main(["--base=HEAD~1", f"--root={self.repo}", "--mode=full", f"--output={self.output}"])
        self.assertEqual(code, 0, printed.getvalue())
        text = self.output.read_text(encoding="utf-8")
        for name, (_, _, history) in CASES.items():
            # Markdown-escaped, like any error text in the summary.
            shown = history.replace("DOCX: ", "DOCX\\: ")
            self.assertIn(f"- `{name}` — could not be read: {shown}\n", text)


if __name__ == "__main__":
    unittest.main()
