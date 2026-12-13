"""Explicit scope, Git-aware discovery, and atomic companion writes."""

import hashlib
import os
import subprocess
import tempfile
import unicodedata
from collections.abc import Iterable
from pathlib import Path

OUTPUT = ".pilcrow"
EXCLUDED = {OUTPUT, ".git", ".venv", "venv", "env", "node_modules", "__pycache__", ".tox", ".nox", "build", "dist"}
SUFFIXES = (".prose.md", ".meta.json")


def git(root: Path, *args: str) -> subprocess.CompletedProcess[bytes] | None:
    try:
        return subprocess.run(["git", "-C", str(root), *args], capture_output=True, check=False)
    except FileNotFoundError:
        return None


def git_output(directory: Path, *args: str) -> bytes | None:
    """Run one read-only Git command; return stdout, or None if it exited 1 with no message."""
    result = git(directory, *args)
    if result is None:
        raise ValueError("Git is not installed or not on PATH")
    if result.returncode == 0:
        return result.stdout
    message = os.fsdecode(result.stderr).strip().splitlines()
    if result.returncode == 1 and not message:
        return None
    detail = message[-1] if message else f"git {args[0]} exited with {result.returncode}"
    raise ValueError(detail.removeprefix("fatal: "))


def toplevel(directory: Path) -> Path | None:
    """The resolved top level of the work tree holding ``directory``, or None outside one."""
    result = git(directory, "rev-parse", "--show-toplevel")
    if result is None or result.returncode:
        return None
    return Path(os.fsdecode(result.stdout.strip())).resolve()


def other_root(folder: Path, top: Path) -> bool:
    """Whether ``folder`` is the top level of a work tree other than ``top``."""
    try:
        return (folder / ".git").exists() and folder.resolve() != top
    except (OSError, RuntimeError):  # RuntimeError: symlink loop before 3.13
        return False


def revision_blob(path: Path, revision: str, limit: int) -> bytes:
    """Read ``path`` as it is at ``revision`` without writing anything.

    Only read-only plumbing runs: the index, work tree and temporary directory
    are never touched. The path resolves like ``git show REV:./path``, relative
    to the current directory, from the directory ``blob_location`` picks, and
    its size is checked before it is read.
    """
    if revision.startswith("-"):
        raise ValueError('a revision must not start with "-"')
    directory, name = blob_location(path)
    return read_blob(directory, revision, name, limit)


def blob_location(path: Path) -> tuple[Path, str]:
    """The directory Git runs in to read ``path`` from history, and the path's ``/``-separated name relative to it.

    Git runs from the nearest directory on the path that exists, so a document
    whose folder was since deleted, or is left out of a sparse checkout, still
    resolves. The rest of the path is looked up in the committed tree, not the
    work tree.

    A folder on the path that is now a symlink, but sits inside the repository,
    is not followed: wherever it points, even to the top of the repository or
    outside any repository, Git runs from the folder holding the outermost such
    link and the rest of the path is looked up in the committed tree. Symlinks
    above the repository, such as macOS ``/var`` -> ``/private/var``, are
    followed, and so is a link to the top of another repository.
    """
    if not path.parents:  # "." or a filesystem root: a directory, never a committed file
        raise ValueError("expected the path of a file")
    directory = next((parent for parent in path.parents if parent.is_dir()), path.parents[-1])
    # Git would follow a folder on the path that is now a symlink, and read the history of the folder it
    # points to, or of no repository at all. Walk the path from the outside in, and stop at the first link
    # whose parent is inside a repository, unless the document's own repository starts at or below the link.
    # Git never runs through such a link. A relative path starts at the current directory.
    folders = (*reversed(directory.parents), directory)
    for index, folder in enumerate(folders):
        if not folder.is_symlink():
            continue
        top = toplevel(folder.parent)
        if top is None or any(other_root(inner, top) for inner in folders[index:]):
            continue  # above the document's repository
        directory = folder.parent
        break
    return directory, path.relative_to(directory).as_posix()


def split_range(value: str) -> tuple[str, str, bool] | None:
    """Split Git's ``A..B`` or ``A...B`` into its two sides and whether it has three dots; None if not a range.

    ``...`` is looked for first, then ``..``; Git ref names cannot contain
    ``..``, so the split is unambiguous for them. A side may be empty, which Git
    reads as ``HEAD``; the caller decides what that means.
    """
    for dots, fork in (("...", True), ("..", False)):
        old, found, new = value.partition(dots)
        if found:
            return old, new, fork
    return None


def read_blob(directory: Path, revision: str, name: str, limit: int, shown: str | None = None) -> bytes:
    """Read ``name``, a ``/``-separated path relative to ``directory``, as committed at ``revision``.

    Git runs in ``directory``, so the blob comes from the repository holding it,
    the same one a listing run there names, even when a nested repository now
    sits on the path in the work tree. Read-only plumbing only; the blob's size
    is checked against ``limit`` before it is read. Errors name the revision
    as ``shown``, if given, such as a short ID for a full one.
    """
    shown = revision if shown is None else shown
    if revision.startswith("-"):
        raise ValueError('a revision must not start with "-"')
    # Neither argument can start with "-": the revision is checked above, and the second starts with a hash.
    tree = git_output(directory, "rev-parse", "--verify", "--quiet", f"{revision}^{{tree}}")
    if tree is None:
        raise ValueError(f"unknown revision {shown!r}")
    # The tree, not the revision again, so a branch that moves meanwhile cannot mix two commits.
    blob = git_output(directory, "rev-parse", "--verify", "--quiet", f"{tree.decode('ascii').strip()}:./{name}")
    if blob is None:
        raise ValueError(f"no such file at {shown}")
    return read_object(directory, blob.decode("ascii").strip(), limit, shown)


def read_object(directory: Path, oid: str, limit: int, shown: str) -> bytes:
    """Read the blob ``oid`` from the repository holding ``directory``, checking its size against ``limit`` first.

    Read-only plumbing only. Errors name where the blob came from as ``shown``.
    """
    kind = (git_output(directory, "cat-file", "-t", oid) or b"").strip()
    if kind != b"blob":
        raise ValueError(f"not a file at {shown}")
    size = int(git_output(directory, "cat-file", "-s", oid) or b"0")
    if size > limit:
        raise ValueError(f"file is {size} bytes at {shown}; the safety limit is {limit} bytes")
    content = git_output(directory, "cat-file", "blob", oid) or b""
    if len(content) != size:
        raise ValueError(f"Git returned {len(content)} bytes for a {size}-byte file")
    return content


# The index stages of an unmerged path, and what each holds.
STAGES = {1: "base", 2: "ours", 3: "theirs"}
REGULAR = ("100644", "100755")  # Git's modes for a regular file
MODES = {"120000": "a symlink", "160000": "a submodule"}


def stage_name(stage: int) -> str:
    return f"stage {stage} ({STAGES.get(stage, 'unknown')})"


def conflict_stages(path: Path) -> tuple[Path, dict[int, tuple[str, str]]]:
    """The directory Git runs in for ``path``, and its unmerged index entries: stage -> (mode, object ID).

    One read-only index query: ``--no-optional-locks`` so the index is never
    refreshed or rewritten, and literal pathspecs so brackets or ``*`` in a name
    match only that name. The work tree is not read, so the path may be missing
    or hold conflict junk. An empty result means the path is not unmerged.
    Raises ValueError outside a repository or if Git is missing.
    """
    directory, name = blob_location(path)
    listing = git_output(directory, "--literal-pathspecs", "--no-optional-locks", "ls-files", "--unmerged", "-z",
                         "--", name)
    stages: dict[int, tuple[str, str]] = {}
    # Each record is "MODE OBJECT STAGE\tPATH", the path relative to the directory Git ran in.
    for record in (listing or b"").split(b"\0"):
        info, _, listed = record.partition(b"\t")
        if not record or os.fsdecode(listed) != name:
            continue
        mode, oid, stage = info.decode("ascii").split(" ")
        stages[int(stage)] = (mode, oid)
    return directory, stages


def conflicted(root: Path, links: list[str] | None = None) -> list[tuple[str, dict[int, tuple[str, str]]]]:
    """(path relative to ``root``, its unmerged index entries) of each eligible DOCX within ``root``, by path.

    The same read-only index query as ``conflict_stages``, run in ``root`` so
    paths are relative to it. A path whose stages are all symlinks is not a
    document: it is left out and appended to ``links``, if given. Raises
    ValueError outside a repository or if Git is missing.
    """
    listing = git_output(root, "--literal-pathspecs", "--no-optional-locks", "ls-files", "--unmerged", "-z",
                         "--", ".")
    found: dict[str, dict[int, tuple[str, str]]] = {}
    for record in (listing or b"").split(b"\0"):
        info, _, listed = record.partition(b"\t")
        if not record:
            continue
        mode, oid, stage = info.decode("ascii").split(" ")
        found.setdefault(os.fsdecode(listed), {})[int(stage)] = (mode, oid)
    result = []
    for path, stages in sorted(found.items()):
        if not eligible(Path(path)):
            continue
        if all(mode == LINK for mode, _ in stages.values()):
            if links is not None:
                links.append(path)
            continue
        result.append((path, stages))
    return result


def unmerged_problem(path: Path | str, stages: dict[int, tuple[str, str]]) -> str | None:
    """Why ``stages`` cannot be reviewed as a conflict of one document, or None if they can.

    Three stages, or two of them (modify/delete: the base and one side; add/add:
    both sides and no base), can be reviewed when every stage is a regular file.
    """
    if not stages:
        return f"{path}: not a conflicted path; the index has no unmerged entries for it"
    if len(stages) == 1:
        (only,) = stages
        lacking = " or ".join(stage_name(n) for n in STAGES if n != only)
        return (f"{path}: the index holds only {stage_name(only)}, no {lacking}; "
                "there is no other version to compare it with")
    for stage, (mode, _) in sorted(stages.items()):
        if mode not in REGULAR:
            return f"{path}: {stage_name(stage)} is {MODES.get(mode, f'mode {mode}')}, not a file"
    return None


def in_progress(directory: Path) -> tuple[str, str | None] | None:
    """The operation that left the repository holding ``directory`` with conflicts, and the short ID of the
    commit it is applying, or None when no rebase, cherry-pick, revert or merge is in progress.

    Read-only: it only resolves Git's state files and pseudo-refs.
    """
    def state(name: str) -> Path:
        found = os.fsdecode((git_output(directory, "rev-parse", "--git-path", name) or b"").strip())
        return directory / found  # an absolute path stays absolute

    def short(ref: str) -> str | None:
        found = git_output(directory, "rev-parse", "--verify", "--quiet", "--short", ref)
        return found.decode("ascii").strip() if found else None

    # rebase-apply is also git am's directory; "applying" marks am.
    apply = state("rebase-apply")
    if state("rebase-merge").is_dir() or (apply.is_dir() and not (apply / "applying").exists()):
        return "rebase", short("REBASE_HEAD")
    for kind, ref in (("cherry-pick", "CHERRY_PICK_HEAD"), ("revert", "REVERT_HEAD"), ("merge", "MERGE_HEAD")):
        found = short(ref)
        if found is not None:
            return kind, found
    return None


def resolve(root: Path, revision: str) -> str | None:
    """The full commit ID ``revision`` names, or None if it names no commit here."""
    if revision.startswith("-"):
        return None
    found = git_output(root, "rev-parse", "--verify", "--quiet", f"{revision}^{{commit}}")
    return found.decode("ascii").strip() if found else None


def merge_base(root: Path, base: str, head: str) -> str | None:
    """The full commit ID of the best common ancestor of ``base`` and ``head``, or None if they share none."""
    found = (git_output(root, "merge-base", base, head) or b"").decode("ascii").strip()
    return found or None


LINK = "120000"  # Git's mode for a symlink
ABSENT = "000000"  # Git's mode for a side with nothing at the path


def changed(root: Path, base: str, head: str | None, links: list[str] | None = None,
            ids: dict[str, str] | None = None) -> list[tuple[str, str]]:
    """(status letter, path relative to the root) of each eligible DOCX that differs, sorted by path.

    ``head`` None compares ``base`` with the work tree, where untracked documents
    that are not ignored are listed as added (A). Blobs for the listed paths are
    read with ``read_blob(root, ...)``, from the repository that listed them.

    A symlink is never a document: a side where the path is a symlink counts as
    having no document there, so a link on both sides is not listed, a file
    replaced by a link is removed (D) and a link replaced by a file is added
    (A). Each eligible path skipped on either side for being a link is appended,
    sorted, to ``links`` if given.

    If ``ids`` is given, it maps each removed (D) path to the blob ID ``base``
    holds, and with a ``head`` each added (A) path to the blob ID ``head``
    holds. A work-tree file has no blob ID until it is hashed (``blob_id``).
    """
    # --relative limits the listing to the root and prints paths relative to it; no rename
    # detection, so a renamed document is listed as removed and added. --raw gives each side's mode.
    if head is None:
        # Comparing with the work tree must not refresh the index. --no-optional-locks is not enough: git diff
        # still rewrites it when it finds files whose stat information is stale (which every unmerged entry
        # is), unless diff.autoRefreshIndex is off. Those files are listed instead, and checked below.
        output = git_output(root, "-c", "diff.autoRefreshIndex=false", "--no-optional-locks", "diff",
                            "--no-ext-diff", "--raw", "--no-abbrev", "--no-renames", "--relative", "-z", base,
                            "--", ".")
    else:
        output = git_output(root, "diff", "--no-ext-diff", "--raw", "--no-renames", "--relative", "-z",
                            base, head, "--", ".")
    fields = [os.fsdecode(f) for f in (output or b"").split(b"\0") if f]
    statuses: dict[str, str] = {}
    blobs: dict[str, tuple[str, str]] = {}
    skipped: set[str] = set()
    # Each record is ":OLDMODE NEWMODE OLDID NEWID STATUS" and then the path.
    for record, path in zip(fields[::2], fields[1::2], strict=True):
        old_mode, new_mode, old_id, new_id, status = record.removeprefix(":").split(" ")
        if (head is None and status == "M" and old_mode == new_mode and new_id.strip("0") == ""
                and eligible(Path(path)) and same_content(root, path, old_id)):
            continue  # only its stat information changed, as git diff would find when it refreshes the index
        blobs[path] = old_id, new_id
        old_link = old_mode == LINK
        # The work tree side, as Git saw it, is checked again on disk, lexically: the link itself, not its target.
        new_link = new_mode == LINK or (head is None and new_mode != ABSENT and (root / path).is_symlink())
        if not (old_link or new_link):
            statuses[path] = status[:1]
            continue
        skipped.add(path)
        if old_link and not new_link and new_mode != ABSENT:
            statuses[path] = "A"
        elif new_link and not old_link and old_mode != ABSENT:
            statuses[path] = "D"
    if head is None:
        # ls-files prints paths relative to the directory it runs in, as --relative does above.
        untracked = git_output(root, "ls-files", "-z", "--others", "--exclude-standard", "--", ".")
        for raw in (untracked or b"").split(b"\0"):
            if raw:
                path = os.fsdecode(raw)
                if (root / path).is_symlink():  # no document on the work tree side; a removed one stays removed
                    skipped.add(path)
                    continue
                # Removed from the index but still on disk: both sides exist, so it is a modification.
                statuses[path] = "M" if statuses.get(path) == "D" else "A"
    if links is not None:
        links.extend(sorted(path for path in skipped if eligible(Path(path))))
    if ids is not None:
        for path, status in statuses.items():
            if path in blobs and (status == "D" or (status == "A" and head is not None)):
                oid = blobs[path][0 if status == "D" else 1]
                if oid.strip("0"):
                    ids[path] = oid
    return sorted(((status, path) for path, status in statuses.items() if eligible(Path(path))), key=lambda p: p[1])


def staged(root: Path, links: list[str] | None = None, deleted: list[str] | None = None) -> list[tuple[str, str]]:
    """(path relative to ``root``, staged object ID) of each eligible DOCX staged within ``root``, by path.

    A DOCX is staged when the index adds or modifies it relative to ``HEAD``, or
    to nothing in a repository with no commits yet. There is no rename
    detection, so a renamed document is listed under its new path, and its old
    path is a deletion. Each DOCX the index deletes, which was a regular file in
    ``HEAD``, is not listed but appended, sorted, to ``deleted`` if given.
    Intent-to-add entries (``git add -N``) hold no content yet and are not
    listed. A path staged as a symlink is never a document: it is left out and
    appended, sorted, to ``links`` if given.
    Read-only plumbing only: the index and work tree are never read or
    refreshed. Raises ValueError outside a Git work tree or if Git is missing.
    """
    probe = git(root, "rev-parse", "--is-inside-work-tree")
    if probe is None:
        raise ValueError("Git is not installed or not on PATH")
    if probe.returncode or probe.stdout.strip() != b"true":
        raise ValueError(f"--staged reads the Git index, but {root} is not inside a Git work tree")
    # Without a commit, `diff --cached` compares the index with HEAD, or with nothing on an unborn branch.
    # --relative limits the listing to the root and prints paths relative to it, as in changed().
    output = git_output(root, "--no-optional-locks", "diff", "--cached", "--no-ext-diff", "--raw", "--no-abbrev",
                        "--no-renames", "--ita-invisible-in-index", "--relative", "-z", "--", ".")
    fields = [os.fsdecode(f) for f in (output or b"").split(b"\0") if f]
    found: list[tuple[str, str]] = []
    skipped: list[str] = []
    gone: list[str] = []
    # Each record is ":OLDMODE NEWMODE OLDID NEWID STATUS" and then the path.
    for record, path in zip(fields[::2], fields[1::2], strict=True):
        old_mode, new_mode, _, new_id, status = record.removeprefix(":").split(" ")
        if not eligible(Path(path)):
            continue
        if status[:1] == "D":
            if old_mode in REGULAR:  # a deleted symlink was never a document
                gone.append(path)
            continue
        if status[:1] not in ("A", "M", "T"):
            continue  # unmerged (U)
        if new_mode == LINK:
            skipped.append(path)
        elif new_mode in REGULAR:
            found.append((path, new_id))
    if links is not None:
        links.extend(sorted(skipped))
    if deleted is not None:
        deleted.extend(sorted(gone))
    return sorted(found)


def index_entries(root: Path, folder: str) -> list[tuple[str, str, str, str]]:
    """(path relative to ``root``, mode, object ID, stage) of each entry the index holds under ``folder``.

    Every entry counts, of any mode or stage. Read-only: ``--no-optional-locks``
    so the index is never refreshed or rewritten, and a literal pathspec.
    """
    listing = git_output(root, "--literal-pathspecs", "--no-optional-locks", "ls-files", "--stage", "-z",
                         "--", folder)
    found: list[tuple[str, str, str, str]] = []
    # Each record is "MODE OBJECT STAGE\tPATH", the path relative to the directory Git ran in.
    for record in (listing or b"").split(b"\0"):
        info, _, listed = record.partition(b"\t")
        if not record:
            continue
        mode, oid, stage = info.decode("ascii").split(" ")
        found.append((os.fsdecode(listed), mode, oid, stage))
    return found


def index_files(root: Path, folder: str) -> dict[str, str]:
    """The object ID of each regular file the index holds under ``folder``, by its path relative to ``root``.

    Only fully merged entries (stage 0) count. Read-only, as ``index_entries``.
    """
    return {path: oid for path, mode, oid, stage in index_entries(root, folder) if stage == "0" and mode in REGULAR}


def head_files(root: Path, folder: str) -> dict[str, str]:
    """The object ID of each regular file ``HEAD`` holds under ``folder``, by its path relative to ``root``.

    Empty on an unborn branch. Read-only plumbing; ``ls-tree`` takes ``folder``
    as a literal path prefix relative to ``root``, and prints paths relative to it.
    """
    if git_output(root, "rev-parse", "--verify", "--quiet", "HEAD^{commit}") is None:
        return {}
    listing = git_output(root, "ls-tree", "-r", "-z", "HEAD", "--", folder)
    found: dict[str, str] = {}
    # Each record is "MODE TYPE OBJECT\tPATH".
    for record in (listing or b"").split(b"\0"):
        info, _, listed = record.partition(b"\t")
        if not record:
            continue
        mode, _, oid = info.decode("ascii").split(" ")
        if mode in REGULAR:
            found[os.fsdecode(listed)] = oid
    return found


def holds(root: Path, oid: str | None, content: bytes) -> bool:
    """Whether the blob ``oid`` in the repository holding ``root`` is exactly ``content``; None never is.

    The size is compared first, so a blob of another size is never read.
    """
    if oid is None:
        return False
    size = int(git_output(root, "cat-file", "-s", oid) or b"-1")
    if size != len(content):
        return False
    return (git_output(root, "cat-file", "blob", oid) or b"") == content


def fold(name: str) -> str:
    """``name`` as a case-insensitive file system compares it: NFC-normalized and casefolded."""
    return unicodedata.normalize("NFC", name).casefold()


def remove_if_held(root: Path, name: str, oids: Iterable[str | None]) -> str | None:
    """Delete the work-tree file ``name``, relative to ``root``, only if every blob in ``oids`` is exactly its bytes.

    Git then still has the content, so ``git checkout`` restores it. Returns
    None once removed, else why the file was kept. A symlink, on the path or
    the file itself, or anything but a regular file, is never removed. Folders
    the removal empties are removed too, up to but not including the ``.pilcrow``
    folder holding the file.
    """
    path = root / name
    if linked(path, root):
        return "is a symlink"
    if not path.is_file():
        return "is not a regular file"
    data = path.read_bytes()
    if not all(holds(root, oid, data) for oid in dict.fromkeys(oids)):
        return "has local edits"
    path.unlink()
    top = root / OUTPUT
    for parent in path.parents:
        if parent == top or top not in parent.parents:
            break
        try:
            parent.rmdir()
        except OSError:  # not empty
            break
    return None


def same_content(root: Path, path: str, oid: str) -> bool:
    """Whether the work-tree file at ``path``, relative to ``root``, hashes to ``oid`` as Git would store it.

    A symlink or a missing or unreadable file is never the same.
    """
    return blob_id(root, path) == oid


def blob_id(root: Path, path: str) -> str | None:
    """The blob ID the work-tree file at ``path``, relative to ``root``, would have in Git, or None.

    ``hash-object`` without ``-w`` writes nothing; ``--path`` applies the
    path's attributes (line endings, filters), as the index would. A symlink
    or a missing or unreadable file has none.
    """
    source = root / path
    if source.is_symlink() or not source.is_file():
        return None
    try:
        found = git_output(root, "hash-object", f"--path={path}", "--", path)
    except ValueError:
        return None
    return (found or b"").decode("ascii").strip() or None


def blob_ids(root: Path, paths: Iterable[str]) -> dict[str, str]:
    """The blob ID of each work-tree file in ``paths``, relative to ``root``, hashed in one Git process.

    As ``blob_id``, with each path's attributes applied, but a symlink, a file
    under a linked folder, anything that is not a regular file, and a path
    that ``--stdin-paths`` cannot spell (one with a line break or starting with
    a double quote) have none. If Git fails, no path has one.
    """
    wanted = [path for path in paths if "\n" not in path and "\r" not in path and not path.startswith('"')
              and (root / path).is_file() and not linked(root / path, root)]
    if not wanted:
        return {}
    try:
        # Git reads --stdin-paths from the top of the work tree, not from the directory it runs in.
        prefix = os.fsdecode((git_output(root, "rev-parse", "--show-prefix") or b"").rstrip(b"\n"))
        listed = "".join(f"{prefix}{path}\n" for path in wanted).encode("utf-8", "surrogateescape")
        result = subprocess.run(["git", "-C", str(root), "hash-object", "--stdin-paths"], capture_output=True,
                                check=False, input=listed)
    except (FileNotFoundError, ValueError):
        return {}
    found = result.stdout.decode("ascii", "replace").split()
    if result.returncode != 0 or len(found) != len(wanted):
        return {}
    return dict(zip(wanted, found, strict=True))


def eligible(path: Path) -> bool:
    return (path.suffix.lower() == ".docx" and not path.name.startswith("~$")
            and not any(p in EXCLUDED for p in path.parts))


def no_symlinks(path: Path, root: Path) -> None:
    """Do not follow inputs or outputs outside scope through symlink components."""
    relative = path.relative_to(root)
    current = root
    for component in relative.parts:
        current = current / component
        if current.is_symlink():
            raise ValueError(f"symlink paths are not supported: {current}")


def linked(path: Path, root: Path) -> bool:
    """Whether ``path``, or a folder on it below ``root``, is a symlink, checked lexically."""
    current = root
    for component in path.relative_to(root).parts:
        current = current / component
        if current.is_symlink():
            return True
    return False


def discover(root: Path, links: list[Path] | None = None) -> list[Path]:
    """Every eligible DOCX within ``root``, sorted.

    A symlink is never a document: an eligible path that is a symlink, or sits
    under a symlinked folder, is left out and appended to ``links`` if given.
    Symlinked folders are not walked into.
    """
    probe = git(root, "rev-parse", "--is-inside-work-tree")
    has_git = any((p / ".git").exists() for p in (root, *root.parents))
    unavailable = "Git discovery unavailable in this repository; install/check Git or select explicit paths"
    if has_git and (probe is None or probe.returncode != 0):
        raise ValueError(unavailable)
    skipped: list[Path] = []
    if probe and probe.returncode == 0 and probe.stdout.strip() == b"true":
        listing = git(root, "ls-files", "-z", "--cached", "--others", "--exclude-standard", "--", ".")
        if listing is None:  # Git vanished after the probe above succeeded.
            raise ValueError(unavailable)
        if listing.returncode:
            raise ValueError("Git discovery failed: " + os.fsdecode(listing.stderr).strip())
        listed = {Path(os.fsdecode(p)) for p in listing.stdout.split(b"\0") if p}
        # Deleted tracked inputs are handled by the orphan scan, not resurrected.
        selected = []
        for path in sorted(listed):
            if not eligible(path):
                continue
            source = root / path
            if linked(source, root):
                skipped.append(source)
                continue
            try:
                source.stat()
            except FileNotFoundError:
                continue
            selected.append(source)
    else:
        selected = []
        def onerror(error: OSError) -> None:
            raise error
        for directory, dirs, files in os.walk(root, onerror=onerror, followlinks=False):
            folders = [d for d in dirs if d not in EXCLUDED]
            # A symlink to a folder is listed with the folders; one named like a document is noted too.
            skipped.extend(Path(directory) / d for d in folders if eligible(Path(d)) and (Path(directory) / d).is_symlink())
            dirs[:] = sorted(d for d in folders if not (Path(directory) / d).is_symlink())
            for name in files:
                source = Path(directory) / name
                if eligible(Path(name)):
                    (skipped if source.is_symlink() else selected).append(source)
        selected.sort(key=str)
        skipped.sort(key=str)
    if links is not None:
        links.extend(skipped)
    return selected


def tree_documents(root: Path, links: list[str] | None = None) -> dict[str, Path]:
    """Every eligible DOCX below the folder ``root``, by its ``/``-separated path relative to ``root``.

    The file system is walked even when ``root`` sits in a Git work tree, so
    ignored files count too. The scope rules are ``discover``'s without Git: Word
    lock files, ``EXCLUDED`` folders and other names are left out; only regular
    files are documents. A symlinked DOCX or folder is never followed: its
    relative path is appended to ``links``, if given. Raises OSError when a
    folder cannot be listed.
    """
    found: dict[str, Path] = {}
    skipped: list[str] = []

    def onerror(error: OSError) -> None:
        raise error

    for directory, dirs, files in os.walk(root, onerror=onerror, followlinks=False):
        folder = Path(directory)
        relative = folder.relative_to(root)
        folders = [d for d in dirs if d not in EXCLUDED]
        skipped.extend((relative / d).as_posix() for d in folders if (folder / d).is_symlink())
        dirs[:] = sorted(d for d in folders if not (folder / d).is_symlink())
        for name in files:
            path = relative / name
            if not eligible(path):
                continue
            source = folder / name
            if source.is_symlink():
                skipped.append(path.as_posix())
            elif source.is_file():
                found[path.as_posix()] = source
    if links is not None:
        links.extend(sorted(skipped))
    return found


CHUNK = 1 << 16


def same_bytes(old: Path, new: Path) -> bool:
    """Whether two files hold the same bytes: sizes first, then the bytes in chunks.

    A file that cannot be read is not the same as anything, so the caller
    reports it as changed and the read error surfaces when it is extracted.
    """
    try:
        if old.stat().st_size != new.stat().st_size:
            return False
        with old.open("rb") as first, new.open("rb") as second:
            while True:
                left, right = first.read(CHUNK), second.read(CHUNK)
                if left != right:
                    return False
                if not left:
                    return True
    except OSError:
        return False


def file_digest(path: Path) -> str | None:
    """The SHA-256 of a file's bytes, or None when it cannot be read."""
    digest = hashlib.sha256()
    try:
        with path.open("rb") as handle:
            for chunk in iter(lambda: handle.read(CHUNK), b""):
                digest.update(chunk)
    except OSError:
        return None
    return digest.hexdigest()


def compare_trees(old: Path, new: Path, links: tuple[list[str], list[str]] | None = None
                  ) -> tuple[list[tuple[str, str]], dict[str, str]]:
    """Every eligible DOCX that differs between the folders ``old`` and ``new``, as ``changed`` lists them.

    Paths are matched exactly by their ``/``-separated path relative to each
    folder, and entries come in path order: ``M`` for a path on both sides
    whose bytes differ, ``D`` for one only in ``old`` and ``A`` for one only
    in ``new``. Identical files are compared byte for byte and never read as
    documents. When there are both removed and added documents, the second
    result maps each of them to the SHA-256 of its bytes, so identical moves
    pair as renames; otherwise it is empty. Symlinks skipped on each side are
    appended to ``links``. Nothing is written. Raises OSError when a folder
    cannot be listed.
    """
    before = tree_documents(old, None if links is None else links[0])
    after = tree_documents(new, None if links is None else links[1])
    listing: list[tuple[str, str]] = []
    for path in sorted(before.keys() | after.keys()):
        if path not in after:
            listing.append(("D", path))
        elif path not in before:
            listing.append(("A", path))
        elif not same_bytes(before[path], after[path]):
            listing.append(("M", path))
    ids: dict[str, str] = {}
    if any(letter == "D" for letter, _ in listing) and any(letter == "A" for letter, _ in listing):
        for letter, path in listing:
            if letter in ("A", "D"):
                digest = file_digest((after if letter == "A" else before)[path])
                if digest is not None:
                    ids[path] = digest
    return listing, ids


def within(root: Path, path: Path) -> Path | None:
    """Return ``path`` relative to the resolved ``root``, or None if outside it.

    ``root`` is resolved, but a user's path may spell it through an alias, such
    as macOS ``/var`` -> ``/private/var`` or a Windows 8.3 short name. Only the
    ancestor that names the root itself is resolved; components inside the root
    stay lexical so ``no_symlinks`` still checks them.
    """
    try:
        return path.relative_to(root)
    except ValueError:
        pass
    for ancestor in reversed(path.parents):  # shortest first
        try:
            resolved = ancestor.resolve()
        except (OSError, RuntimeError):  # RuntimeError: symlink loop before 3.13
            continue
        if resolved == root:
            return path.relative_to(ancestor)
    return None


def select(root: Path, paths: Iterable[str], all_documents: bool, links: list[Path] | None = None) -> list[Path]:
    """The documents to process: every one ``discover`` finds, or each of ``paths``.

    With ``all_documents``, symlinks ``discover`` skipped are appended to ``links``.
    Explicit paths are not checked for symlinks here; the caller rejects them.
    """
    if all_documents:
        return discover(root, links)
    selected = []
    for raw in paths:
        path = Path(os.path.abspath(raw))  # lexical path: do not resolve a hidden symlink
        relative = within(root, path)
        if relative is None:
            raise ValueError(f"{raw}: outside --root {root}")
        if not eligible(relative):
            raise ValueError(f"{raw}: expected a DOCX outside lock/output/environment paths")
        selected.append(root / relative)
    return sorted(set(selected), key=str)


def companions(root: Path, source: Path) -> list[Path]:
    stem = root / OUTPUT / source.relative_to(root)
    return [Path(str(stem) + suffix) for suffix in SUFFIXES]


def orphaned(root: Path) -> list[Path]:
    base = root / OUTPUT
    no_symlinks(base, root)
    if not base.exists():
        return []
    result = []
    for directory, dirs, files in os.walk(base, followlinks=False):
        for name in dirs:
            no_symlinks(Path(directory) / name, root)
        for name in files:
            path = Path(directory) / name
            for suffix in SUFFIXES:
                if name.endswith(suffix):
                    source = root / str(path.relative_to(base))[:-len(suffix)]
                    if not source.exists():
                        result.append(path)
    return sorted(result, key=str)


def write_if_changed(path: Path, content: bytes, root: Path) -> bool:
    no_symlinks(path, root)
    if path.exists() and path.read_bytes() == content:
        return False
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = None
    try:
        with tempfile.NamedTemporaryFile(dir=path.parent, prefix=".pilcrow-tmp-", delete=False) as handle:
            temporary = Path(handle.name)
            handle.write(content)
            handle.flush()
            os.fsync(handle.fileno())
        os.replace(temporary, path)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)
    return True


START = b"# BEGIN Pilcrow generated review rules"
END = b"# END Pilcrow generated review rules"
TEXTCONV = b"*.[dD][oO][cC][xX] diff=pilcrow"
# "--" keeps a file name that starts with "-" from being read as an option.
TEXTCONV_CONFIG = 'git config diff.pilcrow.textconv "pilcrow textconv --"'


def rules(textconv: bool) -> bytes:
    return b"\n".join([
        START,
        b"*.[dD][oO][cC][xX] -merge",
        *([TEXTCONV] if textconv else []),
        b".pilcrow/** text eol=lf -merge",
        END,
    ]) + b"\n"


def setup(root: Path, textconv: bool = False) -> tuple[bool, bool]:
    """Write the managed block; return whether the file changed and whether it opts in to textconv.

    The textconv line is added only on request, but a block that already has it
    keeps it, so re-running a plain setup never silently drops the opt-in.
    """
    path = root / ".gitattributes"
    no_symlinks(path, root)
    old = path.read_bytes() if path.exists() else b""
    if START in old or END in old:
        if old.count(START) != 1 or old.count(END) != 1 or old.index(END) < old.index(START):
            raise ValueError("malformed Pilcrow block in .gitattributes; repair it before setup")
        start = old.index(START)
        end = old.index(END) + len(END)
        textconv = textconv or TEXTCONV in (line.strip() for line in old[start:end].splitlines())
        if old[end:end+2] == b"\r\n":
            end += 2
        elif old[end:end+1] == b"\n":
            end += 1
        new = old[:start] + rules(textconv) + old[end:]
    else:
        new = old + (b"\n" if old and not old.endswith(b"\n") else b"") + rules(textconv)
    return write_if_changed(path, new, root), textconv
