# Pilcrow

Pilcrow makes Word text changes reviewable in GitHub Desktop. Keep editing the
`.docx`; export readable companion files and commit both through your normal Git
workflow. **The DOCX is authoritative.** The prose is a generated review artifact,
not an editable replacement or a round-trip format.

This is an independent, small Python implementation, conceptually inspired by the
companion-file approach of stet. No source or tests were copied from that project.

## Install

With Node.js 22 or newer:

```sh
npx otekin pilcrow
pilcrow --help
```

The installer installs `pilcrow-docx` from PyPI for your user account, using uv
and downloading uv and Python if needed. It supports Linux, macOS, and Windows.
If it prints a directory to add to PATH, add that directory and reopen your
terminal. Run `npx otekin pilcrow --upgrade` to update Pilcrow.

If you already use uv, you can also install directly:

```sh
uv tool install pilcrow-docx
```

### Install from source

Requires Python 3.10 or later. Git is needed for repository discovery and the Git
workflow. Word is not required to export. From this project's directory:

```sh
python -m pip install .
pilcrow --help
```

Use `python3` instead of `python` on systems where needed. A virtual environment
is recommended (`python -m venv .venv`); activate it before installing:

- macOS/Linux: `source .venv/bin/activate`
- Windows PowerShell: `.venv\Scripts\Activate.ps1`
- Windows Command Prompt: `.venv\Scripts\activate.bat`

If activation is unavailable, invoke `.venv/bin/python` or
`.venv\Scripts\python.exe` directly with `-m pip install .`, then `-m pilcrow`.
For development, see [Development](#development).

Pilcrow uses Python's ZIP reader and `defusedxml` for XML parsing. There is no Word
process, cloud service, AI connection, watcher, or background service. Extraction
never writes to the DOCX.

### Upgrading Pilcrow

Upgrade with `npx otekin pilcrow --upgrade` (or `uv tool upgrade pilcrow-docx`),
and move the pre-commit hook's `rev:` and the GitHub Action's `uses:` pin (see
[Enforce freshness](#enforce-freshness)) to the new release.

After an upgrade, `pilcrow check` may report `STALE/MISSING` for documents nobody
edited. That is expected: a release can change what Pilcrow writes for some
documents (a construct it now shows in prose, a key it now records in metadata), so
their committed companions no longer match. Run `pilcrow export` with your usual scope
(for example `pilcrow export --all`) and commit the refreshed companions; the DOCX
files themselves don't change.

[CHANGELOG.md](CHANGELOG.md) says, release by release, what changed and, under
**Upgrading**, which documents' companions each release changes. If you skip
several releases, every list between your old version and the new one applies;
one export covers them all.

## Quickstart

From a Word file already in Git to a readable review, then to a freshness gate.
Run these in your document repository; `report.docx` stands for your file.

**1. Review a committed change, with no setup.** Compare the last commit with
your working copy:

```sh
pilcrow review --rev HEAD "report.docx"
```

Without Git history, compare two files: `pilcrow review old.docx new.docx`.
Review is read-only and writes nothing, not even `.pilcrow/` companions. It exits
0 when no supported changes are found, 1 when it reports changes, and 2 on an
error. `--rev` first shipped in v0.1.8. More:
[Review a change in words](#review-a-change-in-words).

**2. Export a baseline**, then check it:

```sh
pilcrow export "report.docx" --root .
pilcrow check "report.docx" --root .
```

Confirm that `report.docx` is named in both outputs: a passing check that selected
no documents proves nothing. Commit the DOCX and its two companions under
`.pilcrow/` together. More: [Baseline, then review a change](#baseline-then-review-a-change).

**3. Review the next edit.** Save your edit in Word, export again, and read the
`.prose.md` diff in GitHub Desktop's **Changes** view or with Git (`--word-diff`
marks the changed words in each line; Git treats a run of Chinese or Japanese
text as one word, so use `--word-diff-regex=.` to mark it character by character):

```sh
pilcrow export "report.docx" --root .
git diff --word-diff -- ".pilcrow/report.docx.prose.md"
```

The Word and GitHub Desktop steps have not been tested; see
[manual validation](docs/manual-validation.md).

**4. Add a freshness gate.** A pre-commit hook or a GitHub Action runs
`pilcrow check --all` and fails on missing or stale companions. Pin the release
your `pilcrow --version` prints, as the snippets below do for the latest
release: companions exported by one release can be stale to another. In
`.pre-commit-config.yaml`:

```yaml
repos:
  - repo: https://github.com/omertekin2002/Pilcrow
    rev: v0.1.17
    hooks:
      - id: pilcrow-check
```

Or as a step in a GitHub Actions job, after `actions/checkout`:

```yaml
      - uses: omertekin2002/Pilcrow@v0.1.17
```

More, including the optional review report in the job summary:
[Enforce freshness](#enforce-freshness).

## Baseline, then review a change

In **your document repository**, choose an explicit scope. For example:

```sh
pilcrow export --all --root .
pilcrow check --all --root .
```

Or select documents (paths are relative to your current directory):

```sh
pilcrow export "report.docx" "chapters/Methods and results.docx" --root .
```

Outputs retain the complete source-relative filename:

```text
report.docx
chapters/Methods and results.docx
.pilcrow/report.docx.prose.md
.pilcrow/report.docx.meta.json
.pilcrow/chapters/Methods and results.docx.prose.md
.pilcrow/chapters/Methods and results.docx.meta.json
```

1. Export a baseline. In GitHub Desktop, review and commit the DOCX and its two
   companion files together. Do not put `.pilcrow/` in `.gitignore`.
2. Edit and save the DOCX in Word, or use a separate document-editing tool.
3. Run the same `pilcrow export` command again.
4. In Desktop's **Changes** view, select the `.prose.md` file to read the text diff;
   inspect `.meta.json` for review/coverage changes. The DOCX may still say binary
   changed. Review formatting/images in Word when relevant.
5. Commit the DOCX and both companions together through Desktop, then push and
   branch normally. Desktop's **History** view can show committed companion diffs.

Pilcrow never stages, commits, pushes, switches branches, or merges. No DOCX
text converter is installed unless you opt in (see
[readable `git diff`](#readable-git-diff-optional)). The CLI and an ordinary Git diff have been
tested; **the Microsoft Word / GitHub Desktop GUI workflow has not been tested in
this Linux environment**. See [manual validation](docs/manual-validation.md).
See an [actual generated prose and Git diff example](docs/example.md).
Old commits without companions will not gain prose diffs automatically; there is
no backfill or history rewriting. The optional `git diff` driver below can show
their prose on the command line.

## Scope and discovery

- `--root` defaults to the **current directory**, never an automatically detected
  repository top. It controls both discovery and the location of `.pilcrow/`.
  Use the same root each time. From a subdirectory, pass `--root ..` deliberately
  if the output belongs at the parent. Explicit paths remain relative to the
  current directory, not to `--root`.
- Supply paths **or** `--all`. No arguments does not silently scan the machine.
  Passing a directory as a document is an error; use `--all --root directory`.
- Inside Git, `--all` uses `git ls-files` for tracked and nonignored untracked
  files within the selected root. Tracked files remain included even if an ignore
  rule matches. An explicitly selected ignored DOCX is allowed.
- Outside Git, `--all` recursively walks the selected directory. Git ignore rules
  only apply inside a Git worktree; there is no separate ignore syntax.
- Both modes exclude Word lock files (`~$…`), `.pilcrow`, `.git`, `.venv`, `venv`,
  `env`, `node_modules`, `__pycache__`, `.tox`, `.nox`, `build`, and `dist`.
  Extension matching is case-insensitive. Unicode and spaces are supported.
- Symlink files/paths are rejected when named explicitly. `--all` (in `export`,
  `check` and `review`) skips a `*.docx` symlink, or a document under a symlinked
  folder, with a `note: skipped …` on stderr and processes the rest; the note
  does not change the exit status. Directory walking does not follow symlink
  directories. Submodule documents are not recursively discovered from the parent
  repository: select a root inside the submodule.
- `--all` reports orphan companions after source deletion/rename. Remove the old
  companion files manually if the deletion was intentional and commit those
  deletions together. Export never automatically deletes review history files,
  except `export --staged`, which removes companions of a DOCX the commit deletes,
  only when Git holds their exact bytes (see
  [Refresh on commit](#refresh-on-commit-opt-in)).
  Explicit-file mode checks only selected inputs, not unrelated orphans.

## Check before committing

```sh
pilcrow check --all --root .
```

`check` is read-only, even when files are missing. It recomputes expected prose and
metadata and compares bytes, tolerating ZIP order/compression, run boundaries,
save timestamps, and other ignored Word metadata. It does not use a DOCX-byte hash.

| Exit | Meaning |
| --- | --- |
| 0 | Successful export, or companions match the supported normalized view |
| 1 | Missing/stale companions in `check`, orphan companions in either command, or companions not yet staged in `export --staged` |
| 2 | Invalid selection, unreadable/malformed input, unsafe path, or write failure |

Errors identify the file; remaining selected documents are processed after a
per-document error. Retry after Word has finished saving if a file is temporarily
unreadable or changes during extraction. Documents stored in Git LFS must be
pulled (`git lfs pull`) before `export` or `check`, and `review --rev` cannot read
them, because it reads committed blobs without Git LFS. A fresh result means **no supported
prose/review changes detected**, never that the complete document is identical.
Warnings appear on stderr and in metadata even for fresh results. Known coverage
limitations do not themselves cause a nonzero exit.

Writes use a temporary file and atomic replacement in the destination directory.
Byte-identical outputs keep their existing modification times. Each file is
atomic, **not the whole pair or batch**: if interrupted between files, run `check`
and export again. Avoid concurrent exports into the same root.

## Enforce freshness

Pilcrow ships a [pre-commit](https://pre-commit.com) hook and a GitHub Action, so a
document repository can refuse stale companions locally and in CI. Both only run
`pilcrow check --all`: they never export, stage, or rewrite files. When either
fails, run `pilcrow export` yourself and commit the DOCX and its companions
together. A second, opt-in hook writes the companions for you at commit time; see
[Refresh on commit](#refresh-on-commit-opt-in).

Pin both to a Pilcrow release tag (see the repository's Releases). The hook and
action first shipped in v0.1.3. The snippets in this README name the latest
release when this README was published; each release updates them. Pin the same
release as your installed `pilcrow --version`, even if that differs from the
snippets: a newer release can record more in its companions, so companions
exported by one release can be stale to another.

`.pre-commit-config.yaml` in your document repository root (then run
`pre-commit install` once):

```yaml
repos:
  - repo: https://github.com/omertekin2002/Pilcrow
    rev: v0.1.17
    hooks:
      - id: pilcrow-check
```

The hook runs `pilcrow check --all --root .` from the repository root when a commit
adds or changes a DOCX or a file under `.pilcrow/`. pre-commit does not pass
deleted paths to hooks, so a commit that only deletes files (for example a DOCX
without its companions) skips the hook; the CI check below catches the resulting
orphans. To run the check on every commit instead, add `always_run: true` under
`- id: pilcrow-check`. The hook is for the pre-commit framework, run by
`git commit` once `pre-commit install` has set it up. It has not been tested with
GitHub Desktop.

`.github/workflows/pilcrow.yml` in your document repository:

```yaml
name: Pilcrow
on: [push, pull_request]
jobs:
  check:
    runs-on: ubuntu-latest
    steps:
      - uses: actions/checkout@v7
      - uses: omertekin2002/Pilcrow@v0.1.17
        with:
          root: .              # optional, default "."
          python-version: "3.12"  # optional, default "3.12"
```

The action installs Pilcrow from the tagged source into a private virtual
environment and fails with Pilcrow's exit code: 1 for missing, stale or orphan
companions, 2 for errors.

### Refresh on commit (opt-in)

The `pilcrow-export` hook exports for you when you commit, so you don't have to
remember `pilcrow export`. Add it next to, or instead of, `pilcrow-check`:

```yaml
repos:
  - repo: https://github.com/omertekin2002/Pilcrow
    rev: v0.1.17
    hooks:
      - id: pilcrow-export
```

It runs `pilcrow export --staged --root .` (added after v0.1.14;
[CHANGELOG.md](CHANGELOG.md) names the release). For each DOCX the commit adds or changes, it reads the **staged**
version, not your working copy, writes its companions under `.pilcrow/`, and
stops the commit until the index holds exactly those companions. For each DOCX
the commit deletes, including the old name of a renamed one, it removes the old
companions from disk and stops the commit until their removal is staged too. It
never stages anything itself. The loop:

1. `git commit`: the hook writes the companions and stops the commit with
   `STAGE report.docx: .pilcrow/report.docx.prose.md, .pilcrow/report.docx.meta.json; git add them and commit again`.
2. Review the companions if you like, then stage them: `git add .pilcrow`.
3. Commit again. The hook prints `FRESH` and lets the commit through.

Committing again without step 2 is refused again, even though the companions on
disk are now fresh: what counts is what you commit.

A rename (`git mv report.docx "report v2.docx"`, or a rename in your file manager
followed by `git add -A`) goes through the same loop. The first commit writes the
new companions, removes the old ones, and prints both:

```text
STAGE report v2.docx: .pilcrow/report v2.docx.prose.md, .pilcrow/report v2.docx.meta.json; git add them and commit again
REMOVE report.docx: .pilcrow/report.docx.prose.md, .pilcrow/report.docx.meta.json; git add them and commit again
```

`git add .pilcrow` stages the new companions and the removal of the old ones, and
the next commit goes through. Because both land in one commit, `git diff -M` and
GitHub show the prose companion as renamed, with your edited sentences, rather
than as one file removed and another added. A deletion (`git rm report.docx`)
works the same way, with only the `REMOVE` line; the hook runs on every commit,
so a commit that only deletes a DOCX is caught too.

The hook removes a companion only when the DOCX is gone from disk and Git holds
the companion's exact bytes, both in the last commit and in the index, so
`git checkout HEAD -- <companion>` always brings it back. Otherwise it keeps the
file, names it, and stops the commit:

- `KEEP report.docx: .pilcrow/report.docx.prose.md has local edits; delete or restore it, then commit again`:
  the companion differs from what Git holds. The same `KEEP` line names a
  companion that is untracked or a symlink.
- If you unstage a DOCX but keep it on disk (`git rm --cached report.docx`), its
  companions stay too, and the hook asks you to `git rm --cached` them as well
  (or to `git add` the DOCX back).
- A case-only rename (`Thesis.docx` to `thesis.docx`) never removes the new
  companions, which on Windows and macOS are the same files as the old ones.

What it does not do:

- It has been tested with `git commit` and pre-commit, **not with GitHub
  Desktop**.
- It only looks at DOCX files the commit adds, changes, deletes or renames.
  Orphans already in your repository from earlier commits are caught by
  `pilcrow-check` (which runs `--all`) and by the Action, not by this hook.
- `pilcrow-check` stays the read-only default, and CI should keep the Action: a
  commit made without hooks (`git commit --no-verify`, another computer, a web
  edit) is checked only there.
- If a companion already has unstaged edits of its own, pre-commit may roll back
  the hook's rewrite ("Stashed changes conflicted with hook auto-fixes"). The
  commit is still refused; stage or discard those edits and commit again. The
  same warning appears when you commit again before staging a `REMOVE`: pre-commit
  puts the removed companions back while the hook runs, then removes them again.
  Nothing is lost; `git add .pilcrow` and commit again.

`pilcrow export --staged` works the same without pre-commit. It exits 0 when every
staged DOCX has its companions staged and no deleted DOCX has companions left in
the index, 1 when any companion was written, removed or kept, or still needs
staging, and 2 on an error (an unreadable staged DOCX, or no Git repository),
after processing the other documents. `--root` limits it to staged
documents under that folder and writes under its `.pilcrow/`. It cannot be
combined with paths or `--all`.

### Review report in the job summary (optional)

The action can also write a review of each DOCX the push or pull request changed
to the workflow run's job summary, so a reviewer can see what changed without
checking the branch out. It is off by default (`summary: none`): without the
input, the action only runs the check, exactly as above. The `summary` and `base`
inputs first shipped in v0.1.8.

```yaml
    steps:
      - uses: actions/checkout@v7
        with:
          fetch-depth: 0       # the summary compares from the base's history, so fetch it
      - uses: omertekin2002/Pilcrow@v0.1.17
        with:
          summary: outline     # none (default), outline or full
          # base: <revision>   # optional; default: the pull request's base, or the push's previous commit
```

- `outline` publishes **no document text**. For each changed document it lists
  the path, its status (changed, no supported changes, added, removed, could
  not be read, or a pairing of a removed and an added document, described
  below; why a document could not be read goes only to a warning annotation)
  and the report sections that differ, each with its count of described lines
  (of moved blocks for Moved prose), such as
  `` `report.docx` — changed: Prose changed, Comments (2) ``.
- `full` publishes each changed document's complete
  [`pilcrow review --format markdown`](#review-a-change-in-words) report, comparing
  the document at the merge base of `base` and `HEAD` with `HEAD`. **The report
  includes document text (prose, comments, tracked changes, link targets), and
  anyone who can view the workflow run can read it**, which for a public repository means anyone. The summary
  repeats this warning at the top. Choose `outline` when the text must not leave
  the repository.

With `summary: full`, the optional `word-diff` input (default `false`) marks the
changed words inside a replaced sentence, as
[`pilcrow review --word-diff`](#review-a-change-in-words) does, so a one-word edit
shows as one `~ ` line instead of a whole `-` line and a whole `+` line. It
publishes no more text than `full` already does, and `outline` ignores it. The
`word-diff` input first shipped in v0.1.10.

```yaml
        with:
          summary: full
          word-diff: true      # optional, default false; only for summary: full
```

The new side is always `HEAD`, and the old side is the merge base of `base` and
`HEAD`, the commit `HEAD` forked from, as in GitHub's Files changed view. So the
summary shows what the pull request changes whether the workflow checks out the
default merge commit or the pull request's head (`ref: ${{ github.event.pull_request.head.sha }}`),
and edits made on the base branch since the fork, or commits a force-push
replaced, are not reported as the pull request's own. When `base` is an ancestor
of `HEAD`, as for the merge commit or an ordinary push, the merge base is `base`
itself; otherwise the line under the summary's title names the merge base. Only
DOCX files within `root` are listed, with the same lock-file and excluded-folder
rules as `pilcrow check --all`. A removed and an added document are paired as
`pilcrow review --rev … --all` pairs them (see **Renamed documents** under
[Review a whole branch](#review-a-whole-branch)) and shown as one entry at the
new path: the same file as
`` `b.docx` — renamed from `a.docx` (identical file) `` with no report, and a
likely rename with the evidence, as
`` `a v2.docx` — removed and added; compared as a likely rename of `a.docx` (41 of 43 distinct body lines shared): Prose changed ``
in `outline`, or as the review of the two under that heading in `full`. A
document that cannot be read for pairing stays added or removed, with a warning
annotation. Any other added or removed document has no report.

The summary step is read-only and never fails the job (only a `summary` value
other than `none`, `outline` or `full`, or a `word-diff` value other than `true`
or `false`, does): it runs even when the
check fails, and the action's outcome stays the check's. When the base is missing
(the first push of a new branch), not in the checkout (the default shallow
`fetch-depth: 1` clone), or shares no history with `HEAD` (unrelated histories,
or a shallow clone that stops before the merge base), the summary explains why
there is no review and the step adds a warning annotation. One unreadable document gets a warning while the
others are still reported. GitHub limits a job summary to 1 MiB, so once the
reports reach about 900 KB, the remaining documents are listed as `report
omitted: summary size limit`. The action's `summary-file` output is the path of
the Markdown file it wrote, for later steps that want to post or check it.

## Branches and conflicts

Opt in to conservative merge rules once, from your document repository root:

```sh
pilcrow setup --root .
```

This appends a managed block to `.gitattributes`, preserving other rules. Repeating
it is harmless. Review and commit the file through Desktop. Rules mark DOCX and
all `.pilcrow/` files `-merge` (Git's binary merge driver), and companion files as
`text eol=lf`. Both-sided modifications conflict instead of automatically merging
prose into a document that never existed. Normal one-sided changes still merge.
More-specific nested attributes can override these rules; inspect with
`git check-attr merge -- "report.docx" ".pilcrow/report.docx.prose.md"` if needed.

When branches conflict:

1. Preserve copies of both versions of the DOCX outside the conflicted path.
2. See what each side changed: `pilcrow review --conflict report.docx` reads the
   base and both sides from Git's index and lists the prose lines both sides
   changed; when one side deleted the document it shows the kept side's
   changes, and when both added it, it compares the two added versions (see
   [Review a conflicted document](#review-a-conflicted-document)).
   `pilcrow review --conflict --all` does this for every conflicted DOCX at once,
   so you need not find them with `git status` first.
   During a rebase, "ours" (stage 2) is the branch you are rebasing onto and
   "theirs" (stage 3) is your commit being replayed. Then choose the
   authoritative version or reconcile the documents manually in Word. If using
   Git commands to select a side, make sure you understand that side in the
   current merge/rebase. Pilcrow does not make this choice.
3. Put the resolved DOCX at its repository path. Regenerate its companions, even
   if Git did not flag them as conflicted. Never independently accept a merged
   prose artifact as the Word document.
4. Run `pilcrow check --all --root .`. Inspect the resulting text and Word file,
   then mark resolutions and commit using your normal Git workflow.

Git commit identity attributes a snapshot, not every contributor between saves.
For basic snapshot attribution:

```sh
git blame -- ".pilcrow/report.docx.prose.md"
```

Word tracked-change authors (included in review metadata) are separate from Git
authors. Neither proves an edit came from an AI. Companion metadata can contain
comment authors and deleted text: review it before sharing, just as you would the
DOCX. No automatic OOXML merging or sentence-lineage system is provided.

## Readable `git diff` (optional)

Git can also print a DOCX's prose itself in `git diff`, `git log -p` and
`git show`, instead of "Binary files differ". Opt in with two steps from your
document repository root:

```sh
pilcrow setup --textconv --root .
git config diff.pilcrow.textconv "pilcrow textconv --"
```

The first adds `*.[dD][oO][cC][xX] diff=pilcrow` to Pilcrow's managed block in
`.gitattributes` (commit it like the other rules); a later plain `pilcrow setup`
keeps that line. The second is a one-time, per-clone Git setting that Pilcrow
prints but never runs: Pilcrow does not edit Git config. Each collaborator who
wants the readable diff runs it in their own clone. Optionally add
`git config diff.pilcrow.cachetextconv true` so Git caches the converted text.
Until the config is set, Git treats DOCX files exactly as before. The `--`
lets file names that start with `-` convert too.

`pilcrow textconv <file>` prints exactly what the file's `.prose.md` companion
would contain and writes nothing. Coverage warnings go to stderr, so they can
appear in the terminal alongside the diff. Because Git converts each revision on
demand, this also works for history committed before you used Pilcrow, with no
companions. It shows prose only: changes recorded in `.meta.json`, such as
comments, list formats, images in groups, shapes or OLE object previews, WordArt text, form control state, dropdown
entry lists, and tracked-change authors, do not appear, so it does not replace companions,
`pilcrow check`, or review in Word. Whether
GitHub Desktop uses the driver is **untested**.

To opt out, delete the `diff=pilcrow` line from the managed block by hand, or
run `git config --unset diff.pilcrow.textconv`.

## Review a change in words

`pilcrow review OLD.docx NEW.docx` prints a plain-language report of what
changed between two DOCX files. It is read-only: it extracts both files in
memory and writes nothing (no `.pilcrow/` companions).

To review a committed change, name the revision with `--rev`, as in `git diff`:

```sh
pilcrow review --rev HEAD report.docx              # last commit → working copy
pilcrow review --rev HEAD~1 --rev HEAD report.docx # one commit → the next
pilcrow review --rev main --rev feature report.docx
pilcrow review --rev main...feature report.docx    # only what feature changed since it left main
```

With one `--rev`, the old side is `report.docx` as committed at that revision
and the new side is the file in your working copy. With two, both sides come
from Git and the working copy is not read. One `--rev` can also be a Git range,
as in `git diff` (ranges first shipped in v0.1.10): `A..B` is the
same as `--rev A --rev B`, and `A...B` compares from the merge base of `A` and
`B` to `B`, so edits made only on `A` are left out. An empty side means `HEAD`:
`main..` is `main..HEAD`, which, unlike `--rev main`, does not read the working
copy. The header names both sides, such as
`Review: HEAD~1:report.docx → report.docx`. The path is relative to the current
directory, like `git show HEAD:./report.docx`. A folder inside the repository
that was committed as a folder and is now a symlink keeps its own history:
Pilcrow reads the committed file, not whatever the link points to. The old
side is extracted from the **committed DOCX itself**, not from companions
committed with it, so it needs no `.pilcrow/` files and works for history from
before you used Pilcrow.
Pilcrow reads it with read-only Git commands (`rev-parse` and `cat-file`): it
never stages, checks out, or writes a file, not even a temporary one, and it
checks the committed file's size against the package limit before reading it.

Alternatively, let `git difftool` hand it the two versions as temporary files:

```sh
git difftool -y -x 'pilcrow review' HEAD~1 -- report.docx
```

The report starts with a unified diff of the prose (the `.prose.md` text, capped
at 2,000 lines, aligned on lines that occur once in each version, as `git diff
--patience` does, so a few edits to a long document show as just those lines), then one section per kind of review metadata that differs:
comments, tracked changes, hyperlinks, fields, images, equations and symbols,
strikethrough, superscript and subscript, charts, diagrams and embedded objects,
lists, and coverage warnings. Entries are matched by content, not by position, and described in
words, for example `~ resolved comment by Ada on "first sentence.": "Please
clarify."`, `~ link "Report": https://old.example → https://new.example`, or
`~ list 1 level 0: bullet → decimal`. An edited equation reads `~ equation 1
(word/document.xml) changed`, next to its `-`/`+` `[Math: …]` lines in the prose
diff, and a changed symbol `~ symbol 1
(word/document.xml): F061 (Symbol) → F062 (Symbol)`, next to its `α`/`β` lines; an edited chart, SmartArt
diagram, embedded object, or imported chunk reads `~ chart 1 (word/document.xml)
changed` or `~ embedded object 1 (Excel.Sheet.12, word/document.xml) changed`,
and an edited diagram node or chart label also shows as its `-`/`+` lines in the
`[Diagram]` or `[Chart]` block of the prose diff.
Striking a clause reads `+ added strikethrough: "The tenant shall pay rent
monthly."` (with `in footer` and the like outside the body), turning `10⁵` into `105`
reads `- removed superscript: "5" after "The dose is 10"`, and the same text turned
from superscript to subscript `~ "5" after "The dose is 10": superscript → subscript`;
an edit just before a superscript, or inside a struck clause, is one `~ superscript: … → …` line.
Edited image alt text reads `~ image 1 (word/document.xml) alt text: "A red cat"
→ "A blue dog"`, and edited WordArt text `~ WordArt 1 (word/document.xml):
"SALE" → "CLOSED"`.
Ticking a legacy form checkbox reads `~ field 1 (FORMCHECKBOX)
in word/document.xml: unchecked → checked`, and choosing another dropdown entry
`~ field 2 (FORMDROPDOWN) in word/document.xml: "Yes" → "No"`; the
new state also shows as the changed prose line the field sits on. A comment is called resolved, reopened,
re-anchored, or edited only when its author, text, and anchor identify exactly
one comment on each side; otherwise the report says it was removed and added.
When something changed, the coverage warnings of both files are listed once.

To paste the report into a pull request, an issue, or a chat that renders
Markdown, add `--format markdown` (the default, `--format text`, is the plain
report above). It works with both forms, `OLD NEW` and `--rev`, and says the
same things with the same exit code:

```sh
pilcrow review --format markdown --rev HEAD~1 --rev HEAD report.docx
```

For a reworded sentence and a resolved comment, it prints:

````markdown
## Review: `HEAD~1:report.docx` → `HEAD:report.docx`

### Prose

```diff
--- OLD
+++ NEW
@@ -1,4 +1,4 @@
 first sentence.
 
 Opening sentence.
-The cat sat on the mat.
+The dog sat on the mat.
```

### Comments

- `~` resolved comment by Ada on "first sentence."\: "Please clarify."

### Coverage warnings (either side)

- Comment text, authors, anchored text, replies, and resolved state are recorded; dates and rich formatting are not compared.
- Formatting and page layout are not compared; unchanged prose is not an identical document.

Only the prose and review metadata Pilcrow extracts are compared (not a complete document comparison).
````

The header becomes a heading with both sides in code spans, and the prose diff
sits unchanged in a fenced `diff` block whose fence is longer than any run of
backticks in the document. Each metadata section becomes a subheading with one
bullet per line of the text report, its `-`, `~`, or `+` marker kept in a code
span so the meaning does not depend on colour. Text from the document (comment
text, anchors, authors, link text and targets, warnings) is escaped, so it renders
literally: it cannot add headings, emphasis, links, images, HTML, or tables. A
renderer may still turn a bare URL, an `@name`, or a `#123` into a link
afterwards, as GitHub does in any comment.

For a reader who never opens a terminal, such as a co-author, a supervisor or a
client, add `--format html` (first ships in v0.1.17) and redirect the output to a
file. It prints one self-contained page you can open in any browser or attach to
an email:

```sh
pilcrow review --format html --rev HEAD~1 --rev HEAD report.docx > review.html
```

The page holds the same headings, sections, lines, warnings and closing sentence
as the Markdown report, with the same exit code and stderr. Removed, added and
changed lines keep their `-`, `+` and `~` markers and are also coloured, in light
and dark mode, and with `--word-diff` the `[-…-]` and `{+…+}` marks are struck
through and underlined. It works with `OLD NEW`, `--rev`, `--rev … --all`, two
folders (one page for all their documents), `--conflict` and `--conflict --all`
(see [Review a conflicted document](#review-a-conflicted-document)). All
document text is escaped, and the page has no scripts, loads nothing from the
network, and carries a Content-Security-Policy that forbids both.

To see which words changed inside a sentence, add `--word-diff`. It works with
both forms and every format, and changes only how the prose diff is printed:

```sh
pilcrow review --word-diff --rev HEAD report.docx
```

A replaced sentence that pairs up with its new version is printed once, after
`~ `, with removed words in `[-…-]` and added words in `{+…+}`:

```text
@@ -1,2 +1,2 @@
~ The supplier [-shall-]{+may+} deliver the goods within [-30-]{+60+} days.
 Payment is due on receipt.
```

A word is a run of letters, digits and `_`; each other character, such as
punctuation, is its own word. Chinese and Japanese put no spaces between words,
so each Han character, hiragana and katakana is its own word, and a
one-character edit marks one character: `~ 真ん中の文は[-短-]{+長+}いです。`.
Latin words and numbers inside such text stay whole, and Korean words, which are
separated by spaces, stay whole too.

Sentences pair one-to-one, in order, only inside one block of replaced lines
with as many new lines as old ones, and only when, for every pair, at least half
of the two sentences' words and punctuation match. Otherwise, and whenever a
sentence has more than 200 words (for Chinese and Japanese, about 200
characters) or already contains `[-`, `-]`, `{+` or `+}`,
the whole old and new lines are shown as `-` and `+`, exactly as without the
flag. With the flag, lines that start with a typed paragraph number (`12.`,
`2.3.`, `IV.`) are lined up as if their numbers matched, so inserting a clause
shows one added clause and each renumbered clause as `~ [-2-]{+3+}. Term.`; lines
without one line up exactly as without the flag. Dropping the added words and the brackets gives the old sentence back
exactly; dropping the removed words and the braces gives the new one. Without
`--word-diff` the report is unchanged, and the flag changes no exit code,
companion, `textconv` output, or Action job summary. The Action has its own
opt-in input for the same marks in its `full` job summary: see
[`word-diff`](#review-report-in-the-job-summary-optional).

Moving a section or paragraph shows in the prose diff as a run of `-` lines in
one place and the same lines as `+` in another. When that is unambiguous, the
report adds a **Moved prose** section right after the prose diff, one line per
moved block, with its line numbers on both sides as the diff counts them. A
block that changed on the way lists only its changed lines, indented under it,
so an edit inside a moved section is not lost among the moved lines (with
`--word-diff`, a reworded line that pairs up is one marked `~` line):

```text
Moved prose:
~ old lines 11–19 → new lines 21–29, unchanged: "# Methods" … "Methods paragraph 1 ends."
~ old lines 40–47 → new lines 8–15, 1 line changed:
  - It says thing number 4 at some length.
  + It says point number 4 at some length.
```

A block is reported only when it is anchored by at least two non-blank lines that
occur exactly once in each version, and those lines make up at least half of the
block on each side. Changed lines right before or after it that pair up with
each other as one edited line, such as a renamed heading, belong to the block. A single moved line, boilerplate that also occurs elsewhere,
and a block mostly rewritten on the way stay plain removed and added lines. The
prose diff itself, exit codes and companions are the same with or without the
section. In Markdown it is a `### Moved prose` list, each changed block's lines
in a fenced `diff` block under its item, and the Action's `outline` summary
counts the blocks, as `Moved prose (N)`, without their text.

Some edits change no visible character: a zero-width space or soft hyphen pasted
into a word, a byte order mark at the start of a paragraph, or `é` stored as `e`
plus a combining accent instead of one character. Their `-` and `+` lines look
identical, so the report (first shipped in v0.1.14) adds an **Invisible changes**
section after the prose diff, with one line per changed sentence that differs
only that way, named by its line number in the new prose:

```text
Invisible changes:
~ line 2: zero-width space (U+200B) added
```

It covers the soft hyphen (U+00AD), zero-width space (U+200B), word joiner
(U+2060), byte order mark (U+FEFF), the direction marks (U+200E, U+200F, U+061C)
and the bidirectional embedding, override and isolate controls (U+202A–U+202E,
U+2066–U+2069), and differences in Unicode normalization (`Unicode normalization
changed (the text is the same once composed)`). The zero-width non-joiner and
joiner (U+200C, U+200D) are not on the list: they change how Persian, Indic and
emoji text renders, so adding or removing one is an ordinary change. A sentence
is explained also when a paragraph was added or removed next to it, and inside
**Moved prose**; there it is matched only to the one old sentence that reads the
same, never when two sentences on either side read alike. A sentence
that also has a visible edit gets no entry, and the change still counts as one
(exit code 1). With `--word-diff`, each of these characters inside a mark is
written as its code point, so `~ It serves [-coffee-]{+cof⟨U+200B⟩fee+}.` shows
where the zero-width space went. Lookalike characters, such as a non-breaking
hyphen (U+2011) for `-` or a Cyrillic `а` for a Latin `a`, are not detected.

The report shows only what Pilcrow's extraction supports: formatting (other than
strikethrough, superscript and subscript), layout, and anything else outside the prose and `.meta.json` are not compared, so "No
supported prose or review changes detected" is not a claim that the documents
are identical. Like `textconv`, it accepts any file name, because Git passes
temporary copies. Exit codes follow `diff`: 0 when nothing supported differs,
1 when the report lists differences, and 2 when an input is missing, unreadable,
or malformed (the error names that input, such as `error: HEAD~1:report.docx: …`,
and nothing is printed on stdout). With `--rev`, that also covers running
outside a Git repository, an unknown revision, and a revision whose name starts
with `-`. A file added or deleted in the commit has no other side to compare, so
it reports an error. `git difftool` ignores the exit code unless you pass
`--trust-exit-code`.

### Review a whole branch

To review every DOCX a branch or a range of commits changed before you push,
give `--all` instead of a path (`--all` first shipped in v0.1.10).
To review your branch, the way a pull request's *Files changed* tab shows it:

```sh
pilcrow review --rev main...HEAD --all                   # only what this branch changed since it left main
pilcrow review --rev main --all                          # main → working copy
pilcrow review --rev main..feature --all --format markdown
```

It lists the changed documents with Git and prints one report per document, in
path order, each headed by its path in the repository, such as
`Review: main:docs/a.docx → docs/a.docx`. A document that was added or removed
gets a single line, `Added: docs/c.docx` or `Removed: main:docs/d.docx` (a
heading in Markdown), unless the two are paired as a rename (see **Renamed
documents** below). A symlink named `*.docx` is not a document: a side where
the path is a link counts as having none, so a link on both sides is not listed,
a document replaced by a link is removed and the reverse is added, and each such
path gets a `note: skipped …` on stderr. `--format markdown` and `--word-diff`
work as above, and `--format html` puts every document on one page.

- **One `--rev`** compares that revision with the working copy, including
  uncommitted edits. Untracked documents count as added unless Git ignores them.
  During a merge, rebase or cherry-pick that stopped with conflicts, a document
  Git left conflicted is not compared, because the working copy of a binary
  conflict holds only one side: it gets one line, `Conflicted: docs/a.docx
  (review it with pilcrow review --conflict --all)` (a list item in Markdown),
  and the exit is at least 1. Two revisions and ranges never read the index, so
  they are unaffected.
- **Two `--rev`s** compare the two revisions; the working copy is not read.
- **A range** (first shipped in v0.1.10) names both sides in
  one `--rev`, as in `git diff`: `A..B` is `--rev A --rev B`, and `A...B` is
  `--rev A --rev B --merge-base`. An empty side means `HEAD`, so `main...` is
  `main...HEAD`. A range already names both sides, so it cannot be combined
  with a second `--rev`, and `A...B` cannot be combined with `--merge-base`.
- **`--merge-base`** compares from where the branch left the first revision
  (`git merge-base REV REV2`, or `REV` and `HEAD` with one `--rev`), as
  `git diff --merge-base` does, so edits made on `main` since then are left
  out. The header names the merge-base commit.
- **`--root`** limits the review to a folder, as in `export` and `check`; the
  default is the current directory. As there, Word lock files (`~$*.docx`) and
  anything under `.pilcrow/` are skipped.

It is read-only, like the single-document form. A document that cannot be read
is an error on stderr naming its path, and the other documents are still
reported. The report names it too, at its place in path order, with the label
and reason of the error, one line per side that failed:
`Could not be read: main:docs/a.docx: cannot read DOCX: …` (a
`## Could not be read:` heading with the reason under it in Markdown, and an
entry of its own on an HTML page), so a report saved to a file or sent by email
never leaves a changed document out. It exits 2 if any revision or document could not be read, 1 if any
document changed, was added, was removed, was paired or is conflicted, and 0 otherwise. When no document
changed, it prints `No DOCX documents changed.` and exits 0.

**Renamed documents.** Git lists a renamed document as removed and added, and
its own rename detection can't be trusted for DOCX: it compares whole packages,
where the styles and theme of a shared template outweigh the text, so it pairs
unrelated documents built from one template. Pilcrow pairs a removed and an
added document itself, and prints the pair once, at the new path's place in the
listing:

- **The same file** (the same Git blob, and no other removed or added document
  with it) prints one line and no report, with exit 1:
  `Renamed: main:docs/a.docx → docs/b.docx (identical file)`.
- **Otherwise, a likely rename** is an inference from the body prose: the
  distinct non-blank lines of each document's body, leaving out header and
  footer blocks and lines that only open or close a block. The pair needs at
  least 2 lines in common; a character-weighted similarity (the characters of
  the shared lines over those of all lines) of at least 0.6; each document must
  be the other's single best match, ahead of the runner-up for either one by at
  least 0.15. It is then reviewed like a changed document, under a header that
  states the evidence and never calls it a rename:
  `Review: main:docs/a.docx → docs/a v2.docx (removed and added; compared as a likely rename: 41 of 43 distinct body lines shared)`.
  The exit is at least 1, since the path changed.
- **Nothing else is paired:** a copy (two added documents for one removed),
  near-equal candidates, documents that share only a title line or their
  headers and footers, or any comparison when more than 50 removed or more than
  50 added documents are left after matching identical files. A document that
  the comparison reads but cannot read stays added or removed, with a `note: …`
  on stderr; it does not make the exit 2.
- **`--no-renames`** turns pairing off and lists both documents as removed and
  added, as v0.1.14 and earlier do. It needs `--rev … --all` (added after
  v0.1.14) or two folders (see below).

In CI, the GitHub Action can publish these reports for every changed document in
the job summary; see [Review report in the job summary](#review-report-in-the-job-summary-optional).

### Review two folders (no Git needed)

If your versions live in folders rather than in Git, such as a backup from last
month next to today's copy, give `review` two folders (first ships in v0.1.17):

```sh
pilcrow review backup-2026-11 current
pilcrow review --format markdown backup-2026-11 current
pilcrow review --format html backup-2026-11 current > review.html
```

It reviews every DOCX that differs between the two folders, as `--all` does for
a branch: one report per changed document, in path order, each named by its
folder as you typed it and its path inside, such as
`Review: backup-2026-11/contracts/a.docx → current/contracts/a.docx`. A document
in only one folder is one `Added:` or `Removed:` line, and **renamed documents**
are paired as above, so a file moved with the same bytes is one `Renamed:` line
and a moved and edited one is compared as a likely rename (`--no-renames` turns
that off). Documents are matched by their exact path, and only those whose bytes
differ are read as documents; identical files are compared byte for byte and
never extracted. Word lock
files (`~$*.docx`), `.pilcrow/`, `.git/` and the other excluded folders are left
out, symlinks are skipped with a `note: skipped …` on stderr and never followed,
and Git is not used, even when the folders sit in a repository. It is read-only,
with the same exit codes as `--all`, and a document that cannot be read is an
error on stderr and a `Could not be read:` entry in the report, as there. The two folders must be different and
neither may contain the other, and `--rev`, `--all`, `--conflict`,
`--merge-base` and `--root` don't apply.

### Review a conflicted document

When both branches edit one document, the `-merge` rule from `pilcrow setup`
makes Git stop with a binary conflict. To see what each side changed from their
common base (`--conflict` first shipped in v0.1.14):

```sh
git merge feature                      # CONFLICT (content): Merge conflict in report.docx
pilcrow review --conflict report.docx
pilcrow review --conflict --format markdown --word-diff report.docx
pilcrow review --conflict --all        # every conflicted DOCX
```

It reads the three versions Git keeps in the index for a conflicted path: stage
1 (the base), stage 2 (ours) and stage 3 (theirs), with the same read-only Git
commands and size limit as `--rev`. The copy in your working folder is not read,
so it works even when that file is missing or holds conflict junk. The report
starts with the path, the stages, and the operation in progress, if any:

```text
Conflict: report.docx (stage 1: base, stage 2: ours, stage 3: theirs)
Operation: merge MERGE_HEAD 1a2b3c4; ours (stage 2) is HEAD, theirs (stage 3) is the branch being merged

Both sides changed:
~ base line 1:
  base: The supplier shall deliver the goods within 30 days.
  ours: The supplier shall deliver the goods within 60 days.
  theirs: The supplier may deliver the goods within 30 days.

Only the prose and review metadata Pilcrow extracts are compared (not a complete document comparison).

Ours (base → stage 2): report.docx

Prose:
…
```

**Both sides changed** lists each range of base prose lines that both sides
changed, with the base, ours and theirs lines; an insertion at the same base
position, or right next to the other side's change, counts. A line follows
naming the review metadata sections both sides changed, such as
`Review metadata changed on both sides: Comments, Images`. When no prose line
overlaps, it says `No prose line was changed on both sides.` This is not a claim
that the rest merges cleanly: each side's own changes can still contradict the
other's, and formatting and layout are not compared. Then come two ordinary
reports, `Ours (base → stage 2)` and `Theirs (base → stage 3)`, the same as
`pilcrow review` prints for those versions; `--format markdown` and
`--word-diff` apply to both.

Which side is "ours" depends on the operation, so the header names it:

- **merge**: ours is `HEAD`, theirs is the branch being merged.
- **rebase**: ours is the branch you are rebasing onto, and theirs is your
  commit being replayed, the reverse of what the names suggest.
- **cherry-pick**: the base is the picked commit's parent, not the merge base,
  and theirs is the picked commit.
- **revert**: the base is the commit being reverted, and theirs is its parent.

When one side deleted the document and the other changed it (modify/delete),
the index holds only the base and the side that kept it. The report names the
side that deleted it, then prints that kept side's ordinary report against the
base, so you can decide whether its edits are worth keeping before accepting the
deletion:

```text
Conflict: report.docx (stage 1: base, stage 2: ours)
Operation: merge MERGE_HEAD 1a2b3c4; ours (stage 2) is HEAD, theirs (stage 3) is the branch being merged

Theirs (stage 3) deleted the document; ours (stage 2) changed it.
Only the prose and review metadata Pilcrow extracts are compared (not a complete document comparison).

Ours (base → stage 2): report.docx

Prose:
…
```

During a rebase the roles invert as above: when the branch you are rebasing
onto deleted the document, the report says `Ours (stage 2) deleted the
document; theirs (stage 3) changed it.` and prints `Theirs (base → stage 3)`.

When both branches added a document at the same path (add/add), there is no
base (no stage 1), so the report compares the two added versions directly:

```text
Conflict: report.docx (stage 2: ours, stage 3: theirs)
Operation: merge MERGE_HEAD 1a2b3c4; ours (stage 2) is HEAD, theirs (stage 3) is the branch being merged

Both sides added the document and there is no common base (no stage 1), so ours is compared with theirs directly.
Only the prose and review metadata Pilcrow extracts are compared (not a complete document comparison).

Ours → theirs (stage 2 → stage 3): report.docx

Prose:
…
```

`--format markdown` and `--word-diff` apply to these reports too. So does
`--format html` (first ships in v0.1.17), for a co-author who should see what
each of you changed without a terminal:

```sh
pilcrow review --conflict --format html report.docx > conflict.html
```

The page holds what the Markdown report holds: the stages and operation, the
lines both sides changed (or the sentence saying none were), the review metadata
both sides changed, and each side's report in its own box under the conflict.
With `--conflict --all`, every conflicted document goes on one page, in path
order; when none is conflicted the page says `No conflicted DOCX documents.`, and
a document that could not be reviewed gets an entry of its own naming it and
why, with the errors on stderr as always.

It exits 1 when a report shows a change or one side deleted the document, 0
when nothing changed (all three stages, or an add/add whose two versions have
the same prose and review metadata), and 2 when the path is not conflicted, is
not in a Git repository, only one stage is left (there is nothing to compare it
with), a stage is not a regular file (a symlink or submodule), or a stage cannot
be read (for example a Git LFS pointer); an exit of 2 prints no report. Rename
conflicts are not paired: only the stages Git leaves at the path you name are
read. `--conflict` takes one path and cannot be combined with `--rev`,
`--merge-base`, `--no-renames` or `--root`. It writes nothing and does not resolve the conflict.

To review every conflicted document at once, give `--all` instead of a path
(`--conflict --all` also first shipped in v0.1.14):

```sh
pilcrow review --conflict --all
pilcrow review --conflict --all --root docs --format markdown
```

It lists the DOCX files with unmerged entries in Git's index within `--root`
(the default is the current directory), with the same read-only index query,
and prints each one's report exactly as `--conflict PATH` does, in path order,
named by its path in the repository and separated by a blank line. As in
`review --all`, Word lock files (`~$*.docx`) and anything under `.pilcrow/`
are skipped (conflicted companions stay a re-export after you resolve the
DOCX), and a path whose stages are all symlinks gets a `note: skipped …` on
stderr. A document that cannot be reviewed, such as one with only one stage
left or a stage that cannot be read, is an error on stderr naming its path,
and the others are still reported. The report also names it, at its place in
path order, with the reason the error gives:
`Could not be reviewed: b.docx, stage 3 (theirs): cannot read DOCX: …` (a
`## Could not be reviewed:` heading in Markdown, and an entry of its own on an
HTML page). When nothing in scope is conflicted, it
prints `No conflicted DOCX documents.` and exits 0. Otherwise it exits 2 if any
document could not be reviewed, 1 if any report shows a change or a side
deleted a document, and 0 otherwise. `--conflict --all` cannot be combined with
a path, `--rev`, `--merge-base` or `--no-renames`.

## Coverage and maintenance

See [coverage, normalization, and backlog](docs/limitations.md). The prose retains
common headings, list indentation, tables, notes, headers, and footers. Headers
and footers show between `[Header]` and `[/Header]` (or `[Footer]`,
`[First-page header]`, …) markers at the start and end of the section that uses
them, each part once, never by part name, so a LibreOffice save or a new section
that renumbers the header parts changes nothing; first-page and even-page headers
Word does not show are not compared. Tracked
insertions/move destinations are included and deletions/move sources omitted.
A tracked paragraph join (a deleted paragraph mark) reads as one paragraph, as Word
shows it once accepted, with the last paragraph's heading or list rendering.
A drop cap (Word's frame holding a paragraph's dropped first letter or word) reads
as part of its paragraph, so `O` + `nce upon a time` reads `Once upon a time`.
List bullet/number formats are recorded in metadata, so changing them makes
companions stale. In prose a numbered list item reads `1. ` and any other list item
`- `, so a numbered list next to a bulleted one reads as two lists and a bullet ↔
number change shows in the text diff; the counters themselves are not shown (every
numbered item reads `1.`, so inserting one changes no other line), and numbered
headings are not compared.
Ruby (a phonetic guide over East Asian text) shows as its base text followed by
the guide in parentheses, `漢字(かんじ)`, so editing only the guide makes
companions stale; its alignment and size are not compared.
Complex tracked structure/layout is limited and reported. Text box text is shown
between `[Text box]` and `[/Text box]` markers after its anchoring paragraph; the
box's position, wrapping, and shape formatting are not compared. A picture
shows in prose where it sits as `[Image 3fa2c1d0: Sales by region.]`: the first 8
hex digits of its media part's SHA-256, then its alt text (its description, else
its title), or just `[Image 3fa2c1d0]` without alt text; a linked picture reads
`[Image linked: …]` and one whose media part is missing `[Image missing: …]`. So
swapping a picture or editing its alt text changes one prose line, and `review
--word-diff` marks just the hash or the changed words. Legacy VML pictures (as in
picture watermarks and documents converted from `.doc`) read the same way, with
their shape's alt text as the label. Pixels, size, position, and cropping are not
compared, and pictures in groups, canvases, and shapes, and VML WordArt, groups,
shapes with an image fill, and OLE object previews, keep their placeholder. A shape
that holds no text, such as an arrow, a line, Word's horizontal line or the empty
rectangle Word pastes for an image it could not fetch, shows where it sits as
`[Shape: <alt text>]`, or just `[Shape]`; its kind, size, position, and formatting
are not compared. An ActiveX form control, as Word keeps each field of a web form
pasted into a document, shows where it sits as `[Form control]`; its kind, value,
size and preview picture are not shown or compared, but its state (class ID,
properties and the binary part Word stores its value in) is fingerprinted in
metadata, so ticking a pasted checkbox or changing a pasted text field's value makes
companions stale. Every image is also recorded in
metadata by content hash, with its alt text, so swapping, adding, removing, or
reordering one, or editing its alt text, makes companions stale. Embedded objects
are not rendered. Legacy VML WordArt is not rendered either; its text is recorded
in metadata, so editing it makes companions stale.
Equations are shown in prose as linear text, for example `[Math: E=mc^2]` or
`[Math: ∑_(i=1)^n x_i]` (the notation is in
[Equations as linear text](docs/limitations.md#equations-as-linear-text)), so an edit
inside an equation shows in the prose diff; layout, fonts, and alignment are not
shown. Equations and Word symbols (`w:sym`) are also recorded in metadata by a
fingerprint of their OMML structure and text (formatting and revision IDs left out)
and by font and character code, so editing, adding, or removing one makes
companions stale even where the linear text does not show the change. A symbol in
the Symbol font, which Word's **Insert → Symbol** uses for Greek letters and math
operators, is shown in prose as its Unicode character (`α`, `≤`, `→`), and so is it
in `[Math: …]`, tracked-change text, comment text and comment anchors, so changing
α to β shows in the prose diff. Symbols in other fonts (Wingdings, Webdings, …), and
Symbol characters whose only Unicode equivalent is in the Private Use Area (the
bracket and brace pieces), stay `[Unsupported sym]` in prose. A `w:sym` in an
ordinary text font, such as `Times New Roman`, is how text pasted from some legal
databases arrives, one character at a time; it reads as that character, exactly as
typed text would, so the passage reads as words and an edit to it shows in the prose
diff. The document's font table decides which fonts are symbol fonts (see
[limitations](docs/limitations.md)).
Strikethrough, double strikethrough, superscript and subscript change what text
means on the page (a struck clause reads as deleted; `10⁵` is not `105`), so they
are recorded in metadata as `formatting` entries, each with its kind, text, part,
and up to about 30 characters of the paragraph's text before it, while the prose
stays the same. A struck clause or a lost superscript then makes companions stale
and shows in `pilcrow review`. The key is written only when a document uses one of
them. Each is resolved from direct formatting, character and paragraph styles, and
document defaults; table-style run formatting, footnote and endnote reference
marks, field codes and results, equations, and tracked deletions are left out.
Bold, italic, underline, highlight, colour, fonts, raised or lowered text
(`w:position`), and tracked formatting changes are still not compared.
SmartArt diagram text is shown as an outline after its anchoring paragraph, so an
edit to a node shows in the prose diff; layout, shapes, and formatting are not
shown:

```text
[Diagram]

- Plan
  - Gather requirements
  - Draft the outline
- Review

[/Diagram]
```

A chart's labels are shown after its anchoring paragraph the same way: its title,
axis titles, series names, and text categories, from the values Word cached in the
chart part, so retitling a chart or renaming a series or category shows in the
prose diff. Data values, numeric and date categories, data labels, and formatting
are not shown, and a chart without any of these labels keeps its
`[Unsupported drawing]` placeholder:

```text
[Chart]

Title: Quarterly revenue
Axis title: Quarter
Axis title: Revenue (USD)
Series: 2025
Series: 2026
Category: Q1
Category: Q2
Category: Q3

[/Chart]
```

Categories every series shares are listed once, after the series; otherwise each
series's categories follow its name. A chart lists at most 200 categories, then
one `Category: … (N more)` line.

Charts, SmartArt diagrams, embedded (OLE) objects, and imported chunks
(`w:altChunk`) are recorded by the SHA-256 of the package part they point to (the
chart part, the diagram's data part, the embedding, the chunk), so editing a
chart's values, a diagram's text, an embedded workbook, or a chunk, or adding or
removing one, makes companions stale; renaming the part does not. A chart part is
hashed with its axis IDs (`c:axId`, `c:crossAx`) numbered in order of appearance,
because LibreOffice writes new random ones on every save; which axis crosses which
still counts. The fingerprint covers the stored part, not how Word draws it, so a diagram edit that leaves its
outline text unchanged (formatting stored in the data part, for example), or a
chart edit that only changes its values, still makes companions stale; a chart's
own workbook and a diagram's layout, style, and colour parts are not compared.
Embedded objects are not rendered.
A field nested in another field's code, such as `{ IF { PAGE } < { NUMPAGES }
"Continued on next page" "" }` in a footer or `{ IF { MERGEFIELD Gender } = "F"
"she" "he" }` in a merge template, shows nothing in the prose: Word shows only the
outer field's result, so only that result is prose. The nested field's code is
still recorded with the other fields, so changing it makes companions stale, while
Word refreshing its hidden result (a new page number, say) does not.
Page numbers, dates, times and document statistics from fields (`PAGE`,
`NUMPAGES`, `SECTIONPAGES`, `SECTION`, `PAGEREF`, `DATE`, `TIME`, `SAVEDATE`,
`PRINTDATE`, `EDITTIME`, `REVNUM`, `NUMWORDS`, `NUMCHARS`, `FILESIZE`) show as
`[PAGE]`, `[DATE]` and so on instead of their saved result, so a footer reads
`Page [PAGE] of [NUMPAGES]` and a table of contents line `Introduction
[PAGEREF]`. Word and LibreOffice recompute these results on open, print or save,
so a save without edits, or the same document opened the next day, would
otherwise show prose changes nobody made. Their codes are still recorded, so
changing a date's format switch makes companions stale.
Caption numbers from `SEQ` fields show as `[SEQ]`, so a caption reads
`Figure [SEQ]: Results.`: Word renumbers every later caption as soon as one is
inserted, so one new early figure would otherwise change every later caption in
the prose diff. A `SEQ` field with a `\h` switch shows nothing, as in Word,
unless a `\*` format switch overrides it. A
locked field, or one that resets its number with `\r`, keeps its saved result,
because Word doesn't renumber it. Chapter numbers in captions (Word's Insert
Caption with Include chapter number writes `Figure { STYLEREF 1 \s }-{ SEQ … }`)
show as `[STYLEREF]` the same way, so the caption reads
`Figure [STYLEREF]-[SEQ]: Results.` and one new chapter doesn't change every
later caption. Only a `STYLEREF` with a paragraph-number switch (`\n`, `\r`, `\w`
or `\s`) does; one that shows a heading's text, or a locked one, keeps its saved
result. Automatic paragraph numbers from `LISTNUM`, `AUTONUM`, `AUTONUMLGL` and
`AUTONUMOUT` fields, common in contracts, show as `[LISTNUM]`, `[AUTONUM]`,
`[AUTONUMLGL]` and `[AUTONUMOUT]` the same way, so a clause reads
`[LISTNUM] The tenant pays rent monthly.` and one clause inserted in front adds
one clause line instead of changing every later one. A `LISTNUM` with a `\s`
start-at switch, or a locked field, keeps its saved result, because Word doesn't
renumber it. Cross-references (`REF`, `NOTEREF`) keep their
saved text, so a reference that now points at another figure still shows as a
prose change. Other fields (`CREATEDATE`, citations, a table of contents' entry
text) keep their saved result too.
Legacy form fields (`FORMCHECKBOX`, `FORMDROPDOWN`), common in contract, HR, and
government templates, keep their state outside the text: Word writes no display
text for them. Each checkbox's checked state and each dropdown's entries and
selected entry are recorded with the field in metadata, and the state is shown in
the prose where the field sits: a checkbox as `☒` (checked) or `☐` (unchecked),
the glyphs Word's content-control checkboxes use, and a dropdown as its selected
entry's text (nothing when no entry is selected). So `Agree: ☐ Terms: Net 30`
becomes `Agree: ☒ Terms: Net 60` in the prose diff when the box is ticked and
another entry chosen. A changed list of dropdown entries is in metadata only.
A form field's name is not compared: readers never see it, and LibreOffice renames
unnamed and duplicate fields (`Bookmark`, `Check1 Copy 1`) on every save.
A text form field's value is its display text, already in the prose.
Content-control checkboxes need nothing extra, because their glyph is prose text.
Comments stay out of the prose; their text, author, and anchored text (the
accepted text their range covers, and the part it is in) are recorded in metadata,
so editing a comment or moving, widening, or narrowing its range makes companions
stale. From Word's comments-extended part, each comment also records whether it is
`resolved` and, for a reply, `reply_to` (the position of its parent comment), so
resolving, reopening, or replying to a comment makes companions stale too; both
are `null` when the document does not say. Dates, rich formatting, and the
`commentsIds.xml` and `commentsExtensible.xml` parts are not compared. Formatting-only edits other
than strikethrough, superscript and subscript can leave both companions unchanged and still matter in Word.
A document whose styles, numbering, or comments-extended relationship points to a
missing part is an error (`missing related part …`), not a partial export.

Run the generated-fixture suite:

```sh
python -m unittest discover -s tests -v
```

The implementation has five small modules: `prose.py` (segmentation), `extract.py`
(OOXML coverage), `files.py` (scope and writes), `review.py` (the change report), and
`cli.py` (commands). Tests
include temporary Git repositories and failure cases. Generated fixtures do not
establish complete Microsoft Word compatibility. No real/private document corpus
was available for this implementation.

## Development

Install Pilcrow in editable mode with the pinned lint and type-check tools, then
run both checks from the project root (they read their settings from
`pyproject.toml`):

```sh
python -m pip install -e '.[dev]'
ruff check .
mypy
```

`ruff check .` lints `src/`, `tests/` and `scripts/`; `mypy` type-checks
`src/pilcrow` in strict mode.

To look for slow paths, `python scripts/benchmark.py` generates a 500-page DOCX
(lists, tables, comments and tracked changes) and one very long paragraph in a
temporary directory, then prints how long extraction takes for each. It uses only the
standard library; `--help` lists the size options. It is a manual tool, not a CI gate.

## Releases

Every change with a user-facing effect adds a line under `## Unreleased` in
[CHANGELOG.md](CHANGELOG.md) (under **Added**, **Changed** or **Fixed**). A change
that alters what Pilcrow writes for existing documents also adds a line under
`### Upgrading` naming the documents affected and what changed in their prose or
metadata. The release workflow dates that section with the new version.

Every pull request runs `.github/workflows/ci.yml`: the test suite on Linux with
Python 3.10 and 3.14 and on Windows with Python 3.14, in parallel with
`pytest -n auto` (`pytest-xdist`), a lint job that
runs `ruff check .` and strict `mypy`, and a packaging check that builds the sdist
and wheel, runs `twine check`, and runs the installed wheel. An `enforce` job
builds a fixture document repository with `scripts/make_fixture_repo.py` and checks
that the action (`uses: ./`) and the pre-commit hook (`pre-commit try-repo`) pass
with fresh companions and fail after the DOCX changes without re-export. It also
installs the `pilcrow-export` hook from the checkout and checks that real `git
commit`s of a new DOCX are refused until the companions the hook wrote are staged. The release workflow
below still runs the suite again before publishing.

Every push to `main` runs `.github/workflows/publish.yml`. Release runs are queued
and each checks out the current `main`, including previous release version bumps.
The workflow increments the patch version in `pyproject.toml` and
`src/pilcrow/__init__.py`, moves the README's hook and Action pins to it, and turns
`## Unreleased` in `CHANGELOG.md` into `## vX.Y.Z — YYYY-MM-DD` (UTC) under a fresh,
empty `## Unreleased` (an empty section reads `No user-facing changes.`). It refuses,
writing nothing, when `CHANGELOG.md` or its `## Unreleased` heading is missing. It
then builds and validates the distributions, runs the test suite, and verifies the
installed CLI version. It commits the version bump, pushes the commit and tag
atomically, and creates a GitHub release with the wheel and source archive, whose
notes are the version's `CHANGELOG.md` section followed by GitHub's generated list
of pull requests. Release commits use `chore(release): ... [skip ci]` to avoid loops.
If `main` advances during a build, the push fails safely before publishing; the
queued run checks out the newer `main`.

A separate job uploads those same release files to PyPI using Trusted Publishing.
Configure the PyPI publisher for owner `omertekin2002`, repository `Pilcrow`,
workflow `publish.yml`, and GitHub environment `pypi`. No PyPI API token is needed.
If only the PyPI upload fails, fix its configuration and use **Re-run failed jobs**
on that workflow run to retry the existing release without bumping the version.
