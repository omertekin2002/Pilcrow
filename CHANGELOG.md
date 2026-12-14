# Changelog

What changed in each Pilcrow release, newest first. Each release is published to
PyPI as `pilcrow-docx` and tagged `vX.Y.Z` on GitHub.

A release can change what Pilcrow writes for a document you have not touched. Its
**Upgrading** list names the documents whose companions it changes. After upgrading,
`pilcrow check` reports those documents as STALE once, with no edit to the DOCX. The
fix is the same every time: run `pilcrow export --all` (or export with your usual
scope), then commit the refreshed companions. If you skip several releases, every
Upgrading list between your old version and the new one applies, and one export
covers them all.

## Unreleased

## v0.1.17 — 2026-12-14

### Added

- `pilcrow review OLD_DIR NEW_DIR` reviews every DOCX that differs between two
  folders, such as two backups or two copies of a shared folder, with no Git. It
  prints the same report, `Added:`/`Removed:` lines, rename pairing and exit codes
  as `review --rev … --all`, naming each document by its folder as you typed it
  (`old/sub/a.docx → new/sub/a.docx`). Only documents whose bytes differ are read;
  Word lock files, `.pilcrow/`, `.git/` and the other excluded folders are left
  out, and symlinks are skipped with a note. `--format markdown`, `--word-diff`
  and `--no-renames` work as with `--all`. It is read-only, like every form of
  `review` ([#186](https://github.com/omertekin2002/Pilcrow/issues/186)).
- `pilcrow review --format html` prints the report as one self-contained HTML
  page that someone without a terminal can open in a browser or receive by email:
  `pilcrow review --format html old/ new/ > review.html`. It works for two files,
  `--rev`, `--rev … --all` and two folders, where every document goes on one page,
  and says what the Markdown report says, with the same exit codes and stderr.
  Removed, added and changed lines keep their `-`/`+`/`~` markers, `--word-diff`
  marks become struck-through and underlined text, and the page follows light or
  dark mode and fits a phone screen. All document text is escaped, and the page
  has no scripts, loads nothing, and forbids both with a Content-Security-Policy.
  Companions do not change
  ([#188](https://github.com/omertekin2002/Pilcrow/issues/188)).
- `pilcrow review --format html --conflict PATH` and `--format html --conflict --all`
  print a conflict report as the same self-contained page, so a co-author can open
  "what did each of us change before this merge conflicted" in a browser:
  `pilcrow review --conflict --all --format html > conflict.html`. The page shows
  the stages and operation, the prose lines both sides changed, the review
  metadata both sides changed, and each side's report, as the Markdown report
  does, with the same exit codes and stderr. `--conflict --all` puts every
  conflicted document on one page in path order, and still prints a page when
  nothing is conflicted or nothing could be reviewed. Text and Markdown output do
  not change ([#190](https://github.com/omertekin2002/Pilcrow/issues/190)).

### Changed

- `review --rev … --all`, `review OLD_DIR NEW_DIR` and `review --conflict --all`
  now name every document they could not read or review in the report itself, at
  its place in path order, as well as in the `error:` line on stderr:
  `Could not be read: old/sub/bad.docx: cannot read DOCX: …`, one line per side
  that failed (`Could not be reviewed: …` for a conflicted document). Markdown
  gives it a `## Could not be read:` heading with the reason under it, and an
  HTML page an entry of its own, both escaped like document text. Before, such a
  document was left out of the report, so a page saved with `> review.html` and
  opened or mailed by someone who never saw the terminal did not mention it, and
  an HTML page where every document failed said only that none could be read.
  The exit code (2) and stderr do not change, and reports in which every
  document can be read are byte-identical
  ([#194](https://github.com/omertekin2002/Pilcrow/issues/194)).
- A superscript citation right after a sentence's full stop, as AMA, Vancouver,
  Nature and numeric Zotero or EndNote styles place it (`…a 12% effect.⁴ Later
  trials…`), now stays with that sentence, which ends after it, like a footnote
  reference. A paragraph cited this way gets one prose line per sentence, so a
  one-word edit shows as one changed sentence in `git diff` and `pilcrow review`
  instead of the whole paragraph. The citation stays plain text (`a 12%
  effect.4`). Superscript letters, a superscript after whitespace or before the
  full stop, and abbreviations such as `et al.⁴` are unchanged
  ([#164](https://github.com/omertekin2002/Pilcrow/issues/164)).
- In German, Turkish and the other languages that write ordinal numbers with a
  full stop (Danish, Norwegian, Finnish, Icelandic, Faroese, Czech, Slovak,
  Polish, Hungarian, Croatian, Serbian, Bosnian, Slovenian, Estonian and Latvian),
  an ordinal's full stop no longer ends its sentence: `Yargıtay 17. Hukuk Dairesi`,
  `16. maddesinin 13. fıkrası`, `am 3. Oktober` and `II. Dünya Savaşı` stay on one
  prose line instead of splitting after the number. The language is the `w:lang`
  Word records for the run holding the full stop (direct formatting, styles or
  document defaults); English text is unchanged, so `The score was 17. Then we
  left.` is still two lines. Four-digit numbers such as years still end a sentence
  ([#167](https://github.com/omertekin2002/Pilcrow/issues/167)).
- In Turkish text, the address and legal abbreviations Turkish documents use most
  (`Mah.`, `Cad.`, `Sok.`, `Sk.`, `Apt.`, `Bulv.`, `Sit.`, `Mrk.`, `Av.`, `Sn.`,
  `Tic.`, `Ltd.`, `Doç.` and others, in any case) no longer end their sentence, and
  neither does `md.` before a number (`HMK md. 114`). An address such as `SELİMİYE
  MAH. HAREM İSKELE CAD. HÜLYA APT. NO:3` and a name such as `Sayın Av. Osman
  Yılmaz` stay one prose line, so an edit to a street name shows as one changed
  address, and a table row of addresses stays one `| … |` line. The rule applies only
  where the `w:lang` Word records for the run holding the full stop is Turkish (`tr`);
  English, untagged and other languages' text is unchanged. `Şti.`, `A.Ş.` and
  ordinary words still end a sentence
  ([#182](https://github.com/omertekin2002/Pilcrow/issues/182)).
- Coverage warnings no longer list package parts that hold no document content,
  which Word writes into nearly every document: Word 2010's copy of the styles
  (`word/stylesWithEffects.xml`), comment authors' co-authoring identities
  (`word/people.xml`), a glossary's own settings, fonts, styles and theme, and an
  empty bibliography store (a `customXml` item whose `b:Sources` holds no
  `b:Source`) with its item properties. The warnings that matter, such as a
  glossary document, a filled bibliography, other `customXml` data, macros or
  ActiveX controls, are no longer buried; they still warn as before. What is
  compared is unchanged
  ([#170](https://github.com/omertekin2002/Pilcrow/issues/170)).

### Fixed

- Re-saving a Word document in LibreOffice without edits no longer changes its
  companions through two common rewrites. An empty header or footer part (one that
  shows no text and holds no image, field, text box or other content) no longer
  shows an `(empty)` block where no reference would show anything either: in the
  first section, or where the part it replaces is missing or empty too. So the
  empty first-page header LibreOffice writes for Different First Page reads like
  Word's missing one. An empty part that blanks out an inherited header or footer
  with text still shows `(empty)`. And a field's fingerprint now ignores the
  `\* MERGEFORMAT` (or `\* MERGEFORMATINET`) switch, which Word adds to fields
  inserted through Insert ▸ Field and LibreOffice drops; it only keeps the result's
  manual formatting when the field updates. Other format switches still count
  ([#172](https://github.com/omertekin2002/Pilcrow/issues/172)).
- Re-saving a Word document in LibreOffice without edits no longer reports list
  changes. LibreOffice renumbers the numbering definitions and splits one list's
  items across two `w:num`s that share one `w:abstractNum`, the first keeping its
  `startOverride` and the second without one, which Word numbers as one list. In
  `.meta.json`, a list is now Word's numbering instance instead of the raw
  `numId`: items of `w:num`s on one abstract numbering continue one list, and a
  `w:num` with a `startOverride` or a replacement level starts a new one where it
  is first used, as Word restarts the count there. An item whose level shows a
  different format from its list's starts a new list too, so no visible change is
  hidden. Word's Restart and Continue numbering, start values, bullet ↔ number
  changes, level text and moves between lists or levels still make companions
  stale. In a sample of 60 Word documents re-saved by LibreOffice, 57 now review
  clean, up from 35
  ([#174](https://github.com/omertekin2002/Pilcrow/issues/174)).
- A shape that holds no text now shows in prose as `[Shape: <alt text>]`, or
  `[Shape]` without alt text, instead of `[Unsupported drawing]`,
  `[Unsupported pict]` or `[Unsupported AlternateContent]` and the warnings its
  markup gave (`Unsupported drawing`, `Unsupported Word construct drawing`, and an
  `Unsupported XML construct …` warning for each kind of element in it). This
  covers the empty rectangle Word pastes for an image it could not fetch (its alt
  text is the image URL), arrows and connectors, plain rectangles, ovals and lines,
  and Word's horizontal line. One coverage warning says their kind, size, position
  and formatting are not compared. A horizontal line reads `[Shape]` too, so a
  LibreOffice save without edits, which turns it into a DrawingML rectangle and
  writes the shape's markup differently, no longer changes the prose or the
  warnings. Groups, canvases, WordArt, ink, ActiveX controls and shapes mixed with
  a picture, chart or text box keep their placeholder, and a shape in a comment,
  whose text is read without it, keeps its warnings
  ([#176](https://github.com/omertekin2002/Pilcrow/issues/176)).
- An ActiveX form control, as Word keeps each field of a web form pasted into a
  document, now shows in prose as `[Form control]` instead of
  `[Unsupported object]`, and its state is fingerprinted in `.meta.json`
  `objects` as a `form control` entry with its class ID. Before, changing a
  pasted checkbox or text field's value left `pilcrow check` fresh and
  `pilcrow review` silent, because nothing compared the part Word keeps the
  value in; now it makes `check` stale and `review` reports
  `~ form control 3 (word/document.xml) changed`. The control's kind, value,
  size and preview picture are not shown or compared, and renumbered parts with
  identical bytes change nothing. One coverage warning replaces the
  `Unsupported object` warning, the warnings for the control's own markup and
  the two `Unrendered package part` warnings per control (its `activeX` part and
  binary part), and its preview picture no longer warns as an unrendered part
  ([#178](https://github.com/omertekin2002/Pilcrow/issues/178)).
- A `w:sym` in an ordinary text font now reads as the character its code names.
  Some documents hold whole passages written one `w:sym` per character in a normal
  font (`<w:sym w:font="Times New Roman" w:char="0065"/>` for `e`), which is how
  text pasted from some legal databases arrives. Word shows the words; Pilcrow
  showed one `[Unsupported sym]` per character, so a quoted regulation read as a
  line of placeholders and an edit to it made `check` stale without showing what
  changed. Such a symbol is now text, like the same character in a `w:t`: it joins
  the words around it in prose, tracked-change text, comment text and anchors and
  `[Math: …]`, with no warning and no `symbol` entry in `objects`. The document's
  font table decides which fonts are symbol fonts (`w:charset` `02`), with
  Symbol, Wingdings, Webdings, Marlett, MT Extra and Zapf Dingbats as symbol
  fonts when it does not say. The Symbol font's mapping is unchanged, and other
  symbol fonts, Private Use Area codes in any font (such as `F000`), control
  characters and malformed codes keep their placeholder
  ([#180](https://github.com/omertekin2002/Pilcrow/issues/180)).
- Re-saving a Word document with legacy checkbox or dropdown form fields in
  LibreOffice without edits no longer makes `pilcrow check` stale or
  `pilcrow review` report removed and added fields. LibreOffice names every
  unnamed form field (`Bookmark`, `Bookmark Copy 1`, …) and renames duplicates
  (`Onay7 Copy 1`), which Word allows, for example in a copied field. A form
  field's name is invisible to readers, so `.meta.json` no longer records it:
  a checkbox's `form` is `{"type", "checked"}` and a dropdown's
  `{"type", "entries", "selected"}`. Review words a form field by its command
  alone (`~ field 1 (FORMCHECKBOX) in word/document.xml: unchecked → checked`).
  Renaming a form field alone is no longer a change; ticking a box, choosing
  another entry or changing a dropdown's entries still is, and the prose is
  unchanged ([#184](https://github.com/omertekin2002/Pilcrow/issues/184)).
- An empty `<w:pict/>` (no child elements), which Word shows as nothing, now shows
  nothing in prose instead of `[Unsupported pict]` and two warnings. A LibreOffice
  save drops it, so such a save without edits no longer changes the prose or the
  warnings. A `w:pict` with any content reads as before
  ([#180](https://github.com/omertekin2002/Pilcrow/issues/180)).
- A table row that starts or ends part-way across the table, as Word writes a row
  shorter than the table (`w:gridBefore`/`w:gridAfter`, common in forms, schedules
  and tables pasted from the web), now shows an `(empty)` cell for each skipped grid
  column before or after its own cells, in a `| … |` line or a `[Row]` block. Before,
  its cells read as if they began in the first column, so `Ankara` sat under `Name`
  instead of `Date`, and a LibreOffice save without edits, which writes a plain empty
  cell for each skipped column, changed every such row, made `check` stale and made
  `review` report changed rows. Now the two give identical companions. Only the row's
  own positive whole-number value counts; each count is capped at the table's grid
  column count (63 without a grid), and a document shows at most 100,000 such cells
  ([#192](https://github.com/omertekin2002/Pilcrow/issues/192)).

### Upgrading

- Documents with a superscript citation right after a full stop (direct
  formatting, a character or paragraph style, or a citation field's result): each
  cited sentence now gets its own prose line, so their `.prose.md` goes stale once.
  Metadata is unchanged.
- Documents whose resolved language is an ordinal-dot language (`de`, `tr`, `da`,
  `nb`, `nn`, `no`, `fi`, `is`, `fo`, `cs`, `sk`, `pl`, `hu`, `hr`, `sr`, `bs`, `sl`,
  `et`, `lv`) and which hold an ordinal such as `17.` or `II.` before a capitalised
  word: those sentences rejoin into one prose line, so their `.prose.md` goes stale
  once. Metadata is unchanged.
- Turkish-language documents (resolved language `tr`) with an address or legal
  abbreviation such as `Mah.`, `Cad.`, `Sok.`, `Apt.` or `Av.` before a capital
  letter or digit, or `md.` before a number: those lines rejoin, so their
  `.prose.md` goes stale once. That is most Turkish documents with an address or a
  lawyer's name. Metadata is unchanged.
- Word-saved documents with `stylesWithEffects.xml`, an empty bibliography store,
  `people.xml` or a glossary, which covers most documents Word saves: their
  `.meta.json` `warnings` list loses those `Unrendered package part` entries, so
  their companions go stale once. Prose is unchanged. Other documents produce
  byte-identical companions.
- Documents with a field whose instruction has a `\* MERGEFORMAT` or
  `\* MERGEFORMATINET` switch, which covers many Word documents with fields
  (page numbers, cross-references, dates): that field's `sha256` in `.meta.json`
  changes, so their companions go stale once. Prose is unchanged.
- Documents with an empty header or footer block that no longer shows (see
  Fixed): their `.prose.md` loses that `(empty)` block and goes stale once.
- Documents where two or more used `w:num`s share one `w:abstractNum`, which
  covers many Word documents with a restarted or continued list: items Word counts
  in one list now share one entry, so their `.meta.json` `lists` and `list_runs`
  can change and the companions go stale once. Prose is unchanged. Documents where
  no two used `w:num`s share an abstract numbering produce byte-identical
  companions.
- Documents with a shape that holds no text: its placeholder becomes a `[Shape]`
  line, and the `.meta.json` `warnings` list loses its `Unsupported …` entries and
  gains the shape coverage warning, so their companions go stale once. Other
  documents produce byte-identical companions.
- Documents with ActiveX form controls, such as web forms pasted into Word: each
  control's placeholder becomes a `[Form control]` line, `.meta.json` gains a
  `form control` entry per control in `objects`, and the `warnings` list loses
  the controls' `Unsupported …` and `Unrendered package part` entries and gains
  the form control coverage warning, so their companions go stale once. Other
  documents produce byte-identical companions.
- Documents with a `w:sym` in an ordinary text font (one whose code is not in the
  Private Use Area): its placeholder becomes its character in `.prose.md`, and
  `.meta.json` loses its `symbol` entry in `objects` (and the `Unsupported sym`
  warning when no other placeholder symbol is left), so their companions go stale
  once.
- Documents with an empty `<w:pict/>`: its `[Unsupported pict]` placeholder leaves
  `.prose.md`, and `.meta.json` loses its two warnings when no other placeholder
  picture is left, so their companions go stale once. Other documents produce
  byte-identical companions.
- Documents with legacy checkbox or dropdown form fields (`FORMCHECKBOX`,
  `FORMDROPDOWN`): each field's `form` in `.meta.json` loses its `name`, and the
  form field coverage warning now says names are not compared, so their
  companions go stale once. Prose is unchanged. Other documents produce
  byte-identical companions.
- Documents whose tables have rows that start or end part-way across the table
  (`w:gridBefore`/`w:gridAfter`): those rows gain an `(empty)` cell per skipped grid
  column, so their `.prose.md` goes stale once. Metadata is unchanged. Other
  documents produce byte-identical companions.

## v0.1.16 — 2026-12-10

No user-facing changes.

## v0.1.15 — 2026-12-05

### Added

- `pilcrow export --staged` exports each DOCX staged for the next commit from its
  staged version, and exits 1 until its companions are staged too. The new opt-in
  `pilcrow-export` pre-commit hook runs it, so a commit writes the companions and
  stops until you `git add .pilcrow` and commit again; it never stages anything
  itself ([#154](https://github.com/omertekin2002/Pilcrow/issues/154)).
- `pilcrow export --staged` also handles a DOCX the commit deletes or renames: it
  removes the old companions from disk when Git holds their exact bytes, and exits 1
  until their removal is staged, so a renamed document's companions commit as a
  rename and `pilcrow check --all` passes afterwards. A companion with local edits,
  or one that is untracked or a symlink, is kept and named. The `pilcrow-export`
  hook now runs on every commit, so a commit that only deletes a DOCX is checked too
  ([#156](https://github.com/omertekin2002/Pilcrow/issues/156)).
- `pilcrow review --rev … --all` pairs a removed and an added document: the same
  file prints one `Renamed: OLD → NEW (identical file)` line, and a document
  renamed and edited in one change is reviewed against its old self under a header
  that says it was removed and added and compared as a likely rename, with how
  many distinct body lines the two share. The bar is strict and documented in the
  README; anything that misses it stays `Removed:`/`Added:`. `--no-renames` gives
  the previous output ([#158](https://github.com/omertekin2002/Pilcrow/issues/158)).
- The Action's job summary (`summary: outline` or `full`) pairs a removed and an
  added document the same way, so a document renamed and edited in a pull request
  shows its review there instead of only `added` and `removed`. `outline` names
  both paths and the evidence and still publishes no document text
  ([#160](https://github.com/omertekin2002/Pilcrow/issues/160)).
- Strikethrough, double strikethrough, superscript and subscript are recorded in
  `.meta.json` under `formatting`, so striking a clause, or turning `10⁵` into `105`
  or `H₂O` into `H2O`, makes `pilcrow check` report the document as stale, and
  `pilcrow review` lists the change under **Strikethrough, superscript and
  subscript**, for example `- removed superscript: "5" after "The dose is 10"`. The
  prose is unchanged. Other formatting is still not compared
  ([#162](https://github.com/omertekin2002/Pilcrow/issues/162)).

### Changed

- `pilcrow review`'s **Invisible changes** section also explains a line next to an
  added or removed paragraph, and a line inside **Moved prose**, pairing it with the
  one old line that reads the same
  ([#151](https://github.com/omertekin2002/Pilcrow/issues/151)).

### Upgrading

- Documents that use strikethrough, double strikethrough, superscript or subscript
  (ordinals such as "1st", chemical formulas, manually superscripted citations) get
  a stale `.meta.json` once. Their prose doesn't change.

## v0.1.14 — 2026-12-05

### Added

- `pilcrow review --conflict PATH` reviews a DOCX that Git left conflicted. It shows
  what each side changed from the merge base and which lines both sides changed
  ([#140](https://github.com/omertekin2002/Pilcrow/pull/140)). It also reports
  add/add and modify/delete conflicts instead of exiting 2
  ([#142](https://github.com/omertekin2002/Pilcrow/pull/142)), and
  `pilcrow review --conflict --all` reviews every conflicted DOCX at once
  ([#144](https://github.com/omertekin2002/Pilcrow/pull/144)).
- `pilcrow review` reports prose moved between places, with any edits inside the moved
  block marked ([#146](https://github.com/omertekin2002/Pilcrow/pull/146)).
- `pilcrow review` says when a changed prose line differs only by invisible characters
  or Unicode normalization ([#138](https://github.com/omertekin2002/Pilcrow/pull/138)).

### Changed

- Legacy VML pictures (`v:imagedata`, as in picture watermarks and documents converted
  from `.doc`) show in prose as `[Image <hash>: <alt text>]` lines, like other
  pictures ([#135](https://github.com/omertekin2002/Pilcrow/pull/135)).

### Fixed

- A footnote or endnote reference right after a sentence's full stop now ends that
  sentence, so each footnoted sentence gets its own prose line
  ([#148](https://github.com/omertekin2002/Pilcrow/pull/148)).
- `pilcrow review --rev HEAD --all` no longer says nothing changed in the middle of a
  merge conflict ([#144](https://github.com/omertekin2002/Pilcrow/pull/144)).

### Upgrading

- Documents with a legacy VML picture (a `w:pict` holding only pictures): prose shows
  each one as `[Image <hash>: <alt text>]` instead of `[Unsupported pict]`, and the
  `Unsupported pict` and VML markup warnings are gone for them. Image metadata is
  unchanged. Documents with only VML WordArt, text boxes, groups, other VML shapes or
  OLE object previews are unaffected.
- Documents with a footnote or endnote reference right after a full stop
  (`markets clear.[^footnote] Jones disagreed.[^footnote]`): each footnoted sentence
  now gets its own prose line. Metadata is unchanged.
- Fix: run `pilcrow export --all` (with your usual scope), then commit the refreshed
  companions.

## v0.1.13 — 2026-12-04

### Added

- Each DrawingML picture shows in prose as `[Image <hash>: <alt text>]` where it sits,
  instead of `[Unsupported drawing]`
  ([#133](https://github.com/omertekin2002/Pilcrow/pull/133)).
- Chinese and Japanese sentences, sentences ending in `…`, and French quotations
  ending in `»` get their own prose lines
  ([#123](https://github.com/omertekin2002/Pilcrow/pull/123)).
- Sentences end at the Hindi danda, the Urdu and Arabic marks, and the Armenian,
  Ethiopic, Myanmar and Khmer full stops
  ([#129](https://github.com/omertekin2002/Pilcrow/pull/129)).
- `pilcrow review --word-diff` marks the changed characters of a Chinese or Japanese
  sentence ([#127](https://github.com/omertekin2002/Pilcrow/pull/127)).

### Fixed

- A Word drop cap reads as part of its paragraph
  ([#118](https://github.com/omertekin2002/Pilcrow/pull/118)).
- A `HYPERLINK` field's label and destination are recorded in metadata, as for other
  links ([#121](https://github.com/omertekin2002/Pilcrow/pull/121)).
- Read errors name encrypted DOCX files, legacy `.doc` files, Git LFS pointers and
  empty files instead of advising to finish saving
  ([#125](https://github.com/omertekin2002/Pilcrow/pull/125)).
- `pilcrow review --word-diff` keeps vowel signs, diacritics and joiners inside their
  word ([#131](https://github.com/omertekin2002/Pilcrow/pull/131)).

### Upgrading

- Documents with a drop cap (`w:dropCap` of `drop` or `margin`): prose and comment
  anchors join the dropped letter or word to the rest of its paragraph.
- Documents with a `HYPERLINK` field (Insert ▸ Field, pasted links, mail-merge
  templates, converted documents, linked table of contents entries): metadata lists
  each one under `hyperlinks` with its label and destination. Prose and field
  metadata are unchanged.
- Documents containing `。`, `！`, `？`, `．`, `…`, `»` or `›`: Chinese and Japanese
  sentences, sentences ending in `…`, and French quotations ending in `»` get their
  own prose lines. Metadata is unchanged.
- Documents containing `।`, `॥`, `؟`, `۔`, `։`, `።`, `፧`, `။` or `។`: a sentence ending
  in one of these before whitespace gets its own prose line. Metadata is unchanged.
- Documents with a DrawingML picture: prose shows each picture as
  `[Image <hash>: <alt text>]`, and the `Unsupported drawing` warning is gone for
  drawings that hold only pictures. Image metadata is unchanged. Documents with only
  VML pictures, grouped pictures or pictures in a canvas are unaffected.
- Fix: run `pilcrow export --all` (with your usual scope), then commit the refreshed
  companions.

## v0.1.12 — 2026-12-03

### Added

- Numbered list items read `1. ` and other list items `- ` in prose
  ([#114](https://github.com/omertekin2002/Pilcrow/pull/114)).
- A table row whose cells are each one line shows as one prose line,
  `| Item D | 10 | 103 |`, so a cell edit shows its row and an inserted row reads as
  one added line ([#112](https://github.com/omertekin2002/Pilcrow/pull/112)).

### Fixed

- Caption numbers from `SEQ` fields show as `[SEQ]`, so inserting one early figure no
  longer changes every later caption
  ([#101](https://github.com/omertekin2002/Pilcrow/pull/101)).
- Chapter numbers from `STYLEREF` fields show as `[STYLEREF]`
  ([#104](https://github.com/omertekin2002/Pilcrow/pull/104)).
- Automatic clause numbers from `LISTNUM` and `AUTONUM` fields show as `[LISTNUM]`,
  `[AUTONUM]`, … ([#110](https://github.com/omertekin2002/Pilcrow/pull/110)).
- A typed paragraph number such as `12.` or `IV.` stays on the line with its text
  ([#108](https://github.com/omertekin2002/Pilcrow/pull/108)).
- `pilcrow review` aligns its prose diff on lines unique to both sides, so a few
  edits in a long document no longer read as thousands of changed lines
  ([#116](https://github.com/omertekin2002/Pilcrow/pull/116)).
- The README's pre-commit hook and Action snippets pin the current release and are
  bumped on every release ([#106](https://github.com/omertekin2002/Pilcrow/pull/106)).

### Upgrading

- Documents with `SEQ` fields (Word's captions, such as `Figure 1`): prose, comment
  anchors and tracked-change text show `[SEQ]` in place of the number, with a coverage
  warning. Field metadata is unchanged.
- Documents with `STYLEREF` fields that show a heading's number (captions with
  Include chapter number, such as `Figure 2-1`): prose, comment anchors and
  tracked-change text show `[STYLEREF]` in place of the chapter number, with a
  coverage warning. Field metadata is unchanged.
- Documents with unlocked `LISTNUM` (without a `\s` start-at switch), `AUTONUM`,
  `AUTONUMLGL` or `AUTONUMOUT` fields: prose, comment anchors and tracked-change text
  show `[LISTNUM]`, `[AUTONUM]`, … in place of the number, with a coverage warning.
  Field metadata is unchanged.
- Documents with numbered list items: prose shows each item of a numbered list level
  with `1.`, continuation lines indented under its text. Metadata is unchanged;
  documents with only bulleted lists are unaffected.
- Documents with tables: rows whose cells are each one line show as one `| … |` line.
- Documents with a typed paragraph number or an `AUTONUM` result at the start of a
  line: the number stays on the line with its text.
- Fix: run `pilcrow export --all` (with your usual scope), then commit the refreshed
  companions.

## v0.1.11 — 2026-12-02

### Fixed

- `--all` skips `*.docx` symlinks with a note, so one link no longer aborts export,
  check, the pre-commit gate and review
  ([#84](https://github.com/omertekin2002/Pilcrow/pull/84)).
- A field nested in another field's code (`{ IF { PAGE } … }`) shows nothing in prose,
  as in Word ([#87](https://github.com/omertekin2002/Pilcrow/pull/87)).
- Symbol-font characters (`w:sym`) show as their Unicode letter in prose
  ([#89](https://github.com/omertekin2002/Pilcrow/pull/89)).
- Paragraphs whose paragraph mark is a tracked deletion are joined in prose, as Word
  shows them once accepted ([#91](https://github.com/omertekin2002/Pilcrow/pull/91)).
- Each footnote and endnote shows after its reference, without its raw ID, so Word's
  renumbering on save no longer changes every footnoted sentence
  ([#93](https://github.com/omertekin2002/Pilcrow/pull/93)).
- The tracked changes inside a tracked table-row deletion are recorded in metadata,
  and tracked row insertions and field deletions no longer warn
  ([#95](https://github.com/omertekin2002/Pilcrow/pull/95)).
- Dates, page numbers and document statistics from fields show as `[DATE]`, `[PAGE]`,
  … in prose, so a save without edits no longer reports a prose change
  ([#97](https://github.com/omertekin2002/Pilcrow/pull/97)).
- Each header and footer shows with the section that uses it instead of by part file
  name, so a LibreOffice save or one new section no longer rewrites every header
  ([#99](https://github.com/omertekin2002/Pilcrow/pull/99)).

### Upgrading

- Documents with a field nested in another field's code: prose, and the anchors of
  comments around them, leave the nested field's hidden result out. Field metadata is
  unchanged.
- Documents with a `w:sym`: prose, comment anchors, comment text and tracked-change
  text show each Symbol-font character as its Unicode letter (`α`, `≤`, `→`), and the
  generic `Unsupported Word construct sym` warning is gone. The symbol's `objects`
  entry is unchanged.
- Documents in which a reviewer joined two paragraphs with Track Changes on (a deleted
  paragraph mark): prose shows the joined paragraph as Word does once the change is
  accepted, comment anchors across the join lose their space, and the
  `Tracked formatting or structure changes …` warning is gone where the change is
  now shown, such as a tracked new paragraph.
- Documents with footnotes or endnotes: each reference reads `[^footnote]` or
  `[^endnote]` and the note's text follows the paragraph holding it.
- Documents with a tracked table-row insertion or deletion, or a tracked deletion of
  a field code: metadata records the tracked changes inside a deleted row, and the
  coverage warnings change.
- Documents with page-number, date, time or document-statistics fields (`PAGE`,
  `NUMPAGES`, `PAGEREF` in a table of contents, `DATE`, …): prose, comment anchors and
  tracked-change text show `[PAGE]`, `[DATE]` and so on in place of the result, with a
  coverage warning. Field metadata is unchanged.
- Documents with a header or footer: prose shows each one in a `[Header]` or
  `[Footer]` block with the section that uses it (leaving out first-page and even-page
  ones Word does not show, and unreferenced ones), metadata records `header`,
  `footer`, … in place of the part name, and the coverage warning changed.
- Fix: run `pilcrow export --all` (with your usual scope), then commit the refreshed
  companions.

## v0.1.10 — 2026-12-01

### Added

- SmartArt diagram text shows in prose as a `[Diagram]` outline
  ([#67](https://github.com/omertekin2002/Pilcrow/pull/67)).
- Chart titles, axis titles, series and category names show in prose as a `[Chart]`
  block ([#70](https://github.com/omertekin2002/Pilcrow/pull/70)).
- Legacy checkbox state (`☒`/`☐`) and the selected dropdown entry show in prose
  ([#72](https://github.com/omertekin2002/Pilcrow/pull/72)).
- An opt-in `word-diff` input for the GitHub Action
  ([#74](https://github.com/omertekin2002/Pilcrow/pull/74)).
- `pilcrow review --rev REV --all` reviews every DOCX a branch or revision range
  changed ([#76](https://github.com/omertekin2002/Pilcrow/pull/76)).
- `pilcrow review --rev` accepts Git's `A..B` and `A...B` range spelling
  ([#82](https://github.com/omertekin2002/Pilcrow/pull/82)).

### Fixed

- A chart's fingerprint stays the same across LibreOffice saves, and comment marks and
  recognised drawings no longer warn
  ([#78](https://github.com/omertekin2002/Pilcrow/pull/78)).
- Positional tabs read as a space and ruby's guide text follows its base, and row
  property exceptions and bidirectional runs no longer warn
  ([#80](https://github.com/omertekin2002/Pilcrow/pull/80)).

### Upgrading

- Documents with a legacy checkbox or dropdown form field: prose shows each checkbox
  as `☒` or `☐` and each dropdown's selected entry where the field sits, and the
  coverage warnings changed. Field metadata is unchanged; documents with only text
  form fields are unaffected.
- Documents with a SmartArt diagram: prose shows the diagram's text in a `[Diagram]`
  block and the coverage warnings changed. The diagram's `objects` entry is unchanged.
- Documents with a chart that has a title, axis title, series name or text category:
  prose shows those labels in a `[Chart]` block and the coverage warnings changed. The
  chart's `objects` entry is unchanged.
- Documents with a chart, a picture, a SmartArt diagram or a comment: a chart's
  `objects` hash ignores axis ID renumbering, and the generic
  `Unsupported Word construct …` / `Unsupported XML construct …` warnings about their
  markup and the `annotationRef` mark are gone. Prose is unchanged.
- Documents with a positional tab (`w:ptab`) or ruby: prose, comment anchors, comment
  text and tracked-change text show a space for the tab and `漢字(かんじ)` for the
  ruby.
- Documents with ruby, a positional tab, bidirectional runs (`w:dir`, `w:bdo`) or row
  property exceptions (`w:tblPrEx`): those `Unsupported Word construct …` warnings
  are gone.
- Fix: run `pilcrow export --all` (with your usual scope), then commit the refreshed
  companions.

## v0.1.9 — 2026-11-26

### Added

- Equations and Word symbols are fingerprinted in metadata, so editing one makes
  companions stale ([#57](https://github.com/omertekin2002/Pilcrow/pull/57)).
- Charts, SmartArt diagrams, embedded objects and imported chunks are fingerprinted in
  metadata ([#59](https://github.com/omertekin2002/Pilcrow/pull/59)).
- Equations show in prose as linear `[Math: …]` text
  ([#65](https://github.com/omertekin2002/Pilcrow/pull/65)).

### Fixed

- `pilcrow review` matches a comment thread's replies through their parent's pairing
  ([#50](https://github.com/omertekin2002/Pilcrow/pull/50)).
- Markdown reports escape a `www.` that follows an underscore
  ([#53](https://github.com/omertekin2002/Pilcrow/pull/53)).
- Sentences no longer split after common legal and academic abbreviations such as
  `Art. 5`, `Sec. 3.2`, `Jan. 2020`, `Cf. Smith` and `Ph.D. in`
  ([#55](https://github.com/omertekin2002/Pilcrow/pull/55)).
- Legacy form checkbox and dropdown state is recorded in metadata
  ([#61](https://github.com/omertekin2002/Pilcrow/pull/61)).
- Image alt text and legacy VML WordArt text are recorded in metadata
  ([#63](https://github.com/omertekin2002/Pilcrow/pull/63)).

### Upgrading

- Documents with forms such as `Art. 5`, `Jan. 2020`, `Cf. Smith` or `Ph.D. in`:
  those sentences stay on one prose line.
- Documents with an equation or a Word symbol: `.meta.json` has an `objects` key for
  them.
- Documents with a chart, SmartArt diagram, embedded object or imported chunk:
  `.meta.json` records them in `objects`, and the warning that their parts are not
  compared is gone.
- Documents with a checkbox or dropdown form field: their field entries in
  `.meta.json` have a `form` key, and documents with any legacy form field no longer
  warn about its `w:ffData`.
- Documents with an image that has alt text, or legacy VML WordArt: image entries have
  an `alt` (or `alt_title`) key, and WordArt is recorded in `objects`.
- Documents with an equation: prose shows each equation as `[Math: …]` instead of
  `[Unsupported oMath]`, and the coverage warnings changed.
- Fix: run `pilcrow export --all` (with your usual scope), then commit the refreshed
  companions.

## v0.1.8 — 2026-11-21

### Added

- `pilcrow review --rev` compares a document against its version at a Git revision,
  reading the committed DOCX without writing anything
  ([#33](https://github.com/omertekin2002/Pilcrow/pull/33)).
- `pilcrow review --format markdown` writes a Markdown report
  ([#36](https://github.com/omertekin2002/Pilcrow/pull/36)).
- An opt-in `summary` input for the GitHub Action writes the review report for
  changed documents to the job summary
  ([#38](https://github.com/omertekin2002/Pilcrow/pull/38)).
- A tested README quickstart from a Word file in Git to a first review and a
  freshness gate ([#42](https://github.com/omertekin2002/Pilcrow/pull/42)).
- `pilcrow review --word-diff` marks the changed words in a sentence
  ([#44](https://github.com/omertekin2002/Pilcrow/pull/44)).

### Fixed

- `pilcrow review --rev` reads the committed file when a folder on its path is now a
  symlink to the repository root or outside the repository
  ([#40](https://github.com/omertekin2002/Pilcrow/pull/40)).
- The Action's job summary compares from the merge base
  ([#48](https://github.com/omertekin2002/Pilcrow/pull/48)).

## v0.1.7 — 2026-11-20

### Added

- `pilcrow review`, a read-only command that describes the prose and metadata changes
  between two DOCX files in words
  ([#30](https://github.com/omertekin2002/Pilcrow/pull/30)).

## v0.1.6 — 2026-11-20

### Changed

- A long paragraph splits into sentences in linear time; output is identical
  ([#27](https://github.com/omertekin2002/Pilcrow/pull/27)).

## v0.1.5 — 2026-11-19

### Added

- Each comment's anchored text is recorded in metadata
  ([#18](https://github.com/omertekin2002/Pilcrow/pull/18)).
- Comment reply threads and resolved state are recorded in metadata
  ([#21](https://github.com/omertekin2002/Pilcrow/pull/21)).
- `pilcrow textconv` and an opt-in `pilcrow setup --textconv`, so `git diff` shows a
  DOCX's prose ([#23](https://github.com/omertekin2002/Pilcrow/pull/23)).

### Fixed

- Image-heavy documents export instead of being rejected: image hashes are streamed,
  and size limits apply only to the XML Pilcrow parses
  ([#25](https://github.com/omertekin2002/Pilcrow/pull/25)).
- Text box text stays out of the anchors of comments around the box
  ([#19](https://github.com/omertekin2002/Pilcrow/pull/19)).

### Changed

- A document whose comments-extended relationship points to a missing part is an
  error, like a missing styles part
  ([#21](https://github.com/omertekin2002/Pilcrow/pull/21)).

### Upgrading

- Documents with comments: each comment in `.meta.json` has `anchor` and
  `anchor_part` keys, and `resolved` and `reply_to` keys.
- Fix: run `pilcrow export --all` (with your usual scope), then commit the refreshed
  companions.

## v0.1.4 — 2026-11-16

### Added

- List numbering formats are recorded in metadata, so bullet ↔ number changes make
  companions stale ([#13](https://github.com/omertekin2002/Pilcrow/pull/13)).
- Image content hashes are recorded in metadata, so image swaps make companions stale
  ([#16](https://github.com/omertekin2002/Pilcrow/pull/16)).

### Fixed

- List levels are resolved through paragraph styles and level overrides, and signed
  or zero-padded numbering values read as the numbers they are
  ([#14](https://github.com/omertekin2002/Pilcrow/pull/14)).

### Changed

- A document whose numbering relationship points to a missing part is an error, like
  a missing styles part ([#13](https://github.com/omertekin2002/Pilcrow/pull/13)).

### Upgrading

- Every document: `.meta.json` always has `lists`, `list_runs` and `images` keys
  (empty for documents without lists or images).
- Fix: run `pilcrow export --all` (with your usual scope), then commit the refreshed
  companions.

## v0.1.3 — 2026-11-14

### Added

- Text box text shows in prose between `[Text box]` and `[/Text box]` markers, so
  text box edits no longer pass `check` unnoticed
  ([#11](https://github.com/omertekin2002/Pilcrow/pull/11)).
- A pre-commit hook and a GitHub Action that run `pilcrow check`
  ([#9](https://github.com/omertekin2002/Pilcrow/pull/9)).

### Changed

- Pull requests run the tests on Linux, macOS and Windows with Python 3.10–3.14, plus
  `ruff` and strict `mypy` ([#4](https://github.com/omertekin2002/Pilcrow/pull/4),
  [#7](https://github.com/omertekin2002/Pilcrow/pull/7)).

### Upgrading

- Documents with text boxes: prose includes their text.
- Fix: run `pilcrow export --all` (with your usual scope), then commit the refreshed
  companions.

## v0.1.2 — 2026-11-05

### Changed

- The README documents installing Pilcrow with `npx otekin pilcrow` (and
  `--upgrade`) or `uv tool install pilcrow-docx`.

## v0.1.1 — 2026-11-05

### Added

- First release on PyPI as `pilcrow-docx`: `pilcrow export` writes a DOCX's prose and
  metadata companions, `pilcrow check` reports missing or stale companions, and
  `pilcrow setup` opts a repository in to LF text and conservative merge rules in
  `.gitattributes`.
- Every push to `main` releases a new patch version and publishes it to PyPI.
