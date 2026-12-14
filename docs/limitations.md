# Coverage and design choices

Version 0.1 is a partial prose view. This is neither a visual comparison nor a
lossless Word-to-Markdown converter. There is no import path from prose to DOCX.
Only conventional Transitional OOXML packages with `word/document.xml` are
accepted. Strict OOXML, encrypted Office files, legacy `.doc`, and both single-file
Word XML dialects are unsupported. They must not be relabeled `.docx`.

A file that is not a DOCX package gets a read error (exit 2) that says what it is,
rather than advising to finish saving:

| Input | Error after `cannot read DOCX:` |
| --- | --- |
| Password-protected (encrypted) Office file | `it is a password-protected (encrypted) Office file; Pilcrow can't read encrypted documents. Save a copy without a password and export that` |
| Legacy Word 97-2003 `.doc` named `.docx` | `it is a legacy Word 97-2003 .doc file with a .docx name; save it in Word Document (.docx) format` |
| Any other OLE compound file, such as a legacy `.xls` | `it is an OLE compound file (such as a legacy Office file), not a DOCX package` |
| Git LFS pointer in the work tree | `it is a Git LFS pointer, not the document; run "git lfs pull" and retry` |
| Git LFS pointer read from history (`review --rev`, `review --all`, the Action summary) | `it is a Git LFS pointer, not the document; Pilcrow reads committed documents without Git LFS, so documents stored in Git LFS can't be reviewed from history` |
| Empty (0-byte) file | `the file is empty; if it is still being saved, finish saving and retry` |
| Anything else that is not a ZIP | `not a ZIP-based DOCX package; finish saving, check permissions, and retry` |

Encrypted and legacy files are told apart by the stream names directly under the
OLE file's root storage, read within a fixed budget of 64 sectors; a damaged or
truncated directory gives the general OLE message. Pilcrow never decrypts a file, reads a
`.doc`, or runs Git LFS. A damaged or half-written ZIP keeps the ZIP library's
own message with the same advice.

## Supported view

| Content | v1 behavior |
| --- | --- |
| Paragraphs | Runs joined without artificial spaces; blank line between nonempty paragraphs; a tab (`w:tab`, or the positional `w:ptab` of Word's header and footer layouts) is a space; ruby (`w:ruby`, a phonetic guide over East Asian text) is its base text followed by the guide in parentheses, `漢字(かんじ)`, or the base alone when the guide has no visible text (empty, or only spaces or breaks), the same in comment anchors and tracked-change text, so editing only the guide makes companions stale, while the guide's alignment, size and language (`w:rubyPr`) are not compared; text in bidirectional embeddings and overrides (`w:dir`, `w:bdo`) is shown in stored order, as for any run; a drop cap (a paragraph whose `w:framePr` has `w:dropCap` of `drop` or `margin`, which holds the dropped first letter or word) reads as part of the next paragraph, joined as a deleted paragraph mark is (see Tracked text), so `O` + `nce upon a time` reads `Once upon a time`; `w:dropCap="none"` and other framed paragraphs stay paragraphs of their own, and the drop cap's size, lines and distance are not compared |
| Headings | Outline level, inherited paragraph styles, and conventional Heading1–9 style IDs; capped at six Markdown levels; heading numbering (e.g. `Chapter 1`) is neither rendered nor recorded in list metadata |
| Lists | Item and indentation boundaries from direct/inherited `numPr`; the prose marker shows the item's list kind, not its counter: `1. ` for every item of a numbered level (a format other than `bullet` or `none` whose `lvlText` holds a level placeholder such as `%1`, including `decimal`, letters, Roman numerals and custom patterns) and `- ` for anything else (bullets, a level text without a placeholder, `none`, `unknown`), taken from the recorded level, so a bullet ↔ number change and an item moved between a bulleted and a numbered list show in the prose diff, while inserting an item changes no other line; a list is a Word numbering instance, not a raw `numId`: items of `w:num`s that share one `w:abstractNum` continue one count, as in Word, unless a `w:num` with a `startOverride` or a replacement `w:lvl` restarts it at its first use, or an item's level format (`numFmt`, `lvlText`) differs from the one its instance recorded, which starts a new list; so LibreOffice renumbering the definitions on save, or splitting one list's items across two `w:num`s, changes nothing, while Word's Restart and Continue numbering do; each used list's effective format per used level (`numFmt`, `lvlText`, start value, after `lvlOverride`/`startOverride`) at its first use in that list recorded in metadata, together with which list and level each item belongs to, so bullet/number/start changes and moves between lists or levels make companions stale; the recorded level is the paragraph's own `ilvl`, else the level the numbering definition, after `lvlOverride`, associates with its paragraph style (`w:lvl/w:pStyle`), while prose indentation follows only the nearest `numPr`'s `ilvl`, so the two can differ; counter values and bullet glyphs are not reconstructed and trigger a warning; unresolvable formats (no numbering part, unknown list or level, `numStyleLink`) are recorded as `unknown` with a warning; custom formats such as `001, 002, …` record their pattern; bullet fonts, legal numbering, suffixes, and level restarts are not recorded |
| Tables | Between `[Table]` and `[/Table]` markers, decided row by row (see [Tables in prose](#tables-in-prose)): a row whose every cell is one prose line is one line, so an edited cell shows its whole row and an inserted or deleted row is one added or removed line; other rows keep explicit `[Row]`, `[Cell]` and `[/Row]` markers; empty cells read `(empty)`; nested tables follow the same rule; content-control wrappers are unwrapped; grid spans and vertical merges are kept as prefixes or cell labels; a row that starts or ends part-way across the table (`w:gridBefore`, `w:gridAfter`) shows an `(empty)` cell per skipped grid column, as a LibreOffice save writes them (see [Tables in prose](#tables-in-prose)); no rendered grid, header separator or layout; companions of documents with tables go stale once after upgrading to row lines |
| Footnotes/endnotes | A reference shows as `[^footnote]` or `[^endnote]`, without its raw ID (`w:id`), in prose and comment anchors; the note's text follows the paragraph holding its reference, between `[Footnote]` and `[/Footnote]` (or `[Endnote]` and `[/Endnote]`) markers, rendered with the normal paragraph/table rules, several in one paragraph in reference order, as for text boxes, and inside the table cell or text box that holds the reference; so the renumbering Word and LibreOffice do on save, and a note added earlier in the document, no longer change every later footnoted sentence; an empty note reads `(empty)`; a reference inside a tracked deletion (`w:del`, `w:moveFrom`) or in a field nested in another field's code shows neither marker nor note; a second reference to a note already shown, and a reference inside a note (Word writes neither), show the marker only; a reference whose ID matches no note keeps its marker, with one coverage warning; a note no shown reference uses (a damaged or hand-built file, or a second note with the same ID) is listed at the end of prose under `## Unreferenced notes`, footnotes first, each in part order, with one coverage warning, so its text never disappears; separator, continuation-separator and continuation-notice notes are omitted; images, fields, objects, tracked changes and comment anchors inside notes are recorded in metadata as before, in part order; Word's displayed note numbers, custom reference marks (`w:customMarkFollows`), note placement on the page and section-level endnote placement are not compared; a reference right after a sentence's full stop (`clear.[^footnote] Next`) stays with that sentence, which then ends there, so a paragraph with a reference after every sentence still has one line per sentence (see [Normalization and sentence lines](#normalization-and-sentence-lines)); companions of documents with footnotes or endnotes go stale once after upgrading to this behaviour, and those with a reference right after a full stop once more after upgrading to sentence lines after note references |
| Headers/footers | Shown with the section that uses them, not by part name: sections are read in document order (each body-level paragraph whose `w:pPr` holds a `w:sectPr` ends one, including inside content controls and tracked insertions; the body's final `w:sectPr` ends the last; `w:sectPrChange` is ignored), a section's headers render right before its first content (the top of prose for the first section; otherwise right after the paragraph ending the previous section, after the note, text box, chart and diagram blocks that paragraph gets) and its footers right after the paragraph ending it (or the end of the body), between `[Header]`…`[/Header]`, `[First-page header]`…, `[Even-page header]`…, `[Footer]`…, `[First-page footer]`…, `[Even-page footer]`… markers in that order (default, first, even; headers before footers), with the part rendered by the normal paragraph, table, note and text box rules inside; an empty part (no prose, and nothing recorded in metadata: no image, field, text box or other content) shows `(empty)` only where it blanks out an inherited part that has content, and otherwise shows no block, as if it were not referenced, because the pages look the same: in the first section, or where the part it replaces (the previous section's of that type) is missing or empty too, so LibreOffice's explicit empty first-page header reads like Word's missing one (an inherited part not shown before, and so never read, counts as having content); only what Word shows counts: a `first` reference only when its section has `w:titlePg` on, an `even` reference only when `word/settings.xml` has `w:evenAndOddHeaders` on, a section without a reference of a type inherits the previous section's (Link to Previous) and shows no block for a part already shown, and each part shows once, where it first shows; parts no active reference reaches (unused first-page and even-page parts, unreferenced parts), and the images, charts and other parts only they relate to, are left out of prose and metadata, warn nothing and are not compared, and one coverage note covers every document with header or footer relationships; metadata records content in a header or footer by its block label (`header`, `first-page header`, `even-page header`, `footer`, …) instead of its part name, in `part` (review, links, fields, lists, list runs, images, objects) and in a comment's `anchor_part`, so `review` says `in footer`; LibreOffice's renumbered parts (`header1`–`header3`) and a new section's shifted part names do not change companions; which physical pages show a header, page layout and the headers of tracked section changes are not compared |
| Tracked text | Include `ins` and `moveTo`, omit `del` and `moveFrom`; separate kind, author, and text records, without dates or revision IDs; a tracked change to a paragraph mark (`w:pPr/w:rPr`) is applied as Word accepts it: a paragraph whose mark is deleted (`w:del` or `w:moveFrom`) joins the next paragraph in the same container with nothing in between, in prose and in comment anchors, and a chain of them reads as one paragraph, with each paragraph's text boxes, charts and diagrams after it in order; the joined paragraph takes the heading or list rendering of the last paragraph in the chain, whose mark survives, so a deleted heading joined to body text reads as body text; only markers without text (comment ranges, bookmarks, proofing marks) may sit between the two, so a deleted mark at a section break, at the end of a table cell, note, header, footer, text box or story, or before a table, content control, block-level tracked change or equation is not joined and keeps the tracked-formatting warning; a drop cap paragraph (see Paragraphs) joins the next paragraph by the same rules, so a drop cap before a table, at a section break or at the end of a container stays its own paragraph; an inserted mark (`w:ins` or `w:moveTo`) starts a paragraph, as prose already shows, so it no longer warns; paragraph-mark changes are not listed as review entries, and property, run formatting, numbering and table structure changes (`w:pPrChange`, `w:rPrChange`, …) still warn |
| Comments | Text, author, and anchor in metadata, never in prose; `anchor` is the text between a comment's `w:commentRangeStart` and `w:commentRangeEnd` in the accepted view (insertions included, deletions omitted, tabs, line breaks, and paragraph boundaries as single spaces, ruby as in prose; a range that starts or ends inside a ruby covers the whole ruby), matched by comment ID in the body, notes, headers/footers, and text boxes, and `anchor_part` is the part holding the range start, so moving, widening, narrowing, or re-attaching a range makes companions stale while Word's comment renumbering, run splits, proofing marks, and bookmarks do not; a reference without a range (or an empty range) records `""`, a comment never referenced in a rendered part records `null` with one coverage warning, and a range missing its start or end runs from the start or to the end of its part with one warning; a text box is a separate story, so a range around its anchor does not cover the box's text and a range inside a box runs at most to the box's edges; from the comments-extended part (`word/commentsExtended.xml`, reached through the document's relationship) each comment records `resolved` (`w15:done`) and `reply_to` (the 0-based position, in comments-part order, of the comment named by `w15:paraIdParent`), matched through the `w14:paraId` of the comment's last paragraph, so resolving, reopening, replying, and re-parenting make companions stale while Word's regenerated comment IDs and paraIds do not; both are `null` when there is no comments-extended part or matching `w15:commentEx`, and `reply_to` is `null` for a top-level comment or a parent that matches no comment; raw IDs, paraIds, and durable IDs are never recorded; dates, rich formatting, `commentsIds.xml`, and `commentsExtensible.xml` not compared |
| Hyperlinks | Accepted visible text in prose; label and destination in metadata, without fetching the URL; a `HYPERLINK` field (complex or `w:fldSimple`, command matched case-insensitively), as Word writes after Insert ▸ Field, in pasted content, mail-merge templates and converted documents, is recorded the same way, `{"text", "target", "part"}`, in document order where the field ends, among `w:hyperlink` entries, so a field link and a `w:hyperlink` with the same label and destination read the same and `review` shows a changed field link as `~ link "label": old → new`: `text` is the field's result as prose shows it (`""` when nothing of it shows, as for a `HYPERLINK` nested in another field's code or one without a `separate`), and `target` is the instruction's first argument that is not a switch (quoted arguments unquoted, with `\"` and `\\` unescaped), followed by `#anchor` for a `\l "anchor"` switch (any case), or `#anchor` alone without a URL, or `""` with neither; the `\o` tooltip and `\t` target-frame switches (with their arguments), `\m`, `\n`, `\h` and `\*` format switches are ignored here but still change the field's fingerprint; companions of documents with `HYPERLINK` fields go stale once after upgrading to this behaviour |
| Fields/citations | Saved display text in prose, except for volatile fields; normalized instruction fingerprint and first command token in metadata; never recalculate fields or manage Zotero; a volatile field, whose result Word and LibreOffice recompute without an edit (`DATE`, `TIME`, `SAVEDATE`, `PRINTDATE`, `EDITTIME`, `REVNUM`, `PAGE`, `NUMPAGES`, `SECTIONPAGES`, `SECTION`, `PAGEREF`, `NUMWORDS`, `NUMCHARS`, `FILESIZE`, matched case-insensitively on the instruction's first word), shows as its uppercase command in brackets (`[DATE]`, `[PAGE]`, `[PAGEREF]`, …) in place of its result, in prose, comment anchors, comment text and tracked-change text, with one coverage warning, so a save without edits, a re-open on a later day or a re-paginated document changes none of them: a complex field's token sits at its `separate`, and everything in its result up to its `end` (runs, breaks, symbols, fields nested there) shows nothing, while a `w:fldSimple`'s token replaces its runs; a volatile field without a `separate`, nested in another field's code, or inside a tracked deletion shows nothing in prose, and a deleted field's tracked-change text shows its token; a tracked change inside a volatile field's result has empty text; its code is still fingerprinted, so changing a date's format switch makes companions stale; the fingerprint leaves out an unquoted `\* MERGEFORMAT` or `\* MERGEFORMATINET` switch (any case, with or without a space after `\*`), which Word adds to fields inserted through Insert ▸ Field and LibreOffice drops, because it only keeps the result's manual formatting when the field updates; other `\*` switches (`\* Upper`, `\* roman`, `\* CHARFORMAT`, …) still count, and the recorded command and prose are unchanged; a caption number from a `SEQ` field, which Word renumbers as soon as a caption is inserted, shows as `[SEQ]` the same way, with its own coverage warning, so one caption inserted early adds one caption line instead of changing every later one; a `SEQ` with an unquoted `\h` switch (any case) and no `\*` format switch, which overrides it, shows nothing and adds no warning, as in Word, and a locked one (`w:fldLock` on its `begin` or `w:fldSimple`) or one with a `\r` reset keeps its saved result, because Word does not renumber it; a `SEQ` field's code is still fingerprinted, so changing its identifier or switches makes companions stale; companions of documents with `SEQ` fields go stale once after upgrading to this behaviour; a chapter number from a `STYLEREF` field with an unquoted paragraph-number switch (`\n`, `\r`, `\w` or `\s`, any case), as in Word's chapter-numbered captions (`Figure { STYLEREF 1 \s }-{ SEQ Figure \* ARABIC \s 1 }`), shows as `[STYLEREF]` the same way, with its own coverage warning, so one chapter inserted early adds one heading and its captions instead of changing every later chapter-numbered caption; a `STYLEREF` without one of those switches (the heading's text, or `\p`, `\l` or `\t` alone) or a locked one keeps its saved result and adds no warning; its code is still fingerprinted, so changing its switches makes companions stale; companions of documents with such `STYLEREF` fields go stale once after upgrading to this behaviour; an automatic paragraph number from a `LISTNUM`, `AUTONUM`, `AUTONUMLGL` or `AUTONUMOUT` field (matched case-insensitively), which Word renumbers as soon as a paragraph holding one is inserted, shows as `[LISTNUM]`, `[AUTONUM]`, `[AUTONUMLGL]` or `[AUTONUMOUT]` the same way, with one coverage warning shared by the four, so one clause inserted early adds one clause line instead of changing every later one; a `LISTNUM` with an unquoted `\s` start-at switch (any case) or a locked one keeps its saved result and adds no warning, while `AUTONUM`'s switches (`\s` separator, `\e`) never fix its number, so only a locked `AUTONUM` keeps its saved result; their codes are still fingerprinted, so changing a switch makes companions stale; companions of documents with such fields go stale once after upgrading to this behaviour; `CREATEDATE`, `REF`, `NOTEREF` (so a cross-reference whose cached result changes is still a changed line), `TOC` (whose entry text still renders, its `PAGEREF`s as tokens), `HYPERLINK` (also recorded in hyperlinks metadata with its destination; see Hyperlinks), citations and every other field keep their saved result; companions of documents with volatile fields go stale once after upgrading to this behaviour; a field nested in another field's code (between its `begin` and `separate`, e.g. the `PAGE` in `{ IF { PAGE } < { NUMPAGES } "Continued on next page" "" }`, or a `w:fldSimple` there) shows nothing in prose or comment anchors, including its result runs, breaks, tabs, symbols, form-field state, text boxes and any fields nested in it, because Word shows only the outer field's result (fields, images and objects inside are still recorded); a text box is its own story here too, so a field code left open around its anchor does not hide the box's fields; each nested field's code is still recorded as its own field entry, so changing it makes companions stale while a refreshed hidden result does not; fields in a field's result (a TOC's `PAGEREF`, as `[PAGEREF]`) still render, as does stray text directly in a top-level field's code; a field missing its `separate` or `end` (warned as unclosed) leaves its code, or the code of the field it sits in, open to the end of its part (or of its text box, where it is closed), so the results of fields after it there are hidden too; companions of documents with fields nested in another field's code go stale once after upgrading to this behaviour |
| Legacy form fields | A `FORMCHECKBOX` or `FORMDROPDOWN` field's state, which Word keeps in the `w:ffData` of the field's begin `w:fldChar` and never writes as display text, is recorded in its field entry as `form`, so ticking a box or choosing another dropdown entry makes companions stale; a checkbox records `checked` (`w:checked`, else `w:default`, else unchecked; an element without `w:val` is checked, as for any on/off value), and a dropdown its `entries` (`w:listEntry`, in order) and the `selected` entry's text (the zero-based `w:result`, else `w:default`, else 0; `null` when that index names no entry); the state is also shown in prose where the field begins, from the same recorded values: a checkbox as `☒` (checked) or `☐` (unchecked), and a dropdown as its selected entry's text, or nothing when `selected` is `null`, so the answer also changes the prose line the field sits on (the entry list is metadata only); a form field inside a tracked deletion or in an unselected `mc:AlternateContent` copy shows nothing, and result runs a checkbox or dropdown may carry (Word writes none) still render after its state; the field's name (`w:name`) is not recorded or compared, because readers never see it, Word generates it (`Check1`, `Dropdown1`) and keeps it on a copied field, and LibreOffice names every unnamed field and renames duplicates (`Bookmark`, `Check1 Copy 1`) on each save, so renaming a form field alone is no change, and companions of documents with these fields went stale once when names were left out; macros, help and status text, enabled state, and checkbox size are not compared and no longer warn; a text input (`FORMTEXT`) records no form state, because its value is already its display text, and its settings (`w:textInput`: type, default, maximum length, format) keep their unsupported-construct warnings; a form field inside a tracked deletion is not recorded, like any field there; content-control (`w:sdt`) checkboxes need no form state, because their glyph is prose text |
| Text boxes | Text inside modern (`mc:AlternateContent`) and legacy VML text boxes, rendered with the normal paragraph/table rules between `[Text box]` and `[/Text box]` markers right after the anchoring paragraph, in document order; one copy only (the first `mc:Choice` holding text, otherwise `mc:Fallback`); works in table cells, headers/footers, and nested boxes; position, anchoring, wrapping, and shape formatting are not compared and trigger one coverage warning; a shape with no text of its own is not a text box here: the continuation boxes of a linked-box chain (`wps:linkedTxbx`; the first box holds the whole story) keep the placeholder and omission warnings in the next row, so how a story flows across linked boxes is not compared, and other shapes without text show as `[Shape]` lines (see Drawings) |
| Images | A `w:drawing` whose every graphic (`a:graphicData`) holds only pictures (`pic:pic`), a `w:pict` holding only legacy VML pictures (only `v:shapetype` elements, with their usual `v:stroke`, `v:formulas`, `v:path` and `o:lock`, and at least one `v:shape`, each holding exactly one `v:imagedata` with an `r:id` or `o:relid` and otherwise only `v:stroke`, `v:path`, `v:formulas`, `v:shadow`, `o:lock`, `w10:wrap`, `w10:anchorlock`, and a `v:fill` without an image), as Word writes picture watermarks and pictures in documents converted from `.doc`, or an `mc:AlternateContent` whose chosen copy holds only such drawings (directly or in picture-only runs), shows each picture in prose exactly where the placeholder was, inline or floating (`wp:inline`, `wp:anchor`), as `[Image <hash>: <label>]`, several in one drawing joined by one space in document order: the hash is the first 8 hex digits of the SHA-256 recorded for its first image (the `a:blip`, not the SVG copy Word stores beside it), or `linked` for an external picture (never fetched) and `missing` for one whose relationship or media part is missing; the label is its recorded alt text (for a VML picture, its shape's `alt`), else its alt title, whitespace-normalised with `\` and `]` escaped as `\\` and `\]`, and `[Image <hash>]` has none; the line is never split into sentence lines, so alt text holding `. ` stays on it; such a drawing gets no `Unsupported drawing` (or `Unsupported pict`) warning, and such a `w:pict` no generic unsupported-construct warnings for its VML markup; so swapping a picture changes one prose line (`review --word-diff` marks only the hash), editing its alt text changes one prose line, and renamed media parts or renumbered relationships with identical bytes change nothing; a picture inside a tracked deletion or in a field nested in another field's code shows nothing; groups, canvases, shapes, a picture grouped with a text box, a `pic:pic` without an image reference, and a drawing mixing a picture with anything else keep their placeholders and warnings, as do VML WordArt (`v:textpath`), VML text boxes (`v:textbox`), VML groups (`v:group`), `v:rect`, `v:oval` and other shapes that are not a `v:shape`, a `v:shape` with an image `v:fill` or more than one `v:imagedata`, a `w:pict` mixing a picture with any of these, OLE object previews (`v:imagedata` inside `w:object`), and a VML picture inside an inline `mc:AlternateContent` that keeps its placeholder (for example, one whose chosen copy mixes text with a picture); a VML picture's `v:imagedata/@o:title` is not a label; in an unchosen copy of a block-level `mc:AlternateContent`, whose prose is still read, a picture drawing or VML picture shows its line too but is not recorded, so its media part is read and no longer warns as unrendered; companions of documents with pictures go stale once after upgrading to this behaviour, and those with VML pictures once more after upgrading to VML picture lines; every DrawingML (`a:blip`, including its SVG copy) and legacy VML (`v:imagedata`) image in the body, headers/footers, notes, and text boxes is recorded in metadata by the SHA-256 and size of its media part (external links by target, never fetched), so swapping, adding, removing, or reordering images makes companions stale; renamed media parts with identical bytes do not; each image's alt text (`wp:docPr/@descr`, else the picture's own `pic:cNvPr/@descr`; a VML shape's `alt`) and alt title (`@title`, recorded apart) is recorded with it, so editing, adding, or removing alt text makes companions stale, while a group's alt text and alt text of charts, diagrams and other non-picture drawings are not recorded; size, position, cropping, pixels, and images in comments are not compared and trigger one coverage warning; a missing image relationship or media part is recorded without a hash and warns |
| Equations and symbols | Each equation is shown in prose as deterministic linear text, `[Math: …]` (see [Equations as linear text](#equations-as-linear-text)), in its paragraph (inline `m:oMath`/`m:oMathPara`) or as a paragraph of its own (math directly in the body or a table cell), with one coverage note that layout, fonts, and alignment are not compared; a `w:sym` in the Symbol font (any letter case) whose code (`F020`–`F0FF`, or the same code as `0020`–`00FF`) is in the standard Adobe Symbol encoding is shown as its Unicode character (`α`, `≤`, `→`) in prose, `[Math: …]`, tracked-change text, comment text and comment anchors, with one coverage note; a `w:sym` in any other font (Wingdings, Webdings, …), with a code outside that encoding, or with a code whose only Unicode equivalent is in the Private Use Area (the radical, arrow and integral extenders and the bracket and brace pieces) keeps the `[Unsupported sym]` placeholder and its omission warning, and is left out of tracked-change and comment text; a `w:sym` in an ordinary text font, as text pasted from some legal databases arrives one `w:sym` per character (`<w:sym w:font="Times New Roman" w:char="0065"/>` for `e`), is text: it reads as the character its code names (one to four hex digits, any letter case), exactly as the same character in a `w:t` would, in prose, `[Math: …]`, tracked-change text, comment text and anchors, sentence lines and `formatting` spans, inside hidden fields and hidden text as run text is, with no coverage note, warning or `objects` entry, so an edit to it shows in the prose diff and a save that turns it into `w:t` text or changes its hex letter case changes nothing; a font is a symbol font, whose `w:sym` stays a symbol, when the font table (the part `word/document.xml` relates to as its font table, else `word/fontTable.xml`) lists it by name (case-insensitively; the first entry wins) with `w:charset` `02`, or when the table does not list it or lists it without a `w:charset` and its name is Symbol, Wingdings, Wingdings 2, Wingdings 3, Webdings, Marlett, MT Extra, ZapfDingbats or Zapf Dingbats; a code in the Private Use Area (`E000`–`F8FF`, where symbol fonts put their glyphs, such as `F000`), a control character (`0000`–`001F`, `007F`–`009F`), a surrogate or a malformed code (empty, not hex, five or more digits) keeps the placeholder, its warning and its `symbol` entry in any font; the risk: a font that is really a symbol font but that neither the font table nor that list marks as one shows a letter where Word shows a glyph, which still changes when edited; companions of documents with an ordinary-font `w:sym` go stale once after upgrading to this behaviour; no `w:sym` gets the generic unsupported-construct warning, since each is fingerprinted or read as text; each outermost OMML equation (`m:oMathPara`, or an `m:oMath` outside one) and each symbol-font `w:sym` in the body, headers/footers, notes, and text boxes is recorded in metadata, so editing, adding, removing, or reordering one makes companions stale; an equation is recorded by the SHA-256 of a canonical form of its accepted view (tracked deletions dropped, insertions kept; run formatting `w:rPr`, control formatting `m:ctrlPr`, `rsid*`/`w14:paraId`/`w14:textId` attributes, proofing marks, bookmarks, and comment markers left out; `m:t` text and the other `m:*Pr` structure kept), so the fingerprint covers OMML structure and text, not how Word draws it, and a formatting-only re-save stays fresh; a symbol is recorded by its font and character code; equations inside tracked deletions or comments are not recorded, and only the chosen `mc:AlternateContent` copy is read, as for images |
| Charts, SmartArt, embedded objects, imported chunks | Placeholders (`[Unsupported drawing]`, `[Unsupported object]`, `[Unsupported altChunk]`) and omission warnings in prose, except chart labels and SmartArt diagram text; a DrawingML chart (`c:chart`) whose chart part holds at least one label is shown between `[Chart]` and `[/Chart]` markers right after its anchoring paragraph, as for text boxes, one line per label in this order: `Title:` from `c:chart/c:title` (none when the title has no text of its own; Word's automatic title is never inferred, so `c:autoTitleDeleted` is ignored, as Office ignores it when `c:title` is present), `Axis title:` for each titled `c:catAx`, `c:valAx`, `c:dateAx` and `c:serAx` in document order, `Series:` for each named `c:ser` of every chart-type group in document order, and `Category:` lines from string category caches only (`c:strRef/c:strCache`, `c:strLit`, and `c:multiLvlStrRef/c:multiLvlStrCache`, which joins the points its levels hold at a category's index from the outermost to the innermost with ` / `, so an outer label shows once, on the first category of its group, as Word stores it), points in `idx` order with empty ones left out; categories every series with string categories shares are listed once after the series, otherwise each series's categories follow its `Series:` line; at most 200 category lines per chart, then one `Category: … (N more)` line; label text is rich text (`c:rich` paragraphs: runs and fields, a line break as a space, each normalised and joined by a space), else the cached string (`c:strRef/c:strCache`), else a literal (`c:v`), so it is what Word last cached, which can lag the embedded workbook; data values, numeric and date categories (`c:numRef`, `c:numLit`), data labels, legend entries, trendlines and formatting are not shown, and one coverage warning says so; the drawing then has no placeholder or omission warning of its own, unless it also holds a picture, or a chart or diagram that is not shown (the unchosen copy of an `mc:AlternateContent`, such as a fallback picture, does not count); a chart whose relationship is missing or external, whose part is missing, or whose part holds no label keeps the placeholder and warnings, as does an Office 2016 chart (`cx:chart`); the chart part is parsed under the same size limits as other parsed parts, so one over 16 MiB, or one that is not well-formed XML, fails the export; a SmartArt diagram whose data part (`r:dm`) can be read is shown as an outline between `[Diagram]` and `[/Diagram]` markers right after its anchoring paragraph, as for text boxes: one `- ` line per node point (`dgm:pt` with no `type` or `type="node"`, and an assistant point, `type="asst"`, with text), whose text is its `dgm:t` paragraphs (runs and fields, a line break as a space), each normalised and joined by a space, split into sentence lines like a list item; the lines follow the `parOf` connections (`dgm:cxn` with no `type` or `type="parOf"`) depth-first from the `doc` point, siblings by `srcOrd` and then connection order, each level indented two more spaces (at most 20 levels, as for lists), each point at most once, so cycles and self-loops terminate; node points the outline never reaches follow it at the top level in point-list order, with one coverage warning; points with empty text are left out, and a diagram whose node points are all empty shows `(empty)`; the document, transition (`parTrans`, `sibTrans`) and presentation (`pres`) points hold no prose; one coverage warning says layout, shapes and formatting are not shown; the drawing then has no placeholder or omission warning of its own, unless it also holds a picture, or a chart or diagram that is not shown (the unchosen copy of an `mc:AlternateContent`, such as a fallback picture, does not count); a diagram whose data relationship is missing or external, whose data part is missing, or whose data part has no node points keeps the placeholder and warnings; the data part is parsed under the same size limits as other parsed parts, so one over 16 MiB fails the export; each DrawingML chart (`c:chart`), SmartArt diagram (`dgm:relIds`), OLE object (`o:OLEObject`) and imported chunk (`w:altChunk`) in the body, headers/footers, notes, and text boxes is recorded in metadata by the SHA-256 of the part it points to (the chart part, which holds the cached values a reader sees; the diagram's data part, `r:dm`; the embedding; the chunk), so editing, adding, removing, or reordering one makes companions stale; renaming a part with identical bytes does not; a chart part is hashed from a canonical form (tag, sorted attributes, text and children, as JSON) in which each `c:axId` and `c:crossAx` value is replaced by the order in which that value first appears in the part, so a save that only renumbers the axes, as LibreOffice does on every save, stays fresh, while a changed cached value or label, an added or removed axis, or an axis that now crosses a different axis is a change; a chart part that cannot be parsed within the size limits is hashed from its raw bytes; the other parts are hashed from their raw bytes; the fingerprint covers the stored part, not how Word draws it, so a Word re-save that rewrites the part without a visible edit also makes companions stale; a chart's embedded workbook, a diagram's layout, quick-style, and colour parts, and the preview images of embedded objects are not compared and keep their unrendered-part warnings; a linked OLE object (external relationship) is recorded by target and never fetched; a missing relationship or part is recorded without a hash and warns; objects in tracked deletions or comments are not recorded, and only the chosen `mc:AlternateContent` copy is read, as for images, so an Office 2016 chart (`cx:chart`, e.g. waterfall or sunburst) whose compatibility copy is a text box is not recorded and its part keeps its unrendered-part warning; a part that cannot be read (e.g. corrupt compressed data) fails the export, as for images |
| WordArt | Legacy VML WordArt (`v:textpath` with a `string`) shows as `[Unsupported pict]` in prose; its text is recorded in metadata, whitespace-normalised, in the body, headers/footers, notes, and text boxes, so editing, adding, or removing it makes companions stale; WordArt in tracked deletions or comments is not recorded, and only the chosen `mc:AlternateContent` copy is read, as for images; DrawingML WordArt is a text box and renders in prose |
| Form controls | An ActiveX form control, as Word keeps each field of a web form pasted into a document (`DefaultOcxName…` controls with `ax:persistence="persistStream"`), is a `w:object` or `w:pict` holding the control's VML preview (`v:shapetype`, a `v:shape` whose `v:imagedata` is a WMF picture of it) and a `w:control` whose `r:id` points at its activeX part; such a `w:object` or `w:pict`, holding beside its `w:control` elements only VML markup with no text box (`w:txbxContent`) or OLE object (`o:OLEObject`), shows in prose exactly where the placeholder was as `[Form control]`, once per control, adjacent ones touching as adjacent pictures do; the line is never split into sentence lines; no kind word (checkbox, text box, …) is shown, because the class ID → kind mapping for these HTML form controls could not be confirmed from a public source; each control is recorded in `objects` as `{"kind": "form control", "part": …, "class": …, "sha256": …}`, where `class` is its activeX part's `ax:classid` as written and `sha256` hashes the activeX part's canonical form (tag, sorted attributes, stripped text and children, as JSON) with each relationship ID replaced by the SHA-256 of the part it points to, so it covers the class ID, `ax:persistence`, the `ax:ocxPr` properties of a `persistPropertyBag` control and the bytes of the binary part (`activeXN.bin`) a `persistStream` or `persistStorage` control keeps its state in, but not part names: renumbering the activeX parts with identical bytes changes nothing, while ticking a pasted checkbox or changing a pasted text field's value makes `check` stale and `review` reports `~ form control 3 (word/document.xml) changed`; adding or removing a control changes the prose line and adds or removes an object; a missing or unreadable relationship, activeX part or binary part reads `[Form control]` too, records `sha256: null` (and `class: null` when the activeX part is missing) and warns that some objects are recorded without a hash; a linked control (external relationship) is recorded by `target`, never fetched; an activeX part that cannot be parsed within the XML caps is hashed from its raw bytes; the control's markup gets no placeholder or generic unsupported-construct warnings, its activeX and binary parts no unrendered-part warnings, and its preview pictures are not recorded as images and do not warn as unrendered parts, unless something else refers to the same media part (a picture elsewhere keeps its image entry; a part another story part relates to, or another element refers to, such as an OLE object's preview or a control in a tracked deletion, keeps its unrendered-part warning); one coverage warning is added instead: "Form controls (ActiveX) are shown as [Form control] lines; their state is fingerprinted, not shown, so a changed value makes check stale."; the control's kind, value, size, position and preview picture are not shown or compared; a control inside a tracked deletion or `w:moveFrom` shows nothing and is not recorded, and its parts keep their unrendered-part warnings; a control in a comment shows nothing, since comment text is read as plain text, and keeps its warnings; a control inside an `mc:AlternateContent` shown as a placeholder keeps that placeholder; legacy form fields (`FORMCHECKBOX`, `FORMDROPDOWN`, `FORMTEXT`), content controls (`w:sdt`), OLE objects and a `w:object` with neither `w:control` nor `o:OLEObject` are unchanged; LibreOffice converts these controls to pictures on save, so a LibreOffice re-save reads as `[Form control]` → `[Image …]`; companions of documents with ActiveX controls go stale once after upgrading to this behaviour |
| Drawings | Omission warnings and placeholders (e.g. `[Unsupported drawing]`) for common inline constructs, including a picture grouped with a text box; an empty `w:pict` (no child elements, as some documents hold in body runs), which Word shows as nothing and a LibreOffice save drops, shows nothing in prose and adds no placeholder, warning, image or object, so the save changes nothing (companions of documents with one go stale once after upgrading to this behaviour); a `w:pict` with any child element is read as described here; a drawing holding only pictures, and a `w:pict` holding only VML pictures, shows them as `[Image …]` lines instead (see Images), and such a `w:pict` gets no generic unsupported-construct warnings for its VML markup; a `w:drawing` whose every graphic holds only a picture (`pic:pic`), a chart (`c:chart`) or a SmartArt diagram (`dgm:relIds`), or an `mc:AlternateContent` whose chosen copy holds only such drawings, gets no generic unsupported-construct warnings for its drawing markup, because those are recorded and noted on their own (and the placeholder warning stays where the content is not shown); a shape that holds no text shows in prose exactly where the placeholder was, inline or floating, as `[Shape: <label>]`, or `[Shape]` without a label: a `w:drawing` whose every graphic holds only DrawingML shapes (`wps:wsp`, connectors included) with no text box (`wps:txbx`, `w:txbxContent`), linked text box (`wps:linkedTxbx`), picture fill (`a:blip`) or ink (`contentPart`); a `w:pict` holding only `v:shapetype` elements and at least one `v:rect`, `v:roundrect`, `v:oval`, `v:line`, `v:polyline`, `v:arc`, `v:curve` or `v:shape` with nothing below it but presentation markup (`v:fill` without an image, `v:stroke`, `v:shadow`, `v:path`, `v:formulas`, `v:handles`, `o:lock`, `o:extrusion`, `o:callout`, `o:skew`, `o:complex`, `w10:wrap`, `w10:anchorlock`, `w10:border*` and the like) and no image reference, so no text box (`v:textbox`), picture (`v:imagedata`), image fill or WordArt (`v:textpath`); or an `mc:AlternateContent` whose chosen copy holds only such drawings (directly or in runs with nothing else but `w:rPr`), as Word writes the empty rectangle it pastes for an image it could not fetch (with the image URL as alt text), arrows and connectors, plain rectangles and lines, and its horizontal line (`v:rect o:hr="t"`); the label is the drawing's `wp:docPr/@descr`, else its `@title`, or a VML shape's `alt`, whitespace-normalised with `\` and `]` escaped as `\\` and `\]`; several shapes in one drawing, `w:pict` or copy are joined by one space in document order; the line is never split into sentence lines; a horizontal line reads `[Shape]` like any other shape, because LibreOffice drops `o:hr` on save (and turns the line into an `mc:AlternateContent` DrawingML rectangle), so a separate token would change the prose of a save without edits; such a shape's markup gets no placeholder or generic unsupported-construct warnings, and one coverage warning is added instead: "Shapes without text are shown as [Shape] lines with their alt text; their kind, size, position and formatting are not compared."; so adding, removing or moving a shape, or editing its alt text, changes the prose, while its kind, geometry, fill, line, size and position are not compared and nothing about it is recorded in metadata; a shape inside a tracked deletion or in a field nested in another field's code shows nothing; a shape in a comment shows nothing either, since comment text is read as plain text, and keeps its placeholder warnings; a hyperlink on a shape (`a:hlinkClick`) is not recorded, as for pictures; LibreOffice moves a floating shape's anchor run to the start of its paragraph on save, so a floating shape anchored mid-paragraph moves there in the prose, as for text boxes; companions of documents with shapes without text go stale once after upgrading to this behaviour; a drawing holding anything else, such as a group (`wpg:wgp`, `v:group`, even of shapes without text), a canvas (`wpc:wpc`), a shape mixed with a picture, chart, diagram or text box, WordArt, ink, or an Office 2016 chart (`cx:chart`), still warns (an ActiveX form control has its own line, see the Form controls row); no rendering, OCR, object execution, or text extraction from embedded objects; chart labels are shown in a `[Chart]` block and SmartArt diagram text as a `[Diagram]` outline (see the row above), but not chart data values or how Word draws the chart, nor the diagram's drawing part (`dsp:` cached shapes), layout, quick-style or colour parts, or how Word lays it out |
| Strikethrough, superscript and subscript | Recorded in metadata, never in prose: each run of visible accepted text with an effective strikethrough (`w:strike`), double strikethrough (`w:dstrike`), superscript or subscript (`w:vertAlign`) is recorded as `{"kind", "text", "part", "before"}` in `formatting`, in the order parts are read (the body, then notes, then headers and footers, as for other metadata), with `kind` one of `strikethrough`, `double strikethrough`, `superscript` or `subscript`, `text` the span's whitespace-normalised text, and `before` up to 30 characters of the same paragraph's visible text before it, cut at a word boundary (`""` at the paragraph's start); neighbouring runs of one kind in one paragraph are one span, however Word split them (proofing marks, bookmarks, comment markers, differing `rsid*`), strike and vertical alignment are spanned independently, and empty and whitespace-only spans are dropped; the text of note reference marks, field results, equations, pictures and placeholders is left out of spans and their context, so a struck clause around a footnote reference or a cross-reference is one span, and a changed picture or field result is reported once, in its own section; a run's value is resolved from its direct `w:rPr` (absolute), then its `w:rStyle` character style (else the default character style) and the paragraph's `w:pStyle` (else the default paragraph style; a style ID no style defines counts as none, and the last style marked `w:default` for its type is the default), each through its `w:basedOn` chain, then `w:docDefaults`; strike follows ECMA-376's rule for toggle properties, so each style level that turns it on (document defaults, and each style of the paragraph and character style chains) toggles it, and a strike set in both the paragraph and the character style, or in a style and the style it is based on, cancels out, while direct formatting sets it outright; double strikethrough is not a toggle property, so its nearest setting wins, and `w:vertAlign w:val="baseline"` cancels an inherited superscript or subscript; when both strikes apply, double strikethrough is recorded; the key is written only when a document has an entry, so documents using none of these keep their companions, and documents that use them (ordinals such as "1st", chemical formulas, manually superscripted citations) go stale once after upgrading to this behaviour; covers the body, tables, headers and footers, footnotes and endnotes, and text boxes; not recorded: table-style run properties, footnote and endnote reference marks and comment reference marks, field codes and results (including superscripted citation fields, which are fingerprinted as fields), equations (fingerprinted as objects), text inside tracked deletions and moves away (tracked insertions are recorded), the unselected copy of an `mc:AlternateContent`, and comment text; `review` lists them under **Strikethrough, superscript and subscript**, as `+ added strikethrough: "…"`, `- removed superscript: "5" after "The dose is 10"`, with `in footer` and the like outside the body, the same text and context changing kind as `~ "5" after "The dose is 10": superscript → subscript`, and one span whose text or context alone changed (an edit just before a superscript, or inside a struck clause) as `~ superscript: "5" after "The dose is 10" → "5" after "The dosage is 10"`; a text box anchored in a field result is its own story, so its formatting is recorded |
| Bold/italic, underline, highlight, fonts, colors, caps, raised/lowered text (`w:position`), table-style run formatting, tracked formatting changes (`w:rPrChange`), other styles, pagination/layout | Not compared; always disclosed in coverage warning (whose text is unchanged) |

Tracked text inclusion is an **accept-insertions/omit-deletions view**, not Word's
complete Accept All Changes implementation. Paragraph-mark deletion across a
table or other container, list/table revisions, tracked formatting, moves expressed in unusual structures, and nesting
can differ from Word's result. These constructs are reported where detected;
review them in Word. Deleted table rows (`w:trPr/w:del`) are omitted from prose, and the tracked
changes inside them are recorded in review metadata like any other; only a deleted row holding visible
text outside a tracked deletion, which drops out of prose without a review entry, warns (tracked
paragraph-mark changes inside a deleted row, which Word writes with it, do not). Inserted rows
(`w:trPr/w:ins`) are shown. Comment text is plain text;
hyperlinks/fields inside comments are not separately interpreted.

Hidden text is included and triggers a visibility warning; formatting is not used
to decide what Word would display. Unknown Word/XML constructs trigger conservative warnings; a comment's `w:annotationRef` mark is known and does not, nor do ruby (`w:ruby`, `w:rt`, `w:rubyBase`, `w:rubyPr`), positional tabs (`w:ptab`), bidirectional runs (`w:dir`, `w:bdo`), a table row's property exceptions (`w:tblPrEx`), which hold properties only, like `w:trPr`, a tracked deletion's field code (`w:delInstrText`), which is not part of the accepted view and is not recorded in field metadata, or a tracked row insertion or deletion (`w:ins`, `w:del` in `w:trPr`); tracked row formatting (`w:trPrChange`) and tracked cell insertions, deletions and merges (`w:cellIns`, `w:cellDel`, `w:cellMerge`) still warn. Extra package parts
are listed as unrendered; their bytes are not hashed. Media parts hashed as images
(see below) are not listed; media nothing references still is. Some save-only parts
that hold no document content are deliberately ignored: `docProps`, settings, web
settings, font tables, themes, Word 2010's copy of the styles (`stylesWithEffects.xml`),
comment authors' co-authoring identities (`people.xml`), and a glossary's own support
parts (its settings, fonts, styles and theme); the glossary document itself is still
listed. An empty Word bibliography store (a `customXml` item whose `b:Sources` holds no
`b:Source`) and its item properties are not listed; a filled or unreadable one, and
any other `customXml` item, still is. Numbering
definitions are read only for the list levels that list items (not headings) use, so edits to
unused definitions and renumbered list IDs do not change companions. Counter
values (which number an item shows, every numbered item reads `1.`) and list layout
can still change without a companion update.

Companions of documents with numbered list items go stale once after upgrading to the
`1.` marker; companions of documents with only bulleted lists, or without lists, do not
change.
Unsupported assets can change while warning text remains identical. The `partial-prose`
coverage marker and CLI wording apply even when there are no specific warnings.
No claim of a complete/unchanged document is made. This is a modest coverage report,
not an audit of every OOXML relationship or layout semantic.

Metadata contains only schema/view/coverage, warnings, review text/authors, link
destinations, field fingerprints and legacy form field state, list formats, image hashes, and equation, symbol, and object part fingerprints. `lists` has one entry per
list used by a rendered list paragraph, numbered 1, 2, … by first use (not by
Word's `numId`, which can change on save), with the part where it is first used
and the format, level text, and start value of each level its items use.
`list_runs` records which list and level each list item belongs to, as runs of
consecutive list items (other paragraphs in between are skipped) of the same list
and level in the same part, so moving an item between lists, or between levels
that its paragraph style selects without changing the prose indentation, is a
metadata change; inserting an item changes only one count. A list is the Word
numbering instance the item counts in (see the Lists row), numbered by first use,
so moving an item between two `w:num`s that continue one count is no change. `images` has one entry per image reference in
traversal order with its story `part` and either `sha256`/`bytes` of the media
part (internal) or `target` (external link); a dangling reference has a null
`sha256`. An image with alt text also has `alt` (and `alt_title` for a title),
whitespace-normalised; the keys are present only when non-empty, so images
without alt text keep the metadata they had. Media file names are not recorded because Word renumbers them on save,
so order plus hash is the comparison, and re-encoded images are a real change.
The chosen `mc:AlternateContent` copy is read once: the text box branch, else
the equation branch, else the first `mc:Choice` (or `mc:Fallback`). `objects` lists equations, symbols, charts, diagrams,
embedded objects, form controls, imported chunks, and WordArt in one traversal order, each with its story
`part`: `{"kind": "equation", "sha256": …}` (the canonical accepted-view hash
above), `{"kind": "WordArt", "text": …}` (a VML `v:textpath` string), `{"kind": "symbol", "font": …, "char": …}` (`w:font` and `w:char`,
uppercased), or `{"kind": "chart" | "diagram" | "embedded object" | "imported
chunk", "sha256": …}` (the part it points to: a chart part's canonical form, with axis IDs numbered by first appearance, else the raw bytes; an embedded object
also records its `prog_id`, and a linked one `target` instead of `sha256`; a
dangling reference has a null `sha256`), or `{"kind": "form control", "class":
…, "sha256": …}` (an ActiveX control's `ax:classid` as written and the hash of its
activeX part's canonical form, which covers its properties and the bytes of its
binary part; see Form controls above; a linked one records `target` instead of
`sha256`, and a dangling reference has a null `sha256`). Part names are not recorded, as for
images. The key is present only when the list is non-empty, so documents without
any of these keep the metadata they had. A field entry has a `form` key only for a
legacy checkbox or dropdown form field: `{"type": "checkbox",
"checked": true | false}` or `{"type": "dropdown", "entries": […],
"selected": … | null}` (the field's name is not recorded), so other fields keep the metadata they had. Field fingerprints avoid huge Zotero JSON
payloads but only say a normalized code changed, not what that change means.
Arrays follow document traversal order; related parts and warnings sort
lexically. Internal part paths come from the package; no machine paths, save
counters, revision dates, or export timestamps are added. Hyperlink destinations
are retained literally and may themselves contain sensitive or local paths.

## The review report

`pilcrow review` compares the same two views the companions hold, the prose and
the metadata above, and describes their differences; it adds no new extraction.
It claims no more than they do: formatting, layout, and unrendered content can
differ while the report says "No supported prose or review changes detected".
Metadata entries are matched by aligning their full content, so an entry that
moved is reported as removed and added. A field change inside an aligned block
(a link target, an image hash, a list level's format) is described at that
position. Comments are worded as resolved, reopened, re-anchored, or edited only
when every other recorded field, including author, text, anchor and the parent
of a reply, identifies exactly one comment on each side, and resolved or
reopened only when both states are known; otherwise they fall back to removed
and added, or to a notice that the category changed. A reply is matched by its
parent's author, text, and anchor rather than its recorded position, so inserting
an earlier comment does not change it; when several comments share that identity,
the position is compared too, so moving a reply between them is still reported.
Replies are then compared through their parents' pairing: once a parent is matched
or worded as an edit, a reply to it counts as having the same parent, so editing,
re-anchoring, or resolving a parent gives no line for an unchanged reply, and a
reply that changed too is worded as an edit (describing its new parent). A reply
whose parent is removed, added, or cannot be paired is still removed and added.
An image whose media part goes missing or appears is listed as removed and added.
An image's alt text change is worded with both texts, `~ image 1
(word/document.xml) alt text: "A red cat" → "A blue dog"`, with `(none)` for alt
text added or removed. WordArt is listed with charts, diagrams, and embedded
objects, and a text change reads `~ WordArt 1 (word/document.xml): "SALE" →
"CLOSED"`.
Equations and symbols are numbered by kind (equation 1, 2, … and symbol 1, 2, …);
an equation at the same position of an aligned block is worded as changed, and a
symbol as its old and new character and font. An equation's linear text is
prose, so an edit inside it also shows in the prose diff as `-`/`+` lines (with
`--word-diff`, the marks land on the changed math text); the linear text does not
show layout, fonts, or alignment, which only the fingerprint covers. A Symbol-font
character is prose too, so changing α to β also shows as `-`/`+` lines.
Charts, diagrams, embedded objects, form controls, and imported chunks have their own section,
numbered by kind the same way; one at the same position whose part's hash changed
is worded as changed (`~ chart 1 (word/document.xml) changed`, with an embedded
object's ProgID before the part); a part that goes missing or appears, or a link
whose target changes, is listed as removed and added. An equation or symbol that only
moved past a chart, diagram, embedded object, or imported chunk, while each
section's own entries stay the same, is also reported as `Objects: equations or
symbols moved relative to charts, diagrams or embedded objects`.
A legacy checkbox or dropdown form field at the same position whose state alone
changed is worded with its old and new state, `~ field 1 (FORMCHECKBOX)
in word/document.xml: unchecked → checked` or `~ field 2 (FORMDROPDOWN)
in word/document.xml: "Yes" → "No"`, and a changed list of dropdown entries as
`entries changed`; a form field that changed kind is listed as removed and added,
with its state. Form field names are not compared, so a renamed field is no
change.
Long texts are shortened to 80 characters for display.

`pilcrow review --conflict PATH` reads the three index stages of one conflicted
document and prints two ordinary reports, base → ours and base → theirs, plus
the prose lines both reports changed. Overlap is found by aligning the base's
prose with each side's, as the prose diff does, so it is only as precise as that
alignment: a line moved on one side shows as removed and added, and an insertion
next to the other side's change counts as an overlap. Metadata overlap is named
by section only (`Comments`, `Images`), not by entry. "No prose line was changed
on both sides" says nothing about formatting, layout, or whether the two sides'
changes make sense together; Pilcrow never merges or resolves the document.
A modify/delete conflict (the base and one side) prints only the kept side's
report against the base and exits 1 for the deletion; an add/add conflict (both
sides, no base) compares ours with theirs directly, so nothing tells which
side's lines are new. Only the stages Git leaves at the named path are read, so
rename conflicts are not paired with the other path, and a path with one stage
left exits 2. `--conflict --all` reports every conflicted DOCX the same way, one
after another; conflicted `.pilcrow/` companions are not reviewed (re-export
them after resolving the DOCX). While the index holds conflicts,
`review --rev REV --all` names each conflicted DOCX on one line instead of
comparing the work tree's copy, which holds only one side.

## Normalization and sentence lines

- UTF-8, LF endings, terminal newline. Unicode, punctuation, numbers, and negations
  are retained. No stemming, case folding, Unicode composition, or spellchecking.
- Word run boundaries and run formatting do not introduce text boundaries.
- After joining runs, whitespace (including tabs and nonbreaking spaces) collapses
  to ordinary single spaces; leading/trailing paragraph whitespace is removed.
  Explicit Word line breaks create separate lines. XML source newlines are spaces.
  Empty paragraphs are omitted. Thus spacing and blank-paragraph layout changes
  are intentionally not reviewed. Nonbreaking and soft hyphen characters remain.
- Sentence breaks occur at `.`, `!`, `?`, or `…` followed by whitespace; closing quotes
  or brackets stay with the sentence. A small English abbreviation list (including
  `cf.` and `viz.`) and single-letter/initialism heuristic suppress common false
  splits. Decimals such as `3.14` have no whitespace and stay intact.
  Question/exclamation sentences and ordinary Unicode text are retained.
- A French closing guillemet `»` or `›` stays with the sentence it closes, even after
  a space or nonbreaking space: `Il a dit « Bonjour. » Puis il est parti.` is
  `Il a dit « Bonjour. »` and `Puis il est parti.` A guillemet attached to the next
  word (`Er ging. »Komm!«`) opens the next sentence, as does `«`. A straight `"` or
  `'` after a space also opens the next sentence (`end. "Next`).
- The Chinese and Japanese terminators `。`, `！`, `？`, and `．` end a sentence with no
  whitespace after them, so `中文句子一。中文句子二！` is two lines. A `．` between
  digits is a decimal point (`３．５`). When closers such as `」`, `』`, `）`, `】`,
  `〉`, `》`, `”`, or `’` follow, they stay with the sentence, which then ends only
  where whitespace follows them: `「こんにちは。」と言った。` is one line, while
  `「はい。」 次の文。` is two. A run of terminators that mixes these with `.`, `!`,
  `?`, or `…` (`本当？!`, `？…`) follows this rule as a whole.
- These terminators end a sentence like `.`, only where whitespace follows: the
  danda `।` and double danda `॥` (Devanagari, Bengali, Gurmukhi, Odia and other
  Indic scripts), the Arabic question mark `؟`, the Urdu full stop `۔`, the
  Armenian full stop `։`, the Ethiopic full stop `።` and question mark `፧`, the
  Myanmar section mark `။`, and the Khmer khan `។`. So
  `यह पहला वाक्य है। यह दूसरा वाक्य है।` is two lines, while `है।यह` stays one.
  Closing quotes and brackets after them stay with the sentence
  (`उसने कहा, “यह सही है।”`), and a run such as `?।` or `؟!` is one break. The
  lowercase rule below applies after them too, which matters only for Armenian,
  the one of these scripts with case. Thai and Lao have no sentence terminator,
  and the Tibetan shad `།` (which also separates phrases) and the Greek question
  mark `;` (the same character as a semicolon after Unicode normalization) do not
  end a sentence.
- A footnote or endnote reference (`[^footnote]`, `[^endnote]`) right after any of
  these terminators stays with the sentence it follows, which then ends after it:
  `Smith argued that markets clear.[^footnote] Jones disagreed.[^footnote]` is two
  lines, `Smith argued that markets clear.[^footnote]` and `Jones disagreed.[^footnote]`.
  References may sit before or after the closing quotes and brackets, several in a
  row (`"stop."[^footnote]`, `stop.[^footnote]"`, `claim.[^footnote][^endnote]`).
  Right after a Chinese or Japanese terminator a reference ends the sentence even
  with no whitespace after it (`本当。[^footnote]次に。` is two lines); after their
  closers, whitespace is still needed (`「本当？」[^footnote]と言った。` is one line).
  The rules below still look at the terminator itself, so a reference changes
  nothing about them: `et al.[^footnote] The`, `Art.[^footnote] 5`,
  `Claim.[^footnote] lowercase` and a typed paragraph number such as
  `1.[^footnote] Scope` keep the sentence going as they do without the reference,
  and so does `He said "no."[^footnote] Then`, because `no.` is on the abbreviation
  list. A reference before the full stop (`clear[^footnote]. Next`) or mid-sentence
  is not affected. Text that merely contains `[^footnote]` or `[^endnote]` typed in
  the document reads the same as a reference.
- A superscript citation right after a terminator is treated like a note reference: it
  stays with the sentence it follows, which then ends after it. So a paragraph cited
  in AMA, Vancouver or Nature style, `…a finding.` then a superscript `1,2`, then a
  space and `Next…`, exports as `…a finding.1,2` and `Next…` on separate lines; the
  citation's characters stay plain text, with no superscript marker. A citation is a
  span of text whose effective `w:vertAlign` is `superscript` (direct formatting, then
  the character style, the paragraph style and the document defaults, as for
  formatting metadata), including a field's result (Zotero, EndNote, Mendeley,
  `NOTEREF \f`), tabs, symbols and non-breaking hyphens, made only of digits
  (full-width ones too), commas, hyphens, en dashes and the reference symbols `*`,
  `†`, `‡`, `§` and `¶`, with spaces between them and at least one digit or symbol
  (`1,2`, `3–5`, `†`). Neighbouring superscript runs count as one span, however Word
  splits them. It must follow the terminator directly, or after closers and note
  references (`.”¹`, `.)¹`, `.[^footnote]¹`), with no whitespace between, except
  before a French closing guillemet when whitespace follows the citation
  (`probants. »¹² Une` is `probants. »12` and `Une`). After a Chinese or Japanese
  terminator no whitespace is needed after it (`本当。¹次の文。` is two lines); after their
  closers it is. A full-width `．` between a digit and a raised digit stays a decimal
  point (`３．⁵⁰ドル`). The rules below still look at the terminator, so `et al.⁵ Then`,
  `finding.⁵ and more`, `Art.⁵ 12` and `1.² Scope` keep the sentence going.
  Superscript letters (`Acme.ᵀᴹ Next`, `1ˢᵗ`), a bracketed `[4]`, a superscript after
  whitespace, one attached to the word an opening guillemet quotes
  (`endet. »¹⁴C wurde`) or one before the full stop (`effect⁴. Next`) change nothing,
  and neither does text raised with `w:position` instead of `w:vertAlign`. Documents
  with a superscript citation right after a terminator report stale companions once
  after upgrading to this rule; others produce byte-identical companions.
- Upgrading from a version without the note-reference rule: documents with a
  footnote or endnote reference right after a sentence's terminator report stale
  companions once, because those paragraphs now split into one line per sentence.
  Run `pilcrow export` and commit the refreshed companions. Documents without one
  produce byte-identical companions.
- After `.`, `!`, `?`, `…`, or a terminator above there is no break when the next word starts with a
  lowercase letter (`Ph.D. in`, `Acme Inc. was`, `Max. load`, `Absolutely... fine`,
  `Absolutely… fine`), which also covers unknown abbreviations. The trade-off: a
  sentence that really starts lowercase after them (for example one starting with
  `iPhone`) joins the previous line. After a Chinese or Japanese terminator a
  lowercase word still starts a new line.
- After `approx.`, `ca.`, `ch.`, `chap.`, `sec.`, `secs.`, `art.`, `arts.`,
  `para.`, `paras.`, `fn.`, `nos.`, or a month abbreviation (`Jan.` to `Dec.`,
  `Sept.`; any case) there is no break when the next word starts with a digit
  (`Art. 5`, `Sec. 3.2`, `Jan. 2020`) or is a field number token (`[SEQ]`,
  `[STYLEREF]`, `[LISTNUM]`, `[AUTONUM]`, `[AUTONUMLGL]` or `[AUTONUMOUT]`, so
  `Art. [LISTNUM]` is one sentence). Before a capital letter these still end a
  sentence, so `It was Jan. Then it snowed.` stays two lines.
- Upgrading from a version without the two rules above: documents containing
  these forms report stale companions once, because their sentence lines change.
  Run `pilcrow export` and commit the refreshed companions. Documents without
  them produce byte-identical companions.
- Ordinal numbers with a full stop: in a run whose language writes ordinals that way,
  a `.` right after an ordinal, followed by whitespace and then a letter, does not
  end the sentence, so `Am 3. Oktober 1990 wurde Deutschland vereint.`,
  `Yargıtay 17. Hukuk Dairesi bu kararı verdi.`, `Ludwig XIV. war König.` and
  `II. Dünya Savaşı bitti.` are each one line. The languages, by the primary subtag
  of the `w:val` of the `w:lang` that applies to the run holding the full stop (in
  any case, before `-` or `_`), are German `de`, Danish `da`, Norwegian `nb`, `nn`
  and `no`, Finnish `fi`, Icelandic `is`, Faroese `fo`, Czech `cs`, Slovak `sk`,
  Polish `pl`, Hungarian `hu`, Croatian `hr`, Serbian `sr`, Bosnian `bs`, Slovenian
  `sl`, Estonian `et`, Latvian `lv` and Turkish `tr`. The language comes from the
  run's direct formatting, then its character style (or the default character
  style), the paragraph style (or the default paragraph style), each through its
  `w:basedOn` chain, then `w:docDefaults`; the nearest `w:val` wins. `w:eastAsia`
  and `w:bidi` are not read, a `w:lang` without `w:val` sets nothing, and `x-none`
  or no language at all keeps the rule off. The text's own words are never used to
  guess its language. An ordinal is a whole token (after whitespace, an opening
  bracket or quotation mark of any script, such as `(`, `（`, `„` or `«`, the
  German `»` and the Finnish and Swedish `”` and `’` included, or the sentence's
  start) of one to three decimal digits of any script (`3.`, `３.`),
  optionally in dotted groups (`2.3.`), or an upper-case Roman numeral from `I` to
  `CCCXCIX`. A four-digit number (`im Jahr 1990. Danach`), a digit after the space
  (`Seite 5. 6 Tage`), a closer or note reference after the full stop, `!`, `?`
  and the paragraph's end still end a sentence. The trade-off: in these languages a
  sentence that really ends in such a number or Roman numeral, before a word with
  a capital letter, shares a line with the next sentence (`Es waren 17. Dann
  gingen wir.` is one line), and so does English text in a document whose
  defaults say it is German or Turkish and whose runs name no language. Other
  language-specific abbreviations (`z. B.`, `bzw.`, `Nr. 5`) are not handled.
  Upgrading: documents whose text is in one of these languages and holds such an
  ordinal report stale companions once; others produce byte-identical companions.
- Turkish address and legal abbreviations: in a run whose language is Turkish (primary
  subtag `tr`, resolved as for ordinal numbers above), a `.` right after one of these
  abbreviations, as a whole token, does not end the sentence: `mah`, `mh`, `cad`, `cd`,
  `sok`, `sk`, `bulv`, `blv`, `apt`, `sit`, `mrk`, `merk`, `mrkz`, `av`, `sn`, `hz`,
  `tic`, `san`, `ltd`, `doç`, `yrd`, `bkz` and `örn`; and after `md`, `hd`, `tk` and
  `bk` only when the next word starts with a digit or is a field number token (`HMK md.
  114`, `md. [SEQ]`). So `Altunizade Mah. Kısıklı Cad. No: 12`, `SELİMİYE MAH. HAREM
  İSKELE CAD. HÜLYA APT. NO:3` and `Sayın Av. Osman Yılmaz’ın talebi.` are each one line,
  and a table row of such addresses stays one `| … |` line. They match in any case, the
  Turkish capital `İ` included, and `I` counts as `İ` (`SİT.`, `Sit.`, `SIT.`); like the
  English abbreviations, a closer, note reference or superscript citation after the full
  stop keeps the sentence going. `Şti.`, `A.Ş.` and `T.A.Ş.` are left out, because a
  company name often ends a sentence with them, so `Acme Ltd. Şti. Geldi.` is still two
  lines. English, untagged and `x-none` text, and every other language, ordinal-dot
  languages included, split exactly as before. The trade-off: a Turkish sentence that
  really ends with one of these abbreviations (`… Ltd. Sonra …`) shares a line with the
  next. Upgrading: Turkish-language documents holding these abbreviations before a
  capital letter or digit report stale companions once; others produce byte-identical
  companions.
- A paragraph number typed at the very start of a line stays on the line with its
  text: `12. The Customer shall pay.`, `2.3. Methods and data`, `IV. Results` and
  `xii. The term` are each one line, as is the saved `1.` of a locked `AUTONUM`
  field followed by its text (an unlocked one reads `[AUTONUM]`, which never
  ends a sentence). A label is Arabic numbers of one to three digits, each
  followed by `.` (`1.`, `4.2.1.`), or a Roman numeral from `I` to `CCCXCIX`, all
  upper or all lower case, followed by `.`, optionally after one `(` or `[`. Only
  the line's first break is affected; later sentences split as before. Numbers
  later in a line (`Step 1. Open the file.`), years (`2020.`), longer groups,
  Roman numerals with `D` or `M` (so words such as `MD.` and `CD.` still end a
  sentence) and labels ending in `)` are not labels. The trade-off: a line that
  really starts with a short number sentence (`3. Then …`) stays joined.
  `pilcrow review --word-diff` lines up lines that start with such a label as if
  their numbers matched, so a renumbered clause reads as one changed number.
  Plain `git diff` and `review` without the flag still line up whole lines, so
  after an inserted clause they can pair each renumbered clause with its neighbour.
- Upgrading from a version without the paragraph-number rule: documents with a
  typed paragraph number or an `AUTONUM` result at the start of a line report
  stale companions once. Run `pilcrow export` and commit the refreshed
  companions. Documents without one produce byte-identical companions.
- Upgrading from a version without the `…`, guillemet, Chinese and Japanese, and
  Indic, Arabic, Urdu, Armenian, Ethiopic, Myanmar and Khmer rules: documents
  containing `。`, `！`, `？`, `．`, `…`, `»`, `›`, `।`, `॥`, `؟`, `۔`, `։`, `።`,
  `፧`, `။`, or `។` report stale companions once, because their sentence lines can change. A table cell that now
  holds two sentence lines also moves its row from the `| … |` line to the
  `[Row]`/`[Cell]` block. Run `pilcrow export` and commit the refreshed companions.
  Documents without these characters produce byte-identical companions.
- `pilcrow review --word-diff` marks each Han character, hiragana and katakana
  (including halfwidth katakana and the marks `々`, `〆` and `〇`) as its own word,
  because Chinese and Japanese put no spaces between words; a run of other letters
  and digits is still one word, so `会議は3月12日にTokyoで` → `会議は3月13日にTokyoで`
  marks `[-12-]{+13+}`. There is no dictionary segmentation, so a changed
  two-character word reads as one mark only because adjacent changed characters
  merge. Korean words are separated by spaces and stay whole. The 200-word cap on
  pairing counts characters for Chinese and Japanese, so a line of more than about
  200 such characters is shown as whole `-` and `+` lines. `git diff --word-diff`
  still treats a run of Chinese or Japanese text up to the next space or
  punctuation mark as one word; `git diff --word-diff-regex=.` marks it
  character by character. Vowel signs, viramas, diacritics, Arabic and Hebrew
  points and other combining marks, and the zero-width non-joiner and joiner, stay
  inside the word they follow, so `हिन्दी` → `हिंदी` marks `[-हिन्दी-]{+हिंदी+}`,
  `كَتَبَ` → `كُتِبَ` marks the whole word, and a Persian word written with a
  zero-width non-joiner is one word. A decomposed accent (`e` followed by U+0301)
  belongs to its word, but still differs from the precomposed `é`, as it does in
  the DOCX. A combining mark with no letter or digit before it is its own word.
  Thai, Lao, Khmer, Myanmar and other scripts without spaces keep each run up to the
  next space or punctuation mark as one word: there are no syllable or dictionary
  word boundaries for them.
- `pilcrow review` reports a block of prose as moved, under **Moved prose**, only
  when the move is unambiguous: at least two non-blank lines of the block occur
  exactly once in each version and are shown as removed in one place and added in
  another, and those lines make up at least half of the non-blank lines from the
  first to the last of them on each side. Lines that only open or close a table,
  row, cell, text box, note,
  chart, diagram, header or footer, and `(empty)` placeholders, never count. A
  single moved line, a moved block whose lines also occur elsewhere (repeated
  boilerplate), and a block mostly rewritten between its first and last such
  line are still shown only as
  removed and added lines. A block runs from its first to its last such line,
  plus any removed and added lines right before or after it that pair up one to
  one as edits of the same line (a renamed heading, an edited last sentence),
  however many there are, each listed under the move as a changed line;
  a sentence only added or only removed just before or after a moved paragraph
  is a separate `+` or `-` line in the diff, not part of the block.
  Moves of review metadata (comments, links, tracked changes) are still listed as
  removed and added, and `review --conflict`'s **Both sides changed** list does
  not mention moves. Line numbers follow the prose diff's alignment, which with
  `--word-diff` lines up renumbered paragraphs, so the same move can be reported
  with and without the flag at slightly different lines, or only with one of them.
  The moved lines still appear in the diff above as `-` and `+`.
- Prose keeps invisible characters and the document's own Unicode normalization,
  so a line can change without any visible difference. Since v0.1.14,
  `pilcrow review` lists each such line under **Invisible changes**, by its new
  line number: a changed line pair that is equal once both lines are NFC-normalised
  and stripped of the soft hyphen (U+00AD), zero-width space (U+200B), word joiner
  (U+2060), byte order mark (U+FEFF), direction marks (U+200E, U+200F, U+061C) and
  bidirectional embedding, override and isolate controls (U+202A–U+202E,
  U+2066–U+2069), as in `~ line 2: zero-width space (U+200B) added` or
  `~ line 1: Unicode normalization changed (the text is the same once composed)`.
  The list is a fixed table, so every Python gives the same result. The zero-width
  non-joiner and joiner (U+200C, U+200D) are never on it, because they change how
  Persian, Indic and emoji text renders. Lines pair by position inside a block of
  replaced lines with as many new lines as old ones. In a block whose line count
  changed, as when a paragraph was inserted or deleted next to the edited one, and
  inside each **Moved prose** block, a new line pairs with an old line only by a
  unique match: the two read the same once normalised and stripped, and that reading
  occurs exactly once among the block's old lines and exactly once among its new
  lines. So two identical paragraphs, one of which gained a zero-width space while
  a paragraph was added beside them, stay unexplained. A line with any visible edit
  gets no entry. Lookalike characters (a non-breaking hyphen
  U+2011 for `-`, a Cyrillic `а` for a Latin `a`, different quote marks) are not
  detected, nor are invisible characters in comments, link labels, alt text or
  other metadata. Companions are unchanged: `git diff` and GitHub Desktop still
  show the raw characters.
- With `--word-diff`, each character from that table inside a `[-…-]` or `{+…+}`
  mark is written as `⟨U+XXXX⟩`, so `{+cof⟨U+200B⟩fee+}` or `{+⟨U+FEFF⟩+}`; text
  outside the marks, and plain `review`'s `-`/`+` lines, keep the raw characters.
  Reading each `⟨U+XXXX⟩` back as its character gives the old and new lines again,
  but document text that already contains `⟨U+200B⟩` reads the same as an
  escaped zero-width space: the brackets are not escaped.
- This is English-oriented, not universal sentence detection. The abbreviation
  rules know only English forms ending in `.`, so a non-English abbreviation
  (`Nr. 5`, `рис. 5`, `डॉ. शर्मा`) can split too soon. Unknown abbreviations
  can still split too soon before a capitalized word or a number; an abbreviation
  at sentence end can suppress a valid split. Korean has no rules of its own beyond
  `.`, `!`, and `?`. Citation punctuation, initials, and unusual scientific
  notation may need later tuning. An incorrect
  split changes line boundaries, not the underlying words.
- Heading text stays on one line. Each list item starts with `1.` when its level is
  numbered and with `-` otherwise; subsequent sentences are indented under the item's
  text. A table row whose cells are each one line is one
  `| … | … |` line; other rows keep their cells' normal sentence/paragraph text.
  There are no per-sentence positional IDs or automatic counters.
- An equation's `[Math: …]` text is never split, even when it holds `. ` before a
  capital letter, `!`, or `?`; sentence breaks around it follow the rules above.
- The `.md` is optimized for the ordinary text diff, not faithful Markdown rendering:
  literal Markdown metacharacters in Word are not escaped, and table/text box/unsupported
  markers can coincide with literal document text.

## Tables in prose

A table reads between `[Table]` and `[/Table]` markers, one row at a time. Each row is
laid out on its own, by its structure, not by its length:

- **A flat row**, one whose every cell renders as exactly one prose line (one paragraph
  of one sentence, without an explicit line break, list item, nested table, footnote or
  endnote block, text box, chart or diagram), is one line:

  ```text
  [Table]

  | Item | Qty | Price |
  | Item A | 10 | 100 |
  | Item B | 5 | 101 |

  [/Table]
  ```

  Consecutive flat rows sit on adjacent lines. Blank lines still separate them from block
  rows and from the `[Table]` and `[/Table]` markers. So a changed cell is one removed and
  one added row line, and an inserted or deleted row is one added or removed line.
- **Every other row** keeps the block layout: `[Row]`, then `[Cell]` (or
  `[Cell span=N vertical-merge=…]`) and the cell's text for each cell, then `[/Row]`, each
  on its own blank-line-separated line. A row without cells is `[Row]` and `[/Row]`.
- **A row that starts or ends part-way across the table**, as Word writes a row shorter
  than the table (`w:gridBefore`, `w:gridAfter` in the row's `w:trPr`, common in forms,
  schedules and tables pasted from the web), gets one `(empty)` cell per skipped grid
  column before or after its own cells, in either layout: `| (empty) | Ankara | 2020 | x |`
  under `| Name | Date | Place | Note |`. So each cell stays under its column, and a
  LibreOffice save, which writes a plain empty cell for each skipped column, changes
  nothing. Only the row's own value counts (not the old one in a tracked row formatting
  change, `w:trPrChange`), and only a positive whole number; a missing, zero, negative or
  non-numeric value is ignored. Each count is capped at the table's grid column count
  (`w:tblGrid`), or at 63, Word's column limit, without a grid, and a document shows at
  most 100,000 such cells, with one coverage warning past that. A row without cells is
  still `[Row]` and `[/Row]`. The skipped columns' widths (`w:wBefore`, `w:wAfter`) are
  layout and are not compared.
- There is no length threshold: a cell gaining a second sentence switches only its own
  row to the block layout.
- Nested tables follow the same rule: a flat inner row is a line inside the outer row's
  `[Cell]` block, since a cell holding a table is never one line.

Inside a row line, the text of different cells never reads the same:

- A backslash in cell text reads `\\`, and a pipe reads `\|`, so a cell never splits.
- An empty cell reads `(empty)`, as in the block layout (a cell holding the text `(empty)`
  reads the same, as before).
- A merged cell's text follows a `[span=N] ` prefix (`w:gridSpan`) and/or a
  `[vertical-merge=restart] ` or `[vertical-merge=continue] ` prefix (`w:vMerge`), in that
  order: `[span=2] Total`, `[vertical-merge=continue] (empty)`. A `\`, `|` or `]` in a
  merge value is escaped with a backslash. Cell text that itself starts with `[span=` or
  `[vertical-merge=` reads `\[span=…` or `\[vertical-merge=…`, so it is never a prefix.

`review --word-diff` does not count the `|` delimiters when deciding whether a removed
and an added line pair up: an edited row, `| Item D | 10 | 103 |` to
`| Item D | 12 | 103 |`, is one `~` line with only the changed cell marked, and an
unrelated row replaced in place is shown as whole `-` and `+` lines.

Companions of documents with tables go stale once after upgrading to row lines;
companions of documents without tables do not change. Companions of documents with a row
that starts or ends part-way across the table go stale once more after upgrading to
`(empty)` cells for skipped grid columns.

## Equations as linear text

Each equation (`m:oMath`) is shown as `[Math: …]`: a deterministic linear text,
loosely after UnicodeMath, meant for reading a change, not for pasting into Word or
LaTeX. An `m:oMathPara` holding several equations shows each as its own `[Math: …]`,
separated by a space; an equation with no text shows `[Math: (empty)]`.

- It reads the accepted view, like the fingerprint: content in `w:del`/`w:moveFrom`
  is left out and `w:ins`/`w:moveTo` kept; formatting (`w:rPr`, `m:ctrlPr`, and the
  `m:*Pr` properties other than those named below) adds no text. Tracked changes
  inside an equation are not listed with the document's tracked changes, and comment
  markers inside an equation are not read, as before; a comment range around an
  equation anchors the same `[Math: …]` text.
- Text (`m:t`, and `w:t` in a `w:r` inside math) is shown as written; whitespace is
  collapsed. `w:tab`, `w:ptab` and `w:br` are a space, and `w:sym` is its Symbol-font character or, in an ordinary text font, the character its code names, as in prose, or `[Unsupported sym]`.
- An **operand** (a script, a limit, a fraction side, a base) is wrapped in parentheses unless
  it is a single atom: one character, only letters, a number (`12`, `3.5`), or one
  delimiter with both its characters (`(a+b)` is not wrapped again). An empty
  argument shows nothing, and an empty script is left out with its `_` or `^`.

| OMML | Linear text |
| --- | --- |
| Fraction `m:f` | `num/den`: `a/b`, `(a+b)/(2c)`; `¦` instead of `/` for a `noBar` fraction |
| Scripts `m:sSup`, `m:sSub`, `m:sSubSup`, `m:sPre` | `x^2`, `x_i`, `x_i^2`, `_i^2 x`; `x^(n+1)` |
| Radical `m:rad` | `√(x)`; with a degree that `m:degHide` does not hide, `√(3&x)` |
| Delimiter `m:d` | `m:begChr`, the elements joined by `m:sepChr`, then `m:endChr` (defaults `(`, `\|`, `)`; an empty `m:val` means none): `(a\|b)`, `[0,1)` |
| N-ary `m:nary` | `m:chr` (default `∫`), then `_sub` and `^sup` unless `m:subHide`/`m:supHide` hide them, then a space and the operand: `∑_(i=1)^n x_i`; without limits, `∑x` |
| Function `m:func` | the name, a space, and the operand, never wrapped: `sin x`, `sin 2x`, `lim_(n→∞) a_n` |
| Limits `m:limLow`, `m:limUpp` | `lim_(n→∞)`, `x^k` |
| Accent `m:acc` | the operand, then `m:chr` (default U+0302, combining circumflex): `x̂` |
| Bar `m:bar` | the operand, then U+0305 (combining overline) for `m:pos` `top`, else U+0332 (combining low line) |
| Group character `m:groupChr` | the operand, then `m:chr` (default `⏟`) |
| `m:box`, `m:borderBox`, `m:phant` | their content (a phantom's content shows even when Word hides it) |
| Matrix `m:m` | `[a, b; c, d]`: cells joined by `, `, rows by `; ` |
| Equation array `m:eqArr` | rows joined by `; ` |

Any other math element shows its content's text, and each such element name adds
one coverage warning, for example `Unsupported math construct foo; rendered as its
text, structure not shown`. Layout, fonts, alignment, equation numbering, and
argument sizes are not shown. The equation fingerprint in `objects` stays the
safety net: an OMML change the linear text misses still makes companions stale.

## Operational limits

Packages are limited to 4096 entries and 1 GiB total uncompressed (Word's own
documented ceiling for a document with graphics is 512 MB), which bounds
decompression work. Parts that Pilcrow parses into memory (XML and `.rels`) are
limited to 16 MiB each and 64 MiB in total, so a `word/document.xml` over 16 MiB
is rejected. They are inflated no further than the size the package declares
for them, so a part that inflates past it fails its CRC check without using more
memory. Images are hashed in 1 MiB chunks without holding them in memory, so
large or numerous images count only toward the 1 GiB total. A package over a
limit is an error (exit 2) naming the part or the limit it exceeded. Parts must
use the stored or deflate ZIP methods, the only ones OPC allows and the only
ones read with bounded memory. Duplicate ZIP entries and XML entity expansion
are rejected.
Output/source symlink paths are rejected to avoid writing through unexpected
paths. Export checks source stat information before/after reading; it is not a
cross-process lock. Save completely before export, and rerun after a concurrent
save. No watcher retries or transactional multi-document snapshot is provided.

The output mapping preserves directory paths and the `.docx` extension. It does
not solve case-colliding filenames on case-insensitive filesystems; repositories
shared with Windows/macOS should avoid filenames differing only by case.
Git discovery requires an available working Git installation. A selected file
that disappears is an error; discovery treats deleted tracked files as absent and
reports any existing companions as orphans. Empty discovery can succeed with
“No DOCX documents selected”; verify the scope when that is unexpected.

Reviewing two folders (`pilcrow review OLD_DIR NEW_DIR`) matches documents by
their exact path inside each folder. A document moved to a path that differs only
by case is a removal plus an addition; when its bytes are unchanged the
identical-file pairing reports it as one `Renamed:` line, and otherwise the
likely-rename comparison may pair it. Paths are not Unicode-normalised either, so
a name saved in a different normalisation form counts as a different path. Every
document present on both sides is read once to compare its bytes, so a cloud-only
placeholder, such as an online-only OneDrive or iCloud file, may be downloaded
when the review reads it.

## Revisit with real documents

1. Validate real Word saves on Windows/macOS and Desktop's companion diffs, including
   save-without-editing and Zotero documents, before claiming GUI compatibility.
2. Tune sentence segmentation against collaborators' languages and abbreviation
   conventions; keep fixtures for every regression.
3. Decide whether reconstructed list counters, comment dates, or field-code previews
   justify more metadata. Avoid a dump of all OOXML.
4. Improve tracked structural revisions, note-reference validation, complex tables,
   and relationship/path canonicalization only as actual documents require it.
5. Opt-in textconv exists (`pilcrow setup --textconv` plus a one-time
   `git config diff.pilcrow.textconv "pilcrow textconv --"`); it shows prose only,
   not metadata, and is untested in GitHub Desktop, where executable discovery
   needs its own validation. Consider refresh-only watching after the primary
   workflow is reliable.
6. If Word XML is wanted later, build a distinct dialect-detecting adapter. Do not
   treat arbitrary XML as Word input. Automatic document merging stays separate.
