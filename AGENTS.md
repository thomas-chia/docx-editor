# DOCX Editor for Obsidian: brief for contributors

An Obsidian plugin that opens .docx files in a Word-like page and edits them in place. It
is used daily on real contracts and bilingual (English / Chinese) memos, so **never
corrupting a document matters more than any feature**.

## Architecture

* `src/engine.ts` – `DocxDocument`. Loads the zip (JSZip), parses `word/document.xml`,
  styles, numbering, theme, header/footer parts, media. `render(page)` turns the XML into
  HTML and returns the editable body element; `save(body)` reconciles the HTML back into
  the XML tree and returns new .docx bytes.
* `src/editor.ts` – `DocxEditor`, the editing controller (toolbar, keyboard, paste, undo
  snapshots, zoom). No Obsidian imports, so it runs in the plain Chrome harness.
* `src/main.ts` – Obsidian `Plugin` + `FileView` (load / autosave / backups / external
  modification / settings / commands).
* `styles/*.css` – concatenated into `styles.css` at build (`base.css` first).

### The invariant everything depends on

Every rendered element carries an id pointing at the XML node it came from:
`data-pid` paragraph (`w:p`), `data-rid` run (`w:r`), `data-tid` table, `data-cellid` cell,
`data-aid` atomic element kept verbatim (images, fields, unknown XML; rendered
`contenteditable=false`), `data-mid` invisible marker (bookmarks, comment ranges),
`data-cid` wrapper (hyperlink, ins, sdt, smartTag…).

On save, `reconcilePara` compares each paragraph's signature (`sig()`: paragraph override
attributes + innerHTML) with the one recorded at render. **Unchanged paragraphs keep their
original XML node untouched.** Changed paragraphs are rebuilt from the DOM, each run
cloning its original `rPr` as a template, then applying overrides. A no-edit save must be
byte-identical: `./run-tests.sh` checks this on 14 real documents and it must stay green.

A paragraph split by Enter produces two `<p>` with the same `data-pid` (Chromium clones the
attributes); the second becomes a new `w:p` with a cloned `pPr`. Text typed outside any
run span inherits the previous run's formatting. A trailing `<br>` (and `data-filler`
brs) are placeholders, not line breaks.

### Extension points (use these instead of editing core code)

* `runOverrides` (engine): a `data-<key>` attribute on a run span, e.g. `data-fb="1"`.
  `css(eff, v)` changes displayed props, `xml(doc, rPr, v)` writes into the cloned rPr.
  Values must be absolute so saving twice is idempotent. Insert rPr children with
  `setOrdered(doc.xml, rPr, name, RPR_ORDER, attrs)` so schema order is respected.
* `paraOverrides` (engine): same for `<p data-<key>>` and `pPr` (`PPR_ORDER`). `props()`
  adjusts the resolved paragraph and run props used for display.
* `extensions` (engine): `onLoad`, `renderBlock`, `renderInline`, `renderRun` (return
  true when you claimed and rendered the element), `afterRender`, `beforeSerialize`,
  `afterReconcile` (XML tree updated, before stringify), `beforeZip` (write extra parts,
  rels, content types into `doc.zip`). `doc.ext` is free storage; `doc.parseXml(path)` and
  `doc.loadRels(path)` read other parts.
* `editorFeatures` (editor): `attach(ed)` after a document loads. Use
  `ed.group(cls, { tab, order })` (ribbon tab `home|insert|layout|review|view`, see
  `src/ribbon.ts` for the layout and orders in use) and `ed.button(key, icon, title, fn, group)`
  (Lucide names canonical in both lucide-static 0.292 and 0.460, or a `docx-` icon from
  `src/icons.ts`; `test/features/icons.test.ts` rejects others), `ed.on(el, type, fn)`,
  `ed.keyHandlers / beforeInputHandlers / pasteHandlers` (return true = handled),
  `ed.dropHandlers`, `ed.snapshotters` (undo for state kept outside the body HTML),
  `ed.changeListeners`, `ed.record(type, true)` before a programmatic change (undo
  snapshot), `ed.changed()` after it, `ed.currentRange()`, `ed.select(range)`.
* `pluginFeatures` (`src/plugin-features.ts`): `onload(plugin)`, `onViewLoad(view)`,
  `defaults` (settings), `settings(containerEl, plugin)` (setting UI).
* Register a feature by creating `src/features/<area>.ts` (or a folder) and adding one
  `import "./<area>";` line to `src/features/index.ts`; Obsidian-only code goes in
  `src/plugin/<area>.ts` + one line in `src/plugin/index.ts`. CSS goes in
  `styles/<area>.css`.

Every member of DocxDocument / DocxEditor is public so features can reach internals
(`doc.nodes`, `doc.reg`, `doc.h`, `doc.renderParagraph`, `doc.refreshParagraph`,
`doc.resolvePara`, `doc.isolate`, …). If a hook you need is missing, add a small,
generic one to the core rather than special-casing your feature inside core code.

## Rules for parallel work (several agents work at once on separate branches)

1. Work only in your own git worktree and branch (your task tells you which). Commit early
   and often with clear messages. Do not touch other worktrees or the main checkout.
2. Keep edits to shared files (`src/engine.ts`, `src/editor.ts`, `src/main.ts`,
   `styles/base.css`, `run-tests.sh`, helpers) **minimal, surgical and additive**: no
   reformatting, renaming or moving existing code. Put your logic in your own files.
3. Toolbar space is shared: add at most one or two toolbar groups; prefer a compact
   dropdown/menu button for families of commands. Keyboard shortcuts must not collide with
   existing ones (Mod+S, Mod+Z, Mod+Shift+Z, Mod+Y, Mod+B/I/U, Mod+Shift+X, Tab).
4. Never weaken the lossless invariant or existing tests. Unknown XML must survive.
5. Anything written into the package must be schema-valid: correct child order, required
   relationships and `[Content_Types].xml` entries, unique ids. Check every output with
   `python3 tools/ooxml_lint.py out.docx --baseline original.docx` (the baseline flag
   ignores problems the original already had) and that LibreOffice converts it
   (`soffice --headless --convert-to pdf`). python-docx (`import docx`) is available too.
6. Tests: add `test/features/<area>.test.ts` (node + jsdom; see `test/helpers.ts`) and/or
   `harness/features/<area>.py` (real Chrome via Playwright; see `harness/helpers.py`).
   Prefer Chrome tests for anything involving typing, selection or contenteditable,
   because jsdom does not implement editing. `./run-tests.sh` runs everything and must
   end with `ALL GREEN` before you finish.
7. Real documents for testing are read only at `/mnt/user-data/uploads/MEGA/**.docx`
   (contracts, Chinese translations, memos with tables, lists and images). Create your own
   fixtures (python-docx, or by saving through the engine) under `test/fixtures/` when
   you need structures those files lack. Never write into `/mnt/user-data/uploads`.
8. UI text: short, plain English. The user dislikes hyphens and dashes in prose, so avoid
   them in labels and notices where natural.

## Commands

```
cd <your worktree>
ln -s /home/claude/docx-editor/node_modules node_modules   # once
./run-tests.sh            # full regression + all feature tests (needs ALL GREEN)
./build-tests.sh          # typecheck + bundles only
python3 tools/ooxml_lint.py file.docx --baseline original.docx
```

Chrome is `/usr/bin/google-chrome` (Playwright for Python is installed). The harness page
is `harness/index.html`; `openDocxB64(b64, editing)` loads a document, `window.ed` is the
`DocxEditor`, `saveB64()` saves. Obsidian itself cannot run here.

## Design guidance that applies to every feature

* **Prefer DOM-only edits.** The body HTML is the edit state and undo snapshots are its
  innerHTML, so a feature that expresses its change in the DOM (new elements, data
  attributes, override keys) gets correct undo, redo and saving for free; reconcile turns
  it into XML at save. Mutate XML "out of band" only for things with no place in the body
  (styles.xml definitions, comments.xml text, settings.xml, sectPr values), and then
  register an `ed.snapshotters` entry so undo restores it.
* New XML nodes that must appear in the DOM as atomic elements (an inserted image, a page
  break, a footnote reference) can be created with `doc.xml.createElementNS(W, "w:r")`,
  registered with `id = doc.reg(node)`, and rendered as `<span data-aid=id
  contenteditable=false>`; reconcile then places the node where the span sits.
* Never put decorations (page gaps, highlights, comment markers you draw) *inside* a
  paragraph's innerHTML unless they are real content: `sig()` compares innerHTML, so
  decorations would make every paragraph look edited. Use overlays, CSS, attributes on
  the `<p>` itself, or the CSS Custom Highlight API (`CSS.highlights`, Chromium) instead.
* Parts you add (numbering.xml, comments.xml, footnotes.xml, media) need a relationship in
  `word/_rels/document.xml.rels` and a `[Content_Types].xml` entry; ids must be unique
  (scan existing `rId` values). Write them in a `beforeZip` hook. Several features may add
  relationships in the same save, so always re-read the rels file from `doc.zip` inside
  your hook rather than caching it at load.
