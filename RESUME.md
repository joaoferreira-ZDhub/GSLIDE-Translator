# GSLIDE Translator - Project Resume

## Overview
Google Apps Script that translates text in Google Slides presentations and Google Docs while preserving all formatting (font, size, bold, italic, colors, links, paragraph styles).

## Current Version: 2.3.0 (Slides) / 1.0.0 (Docs)

## Architecture
- **Platform:** Google Apps Script (two separate scripts — one bound to Slides, one bound to Docs)
- **Translation Engine:** Google LanguageApp (built-in, no API key needed)
- **UI:** Custom "Translate" menu in the host app

## Key Design Decisions
1. **Run-by-run translation (Slides):** Text is broken into individual runs (styled segments), each translated independently via `run.setText()`, which preserves the run's original formatting. Reverse iteration avoids offset shifts.
2. **Sentence-by-sentence translation (Docs):** Each sentence is replaced in place with `deleteText()` + `insertText()` on `editAsText()`, so Docs carries the existing formatting over to the new text.
3. **Extensible language config:** All language pairs live in a `LANGUAGES` / `DOC_LANGUAGES` object. Adding a pair requires the config entry + thin wrapper functions.
4. **Scope options (Slides):** User can translate all slides or just the current slide.
5. **Element coverage:** Slides handles shapes, tables, and grouped elements; Docs handles paragraphs, list items, and tables.
6. **Defensive shape access (Slides):** Not every shape supports text (images, lines, video placeholders). `translateShape()` wraps `getText()` in try/catch so one unsupported element can't abort the whole run.

## How to Deploy

> **Important:** Slides and Docs must be two *separate* Apps Script projects. A single project binds to one host app, and both files define `onOpen()` — pasting them together causes a conflict and `Cannot call DocumentApp.getUi() from this context`.

**Slides:**
1. Open a Google Slides presentation
2. Extensions → Apps Script
3. Paste the contents of `Code.gs` (only)
4. Save and reload the presentation

**Docs:**
1. Open a Google Doc
2. Extensions → Apps Script
3. Paste the contents of `CodeDocs.gs` (only)
4. Save and reload the document

The "Translate" menu will appear in the menu bar.

## Files
| File | Purpose |
|------|---------|
| `Code.gs` | Slides translator — Apps Script source |
| `CodeDocs.gs` | Docs translator — Apps Script source |
| `CHANGELOG.md` | Version history with full code snapshots for rollback |
| `RESUME.md` | This file — project overview and decisions |

## Rollback Instructions
Each version in `CHANGELOG.md` includes a full code snapshot. To roll back:
1. Open `CHANGELOG.md`
2. Find the desired version
3. Expand the code snapshot
4. Copy the full code
5. Replace the contents in Apps Script editor

## Supported Language Pairs
Both Slides and Docs support:
- English → Portuguese (en_to_pt)
- English → Spanish (en_to_es)
- Spanish → Portuguese (es_to_pt)

## Planned Improvements
- [ ] More language pairs (FR, DE, IT, etc.)
- [ ] Progress indicator for large presentations
- [ ] Batch translation to reduce API calls
- [ ] Speaker notes translation option
- [ ] Docs: headers, footers, and footnotes coverage
- [ ] Docs: current-selection-only scope
