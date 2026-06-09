# GSLIDE Translator - Project Resume

## Overview
Google Apps Script that translates text in Google Slides presentations while preserving all formatting (font, size, bold, italic, colors, links, paragraph styles).

## Current Version: 1.0.0

## Architecture
- **Platform:** Google Apps Script (bound to Google Slides)
- **Translation Engine:** Google LanguageApp (built-in, no API key needed)
- **UI:** Custom menu in Google Slides

## Key Design Decisions
1. **Run-by-run translation:** Text is broken into individual runs (styled segments), each translated independently, then reassembled with original formatting. This preserves mixed formatting within a single text box.
2. **Extensible language config:** All language pairs are defined in a `LANGUAGES` object. Adding a new pair requires adding the config + a thin wrapper function.
3. **Scope options:** User can translate all slides or just the current slide.
4. **Element coverage:** Handles shapes, tables, and grouped elements.

## How to Deploy
1. Open a Google Slides presentation
2. Go to Extensions → Apps Script
3. Paste the contents of `Code.gs`
4. Save and reload the presentation
5. The "Translate" menu will appear in the menu bar

## Files
| File | Purpose |
|------|---------|
| `Code.gs` | Main Apps Script source code |
| `CHANGELOG.md` | Version history with full code snapshots for rollback |
| `RESUME.md` | This file — project overview and decisions |

## Rollback Instructions
Each version in `CHANGELOG.md` includes a full code snapshot. To roll back:
1. Open `CHANGELOG.md`
2. Find the desired version
3. Expand the code snapshot
4. Copy the full code
5. Replace the contents in Apps Script editor

## Planned Improvements
- [ ] More language pairs (ES, FR, DE, IT, etc.)
- [ ] Progress indicator for large presentations
- [ ] Batch translation to reduce API calls
- [ ] Speaker notes translation option
