# GSLIDE Translator - Changelog

All versions are tracked here. You can roll back to any previous version by copying the corresponding code from the version snapshots below.

---

## [CodeDocs 1.0.0] - 2026-08-03

### Features
- **New file `CodeDocs.gs`** — Google Docs translator, a companion to the Slides script
- Translates **sentence by sentence**, replacing each sentence in place via `editAsText()` + `deleteText()` / `insertText()` so Docs preserves the original font and formatting
- Covers paragraphs, list items, and table cells
- Same three language pairs as Slides: EN→PT, EN→ES, ES→PT
- `splitSentences()` splits on `.` `!` `?` followed by a space or end of text, keeping formatting boundaries inside a sentence intact

### Deployment note
`Code.gs` (Slides) and `CodeDocs.gs` (Docs) **must live in separate Apps Script projects**. A project binds to a single host app, and both files define `onOpen()`. Pasting `CodeDocs.gs` into the Slides project produces:
`Exception: Cannot call DocumentApp.getUi() from this context.`

---

## [2.3.0] - 2026-07-23

### Bug Fixes
- **Fixed `Unexpected error while getting the method or property getText on object SlidesApp.Shape`** — some shapes (images, lines, video placeholders, etc.) do not support text. `getText()` on them threw and aborted the whole translation run.
- Added `translateShape()` helper that wraps `getText()` in a try/catch and skips shapes without text. Both direct shapes and shapes inside groups now go through it.

---

## [2.2.0] - 2026-07-02

### Features
- **Added English → Spanish translation** (`en_to_es`) — full presentation and current slide only
- Menu now shows three language pairs: EN→PT, EN→ES, ES→PT

### Code Snapshot (v2.2.0)
<details>
<summary>Click to expand full Code.gs for v2.2.0</summary>

```javascript
// ============================================================
// GSLIDE Translator - Google Slides Translation Script
// Version: 2.2.0
// Translates text run-by-run in reverse, preserving formatting
// ============================================================

var LANGUAGES = {
  'en_to_pt': { source: 'en', target: 'pt', label: 'English → Portuguese' },
  'en_to_es': { source: 'en', target: 'es', label: 'English → Spanish' },
  'es_to_pt': { source: 'es', target: 'pt', label: 'Spanish → Portuguese' }
};

function onOpen() {
  var ui = SlidesApp.getUi();
  var menu = ui.createMenu('Translate');

  Object.keys(LANGUAGES).forEach(function(key) {
    menu.addItem(LANGUAGES[key].label, 'translate_' + key);
  });

  menu.addSeparator();
  menu.addItem('Current slide only (EN → PT)', 'translateCurrent_en_to_pt');
  menu.addItem('Current slide only (EN → ES)', 'translateCurrent_en_to_es');
  menu.addItem('Current slide only (ES → PT)', 'translateCurrent_es_to_pt');
  menu.addToUi();
}

function translate_en_to_pt() {
  translatePresentation('en', 'pt');
}

function translate_en_to_es() {
  translatePresentation('en', 'es');
}

function translate_es_to_pt() {
  translatePresentation('es', 'pt');
}

function translateCurrent_en_to_pt() {
  translateCurrentSlide('en', 'pt');
}

function translateCurrent_en_to_es() {
  translateCurrentSlide('en', 'es');
}

function translateCurrent_es_to_pt() {
  translateCurrentSlide('es', 'pt');
}

function translatePresentation(sourceLang, targetLang) {
  var presentation = SlidesApp.getActivePresentation();
  var slides = presentation.getSlides();

  for (var i = 0; i < slides.length; i++) {
    translateSlide(slides[i], sourceLang, targetLang);
  }

  SlidesApp.getUi().alert('Done! Translated ' + slides.length + ' slides.');
}

function translateCurrentSlide(sourceLang, targetLang) {
  var presentation = SlidesApp.getActivePresentation();
  var selection = presentation.getSelection();
  var currentPage = selection.getCurrentPage();

  if (!currentPage) {
    SlidesApp.getUi().alert('Could not determine the current slide.');
    return;
  }

  translateSlide(currentPage, sourceLang, targetLang);
  SlidesApp.getUi().alert('Done! Current slide translated.');
}

function translateSlide(slide, sourceLang, targetLang) {
  var elements = slide.getPageElements();

  for (var i = 0; i < elements.length; i++) {
    var element = elements[i];

    if (element.getPageElementType() === SlidesApp.PageElementType.SHAPE) {
      translateTextRange(element.asShape().getText(), sourceLang, targetLang);
    } else if (element.getPageElementType() === SlidesApp.PageElementType.TABLE) {
      var table = element.asTable();
      for (var r = 0; r < table.getNumRows(); r++) {
        for (var c = 0; c < table.getNumColumns(); c++) {
          translateTextRange(table.getCell(r, c).getText(), sourceLang, targetLang);
        }
      }
    } else if (element.getPageElementType() === SlidesApp.PageElementType.GROUP) {
      var children = element.asGroup().getChildren();
      for (var g = 0; g < children.length; g++) {
        if (children[g].getPageElementType() === SlidesApp.PageElementType.SHAPE) {
          translateTextRange(children[g].asShape().getText(), sourceLang, targetLang);
        }
      }
    }
  }
}

function translateTextRange(textRange, sourceLang, targetLang) {
  var runs = textRange.getRuns();

  for (var k = runs.length - 1; k >= 0; k--) {
    var run = runs[k];
    var originalText = run.asString();

    if (!originalText || originalText.trim() === '' || originalText.trim() === '\n') continue;

    var translated = LanguageApp.translate(originalText, sourceLang, targetLang);
    run.setText(translated);
  }
}
```

</details>

---

## [2.1.0] - 2026-06-09

### Features
- **Added Spanish → Portuguese translation** (`es_to_pt`) — full presentation and current slide only

---

## [2.0.0] - 2026-06-09

### Breaking Change — Complete rewrite of translation core
- **`run.setText()` in reverse order** — the working approach. By calling `run.setText(translated)` directly on each run object, formatting is automatically preserved by Slides. Iterating in reverse avoids offset shifts when translated text changes length.
- Removed all manual formatting save/restore logic (was the source of duplication bugs)
- Much simpler code (~90 lines vs ~250)

### What works now
- `run.setText()` preserves font, size, bold, italic, underline, colors, links — all formatting stays intact
- Reverse iteration prevents index corruption
- Handles shapes, tables, and grouped elements
- Extensible language menu preserved

### Code Snapshot (v2.0.0)
<details>
<summary>Click to expand full Code.gs for v2.0.0</summary>

```javascript
// ============================================================
// GSLIDE Translator - Google Slides Translation Script
// Version: 2.0.0
// Translates text run-by-run in reverse, preserving formatting
// ============================================================

var LANGUAGES = {
  'en_to_pt': { source: 'en', target: 'pt', label: 'English → Portuguese' }
};

function onOpen() {
  var ui = SlidesApp.getUi();
  var menu = ui.createMenu('Translate');

  Object.keys(LANGUAGES).forEach(function(key) {
    menu.addItem(LANGUAGES[key].label, 'translate_' + key);
  });

  menu.addSeparator();
  menu.addItem('Translate current slide only (EN → PT)', 'translateCurrent_en_to_pt');
  menu.addToUi();
}

function translate_en_to_pt() {
  translatePresentation('en', 'pt');
}

function translateCurrent_en_to_pt() {
  translateCurrentSlide('en', 'pt');
}

function translatePresentation(sourceLang, targetLang) {
  var presentation = SlidesApp.getActivePresentation();
  var slides = presentation.getSlides();

  for (var i = 0; i < slides.length; i++) {
    translateSlide(slides[i], sourceLang, targetLang);
  }

  SlidesApp.getUi().alert('Done! Translated ' + slides.length + ' slides.');
}

function translateCurrentSlide(sourceLang, targetLang) {
  var presentation = SlidesApp.getActivePresentation();
  var selection = presentation.getSelection();
  var currentPage = selection.getCurrentPage();

  if (!currentPage) {
    SlidesApp.getUi().alert('Could not determine the current slide.');
    return;
  }

  translateSlide(currentPage, sourceLang, targetLang);
  SlidesApp.getUi().alert('Done! Current slide translated.');
}

function translateSlide(slide, sourceLang, targetLang) {
  var elements = slide.getPageElements();

  for (var i = 0; i < elements.length; i++) {
    var element = elements[i];

    if (element.getPageElementType() === SlidesApp.PageElementType.SHAPE) {
      translateTextRange(element.asShape().getText(), sourceLang, targetLang);
    } else if (element.getPageElementType() === SlidesApp.PageElementType.TABLE) {
      var table = element.asTable();
      for (var r = 0; r < table.getNumRows(); r++) {
        for (var c = 0; c < table.getNumColumns(); c++) {
          translateTextRange(table.getCell(r, c).getText(), sourceLang, targetLang);
        }
      }
    } else if (element.getPageElementType() === SlidesApp.PageElementType.GROUP) {
      var children = element.asGroup().getChildren();
      for (var g = 0; g < children.length; g++) {
        if (children[g].getPageElementType() === SlidesApp.PageElementType.SHAPE) {
          translateTextRange(children[g].asShape().getText(), sourceLang, targetLang);
        }
      }
    }
  }
}

function translateTextRange(textRange, sourceLang, targetLang) {
  var runs = textRange.getRuns();

  for (var k = runs.length - 1; k >= 0; k--) {
    var run = runs[k];
    var originalText = run.asString();

    if (!originalText || originalText.trim() === '' || originalText.trim() === '\n') continue;

    var translated = LanguageApp.translate(originalText, sourceLang, targetLang);
    run.setText(translated);
  }
}
```

</details>

---

## [1.2.0] - 2026-06-09

### Bug Fixes
- **Fixed text duplication (root cause):** The paragraph-by-paragraph iteration (`getParagraphs()` → `getRuns()` per paragraph) was producing overlapping runs. Replaced with a single `textRange.getRuns()` call which returns the flat, non-overlapping list of styled segments across the entire text box.
- Removed paragraph style restoration (it was not the cause but added complexity; `setText` preserves paragraph structure)

### Changes
- Simplified `translateTextRange` — no more paragraph iteration, just flat runs
- Clearer variable naming: `originalText` vs `translatedText` per run

### Code Snapshot (v1.2.0)
<details>
<summary>Click to expand full Code.gs for v1.2.0</summary>

```javascript
// ============================================================
// GSLIDE Translator - Google Slides Translation Script
// Version: 1.2.0
// Translates text in slides preserving all formatting
// ============================================================

var LANGUAGES = {
  'en_to_pt': { source: 'en', target: 'pt', label: 'English → Portuguese' }
};

function onOpen() {
  var ui = SlidesApp.getUi();
  var menu = ui.createMenu('Translate');

  Object.keys(LANGUAGES).forEach(function(key) {
    menu.addItem(LANGUAGES[key].label, 'translate_' + key);
  });

  menu.addSeparator();
  menu.addItem('Translate current slide only...', 'showSlideMenu');
  menu.addToUi();
}

function translate_en_to_pt() {
  translatePresentation('en', 'pt');
}

function showSlideMenu() {
  var ui = SlidesApp.getUi();
  var result = ui.alert(
    'Translate Current Slide',
    'Choose a translation pair from the Translate menu.\nUse "Translate current slide only" options.',
    ui.ButtonSet.OK
  );
}

function translateCurrent_en_to_pt() {
  translateCurrentSlide('en', 'pt');
}

function translatePresentation(sourceLang, targetLang) {
  var presentation = SlidesApp.getActivePresentation();
  var slides = presentation.getSlides();
  var ui = SlidesApp.getUi();

  var confirm = ui.alert(
    'Translate All Slides',
    'This will translate all text from ' + sourceLang.toUpperCase() +
    ' to ' + targetLang.toUpperCase() + '.\n\n' +
    'Total slides: ' + slides.length + '\n\n' +
    'Make sure you have a backup or can use version history to revert.',
    ui.ButtonSet.OK_CANCEL
  );

  if (confirm !== ui.Button.OK) return;

  var count = 0;
  for (var i = 0; i < slides.length; i++) {
    count += translateSlide(slides[i], sourceLang, targetLang);
  }

  ui.alert('Done!', 'Translated ' + count + ' text elements across ' + slides.length + ' slides.', ui.ButtonSet.OK);
}

function translateCurrentSlide(sourceLang, targetLang) {
  var presentation = SlidesApp.getActivePresentation();
  var selection = presentation.getSelection();
  var currentPage = selection.getCurrentPage();

  if (!currentPage) {
    SlidesApp.getUi().alert('Error', 'Could not determine the current slide.', SlidesApp.getUi().ButtonSet.OK);
    return;
  }

  var count = translateSlide(currentPage, sourceLang, targetLang);
  SlidesApp.getUi().alert('Done!', 'Translated ' + count + ' text elements on this slide.', SlidesApp.getUi().ButtonSet.OK);
}

function translateSlide(slide, sourceLang, targetLang) {
  var elements = slide.getPageElements();
  var count = 0;

  for (var i = 0; i < elements.length; i++) {
    var element = elements[i];

    if (element.getPageElementType() === SlidesApp.PageElementType.SHAPE) {
      var shape = element.asShape();
      if (shape.getText().asString().trim().length > 0) {
        translateTextRange(shape.getText(), sourceLang, targetLang);
        count++;
      }
    } else if (element.getPageElementType() === SlidesApp.PageElementType.TABLE) {
      var table = element.asTable();
      count += translateTable(table, sourceLang, targetLang);
    } else if (element.getPageElementType() === SlidesApp.PageElementType.GROUP) {
      var group = element.asGroup();
      count += translateGroup(group, sourceLang, targetLang);
    }
  }

  return count;
}

function translateTable(table, sourceLang, targetLang) {
  var count = 0;
  for (var row = 0; row < table.getNumRows(); row++) {
    for (var col = 0; col < table.getNumColumns(); col++) {
      var cell = table.getCell(row, col);
      var textRange = cell.getText();
      if (textRange.asString().trim().length > 0) {
        translateTextRange(textRange, sourceLang, targetLang);
        count++;
      }
    }
  }
  return count;
}

function translateGroup(group, sourceLang, targetLang) {
  var children = group.getChildren();
  var count = 0;

  for (var i = 0; i < children.length; i++) {
    var child = children[i];
    if (child.getPageElementType() === SlidesApp.PageElementType.SHAPE) {
      var shape = child.asShape();
      if (shape.getText().asString().trim().length > 0) {
        translateTextRange(shape.getText(), sourceLang, targetLang);
        count++;
      }
    }
  }

  return count;
}

function translateTextRange(textRange, sourceLang, targetLang) {
  var fullString = textRange.asString();
  if (fullString.trim().length === 0) return;

  var runs = textRange.getRuns();
  var allRuns = [];

  for (var r = 0; r < runs.length; r++) {
    var run = runs[r];
    var text = run.asString();
    var style = run.getTextStyle();

    allRuns.push({
      originalText: text,
      translatedText: text,
      fontFamily: style.getFontFamily(),
      fontSize: style.getFontSize(),
      bold: style.isBold(),
      italic: style.isItalic(),
      underline: style.isUnderline(),
      strikethrough: style.isStrikethrough(),
      foregroundColor: style.getForegroundColor(),
      hasBackground: style.getBackgroundColor() !== null,
      backgroundColor: style.getBackgroundColor(),
      link: style.getLink()
    });
  }

  if (allRuns.length === 0) return;

  for (var i = 0; i < allRuns.length; i++) {
    var originalText = allRuns[i].originalText;
    var stripped = originalText.replace(/\n/g, '').trim();
    if (stripped.length === 0) continue;

    var hasNewline = originalText.endsWith('\n');
    var textToTranslate = hasNewline ? originalText.slice(0, -1) : originalText;

    if (textToTranslate.trim().length > 0) {
      var translated = LanguageApp.translate(textToTranslate, sourceLang, targetLang);
      allRuns[i].translatedText = translated + (hasNewline ? '\n' : '');
    }
  }

  var fullText = '';
  for (var i = 0; i < allRuns.length; i++) {
    fullText += allRuns[i].translatedText;
  }
  if (fullText.endsWith('\n')) {
    fullText = fullText.slice(0, -1);
  }

  textRange.setText(fullText);

  var offset = 0;
  for (var i = 0; i < allRuns.length; i++) {
    var runData = allRuns[i];
    var runText = runData.translatedText;

    var isLastRun = (i === allRuns.length - 1);
    var runLength = runText.length;
    if (isLastRun && runText.endsWith('\n')) {
      runLength--;
    }

    if (runLength <= 0) continue;

    var endPos = offset + runLength;
    var totalLength = textRange.asString().length;
    if (endPos > totalLength) endPos = totalLength;
    if (offset >= totalLength) break;

    var range = textRange.getRange(offset, endPos);
    var style = range.getTextStyle();

    if (runData.fontFamily) style.setFontFamily(runData.fontFamily);
    if (runData.fontSize) style.setFontSize(runData.fontSize);
    if (runData.bold !== null) style.setBold(runData.bold);
    if (runData.italic !== null) style.setItalic(runData.italic);
    if (runData.underline !== null) style.setUnderline(runData.underline);
    if (runData.strikethrough !== null) style.setStrikethrough(runData.strikethrough);
    if (runData.foregroundColor) style.setForegroundColor(runData.foregroundColor);

    if (runData.hasBackground && runData.backgroundColor) {
      style.setBackgroundColor(runData.backgroundColor);
    } else {
      style.setBackgroundColorTransparent();
    }

    if (runData.link) {
      style.setLinkUrl(runData.link.getUrl());
    }

    offset = endPos;
  }
}
```

</details>

---

## [1.1.0] - 2026-06-09

### Bug Fixes
- **Fixed text duplication:** Replaced `appendText` rebuild with `setText` + positional formatting. The old approach caused paragraph newlines to duplicate text content.
- **Fixed unwanted background color:** `appendText` inherited the previous run's background style. Now explicitly tracks whether the original run had a background (`hasBackground` flag) and calls `setBackgroundColorTransparent()` for runs that were originally transparent.

### Changes
- `translateTextRange` completely rewritten:
  1. Collects all runs + formatting (same as before)
  2. Translates each run individually (same as before)
  3. **NEW:** Builds full translated string and uses `setText()` to replace all at once
  4. **NEW:** Reapplies formatting by character offset position
  5. **NEW:** Uses `setBackgroundColorTransparent()` for runs without background

### Code Snapshot (v1.1.0)
<details>
<summary>Click to expand full Code.gs for v1.1.0</summary>

```javascript
// ============================================================
// GSLIDE Translator - Google Slides Translation Script
// Version: 1.1.0
// Translates text in slides preserving all formatting
// ============================================================

var LANGUAGES = {
  'en_to_pt': { source: 'en', target: 'pt', label: 'English → Portuguese' }
};

function onOpen() {
  var ui = SlidesApp.getUi();
  var menu = ui.createMenu('Translate');

  Object.keys(LANGUAGES).forEach(function(key) {
    menu.addItem(LANGUAGES[key].label, 'translate_' + key);
  });

  menu.addSeparator();
  menu.addItem('Translate current slide only...', 'showSlideMenu');
  menu.addToUi();
}

function translate_en_to_pt() {
  translatePresentation('en', 'pt');
}

function showSlideMenu() {
  var ui = SlidesApp.getUi();
  var result = ui.alert(
    'Translate Current Slide',
    'Choose a translation pair from the Translate menu.\nUse "Translate current slide only" options.',
    ui.ButtonSet.OK
  );
}

function translateCurrent_en_to_pt() {
  translateCurrentSlide('en', 'pt');
}

function translatePresentation(sourceLang, targetLang) {
  var presentation = SlidesApp.getActivePresentation();
  var slides = presentation.getSlides();
  var ui = SlidesApp.getUi();

  var confirm = ui.alert(
    'Translate All Slides',
    'This will translate all text from ' + sourceLang.toUpperCase() +
    ' to ' + targetLang.toUpperCase() + '.\n\n' +
    'Total slides: ' + slides.length + '\n\n' +
    'Make sure you have a backup or can use version history to revert.',
    ui.ButtonSet.OK_CANCEL
  );

  if (confirm !== ui.Button.OK) return;

  var count = 0;
  for (var i = 0; i < slides.length; i++) {
    count += translateSlide(slides[i], sourceLang, targetLang);
  }

  ui.alert('Done!', 'Translated ' + count + ' text elements across ' + slides.length + ' slides.', ui.ButtonSet.OK);
}

function translateCurrentSlide(sourceLang, targetLang) {
  var presentation = SlidesApp.getActivePresentation();
  var selection = presentation.getSelection();
  var currentPage = selection.getCurrentPage();

  if (!currentPage) {
    SlidesApp.getUi().alert('Error', 'Could not determine the current slide.', SlidesApp.getUi().ButtonSet.OK);
    return;
  }

  var count = translateSlide(currentPage, sourceLang, targetLang);
  SlidesApp.getUi().alert('Done!', 'Translated ' + count + ' text elements on this slide.', SlidesApp.getUi().ButtonSet.OK);
}

function translateSlide(slide, sourceLang, targetLang) {
  var elements = slide.getPageElements();
  var count = 0;

  for (var i = 0; i < elements.length; i++) {
    var element = elements[i];

    if (element.getPageElementType() === SlidesApp.PageElementType.SHAPE) {
      var shape = element.asShape();
      if (shape.getText().asString().trim().length > 0) {
        translateTextRange(shape.getText(), sourceLang, targetLang);
        count++;
      }
    } else if (element.getPageElementType() === SlidesApp.PageElementType.TABLE) {
      var table = element.asTable();
      count += translateTable(table, sourceLang, targetLang);
    } else if (element.getPageElementType() === SlidesApp.PageElementType.GROUP) {
      var group = element.asGroup();
      count += translateGroup(group, sourceLang, targetLang);
    }
  }

  return count;
}

function translateTable(table, sourceLang, targetLang) {
  var count = 0;
  for (var row = 0; row < table.getNumRows(); row++) {
    for (var col = 0; col < table.getNumColumns(); col++) {
      var cell = table.getCell(row, col);
      var textRange = cell.getText();
      if (textRange.asString().trim().length > 0) {
        translateTextRange(textRange, sourceLang, targetLang);
        count++;
      }
    }
  }
  return count;
}

function translateGroup(group, sourceLang, targetLang) {
  var children = group.getChildren();
  var count = 0;

  for (var i = 0; i < children.length; i++) {
    var child = children[i];
    if (child.getPageElementType() === SlidesApp.PageElementType.SHAPE) {
      var shape = child.asShape();
      if (shape.getText().asString().trim().length > 0) {
        translateTextRange(shape.getText(), sourceLang, targetLang);
        count++;
      }
    }
  }

  return count;
}

function translateTextRange(textRange, sourceLang, targetLang) {
  var paragraphs = textRange.getParagraphs();
  var allRuns = [];

  for (var p = 0; p < paragraphs.length; p++) {
    var paragraph = paragraphs[p];
    var pRange = paragraph.getRange();
    var paragraphStyle = pRange.getParagraphStyle();
    var runs = pRange.getRuns();

    for (var r = 0; r < runs.length; r++) {
      var run = runs[r];
      var text = run.asString();
      var style = run.getTextStyle();

      allRuns.push({
        text: text,
        fontFamily: style.getFontFamily(),
        fontSize: style.getFontSize(),
        bold: style.isBold(),
        italic: style.isItalic(),
        underline: style.isUnderline(),
        strikethrough: style.isStrikethrough(),
        foregroundColor: style.getForegroundColor(),
        hasBackground: style.getBackgroundColor() !== null,
        backgroundColor: style.getBackgroundColor(),
        link: style.getLink(),
        paragraphIndex: p,
        paragraphAlignment: paragraphStyle.getParagraphAlignment(),
        lineSpacing: paragraphStyle.getLineSpacing(),
        spaceAbove: paragraphStyle.getSpaceAbove(),
        spaceBelow: paragraphStyle.getSpaceBelow(),
        indentStart: paragraphStyle.getIndentStart(),
        indentEnd: paragraphStyle.getIndentEnd(),
        indentFirstLine: paragraphStyle.getIndentFirstLine()
      });
    }
  }

  if (allRuns.length === 0) return;

  for (var i = 0; i < allRuns.length; i++) {
    var originalText = allRuns[i].text;
    if (originalText.replace(/\n/g, '').trim().length === 0) continue;

    var hasNewline = originalText.endsWith('\n');
    var textToTranslate = hasNewline ? originalText.slice(0, -1) : originalText;

    if (textToTranslate.trim().length > 0) {
      allRuns[i].text = LanguageApp.translate(textToTranslate, sourceLang, targetLang) + (hasNewline ? '\n' : '');
    }
  }

  var fullText = '';
  for (var i = 0; i < allRuns.length; i++) {
    fullText += allRuns[i].text;
  }

  if (fullText.endsWith('\n')) {
    fullText = fullText.slice(0, -1);
  }

  textRange.setText(fullText);

  var offset = 0;
  for (var i = 0; i < allRuns.length; i++) {
    var runData = allRuns[i];
    var runText = runData.text;

    var isLastRun = (i === allRuns.length - 1);
    var runLength = runText.length;
    if (isLastRun && runText.endsWith('\n')) {
      runLength = runLength - 1;
    }

    if (runLength <= 0) {
      offset += runText.length;
      if (isLastRun && runText.endsWith('\n')) offset--;
      continue;
    }

    var endPos = offset + runLength;
    var totalLength = textRange.asString().length;
    if (endPos > totalLength) endPos = totalLength;
    if (offset >= totalLength) break;

    var range = textRange.getRange(offset, endPos);
    var style = range.getTextStyle();

    if (runData.fontFamily) style.setFontFamily(runData.fontFamily);
    if (runData.fontSize) style.setFontSize(runData.fontSize);
    if (runData.bold !== null) style.setBold(runData.bold);
    if (runData.italic !== null) style.setItalic(runData.italic);
    if (runData.underline !== null) style.setUnderline(runData.underline);
    if (runData.strikethrough !== null) style.setStrikethrough(runData.strikethrough);
    if (runData.foregroundColor) style.setForegroundColor(runData.foregroundColor);

    if (runData.hasBackground && runData.backgroundColor) {
      style.setBackgroundColor(runData.backgroundColor);
    } else {
      style.setBackgroundColorTransparent();
    }

    if (runData.link) {
      style.setLinkUrl(runData.link.getUrl());
    }

    var pStyle = range.getParagraphStyle();
    if (runData.paragraphAlignment) pStyle.setParagraphAlignment(runData.paragraphAlignment);
    if (runData.lineSpacing) pStyle.setLineSpacing(runData.lineSpacing);
    if (runData.spaceAbove) pStyle.setSpaceAbove(runData.spaceAbove);
    if (runData.spaceBelow) pStyle.setSpaceBelow(runData.spaceBelow);
    if (runData.indentStart) pStyle.setIndentStart(runData.indentStart);
    if (runData.indentEnd) pStyle.setIndentEnd(runData.indentEnd);
    if (runData.indentFirstLine) pStyle.setIndentFirstLine(runData.indentFirstLine);

    offset = endPos;
  }
}
```

</details>

---

## [1.0.0] - 2026-06-09

### Features
- Custom menu "Translate" added to Google Slides UI
- English → Portuguese translation (via Google Translate / LanguageApp)
- Translate all slides at once or current slide only
- Preserves all text formatting:
  - Font family and size
  - Bold, italic, underline, strikethrough
  - Text color (foreground and background)
  - Hyperlinks
  - Paragraph alignment, line spacing, indentation
- Handles shapes, tables, and grouped elements
- Confirmation dialog before translating all slides
- Designed to easily add more language pairs in future

### How to add a new language
1. Add entry to `LANGUAGES` object in `Code.gs`
2. Add a `translate_<key>()` function
3. Add a `translateCurrent_<key>()` function
4. The menu auto-builds from the `LANGUAGES` object

### Code Snapshot (v1.0.0)
<details>
<summary>Click to expand full Code.gs for v1.0.0</summary>

```javascript
// ============================================================
// GSLIDE Translator - Google Slides Translation Script
// Version: 1.0.0
// Translates text in slides preserving all formatting
// ============================================================

var LANGUAGES = {
  'en_to_pt': { source: 'en', target: 'pt', label: 'English → Portuguese' }
};

function onOpen() {
  var ui = SlidesApp.getUi();
  var menu = ui.createMenu('Translate');

  Object.keys(LANGUAGES).forEach(function(key) {
    menu.addItem(LANGUAGES[key].label, 'translate_' + key);
  });

  menu.addSeparator();
  menu.addItem('Translate current slide only...', 'showSlideMenu');
  menu.addToUi();
}

function translate_en_to_pt() {
  translatePresentation('en', 'pt');
}

function showSlideMenu() {
  var ui = SlidesApp.getUi();
  var result = ui.alert(
    'Translate Current Slide',
    'Choose a translation pair from the Translate menu.\nUse "Translate current slide only" options.',
    ui.ButtonSet.OK
  );
}

function translateCurrent_en_to_pt() {
  translateCurrentSlide('en', 'pt');
}

function translatePresentation(sourceLang, targetLang) {
  var presentation = SlidesApp.getActivePresentation();
  var slides = presentation.getSlides();
  var ui = SlidesApp.getUi();

  var confirm = ui.alert(
    'Translate All Slides',
    'This will translate all text from ' + sourceLang.toUpperCase() +
    ' to ' + targetLang.toUpperCase() + '.\n\n' +
    'Total slides: ' + slides.length + '\n\n' +
    'Make sure you have a backup or can use version history to revert.',
    ui.ButtonSet.OK_CANCEL
  );

  if (confirm !== ui.Button.OK) return;

  var count = 0;
  for (var i = 0; i < slides.length; i++) {
    count += translateSlide(slides[i], sourceLang, targetLang);
  }

  ui.alert('Done!', 'Translated ' + count + ' text elements across ' + slides.length + ' slides.', ui.ButtonSet.OK);
}

function translateCurrentSlide(sourceLang, targetLang) {
  var presentation = SlidesApp.getActivePresentation();
  var selection = presentation.getSelection();
  var currentPage = selection.getCurrentPage();

  if (!currentPage) {
    SlidesApp.getUi().alert('Error', 'Could not determine the current slide.', SlidesApp.getUi().ButtonSet.OK);
    return;
  }

  var count = translateSlide(currentPage, sourceLang, targetLang);
  SlidesApp.getUi().alert('Done!', 'Translated ' + count + ' text elements on this slide.', SlidesApp.getUi().ButtonSet.OK);
}

function translateSlide(slide, sourceLang, targetLang) {
  var elements = slide.getPageElements();
  var count = 0;

  for (var i = 0; i < elements.length; i++) {
    var element = elements[i];

    if (element.getPageElementType() === SlidesApp.PageElementType.SHAPE) {
      var shape = element.asShape();
      if (shape.getText().asString().trim().length > 0) {
        translateTextRange(shape.getText(), sourceLang, targetLang);
        count++;
      }
    } else if (element.getPageElementType() === SlidesApp.PageElementType.TABLE) {
      var table = element.asTable();
      count += translateTable(table, sourceLang, targetLang);
    } else if (element.getPageElementType() === SlidesApp.PageElementType.GROUP) {
      var group = element.asGroup();
      count += translateGroup(group, sourceLang, targetLang);
    }
  }

  return count;
}

function translateTable(table, sourceLang, targetLang) {
  var count = 0;
  for (var row = 0; row < table.getNumRows(); row++) {
    for (var col = 0; col < table.getNumColumns(); col++) {
      var cell = table.getCell(row, col);
      var textRange = cell.getText();
      if (textRange.asString().trim().length > 0) {
        translateTextRange(textRange, sourceLang, targetLang);
        count++;
      }
    }
  }
  return count;
}

function translateGroup(group, sourceLang, targetLang) {
  var children = group.getChildren();
  var count = 0;

  for (var i = 0; i < children.length; i++) {
    var child = children[i];
    if (child.getPageElementType() === SlidesApp.PageElementType.SHAPE) {
      var shape = child.asShape();
      if (shape.getText().asString().trim().length > 0) {
        translateTextRange(shape.getText(), sourceLang, targetLang);
        count++;
      }
    }
  }

  return count;
}

function translateTextRange(textRange, sourceLang, targetLang) {
  var paragraphs = textRange.getParagraphs();
  var allRuns = [];

  for (var p = 0; p < paragraphs.length; p++) {
    var paragraph = paragraphs[p];
    var paragraphStyle = paragraph.getRange().getParagraphStyle();
    var runs = paragraph.getRange().getRuns();

    for (var r = 0; r < runs.length; r++) {
      var run = runs[r];
      var text = run.asString();
      var style = run.getTextStyle();

      allRuns.push({
        text: text,
        fontFamily: style.getFontFamily(),
        fontSize: style.getFontSize(),
        bold: style.isBold(),
        italic: style.isItalic(),
        underline: style.isUnderline(),
        strikethrough: style.isStrikethrough(),
        foregroundColor: style.getForegroundColor(),
        backgroundColor: style.getBackgroundColor(),
        link: style.getLink(),
        paragraphIndex: p,
        paragraphAlignment: paragraphStyle.getParagraphAlignment(),
        lineSpacing: paragraphStyle.getLineSpacing(),
        spaceAbove: paragraphStyle.getSpaceAbove(),
        spaceBelow: paragraphStyle.getSpaceBelow(),
        indentStart: paragraphStyle.getIndentStart(),
        indentEnd: paragraphStyle.getIndentEnd(),
        indentFirstLine: paragraphStyle.getIndentFirstLine()
      });
    }
  }

  if (allRuns.length === 0) return;

  for (var i = 0; i < allRuns.length; i++) {
    var originalText = allRuns[i].text;
    if (originalText.trim().length === 0) continue;

    var hasNewline = originalText.endsWith('\n');
    var textToTranslate = hasNewline ? originalText.slice(0, -1) : originalText;

    if (textToTranslate.trim().length > 0) {
      allRuns[i].text = LanguageApp.translate(textToTranslate, sourceLang, targetLang) + (hasNewline ? '\n' : '');
    }
  }

  textRange.clear();

  for (var i = 0; i < allRuns.length; i++) {
    var runData = allRuns[i];
    var insertedText = runData.text;

    if (insertedText.length === 0) continue;

    var startIndex = textRange.asString().length - 1;
    if (startIndex < 0) startIndex = 0;

    textRange.appendText(insertedText);

    var endIndex = textRange.asString().length - 1;
    var insertedRange = textRange.getRange(startIndex, endIndex);
    var style = insertedRange.getTextStyle();

    if (runData.fontFamily) style.setFontFamily(runData.fontFamily);
    if (runData.fontSize) style.setFontSize(runData.fontSize);
    if (runData.bold !== null) style.setBold(runData.bold);
    if (runData.italic !== null) style.setItalic(runData.italic);
    if (runData.underline !== null) style.setUnderline(runData.underline);
    if (runData.strikethrough !== null) style.setStrikethrough(runData.strikethrough);
    if (runData.foregroundColor) style.setForegroundColor(runData.foregroundColor);
    if (runData.backgroundColor) style.setBackgroundColor(runData.backgroundColor);
    if (runData.link) style.setLinkUrl(runData.link.getUrl());

    var pStyle = insertedRange.getParagraphStyle();
    if (runData.paragraphAlignment) pStyle.setParagraphAlignment(runData.paragraphAlignment);
    if (runData.lineSpacing) pStyle.setLineSpacing(runData.lineSpacing);
    if (runData.spaceAbove) pStyle.setSpaceAbove(runData.spaceAbove);
    if (runData.spaceBelow) pStyle.setSpaceBelow(runData.spaceBelow);
    if (runData.indentStart) pStyle.setIndentStart(runData.indentStart);
    if (runData.indentEnd) pStyle.setIndentEnd(runData.indentEnd);
    if (runData.indentFirstLine) pStyle.setIndentFirstLine(runData.indentFirstLine);
  }
}
```

</details>

---
