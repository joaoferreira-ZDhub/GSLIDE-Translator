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

// --- Translation entry points ---

function translate_en_to_pt() {
  translatePresentation('en', 'pt');
}

function showSlideMenu() {
  var ui = SlidesApp.getUi();
  var menu = ui.createMenu('Translate Current Slide');

  Object.keys(LANGUAGES).forEach(function(key) {
    menu.addItem(LANGUAGES[key].label, 'translateCurrent_' + key);
  });

  var result = ui.alert(
    'Translate Current Slide',
    'Choose a translation pair from the Translate menu.\nUse "Translate current slide only" options.',
    ui.ButtonSet.OK
  );
}

function translateCurrent_en_to_pt() {
  translateCurrentSlide('en', 'pt');
}

// --- Core translation logic ---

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

  // Translate each run individually, skip whitespace/newline-only
  for (var i = 0; i < allRuns.length; i++) {
    var originalText = allRuns[i].text;
    if (originalText.replace(/\n/g, '').trim().length === 0) continue;

    var hasNewline = originalText.endsWith('\n');
    var textToTranslate = hasNewline ? originalText.slice(0, -1) : originalText;

    if (textToTranslate.trim().length > 0) {
      allRuns[i].text = LanguageApp.translate(textToTranslate, sourceLang, targetLang) + (hasNewline ? '\n' : '');
    }
  }

  // Build the full translated string
  var fullText = '';
  for (var i = 0; i < allRuns.length; i++) {
    fullText += allRuns[i].text;
  }

  // Remove trailing newline that Slides adds automatically
  if (fullText.endsWith('\n')) {
    fullText = fullText.slice(0, -1);
  }

  // Replace all text at once (avoids duplication from appendText)
  textRange.setText(fullText);

  // Now reapply formatting to each run by character position
  var offset = 0;
  for (var i = 0; i < allRuns.length; i++) {
    var runData = allRuns[i];
    var runText = runData.text;

    // The last run's trailing \n is implicit in Slides, don't count it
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

    // Only set background if original had one; otherwise clear it
    if (runData.hasBackground && runData.backgroundColor) {
      style.setBackgroundColor(runData.backgroundColor);
    } else {
      style.setBackgroundColorTransparent();
    }

    if (runData.link) {
      style.setLinkUrl(runData.link.getUrl());
    }

    // Restore paragraph style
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
