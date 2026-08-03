// ============================================================
// GDOC Translator - Google Docs Translation Script
// Version: 1.0.0
// Translates sentence by sentence, preserving all formatting
// ============================================================

var DOC_LANGUAGES = {
  'en_to_pt': { source: 'en', target: 'pt', label: 'English → Portuguese' },
  'en_to_es': { source: 'en', target: 'es', label: 'English → Spanish' },
  'es_to_pt': { source: 'es', target: 'pt', label: 'Spanish → Portuguese' }
};

function onOpen() {
  var ui = DocumentApp.getUi();
  var menu = ui.createMenu('Translate');

  Object.keys(DOC_LANGUAGES).forEach(function(key) {
    menu.addItem(DOC_LANGUAGES[key].label, 'translateDoc_' + key);
  });

  menu.addToUi();
}

function translateDoc_en_to_pt() {
  translateDocument('en', 'pt');
}

function translateDoc_en_to_es() {
  translateDocument('en', 'es');
}

function translateDoc_es_to_pt() {
  translateDocument('es', 'pt');
}

function translateDocument(sourceLang, targetLang) {
  var doc = DocumentApp.getActiveDocument();
  var body = doc.getBody();
  var totalElements = body.getNumChildren();

  for (var i = 0; i < totalElements; i++) {
    var element = body.getChild(i);
    var type = element.getType();

    if (type === DocumentApp.ElementType.PARAGRAPH) {
      translateParagraph(element.asParagraph(), sourceLang, targetLang);
    } else if (type === DocumentApp.ElementType.LIST_ITEM) {
      translateParagraph(element.asListItem(), sourceLang, targetLang);
    } else if (type === DocumentApp.ElementType.TABLE) {
      translateTable(element.asTable(), sourceLang, targetLang);
    }
  }

  DocumentApp.getUi().alert('Done! Document translated.');
}

function translateTable(table, sourceLang, targetLang) {
  for (var r = 0; r < table.getNumRows(); r++) {
    var row = table.getRow(r);
    for (var c = 0; c < row.getNumCells(); c++) {
      var cell = row.getCell(c);
      for (var p = 0; p < cell.getNumChildren(); p++) {
        var child = cell.getChild(p);
        if (child.getType() === DocumentApp.ElementType.PARAGRAPH) {
          translateParagraph(child.asParagraph(), sourceLang, targetLang);
        } else if (child.getType() === DocumentApp.ElementType.LIST_ITEM) {
          translateParagraph(child.asListItem(), sourceLang, targetLang);
        }
      }
    }
  }
}

function translateParagraph(paragraph, sourceLang, targetLang) {
  var text = paragraph.editAsText();
  var fullText = text.getText();

  if (!fullText || fullText.trim() === '') return;

  var sentences = splitSentences(fullText);
  var offset = 0;

  for (var i = 0; i < sentences.length; i++) {
    var sentence = sentences[i];
    if (sentence.trim() === '') {
      offset += sentence.length;
      continue;
    }

    var translated = LanguageApp.translate(sentence, sourceLang, targetLang);

    var startIndex = offset;
    var endIndex = offset + sentence.length - 1;

    text.deleteText(startIndex, endIndex);
    text.insertText(startIndex, translated);

    offset += translated.length;
  }
}

function splitSentences(text) {
  var sentences = [];
  var current = '';

  for (var i = 0; i < text.length; i++) {
    current += text[i];

    if ((text[i] === '.' || text[i] === '!' || text[i] === '?') &&
        (i + 1 >= text.length || text[i + 1] === ' ' || text[i + 1] === '\n')) {
      if (i + 1 < text.length && text[i + 1] === ' ') {
        current += text[i + 1];
        i++;
      }
      sentences.push(current);
      current = '';
    }
  }

  if (current.length > 0) {
    sentences.push(current);
  }

  return sentences;
}
