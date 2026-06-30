// ============================================================
// GSLIDE Translator - Google Slides Translation Script
// Version: 2.1.0
// Translates text run-by-run in reverse, preserving formatting
// ============================================================

var LANGUAGES = {
  'en_to_pt': { source: 'en', target: 'pt', label: 'English → Portuguese' },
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
  menu.addItem('Current slide only (ES → PT)', 'translateCurrent_es_to_pt');
  menu.addToUi();
}

function translate_en_to_pt() {
  translatePresentation('en', 'pt');
}

function translate_es_to_pt() {
  translatePresentation('es', 'pt');
}

function translateCurrent_en_to_pt() {
  translateCurrentSlide('en', 'pt');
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
