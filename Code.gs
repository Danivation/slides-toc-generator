/**
 * TABLE OF CONTENTS BUILDER — Sidebar Add-on for Google Slides
 * -----------------------------------------------------------------------
 * Lets you define chapters (name + start/end slide) in a sidebar UI, then
 * generates a chapter-grouped, page-numbered, hyperlinked TOC on a slide
 * you designate. Chapters are remembered per-file (PropertiesService),
 * keyed by each slide's permanent objectId — so reordering, inserting, or
 * deleting slides elsewhere in the deck never breaks a chapter reference;
 * only deleting a slide that IS a chapter boundary requires re-picking it.
 *
 * INSTALL:
 *   1. Open your Slides deck > Extensions > Apps Script
 *   2. Replace/create "Code.gs" with this file's contents
 *   3. File (+) > HTML file > name it exactly "Sidebar" (Apps Script adds
 *      the .html extension itself) > paste in Sidebar.html's contents
 *   4. Save both files, reload the Slides tab
 *   5. Menu: "Table of Contents" > "Open TOC Builder"
 * -----------------------------------------------------------------------
 */

const PROP_KEY = 'TOC_CONFIG_V1';
const TEMPLATE_PRESENTATION_ID = '1XzBJzEsMa1Kzb1bGQhQQsRy6viQplrq0EI5qeprSFQA';

const STYLE = {
  PAGE_END_Y: 730,
  START_Y: 87,
  TABLE_LEFT: 60,
  TABLE_WIDTH: 490,
  ROW_HEIGHT: 21,
  HEADER_ROW_HEIGHT: 37.5,
  HEADER_GAP: 10,
  CHAPTER_GAP: 17,
  PAGE_COL_WIDTH: 70,
  PAGE_OFFSET: 415,
  HEADER_WIDTH: 490,
  HEADER_BG: '#eeeeee',
  HEADER_BORDER: '#595959',
  ROW_BG_EVEN: '#ffffff',
  ROW_BG_ODD: '#ffffff',
  FONT_FAMILY: 'Barlow',
  HEADER_FONT_SIZE: 18,
  ROW_FONT_SIZE: 16,
  TAG: 'TOC_AUTOGEN',
};

function onOpen() {
  SlidesApp.getUi()
    .createMenu('Table of Contents')
    .addItem('Open TOC Builder', 'showSidebar')
    .addToUi();
}

function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar').setTitle('TOC Builder');
  SlidesApp.getUi().showSidebar(html);
}

/* ---------------------- Config persistence ---------------------- */

function getConfig() {
  const raw = PropertiesService.getDocumentProperties().getProperty(PROP_KEY);
  const parsed = raw ? JSON.parse(raw) : {};
  return {
    tocSlideId: parsed.tocSlideId || null,
    tocLastSlideId: parsed.tocLastSlideId || null,
    chapters: parsed.chapters || [],
    slideOverrides: parsed.slideOverrides || {}, // { [slideObjectId]: { hidden: bool, name: string } }
  };
}

function saveConfigObj(config) {
  PropertiesService.getDocumentProperties().setProperty(PROP_KEY, JSON.stringify(config));
  return config;
}

function saveChapters(chapters) {
  const config = getConfig();
  config.chapters = chapters;
  return saveConfigObj(config);
}

function saveTocData(chapters, slideOverrides) {
  const config = getConfig();
  config.chapters = chapters;
  config.slideOverrides = slideOverrides || {};
  return saveConfigObj(config);
}

function setTocSlideToCurrent() {
  const presentation = SlidesApp.getActivePresentation()
  const selection = presentation.getSelection();
  const currentPage = selection.getCurrentPage();
  if (!currentPage) {
    throw new Error('Could not detect the current slide — click a slide first, then try again.');
  }
  const config = getConfig();
  config.tocSlideId = currentPage.getObjectId();
  saveConfigObj(config);

  const slides = presentation.getSlides();

  const slideIndexMap = new Map();
  slides.forEach((slide, index) => {
    slideIndexMap.set(slide.getObjectId(), index);
  });
  return getSlideInfo(currentPage, slideIndexMap);
}

function setTocLastSlideToCurrent() {
  const presentation = SlidesApp.getActivePresentation()
  const selection = presentation.getSelection();
  const currentPage = selection.getCurrentPage();
  if (!currentPage) {
    throw new Error('Could not detect the current slide — click a slide first, then try again.');
  }
  const config = getConfig();
  config.tocLastSlideId = currentPage.getObjectId();
  saveConfigObj(config);

  const slides = presentation.getSlides();

  const slideIndexMap = new Map();
  slides.forEach((slide, index) => {
    slideIndexMap.set(slide.getObjectId(), index);
  });
  return getSlideInfo(currentPage, slideIndexMap);
}

/* ---------------------- Slide listing ---------------------- */

function getSlideList() {
  const slides = SlidesApp.getActivePresentation().getSlides();

  const slideIndexMap = new Map();
  slides.forEach((slide, index) => {
    slideIndexMap.set(slide.getObjectId(), index);
  });

  return slides.map(slide => getSlideInfo(slide, slideIndexMap));
}

function getSlideInfo(slide, slideIndexMap) {
  const idx = slideIndexMap.get(slide.getObjectId());

  return {
    id: slide.getObjectId(),
    pageNumber: idx + 1,
    title: getSlideTitle(slide, idx),
  };
}

function getSlideTitle(slide, idx) {
  const shapes = slide.getShapes();

  // Prefer the title placeholder
  for (const shape of shapes) {
    if (
      shape.getPlaceholderType &&
      (shape.getPlaceholderType() === SlidesApp.PlaceholderType.TITLE ||
       shape.getPlaceholderType() === SlidesApp.PlaceholderType.CENTERED_TITLE)
    ) {
      const text = shape.getText().asString().trim();
      // console.log(text);
      if (/\p{L}|\p{N}/u.test(text)) return text;
    }
  }

  return `Slide ${idx + 1}`;
}

/* ---------------------- TOC generation ---------------------- */

function generateTocFromConfig() {
  const presentation = SlidesApp.getActivePresentation();
  const slides = presentation.getSlides();

  const config = getConfig();
  if (!config.tocSlideId) {
    throw new Error('No TOC slide set yet. Click "Set current slide as TOC slide" first.');
  }
  if (!config.chapters || config.chapters.length === 0) {
    throw new Error('No chapters defined yet.');
  }

  const slidesById = {};
  slides.forEach((s, i) => { slidesById[s.getObjectId()] = { slide: s, index: i }; });

  const tocEntry = slidesById[config.tocSlideId];
  if (!tocEntry) throw new Error('The TOC slide could not be found — it may have been deleted. Set it again.');
  const tocSlide = tocEntry.slide;

  const lastTocEntry = slidesById[config.tocLastSlideId];
  if (!lastTocEntry) throw new Error('The TOC slide could not be found — it may have been deleted. Set it again.');
  const lastTocSlide = lastTocEntry.slide;

  // clear old toc
  clearGenerated(slides, tocEntry, lastTocEntry);

  let cursorY = STYLE.START_Y;
  let currentTocSlide = tocSlide;

  // get template rounded corner rectangle shape once
  const templatePresentation = SlidesApp.openById(TEMPLATE_PRESENTATION_ID);
  const roundedRectangleShape = templatePresentation.getSlides()[0].getShapes()[0];

  const pageWidth = presentation.getPageWidth();
  const left = (pageWidth - STYLE.TABLE_WIDTH) / 2;
  const titleWidth = STYLE.TABLE_WIDTH - STYLE.PAGE_COL_WIDTH;

  // loop for each chapter
  config.chapters.forEach(chapter => {
    // get start and end pages for chapter
    const startEntry = slidesById[chapter.startSlideId];
    const endEntry = slidesById[chapter.endSlideId];
    if (!startEntry || !endEntry) return; // referenced slide was deleted — skip gracefully

    let startIdx = startEntry.index;
    let endIdx = endEntry.index;
    if (startIdx > endIdx) { const t = startIdx; startIdx = endIdx; endIdx = t; }

    // first - draw the chapter header
    cursorY = drawChapterHeader(currentTocSlide, roundedRectangleShape, chapter.name, startIdx + 1, slides[startIdx], cursorY);

    // collect all pages in chapter
    const subEntries = [];
    for (let i = startIdx + 1; i <= endIdx; i++) {
      const slide = slides[i];
      const override = config.slideOverrides[slide.getObjectId()];
      if (override && override.hidden) continue; // permanently excluded from the TOC

      const title = (override && override.name && override.name.trim())
        ? override.name.trim()
        : getSlideTitle(slide, i);

      subEntries.push({ slide, title, pageNumber: i + 1 });
    }

    // DRAW PAGE ENTRIES
    if (subEntries.length > 0) {
      // add header gap (once, after chapter header)
      cursorY += STYLE.HEADER_GAP;

      // draw each subrow
      subEntries.forEach(entry => {
        // draw row and update cursor y
        cursorY = drawSubRow(pageWidth, left, titleWidth, currentTocSlide, entry, cursorY);

        // advance current slide by 1 if cursor is at the end of the page, and reset cursor
        if (cursorY > STYLE.PAGE_END_Y) {
          const currentSlideIndex = slidesById[currentTocSlide.getObjectId()].index;
          const lastSlideIndex = slidesById[config.tocLastSlideId].index;

          if (currentSlideIndex < lastSlideIndex) {
            const nextSlide = slides[currentSlideIndex + 1];
            currentTocSlide = nextSlide;
            cursorY = STYLE.START_Y;
          }
        }
      });
    }

    // add chapter gap after each chapter
    cursorY += STYLE.CHAPTER_GAP;
  });
}

function clearGenerated(slides, tocEntry, lastTocEntry) {
  const tocSlidesToClear = slides.slice(
    tocEntry.index,
    lastTocEntry.index + 1
  );

  tocSlidesToClear.forEach(slide => {
    slide.getPageElements().forEach(el => {
      if (el.getDescription && el.getDescription() === STYLE.TAG) {
        el.remove();
      }
    });
  });
}

function drawSubRow(pageWidth, left, titleWidth, tocSlide, entry, y) {
  const rowFill = null;

  const titleBox = tocSlide.insertTextBox(entry.title, left, y, titleWidth, STYLE.ROW_HEIGHT);
  linkTextToSlide(titleBox.getText(), entry.slide);
  styleRowBox(titleBox, rowFill, SlidesApp.ParagraphAlignment.START);

  const pageBox = tocSlide.insertTextBox(String(entry.pageNumber), left + titleWidth, y, STYLE.PAGE_COL_WIDTH, STYLE.ROW_HEIGHT);
  linkTextToSlide(pageBox.getText(), entry.slide);
  styleRowBox(pageBox, rowFill, SlidesApp.ParagraphAlignment.END);

  return y + STYLE.ROW_HEIGHT;
}


function drawChapterHeader(tocSlide, templateShape, name, pageNumber, targetSlide, y) {

  // Copy header shape from external document
  const titleShape = tocSlide.insertShape(templateShape);

  // Set shape styles
  titleShape.setTop(y);
  titleShape.setDescription(STYLE.TAG);
  titleShape.getFill().setSolidFill(STYLE.HEADER_BG);
  titleShape.getBorder().getLineFill().setSolidFill(STYLE.HEADER_BORDER);
  titleShape.getBorder().setWeight(0.75);
  titleShape.setContentAlignment(SlidesApp.ContentAlignment.MIDDLE);
  titleShape.alignOnPage(SlidesApp.AlignmentPosition.HORIZONTAL_CENTER);

  // Set text and link
  const titleText = titleShape.getText();
  titleText.setText(name || 'Untitled Chapter');
  if (titleText.asString().trim()) {
    linkTextToSlide(titleText, targetSlide);
    titleText.getTextStyle().setFontFamily(STYLE.FONT_FAMILY).setFontSize(STYLE.HEADER_FONT_SIZE).setUnderline(false).setForegroundColor("#000000");
    titleText.getParagraphStyle().setParagraphAlignment(SlidesApp.ParagraphAlignment.START);
  }

  const pageShape = tocSlide.insertShape(
    SlidesApp.ShapeType.RECTANGLE,
    STYLE.TABLE_LEFT + STYLE.PAGE_OFFSET, y, STYLE.PAGE_COL_WIDTH, STYLE.HEADER_ROW_HEIGHT
  );
  pageShape.setDescription(STYLE.TAG);
  pageShape.getFill().setTransparent();
  pageShape.getBorder().getLineFill().setSolidFill(STYLE.HEADER_BORDER);
  pageShape.getBorder().setTransparent();
  pageShape.setContentAlignment(SlidesApp.ContentAlignment.MIDDLE);
  const pageText = pageShape.getText();
  pageText.setText(String(pageNumber));
  if (pageText.asString().trim()) {
    linkTextToSlide(pageText, targetSlide);
    pageText.getTextStyle().setFontFamily(STYLE.FONT_FAMILY).setFontSize(STYLE.HEADER_FONT_SIZE).setUnderline(false).setForegroundColor("#000000");
    pageText.getParagraphStyle().setParagraphAlignment(SlidesApp.ParagraphAlignment.END);
  }

  return y + STYLE.HEADER_ROW_HEIGHT;
}

function styleRowBox(box, fillColor, alignment) {
  box.setDescription(STYLE.TAG);
  box.getBorder().setTransparent();
  if (fillColor) {
    box.getFill().setSolidFill(fillColor);
  } else {
    box.getFill().setTransparent();
  }
  box.setContentAlignment(SlidesApp.ContentAlignment.MIDDLE);

  const textRange = box.getText();
  if (textRange.asString().trim()) {
    textRange.getTextStyle().setFontFamily(STYLE.FONT_FAMILY).setFontSize(STYLE.ROW_FONT_SIZE).setUnderline(false).setForegroundColor("#000000");
    textRange.getParagraphStyle().setParagraphAlignment(alignment);
  }
}

function linkTextToSlide(textRange, targetSlide) {
  if (textRange.asString().trim()) {
    textRange.getTextStyle().setLinkSlide(targetSlide);
  }
}