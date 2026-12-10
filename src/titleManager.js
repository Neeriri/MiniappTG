const fs = require('node:fs');
const path = require('node:path');
const JSZip = require('jszip');
const {
  Document,
  Packer,
  Paragraph,
  TextRun,
  Table,
  TableRow,
  TableCell,
  WidthType,
  AlignmentType,
  BorderStyle,
} = require('docx');

const templatesDir = path.join(__dirname, '..', 'data', 'templates');
if (!fs.existsSync(templatesDir)) {
  fs.mkdirSync(templatesDir, { recursive: true });
}

const STANDARD_TEMPLATE_PATH = path.join(templatesDir, 'standard_gost_title.docx');

function decodeXmlEntities(str) {
  return String(str || '')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, code) => String.fromCharCode(Number(code)));
}

function extractPlainLinesFromXmlFragment(xmlFragment) {
  const lines = [];
  const pRegex = /<w:p(?:[\s>][\s\S]*?<\/w:p>|\s*\/>)/g;
  let m;
  while ((m = pRegex.exec(xmlFragment)) !== null) {
    const pXml = m[0];
    const tRegex = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g;
    let tm;
    let text = '';
    while ((tm = tRegex.exec(pXml)) !== null) {
      text += decodeXmlEntities(tm[1]);
    }
    if (text.trim()) {
      lines.push(text.trim());
    }
  }
  return lines;
}

/**
 * Parses inner XML of <w:body> (excluding trailing <w:sectPr>) into an array of complete,
 * 100% tag-balanced top-level XML elements (<w:p>...</w:p>, <w:tbl>...</w:tbl>, etc.).
 * Never cuts inside <w:pPr>, <w:p>, or <w:tbl>!
 */
function tokenizeBodyTopLevelElements(bodyInnerXml) {
  const elements = [];
  const tagRegex = /<\/?([a-zA-Z0-9_:]+)(?:\s[^<>]*?)?(\/?)>/g;
  let depth = 0;
  let blockStart = -1;
  let m;

  while ((m = tagRegex.exec(bodyInnerXml)) !== null) {
    const fullTag = m[0];
    if (fullTag.startsWith('<?') || fullTag.startsWith('<!')) continue;

    const isClosing = fullTag.startsWith('</');
    const isSelfClosing = m[2] === '/';

    if (isSelfClosing) {
      if (depth === 0) {
        elements.push(fullTag);
      }
      continue;
    }

    if (!isClosing) {
      if (depth === 0) {
        blockStart = m.index;
      }
      depth += 1;
    } else {
      depth = Math.max(0, depth - 1);
      if (depth === 0 && blockStart !== -1) {
        elements.push(bodyInnerXml.slice(blockStart, m.index + fullTag.length));
        blockStart = -1;
      }
    }
  }

  return elements;
}

/**
 * Generates and stores the approved Standard Russian University/College GOST Title Page .docx template on disk
 * (and registers it in SQLite `title_templates` table via db.upsertTitleTemplate).
 */
async function ensureStandardTitleTemplate(db) {
  const noBorder = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
  const cellBorders = { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder };

  const centered = (text, opts = {}) =>
    new Paragraph({
      alignment: AlignmentType.CENTER,
      indent: { firstLine: 0 },
      spacing: {
        before: opts.before || 0,
        after: opts.after ?? 50,
        line: 260,
      },
      children: [
        new TextRun({
          text,
          bold: Boolean(opts.bold),
          font: 'Times New Roman',
          size: opts.size || 28, // 14pt
        }),
      ],
    });

  const makeSigCell = (text, widthPct, topPad = 30) =>
    new TableCell({
      width: { size: widthPct, type: WidthType.PERCENTAGE },
      borders: cellBorders,
      children: [
        new Paragraph({
          alignment: AlignmentType.LEFT,
          indent: { firstLine: 0 },
          spacing: { before: topPad, after: 30, line: 260 },
          children: [
            new TextRun({
              text,
              font: 'Times New Roman',
              size: 28,
            }),
          ],
        }),
      ],
    });

  const doc = new Document({
    creator: 'Помощник студентам',
    title: 'Стандартный шаблон титульного листа ГОСТ',
    sections: [
      {
        children: [
          centered('МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ', { size: 24, after: 30 }),
          centered('РОССИЙСКОЙ ФЕДЕРАЦИИ', { size: 24, after: 40 }),
          centered(
            'федеральное государственное бюджетное образовательное учреждение высшего образования',
            { size: 24, after: 50 }
          ),
          centered('{{UNIVERSITY}}', { bold: true, after: 50 }),
          centered('{{FACULTY}}', { after: 60 }),

          centered('Дисциплина:', { before: 740, after: 30 }),
          centered('«{{SUBJECT}}»', { bold: true, after: 140 }),
          centered('{{WORK_TYPE}}', { bold: true, size: 30, after: 60 }),
          centered('на тему:', { after: 40 }),
          centered('{{TOPIC}}', { bold: true, after: 160 }),

          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            borders: {
              top: noBorder,
              bottom: noBorder,
              left: noBorder,
              right: noBorder,
              insideHorizontal: noBorder,
              insideVertical: noBorder,
            },
            rows: [
              new TableRow({
                children: [
                  makeSigCell('', 42, 620),
                  makeSigCell('Выполнил:', 20, 620),
                  makeSigCell('Обучающийся группы {{GROUP}}', 38, 620),
                ],
              }),
              new TableRow({
                children: [makeSigCell('', 42), makeSigCell('', 20), makeSigCell('{{FIO}}', 38)],
              }),
              new TableRow({
                children: [
                  makeSigCell('', 42),
                  makeSigCell('Проверил:', 20),
                  makeSigCell('{{TEACHER}}', 38),
                ],
              }),
            ],
          }),

          centered('{{CITY}} {{YEAR}}г.', { before: 800, after: 0 }),
        ],
      },
    ],
  });

  const buf = await Packer.toBuffer(doc);
  fs.writeFileSync(STANDARD_TEMPLATE_PATH, buf);

  if (db && typeof db.upsertTitleTemplate === 'function') {
    db.upsertTitleTemplate({
      id: 'standard_gost',
      name: 'Стандартный титульный лист ВУЗа/колледжа (Минобрнауки РФ)',
      filePath: STANDARD_TEMPLATE_PATH,
    });
  }

  return STANDARD_TEMPLATE_PATH;
}

/**
 * Extracts FIO, Group, Subject, WorkType, Teacher from Page 1 lines of a student's uploaded title page
 */
function extractMetadataFromTitleLines(lines = []) {
  let detectedFio = '';
  let detectedGroup = '';
  let detectedTeacher = '';
  let detectedSubject = '';
  let detectedWorkType = '';
  let detectedTopic = '';

  const fioRegex =
    /(?:^|[\s:«"(])([А-ЯЁ][а-яё]{1,25}\s+[А-ЯЁ]\.\s*(?:[А-ЯЁ]\.?)?|[А-ЯЁ]\.\s*(?:[А-ЯЁ]\.\s*)?[А-ЯЁ][а-яё]{1,25})(?=$|[\s,»").])/;

  let seenVypolnil = false;
  let seenProveril = false;

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];

    if (/выполнил/i.test(line)) {
      seenVypolnil = true;
      seenProveril = false;
    }
    if (/проверил|руководитель/i.test(line)) {
      seenProveril = true;
      seenVypolnil = false;
    }

    // Group detection: "Обучающийся группы 4333" or "студент гр. ИВТ-21" (must follow whitespace/start so "программирование" isn't matched!)
    if (!detectedGroup) {
      const gm = line.match(/(?:^|\s)(?:групп[аыуе]|гр\.)\s*№?\s*([А-Яа-яЁёA-Za-z0-9\-_]{2,18})/i);
      if (gm && gm[1]) {
        detectedGroup = gm[1].trim();
      }
    }

    // FIO detection (between Выполнил and Проверил)
    if (seenVypolnil && !seenProveril && !detectedFio) {
      // Strip "Выполнил:" / "Обучающийся группы ..." prefix first
      const candidate = line
        .replace(/.*?(?:выполнил\s*:?)/i, '')
        .replace(/.*?(?:групп[аы]\s+[А-Яа-яA-Za-z0-9\-_]+)/i, '')
        .trim();
      const fm = candidate.match(fioRegex) || line.match(fioRegex);
      if (fm && fm[1] && !/туполев|ломоносов|бауман/i.test(fm[1])) {
        detectedFio = fm[1].trim();
      }
    }

    // Teacher FIO detection (after Проверил:)
    if (seenProveril && !detectedTeacher) {
      const candidate = line.replace(/.*?(?:проверил|руководитель)\s*:?/i, '').trim();
      const tm = candidate.match(fioRegex);
      if (tm && tm[1]) {
        detectedTeacher = tm[1].trim();
      } else if (candidate.length >= 4 && candidate.length <= 40) {
        detectedTeacher = candidate;
      }
    }

    // Discipline right after "Дисциплина:"
    if (!detectedSubject && /^дисциплина\s*:?$/i.test(line) && lines[i + 1]) {
      detectedSubject = lines[i + 1].replace(/^[«"]|[»"]$/g, '').trim();
    } else if (!detectedSubject && /^по\s+дисциплине\s+[«"]?(.+?)[»"]?$/i.test(line)) {
      detectedSubject = line.replace(/^по\s+дисциплине\s+/i, '').replace(/^[«"]|[»"]$/g, '').trim();
    }

    // WorkType
    if (
      !detectedWorkType &&
      /(?:лабораторная|лаболаторная|практическая|курсовая|расчетно-графическая|расчётно-графическая)\s+работа/i.test(
        line
      )
    ) {
      detectedWorkType = line.trim();
    }

    // Topic: supports BOTH two-line ("на тему:\nТема") AND single-line ("на тему: Случайные числа...")!
    if (!detectedTopic) {
      const singleLineTopic = line.match(/^(?:на\s+тему|тема(?:\s+работы)?)\s*:\s*(.+)$/i);
      if (singleLineTopic && singleLineTopic[1].trim()) {
        detectedTopic = singleLineTopic[1].replace(/^[«"]|[»"]$/g, '').trim();
      } else if (/^на\s+тему\s*:?$/i.test(line) && lines[i + 1]) {
        detectedTopic = lines[i + 1].replace(/^[«"]|[»"]$/g, '').trim();
      }
    }
  }

  return {
    detectedFio,
    detectedGroup,
    detectedTeacher,
    detectedSubject,
    detectedWorkType,
    detectedTopic,
  };
}

/**
 * Checks if Page 1 lines look like a University / College Title Page
 */
function looksLikeTitlePage(lines = []) {
  const joined = lines.join('\n').toLowerCase();
  let score = 0;
  if (/министерство|университет|институт|колледж|академия|кафедра|техникум|фгбоу/.test(joined)) {
    score += 2;
  }
  if (/выполнил|обучающийся|студент/.test(joined)) score += 2;
  if (/проверил|преподаватель|руководитель/.test(joined)) score += 1;
  if (/лабораторная|лаболаторная|практическая|курсовая|отчет|отчёт|реферат|дисциплина/.test(joined)) {
    score += 1;
  }
  if (/\b202\d\s*г?\.?\b/.test(joined)) score += 1;
  return score >= 3;
}

/**
 * Inspects ANY uploaded .docx file (e.g. a student's complete old lab work with a title page + 5 pages of report!):
 *  1) Splits Page 1 (Title Page XML) from Pages 2..N (Sample Body Data for AI!)
 *  2) Saves a clean 1-page .docx Title Template (`extractedTitlePath`) if Page 1 is a title page
 *  3) Extracts existing FIO, Group, Subject, Teacher from Page 1 (so if user omitted FIO, we keep the FIO from their title page!)
 *  4) Returns `bodySampleText` (Pages 2..N) so Kimi AI uses it as sample work / reference context!
 */
async function inspectAndSplitSampleWorkDocx(docxPath, saveTitleDestPath = null) {
  if (!docxPath || !fs.existsSync(docxPath)) {
    return { hasTitlePage: false, titleLines: [], bodySampleText: '', metadata: {} };
  }

  const buf = fs.readFileSync(docxPath);
  const zip = await JSZip.loadAsync(buf);
  const docFile = zip.file('word/document.xml');
  if (!docFile) {
    return { hasTitlePage: false, titleLines: [], bodySampleText: '', metadata: {} };
  }

  const xml = await docFile.async('string');
  const bodyMatch = xml.match(/<w:body>([\s\S]*?)<\/w:body>/);
  if (!bodyMatch) {
    return { hasTitlePage: false, titleLines: [], bodySampleText: '', metadata: {} };
  }

  let bodyInner = bodyMatch[1];
  let sectPrXml = '';
  const sectMatch = bodyInner.match(/<w:sectPr[\s>][\s\S]*?<\/w:sectPr>\s*$/);
  if (sectMatch) {
    sectPrXml = sectMatch[0];
    bodyInner = bodyInner.slice(0, sectMatch.index);
  }

  // Tokenize <w:body> into complete, balanced top-level blocks (<w:p>, <w:tbl>, etc.)
  const topBlocks = tokenizeBodyTopLevelElements(bodyInner);
  let splitBlockIdx = -1;

  // Priority 1: Explicit page break <w:br w:type="page"/>
  for (let i = 0; i < topBlocks.length; i++) {
    if (/<w:br\s+w:type="page"\s*\/>/.test(topBlocks[i])) {
      // Check if the page break is at the end of Page 1 vs beginning of Page 2
      const txt = extractPlainLinesFromXmlFragment(topBlocks[i]).join(' ').trim();
      if (/^(?:цель\s+работы|введение|содержание|оглавление|задани[ея]|1\.)/i.test(txt)) {
        splitBlockIdx = i;
      } else {
        splitBlockIdx = i + 1;
      }
      break;
    }
  }

  // Priority 2: Word's cached <w:lastRenderedPageBreak/>
  if (splitBlockIdx === -1) {
    for (let i = 2; i < topBlocks.length; i++) {
      if (topBlocks[i].includes('<w:lastRenderedPageBreak/>')) {
        splitBlockIdx = i;
        break;
      }
    }
  }

  // Priority 3: Semantic start of Page 2 ("Цель работы", "Введение", "Содержание", "Задание", "1. ...")
  if (splitBlockIdx === -1) {
    let seenCityYearOrProveril = false;
    for (let i = 0; i < topBlocks.length; i++) {
      const pText = extractPlainLinesFromXmlFragment(topBlocks[i]).join(' ').trim();
      if (!pText) continue;

      if (/проверил|\b202\d\s*г?\.?$/i.test(pText)) {
        seenCityYearOrProveril = true;
        continue;
      }

      if (
        seenCityYearOrProveril &&
        /^(?:цель\s+работы|введение|содержание|оглавление|задани[ея]|теоретическ|ход\s+работы|1\.\s+[А-ЯЁ])/i.test(
          pText
        )
      ) {
        splitBlockIdx = i;
        break;
      }
    }
  }

  const page1Blocks = splitBlockIdx !== -1 ? topBlocks.slice(0, splitBlockIdx) : topBlocks;
  const page2PlusBlocks = splitBlockIdx !== -1 ? topBlocks.slice(splitBlockIdx) : [];

  const page1Xml = page1Blocks.join('');
  const page2PlusXml = page2PlusBlocks.join('');

  const titleLines = extractPlainLinesFromXmlFragment(page1Xml);
  const bodyLines = extractPlainLinesFromXmlFragment(page2PlusXml);
  const isTitle = looksLikeTitlePage(titleLines);

  if (!isTitle) {
    // Whole .docx is just regular lecture/methodichka text without a title page
    const allText = [...titleLines, ...bodyLines].join('\n');
    return {
      hasTitlePage: false,
      titleLines: [],
      bodySampleText: allText,
      metadata: {},
      extractedTitlePath: null,
    };
  }

  const metadata = extractMetadataFromTitleLines(titleLines);

  let extractedTitlePath = null;
  if (saveTitleDestPath) {
    const cleanPage1DocXml = xml.replace(
      /<w:body>[\s\S]*?<\/w:body>/,
      `<w:body>${page1Xml}${sectPrXml}</w:body>`
    );
    zip.file('word/document.xml', cleanPage1DocXml);
    const titleOnlyBuf = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
    fs.writeFileSync(saveTitleDestPath, titleOnlyBuf);
    extractedTitlePath = saveTitleDestPath;
  }

  return {
    hasTitlePage: true,
    titleLines,
    bodySampleText: bodyLines.join('\n'),
    metadata,
    extractedTitlePath,
  };
}

/**
 * Builds replacement pairs for Standard DB Title Template (`standard_gost`)
 */
function buildStandardTemplateReplacements(fields = {}) {
  return [
    {
      find: '{{UNIVERSITY}}',
      replace: fields.university || 'Высшее учебное заведение',
    },
    {
      find: '{{FACULTY}}',
      replace: fields.faculty || fields.department || '',
    },
    {
      find: '{{SUBJECT}}',
      replace: (fields.subject || 'Учебная дисциплина').replace(/^[«"]|[»"]$/g, ''),
    },
    {
      find: '{{WORK_TYPE}}',
      replace: fields.workType || 'Лабораторная работа № 1',
    },
    {
      find: '{{TOPIC}}',
      replace: fields.topic || 'Отчёт по работе',
    },
    {
      find: '{{GROUP}}',
      replace: fields.studentGroup || '',
    },
    {
      find: '{{FIO}}',
      replace: fields.studentName || '',
    },
    {
      find: '{{TEACHER}}',
      replace: fields.teacherName || '',
    },
    {
      find: '{{CITY}}',
      replace: fields.city || 'Москва',
    },
    {
      find: '{{YEAR}}',
      replace: String(fields.year || new Date().getFullYear()),
    },
  ];
}

module.exports = {
  STANDARD_TEMPLATE_PATH,
  tokenizeBodyTopLevelElements,
  ensureStandardTitleTemplate,
  extractMetadataFromTitleLines,
  looksLikeTitlePage,
  inspectAndSplitSampleWorkDocx,
  buildStandardTemplateReplacements,
};
