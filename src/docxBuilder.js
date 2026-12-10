const fs = require('node:fs');
const path = require('node:path');
const JSZip = require('jszip');
const {
  Document,
  Packer,
  Paragraph,
  TextRun,
  ImageRun,
  Table,
  TableRow,
  TableCell,
  WidthType,
  AlignmentType,
  VerticalAlign,
  PageBreak,
  Footer,
  PageNumber,
  HeadingLevel,
  BorderStyle,
  ShadingType,
  convertMillimetersToTwip,
} = require('docx');
const { imageSize } = require('image-size');
const { tokenizeBodyTopLevelElements } = require('./titleManager');

function normalizeFormatOptions(raw = {}) {
  const fontFamily = ['Times New Roman', 'Arial', 'Calibri', 'Georgia'].includes(raw.fontFamily)
    ? raw.fontFamily
    : 'Times New Roman';
  const fontSizePt = [11, 12, 14, 16].includes(Number(raw.fontSizePt)) ? Number(raw.fontSizePt) : 14;
  const lineSpacingVal = [1, 1.15, 1.5, 2].includes(Number(raw.lineSpacing))
    ? Number(raw.lineSpacing)
    : 1.5;
  const firstLineIndentCm =
    raw.firstLineIndentCm !== undefined ? Number(raw.firstLineIndentCm) : 1.25;
  const marginsPreset = ['gost', 'normal', 'narrow'].includes(raw.marginsPreset)
    ? raw.marginsPreset
    : 'gost';
  const textAlign = raw.textAlign === 'left' ? 'left' : 'justify';
  const pageNumbers = raw.pageNumbers !== false && raw.pageNumbers !== 'false';
  const includeTitlePage = raw.includeTitlePage === true || raw.includeTitlePage === 'true';

  let marginsMm = { top: 20, bottom: 20, left: 30, right: 15 };
  if (marginsPreset === 'normal') {
    marginsMm = { top: 20, bottom: 20, left: 25, right: 15 };
  } else if (marginsPreset === 'narrow') {
    marginsMm = { top: 12, bottom: 12, left: 15, right: 12 };
  }

  return {
    fontFamily,
    fontSizePt,
    sizeHalfPt: fontSizePt * 2,
    lineSpacingTwips: Math.round(lineSpacingVal * 240),
    firstLineTwips: firstLineIndentCm > 0 ? convertMillimetersToTwip(firstLineIndentCm * 10) : 0,
    marginsTwips: {
      top: convertMillimetersToTwip(marginsMm.top),
      bottom: convertMillimetersToTwip(marginsMm.bottom),
      left: convertMillimetersToTwip(marginsMm.left),
      right: convertMillimetersToTwip(marginsMm.right),
    },
    alignment: textAlign === 'left' ? AlignmentType.LEFT : AlignmentType.JUSTIFIED,
    pageNumbers,
    includeTitlePage,
  };
}

function parseInlineRuns(text, fmt, overrides = {}) {
  const clean = String(text || '').replace(/\r/g, '');
  const parts = clean.split(/(\*\*[^*]+\*\*|`[^`]+`)/g);
  const runs = [];

  for (const part of parts) {
    if (!part) continue;
    if (part.startsWith('**') && part.endsWith('**') && part.length > 4) {
      runs.push(
        new TextRun({
          text: part.slice(2, -2),
          bold: true,
          font: overrides.font || fmt.fontFamily,
          size: overrides.size || fmt.sizeHalfPt,
          color: overrides.color || '000000',
        })
      );
    } else if (part.startsWith('`') && part.endsWith('`') && part.length > 2) {
      runs.push(
        new TextRun({
          text: part.slice(1, -1),
          font: 'Consolas',
          size: Math.max(20, (overrides.size || fmt.sizeHalfPt) - 2),
          color: '111827',
        })
      );
    } else {
      runs.push(
        new TextRun({
          text: part,
          bold: Boolean(overrides.bold),
          italics: Boolean(overrides.italics),
          font: overrides.font || fmt.fontFamily,
          size: overrides.size || fmt.sizeHalfPt,
          color: overrides.color || '000000',
        })
      );
    }
  }

  if (runs.length === 0) {
    runs.push(
      new TextRun({
        text: '',
        font: overrides.font || fmt.fontFamily,
        size: overrides.size || fmt.sizeHalfPt,
      })
    );
  }
  return runs;
}

function renderCodeBlockParagraphs(codeText, fmt) {
  const lines = String(codeText || '').replace(/\r/g, '').split('\n');
  const codeFontSize = Math.max(20, fmt.sizeHalfPt - 6); // 11pt Consolas when main text is 14pt
  return lines.map(
    (codeLine) =>
      new Paragraph({
        alignment: AlignmentType.LEFT,
        indent: { left: 0, right: 0, firstLine: 0 },
        spacing: { before: 0, after: 0, line: 240 },
        children: [
          new TextRun({
            text: codeLine.replace(/\t/g, '    ') || ' ',
            font: 'Consolas',
            size: codeFontSize,
            color: '000000',
          }),
        ],
      })
  );
}

function renderRichBodyParagraphs(text, fmt, inlinePrefixLabel = '') {
  const lines = String(text || '').replace(/\r/g, '').split('\n');
  const paragraphs = [];
  let inCodeBlock = false;
  let codeBuffer = [];
  let prefixUsed = false;

  const flushCodeBlock = () => {
    if (codeBuffer.length === 0) return;
    paragraphs.push(...renderCodeBlockParagraphs(codeBuffer.join('\n'), fmt));
    codeBuffer = [];
  };

  for (const rawLine of lines) {
    const trimmed = rawLine.trim();

    if (trimmed.startsWith('```')) {
      if (inCodeBlock) {
        flushCodeBlock();
        inCodeBlock = false;
      } else {
        inCodeBlock = true;
      }
      continue;
    }

    if (inCodeBlock) {
      codeBuffer.push(rawLine);
      continue;
    }

    if (!trimmed) continue;

    const leadRuns = [];
    if (inlinePrefixLabel && !prefixUsed) {
      leadRuns.push(
        new TextRun({
          text: `${inlinePrefixLabel.trim()} `,
          bold: true,
          font: fmt.fontFamily,
          size: fmt.sizeHalfPt,
        })
      );
      prefixUsed = true;
    }

    if (/^#{1,4}\s+/.test(trimmed)) {
      const headingText = trimmed.replace(/^#{1,4}\s+/, '');
      paragraphs.push(
        new Paragraph({
          alignment: fmt.alignment,
          indent: { left: 0, right: 0, firstLine: fmt.firstLineTwips },
          spacing: { before: 0, after: 0, line: fmt.lineSpacingTwips },
          children: [...leadRuns, ...parseInlineRuns(headingText, fmt, { bold: true })],
        })
      );
      continue;
    }

    if (/^[-•*]\s+/.test(trimmed)) {
      const itemText = trimmed.replace(/^[-•*]\s+/, '');
      paragraphs.push(
        new Paragraph({
          alignment: fmt.alignment,
          indent: {
            left: 0,
            right: 0,
            firstLine: fmt.firstLineTwips,
          },
          spacing: { before: 0, after: 0, line: fmt.lineSpacingTwips },
          children: [
            ...leadRuns,
            new TextRun({
              text: '– ',
              font: fmt.fontFamily,
              size: fmt.sizeHalfPt,
            }),
            ...parseInlineRuns(itemText, fmt),
          ],
        })
      );
      continue;
    }

    const numMatch = trimmed.match(/^((?:№\s*)?\d+[.)]?)\s+(.*)$/);
    if (numMatch && (/^№/.test(numMatch[1]) || /[.)]$/.test(numMatch[1]))) {
      paragraphs.push(
        new Paragraph({
          alignment: fmt.alignment,
          indent: {
            left: 0,
            right: 0,
            firstLine: fmt.firstLineTwips,
          },
          spacing: { before: 0, after: 0, line: fmt.lineSpacingTwips },
          children: [
            ...leadRuns,
            new TextRun({
              text: `${numMatch[1]} `,
              bold: true,
              font: fmt.fontFamily,
              size: fmt.sizeHalfPt,
            }),
            ...parseInlineRuns(numMatch[2], fmt),
          ],
        })
      );
      continue;
    }

    paragraphs.push(
      new Paragraph({
        alignment: fmt.alignment,
        indent: { left: 0, right: 0, firstLine: fmt.firstLineTwips },
        spacing: { before: 0, after: 0, line: fmt.lineSpacingTwips },
        children: [...leadRuns, ...parseInlineRuns(trimmed, fmt)],
      })
    );
  }

  if (inCodeBlock) flushCodeBlock();
  return paragraphs;
}

/**
 * Estimates how many visual lines a table row occupies on an A4 page
 */
function estimateTableRowLines(rowCells = [], colCount = 1) {
  const charsPerLine = Math.max(10, Math.floor(68 / Math.max(1, colCount)));
  let maxLines = 1;
  for (const cell of rowCells) {
    const txt = String(cell ?? '').trim();
    const lines = Math.max(1, Math.ceil(txt.length / charsPerLine));
    if (lines > maxLines) maxLines = lines;
  }
  return maxLines + 0.6; // include top/bottom cell padding
}

/**
 * Builds a single Word Table object (strictly black & white, 0.5pt solid black borders, NO background colors)
 */
function buildSingleBwTable(headers, rowsSlice, colCount, fmt, keepAllTogether = false) {
  const solidBorder = {
    style: BorderStyle.SINGLE,
    size: 4, // 0.5 pt
    color: '000000',
  };
  const cellBorders = {
    top: solidBorder,
    bottom: solidBorder,
    left: solidBorder,
    right: solidBorder,
  };
  const cellFontSize = Math.max(22, fmt.sizeHalfPt - 4); // 12pt inside table when main font is 14pt
  const colWidthPct = Math.floor(100 / colCount);
  const tableRows = [];

  if (headers.length > 0) {
    const headerCells = [];
    for (let c = 0; c < colCount; c++) {
      headerCells.push(
        new TableCell({
          width: { size: colWidthPct, type: WidthType.PERCENTAGE },
          borders: cellBorders,
          verticalAlign: VerticalAlign.CENTER,
          margins: { top: 80, bottom: 80, left: 100, right: 100 },
          children: [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              indent: { left: 0, right: 0, firstLine: 0 },
              keepNext: true,
              spacing: { before: 0, after: 0, line: 240 },
              children: [
                new TextRun({
                  text: String(headers[c] ?? ''),
                  bold: true,
                  font: fmt.fontFamily,
                  size: cellFontSize,
                  color: '000000',
                }),
              ],
            }),
          ],
        })
      );
    }
    tableRows.push(
      new TableRow({
        tableHeader: true,
        cantSplit: true,
        children: headerCells,
      })
    );
  }

  rowsSlice.forEach((rowArr, rIdx) => {
    if (!Array.isArray(rowArr)) return;
    const isLast = rIdx === rowsSlice.length - 1;
    const dataCells = [];
    for (let c = 0; c < colCount; c++) {
      const val = String(rowArr[c] ?? '');
      dataCells.push(
        new TableCell({
          width: { size: colWidthPct, type: WidthType.PERCENTAGE },
          borders: cellBorders,
          verticalAlign: VerticalAlign.CENTER,
          margins: { top: 70, bottom: 70, left: 100, right: 100 },
          children: [
            new Paragraph({
              alignment: AlignmentType.LEFT,
              indent: { left: 0, right: 0, firstLine: 0 },
              keepNext: keepAllTogether && !isLast,
              spacing: { before: 0, after: 0, line: 240 },
              children: parseInlineRuns(val, fmt, { size: cellFontSize, color: '000000' }),
            }),
          ],
        })
      );
    }
    tableRows.push(new TableRow({ cantSplit: true, children: dataCells }));
  });

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      top: solidBorder,
      bottom: solidBorder,
      left: solidBorder,
      right: solidBorder,
      insideHorizontal: solidBorder,
      insideVertical: solidBorder,
    },
    rows: tableRows,
  });
}

/**
 * Renders a strict GOST 7.32-2017 Black & White Table:
 *  - NO colors or shading anywhere (pure black text & 0.5pt black borders)
 *  - Caption ABOVE table: "Таблица N — Название"
 *  - Smart pagination: if the table overflows onto the next page, splits cleanly at the page boundary
 *    and adds "Продолжение таблицы N" + repeated column headers on the new page!
 */
function renderGostTableElements(tableBlock, tableNumber, fmt, pageTracker = null) {
  const rawCaption = String(tableBlock.caption || 'Данные работы')
    .replace(/^таблица\s*\d+\s*[-–—:.]?\s*/i, '')
    .trim();

  const headers = Array.isArray(tableBlock.headers) ? tableBlock.headers : [];
  const rows = Array.isArray(tableBlock.rows) ? tableBlock.rows.filter(Array.isArray) : [];
  const colCount = Math.max(
    headers.length,
    rows.reduce((m, r) => Math.max(m, r.length), 0),
    1
  );

  const elements = [];
  const linesPerPage = fmt.lineSpacingTwips >= 350 ? 33 : 40;
  const headerLines = headers.length > 0 ? estimateTableRowLines(headers, colCount) : 0;
  const rowHeights = rows.map((r) => estimateTableRowLines(r, colCount));
  const totalTableLines = 2.2 + headerLines + rowHeights.reduce((a, b) => a + b, 0);

  const usedOnPage = pageTracker ? pageTracker.usedLines : 0;
  const remainingOnPage = Math.max(0, linesPerPage - usedOnPage);

  // Case 1: Fits completely on remaining space of current page
  // OR Case 2: Small/medium table (<= 11 rows) that doesn't fit at bottom -> move whole table to next page cleanly!
  if (totalTableLines <= remainingOnPage || (rows.length <= 10 && totalTableLines <= linesPerPage - 2)) {
    elements.push(
      new Paragraph({
        alignment: AlignmentType.LEFT,
        indent: { left: 0, right: 0, firstLine: fmt.firstLineTwips },
        keepNext: true,
        spacing: { before: 0, after: 0, line: fmt.lineSpacingTwips },
        children: [
          new TextRun({
            text: `Таблица ${tableNumber} — ${rawCaption || 'Сводные данные'}`,
            font: fmt.fontFamily,
            size: fmt.sizeHalfPt,
            color: '000000',
          }),
        ],
      })
    );
    elements.push(buildSingleBwTable(headers, rows, colCount, fmt, true));

    if (pageTracker) {
      if (totalTableLines <= remainingOnPage) {
        pageTracker.usedLines += totalTableLines;
      } else {
        pageTracker.usedLines = totalTableLines;
      }
    }
    return elements;
  }

  // Case 3: Large table that spans across 2+ pages -> split cleanly at page boundary with "Продолжение таблицы N"!
  let cursor = 0;
  let avail = remainingOnPage >= 6 + headerLines ? remainingOnPage : linesPerPage;
  if (remainingOnPage < 6 + headerLines && pageTracker) {
    elements.push(new Paragraph({ children: [new PageBreak()] }));
    pageTracker.usedLines = 0;
    avail = linesPerPage;
  }

  let partIndex = 0;
  while (cursor < rows.length) {
    let chunkLines = (partIndex === 0 ? 2.2 : 1.8) + headerLines;
    const chunkRows = [];

    while (cursor < rows.length) {
      const rH = rowHeights[cursor];
      if (chunkRows.length > 0 && chunkLines + rH > avail) {
        break;
      }
      chunkRows.push(rows[cursor]);
      chunkLines += rH;
      cursor += 1;
    }

    if (partIndex > 0) {
      elements.push(new Paragraph({ children: [new PageBreak()] }));
    }

    const captionText =
      partIndex === 0
        ? `Таблица ${tableNumber} — ${rawCaption || 'Сводные данные'}`
        : `Продолжение таблицы ${tableNumber}`;

    elements.push(
      new Paragraph({
        alignment: AlignmentType.LEFT,
        indent: { left: 0, right: 0, firstLine: partIndex === 0 ? fmt.firstLineTwips : 0 },
        keepNext: true,
        spacing: { before: 0, after: 0, line: fmt.lineSpacingTwips },
        children: [
          new TextRun({
            text: captionText,
            font: fmt.fontFamily,
            size: fmt.sizeHalfPt,
            color: '000000',
          }),
        ],
      })
    );

    elements.push(buildSingleBwTable(headers, chunkRows, colCount, fmt, false));

    if (pageTracker) {
      pageTracker.usedLines = chunkLines;
    }
    avail = linesPerPage;
    partIndex += 1;
  }

  return elements;
}

function buildTitlePageParagraphs(titleData = {}, fmt) {
  const showMinistry = titleData.showMinistry !== false && titleData.showMinistry !== 'false';
  const ministry =
    titleData.ministry || 'МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ\nРОССИЙСКОЙ ФЕДЕРАЦИИ';
  const orgPrefix =
    titleData.orgPrefix ||
    'федеральное государственное бюджетное образовательное учреждение высшего образования';
  const university = titleData.university || '';
  const faculty = titleData.faculty || '';
  const department = titleData.department || '';
  const workType = titleData.workType || 'Лабораторная работа № 1';
  const subject = titleData.subject || '';
  const topic = titleData.topic || '';
  const studentRoleLabel = titleData.studentRoleLabel || 'Обучающийся группы';
  const studentName = titleData.studentName || '';
  const studentGroup = titleData.studentGroup || '';
  const teacherName = titleData.teacherName || '';
  const city = titleData.city || 'Москва';
  const year = titleData.year || new Date().getFullYear();

  const items = [];

  const centeredLine = (text, opts = {}) =>
    new Paragraph({
      alignment: AlignmentType.CENTER,
      indent: { firstLine: 0 },
      spacing: {
        before: opts.before || 0,
        after: opts.after || 60,
        line: opts.line || 260,
      },
      children: [
        new TextRun({
          text: String(text),
          bold: Boolean(opts.bold),
          font: fmt.fontFamily,
          size: opts.size || fmt.sizeHalfPt,
        }),
      ],
    });

  if (showMinistry && ministry.trim()) {
    for (const line of ministry.split('\n')) {
      if (line.trim()) items.push(centeredLine(line.trim(), { size: 24, after: 40 }));
    }
  }
  if (university.trim()) {
    if (orgPrefix && !university.toLowerCase().includes('учреждение')) {
      items.push(centeredLine(orgPrefix, { size: 24, after: 40 }));
    }
    for (const line of university.split('\n')) {
      if (line.trim()) items.push(centeredLine(line.trim(), { bold: true, after: 60 }));
    }
  }
  if (faculty.trim()) items.push(centeredLine(faculty.trim(), { after: 50 }));
  if (department.trim()) items.push(centeredLine(department.trim(), { after: 60 }));

  let midPlaced = false;
  if (subject.trim()) {
    items.push(centeredLine('Дисциплина:', { before: 760, after: 30 }));
    items.push(
      centeredLine(`«${subject.trim().replace(/^[«"]|[»"]$/g, '')}»`, { bold: true, after: 140 })
    );
    midPlaced = true;
  }

  items.push(
    centeredLine(workType.trim(), {
      bold: true,
      size: fmt.sizeHalfPt + 2,
      before: midPlaced ? 40 : 800,
      after: 60,
    })
  );

  if (topic.trim()) {
    items.push(centeredLine('на тему:', { after: 40 }));
    items.push(centeredLine(topic.trim(), { bold: true, after: 160 }));
  }

  const noBorder = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
  const cellBorders = { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder };

  const makeCell = (text, widthPct, bold = false, topPad = 30) =>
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
              text: String(text || ''),
              bold,
              font: fmt.fontFamily,
              size: fmt.sizeHalfPt,
            }),
          ],
        }),
      ],
    });

  const groupLine = studentGroup
    ? `${studentRoleLabel} ${studentGroup}`
    : `${studentRoleLabel} ________`;

  const sigRows = [
    new TableRow({
      children: [
        makeCell('', 42, false, 640),
        makeCell('Выполнил:', 20, false, 640),
        makeCell(groupLine, 38, false, 640),
      ],
    }),
    new TableRow({
      children: [
        makeCell('', 42),
        makeCell('', 20),
        makeCell(studentName || '________________', 38),
      ],
    }),
    new TableRow({
      children: [
        makeCell('', 42),
        makeCell('Проверил:', 20),
        makeCell(teacherName || '________________', 38),
      ],
    }),
  ];

  items.push(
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
      rows: sigRows,
    })
  );

  items.push(centeredLine(`${city} ${year}г.`, { before: 820, after: 0 }));

  items.push(
    new Paragraph({
      children: [new PageBreak()],
    })
  );

  return items;
}

function encodeXmlText(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function decodeXmlText(str) {
  return String(str || '')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'");
}

function applyXmlParagraphReplacements(xml, replacements = []) {
  const validPairs = replacements.filter(
    (r) => r && r.find && String(r.find).trim().length >= 2 && r.replace !== undefined
  );
  if (validPairs.length === 0) return xml;

  // Match only real <w:p>...</w:p> paragraphs (NOT <w:pPr> or <w:pBdr>!)
  return xml.replace(/<w:p(?:\s[^<>]*?)?>[\s\S]*?<\/w:p>/g, (pXml) => {
    const tMatches = [...pXml.matchAll(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g)];
    if (tMatches.length === 0) return pXml;

    const fullText = tMatches.map((m) => decodeXmlText(m[1])).join('');
    let updated = fullText;
    let changed = false;

    for (const pair of validPairs) {
      const findStr = String(pair.find).trim();
      if (findStr && updated.includes(findStr)) {
        updated = updated.split(findStr).join(String(pair.replace));
        changed = true;
      }
    }

    if (!changed) return pXml;

    let idx = 0;
    return pXml.replace(/<w:t(\s[^>]*)?>([\s\S]*?)<\/w:t>/g, (_full, attrs = '') => {
      idx += 1;
      if (idx === 1) {
        return `<w:t xml:space="preserve">${encodeXmlText(updated)}</w:t>`;
      }
      return `<w:t${attrs}></w:t>`;
    });
  });
}

async function mergeCustomTitleDocxWithBody(customTitleDocxPath, bodyDocxBuffer, replacements = []) {
  const titleBuf = fs.readFileSync(customTitleDocxPath);
  const titleZip = await JSZip.loadAsync(titleBuf);
  const bodyZip = await JSZip.loadAsync(bodyDocxBuffer);

  const titleDocFile = titleZip.file('word/document.xml');
  const bodyDocFile = bodyZip.file('word/document.xml');
  if (!titleDocFile || !bodyDocFile) return bodyDocxBuffer;

  let titleXml = await titleDocFile.async('string');
  let bodyXml = await bodyDocFile.async('string');

  const titleBodyMatch = titleXml.match(/<w:body>([\s\S]*?)<\/w:body>/);
  const bodyBodyMatch = bodyXml.match(/<w:body>([\s\S]*?)<\/w:body>/);
  if (!titleBodyMatch || !bodyBodyMatch) return bodyDocxBuffer;

  let titleInner = titleBodyMatch[1];
  let bodyInner = bodyBodyMatch[1];

  let sectPrXml = '';
  const titleSectMatch = titleInner.match(/<w:sectPr[\s>][\s\S]*?<\/w:sectPr>\s*$/);
  if (titleSectMatch) {
    sectPrXml = titleSectMatch[0];
    titleInner = titleInner.slice(0, titleSectMatch.index);
  }
  const bodySectMatch = bodyInner.match(/<w:sectPr[\s>][\s\S]*?<\/w:sectPr>\s*$/);
  if (bodySectMatch) {
    if (!sectPrXml) sectPrXml = bodySectMatch[0];
    bodyInner = bodyInner.slice(0, bodySectMatch.index);
  }

  // Safely keep only Page 1 top-level balanced blocks (<w:p>, <w:tbl>) from titleInner
  const titleBlocks = tokenizeBodyTopLevelElements(titleInner);
  let cutIdx = titleBlocks.length;
  for (let i = 0; i < titleBlocks.length; i++) {
    if (/<w:br\s+w:type="page"\s*\/>/.test(titleBlocks[i])) {
      cutIdx = i + 1;
      break;
    }
    if (i >= 2 && titleBlocks[i].includes('<w:lastRenderedPageBreak/>')) {
      cutIdx = i;
      break;
    }
    if (i >= 3 && /Цель\s+работы/i.test(titleBlocks[i])) {
      cutIdx = i;
      break;
    }
  }
  titleInner = titleBlocks.slice(0, cutIdx).join('');

  titleInner = applyXmlParagraphReplacements(titleInner, replacements);

  // Strip Heading1/Heading2 pStyle references from bodyInner when merging into external student .docx
  // (external Russian Word files may not define English styleId="Heading1", and our runs already have explicit bold/font/size!)
  bodyInner = bodyInner.replace(/<w:pStyle\s+w:val="Heading\d+"\s*\/>/g, '');

  // Remap DrawingML wp:docPr id="..." in bodyInner to high IDs (10001+) so they never collide with college logo IDs on Page 1!
  let docPrCounter = 10001;
  bodyInner = bodyInner.replace(/<wp:docPr\s+([^>]*?)\bid="\d+"([^>]*?)>/g, (_m, a, b) => {
    return `<wp:docPr ${a}id="${docPrCounter++}"${b}>`;
  });

  const bodyRelsFile = bodyZip.file('word/_rels/document.xml.rels');
  const titleRelsFile = titleZip.file('word/_rels/document.xml.rels');
  let titleRelsXml = titleRelsFile
    ? await titleRelsFile.async('string')
    : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';

  if (bodyRelsFile) {
    const bodyRelsXml = await bodyRelsFile.async('string');
    const relTagRegex = /<Relationship\s+[^>]*?\/>/g;
    let rm;
    let imgSeq = 1;
    while ((rm = relTagRegex.exec(bodyRelsXml)) !== null) {
      const tag = rm[0];
      const idMatch = tag.match(/\bId="([^"]+)"/);
      const targetMatch = tag.match(/\bTarget="([^"]+)"/);
      if (!idMatch || !targetMatch) continue;
      const oldId = idMatch[1];
      const target = targetMatch[1];

      if (target.startsWith('media/')) {
        const mediaFile = bodyZip.file(`word/${target}`);
        if (mediaFile) {
          const ext = path.extname(target) || '.jpg';
          const newMediaName = `media/gen_report_img_${Date.now()}_${imgSeq}${ext}`;
          const newRelId = `rIdGenImg${Date.now()}_${imgSeq}`;
          imgSeq += 1;

          const mediaBuf = await mediaFile.async('nodebuffer');
          titleZip.file(`word/${newMediaName}`, mediaBuf);
          bodyInner = bodyInner.split(`"${oldId}"`).join(`"${newRelId}"`);

          const newRelTag = `<Relationship Id="${newRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${newMediaName}"/>`;
          titleRelsXml = titleRelsXml.replace('</Relationships>', `${newRelTag}</Relationships>`);
        }
      }
    }
    titleZip.file('word/_rels/document.xml.rels', titleRelsXml);
  }

  const ctFile = titleZip.file('[Content_Types].xml');
  if (ctFile) {
    let ctXml = await ctFile.async('string');
    const ensureExt = (ext, mime) => {
      if (!new RegExp(`Extension="${ext}"`, 'i').test(ctXml)) {
        ctXml = ctXml.replace(
          '</Types>',
          `<Default Extension="${ext}" ContentType="${mime}"/></Types>`
        );
      }
    };
    ensureExt('png', 'image/png');
    ensureExt('jpg', 'image/jpeg');
    ensureExt('jpeg', 'image/jpeg');
    ensureExt('gif', 'image/gif');
    titleZip.file('[Content_Types].xml', ctXml);
  }

  const hasTrailingBreak = /<w:br\s+w:type="page"\s*\/>\s*<\/w:r>\s*<\/w:p>\s*$/.test(titleInner);
  const pageBreakXml = hasTrailingBreak ? '' : '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';

  let finalXml = titleXml.replace(
    /<w:body>[\s\S]*?<\/w:body>/,
    `<w:body>${titleInner}${pageBreakXml}${bodyInner}${sectPrXml}</w:body>`
  );

  const requiredNs = {
    'xmlns:r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'xmlns:wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'xmlns:a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'xmlns:pic': 'http://schemas.openxmlformats.org/drawingml/2006/picture',
  };
  for (const [nsKey, nsVal] of Object.entries(requiredNs)) {
    if (!finalXml.includes(`${nsKey}=`)) {
      finalXml = finalXml.replace('<w:document ', `<w:document ${nsKey}="${nsVal}" `);
    }
  }

  titleZip.file('word/document.xml', finalXml);
  return titleZip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

function readImageForDocx(imagePath) {
  if (!imagePath || !fs.existsSync(imagePath)) return null;
  const buffer = fs.readFileSync(imagePath);
  let width = 450;
  let height = 280;
  let imgType = 'jpg';

  try {
    const dims = imageSize(buffer);
    if (dims && dims.width && dims.height) {
      const maxWidth = 460;
      const maxHeight = 460;
      const scale = Math.min(maxWidth / dims.width, maxHeight / dims.height, 1);
      width = Math.max(160, Math.round(dims.width * scale));
      height = Math.max(100, Math.round(dims.height * scale));
    }
    const t = (dims?.type || path.extname(imagePath).slice(1)).toLowerCase();
    if (t === 'jpg' || t === 'jpeg') imgType = 'jpg';
    else if (t === 'gif') imgType = 'gif';
    else if (t === 'bmp') imgType = 'bmp';
    else imgType = 'png';
  } catch {
    // fallback dimensions
  }

  return { buffer, width, height, imgType };
}

function finalizeDocument(children, fmt, hasTitlePage) {
  const footers = fmt.pageNumbers
    ? {
        default: new Footer({
          children: [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              indent: { firstLine: 0 },
              children: [
                new TextRun({
                  children: [PageNumber.CURRENT],
                  font: fmt.fontFamily,
                  size: 24,
                }),
              ],
            }),
          ],
        }),
        first: hasTitlePage
          ? new Footer({
              children: [],
            })
          : undefined,
      }
    : undefined;

  return new Document({
    creator: 'Помощник студентам',
    title: 'Учебный документ',
    sections: [
      {
        properties: {
          titlePage: Boolean(hasTitlePage && fmt.pageNumbers),
          page: {
            margin: fmt.marginsTwips,
          },
        },
        footers,
        children,
      },
    ],
  });
}

/**
 * Converts legacy report fields (goal/tasksText/theory/steps/codeListings/conclusion) into the unified blocks[] array
 * if blocks[] is not already present.
 */
function normalizeReportToBlocks(report = {}, mediaFiles = []) {
  if (Array.isArray(report.blocks) && report.blocks.length > 0) {
    return report.blocks.map((b, idx) => ({
      id: b.id || `b_${idx + 1}`,
      ...b,
    }));
  }

  const blocks = [];
  let seq = 1;
  const nextId = () => `b_${seq++}`;

  if (report.goal) {
    blocks.push({
      id: nextId(),
      type: 'paragraph',
      label: 'Цель работы:',
      text: report.goal.replace(/^\s*цель\s+работы\s*:\s*/i, '').trim(),
    });
  }
  if (report.tasksText) {
    blocks.push({ id: nextId(), type: 'heading', level: 2, text: 'Задания:' });
    blocks.push({ id: nextId(), type: 'paragraph', text: report.tasksText });
  }
  if (report.theory) {
    blocks.push({ id: nextId(), type: 'heading', level: 1, text: '1. Теоретическая часть' });
    blocks.push({ id: nextId(), type: 'paragraph', text: report.theory });
  }
  if (Array.isArray(report.steps) && report.steps.length > 0) {
    blocks.push({ id: nextId(), type: 'heading', level: 1, text: 'Ход выполнения работы' });
    report.steps.forEach((st, i) => {
      if (st.title) blocks.push({ id: nextId(), type: 'heading', level: 2, text: st.title });
      if (st.explanation) blocks.push({ id: nextId(), type: 'paragraph', text: st.explanation });
      const mIdx = typeof st.screenshotIndex === 'number' ? st.screenshotIndex : i;
      if (mIdx >= 0 && mediaFiles[mIdx]) {
        blocks.push({
          id: nextId(),
          type: 'image_insert',
          file: mediaFiles[mIdx].fileId || `img_${mIdx + 1}.jpg`,
          caption: st.caption || `Этап выполнения №${mIdx + 1}`,
        });
      }
    });
  }
  if (Array.isArray(report.codeListings) && report.codeListings.length > 0) {
    blocks.push({ id: nextId(), type: 'heading', level: 1, text: 'Листинг кода' });
    for (const cl of report.codeListings) {
      blocks.push({
        id: nextId(),
        type: 'code_block',
        title: cl.title || '',
        language: cl.language || 'c',
        code: cl.code || '',
      });
    }
  }
  if (report.conclusion) {
    blocks.push({
      id: nextId(),
      type: 'paragraph',
      label: 'Вывод:',
      text: report.conclusion.replace(/^\s*вывод\s*:\s*/i, '').trim(),
    });
  }

  return blocks;
}

/**
 * Resolves image file path by ID ("img_1.jpg") or fallback path from mediaDir / screenshotPaths
 */
function resolveMediaImagePath(fileRef, mediaDir, screenshotPaths = []) {
  if (!fileRef) return null;
  if (mediaDir && fs.existsSync(path.join(mediaDir, path.basename(fileRef)))) {
    return path.join(mediaDir, path.basename(fileRef));
  }
  const idxMatch = String(fileRef).match(/img_(\d+)/i);
  if (idxMatch) {
    const zeroIdx = Number(idxMatch[1]) - 1;
    if (screenshotPaths[zeroIdx] && fs.existsSync(screenshotPaths[zeroIdx])) {
      return screenshotPaths[zeroIdx];
    }
    if (mediaDir) {
      for (const ext of ['.jpg', '.jpeg', '.png']) {
        const candidate = path.join(mediaDir, `img_${zeroIdx + 1}${ext}`);
        if (fs.existsSync(candidate)) return candidate;
      }
    }
  }
  if (fs.existsSync(fileRef)) return fileRef;
  return null;
}

/**
 * Builds GOST Word (.docx) Report from Structured Blocks JSON (heading, paragraph, image_insert, table, code_block)
 * + optional 1:1 custom uploaded institution .docx Title Page!
 */
async function buildReportDocx(opts) {
  const hasCustomDocxTitle = Boolean(
    opts.customTitleDocxPath && fs.existsSync(opts.customTitleDocxPath)
  );
  const fmt = normalizeFormatOptions({
    ...opts.formatOptions,
    includeTitlePage: !hasCustomDocxTitle && opts.formatOptions?.includeTitlePage !== false,
  });

  const children = [];
  const hasBuiltInTitle = Boolean(fmt.includeTitlePage && !hasCustomDocxTitle);

  if (hasBuiltInTitle) {
    children.push(...buildTitlePageParagraphs(opts.titleData || {}, fmt));
  }

  const screenshots = Array.isArray(opts.screenshotPaths) ? opts.screenshotPaths : [];
  const mediaDir = opts.mediaDir || '';
  const mediaItems = screenshots.map((p, idx) => ({
    fileId: `img_${idx + 1}.jpg`,
    filePath: p,
  }));

  const blocks = normalizeReportToBlocks(opts.reportData || {}, mediaItems);

  let figureNumber = 1;
  let tableNumber = 1;
  const renderedFiles = new Set();
  const linesPerPage = fmt.lineSpacingTwips >= 350 ? 33 : 40;
  const pageTracker = { usedLines: 0 };
  const addTrackedLines = (n) => {
    pageTracker.usedLines = (pageTracker.usedLines + n) % linesPerPage;
  };

  for (const block of blocks) {
    if (!block || !block.type) continue;

    if (block.type === 'heading') {
      const lvl = Number(block.level) === 2 ? 2 : 1;
      const text = String(block.text || '').trim();
      if (!text) continue;
      addTrackedLines(2);
      children.push(
        new Paragraph({
          alignment: lvl === 1 ? AlignmentType.CENTER : fmt.alignment,
          indent: { left: 0, right: 0, firstLine: lvl === 1 ? 0 : fmt.firstLineTwips },
          keepNext: true,
          spacing: {
            before: 0,
            after: 0,
            line: fmt.lineSpacingTwips,
          },
          children: [
            new TextRun({
              text,
              bold: true,
              font: fmt.fontFamily,
              size: fmt.sizeHalfPt,
              color: '000000',
            }),
          ],
        })
      );
      continue;
    }

    if (block.type === 'paragraph') {
      const text = String(block.text || '').trim();
      if (!text) continue;
      addTrackedLines(Math.max(1.5, Math.ceil(text.length / 72)));
      children.push(...renderRichBodyParagraphs(text, fmt, block.label || ''));
      continue;
    }

    if (block.type === 'image_insert') {
      const resolvedPath = resolveMediaImagePath(block.file, mediaDir, screenshots);
      if (!resolvedPath) continue;
      renderedFiles.add(path.resolve(resolvedPath));

      const imgData = readImageForDocx(resolvedPath);
      if (!imgData) continue;
      addTrackedLines(Math.max(8, Math.ceil(imgData.height / 20)));

      children.push(
        new Paragraph({
          alignment: AlignmentType.CENTER,
          indent: { left: 0, right: 0, firstLine: 0 },
          keepNext: true,
          spacing: { before: 0, after: 0, line: fmt.lineSpacingTwips },
          children: [
            new ImageRun({
              type: imgData.imgType,
              data: imgData.buffer,
              transformation: {
                width: imgData.width,
                height: imgData.height,
              },
            }),
          ],
        })
      );

      const cleanCaption = String(block.caption || `Этап выполнения №${figureNumber}`)
        .replace(/^рисунок\s*\d+\s*[-–—:.]?\s*/i, '')
        .trim();

      children.push(
        new Paragraph({
          alignment: AlignmentType.CENTER,
          indent: { left: 0, right: 0, firstLine: 0 },
          spacing: { before: 0, after: 0, line: fmt.lineSpacingTwips },
          children: [
            new TextRun({
              text: `Рисунок ${figureNumber} — ${cleanCaption}`,
              font: fmt.fontFamily,
              size: fmt.sizeHalfPt,
              color: '000000',
            }),
          ],
        })
      );
      figureNumber += 1;
      continue;
    }

    // Placeholder slot when student/engineer wants to draw & paste their own flowchart / CAD drawing / circuit later!
    if (block.type === 'figure_placeholder') {
      const cleanCaption = String(block.caption || 'Блок-схема / чертёж')
        .replace(/^рисунок\s*\d+\s*[-–—:.]?\s*/i, '')
        .trim();
      const hint = String(
        block.hint || 'Вставьте сюда вашу блок-схему, чертёж или иллюстрацию'
      ).trim();

      const dashedBorder = {
        style: BorderStyle.DASHED,
        size: 6,
        color: '000000',
      };

      children.push(
        new Table({
          width: { size: 86, type: WidthType.PERCENTAGE },
          alignment: AlignmentType.CENTER,
          borders: {
            top: dashedBorder,
            bottom: dashedBorder,
            left: dashedBorder,
            right: dashedBorder,
            insideHorizontal: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
            insideVertical: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
          },
          rows: [
            new TableRow({
              children: [
                new TableCell({
                  margins: { top: 420, bottom: 420, left: 200, right: 200 },
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      indent: { left: 0, right: 0, firstLine: 0 },
                      spacing: { before: 0, after: 0, line: 240 },
                      children: [
                        new TextRun({
                          text: `[ Место для рисунка: ${hint} ]`,
                          italics: true,
                          font: fmt.fontFamily,
                          size: Math.max(22, fmt.sizeHalfPt - 2),
                          color: '000000',
                        }),
                      ],
                    }),
                  ],
                }),
              ],
            }),
          ],
        })
      );

      children.push(
        new Paragraph({
          alignment: AlignmentType.CENTER,
          indent: { left: 0, right: 0, firstLine: 0 },
          spacing: { before: 0, after: 0, line: fmt.lineSpacingTwips },
          children: [
            new TextRun({
              text: `Рисунок ${figureNumber} — ${cleanCaption}`,
              font: fmt.fontFamily,
              size: fmt.sizeHalfPt,
              color: '000000',
            }),
          ],
        })
      );
      addTrackedLines(8);
      figureNumber += 1;
      continue;
    }

    if (block.type === 'table') {
      children.push(...renderGostTableElements(block, tableNumber, fmt, pageTracker));
      tableNumber += 1;
      continue;
    }

    if (block.type === 'code_block') {
      if (block.code) {
        addTrackedLines(String(block.code).split('\n').length + 2);
      }
      if (block.title && String(block.title).trim()) {
        children.push(
          new Paragraph({
            alignment: AlignmentType.LEFT,
            indent: { left: 0, right: 0, firstLine: fmt.firstLineTwips },
            keepNext: true,
            spacing: { before: 0, after: 0, line: fmt.lineSpacingTwips },
            children: [
              new TextRun({
                text: String(block.title).trim(),
                bold: true,
                font: fmt.fontFamily,
                size: fmt.sizeHalfPt,
                color: '000000',
              }),
            ],
          })
        );
      }
      if (block.code && String(block.code).trim()) {
        children.push(...renderCodeBlockParagraphs(block.code, fmt));
      }
      continue;
    }
  }

  // Ensure any uploaded screenshots not explicitly inserted in JSON blocks are still appended cleanly!
  const allAvailableFiles = [];
  if (mediaDir && fs.existsSync(mediaDir)) {
    const filesInDir = fs
      .readdirSync(mediaDir)
      .filter((f) => /^img_\d+\.(jpg|jpeg|png)$/i.test(f))
      .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
    for (const f of filesInDir) {
      allAvailableFiles.push(path.join(mediaDir, f));
    }
  } else {
    for (const p of screenshots) {
      if (p && fs.existsSync(p)) allAvailableFiles.push(p);
    }
  }

  for (const imgPath of allAvailableFiles) {
    if (renderedFiles.has(path.resolve(imgPath))) continue;
    const imgData = readImageForDocx(imgPath);
    if (!imgData) continue;

    children.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        indent: { left: 0, right: 0, firstLine: 0 },
        keepNext: true,
        spacing: { before: 0, after: 0, line: fmt.lineSpacingTwips },
        children: [
          new ImageRun({
            type: imgData.imgType,
            data: imgData.buffer,
            transformation: { width: imgData.width, height: imgData.height },
          }),
        ],
      })
    );
    children.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        indent: { left: 0, right: 0, firstLine: 0 },
        spacing: { before: 0, after: 0, line: fmt.lineSpacingTwips },
        children: [
          new TextRun({
            text: `Рисунок ${figureNumber} — Результат выполнения задания`,
            font: fmt.fontFamily,
            size: fmt.sizeHalfPt,
            color: '000000',
          }),
        ],
      })
    );
    figureNumber += 1;
  }

  const doc = finalizeDocument(children, fmt, hasBuiltInTitle);
  const bodyBuf = await Packer.toBuffer(doc);

  if (hasCustomDocxTitle) {
    return mergeCustomTitleDocxWithBody(
      opts.customTitleDocxPath,
      bodyBuf,
      opts.titleReplacements || []
    );
  }
  return bodyBuf;
}

async function buildTicketsDocx(opts) {
  const fmt = normalizeFormatOptions(opts.formatOptions);
  const children = [];
  const hasBuiltInTitle = Boolean(fmt.includeTitlePage && !opts.customTitleDocxPath);

  if (hasBuiltInTitle) {
    children.push(
      ...buildTitlePageParagraphs(
        {
          workType: 'ОТВЕТЫ НА КОНТРОЛЬНЫЕ ВОПРОСЫ',
          subject: opts.subject || '',
          ...opts.titleData,
        },
        fmt
      )
    );
  }

  const docHeader = opts.subject
    ? `Ответы на контрольные вопросы по дисциплине «${opts.subject}»`
    : 'Ответы на вопросы';

  children.push(
    new Paragraph({
      heading: HeadingLevel.HEADING_1,
      alignment: AlignmentType.CENTER,
      indent: { left: 0, right: 0, firstLine: 0 },
      spacing: { before: 0, after: 0, line: fmt.lineSpacingTwips },
      children: [
        new TextRun({
          text: docHeader,
          bold: true,
          font: fmt.fontFamily,
          size: fmt.sizeHalfPt + 2,
          color: '000000',
        }),
      ],
    })
  );

  let blocks = Array.isArray(opts.blocks) ? opts.blocks : [];
  if (blocks.length === 0 && Array.isArray(opts.items)) {
    blocks = [{ blockTitle: '', items: opts.items }];
  }

  blocks.forEach((block) => {
    if (block.blockTitle && block.blockTitle.trim()) {
      children.push(
        new Paragraph({
          heading: HeadingLevel.HEADING_2,
          alignment: AlignmentType.CENTER,
          indent: { left: 0, right: 0, firstLine: 0 },
          spacing: { before: 0, after: 0, line: fmt.lineSpacingTwips },
          shading: undefined,
          children: [
            new TextRun({
              text: block.blockTitle.trim(),
              bold: true,
              font: fmt.fontFamily,
              size: fmt.sizeHalfPt,
              color: '000000',
            }),
          ],
        })
      );
    }

    const items = Array.isArray(block.items) ? block.items : [];
    items.forEach((item, idx) => {
      const prefix = item.label || (item.number ? `${item.number}.` : `${idx + 1}.`);
      children.push(
        new Paragraph({
          alignment: fmt.alignment,
          indent: { left: 0, right: 0, firstLine: fmt.firstLineTwips },
          spacing: { before: 0, after: 0, line: fmt.lineSpacingTwips },
          children: [
            new TextRun({
              text: `${prefix} ${item.question}`,
              bold: true,
              font: fmt.fontFamily,
              size: fmt.sizeHalfPt,
              color: '000000',
            }),
          ],
        })
      );

      const rawAns = String(item.answer || '')
        .replace(/^\s*ответ\s*:\s*/i, '')
        .trim();
      const ansLines = rawAns.split('\n').filter((l) => l.trim());
      if (ansLines.length > 0) {
        const firstLine = ansLines[0].trim();
        children.push(
          new Paragraph({
            alignment: fmt.alignment,
            indent: { left: 0, right: 0, firstLine: fmt.firstLineTwips },
            spacing: { before: 0, after: 0, line: fmt.lineSpacingTwips },
            children: [
              new TextRun({
                text: 'Ответ: ',
                bold: true,
                font: fmt.fontFamily,
                size: fmt.sizeHalfPt,
              }),
              ...parseInlineRuns(firstLine, fmt),
            ],
          })
        );

        if (ansLines.length > 1) {
          children.push(...renderRichBodyParagraphs(ansLines.slice(1).join('\n'), fmt));
        }
      }
    });
  });

  const doc = finalizeDocument(children, fmt, hasBuiltInTitle);
  const bodyBuf = await Packer.toBuffer(doc);

  if (opts.customTitleDocxPath && fs.existsSync(opts.customTitleDocxPath)) {
    return mergeCustomTitleDocxWithBody(
      opts.customTitleDocxPath,
      bodyBuf,
      opts.titleReplacements || []
    );
  }
  return bodyBuf;
}

module.exports = {
  normalizeFormatOptions,
  normalizeReportToBlocks,
  mergeCustomTitleDocxWithBody,
  buildTicketsDocx,
  buildReportDocx,
};
