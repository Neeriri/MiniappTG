const fs = require('node:fs');
const path = require('node:path');
const JSZip = require('jszip');

function decodeBufferSmart(buf) {
  const utf8 = buf.toString('utf8');
  // If UTF-8 produced replacement characters, fallback to Windows-1251 (very common for Russian VS .c/.txt files)
  if (utf8.includes('\uFFFD')) {
    try {
      return new TextDecoder('windows-1251').decode(buf);
    } catch {
      return utf8;
    }
  }
  return utf8;
}

function decodeXmlEntities(str) {
  return String(str || '')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, code) => String.fromCharCode(Number(code)));
}

/**
 * Extracts readable paragraph text from a .docx file buffer or path
 */
async function extractTextFromDocx(filePathOrBuffer) {
  const buf = Buffer.isBuffer(filePathOrBuffer)
    ? filePathOrBuffer
    : fs.readFileSync(filePathOrBuffer);
  const zip = await JSZip.loadAsync(buf);
  const docXmlFile = zip.file('word/document.xml');
  if (!docXmlFile) return '';

  const xml = await docXmlFile.async('string');
  const paragraphs = [];
  const pRegex = /<w:p[\s>][\s\S]*?<\/w:p>/g;
  let pMatch;
  while ((pMatch = pRegex.exec(xml)) !== null) {
    const pXml = pMatch[0];
    const tRegex = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g;
    let tMatch;
    let line = '';
    while ((tMatch = tRegex.exec(pXml)) !== null) {
      line += decodeXmlEntities(tMatch[1]);
    }
    if (line.trim()) {
      paragraphs.push(line.trim());
    }
  }
  return paragraphs.join('\n');
}

async function extractTextFromPdf(filePath) {
  try {
    const pdfModule = require('pdf-parse');
    const buf = fs.readFileSync(filePath);
    if (typeof pdfModule === 'function') {
      const data = await pdfModule(buf);
      return (data?.text || '').trim();
    }
    if (pdfModule.PDFParse) {
      const parser = new pdfModule.PDFParse({ data: buf });
      const res = await parser.getText();
      return (res?.text || '').trim();
    }
    return '';
  } catch (err) {
    console.warn('PDF parse warning:', err.message);
    return '';
  }
}

/**
 * Extracts text from uploaded source files (.docx, .pdf, .txt, .md, code files .c/.cpp/.py/.cs/.js etc.)
 */
async function extractTextFromFile(filePath, originalName = '') {
  if (!filePath || !fs.existsSync(filePath)) return '';
  const ext = path.extname(originalName || filePath).toLowerCase();

  if (ext === '.docx') {
    return extractTextFromDocx(filePath);
  }
  if (ext === '.pdf') {
    return extractTextFromPdf(filePath);
  }

  // Plain text / source code / markdown / csv / html
  const buf = fs.readFileSync(filePath);
  let text = decodeBufferSmart(buf);
  if (ext === '.html' || ext === '.htm') {
    text = stripHtmlToText(text);
  }
  return text.trim();
}

function stripHtmlToText(html) {
  return decodeXmlEntities(
    String(html || '')
      .replace(/<script[\s\S]*?<\/script>/gi, ' ')
      .replace(/<style[\s\S]*?<\/style>/gi, ' ')
      .replace(/<noscript[\s\S]*?<\/noscript>/gi, ' ')
      .replace(/<(?:nav|footer|header|svg|aside)[\s\S]*?<\/(?:nav|footer|header|svg|aside)>/gi, ' ')
      .replace(/<\/(?:p|div|h1|h2|h3|h4|li|tr|br)>/gi, '\n')
      .replace(/<[^>]+>/g, ' ')
      .replace(/&nbsp;/gi, ' ')
      .replace(/[ \t]+/g, ' ')
      .replace(/\n{3,}/g, '\n\n')
  ).trim();
}

/**
 * Fetches readable article/documentation content from a user-provided URL
 */
async function fetchWebPageText(url) {
  const cleanUrl = String(url || '').trim();
  if (!/^https?:\/\//i.test(cleanUrl)) return '';

  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 8500);
  try {
    const res = await fetch(cleanUrl, {
      signal: controller.signal,
      headers: {
        'User-Agent':
          'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/131.0 Safari/537.36',
        Accept: 'text/html,application/xhtml+xml,text/plain;q=0.9,*/*;q=0.8',
      },
    });
    if (!res.ok) return '';
    const buf = Buffer.from(await res.arrayBuffer());
    const raw = decodeBufferSmart(buf);
    const cleaned = stripHtmlToText(raw);
    return cleaned.slice(0, 24000);
  } catch (err) {
    console.warn(`Web fetch warning (${cleanUrl}):`, err.message);
    return '';
  } finally {
    clearTimeout(timer);
  }
}

/**
 * Fallback internet search (DuckDuckGo HTML + Russian Wikipedia API) when URL lacks answer or internet lookup is needed
 */
async function searchInternetSnippets(query) {
  const q = String(query || '').trim();
  if (!q) return '';

  const snippets = [];
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 6000);

  try {
    // 1. DuckDuckGo HTML search snippets
    const ddgUrl = `https://html.duckduckgo.com/html/?q=${encodeURIComponent(q)}`;
    const ddgRes = await fetch(ddgUrl, {
      signal: controller.signal,
      headers: {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36',
      },
    }).catch(() => null);

    if (ddgRes && ddgRes.ok) {
      const html = await ddgRes.text();
      const snippetRegex = /class="result__snippet[^>]*>([\s\S]*?)<\/a>/gi;
      let m;
      let count = 0;
      while ((m = snippetRegex.exec(html)) !== null && count < 5) {
        const clean = stripHtmlToText(m[1]);
        if (clean.length > 25) {
          snippets.push(`• ${clean}`);
          count++;
        }
      }
    }

    // 2. Russian Wikipedia quick summary API
    const wikiUrl = `https://ru.wikipedia.org/w/api.php?action=query&list=search&srsearch=${encodeURIComponent(
      q
    )}&utf8=1&format=json&srlimit=3`;
    const wikiRes = await fetch(wikiUrl, { signal: controller.signal }).catch(() => null);
    if (wikiRes && wikiRes.ok) {
      const wikiJson = await wikiRes.json().catch(() => null);
      const items = wikiJson?.query?.search || [];
      for (const item of items) {
        const clean = stripHtmlToText(item.snippet || '');
        if (clean) {
          snippets.push(`• [${item.title}]: ${clean}`);
        }
      }
    }
  } catch {
    // non-fatal network timeout
  } finally {
    clearTimeout(timer);
  }

  return snippets.join('\n');
}

/**
 * Gathers context from up to 2 user files + user URL(s) + internet fallback
 */
async function gatherSourcesContext({
  sourceFiles = [],
  sourceUrl = '',
  internetQuery = '',
  enableInternetFallback = true,
}) {
  const sections = [];
  const usedLabels = [];

  // 1. User uploaded files (up to 2)
  for (const file of sourceFiles.slice(0, 2)) {
    const name = file.originalname || path.basename(file.path);
    const extracted = await extractTextFromFile(file.path, name);
    if (extracted) {
      sections.push(
        `=== ИСТОЧНИК ФАЙЛ (${name}) ===\n${extracted.slice(0, 28000)}`
      );
      usedLabels.push(`Файл: ${name}`);
    }
  }

  // 2. User provided URL(s)
  const urls = String(sourceUrl || '')
    .split(/[\s,\n]+/)
    .map((u) => u.trim())
    .filter((u) => /^https?:\/\//i.test(u))
    .slice(0, 3);

  let fetchedFromUrlChars = 0;
  for (const u of urls) {
    const webText = await fetchWebPageText(u);
    if (webText && webText.length > 80) {
      sections.push(`=== ИСТОЧНИК ПО ССЫЛКЕ (${u}) ===\n${webText}`);
      usedLabels.push(`Ссылка: ${u}`);
      fetchedFromUrlChars += webText.length;
    }
  }

  // 3. Internet search fallback if URL wasn't enough or user wants internet backing
  if (enableInternetFallback && internetQuery && fetchedFromUrlChars < 3000) {
    const netSnippets = await searchInternetSnippets(internetQuery);
    if (netSnippets) {
      sections.push(`=== СПРАВКА ИЗ ИНТЕРНЕТА ПО ТЕМЕ ===\n${netSnippets}`);
      usedLabels.push('Поиск в интернете');
    }
  }

  return {
    contextText: sections.join('\n\n'),
    usedLabels,
  };
}

module.exports = {
  extractTextFromDocx,
  extractTextFromFile,
  fetchWebPageText,
  searchInternetSnippets,
  gatherSourcesContext,
};
