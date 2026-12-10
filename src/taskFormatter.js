/**
 * Converts AI Markdown solution (with LaTeX $...$ / $$...$$ math, tables, code blocks, lists)
 * into:
 *  1) A standalone, mobile-first HTML Formula Card (.html) that opens in 1 tap on any iPhone/Android/PC with crisp KaTeX formulas
 *  2) Clean readable Telegram chat text chunks (<= 3800 chars per message) so students can read straight from Telegram chat
 */

function escapeHtml(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/**
 * Protects LaTeX math ($...$ and $$...$$) and fenced code blocks before running inline markdown replacements
 */
function renderMarkdownWithMathToHtml(mdText = '') {
  const placeholders = [];
  const stash = (htmlSnippet) => {
    const token = `@@STASH_${placeholders.length}@@`;
    placeholders.push(htmlSnippet);
    return token;
  };

  let text = String(mdText || '').replace(/\r/g, '');

  // 1. Stash fenced code blocks ```lang ... ```
  text = text.replace(/```([a-zA-Z0-9_+-]*)\n([\s\S]*?)```/g, (_m, _lang, code) => {
    return stash(`<pre class="code-box"><code>${escapeHtml(code.trimEnd())}</code></pre>`);
  });

  // 2. Stash display math $$...$$ and \[...\]
  text = text.replace(/\$\$([\s\S]*?)\$\$/g, (_m, expr) => {
    return stash(`<div class="math-display">$$${escapeHtml(expr.trim())}$$</div>`);
  });
  text = text.replace(/\\\[([\s\S]*?)\\\]/g, (_m, expr) => {
    return stash(`<div class="math-display">$$${escapeHtml(expr.trim())}$$</div>`);
  });

  // 3. Stash inline math $...$ and \(...\)
  text = text.replace(/(?<!\\)\$([^\n$]+?)\$/g, (_m, expr) => {
    return stash(`<span class="math-inline">$${escapeHtml(expr.trim())}$</span>`);
  });
  text = text.replace(/\\\(([\s\S]*?)\\\)/g, (_m, expr) => {
    return stash(`<span class="math-inline">$${escapeHtml(expr.trim())}$</span>`);
  });

  // 4. Stash inline code `...`
  text = text.replace(/`([^`\n]+)`/g, (_m, code) => {
    return stash(`<code>${escapeHtml(code)}</code>`);
  });

  // Escape remaining HTML characters
  const lines = text.split('\n');
  const out = [];
  let inTable = false;
  let tableRows = [];
  let inList = false;

  const formatInline = (lineStr) => {
    let s = escapeHtml(lineStr);
    s = s.replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>');
    s = s.replace(/\*([^*]+)\*/g, '<em>$1</em>');
    return s;
  };

  const flushTable = () => {
    if (!inTable || tableRows.length === 0) return;
    const filtered = tableRows.filter((r) => !/^\s*\|?[\s\-:|]+\|?\s*$/.test(r));
    if (filtered.length > 0) {
      let tbl = '<div class="tbl-wrap"><table>';
      filtered.forEach((rowStr, rIdx) => {
        const cells = rowStr
          .trim()
          .replace(/^\||\|$/g, '')
          .split('|')
          .map((c) => c.trim());
        const tag = rIdx === 0 ? 'th' : 'td';
        tbl +=
          '<tr>' +
          cells.map((c) => `<${tag}>${formatInline(c)}</${tag}>`).join('') +
          '</tr>';
      });
      tbl += '</table></div>';
      out.push(tbl);
    }
    inTable = false;
    tableRows = [];
  };

  const flushList = () => {
    if (inList) {
      out.push('</ul>');
      inList = false;
    }
  };

  for (const rawLine of lines) {
    const trimmed = rawLine.trim();

    // Markdown table row
    if (trimmed.startsWith('|') && trimmed.endsWith('|') && trimmed.includes('|')) {
      flushList();
      inTable = true;
      tableRows.push(trimmed);
      continue;
    } else if (inTable) {
      flushTable();
    }

    if (!trimmed) {
      flushList();
      continue;
    }

    if (/^---+$/.test(trimmed)) {
      flushList();
      out.push('<hr/>');
      continue;
    }

    const hMatch = trimmed.match(/^(#{1,4})\s+(.*)$/);
    if (hMatch) {
      flushList();
      const lvl = Math.min(4, hMatch[1].length);
      out.push(`<h${lvl}>${formatInline(hMatch[2])}</h${lvl}>`);
      continue;
    }

    if (/^[-•*]\s+/.test(trimmed)) {
      if (!inList) {
        out.push('<ul>');
        inList = true;
      }
      out.push(`<li>${formatInline(trimmed.replace(/^[-•*]\s+/, ''))}</li>`);
      continue;
    }

    flushList();

    // Highlight "Ответ: ..." blocks nicely for quick exam copying!
    if (/^(?:\*\*)?ответ(?:\*\*)?\s*:/i.test(trimmed)) {
      out.push(`<div class="answer-highlight">${formatInline(trimmed)}</div>`);
      continue;
    }

    out.push(`<p>${formatInline(trimmed)}</p>`);
  }

  flushTable();
  flushList();

  let html = out.join('\n');
  // Restore stashed math & code blocks
  html = html.replace(/@@STASH_(\d+)@@/g, (_m, idx) => placeholders[Number(idx)] || '');
  return html;
}

/**
 * Builds a complete standalone HTML Formula Sheet (.html) that opens cleanly on iOS/Android/Desktop
 */
function buildStandaloneTaskHtml({ subject = 'Решение задач', markdown = '' }) {
  const bodyHtml = renderMarkdownWithMathToHtml(markdown);
  const safeTitle = escapeHtml(subject || 'Решение задач');

  return `<!DOCTYPE html>
<html lang="ru">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>${safeTitle} — Помощник студентам</title>
  <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/katex@0.16.11/dist/katex.min.css" />
  <script defer src="https://cdn.jsdelivr.net/npm/katex@0.16.11/dist/katex.min.js"></script>
  <script defer src="https://cdn.jsdelivr.net/npm/katex@0.16.11/dist/contrib/auto-render.min.js"
    onload="renderMathInElement(document.body, { delimiters: [{left: '$$', right: '$$', display: true}, {left: '$', right: '$', display: false}] });"></script>
  <style>
    :root { --bg:#0f172a; --card:#1e293b; --text:#f8fafc; --muted:#94a3b8; --border:rgba(148,163,184,0.2); --ans:#064e3b; --ans-b:#10b981; }
    body.light { --bg:#f8fafc; --card:#ffffff; --text:#0f172a; --muted:#475569; --border:#cbd5e1; --ans:#ecfdf5; --ans-b:#059669; }
    * { box-sizing:border-box; }
    body { margin:0; padding:14px; font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,sans-serif; background:var(--bg); color:var(--text); line-height:1.55; }
    .wrap { max-width:740px; margin:0 auto; background:var(--card); border:1px solid var(--border); border-radius:16px; padding:18px; }
    .top-bar { display:flex; align-items:center; justify-content:space-between; gap:10px; padding-bottom:12px; margin-bottom:14px; border-bottom:1px solid var(--border); }
    .top-bar h1 { margin:0; font-size:18px; }
    .theme-btn { border:1px solid var(--border); background:transparent; color:var(--text); padding:6px 11px; border-radius:8px; font-size:12.5px; cursor:pointer; }
    h1, h2, h3 { margin:18px 0 8px; color:#60a5fa; }
    body.light h1, body.light h2, body.light h3 { color:#1d4ed8; }
    p { margin:8px 0; font-size:15px; }
    ul { margin:8px 0; padding-left:20px; }
    li { margin:4px 0; }
    hr { border:none; border-top:1px solid var(--border); margin:18px 0; }
    .math-display { overflow-x:auto; padding:8px 4px; margin:8px 0; }
    .tbl-wrap { overflow-x:auto; margin:12px 0; }
    table { width:100%; border-collapse:collapse; font-size:14px; }
    th, td { border:1px solid var(--border); padding:8px 10px; text-align:left; }
    th { background:rgba(59,130,246,0.12); }
    .code-box { background:#0b1220; color:#e2e8f0; padding:12px; border-radius:10px; overflow-x:auto; font-size:13.5px; }
    code { font-family:Consolas,monospace; background:rgba(148,163,184,0.15); padding:2px 5px; border-radius:5px; }
    .answer-highlight { margin:12px 0; padding:11px 14px; background:var(--ans); border-left:4px solid var(--ans-b); border-radius:8px; font-weight:600; }
  </style>
</head>
<body>
  <div class="wrap">
    <div class="top-bar">
      <h1>🧮 ${safeTitle}</h1>
      <button class="theme-btn" onclick="document.body.classList.toggle('light')">☀️/🌙 Тема</button>
    </div>
    ${bodyHtml}
  </div>
</body>
</html>`;
}

/**
 * Converts LaTeX-heavy Markdown into clean readable plain/Unicode text chunks for direct Telegram chat reading
 */
function formatMarkdownForTelegramChat(markdown = '') {
  let s = String(markdown || '').replace(/\r/g, '');
  // Convert common LaTeX tokens into readable Unicode for direct Telegram chat view
  s = s
    .replace(/\$\$([\s\S]*?)\$\$/g, '\n  $1\n')
    .replace(/\$([^\n$]+?)\$/g, '$1')
    .replace(/\\text\{([^}]+)\}/g, '$1')
    .replace(/\\mathrm\{([^}]+)\}/g, '$1')
    .replace(/\\,/g, ' ')
    .replace(/\\\s/g, ' ')
    .replace(/\*\*([^*]+)\*\*/g, '$1')
    .replace(/\\cdot/g, '·')
    .replace(/\\times/g, '×')
    .replace(/\\pm/g, '±')
    .replace(/\\approx/g, '≈')
    .replace(/\\neq/g, '≠')
    .replace(/\\leq/g, '≤')
    .replace(/\\geq/g, '≥')
    .replace(/\\rightarrow|\\to/g, '→')
    .replace(/\\Delta/g, 'Δ')
    .replace(/\\alpha/g, 'α')
    .replace(/\\beta/g, 'β')
    .replace(/\\gamma/g, 'γ')
    .replace(/\\omega/g, 'ω')
    .replace(/\\pi/g, 'π')
    .replace(/\\mu/g, 'μ')
    .replace(/\\rho/g, 'ρ')
    .replace(/\\lambda/g, 'λ')
    .replace(/\\sqrt\{([^}]+)\}/g, '√($1)')
    .replace(/\\frac\{([^}]+)\}\{([^}]+)\}/g, '($1)/($2)')
    .replace(/\^2\b/g, '²')
    .replace(/\^3\b/g, '³')
    .replace(/^#{1,4}\s+/gm, '🔹 ');

  // Split safely into <= 3700 char chunks on paragraph boundaries
  const chunks = [];
  const paras = s.split('\n\n');
  let cur = '';
  for (const p of paras) {
    if ((cur + '\n\n' + p).length > 3700 && cur) {
      chunks.push(cur.trim());
      cur = p;
    } else {
      cur = cur ? `${cur}\n\n${p}` : p;
    }
  }
  if (cur.trim()) chunks.push(cur.trim());
  return chunks.slice(0, 6);
}

module.exports = {
  renderMarkdownWithMathToHtml,
  buildStandaloneTaskHtml,
  formatMarkdownForTelegramChat,
};
