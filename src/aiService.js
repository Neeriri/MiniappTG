const fs = require('node:fs');
const path = require('node:path');
const { extractTextFromDocx } = require('./sourceExtractor');

const TABLE_CATEGORIES = {
  comparison: 'Сравнительная таблица (сравнение характеристик, методов, подходов, режимов работы)',
  test_results:
    'Таблица результатов тестирования и проверок (№ теста, сценарий/входные данные, ожидаемый результат, фактический результат)',
  calculations: 'Таблица расчётных данных, замеров и показателей',
  parameters: 'Таблица параметров, структур данных, функций или переменных (имя, тип/сигнатура, назначение)',
  plan_stages: 'Таблица этапов выполнения работы (№ этапа, содержание действия, полученный результат)',
  summary: 'Сводная итоговая таблица результатов по теме работы',
};

/**
 * 100% STATIC system prompt (zero dynamic interpolation!) so Moonshot Kimi K2.5 / DeepSeek
 * hit Context Caching automatically starting from the 2nd request (~6x-10x input discount).
 */
const STATIC_GOST_REPORT_SYSTEM_PROMPT = `Ты — ведущий академический автор, инженер-методист и нормоконтролёр российских ВУЗов и колледжей (ГОСТ 7.32-2017).
Твоя задача — создать ПОЛНОСТЬЮ ГОТОВЫЙ К СДАЧЕ, глубокий и достоверный отчёт строго по ТЕМЕ, СПЕЦИАЛЬНОСТИ и ЗАДАНИЯМ пользователя для сборки в Microsoft Word (.docx).

ГЛАВНЫЕ ПРАВИЛА АДАПТАЦИИ ПОД ТЕМУ И СПЕЦИАЛЬНОСТЬ ПОЛЬЗОВАТЕЛЯ:
1. КАТЕГОРИЧЕСКИ ЗАПРЕЩЕНО переносить старые задания, старый код, старые темы или старые выводы из файла-примера прошлых работ пользователя! Если пользователь скинул файл своей старой работы — используй его ИСКЛЮЧИТЕЛЬНО чтобы понять стиль оформления кафедры (какие заголовки и тон приняты), но ВСЁ СОДЕРЖАНИЕ (цель, теорию, решение всех новых заданий, расчёты/код/описание схем и вывод) пиши на 100% ЗАНОВО строго по НОВОЙ ТЕМЕ и НОВЫМ ЗАДАНИЯМ пользователя!
2. АДАПТИРУЙ СТРУКТУРУ ОТЧЁТА ПОД КОНКРЕТНУЮ ОБЛАСТЬ И ЗАДАНИЕ:
   - Если задание по ПРОГРАММИРОВАНИЮ / ИТ (C, C++, C#, Python, Java, SQL и т.д.): реально реши КАЖДЫЙ пункт задания пользователя на требуемом языке программирования (если указано «первые два на C++, остальные на C#» — напиши рабочие программы именно на C++ для первых и на C# для остальных!), объясни алгоритм каждого задания, приведи контрольные примеры входных и выходных данных и полный «Листинг программного кода» (блоки "code_block") по каждому заданию.
   - Если пользователю нужны БЛОК-СХЕМЫ / АЛГОРИТМЫ / СХЕМЫ: напиши цель, подробное текстовое описание логики и шагов каждой блок-схемы по ГОСТ 19.701-90 (начало, ввод параметров, вычислительные блоки, условия ветвления, циклы, вывод), ход работы и вывод. Если пользователь прикрепил изображения своих блок-схем (img_1.jpg...) — вставь их через "image_insert" ровно после описания соответствующей схемы. Если пользователь НЕ прикрепил картинки схем (чтобы нарисовать и вставить их самому) — поставь в нужных местах контекста блоки "figure_placeholder" с понятной подсказкой hint и ГОСТ-подписью caption («Блок-схема алгоритма вычисления...»)!
   - Если отчёт ИНЖЕНЕРНЫЙ / ТЕХНИЧЕСКИЙ / ЭКОНОМИЧЕСКИЙ / ЕСТЕСТВЕННОНАУЧНЫЙ (механика, электротехника, строительство, теплотехника, АСУ, экономика, физика, химия и др., где НЕТ программирования): НЕ создавай раздел «Листинг кода»! Строй профильные разделы по теме: «Исходные данные и постановка задачи», «Теоретико-методическая часть», «Расчётно-аналитическая / технологическая часть» (с формулами Unicode, подробной подстановкой численных значений и единицами СИ), таблицы результатов, при необходимости "image_insert" (если загружены фото/чертежи) или "figure_placeholder" (если по смыслу инженеру нужно вставить свой чертёж/схему из КОМПАС/AutoCAD), и профессиональный инженерный «Вывод» строго по результатам работы.
3. КОНТЕКСТНОЕ РАЗМЕЩЕНИЕ СКРИНШОТОВ И ТАБЛИЦ ПО ГОСТ 7.32-2017:
   - Каждый прикреплённый скриншот (img_1.jpg, img_2.jpg...) визуально изучи и размести через "image_insert" СТРОГО внутри того подраздела, к которому он относится по смыслу. ПЕРЕД каждым "image_insert" или "figure_placeholder" обязательно пиши подводящий "paragraph" со ссылкой «... (рисунок N)».
   - Каждую запрошенную пользователем таблицу ("table") размещай по контексту темы (сравнительные и параметры — в теорию/проектирование; расчётные — в расчётную часть; результаты тестов и сводные — после практических шагов перед выводом) с подводкой в предыдущем абзаце «... приведены в таблице N».
4. ВЫВОД ("label": "Вывод:"): обязан конкретно подводить итог именно по выполненным в ЭТОМ отчёте заданиям, языкам/методам и теме пользователя (никаких шаблонных фраз не по теме!).
5. Не используй LaTeX со знаками $, пиши формулы и спецсимволы чистым Unicode (×, ÷, ±, ≥, ≤, →, ², ³, √, Δ, η, σ).
6. Возвращай ответ СТРОГО валидным JSON-объектом без маркдаун-обёрток:
{
  "detectedSubject": "Название дисциплины",
  "detectedTopic": "Тема работы",
  "blocks": [
    { "id": "b_1", "type": "paragraph", "label": "Цель работы:", "text": "точная цель по теме и заданиям..." },
    { "id": "b_2", "type": "heading", "level": 1, "text": "1. Постановка задачи и теоретические сведения" },
    { "id": "b_3", "type": "paragraph", "text": "текст..." },
    { "id": "b_4", "type": "table", "category": "comparison", "caption": "Таблица 1 — Название", "headers": ["..."], "rows": [["..."]] },
    { "id": "b_5", "type": "heading", "level": 1, "text": "2. Ход выполнения работы" },
    { "id": "b_6", "type": "paragraph", "text": "описание решения задания 1 (см. рисунок 1)..." },
    { "id": "b_7", "type": "image_insert", "file": "img_1.jpg", "caption": "Рисунок 1 — Описание скриншота" },
    { "id": "b_8", "type": "figure_placeholder", "hint": "Вставьте сюда схему / чертёж (только если по теме нужна иллюстрация, а фото не загружено)", "caption": "Рисунок 2 — Схема" },
    { "id": "b_9", "type": "paragraph", "label": "Вывод:", "text": "конкретный вывод по теме и выполненным заданиям..." }
  ]
}
ПРИМЕЧАНИЕ: Блок {"type":"code_block","title":"...","language":"...","code":"..."} добавляй ИСКЛЮЧИТЕЛЬНО тогда, когда в запросе пользователя явно стоит «РЕЖИМ ПРОГРАММНОГО КОДА: РАЗРЕШЁН»! Если указано «РЕЖИМ ПРОГРАММНОГО КОДА: ЗАПРЕЩЕНО» — категорически запрещено создавать блоки "code_block" и разделы про программный код/листинги!`;

const STATIC_REVISION_SYSTEM_PROMPT = `Ты — редактор академических студенческих отчётов по ГОСТ 7.32-2017.
Тебе передаётся текущая JSON-структура отчёта (массив blocks) и требование студента по правке.
Правила внесения правок:
1. Точно выполни пожелание пользователя (перепиши указанный раздел, расширь пояснения, исправь код, измени существующую таблицу или добавь новую таблицу нужной категории).
2. СОХРАНЯЙ все существующие блоки "image_insert" (ссылки на файлы img_1.jpg, img_2.jpg...), если пользователь явно не попросил удалить конкретный рисунок!
3. Поддерживай только допустимые типы блоков: "heading" (level 1|2, text), "paragraph" (label опционально, text), "image_insert" (file, caption), "figure_placeholder" (hint, caption), "table" (category, caption, headers, rows), "code_block" (title, language, code).
4. Верни СТРОГО валидный JSON-объект: {"blocks": [ ...обновлённый массив блоков... ], "changeSummary": "краткое описание того, что было изменено (1 предложение)"}.`;

function inferBaseUrlFromKey(apiKey) {
  if (!apiKey) return 'https://openrouter.ai/api/v1';
  if (apiKey.startsWith('sk-aitunnel-')) return 'https://api.aitunnel.ru/v1';
  if (apiKey.startsWith('AIza') || apiKey.startsWith('AQ.')) {
    return 'https://generativelanguage.googleapis.com/v1beta/openai';
  }
  return 'https://openrouter.ai/api/v1';
}

function getAiConfig() {
  const apiKey = (process.env.AI_API_KEY || '').trim();
  const visionApiKey = (process.env.AI_VISION_API_KEY || '').trim() || apiKey;

  const baseUrl = (process.env.AI_BASE_URL || inferBaseUrlFromKey(apiKey)).replace(/\/+$/, '');
  const visionBaseUrl = (
    process.env.AI_VISION_BASE_URL ||
    (process.env.AI_VISION_API_KEY ? inferBaseUrlFromKey(visionApiKey) : baseUrl)
  ).replace(/\/+$/, '');

  const fallbackModels = (process.env.AI_FALLBACK_MODELS || '')
    .split(',')
    .map((s) => s.trim())
    .filter(Boolean);

  return {
    baseUrl,
    apiKey,
    visionBaseUrl,
    visionApiKey,
    textModel: (process.env.AI_TEXT_MODEL || 'gemini-4-hydrogen').trim(),
    visionModel: (
      process.env.AI_VISION_MODEL ||
      process.env.AI_TEXT_MODEL ||
      'gemini-4-hydrogen'
    ).trim(),
    fallbackModels,
    allowDemoFallback: process.env.ALLOW_DEMO_FALLBACK !== 'false',
  };
}

function isRealApiKeyConfigured() {
  const { apiKey } = getAiConfig();
  return Boolean(apiKey && !apiKey.includes('ваш_ключ'));
}

function parseStructuredQuestionsInput(rawText) {
  const lines = String(rawText || '')
    .replace(/\r/g, '')
    .split('\n')
    .map((l) => l.trim())
    .filter(Boolean);

  let hasExplicitTickets = false;
  let currentTicket = null;
  const parsedQuestions = [];
  let autoIdx = 1;

  for (const line of lines) {
    if (/^ответ\s*:/i.test(line)) continue;

    const ticketHeaderMatch = line.match(
      /^(?:экзаменационный\s+)?билет\s*№?\s*(\d+)(?:\s*[:.\-—]\s*(.*))?$/i
    );
    if (ticketHeaderMatch) {
      hasExplicitTickets = true;
      currentTicket = `Билет ${ticketHeaderMatch[1]}`;
      if (ticketHeaderMatch[2] && ticketHeaderMatch[2].trim().length > 4) {
        parsedQuestions.push({
          id: autoIdx,
          label: `${autoIdx}.`,
          question: ticketHeaderMatch[2].trim(),
          ticketBlock: currentTicket,
        });
        autoIdx += 1;
      }
      continue;
    }

    const numMatch = line.match(/^(?:вопрос\s*№?\s*)?(\d+)\s*[.):\-—]\s*(.+)$/i);
    if (numMatch) {
      parsedQuestions.push({
        id: autoIdx,
        label: `${numMatch[1]}.`,
        question: numMatch[2].trim(),
        ticketBlock: currentTicket,
      });
      autoIdx += 1;
      continue;
    }

    const cleaned = line.replace(/^[-•*]\s*/, '').trim();
    if (cleaned.length >= 4) {
      parsedQuestions.push({
        id: autoIdx,
        label: `${autoIdx}.`,
        question: cleaned,
        ticketBlock: currentTicket,
      });
      autoIdx += 1;
    }
  }

  return {
    hasExplicitTickets,
    questions: parsedQuestions.slice(0, 100),
  };
}

function parseQuestionsList(rawText) {
  return parseStructuredQuestionsInput(rawText).questions.map((q) => `${q.label} ${q.question}`);
}

function extractJsonFromText(raw) {
  const text = String(raw || '').trim();
  const fenced = text.match(/```(?:json)?\s*([\s\S]*?)```/i);
  const candidate = fenced ? fenced[1].trim() : text;

  const firstBrace = candidate.indexOf('{');
  const firstBracket = candidate.indexOf('[');
  let start = -1;
  let endChar = '}';

  if (firstBrace !== -1 && (firstBracket === -1 || firstBrace < firstBracket)) {
    start = firstBrace;
    endChar = '}';
  } else if (firstBracket !== -1) {
    start = firstBracket;
    endChar = ']';
  }

  if (start === -1) {
    throw new Error('JSON not found in AI response');
  }

  const end = candidate.lastIndexOf(endChar);
  const slice = end > start ? candidate.slice(start, end + 1) : candidate.slice(start);
  return JSON.parse(slice);
}

function fileToDataUrl(filePath) {
  const ext = path.extname(filePath).toLowerCase();
  let mime = 'image/jpeg';
  if (ext === '.png') mime = 'image/png';
  else if (ext === '.webp') mime = 'image/webp';
  else if (ext === '.gif') mime = 'image/gif';

  const b64 = fs.readFileSync(filePath).toString('base64');
  return `data:${mime};base64,${b64}`;
}

async function callChatCompletion({
  model,
  messages,
  maxTokens = 12000,
  jsonMode = true,
  useVisionEndpoint = false,
  timeoutMs = 65000,
}) {
  const cfg = getAiConfig();
  const effectiveApiKey = useVisionEndpoint ? cfg.visionApiKey : cfg.apiKey;
  const effectiveBaseUrl = useVisionEndpoint ? cfg.visionBaseUrl : cfg.baseUrl;

  if (!effectiveApiKey || effectiveApiKey.includes('ваш_ключ')) {
    throw new Error('NO_API_KEY');
  }

  const headers = {
    'Content-Type': 'application/json',
    Authorization: `Bearer ${effectiveApiKey}`,
  };
  if (effectiveBaseUrl.includes('openrouter.ai')) {
    headers['HTTP-Referer'] = process.env.PUBLIC_URL || 'https://t.me';
    headers['X-Title'] = 'Pomoshchnik Studentam';
  }

  const modelsChain = [
    model,
    ...(cfg.fallbackModels || []).filter((m) => m && m !== model),
  ];

  let lastErrorText = '';
  let lastStatus = 500;

  for (const activeModel of modelsChain) {
    const isThinkingModel = /gemini-4|deepseek-v4|deepseek-r1/i.test(activeModel);
    const effectiveMaxTokens = isThinkingModel ? Math.max(maxTokens, 12000) : maxTokens;
    const tStart = Date.now();

    const makeReq = async ({ includeTemp, includeResponseFormat }) => {
      const body = {
        model: activeModel,
        messages,
        max_tokens: effectiveMaxTokens,
      };
      if (includeTemp) {
        body.temperature = activeModel.toLowerCase().includes('kimi') ? 1 : 0.35;
        if (/gemini-4|deepseek-v4/i.test(activeModel)) {
          body.reasoning_effort = 'low';
        }
      }
      if (includeResponseFormat && jsonMode) {
        body.response_format = { type: 'json_object' };
      }

      return fetch(`${effectiveBaseUrl}/chat/completions`, {
        method: 'POST',
        headers,
        body: JSON.stringify(body),
        signal: AbortSignal.timeout(timeoutMs),
      });
    };

    try {
      let res = await makeReq({ includeTemp: true, includeResponseFormat: jsonMode });
      if (res.status === 400) {
        res = await makeReq({ includeTemp: false, includeResponseFormat: false });
      }

      if (res.ok) {
        const data = await res.json();
        const content = data?.choices?.[0]?.message?.content;
        if (content) {
          console.log(`⚡ AI [${activeModel}] ответил за ${Date.now() - tStart} мс`);
          return content;
        }
        lastErrorText = 'Empty AI content';
      } else {
        lastStatus = res.status;
        lastErrorText = await res.text();
      }
    } catch (err) {
      lastStatus = 504;
      lastErrorText = err.name === 'TimeoutError' ? `Timeout ${timeoutMs}ms` : err.message;
      console.warn(`⚠️ AI [${activeModel}] ошибка/таймаут (${lastErrorText}), пробуем фолбэк...`);
      if (modelsChain.length > 1) continue;
      break;
    }

    // On 429 rate-limit, 404, 502/503/504 or empty content, automatically try next model in fallback chain!
    if ((lastStatus === 429 || lastStatus === 404 || lastStatus >= 500) && modelsChain.length > 1) {
      console.warn(`Model ${activeModel} returned ${lastStatus}, trying fallback model...`);
      continue;
    }
    break;
  }

  const safeErr = String(lastErrorText || '')
    .replace(/sk-[A-Za-z0-9\-_]+/g, '[REDACTED]')
    .slice(0, 300);
  throw new Error(`AI API Error (${lastStatus}): ${safeErr}`);
}

function assignCleanBlockIds(blocks = []) {
  return blocks
    .filter((b) => b && b.type)
    .map((b, idx) => ({
      ...b,
      id: `b_${idx + 1}`,
    }));
}

async function analyzeUploadedTitlePage({ titleFilePath, originalName = '', userFields = {} }) {
  if (!titleFilePath || !fs.existsSync(titleFilePath)) {
    return { mode: 'none', replacements: [], extractedTitleData: {} };
  }

  const ext = path.extname(originalName || titleFilePath).toLowerCase();
  const cfg = getAiConfig();

  if (ext === '.docx') {
    const rawDocxText = (await extractTextFromDocx(titleFilePath)).slice(0, 3500);
    const lines = rawDocxText
      .split('\n')
      .map((l) => l.trim())
      .filter(Boolean);

    const heuristicReplacements = [];
    const placeholderMap = [
      { keys: ['{{FIO}}', '[ФИО]', '<ФИО>'], val: userFields.studentName },
      { keys: ['{{GROUP}}', '[ГРУППА]', '<ГРУППА>'], val: userFields.studentGroup },
      { keys: ['{{TOPIC}}', '[ТЕМА]', '<ТЕМА>'], val: userFields.topic },
      { keys: ['{{SUBJECT}}', '[ДИСЦИПЛИНА]'], val: userFields.subject },
    ];
    for (const p of placeholderMap) {
      if (!p.val) continue;
      for (const k of p.keys) {
        if (rawDocxText.includes(k)) {
          heuristicReplacements.push({ find: k, replace: p.val });
        }
      }
    }

    for (let i = 0; i < Math.min(lines.length, 30); i++) {
      const line = lines[i];
      if (userFields.studentGroup && /(?:групп[аы]|гр\.?)\s+([А-Яа-яA-Za-z0-9\-_]+)/i.test(line)) {
        const m = line.match(/(?:групп[аы]|гр\.?)\s+([А-Яа-яA-Za-z0-9\-_]+)/i);
        if (m && m[1]) {
          heuristicReplacements.push({ find: m[1], replace: userFields.studentGroup });
        }
      }
      if (userFields.topic && /^на\s+тему\s*:?$/i.test(line) && lines[i + 1]) {
        heuristicReplacements.push({ find: lines[i + 1], replace: userFields.topic });
      } else if (userFields.topic && /^на\s+тему\s*:\s*(.+)$/i.test(line)) {
        const m = line.match(/^на\s+тему\s*:\s*(.+)$/i);
        if (m && m[1]) {
          heuristicReplacements.push({ find: m[1].trim(), replace: userFields.topic });
        }
      } else if (userFields.topic && /^тема\s*:\s*(.+)$/i.test(line)) {
        const m = line.match(/^тема\s*:\s*(.+)$/i);
        if (m && m[1]) {
          heuristicReplacements.push({
            find: m[1],
            replace: `«${userFields.topic.replace(/^[«"]|[»"]$/g, '')}»`,
          });
        }
      }
      if (userFields.subject && /^дисциплина\s*:?$/i.test(line) && lines[i + 1]) {
        heuristicReplacements.push({
          find: lines[i + 1],
          replace: `«${userFields.subject.replace(/^[«"]|[»"]$/g, '')}»`,
        });
      }
      if (
        userFields.workType &&
        /(?:лабораторная|лаболаторная|практическая)\s+работа/i.test(line)
      ) {
        heuristicReplacements.push({ find: line, replace: userFields.workType });
      }
    }

    if (isRealApiKeyConfigured()) {
      try {
        const aiRaw = await callChatCompletion({
          model: cfg.textModel,
          maxTokens: 1200,
          messages: [
            {
              role: 'system',
              content:
                'Ты анализируешь текст титульного листа Word (.docx) студента. Найди ТОЧНЫЕ старые значения на титульном листе (ФИО студента, группу, тему, дисциплину, номер работы, преподавателя) и сопоставь с новыми данными. Верни СТРОГО JSON: {"replacements":[{"find":"старая строка","replace":"новая строка"}], "detectedSubject":"дисциплина"}',
            },
            {
              role: 'user',
              content: `Текст титульника:\n${lines.slice(0, 28).join('\n')}\n\nНовые данные:\nФИО: ${
                userFields.studentName || ''
              }\nГруппа: ${userFields.studentGroup || ''}\nТема: ${
                userFields.topic || ''
              }\nДисциплина: ${userFields.subject || ''}\nРабота: ${
                userFields.workType || ''
              }\nПреподаватель: ${userFields.teacherName || ''}`,
            },
          ],
        });
        const parsed = extractJsonFromText(aiRaw);
        const aiReps = Array.isArray(parsed.replacements) ? parsed.replacements : [];
        return {
          mode: 'docx',
          replacements: [...aiReps, ...heuristicReplacements],
          extractedTitleData: {
            subject: userFields.subject || parsed.detectedSubject || '',
          },
        };
      } catch (err) {
        console.warn('AI docx title analysis fallback:', err.message);
      }
    }

    return {
      mode: 'docx',
      replacements: heuristicReplacements,
      extractedTitleData: {},
    };
  }

  if (['.png', '.jpg', '.jpeg', '.webp'].includes(ext) && isRealApiKeyConfigured()) {
    try {
      const dataUrl = fileToDataUrl(titleFilePath);
      const raw = await callChatCompletion({
        model: cfg.visionModel,
        maxTokens: 1500,
        useVisionEndpoint: true,
        messages: [
          {
            role: 'system',
            content:
              'Считай реквизиты учебного заведения со скриншота титульного листа. Верни СТРОГО JSON: {"ministry":"...","orgPrefix":"...","university":"...","faculty":"...","department":"...","subject":"...","workType":"...","studentRoleLabel":"Обучающийся группы","teacherName":"...","city":"..."}',
          },
          {
            role: 'user',
            content: [
              { type: 'text', text: 'Извлеки структуру этого титульного листа:' },
              { type: 'image_url', image_url: { url: dataUrl } },
            ],
          },
        ],
      });
      const extracted = extractJsonFromText(raw);
      return {
        mode: 'image',
        replacements: [],
        extractedTitleData: extracted || {},
      };
    } catch (err) {
      console.warn('Vision title extraction warning:', err.message);
    }
  }

  return { mode: 'none', replacements: [], extractedTitleData: {} };
}

async function extractQuestionsFromImage(imagePath) {
  const cfg = getAiConfig();
  if (!isRealApiKeyConfigured() && cfg.allowDemoFallback) {
    return [
      "10. Что означает статус Deferred (Won't Fix)? Кто обычно принимает такое решение?",
      '18. Как в xUnit проверить, что метод выбрасывает ожидаемое исключение?',
      '35. Чем Stub отличается от Mock?',
    ];
  }

  const dataUrl = fileToDataUrl(imagePath);
  const content = await callChatCompletion({
    model: cfg.visionModel,
    maxTokens: 3000,
    jsonMode: false,
    useVisionEndpoint: true,
    messages: [
      {
        role: 'system',
        content:
          'Распознай со снимка список учебных вопросов или экзаменационных билетов. Сохраняй заголовки "Билет 1" (если есть) и исходные номера вопросов. Верни только чистый список построчно.',
      },
      {
        role: 'user',
        content: [
          { type: 'text', text: 'Выпиши все вопросы с этого изображения:' },
          { type: 'image_url', image_url: { url: dataUrl } },
        ],
      },
    ],
  });

  return content
    .split('\n')
    .map((l) => l.trim())
    .filter(Boolean);
}

/**
 * Rich Demo Report Builder (used ONLY when AI_API_KEY is not set yet)
 * Builds genuine multi-section academic blocks with explanations, GOST tables, embedded img_1..N, and code!
 */
function buildRichDemoReportBlocks({
  titleData,
  preprocessedImages = [],
  taskText = '',
  reportVolume = 'medium',
  tableRequests = [],
  sourcesContext = '',
}) {
  const topic = titleData?.topic || 'Работа с файлами';
  const subject = titleData?.subject || 'Системное программирование';
  const blocks = [];

  blocks.push({
    type: 'paragraph',
    label: 'Цель работы:',
    text: `Приобрести практические навыки и изучить методы программной реализации по теме «${topic}» в рамках курса «${subject}», выполнить отладку алгоритмов и верификацию результатов работы программы.`,
  });

  if (taskText) {
    blocks.push({ type: 'heading', level: 1, text: '1. Постановка задачи' });
    blocks.push({ type: 'paragraph', text: taskText });
  }

  let secNum = taskText ? 2 : 1;

  if (reportVolume !== 'short') {
    blocks.push({
      type: 'heading',
      level: 1,
      text: `${secNum}. Теоретические сведения и описание методики`,
    });
    secNum += 1;
    blocks.push({
      type: 'paragraph',
      text: `При решении прикладных задач по теме «${topic}» ключевое значение имеет выбор корректного режима доступа к данным и контроль целостности буферов ввода-вывода. Стандартная библиотека предоставляет как форматированный текстовый ввод-вывод для человекочитаемых данных, так и блочный бинарный обмен фиксированными структурами с произвольным позиционированием указателя потока.`,
    });
  }

  // Generate requested GOST Table(s) according to user's chosen category & description!
  const effectiveTables = Array.isArray(tableRequests) ? tableRequests.filter((t) => t && (t.enabled !== false)) : [];
  for (const reqTable of effectiveTables) {
    const cat = reqTable.category || 'comparison';
    const desc = reqTable.description || `Анализ параметров по теме «${topic}»`;

    if (cat === 'test_results') {
      blocks.push({
        type: 'table',
        category: cat,
        caption: desc,
        headers: ['№ теста', 'Проверяемый сценарий', 'Входные данные', 'Фактический результат'],
        rows: [
          ['1', 'Запись и суммирование массива', '10 целых чисел: 1..9, 1', 'Файл создан, Result = 46'],
          ['2', 'Добавление структур в бинарный файл', '2 записи struct Book', 'Записано 2 объекта без ошибок'],
          ['3', 'Произвольный доступ и модификация (fseek)', 'Индекс записи №1', 'Поля записи №1 успешно перезаписаны'],
          ['4', 'Поиск количества книг по автору', 'Автор: "hh"', 'Найдено совпадений: 1'],
        ],
      });
    } else if (cat === 'parameters') {
      blocks.push({
        type: 'table',
        category: cat,
        caption: desc,
        headers: ['Функция / структура', 'Сигнатура / поля', 'Назначение в программе'],
        rows: [
          ['fopen_s', 'errno_t fopen_s(FILE** pFile, const char* name, const char* mode)', 'Безопасное открытие текстового или бинарного потока'],
          ['fwrite / fread', 'size_t fwrite(const void* ptr, size_t size, size_t count, FILE* s)', 'Поблочная запись и чтение массива структур в бинарном режиме'],
          ['fseek / ftell', 'int fseek(FILE* stream, long offset, int origin)', 'Произвольное смещение указателя к нужной записи по её номеру'],
          ['struct Book', 'Aut[50], title[50], Publ[50], year_book', 'Хранение карточки книги фиксированной длины'],
        ],
      });
    } else {
      blocks.push({
        type: 'table',
        category: cat,
        caption: desc,
        headers: ['Критерий сравнения', 'Текстовый файл ("w" / "r")', 'Бинарный файл ("wb" / "r+b")'],
        rows: [
          ['Формат хранения', 'Символьное представление ASCII/UTF-8', 'Побайтовый образ структуры в памяти'],
          ['Читаемость в блокноте', 'Полностью читаемый текст и числа', 'Служебные байты выравнивания буфера'],
          ['Произвольный доступ по индексу', 'Затруднён из-за переменной длины строк', 'Мгновенный переход через fseek(n * sizeof(T))'],
          ['Основные функции', 'fprintf, fscanf_s, fgets', 'fwrite, fread, fseek, ftell'],
        ],
      });
    }
  }

  blocks.push({
    type: 'heading',
    level: 1,
    text: `${secNum}. Ход выполнения работы`,
  });
  secNum += 1;

  if (preprocessedImages.length > 0) {
    preprocessedImages.forEach((img, idx) => {
      const userHint = img.comment || `Этап практической проверки №${idx + 1}`;
      blocks.push({
        type: 'paragraph',
        text: `На шаге №${idx + 1} была выполнена компиляция проекта и проверка работы модуля («${userHint}»). В процессе выполнения контролировалась корректность создания файлового дескриптора, запись пользовательского ввода и соответствие выходных данных условию варианта.`,
      });
      blocks.push({
        type: 'image_insert',
        file: img.fileId,
        caption: userHint,
      });
    });
  } else {
    blocks.push({
      type: 'paragraph',
      text: `В соответствии с поставленным заданием была спроектирована структура модулей программы, реализованы алгоритмы ввода, обработки и сохранения данных, а также проверены граничные случаи при работе с файловыми потоками.`,
    });
  }

  if (sourcesContext || /массив|структур|файл|код|програм/i.test(taskText + topic)) {
    blocks.push({
      type: 'heading',
      level: 1,
      text: `${secNum}. Листинг кода`,
    });
    const cleanCode = sourcesContext
      ? sourcesContext.replace(/^===.*?===\n/gm, '').trim().slice(0, 3500)
      : `#include <stdio.h>\n#include <locale.h>\n\nint main(void) {\n    setlocale(LC_ALL, "");\n    FILE *f = NULL;\n    int mas[10], sum = 0;\n    if (fopen_s(&f, "mas1.txt", "w") == 0) {\n        for (int i = 0; i < 10; i++) {\n            scanf_s("%d", &mas[i]);\n            sum += mas[i];\n            fprintf(f, "%d ", mas[i]);\n        }\n        fprintf(f, "Result %d\\n", sum);\n        fclose(f);\n    }\n    return 0;\n}`;
    blocks.push({
      type: 'code_block',
      title: 'Реализация программного модуля:',
      language: 'c',
      code: cleanCode,
    });
  }

  blocks.push({
    type: 'paragraph',
    label: 'Вывод:',
    text: `В результате выполнения работы по теме «${topic}» были освоены механизмы организации стандартного последовательного и произвольного доступа к файлам. Разработанные программы протестированы на контрольных наборах данных, все поставленные задачи выполнены в полном объёме.`,
  });

  return assignCleanBlockIds(blocks);
}

/**
 * Determines whether a report should contain programming code listings (`code_block`).
 * Prevents AI from hallucinating random code inside essays (рефераты), design, economics, history, etc.!
 */
function shouldAllowCodeBlocks({ titleData = {}, taskText = '', sourcesContext = '', includeCodeMode = 'auto' }) {
  if (includeCodeMode === 'yes') return true;
  if (includeCodeMode === 'no') return false;

  const combined = `${titleData.subject || ''} ${titleData.topic || ''} ${titleData.workType || ''} ${taskText || ''}`.toLowerCase();
  const hasExplicitProgrammingSignal =
    /(?:программир|программирован|листинг|c\+\+|c#|python|питон|java\b|javascript|typescript|sql\b|html\b|css\b|php\b|pascal|delphi|arduino|ардуино|массив|функци[яией]\s+(?:программ|модул|в\s+коде|языка)|структур[аы]\s+данных|баз[аы]\s+данных|скрипт|компил|visual\s*studio|бэкэнд|фронтенд|язык[еа]?\s+си\b|на\s+с\+\+|на\s+с#|на\s+python|разработать\s+программ|написать\s+программ|бинарн\w+\s+поиск|сортировк)/i.test(
      combined
    );

  // If user attached an explicit source-code file (not an old sample report!)
  const hasAttachedCodeFile = /=== ИСТОЧНИК ФАЙЛ \([^)]*\.(?:c|cpp|h|py|cs|java|js|ts|sql|php|pas)\)/i.test(
    sourcesContext || ''
  );

  // If workType is explicitly a humanities/general "Реферат / Эссе / Доклад" without explicit programming keywords -> NO CODE!
  if (/реферат|эссе|доклад/i.test(titleData.workType || '') && !hasExplicitProgrammingSignal && !hasAttachedCodeFile) {
    return false;
  }

  return hasExplicitProgrammingSignal || hasAttachedCodeFile;
}

/**
 * Removes stray code_block items and empty "Листинг кода" headings when code is forbidden
 */
function stripUnwantedCodeBlocks(blocks = []) {
  const filtered = [];
  for (let i = 0; i < blocks.length; i++) {
    const b = blocks[i];
    if (!b) continue;
    if (b.type === 'code_block') continue;
    if (
      b.type === 'heading' &&
      /листинг|программн\w*\s+код|исходн\w*\s+код/i.test(b.text || '')
    ) {
      continue;
    }
    filtered.push(b);
  }
  return assignCleanBlockIds(filtered);
}

/**
 * Step 2 of Pipeline: Calls Gemini / Kimi with STATIC GOST system prompt (Context Caching!) + compressed 1280px JPEGs + table requests
 */
async function generateReport({
  titleData = {},
  preprocessedImages = [],
  taskText = '',
  reportVolume = 'medium',
  includeCodeMode = 'auto',
  tableRequests = [],
  sourcesContext = '',
}) {
  const cfg = getAiConfig();
  if (!isRealApiKeyConfigured()) {
    if (cfg.allowDemoFallback) {
      return {
        isDemo: true,
        reportData: {
          detectedSubject: titleData.subject || 'Системное программирование',
          detectedTopic: titleData.topic || 'Работа с файлами',
          blocks: buildRichDemoReportBlocks({
            titleData,
            preprocessedImages,
            taskText,
            reportVolume,
            tableRequests,
            sourcesContext,
          }),
        },
      };
    }
    throw new Error('AI_API_KEY не настроен на сервере.');
  }

  const volumeSpec =
    reportVolume === 'short'
      ? 'КРАТКИЙ ОБЪЁМ (~800–1300 слов): чёткая Цель работы, Задания, пояснения к каждому скриншоту (1 абзац перед каждым рисунком), запрошенные таблицы, Листинг кода (если есть код) и ёмкий Вывод.'
      : reportVolume === 'large'
      ? 'БОЛЬШОЙ ОБЪЁМ (~2800–4500 слов): развёрнутая Теоретическая часть на 5–7 абзацев с классификацией и методикой, глубокий пошаговый разбор каждого этапа и каждого скриншота, подробные таблицы, полный Листинг кода с разбором функций и обстоятельный Вывод.'
      : 'СРЕДНИЙ ОБЪЁМ (~1500–2500 слов): Цель работы, Задания, Теоретическая часть (2–3 абзаца), подробный Ход выполнения работы с анализом каждого скриншота, запрошенные таблицы, Листинг кода и Вывод.';

  const activeTables = (Array.isArray(tableRequests) ? tableRequests : []).filter(
    (t) => t && t.enabled !== false && (t.description || t.category)
  );
  const placementLabels = {
    auto: 'Определи идеальное место вставки автоматически по смыслу и контексту темы',
    theory: 'Размести в начале отчёта (в разделе Постановки задачи / Теоретических основ)',
    practice: 'Размести в середине отчёта (внутри раздела Хода выполнения работы / Расчётов)',
    testing: 'Размести после этапов выполнения работы (в блоке проверки результатов / перед выводом)',
  };
  const tablesInstruction =
    activeTables.length > 0
      ? `\nОБЯЗАТЕЛЬНЫЕ ТАБЛИЦЫ ПО ТРЕБОВАНИЮ ПОЛЬЗОВАТЕЛЯ:\n` +
        activeTables
          .map(
            (t, idx) =>
              `${idx + 1}) Категория: ${
                TABLE_CATEGORIES[t.category] || t.category
              }. Содержание таблицы: «${
                t.description || 'Ключевые данные по теме отчёта'
              }». Место вставки: ${placementLabels[t.placement || 'auto'] || placementLabels.auto}.`
          )
          .join('\n')
      : '\nТаблицы: добавляй блок "table" в контекстно подходящий раздел, если это органично улучшает раскрытие темы и задания.';

  const imagesManifest =
    preprocessedImages.length > 0
      ? `\nПРИКРЕПЛЁННЫЕ СКРИНШОТЫ (${preprocessedImages.length} шт. — используй точные имена file в блоках "image_insert"):\n` +
        preprocessedImages
          .map(
            (img) =>
              `- file: "${img.fileId}"${
                img.comment ? ` (комментарий пользователя: ${img.comment})` : ''
              }`
          )
          .join('\n')
      : '\nСкриншоты не прикреплены — не создавай блоки "image_insert", опиши ход выполнения текстово/таблицами/кодом.';

  const sourceManifest = sourcesContext
    ? `\nМЕТОДИЧКА / ИСХОДНИКИ КОДА / ИСТОЧНИКИ ПОЛЬЗОВАТЕЛЯ:\n${sourcesContext.slice(0, 16000)}`
    : '\nМетодичка не прикреплена — опирайся на академическую программу курса по указанной дисциплине и теме.';

  const allowCode = shouldAllowCodeBlocks({
    titleData,
    taskText,
    sourcesContext,
    includeCodeMode,
  });

  const codePolicyText = allowCode
    ? 'РЕЖИМ ПРОГРАММНОГО КОДА: РАЗРЕШЁН (добавляй рабочие блоки "code_block" по заданиям программирования).'
    : 'РЕЖИМ ПРОГРАММНОГО КОДА: ЗАПРЕЩЕНО! Это работа/реферат БЕЗ программирования — КАТЕГОРИЧЕСКИ НЕ создавай ни одного блока "code_block", НЕ пиши программный код и НЕ делай раздел «Листинг кода»!';

  const userPromptText = `ВВОДНЫЕ ДАННЫЕ ОТЧЁТА:
Дисциплина: ${titleData.subject || 'Определи по заданию'}
Вид работы: ${titleData.workType || 'Лабораторная работа'}
Тема работы: ${titleData.topic || 'Определи по заданию'}
Требуемый объём: ${volumeSpec}
${codePolicyText}

ЗАДАНИЕ ОТ СТУДЕНТА:
${taskText || 'Выполнить и оформить работу по указанной теме и материалам.'}
${tablesInstruction}
${imagesManifest}
${sourceManifest}`;

  // Hybrid routing: if screenshots exist -> Vision model (Kimi K2.5); if pure text/tables/code -> textModel!
  const modelToUse = preprocessedImages.length > 0 ? cfg.visionModel : cfg.textModel;
  const userMessageContent =
    preprocessedImages.length > 0
      ? [
          { type: 'text', text: userPromptText },
          ...preprocessedImages.flatMap((img) => [
            {
              type: 'text',
              text: `Изображение "${img.fileId}"${img.comment ? ` (${img.comment})` : ''}:`,
            },
            { type: 'image_url', image_url: { url: fileToDataUrl(img.filePath) } },
          ]),
        ]
      : userPromptText;

  const raw = await callChatCompletion({
    model: modelToUse,
    maxTokens: 6500,
    jsonMode: true,
    useVisionEndpoint: preprocessedImages.length > 0,
    messages: [
      {
        role: 'system',
        content: STATIC_GOST_REPORT_SYSTEM_PROMPT,
      },
      {
        role: 'user',
        content: userMessageContent,
      },
    ],
  });

  const parsed = extractJsonFromText(raw);
  let blocks = assignCleanBlockIds(Array.isArray(parsed.blocks) ? parsed.blocks : []);
  if (!allowCode) {
    blocks = stripUnwantedCodeBlocks(blocks);
  }

  return {
    isDemo: false,
    reportData: {
      detectedSubject: parsed.detectedSubject || titleData.subject || '',
      detectedTopic: parsed.detectedTopic || titleData.topic || '',
      blocks,
    },
  };
}

/**
 * Cheap JSON Revision Engine (~0.1-0.3 RUB per edit!):
 * Edits either a single targeted block/section OR the full blocks[] array without re-uploading heavy vision images!
 */
async function reviseReportBlocks({
  reportData,
  targetBlockId = 'all',
  instruction = '',
  tableRequest = null,
  availableImageIds = [],
}) {
  const currentBlocks = assignCleanBlockIds(reportData?.blocks || []);
  const cfg = getAiConfig();

  const extraTablePrompt =
    tableRequest && (tableRequest.description || tableRequest.category)
      ? `\nДополнительно пользователь просит добавить/обновить таблицу категории «${
          TABLE_CATEGORIES[tableRequest.category] || tableRequest.category
        }»: «${tableRequest.description || 'по теме раздела'}».`
      : '';

  if (!isRealApiKeyConfigured()) {
    if (!cfg.allowDemoFallback) {
      throw new Error('AI_API_KEY не настроен на сервере.');
    }
    // Smart demo revision so user can test revisions locally even before pasting API key!
    const updated = [...currentBlocks];
    if (tableRequest && (tableRequest.description || tableRequest.category)) {
      updated.splice(Math.max(1, updated.length - 1), 0, {
        type: 'table',
        category: tableRequest.category || 'comparison',
        caption: tableRequest.description || 'Дополнительная таблица по запросу',
        headers: ['Параметр / Элемент', 'Значение / Описание', 'Примечание'],
        rows: [
          ['Параметр 1', 'Обновлено согласно правке пользователя', 'Проверено'],
          ['Параметр 2', instruction.slice(0, 80) || 'Расчётное значение', 'Соответствует ГОСТ'],
        ],
      });
    } else if (targetBlockId !== 'all') {
      const idx = updated.findIndex((b) => b.id === targetBlockId);
      if (idx !== -1 && updated[idx].text) {
        updated[idx] = {
          ...updated[idx],
          text: `${updated[idx].text}\n\nДополнение по правке: ${instruction}.`,
        };
      }
    } else {
      const conclIdx = updated.findIndex((b) => /вывод/i.test(b.label || b.text || ''));
      const targetIdx = conclIdx !== -1 ? conclIdx : updated.length - 1;
      if (targetIdx >= 0 && updated[targetIdx]) {
        updated[targetIdx] = {
          ...updated[targetIdx],
          text: `${updated[targetIdx].text || ''}\n(Учтена правка: ${instruction})`.trim(),
        };
      }
    }

    return {
      isDemo: true,
      changeSummary: 'Правка успешно внесена в структуру отчёта (демо-режим).',
      reportData: {
        ...reportData,
        blocks: assignCleanBlockIds(updated),
      },
    };
  }

  // Targeted single-section edit (super fast & ~0.1 RUB!) when targetBlockId points to a specific block
  if (targetBlockId && targetBlockId !== 'all') {
    const idx = currentBlocks.findIndex((b) => b.id === targetBlockId);
    if (idx !== -1) {
      // Capture section slice: if target is a heading, include blocks until next heading of same/higher level
      let endIdx = idx + 1;
      if (currentBlocks[idx].type === 'heading') {
        const baseLvl = Number(currentBlocks[idx].level) || 1;
        while (
          endIdx < currentBlocks.length &&
          !(
            currentBlocks[endIdx].type === 'heading' &&
            (Number(currentBlocks[endIdx].level) || 1) <= baseLvl
          )
        ) {
          endIdx += 1;
        }
      }
      const sectionSlice = currentBlocks.slice(idx, endIdx);

      const raw = await callChatCompletion({
        model: cfg.textModel,
        maxTokens: 3200,
        jsonMode: true,
        messages: [
          {
            role: 'system',
            content: STATIC_REVISION_SYSTEM_PROMPT,
          },
          {
            role: 'user',
            content: `Тема отчёта: «${reportData.detectedTopic || ''}» (${
              reportData.detectedSubject || ''
            }).
Редактируемый фрагмент блоков JSON (переработай ТОЛЬКО этот фрагмент и верни обновлённые блоки этого фрагмента в поле "blocks"):
${JSON.stringify(sectionSlice, null, 2)}

Доступные файлы скриншотов в проекте: ${JSON.stringify(availableImageIds)}
Требование студента по правке: «${instruction}»${extraTablePrompt}`,
          },
        ],
      });

      const parsed = extractJsonFromText(raw);
      const replacementSlice = Array.isArray(parsed.blocks) ? parsed.blocks : sectionSlice;
      const mergedBlocks = [
        ...currentBlocks.slice(0, idx),
        ...replacementSlice,
        ...currentBlocks.slice(endIdx),
      ];

      return {
        isDemo: false,
        changeSummary: parsed.changeSummary || 'Раздел успешно обновлён.',
        reportData: {
          ...reportData,
          blocks: assignCleanBlockIds(mergedBlocks),
        },
      };
    }
  }

  // Full report JSON edit
  const raw = await callChatCompletion({
    model: cfg.textModel,
    maxTokens: 6000,
    jsonMode: true,
    messages: [
      {
        role: 'system',
        content: STATIC_REVISION_SYSTEM_PROMPT,
      },
      {
        role: 'user',
        content: `Текущий JSON блоков всего отчёта по теме «${reportData.detectedTopic || ''}»:
${JSON.stringify(currentBlocks, null, 2)}

Доступные скриншоты: ${JSON.stringify(availableImageIds)}
Требование студента по правке: «${instruction}»${extraTablePrompt}`,
      },
    ],
  });

  const parsed = extractJsonFromText(raw);
  const newBlocks = Array.isArray(parsed.blocks) && parsed.blocks.length > 0
    ? parsed.blocks
    : currentBlocks;

  return {
    isDemo: false,
    changeSummary: parsed.changeSummary || 'Отчёт обновлён по вашему запросу.',
    reportData: {
      ...reportData,
      blocks: assignCleanBlockIds(newBlocks),
    },
  };
}

function buildDemoGroupedTickets(parsedInput, subject, answerVolume) {
  const { hasExplicitTickets, questions } = parsedInput;
  const makeAns = (q) => {
    if (answerVolume === 'short') {
      return `Ключевое понятие курса «${subject || 'Дисциплина'}», определяющее порядок работы и критерии корректности для вопроса «${q}». На практике применяется для повышения надёжности, изоляции компонентов и устранения типовых ошибок.`;
    }
    if (answerVolume === 'large') {
      return `В рамках дисциплины «${subject || 'Дисциплина'}» данный вопрос имеет фундаментальное значение.\n- **Сущность и назначение:** обеспечивает строгую формализацию требований и предсказуемость поведения системы.\n- **Практическая реализация:** включает выделение изолированных слоёв и соблюдение отраслевых стандартов.`;
    }
    return `Представляет собой базовый механизм дисциплины «${subject || 'Дисциплина'}» по теме «${q}», обеспечивающий структурированность и проверяемость прикладных решений.`;
  };

  if (hasExplicitTickets) {
    const map = new Map();
    for (const q of questions) {
      const key = q.ticketBlock || 'Билет 1';
      if (!map.has(key)) map.set(key, []);
      map.get(key).push({ label: q.label, question: q.question, answer: makeAns(q.question) });
    }
    return Array.from(map.entries()).map(([blockTitle, items]) => ({ blockTitle, items }));
  }

  const blocks = [];
  const chunkSize = Math.max(
    3,
    Math.ceil(questions.length / Math.min(4, Math.ceil(questions.length / 4) || 1))
  );
  for (let i = 0; i < questions.length; i += chunkSize) {
    const slice = questions.slice(i, i + chunkSize);
    blocks.push({
      blockTitle: `Тема ${blocks.length + 1}. Смысловой блок №${blocks.length + 1}`,
      items: slice.map((q) => ({
        label: q.label,
        question: q.question,
        answer: makeAns(q.question),
      })),
    });
  }
  return blocks;
}

async function generateTicketAnswers({
  subject,
  rawQuestionsText,
  answerVolume = 'short',
  sourcesContext = '',
}) {
  const parsedInput = parseStructuredQuestionsInput(rawQuestionsText);
  if (parsedInput.questions.length === 0) {
    throw new Error('Список вопросов пуст.');
  }

  const cfg = getAiConfig();
  if (!isRealApiKeyConfigured()) {
    if (cfg.allowDemoFallback) {
      return {
        isDemo: true,
        totalQuestions: parsedInput.questions.length,
        blocks: buildDemoGroupedTickets(parsedInput, subject, answerVolume),
      };
    }
    throw new Error('AI_API_KEY не настроен на сервере.');
  }

  const volumePrompt =
    answerVolume === 'short'
      ? 'ОБЪЁМ ОТВЕТОВ: КРАТКИЙ И ТОЧНЫЙ (1–3 предложения строго по сути, без воды, с точными конструкциями кода/терминами).'
      : answerVolume === 'large'
      ? 'ОБЪЁМ ОТВЕТОВ: БОЛЬШОЙ И РАЗВЁРНУТЫЙ (3–4 содержательных абзаца с определением, списками и примером).'
      : 'ОБЪЁМ ОТВЕТОВ: СРЕДНИЙ (1–2 абзаца: определение, ключевые пункты и пример).';

  const batchSize = 10;
  const batches = [];
  for (let i = 0; i < parsedInput.questions.length; i += batchSize) {
    batches.push(parsedInput.questions.slice(i, i + batchSize));
  }

  const answersById = new Map();
  const concurrency = 3;

  const sourcePromptBlock = sourcesContext
    ? `\n\nИСТОЧНИКИ ДАННЫХ ПОЛЬЗОВАТЕЛЯ И ИНТЕРНЕТА (приоритетно бери ответы отсюда, а недостающее — из знаний курса):\n${sourcesContext.slice(
        0,
        36000
      )}`
    : '';

  for (let i = 0; i < batches.length; i += concurrency) {
    const active = batches.slice(i, i + concurrency);
    await Promise.all(
      active.map(async (batch) => {
        const qListText = batch.map((q) => `[ID=${q.id}] ${q.label} ${q.question}`).join('\n');

        const raw = await callChatCompletion({
          model: cfg.textModel,
          maxTokens: 4500,
          jsonMode: true,
          messages: [
            {
              role: 'system',
              content: `Ты опытный преподаватель по дисциплине «${
                subject || 'Учебная дисциплина'
              }». ${volumePrompt}
Не пиши слово "Ответ:" в начале текста. Не используй LaTeX со знаками $, пиши код в обратных кавычках \`Assert.Throws<T>()\` и формулы обычным Unicode.${sourcePromptBlock}
Верни СТРОГО JSON: {"answers": [{"id": 1, "answer": "текст ответа..."}]}`,
            },
            {
              role: 'user',
              content: `Дай точные ответы на вопросы:\n${qListText}`,
            },
          ],
        });

        try {
          const parsed = extractJsonFromText(raw);
          const arr = Array.isArray(parsed) ? parsed : parsed.answers || [];
          batch.forEach((q, idx) => {
            const match = arr.find((a) => Number(a.id) === q.id) || arr[idx];
            answersById.set(q.id, match?.answer || 'Ответ сформирован по материалам курса.');
          });
        } catch {
          batch.forEach((q) => answersById.set(q.id, raw));
        }
      })
    );
  }

  if (parsedInput.hasExplicitTickets) {
    const ticketMap = new Map();
    for (const q of parsedInput.questions) {
      const bTitle = q.ticketBlock || 'Вопросы';
      if (!ticketMap.has(bTitle)) ticketMap.set(bTitle, []);
      ticketMap.get(bTitle).push({
        label: q.label,
        question: q.question,
        answer: answersById.get(q.id) || '',
      });
    }
    return {
      isDemo: false,
      totalQuestions: parsedInput.questions.length,
      blocks: Array.from(ticketMap.entries()).map(([blockTitle, items]) => ({
        blockTitle,
        items,
      })),
    };
  }

  let blocks = [];
  if (parsedInput.questions.length >= 4) {
    try {
      const compactQuestions = parsedInput.questions.map((q) => `${q.id}: ${q.question}`).join('\n');
      const groupRaw = await callChatCompletion({
        model: cfg.textModel,
        maxTokens: 1800,
        jsonMode: true,
        messages: [
          {
            role: 'system',
            content: `Раздели список учебных вопросов по дисциплине «${
              subject || 'Курс'
            }» на смысловые тематические блоки (от 2 до 6 блоков). Каждый ID должен войти ровно в один блок. Верни СТРОГО JSON: {"blocks": [{"blockTitle": "Тема 1. Название темы", "ids": [1, 2]}]}`,
          },
          { role: 'user', content: compactQuestions },
        ],
      });

      const gp = extractJsonFromText(groupRaw);
      const rawBlocks = Array.isArray(gp.blocks) ? gp.blocks : [];
      const usedIds = new Set();

      for (const rb of rawBlocks) {
        const ids = Array.isArray(rb.ids) ? rb.ids.map(Number) : [];
        const items = [];
        for (const id of ids) {
          if (usedIds.has(id)) continue;
          const qObj = parsedInput.questions.find((q) => q.id === id);
          if (qObj) {
            usedIds.add(id);
            items.push({
              label: qObj.label,
              question: qObj.question,
              answer: answersById.get(id) || '',
            });
          }
        }
        if (items.length > 0) {
          blocks.push({
            blockTitle: rb.blockTitle || `Раздел ${blocks.length + 1}`,
            items,
          });
        }
      }

      const leftover = parsedInput.questions.filter((q) => !usedIds.has(q.id));
      if (leftover.length > 0) {
        blocks.push({
          blockTitle: blocks.length > 0 ? 'Дополнительные вопросы курса' : '',
          items: leftover.map((q) => ({
            label: q.label,
            question: q.question,
            answer: answersById.get(q.id) || '',
          })),
        });
      }
    } catch (err) {
      console.warn('Thematic grouping fallback:', err.message);
    }
  }

  if (blocks.length === 0) {
    blocks = [
      {
        blockTitle: '',
        items: parsedInput.questions.map((q) => ({
          label: q.label,
          question: q.question,
          answer: answersById.get(q.id) || '',
        })),
      },
    ];
  }

  return {
    isDemo: false,
    totalQuestions: parsedInput.questions.length,
    blocks,
  };
}

/**
 * Cheap one-shot Markdown problem solver (physics, math, chemistry, etc.). No JSON overhead.
 */
async function solveTasksMarkdown({ subject = '', tasksText = '', imagePaths = [], detail = 'medium', sourcesContext = '' }) {
  const cfg = getAiConfig();
  if (!isRealApiKeyConfigured()) {
    if (cfg.allowDemoFallback) {
      return `## Задача 1\n\n**Дано:**\n- $m = 2$ кг\n- $v = 3$ м/с\n\n**Решение:**\n\n$$E_k = \\frac{m v^2}{2} = \\frac{2 \\cdot 3^2}{2} = 9\\ \\text{Дж}$$\n\n**Ответ:** $E_k = 9$ Дж`;
    }
    throw new Error('AI_API_KEY не настроен на сервере.');
  }

  const detailRule =
    detail === 'short'
      ? 'Пиши кратко: только Дано, ключевые формулы, подстановка и ответ.'
      : detail === 'large'
      ? 'Пиши подробно: Дано, перевод в СИ, рисунок/пояснение физического смысла словами, вывод формул, подстановка, проверка размерности, ответ.'
      : 'Пиши стандартно: Дано, СИ, формулы, подстановка с вычислениями, ответ.';

  const system = `Ты — опытный преподаватель (физика, математика, химия, информатика, ТОЭ, термех, экономика). Реши ВСЕ задачи пользователя по порядку.
Формат ответа — чистый Markdown БЕЗ JSON:
- Каждая задача начинается с заголовка "## Задача N".
- Блоки: **Дано:** (список), **СИ:** (если нужен перевод), **Решение:**, **Ответ:** (отдельной строкой, начинается с "**Ответ:**").
- Формулы пиши в LaTeX: строчные $...$, выносные $$...$$.
- Числа считай аккуратно, указывай единицы измерения.
${detailRule}
Если задача по программированию — дай код в блоке \`\`\`.`;

  const userText = `Предмет: ${subject || 'определи сам'}\n\nЗадачи:\n${tasksText || '(задачи на прикреплённых фото)'}${
    sourcesContext ? `\n\nМатериалы пользователя:\n${sourcesContext.slice(0, 20000)}` : ''
  }`;

  const content =
    imagePaths.length > 0
      ? [
          { type: 'text', text: userText },
          ...imagePaths.map((p) => ({ type: 'image_url', image_url: { url: fileToDataUrl(p) } })),
        ]
      : userText;

  return callChatCompletion({
    model: imagePaths.length > 0 ? cfg.visionModel : cfg.textModel,
    maxTokens: 8000,
    jsonMode: false,
    useVisionEndpoint: imagePaths.length > 0,
    messages: [
      { role: 'system', content: system },
      { role: 'user', content },
    ],
  });
}

module.exports = {
  solveTasksMarkdown,
  TABLE_CATEGORIES,
  getAiConfig,
  isRealApiKeyConfigured,
  parseStructuredQuestionsInput,
  parseQuestionsList,
  analyzeUploadedTitlePage,
  extractQuestionsFromImage,
  generateTicketAnswers,
  generateReport,
  reviseReportBlocks,
};
