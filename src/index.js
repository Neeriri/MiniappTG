require('dotenv').config();

const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const { spawn } = require('node:child_process');
const express = require('express');
const cors = require('cors');
const multer = require('multer');
const { Bot, InlineKeyboard, InputFile } = require('grammy');

const db = require('./db');
const { buildTicketsDocx, buildReportDocx } = require('./docxBuilder');
const { extractTextFromFile, gatherSourcesContext } = require('./sourceExtractor');
const { preprocessScreenshots } = require('./imagePreprocessor');
const {
  ensureStandardTitleTemplate,
  inspectAndSplitSampleWorkDocx,
  buildStandardTemplateReplacements,
} = require('./titleManager');
const {
  TABLE_CATEGORIES,
  isRealApiKeyConfigured,
  parseStructuredQuestionsInput,
  analyzeUploadedTitlePage,
  extractQuestionsFromImage,
  generateTicketAnswers,
  generateReport,
  reviseReportBlocks,
  solveTasksMarkdown,
} = require('./aiService');
const {
  buildStandaloneTaskHtml,
  formatMarkdownForTelegramChat,
  renderMarkdownWithMathToHtml,
} = require('./taskFormatter');

const PORT = Number(process.env.PORT || 3000);
const BOT_TOKEN = (process.env.BOT_TOKEN || '').trim();
const HAS_VALID_BOT_TOKEN = Boolean(
  BOT_TOKEN && !BOT_TOKEN.includes('ваш_токен') && BOT_TOKEN.includes(':')
);
let PUBLIC_URL = (process.env.PUBLIC_URL || '').trim().replace(/\/+$/, '');

const INITIAL_FREE_REQUESTS = Math.max(0, Number(process.env.INITIAL_FREE_REQUESTS ?? 2));
const PRICE_SINGLE_REQUEST_STARS = Math.max(1, Number(process.env.PRICE_SINGLE_REQUEST_STARS ?? 5));
const PRICE_SUBSCRIPTION_STARS = Math.max(1, Number(process.env.PRICE_SUBSCRIPTION_STARS ?? 20));
const SUBSCRIPTION_DAYS = Math.max(1, Number(process.env.SUBSCRIPTION_DAYS ?? 30));
const REFERRAL_BONUS_REQUESTS = Math.max(1, Number(process.env.REFERRAL_BONUS_REQUESTS ?? 5));

const FREE_REVISIONS_FIRST_HOUR = Math.max(1, Number(process.env.FREE_REVISIONS_FIRST_HOUR ?? 5));
const FREE_REVISIONS_NEXT_HOURS = Math.max(1, Number(process.env.FREE_REVISIONS_NEXT_HOURS ?? 2));
const PRICE_REVISION_STARS = Math.max(1, Number(process.env.PRICE_REVISION_STARS ?? 1));

const OWNER_IDS = new Set(
  (process.env.ADMIN_IDS || '')
    .split(',')
    .map((s) => s.trim())
    .filter(Boolean)
);
const ADMIN_IDS = new Set([...OWNER_IDS]);
const OWNER_PREVIEW_AS_USER = new Set();

function getSupportContact() {
  const envHandle = String(process.env.SUPPORT_USERNAME || '').replace(/^@+/, '').trim();
  if (envHandle) {
    return { username: `@${envHandle}`, handle: envHandle, url: `https://t.me/${envHandle}` };
  }
  for (const oid of OWNER_IDS) {
    try {
      const u = db.getUser(oid);
      if (u && u.username) {
        const clean = String(u.username).replace(/^@+/, '').trim();
        if (clean) return { username: `@${clean}`, handle: clean, url: `https://t.me/${clean}` };
      }
    } catch {}
  }
  return { username: '@ChopixQQ', handle: 'ChopixQQ', url: 'https://t.me/ChopixQQ' };
}

function isOwner(tgId) {
  return OWNER_IDS.has(String(tgId));
}

function isUserAdmin(tgId, username = '') {
  const idStr = String(tgId || '');
  if (OWNER_PREVIEW_AS_USER.has(idStr)) return false;
  if (ADMIN_IDS.has(idStr)) return true;
  return db.isDbAdmin(idStr, username);
}

const uploadsDir = path.join(__dirname, '..', 'uploads');
const generatedDir = path.join(__dirname, '..', 'generated');
const savedTitlesDir = path.join(__dirname, '..', 'data', 'titles');
for (const dir of [uploadsDir, generatedDir, savedTitlesDir]) {
  if (!fs.existsSync(dir)) {
    fs.mkdirSync(dir, { recursive: true });
  }
}

const storage = multer.diskStorage({
  destination: (_req, _file, cb) => cb(null, uploadsDir),
  filename: (_req, file, cb) => {
    const ext = path.extname(file.originalname || '').toLowerCase() || '.bin';
    cb(null, `${Date.now()}_${crypto.randomBytes(4).toString('hex')}${ext}`);
  },
});

const upload = multer({
  storage,
  limits: {
    fileSize: 18 * 1024 * 1024, // 18 MB per raw screenshot/PDF before compression
    files: 16,
  },
});

let bot = null;
let botUsername = 'pomoshchnik_studentam_bot';

// Lightweight in-memory Async Job Queue (prevents 30s HTTP timeouts on mobile Telegram WebView)
const activeJobs = new Map();

function createAsyncJob(workerFn) {
  const jobId = crypto.randomBytes(8).toString('hex');
  const job = {
    jobId,
    status: 'running',
    stage: 'Подготовка входных данных...',
    result: null,
    error: null,
    errorCode: null,
    createdAt: Date.now(),
  };
  activeJobs.set(jobId, job);

  const setStage = (stageText) => {
    job.stage = stageText;
  };

  Promise.resolve()
    .then(() => workerFn(setStage))
    .then((res) => {
      job.status = 'done';
      job.result = res;
    })
    .catch((err) => {
      job.status = 'failed';
      job.error = err.message || 'Ошибка выполнения задачи';
      job.errorCode = err.code || null;
    });

  // Garbage-collect finished jobs after 25 minutes
  setTimeout(() => activeJobs.delete(jobId), 25 * 60 * 1000).unref?.();
  return job;
}

function parseAndVerifyInitData(initDataRaw) {
  if (!initDataRaw) return null;
  const params = new URLSearchParams(initDataRaw);
  const hash = params.get('hash');
  const userRaw = params.get('user');

  if (HAS_VALID_BOT_TOKEN && hash) {
    const pairs = [];
    for (const [k, v] of params.entries()) {
      if (k === 'hash') continue;
      pairs.push(`${k}=${v}`);
    }
    pairs.sort();
    const dataCheckString = pairs.join('\n');
    const secretKey = crypto.createHmac('sha256', 'WebAppData').update(BOT_TOKEN).digest();
    const computedHash = crypto
      .createHmac('sha256', secretKey)
      .update(dataCheckString)
      .digest('hex');

    if (computedHash !== hash) return null;
  }

  if (userRaw) {
    try {
      const parsed = JSON.parse(userRaw);
      return {
        id: String(parsed.id),
        username: parsed.username || '',
        firstName: parsed.first_name || 'Студент',
        startParam: params.get('start_param') || '',
      };
    } catch {
      return null;
    }
  }
  return null;
}

function resolveRequestUser(req) {
  const initData = req.headers['x-telegram-init-data'] || req.query.initData || '';
  const verified = parseAndVerifyInitData(initData);
  if (verified) {
    let referredBy = null;
    if (verified.startParam && verified.startParam.startsWith('ref_')) {
      referredBy = verified.startParam.slice(4);
    }
    const { user, referralRewardTriggeredFor, bonusPerFriend } = db.upsertUser({
      tgId: verified.id,
      username: verified.username,
      firstName: verified.firstName,
      referredBy,
    });

    if (referralRewardTriggeredFor && bot && HAS_VALID_BOT_TOKEN) {
      bot.api
        .sendMessage(
          referralRewardTriggeredFor,
          `🎉 По твоей ссылке зашёл друг! Тебе начислено **+${bonusPerFriend} бесплатных запросов**!`,
          { parse_mode: 'Markdown' }
        )
        .catch(() => {});
    }

    return {
      tgId: user.tg_id,
      username: user.username,
      firstName: user.first_name || 'Студент',
      isAdmin: isUserAdmin(user.tg_id, user.username),
      isLocalDev: false,
    };
  }

  const devId = String(req.headers['x-dev-user-id'] || 'local_demo_student');
  const forceNormalQuota = req.headers['x-test-enforce-quota'] === '1';
  const { user } = db.upsertUser({
    tgId: devId,
    username: 'demo_student',
    firstName: 'Тестовый Студент',
  });
  return {
    tgId: user.tg_id,
    username: user.username,
    firstName: user.first_name,
    isAdmin: forceNormalQuota ? false : !HAS_VALID_BOT_TOKEN || ADMIN_IDS.has(devId),
    isLocalDev: true,
  };
}

function makeDownloadToken(orderId) {
  return crypto
    .createHmac('sha256', BOT_TOKEN || 'local_dev_secret_key')
    .update(`${orderId}:full`)
    .digest('hex')
    .slice(0, 16);
}

function decodeUploadFilename(rawName = '') {
  if (!rawName) return '';
  if (/[ÐÑ]/.test(rawName)) {
    try {
      return Buffer.from(rawName, 'latin1').toString('utf8');
    } catch {
      return rawName;
    }
  }
  return rawName;
}

function sanitizeFileName(raw) {
  const clean = String(raw || 'Документ')
    .replace(/[<>:"/\\|?*\x00-\x1F]/g, '')
    .replace(/\s+/g, '_')
    .slice(0, 65);
  return clean || 'Документ';
}

function cleanupTempFiles(filesList = []) {
  for (const f of filesList) {
    if (f && f.path && fs.existsSync(f.path)) {
      fs.unlink(f.path, () => {});
    }
  }
}

function buildMainKeyboard(tgId) {
  const kb = new InlineKeyboard();
  if (PUBLIC_URL.startsWith('https://')) {
    kb.webApp('🎓 Открыть «СтудГОСТ»', PUBLIC_URL).row();
  }
  const shareUrl = `https://t.me/share/url?url=${encodeURIComponent(
    `https://t.me/${botUsername}?start=ref_${tgId}`
  )}&text=${encodeURIComponent(
    `Бот «СтудГОСТ» за минуту делает готовые отчёты и лабы в Word со своим титульником ВУЗа, таблицами по ГОСТ и бесплатными правками! Первые ${INITIAL_FREE_REQUESTS} работы бесплатно 🔥`
  )}`;
  kb.url(`🎁 Пригласить друга (+${REFERRAL_BONUS_REQUESTS} запросов)`, shareUrl).row();
  const sup = getSupportContact();
  kb.url(`💬 Техподдержка (${sup.username})`, sup.url);
  return kb;
}

function buildOrderKeyboard(kind, orderId) {
  if (!PUBLIC_URL.startsWith('https://')) return undefined;
  const kb = new InlineKeyboard();
  if (kind === 'report' && orderId) {
    kb.webApp('✏️ Внести правку в этот отчёт', `${PUBLIC_URL}/?revise=${orderId}`).row();
  }
  kb.webApp('📂 История всех моих работ', `${PUBLIC_URL}/?tab=history`);
  return kb;
}

async function sendDocxToTelegramChat(tgId, order, customCaption = '') {
  if (!bot || !HAS_VALID_BOT_TOKEN || String(tgId).startsWith('local_')) {
    return false;
  }
  const filePath = order.full_path;
  if (!filePath || !fs.existsSync(filePath)) return false;

  const prefix = order.kind === 'report' ? 'Отчет' : 'Ответы';
  const revSuffix = order.revision_count > 0 ? `_ред${order.revision_count}` : '';
  const fileName = `${prefix}_${sanitizeFileName(order.title)}${revSuffix}.docx`;
  const replyMarkup = buildOrderKeyboard(order.kind, order.id);

  try {
    const defaultCaption = [
      `✅ Документ готов!`,
      ``,
      `📄 «${order.title}»`,
      `📐 Формат: Word (.docx) по ГОСТу`,
      ``,
      order.kind === 'report'
        ? `Нужно что-то изменить? Нажмите «✏️ Внести правку» под файлом.`
        : `Все ваши документы сохранены во вкладке «📂 Мои работы».`,
    ].join('\n');

    const sent = await bot.api.sendDocument(tgId, new InputFile(filePath, fileName), {
      caption: customCaption || defaultCaption,
      reply_markup: replyMarkup,
    });
    if (sent && sent.message_id && replyMarkup) {
      db.saveWebAppMessage({
        chatId: tgId,
        messageId: sent.message_id,
        btnKind: order.kind === 'report' ? 'report_doc' : 'other_doc',
        orderId: order.id,
      });
    }
    return true;
  } catch (err) {
    console.error('Failed to send docx to Telegram chat:', err.message);
    return false;
  }
}

function parseJsonSafe(raw, fallback = {}) {
  if (!raw) return fallback;
  if (typeof raw === 'object') return raw;
  try {
    return JSON.parse(raw);
  } catch {
    return fallback;
  }
}

/**
 * Extracts a concise human-readable list of editable sections/blocks for the Revision Editor UI
 */
function buildEditableBlocksSummary(blocks = []) {
  const list = [];
  for (const b of blocks) {
    if (!b || !b.id) continue;
    if (b.type === 'heading') {
      list.push({ id: b.id, type: 'heading', title: `📌 Раздел: ${b.text}` });
    } else if (b.type === 'paragraph' && b.label) {
      list.push({ id: b.id, type: 'paragraph', title: `📝 ${b.label}` });
    } else if (b.type === 'table') {
      list.push({ id: b.id, type: 'table', title: `📊 Таблица: ${b.caption || 'Данные'}` });
    } else if (b.type === 'code_block') {
      list.push({ id: b.id, type: 'code_block', title: `💻 Код: ${b.title || 'Листинг'}` });
    }
  }
  return list;
}

// === EXPRESS SERVER ===
const app = express();
app.use(cors());
app.use(express.json({ limit: '8mb' }));
app.use(express.static(path.join(__dirname, '..', 'public')));

app.get('/api/health', (_req, res) => {
  res.json({ ok: true, publicUrl: PUBLIC_URL, ts: Date.now() });
});

app.get('/api/jobs/:jobId', (req, res) => {
  const job = activeJobs.get(req.params.jobId);
  if (!job) {
    return res.status(404).json({ error: 'Задача не найдена или истекла.' });
  }
  res.json({
    jobId: job.jobId,
    status: job.status,
    stage: job.stage,
    result: job.result,
    error: job.error,
    errorCode: job.errorCode,
  });
});

app.get('/api/me', (req, res) => {
  const auth = resolveRequestUser(req);
  const user = db.getUser(auth.tgId);
  const savedTitle = parseJsonSafe(user.saved_title_json, {});
  const savedTitleMeta = parseJsonSafe(user.saved_title_meta_json, {});
  const isSubscribed = db.hasActiveSubscription(user);

  const hasSavedTitleFile = Boolean(
    user.saved_title_path && fs.existsSync(user.saved_title_path)
  );

  const orders = db.listUserOrders(auth.tgId, 15).map((o) => ({
    id: o.id,
    kind: o.kind,
    title: o.title,
    revisionCount: o.revision_count || 0,
    canRevise: o.kind === 'report',
    feedbackRating: o.feedback_rating || '',
    feedbackComment: o.feedback_comment || '',
    createdAt: o.created_at,
    fullDownloadUrl: `/api/orders/${o.id}/download?token=${makeDownloadToken(o.id)}&v=${
      o.revision_count || 0
    }`,
  }));

  res.json({
    user: {
      tgId: user.tg_id,
      firstName: user.first_name || auth.firstName,
      username: user.username,
      freeCredits: user.free_credits,
      paidRevisionCredits: user.paid_revision_credits || 0,
      hasSubscription: isSubscribed,
      subscriptionUntil: isSubscribed ? user.subscription_until : null,
      referralCount: user.referral_count,
      isAdmin: auth.isAdmin,
      isLocalDev: auth.isLocalDev,
    },
    supportContact: getSupportContact(),
    tableCategories: TABLE_CATEGORIES,
    savedTitle,
    savedTitleMeta: hasSavedTitleFile ? savedTitleMeta : {},
    savedTitleFileName: hasSavedTitleFile ? user.saved_title_name : '',
    referralLink: `https://t.me/${botUsername}?start=ref_${user.tg_id}`,
    pricing: {
      initialFreeRequests: INITIAL_FREE_REQUESTS,
      singleRequestStars: PRICE_SINGLE_REQUEST_STARS,
      subscriptionStars: PRICE_SUBSCRIPTION_STARS,
      subscriptionDays: SUBSCRIPTION_DAYS,
      referralBonusRequests: REFERRAL_BONUS_REQUESTS,
      freeRevisionsFirstHour: FREE_REVISIONS_FIRST_HOUR,
      freeRevisionsNextHours: FREE_REVISIONS_NEXT_HOURS,
      revisionStars: PRICE_REVISION_STARS,
    },
    aiConfigured: isRealApiKeyConfigured(),
    orders,
  });
});

app.delete('/api/profile/title-file', (req, res) => {
  const auth = resolveRequestUser(req);
  const user = db.getUser(auth.tgId);
  if (user.saved_title_path && fs.existsSync(user.saved_title_path)) {
    fs.unlink(user.saved_title_path, () => {});
  }
  db.clearSavedTitleFile(auth.tgId);
  res.json({ ok: true });
});

app.post('/api/extract-questions', upload.single('file'), async (req, res) => {
  try {
    if (!req.file) {
      return res.status(400).json({ error: 'Выберите файл или фото со списком вопросов.' });
    }
    const ext = path.extname(req.file.originalname || '').toLowerCase();
    let lines = [];
    if (['.png', '.jpg', '.jpeg', '.webp'].includes(ext)) {
      lines = await extractQuestionsFromImage(req.file.path);
    } else {
      const text = await extractTextFromFile(req.file.path, req.file.originalname);
      lines = text
        .split('\n')
        .map((l) => l.trim())
        .filter(Boolean);
    }
    cleanupTempFiles([req.file]);
    res.json({ text: lines.join('\n'), count: lines.length });
  } catch (err) {
    cleanupTempFiles([req.file]);
    res.status(500).json({ error: err.message || 'Ошибка чтения файла вопросов.' });
  }
});

// === MODE 1: GENERATE REPORT (.DOCX) WITH 1280px PRE-PROCESSING, TABLES & ASYNC JOB SUPPORT ===
const reportUpload = upload.fields([
  { name: 'titleFile', maxCount: 1 },
  { name: 'screenshots', maxCount: 10 },
  { name: 'sourceFiles', maxCount: 2 },
]);

app.post('/api/generate/report', reportUpload, async (req, res) => {
  const filesMap = req.files || {};
  const uploadedTitle = filesMap.titleFile?.[0] || null;
  const uploadedScreenshots = filesMap.screenshots || [];
  const uploadedSources = filesMap.sourceFiles || [];
  const tempToClean = [...uploadedScreenshots, ...uploadedSources];

  const auth = resolveRequestUser(req);
  const quota = db.canRunRequest(auth.tgId, auth.isAdmin);
  if (!quota.allowed) {
    if (uploadedTitle) tempToClean.push(uploadedTitle);
    cleanupTempFiles(tempToClean);
    return res.status(402).json({
      code: 'NO_QUOTA',
      error: `Бесплатные запросы закончились. Оформите подписку за ${PRICE_SUBSCRIPTION_STARS} ⭐️, докупите 1 запрос за ${PRICE_SINGLE_REQUEST_STARS} ⭐️ или пригласите друга (+${REFERRAL_BONUS_REQUESTS} запросов бесплатно)!`,
    });
  }

  const titleData = parseJsonSafe(req.body.titleData, {});
  const formatOptions = parseJsonSafe(req.body.formatOptions, {});
  const tableRequests = parseJsonSafe(req.body.tableRequests, []);
  const screenshotComments = parseJsonSafe(req.body.screenshotComments, []);
  const taskText = String(req.body.taskText || req.body.taskNotes || '').trim();
  const reportVolume = ['short', 'medium', 'large'].includes(req.body.reportVolume)
    ? req.body.reportVolume
    : 'medium';
  const includeCodeMode = ['auto', 'yes', 'no'].includes(req.body.includeCodeMode)
    ? req.body.includeCodeMode
    : 'auto';
  const sourceUrl = String(req.body.sourceUrl || '').trim();
  const useSavedTitle = req.body.useSavedTitle !== 'false';

  if (!titleData.topic || !String(titleData.topic).trim()) {
    if (uploadedTitle) tempToClean.push(uploadedTitle);
    cleanupTempFiles(tempToClean);
    return res.status(400).json({
      error: 'Обязательно укажите тему работы.',
    });
  }

  const executeReportPipeline = async (setStage = () => {}) => {
    try {
      setStage('Анализируем прикреплённые файлы и отделяем титульный лист от примера работы...');
      let activeTitlePath = '';
      let activeTitleName = '';
      let activeTitleMeta = {};
      const extraSampleSections = [];
      const remainingSourceFiles = [];

      const userRecord = db.getUser(auth.tgId);

      // 1. If user explicitly attached titleFile (.docx or image), inspect & split Page 1 vs Pages 2+
      if (uploadedTitle) {
        const ext = path.extname(uploadedTitle.originalname || '').toLowerCase() || '.docx';
        const savedDest = path.join(savedTitlesDir, `title_${sanitizeFileName(auth.tgId)}${ext}`);

        if (ext === '.docx') {
          const split = await inspectAndSplitSampleWorkDocx(uploadedTitle.path, savedDest);
          if (split.hasTitlePage && split.extractedTitlePath) {
            activeTitlePath = split.extractedTitlePath;
            activeTitleName = decodeUploadFilename(uploadedTitle.originalname) || 'titulnik.docx';
            activeTitleMeta = split.metadata || {};
            if (split.bodySampleText && split.bodySampleText.length > 40) {
              extraSampleSections.push(
                `=== ОБРАЗЕЦ СТРУКТУРЫ И СТИЛЯ ОФОРМЛЕНИЯ КАФЕДРЫ ИЗ ПРОШЛОЙ РАБОТЫ СТУДЕНТА (${activeTitleName}, СТРАНИЦЫ 2+ — НЕ КОПИРОВАТЬ СТАРЫЕ ЗАДАНИЯ И СТАРЫЙ КОД ОТСЮДА, ИСПОЛЬЗОВАТЬ ТОЛЬКО КАК ПРИМЕР СТРУКТУРЫ ОФОРМЛЕНИЯ!) ===\n${split.bodySampleText.slice(
                  0,
                  12000
                )}`
              );
            }
          } else {
            fs.copyFileSync(uploadedTitle.path, savedDest);
            activeTitlePath = savedDest;
            activeTitleName = decodeUploadFilename(uploadedTitle.originalname) || 'titulnik.docx';
          }
        } else {
          fs.copyFileSync(uploadedTitle.path, savedDest);
          activeTitlePath = savedDest;
          activeTitleName = decodeUploadFilename(uploadedTitle.originalname) || `titulnik${ext}`;
        }

        fs.unlink(uploadedTitle.path, () => {});
      }

      // 2. Also inspect the up to 2 sourceFiles! If the user dropped their full old .docx work (with title page on Page 1 + sample data on Pages 2+)
      //    into the 2-file uploader, automatically extract Page 1 as Title Page and Pages 2+ as AI sample data!
      for (const srcFile of uploadedSources) {
        const ext = path.extname(srcFile.originalname || srcFile.path).toLowerCase();
        if (!activeTitlePath && ext === '.docx') {
          const savedDest = path.join(savedTitlesDir, `title_${sanitizeFileName(auth.tgId)}.docx`);
          const split = await inspectAndSplitSampleWorkDocx(srcFile.path, savedDest);
          if (split.hasTitlePage && split.extractedTitlePath) {
            activeTitlePath = split.extractedTitlePath;
            activeTitleName = decodeUploadFilename(srcFile.originalname) || 'пример_работы.docx';
            activeTitleMeta = split.metadata || {};
            if (split.bodySampleText && split.bodySampleText.length > 30) {
              extraSampleSections.push(
                `=== ОБРАЗЕЦ СТРУКТУРЫ И СТИЛЯ ОФОРМЛЕНИЯ КАФЕДРЫ ИЗ ПРОШЛОЙ РАБОТЫ СТУДЕНТА (${activeTitleName}, СТРАНИЦЫ 2+ — НЕ КОПИРОВАТЬ СТАРЫЕ ЗАДАНИЯ И СТАРЫЙ КОД ОТСЮДА, ИСПОЛЬЗОВАТЬ ТОЛЬКО КАК ПРИМЕР СТРУКТУРЫ ОФОРМЛЕНИЯ!) ===\n${split.bodySampleText.slice(
                  0,
                  12000
                )}`
              );
            }
            continue; // Page 1 went to Title, Pages 2+ went to AI context!
          }
        }
        remainingSourceFiles.push(srcFile);
      }

      // 3. Fallback to previously saved custom title page in user's profile if none uploaded this time
      if (!activeTitlePath && useSavedTitle && userRecord.saved_title_path && fs.existsSync(userRecord.saved_title_path)) {
        activeTitlePath = userRecord.saved_title_path;
        activeTitleName = userRecord.saved_title_name || path.basename(activeTitlePath);
        activeTitleMeta = parseJsonSafe(userRecord.saved_title_meta_json, {});
      }

      // 4. Resolve FIO, Group, University & enforce mandatory user fields:
      //    - If user omitted FIO, take FIO from their uploaded/saved title page!
      const effectiveFio = String(titleData.studentName || '').trim() || activeTitleMeta.detectedFio || '';
      const effectiveGroup = String(titleData.studentGroup || '').trim() || activeTitleMeta.detectedGroup || '';
      const effectiveUniversity = String(titleData.university || '').trim();
      const effectiveSubject = String(titleData.subject || '').trim() || activeTitleMeta.detectedSubject || '';
      const effectiveTeacher = String(titleData.teacherName || '').trim() || activeTitleMeta.detectedTeacher || '';

      if (!effectiveGroup) {
        const err = new Error('Обязательно укажите вашу учебную группу.');
        err.statusCode = 400;
        throw err;
      }
      if (!effectiveFio) {
        const err = new Error(
          'Укажите ФИО студента (или прикрепите пример вашей работы с заполненным титульником).'
        );
        err.statusCode = 400;
        throw err;
      }
      if (!activeTitlePath && !effectiveUniversity) {
        const err = new Error(
          'Укажите название вашего ВУЗа/колледжа (так как вы не прикрепили свой титульник).'
        );
        err.statusCode = 400;
        throw err;
      }

      const normalizedUserTitle = {
        ...titleData,
        studentName: effectiveFio,
        studentGroup: effectiveGroup,
        university: effectiveUniversity,
        subject: effectiveSubject,
        teacherName: effectiveTeacher,
      };

      if (activeTitlePath) {
        db.saveUserTitleProfile(auth.tgId, normalizedUserTitle, {
          path: activeTitlePath,
          originalName: activeTitleName,
          metadata: activeTitleMeta,
        });
      } else {
        db.saveUserTitleProfile(auth.tgId, normalizedUserTitle);
      }

      // Step 1: Compress screenshots down to 1280px JPEG @ 82% quality -> img_1.jpg, img_2.jpg...
      const mediaSessionId = `rep_${Date.now()}_${crypto.randomBytes(4).toString('hex')}`;
      let mediaDir = '';
      let preprocessedImages = [];
      if (uploadedScreenshots.length > 0) {
        setStage(`Сжимаем ${uploadedScreenshots.length} скриншотов до 1280px JPEG...`);
        const prep = await preprocessScreenshots(
          uploadedScreenshots,
          mediaSessionId,
          screenshotComments
        );
        mediaDir = prep.mediaDir;
        preprocessedImages = prep.items;
      }

      setStage('Извлекаем текст из методички и источников...');
      const { contextText: rawSourcesContext, usedLabels } = await gatherSourcesContext({
        sourceFiles: remainingSourceFiles,
        sourceUrl,
        internetQuery: sourceUrl
          ? `${normalizedUserTitle.subject || ''} ${normalizedUserTitle.topic || ''}`.trim()
          : '',
        enableInternetFallback: Boolean(sourceUrl),
      });

      if (extraSampleSections.length > 0) {
        usedLabels.unshift(`Пример работы: ${activeTitleName} (стр. 2+)`);
      }
      const sourcesContext = [...extraSampleSections, rawSourcesContext]
        .filter(Boolean)
        .join('\n\n');

      // Step 2: Analyze custom title page OR fetch Standard Title Template from DB!
      let customTitleDocxPath = null;
      let titleReplacements = [];
      let mergedTitleData = { ...normalizedUserTitle };

      if (activeTitlePath) {
        const titleAnalysis = await analyzeUploadedTitlePage({
          titleFilePath: activeTitlePath,
          originalName: activeTitleName,
          userFields: normalizedUserTitle,
        });
        mergedTitleData = {
          ...titleAnalysis.extractedTitleData,
          ...Object.fromEntries(
            Object.entries(normalizedUserTitle).filter(([_, v]) => v !== '' && v !== undefined)
          ),
        };
        if (titleAnalysis.mode === 'docx') {
          customTitleDocxPath = activeTitlePath;
          titleReplacements = [...titleAnalysis.replacements];
          // Also replace detected old FIO if user explicitly entered a different FIO
          if (
            activeTitleMeta.detectedFio &&
            titleData.studentName &&
            titleData.studentName.trim() &&
            activeTitleMeta.detectedFio !== titleData.studentName.trim()
          ) {
            titleReplacements.push({
              find: activeTitleMeta.detectedFio,
              replace: titleData.studentName.trim(),
            });
          }
          if (
            activeTitleMeta.detectedTopic &&
            normalizedUserTitle.topic &&
            activeTitleMeta.detectedTopic !== normalizedUserTitle.topic
          ) {
            titleReplacements.push({
              find: activeTitleMeta.detectedTopic,
              replace: normalizedUserTitle.topic,
            });
          }
        }
      } else {
        // User didn't upload a custom title -> use Standard Title Page Template from SQLite DB!
        const stdTpl = db.getTitleTemplate('standard_gost');
        if (stdTpl && stdTpl.file_path && fs.existsSync(stdTpl.file_path)) {
          customTitleDocxPath = stdTpl.file_path;
        }
      }

      // Step 3: Kimi K2.5 Structured JSON generation
      setStage('ИИ формирует структуру отчёта, таблицы и ход работы...');
      const aiResult = await generateReport({
        titleData: mergedTitleData,
        preprocessedImages,
        taskText,
        reportVolume,
        includeCodeMode,
        tableRequests: Array.isArray(tableRequests) ? tableRequests : [],
        sourcesContext,
      });

      const effectiveTitleData = {
        ...mergedTitleData,
        subject: mergedTitleData.subject || aiResult.reportData.detectedSubject || 'Учебная дисциплина',
        topic: mergedTitleData.topic || aiResult.reportData.detectedTopic || 'Отчёт по работе',
      };

      if (!activeTitlePath && customTitleDocxPath) {
        titleReplacements = buildStandardTemplateReplacements(effectiveTitleData);
      }

      // Step 4: Local server .docx build
      setStage('Верстаем документ Microsoft Word (.docx) по ГОСТу...');
      const fullPath = path.join(generatedDir, `${mediaSessionId}.docx`);
      const fullBuf = await buildReportDocx({
        titleData: effectiveTitleData,
        customTitleDocxPath,
        titleReplacements,
        reportData: aiResult.reportData,
        mediaDir,
        screenshotPaths: preprocessedImages.map((i) => i.filePath),
        formatOptions,
      });

      fs.writeFileSync(fullPath, fullBuf);
      cleanupTempFiles(tempToClean);

      const consumed = db.consumeRequestQuota(auth.tgId, auth.isAdmin);

      // Persist full intermediate JSON + mediaDir in SQLite for cheap 0.1 RUB revisions!
      const reportState = {
        reportData: aiResult.reportData,
        titleData: effectiveTitleData,
        formatOptions,
        customTitleDocxPath,
        customTitleName: activeTitleName || 'Стандартный шаблон ГОСТ (из БД)',
        titleReplacements,
        mediaDir,
        availableImageIds: preprocessedImages.map((i) => i.fileId),
      };

      const orderTitle = effectiveTitleData.topic || effectiveTitleData.subject || 'Отчёт';
      const order = db.createOrder({
        tgId: auth.tgId,
        kind: 'report',
        title: orderTitle,
        fullPath,
        reportState,
        summary: {
          volume: reportVolume,
          screenshotsCount: preprocessedImages.length,
          tablesCount: (aiResult.reportData.blocks || []).filter((b) => b.type === 'table').length,
          usedSources: usedLabels,
          customTitleUsed: Boolean(activeTitlePath),
          consumedVia: consumed.method,
        },
      });

      await sendDocxToTelegramChat(auth.tgId, order);

      const revQuota = db.getRevisionQuotaStatus(auth.tgId, order.id, auth.isAdmin);
      const blocks = aiResult.reportData.blocks || [];

      return {
        order: {
          id: order.id,
          kind: 'report',
          title: order.title,
          revisionCount: 0,
          canRevise: true,
          isDemo: aiResult.isDemo,
          usedSources: usedLabels,
          customTitleUsed: activeTitleName || null,
          editableBlocks: buildEditableBlocksSummary(blocks),
          revisionQuota: revQuota,
          previewSummary: {
            topic: effectiveTitleData.topic,
            blocksCount: blocks.length,
            imagesCount: blocks.filter((b) => b.type === 'image_insert').length,
            tablesCount: blocks.filter((b) => b.type === 'table').length,
            codeCount: blocks.filter((b) => b.type === 'code_block').length,
          },
          fullDownloadUrl: `/api/orders/${order.id}/download?token=${makeDownloadToken(
            order.id
          )}&v=0`,
        },
      };
    } catch (err) {
      if (uploadedTitle) tempToClean.push(uploadedTitle);
      cleanupTempFiles(tempToClean);
      throw err;
    }
  };

  if (req.query.async === '1') {
    const job = createAsyncJob(executeReportPipeline);
    return res.json({ jobId: job.jobId, status: job.status, stage: job.stage });
  }

  try {
    const payload = await executeReportPipeline();
    res.json(payload);
  } catch (err) {
    console.error('Report generation error:', err);
    res.status(500).json({ error: err.message || 'Не удалось сгенерировать отчёт.' });
  }
});

// === GET REPORT DETAILS & REVISION QUOTA ===
app.get('/api/orders/:id/detail', (req, res) => {
  const auth = resolveRequestUser(req);
  const order = db.getOrder(req.params.id);
  if (!order) return res.status(404).json({ error: 'Документ не найден.' });

  const stateObj = parseJsonSafe(order.report_state_json, {});
  const blocks = stateObj.reportData?.blocks || [];
  const revQuota = db.getRevisionQuotaStatus(auth.tgId, order.id, auth.isAdmin);

  res.json({
    order: {
      id: order.id,
      kind: order.kind,
      title: order.title,
      revisionCount: order.revision_count || 0,
      canRevise: order.kind === 'report' && blocks.length > 0,
      customTitleUsed: stateObj.customTitleName || null,
      editableBlocks: buildEditableBlocksSummary(blocks),
      revisionQuota: revQuota,
      feedbackRating: order.feedback_rating || '',
      feedbackComment: order.feedback_comment || '',
      previewSummary: {
        topic: stateObj.titleData?.topic || order.title,
        blocksCount: blocks.length,
        imagesCount: blocks.filter((b) => b.type === 'image_insert').length,
        tablesCount: blocks.filter((b) => b.type === 'table').length,
        codeCount: blocks.filter((b) => b.type === 'code_block').length,
      },
      fullDownloadUrl: `/api/orders/${order.id}/download?token=${makeDownloadToken(order.id)}&v=${
        order.revision_count || 0
      }`,
    },
  });
});

// === USER COMMENT / FEEDBACK ON COMPLETED REPORT ===
app.post('/api/orders/:id/feedback', async (req, res) => {
  const auth = resolveRequestUser(req);
  const order = db.getOrder(req.params.id);
  if (!order || (String(order.tg_id) !== String(auth.tgId) && !auth.isAdmin)) {
    return res.status(404).json({ error: 'Документ не найден.' });
  }

  const rating = String(req.body?.rating || '').trim().slice(0, 32);
  const comment = String(req.body?.comment || '').trim().slice(0, 1000);
  if (!rating && !comment) {
    return res.status(400).json({ error: 'Выберите оценку или напишите комментарий.' });
  }

  const updated = db.saveOrderFeedback({
    orderId: order.id,
    tgId: order.tg_id,
    rating,
    comment,
  });

  // Notify owner immediately in Telegram so they can read user feedback in real time
  if (bot && HAS_VALID_BOT_TOKEN) {
    const userLabel = auth.username ? `@${auth.username}` : `${auth.firstName} (ID ${auth.tgId})`;
    const msg = [
      `💬 **Новый комментарий к отчёту!**`,
      ``,
      `👤 От: ${userLabel}`,
      `📄 Работа: «${order.title}»`,
      rating ? `⭐ Оценка: ${rating}` : '',
      comment ? `📝 Комментарий:\n${comment}` : '',
    ]
      .filter(Boolean)
      .join('\n');

    for (const ownerId of OWNER_IDS) {
      bot.api.sendMessage(ownerId, msg, { parse_mode: 'Markdown' }).catch(() => {});
    }
  }

  res.json({
    ok: true,
    feedbackRating: updated?.feedback_rating || rating,
    feedbackComment: updated?.feedback_comment || comment,
  });
});

// === CHEAP REPORT REVISION ENDPOINT (5/hr first hour -> 2/hr next hours -> 1 Star) ===
app.post('/api/orders/:id/revise', async (req, res) => {
  const auth = resolveRequestUser(req);
  const order = db.getOrder(req.params.id);
  if (!order || order.kind !== 'report') {
    return res.status(404).json({ error: 'Отчёт для правки не найден.' });
  }

  const stateObj = parseJsonSafe(order.report_state_json, {});
  if (!stateObj.reportData || !Array.isArray(stateObj.reportData.blocks)) {
    return res.status(400).json({ error: 'Структура этого отчёта не поддерживает быстрые правки.' });
  }

  const instruction = String(req.body?.instruction || '').trim();
  const targetBlockId = String(req.body?.targetBlockId || 'all').trim();
  const tableRequest = req.body?.tableRequest || null;

  if (!instruction && !(tableRequest && tableRequest.description)) {
    return res.status(400).json({ error: 'Опишите, что именно нужно изменить или добавить в отчёт.' });
  }

  const quotaCheck = db.getRevisionQuotaStatus(auth.tgId, order.id, auth.isAdmin);
  if (!quotaCheck.allowed) {
    return res.status(402).json({
      code: 'REVISION_LIMIT',
      revisionQuota: quotaCheck,
      priceStars: PRICE_REVISION_STARS,
      error: `Бесплатные правки в этом часе закончились (${quotaCheck.usedFreeInWindow}/${quotaCheck.maxFreePerHour}). Подождите ${quotaCheck.minutesUntilNextFree} мин. или внесите правку прямо сейчас за ${PRICE_REVISION_STARS} ⭐️!`,
    });
  }

  const executeRevisionPipeline = async (setStage = () => {}) => {
    setStage('Редактируем выбранный раздел JSON-структуры отчёта...');
    const aiRev = await reviseReportBlocks({
      reportData: stateObj.reportData,
      targetBlockId,
      instruction,
      tableRequest,
      availableImageIds: stateObj.availableImageIds || [],
    });

    setStage('Пересобираем Word (.docx) с сохранёнными скриншотами и титульником...');
    const nextRevNum = (order.revision_count || 0) + 1;
    const newDocxPath = path.join(generatedDir, `report_${order.id}_rev${nextRevNum}.docx`);

    const newBuf = await buildReportDocx({
      titleData: stateObj.titleData || {},
      customTitleDocxPath: stateObj.customTitleDocxPath || null,
      titleReplacements: stateObj.titleReplacements || [],
      reportData: aiRev.reportData,
      mediaDir: stateObj.mediaDir || '',
      formatOptions: stateObj.formatOptions || {},
    });

    fs.writeFileSync(newDocxPath, newBuf);

    const consumedRev = db.consumeAndRecordRevision({
      tgId: auth.tgId,
      orderId: order.id,
      instruction: instruction || tableRequest?.description || 'Правка таблицы',
      isAdmin: auth.isAdmin,
    });

    const updatedState = {
      ...stateObj,
      reportData: aiRev.reportData,
    };

    const updatedOrder = db.updateOrderAfterRevision({
      orderId: order.id,
      fullPath: newDocxPath,
      reportState: updatedState,
    });

    await sendDocxToTelegramChat(
      auth.tgId,
      updatedOrder,
      [
        `✏️ Правка №${updatedOrder.revision_count} готова!`,
        ``,
        `📄 Отчёт: «${updatedOrder.title}»`,
        `🔹 Изменено: ${aiRev.changeSummary}`,
      ].join('\n')
    );

    const blocks = aiRev.reportData.blocks || [];
    return {
      changeSummary: aiRev.changeSummary,
      order: {
        id: updatedOrder.id,
        kind: 'report',
        title: updatedOrder.title,
        revisionCount: updatedOrder.revision_count,
        canRevise: true,
        customTitleUsed: stateObj.customTitleName || null,
        editableBlocks: buildEditableBlocksSummary(blocks),
        revisionQuota: consumedRev.updatedStatus,
        previewSummary: {
          topic: stateObj.titleData?.topic || updatedOrder.title,
          blocksCount: blocks.length,
          imagesCount: blocks.filter((b) => b.type === 'image_insert').length,
          tablesCount: blocks.filter((b) => b.type === 'table').length,
          codeCount: blocks.filter((b) => b.type === 'code_block').length,
        },
        fullDownloadUrl: `/api/orders/${updatedOrder.id}/download?token=${makeDownloadToken(
          updatedOrder.id
        )}&v=${updatedOrder.revision_count}`,
      },
    };
  };

  if (req.query.async === '1') {
    const job = createAsyncJob(executeRevisionPipeline);
    return res.json({ jobId: job.jobId, status: job.status, stage: job.stage });
  }

  try {
    const payload = await executeRevisionPipeline();
    res.json(payload);
  } catch (err) {
    console.error('Revision error:', err);
    res.status(500).json({ error: err.message || 'Не удалось применить правку.' });
  }
});

// === MODE 3: SOLVE TASKS (physics/math/chemistry) -> Markdown + HTML formula card + Telegram chat ===
const tasksUpload = upload.fields([
  { name: 'taskPhotos', maxCount: 6 },
  { name: 'sourceFiles', maxCount: 2 },
]);

app.post('/api/generate/tasks', tasksUpload, async (req, res) => {
  const filesMap = req.files || {};
  const photos = filesMap.taskPhotos || [];
  const sources = filesMap.sourceFiles || [];
  const tempToClean = [...photos, ...sources];

  const auth = resolveRequestUser(req);
  const quota = db.canRunRequest(auth.tgId, auth.isAdmin);
  if (!quota.allowed) {
    cleanupTempFiles(tempToClean);
    return res.status(402).json({
      code: 'NO_QUOTA',
      error: `Бесплатные запросы закончились. Подписка ${PRICE_SUBSCRIPTION_STARS} ⭐️, 1 запрос ${PRICE_SINGLE_REQUEST_STARS} ⭐️ или пригласите друга (+${REFERRAL_BONUS_REQUESTS}).`,
    });
  }

  const subject = String(req.body.subject || '').trim();
  const tasksText = String(req.body.tasksText || '').trim();
  const detail = ['short', 'medium', 'large'].includes(req.body.detail) ? req.body.detail : 'medium';

  if (!tasksText && photos.length === 0) {
    cleanupTempFiles(tempToClean);
    return res.status(400).json({ error: 'Вставьте условие задач или прикрепите фото.' });
  }

  const executeTasksPipeline = async (setStage = () => {}) => {
    try {
      let imagePaths = [];
      if (photos.length > 0) {
        setStage(`Сжимаем ${photos.length} фото задач...`);
        const prep = await preprocessScreenshots(photos, `tasks_${Date.now()}`, []);
        imagePaths = prep.items.map((i) => i.filePath);
      }

      const { contextText } = await gatherSourcesContext({
        sourceFiles: sources,
        sourceUrl: '',
        enableInternetFallback: false,
      });

      setStage('ИИ решает задачи...');
      const markdown = await solveTasksMarkdown({
        subject,
        tasksText,
        imagePaths,
        detail,
        sourcesContext: contextText,
      });

      const stamp = `${Date.now()}_${crypto.randomBytes(4).toString('hex')}`;
      const mdPath = path.join(generatedDir, `tasks_${stamp}.md`);
      const htmlPath = path.join(generatedDir, `tasks_${stamp}.html`);
      fs.writeFileSync(mdPath, markdown, 'utf8');
      fs.writeFileSync(htmlPath, buildStandaloneTaskHtml({ subject: subject || 'Решение задач', markdown }), 'utf8');
      cleanupTempFiles(tempToClean);

      db.consumeRequestQuota(auth.tgId, auth.isAdmin);
      const order = db.createOrder({
        tgId: auth.tgId,
        kind: 'tasks',
        title: subject ? `Задачи: ${subject}` : 'Решение задач',
        fullPath: htmlPath,
        summary: { mdPath, detail },
      });

      // Deliver to Telegram: readable chat messages + HTML card
      if (bot && HAS_VALID_BOT_TOKEN && !String(auth.tgId).startsWith('local_')) {
        try {
          for (const chunk of formatMarkdownForTelegramChat(markdown)) {
            await bot.api.sendMessage(auth.tgId, chunk);
          }
          await bot.api.sendDocument(
            auth.tgId,
            new InputFile(htmlPath, `Решение_${sanitizeFileName(subject || 'задач')}.html`),
            { caption: '📱 Карточка с красивыми формулами — открывается в 1 тап на любом телефоне.' }
          );
        } catch (e) {
          console.warn('Telegram tasks delivery warning:', e.message);
        }
      }

      const token = makeDownloadToken(order.id);
      return {
        order: {
          id: order.id,
          kind: 'tasks',
          title: order.title,
          markdown,
          bodyHtml: renderMarkdownWithMathToHtml(markdown),
          htmlUrl: `/api/orders/${order.id}/download?token=${token}&fmt=html`,
          mdUrl: `/api/orders/${order.id}/download?token=${token}&fmt=md`,
        },
      };
    } catch (err) {
      cleanupTempFiles(tempToClean);
      throw err;
    }
  };

  if (req.query.async === '1') {
    const job = createAsyncJob(executeTasksPipeline);
    return res.json({ jobId: job.jobId, status: job.status, stage: job.stage });
  }
  try {
    res.json(await executeTasksPipeline());
  } catch (err) {
    res.status(500).json({ error: err.message || 'Не удалось решить задачи.' });
  }
});

// === MODE 2: GENERATE GROUPED QUESTIONS / TICKETS (.DOCX) ===
const ticketsUpload = upload.fields([
  { name: 'questionsFile', maxCount: 1 },
  { name: 'sourceFiles', maxCount: 2 },
  { name: 'titleFile', maxCount: 1 },
]);

app.post('/api/generate/tickets', ticketsUpload, async (req, res) => {
  const filesMap = req.files || {};
  const qFile = filesMap.questionsFile?.[0] || null;
  const uploadedSources = filesMap.sourceFiles || [];
  const uploadedTitle = filesMap.titleFile?.[0] || null;
  const tempToClean = [qFile, ...uploadedSources, uploadedTitle].filter(Boolean);

  const auth = resolveRequestUser(req);
  const quota = db.canRunRequest(auth.tgId, auth.isAdmin);
  if (!quota.allowed) {
    cleanupTempFiles(tempToClean);
    return res.status(402).json({
      code: 'NO_QUOTA',
      error: `Бесплатные запросы закончились. Оформите подписку за ${PRICE_SUBSCRIPTION_STARS} ⭐️, докупите 1 запрос за ${PRICE_SINGLE_REQUEST_STARS} ⭐️ или пригласите друга (+${REFERRAL_BONUS_REQUESTS} запросов бесплатно)!`,
    });
  }

  const subject = String(req.body.subject || 'Учебная дисциплина').trim();
  let questionsText = String(req.body.questionsText || '').trim();
  const answerVolume = ['short', 'medium', 'large'].includes(
    req.body.answerVolume || req.body.detailLevel
  )
    ? req.body.answerVolume || req.body.detailLevel
    : 'short';
  const sourceUrl = String(req.body.sourceUrl || '').trim();
  const formatOptions = parseJsonSafe(req.body.formatOptions, {});
  const titleData = parseJsonSafe(req.body.titleData, {});

  const executeTicketsPipeline = async (setStage = () => {}) => {
    try {
      if (qFile) {
        setStage('Извлекаем список вопросов из прикреплённого файла...');
        const ext = path.extname(qFile.originalname || '').toLowerCase();
        let fileQuestionsText = '';
        if (['.png', '.jpg', '.jpeg', '.webp'].includes(ext)) {
          const lines = await extractQuestionsFromImage(qFile.path);
          fileQuestionsText = lines.join('\n');
        } else {
          fileQuestionsText = await extractTextFromFile(qFile.path, qFile.originalname);
        }
        questionsText = [questionsText, fileQuestionsText].filter(Boolean).join('\n');
      }

      const parsedCheck = parseStructuredQuestionsInput(questionsText);
      if (parsedCheck.questions.length === 0) {
        const err = new Error('Добавьте список вопросов текстом или прикрепите файл с вопросами.');
        err.statusCode = 400;
        throw err;
      }

      setStage('Проверяем прикреплённые источники и материалы в интернете...');
      const sampleQuery = `${subject} ${parsedCheck.questions
        .slice(0, 2)
        .map((q) => q.question)
        .join(' ')}`.slice(0, 140);

      const { contextText: sourcesContext, usedLabels } = await gatherSourcesContext({
        sourceFiles: uploadedSources,
        sourceUrl,
        internetQuery: sampleQuery,
        enableInternetFallback: true,
      });

      setStage(`Генерируем ответы и группируем ${parsedCheck.questions.length} вопр. по блокам...`);
      const aiResult = await generateTicketAnswers({
        subject,
        rawQuestionsText: questionsText,
        answerVolume,
        sourcesContext,
      });

      let customTitleDocxPath = null;
      let titleReplacements = [];
      if (uploadedTitle) {
        const tAnalysis = await analyzeUploadedTitlePage({
          titleFilePath: uploadedTitle.path,
          originalName: uploadedTitle.originalname,
          userFields: { ...titleData, subject },
        });
        if (tAnalysis.mode === 'docx') {
          customTitleDocxPath = uploadedTitle.path;
          titleReplacements = tAnalysis.replacements;
        }
      }

      setStage('Собираем документ Word (.docx)...');
      const jobStamp = `${Date.now()}_${crypto.randomBytes(4).toString('hex')}`;
      const fullPath = path.join(generatedDir, `questions_${jobStamp}.docx`);

      const fullBuf = await buildTicketsDocx({
        subject,
        blocks: aiResult.blocks,
        formatOptions,
        titleData,
        customTitleDocxPath,
        titleReplacements,
      });

      fs.writeFileSync(fullPath, fullBuf);
      cleanupTempFiles(tempToClean);

      const consumed = db.consumeRequestQuota(auth.tgId, auth.isAdmin);

      const order = db.createOrder({
        tgId: auth.tgId,
        kind: 'tickets',
        title: `${subject || 'Вопросы'} (${aiResult.totalQuestions} вопр.)`,
        fullPath,
        summary: {
          totalQuestions: aiResult.totalQuestions,
          blocksCount: aiResult.blocks.length,
          volume: answerVolume,
          usedSources: usedLabels,
          consumedVia: consumed.method,
        },
      });

      await sendDocxToTelegramChat(auth.tgId, order);

      return {
        order: {
          id: order.id,
          kind: 'tickets',
          title: order.title,
          canRevise: false,
          totalQuestions: aiResult.totalQuestions,
          blocksCount: aiResult.blocks.length,
          usedSources: usedLabels,
          previewBlocks: aiResult.blocks.slice(0, 2).map((b) => ({
            blockTitle: b.blockTitle,
            items: (b.items || []).slice(0, 3),
          })),
          fullDownloadUrl: `/api/orders/${order.id}/download?token=${makeDownloadToken(order.id)}`,
        },
      };
    } catch (err) {
      cleanupTempFiles(tempToClean);
      throw err;
    }
  };

  if (req.query.async === '1') {
    const job = createAsyncJob(executeTicketsPipeline);
    return res.json({ jobId: job.jobId, status: job.status, stage: job.stage });
  }

  try {
    const payload = await executeTicketsPipeline();
    res.json(payload);
  } catch (err) {
    console.error('Questions generation error:', err);
    res.status(err.statusCode || 500).json({ error: err.message || 'Не удалось сгенерировать ответы.' });
  }
});

// === BILLING: 20* SUBSCRIPTION | 5* SINGLE REQUEST | 1* EXTRA REVISION ===
app.post('/api/billing/buy', async (req, res) => {
  try {
    const auth = resolveRequestUser(req);
    const plan = ['single', 'subscription', 'revision'].includes(req.body?.plan)
      ? req.body.plan
      : 'subscription';

    let stars = PRICE_SUBSCRIPTION_STARS;
    let title = `Подписка на ${SUBSCRIPTION_DAYS} дней (безлимит работ)`;
    let description = `Полный доступ на ${SUBSCRIPTION_DAYS} дней к генерации отчётов и ответов на вопросы в Word (.docx).`;

    if (plan === 'single') {
      stars = PRICE_SINGLE_REQUEST_STARS;
      title = '1 запрос на генерацию Word (.docx)';
      description = '1 полный документ Word (.docx): отчёт со своим титульником или ответы на все вопросы.';
    } else if (plan === 'revision') {
      stars = PRICE_REVISION_STARS;
      title = '1 дополнительная правка отчёта';
      description = 'Мгновенная правка раздела, таблицы, кода или текста отчёта сверх бесплатного часового лимита.';
    }

    if (!bot || !HAS_VALID_BOT_TOKEN) {
      if (auth.isAdmin) {
        if (plan === 'single') db.addFreeCredits(auth.tgId, 1);
        else if (plan === 'revision') db.addPaidRevisionCredits(auth.tgId, 1);
        else db.activateSubscription(auth.tgId, SUBSCRIPTION_DAYS);
        return res.json({ unlocked: true, plan });
      }
      return res.status(400).json({
        error: 'Укажите BOT_TOKEN от @BotFather в файле .env для приёма Telegram Stars.',
      });
    }

    const invoiceUrl = await bot.api.createInvoiceLink(
      title,
      description,
      JSON.stringify({ type: plan, tgId: auth.tgId }),
      '',
      'XTR',
      [{ label: title, amount: stars }]
    );

    res.json({ invoiceUrl, stars, plan });
  } catch (err) {
    console.error('Billing error:', err);
    res.status(500).json({ error: err.message || 'Ошибка создания счёта Telegram Stars.' });
  }
});

app.post('/api/orders/:id/send-to-chat', async (req, res) => {
  const auth = resolveRequestUser(req);
  const order = db.getOrder(req.params.id);
  if (!order) return res.status(404).json({ error: 'Документ не найден' });
  const sent = await sendDocxToTelegramChat(auth.tgId, order);
  res.json({ sent });
});

app.get('/api/orders/:id/download', (req, res) => {
  const order = db.getOrder(req.params.id);
  if (!order) return res.status(404).send('Файл не найден');

  if (req.query.token !== makeDownloadToken(order.id)) {
    return res.status(403).send('Недействительная ссылка на скачивание');
  }

  if (!order.full_path || !fs.existsSync(order.full_path)) {
    return res.status(404).send('Файл устарел или удалён');
  }

  if (order.kind === 'tasks') {
    const summary = parseJsonSafe(order.summary_json, {});
    if (req.query.fmt === 'md' && summary.mdPath && fs.existsSync(summary.mdPath)) {
      res.setHeader('Content-Type', 'text/markdown; charset=utf-8');
      res.setHeader('Content-Disposition', `attachment; filename="reshenie.md"`);
      return fs.createReadStream(summary.mdPath).pipe(res);
    }
    res.setHeader('Content-Type', 'text/html; charset=utf-8');
    return fs.createReadStream(order.full_path).pipe(res);
  }

  const prefix = order.kind === 'report' ? 'Отчет' : 'Ответы';
  const revSuffix = order.revision_count > 0 ? `_ред${order.revision_count}` : '';
  const fileName = `${prefix}_${sanitizeFileName(order.title)}${revSuffix}.docx`;

  res.setHeader(
    'Content-Type',
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
  );
  res.setHeader(
    'Content-Disposition',
    `attachment; filename="document.docx"; filename*=UTF-8''${encodeURIComponent(fileName)}`
  );
  fs.createReadStream(order.full_path).pipe(res);
});

async function waitForPublicUrlReady(candidateUrl, maxAttempts = 15) {
  for (let i = 1; i <= maxAttempts; i++) {
    try {
      const ctrl = new AbortController();
      const t = setTimeout(() => ctrl.abort(), 3000);
      const res = await fetch(`${candidateUrl}/api/health`, { signal: ctrl.signal });
      clearTimeout(t);
      if (res.ok) return true;
    } catch {}
    await new Promise((r) => setTimeout(r, 1000));
  }
  return false;
}

/**
 * Prevents Windows from putting CPU/Wi-Fi into idle standby while the bot server is running
 * (display can still turn off normally).
 */
function startWindowsKeepAwake() {
  if (process.platform !== 'win32') return;
  try {
    const psCode = [
      `$sig = '[DllImport("kernel32.dll")] public static extern uint SetThreadExecutionState(uint esFlags);'`,
      `$t = Add-Type -MemberDefinition $sig -Name 'WinPower' -Namespace 'KeepAwake' -PassThru`,
      `[void]$t::SetThreadExecutionState(0x80000001)`,
      `[void][Console]::In.Read()`,
    ].join('; ');
    const child = spawn('powershell.exe', ['-NoProfile', '-NonInteractive', '-Command', psCode], {
      stdio: ['pipe', 'ignore', 'ignore'],
      windowsHide: true,
    });
    child.unref();
    process.on('exit', () => {
      try {
        child.kill();
      } catch {}
    });
    console.log('🔋 Защита от спящего режима Windows активна (сервер не уснёт в фоне)');
  } catch (e) {
    console.warn('Keep-awake warning:', e.message);
  }
}

async function syncTelegramMenuButton() {
  if (!bot || !HAS_VALID_BOT_TOKEN || !PUBLIC_URL.startsWith('https://')) return;
  const menuBtn = {
    type: 'web_app',
    text: '🎓 СтудГОСТ',
    web_app: { url: PUBLIC_URL },
  };

  try {
    await bot.api.setChatMenuButton({ menu_button: menuBtn });
    console.log(`🔗 Кнопка меню Telegram обновлена: ${PUBLIC_URL}`);
  } catch (e) {
    console.warn('Menu button warning:', e.message);
  }

  // Refresh per-chat menu buttons for recent users so mobile Telegram drops cached URLs immediately
  const recentUsers = db.listRecentUserIds(40);
  for (const uid of recentUsers) {
    await bot.api
      .setChatMenuButton({ chat_id: Number(uid), menu_button: menuBtn })
      .catch(() => {});
  }

  // Live-update existing WebApp inline buttons already sitting in users' chats!
  const trackedMsgs = db.listRecentWebAppMessages(60);
  let updatedCount = 0;
  for (const row of trackedMsgs) {
    const markup =
      row.btn_kind === 'report_doc'
        ? buildOrderKeyboard('report', row.order_id)
        : row.btn_kind === 'other_doc'
        ? buildOrderKeyboard('tickets', row.order_id)
        : buildMainKeyboard(row.chat_id);
    if (!markup) continue;
    try {
      await bot.api.editMessageReplyMarkup(row.chat_id, row.message_id, {
        reply_markup: markup,
      });
      updatedCount += 1;
    } catch (err) {
      const msg = String(err.message || '');
      if (/message to edit not found|message can't be edited|chat not found/i.test(msg)) {
        db.removeWebAppMessage(row.chat_id, row.message_id);
      }
    }
  }
  if (updatedCount > 0) {
    console.log(`🔄 Автоматически обновлены ссылки в ${updatedCount} кнопках чата Telegram`);
  }
}

function persistPublicUrlToEnv(newUrl) {
  try {
    const envPath = path.join(__dirname, '..', '.env');
    if (!fs.existsSync(envPath)) return;
    const raw = fs.readFileSync(envPath, 'utf8');
    const updated = /^PUBLIC_URL=/m.test(raw)
      ? raw.replace(/^PUBLIC_URL=.*$/m, `PUBLIC_URL=${newUrl}`)
      : `${raw.trimEnd()}\nPUBLIC_URL=${newUrl}\n`;
    fs.writeFileSync(envPath, updated, 'utf8');
  } catch (e) {
    console.warn('Could not persist PUBLIC_URL to .env:', e.message);
  }
}

/**
 * Multi-provider self-healing HTTPS Tunnel supervisor for local hosting:
 * 1) Primary: Cloudflare Tunnel (tools/cloudflared --protocol http2)
 * 2) Automatic instant failover: OpenSSH localhost.run (https://*.lhr.life) if Cloudflare returns 429 rate-limit
 * Waits for external DNS/HTTPS 200 OK before updating PUBLIC_URL, Telegram Menu Button, and existing chat buttons.
 */
function startSelfHealingTunnel() {
  const isCustomPermanentDomain =
    PUBLIC_URL.startsWith('https://') &&
    !PUBLIC_URL.includes('trycloudflare.com') &&
    !PUBLIC_URL.includes('lhr.life') &&
    !PUBLIC_URL.includes('localhost');
  if (isCustomPermanentDomain) return;

  const cfExeName = process.platform === 'win32' ? 'cloudflared.exe' : 'cloudflared';
  const cfBinPath = path.join(__dirname, '..', 'tools', cfExeName);
  const hasCloudflared = fs.existsSync(cfBinPath);

  let activeChild = null;
  let restarting = false;
  let consecutiveFailures = 0;
  let pendingCandidate = '';
  let currentChildHasLiveUrl = false;
  let cloudflaredCooldownUntil = 0;

  const activateCandidateUrl = async (candidate, childRef, providerLabel) => {
    if (!candidate || candidate === PUBLIC_URL || candidate === pendingCandidate) return;
    pendingCandidate = candidate;
    const ready = await waitForPublicUrlReady(candidate, 18);
    if (activeChild !== childRef) return;
    if (!ready) {
      console.warn(`⚠️ Адрес ${candidate} не ответил 200 OK — переключаем провайдера туннеля...`);
      restarting = true;
      try {
        childRef.kill();
      } catch {}
      return;
    }
    PUBLIC_URL = candidate;
    currentChildHasLiveUrl = true;
    consecutiveFailures = 0;
    console.log(`✅ Публичный HTTPS Mini App [${providerLabel}] (200 OK): ${PUBLIC_URL}`);
    persistPublicUrlToEnv(PUBLIC_URL);
    await syncTelegramMenuButton();
  };

  const spawnSshFallback = () => {
    restarting = false;
    pendingCandidate = '';
    currentChildHasLiveUrl = false;
    console.log('🌐 Запуск резервного HTTPS-туннеля (OpenSSH localhost.run)...');
    const nullHosts = process.platform === 'win32' ? 'NUL' : '/dev/null';
    const child = spawn(
      'ssh',
      [
        '-T',
        '-o',
        'StrictHostKeyChecking=no',
        '-o',
        `UserKnownHostsFile=${nullHosts}`,
        '-o',
        'ServerAliveInterval=25',
        '-o',
        'ExitOnForwardFailure=yes',
        '-R',
        `80:127.0.0.1:${PORT}`,
        'nokey@localhost.run',
      ],
      {
        stdio: ['ignore', 'pipe', 'pipe'],
        windowsHide: true,
      }
    );
    activeChild = child;

    const handleSshLog = (chunk) => {
      const text = chunk.toString();
      const m = text.match(/https:\/\/[a-z0-9.-]+\.lhr\.life/i);
      if (m) {
        activateCandidateUrl(m[0].replace(/\/+$/, ''), child, 'localhost.run');
      }
    };

    child.stdout.on('data', handleSshLog);
    child.stderr.on('data', handleSshLog);
    child.on('error', (err) => {
      console.warn('SSH tunnel error:', err.message);
    });
    child.on('exit', () => {
      if (activeChild === child) activeChild = null;
      setTimeout(spawnNextTunnel, 4000);
    });
  };

  const spawnCloudflared = () => {
    restarting = false;
    pendingCandidate = '';
    currentChildHasLiveUrl = false;
    let gotUrl = false;
    console.log('🌐 Запуск HTTPS-туннеля Cloudflare (HTTP/2)...');
    const child = spawn(
      cfBinPath,
      ['tunnel', '--url', `http://127.0.0.1:${PORT}`, '--no-autoupdate', '--protocol', 'http2'],
      {
        stdio: ['ignore', 'pipe', 'pipe'],
        windowsHide: true,
      }
    );
    activeChild = child;

    const provisionTimer = setTimeout(() => {
      if (!gotUrl && activeChild === child && !restarting) {
        console.warn('⚠️ Cloudflare не выдал URL за 18 сек — переключаемся на резервный HTTPS-туннель (OpenSSH)...');
        cloudflaredCooldownUntil = Date.now() + 10 * 60 * 1000;
        restarting = true;
        try {
          child.kill();
        } catch {}
      }
    }, 18000);
    provisionTimer.unref?.();

    const handleCfLog = (chunk) => {
      const text = chunk.toString();
      const urlMatch = text.match(/https:\/\/[a-z0-9-]+\.trycloudflare\.com/i);
      if (urlMatch) {
        gotUrl = true;
        clearTimeout(provisionTimer);
        activateCandidateUrl(urlMatch[0].replace(/\/+$/, ''), child, 'Cloudflare');
      }
      if (/status\s*429|Tunnelstore request failed/i.test(text)) {
        clearTimeout(provisionTimer);
        console.warn('⚠️ Cloudflare временно ограничил выдачу quick-туннелей (429) — мгновенный переход на резервный HTTPS-туннель!');
        cloudflaredCooldownUntil = Date.now() + 10 * 60 * 1000; // 10 min cooldown
        restarting = true;
        try {
          child.kill();
        } catch {}
      } else if (/Unauthorized:\s*Tunnel not found/i.test(text) && !restarting) {
        clearTimeout(provisionTimer);
        console.warn('⚠️ Cloudflare закрыл временный туннель — автоматическое пересоздание...');
        restarting = true;
        try {
          child.kill();
        } catch {}
      }
    };

    child.stdout.on('data', handleCfLog);
    child.stderr.on('data', handleCfLog);
    child.on('exit', () => {
      clearTimeout(provisionTimer);
      if (activeChild === child) activeChild = null;
      setTimeout(spawnNextTunnel, cloudflaredCooldownUntil > Date.now() ? 500 : 3500);
    });
  };

  const spawnNextTunnel = () => {
    if (hasCloudflared && Date.now() >= cloudflaredCooldownUntil) {
      spawnCloudflared();
    } else {
      spawnSshFallback();
    }
  };

  spawnNextTunnel();

  // Periodic external reachability watchdog every 40s (only checks once current child's URL is active!)
  setInterval(async () => {
    if (
      !currentChildHasLiveUrl ||
      (!PUBLIC_URL.includes('trycloudflare.com') && !PUBLIC_URL.includes('lhr.life')) ||
      restarting ||
      !activeChild
    ) {
      return;
    }
    try {
      const ctrl = new AbortController();
      const t = setTimeout(() => ctrl.abort(), 8000);
      const res = await fetch(`${PUBLIC_URL}/api/health`, { signal: ctrl.signal });
      clearTimeout(t);
      if (res.ok) {
        consecutiveFailures = 0;
        return;
      }
      consecutiveFailures += 1;
    } catch {
      consecutiveFailures += 1;
    }

    if (consecutiveFailures >= 2 && activeChild && !restarting) {
      console.warn('⚠️ Внешняя проверка PUBLIC_URL не прошла 2 раза подряд — перезапуск туннеля...');
      consecutiveFailures = 0;
      restarting = true;
      try {
        activeChild.kill();
      } catch {}
    }
  }, 35000).unref();
}

const TARGET_BOT_NAME = 'СтудГОСТ • Отчёты и лабы';
const TARGET_BOT_SHORT_DESC =
  '🎓 Готовые отчёты, лабы и билеты в Word по ГОСТу со своим титульником ВУЗа за минуту. 2 работы бесплатно!';
const TARGET_BOT_DESC = [
  '🎓 СтудГОСТ — твой академический помощник в Telegram!',
  '',
  'Что умеет бот:',
  '• 📄 Отчёты, лабораторные и рефераты в Word (.docx) по ГОСТу',
  '• 🏛 Вшивает титульник твоего ВУЗа или колледжа 1-в-1',
  '• 📊 Строит чёрно-белые таблицы ГОСТ и вставляет скриншоты',
  '• ✏️ Бесплатные правки любого раздела',
  '• 📝 Ответы на билеты в Word и решение задач по фото',
  '',
  '🎁 Нажми «Старт» — первые 2 работы полностью бесплатно!',
].join('\n');

async function syncTelegramBotProfile() {
  if (!bot || !HAS_VALID_BOT_TOKEN) return;
  try {
    const curName = await bot.api.getMyName();
    if (curName?.name !== TARGET_BOT_NAME) {
      await bot.api.setMyName(TARGET_BOT_NAME);
      console.log(`✨ Название бота в Telegram обновлено: ${TARGET_BOT_NAME}`);
    }
  } catch (e) {
    console.warn('setMyName warning:', e.message);
  }
  try {
    const curShort = await bot.api.getMyShortDescription();
    if (curShort?.short_description !== TARGET_BOT_SHORT_DESC) {
      await bot.api.setMyShortDescription(TARGET_BOT_SHORT_DESC);
    }
  } catch (e) {
    console.warn('setMyShortDescription warning:', e.message);
  }
  try {
    const curDesc = await bot.api.getMyDescription();
    if (curDesc?.description !== TARGET_BOT_DESC) {
      await bot.api.setMyDescription(TARGET_BOT_DESC);
    }
  } catch (e) {
    console.warn('setMyDescription warning:', e.message);
  }
  try {
    await bot.api.setMyCommands([
      { command: 'start', description: '🎓 Открыть СтудГОСТ и меню' },
      { command: 'support', description: '💬 Техподдержка и связь с автором' },
      { command: 'paysupport', description: '⭐️ Вопросы по оплате Stars' },
    ]);
  } catch (e) {
    console.warn('setMyCommands warning:', e.message);
  }
}

// === TELEGRAM BOT ===
async function startTelegramBot() {
  if (!HAS_VALID_BOT_TOKEN) {
    console.log(
      'ℹ️  BOT_TOKEN пока не задан в .env — веб-приложение Mini App работает в локальном режиме!'
    );
    return;
  }

  bot = new Bot(BOT_TOKEN);

  try {
    const me = await bot.api.getMe();
    botUsername = me.username || botUsername;
    console.log(`🤖 Telegram-бот подключен: @${botUsername}`);
    await syncTelegramBotProfile();
    if (PUBLIC_URL.startsWith('https://') && (await waitForPublicUrlReady(PUBLIC_URL, 1))) {
      await syncTelegramMenuButton();
    }
  } catch (err) {
    console.error('❌ Ошибка подключения BOT_TOKEN:', err.message);
    return;
  }

  bot.command('start', async (ctx) => {
    const payload = (ctx.match || '').trim();
    let referredBy = null;
    if (payload.startsWith('ref_')) referredBy = payload.slice(4);

    const { user, referralRewardTriggeredFor, bonusPerFriend } = db.upsertUser({
      tgId: ctx.from.id,
      username: ctx.from.username || '',
      firstName: ctx.from.first_name || 'Студент',
      referredBy,
    });

    if (referralRewardTriggeredFor) {
      bot.api
        .sendMessage(
          referralRewardTriggeredFor,
          `🎉 Друг запустил бота по твоей ссылке! Тебе начислено **+${bonusPerFriend} бесплатных запросов**!`,
          { parse_mode: 'Markdown' }
        )
        .catch(() => {});
    }

    const isSub = db.hasActiveSubscription(user);
    const statusLine = isSub
      ? `🌟 Ваш статус: **PRO-подписка** до ${new Date(user.subscription_until).toLocaleDateString('ru-RU')}`
      : `🎁 Ваш баланс: **${user.free_credits} беспл. запр.**`;

    const welcome = [
      `👋 Привет, **${ctx.from.first_name || 'студент'}**!`,
      '',
      '🚀 **Как пользоваться «СтудГОСТ»:**',
      'Нажмите кнопку **«🎓 Открыть СтудГОСТ»** ниже — вся работа и правки проходят внутри мини-приложения.',
      '',
      '📚 **Что умеет приложение:**',
      '• 📄 **Отчёты, лабы и рефераты** в Word (`.docx`) по ГОСТу',
      '• 🏛 **Ваш титульник ВУЗа** (из примера работы или шаблон ГОСТ)',
      '• 📊 **Таблицы ГОСТ и скриншоты** в нужных местах текста',
      '• ✏️ **Правки разделов** (5 бесплатных в 1-й час, история сохраняется)',
      '• 📝 **Ответы на билеты** (`.docx`) и **решение задач** по тексту/фото',
      '',
      '💎 **Тарифы:**',
      `• Первые **${INITIAL_FREE_REQUESTS} запроса** — бесплатно`,
      `• 1 запрос — **${PRICE_SINGLE_REQUEST_STARS} ⭐️**  |  Безлимит на 30 дней — **${PRICE_SUBSCRIPTION_STARS} ⭐️**`,
      `• За каждого друга — **+${REFERRAL_BONUS_REQUESTS} запросов бесплатно**`,
      '',
      statusLine,
    ].join('\n');

    const sent = await ctx.reply(welcome, {
      parse_mode: 'Markdown',
      reply_markup: buildMainKeyboard(ctx.from.id),
    });
    if (sent && sent.message_id) {
      db.saveWebAppMessage({ chatId: ctx.from.id, messageId: sent.message_id, btnKind: 'main' });
    }
  });

  bot.on('message:text', async (ctx, next) => {
    if ((ctx.message.text || '').startsWith('/')) return next();
    const sent = await ctx.reply(
      [
        '🎓 **Откройте мини-приложение по кнопке ниже**',
        '',
        'Внутри приложения можно:',
        '• создать отчёт, лабу или реферат в Word',
        '• собрать ответы на билеты или решить задачи',
        '• внести правку в любой созданный отчёт',
      ].join('\n'),
      {
        parse_mode: 'Markdown',
        reply_markup: buildMainKeyboard(ctx.from.id),
      }
    );
    if (sent && sent.message_id) {
      db.saveWebAppMessage({ chatId: ctx.from.id, messageId: sent.message_id, btnKind: 'main' });
    }
  });

  const sendSupportInfo = async (ctx) => {
    const sup = getSupportContact();
    const kb = new InlineKeyboard().url(`💬 Написать в техподдержку (${sup.username})`, sup.url);
    await ctx.reply(
      [
        '💬 **Техподдержка «СтудГОСТ»**',
        '',
        `Если возник вопрос по отчёту, титульнику или оплате Stars — напишите напрямую создателю бота: **${sup.username}**`,
        '',
        'Отвечаем максимально быстро!',
      ].join('\n'),
      { parse_mode: 'Markdown', reply_markup: kb }
    );
  };

  bot.command('support', sendSupportInfo);
  bot.command('paysupport', sendSupportInfo);

  bot.command('feedbacks', async (ctx) => {
    if (!isUserAdmin(ctx.from.id, ctx.from.username)) return;
    const rows = db.listRecentFeedback(10);
    if (!rows.length) {
      return ctx.reply('💬 Пока нет ни одного комментария от пользователей.');
    }
    const text = rows
      .map((r, i) => {
        const who = r.username ? `@${r.username}` : r.first_name || r.tg_id;
        return `${i + 1}. **${who}** — «${r.title}»\n${r.feedback_rating ? `⭐ ${r.feedback_rating} ` : ''}${
          r.feedback_comment ? `💬 ${r.feedback_comment}` : ''
        }`;
      })
      .join('\n\n');
    await ctx.reply(`💬 **Последние комментарии к отчётам:**\n\n${text}`, {
      parse_mode: 'Markdown',
    });
  });

  bot.command('admin_on', async (ctx) => {
    if (!isOwner(ctx.from.id)) return;
    OWNER_PREVIEW_AS_USER.delete(String(ctx.from.id));
    await ctx.reply(
      `⚡ Режим владельца включён (${ctx.from.id}): безлимитные тесты генерации и правок! Проверить глазами обычного студента: /admin_off.`
    );
  });

  bot.command('admin_off', async (ctx) => {
    if (!isOwner(ctx.from.id)) return;
    OWNER_PREVIEW_AS_USER.add(String(ctx.from.id));
    const u = db.getUser(ctx.from.id);
    await ctx.reply(
      `👤 Включён режим обычного студента (баланс: ${u.free_credits} запр.). Вернуть режим владельца: /admin_on.`
    );
  });

  bot.command('addadmin', async (ctx) => {
    if (!isOwner(ctx.from.id)) return;
    const target = (ctx.match || '').trim().split(/\s+/)[0];
    if (!target) {
      return ctx.reply('Использование: `/addadmin @username` (или `/addadmin 123456789`)', {
        parse_mode: 'Markdown',
      });
    }
    const added = db.addAdmin(target, ctx.from.id);
    if (!added) return ctx.reply('❌ Некорректный юзернейм или ID.');
    const label = added.usernameLower ? `@${added.usernameLower}` : `ID ${added.tgId}`;
    await ctx.reply(
      `✅ Пользователю **${label}** выдана админка (безлимитные генерации и правки, статистика /stats)!`,
      { parse_mode: 'Markdown' }
    );
  });

  bot.command('deladmin', async (ctx) => {
    if (!isOwner(ctx.from.id)) return;
    const target = (ctx.match || '').trim().split(/\s+/)[0];
    if (!target) {
      return ctx.reply('Использование: `/deladmin @username`', { parse_mode: 'Markdown' });
    }
    const removed = db.removeAdmin(target);
    if (removed > 0) {
      await ctx.reply(`🗑 Права админа сняты с **${target}**.`, { parse_mode: 'Markdown' });
    } else {
      await ctx.reply(`Пользователь ${target} не найден в списке админов.`);
    }
  });

  bot.command('admins', async (ctx) => {
    if (!isOwner(ctx.from.id)) return;
    const list = db.listAdmins();
    const lines = [
      '👑 **Владелец (.env):** ' + [...OWNER_IDS].join(', '),
      '',
      '🛡 **Назначенные админы (по юзу / ID):**',
      ...(list.length
        ? list.map(
            (a, i) =>
              `${i + 1}. ${a.username_lower ? '@' + a.username_lower : ''}${
                a.tg_id ? ` (ID: ${a.tg_id})` : ''
              }`
          )
        : ['— список пуст']),
      '',
      'Команды управления:',
      '`/addadmin @username` — выдать админку',
      '`/deladmin @username` — снять админку',
      '`/give @username 10` — выдать +10 запросов',
      '`/givesub @username 30` — выдать PRO на 30 дней',
    ];
    await ctx.reply(lines.join('\n'), { parse_mode: 'Markdown' });
  });

  bot.command('give', async (ctx) => {
    if (!isUserAdmin(ctx.from.id, ctx.from.username)) return;
    const [target, countRaw] = (ctx.match || '').trim().split(/\s+/);
    const count = Math.max(1, Number(countRaw || 5));
    if (!target) {
      return ctx.reply('Использование: `/give @username 10`', { parse_mode: 'Markdown' });
    }
    const user = db.findUserByTarget(target);
    if (!user) {
      return ctx.reply(
        `Пользователь ${target} ещё не запускал бота (/start). Попросите его нажать /start или выдайте ему админку заранее через /addadmin ${target}.`
      );
    }
    db.addFreeCredits(user.tg_id, count);
    await ctx.reply(`🎁 Пользователю **${target}** начислено **+${count} запросов**!`, {
      parse_mode: 'Markdown',
    });
    bot.api
      .sendMessage(user.tg_id, `🎁 Администратор начислил вам **+${count} бесплатных запросов**!`, {
        parse_mode: 'Markdown',
      })
      .catch(() => {});
  });

  bot.command('givesub', async (ctx) => {
    if (!isUserAdmin(ctx.from.id, ctx.from.username)) return;
    const [target, daysRaw] = (ctx.match || '').trim().split(/\s+/);
    const days = Math.max(1, Number(daysRaw || 30));
    if (!target) {
      return ctx.reply('Использование: `/givesub @username 30`', { parse_mode: 'Markdown' });
    }
    const user = db.findUserByTarget(target);
    if (!user) {
      return ctx.reply(`Пользователь ${target} ещё не запускал бота (/start).`);
    }
    const until = db.activateSubscription(user.tg_id, days);
    await ctx.reply(
      `🌟 Пользователю **${target}** выдана подписка PRO на ${days} дн. (до ${new Date(
        until
      ).toLocaleDateString('ru-RU')})!`,
      { parse_mode: 'Markdown' }
    );
    bot.api
      .sendMessage(
        user.tg_id,
        `🌟 Администратор активировал вам подписку **PRO на ${days} дней**!`,
        { parse_mode: 'Markdown' }
      )
      .catch(() => {});
  });

  bot.command('stats', async (ctx) => {
    if (!isUserAdmin(ctx.from.id, ctx.from.username)) return;
    const s = db.getStats();
    await ctx.reply(
      `📊 **Статистика «СтудГОСТ»**\n\n` +
        `👥 Пользователей: **${s.totalUsers}**\n` +
        `📄 Создано работ Word: **${s.totalOrders}**\n` +
        `✏️ Выполнено правок: **${s.totalRevisions}**\n` +
        `🌟 Активных подписок: **${s.activeSubs}**\n` +
        `⭐️ Заработано Stars: **${s.totalStars} ⭐️** (~$${s.approxUsd} / ~${s.approxRub} ₽)\n` +
        `🔥 За сегодня: **${s.todayStars} ⭐️**`,
      { parse_mode: 'Markdown' }
    );
  });

  bot.on('pre_checkout_query', async (ctx) => {
    await ctx.answerPreCheckoutQuery(true);
  });

  bot.on('message:successful_payment', async (ctx) => {
    const payment = ctx.message.successful_payment;
    const payload = parseJsonSafe(payment.invoice_payload, {});
    const tgId = String(payload.tgId || ctx.from.id);

    if (payload.type === 'single') {
      db.addFreeCredits(tgId, 1);
      db.recordPayment({
        tgId,
        packType: 'single',
        starsAmount: payment.total_amount,
        chargeId: payment.telegram_payment_charge_id,
      });
      await ctx.reply(
        `✅ Оплата ${PRICE_SINGLE_REQUEST_STARS} ⭐️ прошла! На баланс добавлен **+1 запрос** на создание Word.`,
        { parse_mode: 'Markdown', reply_markup: buildMainKeyboard(tgId) }
      );
      return;
    }

    if (payload.type === 'revision') {
      db.addPaidRevisionCredits(tgId, 1);
      db.recordPayment({
        tgId,
        packType: 'revision',
        starsAmount: payment.total_amount,
        chargeId: payment.telegram_payment_charge_id,
      });
      await ctx.reply(
        `✏️ Оплата ${PRICE_REVISION_STARS} ⭐️ прошла! Начислена **+1 правка отчёта** — нажмите «Применить правку» в приложении.`,
        { parse_mode: 'Markdown' }
      );
      return;
    }

    if (payload.type === 'subscription') {
      const untilIso = db.activateSubscription(tgId, SUBSCRIPTION_DAYS);
      db.recordPayment({
        tgId,
        packType: 'subscription',
        starsAmount: payment.total_amount,
        chargeId: payment.telegram_payment_charge_id,
      });
      await ctx.reply(
        `🌟 Подписка активирована до **${new Date(untilIso).toLocaleDateString(
          'ru-RU'
        )}**! Можете генерировать работы без ограничений.`,
        { parse_mode: 'Markdown', reply_markup: buildMainKeyboard(tgId) }
      );
    }
  });

  bot.catch((err) => {
    console.error('Bot runtime error:', err.message);
  });

  bot.start();
}

ensureStandardTitleTemplate(db)
  .then(() => {
    app.listen(PORT, () => {
      console.log(`🚀 Сервер и Mini App «СтудГОСТ» запущены: http://localhost:${PORT}`);
      startWindowsKeepAwake();
      startSelfHealingTunnel();
      startTelegramBot();
    });
  })
  .catch((err) => {
    console.error('Failed to initialize standard title template:', err);
  });
