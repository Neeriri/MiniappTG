const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const { DatabaseSync } = require('node:sqlite');

const dataDir = path.join(__dirname, '..', 'data');
if (!fs.existsSync(dataDir)) {
  fs.mkdirSync(dataDir, { recursive: true });
}

const dbPath = path.join(dataDir, 'app.db');
const db = new DatabaseSync(dbPath);

db.exec(`
  PRAGMA journal_mode = WAL;

  CREATE TABLE IF NOT EXISTS users (
    tg_id TEXT PRIMARY KEY,
    username TEXT DEFAULT '',
    first_name TEXT DEFAULT '',
    referred_by TEXT DEFAULT NULL,
    referral_count INTEGER DEFAULT 0,
    free_credits INTEGER DEFAULT 2,
    paid_revision_credits INTEGER DEFAULT 0,
    subscription_until TEXT DEFAULT NULL,
    saved_title_json TEXT DEFAULT '{}',
    saved_title_path TEXT DEFAULT '',
    saved_title_name TEXT DEFAULT '',
    created_at TEXT DEFAULT (datetime('now'))
  );

  CREATE TABLE IF NOT EXISTS orders (
    id TEXT PRIMARY KEY,
    tg_id TEXT NOT NULL,
    kind TEXT NOT NULL,
    title TEXT NOT NULL,
    price_stars INTEGER DEFAULT 0,
    status TEXT NOT NULL DEFAULT 'paid',
    preview_path TEXT DEFAULT '',
    full_path TEXT NOT NULL,
    summary_json TEXT DEFAULT '{}',
    report_state_json TEXT DEFAULT '{}',
    revision_count INTEGER DEFAULT 0,
    created_at_ms INTEGER DEFAULT 0,
    created_at TEXT DEFAULT (datetime('now'))
  );

  CREATE TABLE IF NOT EXISTS revisions (
    id TEXT PRIMARY KEY,
    tg_id TEXT NOT NULL,
    order_id TEXT NOT NULL,
    is_paid INTEGER DEFAULT 0,
    instruction TEXT DEFAULT '',
    created_at_ms INTEGER NOT NULL
  );

  CREATE TABLE IF NOT EXISTS payments (
    id TEXT PRIMARY KEY,
    tg_id TEXT NOT NULL,
    pack_type TEXT NOT NULL,
    stars_amount INTEGER NOT NULL,
    telegram_charge_id TEXT DEFAULT '',
    created_at TEXT DEFAULT (datetime('now'))
  );

  CREATE TABLE IF NOT EXISTS title_templates (
    id TEXT PRIMARY KEY,
    name TEXT NOT NULL,
    file_path TEXT NOT NULL,
    updated_at TEXT DEFAULT (datetime('now'))
  );

  CREATE TABLE IF NOT EXISTS admins (
    key TEXT PRIMARY KEY,
    username_lower TEXT DEFAULT '',
    tg_id TEXT DEFAULT '',
    added_by TEXT DEFAULT '',
    created_at TEXT DEFAULT (datetime('now'))
  );

  CREATE TABLE IF NOT EXISTS bot_webapp_messages (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    chat_id TEXT NOT NULL,
    message_id INTEGER NOT NULL,
    btn_kind TEXT NOT NULL DEFAULT 'main',
    order_id TEXT DEFAULT '',
    created_at_ms INTEGER NOT NULL,
    UNIQUE(chat_id, message_id)
  );
`);

// Safe schema migrations for existing SQLite databases
function ensureColumn(table, colName, colDef) {
  const cols = new Set(
    db
      .prepare(`PRAGMA table_info(${table})`)
      .all()
      .map((c) => c.name)
  );
  if (!cols.has(colName)) {
    db.exec(`ALTER TABLE ${table} ADD COLUMN ${colName} ${colDef}`);
  }
}

ensureColumn('users', 'subscription_until', 'TEXT DEFAULT NULL');
ensureColumn('users', 'saved_title_path', "TEXT DEFAULT ''");
ensureColumn('users', 'saved_title_name', "TEXT DEFAULT ''");
ensureColumn('users', 'saved_title_meta_json', "TEXT DEFAULT '{}'");
ensureColumn('users', 'paid_revision_credits', 'INTEGER DEFAULT 0');

ensureColumn('orders', 'price_stars', 'INTEGER DEFAULT 0');
ensureColumn('orders', 'preview_path', "TEXT DEFAULT ''");
ensureColumn('orders', 'report_state_json', "TEXT DEFAULT '{}'");
ensureColumn('orders', 'revision_count', 'INTEGER DEFAULT 0');
ensureColumn('orders', 'created_at_ms', 'INTEGER DEFAULT 0');
ensureColumn('orders', 'feedback_rating', "TEXT DEFAULT ''");
ensureColumn('orders', 'feedback_comment', "TEXT DEFAULT ''");
ensureColumn('orders', 'feedback_at', "TEXT DEFAULT ''");

function getInitialFreeRequests() {
  return Math.max(0, Number(process.env.INITIAL_FREE_REQUESTS ?? 2));
}

function getReferralBonusRequests() {
  return Math.max(1, Number(process.env.REFERRAL_BONUS_REQUESTS ?? 5));
}

function getFirstHourRevisionLimit() {
  return Math.max(1, Number(process.env.FREE_REVISIONS_FIRST_HOUR ?? 5));
}

function getNextHoursRevisionLimit() {
  return Math.max(1, Number(process.env.FREE_REVISIONS_NEXT_HOURS ?? 2));
}

function hasActiveSubscription(user) {
  if (!user || !user.subscription_until) return false;
  const exp = new Date(user.subscription_until).getTime();
  return !Number.isNaN(exp) && exp > Date.now();
}

function upsertUser({ tgId, username = '', firstName = '', referredBy = null }) {
  const idStr = String(tgId);
  const existing = db.prepare('SELECT * FROM users WHERE tg_id = ?').get(idStr);

  let referralRewardTriggeredFor = null;
  const bonusPerFriend = getReferralBonusRequests();
  const initialFree = getInitialFreeRequests();

  if (!existing) {
    let validReferrer = null;
    if (referredBy && String(referredBy) !== idStr) {
      const refUser = db.prepare('SELECT * FROM users WHERE tg_id = ?').get(String(referredBy));
      if (refUser) validReferrer = String(referredBy);
    }

    db.prepare(
      `INSERT INTO users (tg_id, username, first_name, referred_by, free_credits)
       VALUES (?, ?, ?, ?, ?)`
    ).run(idStr, username || '', firstName || '', validReferrer, initialFree);

    if (validReferrer) {
      db.prepare(
        `UPDATE users
         SET referral_count = referral_count + 1,
             free_credits = free_credits + ?
         WHERE tg_id = ?`
      ).run(bonusPerFriend, validReferrer);
      referralRewardTriggeredFor = validReferrer;
    }
  } else {
    db.prepare(
      `UPDATE users SET username = COALESCE(NULLIF(?, ''), username),
                        first_name = COALESCE(NULLIF(?, ''), first_name)
       WHERE tg_id = ?`
    ).run(username || '', firstName || '', idStr);
  }

  const user = db.prepare('SELECT * FROM users WHERE tg_id = ?').get(idStr);
  return { user, isNew: !existing, referralRewardTriggeredFor, bonusPerFriend };
}

function getUser(tgId) {
  const idStr = String(tgId);
  let user = db.prepare('SELECT * FROM users WHERE tg_id = ?').get(idStr);
  if (!user) user = upsertUser({ tgId: idStr }).user;
  return user;
}

function saveUserTitleProfile(tgId, titleData, savedFile = null) {
  const idStr = String(tgId);
  getUser(idStr);
  if (savedFile && savedFile.path) {
    db.prepare(
      `UPDATE users
       SET saved_title_json = ?,
           saved_title_path = ?,
           saved_title_name = ?,
           saved_title_meta_json = ?
       WHERE tg_id = ?`
    ).run(
      JSON.stringify(titleData || {}),
      savedFile.path,
      savedFile.originalName || path.basename(savedFile.path),
      JSON.stringify(savedFile.metadata || {}),
      idStr
    );
  } else {
    db.prepare('UPDATE users SET saved_title_json = ? WHERE tg_id = ?').run(
      JSON.stringify(titleData || {}),
      idStr
    );
  }
}

function clearSavedTitleFile(tgId) {
  const idStr = String(tgId);
  db.prepare(
    `UPDATE users SET saved_title_path = '', saved_title_name = '', saved_title_meta_json = '{}' WHERE tg_id = ?`
  ).run(idStr);
}

function upsertTitleTemplate({ id, name, filePath }) {
  db.prepare(
    `INSERT INTO title_templates (id, name, file_path, updated_at)
     VALUES (?, ?, ?, datetime('now'))
     ON CONFLICT(id) DO UPDATE SET
       name = excluded.name,
       file_path = excluded.file_path,
       updated_at = datetime('now')`
  ).run(String(id), String(name), String(filePath));
}

function getTitleTemplate(id = 'standard_gost') {
  return db.prepare('SELECT * FROM title_templates WHERE id = ?').get(String(id));
}

function normalizeTargetKey(raw) {
  const s = String(raw || '').trim();
  if (!s) return null;
  if (/^\d+$/.test(s)) {
    return { key: `id:${s}`, tgId: s, usernameLower: '' };
  }
  const cleanUser = s.replace(/^@+/, '').toLowerCase();
  if (!cleanUser) return null;
  return { key: `user:${cleanUser}`, tgId: '', usernameLower: cleanUser };
}

function addAdmin(rawTarget, addedBy = '') {
  const parsed = normalizeTargetKey(rawTarget);
  if (!parsed) return null;

  // Also link tg_id if user already exists in users table
  let resolvedTgId = parsed.tgId;
  let resolvedUsername = parsed.usernameLower;
  if (parsed.usernameLower) {
    const u = db
      .prepare('SELECT tg_id, username FROM users WHERE lower(username) = ?')
      .get(parsed.usernameLower);
    if (u) resolvedTgId = u.tg_id;
  } else if (parsed.tgId) {
    const u = db.prepare('SELECT tg_id, username FROM users WHERE tg_id = ?').get(parsed.tgId);
    if (u && u.username) resolvedUsername = u.username.toLowerCase();
  }

  db.prepare(
    `INSERT INTO admins (key, username_lower, tg_id, added_by)
     VALUES (?, ?, ?, ?)
     ON CONFLICT(key) DO UPDATE SET
       tg_id = COALESCE(NULLIF(excluded.tg_id, ''), admins.tg_id),
       username_lower = COALESCE(NULLIF(excluded.username_lower, ''), admins.username_lower)`
  ).run(parsed.key, resolvedUsername, resolvedTgId, String(addedBy));

  return { key: parsed.key, usernameLower: resolvedUsername, tgId: resolvedTgId };
}

function removeAdmin(rawTarget) {
  const parsed = normalizeTargetKey(rawTarget);
  if (!parsed) return 0;
  let changes = 0;
  if (parsed.usernameLower) {
    changes += db
      .prepare('DELETE FROM admins WHERE key = ? OR username_lower = ?')
      .run(parsed.key, parsed.usernameLower).changes;
  } else if (parsed.tgId) {
    changes += db
      .prepare('DELETE FROM admins WHERE key = ? OR tg_id = ?')
      .run(parsed.key, parsed.tgId).changes;
  }
  return changes;
}

function listAdmins() {
  return db.prepare('SELECT * FROM admins ORDER BY created_at DESC').all();
}

function isDbAdmin(tgId, username = '') {
  const idStr = String(tgId || '').trim();
  const uname = String(username || '')
    .replace(/^@+/, '')
    .toLowerCase()
    .trim();

  if (idStr && uname) {
    const row = db
      .prepare('SELECT 1 FROM admins WHERE tg_id = ? OR username_lower = ? LIMIT 1')
      .get(idStr, uname);
    return Boolean(row);
  }
  if (idStr) {
    const row = db.prepare('SELECT 1 FROM admins WHERE tg_id = ? LIMIT 1').get(idStr);
    return Boolean(row);
  }
  if (uname) {
    const row = db.prepare('SELECT 1 FROM admins WHERE username_lower = ? LIMIT 1').get(uname);
    return Boolean(row);
  }
  return false;
}

function findUserByTarget(rawTarget) {
  const parsed = normalizeTargetKey(rawTarget);
  if (!parsed) return null;
  if (parsed.tgId) {
    return db.prepare('SELECT * FROM users WHERE tg_id = ?').get(parsed.tgId);
  }
  return db
    .prepare('SELECT * FROM users WHERE lower(username) = ?')
    .get(parsed.usernameLower);
}

function addFreeCredits(tgId, count) {
  const idStr = String(tgId);
  getUser(idStr);
  db.prepare('UPDATE users SET free_credits = free_credits + ? WHERE tg_id = ?').run(
    Number(count),
    idStr
  );
}

function addPaidRevisionCredits(tgId, count = 1) {
  const idStr = String(tgId);
  getUser(idStr);
  db.prepare(
    'UPDATE users SET paid_revision_credits = paid_revision_credits + ? WHERE tg_id = ?'
  ).run(Number(count), idStr);
}

function activateSubscription(tgId, days = 30) {
  const idStr = String(tgId);
  const user = getUser(idStr);
  const baseTime = hasActiveSubscription(user)
    ? new Date(user.subscription_until).getTime()
    : Date.now();
  const nextExpiry = new Date(baseTime + Number(days) * 24 * 60 * 60 * 1000).toISOString();
  db.prepare('UPDATE users SET subscription_until = ? WHERE tg_id = ?').run(nextExpiry, idStr);
  return nextExpiry;
}

function canRunRequest(tgId, isAdmin = false) {
  if (isAdmin) return { allowed: true, reason: 'admin' };
  const user = getUser(tgId);
  if (hasActiveSubscription(user)) {
    return { allowed: true, reason: 'subscription', subscriptionUntil: user.subscription_until };
  }
  if (user.free_credits > 0) {
    return { allowed: true, reason: 'credit', remainingBefore: user.free_credits };
  }
  return { allowed: false, reason: 'no_quota' };
}

function consumeRequestQuota(tgId, isAdmin = false) {
  if (isAdmin) return { method: 'admin' };
  const user = getUser(tgId);
  if (hasActiveSubscription(user)) return { method: 'subscription' };
  if (user.free_credits > 0) {
    db.prepare(
      'UPDATE users SET free_credits = free_credits - 1 WHERE tg_id = ? AND free_credits > 0'
    ).run(String(tgId));
    return { method: 'credit' };
  }
  return { method: 'none' };
}

function createOrder({ tgId, kind, title, fullPath, summary, reportState = null, nowMs = Date.now() }) {
  const id = crypto.randomBytes(6).toString('hex');
  db.prepare(
    `INSERT INTO orders (id, tg_id, kind, title, price_stars, status, preview_path, full_path, summary_json, report_state_json, revision_count, created_at_ms)
     VALUES (?, ?, ?, ?, 0, 'paid', ?, ?, ?, ?, 0, ?)`
  ).run(
    id,
    String(tgId),
    kind,
    title,
    fullPath,
    fullPath,
    JSON.stringify(summary || {}),
    JSON.stringify(reportState || {}),
    Number(nowMs)
  );
  return getOrder(id);
}

function updateOrderAfterRevision({ orderId, fullPath, reportState }) {
  db.prepare(
    `UPDATE orders
     SET full_path = ?,
         preview_path = ?,
         report_state_json = ?,
         revision_count = revision_count + 1
     WHERE id = ?`
  ).run(fullPath, fullPath, JSON.stringify(reportState || {}), String(orderId));
  return getOrder(orderId);
}

function getOrder(orderId) {
  return db.prepare('SELECT * FROM orders WHERE id = ?').get(String(orderId));
}

function listUserOrders(tgId, limit = 20) {
  return db
    .prepare('SELECT * FROM orders WHERE tg_id = ? ORDER BY created_at_ms DESC, created_at DESC LIMIT ?')
    .all(String(tgId), Number(limit));
}

/**
 * Computes exact hourly revision quota for an order:
 *  - First 60 minutes from order creation: 5 free revisions per hour
 *  - After 60 minutes from order creation: 2 free revisions per rolling 60-minute window
 *  - Beyond free limit: can use paid_revision_credits (1 Star per revision)
 */
function getRevisionQuotaStatus(tgId, orderId, isAdmin = false, nowMs = Date.now()) {
  const idStr = String(tgId);
  const user = getUser(idStr);
  const order = getOrder(orderId);
  if (!order) {
    return { allowed: false, error: 'Отчёт не найден' };
  }

  const orderCreatedMs =
    order.created_at_ms && order.created_at_ms > 0
      ? Number(order.created_at_ms)
      : new Date(`${order.created_at}Z`).getTime() || nowMs;

  const isFirstHour = nowMs - orderCreatedMs <= 60 * 60 * 1000;
  const maxFreePerHour = isFirstHour ? getFirstHourRevisionLimit() : getNextHoursRevisionLimit();

  const oneHourAgoMs = nowMs - 60 * 60 * 1000;
  const recentFreeRows = db
    .prepare(
      `SELECT created_at_ms FROM revisions
       WHERE tg_id = ? AND order_id = ? AND is_paid = 0 AND created_at_ms > ?
       ORDER BY created_at_ms ASC`
    )
    .all(idStr, String(orderId), oneHourAgoMs);

  const usedFreeInWindow = recentFreeRows.length;
  const remainingFree = Math.max(0, maxFreePerHour - usedFreeInWindow);

  let minutesUntilNextFree = 0;
  if (remainingFree === 0 && recentFreeRows.length > 0) {
    const oldestInWindow = Number(recentFreeRows[0].created_at_ms);
    const msLeft = Math.max(0, oldestInWindow + 60 * 60 * 1000 - nowMs);
    minutesUntilNextFree = Math.max(1, Math.ceil(msLeft / 60000));
  }

  const paidCredits = Number(user.paid_revision_credits || 0);

  if (isAdmin) {
    return {
      allowed: true,
      method: 'admin',
      isFirstHour,
      maxFreePerHour,
      usedFreeInWindow,
      remainingFree,
      paidCredits,
      minutesUntilNextFree,
    };
  }

  if (remainingFree > 0) {
    return {
      allowed: true,
      method: 'free_hourly',
      isFirstHour,
      maxFreePerHour,
      usedFreeInWindow,
      remainingFree,
      paidCredits,
      minutesUntilNextFree: 0,
    };
  }

  if (paidCredits > 0) {
    return {
      allowed: true,
      method: 'paid_credit',
      isFirstHour,
      maxFreePerHour,
      usedFreeInWindow,
      remainingFree: 0,
      paidCredits,
      minutesUntilNextFree,
    };
  }

  return {
    allowed: false,
    method: 'need_1_star',
    isFirstHour,
    maxFreePerHour,
    usedFreeInWindow,
    remainingFree: 0,
    paidCredits: 0,
    minutesUntilNextFree,
  };
}

function consumeAndRecordRevision({ tgId, orderId, instruction = '', isAdmin = false, nowMs = Date.now() }) {
  const status = getRevisionQuotaStatus(tgId, orderId, isAdmin, nowMs);
  if (!status.allowed) {
    return { ok: false, status };
  }

  let isPaidFlag = 0;
  if (status.method === 'paid_credit') {
    isPaidFlag = 1;
    db.prepare(
      'UPDATE users SET paid_revision_credits = paid_revision_credits - 1 WHERE tg_id = ? AND paid_revision_credits > 0'
    ).run(String(tgId));
  }

  const revId = crypto.randomBytes(6).toString('hex');
  db.prepare(
    `INSERT INTO revisions (id, tg_id, order_id, is_paid, instruction, created_at_ms)
     VALUES (?, ?, ?, ?, ?, ?)`
  ).run(revId, String(tgId), String(orderId), isPaidFlag, instruction.slice(0, 500), Number(nowMs));

  return {
    ok: true,
    method: status.method,
    updatedStatus: getRevisionQuotaStatus(tgId, orderId, isAdmin, nowMs),
  };
}

function recordPayment({ tgId, packType, starsAmount, chargeId = '' }) {
  const id = crypto.randomBytes(8).toString('hex');
  db.prepare(
    `INSERT INTO payments (id, tg_id, pack_type, stars_amount, telegram_charge_id)
     VALUES (?, ?, ?, ?, ?)`
  ).run(id, String(tgId), packType, Number(starsAmount), chargeId || '');
  return id;
}

function getStats() {
  const totalUsers = db.prepare('SELECT COUNT(*) AS c FROM users').get().c;
  const totalOrders = db.prepare('SELECT COUNT(*) AS c FROM orders').get().c;
  const totalRevisions = db.prepare('SELECT COUNT(*) AS c FROM revisions').get().c;
  const activeSubs = db
    .prepare(
      "SELECT COUNT(*) AS c FROM users WHERE subscription_until IS NOT NULL AND datetime(subscription_until) > datetime('now')"
    )
    .get().c;
  const totalStars =
    db.prepare('SELECT COALESCE(SUM(stars_amount), 0) AS s FROM payments').get().s || 0;
  const todayStars =
    db
      .prepare(
        "SELECT COALESCE(SUM(stars_amount), 0) AS s FROM payments WHERE date(created_at) = date('now')"
      )
      .get().s || 0;

  return {
    totalUsers,
    totalOrders,
    totalRevisions,
    activeSubs,
    totalStars,
    todayStars,
    approxUsd: (totalStars * 0.013).toFixed(2),
    approxRub: Math.round(totalStars * 1.28),
  };
}

function saveWebAppMessage({ chatId, messageId, btnKind = 'main', orderId = '' }) {
  if (!chatId || !messageId) return;
  db.prepare(
    `INSERT INTO bot_webapp_messages (chat_id, message_id, btn_kind, order_id, created_at_ms)
     VALUES (?, ?, ?, ?, ?)
     ON CONFLICT(chat_id, message_id) DO UPDATE SET
       btn_kind = excluded.btn_kind,
       order_id = excluded.order_id,
       created_at_ms = excluded.created_at_ms`
  ).run(String(chatId), Number(messageId), String(btnKind), String(orderId || ''), Date.now());

  // Keep table compact (latest 120 tracked button messages)
  db.exec(`
    DELETE FROM bot_webapp_messages
    WHERE id NOT IN (
      SELECT id FROM bot_webapp_messages ORDER BY created_at_ms DESC LIMIT 120
    )
  `);
}

function listRecentWebAppMessages(limit = 60) {
  return db
    .prepare('SELECT * FROM bot_webapp_messages ORDER BY created_at_ms DESC LIMIT ?')
    .all(Number(limit));
}

function removeWebAppMessage(chatId, messageId) {
  db.prepare('DELETE FROM bot_webapp_messages WHERE chat_id = ? AND message_id = ?').run(
    String(chatId),
    Number(messageId)
  );
}

function listRecentUserIds(limit = 50) {
  return db
    .prepare('SELECT tg_id FROM users ORDER BY created_at DESC LIMIT ?')
    .all(Number(limit))
    .map((r) => r.tg_id)
    .filter((id) => /^\d+$/.test(String(id)));
}

function saveOrderFeedback({ orderId, tgId, rating = '', comment = '' }) {
  db.prepare(
    `UPDATE orders
     SET feedback_rating = ?,
         feedback_comment = ?,
         feedback_at = datetime('now')
     WHERE id = ? AND tg_id = ?`
  ).run(String(rating || ''), String(comment || ''), String(orderId), String(tgId));
  return getOrder(orderId);
}

function listRecentFeedback(limit = 20) {
  return db
    .prepare(
      `SELECT o.id, o.tg_id, o.title, o.kind, o.feedback_rating, o.feedback_comment, o.feedback_at,
              u.username, u.first_name
       FROM orders o
       LEFT JOIN users u ON u.tg_id = o.tg_id
       WHERE o.feedback_comment != '' OR o.feedback_rating != ''
       ORDER BY o.feedback_at DESC
       LIMIT ?`
    )
    .all(Number(limit));
}

module.exports = {
  hasActiveSubscription,
  upsertUser,
  getUser,
  saveUserTitleProfile,
  clearSavedTitleFile,
  upsertTitleTemplate,
  getTitleTemplate,
  addAdmin,
  removeAdmin,
  listAdmins,
  isDbAdmin,
  findUserByTarget,
  addFreeCredits,
  addPaidRevisionCredits,
  activateSubscription,
  canRunRequest,
  consumeRequestQuota,
  createOrder,
  updateOrderAfterRevision,
  getOrder,
  listUserOrders,
  getRevisionQuotaStatus,
  consumeAndRecordRevision,
  recordPayment,
  getStats,
  saveWebAppMessage,
  listRecentWebAppMessages,
  removeWebAppMessage,
  listRecentUserIds,
  saveOrderFeedback,
  listRecentFeedback,
};
