// Сайт hroshi.alcorithm.co → ця таблиця.
// Сайт відкритий, але сторінка бюджету в ньому зашифрована, а цифр там немає зовсім.
// Ключ до сторінки і дані з таблиці цей код віддає (і записує зміни) лише тоді,
// коли запит несе дійсний вхід Google саме від власника таблиці
// (того, від чийого імені розгорнуто цей веб-застосунок).
//
// Розгортання: Розгорнути → Нове розгортання → Веб-застосунок,
//   «Виконувати як» = я, «Хто має доступ» = усі.
// «Усі» потрібно, щоб сайт міг достукатися сюди; пускає далі лише перевірка нижче.

const SITE_TAB = '_сайт';            // прихована вкладка: C1 = Client ID входу Google (на час заміни можна два через кому), C2 = ключ сторінки, C3 = пошта власника
const SITE_READ = ['Бюджет', 'Витрати', 'Категорії', 'Правила Mono', 'Контекст', '_план'];
const SITE_WRITE = ['Бюджет', 'Витрати', 'Правила Mono', 'Контекст'];

function doGet() {
  return json_({ ok: true });
}

function doPost(e) {
  let req;
  try {
    req = JSON.parse(e.postData.contents);
  } catch (x) {
    return json_({ error: 'bad_request' });
  }
  const who = checkGoogleToken_(req && req.token);
  if (!who.ok) return json_({ error: 'auth', why: who.why });
  try {
    if (req.op === 'key') return json_({ key: siteCell_('C2') });
    if (req.op === 'call') return json_({ payload: siteCall_(String(req.name || ''), req.args || {}) });
    return json_({ error: 'bad_op' });
  } catch (x) {
    return json_({ error: 'failed', message: String((x && x.message) || x) });
  }
}

// Перевіряє вхід Google: підпис і строк перевіряє сам Google (tokeninfo),
// тут — що токен виданий для нашого сайту і належить власникові таблиці.
function checkGoogleToken_(token) {
  if (typeof token !== 'string' || token.length < 100 || token.length > 4096) return { ok: false, why: 'no_token' };
  const cache = CacheService.getScriptCache();
  const key = 'idt_' + Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token, Utilities.Charset.UTF_8));
  if (cache.get(key) === 'ok') return { ok: true };

  const r = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(token),
    { muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) return { ok: false, why: 'invalid' };
  const t = JSON.parse(r.getContentText());
  const now = Math.floor(Date.now() / 1000);
  const exp = Number(t.exp);
  const clientIds = siteClientId_().split(/[\s,]+/).filter(String);
  const owner = siteCell_('C3').toLowerCase();

  if (clientIds.indexOf(String(t.aud || '')) < 0) return { ok: false, why: 'aud' };
  if (t.iss !== 'accounts.google.com' && t.iss !== 'https://accounts.google.com') return { ok: false, why: 'iss' };
  if (String(t.email_verified) !== 'true') return { ok: false, why: 'email' };
  if (!owner || String(t.email || '').toLowerCase() !== owner) return { ok: false, why: 'not_owner' };
  if (!(exp > now)) return { ok: false, why: 'expired' };

  cache.put(key, 'ok', Math.max(1, Math.min(exp - now, 3600)));
  return { ok: true };
}

function siteClientId_() {
  return siteCell_('C1');
}

// Рядок, що починається з = + - @, таблиця прийняла б за формулу. Сторінка формул не надсилає, тож це завжди текст
// (наприклад, назва магазину з банку). Дати, числа й порожні клітинки проходять як є.
function plain_(v) {
  if (typeof v !== 'string' || !/^\s*[=+\-@]/.test(v)) return v;
  return /^\s*[+-]?\d+([.,]\d+)?\s*$/.test(v) ? v : "'" + v;
}

function siteCell_(a1) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SITE_TAB);
  return sh ? String(sh.getRange(a1).getValue() || '').trim() : '';
}

// Ті самі три дії, що сторінка робила через Google Sheets у Claude.
function siteCall_(name, a) {
  const ss = SpreadsheetApp.getActive();
  const range = String(a.range || '');
  const m = /^(?:'((?:[^']|'')+)'|([^!']+))!([A-Z]+\d*(?::[A-Z]+\d*)?)$/.exec(range);
  if (!m) throw new Error('bad_range');
  const tab = (m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2]).trim();

  if (name === 'get_values') {
    if (SITE_READ.indexOf(tab) < 0) throw new Error('no_read');
    const v = ss.getRange(range).getDisplayValues();
    let n = v.length;
    while (n > 0 && v[n - 1].every(c => c === '')) n--;
    return { values: v.slice(0, n) };
  }

  if (SITE_WRITE.indexOf(tab) < 0) throw new Error('no_write');
  const values = a.values;
  if (!Array.isArray(values) || !values.length || !values.every(r => Array.isArray(r) && r.length === values[0].length && r.length > 0)) {
    throw new Error('bad_values');
  }
  values.forEach(r => r.forEach(c => {
    if (c !== null && typeof c !== 'string' && typeof c !== 'number' && typeof c !== 'boolean') throw new Error('bad_values');
  }));

  const safe = values.map(r => r.map(plain_));

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (name === 'update_values') {
      ss.getRange(range).offset(0, 0, values.length, values[0].length).setValues(safe);
      return { updatedCells: values.length * values[0].length };
    }
    if (name === 'append_values') {
      const sh = ss.getSheetByName(tab);
      safe.forEach(r => sh.appendRow(r));
      return { updatedRows: values.length };
    }
    throw new Error('bad_op');
  } finally {
    lock.releaseLock();
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
