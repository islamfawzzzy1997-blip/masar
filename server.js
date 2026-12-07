'use strict';

const http = require('node:http');
const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');

const { openDb, seedIfEmpty, todayCairo, DEFAULT_TRIP_RATE, getSetting, setSetting } = require('./lib/db');
const { assignTrips, estimateMinutes, toMinutes } = require('./lib/assign');
const { AREAS, getArea, roadKm } = require('./lib/areas');
const { parseTable, buildXlsx } = require('./lib/xlsx');
const { createDelivery } = require('./lib/delivery');
const license = require('./lib/license');

const PORT = Number(process.env.PORT || 3000);
const MAX_TRIPS = Number(process.env.MAX_TRIPS || 5);
const DEMO_MODE = process.env.DEMO_MODE !== 'off';
const PUBLIC_DIR = path.join(__dirname, 'public');

// كلمة سر الإدارة — من متغير بيئة، وبافتراضي كلمة تجريبية مع تحذير عند التشغيل
const ADMIN_PASSWORD = process.env.ADMIN_PASSWORD || 'masar';
const ADMIN_PASSWORD_IS_DEFAULT = !process.env.ADMIN_PASSWORD;
const ADMIN_COOKIE = 'masar_admin';
const ADMIN_SESSION_DAYS = 7;

const delivery = createDelivery();

const db = openDb();
seedIfEmpty(db);

const DATA_DIR = path.join(__dirname, 'data');
function licenseStatus() {
  return license.status({ dataDir: DATA_DIR, db });
}

let lastAssign = null; // آخر نتيجة توزيع — بتُعرض في شاشة النتيجة

/* ---------- أدوات مساعدة ---------- */

const MIME = {
  '.html': 'text/html; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.ttf': 'font/ttf',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.ico': 'image/x-icon'
};

function sendJson(res, status, obj) {
  const body = JSON.stringify(obj);
  res.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' });
  res.end(body);
}

function readBody(req, limit = 12 * 1024 * 1024) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let size = 0;
    req.on('data', c => {
      size += c.length;
      if (size > limit) { reject(new Error('الملف أكبر من المسموح')); req.destroy(); return; }
      chunks.push(c);
    });
    req.on('end', () => resolve(Buffer.concat(chunks)));
    req.on('error', reject);
  });
}

async function readJson(req) {
  const buf = await readBody(req);
  if (!buf.length) return {};
  try { return JSON.parse(buf.toString('utf8')); } catch { throw new Error('بيانات غير صالحة'); }
}

/* ---------- جلسة الإدارة ---------- */

function parseCookies(req) {
  const header = req.headers.cookie || '';
  const out = {};
  for (const part of header.split(';')) {
    const i = part.indexOf('=');
    if (i < 0) continue;
    out[part.slice(0, i).trim()] = decodeURIComponent(part.slice(i + 1).trim());
  }
  return out;
}

function adminSession(req) {
  const token = parseCookies(req)[ADMIN_COOKIE];
  if (!token) return null;
  const row = db.prepare('SELECT * FROM admin_sessions WHERE token = ?').get(token);
  if (!row) return null;
  if (row.expires_at < Date.now()) {
    db.prepare('DELETE FROM admin_sessions WHERE token = ?').run(token);
    return null;
  }
  return row;
}

function requireAdmin(req, res) {
  if (adminSession(req)) return true;
  sendJson(res, 401, { ok: false, error: 'لازم تسجّل دخول الأول', auth: false });
  return false;
}

// حد بسيط لمحاولات الدخول: ٨ محاولات كل ١٠ دقايق لكل IP
const loginAttempts = new Map();
function tooManyAttempts(ip) {
  const rec = loginAttempts.get(ip);
  if (!rec || rec.resetAt < Date.now()) return false;
  return rec.count >= 8;
}
function noteAttempt(ip, ok) {
  const now = Date.now();
  const rec = loginAttempts.get(ip);
  if (ok) { loginAttempts.delete(ip); return; }
  if (!rec || rec.resetAt < now) loginAttempts.set(ip, { count: 1, resetAt: now + 10 * 60 * 1000 });
  else rec.count += 1;
}

function passwordMatches(input) {
  const a = Buffer.from(String(input || ''), 'utf8');
  const b = Buffer.from(ADMIN_PASSWORD, 'utf8');
  if (a.length !== b.length) return false;
  return crypto.timingSafeEqual(a, b);
}

function normalTime(value) {
  if (value == null || value === '') return null;
  const s = String(value).trim();
  let m = s.match(/^(\d{1,2}):(\d{2})(?::\d{2})?$/);
  if (m) {
    const h = Number(m[1]), mi = Number(m[2]);
    if (h > 23 || mi > 59) return null;
    return String(h).padStart(2, '0') + ':' + String(mi).padStart(2, '0');
  }
  m = s.match(/^(\d{1,2})(?::(\d{2}))?\s*(ص|م|am|pm)$/i);
  if (m) {
    const mins = Number(m[2] || 0);
    let h = Number(m[1]);
    const pm = /م|pm/i.test(m[3]);
    if (pm && h < 12) h += 12;
    if (!pm && h === 12) h = 0;
    return String(h).padStart(2, '0') + ':' + String(mins).padStart(2, '0');
  }
  const n = Number(s);
  if (Number.isFinite(n) && n >= 0) {
    if (n < 1) { // توقيت Excel (كسر من اليوم)
      const mins = Math.round(n * 24 * 60);
      return String(Math.floor(mins / 60) % 24).padStart(2, '0') + ':' + String(mins % 60).padStart(2, '0');
    }
    if (n < 24) {
      const h = Math.floor(n);
      const mi = Math.round((n - h) * 60);
      return String(h).padStart(2, '0') + ':' + String(mi).padStart(2, '0');
    }
  }
  return null;
}

function normalDate(value) {
  if (value == null || value === '') return todayCairo();
  const s = String(value).trim();
  let m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m) return s;
  m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  if (m) return `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
  const n = Number(s);
  if (Number.isFinite(n) && n > 20000 && n < 60000) {
    const d = new Date(Date.UTC(1899, 11, 30) + n * 86400000);
    return d.toISOString().slice(0, 10);
  }
  return todayCairo();
}

function normalArea(value) {
  if (!value) return null;
  const raw = String(value).trim();
  if (getArea(raw)) return raw;
  const stripped = raw.replace(/[أإآ]/g, 'ا').replace(/ة$/, 'ه').replace(/\s+/g, ' ');
  for (const a of AREAS) {
    const n = a.name.replace(/[أإآ]/g, 'ا').replace(/ة$/, 'ه').replace(/\s+/g, ' ');
    if (n === stripped) return a.name;
  }
  return null;
}

function nextTripCode() {
  const row = db.prepare(`SELECT code FROM trips WHERE code LIKE 'TR-%' ORDER BY id DESC LIMIT 1`).get();
  const n = row ? Number(String(row.code).replace(/\D/g, '')) + 1 : 1001;
  return 'TR-' + String(n);
}

/* ---------- قراءة الحالة ---------- */

function companyMap() {
  const map = new Map();
  for (const c of db.prepare('SELECT id, name FROM companies WHERE active = 1').all()) map.set(c.id, c);
  return map;
}

function buildState(dateParam) {
  const date = dateParam || todayCairo();
  const tripRate = getSetting(db, 'trip_rate', DEFAULT_TRIP_RATE);
  const COMPANY_MAP = companyMap();
  const drivers = db.prepare('SELECT * FROM drivers WHERE active = 1 ORDER BY id').all();
  const trips = db.prepare('SELECT * FROM trips WHERE trip_date = ? ORDER BY time, id').all(date);
  const byDriver = new Map(drivers.map(d => [d.id, []]));

  const tripRows = trips.map(t => {
    const driver = drivers.find(d => d.id === t.driver_id);
    const row = {
      id: t.id,
      code: t.code,
      from_area: t.from_area,
      from_address: t.from_address,
      to_area: t.to_area,
      to_address: t.to_address,
      time: t.time,
      end_time: minutesToClock(toMinutes(t.time) + estimateMinutes(t.distance_km)),
      passengers: t.passengers,
      distance_km: t.distance_km,
      driver_id: t.driver_id,
      driver_name: driver ? driver.name : null,
      company_id: t.company_id || null,
      company_name: (COMPANY_MAP.get(t.company_id) || {}).name || null,
      status: t.status,
      notes: t.notes
    };
    if (t.driver_id && byDriver.has(t.driver_id)) byDriver.get(t.driver_id).push(row);
    return row;
  });

  const driverRows = drivers.map(d => ({
    id: d.id,
    name: d.name,
    phone: d.phone,
    area: d.area,
    car: d.car,
    plate: d.plate,
    load: byDriver.get(d.id).length,
    max_trips: MAX_TRIPS,
    rating: driverRating(d.id),
    areas_count: new Set(byDriver.get(d.id).map(t => t.from_area)).size,
    rate: d.rate == null ? tripRate : d.rate,
    done: byDriver.get(d.id).filter(t => t.status === 'done').length,
    trips: byDriver.get(d.id)
  }));

  const assigned = tripRows.filter(t => t.driver_id).length;
  return {
    date,
    today: todayCairo(),
    kpis: {
      total: tripRows.length,
      assigned,
      unassigned: tripRows.length - assigned,
      drivers: driverRows.length,
      started: tripRows.filter(t => t.status === 'started').length,
      done: tripRows.filter(t => t.status === 'done').length
    },
    drivers: driverRows,
    trips: tripRows,
    areas: AREAS.map(a => a.name),
    max_trips: MAX_TRIPS,
    trip_rate: tripRate,
    demo_mode: DEMO_MODE
  };
}

// تقييم للعرض بس — مش مخزّن في الداتا، بيتحسب من رقم السواق (بديل لحد ما يبقى فيه تقييمات حقيقية)
function driverRating(id) {
  return Math.round((4.5 + ((id * 37) % 50) / 100) * 10) / 10;
}

/* ---------- الإحصائيات (أسبوع / شهر / سنة) ---------- */

function buildStats(period) {
  const p = period === 'year' ? 'year' : period === 'month' ? 'month' : 'week';
  const days = p === 'year' ? 365 : p === 'month' ? 30 : 7;
  const to = todayCairo();
  const fromDate = new Date(to + 'T12:00:00Z');
  fromDate.setUTCDate(fromDate.getUTCDate() - (days - 1));
  const from = fromDate.toISOString().slice(0, 10);

  const rows = db.prepare(`
    SELECT trip_date, status, driver_id, distance_km
    FROM trips WHERE trip_date >= ? AND trip_date <= ?
  `).all(from, to);

  const done = rows.filter(r => r.status === 'done').length;
  const started = rows.filter(r => r.status === 'started').length;
  const assigned = rows.filter(r => r.driver_id && r.status !== 'done').length;
  const waiting = rows.filter(r => !r.driver_id && r.status !== 'done').length;
  const km = Math.round(rows.reduce((s, r) => s + (r.distance_km || 0), 0));

  const drivers = db.prepare('SELECT id, name, area, phone, rate FROM drivers WHERE active = 1 ORDER BY id').all();
  const tripRate = getSetting(db, 'trip_rate', DEFAULT_TRIP_RATE);
  const COMPANY_MAP = companyMap();
  const byDriver = drivers.map(d => {
    const mine = rows.filter(r => r.driver_id === d.id);
    const dDone = mine.filter(r => r.status === 'done').length;
    const rate = d.rate == null ? tripRate : d.rate;
    return {
      id: d.id, name: d.name, area: d.area,
      total: mine.length, done: dDone, remaining: mine.length - dDone,
      rate: mine.length ? Math.round((dDone / mine.length) * 100) : 0,
      trip_rate: rate,
      balance: dDone * rate
    };
  });

  // مستحقات كل الوقت (مش مربوط بالفترة)
  const allTime = db.prepare(`
    SELECT driver_id, COUNT(*) AS done FROM trips
    WHERE status = 'done' AND driver_id IS NOT NULL GROUP BY driver_id
  `).all();
  const allMap = new Map(allTime.map(r => [r.driver_id, r.done]));
  let totalBalance = 0;
  let totalBalanceAll = 0;
  for (const d of byDriver) {
    d.done_all = allMap.get(d.id) || 0;
    d.balance_all = d.done_all * d.trip_rate;
    totalBalance += d.balance;
    totalBalanceAll += d.balance_all;
  }

  // الرسم البياني: أيام للأسبوع/الشهر، شهور للسنة
  let series;
  if (p === 'year') {
    const months = [];
    const cursor = new Date(to + 'T12:00:00Z');
    cursor.setUTCDate(1);
    for (let i = 11; i >= 0; i--) {
      const m = new Date(Date.UTC(cursor.getUTCFullYear(), cursor.getUTCMonth() - i, 1));
      const key = m.toISOString().slice(0, 7);
      const mine = rows.filter(r => r.trip_date.slice(0, 7) === key);
      months.push({ key, label: key.slice(5), total: mine.length, done: mine.filter(r => r.status === 'done').length });
    }
    series = months;
  } else {
    const dayList = [];
    for (let i = days - 1; i >= 0; i--) {
      const d = new Date(new Date(to + 'T12:00:00Z').getTime() - i * 86400000).toISOString().slice(0, 10);
      const mine = rows.filter(r => r.trip_date === d);
      const label = p === 'week'
        ? new Intl.DateTimeFormat('ar-EG', { weekday: 'short', timeZone: 'UTC' }).format(new Date(d + 'T12:00:00Z')).replace(/^ال/, '')
        : d.slice(8);
      dayList.push({ key: d, label, total: mine.length, done: mine.filter(r => r.status === 'done').length });
    }
    series = dayList;
  }

  return {
    period: p,
    from, to,
    totals: {
      trips: rows.length, done, started, assigned, waiting,
      rate: rows.length ? Math.round((done / rows.length) * 100) : 0,
      km,
      per_day: Math.round((rows.length / days) * 10) / 10,
      drivers: drivers.length,
      balance: totalBalance,
      balance_all: totalBalanceAll,
      trip_rate: tripRate
    },
    by_driver: byDriver,
    series
  };
}

function minutesToClock(mins) {
  const m = ((Math.round(mins) % 1440) + 1440) % 1440;
  return String(Math.floor(m / 60)).padStart(2, '0') + ':' + String(m % 60).padStart(2, '0');
}

/* ---------- التوزيع ---------- */

function runAssign(mode) {
  const date = todayCairo();
  const drivers = db.prepare('SELECT id, area FROM drivers WHERE active = 1').all();
  const trips = db.prepare('SELECT * FROM trips WHERE trip_date = ? ORDER BY time, id').all(date);
  if (!trips.length) return { ok: false, error: 'مفيش رحلات في اليوم ده' };

  const reassignAll = mode === 'all';
  const result = assignTrips({ trips, drivers, maxTrips: MAX_TRIPS, reassignAll });

  db.exec('BEGIN');
  try {
    if (reassignAll) db.prepare('UPDATE trips SET driver_id = NULL WHERE trip_date = ?').run(date);
    const update = db.prepare('UPDATE trips SET driver_id = ? WHERE id = ?');
    for (const a of result.assignments) update.run(a.driver_id, a.trip_id);
    db.exec('COMMIT');
  } catch (err) {
    db.exec('ROLLBACK');
    throw err;
  }

  const state = buildState(date);
  lastAssign = {
    at: new Date().toISOString(),
    mode: reassignAll ? 'all' : 'unassigned',
    stats: result.stats,
    unassigned: result.unassigned,
    drivers: state.drivers,
    kpis: state.kpis,
    date
  };
  return { ok: true, result: lastAssign };
}

/* ---------- استيراد ---------- */

const HEADER_MAP = [
  ['code', ['كود', 'الكود', 'كود الرحلة', 'code', 'trip', 'trip id']],
  ['from_area', ['من', 'منطقة الانطلاق', 'الانطلاق', 'منطقة الرحلة', 'from', 'pickup']],
  ['from_address', ['عنوان الانطلاق', 'عنوان الرحلة', 'العنوان', 'from address', 'pickup address']],
  ['to_area', ['إلى', 'الى', 'منطقة الوصول', 'الوصول', 'to', 'dropoff', 'destination']],
  ['to_address', ['عنوان الوصول', 'to address', 'dropoff address']],
  ['time', ['الوقت', 'الميعاد', 'الساعة', 'time', 'pickup time']],
  ['date', ['التاريخ', 'date']],
  ['passengers', ['ركاب', 'الركاب', 'عدد الركاب', 'passengers', 'pax']],
  ['distance_km', ['مسافة', 'المسافة', 'كم', 'distance', 'km']],
  ['notes', ['ملاحظات', 'notes', 'note']]
];

function mapHeaders(row) {
  const map = {};
  row.forEach((cell, idx) => {
    const v = String(cell || '').trim().toLowerCase().replace(/\s+/g, ' ');
    if (!v) return;
    for (const [key, aliases] of HEADER_MAP) {
      if (aliases.includes(v) && map[key] == null) { map[key] = idx; return; }
    }
  });
  return map;
}

function importTable(buffer, filename) {
  const rows = parseTable(buffer, filename);
  if (!rows.length) return { imported: 0, skipped: [{ row: 0, reason: 'الملف فاضي' }] };

  let header = mapHeaders(rows[0]);
  let dataRows = rows.slice(1);
  if (header.from_area == null || header.to_area == null) {
    // مفيش عناوين أعمدة: نفترض الترتيب من، إلى، الوقت، ركاب
    header = { from_area: 0, to_area: 1, time: 2, passengers: 3, date: 4, distance_km: 5, notes: 6 };
    dataRows = rows;
  }

  const insert = db.prepare(`
    INSERT INTO trips (code, trip_date, from_area, from_address, to_area, to_address, time, passengers, distance_km, notes)
    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
  `);

  const imported = [];
  const skipped = [];

  dataRows.forEach((row, i) => {
    const rowNo = i + (dataRows === rows ? 1 : 2);
    const from = normalArea(row[header.from_area]);
    const to = normalArea(row[header.to_area]);
    const time = normalTime(header.time != null ? row[header.time] : null);
    if (!from) { skipped.push({ row: rowNo, reason: 'منطقة الانطلاق غير معروفة' }); return; }
    if (!to) { skipped.push({ row: rowNo, reason: 'منطقة الوصول غير معروفة' }); return; }
    if (!time) { skipped.push({ row: rowNo, reason: 'الوقت غير صالح' }); return; }

    let code = header.code != null ? String(row[header.code] || '').trim() : '';
    if (!code) code = nextTripCode();
    const exists = db.prepare('SELECT id FROM trips WHERE code = ?').get(code);
    if (exists) { skipped.push({ row: rowNo, reason: `الكود ${code} موجود بالفعل` }); return; }

    const passengers = Math.max(1, Math.min(9, Number(row[header.passengers]) || 1));
    const dist = Number(row[header.distance_km]) || roadKm(from, to) || 12;
    insert.run(
      code,
      normalDate(header.date != null ? row[header.date] : null),
      from,
      header.from_address != null ? String(row[header.from_address] || '').trim() : '',
      to,
      header.to_address != null ? String(row[header.to_address] || '').trim() : '',
      time,
      passengers,
      Math.round(dist * 10) / 10,
      header.notes != null ? String(row[header.notes] || '').trim() : ''
    );
    imported.push(code);
  });

  return { imported: imported.length, codes: imported.slice(0, 5), skipped };
}

/* ---------- جلسات السواقين ---------- */

function driverFromToken(token) {
  if (!token) return null;
  const s = db.prepare('SELECT * FROM sessions WHERE token = ?').get(token);
  if (!s) return null;
  const d = db.prepare('SELECT * FROM drivers WHERE id = ?').get(s.driver_id);
  return d || null;
}

function driverState(driver) {
  const date = todayCairo();
  const trips = db.prepare('SELECT * FROM trips WHERE driver_id = ? AND trip_date = ? ORDER BY time, id').all(driver.id, date);
  const rows = trips.map(t => ({
    id: t.id,
    code: t.code,
    from_area: t.from_area,
    from_address: t.from_address,
    to_area: t.to_area,
    to_address: t.to_address,
    time: t.time,
    end_time: minutesToClock(toMinutes(t.time) + estimateMinutes(t.distance_km)),
    passengers: t.passengers,
    distance_km: t.distance_km,
    status: t.status,
    notes: t.notes,
    map_url: mapsUrl(t.from_address || t.from_area, t.to_address || t.to_area)
  }));
  const done = rows.filter(t => t.status === 'done').length;
  const started = rows.find(t => t.status === 'started');
  const next = started || rows.find(t => t.status === 'scheduled') || null;
  return {
    driver: { id: driver.id, name: driver.name, phone: driver.phone, area: driver.area, car: driver.car, plate: driver.plate },
    date,
    trips: rows,
    stats: { total: rows.length, done, remaining: rows.length - done, current_id: next ? next.id : null }
  };
}

function mapsUrl(from, to) {
  const dest = encodeURIComponent(to || from || '');
  return `https://www.google.com/maps/dir/?api=1&destination=${dest}&travelmode=driving`;
}

/* ---------- السيرفر ---------- */

const server = http.createServer(async (req, res) => {
  const parsed = new URL(req.url, 'http://localhost');
  const pathname = decodeURIComponent(parsed.pathname);
  const method = req.method;

  try {
    // ملفات ثابتة
    if (method === 'GET' && !pathname.startsWith('/api/')) {
      let filePath;
      if (pathname === '/' ) filePath = path.join(PUBLIC_DIR, 'index.html');
      else if (pathname === '/driver' || pathname === '/driver/') filePath = path.join(PUBLIC_DIR, 'driver.html');
      else filePath = path.join(PUBLIC_DIR, pathname.replace(/^\/+/, ''));
      if (!filePath.startsWith(PUBLIC_DIR) || !fs.existsSync(filePath) || fs.statSync(filePath).isDirectory()) {
        res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
        res.end('الصفحة غير موجودة');
        return;
      }
      const ext = path.extname(filePath).toLowerCase();
      res.writeHead(200, {
        'Content-Type': MIME[ext] || 'application/octet-stream',
        'Cache-Control': ext === '.html' ? 'no-store' : 'public, max-age=3600'
      });
      fs.createReadStream(filePath).pipe(res);
      return;
    }

    /* --- API --- */

    if (pathname === '/api/admin/session' && method === 'GET') {
      return sendJson(res, 200, {
        ok: true,
        authenticated: Boolean(adminSession(req)),
        password_is_default: ADMIN_PASSWORD_IS_DEFAULT,
        delivery_provider: delivery.name,
        delivery_configured: delivery.configured
      });
    }

    if (pathname === '/api/admin/login' && method === 'POST') {
      const ip = req.socket.remoteAddress || 'unknown';
      if (tooManyAttempts(ip)) return sendJson(res, 429, { ok: false, error: 'محاولات كتير، استنى ١٠ دقايق وجرّب تاني' });
      const body = await readJson(req);
      if (!passwordMatches(body.password)) {
        noteAttempt(ip, false);
        return sendJson(res, 401, { ok: false, error: 'كلمة السر غلط' });
      }
      noteAttempt(ip, true);
      const token = crypto.randomBytes(24).toString('hex');
      const now = Date.now();
      db.prepare('DELETE FROM admin_sessions WHERE expires_at < ?').run(now);
      db.prepare('INSERT INTO admin_sessions (token, created_at, expires_at) VALUES (?, ?, ?)')
        .run(token, now, now + ADMIN_SESSION_DAYS * 86400000);
      res.setHeader('Set-Cookie', `${ADMIN_COOKIE}=${token}; HttpOnly; Path=/; SameSite=Lax; Max-Age=${ADMIN_SESSION_DAYS * 86400}`);
      return sendJson(res, 200, { ok: true, authenticated: true });
    }

    if (pathname === '/api/admin/logout' && method === 'POST') {
      const token = parseCookies(req)[ADMIN_COOKIE];
      if (token) db.prepare('DELETE FROM admin_sessions WHERE token = ?').run(token);
      res.setHeader('Set-Cookie', `${ADMIN_COOKIE}=; HttpOnly; Path=/; SameSite=Lax; Max-Age=0`);
      return sendJson(res, 200, { ok: true, authenticated: false });
    }

    if (pathname === '/api/license' && method === 'GET') {
      return sendJson(res, 200, { ok: true, license: licenseStatus() });
    }

    if (pathname === '/api/license' && method === 'POST') {
      const body = await readJson(req);
      const key = String(body.key || '').trim();
      if (!key) return sendJson(res, 400, { ok: false, error: 'الصق مفتاح الترخيص الأول' });
      const res0 = license.verifyKey(key);
      if (!res0.valid) return sendJson(res, 400, { ok: false, error: res0.reason });
      license.writeKeyFile(DATA_DIR, key);
      console.log('✅ تم تفعيل الترخيص:', res0.payload.c, '— ينتهي', res0.payload.e);
      return sendJson(res, 200, { ok: true, license: licenseStatus() });
    }

    // لو الترخيص منتهي: كل مسارات التشغيل بتتقفل، والدخول ومسارات الترخيص بس هي اللي شغالة
    const lic = licenseStatus();
    if (lic.blocked && !pathname.startsWith('/api/admin/') && pathname !== '/api/license') {
      return sendJson(res, 402, { ok: false, error: 'الترخيص انتهى — محتاج مفتاح ترخيص جديد', license: lic, auth: false });
    }

    // كل مسارات الإدارة محتاجة تسجيل دخول — مسارات السواق لأ
    if (pathname.startsWith('/api/') && !pathname.startsWith('/api/driver/') && !pathname.startsWith('/api/admin/')) {
      if (!requireAdmin(req, res)) return;
    }

    if (pathname === '/api/state' && method === 'GET') {
      return sendJson(res, 200, buildState(parsed.searchParams.get('date') || undefined));
    }

    if (pathname === '/api/reports.xlsx' && method === 'GET') {
      const period = parsed.searchParams.get('period') || 'week';
      const st = buildStats(period);
      const periodName = st.period === 'week' ? 'الأسبوع' : st.period === 'month' ? 'الشهر' : 'السنة';

      const trips = db.prepare(`
        SELECT t.code, t.trip_date, t.time, t.from_area, t.to_area, t.status, t.distance_km,
               d.name AS driver_name, c.name AS company_name
        FROM trips t
        LEFT JOIN drivers d ON d.id = t.driver_id
        LEFT JOIN companies c ON c.id = t.company_id
        WHERE t.trip_date >= ? AND t.trip_date <= ?
        ORDER BY t.trip_date, t.time
      `).all(st.from, st.to);

      const statusAr = { scheduled: 'مجدولة', started: 'جارية', done: 'خلصت', canceled: 'ملغية' };

      const summaryRows = [
        ['ريبورت مَسار', ''],
        ['الفترة', periodName],
        ['من', st.from],
        ['إلى', st.to],
        ['', ''],
        ['إجمالي الرحلات', st.totals.trips],
        ['رحلات خلصت', st.totals.done],
        ['رحلات متوزّعة (لسه ما خلصتش)', st.totals.assigned],
        ['رحلات بانتظار سواق', st.totals.waiting],
        ['نسبة الإنجاز %', st.totals.rate],
        ['إجمالي المسافة (كم)', st.totals.km],
        ['متوسط رحلات اليوم', st.totals.per_day],
        ['عدد السواقين', st.totals.drivers],
        ['سعر الرحلة الافتراضي (جنيه)', st.totals.trip_rate],
        ['مستحقات الفترة (جنيه)', st.totals.balance],
        ['مستحقات كل الوقت (جنيه)', st.totals.balance_all]
      ];

      const driverRows = [
        ['السواق', 'المنطقة', 'رحلات الفترة', 'رحلات خلصت (الفترة)', 'سعر الرحلة (جنيه)', 'مستحق الفترة (جنيه)', 'كل الرحلات المنتهية', 'إجمالي المستحق (جنيه)']
      ].concat(st.by_driver.map(d => [
        d.name, d.area, d.total, d.done, d.trip_rate, d.balance, d.done_all, d.balance_all
      ]));

      const companyRows = [
        ['الشركة', 'جهة الاتصال', 'الموبايل', 'الإيميل', 'كل الرحلات', 'رحلات خلصت']
      ].concat(db.prepare(`
        SELECT c.name, c.contact, c.phone, c.email,
          (SELECT COUNT(*) FROM trips t WHERE t.company_id = c.id) AS total,
          (SELECT COUNT(*) FROM trips t WHERE t.company_id = c.id AND t.status = 'done') AS done
        FROM companies c WHERE c.active = 1 ORDER BY c.id
      `).all().map(c => [c.name, c.contact || '', c.phone || '', c.email || '', c.total, c.done]));

      const tripRows = [
        ['كود الرحلة', 'التاريخ', 'الميعاد', 'من', 'إلى', 'السواق', 'الشركة', 'الحالة', 'المسافة (كم)']
      ].concat(trips.map(t => [
        t.code, t.trip_date, t.time, t.from_area, t.to_area,
        t.driver_name || '', t.company_name || '', statusAr[t.status] || t.status, t.distance_km
      ]));

      const buf = buildXlsx([
        { name: 'ملخص', rows: summaryRows },
        { name: 'السواقين', rows: driverRows },
        { name: 'الشركات', rows: companyRows },
        { name: 'الرحلات', rows: tripRows }
      ]);
      res.writeHead(200, {
        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Disposition': `attachment; filename="masar-report-${st.period}-${st.to}.xlsx"`,
        'Content-Length': buf.length
      });
      return res.end(buf);
    }

    if (pathname === '/api/settings' && method === 'GET') {
      return sendJson(res, 200, { ok: true, trip_rate: getSetting(db, 'trip_rate', DEFAULT_TRIP_RATE) });
    }

    if (pathname === '/api/settings' && method === 'POST') {
      const body = await readJson(req);
      const rate = Number(body.trip_rate);
      if (!Number.isFinite(rate) || rate < 0) return sendJson(res, 400, { ok: false, error: 'سعر الرحلة لازم يكون رقم موجب' });
      setSetting(db, 'trip_rate', Math.round(rate * 100) / 100);
      return sendJson(res, 200, { ok: true, trip_rate: Math.round(rate * 100) / 100, state: buildState() });
    }

    const driverMatch = pathname.match(/^\/api\/drivers\/(\d+)$/);
    if (driverMatch && (method === 'PATCH' || method === 'PUT')) {
      const id = Number(driverMatch[1]);
      const body = await readJson(req);
      const d = db.prepare('SELECT * FROM drivers WHERE id = ?').get(id);
      if (!d) return sendJson(res, 404, { ok: false, error: 'السواق غير موجود' });
      if ('rate' in body) {
        const rate = body.rate === null || body.rate === '' ? null : Number(body.rate);
        if (rate != null && (!Number.isFinite(rate) || rate < 0)) return sendJson(res, 400, { ok: false, error: 'سعر الرحلة لازم يكون رقم موجب' });
        db.prepare('UPDATE drivers SET rate = ? WHERE id = ?').run(rate, id);
      }
      if ('name' in body || 'phone' in body || 'area' in body || 'car' in body || 'plate' in body) {
        db.prepare('UPDATE drivers SET name = COALESCE(?, name), phone = COALESCE(?, phone), area = COALESCE(?, area), car = COALESCE(?, car), plate = COALESCE(?, plate) WHERE id = ?')
          .run(body.name ?? null, body.phone ?? null, body.area ?? null, body.car ?? null, body.plate ?? null, id);
      }
      return sendJson(res, 200, { ok: true, state: buildState() });
    }

    if (pathname === '/api/companies' && method === 'GET') {
      const companies = db.prepare(`
        SELECT c.*,
          (SELECT COUNT(*) FROM trips t WHERE t.company_id = c.id) AS trips_total,
          (SELECT COUNT(*) FROM trips t WHERE t.company_id = c.id AND t.status = 'done') AS trips_done,
          (SELECT COUNT(*) FROM trips t WHERE t.company_id = c.id AND t.trip_date = ?) AS trips_today
        FROM companies c WHERE c.active = 1 ORDER BY c.id
      `).all(todayCairo());
      return sendJson(res, 200, { ok: true, companies });
    }

    const companyTrips = pathname.match(/^\/api\/companies\/(\d+)\/trips$/);
    if (companyTrips && method === 'GET') {
      const id = Number(companyTrips[1]);
      const trips = db.prepare(`
        SELECT t.code, t.trip_date, t.from_area, t.to_area, t.time, t.status, t.distance_km,
               d.name AS driver_name
        FROM trips t LEFT JOIN drivers d ON d.id = t.driver_id
        WHERE t.company_id = ? ORDER BY t.trip_date DESC, t.time DESC LIMIT 100
      `).all(id);
      return sendJson(res, 200, { ok: true, trips });
    }

    if (pathname === '/api/companies' && method === 'POST') {
      const body = await readJson(req);
      const name = String(body.name || '').trim();
      if (!name) return sendJson(res, 400, { ok: false, error: 'اكتب اسم الشركة' });
      const info = db.prepare('INSERT INTO companies (name, contact, phone, email, notes) VALUES (?, ?, ?, ?, ?)')
        .run(name, String(body.contact || '').trim(), String(body.phone || '').trim(), String(body.email || '').trim(), String(body.notes || '').trim());
      const company = db.prepare('SELECT * FROM companies WHERE id = ?').get(Number(info.lastInsertRowid));
      return sendJson(res, 200, { ok: true, company });
    }

    const companyMatch = pathname.match(/^\/api\/companies\/(\d+)$/);
    if (companyMatch) {
      const id = Number(companyMatch[1]);
      const c = db.prepare('SELECT * FROM companies WHERE id = ?').get(id);
      if (!c) return sendJson(res, 404, { ok: false, error: 'الشركة غير موجودة' });
      if (method === 'PATCH' || method === 'PUT') {
        const body = await readJson(req);
        db.prepare('UPDATE companies SET name = COALESCE(?, name), contact = COALESCE(?, contact), phone = COALESCE(?, phone), email = COALESCE(?, email), notes = COALESCE(?, notes) WHERE id = ?')
          .run(body.name ?? null, body.contact ?? null, body.phone ?? null, body.email ?? null, body.notes ?? null, id);
        return sendJson(res, 200, { ok: true, company: db.prepare('SELECT * FROM companies WHERE id = ?').get(id) });
      }
      if (method === 'DELETE') {
        db.prepare('UPDATE companies SET active = 0 WHERE id = ?').run(id);
        return sendJson(res, 200, { ok: true });
      }
    }

    if (pathname === '/api/stats' && method === 'GET') {
      return sendJson(res, 200, { ok: true, stats: buildStats(parsed.searchParams.get('period') || 'week') });
    }

    if (pathname === '/api/last-assign' && method === 'GET') {
      if (!lastAssign) return sendJson(res, 200, { ok: false, result: null });
      return sendJson(res, 200, { ok: true, result: lastAssign });
    }

    if (pathname === '/api/assign' && method === 'POST') {
      const body = await readJson(req);
      const out = runAssign(body.mode === 'all' ? 'all' : 'unassigned');
      return sendJson(res, out.ok ? 200 : 400, out);
    }

    if (pathname === '/api/trips' && method === 'POST') {
      const body = await readJson(req);
      const from = normalArea(body.from_area);
      const to = normalArea(body.to_area);
      const time = normalTime(body.time);
      if (!from) return sendJson(res, 400, { ok: false, error: 'اختار منطقة الانطلاق من القائمة' });
      if (!to) return sendJson(res, 400, { ok: false, error: 'اختار منطقة الوصول من القائمة' });
      if (!time) return sendJson(res, 400, { ok: false, error: 'اكتب الوقت بصيغة 24 ساعة مثل 09:30' });
      const code = body.code && String(body.code).trim() ? String(body.code).trim() : nextTripCode();
      if (db.prepare('SELECT id FROM trips WHERE code = ?').get(code)) {
        return sendJson(res, 400, { ok: false, error: 'الكود مستخدم قبل كده' });
      }
      const dist = Number(body.distance_km) || roadKm(from, to) || 12;
      const companyId = body.company_id ? Number(body.company_id) : null;
      db.prepare(`INSERT INTO trips (code, trip_date, from_area, from_address, to_area, to_address, time, passengers, distance_km, notes, company_id)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`).run(
        code, normalDate(body.date), from, String(body.from_address || '').trim(), to, String(body.to_address || '').trim(),
        time, Math.max(1, Number(body.passengers) || 1), Math.round(dist * 10) / 10, String(body.notes || '').trim(), companyId
      );
      return sendJson(res, 200, { ok: true, code, state: buildState() });
    }

    const tripMatch = pathname.match(/^\/api\/trips\/(\d+)$/);
    if (tripMatch) {
      const id = Number(tripMatch[1]);
      const trip = db.prepare('SELECT * FROM trips WHERE id = ?').get(id);
      if (!trip) return sendJson(res, 404, { ok: false, error: 'الرحلة غير موجودة' });
      if (method === 'PATCH' || method === 'PUT') {
        const body = await readJson(req);
        if ('driver_id' in body) {
          const driverId = body.driver_id == null ? null : Number(body.driver_id);
          if (driverId != null) {
            const d = db.prepare('SELECT id FROM drivers WHERE id = ?').get(driverId);
            if (!d) return sendJson(res, 400, { ok: false, error: 'السواق غير موجود' });
            const load = db.prepare('SELECT COUNT(*) AS n FROM trips WHERE driver_id = ? AND trip_date = ?').get(driverId, trip.trip_date).n;
            if (load >= MAX_TRIPS) return sendJson(res, 400, { ok: false, error: `السواق وصل للحد الأقصى (${MAX_TRIPS} رحلات)` });
          }
          db.prepare('UPDATE trips SET driver_id = ? WHERE id = ?').run(driverId, id);
        }
        if (body.status && ['scheduled', 'started', 'done', 'canceled'].includes(body.status)) {
          db.prepare('UPDATE trips SET status = ? WHERE id = ?').run(body.status, id);
        }
        return sendJson(res, 200, { ok: true, state: buildState() });
      }
      if (method === 'DELETE') {
        db.prepare('DELETE FROM trips WHERE id = ?').run(id);
        return sendJson(res, 200, { ok: true, state: buildState() });
      }
    }

    if (pathname === '/api/import' && method === 'POST') {
      const body = await readJson(req);
      if (!body.data) return sendJson(res, 400, { ok: false, error: 'مفيش ملف' });
      const buffer = Buffer.from(body.data, 'base64');
      const out = importTable(buffer, body.filename || 'trips.csv');
      return sendJson(res, 200, { ok: true, ...out, state: buildState() });
    }

    if (pathname === '/api/template.csv' && method === 'GET') {
      const today = todayCairo();
      const lines = [
        'كود,من,عنوان الانطلاق,إلى,عنوان الوصول,الوقت,التاريخ,عدد الركاب,المسافة,ملاحظات',
        `TR-2001,المعادي,١٢ شارع ٩ المعادي,مدينة نصر,٨ شارع عباس العقاد,08:30,${today},2,22,رحلة صباحية`,
        `TR-2002,التجمع الخامس,الحي الأول,المعادي,٣ شارع ٢١٦,10:15,${today},1,26,`,
        `TR-2003,المهندسين,٢٢ شارع جامعة الدول,الزمالك,١٥ شارع البرازيل,13:00,${today},3,7,`
      ];
      res.writeHead(200, {
        'Content-Type': 'text/csv; charset=utf-8',
        'Content-Disposition': 'attachment; filename="masar-trips-template.csv"'
      });
      return res.end('\uFEFF' + lines.join('\r\n'));
    }

    if (pathname === '/api/reset' && method === 'POST') {
      db.exec('DELETE FROM sessions; DELETE FROM otps; DELETE FROM trips; DELETE FROM drivers; DELETE FROM companies;');
      try { db.exec("DELETE FROM sqlite_sequence WHERE name IN ('trips','drivers','companies')"); } catch (e) {}
      seedIfEmpty(db, { date: todayCairo() });
      lastAssign = null;
      return sendJson(res, 200, { ok: true, state: buildState() });
    }

    /* --- السواق --- */

    if (pathname === '/api/driver/login' && method === 'POST') {
      const body = await readJson(req);
      const phone = String(body.phone || '').replace(/[^\d]/g, '').replace(/^20/, '0');
      const driver = db.prepare('SELECT * FROM drivers WHERE phone = ?').get(phone);
      if (!driver) return sendJson(res, 404, { ok: false, error: 'الرقم ده مش مسجّل عندنا. كلّم الشركة.' });
      const code = String(crypto.randomInt(1000, 10000));
      db.prepare('INSERT OR REPLACE INTO otps (phone, code, expires_at, attempts) VALUES (?, ?, ?, 0)')
        .run(phone, code, Date.now() + 10 * 60 * 1000);

      const sent = await delivery.sendCode({ phone, code, name: driver.name });
      if (!sent.ok) {
        return sendJson(res, 502, { ok: false, error: 'مش قادرين نبعت الكود دلوقتي. جرّب تاني أو كلّم الشركة.' });
      }
      return sendJson(res, 200, {
        ok: true,
        name: driver.name,
        provider: sent.provider,
        delivered: Boolean(sent.delivered),
        demo_code: sent.provider === 'demo' && DEMO_MODE ? code : undefined
      });
    }

    if (pathname === '/api/driver/verify' && method === 'POST') {
      const body = await readJson(req);
      const phone = String(body.phone || '').replace(/[^\d]/g, '').replace(/^20/, '0');
      const code = String(body.code || '').trim();
      const otp = db.prepare('SELECT * FROM otps WHERE phone = ?').get(phone);
      if (!otp) return sendJson(res, 400, { ok: false, error: 'اطلب الكود الأول' });
      if (otp.expires_at < Date.now()) return sendJson(res, 400, { ok: false, error: 'الكود انتهى، اطلب واحد جديد' });
      if (otp.attempts >= 5) return sendJson(res, 429, { ok: false, error: 'محاولات كتير، اطلب كود جديد' });
      if (otp.code !== code) {
        db.prepare('UPDATE otps SET attempts = attempts + 1 WHERE phone = ?').run(phone);
        return sendJson(res, 400, { ok: false, error: 'الكود غلط' });
      }
      const driver = db.prepare('SELECT * FROM drivers WHERE phone = ?').get(phone);
      const token = crypto.randomBytes(24).toString('hex');
      db.prepare('INSERT INTO sessions (token, driver_id, created_at) VALUES (?, ?, ?)').run(token, driver.id, Date.now());
      db.prepare('DELETE FROM otps WHERE phone = ?').run(phone);
      return sendJson(res, 200, { ok: true, token, state: driverState(driver) });
    }

    if (pathname === '/api/driver/state' && method === 'GET') {
      const driver = driverFromToken(parsed.searchParams.get('token'));
      if (!driver) return sendJson(res, 401, { ok: false, error: 'الجلسة انتهت، سجّل دخول تاني' });
      return sendJson(res, 200, { ok: true, ...driverState(driver) });
    }

    const driverTripMatch = pathname.match(/^\/api\/driver\/trips\/(\d+)\/(start|done)$/);
    if (driverTripMatch && method === 'POST') {
      const token = parsed.searchParams.get('token');
      const driver = driverFromToken(token);
      if (!driver) return sendJson(res, 401, { ok: false, error: 'الجلسة انتهت، سجّل دخول تاني' });
      const id = Number(driverTripMatch[1]);
      const trip = db.prepare('SELECT * FROM trips WHERE id = ? AND driver_id = ?').get(id, driver.id);
      if (!trip) return sendJson(res, 404, { ok: false, error: 'الرحلة دي مش عليك' });
      const status = driverTripMatch[2] === 'start' ? 'started' : 'done';
      db.prepare('UPDATE trips SET status = ? WHERE id = ?').run(status, id);
      return sendJson(res, 200, { ok: true, ...driverState(driver) });
    }

    return sendJson(res, 404, { ok: false, error: 'مفيش مسار كده' });
  } catch (err) {
    console.error(err);
    return sendJson(res, 500, { ok: false, error: err.message || 'خطأ في السيرفر' });
  }
});

server.listen(PORT, () => {
  console.log(`مَسار شغّال على http://localhost:${PORT}`);
  console.log(`لوحة الإدارة: http://localhost:${PORT}/  —  شاشة السواق: http://localhost:${PORT}/driver`);
  if (ADMIN_PASSWORD_IS_DEFAULT) {
    console.log('⚠️  كلمة سر الإدارة لسه الافتراضية (masar). حدّدها بمتغير ADMIN_PASSWORD قبل أي استخدام حقيقي.');
  }
  const lic0 = licenseStatus();
  console.log('الترخيص: ' + lic0.label);
  console.log(delivery.name === 'demo'
    ? 'إرسال الأكواد: وضع تجريبي — الكود بيظهر في اللوج وعلى الشاشة.'
    : 'إرسال الأكواد: WhatsApp Cloud API مفعّل.');
});
