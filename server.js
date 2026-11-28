'use strict';
// PrimeAcademy CRM — o'quv markaz boshqaruv tizimi
// Tashqi kutubxonalarsiz: Node.js + o'rnatilgan SQLite (node:sqlite)

const http = require('http');
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const { DatabaseSync } = require('node:sqlite');
const zlib = require('zlib');

const PORT = Number(process.env.PORT) || 8080;
const TZ_OFFSET_H = Number(process.env.TZ_OFFSET_HOURS ?? 5); // Toshkent
const DATA_DIR = process.env.RAILWAY_VOLUME_MOUNT_PATH || process.env.DATA_DIR || path.join(__dirname, 'data');

fs.mkdirSync(DATA_DIR, { recursive: true });
const db = new DatabaseSync(path.join(DATA_DIR, 'prime.db'));

db.exec(`
PRAGMA journal_mode = WAL;
PRAGMA foreign_keys = ON;
CREATE TABLE IF NOT EXISTS settings (key TEXT PRIMARY KEY, value TEXT);
CREATE TABLE IF NOT EXISTS branches (id INTEGER PRIMARY KEY, name TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS courses (
  id INTEGER PRIMARY KEY, name TEXT NOT NULL, price INTEGER NOT NULL DEFAULT 0,
  active INTEGER NOT NULL DEFAULT 1);
CREATE TABLE IF NOT EXISTS teachers (
  id INTEGER PRIMARY KEY, name TEXT NOT NULL, phone TEXT, active INTEGER NOT NULL DEFAULT 1);
CREATE TABLE IF NOT EXISTS groups (
  id INTEGER PRIMARY KEY, name TEXT NOT NULL,
  course_id INTEGER REFERENCES courses(id) ON DELETE SET NULL,
  teacher_id INTEGER REFERENCES teachers(id) ON DELETE SET NULL,
  branch_id INTEGER REFERENCES branches(id) ON DELETE SET NULL,
  days TEXT DEFAULT '', time TEXT DEFAULT '', active INTEGER NOT NULL DEFAULT 1,
  created_at TEXT);
CREATE TABLE IF NOT EXISTS students (
  id INTEGER PRIMARY KEY, name TEXT NOT NULL, phone TEXT, parent_name TEXT, parent_phone TEXT,
  note TEXT, tg_code TEXT UNIQUE, tg_chat_id TEXT, active INTEGER NOT NULL DEFAULT 1,
  created_at TEXT);
CREATE TABLE IF NOT EXISTS enrollments (
  id INTEGER PRIMARY KEY,
  group_id INTEGER NOT NULL REFERENCES groups(id) ON DELETE CASCADE,
  student_id INTEGER NOT NULL REFERENCES students(id) ON DELETE CASCADE,
  discount INTEGER NOT NULL DEFAULT 0, start_month TEXT NOT NULL,
  active INTEGER NOT NULL DEFAULT 1, UNIQUE(group_id, student_id));
CREATE TABLE IF NOT EXISTS attendance (
  group_id INTEGER NOT NULL REFERENCES groups(id) ON DELETE CASCADE,
  student_id INTEGER NOT NULL REFERENCES students(id) ON DELETE CASCADE,
  date TEXT NOT NULL, lesson INTEGER NOT NULL DEFAULT 1, status TEXT NOT NULL,
  PRIMARY KEY (group_id, student_id, date, lesson));
CREATE TABLE IF NOT EXISTS payments (
  id INTEGER PRIMARY KEY,
  student_id INTEGER NOT NULL REFERENCES students(id) ON DELETE CASCADE,
  group_id INTEGER REFERENCES groups(id) ON DELETE SET NULL,
  month TEXT NOT NULL, amount INTEGER NOT NULL, method TEXT DEFAULT 'naqd', note TEXT,
  paid_at TEXT NOT NULL);
CREATE INDEX IF NOT EXISTS idx_pay_month ON payments(month);
CREATE INDEX IF NOT EXISTS idx_pay_paid ON payments(paid_at);
CREATE INDEX IF NOT EXISTS idx_att_date ON attendance(date);
`);

// Excel (.xlsx) va CSV fayllarni o'qish — tashqi kutubxonasiz

function unzip(buf) {
  let eocd = -1;
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 65558); i--) {
    if (buf.readUInt32LE(i) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error('Fayl xlsx formatida emas');
  const n = buf.readUInt16LE(eocd + 10);
  let p = buf.readUInt32LE(eocd + 16);
  const files = {};
  for (let k = 0; k < n; k++) {
    if (buf.readUInt32LE(p) !== 0x02014b50) break;
    const method = buf.readUInt16LE(p + 10), csize = buf.readUInt32LE(p + 20);
    const nlen = buf.readUInt16LE(p + 28), elen = buf.readUInt16LE(p + 30), clen = buf.readUInt16LE(p + 32);
    const lho = buf.readUInt32LE(p + 42);
    const name = buf.toString('utf8', p + 46, p + 46 + nlen);
    const start = lho + 30 + buf.readUInt16LE(lho + 26) + buf.readUInt16LE(lho + 28);
    const data = buf.subarray(start, start + csize);
    if (method === 0) files[name] = data;
    else if (method === 8) files[name] = zlib.inflateRawSync(data);
    p += 46 + nlen + elen + clen;
  }
  return files;
}

const decode = s => s.replace(/&(lt|gt|amp|quot|apos|#\d+|#x[0-9a-f]+);/gi, (m, e) => {
  const map = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" };
  if (map[e.toLowerCase()]) return map[e.toLowerCase()];
  return String.fromCodePoint(e[1].toLowerCase() === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10));
});
const texts = xml => [...xml.matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map(m => decode(m[1])).join('');
function colIndex(ref) { let n = 0; for (const ch of ref.replace(/\d+/g, '')) n = n * 26 + (ch.charCodeAt(0) - 64); return n - 1; }

function parseXlsx(buf) {
  const f = unzip(buf);
  const shared = f['xl/sharedStrings.xml'] ? [...f['xl/sharedStrings.xml'].toString('utf8').matchAll(/<si>([\s\S]*?)<\/si>/g)].map(m => texts(m[1])) : [];
  const sheetName = f['xl/worksheets/sheet1.xml'] ? 'xl/worksheets/sheet1.xml' : Object.keys(f).filter(k => /^xl\/worksheets\/[^/]+\.xml$/.test(k)).sort()[0];
  if (!sheetName) throw new Error('Excel faylda varaq topilmadi');
  const xml = f[sheetName].toString('utf8');
  const rows = [];
  for (const rm of xml.matchAll(/<row[^>]*?(?:\/>|>([\s\S]*?)<\/row>)/g)) {
    const row = [];
    for (const cm of (rm[1] || '').matchAll(/<c\s([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const attrs = cm[1], inner = cm[2] || '';
      const r = (attrs.match(/\br="([A-Z]+\d+)"/) || [])[1];
      const t = (attrs.match(/\bt="(\w+)"/) || [])[1];
      const v = (inner.match(/<v>([\s\S]*?)<\/v>/) || [])[1];
      let val = '';
      if (t === 's') val = shared[Number(v)] ?? '';
      else if (t === 'inlineStr') val = texts(inner);
      else if (v != null) val = decode(v);
      if (/^\d+(\.\d+)?E\+\d+$/i.test(val)) val = String(Math.round(Number(val)));
      const idx = r ? colIndex(r) : row.length;
      row[idx] = val;
    }
    for (let i = 0; i < row.length; i++) if (row[i] == null) row[i] = '';
    rows.push(row);
  }
  return rows;
}

function parseCsv(text) {
  text = text.replace(/^﻿/, '');
  const first = text.split(/\r?\n/)[0] || '';
  const delim = (first.match(/;/g) || []).length > (first.match(/,/g) || []).length ? ';' : (first.includes('\t') ? '\t' : ',');
  const rows = []; let row = [], cur = '', inQ = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (inQ) { if (c === '"') { if (text[i + 1] === '"') { cur += '"'; i++; } else inQ = false; } else cur += c; }
    else if (c === '"') inQ = true;
    else if (c === delim) { row.push(cur); cur = ''; }
    else if (c === '\n' || c === '\r') { if (c === '\r' && text[i + 1] === '\n') i++; row.push(cur); rows.push(row); row = []; cur = ''; }
    else cur += c;
  }
  if (cur || row.length) { row.push(cur); rows.push(row); }
  return rows;
}

function parseSpreadsheet(buf, name = '') {
  if (buf.length > 4 && buf.readUInt32LE(0) === 0x04034b50) return parseXlsx(buf);
  if (/\.xls$/i.test(name)) throw new Error('Eski .xls format qo\'llanmaydi. Faylni .xlsx yoki .csv qilib saqlang.');
  return parseCsv(buf.toString('utf8'));
}

// ---------- ichki fayllar (sayt interfeysi) ----------
const ASSETS = {"index.html": "<!DOCTYPE html>\n<html lang=\"uz\">\n<head>\n<meta charset=\"utf-8\">\n<meta name=\"viewport\" content=\"width=device-width, initial-scale=1, viewport-fit=cover\">\n<meta name=\"theme-color\" content=\"#4f46e5\">\n<title>PrimeAcademy — boshqaruv tizimi</title>\n<link rel=\"icon\" href=\"/icon.svg\" type=\"image/svg+xml\">\n<link rel=\"manifest\" href=\"/manifest.webmanifest\">\n<link rel=\"stylesheet\" href=\"/style.css\">\n</head>\n<body>\n<div id=\"app\"><div class=\"boot\">Yuklanmoqda…</div></div>\n<div id=\"modal-root\"></div>\n<div id=\"toast\"></div>\n<script src=\"/app.js\"></script>\n</body>\n</html>\n", "app.js": "'use strict';\n/* PrimeAcademy CRM — frontend (vanilla JS) */\n\nconst $ = (s, el = document) => el.querySelector(s);\nconst $$ = (s, el = document) => [...el.querySelectorAll(s)];\nconst esc = s => String(s ?? '').replace(/[&<>\"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '\"': '&quot;', \"'\": '&#39;' }[c]));\nconst money = n => String(Math.round(n || 0)).replace(/\\B(?=(\\d{3})+(?!\\d))/g, ' ');\nconst MONTHS = ['Yanvar', 'Fevral', 'Mart', 'Aprel', 'May', 'Iyun', 'Iyul', 'Avgust', 'Sentabr', 'Oktabr', 'Noyabr', 'Dekabr'];\nconst MONTHS_S = ['Yan', 'Fev', 'Mar', 'Apr', 'May', 'Iyun', 'Iyul', 'Avg', 'Sen', 'Okt', 'Noy', 'Dek'];\nconst DAYS = ['Du', 'Se', 'Cho', 'Pa', 'Ju', 'Sha', 'Ya'];\nconst monthName = m => { const [y, mo] = m.split('-'); return `${MONTHS[+mo - 1]} ${y}`; };\nconst addMonths = (m, k) => { let [y, mo] = m.split('-').map(Number); mo += k; while (mo > 12) { mo -= 12; y++; } while (mo < 1) { mo += 12; y--; } return `${y}-${String(mo).padStart(2, '0')}`; };\nconst fmtDate = d => d ? d.slice(0, 10).split('-').reverse().join('.') : '';\nconst initials = n => String(n || '?').trim().split(/\\s+/).slice(0, 2).map(w => w[0]).join('').toUpperCase();\nconst METHODS = { naqd: 'Naqd', karta: 'Karta', otkazma: \"O'tkazma\" };\nconst STATUS = { keldi: 'Keldi', kechikdi: 'Kechikdi', sababli: 'Sababli', kelmadi: 'Kelmadi' };\n\nconst I = {\n  home: '<path d=\"M3 11l9-7 9 7v9a1 1 0 0 1-1 1h-5v-6H9v6H4a1 1 0 0 1-1-1z\"/>',\n  check: '<path d=\"M9 11l3 3 8-8\"/><path d=\"M20 12v7a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h9\"/>',\n  pay: '<rect x=\"2\" y=\"5\" width=\"20\" height=\"14\" rx=\"2\"/><path d=\"M2 10h20M6 15h4\"/>',\n  users: '<circle cx=\"9\" cy=\"8\" r=\"4\"/><path d=\"M2 21a7 7 0 0 1 14 0M16 3.5a4 4 0 0 1 0 9M22 21a7 7 0 0 0-4-6.3\"/>',\n  menu: '<path d=\"M4 6h16M4 12h16M4 18h16\"/>',\n  group: '<path d=\"M12 2l9 5-9 5-9-5z\"/><path d=\"M3 12l9 5 9-5M3 17l9 5 9-5\"/>',\n  book: '<path d=\"M4 19.5A2.5 2.5 0 0 1 6.5 17H20V3H6.5A2.5 2.5 0 0 0 4 5.5z\"/><path d=\"M4 19.5V21h16\"/>',\n  teacher: '<rect x=\"3\" y=\"7\" width=\"18\" height=\"13\" rx=\"2\"/><path d=\"M8 7V5a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2\"/>',\n  chart: '<path d=\"M3 3v18h18\"/><path d=\"M7 15l4-4 3 3 6-7\"/>',\n  gear: '<circle cx=\"12\" cy=\"12\" r=\"3\"/><path d=\"M19.4 15a1.7 1.7 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.8-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1a1.7 1.7 0 0 0-1.1-1.5 1.7 1.7 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.8 1.7 1.7 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1a1.7 1.7 0 0 0 1.5-1.1 1.7 1.7 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.8.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.8V9a1.7 1.7 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.7 1.7 0 0 0-1.5 1z\"/>',\n  money: '<path d=\"M12 1v22M17 5H9.5a3.5 3.5 0 0 0 0 7h5a3.5 3.5 0 0 1 0 7H6\"/>',\n  plus: '<path d=\"M12 5v14M5 12h14\"/>',\n  edit: '<path d=\"M12 20h9\"/><path d=\"M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4z\"/>',\n  trash: '<path d=\"M3 6h18M8 6V4h8v2M19 6l-1 14H6L5 6\"/>',\n  hist: '<path d=\"M3 12a9 9 0 1 0 3-6.7L3 8\"/><path d=\"M3 3v5h5M12 7v5l3 3\"/>',\n  x: '<path d=\"M18 6L6 18M6 6l12 12\"/>',\n  left: '<path d=\"M15 18l-6-6 6-6\"/>', right: '<path d=\"M9 18l6-6-6-6\"/>',\n  tg: '<path d=\"M22 3L2 11l6 2 2 7 3-4 5 4z\"/><path d=\"M8 13l9-6-6 8\"/>',\n  userplus: '<circle cx=\"9\" cy=\"8\" r=\"4\"/><path d=\"M2 21a7 7 0 0 1 14 0M19 8v6M16 11h6\"/>',\n  cal: '<rect x=\"3\" y=\"4\" width=\"18\" height=\"18\" rx=\"2\"/><path d=\"M16 2v4M8 2v4M3 10h18\"/>',\n  out: '<path d=\"M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4M16 17l5-5-5-5M21 12H9\"/>',\n};\nconst icon = (n, cls = '') => `<svg class=\"${cls}\" viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2\" stroke-linecap=\"round\" stroke-linejoin=\"round\">${I[n] || ''}</svg>`;\n\n// ---------- API ----------\nasync function api(path, opts = {}) {\n  const o = { method: opts.method || 'GET', headers: {}, credentials: 'same-origin' };\n  if (opts.body !== undefined) {\n    if (opts.raw) o.body = opts.body;\n    else { o.headers['content-type'] = 'application/json'; o.body = JSON.stringify(opts.body); }\n  }\n  const r = await fetch('/api' + path, o);\n  let data = null; try { data = await r.json(); } catch { }\n  if (r.status === 401 && path !== '/login') {\n    if (S.me) { S.me = null; $('#app').innerHTML = ''; renderLogin(); }\n    throw new Error('Tizimga kiring');\n  }\n  if (!r.ok) throw new Error((data && data.error) || 'Xatolik yuz berdi');\n  return data;\n}\nconst post = (p, body) => api(p, { method: 'POST', body });\nconst put = (p, body) => api(p, { method: 'PUT', body });\nconst del = p => api(p, { method: 'DELETE' });\n\nfunction toast(msg, err = false) {\n  const d = document.createElement('div'); d.textContent = msg; if (err) d.className = 'err';\n  $('#toast').appendChild(d); setTimeout(() => d.remove(), err ? 4500 : 2600);\n}\nasync function guard(fn, btn) {\n  if (btn) btn.disabled = true;\n  try { return await fn(); } catch (e) { toast(e.message, true); } finally { if (btn) btn.disabled = false; }\n}\n\n// ---------- modal ----------\nfunction modal(title, html, onMount) {\n  const root = $('#modal-root');\n  const back = document.createElement('div'); back.className = 'mback';\n  back.innerHTML = `<div class=\"modal\" role=\"dialog\"><h2><span>${esc(title)}</span><button class=\"iconbtn\" data-close>${icon('x')}</button></h2><div class=\"mbody\">${html}</div></div>`;\n  const close = () => back.remove();\n  back.addEventListener('click', e => { if (e.target === back || e.target.closest('[data-close]')) close(); });\n  root.appendChild(back);\n  if (onMount) onMount($('.mbody', back), close);\n  const f = $('input.in, select.in', back); if (f && window.innerWidth > 820) f.focus();\n  return close;\n}\nfunction confirmBox(text) {\n  return new Promise(res => {\n    modal('Tasdiqlang', `<p>${esc(text)}</p><div class=\"row mt\"><button class=\"btn grow\" data-close>Bekor qilish</button><button class=\"btn p grow\" id=\"cf-ok\">Ha</button></div>`,\n      (el, close) => { $('#cf-ok', el).onclick = () => { close(); res(true); }; $$('[data-close]', el).forEach(b => b.addEventListener('click', () => res(false))); });\n  });\n}\nconst formData = form => Object.fromEntries(new FormData(form).entries());\n\n// ---------- state & routing ----------\nconst S = { me: null, cache: {} };\nconst NAV = [\n  ['dashboard', 'Bosh sahifa', 'home'], ['attendance', 'Davomat', 'check'], ['payments', \"To'lovlar\", 'pay'],\n  ['students', \"O'quvchilar\", 'users'], ['groups', 'Guruhlar', 'group'], ['courses', 'Kurslar', 'book'],\n  ['teachers', \"O'qituvchilar\", 'teacher'], ['reports', 'Hisobot', 'chart'], ['settings', 'Sozlamalar', 'gear'],\n];\nconst route = () => { const h = location.hash.replace(/^#\\/?/, ''); const [p, qs] = h.split('?'); return { page: p || 'dashboard', params: new URLSearchParams(qs || '') }; };\nconst go = (page, params) => { location.hash = '#/' + page + (params ? '?' + new URLSearchParams(params) : ''); };\nwindow.addEventListener('hashchange', () => { $('#modal-root').innerHTML = ''; render(); });\n\nasync function lists(force) {\n  if (force || !S.cache.groups) {\n    const [groups, courses, teachers, branches] = await Promise.all([api('/groups'), api('/courses'), api('/teachers'), api('/branches')]);\n    Object.assign(S.cache, { groups, courses, teachers, branches });\n  }\n  return S.cache;\n}\nconst invalidate = () => { S.cache = {}; };\n\nasync function render() {\n  if (!S.me) {\n    try { S.me = await api('/me'); } catch { S.me = null; }\n    if (!S.me) return renderLogin();\n  }\n  const { page } = route();\n  const shell = $('.shell') || buildShell();\n  $$('.nav a, .bottom a').forEach(a => a.classList.toggle('on', a.dataset.p === page));\n  const main = $('.main');\n  main.innerHTML = '<div class=\"empty\">Yuklanmoqda…</div>';\n  const fn = PAGES[page] || PAGES.dashboard;\n  try { await fn(main); } catch (e) { main.innerHTML = `<div class=\"card empty\">${esc(e.message)}</div>`; }\n  window.scrollTo(0, 0);\n}\nfunction buildShell() {\n  const app = $('#app');\n  app.innerHTML = `<div class=\"shell\">\n    <aside class=\"side\"><div class=\"brand\"><img src=\"/icon.svg\" alt=\"\"><span>${esc(S.me.center_name)}</span></div>\n      <nav class=\"nav\">${NAV.map(([p, t, i]) => `<a href=\"#/${p}\" data-p=\"${p}\">${icon(i)}${t}</a>`).join('')}\n      <a href=\"#\" id=\"logout1\">${icon('out')}Chiqish</a></nav></aside>\n    <main class=\"main\"></main>\n    <nav class=\"bottom\">${NAV.slice(0, 4).map(([p, t, i]) => `<a href=\"#/${p}\" data-p=\"${p}\">${icon(i)}<span>${t}</span></a>`).join('')}\n      <button id=\"morebtn\">${icon('menu')}<span>Menyu</span></button></nav></div>`;\n  $('#logout1').onclick = e => { e.preventDefault(); logout(); };\n  $('#morebtn').onclick = () => modal('Menyu', `<div class=\"list\">${NAV.slice(4).map(([p, t, i]) => `<a class=\"item\" href=\"#/${p}\" data-close>${icon(i, 'ic-m')}<span class=\"b\">${t}</span></a>`).join('')}\n    <a class=\"item\" href=\"#\" id=\"logout2\">${icon('out')}<span class=\"b\">Chiqish</span></a></div>`, (el, close) => {\n    $$('a', el).forEach(a => a.addEventListener('click', close));\n    $('#logout2', el).onclick = e => { e.preventDefault(); logout(); };\n    $$('svg', el).forEach(s => { s.style.width = '22px'; s.style.height = '22px'; s.style.color = 'var(--pri)'; });\n  });\n  return $('.shell');\n}\nasync function logout() { await post('/logout').catch(() => { }); S.me = null; invalidate(); location.hash = ''; render(); }\n\nfunction renderLogin() {\n  $('#app').innerHTML = `<div class=\"login\"><form class=\"card\" id=\"lf\">\n    <div class=\"brand\"><img src=\"/icon.svg\" alt=\"\" style=\"width:40px;height:40px\"><span>PrimeAcademy</span></div>\n    <label class=\"f\"><span>Login</span><input class=\"in\" name=\"username\" autocomplete=\"username\" required></label>\n    <label class=\"f\"><span>Parol</span><input class=\"in\" type=\"password\" name=\"password\" autocomplete=\"current-password\" required></label>\n    <button class=\"btn p block\" type=\"submit\">Kirish</button></form></div>`;\n  $('#lf').onsubmit = e => {\n    e.preventDefault();\n    guard(async () => { await post('/login', formData(e.target)); S.me = null; $('#app').innerHTML = ''; await render(); }, $('button', e.target));\n  };\n}\n\n// ---------- forms ----------\nconst opt = (arr, sel, empty) => (empty !== undefined ? `<option value=\"\">${esc(empty)}</option>` : '') + arr.map(x => `<option value=\"${x.id}\" ${String(x.id) === String(sel ?? '') ? 'selected' : ''}>${esc(x.name)}</option>`).join('');\n\nasync function studentForm(st = null, presetGroup) {\n  const { groups } = await lists();\n  const isNew = !st; st = st || {};\n  modal(isNew ? \"Yangi o'quvchi\" : \"O'quvchini tahrirlash\", `<form id=\"sf\">\n    <label class=\"f\"><span>F.I.Sh *</span><input class=\"in\" name=\"name\" required value=\"${esc(st.name)}\"></label>\n    <label class=\"f\"><span>Telefon</span><input class=\"in\" name=\"phone\" type=\"tel\" placeholder=\"+998\" value=\"${esc(st.phone)}\"></label>\n    <div class=\"grid g2\"><label class=\"f\"><span>Ota-ona ismi</span><input class=\"in\" name=\"parent_name\" value=\"${esc(st.parent_name)}\"></label>\n    <label class=\"f\"><span>Ota-ona telefoni</span><input class=\"in\" name=\"parent_phone\" type=\"tel\" placeholder=\"+998\" value=\"${esc(st.parent_phone)}\"></label></div>\n    ${isNew ? `<div class=\"grid g2\"><label class=\"f\"><span>Guruh</span><select class=\"in\" name=\"group_id\">${opt(groups.filter(g => g.active), presetGroup, '— tanlanmagan —')}</select></label>\n    <label class=\"f\"><span>Chegirma (so'm)</span><input class=\"in\" name=\"discount\" type=\"number\" min=\"0\" step=\"1\" value=\"0\"></label></div>` : ''}\n    <label class=\"f\"><span>Izoh</span><textarea class=\"in\" name=\"note\" rows=\"2\">${esc(st.note)}</textarea></label>\n    ${!isNew ? `<label class=\"row small mt\" style=\"margin-bottom:12px\"><input type=\"checkbox\" name=\"active\" ${st.active ? 'checked' : ''}> Faol o'quvchi</label>` : ''}\n    <button class=\"btn p block\">Saqlash</button></form>`, (el, close) => {\n    $('#sf', el).onsubmit = e => {\n      e.preventDefault(); const d = formData(e.target);\n      if (!isNew) d.active = !!e.target.active.checked;\n      guard(async () => {\n        if (isNew) { const r = await post('/students', d); toast(\"O'quvchi qo'shildi\"); close(); invalidate(); render(); if (r.id) studentDetail(r.id); }\n        else { await put('/students/' + st.id, d); toast('Saqlandi'); close(); invalidate(); render(); }\n      }, $('button', e.target));\n    };\n  });\n}\n\nasync function studentDetail(id) {\n  const st = await api('/students/' + id);\n  const { groups } = await lists();\n  const att = st.attendance || {};\n  const html = `\n    <div class=\"row\"><div class=\"av\">${esc(initials(st.name))}</div><div class=\"grow\"><div class=\"b\">${esc(st.name)}</div>\n      <div class=\"small muted\">${esc(st.phone || '')} ${st.parent_phone ? '· Ota-ona: ' + esc(st.parent_phone) : ''}</div></div>\n      <button class=\"iconbtn\" id=\"sd-edit\">${icon('edit')}</button></div>\n    ${st.debt ? `<div class=\"warnbox mt\">Qarzdorlik: <b>${money(st.debt)} so'm</b><br><span class=\"small\">${st.debt_items.map(i => `${esc(i.group_name)}: ${i.months.map(monthName).join(', ')}`).join('<br>')}</span></div>` : ''}\n    <div class=\"card mt\" style=\"box-shadow:none;border:1px solid var(--line)\">\n      <div class=\"b small\">Telegram (ota-onaga xabar)</div>\n      ${st.has_tg ? `<div class=\"row sp mt\"><span class=\"badge b-ok\">Ulangan ✓</span><button class=\"btn sm d\" id=\"sd-tgreset\">Uzish</button></div>`\n      : st.tg_link ? `<div class=\"small muted mt\">Bu havolani ota-onaga yuboring. U bosib \"Start\" qilsa, xabarlar boradi:</div>\n        <div class=\"row mt\"><input class=\"in small\" readonly value=\"${esc(st.tg_link)}\" id=\"sd-link\"><button class=\"btn sm\" id=\"sd-copy\">Nusxa</button></div>\n        <a class=\"btn sm mt block\" target=\"_blank\" href=\"https://t.me/share/url?url=${encodeURIComponent(st.tg_link)}&text=${encodeURIComponent(S.me.center_name + ': farzandingiz davomati va to\\'lovlari haqida xabar olish uchun bosing')}\">${icon('tg')} Telegram orqali ulashish</a>`\n      : `<div class=\"small muted mt\">Avval Sozlamalarda Telegram botni ulang.</div>`}\n    </div>\n    <div class=\"mt2 row sp\"><div class=\"b\">Guruhlari</div><button class=\"btn sm\" id=\"sd-addg\">${icon('plus')} Guruhga qo'shish</button></div>\n    <div class=\"list\">${st.enrollments.length ? st.enrollments.map(e => `<div class=\"item\"><div class=\"grow\"><div class=\"b\">${esc(e.group_name)}</div>\n      <div class=\"small muted\">${money(e.price)} so'm ${e.discount ? `· chegirma ${money(e.discount)}` : ''} · ${monthName(e.start_month)} dan</div></div>\n      <button class=\"iconbtn\" data-disc=\"${e.id}\" data-v=\"${e.discount}\" data-sm=\"${e.start_month}\">${icon('edit')}</button><button class=\"iconbtn\" data-unenroll=\"${e.id}\">${icon('trash')}</button></div>`).join('')\n      : '<div class=\"empty small\">Hech qaysi guruhda emas</div>'}</div>\n    <div class=\"mt2 b\">Oxirgi 30 kun davomati</div>\n    <div class=\"row wrap mt small\">${Object.entries(STATUS).map(([k, v]) => `<span class=\"badge ${k === 'keldi' ? 'b-ok' : k === 'kechikdi' ? 'b-warn' : k === 'sababli' ? 'b-info' : 'b-bad'}\">${v}: ${att[k] || 0}</span>`).join('')}</div>\n    <div class=\"mt2 b\">To'lovlar tarixi</div>\n    <div class=\"list\">${st.payments.length ? st.payments.map(p => `<div class=\"item\"><div class=\"grow\"><div class=\"b\">${money(p.amount)} so'm</div>\n      <div class=\"small muted\">${esc(p.group_name || '')} · ${monthName(p.month)} · ${METHODS[p.method] || p.method} · ${fmtDate(p.paid_at)}</div></div></div>`).join('')\n      : '<div class=\"empty small\">Hali to\\'lov yo\\'q</div>'}</div>\n    <button class=\"btn d block mt2\" id=\"sd-del\">${icon('trash')} O'quvchini o'chirish</button>`;\n  modal(\"O'quvchi\", html, (el, close) => {\n    const reopen = () => { close(); invalidate(); render(); studentDetail(id); };\n    $('#sd-edit', el).onclick = () => { close(); studentForm(st); };\n    const cp = $('#sd-copy', el); if (cp) cp.onclick = () => { navigator.clipboard?.writeText(st.tg_link).then(() => toast('Nusxa olindi'), () => { $('#sd-link', el).select(); }); };\n    const rs = $('#sd-tgreset', el); if (rs) rs.onclick = () => guard(async () => { if (await confirmBox('Telegram ulanishini uzasizmi?')) { await post(`/students/${id}/tg-reset`); reopen(); } });\n    $('#sd-addg', el).onclick = () => {\n      const avail = groups.filter(g => g.active && !st.enrollments.some(e => e.group_id === g.id));\n      modal(\"Guruhga qo'shish\", `<form id=\"ef\"><label class=\"f\"><span>Guruh</span><select class=\"in\" name=\"group_id\" required>${opt(avail, null, '— tanlang —')}</select></label>\n        <label class=\"f\"><span>Chegirma (so'm)</span><input class=\"in\" type=\"number\" name=\"discount\" min=\"0\" step=\"1\" value=\"0\"></label>\n        <label class=\"f\"><span>Qaysi oydan to'laydi</span><input class=\"in\" type=\"month\" name=\"start_month\" value=\"${S.me.month}\"></label>\n        <button class=\"btn p block\">Qo'shish</button></form>`, (el2, close2) => {\n        $('#ef', el2).onsubmit = e => { e.preventDefault(); guard(async () => { await post('/enrollments', { ...formData(e.target), student_id: id }); close2(); reopen(); }, $('button', e.target)); };\n      });\n    };\n    $$('[data-disc]', el).forEach(b => b.onclick = () => modal('Chegirma va boshlanish oyi', `<form id=\"df\">\n      <label class=\"f\"><span>Chegirma (so'm)</span><input class=\"in\" type=\"number\" name=\"discount\" min=\"0\" step=\"1\" value=\"${b.dataset.v}\"></label>\n      <label class=\"f\"><span>Qaysi oydan to'laydi</span><input class=\"in\" type=\"month\" name=\"start_month\" value=\"${b.dataset.sm}\"></label>\n      <button class=\"btn p block\">Saqlash</button></form>`, (el2, close2) => {\n      $('#df', el2).onsubmit = e => { e.preventDefault(); guard(async () => { await put('/enrollments/' + b.dataset.disc, formData(e.target)); close2(); reopen(); }); };\n    }));\n    $$('[data-unenroll]', el).forEach(b => b.onclick = () => guard(async () => { if (await confirmBox(\"O'quvchini bu guruhdan chiqarasizmi?\")) { await del('/enrollments/' + b.dataset.unenroll); reopen(); } }));\n    $('#sd-del', el).onclick = () => guard(async () => {\n      if (await confirmBox(`${st.name} va uning barcha to'lov/davomat yozuvlari o'chiriladi. Davom etasizmi? (Faqat vaqtincha to'xtatish uchun \"Faol\" belgisini olib tashlang.)`)) { await del('/students/' + id); close(); invalidate(); render(); toast(\"O'chirildi\"); }\n    });\n  });\n}\n\nasync function groupForm(g = null) {\n  const { courses, teachers, branches } = await lists();\n  const isNew = !g; g = g || { days: '1,3,5', active: 1 };\n  const days = String(g.days || '').split(',');\n  modal(isNew ? 'Yangi guruh' : 'Guruhni tahrirlash', `<form id=\"gf\">\n    <label class=\"f\"><span>Guruh nomi *</span><input class=\"in\" name=\"name\" required value=\"${esc(g.name)}\" placeholder=\"Masalan: English Group 1\"></label>\n    <label class=\"f\"><span>Kurs (narx kursdan olinadi)</span><select class=\"in\" name=\"course_id\">${opt(courses.filter(c => c.active || c.id === g.course_id), g.course_id, '— tanlanmagan —')}</select></label>\n    <label class=\"f\"><span>O'qituvchi</span><select class=\"in\" name=\"teacher_id\">${opt(teachers, g.teacher_id, '— tanlanmagan —')}</select></label>\n    ${branches.length ? `<label class=\"f\"><span>Filial</span><select class=\"in\" name=\"branch_id\">${opt(branches, g.branch_id, '— tanlanmagan —')}</select></label>` : ''}\n    <label class=\"f\"><span>Dars kunlari</span><div class=\"days\">${DAYS.map((d, i) => `<label><input type=\"checkbox\" name=\"d\" value=\"${i + 1}\" ${days.includes(String(i + 1)) ? 'checked' : ''}><span>${d}</span></label>`).join('')}</div></label>\n    <label class=\"f\"><span>Dars vaqti</span><input class=\"in\" type=\"time\" name=\"time\" value=\"${esc(g.time)}\"></label>\n    ${!isNew ? `<label class=\"row small\" style=\"margin-bottom:12px\"><input type=\"checkbox\" name=\"active\" ${g.active ? 'checked' : ''}> Faol guruh</label>` : ''}\n    ${!courses.length ? `<div class=\"infobox\" style=\"margin-bottom:12px\">Narx belgilash uchun avval <a href=\"#/courses\" data-close>Kurslar</a> bo'limida kurs qo'shing.</div>` : ''}\n    <button class=\"btn p block\">Saqlash</button></form>`, (el, close) => {\n    $('#gf', el).onsubmit = e => {\n      e.preventDefault(); const f = e.target; const d = formData(f);\n      d.days = $$('input[name=d]:checked', f).map(x => x.value); delete d.d;\n      if (!isNew) d.active = !!f.active.checked;\n      guard(async () => { if (isNew) await post('/groups', d); else await put('/groups/' + g.id, d); toast('Saqlandi'); close(); invalidate(); render(); }, $('button', f));\n    };\n  });\n}\n\n// ---------- pages ----------\nconst PAGES = {};\n\nPAGES.dashboard = async main => {\n  const br = route().params.get('branch') || '';\n  const d = await api('/dashboard' + (br ? '?branch=' + br : ''));\n  const branches = S.me.branches || [];\n  const stat = (l, v, i, bg) => `<div class=\"card stat\"><div><div class=\"l\">${l}</div><div class=\"v\">${v}</div></div><div class=\"ic ${bg}\">${icon(i)}</div></div>`;\n  main.innerHTML = `\n    <div class=\"top\"><h1>Bosh sahifa</h1>${branches.length ? `<select class=\"in\" id=\"brsel\" style=\"width:auto\">${opt(branches, br, 'Barcha filiallar')}</select>` : ''}</div>\n    ${S.me.default_pass ? `<div class=\"warnbox\" style=\"margin-bottom:12px\">⚠️ Standart parol ishlatilmoqda (admin / admin123). <a href=\"#/settings\">Sozlamalarda</a> parolni almashtiring!</div>` : ''}\n    <div class=\"grid g2\">\n      ${stat(\"Jami o'quvchilar\", d.students, 'users', 'bg1')}${stat('Jami guruhlar', d.groups, 'group', 'bg2')}\n      ${stat(\"O'qituvchilar\", d.teachers, 'teacher', 'bg3')}${stat('Faol kurslar', d.courses, 'book', 'bg4')}\n      ${stat(\"Shu oy yangi o'quvchilar\", d.new_students, 'userplus', 'bg5')}${stat('Shu oy tushum', money(d.income) + ' <span class=\"small muted\">so\\'m</span>', 'money', 'bg6')}\n    </div>\n    <div class=\"quick mt\"><h3>${icon('chart', '').replace('<svg', '<svg style=\"width:16px;height:16px;vertical-align:-3px\"')} Tezkor amallar</h3><div class=\"row\">\n      <button id=\"qa-st\">${icon('userplus').replace('<svg', '<svg style=\"width:16px;height:16px;vertical-align:-3px\"')} O'quvchi qo'shish</button>\n      <button id=\"qa-gr\">${icon('group').replace('<svg', '<svg style=\"width:16px;height:16px;vertical-align:-3px\"')} Yangi guruh</button>\n      <button id=\"qa-co\">${icon('book').replace('<svg', '<svg style=\"width:16px;height:16px;vertical-align:-3px\"')} Yangi kurs</button>\n      <button id=\"qa-pay\">${icon('pay').replace('<svg', '<svg style=\"width:16px;height:16px;vertical-align:-3px\"')} To'lov qabul qilish</button></div></div>\n    <div class=\"card mt\"><div class=\"row sp\"><div class=\"b\">Bugungi darslar</div><span class=\"small muted\">${fmtDate(S.me.today)}</span></div>\n      <div class=\"list\">${d.today_groups.length ? d.today_groups.map(g => `<div class=\"item\"><div class=\"grow\"><div class=\"b\">${esc(g.name)}</div>\n        <div class=\"small muted\">${esc(g.time || '')} ${g.teacher ? '· ' + esc(g.teacher) : ''} · ${g.n} o'quvchi</div></div>\n        ${g.marked ? '<span class=\"badge b-ok\">Belgilangan</span>' : `<a class=\"btn sm p\" href=\"#/attendance?group=${g.id}\">Davomat</a>`}</div>`).join('')\n        : '<div class=\"empty small\">Bugun dars yo\\'q (guruhlarga dars kunlarini belgilang)</div>'}</div></div>\n    <a class=\"card mt row sp\" href=\"#/payments?filter=debt\" style=\"display:flex;color:inherit\"><div><div class=\"b\">Qarzdorlar</div><div class=\"small muted\">${d.debtors_count} nafar o'quvchi</div></div>\n      <div class=\"b\" style=\"color:var(--bad)\">${money(d.debt_total)} so'm</div></a>`;\n  const bs = $('#brsel'); if (bs) bs.onchange = () => go('dashboard', bs.value ? { branch: bs.value } : null);\n  $('#qa-st').onclick = () => studentForm();\n  $('#qa-gr').onclick = () => groupForm();\n  $('#qa-co').onclick = () => simpleForm('courses');\n  $('#qa-pay').onclick = () => go('payments');\n};\n\nPAGES.attendance = async main => {\n  const { groups } = await lists();\n  const p = route().params;\n  const act = groups.filter(g => g.active);\n  let gid = p.get('group') || localStorage.getItem('att_g') || (act[0] && act[0].id) || '';\n  if (!act.some(g => String(g.id) === String(gid))) gid = act[0] ? act[0].id : '';\n  let date = p.get('date') || S.me.today, lesson = 1, data = null, marks = {};\n  main.innerHTML = `<div class=\"top\"><h1>Davomat</h1></div>\n    ${!act.length ? `<div class=\"card empty\">Avval guruh yarating. <br><br><button class=\"btn p\" id=\"ng\">${icon('plus')} Yangi guruh</button></div>` : `\n    <div class=\"card\"><div class=\"grid g2\"><label class=\"f\" style=\"margin:0\"><span>Guruh</span><select class=\"in\" id=\"a-g\">${opt(act, gid)}</select></label>\n      <label class=\"f\" style=\"margin:0\"><span>Sana</span><input class=\"in\" type=\"date\" id=\"a-d\" value=\"${date}\" max=\"${S.me.today}\"></label></div></div>\n    <div id=\"a-body\" class=\"mt\"></div>`}`;\n  if (!act.length) { $('#ng').onclick = () => groupForm(); return; }\n  const body = $('#a-body');\n  const load = async () => {\n    localStorage.setItem('att_g', gid);\n    body.innerHTML = '<div class=\"empty\">Yuklanmoqda…</div>';\n    data = await api(`/attendance?group_id=${gid}&date=${date}&lesson=${lesson}`);\n    marks = Object.fromEntries(data.students.map(s => [s.id, s.status || '']));\n    draw();\n  };\n  const draw = () => {\n    const done = Object.values(marks).filter(Boolean).length;\n    const tgN = data.students.filter(s => s.has_tg).length;\n    body.innerHTML = !data.students.length ? `<div class=\"card empty\">Bu guruhda o'quvchi yo'q. <br><br><a class=\"btn p\" href=\"#/groups?open=${gid}\">O'quvchi qo'shish</a></div>` : `\n      <div class=\"card\">\n        <div class=\"row wrap\" style=\"gap:6px\">${Object.entries(STATUS).map(([k, v]) => `<button class=\"btn sm\" data-all=\"${k}\">Hammasi: ${v}</button>`).join('')}</div>\n        ${data.lessons >= 1 ? `<div class=\"warnbox mt small\">Bu kuni guruh ${data.lessons >= 2 ? 'ikki marta' : ''} dars qilgan bo'lishi mumkin. Qaysi dars uchun belgilayapsiz?\n          <div class=\"tabs mt\">${[1, 2, 3].slice(0, Math.max(2, data.lessons + 1)).map(n => `<button data-lesson=\"${n}\" class=\"${n === lesson ? 'on' : ''}\">${icon('cal').replace('<svg', '<svg style=\"width:13px;height:13px;vertical-align:-2px\"')} ${n}-dars</button>`).join('')}</div></div>` : ''}\n        <div class=\"mt\">${data.students.map((s, i) => `<div class=\"att-item\" data-s=\"${s.id}\"><div class=\"row sp\"><div><span class=\"muted small\">${i + 1}.</span> <span class=\"b\">${esc(s.name)}</span></div>\n          ${s.has_tg ? `<span title=\"Telegram ulangan\" style=\"color:var(--info)\">${icon('tg').replace('<svg', '<svg style=\"width:16px;height:16px\"')}</span>` : ''}</div>\n          <div class=\"st-btns\">${Object.entries(STATUS).map(([k, v]) => `<button data-st=\"${k}\" class=\"${k} ${marks[s.id] === k ? 'on' : ''}\">${v}</button>`).join('')}</div></div>`).join('')}</div>\n      </div>\n      <div class=\"sticky-save card\"><div class=\"row sp small muted\" style=\"margin-bottom:8px\"><span>Belgilangan: ${done}/${data.students.length}</span>\n        ${date === S.me.today ? `<label class=\"row\"><input type=\"checkbox\" id=\"a-n\" checked> Ota-onaga xabar (${tgN})</label>` : '<span>O\\'tgan sana — xabar yuborilmaydi</span>'}</div>\n        <button class=\"btn ok block\" id=\"a-save\">Saqlash</button></div>`;\n    $$('[data-all]', body).forEach(b => b.onclick = () => { data.students.forEach(s => marks[s.id] = b.dataset.all); draw(); });\n    $$('[data-lesson]', body).forEach(b => b.onclick = () => { lesson = +b.dataset.lesson; load(); });\n    $$('.att-item', body).forEach(it => $$('[data-st]', it).forEach(b => b.onclick = () => {\n      const sid = it.dataset.s; marks[sid] = marks[sid] === b.dataset.st ? '' : b.dataset.st;\n      $$('[data-st]', it).forEach(x => x.classList.toggle('on', x.dataset.st === marks[sid]));\n      $('.sticky-save span', body).textContent = `Belgilangan: ${Object.values(marks).filter(Boolean).length}/${data.students.length}`;\n    }));\n    const sv = $('#a-save', body);\n    if (sv) sv.onclick = () => guard(async () => {\n      const n = $('#a-n', body);\n      const r = await post('/attendance', { group_id: +gid, date, lesson, notify: n ? n.checked : false, marks: Object.entries(marks).map(([student_id, status]) => ({ student_id: +student_id, status })) });\n      toast(`Saqlandi ✓${r.notified ? ` · ${r.notified} ta ota-onaga xabar yuborildi` : ''}`);\n      await load();\n    }, sv);\n  };\n  $('#a-g').onchange = e => { gid = e.target.value; lesson = 1; load(); };\n  $('#a-d').onchange = e => { date = e.target.value; lesson = 1; load(); };\n  await load();\n};\n\nPAGES.payments = async main => {\n  const { groups } = await lists();\n  const p = route().params;\n  let month = p.get('month') || S.me.month, filter = p.get('filter') || 'all', gid = p.get('group') || '', qs = '';\n  main.innerHTML = `<div class=\"top\"><h1>To'lovlar</h1><button class=\"btn sm\" id=\"remind\">${icon('tg')} Qarzdorlarga eslatma</button></div>\n    <div class=\"card\"><div class=\"row sp wrap\"><div class=\"monthnav\"><button class=\"btn sm\" id=\"pm\">${icon('left').replace('<svg', '<svg style=\"width:16px;height:16px\"')}</button>\n      <div class=\"m\" id=\"mlabel\"></div><button class=\"btn sm\" id=\"nm\">${icon('right').replace('<svg', '<svg style=\"width:16px;height:16px\"')}</button></div>\n      <select class=\"in\" id=\"pg\" style=\"width:auto;max-width:200px\">${opt(groups, gid, 'Barcha guruhlar')}</select></div>\n      <input class=\"in mt\" id=\"pq\" placeholder=\"Ism yoki telefon bo'yicha qidirish…\">\n      <div class=\"tabs mt\" id=\"pf\">${[['all', 'Hammasi'], ['debt', \"To'lamaganlar\"], ['paid', \"To'laganlar\"]].map(([k, v]) => `<button data-f=\"${k}\" class=\"${k === filter ? 'on' : ''}\">${v}</button>`).join('')}</div></div>\n    <div id=\"ptot\" class=\"grid g3 mt\"></div><div id=\"plist\" class=\"grid mt\"></div>`;\n  const load = async () => {\n    $('#mlabel').textContent = monthName(month);\n    const d = await api(`/payments/board?month=${month}&filter=${filter}&group_id=${gid}&q=${encodeURIComponent(qs)}`);\n    const t = d.totals;\n    $('#ptot').innerHTML = `<div class=\"card\"><div class=\"small muted\">Kutilgan</div><div class=\"b\">${money(t.due)}</div></div>\n      <div class=\"card\"><div class=\"small muted\">To'langan</div><div class=\"b\" style=\"color:var(--ok)\">${money(t.paid)}</div></div>\n      <div class=\"card\"><div class=\"small muted\">Qoldiq (${t.debtors})</div><div class=\"b\" style=\"color:var(--bad)\">${money(t.remaining)}</div></div>`;\n    const st = { paid: ['To\\'langan', 'b-ok'], pending: ['Kutilmoqda', 'b-warn'], overdue: ['Muddati o\\'tgan', 'b-bad'] };\n    $('#plist').innerHTML = d.rows.length ? d.rows.map(r => `<div class=\"card pay ${r.status}\">\n      <div class=\"row\"><div class=\"av\">${esc(initials(r.student_name))}</div><div class=\"grow\"><div class=\"row wrap\" style=\"gap:6px\"><span class=\"b\">${esc(r.student_name)}</span><span class=\"badge ${st[r.status][1]}\">${st[r.status][0]}</span></div>\n        <div class=\"meta\"><span>${icon('group').replace('<svg', '<svg style=\"width:13px;height:13px;vertical-align:-2px\"')} ${esc(r.group_name)}</span><span class=\"badge b-info\">${monthName(r.month)}</span></div></div></div>\n      <div class=\"row sp mt\"><div class=\"b\" style=\"font-size:18px\">${money(r.paid)}</div><div class=\"small\">${r.discount ? `<span class=\"strike\">${money(r.price)}</span> ` : ''}<b style=\"color:var(--ok)\">${money(r.due)}</b></div></div>\n      <div class=\"bar\"><i style=\"width:${r.due ? Math.min(100, r.paid / r.due * 100) : 100}%\"></i></div>\n      <div class=\"row sp small\">${r.discount ? `<span class=\"badge b-ok\">−${money(r.discount)} chegirma</span>` : '<span></span>'}<span class=\"muted\">${r.due_day}-sanagacha</span></div>\n      ${r.remaining ? `<div class=\"mt\"><span class=\"badge b-bad\" style=\"font-size:13px\">${money(r.remaining)} so'm qoldi</span></div>` : ''}\n      <div class=\"row mt\" style=\"justify-content:flex-end\"><button class=\"iconbtn\" data-h=\"${r.student_id}|${r.group_id}\" title=\"Tarix\">${icon('hist')}</button>\n        ${r.remaining ? `<button class=\"btn sm p\" data-pay='${esc(JSON.stringify({ s: r.student_id, g: r.group_id, n: r.student_name, gn: r.group_name, rem: r.remaining, tg: r.has_tg }))}'>${icon('pay').replace('<svg', '<svg style=\"width:15px;height:15px\"')} To'lash</button>` : ''}</div>\n    </div>`).join('') : `<div class=\"card empty\">${groups.length ? \"Bu oy uchun yozuv yo'q\" : \"Avval kurs, guruh va o'quvchi qo'shing\"}</div>`;\n    $$('[data-pay]').forEach(b => b.onclick = () => payForm(JSON.parse(b.dataset.pay), month, load));\n    $$('[data-h]').forEach(b => b.onclick = () => { const [s, g] = b.dataset.h.split('|'); payHistory(s, g, load); });\n  };\n  $('#pm').onclick = () => { month = addMonths(month, -1); load(); };\n  $('#nm').onclick = () => { month = addMonths(month, 1); load(); };\n  $('#pg').onchange = e => { gid = e.target.value; load(); };\n  let tmr; $('#pq').oninput = e => { clearTimeout(tmr); tmr = setTimeout(() => { qs = e.target.value; load(); }, 300); };\n  $$('#pf button').forEach(b => b.onclick = () => { filter = b.dataset.f; $$('#pf button').forEach(x => x.classList.toggle('on', x === b)); load(); });\n  $('#remind').onclick = () => debtorsModal();\n  await load();\n};\n\nfunction payForm(r, month, after) {\n  modal(\"To'lov qabul qilish\", `<form id=\"pf2\">\n    <div class=\"b\">${esc(r.n)}</div><div class=\"small muted\" style=\"margin-bottom:12px\">${esc(r.gn)} · ${monthName(month)}</div>\n    <label class=\"f\"><span>Summa (so'm)</span><input class=\"in\" type=\"number\" name=\"amount\" min=\"1\" step=\"1\" required value=\"${r.rem}\" inputmode=\"numeric\"></label>\n    <label class=\"f\"><span>To'lov turi</span><div class=\"tabs\" id=\"mt\">${Object.entries(METHODS).map(([k, v], i) => `<button type=\"button\" data-m=\"${k}\" class=\"${i ? '' : 'on'}\">${v}</button>`).join('')}</div></label>\n    <label class=\"f\"><span>Qaysi oy uchun</span><input class=\"in\" type=\"month\" name=\"month\" value=\"${month}\" required></label>\n    <label class=\"f\"><span>Izoh</span><input class=\"in\" name=\"note\"></label>\n    ${r.tg ? `<label class=\"row small\" style=\"margin-bottom:12px\"><input type=\"checkbox\" name=\"notify\" checked> Ota-onaga Telegram'da chek yuborish</label>` : ''}\n    <button class=\"btn ok block\">Qabul qilish</button></form>`, (el, close) => {\n    let method = 'naqd';\n    $$('#mt button', el).forEach(b => b.onclick = () => { method = b.dataset.m; $$('#mt button', el).forEach(x => x.classList.toggle('on', x === b)); });\n    $('#pf2', el).onsubmit = e => {\n      e.preventDefault(); const f = e.target;\n      guard(async () => {\n        const res = await post('/payments', { student_id: r.s, group_id: r.g, amount: +f.amount.value, month: f.month.value, method, note: f.note.value, notify: f.notify ? f.notify.checked : false });\n        toast(\"To'lov qabul qilindi ✓\" + (res.notified ? ' · chek yuborildi' : '')); close(); after && after();\n      }, $('button.ok', f));\n    };\n  });\n}\n\nasync function payHistory(sid, gid, after) {\n  const rows = await api(`/payments?student_id=${sid}&group_id=${gid}`);\n  modal(\"To'lovlar tarixi\", `<div class=\"list\">${rows.length ? rows.map(p => `<div class=\"item\"><div class=\"grow\"><div class=\"b\">${money(p.amount)} so'm</div>\n    <div class=\"small muted\">${monthName(p.month)} uchun · ${METHODS[p.method] || p.method} · ${fmtDate(p.paid_at)} ${p.paid_at.slice(11, 16)}${p.note ? ' · ' + esc(p.note) : ''}</div></div>\n    <button class=\"iconbtn\" data-d=\"${p.id}\">${icon('trash')}</button></div>`).join('') : '<div class=\"empty\">Hali to\\'lov yo\\'q</div>'}</div>`, (el, close) => {\n    $$('[data-d]', el).forEach(b => b.onclick = () => guard(async () => { if (await confirmBox(\"Bu to'lovni o'chirasizmi?\")) { await del('/payments/' + b.dataset.d); close(); toast(\"O'chirildi\"); after && after(); } }));\n  });\n}\n\nasync function debtorsModal() {\n  const list = await api('/debtors');\n  const tgN = list.filter(d => d.has_tg).length;\n  modal('Qarzdorlar', `${list.length ? `<div class=\"infobox small\">${list.length} nafar qarzdor, ulardan ${tgN} tasining ota-onasi Telegram'ga ulangan.</div>\n    <div class=\"list mt\">${list.map(d => `<div class=\"item\"><div class=\"grow\"><div class=\"b\">${esc(d.student_name)}</div><div class=\"small muted\">${d.items.map(i => `${esc(i.group_name)}: ${i.months.map(monthName).join(', ')}`).join('; ')}</div>\n      <div class=\"small\">${d.parent_phone ? `<a href=\"tel:${esc(d.parent_phone)}\">${esc(d.parent_phone)}</a>` : ''} ${d.has_tg ? '<span class=\"badge b-info\">Telegram</span>' : ''}</div></div>\n      <div class=\"b\" style=\"color:var(--bad);white-space:nowrap\">${money(d.debt)}</div></div>`).join('')}</div>\n    <button class=\"btn p block mt\" id=\"sendrem\" ${tgN ? '' : 'disabled'}>${icon('tg')} ${tgN} ta ota-onaga eslatma yuborish</button>`\n    : '<div class=\"empty\">Qarzdorlar yo\\'q 🎉</div>'}`, (el) => {\n    const b = $('#sendrem', el);\n    if (b) b.onclick = () => guard(async () => { const r = await post('/debtors/remind', {}); toast(`${r.sent} ta eslatma yuborildi`); }, b);\n  });\n}\n\nPAGES.students = async main => {\n  let qs = '';\n  main.innerHTML = `<div class=\"top\"><h1>O'quvchilar</h1><div class=\"row\"><button class=\"btn sm\" id=\"imp\">Excel'dan yuklash</button><button class=\"btn p sm\" id=\"add\">${icon('plus')} Qo'shish</button></div></div>\n    <input class=\"in\" id=\"sq\" placeholder=\"Ism yoki telefon…\"><div class=\"card mt\"><div class=\"list\" id=\"sl\"></div></div>`;\n  const load = async () => {\n    const rows = await api('/students?q=' + encodeURIComponent(qs));\n    $('#sl').innerHTML = rows.length ? rows.map(s => `<div class=\"item\" data-id=\"${s.id}\" style=\"cursor:pointer;${s.active ? '' : 'opacity:.5'}\"><div class=\"av\">${esc(initials(s.name))}</div>\n      <div class=\"grow\"><div class=\"b\">${esc(s.name)} ${s.has_tg ? `<span style=\"color:var(--info)\">${icon('tg').replace('<svg', '<svg style=\"width:14px;height:14px;vertical-align:-2px\"')}</span>` : ''}</div>\n      <div class=\"small muted\">${esc(s.groups || 'Guruhsiz')}${s.phone ? ' · ' + esc(s.phone) : ''}</div></div>${s.active ? '' : '<span class=\"badge b-mute\">Nofaol</span>'}</div>`).join('')\n      : `<div class=\"empty\">O'quvchilar yo'q. \"Qo'shish\" yoki \"Excel'dan yuklash\" tugmasini bosing.</div>`;\n    $$('#sl .item').forEach(it => it.onclick = () => studentDetail(+it.dataset.id));\n  };\n  $('#add').onclick = () => studentForm();\n  $('#imp').onclick = importModal;\n  let t; $('#sq').oninput = e => { clearTimeout(t); t = setTimeout(() => { qs = e.target.value; load(); }, 250); };\n  await load();\n};\n\nfunction importModal() {\n  modal(\"Excel'dan yuklash\", `<div class=\"infobox small\">Excel (.xlsx) yoki CSV fayl tanlang. Birinchi qatorda ustun nomlari bo'lsin:<br>\n    <b>Ism</b>, <b>Telefon</b>, <b>Ota-ona</b>, <b>Ota-ona telefoni</b>, <b>Guruh</b>, <b>Chegirma</b><br>Guruh mavjud bo'lmasa, avtomatik yaratiladi. Takroriy o'quvchilar o'tkazib yuboriladi.</div>\n    <input type=\"file\" id=\"xf\" accept=\".xlsx,.csv,text/csv\" class=\"in mt\"><button class=\"btn p block mt\" id=\"xgo\">Yuklash</button><div id=\"xres\" class=\"mt\"></div>`, (el) => {\n    $('#xgo', el).onclick = () => guard(async () => {\n      const f = $('#xf', el).files[0]; if (!f) throw new Error('Fayl tanlang');\n      const r = await api('/import?name=' + encodeURIComponent(f.name), { method: 'POST', body: f, raw: true });\n      $('#xres', el).innerHTML = `<div class=\"infobox\">✅ ${r.created} ta o'quvchi qo'shildi, ${r.groups_created} ta guruh yaratildi${r.skipped ? `, ${r.skipped} ta qator o'tkazib yuborildi` : ''}.</div>`;\n      invalidate(); if (route().page === 'students') PAGES.students($('.main'));\n    }, $('#xgo', el));\n  });\n}\n\nPAGES.groups = async main => {\n  const { groups } = await lists(true);\n  const open = route().params.get('open');\n  main.innerHTML = `<div class=\"top\"><h1>Guruhlar</h1><button class=\"btn p sm\" id=\"add\">${icon('plus')} Yangi guruh</button></div>\n    <div class=\"grid\">${groups.length ? groups.map(g => `<div class=\"card\" data-id=\"${g.id}\" style=\"cursor:pointer;${g.active ? '' : 'opacity:.55'}\">\n      <div class=\"row sp\"><div class=\"b\">${esc(g.name)}</div><span class=\"badge b-info\">${g.students} o'quvchi</span></div>\n      <div class=\"small muted mt\">${[g.course_name ? `${esc(g.course_name)} · ${money(g.price)} so'm` : 'Kurs tanlanmagan', g.teacher_name && esc(g.teacher_name), g.branch_name && esc(g.branch_name)].filter(Boolean).join(' · ')}</div>\n      <div class=\"small mt\">${g.days ? g.days.split(',').map(d => DAYS[d - 1]).join(', ') : 'Kunlar belgilanmagan'} ${g.time ? '· ' + esc(g.time) : ''}</div></div>`).join('')\n      : `<div class=\"card empty\">Guruhlar yo'q</div>`}</div>`;\n  $('#add').onclick = () => groupForm();\n  $$('[data-id]', main).forEach(c => c.onclick = () => groupDetail(+c.dataset.id));\n  if (open) groupDetail(+open);\n};\n\nasync function groupDetail(id) {\n  const g = await api('/groups/' + id);\n  modal(g.name, `<div class=\"small muted\">${g.course_name ? `${esc(g.course_name)} · ${money(g.price)} so'm/oy` : 'Kurs tanlanmagan'}${g.teacher_name ? ' · ' + esc(g.teacher_name) : ''}</div>\n    <div class=\"row mt wrap\"><button class=\"btn sm\" id=\"gd-e\">${icon('edit')} Tahrirlash</button><a class=\"btn sm\" href=\"#/attendance?group=${id}\" data-close>${icon('check')} Davomat</a>\n      <a class=\"btn sm\" href=\"#/payments?group=${id}\" data-close>${icon('pay')} To'lovlar</a></div>\n    <div class=\"row sp mt2\"><div class=\"b\">O'quvchilar (${g.students.length})</div><div class=\"row\"><button class=\"btn sm\" id=\"gd-ex\">Mavjudni qo'shish</button><button class=\"btn sm p\" id=\"gd-new\">${icon('plus')} Yangi</button></div></div>\n    <div class=\"list\">${g.students.length ? g.students.map(s => `<div class=\"item\"><div class=\"grow\" data-s=\"${s.id}\" style=\"cursor:pointer\"><div class=\"b\">${esc(s.name)}</div><div class=\"small muted\">${esc(s.phone || '')}${s.discount ? ` · chegirma ${money(s.discount)}` : ''}</div></div>\n      <button class=\"iconbtn\" data-rm=\"${s.eid}\">${icon('trash')}</button></div>`).join('') : '<div class=\"empty small\">Guruhda o\\'quvchi yo\\'q</div>'}</div>\n    <button class=\"btn d block mt2\" id=\"gd-del\">${icon('trash')} Guruhni o'chirish</button>`, (el, close) => {\n    const reopen = () => { close(); invalidate(); render().then(() => groupDetail(id)); };\n    $$('a', el).forEach(a => a.addEventListener('click', close));\n    $('#gd-e', el).onclick = () => { close(); groupForm(g); };\n    $('#gd-new', el).onclick = () => { close(); studentForm(null, id); };\n    $('#gd-ex', el).onclick = async () => {\n      const all = await api('/students');\n      const avail = all.filter(s => s.active && !g.students.some(x => x.id === s.id));\n      modal(\"Guruhga qo'shish\", `<form id=\"ge\"><label class=\"f\"><span>O'quvchi</span><select class=\"in\" name=\"student_id\" required>${opt(avail, null, '— tanlang —')}</select></label>\n        <label class=\"f\"><span>Chegirma (so'm)</span><input class=\"in\" type=\"number\" name=\"discount\" min=\"0\" step=\"1\" value=\"0\"></label>\n        <label class=\"f\"><span>Qaysi oydan to'laydi</span><input class=\"in\" type=\"month\" name=\"start_month\" value=\"${S.me.month}\"></label>\n        <button class=\"btn p block\">Qo'shish</button></form>`, (el2, close2) => {\n        $('#ge', el2).onsubmit = e => { e.preventDefault(); guard(async () => { await post('/enrollments', { ...formData(e.target), group_id: id }); close2(); reopen(); }); };\n      });\n    };\n    $$('[data-s]', el).forEach(x => x.onclick = () => { close(); studentDetail(+x.dataset.s); });\n    $$('[data-rm]', el).forEach(b => b.onclick = () => guard(async () => { if (await confirmBox(\"O'quvchini guruhdan chiqarasizmi?\")) { await del('/enrollments/' + b.dataset.rm); reopen(); } }));\n    $('#gd-del', el).onclick = () => guard(async () => {\n      if (await confirmBox(\"Guruh va unga tegishli davomat yozuvlari o'chiriladi. To'lovlar saqlanib qoladi. Davom etasizmi?\")) { await del('/groups/' + id); close(); invalidate(); render(); }\n    });\n  });\n}\n\n// kurslar / o'qituvchilar / filiallar\nconst SIMPLE = {\n  courses: { title: 'Kurslar', one: 'Kurs', fields: [['name', 'Kurs nomi *', 'text'], ['price', \"Oylik narx (so'm)\", 'number']], sub: c => `${money(c.price)} so'm/oy · ${c.groups} guruh`, active: true },\n  teachers: { title: \"O'qituvchilar\", one: \"O'qituvchi\", fields: [['name', 'F.I.Sh *', 'text'], ['phone', 'Telefon', 'tel']], sub: t => `${esc(t.phone || '')} · ${t.groups} guruh`, active: true },\n  branches: { title: 'Filiallar', one: 'Filial', fields: [['name', 'Filial nomi *', 'text']], sub: b => `${b.groups} guruh` },\n};\nfunction simpleForm(type, item = null) {\n  const c = SIMPLE[type]; const isNew = !item; item = item || { active: 1 };\n  modal(isNew ? `Yangi: ${c.one}` : `${c.one}ni tahrirlash`, `<form id=\"smf\">${c.fields.map(([k, l, t]) => `<label class=\"f\"><span>${l}</span><input class=\"in\" name=\"${k}\" type=\"${t}\" ${t === 'number' ? 'min=\"0\" step=\"1\" inputmode=\"numeric\"' : ''} ${k === 'name' ? 'required' : ''} value=\"${esc(item[k] ?? '')}\"></label>`).join('')}\n    ${c.active && !isNew ? `<label class=\"row small\" style=\"margin-bottom:12px\"><input type=\"checkbox\" name=\"active\" ${item.active ? 'checked' : ''}> Faol</label>` : ''}\n    <button class=\"btn p block\">Saqlash</button>${!isNew ? `<button type=\"button\" class=\"btn d block mt\" id=\"smdel\">${icon('trash')} O'chirish</button>` : ''}</form>`, (el, close) => {\n    $('#smf', el).onsubmit = e => {\n      e.preventDefault(); const d = formData(e.target); if (c.active && !isNew) d.active = !!e.target.active.checked; else if (c.active) d.active = true;\n      guard(async () => { if (isNew) await post('/' + type, d); else await put(`/${type}/${item.id}`, d); toast('Saqlandi'); close(); invalidate(); S.me = null; render(); }, $('button', e.target));\n    };\n    const dl = $('#smdel', el);\n    if (dl) dl.onclick = () => guard(async () => { if (await confirmBox(`${item.name} o'chirilsinmi? Guruhlardan bog'lanish olib tashlanadi.`)) { await del(`/${type}/${item.id}`); close(); invalidate(); S.me = null; render(); } });\n  });\n}\nfor (const type of ['courses', 'teachers']) {\n  PAGES[type] = async main => {\n    const c = SIMPLE[type]; const rows = await api('/' + type);\n    main.innerHTML = `<div class=\"top\"><h1>${c.title}</h1><button class=\"btn p sm\" id=\"add\">${icon('plus')} Qo'shish</button></div>\n      <div class=\"card\"><div class=\"list\">${rows.length ? rows.map(r => `<div class=\"item\" data-id=\"${r.id}\" style=\"cursor:pointer;${r.active === 0 ? 'opacity:.5' : ''}\"><div class=\"av\" style=\"background:linear-gradient(135deg,#06b6d4,#3b82f6)\">${esc(initials(r.name))}</div>\n        <div class=\"grow\"><div class=\"b\">${esc(r.name)}</div><div class=\"small muted\">${c.sub(r)}</div></div>${icon('edit').replace('<svg', '<svg style=\"width:18px;height:18px;color:var(--muted)\"')}</div>`).join('') : `<div class=\"empty\">Hali yo'q</div>`}</div></div>`;\n    $('#add').onclick = () => simpleForm(type);\n    $$('[data-id]', main).forEach(it => it.onclick = () => simpleForm(type, rows.find(r => r.id === +it.dataset.id)));\n  };\n}\n\n// ---------- hisobot ----------\nfunction lineChart(series, keyA, keyB) {\n  const W = 640, H = 240, P = { l: 52, r: 12, t: 14, b: 30 };\n  const max = Math.max(1, ...series.map(s => Math.max(s[keyA], keyB ? s[keyB] : 0))) * 1.1;\n  const x = i => P.l + (series.length === 1 ? 0 : i * (W - P.l - P.r) / (series.length - 1));\n  const y = v => P.t + (H - P.t - P.b) * (1 - v / max);\n  const path = k => series.map((s, i) => `${i ? 'L' : 'M'}${x(i).toFixed(1)},${y(s[k]).toFixed(1)}`).join('');\n  const short = v => v >= 1e6 ? (v / 1e6).toFixed(1).replace('.0', '') + 'M' : v >= 1e3 ? Math.round(v / 1e3) + 'K' : Math.round(v);\n  const ticks = [0, .25, .5, .75, 1].map(f => max / 1.1 * f);\n  const area = `${path(keyA)}L${x(series.length - 1)},${y(0)}L${x(0)},${y(0)}Z`;\n  return `<svg viewBox=\"0 0 ${W} ${H}\" role=\"img\">\n    <defs><linearGradient id=\"ga\" x1=\"0\" y1=\"0\" x2=\"0\" y2=\"1\"><stop offset=\"0\" stop-color=\"#22c55e\" stop-opacity=\".25\"/><stop offset=\"1\" stop-color=\"#22c55e\" stop-opacity=\"0\"/></linearGradient></defs>\n    ${ticks.map(t => `<line x1=\"${P.l}\" x2=\"${W - P.r}\" y1=\"${y(t)}\" y2=\"${y(t)}\" stroke=\"#eef0f5\"/><text x=\"${P.l - 8}\" y=\"${y(t) + 4}\" font-size=\"11\" fill=\"#94a3b8\" text-anchor=\"end\">${short(t)}</text>`).join('')}\n    ${series.map((s, i) => (series.length <= 12 || i % 2 === 0) ? `<text x=\"${x(i)}\" y=\"${H - 8}\" font-size=\"11\" fill=\"#94a3b8\" text-anchor=\"middle\">${MONTHS_S[+s.month.slice(5) - 1]}</text>` : '').join('')}\n    <path d=\"${area}\" fill=\"url(#ga)\"/>\n    ${keyB ? `<path d=\"${path(keyB)}\" fill=\"none\" stroke=\"#94a3b8\" stroke-width=\"2\" stroke-dasharray=\"5 5\"/>` : ''}\n    <path d=\"${path(keyA)}\" fill=\"none\" stroke=\"#22c55e\" stroke-width=\"2.5\" stroke-linejoin=\"round\"/>\n    ${series.map((s, i) => `<circle cx=\"${x(i)}\" cy=\"${y(s[keyA])}\" r=\"3\" fill=\"#22c55e\"><title>${monthName(s.month)}: ${money(s[keyA])} so'm</title></circle>`).join('')}\n  </svg>`;\n}\nfunction barChart(days) {\n  const W = 640, H = 200, P = { l: 44, r: 8, t: 10, b: 26 };\n  const max = Math.max(1, ...days.map(d => d.income)) * 1.1;\n  const bw = (W - P.l - P.r) / days.length;\n  const y = v => P.t + (H - P.t - P.b) * (1 - v / max);\n  const short = v => v >= 1e6 ? (v / 1e6).toFixed(1).replace('.0', '') + 'M' : v >= 1e3 ? Math.round(v / 1e3) + 'K' : Math.round(v);\n  return `<svg viewBox=\"0 0 ${W} ${H}\">\n    ${[0, .5, 1].map(f => `<line x1=\"${P.l}\" x2=\"${W - P.r}\" y1=\"${y(max / 1.1 * f)}\" y2=\"${y(max / 1.1 * f)}\" stroke=\"#eef0f5\"/><text x=\"${P.l - 6}\" y=\"${y(max / 1.1 * f) + 4}\" font-size=\"11\" fill=\"#94a3b8\" text-anchor=\"end\">${short(max / 1.1 * f)}</text>`).join('')}\n    ${days.map((d, i) => `<rect x=\"${P.l + i * bw + 2}\" y=\"${y(d.income)}\" width=\"${Math.max(2, bw - 4)}\" height=\"${H - P.b - y(d.income)}\" rx=\"3\" fill=\"${d.income ? '#6366f1' : '#e5e7ef'}\"><title>${fmtDate(d.date)}: ${money(d.income)} so'm</title></rect>\n      ${i % 5 === 0 || i === days.length - 1 ? `<text x=\"${P.l + i * bw + bw / 2}\" y=\"${H - 8}\" font-size=\"10.5\" fill=\"#94a3b8\" text-anchor=\"middle\">${d.date.slice(8)}.${d.date.slice(5, 7)}</text>` : ''}`).join('')}\n  </svg>`;\n}\nPAGES.reports = async main => {\n  const r = await api('/reports?months=12');\n  const debt = await api('/debtors');\n  const a = r.attendance;\n  main.innerHTML = `<div class=\"top\"><h1>Hisobot</h1><span class=\"small muted\">Oxirgi 12 oy</span></div>\n    <div class=\"grid g3\">\n      <div class=\"card\"><div class=\"small muted\">Jami tushum</div><div class=\"b\" style=\"font-size:18px\">${money(r.total_income)}</div></div>\n      <div class=\"card\"><div class=\"small muted\">O'rtacha yig'im</div><div class=\"b\" style=\"font-size:18px;color:var(--ok)\">${r.avg_rate.toFixed(1)}%</div></div>\n      <div class=\"card\"><div class=\"small muted\">O'rtacha oylik</div><div class=\"b\" style=\"font-size:18px\">${money(r.avg_monthly)}</div></div></div>\n    <div class=\"card mt chart\"><div class=\"row sp wrap\"><div class=\"b\">Oylik tushum</div><div class=\"legend\"><span><i style=\"background:#22c55e\"></i>Tushum</span><span><i style=\"background:#94a3b8\"></i>Kutilgan</span></div></div>\n      <div class=\"mt\">${lineChart(r.series, 'income', 'expected')}</div></div>\n    <div class=\"card mt chart\"><div class=\"b\">Kunlik daromad</div><div class=\"small muted\">Har kungi yig'ilgan to'lovlar · so'nggi 30 kun</div><div class=\"mt\">${barChart(r.days)}</div></div>\n    <div class=\"card mt\"><div class=\"b\">Oylar bo'yicha</div><div style=\"overflow-x:auto\"><table class=\"t mt\"><tr><th>Oy</th><th>Kutilgan</th><th>Yig'ilgan</th><th>%</th></tr>\n      ${r.series.slice().reverse().map(s => `<tr><td>${monthName(s.month)}</td><td>${money(s.expected)}</td><td>${money(s.collected)}</td><td><span class=\"badge ${s.rate >= 90 ? 'b-ok' : s.rate >= 60 ? 'b-warn' : 'b-bad'}\">${s.rate.toFixed(0)}%</span></td></tr>`).join('')}</table></div></div>\n    <div class=\"card mt\"><div class=\"b\">Davomat · so'nggi 30 kun</div>\n      <div class=\"row wrap mt small\"><span class=\"badge b-ok\">Keldi: ${a.keldi || 0}</span><span class=\"badge b-warn\">Kechikdi: ${a.kechikdi || 0}</span><span class=\"badge b-info\">Sababli: ${a.sababli || 0}</span><span class=\"badge b-bad\">Kelmadi: ${a.kelmadi || 0}</span></div>\n      <div class=\"bar mt\"><i style=\"width:${a.rate.toFixed(0)}%\"></i></div><div class=\"small muted\">Qatnashish: ${a.rate.toFixed(1)}%</div></div>\n    <div class=\"card mt\"><div class=\"row sp\"><div class=\"b\">Eng katta qarzdorlar</div><span class=\"b\" style=\"color:var(--bad)\">${money(debt.reduce((s, d) => s + d.debt, 0))} so'm</span></div>\n      <div class=\"list\">${debt.slice(0, 10).map(d => `<div class=\"item\"><div class=\"grow\">${esc(d.student_name)}</div><div class=\"b\">${money(d.debt)}</div></div>`).join('') || '<div class=\"empty small\">Qarzdorlar yo\\'q</div>'}</div></div>`;\n};\n\n// ---------- sozlamalar ----------\nPAGES.settings = async main => {\n  const s = await api('/settings');\n  const branches = await api('/branches');\n  const tg = s.telegram;\n  main.innerHTML = `<div class=\"top\"><h1>Sozlamalar</h1></div>\n    ${!s.storage_persistent ? `<div class=\"warnbox\" style=\"margin-bottom:12px\">⚠️ <b>Ma'lumotlar doimiy saqlanmayapti.</b> Railway'da shu servisga <b>Volume</b> qo'shing (mount path: <code>/data</code>), aks holda har yangi deployda ma'lumotlar o'chib ketadi.</div>` : ''}\n    <form class=\"card\" id=\"s1\"><div class=\"b\" style=\"margin-bottom:12px\">Umumiy</div>\n      <label class=\"f\"><span>Markaz nomi</span><input class=\"in\" name=\"center_name\" value=\"${esc(s.center_name)}\"></label>\n      <label class=\"f\"><span>Oylik to'lov muddati (har oyning nechanchi sanasigacha)</span><input class=\"in\" type=\"number\" min=\"1\" max=\"28\" name=\"due_day\" value=\"${s.due_day}\"></label>\n      <button class=\"btn p\">Saqlash</button></form>\n\n    <form class=\"card mt\" id=\"s2\"><div class=\"b\">Telegram bot (ota-onalarga xabar)</div>\n      <div class=\"small mt\">${tg && tg.username ? `<span class=\"badge b-ok\">Ulangan: @${esc(tg.username)}</span>` : tg && tg.error ? `<span class=\"badge b-bad\">Xato: ${esc(tg.error)}</span>` : '<span class=\"badge b-mute\">Ulanmagan</span>'}</div>\n      <div class=\"infobox small mt\">1) Telegram'da <b>@BotFather</b> ni oching → <b>/newbot</b> → botga nom bering.<br>2) U bergan tokenni (masalan <code>123456:ABC-...</code>) shu yerga qo'ying.<br>3) Har bir o'quvchi sahifasida ota-ona uchun havola paydo bo'ladi — uni ota-onaga yuborasiz.</div>\n      <label class=\"f mt\"><span>Bot token</span><input class=\"in\" name=\"tg_token\" placeholder=\"${s.tg_token_set ? '•••••••• (saqlangan — almashtirish uchun yangisini kiriting)' : '123456789:AA...'}\" autocomplete=\"off\"></label>\n      <div class=\"row\"><button class=\"btn p\">Ulash</button>${s.tg_token_set ? '<button type=\"button\" class=\"btn d\" id=\"tgoff\">Uzish</button>' : ''}</div></form>\n\n    <div class=\"card mt\"><div class=\"row sp\"><div class=\"b\">Filiallar</div><button class=\"btn sm\" id=\"addbr\">${icon('plus')} Qo'shish</button></div>\n      <div class=\"small muted\">Bitta filial bo'lsa, bo'sh qoldiring.</div>\n      <div class=\"list\">${branches.map(b => `<div class=\"item\" data-br=\"${b.id}\" style=\"cursor:pointer\"><div class=\"grow b\">${esc(b.name)}</div><span class=\"small muted\">${b.groups} guruh</span></div>`).join('')}</div></div>\n\n    <form class=\"card mt\" id=\"s3\"><div class=\"b\" style=\"margin-bottom:12px\">Admin login va parol</div>\n      <label class=\"f\"><span>Login</span><input class=\"in\" name=\"username\" value=\"${esc(s.admin_user)}\" autocomplete=\"username\"></label>\n      <label class=\"f\"><span>Joriy parol</span><input class=\"in\" type=\"password\" name=\"current\" required autocomplete=\"current-password\"></label>\n      <label class=\"f\"><span>Yangi parol (kamida 6 belgi)</span><input class=\"in\" type=\"password\" name=\"password\" required minlength=\"6\" autocomplete=\"new-password\"></label>\n      <button class=\"btn p\">Parolni almashtirish</button></form>\n\n    <div class=\"card mt\"><div class=\"b\">Ma'lumotlar</div><div class=\"row wrap mt\"><button class=\"btn\" id=\"imp2\">Excel'dan o'quvchilarni yuklash</button><a class=\"btn\" href=\"/api/backup\">Zaxira nusxa (JSON)</a></div></div>`;\n  $('#s1').onsubmit = e => { e.preventDefault(); guard(async () => { await put('/settings', formData(e.target)); toast('Saqlandi'); S.me = null; $('#app').innerHTML = ''; render(); }, $('button', e.target)); };\n  $('#s2').onsubmit = e => {\n    e.preventDefault(); const t = e.target.tg_token.value.trim(); if (!t) return toast('Token kiriting', true);\n    guard(async () => { const r = await put('/settings', { tg_token: t }); toast(r.telegram && r.telegram.username ? `Bot ulandi: @${r.telegram.username}` : 'Token saqlandi, tekshirilmoqda…', !(r.telegram && r.telegram.username)); S.me = null; render(); }, $('button', e.target));\n  };\n  const off = $('#tgoff'); if (off) off.onclick = () => guard(async () => { if (await confirmBox('Telegram botni uzasizmi?')) { await put('/settings', { tg_token: '' }); S.me = null; render(); } });\n  $('#s3').onsubmit = e => { e.preventDefault(); guard(async () => { await post('/settings/password', formData(e.target)); toast('Parol almashtirildi'); S.me = null; render(); }, $('button', e.target)); };\n  $('#addbr').onclick = () => simpleForm('branches');\n  $$('[data-br]').forEach(it => it.onclick = () => simpleForm('branches', branches.find(b => b.id === +it.dataset.br)));\n  $('#imp2').onclick = importModal;\n};\n\nrender();\n", "style.css": ":root{\n  --bg:#f5f6fb;--card:#fff;--text:#0f172a;--muted:#64748b;--line:#e5e7ef;\n  --pri:#4f46e5;--pri2:#0ea5e9;--pri-soft:#eef2ff;\n  --ok:#16a34a;--ok-soft:#dcfce7;--warn:#d97706;--warn-soft:#fef3c7;--bad:#dc2626;--bad-soft:#fee2e2;--info:#0284c7;--info-soft:#e0f2fe;\n  --r:14px;--shadow:0 1px 2px rgba(15,23,42,.05),0 4px 16px rgba(15,23,42,.05);\n}\n*{box-sizing:border-box;-webkit-tap-highlight-color:transparent}\nhtml,body{margin:0;background:var(--bg);color:var(--text);font:15px/1.45 -apple-system,BlinkMacSystemFont,\"Segoe UI\",Roboto,Inter,Arial,sans-serif}\nbutton,input,select,textarea{font:inherit;color:inherit}\na{color:var(--pri);text-decoration:none}\n.boot{display:grid;place-items:center;height:100vh;color:var(--muted)}\n\n/* layout */\n.shell{display:flex;min-height:100vh}\n.side{width:240px;background:#fff;border-right:1px solid var(--line);padding:18px 12px;position:sticky;top:0;height:100vh;display:flex;flex-direction:column;gap:4px}\n.brand{display:flex;align-items:center;gap:10px;font-weight:700;font-size:17px;padding:4px 10px 18px}\n.brand img{width:32px;height:32px}\n.nav a{display:flex;align-items:center;gap:10px;padding:10px 12px;border-radius:10px;color:#334155;font-weight:500}\n.nav a.on{background:var(--pri-soft);color:var(--pri)}\n.nav a svg{width:20px;height:20px;flex:none}\n.main{flex:1;min-width:0;padding:22px 24px 100px;max-width:1100px}\n.top{display:flex;align-items:center;justify-content:space-between;gap:12px;margin-bottom:16px;flex-wrap:wrap}\n.top h1{font-size:22px;margin:0}\n.bottom{display:none}\n@media (max-width:820px){\n  .side{display:none}\n  .main{padding:16px 14px 96px}\n  .bottom{display:flex;position:fixed;left:0;right:0;bottom:0;background:#fff;border-top:1px solid var(--line);padding:6px 4px calc(6px + env(safe-area-inset-bottom));z-index:20}\n  .bottom a,.bottom button{flex:1;display:flex;flex-direction:column;align-items:center;gap:2px;font-size:11px;color:var(--muted);background:none;border:0;padding:4px 0}\n  .bottom a.on{color:var(--pri)}\n  .bottom svg{width:22px;height:22px}\n  .top h1{font-size:20px}\n}\n\n/* ui */\n.card{background:var(--card);border-radius:var(--r);box-shadow:var(--shadow);padding:16px}\n.grid{display:grid;gap:12px}\n.g2{grid-template-columns:repeat(2,1fr)}.g3{grid-template-columns:repeat(3,1fr)}\n@media (max-width:820px){.g3{grid-template-columns:repeat(2,1fr)}}\n.stat{display:flex;justify-content:space-between;align-items:flex-start;gap:8px}\n.stat .l{font-size:12.5px;color:var(--muted)}\n.stat .v{font-size:22px;font-weight:700;margin-top:2px;white-space:nowrap}\n.ic{width:38px;height:38px;border-radius:11px;display:grid;place-items:center;color:#fff;flex:none}\n.ic svg{width:20px;height:20px}\n.bg1{background:#3b82f6}.bg2{background:#8b5cf6}.bg3{background:#f97316}.bg4{background:#22c55e}.bg5{background:#06b6d4}.bg6{background:#10b981}\n.quick{background:linear-gradient(120deg,var(--pri),var(--pri2));color:#fff;border-radius:var(--r);padding:16px}\n.quick h3{margin:0 0 10px;font-size:15px}\n.quick .row{display:flex;flex-wrap:wrap;gap:8px}\n.quick button{background:rgba(255,255,255,.18);border:1px solid rgba(255,255,255,.25);color:#fff;border-radius:10px;padding:8px 12px;font-weight:500;cursor:pointer}\n.btn{display:inline-flex;align-items:center;justify-content:center;gap:6px;border:1px solid var(--line);background:#fff;border-radius:10px;padding:9px 14px;font-weight:600;cursor:pointer;white-space:nowrap}\n.btn.p{background:var(--pri);border-color:var(--pri);color:#fff}\n.btn.ok{background:var(--ok);border-color:var(--ok);color:#fff}\n.btn.d{color:var(--bad)}\n.btn.sm{padding:6px 10px;font-size:13px;border-radius:8px}\n.btn.block{width:100%}\n.btn:disabled{opacity:.55;cursor:default}\n.iconbtn{border:0;background:none;padding:6px;border-radius:8px;cursor:pointer;color:var(--muted)}\n.iconbtn svg{width:18px;height:18px}\n.row{display:flex;gap:8px;align-items:center}\n.wrap{flex-wrap:wrap}\n.sp{justify-content:space-between}\n.grow{flex:1;min-width:0}\n.muted{color:var(--muted)}\n.small{font-size:13px}\n.b{font-weight:700}\n.mt{margin-top:12px}.mt2{margin-top:20px}\ninput.in,select.in,textarea.in{width:100%;border:1px solid var(--line);background:#fff;border-radius:10px;padding:10px 12px;outline:none}\ninput.in:focus,select.in:focus,textarea.in:focus{border-color:var(--pri);box-shadow:0 0 0 3px var(--pri-soft)}\nlabel.f{display:block;margin-bottom:12px}\nlabel.f>span{display:block;font-size:13px;color:var(--muted);margin-bottom:4px;font-weight:500}\n.badge{display:inline-block;font-size:11.5px;font-weight:600;padding:2px 8px;border-radius:999px}\n.b-ok{background:var(--ok-soft);color:var(--ok)}.b-warn{background:var(--warn-soft);color:var(--warn)}.b-bad{background:var(--bad-soft);color:var(--bad)}.b-info{background:var(--info-soft);color:var(--info)}.b-mute{background:#f1f5f9;color:var(--muted)}\n.tabs{display:flex;gap:6px;overflow-x:auto;padding-bottom:2px}\n.tabs button{border:1px solid var(--line);background:#fff;border-radius:999px;padding:6px 12px;font-size:13px;font-weight:600;white-space:nowrap;cursor:pointer;color:#334155}\n.tabs button.on{background:var(--text);border-color:var(--text);color:#fff}\n.list .item{display:flex;align-items:center;gap:12px;padding:12px 0;border-bottom:1px solid var(--line)}\n.list .item:last-child{border-bottom:0}\n.av{width:40px;height:40px;border-radius:12px;display:grid;place-items:center;color:#fff;font-weight:700;font-size:14px;flex:none;background:linear-gradient(135deg,#8b5cf6,#6366f1)}\n.empty{text-align:center;color:var(--muted);padding:30px 10px}\n.warnbox{background:var(--warn-soft);color:#92400e;border-radius:12px;padding:12px 14px;font-size:14px}\n.infobox{background:var(--info-soft);color:#075985;border-radius:12px;padding:12px 14px;font-size:14px}\n\n/* attendance */\n.att-item{padding:12px 0;border-bottom:1px solid var(--line)}\n.att-item:last-child{border-bottom:0}\n.st-btns{display:flex;gap:6px;margin-top:8px;flex-wrap:wrap}\n.st-btns button{border:1px solid var(--line);background:#fff;border-radius:8px;padding:6px 10px;font-size:13px;font-weight:600;cursor:pointer;color:#475569}\n.st-btns button.on.keldi{background:var(--ok);border-color:var(--ok);color:#fff}\n.st-btns button.on.kechikdi{background:var(--warn);border-color:var(--warn);color:#fff}\n.st-btns button.on.sababli{background:var(--info);border-color:var(--info);color:#fff}\n.st-btns button.on.kelmadi{background:var(--bad);border-color:var(--bad);color:#fff}\n.sticky-save{position:sticky;bottom:76px;z-index:5;margin-top:12px}\n@media (min-width:821px){.sticky-save{bottom:12px}}\n\n/* payments */\n.pay{border-top:3px solid var(--line)}\n.pay.overdue{border-top-color:var(--bad)}.pay.pending{border-top-color:#f59e0b}.pay.paid{border-top-color:var(--ok)}\n.pay .meta{display:flex;flex-wrap:wrap;gap:6px 12px;font-size:13px;color:var(--muted);margin-top:2px}\n.bar{height:6px;background:#eef0f5;border-radius:6px;overflow:hidden;margin:10px 0 6px}\n.bar>i{display:block;height:100%;background:var(--ok);border-radius:6px}\n.strike{text-decoration:line-through;color:var(--muted);font-weight:400}\n.monthnav{display:flex;align-items:center;gap:6px}\n.monthnav .m{font-weight:700;min-width:120px;text-align:center}\n\n/* charts */\n.chart svg{width:100%;height:auto;display:block}\n.legend{display:flex;gap:14px;font-size:12.5px;color:var(--muted);flex-wrap:wrap}\n.legend i{display:inline-block;width:10px;height:10px;border-radius:3px;margin-right:5px;vertical-align:-1px}\n\n/* modal & toast */\n.mback{position:fixed;inset:0;background:rgba(15,23,42,.45);display:flex;align-items:flex-end;justify-content:center;z-index:50;animation:fade .15s}\n.modal{background:#fff;width:100%;max-width:520px;max-height:92vh;overflow:auto;border-radius:18px 18px 0 0;padding:18px 18px calc(18px + env(safe-area-inset-bottom));animation:up .2s}\n@media (min-width:821px){.mback{align-items:center}.modal{border-radius:18px}}\n.modal h2{margin:0 0 14px;font-size:18px;display:flex;justify-content:space-between;align-items:center}\n@keyframes fade{from{opacity:0}}@keyframes up{from{transform:translateY(30px);opacity:.6}}\n#toast{position:fixed;left:50%;bottom:90px;transform:translateX(-50%);z-index:60;display:flex;flex-direction:column;gap:6px;align-items:center;pointer-events:none}\n#toast div{background:#0f172a;color:#fff;padding:10px 16px;border-radius:10px;font-size:14px;box-shadow:var(--shadow);max-width:90vw}\n#toast div.err{background:var(--bad)}\n\n/* login */\n.login{min-height:100vh;display:grid;place-items:center;padding:20px;background:linear-gradient(160deg,#eef2ff,#f0f9ff)}\n.login .card{width:100%;max-width:380px;padding:26px}\n.login .brand{justify-content:center;padding:0 0 18px;font-size:20px}\n.days{display:flex;gap:6px;flex-wrap:wrap}\n.days label{display:flex;align-items:center;justify-content:center;width:42px;height:36px;border:1px solid var(--line);border-radius:9px;cursor:pointer;font-size:13px;font-weight:600}\n.days input{display:none}\n.days input:checked+span{color:#fff}\n.days label:has(input:checked){background:var(--pri);border-color:var(--pri);color:#fff}\ntable.t{width:100%;border-collapse:collapse;font-size:14px}\ntable.t td,table.t th{padding:8px 6px;border-bottom:1px solid var(--line);text-align:left}\ntable.t th{font-size:12px;color:var(--muted);font-weight:600}\n.btn svg{width:16px;height:16px;flex:none}\n", "icon.svg": "<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 64 64\"><defs><linearGradient id=\"g\" x1=\"0\" y1=\"0\" x2=\"1\" y2=\"1\"><stop offset=\"0\" stop-color=\"#6366f1\"/><stop offset=\"1\" stop-color=\"#0ea5e9\"/></linearGradient></defs><rect width=\"64\" height=\"64\" rx=\"16\" fill=\"url(#g)\"/><path d=\"M22 46V18h12a9 9 0 0 1 0 18h-6v10z M28 30h6a3 3 0 0 0 0-6h-6z\" fill=\"#fff\" fill-rule=\"evenodd\"/></svg>\n", "manifest.webmanifest": "{\n  \"name\": \"PrimeAcademy CRM\",\n  \"short_name\": \"PrimeAcademy\",\n  \"start_url\": \"/\",\n  \"display\": \"standalone\",\n  \"background_color\": \"#f5f6fb\",\n  \"theme_color\": \"#4f46e5\",\n  \"icons\": [{ \"src\": \"/icon.svg\", \"sizes\": \"any\", \"type\": \"image/svg+xml\" }]\n}\n"};

// Visual refresh only: keeps the existing CRM frontend and API behaviour intact.
ASSETS['style.css'] += String.raw`
/* PrimeAcademy Pro Design System — visual layer only; CRM logic is unchanged. */
:root{
  --bg:#f3f6fb;
  --card:#ffffff;
  --text:#17243a;
  --muted:#718096;
  --line:#e3e9f2;
  --pri:#4c5de6;
  --pri2:#2685df;
  --pri-soft:#edf1ff;
  --ok:#159b67;
  --ok-soft:#e5f7ef;
  --warn:#bf7b12;
  --warn-soft:#fff5dc;
  --bad:#cf4354;
  --bad-soft:#fff0f1;
  --info:#1685b9;
  --info-soft:#e8f6fc;
  --r:17px;
  --shadow:0 2px 7px rgba(25,42,70,.035),0 12px 30px rgba(25,42,70,.055);
}
*{box-sizing:border-box}
html,body{background:var(--bg);color:var(--text);font-family:Inter,"Segoe UI",Roboto,Arial,sans-serif;font-size:14px;letter-spacing:.005em}
button,input,select,textarea{font-family:inherit}
button{transition:background .16s ease,border-color .16s ease,box-shadow .16s ease,transform .16s ease}

/* Main application frame */
.shell{background:var(--bg);min-height:100vh}
.side{
  width:258px;min-width:258px;height:100vh;overflow-y:auto;
  background:linear-gradient(180deg,#111d33 0%,#172640 100%);
  border-right:1px solid #263652;padding:23px 14px 20px;gap:10px;
  box-shadow:5px 0 24px rgba(20,35,60,.045);z-index:10
}
.side .brand{color:#f6f8fc;font-size:19px;font-weight:800;letter-spacing:-.35px;padding:5px 10px 23px;margin:0 0 8px;border-bottom:1px solid rgba(226,235,248,.12)}
.side .brand img{width:38px;height:38px;border-radius:12px;box-shadow:0 5px 14px rgba(73,91,225,.28)}
.nav{display:flex;flex-direction:column;gap:5px}
.nav a{position:relative;min-height:44px;padding:11px 13px;border-radius:11px;color:#b9c6da;font-size:13.5px;font-weight:600;transition:all .16s ease}
.nav a:hover{background:rgba(255,255,255,.075);color:#fff;transform:translateX(2px)}
.nav a.on{background:linear-gradient(105deg,#4e5fe7,#387fe0);color:#fff;box-shadow:0 8px 18px rgba(51,84,206,.25)}
.nav a.on:before{content:"";position:absolute;left:-14px;top:9px;bottom:9px;width:3px;border-radius:0 4px 4px 0;background:#92baff}
.nav a svg{width:19px;height:19px;opacity:.96}
#logout1{margin-top:12px;padding-top:16px;border-top:1px solid rgba(226,235,248,.12);border-radius:0 0 10px 10px}
.main{flex:1;min-width:0;width:100%;max-width:1500px;padding:32px 38px 64px;margin:0 auto}
.top{align-items:center;margin-bottom:22px;gap:14px}
.top h1{font-size:27px;font-weight:800;letter-spacing:-.8px;color:#17243a}

/* Content surfaces and dashboard */
.card{background:#fff;border:1px solid rgba(221,229,240,.9);border-radius:17px;padding:19px;box-shadow:var(--shadow)}
.grid{gap:15px}
.grid.g2{grid-template-columns:repeat(2,minmax(0,1fr))}
.grid.g3{grid-template-columns:repeat(3,minmax(0,1fr))}
.stat{min-height:110px;align-items:center;padding:21px 22px;border-radius:17px;position:relative;overflow:hidden}
.stat:after{content:"";position:absolute;right:-28px;bottom:-42px;width:105px;height:105px;border-radius:50%;background:rgba(76,93,230,.035);pointer-events:none}
.stat .l{font-size:12.5px;color:#718096;font-weight:600;letter-spacing:.01em}
.stat .v{font-size:27px;line-height:1.2;font-weight:800;letter-spacing:-.6px;color:#17243a;margin-top:8px}
.ic{width:43px;height:43px;border-radius:14px;box-shadow:0 5px 13px rgba(26,43,75,.11)}
.ic svg{width:20px;height:20px}
.bg1{background:#3979e8}.bg2{background:#7861df}.bg3{background:#e88a38}.bg4{background:#1eaa78}.bg5{background:#1498b9}.bg6{background:#15a982}
.quick{border-radius:17px;padding:20px 21px;background:linear-gradient(115deg,#273d70 0%,#4057ce 58%,#2686d9 100%);box-shadow:0 12px 24px rgba(49,77,170,.17)}
.quick h3{font-size:14px;font-weight:800;margin:0 0 13px;letter-spacing:.01em}
.quick .row{gap:9px}
.quick button{border-radius:10px;padding:9px 13px;font-size:12.5px;font-weight:700;background:rgba(255,255,255,.13);border-color:rgba(255,255,255,.24)}
.quick button:hover{background:rgba(255,255,255,.24);transform:translateY(-1px)}
.main>.card,.main>a.card{margin-top:15px}
.main .b{color:inherit}

/* Buttons and form controls */
.btn{min-height:38px;border-radius:10px;padding:9px 14px;border-color:#dce4ef;color:#35445c;background:#fff;font-size:13px;font-weight:700;box-shadow:0 1px 2px rgba(15,23,42,.025)}
.btn:hover{border-color:#b9c7dc;background:#f8faff;box-shadow:0 4px 12px rgba(30,50,85,.07);transform:translateY(-1px)}
.btn.p{background:linear-gradient(110deg,#4d5de4,#367fe0);border-color:#4d5de4;color:#fff;box-shadow:0 6px 14px rgba(71,91,219,.18)}
.btn.p:hover{background:linear-gradient(110deg,#3e50d5,#2871d2);box-shadow:0 8px 18px rgba(71,91,219,.24)}
.btn.ok{background:linear-gradient(110deg,#149965,#18ad78);border-color:#159b67;color:#fff}
.btn.d{color:var(--bad);background:#fff8f8;border-color:#f1d8dc}
.btn.sm{min-height:32px;padding:6px 10px;font-size:12px}
.iconbtn{border-radius:9px}
.iconbtn:hover{background:#f0f3fa;color:var(--pri)}
input.in,select.in,textarea.in{min-height:41px;border:1px solid #dce4ef;border-radius:10px;background:#fff;color:#26364d;padding:10px 12px;font-size:13.5px;transition:border-color .15s,box-shadow .15s}
input.in:hover,select.in:hover,textarea.in:hover{border-color:#c5d1e2}
input.in:focus,select.in:focus,textarea.in:focus{border-color:#7587ed;box-shadow:0 0 0 3px rgba(84,103,226,.12)}
label.f>span{font-size:12px;font-weight:700;color:#677891;margin-bottom:6px}
.badge{padding:4px 9px;font-size:11px;font-weight:750;letter-spacing:.01em}
.b-ok{background:#e6f7ef;color:#128453}.b-warn{background:#fff5df;color:#a66b0e}.b-bad{background:#fff0f1;color:#bd3648}.b-info{background:#eaf6fc;color:#087ba9}.b-mute{background:#f0f3f8;color:#66758b}
.tabs{gap:7px}
.tabs button{border-color:#e0e6ef;border-radius:9px;padding:8px 13px;background:#fff;color:#52627a;font-weight:700}
.tabs button:hover{background:#f5f7fc;border-color:#cbd6e6}
.tabs button.on{background:#26375a;border-color:#26375a;color:#fff;box-shadow:0 4px 10px rgba(28,45,77,.14)}
.list .item{padding:13px 2px;border-color:#edf0f5}
.av{background:linear-gradient(140deg,#5d6be6,#2686d9);border-radius:13px;box-shadow:0 4px 12px rgba(63,93,204,.15)}
.empty{color:#7a879b;padding:36px 12px}
.warnbox{border:1px solid #f2dfab;border-radius:12px;background:#fff8e6;color:#8b5d12;padding:13px 15px}
.infobox{border:1px solid #cce8f6;border-radius:12px;background:#eff9fe;color:#116b91;padding:13px 15px}

/* Attendance and payment detail */
.att-item{padding:15px 2px;border-color:#edf0f5}
.st-btns{gap:7px}
.st-btns button{border-radius:9px;padding:7px 11px;font-size:12.5px;font-weight:700;background:#fff}
.st-btns button:not(.on):hover{background:#f5f7fb;border-color:#cbd6e6}
.sticky-save{border:1px solid #dbe4ef;box-shadow:0 8px 22px rgba(24,42,70,.09)}
.pay{border-top:0;border-left:4px solid var(--line);padding-left:17px}
.pay.overdue{border-left-color:var(--bad)}.pay.pending{border-left-color:#e1a12b}.pay.paid{border-left-color:var(--ok)}
.pay .meta{font-size:12px;color:#75839a}
.bar{height:8px;background:#edf1f6;border-radius:20px}
.bar>i{border-radius:20px;background:linear-gradient(90deg,#1ca879,#4bc69a)}
.monthnav .m{font-size:14px;color:#253752}
.chart{border-radius:14px}
.legend{font-size:12px}
table.t{font-size:13px}
table.t td,table.t th{padding:11px 10px;border-bottom:1px solid #edf0f5}
table.t th{background:#f7f9fc;color:#6f7f96;font-size:11px;text-transform:uppercase;letter-spacing:.055em;font-weight:800}
table.t tr:hover td{background:#fafbfe}

/* Dialogs and login */
.mback{background:rgba(13,25,44,.52);backdrop-filter:blur(3px)}
.modal{border:1px solid #e4eaf2;border-radius:18px;padding:22px;box-shadow:0 24px 70px rgba(11,23,43,.22)}
.modal h2{font-size:19px;font-weight:800;letter-spacing:-.3px;color:#1b2b45}
.login{background:radial-gradient(circle at 12% 10%,#e8edff 0,transparent 35%),radial-gradient(circle at 90% 85%,#e2f4ff 0,transparent 34%),#f4f7fc;padding:24px}
.login .card{border:1px solid #e2e9f2;border-radius:22px;box-shadow:0 18px 50px rgba(34,56,90,.12);padding:30px}
.login .brand{font-size:21px;color:#1b2b45}
#toast div{border-radius:12px;padding:11px 16px;box-shadow:0 12px 28px rgba(14,27,48,.18);font-weight:650}

/* Mobile navigation and compact layouts */
@media (max-width:1100px){
  .side{width:238px;min-width:238px}
  .main{padding:27px 25px 58px}
}
@media (max-width:820px){
  .side{display:none}
  .main{padding:18px 15px 102px;max-width:none}
  .top{margin-bottom:17px}
  .top h1{font-size:22px}
  .bottom{display:flex;position:fixed;left:0;right:0;bottom:0;background:rgba(255,255,255,.96);border-top:1px solid #e2e8f1;box-shadow:0 -7px 24px rgba(26,43,70,.08);backdrop-filter:blur(12px);padding:7px 5px calc(7px + env(safe-area-inset-bottom));z-index:30}
  .bottom a,.bottom button{min-width:0;gap:3px;padding:5px 2px;color:#738198;font-size:10.5px;font-weight:650}
  .bottom a.on{color:#4658dc}
  .bottom svg{width:21px;height:21px}
  .card{padding:15px;border-radius:15px}
  .stat{min-height:94px;padding:15px;border-radius:15px}
  .stat .v{font-size:21px}
  .ic{width:36px;height:36px;border-radius:11px}
  .quick{padding:16px;border-radius:15px}
  .quick button{font-size:11.5px;padding:8px 10px}
  .sticky-save{bottom:78px}
  #toast{bottom:96px}
}
@media (max-width:520px){
  html,body{font-size:13.5px}
  .main{padding-left:12px;padding-right:12px}
  .grid.g2{grid-template-columns:repeat(2,minmax(0,1fr));gap:9px}
  .grid.g3{grid-template-columns:1fr;gap:9px}
  .stat{padding:13px;min-height:90px}
  .stat .l{font-size:11px;line-height:1.35}
  .stat .v{font-size:19px}
  .ic{width:32px;height:32px;border-radius:10px}
  .ic svg{width:17px;height:17px}
  .top h1{font-size:20px}
  .quick .row{display:grid;grid-template-columns:repeat(2,minmax(0,1fr))}
  .quick button{justify-content:center;white-space:normal;min-height:38px}
  .row.wrap>.in{max-width:100%}
  .modal{padding:17px 15px calc(17px + env(safe-area-inset-bottom))}
  table.t{font-size:12px}
  table.t td,table.t th{padding:9px 7px}
}
@media (prefers-reduced-motion:reduce){*,*::before,*::after{transition:none!important;animation:none!important;scroll-behavior:auto!important}}
`;

// PrimeAcademy Bright Navigation — visual-only sidebar refresh.
ASSETS['style.css'] += String.raw`
:root{--bg:#f5f9ff}
.side{
  background:linear-gradient(155deg,#ffffff 0%,#f4f8ff 48%,#eaf3ff 100%);
  border-right:1px solid #dce8f7;
  box-shadow:4px 0 22px rgba(48,91,145,.055);
}
.side .brand{
  color:#17385f;
  border-bottom:1px solid #dce8f7;
}
.side .brand img{
  box-shadow:0 6px 16px rgba(45,117,235,.24);
}
.side .nav a{
  color:#49617e;
  border:1px solid transparent;
  font-weight:650;
}
.side .nav a svg{color:#6a86a7;opacity:1}
.side .nav a:hover{
  background:#e7f1ff;
  border-color:#d7e8ff;
  color:#174f91;
  transform:translateX(2px);
}
.side .nav a:hover svg{color:#2674dc}
.side .nav a.on{
  background:linear-gradient(105deg,#3478f6 0%,#168fe8 55%,#11add6 100%);
  border-color:rgba(255,255,255,.55);
  color:#fff;
  box-shadow:0 7px 18px rgba(36,119,226,.23);
}
.side .nav a.on svg{color:#fff}
.side .nav a.on:before{background:#ffd36b}
.side #logout1{
  border-top:1px solid #d8e5f4;
}
@media (max-width:820px){
  .bottom a.on{color:#2674e8}
}
`;

// ---------- yordamchilar ----------
const q = (sql, ...a) => db.prepare(sql).all(...a);
const q1 = (sql, ...a) => db.prepare(sql).get(...a);
const run = (sql, ...a) => db.prepare(sql).run(...a);

function localNow() { return new Date(Date.now() + TZ_OFFSET_H * 3600e3); }
function nowStr() { return localNow().toISOString().slice(0, 19).replace('T', ' '); }
function today() { return localNow().toISOString().slice(0, 10); }
function thisMonth() { return today().slice(0, 7); }
function addMonths(m, k) {
  let [y, mo] = m.split('-').map(Number); mo += k;
  while (mo > 12) { mo -= 12; y++; } while (mo < 1) { mo += 12; y--; }
  return `${y}-${String(mo).padStart(2, '0')}`;
}
function monthsBetween(a, b) { const out = []; for (let m = a; m <= b; m = addMonths(m, 1)) out.push(m); return out; }
const isMonth = s => typeof s === 'string' && /^\d{4}-\d{2}$/.test(s);
const isDate = s => typeof s === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(s);
const int = (v, d = 0) => { const n = parseInt(v, 10); return Number.isFinite(n) ? n : d; };
const str = (v, max = 300) => (v == null ? '' : String(v)).trim().slice(0, max);
const money = n => String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, ' ');

function getSetting(k, d = null) { const r = q1('SELECT value FROM settings WHERE key=?', k); return r ? r.value : d; }
function setSetting(k, v) { run('INSERT INTO settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value', k, String(v)); }

function hashPass(p, salt = crypto.randomBytes(16).toString('hex')) {
  return salt + ':' + crypto.scryptSync(String(p), salt, 32).toString('hex');
}
function checkPass(p, stored) {
  const [salt, h] = String(stored || '').split(':'); if (!salt || !h) return false;
  const a = Buffer.from(h, 'hex'), b = crypto.scryptSync(String(p), salt, 32);
  return a.length === b.length && crypto.timingSafeEqual(a, b);
}

// birinchi ishga tushirish
if (!getSetting('secret')) setSetting('secret', crypto.randomBytes(32).toString('hex'));
if (!getSetting('admin_user')) {
  setSetting('admin_user', process.env.ADMIN_USER || 'admin');
  setSetting('admin_pass', hashPass(process.env.ADMIN_PASSWORD || 'admin123'));
  setSetting('default_pass', process.env.ADMIN_PASSWORD ? '0' : '1');
}
if (!getSetting('center_name')) setSetting('center_name', 'PrimeAcademy');
if (!getSetting('due_day')) setSetting('due_day', '20');
if (process.env.TELEGRAM_BOT_TOKEN && !getSetting('tg_token')) setSetting('tg_token', process.env.TELEGRAM_BOT_TOKEN);

function newTgCode() { return crypto.randomBytes(5).toString('hex'); }
for (const s of q("SELECT id FROM students WHERE tg_code IS NULL OR tg_code=''")) run('UPDATE students SET tg_code=? WHERE id=?', newTgCode(), s.id);

// ---------- sessiya ----------
const SECRET = getSetting('secret');
function sign(data) { return crypto.createHmac('sha256', SECRET).update(data).digest('hex'); }
function makeToken(user) { const exp = Date.now() + 30 * 864e5; const d = `${Buffer.from(user).toString('base64url')}.${exp}`; return `${d}.${sign(d)}`; }
function readToken(t) {
  if (!t) return null; const p = t.split('.'); if (p.length !== 3) return null;
  const d = `${p[0]}.${p[1]}`; const s = sign(d);
  if (s.length !== p[2].length || !crypto.timingSafeEqual(Buffer.from(s), Buffer.from(p[2]))) return null;
  if (Number(p[1]) < Date.now()) return null;
  const user = Buffer.from(p[0], 'base64url').toString();
  return user === getSetting('admin_user') ? user : null;
}
function cookies(req) {
  const o = {}; (req.headers.cookie || '').split(';').forEach(c => { const i = c.indexOf('='); if (i > 0) o[c.slice(0, i).trim()] = decodeURIComponent(c.slice(i + 1).trim()); });
  return o;
}
const loginTries = new Map();

// ---------- hisob-kitob: to'lovlar ----------
function enrollmentRows(where = '', ...args) {
  return q(`SELECT e.id eid, e.group_id, e.student_id, e.discount, e.start_month, e.active,
      s.name student_name, s.phone, s.parent_phone, s.tg_chat_id,
      g.name group_name, g.branch_id, COALESCE(c.price,0) price, c.name course_name
    FROM enrollments e JOIN students s ON s.id=e.student_id JOIN groups g ON g.id=e.group_id
    LEFT JOIN courses c ON c.id=g.course_id
    WHERE e.active=1 AND s.active=1 AND g.active=1 ${where}`, ...args);
}
function paidMap(months) {
  const m = new Map();
  if (!months.length) return m;
  const rows = q(`SELECT student_id, group_id, month, SUM(amount) s FROM payments WHERE month IN (${months.map(() => '?').join(',')}) GROUP BY student_id, group_id, month`, ...months);
  for (const r of rows) m.set(`${r.student_id}|${r.group_id}|${r.month}`, r.s);
  return m;
}
const dueOf = e => Math.max(0, e.price - e.discount);

function paymentBoard(month) {
  const dueDay = int(getSetting('due_day'), 20);
  const rows = enrollmentRows('AND e.start_month <= ?', month);
  const paid = paidMap([month]);
  const t = today();
  const deadline = `${month}-${String(Math.min(dueDay, 28)).padStart(2, '0')}`;
  return rows.map(e => {
    const due = dueOf(e), p = paid.get(`${e.student_id}|${e.group_id}|${month}`) || 0;
    const remaining = Math.max(0, due - p);
    let status = remaining === 0 ? 'paid' : (t > deadline ? 'overdue' : 'pending');
    return { eid: e.eid, student_id: e.student_id, student_name: e.student_name, phone: e.phone, parent_phone: e.parent_phone,
      group_id: e.group_id, group_name: e.group_name, course_name: e.course_name, branch_id: e.branch_id,
      price: e.price, discount: e.discount, due, paid: p, remaining, status, month, due_day: dueDay, has_tg: !!e.tg_chat_id };
  });
}

function debtors() {
  const cur = thisMonth(), dueDay = int(getSetting('due_day'), 20);
  // joriy oy muddati hali kelmagan bo'lsa, faqat oldingi oylar qarz hisoblanadi
  const last = int(today().slice(8, 10)) > dueDay ? cur : addMonths(cur, -1);
  const rows = enrollmentRows('AND e.start_month <= ?', last);
  if (!rows.length) return [];
  const minM = rows.reduce((a, e) => (e.start_month < a ? e.start_month : a), last);
  const months = monthsBetween(minM, last);
  const paid = paidMap(months);
  const by = new Map();
  for (const e of rows) {
    let debt = 0; const ms = [];
    for (const m of monthsBetween(e.start_month, last)) {
      const r = dueOf(e) - (paid.get(`${e.student_id}|${e.group_id}|${m}`) || 0);
      if (r > 0) { debt += r; ms.push(m); }
    }
    if (debt <= 0) continue;
    const k = e.student_id;
    if (!by.has(k)) by.set(k, { student_id: k, student_name: e.student_name, phone: e.phone, parent_phone: e.parent_phone, has_tg: !!e.tg_chat_id, tg_chat_id: e.tg_chat_id, debt: 0, items: [] });
    const d = by.get(k); d.debt += debt; d.items.push({ group_name: e.group_name, group_id: e.group_id, debt, months: ms });
  }
  return [...by.values()].sort((a, b) => b.debt - a.debt);
}

function reports(nMonths = 12) {
  const cur = thisMonth();
  const months = monthsBetween(addMonths(cur, -(nMonths - 1)), cur);
  const income = new Map(q(`SELECT substr(paid_at,1,7) m, SUM(amount) s FROM payments WHERE substr(paid_at,1,7) >= ? GROUP BY m`, months[0]).map(r => [r.m, r.s]));
  const collectedFor = new Map(q(`SELECT month m, SUM(amount) s FROM payments WHERE month >= ? GROUP BY month`, months[0]).map(r => [r.m, r.s]));
  const ens = enrollmentRows();
  const series = months.map(m => {
    const expected = ens.filter(e => e.start_month <= m).reduce((a, e) => a + dueOf(e), 0);
    const col = collectedFor.get(m) || 0;
    return { month: m, income: income.get(m) || 0, expected, collected: col, rate: expected ? Math.min(100, col / expected * 100) : 0 };
  });
  const withExp = series.filter(s => s.expected > 0);
  const daily = q(`SELECT substr(paid_at,1,10) d, SUM(amount) s FROM payments WHERE substr(paid_at,1,10) >= date(?, '-29 day') GROUP BY d`, today());
  const dm = new Map(daily.map(r => [r.d, r.s]));
  const days = [];
  const base = new Date(today() + 'T00:00:00Z');
  for (let i = 29; i >= 0; i--) { const d = new Date(base - i * 864e5).toISOString().slice(0, 10); days.push({ date: d, income: dm.get(d) || 0 }); }
  const attRows = q(`SELECT status, COUNT(*) c FROM attendance WHERE date >= date(?, '-29 day') GROUP BY status`, today());
  const att = Object.fromEntries(attRows.map(r => [r.status, r.c]));
  const attTotal = attRows.reduce((a, r) => a + r.c, 0);
  return {
    series, days,
    total_income: series.reduce((a, s) => a + s.income, 0),
    avg_rate: withExp.length ? withExp.reduce((a, s) => a + s.rate, 0) / withExp.length : 0,
    avg_monthly: series.reduce((a, s) => a + s.income, 0) / series.length,
    attendance: { ...att, total: attTotal, rate: attTotal ? ((att.keldi || 0) + (att.kechikdi || 0)) / attTotal * 100 : 0 },
  };
}

function dashboard(branch) {
  const bw = branch ? ' AND g.branch_id = ' + int(branch) : '';
  const m = thisMonth();
  const students = q1(`SELECT COUNT(DISTINCT s.id) c FROM students s ${branch ? `JOIN enrollments e ON e.student_id=s.id AND e.active=1 JOIN groups g ON g.id=e.group_id WHERE s.active=1 ${bw}` : 'WHERE s.active=1'}`).c;
  const groups = q1(`SELECT COUNT(*) c FROM groups g WHERE g.active=1 ${bw}`).c;
  const teachers = q1(`SELECT COUNT(*) c FROM teachers WHERE active=1`).c;
  const courses = q1(`SELECT COUNT(*) c FROM courses WHERE active=1`).c;
  const newStudents = q1(`SELECT COUNT(DISTINCT s.id) c FROM students s ${branch ? `JOIN enrollments e ON e.student_id=s.id JOIN groups g ON g.id=e.group_id` : ''} WHERE s.active=1 AND substr(s.created_at,1,7)=? ${bw}`, m).c;
  const income = q1(`SELECT COALESCE(SUM(p.amount),0) s FROM payments p LEFT JOIN groups g ON g.id=p.group_id WHERE substr(p.paid_at,1,7)=? ${bw}`, m).s;
  const wd = ((localNow().getUTCDay() + 6) % 7) + 1; // 1=Du ... 7=Ya
  const todayGroups = q(`SELECT g.id, g.name, g.time, t.name teacher, (SELECT COUNT(*) FROM enrollments e WHERE e.group_id=g.id AND e.active=1) n,
      (SELECT COUNT(*) FROM attendance a WHERE a.group_id=g.id AND a.date=?) marked
    FROM groups g LEFT JOIN teachers t ON t.id=g.teacher_id WHERE g.active=1 AND (','||g.days||',') LIKE ? ${bw} ORDER BY g.time`, today(), `%,${wd},%`);
  const d = debtors();
  return { students, groups, teachers, courses, new_students: newStudents, income, today_groups: todayGroups,
    debtors_count: d.length, debt_total: d.reduce((a, x) => a + x.debt, 0), month: m };
}

// ---------- Telegram ----------
let tgBot = null; // { username }
let tgLoopId = 0;
async function tg(method, body) {
  const token = getSetting('tg_token'); if (!token) throw new Error('Bot token kiritilmagan');
  const r = await fetch(`https://api.telegram.org/bot${token}/${method}`, {
    method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(body || {}),
    signal: AbortSignal.timeout(40000),
  });
  const j = await r.json(); if (!j.ok) throw new Error(j.description || 'Telegram xatosi'); return j.result;
}
async function tgSend(chatId, text) {
  if (!chatId || !getSetting('tg_token')) return false;
  try { await tg('sendMessage', { chat_id: chatId, text, parse_mode: 'HTML' }); return true; }
  catch (e) { console.error('tg send:', e.message); return false; }
}
const escHtml = s => String(s).replace(/[&<>]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]));
async function startTelegram() {
  const my = ++tgLoopId; tgBot = null;
  if (!getSetting('tg_token')) return;
  try { const me = await tg('getMe'); tgBot = { username: me.username, name: me.first_name }; await tg('deleteWebhook', {}); }
  catch (e) { console.error('Telegram:', e.message); tgBot = { error: e.message }; return; }
  let offset = int(getSetting('tg_offset'), 0);
  while (my === tgLoopId) {
    try {
      const ups = await tg('getUpdates', { offset, timeout: 25, allowed_updates: ['message'] });
      for (const u of ups) {
        offset = u.update_id + 1; setSetting('tg_offset', offset);
        const msg = u.message; if (!msg || !msg.text) continue;
        const m = msg.text.match(/^\/start(?:\s+(\w+))?/);
        if (!m) { await tgSend(msg.chat.id, `Bu ${escHtml(getSetting('center_name'))} o'quv markazining rasmiy boti. Bu yerga farzandingiz davomati va to'lovlari haqida xabarlar keladi.`); continue; }
        const st = m[1] ? q1('SELECT id, name FROM students WHERE tg_code=?', m[1]) : null;
        if (st) {
          run('UPDATE students SET tg_chat_id=? WHERE id=?', String(msg.chat.id), st.id);
          await tgSend(msg.chat.id, `✅ Ulandi! Endi <b>${escHtml(st.name)}</b> davomati va to'lovlari haqidagi xabarlar shu yerga keladi.\n\n${escHtml(getSetting('center_name'))}`);
        } else {
          await tgSend(msg.chat.id, `Assalomu alaykum! Ulanish uchun o'quv markazidan olingan maxsus havolani bosing.`);
        }
      }
    } catch (e) {
      if (my !== tgLoopId) break;
      console.error('tg poll:', e.message); await new Promise(r => setTimeout(r, 5000));
    }
  }
}
const STATUS_MSG = {
  keldi: (n, g, d) => `✅ Farzandingiz <b>${n}</b> bugun (${d}) <b>${g}</b> darsiga keldi.`,
  kechikdi: (n, g, d) => `⏰ Farzandingiz <b>${n}</b> bugun (${d}) <b>${g}</b> darsiga kechikib keldi.`,
  sababli: (n, g, d) => `ℹ️ Farzandingiz <b>${n}</b> bugun (${d}) <b>${g}</b> darsida sababli qatnashmadi.`,
  kelmadi: (n, g, d) => `❌ Farzandingiz <b>${n}</b> bugun (${d}) <b>${g}</b> darsiga kelmadi.`,
};
const STATUSES = Object.keys(STATUS_MSG);

// ---------- CRUD ----------
const CRUD = {
  branches: { fields: { name: v => str(v, 100) }, required: ['name'] },
  courses: { fields: { name: v => str(v, 100), price: v => Math.max(0, int(v)), active: v => (v ? 1 : 0) }, required: ['name'] },
  teachers: { fields: { name: v => str(v, 100), phone: v => str(v, 30), active: v => (v ? 1 : 0) }, required: ['name'] },
  groups: {
    fields: {
      name: v => str(v, 100), course_id: v => int(v) || null, teacher_id: v => int(v) || null, branch_id: v => int(v) || null,
      days: v => (Array.isArray(v) ? v : String(v || '').split(',')).map(x => int(x)).filter(x => x >= 1 && x <= 7).join(','),
      time: v => str(v, 20), active: v => (v ? 1 : 0),
    }, required: ['name'], onCreate: { created_at: nowStr },
  },
  students: {
    fields: { name: v => str(v, 120), phone: v => str(v, 30), parent_name: v => str(v, 120), parent_phone: v => str(v, 30), note: v => str(v, 1000), active: v => (v ? 1 : 0) },
    required: ['name'], onCreate: { created_at: nowStr, tg_code: newTgCode },
  },
};
function crudCreate(table, body) {
  const c = CRUD[table], cols = [], vals = [];
  for (const [k, f] of Object.entries(c.fields)) if (k in body) { cols.push(k); vals.push(f(body[k])); }
  for (const r of c.required) { const i = cols.indexOf(r); if (i < 0 || !vals[i]) throw httpErr(400, "Majburiy maydon to'ldirilmagan: " + r); }
  for (const [k, f] of Object.entries(c.onCreate || {})) { cols.push(k); vals.push(f()); }
  const r = run(`INSERT INTO ${table} (${cols.join(',')}) VALUES (${cols.map(() => '?').join(',')})`, ...vals);
  return Number(r.lastInsertRowid);
}
function crudUpdate(table, id, body) {
  const c = CRUD[table], sets = [], vals = [];
  for (const [k, f] of Object.entries(c.fields)) if (k in body) { sets.push(`${k}=?`); vals.push(f(body[k])); }
  for (const r of c.required) if (r in body && !c.fields[r](body[r])) throw httpErr(400, "Majburiy maydon bo'sh: " + r);
  if (sets.length) run(`UPDATE ${table} SET ${sets.join(',')} WHERE id=?`, ...vals, id);
}

function enroll(studentId, groupId, discount = 0, startMonth) {
  if (!q1('SELECT id FROM students WHERE id=?', studentId) || !q1('SELECT id FROM groups WHERE id=?', groupId)) throw httpErr(404, 'Topilmadi');
  const given = isMonth(startMonth);
  run(`INSERT INTO enrollments (group_id, student_id, discount, start_month, active) VALUES (?,?,?,?,1)
       ON CONFLICT(group_id, student_id) DO UPDATE SET active=1, discount=excluded.discount${given ? ', start_month=excluded.start_month' : ''}`,
    groupId, studentId, Math.max(0, int(discount)), given ? startMonth : thisMonth());
}

// ---------- import ----------
function importRows(rows) {
  rows = rows.filter(r => r.some(c => String(c).trim() !== ''));
  if (!rows.length) throw httpErr(400, "Fayl bo'sh");
  const norm = s => String(s).toLowerCase().replace(/[‘’ʻʼ`']/g, '').replace(/\s+/g, ' ').trim();
  const head = rows[0].map(norm);
  const find = (re, not) => head.findIndex(h => re.test(h) && !(not && not.test(h)));
  let map = {
    name: find(/(ism|f\.?i\.?sh|fio|name|o.?quvchi|familiya)/, /(ota|ona|parent)/),
    phone: find(/(tel|phone|raqam)/, /(ota|ona|parent)/),
    parent_name: find(/(ota|ona|parent)/, /(tel|phone|raqam)/),
    parent_phone: find(/((ota|ona|parent).*(tel|phone|raqam))|((tel|phone|raqam).*(ota|ona|parent))/),
    group: find(/(guruh|group)/),
    discount: find(/(chegirma|discount)/),
  };
  let start = 1;
  if (map.name < 0) { map = { name: 0, phone: 1, parent_name: 2, parent_phone: 3, group: 4, discount: -1 }; start = 0; }
  const get = (r, k) => (map[k] >= 0 ? String(r[map[k]] ?? '').trim() : '');
  let created = 0, skipped = 0, groupsCreated = 0;
  db.exec('BEGIN');
  try {
    for (const r of rows.slice(start)) {
      const name = get(r, 'name'); if (!name) { skipped++; continue; }
      const phone = get(r, 'phone');
      let st = q1('SELECT id FROM students WHERE name=? AND COALESCE(phone,\'\')=?', name, phone);
      let sid;
      if (st) { sid = st.id; skipped++; }
      else { sid = crudCreate('students', { name, phone, parent_name: get(r, 'parent_name'), parent_phone: get(r, 'parent_phone') }); created++; }
      const gname = get(r, 'group');
      if (gname) {
        let g = q1('SELECT id FROM groups WHERE name=?', gname);
        if (!g) { g = { id: crudCreate('groups', { name: gname }) }; groupsCreated++; }
        enroll(sid, g.id, int(get(r, 'discount')));
      }
    }
    db.exec('COMMIT');
  } catch (e) { db.exec('ROLLBACK'); throw e; }
  return { created, skipped, groups_created: groupsCreated };
}

// ---------- HTTP ----------
function httpErr(code, msg) { const e = new Error(msg); e.code = code; return e; }
function send(res, code, obj, headers = {}) {
  const body = typeof obj === 'string' || Buffer.isBuffer(obj) ? obj : JSON.stringify(obj);
  res.writeHead(code, { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store', ...headers });
  res.end(body);
}
function readBody(req, limit = 10 * 1024 * 1024) {
  return new Promise((resolve, reject) => {
    const chunks = []; let size = 0;
    req.on('data', c => { size += c.length; if (size > limit) { reject(httpErr(413, 'Fayl juda katta')); req.destroy(); } else chunks.push(c); });
    req.on('end', () => resolve(Buffer.concat(chunks))); req.on('error', reject);
  });
}
async function json(req) { const b = await readBody(req, 1024 * 1024); if (!b.length) return {}; try { return JSON.parse(b.toString('utf8')); } catch { throw httpErr(400, 'Noto\'g\'ri JSON'); } }

const MIME = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8', '.svg': 'image/svg+xml', '.png': 'image/png', '.ico': 'image/x-icon', '.json': 'application/json', '.webmanifest': 'application/manifest+json' };
function serveStatic(req, res, pathname) {
  let name = pathname.replace(/^\/+/, '');
  if (!ASSETS[name]) name = 'index.html'; // SPA
  res.writeHead(200, { 'content-type': MIME[path.extname(name)] || 'text/plain', 'cache-control': 'no-cache' });
  res.end(ASSETS[name]);
}

const routes = [];
const route = (method, pattern, fn, open = false) => {
  const keys = []; const re = new RegExp('^' + pattern.replace(/:(\w+)/g, (_, k) => { keys.push(k); return '(\\d+)'; }) + '$');
  routes.push({ method, re, keys, fn, open });
};

route('POST', '/api/login', async (req, res) => {
  const ip = (req.headers['x-forwarded-for'] || req.socket.remoteAddress || '').split(',')[0].trim();
  const t = loginTries.get(ip) || { n: 0, until: 0 };
  if (t.until > Date.now()) throw httpErr(429, "Juda ko'p urinish. 5 daqiqadan keyin qayta urinib ko'ring.");
  const { username, password } = await json(req);
  if (str(username) !== getSetting('admin_user') || !checkPass(password, getSetting('admin_pass'))) {
    t.n++; if (t.n >= 8) { t.until = Date.now() + 5 * 60e3; t.n = 0; } loginTries.set(ip, t);
    throw httpErr(401, "Login yoki parol noto'g'ri");
  }
  loginTries.delete(ip);
  const secure = (req.headers['x-forwarded-proto'] || '').includes('https') ? '; Secure' : '';
  send(res, 200, { ok: true }, { 'set-cookie': `pa_session=${makeToken(getSetting('admin_user'))}; HttpOnly; SameSite=Lax; Path=/; Max-Age=${30 * 86400}${secure}` });
}, true);
route('POST', '/api/logout', (req, res) => send(res, 200, { ok: true }, { 'set-cookie': 'pa_session=; HttpOnly; Path=/; Max-Age=0' }), true);
route('GET', '/api/me', (req, res, ctx) => send(res, 200, {
  user: ctx.user, center_name: getSetting('center_name'), default_pass: getSetting('default_pass') === '1',
  today: today(), month: thisMonth(), due_day: int(getSetting('due_day'), 20),
  telegram: tgBot, branches: q('SELECT id, name FROM branches ORDER BY name'),
}));

route('GET', '/api/dashboard', (req, res, ctx) => send(res, 200, dashboard(ctx.query.get('branch'))));

// ro'yxatlar
route('GET', '/api/branches', (req, res) => send(res, 200, q(`SELECT b.*, (SELECT COUNT(*) FROM groups g WHERE g.branch_id=b.id AND g.active=1) groups FROM branches b ORDER BY name`)));
route('GET', '/api/courses', (req, res) => send(res, 200, q(`SELECT c.*, (SELECT COUNT(*) FROM groups g WHERE g.course_id=c.id AND g.active=1) groups FROM courses c ORDER BY active DESC, name`)));
route('GET', '/api/teachers', (req, res) => send(res, 200, q(`SELECT t.*, (SELECT COUNT(*) FROM groups g WHERE g.teacher_id=t.id AND g.active=1) groups FROM teachers t ORDER BY active DESC, name`)));
route('GET', '/api/groups', (req, res) => send(res, 200, q(`SELECT g.*, c.name course_name, COALESCE(c.price,0) price, t.name teacher_name, b.name branch_name,
    (SELECT COUNT(*) FROM enrollments e JOIN students s ON s.id=e.student_id WHERE e.group_id=g.id AND e.active=1 AND s.active=1) students
  FROM groups g LEFT JOIN courses c ON c.id=g.course_id LEFT JOIN teachers t ON t.id=g.teacher_id LEFT JOIN branches b ON b.id=g.branch_id
  ORDER BY g.active DESC, g.name`)));
route('GET', '/api/students', (req, res, ctx) => {
  const s = `%${str(ctx.query.get('q'), 100)}%`;
  const gid = int(ctx.query.get('group_id'));
  const rows = q(`SELECT s.id, s.name, s.phone, s.parent_name, s.parent_phone, s.active, s.created_at, (s.tg_chat_id IS NOT NULL) has_tg,
      (SELECT GROUP_CONCAT(g.name, ', ') FROM enrollments e JOIN groups g ON g.id=e.group_id WHERE e.student_id=s.id AND e.active=1) groups
    FROM students s WHERE (s.name LIKE ? OR COALESCE(s.phone,'') LIKE ? OR COALESCE(s.parent_phone,'') LIKE ?)
    ${gid ? 'AND EXISTS (SELECT 1 FROM enrollments e WHERE e.student_id=s.id AND e.group_id=' + gid + ' AND e.active=1)' : ''}
    ORDER BY s.active DESC, s.name LIMIT 500`, s, s, s);
  send(res, 200, rows);
});
route('GET', '/api/students/:id', (req, res, ctx) => {
  const st = q1('SELECT * FROM students WHERE id=?', ctx.id); if (!st) throw httpErr(404, 'Topilmadi');
  st.has_tg = !!st.tg_chat_id; delete st.tg_chat_id;
  st.tg_link = tgBot && tgBot.username ? `https://t.me/${tgBot.username}?start=${st.tg_code}` : null;
  st.enrollments = q(`SELECT e.id, e.group_id, g.name group_name, e.discount, e.start_month, COALESCE(c.price,0) price
    FROM enrollments e JOIN groups g ON g.id=e.group_id LEFT JOIN courses c ON c.id=g.course_id WHERE e.student_id=? AND e.active=1`, ctx.id);
  st.payments = q(`SELECT p.*, g.name group_name FROM payments p LEFT JOIN groups g ON g.id=p.group_id WHERE p.student_id=? ORDER BY p.paid_at DESC LIMIT 50`, ctx.id);
  const d = debtors().find(x => x.student_id === ctx.id); st.debt = d ? d.debt : 0; st.debt_items = d ? d.items : [];
  const att = q(`SELECT status, COUNT(*) c FROM attendance WHERE student_id=? AND date >= date(?, '-29 day') GROUP BY status`, ctx.id, today());
  st.attendance = Object.fromEntries(att.map(r => [r.status, r.c]));
  send(res, 200, st);
});
route('POST', '/api/students', async (req, res) => {
  const b = await json(req);
  const id = crudCreate('students', b);
  if (int(b.group_id)) enroll(id, int(b.group_id), b.discount, b.start_month);
  send(res, 200, { id });
});
route('GET', '/api/groups/:id', (req, res, ctx) => {
  const g = q1(`SELECT g.*, c.name course_name, COALESCE(c.price,0) price, t.name teacher_name FROM groups g LEFT JOIN courses c ON c.id=g.course_id LEFT JOIN teachers t ON t.id=g.teacher_id WHERE g.id=?`, ctx.id);
  if (!g) throw httpErr(404, 'Topilmadi');
  g.students = q(`SELECT e.id eid, s.id, s.name, s.phone, e.discount, e.start_month, (s.tg_chat_id IS NOT NULL) has_tg FROM enrollments e JOIN students s ON s.id=e.student_id WHERE e.group_id=? AND e.active=1 AND s.active=1 ORDER BY s.name`, ctx.id);
  send(res, 200, g);
});

for (const t of ['branches', 'courses', 'teachers', 'groups']) {
  route('POST', `/api/${t}`, async (req, res) => send(res, 200, { id: crudCreate(t, await json(req)) }));
}
for (const t of ['branches', 'courses', 'teachers', 'groups', 'students']) {
  route('PUT', `/api/${t}/:id`, async (req, res, ctx) => { crudUpdate(t, ctx.id, await json(req)); send(res, 200, { ok: true }); });
  route('DELETE', `/api/${t}/:id`, (req, res, ctx) => { run(`DELETE FROM ${t} WHERE id=?`, ctx.id); send(res, 200, { ok: true }); });
}
route('POST', '/api/students/:id/tg-reset', (req, res, ctx) => { run('UPDATE students SET tg_chat_id=NULL, tg_code=? WHERE id=?', newTgCode(), ctx.id); send(res, 200, { ok: true }); });

// guruhga qo'shish
route('POST', '/api/enrollments', async (req, res) => {
  const b = await json(req); enroll(int(b.student_id), int(b.group_id), b.discount, b.start_month); send(res, 200, { ok: true });
});
route('PUT', '/api/enrollments/:id', async (req, res, ctx) => {
  const b = await json(req);
  if ('discount' in b) run('UPDATE enrollments SET discount=? WHERE id=?', Math.max(0, int(b.discount)), ctx.id);
  if (isMonth(b.start_month)) run('UPDATE enrollments SET start_month=? WHERE id=?', b.start_month, ctx.id);
  send(res, 200, { ok: true });
});
route('DELETE', '/api/enrollments/:id', (req, res, ctx) => { run('UPDATE enrollments SET active=0 WHERE id=?', ctx.id); send(res, 200, { ok: true }); });

// davomat
route('GET', '/api/attendance', (req, res, ctx) => {
  const gid = int(ctx.query.get('group_id')), date = ctx.query.get('date') || today(), lesson = int(ctx.query.get('lesson'), 1);
  if (!gid || !isDate(date)) throw httpErr(400, 'Guruh va sana kerak');
  const students = q(`SELECT s.id, s.name, (s.tg_chat_id IS NOT NULL) has_tg, a.status FROM enrollments e JOIN students s ON s.id=e.student_id
    LEFT JOIN attendance a ON a.group_id=e.group_id AND a.student_id=s.id AND a.date=? AND a.lesson=?
    WHERE e.group_id=? AND e.active=1 AND s.active=1 ORDER BY s.name`, date, lesson, gid);
  const lessons = q1('SELECT MAX(lesson) m FROM attendance WHERE group_id=? AND date=?', gid, date).m || 0;
  send(res, 200, { students, lessons, date, lesson });
});
route('POST', '/api/attendance', async (req, res) => {
  const b = await json(req);
  const gid = int(b.group_id), date = b.date, lesson = Math.min(5, Math.max(1, int(b.lesson, 1)));
  if (!gid || !isDate(date) || !Array.isArray(b.marks)) throw httpErr(400, "Ma'lumot to'liq emas");
  const g = q1('SELECT name FROM groups WHERE id=?', gid); if (!g) throw httpErr(404, 'Guruh topilmadi');
  const toNotify = [];
  db.exec('BEGIN');
  try {
    for (const m of b.marks) {
      const sid = int(m.student_id);
      if (!STATUSES.includes(m.status)) { run('DELETE FROM attendance WHERE group_id=? AND student_id=? AND date=? AND lesson=?', gid, sid, date, lesson); continue; }
      const prev = q1('SELECT status FROM attendance WHERE group_id=? AND student_id=? AND date=? AND lesson=?', gid, sid, date, lesson);
      run(`INSERT INTO attendance (group_id, student_id, date, lesson, status) VALUES (?,?,?,?,?)
        ON CONFLICT(group_id, student_id, date, lesson) DO UPDATE SET status=excluded.status`, gid, sid, date, lesson, m.status);
      if (!prev || prev.status !== m.status) toNotify.push({ sid, status: m.status });
    }
    db.exec('COMMIT');
  } catch (e) { db.exec('ROLLBACK'); throw e; }
  let sent = 0;
  if (b.notify !== false && date === today()) {
    const d = date.split('-').reverse().join('.');
    for (const n of toNotify) {
      const s = q1('SELECT name, tg_chat_id FROM students WHERE id=?', n.sid);
      if (s && s.tg_chat_id && await tgSend(s.tg_chat_id, STATUS_MSG[n.status](escHtml(s.name), escHtml(g.name), d))) sent++;
    }
  }
  send(res, 200, { ok: true, saved: b.marks.length, notified: sent });
});

// to'lovlar
route('GET', '/api/payments/board', (req, res, ctx) => {
  const month = isMonth(ctx.query.get('month')) ? ctx.query.get('month') : thisMonth();
  let rows = paymentBoard(month);
  const gid = int(ctx.query.get('group_id')), qs = str(ctx.query.get('q'), 100).toLowerCase(), f = ctx.query.get('filter');
  if (gid) rows = rows.filter(r => r.group_id === gid);
  if (qs) rows = rows.filter(r => r.student_name.toLowerCase().includes(qs) || (r.phone || '').includes(qs));
  const totals = { due: 0, paid: 0, remaining: 0, count: rows.length, debtors: 0 };
  for (const r of rows) { totals.due += r.due; totals.paid += r.paid; totals.remaining += r.remaining; if (r.remaining) totals.debtors++; }
  if (f === 'debt') rows = rows.filter(r => r.remaining > 0); else if (f === 'paid') rows = rows.filter(r => r.remaining === 0);
  const order = { overdue: 0, pending: 1, paid: 2 };
  rows.sort((a, b) => order[a.status] - order[b.status] || a.student_name.localeCompare(b.student_name));
  send(res, 200, { month, rows, totals });
});
route('GET', '/api/payments', (req, res, ctx) => {
  const sid = int(ctx.query.get('student_id')), gid = int(ctx.query.get('group_id'));
  send(res, 200, q(`SELECT p.*, s.name student_name, g.name group_name FROM payments p JOIN students s ON s.id=p.student_id LEFT JOIN groups g ON g.id=p.group_id
    WHERE (?=0 OR p.student_id=?) AND (?=0 OR p.group_id=?) ORDER BY p.paid_at DESC LIMIT 200`, sid, sid, gid, gid));
});
route('POST', '/api/payments', async (req, res) => {
  const b = await json(req);
  const sid = int(b.student_id), gid = int(b.group_id) || null, amount = int(b.amount);
  if (!sid || amount <= 0 || !isMonth(b.month)) throw httpErr(400, "Summa va oy to'g'ri kiritilishi kerak");
  const method = ['naqd', 'karta', 'otkazma'].includes(b.method) ? b.method : 'naqd';
  const r = run('INSERT INTO payments (student_id, group_id, month, amount, method, note, paid_at) VALUES (?,?,?,?,?,?,?)', sid, gid, b.month, amount, method, str(b.note, 300), nowStr());
  let notified = false;
  const s = q1('SELECT name, tg_chat_id FROM students WHERE id=?', sid);
  if (b.notify !== false && s && s.tg_chat_id) {
    const row = paymentBoard(b.month).find(x => x.student_id === sid && x.group_id === gid);
    const g = gid ? q1('SELECT name FROM groups WHERE id=?', gid) : null;
    notified = await tgSend(s.tg_chat_id, `💳 To'lov qabul qilindi\n\nO'quvchi: <b>${escHtml(s.name)}</b>${g ? `\nGuruh: ${escHtml(g.name)}` : ''}\nOy: ${b.month}\nSumma: <b>${money(amount)} so'm</b>${row ? `\nQoldiq: ${money(row.remaining)} so'm` : ''}\n\nRahmat! ${escHtml(getSetting('center_name'))}`);
  }
  send(res, 200, { id: Number(r.lastInsertRowid), notified });
});
route('DELETE', '/api/payments/:id', (req, res, ctx) => { run('DELETE FROM payments WHERE id=?', ctx.id); send(res, 200, { ok: true }); });
route('GET', '/api/debtors', (req, res) => { const d = debtors().map(({ tg_chat_id, ...x }) => x); send(res, 200, d); });
route('POST', '/api/debtors/remind', async (req, res) => {
  const b = await json(req); const only = Array.isArray(b.student_ids) ? new Set(b.student_ids.map(Number)) : null;
  let sent = 0, skipped = 0;
  for (const d of debtors()) {
    if (only && !only.has(d.student_id)) continue;
    if (!d.tg_chat_id) { skipped++; continue; }
    const lines = d.items.map(i => `• ${escHtml(i.group_name)}: ${money(i.debt)} so'm (${i.months.join(', ')})`).join('\n');
    if (await tgSend(d.tg_chat_id, `🔔 Hurmatli ota-ona!\n\n<b>${escHtml(d.student_name)}</b> uchun to'lov muddati o'tgan:\n${lines}\n\nJami: <b>${money(d.debt)} so'm</b>\n\nIltimos, to'lovni amalga oshiring. ${escHtml(getSetting('center_name'))}`)) sent++; else skipped++;
  }
  send(res, 200, { sent, skipped });
});

route('GET', '/api/reports', (req, res, ctx) => send(res, 200, reports(Math.min(24, Math.max(3, int(ctx.query.get('months'), 12))))));

// sozlamalar
route('GET', '/api/settings', (req, res) => send(res, 200, {
  center_name: getSetting('center_name'), due_day: int(getSetting('due_day'), 20), admin_user: getSetting('admin_user'),
  tg_token_set: !!getSetting('tg_token'), telegram: tgBot,
  storage_persistent: !!process.env.RAILWAY_VOLUME_MOUNT_PATH || !!process.env.DATA_DIR,
}));
route('PUT', '/api/settings', async (req, res) => {
  const b = await json(req);
  if ('center_name' in b && str(b.center_name)) setSetting('center_name', str(b.center_name, 100));
  if ('due_day' in b) setSetting('due_day', Math.min(28, Math.max(1, int(b.due_day, 20))));
  if ('tg_token' in b) {
    const t = str(b.tg_token, 100);
    if (t) setSetting('tg_token', t); else run("DELETE FROM settings WHERE key='tg_token'");
    setSetting('tg_offset', 0);
    startTelegram();
    await new Promise(r => setTimeout(r, 1500));
  }
  send(res, 200, { ok: true, telegram: tgBot });
});
route('POST', '/api/settings/password', async (req, res) => {
  const b = await json(req);
  if (!checkPass(b.current, getSetting('admin_pass'))) throw httpErr(400, "Joriy parol noto'g'ri");
  if (str(b.password).length < 6) throw httpErr(400, "Yangi parol kamida 6 ta belgidan iborat bo'lsin");
  if (str(b.username)) setSetting('admin_user', str(b.username, 50));
  setSetting('admin_pass', hashPass(str(b.password)));
  setSetting('default_pass', '0');
  const secure = (req.headers['x-forwarded-proto'] || '').includes('https') ? '; Secure' : '';
  send(res, 200, { ok: true }, { 'set-cookie': `pa_session=${makeToken(getSetting('admin_user'))}; HttpOnly; SameSite=Lax; Path=/; Max-Age=${30 * 86400}${secure}` });
});
route('POST', '/api/import', async (req, res, ctx) => {
  const buf = await readBody(req);
  const rows = parseSpreadsheet(buf, ctx.query.get('name') || '');
  send(res, 200, importRows(rows));
});
route('GET', '/api/backup', (req, res) => {
  const data = {};
  for (const t of ['settings', 'branches', 'courses', 'teachers', 'groups', 'students', 'enrollments', 'attendance', 'payments']) data[t] = q(`SELECT * FROM ${t}`);
  data.settings = data.settings.filter(s => !['secret', 'admin_pass', 'tg_token'].includes(s.key));
  send(res, 200, JSON.stringify(data), { 'content-disposition': `attachment; filename="prime-backup-${today()}.json"` });
});

const server = http.createServer(async (req, res) => {
  const url = new URL(req.url, 'http://x');
  res.setHeader('x-content-type-options', 'nosniff');
  res.setHeader('referrer-policy', 'same-origin');
  res.setHeader('x-frame-options', 'DENY');
  if (url.pathname === '/health') return send(res, 200, { ok: true });
  if (!url.pathname.startsWith('/api/')) return serveStatic(req, res, url.pathname);
  try {
    for (const r of routes) {
      if (r.method !== req.method) continue;
      const m = url.pathname.match(r.re); if (!m) continue;
      const ctx = { query: url.searchParams };
      r.keys.forEach((k, i) => { ctx[k] = Number(m[i + 1]); });
      if (!r.open) {
        ctx.user = readToken(cookies(req).pa_session);
        if (!ctx.user) throw httpErr(401, 'Tizimga kiring');
        if (req.method !== 'GET') {
          const origin = req.headers.origin;
          if (origin && new URL(origin).host !== req.headers.host) throw httpErr(403, 'Ruxsat yo\'q');
        }
      }
      return await r.fn(req, res, ctx);
    }
    throw httpErr(404, 'Topilmadi');
  } catch (e) {
    if (!e.code || typeof e.code !== 'number') console.error(e);
    const msg = String(e.message || '').includes('FOREIGN KEY') ? "Bog'liq ma'lumotlar bor, avval ularni o'chiring" : (typeof e.code === 'number' ? e.message : 'Server xatosi');
    if (!res.headersSent) send(res, typeof e.code === 'number' ? e.code : 500, { error: msg });
  }
});

server.listen(PORT, () => {
  console.log(`PrimeAcademy CRM ${PORT}-portda ishga tushdi. Ma'lumotlar: ${DATA_DIR}`);
  if (!process.env.RAILWAY_VOLUME_MOUNT_PATH && process.env.RAILWAY_ENVIRONMENT) console.warn('DIQQAT: Railway Volume ulanmagan — qayta deployda ma\'lumotlar o\'chadi!');
  startTelegram();
});


// Slightly darker, saturated blue sidebar matching the approved design sample.
// Presentation-only CSS override: application routes, APIs, and database logic are unchanged.
ASSETS['style.css'] += String.raw`
/* PrimeAcademy Blue Contrast Sidebar — visual-only refinement. */
:root{--bg:#eef4fd}
.side{
  background:linear-gradient(155deg,#174a90 0%,#1557a4 54%,#0e68b5 100%);
  border-right:1px solid #0e478b;
  box-shadow:5px 0 24px rgba(17,65,125,.14);
}
.side .brand{
  color:#f8fbff;
  border-bottom:1px solid rgba(226,240,255,.22);
}
.side .brand img{
  box-shadow:0 6px 18px rgba(0,153,255,.36);
}
.side .nav a{
  color:#dceaff;
  border:1px solid transparent;
  font-weight:650;
}
.side .nav a svg{color:#d5e8ff;opacity:1}
.side .nav a:hover{
  background:rgba(255,255,255,.12);
  border-color:rgba(255,255,255,.10);
  color:#fff;
  transform:translateX(2px);
}
.side .nav a:hover svg{color:#fff}
.side .nav a.on{
  background:linear-gradient(105deg,#0865ed 0%,#087cff 58%,#078ce9 100%);
  border-color:rgba(255,255,255,.16);
  color:#fff;
  box-shadow:0 8px 20px rgba(0,64,170,.30),inset 0 1px 0 rgba(255,255,255,.12);
}
.side .nav a.on svg{color:#fff}
.side .nav a.on:before{background:#7fdcff}
.side #logout1{border-top:1px solid rgba(226,240,255,.22)}
@media (max-width:820px){
  .bottom a.on{color:#0877ed}
}
`;
