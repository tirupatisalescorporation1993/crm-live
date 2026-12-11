const http = require('http');
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const { DATABASE_URL, PORT = 3000 } = process.env;

let db;
function getDb() {
  if (db) return db;
  if (DATABASE_URL) {
    const Database = require('better-sqlite3');
    db = new Database(DATABASE_URL);
  } else {
    const dir = path.join(__dirname, 'data');
    if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
    const Database = require('better-sqlite3');
    db = new Database(path.join(dir, 'crm.sqlite'));
  }
  db.pragma('journal_mode = WAL');
  db.exec(`CREATE TABLE IF NOT EXISTS users (
    id TEXT PRIMARY KEY, name TEXT, role TEXT DEFAULT 'employee',
    salt TEXT, hash TEXT, off INTEGER DEFAULT 0, created INTEGER
  )`);
  db.exec(`CREATE TABLE IF NOT EXISTS customers (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    segment TEXT, code TEXT, name TEXT, contact TEXT, desig TEXT,
    phone TEXT, status TEXT DEFAULT 'ACTIVE', email TEXT, area TEXT,
    city TEXT, address TEXT, pin TEXT, phone2 TEXT, pmob TEXT,
    land TEXT, remark TEXT, group_col TEXT, branch TEXT, gaddr TEXT,
    glink TEXT, lat TEXT, lng TEXT, person TEXT,
    left_flag TEXT DEFAULT '', leftdate TEXT,
    shiftco TEXT, shiftcity TEXT, shiftdesig TEXT, shiftphone TEXT,
    shiftnote TEXT, shiftdate TEXT,
    created INTEGER
  )`);
  db.exec(`CREATE TABLE IF NOT EXISTS sales (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    customer_id INTEGER, month TEXT, amount REAL DEFAULT 0,
    product TEXT DEFAULT '',
    FOREIGN KEY (customer_id) REFERENCES customers(id)
  )`);
  db.exec(`CREATE TABLE IF NOT EXISTS projects (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    title TEXT, company TEXT, cust_id INTEGER, kind TEXT DEFAULT 'NEW',
    stage TEXT DEFAULT 'Lead', sector TEXT, city TEXT, location TEXT,
    glink TEXT, start TEXT, end TEXT, value REAL DEFAULT 0,
    prob INTEGER DEFAULT 20, load TEXT, voltage TEXT, contact TEXT,
    mobile TEXT, competitor TEXT, nextAct TEXT, nextDate TEXT,
    notes TEXT, person TEXT,
    items TEXT DEFAULT '[]', exp TEXT DEFAULT '[]', log TEXT DEFAULT '[]',
    created INTEGER, updated INTEGER
  )`);
  db.exec(`CREATE TABLE IF NOT EXISTS targets (
    fy TEXT, person TEXT, total REAL DEFAULT 0, products TEXT DEFAULT '{}',
    PRIMARY KEY (fy, person)
  )`);
  db.exec(`CREATE TABLE IF NOT EXISTS settings (
    key TEXT PRIMARY KEY, value TEXT
  )`);
  const rows = db.prepare('SELECT count(*) as c FROM users').get();
  if (rows.c === 0) {
    const salt = crypto.randomBytes(8).toString('hex');
    const hash = crypto.createHash('sha256').update('admin123' + salt).digest('hex');
    db.prepare('INSERT INTO users (id, name, role, salt, hash, created) VALUES (?, ?, ?, ?, ?, ?)')
      .run('admin', 'ADMIN', 'admin', salt, hash, Date.now());
  }
  return db;
}

function hashPassword(pw, salt) {
  return crypto.createHash('sha256').update(pw + salt).digest('hex');
}

function body(reader) {
  return new Promise((resolve, reject) => {
    let data = '';
    reader.on('data', c => data += c);
    reader.on('end', () => { try { resolve(JSON.parse(data)); } catch (e) { reject(e); } });
    reader.on('error', reject);
  });
}

function multipart(req) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    req.on('data', c => chunks.push(c));
    req.on('end', () => {
      const buf = Buffer.concat(chunks);
      const contentType = req.headers['content-type'] || '';
      const boundary = contentType.match(/boundary=([^;]+)/);
      if (!boundary) return reject(new Error('No boundary'));
      const b = '--' + boundary[1].replace(/"/g, '');
      const result = {};
      const parts = buf.toString().split(b).filter(p => p.trim() && !p.startsWith('--'));
      for (const part of parts) {
        const hdrEnd = part.indexOf('\r\n\r\n');
        if (hdrEnd < 0) continue;
        const hdrs = part.slice(0, hdrEnd);
        const val = part.slice(hdrEnd + 4).replace(/\r\n$/, '');
        const cd = hdrs.match(/Content-Disposition: form-data; name="([^"]+)"/);
        if (!cd) continue;
        const name = cd[1];
        const fn = hdrs.match(/filename="([^"]+)"/);
        if (fn) {
          result[name] = { filename: fn[1], buffer: Buffer.from(val, 'binary'), value: val };
        } else {
          result[name] = val;
        }
      }
      resolve(result);
    });
  });
}

async function parseXlsx(buffer) {
  const XLSX = require('xlsx');
  const wb = XLSX.read(buffer, { type: 'buffer', cellDates: true });
  const ws = wb.Sheets['MASTER DATA'] || wb.Sheets[wb.SheetNames[0]];
  return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' });
}

const INFO = {
  'SEGMENT':'segment','TFAT CODE':'code','CUSTOMER NAME':'name',
  'PERSON ME':'contact','CONTACT PERSON':'contact','DESIGNATION':'desig',
  'CONTACT NO. 1':'phone','ACTIVE/INAACTIVE':'status','E-MAIL':'email',
  'AREA':'area','CITY':'city','TSC TEAM':'team','ADDRESS':'address',
  'PINCODE':'pin','MOBILE 2':'phone2','LANDLINE':'land','REMARK':'remark',
  'REMARKS':'remark','GROUP':'group','BRANCH':'branch','GOOGLE ADDRESS':'gaddr',
  'PERSONAL MOBILE':'pmob','PERSONAL MOBILE NO.':'pmob','PERSONAL NO.':'pmob',
  'PERSON NAME':'contact','CONTACT NO':'phone','CONTACT NO1':'phone2',
  'ACTIVE/IN ACTIVE':'status','EMAIL':'email','DPARTMENT':'dept','DEPARTMENT':'dept'
};
const KEYS = ['segment','code','name','contact','desig','phone','status','email','area','city','address','pin','phone2','pmob','land','remark','group','branch','gaddr','glink','lat','lng','left','leftdate','shiftco','shiftcity','shiftdesig','shiftphone','shiftnote','shiftdate'];
const MONTHS = ['JAN','FEB','MAR','APR','MAY','JUN','JUL','AUG','SEP','OCT','NOV','DEC'];
const MON = { JAN:1,FEB:2,FAB:2,MAR:3,APR:4,MAY:5,JUN:6,JUL:7,AUG:8,SEP:9,OCT:10,NOV:11,DEC:12 };

function p2(n) { return String(n).padStart(2, '0'); }
function monthKey(h) {
  if (h instanceof Date) { const d = new Date(h.getTime() + 43200000); return d.getUTCFullYear() + '-' + p2(d.getUTCMonth() + 1); }
  const m = String(h).trim().toUpperCase().match(/^([A-Z]{3})[A-Z]*[\s\-]*(\d{2})$/);
  return m && MON[m[1]] ? (2000 + +m[2]) + '-' + p2(MON[m[1]]) : null;
}
function normStatus(v) {
  v = String(v || '').trim().toUpperCase().replace(/\s+/g, ' ');
  return /^(IN ?ACTIV\w*|INAACTIVE|NOT ACTIVE|CLOSED|STOPPED)$/.test(v) ? 'INACTIVE' : 'ACTIVE';
}
function normSeg2(t) {
  t = String(t || '').toUpperCase().replace(/\s+/g, ' ').trim();
  if (!t) return '';
  t = t.replace(/\b(ELE|ELC)\b\.?/g, 'ELECTRICAL').replace(/\bTAXTILE\b/g, 'TEXTILE').replace(/\bDYING\b/g, 'DYEING').replace(/\b(CONRACTOR|CONTRACTR|CONTRCTOR)\b/g, 'CONTRACTOR').replace(/\bINDRUSTIAL\b/g, 'INDUSTRIAL');
  t = t.replace(/\s*-\s*/g, ' - ').replace(/^( - )+|( - )+$/g, '').trim();
  return t;
}
function parseSeg(raw, person) {
  const o = { segment: '', group: '', remark: '' };
  const P = person.toUpperCase(), P1 = P.split(' ')[0];
  const seg = [], rem = [];
  String(raw || '').split('|').map(x => x.trim()).filter(Boolean).forEach(x => {
    const m = x.match(/^([A-Za-z ]{2,12}):\s*(.+)$/);
    if (m) { const k = m[1].toUpperCase().trim(); if (k === 'GROUP') o.group = m[2].trim().toUpperCase(); else rem.push((/^REMARKS?$/.test(k) ? '' : k.charAt(0) + k.slice(1).toLowerCase() + ': ') + m[2].trim()); }
    else { const u = x.toUpperCase(); if (u !== P && u !== P1) seg.push(normSeg2(u)); }
  });
  o.segment = [...new Set(seg)].filter(Boolean).sort((a, b) => b.length - a.length)[0] || '';
  o.remark = rem.join('; ');
  return o;
}
function parseNum(v) {
  if (typeof v === 'number') return isFinite(v) ? v : 0;
  const t = String(v == null ? '' : v).trim().toUpperCase().replace(/[₹,\s]/g, '');
  if (!t) return 0;
  const m = t.match(/^(-?\d+(?:\.\d+)?)(K|LAKH|LAC|L|CR)?$/);
  if (!m) return 0;
  const n = parseFloat(m[1]), u = m[2] || '';
  return u === 'K' ? n * 1e3 : u === 'CR' ? n * 1e7 : u ? n * 1e5 : n;
}
function personFrom(fname, teams) {
  const b = String(fname || '').replace(/\.[^.]+$/, '').replace(/[_\-]+/g, ' ').replace(/\bMASTER\b.*$/i, '').replace(/\s+/g, ' ').trim().toUpperCase();
  const generic = /^(A|X|SHEET\d*|BOOK\d*|DATA|MASTER|IMPORT|FILE|NEW)$/.test(b) || b.length < 3;
  return (!generic && b) || String(teams[0] || '').toUpperCase() || 'UNKNOWN';
}

async function importXlsx(buffer, fname) {
  const A = await parseXlsx(buffer);
  const info = {}, mon = [], fyc = [];
  (A[0] || []).forEach((h, i) => {
    const k = INFO[String(h).trim().toUpperCase()];
    if (k) info[k] = i;
    else {
      const m = monthKey(h);
      if (m) mon.push([m, i]);
      else {
        const f = String(h).trim().toUpperCase().match(/^FY[\s\-]*(\d{2})[\s\-]*(\d{2})$/);
        if (f) fyc.push([2000 + +f[1], f[0], i]);
      }
    }
  });
  if (info.name == null) throw new Error('CUSTOMER NAME column not found');
  const body = A.slice(1);
  const teams = info.team == null ? [] : body.map(v => String(v[info.team]).trim()).filter(Boolean);
  const person = personFrom(fname, teams);
  const db = getDb();
  const existing = db.prepare('SELECT * FROM customers WHERE person = ?').all(person);
  const existingMap = new Map();
  const used = new Set();
  const rows = [];
  let skipped = 0, extra = 0, prev = null;

  body.forEach(v => {
    const raw = {};
    KEYS.forEach(k => raw[k] = info[k] == null ? '' : String(v[info[k]]).trim());
    let nm = String(v[info.name]).trim();
    if (!nm) {
      if (!(raw.contact || raw.phone || raw.email)) { if (v.some(c => c !== '')) skipped++; return; }
      if (prev) { ['segment','code','area','city','address','pin','group','branch'].forEach(k => { if (!raw[k]) raw[k] = prev[k]; }); nm = prev.name || '(Name missing) ' + (raw.contact || raw.phone); }
      else nm = '(Name missing) ' + (raw.contact || raw.phone);
      extra++;
    } else prev = { ...raw, name: nm };
    raw.name = nm;
    const ps = parseSeg(raw.segment, person);
    raw.segment = ps.segment;
    if (ps.group && !raw.group) raw.group = ps.group;
    const rem = [raw.remark, ps.remark];
    if (info.dept != null && String(v[info.dept]).trim()) rem.push('Department: ' + String(v[info.dept]).trim());
    raw.status = normStatus(raw.status);
    if (raw.phone2 && raw.phone2 === raw.phone) raw.phone2 = '';
    const salesMap = {};
    mon.forEach(([k, i]) => { const n = parseNum(v[i]); if (n) salesMap[k] = n; });
    fyc.forEach(([y, h, i]) => { const n = parseNum(v[i]); if (n && mon.some(x => x[0].startsWith(String(y))) && !Object.keys(salesMap).some(k => k.startsWith(String(y)))) rem.push(h + ' total sales (monthly split not provided): ' + Math.round(n).toLocaleString('en-IN')); });
    raw.remark = rem.filter(Boolean).join(' | ');
    const existingRow = existing.find(x => !used.has(x.id) && ((raw.code && x.code === raw.code) || x.name.toUpperCase() === raw.name.toUpperCase()));
    if (existingRow) {
      used.add(existingRow.id);
      const extraKeys = ['phone2','pmob','land','remark','group','branch','gaddr','glink','lat','lng','left','leftdate','shiftco','shiftcity','shiftdesig','shiftphone','shiftnote','shiftdate'];
      extraKeys.forEach(k => { if (!raw[k] && existingRow[k]) raw[k] = existingRow[k]; });
      raw.id = existingRow.id;
      if (existingRow.created) raw.created = existingRow.created;
    } else {
      raw.id = null;
    }
    rows.push(raw);
  });

  const result = { ok: true, person, count: rows.length, skipped, extra, login: null, pw: null };
  const id = person.toLowerCase().replace(/[^a-z0-9]/g, '');
  if (id && !db.prepare('SELECT id FROM users WHERE id = ?').get(id)) {
    const salt = crypto.randomBytes(8).toString('hex');
    const hash = hashPassword('1234', salt);
    db.prepare('INSERT INTO users (id, name, role, salt, hash, created) VALUES (?, ?, ?, ?, ?, ?)').run(id, person.toUpperCase(), 'employee', salt, hash, Date.now());
    result.login = id;
    result.pw = '1234';
  }

  const insertMany = db.transaction(() => {
    for (const r of rows) {
      if (r.id) {
        const setClause = KEYS.filter(k => k !== 'id').map(k => k + ' = @' + k).join(', ');
        db.prepare('UPDATE customers SET ' + setClause + ' WHERE id = @id').run(r);
      } else {
        const cols = KEYS.filter(k => k !== 'id').map(k => '@' + k);
        const q = 'INSERT INTO customers (' + KEYS.filter(k => k !== 'id').join(', ') + ', created) VALUES (' + cols.join(', ') + ', @created)';
        const stmt = db.prepare(q);
        const row = { ...r, created: Date.now() };
        KEYS.filter(k => k !== 'id').forEach(k => { if (row[k] == null) row[k] = ''; });
        const info = stmt.run(row);
        r.id = info.lastInsertRowid;
      }
      for (const [k, v] of Object.entries(salesMap)) {
        db.prepare('INSERT OR REPLACE INTO sales (customer_id, month, amount, product) VALUES (?, ?, ?, "")').run(r.id, k, v);
      }
    }
  });
  insertMany();
  return result;
}

function json(res, obj) { res.writeHead(200, { 'Content-Type': 'application/json', 'Access-Control-Allow-Origin': '*' }); res.end(JSON.stringify(obj)); }
function err(res, msg) { json(res, { ok: false, error: msg }); }
function getToken(req) {
  const auth = req.headers.authorization || '';
  return auth.replace('Bearer ', '').trim();
}
function getUser(db, token) {
  return db.prepare('SELECT id, name, role, off FROM users WHERE id = ?').get(token);
}

function serveStatic() {
  const htmlPath = path.join(__dirname, 'public', 'index.html');
  if (!fs.existsSync(htmlPath)) return;
  const html = fs.readFileSync(htmlPath, 'utf8');
  return (req, res) => {
    res.writeHead(200, { 'Content-Type': 'text/html', 'Access-Control-Allow-Origin': '*' });
    res.end(html);
  };
}

function createServer() {
  const server = http.createServer(async (req, res) => {
    res.setHeader('Access-Control-Allow-Origin', '*');
    res.setHeader('Access-Control-Allow-Methods', 'GET, POST, PUT, DELETE, OPTIONS');
    res.setHeader('Access-Control-Allow-Headers', 'Content-Type, Authorization');
    if (req.method === 'OPTIONS') { res.writeHead(200); res.end(); return; }

    const url = new URL(req.url, 'http://' + req.headers.host);
    const db = getDb();
    const token = getToken(req);
    let currentUser = token ? getUser(db, token) : null;
    if (currentUser && currentUser.off) currentUser = null;

    if (url.pathname === '/api/login' && req.method === 'POST') {
      let body;
      try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
      const id = String(body.user || '').trim().toLowerCase();
      const pass = String(body.pass || '');
      const user = db.prepare('SELECT * FROM users WHERE id = ?').get(id);
      if (!user) return err(res, 'Incorrect ID or password');
      if (user.off) return err(res, 'This login is disabled. Please contact the administrator.');
      const h = hashPassword(pass, user.salt);
      if (h !== user.hash) return err(res, 'Incorrect ID or password');
      return json(res, { ok: true, token: user.id, role: user.role, name: user.name, id: user.id });
    }

    if (!currentUser) {
      if (url.pathname === '/' || url.pathname === '') { const s = serveStatic(); return s(req, res); }
      return err(res, 'Unauthorized');
    }

    const adm = currentUser.role === 'admin';

    if (url.pathname === '/api/data' && req.method === 'GET') {
      const people = adm
        ? [...new Set([...db.prepare("SELECT name FROM users WHERE role = 'employee'").all().map(u => u.name),
          ...db.prepare('SELECT DISTINCT person FROM customers').all().map(r => r.person)])]
        : [currentUser.name];
      const allSales = db.prepare('SELECT * FROM sales').all();
      const allCust = db.prepare('SELECT * FROM customers').all();
      const mo = [...new Set(allSales.map(s => s.month))].sort();
      const data = people.map(p => ({
        name: p,
        months: mo,
        rows: allCust.filter(c => c.person === p).map(c => {
          const sales = allSales.filter(s => s.customer_id === c.id);
          const m = {};
          sales.forEach(s => { if (s.amount) m[s.month] = s.amount; });
          return { ...c, m, s: mo.map(k => m[k] || 0) };
        })
      }));
      return json(res, { ok: true, data });
    }

    if (url.pathname === '/api/add' && req.method === 'POST') {
      let body;
      try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
      const d = body.data || {};
      if (!String(d.name || '').trim()) return err(res, 'Customer name is required');
      const stmt = db.prepare('INSERT INTO customers (' + KEYS.join(', ') + ', created) VALUES (' + KEYS.map(k => '@' + k).join(', ') + ', @created)');
      const row = { created: Date.now(), person: adm ? (body.person || currentUser.name) : currentUser.name };
      KEYS.forEach(k => row[k] = String(d[k] == null ? '' : d[k]).trim());
      const info = stmt.run(row);
      return json(res, { ok: true, id: info.lastInsertRowid });
    }

    if (url.pathname === '/api/edit' && req.method === 'POST') {
      let body;
      try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
      const customer = db.prepare('SELECT * FROM customers WHERE id = ?').get(body.id);
      if (!customer || (!adm && customer.person !== currentUser.name)) return err(res, 'Not allowed');
      const d = body.data || {};
      const setParts = [];
      const params = {};
      for (const [k, v] of Object.entries(d)) { if (KEYS.includes(k)) { setParts.push(k + ' = @' + k); params['@' + k] = String(v).trim(); } }
      if (body.person && adm) { setParts.push('person = @person'); params['@person'] = body.person; }
      if (setParts.length) db.prepare('UPDATE customers SET ' + setParts.join(', ') + ' WHERE id = @id').run({ ...params, id: body.id });
      return json(res, { ok: true });
    }

    if (url.pathname === '/api/del' && req.method === 'POST') {
      let body;
      try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
      const customer = db.prepare('SELECT * FROM customers WHERE id = ?').get(body.id);
      if (!customer || (!adm && customer.person !== currentUser.name)) return err(res, 'Not allowed');
      db.prepare('DELETE FROM sales WHERE customer_id = ?').run(body.id);
      db.prepare('DELETE FROM customers WHERE id = ?').run(body.id);
      return json(res, { ok: true });
    }

    if (url.pathname === '/api/sale' && req.method === 'POST') {
      let body;
      try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
      const customer = db.prepare('SELECT * FROM customers WHERE id = ?').get(body.id);
      if (!customer || (!adm && customer.person !== currentUser.name)) return err(res, 'Not allowed');
      const n = Number(body.amount);
      if (String(body.month) > new Date().toISOString().slice(0, 7)) return err(res, 'Future months are not allowed');
      if (!/^\d{4}-\d\d$/.test(body.month) || isNaN(n)) return err(res, 'Invalid month or amount');
      const product = body.product || '';
      if (product) {
        const PRODUCTS = ['CABLE','SWITCHGEAR','LIGHTING','DRIVER','PANEL','MRO','COPPER','ARCHITECTURAL LIGHTING','ELV'];
        if (!PRODUCTS.includes(product)) return err(res, 'Invalid product');
        db.prepare('INSERT OR REPLACE INTO sales (customer_id, month, amount, product) VALUES (?, ?, ?, ?)').run(body.id, body.month, n, product);
      } else if (n) {
        db.prepare('INSERT OR REPLACE INTO sales (customer_id, month, amount, product) VALUES (?, ?, ?, "")').run(body.id, body.month, n);
      } else {
        db.prepare('DELETE FROM sales WHERE customer_id = ? AND month = ? AND product = ?').run(body.id, body.month, product || '');
      }
      return json(res, { ok: true });
    }

    if (url.pathname === '/api/import' && req.method === 'POST') {
      if (!adm) return err(res, 'Admin only');
      try {
        const fd = await multipart(req);
        const file = fd.file;
        if (!file) return err(res, 'No file uploaded');
        const result = await importXlsx(file.buffer || Buffer.from(file.value || '', 'binary'), file.filename || 'upload.xlsx');
        return json(res, result);
      } catch (e) { return err(res, e.message); }
    }

    if (url.pathname === '/api/export' && req.method === 'GET') {
      const person = adm ? (url.searchParams.get('person') || '') : currentUser.name;
      const query = person ? 'WHERE person = @person' : '';
      const customers = db.prepare('SELECT * FROM customers ' + query).all(person ? { person } : {});
      const allSales = db.prepare('SELECT * FROM sales').all();
      const mo = [...new Set(allSales.map(s => s.month))].sort();
      const MN = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
      const mName = k => MN[+k.slice(5) - 1] + " '" + k.slice(2, 4);
      const rows = customers.map((c, i) => {
        const sales = allSales.filter(s => s.customer_id === c.id);
        const m = {};
        sales.forEach(s => { m[s.month] = s.amount; });
        return [i + 1, c.segment, c.code, c.name, c.contact, c.desig, c.phone, c.status, c.email, c.area, c.city, c.person, c.address, c.pin, c.phone2, c.pmob, c.land, c.remark, c.group, c.branch, c.gaddr, ...mo.map(k => m[k] || '')];
      });
      const XLSX = require('xlsx');
      const wb = XLSX.utils.book_new();
      const header = ['Sr. No.','SEGMENT','TFAT CODE','CUSTOMER NAME','Contact person','Designation','Contact No. 1','ACTIVE/INAACTIVE','E-Mail','Area','City','TSC TEAM','Address','PINCODE','Mobile 2','Personal Mobile','Landline','Remark','Group','Branch','Google Address', ...mo.map(k => MN[+k.slice(5) - 1] + ' ' + k.slice(2, 4))];
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([header, ...rows]), 'MASTER DATA');
      const file = XLSX.write(wb, { type: 'base64', bookType: 'xlsx' });
      return json(res, { ok: true, name: (person || 'ALL_TEAM') + '.xlsx', file });
    }

    if (url.pathname === '/api/targets' && req.method === 'GET') {
      const targets = {};
      db.prepare('SELECT * FROM targets').all().forEach(t => {
        if (!targets[t.fy]) targets[t.fy] = {};
        targets[t.fy][t.person] = { total: t.total, products: JSON.parse(t.products || '{}') };
      });
      return json(res, { ok: true, targets });
    }

    if (url.pathname === '/api/settarget' && req.method === 'POST') {
      if (!adm) return err(res, 'Admin only');
      let body;
      try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
      db.prepare('INSERT OR REPLACE INTO targets (fy, person, total, products) VALUES (?, ?, ?, ?)')
        .run(body.fy, body.person, Number(body.total) || 0, JSON.stringify(body.products || {}));
      return json(res, { ok: true });
    }

    if (url.pathname === '/api/settings' && req.method === 'GET') {
      const mapsKey = db.prepare("SELECT value FROM settings WHERE key = 'mapsKey'").get();
      return json(res, { ok: true, mapsKey: mapsKey ? mapsKey.value : '' });
    }

    if (url.pathname === '/api/setsettings' && req.method === 'POST') {
      if (!adm) return err(res, 'Admin only');
      let body;
      try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
      db.prepare('INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)').run('mapsKey', String(body.mapsKey || '').trim());
      return json(res, { ok: true });
    }

    if (url.pathname === '/api/projects' && req.method === 'GET') {
      const projects = db.prepare('SELECT * FROM projects').all().filter(p => adm || p.person === currentUser.name);
      return json(res, { ok: true, projects: projects.map(p => ({ ...p, items: JSON.parse(p.items || '[]'), exp: JSON.parse(p.exp || '[]'), log: JSON.parse(p.log || '[]') })) });
    }

    if (url.pathname === '/api/saveproject' && req.method === 'POST') {
      let body;
      try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
      const d = body.project || {};
      if (!String(d.title || '').trim()) return err(res, 'Project name is required');
      if (!String(d.company || '').trim()) return err(res, 'Company is required');
      const clean = d => {
        const t = (v, n = 500) => String(v == null ? '' : v).slice(0, n);
        const n = v => { const n = Number(v); return isFinite(n) ? n : 0; };
        const A = v => Array.isArray(v) ? v : [];
        return {
          title: t(d.title, 200), company: t(d.company, 200), custId: d.custId ? Number(d.custId) : null,
          kind: t(d.kind, 10), stage: t(d.stage, 20), sector: t(d.sector, 60),
          city: t(d.city, 100), location: t(d.location, 400), glink: t(d.glink, 500),
          start: t(d.start, 10), end: t(d.end, 10), value: n(d.value), prob: Math.min(100, Math.max(0, n(d.prob))),
          load: t(d.load, 40), voltage: t(d.voltage, 20), contact: t(d.contact, 100),
          mobile: t(d.mobile, 20), competitor: t(d.competitor, 200), nextAct: t(d.nextAct, 300), nextDate: t(d.nextDate, 10),
          notes: t(d.notes, 3000), person: adm ? (d.person || currentUser.name) : currentUser.name,
          items: JSON.stringify(A(d.items).slice(0, 300).map(i => ({ cat: t(i.cat, 40), desc: t(i.desc, 300), qty: n(i.qty), unit: t(i.unit, 20), value: n(i.value), status: t(i.status, 20) }))),
          exp: JSON.stringify(A(d.exp).slice(0, 100).map(i => ({ type: t(i.type, 40), location: t(i.location, 300), details: t(i.details, 1500), needs: t(i.needs, 1500), date: t(i.date, 10), value: n(i.value), status: t(i.status, 20) }))),
          log: JSON.stringify(A(d.log).slice(0, 500).map(i => ({ d: t(i.d, 10), text: t(i.text, 1500), by: t(i.by, 80) }))),
          updated: Date.now()
        };
      };
      if (d.id) {
        const p = db.prepare('SELECT * FROM projects WHERE id = ?').get(d.id);
        if (!p || (!adm && p.person !== currentUser.name)) return err(res, 'Not allowed');
        const c = clean(d);
        const setParts = [];
        const params = {};
        for (const [k, v] of Object.entries(c)) { if (k !== 'id') { setParts.push(k + ' = @' + k); params['@' + k] = v; } }
        params['@id'] = d.id;
        db.prepare('UPDATE projects SET ' + setParts.join(', ') + ' WHERE id = @id').run(params);
        return json(res, { ok: true, id: d.id });
      } else {
        const c = clean(d);
        const info = db.prepare('INSERT INTO projects (' + Object.keys(c).join(', ') + ', created) VALUES (' + Object.keys(c).map(k => '@' + k).join(', ') + ', @created)').run({ ...c, created: Date.now() });
        return json(res, { ok: true, id: info.lastInsertRowid });
      }
    }

    if (url.pathname === '/api/delproject' && req.method === 'POST') {
      let body;
      try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
      const p = db.prepare('SELECT * FROM projects WHERE id = ?').get(body.id);
      if (!p || (!adm && p.person !== currentUser.name)) return err(res, 'Not allowed');
      db.prepare('DELETE FROM projects WHERE id = ?').run(body.id);
      return json(res, { ok: true });
    }

    if (url.pathname === '/api/backup' && req.method === 'GET') {
      if (!adm) return err(res, 'Admin only');
      const users = db.prepare('SELECT id, name, role, off, created FROM users').all();
      const customers = db.prepare('SELECT * FROM customers').all();
      const sales = db.prepare('SELECT * FROM sales').all();
      const projects = db.prepare('SELECT * FROM projects').all();
      const targets = db.prepare('SELECT * FROM targets').all();
      const settings = db.prepare('SELECT * FROM settings').all();
      return json(res, { ok: true, json: JSON.stringify({ users, rows: customers, sales, projects, targets, settings }) });
    }

    if (url.pathname === '/api/restore' && req.method === 'POST') {
      if (!adm) return err(res, 'Admin only');
      let body;
      try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
      const data = JSON.parse(body.json);
      if (!data.users || !data.rows) return err(res, 'Invalid backup file');
      const tx = db.transaction(() => {
        db.prepare('DELETE FROM users').run();
        db.prepare('DELETE FROM customers').run();
        db.prepare('DELETE FROM sales').run();
        db.prepare('DELETE FROM projects').run();
        db.prepare('DELETE FROM targets').run();
        for (const u of data.users) {
          db.prepare('INSERT INTO users (id, name, role, off, created) VALUES (?, ?, ?, ?, ?)').run(u.id, u.name, u.role, u.off ? 1 : 0, u.created);
        }
        for (const c of data.rows) {
          const cols = Object.keys(c).filter(k => k !== 'id').map(k => '@' + k);
          db.prepare('INSERT INTO customers (' + Object.keys(c).join(', ') + ') VALUES (' + cols.join(', ') + ')').run(c);
        }
        if (data.sales) for (const s of data.sales) db.prepare('INSERT INTO sales (id, customer_id, month, amount, product) VALUES (?, ?, ?, ?, ?)').run(s.id, s.customer_id, s.month, s.amount, s.product || '');
        if (data.projects) for (const p of data.projects) {
          const keys = Object.keys(p).filter(k => k !== 'id');
          db.prepare('INSERT INTO projects (' + keys.join(', ') + ') VALUES (' + keys.map(k => '@' + k).join(', ') + ')').run(p);
        }
        if (data.targets) for (const t of data.targets) db.prepare('INSERT OR REPLACE INTO targets (fy, person, total, products) VALUES (?, ?, ?, ?)').run(t.fy, t.person, t.total, JSON.stringify(t.products || {}));
        if (data.settings) for (const s of data.settings) db.prepare('INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)').run(s.key, s.value);
      });
      tx();
      return json(res, { ok: true });
    }

    if (url.pathname === '/api/users' && req.method === 'GET') {
      if (!adm) return err(res, 'Admin only');
      const users = db.prepare('SELECT id, name, role, off, created FROM users').all();
      return json(res, { ok: true, users });
    }

    if (url.pathname === '/api/adduser' && req.method === 'POST') {
      if (!adm) return err(res, 'Admin only');
      let body;
      try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
      const id = String(body.id || '').trim().toLowerCase();
      const role = body.role === 'admin' ? 'admin' : 'employee';
      let name = String(body.name || '').trim();
      if (!id || !body.pw || !name) return err(res, 'Name, login ID and password are all required');
      if (!/^[a-z0-9._-]{3,30}$/.test(id)) return err(res, 'Login ID must be 3 to 30 characters: letters, numbers, dot, dash or underscore');
      if (String(body.pw).length < 6) return err(res, 'Password must be at least 6 characters');
      if (db.prepare('SELECT id FROM users WHERE id = ?').get(id)) return err(res, 'This login ID already exists');
      if (role === 'employee') { name = name.toUpperCase(); if (db.prepare('SELECT id FROM users WHERE role = ? AND name = ?').get('employee', name)) return err(res, 'A marketing person with this name already has a login'); }
      const salt = crypto.randomBytes(8).toString('hex');
      const hash = hashPassword(body.pw, salt);
      db.prepare('INSERT INTO users (id, name, role, salt, hash, created) VALUES (?, ?, ?, ?, ?, ?)').run(id, name, role, salt, hash, Date.now());
      return json(res, { ok: true });
    }

    if (url.pathname === '/api/edituser' && req.method === 'POST') {
      if (!adm) return err(res, 'Admin only');
      let body;
      try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
      const user = db.prepare('SELECT * FROM users WHERE id = ?').get(body.id);
      if (!user) return err(res, 'User not found');
      const nrole = body.role === undefined ? user.role : (body.role === 'admin' ? 'admin' : 'employee');
      const noff = body.off === undefined ? !!user.off : !!body.off;
      if (user.id === currentUser.id && (nrole !== 'admin' || noff)) return err(res, 'You cannot change your own role or disable your own login');
      if (user.role === 'admin' && (nrole !== 'admin' || noff) && db.prepare("SELECT count(*) as c FROM users WHERE role = 'admin' AND off = 0").get().c <= 1) return err(res, 'At least one active administrator is required');
      let nname = body.name === undefined ? user.name : String(body.name).trim();
      if (!nname) return err(res, 'Name is required');
      if (nrole === 'employee') nname = nname.toUpperCase();
      if (nrole === 'employee' && db.prepare('SELECT id FROM users WHERE role = ? AND name = ? AND id != ?').get('employee', nname, body.id)) return err(res, 'A marketing person with this name already exists');
      if (nname !== user.name && user.role === 'employee') {
        db.prepare('UPDATE customers SET person = ? WHERE person = ?').run(nname, user.name);
        db.prepare('UPDATE projects SET person = ? WHERE person = ?').run(nname, user.name);
      }
      db.prepare('UPDATE users SET name = ?, role = ?, off = ? WHERE id = ?').run(nname, nrole, noff ? 1 : 0, body.id);
      return json(res, { ok: true });
    }

    if (url.pathname === '/api/setpw' && req.method === 'POST') {
      let body;
      try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
      const user = db.prepare('SELECT * FROM users WHERE id = ?').get(body.id);
      if (!user || (!adm && user.id !== currentUser.id)) return err(res, 'Not allowed');
      if (String(body.pw || '').length < 6) return err(res, 'Password must be at least 6 characters');
      const salt = crypto.randomBytes(8).toString('hex');
      const hash = hashPassword(body.pw, salt);
      db.prepare('UPDATE users SET salt = ?, hash = ? WHERE id = ?').run(salt, hash, body.id);
      return json(res, { ok: true });
    }

    if (url.pathname === '/api/deluser' && req.method === 'POST') {
      if (!adm) return err(res, 'Admin only');
      let body;
      try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
      const user = db.prepare('SELECT * FROM users WHERE id = ?').get(body.id);
      if (!user) return err(res, 'User not found');
      if (user.id === currentUser.id) return err(res, 'You cannot remove your own login');
      if (user.role === 'admin' && db.prepare("SELECT count(*) as c FROM users WHERE role = 'admin' AND off = 0").get().c <= 1) return err(res, 'At least one active administrator is required');
      db.prepare('DELETE FROM users WHERE id = ?').run(body.id);
      return json(res, { ok: true });
    }

    return err(res, 'Not found');
  });

  // Serve static files and index.html
  const staticDir = path.join(__dirname, 'public');
  if (fs.existsSync(staticDir)) {
    server.on('request', (req, res) => {
      if (req.method !== 'GET') return;
      const u = new URL(req.url, 'http://' + req.headers.host);
      let filePath = path.join(staticDir, decodeURIComponent(u.pathname));
      if (filePath.endsWith('/')) filePath += 'index.html';
      if (!filePath.startsWith(staticDir)) { res.writeHead(403); res.end(); return; }
      if (fs.existsSync(filePath) && fs.statSync(filePath).isFile()) {
        const ext = path.extname(filePath);
        const types = { '.html': 'text/html', '.css': 'text/css', '.js': 'application/javascript', '.json': 'application/json', '.png': 'image/png', '.ico': 'image/x-icon', '.svg': 'image/svg+xml', '.woff': 'font/woff', '.woff2': 'font/woff2', '.ttf': 'font/ttf', '.eot': 'application/vnd.ms-fontobject', '.map': 'application/json' };
        res.writeHead(200, { 'Content-Type': types[ext] || 'application/octet-stream', 'Access-Control-Allow-Origin': '*' });
        fs.createReadStream(filePath).pipe(res);
      }
    });
  }

  server.listen(PORT, '0.0.0.0', () => {
    console.log('CRM Server running on port ' + PORT);
    console.log('Admin login: admin / admin123');
    console.log('Data: ' + (DATABASE_URL ? 'External database' : path.join(__dirname, 'data', 'crm.sqlite')));
  });
  return server;
}

createServer();
