const http = require('http');
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const { PORT = 3000 } = process.env;

const DATA_FILE = path.join(__dirname, 'data', 'crm.json');
const DIR = path.join(__dirname, 'data');

function ensureDir() {
  if (!fs.existsSync(DIR)) fs.mkdirSync(DIR, { recursive: true });
}

function loadData() {
  ensureDir();
  if (!fs.existsSync(DATA_FILE)) {
    const initial = { users: [], customers: [], sales: [], projects: [], targets: [], settings: { mapsKey: '' }, seq: 1 };
    fs.writeFileSync(DATA_FILE, JSON.stringify(initial));
    return initial;
  }
  try {
    return JSON.parse(fs.readFileSync(DATA_FILE, 'utf8'));
  } catch {
    const initial = { users: [], customers: [], sales: [], projects: [], targets: [], settings: { mapsKey: '' }, seq: 1 };
    fs.writeFileSync(DATA_FILE, JSON.stringify(initial));
    return initial;
  }
}

function saveData(data) {
  ensureDir();
  fs.writeFileSync(DATA_FILE, JSON.stringify(data));
}

function hashPassword(pw, salt) {
  return crypto.createHash('sha256').update(pw + salt).digest('hex');
}

function json(res, obj) {
  res.writeHead(200, { 'Content-Type': 'application/json', 'Access-Control-Allow-Origin': '*' });
  res.end(JSON.stringify(obj));
}

function err(res, msg) { json(res, { ok: false, error: msg }); }

function getToken(req) {
  const auth = req.headers.authorization || '';
  return auth.replace('Bearer ', '').trim();
}

function getUser(data, token) {
  return data.users.find(u => u.id === token);
}

function body(reader) {
  return new Promise((resolve, reject) => {
    let d = '';
    reader.on('data', c => d += c);
    reader.on('end', () => { try { resolve(JSON.parse(d)); } catch (e) { reject(e); } });
    reader.on('error', reject);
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
  t = t.replace(/\b(ELE|ELC)\b\.?/g, 'ELECTRICAL').replace(/\b(ELECTRIC|ELECTRICAL|ELCTRIC|ELECTRCAL)\b/g, 'ELECTRICAL').replace(/\bTAXTILE\b/g, 'TEXTILE').replace(/\bDYING\b/g, 'DYEING').replace(/\b(CONRACTOR|CONTRACTR|CONTRCTOR)\b/g, 'CONTRACTOR').replace(/\bINDRUSTIAL\b/g, 'INDUSTRIAL');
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

  const existing = data.customers.filter(c => c.person === person);
  const used = new Set();
  const rows = [];
  let skipped = 0, extra = 0, prev = null;
  const salesMap = {};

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
    mon.forEach(([k, i]) => { const n = parseNum(v[i]); if (n) { salesMap[k] = (salesMap[k] || 0) + n; } });
    raw.remark = rem.filter(Boolean).join(' | ');
    const existingRow = existing.find(x => !used.has(x.id) && ((raw.code && x.code === raw.code) || x.name.toUpperCase() === raw.name.toUpperCase()));
    if (existingRow) {
      used.add(existingRow.id);
      const extraKeys = ['phone2','pmob','land','remark','group','branch','gaddr','glink','lat','lng','left','leftdate','shiftco','shiftcity','shiftdesig','shiftphone','shiftnote','shiftdate'];
      extraKeys.forEach(k => { if (!raw[k] && existingRow[k]) raw[k] = existingRow[k]; });
      raw.id = existingRow.id;
      if (existingRow.created) raw.created = existingRow.created;
    } else {
      raw.id = data.seq++;
    }
    rows.push(raw);
  });

  const result = { ok: true, person, count: rows.length, skipped, extra, login: null, pw: null };
  const id = person.toLowerCase().replace(/[^a-z0-9]/g, '');
  if (id && !data.users.some(u => u.id === id)) {
    const salt = crypto.randomBytes(8).toString('hex');
    const hash = hashPassword('1234', salt);
    data.users.push({ id, name: person.toUpperCase(), role: 'employee', salt, hash, off: 0, created: Date.now() });
    result.login = id;
    result.pw = '1234';
  }

  for (const r of rows) {
    const idx = data.customers.findIndex(c => c.id === r.id);
    if (idx >= 0) {
      data.customers[idx] = { ...data.customers[idx], ...r };
    } else {
      data.customers.push({ ...r, created: Date.now() });
    }
  }

  for (const [k, v] of Object.entries(salesMap)) {
    const existingSale = data.sales.find(s => s.customer_person === person && s.month === k && !s.product);
    if (existingSale) { existingSale.amount = v; }
    else { data.sales.push({ id: data.sales.length + 1, customer_id: 0, customer_person: person, month: k, amount: v, product: '' }); }
  }

  saveData(data);
  return result;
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

function serveStatic() {
  const htmlPath = path.join(__dirname, 'public', 'index.html');
  if (!fs.existsSync(htmlPath)) return null;
  return fs.readFileSync(htmlPath, 'utf8');
}

const server = http.createServer(async (req, res) => {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'GET, POST, PUT, DELETE, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type, Authorization');
  if (req.method === 'OPTIONS') { res.writeHead(200); res.end(); return; }

  const url = new URL(req.url, 'http://' + req.headers.host);
  const data = loadData();
  const token = getToken(req);
  let currentUser = token ? getUser(data, token) : null;
  if (currentUser && currentUser.off) currentUser = null;

  if (url.pathname === '/' || url.pathname === '') {
    const html = serveStatic();
    if (html) { res.writeHead(200, { 'Content-Type': 'text/html' }); res.end(html); return; }
    res.writeHead(200); res.end('CRM Server Running'); return;
  }

  if (url.pathname === '/api/login' && req.method === 'POST') {
    let body;
    try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
    const id = String(body.user || '').trim().toLowerCase();
    const pass = String(body.pass || '');
    const user = data.users.find(u => u.id === id);
    if (!user) return err(res, 'Incorrect ID or password');
    if (user.off) return err(res, 'This login is disabled.');
    const h = hashPassword(pass, user.salt);
    if (h !== user.hash) return err(res, 'Incorrect ID or password');
    return json(res, { ok: true, token: user.id, role: user.role, name: user.name, id: user.id });
  }

  if (!currentUser) return err(res, 'Unauthorized');

  const adm = currentUser.role === 'admin';

  if (url.pathname === '/api/data' && req.method === 'GET') {
    const people = adm
      ? [...new Set([...data.users.filter(u => u.role === 'employee').map(u => u.name), ...data.customers.map(c => c.person)])]
      : [currentUser.name];
    const mo = [...new Set(data.sales.map(s => s.month))].sort();
    const result = people.map(p => ({
      name: p,
      months: mo,
      rows: data.customers.filter(c => c.person === p).map(c => {
        const sales = data.sales.filter(s => s.customer_id === c.id);
        const m = {};
        sales.forEach(s => { if (s.amount) m[s.month] = s.amount; });
        return { ...c, m, s: mo.map(k => m[k] || 0) };
      })
    }));
    return json(res, { ok: true, data: result });
  }

  if (url.pathname === '/api/add' && req.method === 'POST') {
    let body;
    try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
    const d = body.data || {};
    if (!String(d.name || '').trim()) return err(res, 'Customer name is required');
    const row = { id: data.seq++, person: adm ? (body.person || currentUser.name) : currentUser.name, m: {}, created: Date.now() };
    KEYS.forEach(k => row[k] = String(d[k] == null ? '' : d[k]).trim());
    data.customers.push(row);
    saveData(data);
    return json(res, { ok: true, id: row.id });
  }

  if (url.pathname === '/api/edit' && req.method === 'POST') {
    let body;
    try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
    const idx = data.customers.findIndex(c => c.id === body.id);
    if (idx < 0) return err(res, 'Not found');
    const customer = data.customers[idx];
    if (!adm && customer.person !== currentUser.name) return err(res, 'Not allowed');
    const d = body.data || {};
    for (const [k, v] of Object.entries(d)) { if (KEYS.includes(k)) data.customers[idx][k] = String(v).trim(); }
    if (body.person && adm) data.customers[idx].person = body.person;
    saveData(data);
    return json(res, { ok: true });
  }

  if (url.pathname === '/api/del' && req.method === 'POST') {
    let body;
    try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
    const idx = data.customers.findIndex(c => c.id === body.id);
    if (idx < 0) return err(res, 'Not found');
    if (!adm && data.customers[idx].person !== currentUser.name) return err(res, 'Not allowed');
    data.sales = data.sales.filter(s => s.customer_id !== body.id);
    data.customers.splice(idx, 1);
    saveData(data);
    return json(res, { ok: true });
  }

  if (url.pathname === '/api/sale' && req.method === 'POST') {
    let body;
    try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
    const idx = data.customers.findIndex(c => c.id === body.id);
    if (idx < 0) return err(res, 'Not found');
    if (!adm && data.customers[idx].person !== currentUser.name) return err(res, 'Not allowed');
    const n = Number(body.amount);
    if (String(body.month) > new Date().toISOString().slice(0, 7)) return err(res, 'Future months not allowed');
    if (!/^\d{4}-\d\d$/.test(body.month) || isNaN(n)) return err(res, 'Invalid month or amount');
    const product = body.product || '';
    if (product) {
      data.sales.push({ id: data.sales.length + 1, customer_id: body.id, customer_person: data.customers[idx].person, month: body.month, amount: n, product });
    } else if (n) {
      const existing = data.sales.find(s => s.customer_id === body.id && s.month === body.month && !s.product);
      if (existing) { existing.amount = n; }
      else { data.sales.push({ id: data.sales.length + 1, customer_id: body.id, customer_person: data.customers[idx].person, month: body.month, amount: n, product: '' }); }
    } else {
      data.sales = data.sales.filter(s => !(s.customer_id === body.id && s.month === body.month && s.product === (product || '')));
    }
    saveData(data);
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
    const customers = person ? data.customers.filter(c => c.person === person) : data.customers;
    const mo = [...new Set(data.sales.map(s => s.month))].sort();
    const MN = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
    const mName = k => MN[+k.slice(5) - 1] + " '" + k.slice(2, 4);
    const rows = customers.map((c, i) => {
      const sales = data.sales.filter(s => s.customer_id === c.id);
      const m = {};
      sales.forEach(s => { if (s.amount) m[s.month] = s.amount; });
      return [i+1, c.segment, c.code, c.name, c.contact, c.desig, c.phone, c.status, c.email, c.area, c.city, c.person, c.address, c.pin, c.phone2, c.pmob, c.land, c.remark, c.group, c.branch, c.gaddr, ...mo.map(k => m[k] || '')];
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
    data.targets.forEach(t => { if (!targets[t.fy]) targets[t.fy] = {}; targets[t.fy][t.person] = { total: t.total, products: JSON.parse(t.products || '{}') }; });
    return json(res, { ok: true, targets });
  }

  if (url.pathname === '/api/settarget' && req.method === 'POST') {
    if (!adm) return err(res, 'Admin only');
    let body;
    try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
    const idx = data.targets.findIndex(t => t.fy === body.fy && t.person === body.person);
    if (idx >= 0) { data.targets[idx].total = Number(body.total) || 0; data.targets[idx].products = JSON.stringify(body.products || {}); }
    else { data.targets.push({ fy: body.fy, person: body.person, total: Number(body.total) || 0, products: JSON.stringify(body.products || {}) }); }
    saveData(data);
    return json(res, { ok: true });
  }

  if (url.pathname === '/api/settings' && req.method === 'GET') {
    return json(res, { ok: true, mapsKey: (data.settings && data.settings.mapsKey) || '' });
  }

  if (url.pathname === '/api/setsettings' && req.method === 'POST') {
    if (!adm) return err(res, 'Admin only');
    let body;
    try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
    if (!data.settings) data.settings = {};
    data.settings.mapsKey = String(body.mapsKey || '').trim();
    saveData(data);
    return json(res, { ok: true });
  }

  if (url.pathname === '/api/projects' && req.method === 'GET') {
    const projects = data.projects.filter(p => adm || p.person === currentUser.name);
    return json(res, { ok: true, projects: projects.map(p => ({ ...p, items: JSON.parse(p.items || '[]'), exp: JSON.parse(p.exp || '[]'), log: JSON.parse(p.log || '[]') })) });
  }

  if (url.pathname === '/api/saveproject' && req.method === 'POST') {
    let body;
    try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
    const d = body.project || {};
    if (!String(d.title || '').trim()) return err(res, 'Project name is required');
    if (!String(d.company || '').trim()) return err(res, 'Company is required');
    const clean = d => ({ title: String(d.title || '').slice(0,200), company: String(d.company || '').slice(0,200), custId: d.custId ? Number(d.custId) : null, kind: String(d.kind || 'NEW').slice(0,10), stage: String(d.stage || 'Lead').slice(0,20), sector: String(d.sector || '').slice(0,60), city: String(d.city || '').slice(0,100), location: String(d.location || '').slice(0,400), glink: String(d.glink || '').slice(0,500), start: String(d.start || '').slice(0,10), end: String(d.end || '').slice(0,10), value: isFinite(+d.value) ? +d.value : 0, prob: Math.min(100, Math.max(0, isFinite(+d.prob) ? +d.prob : 0)), load: String(d.load || '').slice(0,40), voltage: String(d.voltage || '').slice(0,20), contact: String(d.contact || '').slice(0,100), mobile: String(d.mobile || '').slice(0,20), competitor: String(d.competitor || '').slice(0,200), nextAct: String(d.nextAct || '').slice(0,300), nextDate: String(d.nextDate || '').slice(0,10), notes: String(d.notes || '').slice(0,3000), items: JSON.stringify((Array.isArray(d.items) ? d.items : []).slice(0,300).map(i => ({ cat: String(i.cat || '').slice(0,40), desc: String(i.desc || '').slice(0,300), qty: isFinite(+i.qty) ? +i.qty : 0, unit: String(i.unit || '').slice(0,20), value: isFinite(+i.value) ? +i.value : 0, status: String(i.status || '').slice(0,20) }))), exp: JSON.stringify((Array.isArray(d.exp) ? d.exp : []).slice(0,100).map(i => ({ type: String(i.type || '').slice(0,40), location: String(i.location || '').slice(0,300), details: String(i.details || '').slice(0,1500), needs: String(i.needs || '').slice(0,1500), date: String(i.date || '').slice(0,10), value: isFinite(+i.value) ? +i.value : 0, status: String(i.status || '').slice(0,20) }))), log: JSON.stringify((Array.isArray(d.log) ? d.log : []).slice(0,500).map(i => ({ d: String(i.d || '').slice(0,10), text: String(i.text || '').slice(0,1500), by: String(i.by || '').slice(0,80) }))), updated: Date.now() });
    if (d.id) {
      const idx = data.projects.findIndex(p => p.id === d.id);
      if (idx < 0) return err(res, 'Not found');
      if (!adm && data.projects[idx].person !== currentUser.name) return err(res, 'Not allowed');
      Object.assign(data.projects[idx], clean(d), { person: adm ? (d.person || data.projects[idx].person) : data.projects[idx].person });
    } else {
      data.projects.push({ id: data.seq++, ...clean(d), person: adm ? (d.person || currentUser.name) : currentUser.name, created: Date.now() });
    }
    saveData(data);
    return json(res, { ok: true, id: d.id });
  }

  if (url.pathname === '/api/delproject' && req.method === 'POST') {
    let body;
    try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
    const idx = data.projects.findIndex(p => p.id === body.id);
    if (idx < 0) return err(res, 'Not found');
    if (!adm && data.projects[idx].person !== currentUser.name) return err(res, 'Not allowed');
    data.projects.splice(idx, 1);
    saveData(data);
    return json(res, { ok: true });
  }

  if (url.pathname === '/api/backup' && req.method === 'GET') {
    if (!adm) return err(res, 'Admin only');
    return json(res, { ok: true, json: JSON.stringify({ users: data.users, rows: data.customers, sales: data.sales, projects: data.projects, targets: data.targets, settings: data.settings }) });
  }

  if (url.pathname === '/api/restore' && req.method === 'POST') {
    if (!adm) return err(res, 'Admin only');
    let body;
    try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
    const backup = JSON.parse(body.json);
    if (!backup.users || !backup.rows) return err(res, 'Invalid backup file');
    data.users = backup.users;
    data.customers = backup.rows;
    data.sales = backup.sales || [];
    data.projects = backup.projects || [];
    data.targets = backup.targets || [];
    data.settings = backup.settings || data.settings;
    const maxId = data.customers.reduce((m, c) => Math.max(m, c.id || 0), 0);
    data.seq = maxId + 1;
    saveData(data);
    return json(res, { ok: true });
  }

  if (url.pathname === '/api/users' && req.method === 'GET') {
    if (!adm) return err(res, 'Admin only');
    return json(res, { ok: true, users: data.users.map(({ id, name, role, off, created }) => ({ id, name, role, off: !!off, created })) });
  }

  if (url.pathname === '/api/adduser' && req.method === 'POST') {
    if (!adm) return err(res, 'Admin only');
    let body;
    try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
    const id = String(body.id || '').trim().toLowerCase();
    const role = body.role === 'admin' ? 'admin' : 'employee';
    let name = String(body.name || '').trim();
    if (!id || !body.pw || !name) return err(res, 'Name, login ID and password are all required');
    if (!/^[a-z0-9._-]{3,30}$/.test(id)) return err(res, 'Login ID must be 3 to 30 characters');
    if (String(body.pw).length < 6) return err(res, 'Password must be at least 6 characters');
    if (data.users.some(u => u.id === id)) return err(res, 'This login ID already exists');
    if (role === 'employee') { name = name.toUpperCase(); if (data.users.some(u => u.role === 'employee' && u.name === name)) return err(res, 'A marketing person with this name already has a login'); }
    const salt = crypto.randomBytes(8).toString('hex');
    const hash = hashPassword(body.pw, salt);
    data.users.push({ id, name, role, salt, hash, off: 0, created: Date.now() });
    saveData(data);
    return json(res, { ok: true });
  }

  if (url.pathname === '/api/edituser' && req.method === 'POST') {
    if (!adm) return err(res, 'Admin only');
    let body;
    try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
    const idx = data.users.findIndex(u => u.id === body.id);
    if (idx < 0) return err(res, 'User not found');
    const nrole = body.role === undefined ? data.users[idx].role : (body.role === 'admin' ? 'admin' : 'employee');
    const noff = body.off === undefined ? !!data.users[idx].off : !!body.off;
    if (data.users[idx].id === currentUser.id && (nrole !== 'admin' || noff)) return err(res, 'You cannot change your own role or disable your own login');
    if (data.users[idx].role === 'admin' && (nrole !== 'admin' || noff) && data.users.filter(u => u.role === 'admin' && !u.off).length <= 1) return err(res, 'At least one active administrator is required');
    let nname = body.name === undefined ? data.users[idx].name : String(body.name).trim();
    if (!nname) return err(res, 'Name is required');
    if (nrole === 'employee') nname = nname.toUpperCase();
    if (nrole === 'employee' && data.users.some(u => u.id !== body.id && u.role === 'employee' && u.name === nname)) return err(res, 'A marketing person with this name already exists');
    if (nname !== data.users[idx].name && data.users[idx].role === 'employee') {
      const oldName = data.users[idx].name;
      data.customers.forEach(c => { if (c.person === oldName) c.person = nname; });
      data.projects.forEach(p => { if (p.person === oldName) p.person = nname; });
    }
    data.users[idx].name = nname;
    data.users[idx].role = nrole;
    data.users[idx].off = noff ? 1 : 0;
    saveData(data);
    return json(res, { ok: true });
  }

  if (url.pathname === '/api/setpw' && req.method === 'POST') {
    let body;
    try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
    const idx = data.users.findIndex(u => u.id === body.id);
    if (idx < 0) return err(res, 'User not found');
    if (!adm && data.users[idx].id !== currentUser.id) return err(res, 'Not allowed');
    if (String(body.pw || '').length < 6) return err(res, 'Password must be at least 6 characters');
    const salt = crypto.randomBytes(8).toString('hex');
    data.users[idx].salt = salt;
    data.users[idx].hash = hashPassword(body.pw, salt);
    saveData(data);
    return json(res, { ok: true });
  }

  if (url.pathname === '/api/deluser' && req.method === 'POST') {
    if (!adm) return err(res, 'Admin only');
    let body;
    try { body = await body(req); } catch (e) { return err(res, 'Invalid JSON'); }
    const idx = data.users.findIndex(u => u.id === body.id);
    if (idx < 0) return err(res, 'User not found');
    if (data.users[idx].id === currentUser.id) return err(res, 'You cannot remove your own login');
    if (data.users[idx].role === 'admin' && data.users.filter(u => u.role === 'admin' && !u.off).length <= 1) return err(res, 'At least one active administrator is required');
    data.users.splice(idx, 1);
    saveData(data);
    return json(res, { ok: true });
  }

  if (url.pathname === '/api/health' && req.method === 'GET') {
    return json(res, { ok: true, status: 'healthy', customers: data.customers.length, users: data.users.length });
  }

  err(res, 'Not found');
});
  // Create default admin user
  if (!data.users.some(u => u.id === 'admin')) {
    const salt = crypto.randomBytes(8).toString('hex');
    const hash = hashPassword('admin123', salt);
    data.users.push({ id: 'admin', name: 'ADMIN', role: 'admin', salt, hash, off: 0, created: Date.now() });
    saveData(data);
    console.log('Default admin user created: admin / admin123');
  }
server.listen(PORT, '0.0.0.0', () => {
  console.log('CRM Server running on port ' + PORT);
  console.log('Admin login: admin / admin123');
  console.log('Data file: ' + DATA_FILE);
});
