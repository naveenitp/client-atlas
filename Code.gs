// Client estate backend. Paste into the workbook: Extensions > Apps Script.
// Script properties (Project Settings): VIEW_TOKEN and EDIT_TOKEN, two different long random strings.
// It merges several tabs into one row per client, using the "Clients" tab as the master list.
// Only the tabs listed in SOURCES are ever read, so tabs like "BMS info" (keys, IPs, emails) stay private.

const SOURCES = [
  {tab:'Clients', headerRow:1, name:'Client', fields:{
    'Category':'Category','Current patch':'Current Patch Version','Updated patch':'Updated Patch Version',
    'V2 upgrade date':'Updated Date','MySQL':'Mysql Version','Created':'Created Date','Remarks':'Remarks'}},
  {tab:'CAS Data', headerRow:1, name:'Client Name', fields:{
    'CAS':'CAS','Payment gateway':'Payment Gateway','Last reconciliation':'Last Reconciliation Date'}},
  {tab:'Hard Disk Types', headerRow:1, name:'Client', fields:{
    'Disk type':'Hard Disk Type','Disk total':'Total Hard disk space','Disk free':'Free hard disk space','RAM':'Total Ram'}},
  {tab:'Client Base', headerRow:2, name:'Client Name', fields:{
    'LCO count':'LCO Count','Agent':'Agent Name'}},
  {tab:'Clients 060226', headerRow:1, name:'Client Name', fields:{
    'Case owner':'Case Owner','Senior owner':'Sr. Case owner'}},
  {tab:'V2 Pending Clients Remarks', headerRow:1, name:'Client', fields:{
    'Migration remarks':'Remarks','Waiting for':'Waiting for','Tentative upgrade':'Tentative upgrade date'}},
  {tab:'V2 feedback', headerRow:1, name:'Name', fields:{'V2 feedback':'Feedback'}},
  {tab:'Invoice Format', headerRow:1, name:'Client', fields:{'Invoice format':'Invoice Format','CAF creation':'CAF no creation'}}
];
const FIRST = ['Client','Category','Status','SMS usage','Current patch','Updated patch','CAS','Payment gateway','Stack']; // table columns, in order
const MULTI = ['CAS','Payment gateway'];   // comma-separated lists, shown as one chip per item
const NUMERIC = ['LCO count'];
const READONLY = ['Stack','Status','SMS usage'];
// Names that differ between tabs. Left side = spelling in another tab, right side = name in the Clients tab.
const ALIASES = {
  'Yes Digital':'Yes Digital Solutions LLP','Khemundi Digital':'Khemundi Digital Network','Jai SD':'Jai SD Networks',
  'Amma Cables':'Amma Cable','Sai City Cable Ailapoor':'Sai Citi Cable Network(Ailapoor)',
  'Rockline Telecommunication Pvt Ltd (RTPL)':'Rockline Telecommunication',
  'Sai Vision Cable Network (Pune)':'Sai Vision Cable Network',
  'Thamizhaga Cable TV Communication Pvt Ltd':'Thamizhaga Cable TV Communication Pvt Ltd (TCCL)',
  'ACT':'ACT-GTPL','ACT/GTPL':'ACT-GTPL','Sri Venkateswara Cable Network':'Sri Venkateswara Cable Network (Muddanur)'
};

function norm(s) {
  return String(s || '').toLowerCase().replace(/&/g, ' and ').replace(/[^a-z0-9]+/g, ' ')
    .replace(/\b(pvt|ltd|private|limited|llp|the)\b/g, ' ').replace(/\s+/g, '');
}
const ALIAS_N = (function () { const o = {}; for (const k in ALIASES) o[norm(k)] = norm(ALIASES[k]); return o; })();
function key(s) { const n = norm(s); return ALIAS_N[n] || n; }

function clean(v, f) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  v = String(v == null ? '' : v).trim();
  if (/^(na|n\/a|#n\/a|#ref!|false|true|null)$/i.test(v)) return '';
  if (NUMERIC.indexOf(f) >= 0) { const n = v.replace(/,/g, ''); return /^\d+(\.\d+)?$/.test(n) ? n : ''; }
  if (MULTI.indexOf(f) >= 0) return Array.from(new Set(v.split(/\s*,\s*/).filter(Boolean))).join(', ');
  return v;
}

function readSource(ss, src) {
  const sh = ss.getSheetByName(src.tab);
  if (!sh) return null;
  const vals = sh.getDataRange().getValues();
  const hdr = (vals[src.headerRow - 1] || []).map(h => String(h).trim());
  return {sh: sh, vals: vals, hdr: hdr, nameIdx: hdr.indexOf(src.name), headerRow: src.headerRow};
}
function nextRow(S) { // first empty row below the last client name (ignores side tables)
  let last = S.headerRow;
  for (let r = S.headerRow; r < S.vals.length; r++) if (String(S.vals[r][S.nameIdx]).trim()) last = r + 1;
  return last + 1;
}

function build(ss) {
  const M = readSource(ss, SOURCES[0]);
  const clients = [], byKey = {}, health = {};
  // Strikethrough on the client name in the Clients tab marks a deactivated client.
  const pIdx = M.hdr.indexOf('Updated Patch Version');   // NA here means the client is not using SMS
  const lines = M.vals.length > M.headerRow ? M.sh.getRange(M.headerRow + 1, M.nameIdx + 1, M.vals.length - M.headerRow, 1).getFontLines() : [];
  for (let r = M.headerRow; r < M.vals.length; r++) {
    const name = String(M.vals[r][M.nameIdx]).trim();
    if (!name) continue;
    const c = {_row: r + 1, Client: name, _struck: /line-through/.test(String((lines[r - M.headerRow] || [''])[0])),
               _na: pIdx >= 0 && /^n\/?a$/i.test(String(M.vals[r][pIdx]).trim())};
    clients.push(c);
    if (!byKey[key(name)]) byKey[key(name)] = c;
  }
  SOURCES.forEach(src => {
    const S = readSource(ss, src);
    if (!S) { health[src.tab] = ['(tab not found)']; return; }
    const missing = [];
    for (let r = src.headerRow; r < S.vals.length; r++) {
      const nm = String(S.vals[r][S.nameIdx] || '').trim();
      if (!nm || /^(total|grand total|count|sno)/i.test(nm) || /^\d+$/.test(nm)) continue;
      const c = byKey[key(nm)];
      if (!c) { if (src.tab !== SOURCES[0].tab) missing.push(nm); continue; }
      for (const f in src.fields) {
        const i = S.hdr.indexOf(src.fields[f]);
        if (i < 0 || (c[f] !== undefined && c[f] !== '')) continue;
        c[f] = clean(S.vals[r][i], f);
      }
    }
    if (missing.length) health[src.tab] = Array.from(new Set(missing));
  });
  let headers = FIRST.slice();
  SOURCES.forEach(s => Object.keys(s.fields).forEach(f => { if (headers.indexOf(f) < 0) headers.push(f); }));
  clients.forEach(c => {
    c.Status = (c._struck || !c['Updated patch']) ? 'Deactive' : 'Active';   // crossed out, or no updated patch version
    delete c._struck;
    c['SMS usage'] = c._na ? 'Not Using' : (c['Updated patch'] ? 'Using' : '');
    delete c._na;
    c.Stack = (c['Updated patch'] === 'V2' || c['Current patch'] === 'V2' || /^8/.test(c['MySQL'] || '')) ? 'V2' : 'V1';
    headers.forEach(h => { if (c[h] === undefined) c[h] = ''; });
  });
  return {headers: headers, rows: clients, readonly: READONLY, multi: MULTI, health: health};
}

function writeBack(ss, masterRow, values) {
  const M = readSource(ss, SOURCES[0]);
  const name = String(M.vals[masterRow - 1][M.nameIdx]).trim();
  SOURCES.forEach(src => {
    const fields = Object.keys(src.fields).filter(f => f in values);
    if (!fields.length) return;
    const S = readSource(ss, src);
    if (!S) return;
    let row = -1;
    for (let r = src.headerRow; r < S.vals.length; r++) if (key(S.vals[r][S.nameIdx]) === key(name)) { row = r + 1; break; }
    if (row < 0) {
      if (fields.every(f => values[f] === '')) return;      // nothing to store, don't create an empty row
      row = nextRow(S);
      S.sh.getRange(row, S.nameIdx + 1).setValue(name);
    }
    fields.forEach(f => {
      const ci = S.hdr.indexOf(src.fields[f]);
      if (ci >= 0) S.sh.getRange(row, ci + 1).setValue(values[f]);
    });
  });
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const props = PropertiesService.getScriptProperties();
    const canEdit = !!req.token && req.token === props.getProperty('EDIT_TOKEN');
    const canView = canEdit || (!!req.token && req.token === props.getProperty('VIEW_TOKEN'));
    if (!canView) return out({error: 'Invalid access token'});
    const ss = SpreadsheetApp.getActive();
    if (req.action !== 'read') {
      if (!canEdit) return out({error: 'This token is view only'});
      const lock = LockService.getScriptLock();
      lock.waitLock(10000);
      try {
        if (req.action === 'update') {
          writeBack(ss, Number(req.row), req.values || {});
        } else if (req.action === 'add') {
          const name = String((req.values || {}).Client || '').trim();
          if (!name) return out({error: 'Client name is required'});
          const M = readSource(ss, SOURCES[0]);
          const row = nextRow(M);
          M.sh.getRange(row, M.nameIdx + 1).setValue(name);
          writeBack(ss, row, req.values);
        } else {
          return out({error: 'Unknown action'});
        }
        SpreadsheetApp.flush();
      } finally { lock.releaseLock(); }
    }
    const data = build(ss);
    data.canEdit = canEdit;
    return out(data);
  } catch (err) {
    return out({error: String(err)});
  }
}
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
