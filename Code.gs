/**
 * Reagent Ledger — Apps Script backend
 * Sheets used (auto-created on first run):
 *   Reagents, Logs, Locations, Categories, Members, Maps, MapPins
 */

// Webアプリ経由のアクセスでは「アクティブなスプレッドシート」が存在しないため、
// IDを直接指定します。スプレッドシートのURLの /d/ と /edit の間の文字列を貼り付けてください。
// Web apps have no "active spreadsheet", so we open it explicitly by ID.
// Paste the ID found between /d/ and /edit in your spreadsheet's URL.
const SPREADSHEET_ID = 'ここにスプレッドシートIDを貼り付け / PASTE_YOUR_SPREADSHEET_ID_HERE';
const SS = SpreadsheetApp.openById(SPREADSHEET_ID);

const REAGENTS_SHEET = 'Reagents';
const LOGS_SHEET = 'Logs';
const LOCATIONS_SHEET = 'Locations';
const CATEGORIES_SHEET = 'Categories';
const MEMBERS_SHEET = 'Members';
const ADMINS_SHEET = 'Admins';
const MAPS_SHEET = 'Maps';
const PINS_SHEET = 'MapPins';
const MAP_IMAGES_SHEET = 'MapImages';
const MAP_CHUNK_SIZE = 40000; // stay safely under the 50,000 char/cell limit

const REAGENT_HEADERS = ['ID','NameEN','NameJA','Abbr','CAS','Catalog','Lot','Supplier',
  'Category','DangerClass','Building','Room','Place','StorageTemp','ReceivedDate','ExpiryDate',
  'InitialAmount','CurrentAmount','Unit','Registrant','Serial','DrugSerial','Done','Note','CreatedAt'];

const LOG_HEADERS = ['LogID','ReagentID','Date','User','Amount','RemainingAfter','Note','Timestamp'];

// ---------- web app entry point ----------
function doGet(e){
  ensureSheets_();
  const email = (Session.getActiveUser().getEmail() || '').toLowerCase();
  if(!isAllowedMember_(email)){
    return HtmlService.createHtmlOutput(
      '<div style="font-family:sans-serif;max-width:480px;margin:60px auto;text-align:center;color:#1B2430;">' +
      '<h2>アクセス権がありません<br>Access denied</h2>' +
      '<p>このアプリは研究室メンバーのみ利用できます。アクセスが必要な場合は管理者に連絡してください。<br>' +
      'This app is restricted to lab members. Contact the administrator if you need access.</p>' +
      '<p style="color:#888;font-size:12px;">' + escHtml_(email || '(unknown)') + '</p></div>'
    ).setTitle('Access denied');
  }
  const tmpl = HtmlService.createTemplateFromFile('Index');
  tmpl.initialId = (e && e.parameter && e.parameter.id) ? String(e.parameter.id) : '';
  let webAppUrl = '';
  try { webAppUrl = ScriptApp.getService().getUrl(); } catch(err) { webAppUrl = ''; }
  tmpl.webAppUrl = webAppUrl;
  return tmpl.evaluate()
    .setTitle('Reagent Ledger 薬品管理')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function escHtml_(s){
  return String(s||'').replace(/[&<>"']/g, c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
}

function isAllowedMember_(email){
  if(!email) return false;
  const sh = SS.getSheetByName(MEMBERS_SHEET);
  const data = sh.getDataRange().getValues();
  data.shift();
  return data.some(r => String(r[0] || '').trim().toLowerCase() === email);
}

function isAllowedAdmin_(email){
  if(!email) return false;
  const sh = SS.getSheetByName(ADMINS_SHEET);
  const data = sh.getDataRange().getValues();
  data.shift();
  return data.some(r => String(r[0] || '').trim().toLowerCase() === email);
}

// Throws if the *accessing* user isn't an admin. Call this at the top of every
// settings-mutating function so hiding the Settings tab in the UI isn't the
// only thing standing between a regular member and these operations.
function requireAdmin_(){
  let email = '';
  try { email = (Session.getActiveUser().getEmail() || '').toLowerCase(); } catch(e) { email = ''; }
  if(!isAllowedAdmin_(email)){
    throw new Error('この操作には管理者権限が必要です。 / Admin access is required for this action.');
  }
}

// ---------- sheet bootstrap ----------
function getSheet_(name, headers){
  let sh = SS.getSheetByName(name);
  if(!sh){
    sh = SS.insertSheet(name);
    sh.appendRow(headers);
    sh.setFrozenRows(1);
    sh.getRange(1,1,1,headers.length).setFontWeight('bold');
  }
  return sh;
}

function ensureSheets_(){
  getSheet_(REAGENTS_SHEET, REAGENT_HEADERS);
  getSheet_(LOGS_SHEET, LOG_HEADERS);

  const loc = getSheet_(LOCATIONS_SHEET, ['Type','Value']);
  if(loc.getLastRow() < 2){
    const seed = [
      ['Building','Institute'],['Building','Building 1'],
      ['Room','9304'],['Room','1406'],['Room','1410'],
      ['Place','Chemical#1'],['Place','Chemical#2'],['Place','Chemical#3'],['Place','Chemical#4'],['Place','Chemical#5'],
      ['Place','Fridge#1(4℃)'],['Place','Fridge#2(-20℃)'],['Place','Fridge#3(4℃)'],['Place','Fridge#4(4℃)']
    ];
    seed.forEach(r => loc.appendRow(r));
  }

  const cat = getSheet_(CATEGORIES_SHEET, ['Code','LabelJA','LabelEN']);
  if(cat.getLastRow() < 2){
    const seed = [
      ['T','毒物','Toxic substance'],
      ['D','劇物','Deleterious substance'],
      ['K','危険物','Dangerous goods'],
      ['N','有害物質','Harmful substance'],
      ['M','麻薬','Narcotic'],
      ['S','向精神薬','Psychotropic'],
      ['AB','抗体','Antibody'],
      ['VR','ウイルス','Virus'],
      ['G','一般','General']
    ];
    seed.forEach(r => cat.appendRow(r));
  }

  const mem = getSheet_(MEMBERS_SHEET, ['Email']);
  if(mem.getLastRow() < 2){
    let owner = '';
    try { owner = Session.getEffectiveUser().getEmail(); } catch(e) { owner = ''; }
    if(owner) mem.appendRow([owner]);
  }

  const adm = getSheet_(ADMINS_SHEET, ['Email']);
  if(adm.getLastRow() < 2){
    let owner = '';
    try { owner = Session.getEffectiveUser().getEmail(); } catch(e) { owner = ''; }
    if(owner) adm.appendRow([owner]);
  }

  getSheet_(MAPS_SHEET, ['Building','Room','ImageUrl']);
  getSheet_(PINS_SHEET, ['Building','Room','Place','X','Y']);
  getSheet_(MAP_IMAGES_SHEET, ['Building','Room','ChunkIndex','Data']);
}

// ---------- helpers ----------
function fmtDate_(v){
  if(v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return v;
}
function rowToObj_(headers, row){
  const o = {};
  headers.forEach((h,i)=> o[h] = row[i]);
  return o;
}
function genId_(serial){
  return String(serial);
}

// ---------- read ----------
function getAllDataRaw_(){
  ensureSheets_();
  const sh = SS.getSheetByName(REAGENTS_SHEET);
  const data = sh.getDataRange().getValues();
  const headers = data.shift();
  const reagents = data.filter(r => r[0]).map(r => {
    const o = rowToObj_(headers, r);
    o.ReceivedDate = fmtDate_(o.ReceivedDate);
    o.ExpiryDate = fmtDate_(o.ExpiryDate);
    o.CreatedAt = fmtDate_(o.CreatedAt);
    return o;
  });

  const lsh = SS.getSheetByName(LOGS_SHEET);
  const ldata = lsh.getDataRange().getValues();
  const lheaders = ldata.shift();
  const logs = ldata.filter(r => r[0]).map(r => {
    const o = rowToObj_(lheaders, r);
    o.Date = fmtDate_(o.Date);
    return o;
  });
  reagents.forEach(r => {
    r.logs = logs.filter(l => String(l.ReagentID) === String(r.ID)).sort((a,b)=> (b.Timestamp||0) - (a.Timestamp||0));
  });

  const locsh = SS.getSheetByName(LOCATIONS_SHEET);
  const locdata = locsh.getDataRange().getValues();
  locdata.shift();
  const locations = { Building: [], Room: [], Place: [] };
  locdata.forEach(r => { if(r[0] && r[1] && locations[r[0]]) locations[r[0]].push(r[1]); });

  const catsh = SS.getSheetByName(CATEGORIES_SHEET);
  const catdata = catsh.getDataRange().getValues();
  catdata.shift();
  const categories = catdata.filter(r=>r[0]).map(r=>({ Code:r[0], LabelJA:r[1], LabelEN:r[2] }));

  const memsh = SS.getSheetByName(MEMBERS_SHEET);
  const memdata = memsh.getDataRange().getValues();
  memdata.shift();
  const members = memdata.filter(r=>r[0]).map(r=>r[0]);

  const admsh = SS.getSheetByName(ADMINS_SHEET);
  const admdata = admsh.getDataRange().getValues();
  admdata.shift();
  const admins = admdata.filter(r=>r[0]).map(r=>r[0]);

  let userEmail = '';
  try { userEmail = Session.getActiveUser().getEmail(); } catch(e) { userEmail = ''; }
  const isAdmin = isAllowedAdmin_((userEmail||'').toLowerCase());

  return { reagents, locations, categories, members, admins, userEmail, isAdmin };
}

// Public entry point called from the client. Returns a JSON STRING rather than
// a raw object — google.script.run can silently fail to deliver responses
// containing Date objects; stringifying sidesteps that serialization layer.
function getAllData(){
  return JSON.stringify(getAllDataRaw_());
}

// ---------- write: register ----------
function registerReagent(form){
  ensureSheets_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try{
    const sh = SS.getSheetByName(REAGENTS_SHEET);
    const data = sh.getDataRange().getValues();
    const headers = data.shift();
    const existing = data.filter(r => r[0]);

    const nameEn = (form.nameEn || '').trim();
    const amount = parseFloat(form.amount);
    const registrant = (form.registrant || '').trim();
    const building = form.building || '';
    const place = form.place || '';
    const category = (form.category || '').trim();
    if(!nameEn || isNaN(amount) || !registrant || !building || !place || !category){
      throw new Error('必須項目が未入力です。 / Required fields are missing.');
    }

    const abbr = (form.abbr || '').trim();
    const drugKey = (abbr || nameEn).trim().toLowerCase();

    const idIdxAll = headers.indexOf('ID');
    const abbrIdx = headers.indexOf('Abbr');
    const nameIdx = headers.indexOf('NameEN');
    const catIdx = headers.indexOf('Category');

    const categorySerial = existing.filter(r => String(r[catIdx]||'').toUpperCase() === category.toUpperCase()).length + 1;
    const drugSerial = existing.filter(r => {
      const k = (String(r[abbrIdx] || '').trim() || String(r[nameIdx] || '').trim()).toLowerCase();
      return k === drugKey;
    }).length + 1;

    // Global running number for the ID. Guard against collisions (e.g. a row was
    // deleted earlier) by bumping past any number that's already in use.
    const existingIds = new Set(existing.map(r => String(r[idIdxAll])));
    let nextNum = existing.length + 1;
    while(existingIds.has(String(nextNum))) nextNum++;
    const id = genId_(nextNum);
    const now = new Date();

    const rowMap = {
      ID: id, NameEN: nameEn, NameJA: (form.nameJa||'').trim(), Abbr: abbr,
      CAS: (form.cas||'').trim(), Catalog: (form.catalog||'').trim(), Lot: (form.lot||'').trim(),
      Supplier: (form.supplier||'').trim(),
      Category: category.toUpperCase(), DangerClass: form.dangerClass || '',
      Building: building, Room: form.room || '', Place: place, StorageTemp: form.storageTemp || '',
      ReceivedDate: form.receivedDate || '', ExpiryDate: form.expiryDate || '',
      InitialAmount: amount, CurrentAmount: amount, Unit: form.unit || '',
      Registrant: registrant, Serial: categorySerial, DrugSerial: drugSerial, Done: false,
      Note: (form.note||'').trim(), CreatedAt: now
    };
    const row = headers.map(h => rowMap[h] !== undefined ? rowMap[h] : '');
    sh.appendRow(row);
    const result = rowToObj_(headers, row);
    result.CreatedAt = fmtDate_(result.CreatedAt);
    result.logs = [];
    return JSON.stringify(result);
  } finally {
    lock.releaseLock();
  }
}

// ---------- write: usage ----------
// ---------- CAS lookup (PubChem, read-only, no admin/auth restriction) ----------
// Recursively searches a PubChem PUG-View record tree for the "GHS Classification" section.
function findGhsSection_(node){
  if(!node) return null;
  if(node.TOCHeading === 'GHS Classification') return node;
  if(node.Section){
    for(let i = 0; i < node.Section.length; i++){
      const found = findGhsSection_(node.Section[i]);
      if(found) return found;
    }
  }
  return null;
}

function extractGhs_(record){
  const section = findGhsSection_(record);
  if(!section || !section.Information) return null;
  const hazards = [];
  let signal = '';
  section.Information.forEach(info => {
    const strings = (info.Value && info.Value.StringWithMarkup) ? info.Value.StringWithMarkup.map(s => s.String).filter(Boolean) : [];
    if(info.Name === 'GHS Hazard Statements'){
      strings.forEach(s => { if(hazards.indexOf(s) === -1) hazards.push(s); });
    } else if(info.Name === 'Signal' && strings[0] && !signal){
      signal = strings[0];
    }
  });
  if(!hazards.length && !signal) return null;
  return { signal: signal, hazards: hazards };
}

// Tries compound-level synonym match first (fast, common case), then falls
// back to substance-level synonym match — many CAS numbers are only attached
// to a Substance record rather than directly to a Compound record.
function findCidByCas_(cas, debug){
  const attempts = [
    { label: 'xref/RN', url: 'https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/xref/RN/' + encodeURIComponent(cas) + '/cids/JSON' },
    { label: 'compound/name', url: 'https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/name/' + encodeURIComponent(cas) + '/cids/JSON' },
    { label: 'substance/name', url: 'https://pubchem.ncbi.nlm.nih.gov/rest/pug/substance/name/' + encodeURIComponent(cas) + '/cids/JSON' }
  ];
  for(let i = 0; i < attempts.length; i++){
    const a = attempts[i];
    try{
      const res = UrlFetchApp.fetch(a.url, { muteHttpExceptions: true });
      const code = res.getResponseCode();
      const body = res.getContentText();
      debug.push({ label: a.label, code: code, body: body.slice(0, 300) });
      if(code === 200){
        const data = JSON.parse(body);
        const cid = data && data.IdentifierList && data.IdentifierList.CID && data.IdentifierList.CID[0];
        if(cid) return cid;
      }
    } catch(e){
      debug.push({ label: a.label, error: String(e) });
    }
  }
  return null;
}

function lookupCas(cas){
  cas = (cas || '').trim();
  if(!cas) throw new Error('CAS番号を入力してください / Enter a CAS number.');
  const debug = [];
  try{
    const cid = findCidByCas_(cas, debug);
    if(!cid) return JSON.stringify({ found: false, debug: debug });

    const propUrl = 'https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/cid/' + cid + '/property/Title,MolecularFormula/JSON';
    const propRes = UrlFetchApp.fetch(propUrl, { muteHttpExceptions: true });
    debug.push({ label: 'property', code: propRes.getResponseCode(), body: propRes.getContentText().slice(0, 300) });
    if(propRes.getResponseCode() !== 200) return JSON.stringify({ found: false, debug: debug });

    const propData = JSON.parse(propRes.getContentText());
    const props = propData && propData.PropertyTable && propData.PropertyTable.Properties && propData.PropertyTable.Properties[0];
    if(!props) return JSON.stringify({ found: false, debug: debug });

    let ghs = null;
    try{
      const ghsUrl = 'https://pubchem.ncbi.nlm.nih.gov/rest/pug_view/data/compound/' + cid + '/JSON?heading=GHS+Classification';
      const ghsRes = UrlFetchApp.fetch(ghsUrl, { muteHttpExceptions: true });
      if(ghsRes.getResponseCode() === 200){
        const ghsData = JSON.parse(ghsRes.getContentText());
        ghs = extractGhs_(ghsData.Record);
      }
    } catch(e){ ghs = null; }

    return JSON.stringify({ found: true, cid: cid, nameEn: props.Title || '', formula: props.MolecularFormula || '', ghs: ghs, debug: debug });
  } catch(e){
    debug.push({ label: 'exception', error: String(e) });
    return JSON.stringify({ found: false, debug: debug });
  }
}

function recordUsage(id, usage){
  ensureSheets_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try{
    const sh = SS.getSheetByName(REAGENTS_SHEET);
    const data = sh.getDataRange().getValues();
    const headers = data[0];
    const idIdx = headers.indexOf('ID');
    const curIdx = headers.indexOf('CurrentAmount');
    const unitIdx = headers.indexOf('Unit');
    let rowNum = -1, currentAmount = 0, unit = '';
    for(let i = 1; i < data.length; i++){
      if(String(data[i][idIdx]) === String(id)){
        rowNum = i + 1;
        currentAmount = parseFloat(data[i][curIdx]) || 0;
        unit = data[i][unitIdx];
        break;
      }
    }
    if(rowNum === -1) throw new Error('IDが見つかりません / ID not found: ' + id);

    const amount = parseFloat(usage.amount);
    const user = (usage.user || '').trim();
    if(!user || isNaN(amount) || amount < 0){
      throw new Error('使用者と使用量を確認してください。 / Check user and amount.');
    }
    const newAmount = Math.round((currentAmount - amount) * 1e6) / 1e6;
    sh.getRange(rowNum, curIdx + 1).setValue(newAmount);

    if(usage.done !== undefined){
      const doneIdx = headers.indexOf('Done');
      if(doneIdx !== -1) sh.getRange(rowNum, doneIdx + 1).setValue(!!usage.done);
    }

    const lsh = SS.getSheetByName(LOGS_SHEET);
    const logId = Utilities.getUuid();
    const ts = Date.now();
    lsh.appendRow([logId, id, usage.date || '', user, amount, newAmount, (usage.note || '').trim(), ts]);

    return JSON.stringify({ currentAmount: newAmount, unit: unit, done: !!usage.done, log: { LogID: logId, ReagentID: id, Date: usage.date||'', User: user, Amount: amount, RemainingAfter: newAmount, Note: usage.note||'', Timestamp: ts } });
  } finally {
    lock.releaseLock();
  }
}

// ---------- write: edit metadata ----------
function updateReagentMeta(id, updates){
  ensureSheets_();
  const sh = SS.getSheetByName(REAGENTS_SHEET);
  const data = sh.getDataRange().getValues();
  const headers = data[0];
  const idIdx = headers.indexOf('ID');
  const colMap = { building:'Building', room:'Room', place:'Place', storageTemp:'StorageTemp', expiryDate:'ExpiryDate', note:'Note', done:'Done' };
  for(let i = 1; i < data.length; i++){
    if(String(data[i][idIdx]) === String(id)){
      Object.keys(colMap).forEach(k => {
        if(updates[k] === undefined) return;
        const col = headers.indexOf(colMap[k]) + 1;
        sh.getRange(i + 1, col).setValue(updates[k]);
      });
      return true;
    }
  }
  throw new Error('IDが見つかりません / ID not found: ' + id);
}

// ---------- locations ----------
function addLocation(type, value){
  ensureSheets_();
  requireAdmin_();
  value = (value || '').trim();
  if(value){
    const sh = SS.getSheetByName(LOCATIONS_SHEET);
    const data = sh.getDataRange().getValues();
    const exists = data.some(r => r[0] === type && r[1] === value);
    if(!exists) sh.appendRow([type, value]);
  }
  return JSON.stringify(getAllDataRaw_().locations);
}
function removeLocation(type, value){
  ensureSheets_();
  requireAdmin_();
  const sh = SS.getSheetByName(LOCATIONS_SHEET);
  const data = sh.getDataRange().getValues();
  for(let i = data.length - 1; i >= 1; i--){
    if(data[i][0] === type && data[i][1] === value){ sh.deleteRow(i + 1); break; }
  }
  return JSON.stringify(getAllDataRaw_().locations);
}

// ---------- categories ----------
function addCategory(code, labelJa, labelEn){
  ensureSheets_();
  requireAdmin_();
  code = (code||'').trim().toUpperCase();
  if(!code) throw new Error('コードを入力してください / Code is required.');
  const sh = SS.getSheetByName(CATEGORIES_SHEET);
  const data = sh.getDataRange().getValues();
  const exists = data.some(r => String(r[0]).toUpperCase() === code);
  if(!exists) sh.appendRow([code, (labelJa||'').trim(), (labelEn||'').trim()]);
  return JSON.stringify(getAllDataRaw_().categories);
}
function removeCategory(code){
  ensureSheets_();
  requireAdmin_();
  code = (code||'').trim().toUpperCase();
  const sh = SS.getSheetByName(CATEGORIES_SHEET);
  const data = sh.getDataRange().getValues();
  for(let i = data.length - 1; i >= 1; i--){
    if(String(data[i][0]).toUpperCase() === code){ sh.deleteRow(i + 1); break; }
  }
  return JSON.stringify(getAllDataRaw_().categories);
}

// ---------- members (access allow-list) ----------
function addMember(email){
  ensureSheets_();
  requireAdmin_();
  email = (email||'').trim().toLowerCase();
  if(!email) throw new Error('メールアドレスを入力してください / Email is required.');
  const sh = SS.getSheetByName(MEMBERS_SHEET);
  const data = sh.getDataRange().getValues();
  const exists = data.some(r => String(r[0]).trim().toLowerCase() === email);
  if(!exists) sh.appendRow([email]);
  return JSON.stringify(getAllDataRaw_().members);
}
function removeMember(email){
  ensureSheets_();
  requireAdmin_();
  email = (email||'').trim().toLowerCase();
  const sh = SS.getSheetByName(MEMBERS_SHEET);
  const data = sh.getDataRange().getValues();
  for(let i = data.length - 1; i >= 1; i--){
    if(String(data[i][0]).trim().toLowerCase() === email){ sh.deleteRow(i + 1); break; }
  }
  return JSON.stringify(getAllDataRaw_().members);
}

// ---------- admins ----------
function addAdmin(email){
  ensureSheets_();
  requireAdmin_();
  email = (email||'').trim().toLowerCase();
  if(!email) throw new Error('メールアドレスを入力してください / Email is required.');
  const sh = SS.getSheetByName(ADMINS_SHEET);
  const data = sh.getDataRange().getValues();
  const exists = data.some(r => String(r[0]).trim().toLowerCase() === email);
  if(!exists) sh.appendRow([email]);
  return JSON.stringify(getAllDataRaw_().admins);
}
function removeAdmin(email){
  ensureSheets_();
  requireAdmin_();
  email = (email||'').trim().toLowerCase();
  const sh = SS.getSheetByName(ADMINS_SHEET);
  const data = sh.getDataRange().getValues();
  for(let i = data.length - 1; i >= 1; i--){
    if(String(data[i][0]).trim().toLowerCase() === email){ sh.deleteRow(i + 1); break; }
  }
  return JSON.stringify(getAllDataRaw_().admins);
}

// ---------- floor maps ----------
function getMaps(){
  ensureSheets_();
  const msh = SS.getSheetByName(MAPS_SHEET);
  const mdata = msh.getDataRange().getValues();
  mdata.shift();
  const maps = mdata.filter(r=>r[0]).map(r=>({ Building:r[0], Room:r[1], ImageUrl:r[2] }));

  // Reassemble any uploaded (chunked) images — these take precedence over a plain URL.
  const ish = SS.getSheetByName(MAP_IMAGES_SHEET);
  const idata = ish.getDataRange().getValues();
  idata.shift();
  const chunkMap = {};
  idata.forEach(r => {
    if(!r[0]) return;
    const key = r[0] + '||' + r[1];
    if(!chunkMap[key]) chunkMap[key] = [];
    chunkMap[key][r[2]] = r[3];
  });
  maps.forEach(m => {
    const key = m.Building + '||' + m.Room;
    if(chunkMap[key]) m.ImageUrl = chunkMap[key].join('');
  });

  const psh = SS.getSheetByName(PINS_SHEET);
  const pdata = psh.getDataRange().getValues();
  pdata.shift();
  const pins = pdata.filter(r=>r[0]).map(r=>({ Building:r[0], Room:r[1], Place:r[2], X:r[3], Y:r[4] }));

  return JSON.stringify({ maps, pins });
}

function clearMapChunks_(building, room){
  const ish = SS.getSheetByName(MAP_IMAGES_SHEET);
  const idata = ish.getDataRange().getValues();
  for(let i = idata.length - 1; i >= 1; i--){
    if(idata[i][0] === building && idata[i][1] === room) ish.deleteRow(i + 1);
  }
}

function saveMapImage(building, room, url){
  ensureSheets_();
  requireAdmin_();
  building = (building||'').trim(); room = (room||'').trim(); url = (url||'').trim();
  if(!building || !url) throw new Error('建物と画像URLは必須です / Building and image URL are required.');
  clearMapChunks_(building, room); // an explicit URL replaces any previously uploaded image
  const sh = SS.getSheetByName(MAPS_SHEET);
  const data = sh.getDataRange().getValues();
  for(let i = 1; i < data.length; i++){
    if(data[i][0] === building && data[i][1] === room){
      sh.getRange(i+1, 3).setValue(url);
      return getMaps();
    }
  }
  sh.appendRow([building, room, url]);
  return getMaps();
}

// Accepts a data: URL (base64) from a drag-and-drop upload, already resized/compressed
// client-side, and splits it across multiple cells to stay under the 50,000 char/cell limit.
function saveMapImageData(building, room, dataUrl){
  ensureSheets_();
  requireAdmin_();
  building = (building||'').trim(); room = (room||'').trim();
  if(!building || !dataUrl) throw new Error('建物と画像データが必要です / Building and image data are required.');

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try{
    clearMapChunks_(building, room);
    const ish = SS.getSheetByName(MAP_IMAGES_SHEET);
    const rows = [];
    for(let i = 0; i < dataUrl.length; i += MAP_CHUNK_SIZE){
      rows.push([building, room, rows.length, dataUrl.slice(i, i + MAP_CHUNK_SIZE)]);
    }
    if(rows.length){
      ish.getRange(ish.getLastRow() + 1, 1, rows.length, 4).setValues(rows);
    }

    // Mark the Maps sheet row so it's known a map exists for this building/room.
    const sh = SS.getSheetByName(MAPS_SHEET);
    const data = sh.getDataRange().getValues();
    let found = false;
    for(let i = 1; i < data.length; i++){
      if(data[i][0] === building && data[i][1] === room){
        sh.getRange(i+1, 3).setValue('[uploaded image]');
        found = true; break;
      }
    }
    if(!found) sh.appendRow([building, room, '[uploaded image]']);

    return getMaps();
  } finally {
    lock.releaseLock();
  }
}

function savePin(building, room, place, x, y){
  ensureSheets_();
  requireAdmin_();
  const sh = SS.getSheetByName(PINS_SHEET);
  const data = sh.getDataRange().getValues();
  for(let i = data.length - 1; i >= 1; i--){
    if(data[i][0] === building && data[i][1] === room && data[i][2] === place){
      sh.deleteRow(i + 1);
    }
  }
  sh.appendRow([building, room, place, x, y]);
  return getMaps();
}

function removePin(building, room, place){
  ensureSheets_();
  requireAdmin_();
  const sh = SS.getSheetByName(PINS_SHEET);
  const data = sh.getDataRange().getValues();
  for(let i = data.length - 1; i >= 1; i--){
    if(data[i][0] === building && data[i][1] === room && data[i][2] === place){ sh.deleteRow(i + 1); break; }
  }
  return getMaps();
}

// ---------- annual report ----------
function exportAnnualReport(){
  ensureSheets_();
  const data = getAllDataRaw_();
  const year = new Date().getFullYear();
  const catMap = {};
  data.categories.forEach(c => { catMap[c.Code] = c; });

  // ---------- sheet 1: 個別表示 (per-bottle) ----------
  const nameIndiv = '年次報告_個別_' + year;
  let shIndiv = SS.getSheetByName(nameIndiv);
  if(shIndiv) SS.deleteSheet(shIndiv);
  shIndiv = SS.insertSheet(nameIndiv);

  const headerIndiv = ['#','区分コード/Code','区分/Category','在庫状況/Status','薬品名(EN)','薬品名(JA)','メーカー/Supplier','型番/Catalog',
    '毒物','劇物','危険物','危険物類','有害物質','麻薬','向精神薬','内容量','現在残量','単位',
    '建物','室番号','場所','保存温度','搬入日','有効期限','登録者','備考'];

  const rowsIndiv = data.reagents
    .slice()
    .sort((a,b)=> String(a.ReceivedDate||'').localeCompare(String(b.ReceivedDate||'')))
    .map(r => {
      const status = (r.Done || (parseFloat(r.CurrentAmount) || 0) <= 0) ? '使用終了/done' : 'in use';
      const c = r.Category;
      const catLabel = catMap[c] ? (catMap[c].LabelJA + ' / ' + catMap[c].LabelEN) : c;
      return [r.ID, c, catLabel, status, r.NameEN, r.NameJA, r.Supplier, r.Catalog,
        c==='T'?'〇':'', c==='D'?'〇':'', c==='K'?'〇':'', r.DangerClass || '',
        c==='N'?'〇':'', c==='M'?'〇':'', c==='S'?'〇':'',
        r.InitialAmount, r.CurrentAmount, r.Unit, r.Building, r.Room, r.Place, r.StorageTemp,
        r.ReceivedDate, r.ExpiryDate, r.Registrant, r.Note];
    });

  shIndiv.getRange(1, 1, 1, headerIndiv.length).setValues([headerIndiv]).setFontWeight('bold');
  if(rowsIndiv.length) shIndiv.getRange(2, 1, rowsIndiv.length, headerIndiv.length).setValues(rowsIndiv);
  shIndiv.setFrozenRows(1);
  shIndiv.autoResizeColumns(1, headerIndiv.length);

  // ---------- sheet 2: 薬品別サマリー (grouped by drug) ----------
  const nameSummary = '年次報告_サマリー_' + year;
  let shSummary = SS.getSheetByName(nameSummary);
  if(shSummary) SS.deleteSheet(shSummary);
  shSummary = SS.insertSheet(nameSummary);

  const groups = {};
  data.reagents.forEach(r => {
    const key = (r.Abbr || r.NameEN || r.NameJA || '').trim().toLowerCase();
    if(!groups[key]) groups[key] = { nameEn: r.NameEN, nameJa: r.NameJA, abbr: r.Abbr, category: r.Category, items: [] };
    groups[key].items.push(r);
  });

  const headerSummary = ['薬品名(EN)','薬品名(JA)','略称/Abbr','区分/Category','在庫本数/In stock','通算登録本数/Total ever','残量合計/Total remaining','単位/Unit'];
  const rowsSummary = Object.keys(groups)
    .sort((a,b)=> a.localeCompare(b))
    .map(key => {
      const g = groups[key];
      const inStock = g.items.filter(r => !r.Done && (parseFloat(r.CurrentAmount)||0) > 0).length;
      const unit = g.items[0].Unit;
      const sameUnit = g.items.every(r => r.Unit === unit);
      const totalRemain = g.items.reduce((s,r)=> s + (parseFloat(r.CurrentAmount)||0), 0);
      const catLabel = catMap[g.category] ? (catMap[g.category].LabelJA + ' / ' + catMap[g.category].LabelEN) : g.category;
      return [g.nameEn, g.nameJa, g.abbr, catLabel, inStock + ' / ' + g.items.length, g.items.length,
        sameUnit ? totalRemain : '(単位混在/mixed)', sameUnit ? unit : ''];
    });

  shSummary.getRange(1, 1, 1, headerSummary.length).setValues([headerSummary]).setFontWeight('bold');
  if(rowsSummary.length) shSummary.getRange(2, 1, rowsSummary.length, headerSummary.length).setValues(rowsSummary);
  shSummary.setFrozenRows(1);
  shSummary.autoResizeColumns(1, headerSummary.length);

  return JSON.stringify({
    individual: { sheetName: nameIndiv, url: SS.getUrl() + '#gid=' + shIndiv.getSheetId() },
    summary: { sheetName: nameSummary, url: SS.getUrl() + '#gid=' + shSummary.getSheetId() }
  });
}
