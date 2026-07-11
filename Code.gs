const APP_NAME = 'งานบ้านที่ฉันรัก';
function _appUrl() { // resolves to this deployment's own /exec URL — nothing to configure
  try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; }
}

function _notify(subject, body) {
  try { // ponytail: notification must never break the main action
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(), '[' + APP_NAME + '] ' + subject, body);
  } catch (e) {}
}
const TABS = {
  Kids:        ['id','name','avatarId','pin','accentColor','active'],
  Chores:      ['id','name','iconId','basePoints','slotIds','active'],
  Slots:       ['id','name','start','end','fullUntil','weekdays','active','bonusPct'],
  Submissions: ['id','date','choreId','slotId','kidIds','photoUrl','submittedAt','status','rejectReason','pointsAwardedPerKid','approvedAt'],
  Rewards:     ['id','name','iconId','pointCost','type','active','limitCount','limitPeriod'],
  Redemptions: ['id','kidId','rewardId','points','requestedAt','status','resolvedAt'],
  Parents:     ['id','name','username','passHash','active'],
  Wishes:      ['id','kidId','text','requestedAt','status'],
  Settings:    ['key','value']
};

function setup() { // run once from GAS editor
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('SHEET_ID')) throw new Error('Already set up');
  const ss = SpreadsheetApp.create('KidsChores Data');
  Object.keys(TABS).forEach(name => {
    const sh = ss.insertSheet(name);
    sh.getRange('A:Z').setNumberFormat('@'); // plain text — keep HH:MM, PIN, dates as strings
    sh.getRange(1, 1, 1, TABS[name].length).setValues([TABS[name]]).setFontWeight('bold');
  });
  // default sheet name is locale-dependent (Sheet1 / ชีต1) — delete anything not ours
  ss.getSheets().forEach(sh => { if (!TABS[sh.getName()]) ss.deleteSheet(sh); });
  const folder = DriveApp.createFolder('KidsChores Photos');
  const st = ss.getSheetByName('Settings');
  st.getRange(2, 1, 4, 2).setValues([
    ['lateRatePct', 60], ['teamworkRatePct', 70],
    ['adminUser', 'admin'], ['adminPassHash', hashPass('1234')]
  ]);
  props.setProperties({ SHEET_ID: ss.getId(), FOLDER_ID: folder.getId() });
  ensureParents();
  Logger.log('SHEET_ID=' + ss.getId() + ' FOLDER_ID=' + folder.getId());
}

// creates the Parents tab if missing and seeds it from the legacy Settings admin —
// safe to call every read, makes old sheets migrate themselves
function ensureParents() {
  const ss = getSs();
  let sh = ss.getSheetByName('Parents');
  if (!sh) {
    sh = ss.insertSheet('Parents');
    sh.getRange('A:Z').setNumberFormat('@');
    sh.getRange(1, 1, 1, TABS.Parents.length).setValues([TABS.Parents]).setFontWeight('bold');
  }
  if (sh.getLastRow() < 2) {
    const s = getSettingsObj();
    sh.appendRow([newId(), 'ผู้ปกครอง', s.adminUser || 'admin', s.adminPassHash || hashPass('1234'), true]);
  }
}

function hashPass(p) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, p, Utilities.Charset.UTF_8));
}
function getSs() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('ยังไม่ได้ตั้งค่า — รันฟังก์ชัน setup() ก่อน');
  return SpreadsheetApp.openById(id);
}
function getFolder() { return DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER_ID')); }

// ---------- generic sheet helpers ----------
// Sheets may auto-parse typed values into Date objects: time-only cells become
// 1899-12-30 dates, date cells carry a spurious midnight. Normalize them back
// to the strings the app expects (HH:mm / yyyy-MM-dd / full ISO).
function _cell(v) {
  if (!(v instanceof Date)) return v;
  if (v.getFullYear() < 1970) return Utilities.formatDate(v, 'Asia/Bangkok', 'HH:mm');
  const hasTime = v.getHours() || v.getMinutes() || v.getSeconds();
  return Utilities.formatDate(v, 'Asia/Bangkok', hasTime ? "yyyy-MM-dd'T'HH:mm:ss" : 'yyyy-MM-dd');
}
function readTab(name) {
  const sh = getSs().getSheetByName(name);
  const vals = sh.getDataRange().getValues();
  const head = vals[0];
  return vals.slice(1).filter(r => r[0] !== '').map(r => {
    const o = {};
    head.forEach((h, i) => o[h] = _cell(r[i]));
    return o;
  });
}
function appendRow(name, obj) {
  const sh = getSs().getSheetByName(name);
  sh.appendRow(TABS[name].map(h => obj[h] !== undefined ? obj[h] : ''));
}
function updateRow(name, id, patch) {
  const sh = getSs().getSheetByName(name);
  const vals = sh.getDataRange().getValues();
  const head = vals[0];
  for (let r = 1; r < vals.length; r++) {
    if (String(vals[r][0]) === String(id)) {
      Object.keys(patch).forEach(k => {
        const c = head.indexOf(k);
        if (c >= 0) sh.getRange(r + 1, c + 1).setValue(patch[k]);
      });
      return;
    }
  }
  throw new Error('ไม่พบข้อมูล id=' + id);
}
function newId() { return Utilities.getUuid().slice(0, 8); }
function todayStr() { return Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd'); }

// ---------- read API ----------
function getSettingsObj() {
  const o = {};
  readTab('Settings').forEach(r => o[r.key] = r.value);
  return o;
}

function ensureSchema() { // self-migrating: new tabs/columns appear on old sheets automatically
  const ss = getSs();
  Object.keys(TABS).forEach(name => {
    if (!ss.getSheetByName(name)) {
      const sh = ss.insertSheet(name);
      sh.getRange('A:Z').setNumberFormat('@');
      sh.getRange(1, 1, 1, TABS[name].length).setValues([TABS[name]]).setFontWeight('bold');
    }
  });
  ensureParents();
  Object.keys(TABS).forEach(name => { // append any missing columns at the end
    const sh = ss.getSheetByName(name);
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    TABS[name].forEach(col => {
      if (!head.includes(col)) {
        head.push(col);
        sh.getRange(1, head.length).setValue(col).setFontWeight('bold');
      }
    });
  });
}

function getData() {
  ensureSchema();
  const cutoff = _addDays(todayStr(), -60);
  const settings = getSettingsObj();
  delete settings.adminPassHash;
  const kids = readTab('Kids');
  const allSubs = readTab('Submissions');
  const allReds = readTab('Redemptions');
  const balances = {};
  kids.forEach(k => balances[k.id] = calcBalance(allSubs, allReds, k.id)); // full history — client's 60-day window would drift
  return {
    kids: kids.map(k => ({ id: k.id, name: k.name, avatarId: k.avatarId, accentColor: k.accentColor, active: k.active })),
    chores: readTab('Chores'),
    slots: readTab('Slots'),
    submissions: allSubs.filter(s => s.date >= cutoff),
    rewards: readTab('Rewards'),
    redemptions: allReds.filter(r => r.status === 'pending' || r.requestedAt >= cutoff),
    parents: readTab('Parents').map(p => ({ id: p.id, name: p.name, username: p.username, active: p.active })),
    wishes: readTab('Wishes').filter(w => w.status === 'new' || w.requestedAt >= cutoff),
    balances: balances,
    settings: settings,
    today: todayStr()
  };
}

function loginKid(kidId, pin) {
  const kid = readTab('Kids').find(k => k.id === kidId && String(k.pin) === String(pin) && isOn(k.active));
  if (!kid) throw new Error('PIN ไม่ถูกต้อง');
  return { ok: true, kid: { id: kid.id, name: kid.name, avatarId: kid.avatarId, accentColor: kid.accentColor } };
}

function loginAdmin(user, pass) {
  ensureParents();
  const p = readTab('Parents').find(x => x.username === user && x.passHash === hashPass(pass) && isOn(x.active));
  if (!p) throw new Error('ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง');
  return { ok: true, parent: { id: p.id, name: p.name } };
}

function isOn(v) { return v === true || String(v).toUpperCase() === 'TRUE'; }

function doGet() {
  const template = HtmlService.createTemplateFromFile('Index');
  template.initData = Utilities.base64Encode(JSON.stringify(getData()), Utilities.Charset.UTF_8);
  return template.evaluate().setTitle(APP_NAME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ---------- submissions ----------
function submitChore(p) {
  if (!p.photoB64) throw new Error('ต้องแนบรูปก่อนส่งงาน');
  const slot = readTab('Slots').find(s => s.id === p.slotId);
  if (!slot) throw new Error('ไม่พบช่วงเวลา');
  if (slotStatus(slot, new Date()) === 'closed') throw new Error('หมดเวลาช่วงนี้แล้ว');
  const file = getFolder().createFile(
    Utilities.newBlob(Utilities.base64Decode(p.photoB64), p.mime || 'image/jpeg',
      todayStr() + '_' + p.choreId + '_' + newId() + '.jpg'));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const photoUrl = 'https://lh3.googleusercontent.com/d/' + file.getId();
  appendRow('Submissions', {
    id: newId(), date: todayStr(), choreId: p.choreId, slotId: p.slotId,
    kidIds: p.kidIds, photoUrl: photoUrl,
    submittedAt: new Date().toISOString(), status: 'pending',
    rejectReason: '', pointsAwardedPerKid: '', approvedAt: ''
  });
  const kidsById = {};
  readTab('Kids').forEach(k => kidsById[k.id] = k.name);
  const who = String(p.kidIds).split(',').map(id => kidsById[id] || id).join(' + ');
  const chore = readTab('Chores').find(c => c.id === p.choreId) || {};
  _notify(who + ' ส่งงาน "' + (chore.name || '') + '" รอตรวจ',
    'ช่วงเวลา: ' + slot.name + '\nรูปงาน: ' + photoUrl + '\n\nเปิดแอปเพื่อตรวจ:\n' + _appUrl() + '#queue');
  return getData();
}

function approveSubmission(id, qualityPct) {
  const sub = readTab('Submissions').find(s => s.id === id);
  if (!sub || sub.status !== 'pending') throw new Error('รายการนี้ถูกจัดการไปแล้ว');
  const slot = readTab('Slots').find(s => s.id === sub.slotId);
  const chore = readTab('Chores').find(c => c.id === sub.choreId);
  const isTeam = String(sub.kidIds).split(',').length > 1;
  // scored at submit time, not approval time; 'closed' can only mean the slot
  // ended between submit and approve (server blocked closed submits) -> pay late rate
  const status = slotStatus(slot, new Date(sub.submittedAt));
  const q = Math.min(100, Math.max(10, Number(qualityPct) || 100)); // quality grade from parent
  const full = pointsFor(chore.basePoints, status === 'closed' ? 'late' : status, isTeam, getSettingsObj(), slot.bonusPct);
  const pts = Math.round(full * q / 100);
  updateRow('Submissions', id, { status: 'approved', pointsAwardedPerKid: pts, approvedAt: new Date().toISOString() });
  return getData();
}

function rejectSubmission(id, reason) {
  updateRow('Submissions', id, { status: 'rejected', rejectReason: reason || '' });
  return getData();
}

// ---------- redemptions ----------
function _periodStart(period) {
  const t = todayStr();
  if (period === 'day') return t;
  if (period === 'week') { const d = new Date(t + 'T00:00:00'); return _addDays(t, -((d.getDay() + 6) % 7)); }
  return t.slice(0, 8) + '01'; // month
}

function redeemReward(kidId, rewardId) {
  const reward = readTab('Rewards').find(r => r.id === rewardId && isOn(r.active));
  if (!reward) throw new Error('ไม่พบของรางวัล');
  const reds = readTab('Redemptions');
  const limit = Number(reward.limitCount) || 0;
  if (limit) {
    const start = _periodStart(reward.limitPeriod || 'month');
    const used = reds.filter(r => r.kidId === kidId && r.rewardId === rewardId
      && (r.status === 'pending' || r.status === 'approved')
      && String(r.requestedAt).slice(0, 10) >= start).length;
    if (used >= limit) throw new Error('แลกครบจำนวนแล้ว รอรอบใหม่นะ');
  }
  const bal = calcBalance(readTab('Submissions'), reds, kidId);
  if (bal < Number(reward.pointCost)) throw new Error('แต้มไม่พอ');
  appendRow('Redemptions', {
    id: newId(), kidId: kidId, rewardId: rewardId, points: reward.pointCost,
    requestedAt: new Date().toISOString(), status: 'pending', resolvedAt: ''
  });
  const kid = readTab('Kids').find(k => k.id === kidId) || {};
  _notify((kid.name || '') + ' ขอแลก "' + reward.name + '" (' + reward.pointCost + ' แต้ม)',
    'เปิดแอปเพื่ออนุมัติ:\n' + _appUrl() + '#queue');
  return getData();
}

function resolveRedemption(id, approve) {
  const red = readTab('Redemptions').find(r => r.id === id);
  if (!red || red.status !== 'pending') throw new Error('รายการนี้ถูกจัดการไปแล้ว');
  updateRow('Redemptions', id, { status: approve ? 'approved' : 'rejected', resolvedAt: new Date().toISOString() });
  return getData();
}

// ---------- admin CRUD ----------
function _upsert(tab, obj) {
  if (obj.id) { const patch = Object.assign({}, obj); delete patch.id; updateRow(tab, obj.id, patch); }
  else { obj.id = newId(); appendRow(tab, obj); }
  return getData();
}
function saveKid(kid) {
  if (kid.id && !kid.pin) { const p = Object.assign({}, kid); delete p.pin; return _upsert('Kids', p); }
  return _upsert('Kids', kid);
}
function saveChore(chore) { return _upsert('Chores', chore); }
function saveSlot(slot) { return _upsert('Slots', slot); }
function saveReward(reward, wishId) {
  if (wishId) updateRow('Wishes', wishId, { status: 'done' }); // reward created from a kid's wish
  return _upsert('Rewards', reward);
}

// ---------- wishes ----------
function submitWish(kidId, text) {
  if (!text || !String(text).trim()) throw new Error('พิมพ์สิ่งที่อยากได้ก่อนนะ');
  appendRow('Wishes', { id: newId(), kidId: kidId, text: String(text).trim(),
    requestedAt: new Date().toISOString(), status: 'new' });
  const kid = readTab('Kids').find(k => k.id === kidId) || {};
  _notify((kid.name || '') + ' อยากได้ "' + String(text).trim() + '"',
    'ดูคำขอในแอป:\n' + _appUrl() + '#queue');
  return getData();
}
function resolveWish(id) {
  updateRow('Wishes', id, { status: 'done' });
  return getData();
}

function _setSetting(key, value) {
  const sh = getSs().getSheetByName('Settings');
  const vals = sh.getDataRange().getValues();
  for (let r = 1; r < vals.length; r++)
    if (vals[r][0] === key) { sh.getRange(r + 1, 2).setValue(value); return; }
  sh.appendRow([key, value]);
}

function saveRates(rates) {
  Object.keys(rates).forEach(k => _setSetting(k, rates[k]));
  return getData();
}

function seedDemo() { // run once from editor after setup()
  if (readTab('Kids').length) throw new Error('มีข้อมูลแล้ว');
  appendRow('Kids', { id: newId(), name: 'พี่', avatarId: 'cat', pin: '1111', accentColor: '#FFAAA5', active: true });
  appendRow('Kids', { id: newId(), name: 'น้อง', avatarId: 'rabbit', pin: '2222', accentColor: '#A8D8EA', active: true });
  const m = newId(), e = newId();
  appendRow('Slots', { id: m, name: 'เช้า', start: '08:00', end: '10:00', fullUntil: '09:00', weekdays: '0,1,2,3,4,5,6', active: true });
  appendRow('Slots', { id: e, name: 'เย็น', start: '16:00', end: '19:00', fullUntil: '17:00', weekdays: '0,1,2,3,4,5,6', active: true });
  appendRow('Chores', { id: newId(), name: 'กวาดบ้าน', iconId: 'broom', basePoints: 10, slotIds: m + ',' + e, active: true });
  appendRow('Chores', { id: newId(), name: 'ล้างจาน', iconId: 'dishes', basePoints: 10, slotIds: m + ',' + e, active: true });
  appendRow('Chores', { id: newId(), name: 'ถูบ้าน', iconId: 'mop', basePoints: 15, slotIds: m, active: true });
  appendRow('Rewards', { id: newId(), name: 'เล่นเกม 30 นาที', iconId: 'gift', pointCost: 50, type: 'privilege', active: true });
  appendRow('Rewards', { id: newId(), name: 'ค่าขนม 20 บาท', iconId: 'coin', pointCost: 20, type: 'money', active: true });
}

function saveParent(p) {
  ensureParents();
  const all = readTab('Parents');
  if (!p.name) throw new Error('ใส่ชื่อก่อนนะ');
  if (!p.username) throw new Error('ใส่ชื่อผู้ใช้');
  if (all.some(x => x.username === p.username && x.id !== p.id)) throw new Error('ชื่อผู้ใช้นี้มีคนใช้แล้ว');
  if (!p.id && !p.password) throw new Error('ตั้งรหัสผ่านด้วย');
  const activeAfter = all.filter(x => x.id !== p.id && isOn(x.active)).length + (isOn(p.active) ? 1 : 0);
  if (activeAfter < 1) throw new Error('ต้องมีผู้ปกครองที่เปิดใช้งานอย่างน้อย 1 คน');
  const obj = { id: p.id, name: p.name, username: p.username, active: p.active };
  if (p.password) obj.passHash = hashPass(p.password);
  return _upsert('Parents', obj);
}
