/**
 * ระบบเก็บข้อมูลกิจกรรม อบต. (ธนาคารขยะ 2 โครงการ / น้ำมันเก่าแลกใหม่ / เข้าร่วมกิจกรรม)
 * วางโค้ดนี้ใน Google Sheets > ส่วนขยาย > Apps Script แล้ว Deploy เป็น Web app
 */

// ===== ตั้งค่า (แก้ได้) =====
const PIN = '1234';      // รหัสผ่านเจ้าหน้าที่ ควรเปลี่ยนก่อนใช้งานจริง
const TZ = 'Asia/Bangkok';
const OIL_BAG_KG = 1;    // น้ำมันใหม่บรรจุถุงละกี่ กก. (แลกได้เฉพาะถุงเต็ม เศษฝากไว้แลกครั้งหน้า)
const OIL_RATIO = 2;     // น้ำมันเก่า 2 กก. แลกน้ำมันใหม่ 1 กก.
const PHOTO_FOLDER = 'อบต-รูปสมาชิก'; // โฟลเดอร์ใน Google Drive เก็บรูป (เป็นส่วนตัว ไม่แชร์สาธารณะ)

// โครงการธนาคารขยะ: prefix = ตัวอักษรนำหน้าเลขบัญชี, withdraw = ถอนได้ระหว่างโครงการหรือไม่
const PROJECTS = {
  community: { name: 'ธนาคารขยะชุมชนตำบลเปลี่ยน', short: 'ชุมชน', prefix: 'C', withdraw: true, scan: 'nfc' },
  kids:      { name: 'ธนาคารขยะหนูน้อยตำบลเปลี่ยน', short: 'หนูน้อย', prefix: 'K', withdraw: false, scan: 'qr' }
};

// h = หัวคอลัมน์, t = คอลัมน์ที่เก็บเป็นข้อความ (กันเลข 0 นำหน้าและวันที่หาย)
const DEF = {
  Members:    { h: ['member_id', 'member_code', 'project', 'name', 'guardian', 'address', 'phone', 'photo_id', 'status', 'created_at'], t: ['member_id', 'member_code', 'phone', 'created_at'] },
  Bank:       { h: ['timestamp', 'date', 'project', 'member_id', 'name', 'deposit_baht', 'weight_kg', 'withdraw_baht', 'balance_after', 'staff', 'source', 'batch', 'txn'], t: ['timestamp', 'date', 'member_id', 'batch', 'txn'] },
  Oil:        { h: ['timestamp', 'date', 'member_id', 'name', 'address', 'phone', 'old_oil_kg', 'new_oil_kg', 'staff', 'carry_before_kg', 'carry_after_kg', 'bags', 'txn'], t: ['timestamp', 'date', 'member_id', 'phone', 'txn'] },
  Events:     { h: ['timestamp', 'date', 'time', 'event_name', 'member_id', 'name'], t: ['timestamp', 'date', 'time', 'member_id'] },
  Activities: { h: ['event_name', 'created_at'], t: ['created_at'] },
  Prices:     { h: ['seq', 'category', 'item', 'unit', 'price', 'status', 'price_date', 'updated_at'], t: ['price_date', 'updated_at'] },
  Lines:      { h: ['txn', 'timestamp', 'date', 'project', 'member_id', 'name', 'seq', 'category', 'item', 'weight_kg', 'price', 'amount', 'staff'], t: ['txn', 'timestamp', 'date', 'member_id'] },
  Imports:    { h: ['batch', 'imported_at', 'kind', 'project', 'filename', 'rows', 'total_baht', 'fingerprint', 'staff', 'status'], t: ['batch', 'imported_at', 'fingerprint'] }
};

// ===== ชีต =====
const SHEETS_ = {};

function sheet_(name) {
  if (SHEETS_[name]) return SHEETS_[name];
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const d = DEF[name];
  let s = ss.getSheetByName(name);
  if (s && s.getLastRow() > 0) {
    const have = s.getRange(1, 1, 1, Math.max(1, s.getLastColumn())).getValues()[0].map(String);
    const prefix = have.length < d.h.length && have.join('|') === d.h.slice(0, have.length).join('|');
    if (prefix) {
      // เวอร์ชันใหม่เพิ่มคอลัมน์ท้ายตาราง: ต่อหัวคอลัมน์ให้ ข้อมูลเดิมอยู่ครบ
      const add = d.h.slice(have.length);
      s.getRange(1, have.length + 1, 1, add.length).setValues([add]).setFontWeight('bold').setBackground('#e8f5e9');
      add.forEach(function (c) {
        if (d.t.indexOf(c) >= 0) s.getRange(2, d.h.indexOf(c) + 1, s.getMaxRows() - 1, 1).setNumberFormat('@');
      });
    } else if (have.join('|') !== d.h.join('|')) {
      // โครงสร้างเก่า: เก็บชีตเดิมไว้ใต้ชื่อใหม่ แล้วสร้างชีตใหม่
      s.setName(name + '_เก่า_' + Utilities.formatDate(new Date(), TZ, 'yyyyMMdd_HHmmss'));
      s = null;
    }
  }
  if (!s) {
    s = ss.insertSheet(name);
    s.getRange(1, 1, 1, d.h.length).setValues([d.h]);
    s.setFrozenRows(1);
    s.getRange(1, 1, 1, d.h.length).setFontWeight('bold').setBackground('#e8f5e9');
    d.t.forEach(function (c) {
      s.getRange(2, d.h.indexOf(c) + 1, s.getMaxRows() - 1, 1).setNumberFormat('@');
    });
  }
  SHEETS_[name] = s;
  return s;
}

function cell_(k, v) {
  if (v instanceof Date) {
    if (k === 'date') return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
    if (k === 'time') return Utilities.formatDate(v, TZ, 'HH:mm:ss');
    return Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm:ss');
  }
  return v;
}

function rows_(name) {
  const h = DEF[name].h;
  const v = sheet_(name).getDataRange().getValues();
  v.shift();
  return v.filter(function (r) { return r.join('') !== ''; }).map(function (r) {
    const o = {};
    h.forEach(function (k, i) { o[k] = cell_(k, r[i]); });
    return o;
  });
}

function writeRows_(name, objs) {
  if (!objs.length) return;
  const d = DEF[name], s = sheet_(name);
  const start = Math.max(2, s.getLastRow() + 1);
  const need = start + objs.length - 1 - s.getMaxRows();
  if (need > 0) s.insertRowsAfter(s.getMaxRows(), need);
  const r = s.getRange(start, 1, objs.length, d.h.length);
  r.setNumberFormats(objs.map(function () {
    return d.h.map(function (k) { return d.t.indexOf(k) >= 0 ? '@' : 'General'; });
  }));
  r.setValues(objs.map(function (o) {
    return d.h.map(function (k) {
      const v = o[k] === undefined || o[k] === null ? '' : o[k];
      return d.t.indexOf(k) >= 0 ? String(v) : v;
    });
  }));
}

function append_(name, obj) { writeRows_(name, [obj]); }

function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function time_() { return Utilities.formatDate(new Date(), TZ, 'HH:mm:ss'); }
function num_(v) {
  if (v === '' || v === null || v === undefined) return 0;
  const n = Number(String(v).replace(/,/g, '').trim());
  return isNaN(n) ? 0 : n;
}
function round2_(n) { return Math.round(n * 100) / 100; }

// ยอดน้ำมันเก่าที่ฝากไว้ของสมาชิก (กก.): carry_after_kg ของรายการล่าสุด ถ้าไม่เคยมีให้เป็น 0
function oilCarry_(memberId) {
  const id = String(memberId).toUpperCase();
  const mine = rows_('Oil').filter(function (r) { return String(r.member_id).toUpperCase() === id; });
  if (!mine.length) return 0;
  return num_(mine[mine.length - 1].carry_after_kg);
}

// ===== สมาชิก =====
function proj_(p) {
  if (!PROJECTS[p]) throw new Error('ไม่รู้จักโครงการ');
  return PROJECTS[p];
}

// ทำเลขบัญชีให้เป็นรูปแบบ ตัวอักษรนำหน้า + ตัวเลข 4 หลัก เช่น C0001 / K0012
function normAcc_(raw, project) {
  const p = proj_(project).prefix;
  const s = String(raw || '').trim().toUpperCase().replace(/\s+/g, '');
  if (!s) return '';
  let m = s.match(/^(\d+)$/);
  if (m) return p + (m[1].length < 4 ? ('0000' + m[1]).slice(-4) : m[1]);
  m = s.match(/^([A-Z])(\d+)$/);
  if (!m) throw new Error('เลขบัญชี "' + raw + '" ไม่ถูกรูปแบบ (ต้องเป็น ' + p + ' ตามด้วยตัวเลข เช่น ' + p + '0001)');
  if (m[1] !== p) throw new Error('เลขบัญชี "' + raw + '" ขึ้นต้นด้วย ' + m[1] + ' แต่โครงการนี้ใช้ ' + p);
  return p + (m[2].length < 4 ? ('0000' + m[2]).slice(-4) : m[2]);
}

function nextAcc_(members, project) {
  const p = proj_(project).prefix;
  let max = 0;
  members.forEach(function (r) {
    const id = String(r.member_id);
    if (id.charAt(0) === p) {
      const n = parseInt(id.slice(1), 10);
      if (n > max) max = n;
    }
  });
  if (max >= 9999) throw new Error('เลขบัญชี 4 หลักของโครงการนี้เต็มแล้ว');
  return p + ('0000' + (max + 1)).slice(-4);
}

// ค้นด้วยเลขบัญชี หรือ รหัสสมาชิก (ถ้าพิมพ์เฉพาะตัวเลขและระบุโครงการ จะเติมตัวอักษรนำหน้าให้)
function findMember_(key, project, all) {
  const k = String(key || '').trim().toUpperCase();
  if (!k) throw new Error('กรุณาระบุเลขบัญชีหรือรหัสสมาชิก');
  all = all || rows_('Members');
  let m = all.filter(function (r) { return String(r.member_id).toUpperCase() === k; })[0];
  if (!m) {
    const any = all.filter(function (r) { return String(r.member_code).toUpperCase() === k; });
    // ให้ความสำคัญกับโครงการที่เลือกอยู่ ถ้าไม่พบจึงค้นข้ามโครงการ
    let cand = project ? any.filter(function (r) { return r.project === project; }) : any;
    if (!cand.length) cand = any;
    if (cand.length > 1) throw new Error('รหัสสมาชิก "' + k + '" ซ้ำกันหลายคน ให้ใช้เลขบัญชีแทน');
    m = cand[0];
  }
  if (!m && project && /^\d+$/.test(k)) {
    const id = normAcc_(k, project);
    m = all.filter(function (r) { return String(r.member_id) === id; })[0];
  }
  if (!m) throw new Error('ไม่พบสมาชิก "' + k + '" (บัตรหรือ QR อาจยังไม่ได้ลงทะเบียน)');
  return m;
}

function photoFolder_() {
  const it = DriveApp.getFoldersByName(PHOTO_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(PHOTO_FOLDER);
}

function savePhoto_(dataUrl, id) {
  const b64 = String(dataUrl).split(',')[1];
  if (!b64) throw new Error('รูปไม่ถูกต้อง');
  const blob = Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', id + '.jpg');
  return photoFolder_().createFile(blob).getId();
}

function photoData_(fileId) {
  if (!fileId) return '';
  try {
    return 'data:image/jpeg;base64,' + Utilities.base64Encode(DriveApp.getFileById(fileId).getBlob().getBytes());
  } catch (e) { return ''; }
}

function withPhoto_(m) {
  const o = Object.assign({}, m);
  o.photo = photoData_(m.photo_id);
  return o;
}

function updateMemberRow_(memberId, upd) {
  const s = sheet_('Members');
  const h = DEF.Members.h;
  const data = s.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(memberId)) {
      Object.keys(upd).forEach(function (k) { s.getRange(i + 1, h.indexOf(k) + 1).setValue(upd[k]); });
      return;
    }
  }
  throw new Error('ไม่พบแถวข้อมูลสมาชิก');
}

function codeTaken_(members, project, code, exceptId) {
  const c = String(code).toUpperCase();
  return members.some(function (r) {
    return r.project === project && String(r.member_id) !== String(exceptId || '') && String(r.member_code).toUpperCase() === c;
  });
}

// ยอดคงเหลือรายคน (ฝากสะสม - ถอนสะสม)
function balanceMap_(bank) {
  const b = {};
  bank.forEach(function (r) {
    const id = String(r.member_id);
    b[id] = (b[id] || 0) + num_(r.deposit_baht) - num_(r.withdraw_baht);
  });
  return b;
}

// ===== วันที่ =====
function parseDate_(v) {
  let s = String(v === undefined || v === null ? '' : v).trim();
  let y, mo, d, m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) { y = +m[1]; mo = +m[2]; d = +m[3]; }
  else {
    m = s.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4})$/);
    if (!m) return null;
    d = +m[1]; mo = +m[2]; y = +m[3];
  }
  if (y > 2400) y -= 543; // พ.ศ. -> ค.ศ.
  if (y < 2000 || y > 2100 || mo < 1 || mo > 12 || d < 1 || d > 31) return null;
  const dt = new Date(Date.UTC(y, mo - 1, d));
  if (dt.getUTCMonth() !== mo - 1) return null;
  return y + '-' + ('0' + mo).slice(-2) + '-' + ('0' + d).slice(-2);
}

// ===== นำเข้าข้อมูลเก่า =====
function batchId_() {
  return 'B' + Utilities.formatDate(new Date(), TZ, 'yyyyMMddHHmmss') + '-' + ('000' + Math.floor(Math.random() * 10000)).slice(-4);
}

function logImport_(batch, kind, project, q, count, total) {
  append_('Imports', {
    batch: batch, imported_at: now_(), kind: kind, project: project, filename: q.filename || '',
    rows: count, total_baht: total, fingerprint: q.fingerprint || '', staff: q.staff || '', status: 'ok'
  });
}

function importMembers_(q) {
  proj_(q.project);
  const rowsIn = q.rows || [];
  if (!rowsIn.length) throw new Error('ไม่พบข้อมูลในไฟล์');
  const all = rows_('Members');
  const ids = {};
  all.forEach(function (r) { ids[String(r.member_id)] = 1; });
  const work = all.slice();
  const out = [], errors = [], skipped = [];
  rowsIn.forEach(function (r, i) {
    const line = r._row || (i + 2);
    const name = String(r.name || '').trim();
    if (!name) { errors.push({ row: line, msg: 'ไม่มีชื่อ' }); return; }
    let id;
    try {
      id = String(r.account_no || '').trim() ? normAcc_(r.account_no, q.project) : nextAcc_(work, q.project);
    } catch (e) { errors.push({ row: line, msg: e.message }); return; }
    if (ids[id]) { skipped.push({ row: line, msg: 'เลขบัญชี ' + id + ' มีอยู่แล้ว (ข้าม)' }); return; }
    const code = String(r.member_code || '').trim();
    if (code && codeTaken_(work, q.project, code, '')) { errors.push({ row: line, msg: 'รหัสสมาชิก ' + code + ' ซ้ำ' }); return; }
    ids[id] = 1;
    const m = {
      member_id: id, member_code: code, project: q.project, name: name, guardian: String(r.guardian || '').trim(),
      address: String(r.address || '').trim(), phone: String(r.phone || '').trim(), photo_id: '', status: 'active', created_at: now_()
    };
    out.push(m); work.push(m);
  });
  if (!q.dry) {
    if (errors.length && !q.skipErrors) throw new Error('มี ' + errors.length + ' แถวที่ผิดพลาด กรุณาแก้ไฟล์ หรือเลือกนำเข้าเฉพาะแถวที่ถูกต้อง');
    if (out.length) {
      writeRows_('Members', out);
      logImport_(batchId_(), 'members', q.project, q, out.length, '');
    }
  }
  return { dry: !!q.dry, total: rowsIn.length, ok: out.length, skipped: skipped, errors: errors };
}

function importSales_(q) {
  proj_(q.project);
  const rowsIn = q.rows || [];
  if (!rowsIn.length) throw new Error('ไม่พบข้อมูลในไฟล์');
  if (!q.dry && q.fingerprint && !q.force) {
    const dup = rows_('Imports').filter(function (r) {
      return r.kind === 'sales' && String(r.fingerprint) === String(q.fingerprint) && r.status === 'ok';
    })[0];
    if (dup) throw new Error('ไฟล์นี้ถูกนำเข้าไปแล้วเมื่อ ' + dup.imported_at + ' (กันนำเข้าซ้ำ) ถ้าต้องการยกเลิกของเดิมให้ใช้ปุ่ม "ยกเลิกการนำเข้า" ในรายการประวัติการนำเข้า');
  }
  const members = rows_('Members').filter(function (r) { return r.project === q.project; });
  const byId = {}, byCode = {};
  members.forEach(function (r) {
    byId[String(r.member_id)] = r;
    const c = String(r.member_code).toUpperCase();
    if (c) byCode[c] = byCode[c] ? 'dup' : r;
  });
  const batch = batchId_();
  const today = today_();
  const out = [], errors = [];
  let dep = 0, wd = 0, kg = 0, minD = '', maxD = '';
  const touched = {}, delta = {};
  rowsIn.forEach(function (r, i) {
    const line = r._row || (i + 2);
    let m = null;
    try {
      if (String(r.account_no || '').trim()) {
        const id = normAcc_(r.account_no, q.project);
        m = byId[id];
        if (!m) { errors.push({ row: line, msg: 'ไม่พบเลขบัญชี ' + id + ' ในโครงการนี้ (ให้นำเข้ารายชื่อสมาชิกก่อน)' }); return; }
      } else if (String(r.member_code || '').trim()) {
        m = byCode[String(r.member_code).trim().toUpperCase()];
        if (m === 'dup') { errors.push({ row: line, msg: 'รหัสสมาชิก ' + r.member_code + ' ซ้ำหลายคน ให้ใช้เลขบัญชีแทน' }); return; }
        if (!m) { errors.push({ row: line, msg: 'ไม่พบรหัสสมาชิก ' + r.member_code }); return; }
      } else { errors.push({ row: line, msg: 'ไม่มีเลขบัญชีหรือรหัสสมาชิก' }); return; }
    } catch (e) { errors.push({ row: line, msg: e.message }); return; }
    const date = parseDate_(r.date);
    if (!date) { errors.push({ row: line, msg: 'วันที่ไม่ถูกต้อง "' + r.date + '" (ใช้รูปแบบ 2024-03-15 หรือ 15/03/2567)' }); return; }
    if (date > today) { errors.push({ row: line, msg: 'วันที่อยู่ในอนาคต ' + date }); return; }
    const d1 = num_(r.deposit), w1 = num_(r.withdraw), k1 = num_(r.weight);
    if (d1 < 0 || w1 < 0 || k1 < 0) { errors.push({ row: line, msg: 'มีตัวเลขติดลบ' }); return; }
    if (d1 === 0 && w1 === 0) { errors.push({ row: line, msg: 'ไม่มียอดฝากหรือยอดถอน' }); return; }
    out.push({
      timestamp: now_(), date: date, project: q.project, member_id: m.member_id, name: m.name,
      deposit_baht: d1, weight_kg: k1 > 0 ? k1 : '', withdraw_baht: w1, balance_after: '',
      staff: q.staff || '', source: 'import', batch: batch
    });
    dep += d1; wd += w1; kg += k1;
    if (!minD || date < minD) minD = date;
    if (!maxD || date > maxD) maxD = date;
    touched[m.member_id] = 1;
    delta[m.member_id] = (delta[m.member_id] || 0) + d1 - w1;
  });
  const bal = balanceMap_(rows_('Bank'));
  const negative = Object.keys(delta).filter(function (id) { return (bal[id] || 0) + delta[id] < -0.005; })
    .slice(0, 20).map(function (id) { return id + ' (' + round2_((bal[id] || 0) + delta[id]) + ' บาท)'; });
  if (!q.dry) {
    if (errors.length && !q.skipErrors) throw new Error('มี ' + errors.length + ' แถวที่ผิดพลาด กรุณาแก้ไฟล์ หรือเลือกนำเข้าเฉพาะแถวที่ถูกต้อง');
    if (out.length) {
      writeRows_('Bank', out);
      logImport_(batch, 'sales', q.project, q, out.length, dep - wd);
    }
  }
  return {
    dry: !!q.dry, batch: batch, total: rowsIn.length, ok: out.length, errors: errors,
    deposit: round2_(dep), withdraw: round2_(wd), kg: round2_(kg), people: Object.keys(touched).length,
    first_date: minD, last_date: maxD, negative: negative
  };
}

function undoImport_(q) {
  const batch = String(q.batch || '');
  const imp = rows_('Imports').filter(function (r) { return r.batch === batch; })[0];
  if (!imp) throw new Error('ไม่พบการนำเข้า ' + batch);
  if (imp.status !== 'ok') throw new Error('การนำเข้านี้ถูกยกเลิกไปแล้ว');
  if (imp.kind !== 'sales') throw new Error('ยกเลิกได้เฉพาะการนำเข้ารายการขาย ส่วนรายชื่อสมาชิกให้ลบแถวในชีต Members เอง');
  const s = sheet_('Bank');
  const cols = DEF.Bank.h.length;
  const bi = DEF.Bank.h.indexOf('batch');
  const v = s.getDataRange().getValues();
  const keep = v.filter(function (r, i) { return i === 0 || String(r[bi]) !== batch; });
  const removed = v.length - keep.length;
  if (removed > 0) {
    if (keep.length > 1) s.getRange(2, 1, keep.length - 1, cols).setValues(keep.slice(1));
    s.getRange(keep.length + 1, 1, removed, cols).clearContent();
  }
  const is = sheet_('Imports');
  const idata = is.getDataRange().getValues();
  for (let i = 1; i < idata.length; i++) {
    if (String(idata[i][0]) === batch) { is.getRange(i + 1, DEF.Imports.h.indexOf('status') + 1).setValue('ยกเลิกแล้ว'); break; }
  }
  return { removed: removed };
}

// ===== ราคารับซื้อ / รายการขยะ =====
const OFF_ = 'งดรับซื้อ';

function priceList_() {
  return rows_('Prices').map(function (r) {
    return { seq: num_(r.seq), category: String(r.category), item: String(r.item), unit: String(r.unit || 'กก.'),
      price: r.price === '' ? '' : num_(r.price), status: String(r.status) === OFF_ ? OFF_ : 'รับซื้อ', price_date: String(r.price_date || '') };
  }).sort(function (a, b) { return a.seq - b.seq; });
}

function priceInfo_() {
  const l = priceList_();
  let d = '';
  l.forEach(function (r) { if (r.price_date > d) d = r.price_date; });
  return { count: l.length, date: d };
}

function normPriceRows_(rowsIn, defDate) {
  const errors = [], out = [], seen = {}, names = {};
  let maxSeq = 0;
  rowsIn.forEach(function (r) { const n = num_(r.seq); if (n > maxSeq) maxSeq = n; });
  rowsIn.forEach(function (r, i) {
    const line = r._row || (i + 2);
    const item = String(r.item || '').trim();
    const cat = String(r.category || '').trim();
    if (!item) { errors.push({ row: line, msg: 'ไม่มีชื่อสินค้า' }); return; }
    if (!cat) { errors.push({ row: line, msg: 'ไม่มีหมวด (' + item + ')' }); return; }
    const off = /งด/.test(String(r.status || ''));
    let price = '';
    if (!off) {
      const pv = String(r.price === undefined || r.price === null ? '' : r.price).trim();
      if (pv === '' || isNaN(Number(pv.replace(/,/g, '')))) { errors.push({ row: line, msg: 'ราคาไม่ถูกต้อง (' + item + ')' }); return; }
      price = Number(pv.replace(/,/g, ''));
      if (price <= 0) { errors.push({ row: line, msg: 'ราคาต้องมากกว่า 0 (' + item + ') ถ้าไม่รับซื้อให้ตั้งสถานะ "' + OFF_ + '"' }); return; }
    }
    let seq = num_(r.seq);
    if (!seq) seq = ++maxSeq;
    if (seq < 1 || Math.floor(seq) !== seq) { errors.push({ row: line, msg: 'ลำดับต้องเป็นเลขจำนวนเต็มตั้งแต่ 1 (' + item + ')' }); return; }
    if (seen[seq]) { errors.push({ row: line, msg: 'ลำดับ ' + seq + ' ซ้ำกับ "' + seen[seq] + '"' }); return; }
    const key = item.replace(/\s+/g, ' ').toLowerCase();
    if (names[key]) { errors.push({ row: line, msg: 'ชื่อสินค้าซ้ำ: ' + item }); return; }
    seen[seq] = item; names[key] = 1;
    const d = r.price_date ? parseDate_(r.price_date) : defDate;
    if (r.price_date && !d) { errors.push({ row: line, msg: 'วันที่ราคาไม่ถูกต้อง' }); return; }
    out.push({ seq: seq, category: cat, item: item, unit: String(r.unit || 'กก.').trim() || 'กก.', price: price, status: off ? OFF_ : 'รับซื้อ', price_date: d, updated_at: now_() });
  });
  return { rows: out, errors: errors };
}

function clearSheetData_(name) {
  const s = sheet_(name), last = s.getLastRow();
  if (last > 1) s.getRange(2, 1, last - 1, DEF[name].h.length).clearContent();
}

// ===== รายงาน =====
function bucket_(map, key, init) { return map[key] || (map[key] = init()); }

function yearsOf_(set) {
  const y = Object.keys(set).filter(function (k) { return /^\d{4}$/.test(k); }).sort().reverse();
  const cur = today_().slice(0, 4);
  if (y.indexOf(cur) < 0) y.unshift(cur);
  return y;
}

function pickYear_(q, years) {
  const y = String(q.year || '');
  return years.indexOf(y) >= 0 ? y : years[0];
}

function monthKeys_(year) {
  const a = [];
  for (let i = 1; i <= 12; i++) a.push(year + '-' + ('0' + i).slice(-2));
  return a;
}

function reportBank_(q) {
  let bank = rows_('Bank');
  let title = 'ธนาคารขยะ (รวมทุกโครงการ)';
  if (PROJECTS[q.project]) {
    bank = bank.filter(function (r) { return r.project === q.project; });
    title = PROJECTS[q.project].name;
  }
  const init = function () { return { tx: 0, sellers: {}, deposit: 0, kg: 0, kg_rows: 0, withdraw: 0 }; };
  const mon = {}, yr = {}, per = {}, yrset = {}, net = {};
  bank.forEach(function (r) {
    const d = String(r.date), y = d.slice(0, 4), mk = d.slice(0, 7);
    const dep = num_(r.deposit_baht), wd = num_(r.withdraw_baht), kg = num_(r.weight_kg);
    yrset[y] = 1;
    net[mk] = (net[mk] || 0) + dep - wd;
    [bucket_(mon, mk, init), bucket_(yr, y, init)].forEach(function (b) {
      if (dep > 0) { b.tx++; b.sellers[r.member_id] = 1; }
      b.deposit += dep; b.withdraw += wd; b.kg += kg; if (kg > 0) b.kg_rows++;
    });
  });
  const years = yearsOf_(yrset);
  const year = pickYear_(q, years);
  bank.forEach(function (r) {
    if (String(r.date).slice(0, 4) !== year) return;
    const p = bucket_(per, r.member_id, function () { return { member_id: r.member_id, name: r.name, tx: 0, deposit: 0, kg: 0, withdraw: 0 }; });
    const dep = num_(r.deposit_baht);
    if (dep > 0) p.tx++;
    p.deposit += dep; p.withdraw += num_(r.withdraw_baht); p.kg += num_(r.weight_kg);
  });
  const keys = Object.keys(net).sort();
  const cum = []; let run = 0;
  keys.forEach(function (k) { run += net[k]; cum.push({ k: k, v: run }); });
  const balAt = function (target) {
    let v = 0;
    for (let i = 0; i < cum.length; i++) { if (cum[i].k <= target) v = cum[i].v; else break; }
    return v;
  };
  const fin = function (b, target) {
    return { tx: b.tx, sellers: Object.keys(b.sellers).length, deposit: round2_(b.deposit), withdraw: round2_(b.withdraw),
      net: round2_(b.deposit - b.withdraw), kg: round2_(b.kg), kg_rows: b.kg_rows, balance_end: round2_(balAt(target)) };
  };
  const empty = init();
  const months = monthKeys_(year).map(function (mk) { const o = fin(mon[mk] || empty, mk); o.month = mk; return o; });
  const yearly = years.slice().sort().filter(function (y) { return yr[y]; }).map(function (y) { const o = fin(yr[y], y + '-12'); o.year = y; return o; });
  const total = fin(yr[year] || empty, year + '-12');
  const people = Object.keys(per).map(function (k) {
    const p = per[k];
    return { member_id: p.member_id, name: p.name, tx: p.tx, deposit: round2_(p.deposit), withdraw: round2_(p.withdraw), kg: round2_(p.kg) };
  }).sort(function (a, b) { return b.deposit - a.deposit; });
  return { kind: 'bank', title: title, year: year, years: years, months: months, yearly: yearly, total: total, people: people };
}

function reportItems_(q) {
  let bank = rows_('Bank').filter(function (r) { return num_(r.deposit_baht) > 0; });
  let lines = rows_('Lines');
  let title = 'ธนาคารขยะ (รวมทุกโครงการ)';
  if (PROJECTS[q.project]) {
    bank = bank.filter(function (r) { return r.project === q.project; });
    lines = lines.filter(function (r) { return r.project === q.project; });
    title = PROJECTS[q.project].name;
  }
  const yrset = {};
  bank.forEach(function (r) { yrset[String(r.date).slice(0, 4)] = 1; });
  const years = yearsOf_(yrset);
  const year = pickYear_(q, years);
  const mq = String(q.month || '').trim();
  const mon = /^\d{1,2}$/.test(mq) ? year + '-' + ('0' + mq).slice(-2) : (/^\d{4}-\d{2}$/.test(mq) ? mq : '');
  const inScope = function (d) { d = String(d); return mon ? d.slice(0, 7) === mon : d.slice(0, 4) === year; };
  const init = function () { return { tx: 0, sellers: {}, kg: 0, baht: 0 }; };
  const mm = {}, yy = {};
  bank.forEach(function (r) {
    const d = String(r.date);
    [bucket_(mm, d.slice(0, 7), init), bucket_(yy, d.slice(0, 4), init)].forEach(function (b) {
      b.tx++; b.sellers[r.member_id] = 1; b.kg += num_(r.weight_kg); b.baht += num_(r.deposit_baht);
    });
  });
  const fin = function (b) { return { tx: b.tx, sellers: Object.keys(b.sellers).length, kg: round2_(b.kg), baht: round2_(b.baht) }; };
  const empty = init();
  const scope = init();
  const unspec = { kg: 0, baht: 0, tx: 0 };
  const lineTxn = {};
  lines.forEach(function (l) { lineTxn[String(l.txn)] = 1; });
  bank.forEach(function (r) {
    if (!inScope(r.date)) return;
    scope.tx++; scope.sellers[r.member_id] = 1; scope.kg += num_(r.weight_kg); scope.baht += num_(r.deposit_baht);
    if (!lineTxn[String(r.txn || '')]) { unspec.kg += num_(r.weight_kg); unspec.baht += num_(r.deposit_baht); unspec.tx++; }
  });
  const cats = {};
  lines.forEach(function (r) {
    if (!inScope(r.date)) return;
    const c = bucket_(cats, r.category, function () { return { category: r.category, kg: 0, baht: 0, items: {} }; });
    const it = bucket_(c.items, r.item, function () { return { item: r.item, seq: num_(r.seq), kg: 0, baht: 0, count: 0 }; });
    const k = num_(r.weight_kg), a = num_(r.amount);
    c.kg += k; c.baht += a; it.kg += k; it.baht += a; it.count++;
  });
  const categories = Object.keys(cats).map(function (k) {
    const c = cats[k];
    return { category: c.category, kg: round2_(c.kg), baht: round2_(c.baht),
      items: Object.keys(c.items).map(function (n) { const i = c.items[n]; return { item: i.item, seq: i.seq, kg: round2_(i.kg), baht: round2_(i.baht), count: i.count }; })
        .sort(function (a, b) { return b.kg - a.kg; }) };
  }).sort(function (a, b) { return b.baht - a.baht; });
  return {
    kind: 'items', title: title, year: year, years: years, month: mon,
    total: fin(scope), categories: categories,
    unspecified: { kg: round2_(unspec.kg), baht: round2_(unspec.baht), tx: unspec.tx },
    months: monthKeys_(year).map(function (mk) { const o = fin(mm[mk] || empty); o.month = mk; return o; }),
    yearly: years.slice().sort().filter(function (y) { return yy[y]; }).map(function (y) { const o = fin(yy[y]); o.year = y; return o; })
  };
}

function reportOil_(q) {
  const oil = rows_('Oil');
  const init = function () { return { count: 0, people: {}, old_kg: 0, new_kg: 0 }; };
  const mon = {}, yr = {}, per = {}, yrset = {};
  oil.forEach(function (r) {
    const d = String(r.date), y = d.slice(0, 4), mk = d.slice(0, 7);
    yrset[y] = 1;
    const who = String(r.member_id || '') || String(r.name);
    [bucket_(mon, mk, init), bucket_(yr, y, init)].forEach(function (b) {
      b.count++; b.people[who] = 1; b.old_kg += num_(r.old_oil_kg); b.new_kg += num_(r.new_oil_kg);
    });
  });
  const years = yearsOf_(yrset);
  const year = pickYear_(q, years);
  oil.forEach(function (r) {
    if (String(r.date).slice(0, 4) !== year) return;
    const who = String(r.member_id || '') || String(r.name);
    const p = bucket_(per, who, function () { return { member_id: r.member_id, name: r.name, count: 0, old_kg: 0, new_kg: 0 }; });
    p.count++; p.old_kg += num_(r.old_oil_kg); p.new_kg += num_(r.new_oil_kg);
  });
  const fin = function (b) { return { count: b.count, people: Object.keys(b.people).length, old_kg: round2_(b.old_kg), new_kg: round2_(b.new_kg) }; };
  const empty = init();
  return {
    kind: 'oil', title: 'น้ำมันเก่าแลกน้ำมันใหม่', year: year, years: years,
    months: monthKeys_(year).map(function (mk) { const o = fin(mon[mk] || empty); o.month = mk; return o; }),
    yearly: years.slice().sort().filter(function (y) { return yr[y]; }).map(function (y) { const o = fin(yr[y]); o.year = y; return o; }),
    total: fin(yr[year] || empty),
    people: Object.keys(per).map(function (k) {
      const p = per[k];
      return { member_id: p.member_id, name: p.name, count: p.count, old_kg: round2_(p.old_kg), new_kg: round2_(p.new_kg) };
    }).sort(function (a, b) { return b.old_kg - a.old_kg; })
  };
}

function reportEvent_(q) {
  const ev = rows_('Events').filter(function (r) { return r.event_name === q.event_name; });
  const init = function () { return { checkins: 0, people: {}, days: {} }; };
  const mon = {}, yr = {}, per = {}, yrset = {};
  ev.forEach(function (r) {
    const d = String(r.date), y = d.slice(0, 4), mk = d.slice(0, 7);
    yrset[y] = 1;
    [bucket_(mon, mk, init), bucket_(yr, y, init)].forEach(function (b) { b.checkins++; b.people[r.member_id] = 1; b.days[d] = 1; });
  });
  const years = yearsOf_(yrset);
  const year = pickYear_(q, years);
  ev.forEach(function (r) {
    if (String(r.date).slice(0, 4) !== year) return;
    const p = bucket_(per, r.member_id, function () { return { member_id: r.member_id, name: r.name, count: 0 }; });
    p.count++;
  });
  const fin = function (b) { return { checkins: b.checkins, people: Object.keys(b.people).length, days: Object.keys(b.days).length }; };
  const empty = init();
  return {
    kind: 'event', title: 'กิจกรรม: ' + q.event_name, year: year, years: years,
    months: monthKeys_(year).map(function (mk) { const o = fin(mon[mk] || empty); o.month = mk; return o; }),
    yearly: years.slice().sort().filter(function (y) { return yr[y]; }).map(function (y) { const o = fin(yr[y]); o.year = y; return o; }),
    total: fin(yr[year] || empty),
    people: Object.keys(per).map(function (k) { return per[k]; }).sort(function (a, b) { return b.count - a.count; })
  };
}

// ===== คำสั่งต่าง ๆ =====
const ACTIONS = {
  ping: function () {
    return {
      activities: rows_('Activities').map(function (r) { return r.event_name; }),
      oil_ratio: OIL_RATIO,
      oil_bag_kg: OIL_BAG_KG,
      projects: PROJECTS,
      prices: priceInfo_()
    };
  },

  lookup: function (q) {
    const m = findMember_(q.key, q.project);
    return { member: withPhoto_(m), balance: round2_(balanceMap_(rows_('Bank'))[String(m.member_id)] || 0) };
  },

  register: function (q) {
    const name = String(q.name || '').trim();
    if (!name) throw new Error('กรุณากรอกชื่อ');
    proj_(q.project);
    const all = rows_('Members');
    let id = String(q.account_no || '').trim();
    if (id) {
      id = normAcc_(id, q.project);
      if (all.some(function (r) { return String(r.member_id) === id; })) throw new Error('เลขบัญชี ' + id + ' ถูกใช้แล้ว');
    } else {
      id = nextAcc_(all, q.project);
    }
    const code = String(q.member_code || '').trim();
    if (code && codeTaken_(all, q.project, code, '')) throw new Error('รหัสสมาชิก ' + code + ' ถูกใช้แล้ว');
    const m = {
      member_id: id, member_code: code, project: q.project, name: name, guardian: String(q.guardian || '').trim(),
      address: String(q.address || '').trim(), phone: String(q.phone || '').trim(),
      photo_id: q.photo ? savePhoto_(q.photo, id) : '', status: 'active', created_at: now_()
    };
    append_('Members', m);
    return { member: withPhoto_(m) };
  },

  updateMember: function (q) {
    const all = rows_('Members');
    const m = findMember_(q.member_id, q.project, all);
    const upd = {};
    if (q.name !== undefined && String(q.name).trim()) upd.name = String(q.name).trim();
    ['guardian', 'address', 'phone'].forEach(function (k) { if (q[k] !== undefined) upd[k] = String(q[k]).trim(); });
    if (q.member_code !== undefined) {
      const code = String(q.member_code).trim();
      if (code && codeTaken_(all, m.project, code, m.member_id)) throw new Error('รหัสสมาชิก ' + code + ' ถูกใช้แล้ว');
      upd.member_code = code;
    }
    if (q.photo) {
      if (m.photo_id) { try { DriveApp.getFileById(m.photo_id).setTrashed(true); } catch (e) {} }
      upd.photo_id = savePhoto_(q.photo, m.member_id);
    }
    updateMemberRow_(m.member_id, upd);
    return { member: withPhoto_(Object.assign({}, m, upd)) };
  },

  listMembers: function (q) {
    const list = rows_('Members').filter(function (r) { return !q.project || r.project === q.project; })
      .map(function (r) { return { member_id: r.member_id, member_code: r.member_code, project: r.project, name: r.name, guardian: r.guardian, status: r.status }; })
      .sort(function (a, b) { return String(a.member_id) < String(b.member_id) ? -1 : 1; });
    return { members: list };
  },

  bank: function (q) {
    const members = rows_('Members');
    const m = findMember_(q.member_id, q.project, members);
    const pj = proj_(m.project);
    if (m.status === 'closed') throw new Error('บัญชีนี้ปิดแล้ว (ถอนยอดทั้งหมดไปแล้ว)');
    const bal0 = balanceMap_(rows_('Bank'))[String(m.member_id)] || 0;
    let dep = num_(q.deposit), wd = num_(q.withdraw), kg = num_(q.weight);
    if (dep < 0 || wd < 0 || kg < 0) throw new Error('ตัวเลขต้องไม่ติดลบ');
    const itemsIn = Array.isArray(q.items) ? q.items : [];
    const lines = [];
    if (itemsIn.length) {
      if (q.close) throw new Error('การปิดบัญชีใช้พร้อมรายการขยะไม่ได้');
      const plist = priceList_(), bySeq = {};
      plist.forEach(function (p) { bySeq[p.seq] = p; });
      dep = 0; kg = 0;
      itemsIn.forEach(function (it, i) {
        const p = bySeq[num_(it.seq)];
        if (!p) throw new Error('ไม่พบรายการลำดับที่ ' + it.seq + ' (บรรทัดที่ ' + (i + 1) + ')');
        if (p.status === OFF_ || p.price === '') throw new Error('"' + p.item + '" งดรับซื้อ');
        const w = num_(it.weight);
        if (w <= 0) throw new Error('กรุณากรอกน้ำหนักของ "' + p.item + '"');
        const amt = round2_(w * p.price);
        lines.push({ seq: p.seq, category: p.category, item: p.item, weight_kg: round2_(w), price: p.price, amount: amt });
        dep += amt; kg += w;
      });
      dep = round2_(dep); kg = round2_(kg);
    }
    if (q.close) {
      if (pj.withdraw) throw new Error('โครงการนี้ถอนได้ตามปกติ ไม่ต้องใช้การปิดบัญชี');
      if (bal0 <= 0) throw new Error('ไม่มียอดคงเหลือให้ถอน');
      dep = 0; kg = 0; wd = round2_(bal0);
    } else {
      if (!pj.withdraw && wd > 0) throw new Error('โครงการนี้ถอนได้เฉพาะตอนจบโครงการ (ใช้ปุ่ม "ถอนยอดทั้งหมด")');
      if (dep === 0 && wd === 0) throw new Error('กรุณากรอกยอดฝากหรือยอดถอน');
      if (dep > 0 && kg <= 0) throw new Error('กรุณากรอกน้ำหนักขยะ (กก.) ที่ขาย');
    }
    const bal = round2_(bal0 + dep - wd);
    if (bal < 0) throw new Error('ยอดคงเหลือไม่พอ (มี ' + round2_(bal0) + ' บาท)');
    const ts = now_(), day = today_();
    const txn = 'R' + Utilities.formatDate(new Date(), TZ, 'yyyyMMdd-HHmmss') + ('0' + Math.floor(Math.random() * 100)).slice(-2);
    append_('Bank', {
      timestamp: ts, date: day, project: m.project, member_id: m.member_id, name: m.name,
      deposit_baht: dep, weight_kg: kg > 0 ? kg : '', withdraw_baht: wd, balance_after: bal, staff: q.staff || '', source: 'app', batch: '', txn: txn
    });
    if (lines.length) {
      writeRows_('Lines', lines.map(function (l) {
        return { txn: txn, timestamp: ts, date: day, project: m.project, member_id: m.member_id, name: m.name, seq: l.seq, category: l.category,
          item: l.item, weight_kg: l.weight_kg, price: l.price, amount: l.amount, staff: q.staff || '' };
      }));
    }
    if (q.close) updateMemberRow_(m.member_id, { status: 'closed' });
    return { member: withPhoto_(m), balance: bal, balance_before: round2_(bal0), closed: !!q.close, withdrawn: wd,
      txn: txn, date: day, time: ts.slice(11), deposit: dep, kg: round2_(kg), lines: lines, project_name: pj.name };
  },

  prices: function () {
    const l = priceList_(), info = priceInfo_();
    return { prices: l, count: info.count, date: info.date };
  },

  importPrices: function (q) {
    const rowsIn = q.rows || [];
    if (!rowsIn.length) throw new Error('ไม่พบข้อมูลในไฟล์');
    let defDate = today_();
    if (q.price_date) {
      defDate = parseDate_(q.price_date);
      if (!defDate) throw new Error('วันที่ของราคาไม่ถูกต้อง');
    }
    const res = normPriceRows_(rowsIn, defDate);
    const cur = {};
    priceList_().forEach(function (p) { cur[p.item.replace(/\s+/g, ' ').toLowerCase()] = p; });
    const added = [], changed = [], same = [], newKeys = {};
    res.rows.forEach(function (r) {
      const k = r.item.replace(/\s+/g, ' ').toLowerCase();
      newKeys[k] = 1;
      const o = cur[k];
      if (!o) added.push({ item: r.item, price: r.price, status: r.status });
      else if (String(o.price) !== String(r.price) || o.status !== r.status || o.seq !== r.seq) changed.push({ item: r.item, old_price: o.price, price: r.price, old_status: o.status, status: r.status, old_seq: o.seq, seq: r.seq });
      else same.push(1);
    });
    const removed = Object.keys(cur).filter(function (k) { return !newKeys[k]; }).map(function (k) { return { item: cur[k].item, price: cur[k].price }; });
    if (!q.dry) {
      if (res.errors.length) throw new Error('มี ' + res.errors.length + ' แถวที่ผิดพลาด กรุณาแก้ไฟล์ก่อน (ตารางราคาต้องถูกต้องทั้งหมดจึงจะบันทึกได้)');
      clearSheetData_('Prices');
      writeRows_('Prices', res.rows.sort(function (a, b) { return a.seq - b.seq; }));
    }
    return { dry: !!q.dry, total: rowsIn.length, ok: res.rows.length, errors: res.errors, added: added, changed: changed, removed: removed, same: same.length, price_date: defDate };
  },

  updatePrice: function (q) {
    const all = rows_('Prices');
    const seq = num_(q.seq);
    const r = all.filter(function (x) { return num_(x.seq) === seq; })[0];
    if (!r) throw new Error('ไม่พบรายการลำดับที่ ' + q.seq);
    const off = /งด/.test(String(q.status || ''));
    const upd = { status: off ? OFF_ : 'รับซื้อ', updated_at: now_(), price_date: today_() };
    if (off) upd.price = '';
    else {
      const p = num_(q.price);
      if (!(p > 0)) throw new Error('ราคาต้องมากกว่า 0');
      upd.price = p;
    }
    const s = sheet_('Prices'), v = s.getDataRange().getValues();
    for (let i = 1; i < v.length; i++) {
      if (num_(v[i][0]) === seq) {
        DEF.Prices.h.forEach(function (k, j) { if (upd[k] !== undefined) s.getRange(i + 1, j + 1).setValue(DEF.Prices.t.indexOf(k) >= 0 ? String(upd[k]) : upd[k]); });
        break;
      }
    }
    return { prices: priceList_() };
  },

  // ยอดน้ำมันเก่าที่ฝากไว้ของสมาชิก (กก.) ดูจากรายการล่าสุดของคนนั้น
  oilBalance: function (q) {
    const m = findMember_(q.key || q.member_id, '');
    return { member: withPhoto_(m), carry_kg: oilCarry_(m.member_id) };
  },

  oil: function (q) {
    const old = num_(q.old_kg);
    if (old <= 0) throw new Error('กรุณากรอกน้ำหนักน้ำมันเก่า');
    let m = null;
    if (String(q.member_id || '').trim()) m = findMember_(q.member_id, '');
    const name = m ? String(m.name) : String(q.name || '').trim();
    if (!name) throw new Error('กรุณากรอกชื่อ');
    // คิดเป็นกรัมทั้งหมด กันเลขทศนิยมคลาดเคลื่อน
    const g = function (kg) { return Math.round(kg * 1000); };
    const perBag = OIL_RATIO * OIL_BAG_KG * 1000;           // น้ำมันเก่าที่ใช้ต่อ 1 ถุง (กรัม)
    const before = m ? g(oilCarry_(m.member_id)) : 0;
    const total = before + g(old);
    const maxBags = Math.floor(total / perBag);
    let bags = (q.bags === '' || q.bags === undefined || q.bags === null) ? maxBags : num_(q.bags);
    if (bags < 0 || bags !== Math.floor(bags)) throw new Error('จำนวนถุงต้องเป็นจำนวนเต็ม');
    if (bags > maxBags) throw new Error('แลกได้สูงสุด ' + maxBags + ' ถุง');
    const left = total - bags * perBag;                      // เศษที่เหลือ (กรัมน้ำมันเก่า)
    const keep = m ? left : 0;                               // ไม่ใช่สมาชิก: ไม่ฝากเศษ
    const lost = m ? 0 : left;
    const ts = now_(), day = today_();
    const txn = 'O' + Utilities.formatDate(new Date(), TZ, 'yyyyMMdd-HHmmss') + ('0' + Math.floor(Math.random() * 100)).slice(-2);
    const newKg = bags * OIL_BAG_KG;
    append_('Oil', {
      timestamp: ts, date: day, member_id: m ? m.member_id : '', name: name,
      address: q.address || (m ? m.address : '') || '', phone: q.phone || (m ? m.phone : '') || '',
      old_oil_kg: old, new_oil_kg: newKg, staff: q.staff || '',
      carry_before_kg: before / 1000, carry_after_kg: keep / 1000, bags: bags, txn: txn
    });
    return {
      txn: txn, date: day, time: ts.slice(11), name: name, member_id: m ? m.member_id : '', is_member: !!m,
      old_kg: old, carry_before_kg: before / 1000, total_old_kg: total / 1000,
      bags: bags, new_kg: newKg, carry_after_kg: keep / 1000, carry_after_new_kg: keep / 1000 / OIL_RATIO,
      lost_old_kg: lost / 1000, max_bags: maxBags, bag_kg: OIL_BAG_KG, ratio: OIL_RATIO
    };
  },

  addActivity: function (q) {
    const name = String(q.name || '').trim();
    if (!name) throw new Error('กรุณากรอกชื่อกิจกรรม');
    const exists = rows_('Activities').some(function (r) { return r.event_name === name; });
    if (!exists) append_('Activities', { event_name: name, created_at: now_() });
    return { activities: rows_('Activities').map(function (r) { return r.event_name; }) };
  },

  checkin: function (q) {
    const ev = String(q.event_name || '').trim();
    if (!ev) throw new Error('กรุณาเลือกกิจกรรม');
    const m = findMember_(q.member_id, '');
    const d = today_();
    const prev = rows_('Events').filter(function (r) {
      return r.event_name === ev && String(r.member_id) === m.member_id && String(r.date) === d;
    })[0];
    const photo = photoData_(m.photo_id);
    const base = { name: m.name, photo: photo, member_id: m.member_id, project: m.project, event_name: ev, date: d };
    if (prev) return Object.assign(base, { duplicate: true, time: String(prev.time) });
    const t = time_();
    append_('Events', { timestamp: now_(), date: d, time: t, event_name: ev, member_id: m.member_id, name: m.name });
    return Object.assign(base, { duplicate: false, time: t });
  },

  history: function (q) {
    const type = { bank: 'Bank', lines: 'Lines', oil: 'Oil', events: 'Events', members: 'Members' }[q.type];
    if (!type) throw new Error('ประเภทข้อมูลไม่ถูกต้อง');
    let list = rows_(type);
    if (q.member_id) {
      const id = String(q.member_id).toUpperCase();
      list = list.filter(function (r) { return String(r.member_id).toUpperCase() === id; });
    }
    if (q.project) list = list.filter(function (r) { return r.project === q.project; });
    if (q.event_name) list = list.filter(function (r) { return r.event_name === q.event_name; });
    list.reverse();
    const h = DEF[type].h.filter(function (k) { return k !== 'photo_id'; });
    return {
      headers: h,
      total: list.length,
      rows: list.slice(0, 200).map(function (r) { return h.map(function (k) { return r[k]; }); })
    };
  },

  memberHistory: function (q) {
    const m = findMember_(q.key, q.project);
    const mine = rows_('Bank').filter(function (r) { return String(r.member_id) === String(m.member_id); });
    mine.sort(function (a, b) {
      const x = String(a.date) + String(a.timestamp), y = String(b.date) + String(b.timestamp);
      return x < y ? 1 : (x > y ? -1 : 0);
    });
    const years = {};
    let dep = 0, wd = 0, kg = 0;
    mine.forEach(function (r) {
      const y = String(r.date).slice(0, 4);
      const o = years[y] || (years[y] = { year: y, count: 0, deposit: 0, withdraw: 0, kg: 0 });
      const d1 = num_(r.deposit_baht), w1 = num_(r.withdraw_baht), k1 = num_(r.weight_kg);
      if (d1 > 0) o.count++;
      o.deposit += d1; o.withdraw += w1; o.kg += k1;
      dep += d1; wd += w1; kg += k1;
    });
    return {
      member: withPhoto_(m),
      balance: round2_(dep - wd),
      total: { deposit: round2_(dep), withdraw: round2_(wd), kg: round2_(kg), count: mine.length },
      years: Object.keys(years).sort().map(function (y) {
        const o = years[y];
        return { year: o.year, count: o.count, deposit: round2_(o.deposit), withdraw: round2_(o.withdraw), kg: round2_(o.kg) };
      }),
      rows: mine.slice(0, 500).map(function (r) {
        return { date: r.date, deposit: num_(r.deposit_baht), kg: r.weight_kg === '' ? '' : num_(r.weight_kg), withdraw: num_(r.withdraw_baht), source: r.source };
      }),
      shown: Math.min(500, mine.length)
    };
  },

  importMembers: function (q) { return importMembers_(q); },
  importSales: function (q) { return importSales_(q); },
  undoImport: function (q) { return undoImport_(q); },
  imports: function () {
    return { imports: rows_('Imports').reverse().slice(0, 50) };
  },

  report: function (q) {
    if (q.kind === 'bank') return reportBank_(q);
    if (q.kind === 'items') return reportItems_(q);
    if (q.kind === 'oil') return reportOil_(q);
    if (q.kind === 'event') return reportEvent_(q);
    throw new Error('ประเภทรายงานไม่ถูกต้อง');
  },

  summary: function () {
    const members = rows_('Members'), bank = rows_('Bank'), oil = rows_('Oil'), ev = rows_('Events');
    const out = { members: {}, bank: {}, oil: {}, events: {} };
    Object.keys(PROJECTS).forEach(function (p) {
      out.members[p] = members.filter(function (r) { return r.project === p; }).length;
      const rows = bank.filter(function (r) { return r.project === p; });
      const months = {};
      let dep = 0, wd = 0, kg = 0;
      rows.forEach(function (r) {
        const k = String(r.date).slice(0, 7);
        const o = months[k] || (months[k] = { deposit: 0, withdraw: 0, kg: 0 });
        o.deposit += num_(r.deposit_baht); o.withdraw += num_(r.withdraw_baht); o.kg += num_(r.weight_kg);
        dep += num_(r.deposit_baht); wd += num_(r.withdraw_baht); kg += num_(r.weight_kg);
      });
      out.bank[p] = { deposit: round2_(dep), withdraw: round2_(wd), balance: round2_(dep - wd), kg: round2_(kg), count: rows.length, months: months };
    });
    const oilMonths = {};
    let oldKg = 0, newKg = 0;
    oil.forEach(function (r) {
      const k = String(r.date).slice(0, 7);
      oilMonths[k] = (oilMonths[k] || 0) + num_(r.old_oil_kg);
      oldKg += num_(r.old_oil_kg); newKg += num_(r.new_oil_kg);
    });
    out.oil = { old_kg: round2_(oldKg), new_kg: round2_(newKg), count: oil.length, months: oilMonths };
    ev.forEach(function (r) { out.events[r.event_name] = (out.events[r.event_name] || 0) + 1; });
    return out;
  }
};

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return out_({ ok: true, message: 'ระบบ อบต. ทำงานปกติ' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const q = JSON.parse(e.postData.contents);
    if (String(q.pin) !== String(PIN)) return out_({ ok: false, error: 'รหัสผ่านไม่ถูกต้อง' });
    const fn = ACTIONS[q.action];
    if (!fn) return out_({ ok: false, error: 'ไม่รู้จักคำสั่ง' });
    return out_(Object.assign({ ok: true }, fn(q)));
  } catch (err) {
    return out_({ ok: false, error: String(err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}
