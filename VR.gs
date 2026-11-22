// 📄 ไฟล์: VR.gs — การขอใช้แว่น VR (สถานที่ใช้ / จำนวนแว่น / เรื่อง / วันเวลา / ห้อง) + ตั้งค่าโดย Admin
// - ตั้งค่าเก็บในแท็บ VR_Settings (สร้างให้อัตโนมัติ)
//     คอลัมน์ D  = เรื่อง (โปรแกรม VR)
//     คอลัมน์ F:H = คลังแว่นแยกวิทยาเขต (ชื่อ | จำนวนทั้งหมด | ไม่พร้อมใช้งาน)  ← แยก/เพิ่มวิทยาเขตได้จากหน้า Admin
//     คอลัมน์ A:B = ยอดรวมทุกวิทยาเขต (ระบบเขียนให้เอง ใช้ดูอย่างเดียว)
// - รายละเอียดการจองเก็บในชีต Requests คอลัมน์ "VR ..." (เพิ่มต่อท้ายให้อัตโนมัติเมื่อมีคำขอ VR ครั้งแรก)
// - การจัดสรรแว่น: ใช้แว่นของวิทยาเขตที่ใช้งานก่อน ไม่พอจึงยืมจากวิทยาเขตอื่นมาเติม (บันทึกในคอลัมน์ "VR จัดสรรแว่น")
//     • แว่นในวิทยาเขตเดียวกัน กันไว้เฉพาะช่วงเวลาที่ใช้ (หมดเวลาแล้วว่างเอง ไม่ต้องกดคืน)
//     • แว่นที่ยืมข้ามวิทยาเขต กันไว้ "ทั้งวัน" ที่วิทยาเขตต้นทาง (เผื่อเวลาขนย้ายไป-กลับ)
//     • คำขอที่ยกเลิกแล้ว ไม่นับ (คืนแว่นทันที)
// - ต้องขอล่วงหน้าอย่างน้อย VR_LEAD_WORKDAYS วันทำการ (ไม่นับเสาร์-อาทิตย์ และวันหยุดในแท็บ Holidays)

const VR_SHEET_NAME = 'VR_Settings';
const VR_LEAD_WORKDAYS = 7;
const VR_MAX_COUNT = 18;                       // ขอได้ไม่เกินครั้งละ 18 อัน
const VR_OPEN_MIN = 8 * 60, VR_CLOSE_MIN = 16 * 60; // ใช้งานได้ 08:00–16:00 น. (เวลาราชการ เผื่อเตรียม/เก็บอุปกรณ์)
const VR_DEFAULT_TOTAL = 18;
const VR_DEFAULT_SITE = 'คลังกลาง (ยังไม่แยกวิทยาเขต)';
const VR_DEFAULT_TOPICS = ['Mixed Reality: Head to toe', 'Mixed Reality: Cardiopulmonary Resuscitation', 'Triage Sieve & Sort'];
const VR_PLACES = ['ศาลายา', 'พญาไท'];   // ตัวเลือก "สถานที่ใช้" ในฟอร์ม (+ ชื่อวิทยาเขตในคลัง + อื่นๆ)
const VR_COLS = ['VR วันที่ใช้', 'VR เวลาเริ่ม', 'VR เวลาสิ้นสุด', 'VR จำนวนแว่น', 'VR เรื่อง', 'VR ห้อง', 'VR จำนวนผู้เรียน', 'VR สถานที่ใช้', 'VR จัดสรรแว่น'];

/** อ่านค่าตั้งค่า (สร้างแท็บ/ตารางวิทยาเขตพร้อมค่าเริ่มต้นถ้ายังไม่มี) */
function vrSettings_() {
  const ss = getSS_();
  let s = ss.getSheetByName(VR_SHEET_NAME);
  if (!s) {
    s = ss.insertSheet(VR_SHEET_NAME);
    s.getRange(1, 1, 3, 2).setValues([['รายการ (รวมทุกวิทยาเขต)', 'ค่า'], ['จำนวนแว่นทั้งหมด', VR_DEFAULT_TOTAL], ['ไม่พร้อมใช้งาน (ชำรุด/ซ่อม)', 0]]);
    s.getRange(1, 4, VR_DEFAULT_TOPICS.length + 1, 1).setValues([['เรื่อง (โปรแกรม VR)']].concat(VR_DEFAULT_TOPICS.map(t => [t])));
    s.setFrozenRows(1);
  }
  let v = s.getDataRange().getValues();
  // ยังไม่มีตารางวิทยาเขต → สร้างจากยอดเดิมในคอลัมน์ B (ข้อมูลเดิมไม่หาย)
  if (!String((v[0] && v[0][5]) || '').trim()) {
    const t0 = Math.max(0, parseInt(v[1] && v[1][1], 10) || 0), b0 = Math.max(0, parseInt(v[2] && v[2][1], 10) || 0);
    s.getRange(1, 6, 2, 3).setValues([['วิทยาเขต (คลังแว่น)', 'จำนวนทั้งหมด', 'ไม่พร้อมใช้งาน'], [VR_DEFAULT_SITE, t0, Math.min(t0, b0)]]);
    v = s.getDataRange().getValues();
  }
  const topics = [], sites = [];
  for (let i = 1; i < v.length; i++) {
    const t = v[i][3] === undefined || v[i][3] === null ? '' : String(v[i][3]).trim();
    if (t && topics.indexOf(t) === -1) topics.push(t);
    const n = String(v[i][5] === undefined || v[i][5] === null ? '' : v[i][5]).trim();
    if (n && !sites.some(x => x.name === n)) {
      const tot = Math.max(0, parseInt(v[i][6], 10) || 0), br = Math.min(tot, Math.max(0, parseInt(v[i][7], 10) || 0));
      sites.push({ name: n, total: tot, broken: br, ready: tot - br });
    }
  }
  const sum = k => sites.reduce((a, x) => a + x[k], 0);
  const places = VR_PLACES.slice();
  sites.forEach(x => { if (x.name !== VR_DEFAULT_SITE && places.indexOf(x.name) === -1) places.push(x.name); });
  return { sites: sites, total: sum('total'), broken: sum('broken'), ready: sum('ready'), topics: topics, places: places };
}

/** วันแรกที่จองได้ (ล่วงหน้า VR_LEAD_WORKDAYS วันทำการ) → 'yyyy-MM-dd' */
function vrMinDate_() { return ymd_(addWorkingDays_(new Date(), VR_LEAD_WORKDAYS, getHolidays_())); }

const vrTime_ = (t) => { const m = /^(\d{1,2}):(\d{2})/.exec(String(t || '')); return m ? Number(m[1]) * 60 + Number(m[2]) : NaN; };
const vrTxt_ = (v) => v instanceof Date ? (v.getFullYear() < 1900 ? Utilities.formatDate(v, 'GMT+7', 'HH:mm') : ymd_(v)) : String(v === undefined || v === null ? '' : v).trim();

/** ตำแหน่งคอลัมน์ VR ในชีต Requests (create=true → เพิ่มคอลัมน์ที่ขาดต่อท้าย และตั้งเป็นข้อความธรรมดา) */
function vrCols_(sheet, create) {
  const lastCol = Math.max(1, sheet.getLastColumn());
  const head = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());
  const out = {};
  let next = lastCol + 1;
  VR_COLS.forEach(name => {
    let i = head.indexOf(name);
    if (i === -1 && create) {
      sheet.getRange(1, next).setValue(name).setFontWeight('bold');
      sheet.getRange(2, next, Math.max(1, sheet.getMaxRows() - 1), 1).setNumberFormat('@');
      i = next - 1; next++;
    }
    out[name] = i === -1 ? 0 : i + 1;
  });
  return out;
}

/** "ศาลายา:10, พญาไท:5" ↔ { ศาลายา: 10, พญาไท: 5 } */
function vrAllocParse_(txt) {
  const o = {};
  String(txt || '').split(/\s*,\s*/).forEach(p => { const m = /^(.*):\s*(\d+)$/.exec(p.trim()); if (m && m[1].trim()) o[m[1].trim()] = (o[m[1].trim()] || 0) + Number(m[2]); });
  return o;
}
function vrAllocText_(o) { return Object.keys(o).filter(k => o[k] > 0).map(k => k + ':' + o[k]).join(', '); }

/** ช่วงเวลาที่แว่นแต่ละวิทยาเขตถูกใช้ในวันนั้น → { site: [{s, e, n}] } (ยืมข้ามวิทยาเขต = ทั้งวัน 0–1440) */
function vrDayUsage_(date, cfg) {
  const sheet = getRequestSheet();
  const c = vrCols_(sheet, false);
  const use = {};
  cfg.sites.forEach(x => { use[x.name] = []; });
  if (!c['VR วันที่ใช้'] || !c['VR จำนวนแว่น']) return use;
  const st = getReqHeaderMap(sheet).status;
  sheet.getDataRange().getValues().slice(1).forEach(r => {
    if (vrTxt_(r[c['VR วันที่ใช้'] - 1]) !== date) return;
    if (st > 0 && String(r[st - 1]).trim() === 'ยกเลิก') return;
    let s = vrTime_(vrTxt_(r[c['VR เวลาเริ่ม'] - 1])), e = vrTime_(vrTxt_(r[c['VR เวลาสิ้นสุด'] - 1]));
    if (isNaN(s) || isNaN(e) || e <= s) { s = 0; e = 1440; }
    const place = c['VR สถานที่ใช้'] ? vrTxt_(r[c['VR สถานที่ใช้'] - 1]) : '';
    const home = vrHomeSite_(place, cfg);
    const alloc = vrAllocFix_(c['VR จัดสรรแว่น'] ? vrTxt_(r[c['VR จัดสรรแว่น'] - 1]) : '', Number(r[c['VR จำนวนแว่น'] - 1]) || 0, home, cfg);
    Object.keys(alloc).forEach(site => {
      if (!use[site]) use[site] = [];
      const local = site === home || (!home && cfg.sites.length === 1);
      use[site].push(local ? { s: s, e: e, n: alloc[site] } : { s: 0, e: 1440, n: alloc[site] });
    });
  });
  return use;
}

/** การจัดสรรของคำขอเดิม: ถ้าเป็นคำขอก่อนแยกวิทยาเขต หรือชื่อวิทยาเขตถูกเปลี่ยน/ลบ → นับเป็นแว่นของวิทยาเขตที่ใช้ (หรือวิทยาเขตแรก) */
function vrAllocFix_(txt, count, home, cfg) {
  const raw = vrAllocParse_(txt), out = {};
  const fallback = home || (cfg.sites.length ? cfg.sites[0].name : '');
  if (!Object.keys(raw).length) { if (fallback) out[fallback] = count; return out; }
  Object.keys(raw).forEach(k => { const t = cfg.sites.some(x => x.name === k) ? k : fallback; if (t) out[t] = (out[t] || 0) + raw[k]; });
  return out;
}

/** จำนวนสูงสุดที่ถูกใช้พร้อมกันในช่วง [ws, we) */
function vrPeak_(list, ws, we) {
  const pts = [ws];
  list.forEach(x => { if (x.s > ws && x.s < we) pts.push(x.s); });
  let peak = 0;
  pts.forEach(p => { const n = list.reduce((a, x) => a + (x.s <= p && p < x.e ? x.n : 0), 0); if (n > peak) peak = n; });
  return peak;
}

/** วิทยาเขตต้นทางของสถานที่ใช้ (ชื่อตรงกับคลัง หรือมีคลังเดียว) */
function vrHomeSite_(place, cfg) {
  place = String(place || '').trim();
  const hit = cfg.sites.find(x => x.name === place);
  if (hit) return hit.name;
  return cfg.sites.length === 1 ? cfg.sites[0].name : '';
}

/** จำนวนว่างแยกวิทยาเขต + การจัดสรรที่แนะนำ สำหรับสถานที่/ช่วงเวลา */
function vrAvailability_(date, start, end, place, cfg) {
  const use = vrDayUsage_(date, cfg);
  const s = vrTime_(start), e = vrTime_(end);
  const home = vrHomeSite_(place, cfg);
  const sites = cfg.sites.map(x => {
    const local = x.name === home;
    const busy = local ? vrPeak_(use[x.name] || [], s, e) : vrPeak_(use[x.name] || [], 0, 1440);  // ยืม = ต้องว่างทั้งวัน
    return { name: x.name, ready: x.ready, free: Math.max(0, x.ready - busy), local: local };
  });
  sites.sort((a, b) => (b.local - a.local) || (b.free - a.free));
  return { home: home, sites: sites, max: sites.reduce((a, x) => a + x.free, 0) };
}

/** จัดสรรจำนวนที่ขอ: วิทยาเขตที่ใช้ก่อน แล้วยืมที่ว่างมากที่สุดก่อน */
function vrAllocate_(count, av) {
  const alloc = {}; let left = count;
  av.sites.forEach(x => { if (left > 0 && x.free > 0) { const n = Math.min(left, x.free); alloc[x.name] = n; left -= n; } });
  return left > 0 ? null : alloc;
}

/** (หน้าฟอร์ม) ข้อมูลแว่น VR + จำนวนที่ยังว่างในช่วงเวลา/สถานที่ที่เลือก */
function getVrInfo(date, start, end, place) {
  const cfg = vrSettings_();
  const minDate = vrMinDate_();
  const out = { total: cfg.total, broken: cfg.broken, ready: cfg.ready, topics: cfg.topics, places: cfg.places,
    sites: cfg.sites.map(x => ({ name: x.name, total: x.total, ready: x.ready })),
    minDate: minDate, minDateTh: thDate_(minDate), leadDays: VR_LEAD_WORKDAYS };
  if (date && start && end && vrTime_(start) < vrTime_(end)) {
    const av = vrAvailability_(String(date), start, end, place, cfg);
    out.available = av.max; out.siteFree = av.sites; out.home = av.home;
    out.booked = Math.max(0, cfg.ready - av.max);
  }
  return out;
}

/** สรุปรายละเอียดการจองเป็นข้อความ (ใช้ในรายละเอียดเพิ่มเติม / อีเมล) */
function vrSummary_(vr) {
  const moves = (vr.transfers || []).map(t => t.from + ' ' + t.n + ' อัน').join(', ');
  return 'สถานที่ใช้: ' + vr.place + ' | วันที่ใช้ ' + thDate_(vr.date) + ' เวลา ' + vr.start + '–' + vr.end + ' น. | จำนวนแว่น ' + vr.count + ' อัน' +
    (moves ? ' (ยืมจาก ' + moves + ')' : '') + ' | ผู้เรียน ' + vr.participants + ' คน | เรื่อง: ' + vr.topics.join(', ') + ' | ห้อง: ' + vr.room;
}

/** ตรวจคำขอ VR ฝั่งเซิร์ฟเวอร์ (เรียกภายใต้ Lock) → คืนค่าที่ทำความสะอาดแล้ว + การจัดสรรแว่น */
function vrValidate_(vr) {
  if (!vr) throw new Error('กรุณากรอกรายละเอียดการใช้แว่น VR');
  const cfg = vrSettings_();
  let place = String(vr.place || '').trim();
  if (place === 'อื่นๆ') {
    const other = String(vr.placeOther || '').trim().slice(0, 150);
    if (!other) throw new Error('กรุณาระบุสถานที่ใช้งาน (อื่นๆ)');
    place = 'อื่นๆ: ' + other;
  }
  const out = {
    place: place,
    date: String(vr.date || '').trim(), start: String(vr.start || '').trim(), end: String(vr.end || '').trim(),
    count: parseInt(vr.count, 10), participants: parseInt(vr.participants, 10), room: String(vr.room || '').trim().slice(0, 200),
    topics: (vr.topics || []).map(t => String(t).trim()).filter(t => t)
  };
  if (!out.place) throw new Error('กรุณาเลือกสถานที่ใช้งาน');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(out.date)) throw new Error('กรุณาเลือกวันที่ใช้แว่น VR');
  if (out.date < vrMinDate_()) throw new Error('ต้องขอใช้แว่น VR ล่วงหน้าอย่างน้อย ' + VR_LEAD_WORKDAYS + ' วันทำการ');
  if (isNaN(vrTime_(out.start)) || isNaN(vrTime_(out.end)) || vrTime_(out.start) >= vrTime_(out.end)) throw new Error('กรุณาระบุเวลาเริ่ม-สิ้นสุดให้ถูกต้อง');
  if (vrTime_(out.start) < VR_OPEN_MIN || vrTime_(out.end) > VR_CLOSE_MIN) throw new Error('ใช้งานแว่น VR ได้เฉพาะเวลาราชการ 08:00–16:00 น.');
  if (!out.topics.length) throw new Error('กรุณาเลือกเรื่องที่ใช้อย่างน้อย 1 เรื่อง');
  const bad = out.topics.filter(t => cfg.topics.indexOf(t) === -1);
  if (bad.length) throw new Error('ไม่พบเรื่อง: ' + bad.join(', ') + ' (อาจถูกลบไปแล้ว กรุณาโหลดหน้าใหม่)');
  if (!out.room) throw new Error('กรุณาระบุห้องที่จองไว้');
  if (vr.roomBooked !== true) throw new Error('กรุณาจองห้องให้เรียบร้อยก่อน แล้วติ๊กยืนยัน "จองห้องเรียบร้อยแล้ว"');
  if (!(out.count >= 1)) throw new Error('กรุณาระบุจำนวนแว่นอย่างน้อย 1 อัน');
  if (out.count > VR_MAX_COUNT) throw new Error('จำนวนแว่นต้องไม่เกิน ' + VR_MAX_COUNT + ' อัน');
  if (!(out.participants >= 1 && out.participants <= 2000)) throw new Error('กรุณาระบุจำนวนผู้เรียน');
  const av = vrAvailability_(out.date, out.start, out.end, out.place, cfg);
  const alloc = vrAllocate_(out.count, av);
  if (!alloc) throw new Error('แว่น VR ในช่วงเวลานี้ขอได้สูงสุด ' + av.max + ' อัน (' + av.sites.map(x => x.name + ' ว่าง ' + x.free).join(', ') + ') กรุณาลดจำนวนหรือเลือกช่วงเวลาอื่น');
  out.alloc = alloc;
  out.home = av.home;
  out.transfers = Object.keys(alloc).filter(k => k !== av.home && !(cfg.sites.length === 1)).map(k => ({ from: k, n: alloc[k] }));
  return out;
}

/** บันทึกรายละเอียด VR ลงแถวคำขอ */
function vrWrite_(sheet, row, vr) {
  const c = vrCols_(sheet, true);
  const vals = { 'VR วันที่ใช้': vr.date, 'VR เวลาเริ่ม': vr.start, 'VR เวลาสิ้นสุด': vr.end, 'VR จำนวนแว่น': vr.count, 'VR เรื่อง': vr.topics.join(', '),
    'VR ห้อง': vr.room, 'VR จำนวนผู้เรียน': vr.participants, 'VR สถานที่ใช้': vr.place, 'VR จัดสรรแว่น': vrAllocText_(vr.alloc || {}) };
  Object.keys(vals).forEach(k => { if (c[k]) sheet.getRange(row, c[k]).setNumberFormat('@').setValue(String(vals[k])); });
}

/* ===== Admin: ตั้งค่าแว่น VR ===== */
function getVrSettings(token) {
  requireSession_(token, ['admin']);
  return vrSettings_();
}

/** cfg = { sites: [{name, total, broken}], topics: [...] } */
function saveVrSettings(cfg, token) {
  const sess = requireSession_(token, ['admin']);
  const sites = [];
  ((cfg && cfg.sites) || []).forEach(x => {
    const name = String((x && x.name) || '').trim().slice(0, 80);
    if (!name) return;
    if (sites.some(y => y.name === name)) throw new Error('ชื่อวิทยาเขตซ้ำ: ' + name);
    if (/[,:]/.test(name)) throw new Error('ชื่อวิทยาเขตห้ามมีเครื่องหมาย , หรือ :');
    const total = parseInt(x.total, 10), broken = parseInt(x.broken, 10);
    if (!(total >= 0 && total <= 999)) throw new Error('จำนวนแว่นทั้งหมดของ ' + name + ' ไม่ถูกต้อง');
    if (!(broken >= 0 && broken <= total)) throw new Error('จำนวนที่ไม่พร้อมใช้งานของ ' + name + ' ต้องอยู่ระหว่าง 0 ถึง ' + total);
    sites.push({ name: name, total: total, broken: broken });
  });
  if (!sites.length) throw new Error('ต้องมีวิทยาเขตอย่างน้อย 1 แห่ง');
  const topics = [];
  ((cfg && cfg.topics) || []).forEach(t => { t = String(t || '').trim().slice(0, 150); if (t && topics.indexOf(t) === -1) topics.push(t); });
  if (!topics.length) throw new Error('ต้องมีเรื่องอย่างน้อย 1 เรื่อง');
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const before = vrSettings_(); // สร้างแท็บ/ตารางถ้ายังไม่มี
    const s = getSS_().getSheetByName(VR_SHEET_NAME);
    const last = Math.max(s.getLastRow(), topics.length + 1, sites.length + 1);
    s.getRange(2, 4, last - 1, 1).clearContent();
    s.getRange(2, 4, topics.length, 1).setValues(topics.map(t => [t]));
    s.getRange(2, 6, last - 1, 3).clearContent();
    s.getRange(2, 6, sites.length, 3).setValues(sites.map(x => [x.name, x.total, x.broken]));
    const tot = sites.reduce((a, x) => a + x.total, 0), br = sites.reduce((a, x) => a + x.broken, 0);
    s.getRange(2, 2, 2, 1).setValues([[tot], [br]]);
    try {
      logAction_(sess.user, 'ตั้งค่าแว่น VR', 'VR_Settings',
        'ก่อน: ' + before.sites.map(x => x.name + ' ' + x.total + '/' + x.broken).join(', ') +
        ' → หลัง: ' + sites.map(x => x.name + ' ' + x.total + '/' + x.broken).join(', ') + ' (ทั้งหมด/ไม่พร้อมใช้) | เรื่อง: ' + topics.join(', '));
    } catch (e) {}
  } finally { lock.releaseLock(); }
  return vrSettings_();
}

/* ===== ดัชบอร์ด: สรุปการใช้แว่น VR (เฉพาะคำขอ VR ที่ไม่ถูกยกเลิก ภายใต้ตัวกรองเดียวกับดัชบอร์ด) ===== */
function vrDashStats_(rows, sheet, g, lvOf) {
  const cfg = vrSettings_();
  const c = vrCols_(sheet, false);
  const col = (r, k) => c[k] ? vrTxt_(r[c[k] - 1]) : '';
  const vrRows = rows.filter(r => String(g(r, 'system') || '').trim() === 'แว่น VR' && String(g(r, 'status') || '').trim() !== 'ยกเลิก');
  const out = { total: cfg.total, ready: cfg.ready, broken: cfg.broken, requests: vrRows.length, withDetail: 0,
    sites: cfg.sites.map(x => ({ name: x.name, total: x.total, ready: x.ready, broken: x.broken, glasses: 0, lent: 0 })),
    participants: 0, glasses: 0, hours: 0, glassHours: 0, utilSum: 0, nearFull: 0, maxCount: 0, transfers: 0, moves: {},
    topics: {}, levels: {}, courses: {}, places: {}, months: {}, weekdays: [0, 0, 0, 0, 0, 0, 0], upcoming: [] };
  cfg.topics.forEach(t => { out.topics[t] = { req: 0, participants: 0 }; });
  const siteOf = n => out.sites.find(x => x.name === n);
  const today = ymd_(new Date());
  vrRows.forEach(r => {
    const date = col(r, 'VR วันที่ใช้');
    const cnt = Number(col(r, 'VR จำนวนแว่น')) || 0;
    const ppl = Number(col(r, 'VR จำนวนผู้เรียน')) || 0;
    const course = String(g(r, 'course') || '').trim();
    const cKey = course && course !== '-' ? course : 'ไม่ระบุรายวิชา';
    const lv = course && course !== '-' ? lvOf(r) : 'ไม่ระบุระดับ';
    const add = (obj, k) => { obj[k] = obj[k] || { req: 0, participants: 0 }; obj[k].req++; obj[k].participants += ppl; };
    add(out.levels, lv); add(out.courses, cKey);
    if (!date) return;   // คำขอ VR รุ่นเก่าที่ยังไม่มีรายละเอียดการจอง
    out.withDetail++;
    const place = col(r, 'VR สถานที่ใช้') || 'ไม่ระบุ';
    add(out.places, place.indexOf('อื่นๆ') === 0 ? 'อื่นๆ' : place);
    const home = vrHomeSite_(place, cfg);
    const alloc = vrAllocFix_(col(r, 'VR จัดสรรแว่น'), cnt, home, cfg);
    let moved = false;
    Object.keys(alloc).forEach(k => {
      const st = siteOf(k); if (st) st.glasses += alloc[k];
      if (k !== home && cfg.sites.length > 1) { moved = true; if (st) st.lent += alloc[k]; const key = k + ' → ' + (home || place); out.moves[key] = (out.moves[key] || 0) + 1; }
    });
    if (moved) out.transfers++;
    const s = vrTime_(col(r, 'VR เวลาเริ่ม')), e = vrTime_(col(r, 'VR เวลาสิ้นสุด'));
    const hrs = (!isNaN(s) && !isNaN(e) && e > s) ? (e - s) / 60 : 0;
    out.participants += ppl; out.glasses += cnt; out.hours += hrs; out.glassHours += cnt * hrs;
    if (cfg.ready > 0) { out.utilSum += Math.min(1, cnt / cfg.ready); if (cnt >= cfg.ready * 0.8) out.nearFull++; }
    out.maxCount = Math.max(out.maxCount, cnt);
    col(r, 'VR เรื่อง').split(/\s*,\s*/).filter(Boolean).forEach(t => add(out.topics, t));
    out.months[date.slice(0, 7)] = (out.months[date.slice(0, 7)] || 0) + 1;
    const dow = new Date(date + 'T12:00:00+07:00').getUTCDay(); out.weekdays[dow]++;
    if (date >= today) out.upcoming.push({ date: date, dateTh: thDate_(date), start: col(r, 'VR เวลาเริ่ม'), end: col(r, 'VR เวลาสิ้นสุด'),
      count: cnt, participants: ppl, topics: col(r, 'VR เรื่อง'), room: col(r, 'VR ห้อง'), course: cKey, place: place,
      alloc: vrAllocText_(alloc).replace(/:/g, ' ').replace(/,/g, ' +'), moved: moved, status: String(g(r, 'status') || '') });
  });
  const list = (o) => Object.keys(o).map(k => ({ name: k, req: o[k].req, participants: o[k].participants })).sort((a, b) => b.req - a.req || b.participants - a.participants);
  out.topics = list(out.topics); out.levels = list(out.levels); out.courses = list(out.courses).slice(0, 10); out.places = list(out.places);
  out.moves = Object.keys(out.moves).map(k => ({ name: k, n: out.moves[k] })).sort((a, b) => b.n - a.n);
  out.months = Object.keys(out.months).sort().map(k => ({ ym: k, req: out.months[k] }));
  out.upcoming.sort((a, b) => (a.date + a.start).localeCompare(b.date + b.start)); out.upcoming = out.upcoming.slice(0, 8);
  out.avgUtilPct = out.withDetail ? Math.round(out.utilSum / out.withDetail * 100) : 0;
  out.hours = Math.round(out.hours * 10) / 10; out.glassHours = Math.round(out.glassHours * 10) / 10;
  delete out.utilSum;
  return out;
}
