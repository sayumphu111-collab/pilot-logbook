// logic.js — ตรรกะล้วน ไม่แตะ DOM / Firebase (ทดสอบด้วย Node ได้)
// Data Model v2: aircraftId คือ primary key, ชื่อเป็น display/legacy compatibility

export const DUTIES = ['CP/PI', 'PC', 'MP', 'IP', 'SP', 'SOLO'];
// รายการภารกิจ (สะกด Flight Training ให้ถูกต้อง; ข้อมูลเก่าที่สะกด Trainning ยังนำเข้าได้)
export const MISSIONS = ['Ferry Flight', 'Parachute', 'Air Transportation', 'Air Medivac', 'Flight Training', 'Special Operation', 'Standardization', 'Other', 'VVIP', 'VIP'];

// ---------- Aircraft Configuration v2 ----------
export const MAX_AIRCRAFT = Infinity;
export const KIND_LABEL = { single: 'เครื่องยนต์เดียว', multi: 'หลายเครื่องยนต์', sim: 'เครื่องฝึกบินจำลอง (SIM)' };
export const KIND_SHORT = { single: 'เครื่องยนต์เดียว', multi: 'หลายเครื่องยนต์', sim: 'เครื่องฝึกจำลอง' };
const LEGACY_DEFAULTS = [
  { name: 'AW139', kind: 'multi', duties: ['CP/PI', 'PC', 'MP', 'IP', 'SP'] },
  { name: 'AW149', kind: 'multi', duties: ['CP/PI', 'PC', 'MP', 'IP', 'SP'] },
  { name: 'AS550', kind: 'single', duties: ['CP/PI', 'PC', 'MP', 'IP', 'SP'] },
  { name: 'BELL212', kind: 'multi', duties: ['CP/PI', 'PC', 'MP', 'IP', 'SP'] },
  { name: 'UH1', kind: 'single', duties: ['CP/PI', 'PC', 'MP', 'IP', 'SP'] },
  { name: 'H269', kind: 'single', duties: ['CP/PI', 'PC', 'SOLO'] },
  { name: 'EN48', kind: 'single', duties: ['CP/PI', 'PC', 'MP', 'IP', 'SP', 'SOLO'] },
  { name: 'SIM', kind: 'sim', duties: ['CP/PI', 'PC', 'IP', 'SP'] },
];
const slugId = (name) => `ac_${String(name || '').toLowerCase().replace(/[^a-z0-9]+/g, '_').replace(/^_|_$/g, '') || 'unknown'}`;
export const DEFAULT_AIRCRAFT = LEGACY_DEFAULTS.map((a) => ({ ...a, id: slugId(a.name), active: true }));

export const AIRCRAFT = [];                 // display names (legacy-facing)
export const SINGLE = new Set();            // display names (legacy-facing)
export const MULTI = new Set();             // display names (legacy-facing)
export const SIMS = new Set();              // display names (legacy-facing)
export const SINGLE_IDS = new Set();        // canonical
export const MULTI_IDS = new Set();         // canonical
export const SIM_IDS = new Set();           // canonical
export const AIRCRAFT_BY_ID = new Map();
export const AIRCRAFT_BY_NAME = new Map();

let aircraftRecords = [];
let index = { byId: new Map(), byName: new Map() };
let pageBreaks = []; // จุดใส่แถวว่างในสมุดจริง (เก็บใน config ร่วมกับ aircraft)

function makeIndex(list = []) {
  const byId = new Map();
  const byName = new Map();
  for (const a of list || []) {
    if (!a) continue;
    if (!byId.has(a.id)) byId.set(a.id, a);
    const nameKey = upper(a.name);
    if (!byName.has(nameKey)) byName.set(nameKey, a);
  }
  return { byId, byName };
}
const upper = (v) => String(v ?? '').trim().toUpperCase();
const resolveRef = (ref, idx = index) => idx.byId.get(String(ref ?? '')) || idx.byName.get(upper(ref)) || null;

export function normalizeAircraft(list = []) {
  const used = new Set();
  return list.map((a, i) => {
    const name = upper(a?.name);
    // explicit id คือ primary key — ห้ามแปลง/ต่อท้ายเอง (ถ้าซ้ำต้องให้ validateAircraft แจ้ง ไม่ใช่สร้าง identity ใหม่)
    const explicit = String(a?.id ?? '').trim();
    let id = explicit || slugId(name);
    if (!explicit && used.has(id)) {
      let n = 2;
      while (used.has(`${id}_${n}`)) n += 1;
      id = `${id}_${n}`;
    }
    used.add(id);
    const legacyDuties = LEGACY_DEFAULTS.find((x) => x.name === name)?.duties || DUTIES;
    const duties = [...new Set((Array.isArray(a?.duties) ? a.duties : legacyDuties).map((d) => String(d).trim().toUpperCase()).filter((d) => DUTIES.includes(d)))];
    return { id, name, kind: ['single', 'multi', 'sim'].includes(a?.kind) ? a.kind : 'single', duties, active: a?.active !== false, sortOrder: Number.isFinite(Number(a?.sortOrder)) ? Number(a.sortOrder) : i + 1 };
  });
}

export function setAircraft(list) {
  const normalized = normalizeAircraft(list);
  aircraftRecords = normalized;
  index = makeIndex(normalized);
  AIRCRAFT.length = 0;
  SINGLE.clear(); MULTI.clear(); SIMS.clear();
  SINGLE_IDS.clear(); MULTI_IDS.clear(); SIM_IDS.clear();
  AIRCRAFT_BY_ID.clear(); AIRCRAFT_BY_NAME.clear();
  for (const a of normalized) {
    AIRCRAFT.push(a.name);
    AIRCRAFT_BY_ID.set(a.id, a);
    AIRCRAFT_BY_NAME.set(a.name, a);
    (a.kind === 'multi' ? MULTI : a.kind === 'sim' ? SIMS : SINGLE).add(a.name);
    (a.kind === 'multi' ? MULTI_IDS : a.kind === 'sim' ? SIM_IDS : SINGLE_IDS).add(a.id);
  }
  return normalized;
}
export const getAircraft = () => aircraftRecords.map((a) => ({ ...a }));
export const kindOf = (name) => resolveRef(name)?.kind || (SIMS.has(upper(name)) ? 'sim' : MULTI.has(upper(name)) ? 'multi' : 'single');
export const aircraftByName = (name) => AIRCRAFT_BY_NAME.get(upper(name)) || null;
export const aircraftById = (id) => AIRCRAFT_BY_ID.get(String(id ?? '')) || null;

// P1-1: resseolve ด้วย id ก่อนเสมอ; unknown id ห้าม rebind ด้วยชื่อ (กัน record สวม identity)
export function resolveAircraft(f, idx = index) {
  const id = String(f?.aircraftId ?? '').trim();
  if (id) return idx.byId.get(id) || null;
  return resolveRef(f?.type, idx);
}
function typeKey(f, idx = index) {
  return resolveAircraft(f, idx)?.id || upper(f?.type) || 'UNKNOWN';
}

export const dutiesForAircraft = (typeOrId) => {
  const a = AIRCRAFT_BY_ID.get(String(typeOrId ?? '')) || AIRCRAFT_BY_NAME.get(upper(typeOrId));
  return a ? [...a.duties] : [...DUTIES];
};
export const sameAircraft = (a, b) => {
  const aa = normalizeAircraft(a); const bb = normalizeAircraft(b);
  return aa.length === bb.length && aa.every((x, i) => x.id === bb[i].id && x.name === bb[i].name && x.kind === bb[i].kind && x.active === bb[i].active && x.sortOrder === bb[i].sortOrder && JSON.stringify(x.duties) === JSON.stringify(bb[i].duties));
};
export const isDefaultAircraft = (list) => sameAircraft(normalizeAircraft(list), DEFAULT_AIRCRAFT);
setAircraft(DEFAULT_AIRCRAFT);

export const NAME_RE = /^[A-Z0-9][A-Z0-9 ._\/-]{0,11}$/;
export function validateAircraft(list) {
  if (!Array.isArray(list) || !list.length) return 'ต้องมีแบบอากาศยานอย่างน้อย 1 แบบ';
  if (!list.some((a) => a.active !== false)) return 'ต้องเปิดใช้งาน Aircraft อย่างน้อย 1 แบบ';
  const seen = new Set();
  const ids = new Set();
  for (const a of list) {
    if (!a.name) return 'มีแถวที่ยังไม่ได้ใส่ชื่อ';
    if (!NAME_RE.test(a.name)) return `ชื่อ “${a.name}” ใช้ไม่ได้ — ใช้ตัวอักษร A–Z ตัวเลข และ - . / เว้นวรรค ได้ไม่เกิน 12 ตัว`;
    if (seen.has(a.name)) return `ชื่อ “${a.name}” ซ้ำกัน`;
    seen.add(a.name);
    if (a.id && ids.has(a.id)) return `รหัส Aircraft “${a.id}” ซ้ำกัน`;
    if (a.id) ids.add(a.id);
    if (!['single', 'multi', 'sim'].includes(a.kind)) return `เลือกชนิดเครื่องยนต์ของ ${a.name}`;
    if (!Array.isArray(a.duties) || !a.duties.length || a.duties.some((d) => !DUTIES.includes(d))) return `กำหนด Flight Duty ของ ${a.name} ให้ถูกต้อง`;
  }
  return '';
}

// Legacy Excel slot mapping is retained only for Excel compatibility checks.
export function slotDuties(i) { return DEFAULT_AIRCRAFT[i]?.duties || ['CP/PI']; }
export function soloAircraftNames() { return new Set(getAircraft().filter((a) => a.duties.includes('SOLO')).map((a) => a.name)); }
export const isSoloAllowed = (type) => dutiesForAircraft(type).includes('SOLO');

// ---------- ชั่วโมง ----------
export function hoursToTenths(value) {
  const n = num(value);
  if (!Number.isFinite(n) || n < 0) return null;
  const scaled = n * 10;
  const rounded = Math.round(scaled);
  return Math.abs(scaled - rounded) <= 1e-8 ? rounded : null;
}
export const isValidHourIncrement = (value, { allowZero = false, max = Infinity } = {}) => {
  const n = num(value);
  const tenths = hoursToTenths(n);
  // ค่าบวกที่น้อยกว่า 0.05 ชม. จะถูกปัดเป็น 0 → ต้องไม่ผ่าน (ไม่งั้นโชว์ 0.0 ชม. ทั้งที่กรอกมา)
  return tenths !== null && (allowZero || tenths > 0) && n <= max;
};
const addHours = (a, b) => ((hoursToTenths(a) ?? 0) + (hoursToTenths(b) ?? 0)) / 10;

// P1-SIM v46: SIM เลือกต่อเที่ยวได้ 3 แบบ (none/single/multi) ว่าจะนับเป็นชั่วโมงบินจริงหรือไม่
// ข้อมูลเก่าที่ยังไม่มี simCount ใช้กติกาเดิม (เฉพาะ SP นับจริง) จนกว่าจะยืนยันครั้งแรก
export const SIM_COUNTS = ['none', 'single', 'multi'];
export const normalizeSimCount = (v) => {
  const s = String(v ?? '').trim().toLowerCase();
  return SIM_COUNTS.includes(s) ? s : null;
};
export const isSimFlight = (f, idx = index) => resolveAircraft(f, idx)?.kind === 'sim';
export const simCountOf = (f) => normalizeSimCount(f?.simCount);
export const isRealFlight = (f, idx = index) => {
  if (!isSimFlight(f, idx)) return true;
  const count = simCountOf(f);
  if (count) return count !== 'none';
  return upper(f?.duty) === 'SP'; // legacy ก่อน migration ครั้งแรก
};

export function coverageGaps(flights, opening = null, aircraftList = null) {
  const idx = makeIndex(aircraftList || aircraftRecords);
  const supported = (ref, duty) => { const a = resolveRef(ref, idx); return !!a && a.duties.includes(duty); };
  let n = 0;
  for (const f of flights) if (!supported(resolveAircraft(f, idx)?.id, f.duty)) n++;
  const checked = new Set();
  for (const [key, value] of Object.entries(opening?.byTypeDuty || {})) {
    if (num(value) <= 0) continue;
    const split = key.lastIndexOf('|'); const ref = key.slice(0, split); const duty = key.slice(split + 1);
    const a = resolveRef(ref, idx); if (a) checked.add(`${a.id}|${duty}`);
    if (!supported(ref, duty)) n++;
  }
  for (const [id, duties] of Object.entries(opening?.byAircraftDuty || {})) for (const [duty, value] of Object.entries(duties || {})) {
    if (num(value) > 0 && !checked.has(`${id}|${duty}`) && !supported(id, duty)) n++;
  }
  return n;
}

// Coverage ของแม่แบบ 8 ช่องจริง (ไม่ใช่ config ที่ยืดหยุ่น)
export function excelCoverageGaps(flights, opening = null, aircraft = getAircraft()) {
  const idx = makeIndex(aircraft);
  const indexByName = new Map(aircraft.map((a, i) => [a.name, i]));
  const indexById = new Map(aircraft.map((a, i) => [a.id, i]));
  const supports = (ref, duty) => {
    const i = indexById.has(ref) ? indexById.get(ref) : indexByName.get(upper(ref));
    if (i == null || i >= 8) return false;
    if (['CP/PI', 'PC', 'MP', 'IP', 'SP'].includes(duty)) return true;
    return duty === 'SOLO' && (i === 5 || i === 6);
  };
  let count = flights.filter((f) => !supports(resolveAircraft(f, idx)?.id, f.duty)).length;
  const covered = new Set();
  for (const [key, value] of Object.entries(opening?.byTypeDuty || {})) {
    if (num(value) <= 0) continue;
    const split = key.lastIndexOf('|'); const ref = key.slice(0, split); const duty = key.slice(split + 1);
    const a = resolveRef(ref, idx); if (a) covered.add(`${a.id}|${duty}`);
    if (!supports(ref, duty)) count++;
  }
  for (const [id, duties] of Object.entries(opening?.byAircraftDuty || {})) {
    for (const [duty, value] of Object.entries(duties || {})) if (num(value) > 0 && !covered.has(`${id}|${duty}`) && !supports(id, duty)) count++;
  }
  return count;
}

export const PAGE_SIZE = 18;

// ---------- แถวว่างในสมุดจริง ----------
// เก็บเป็นจุด ("ก่อนวันที่นี้") ไม่ใช่ flight ปลอม → ไม่กระทบยอด/การนำเข้า
// kind page  = บังคับขึ้นหน้าใหม่: auto คำนวณให้ครบ 18 แถว / manual ระบุ 0–17
// kind blank = เว้นบรรทัดว่างอย่างเดียว (ไม่บังคับขึ้นหน้าใหม่) ระบุ 1–17
// รองรับทั้งสองแบบที่วันเดียวกันได้ (คนละ kind) → ใส่ page ก่อน แล้ว blank ตามหลัง
const isISODate = (v) => /^\d{4}-\d{2}-\d{2}$/.test(String(v || '')) && parseDateText(String(v)) === String(v);

const breakKey = (b) => `${b?.kind === 'blank' ? 'blank' : 'page'}|${b?.afterDate || ''}|${b?.beforeDate || ''}`;

export function normalizePageBreaks(list = []) {
  const seen = new Set();
  return (Array.isArray(list) ? list : []).map((b, i) => {
    const beforeDate = String(b?.beforeDate ?? '').trim();
    const afterDate = String(b?.afterDate ?? '').trim();
    const kind = b?.kind === 'blank' ? 'blank' : 'page';
    const rawRows = Number(b?.blankRows);
    let blankRows = Number.isFinite(rawRows) ? Math.max(0, Math.min(PAGE_SIZE - 1, Math.round(rawRows))) : 0;
    if (kind === 'blank' && blankRows < 1) blankRows = 1; // เว้นบรรทัดต้องมีอย่างน้อย 1 แถว
    return {
      id: String(b?.id || `pb_${i + 1}`).slice(0, 64),
      kind,
      afterDate: isISODate(afterDate) ? afterDate : '',
      beforeDate: isISODate(beforeDate) ? beforeDate : '',
      mode: kind === 'blank' ? 'manual' : (b?.mode === 'manual' ? 'manual' : 'auto'),
      blankRows,
    };
  }).filter((b) => b.beforeDate && !seen.has(breakKey(b)) && seen.add(breakKey(b)))
    .sort((a, b) => a.beforeDate.localeCompare(b.beforeDate)
      || a.afterDate.localeCompare(b.afterDate)
      || (a.kind === b.kind ? 0 : a.kind === 'page' ? -1 : 1)
      || a.id.localeCompare(b.id));
}
export const getPageBreaks = () => pageBreaks.map((b) => ({ ...b }));
export function setPageBreaks(list = []) { pageBreaks = normalizePageBreaks(list); }

export function validatePageBreak(b) {
  const kind = b?.kind === 'blank' ? 'blank' : 'page';
  if (!isISODate(b?.beforeDate)) return kind === 'blank' ? 'เลือกวันที่ก่อนแถวว่าง (รูปแบบ ปี-เดือน-วัน)' : 'เลือกวันที่ที่ต้องการให้ขึ้นหน้าใหม่ (รูปแบบ ปี-เดือน-วัน)';
  if (b.afterDate && !isISODate(b.afterDate)) return 'วันที่ก่อนหน้าไม่ถูกต้อง';
  if (b.afterDate && b.afterDate >= b.beforeDate) return kind === 'blank' ? 'วันที่ก่อนหน้าต้องน้อยกว่าวันที่เริ่มแถวว่าง' : 'วันที่ก่อนหน้าต้องน้อยกว่าวันที่ที่เริ่มหน้าใหม่';
  if (kind === 'blank') {
    if (!Number.isInteger(Number(b.blankRows)) || Number(b.blankRows) < 1 || Number(b.blankRows) >= PAGE_SIZE) {
      return `จำนวนแถวว่างต้องเป็นเลขจำนวนเต็ม 1–${PAGE_SIZE - 1}`;
    }
  } else if (b.mode === 'manual' && (!Number.isInteger(Number(b.blankRows)) || Number(b.blankRows) < 0 || Number(b.blankRows) >= PAGE_SIZE)) {
    return `จำนวนแถวว่างต้องเป็นเลขจำนวนเต็ม 0–${PAGE_SIZE - 1}`;
  }
  if (pageBreaks.some((x) => breakKey(x) === breakKey({ ...b, kind }) && x.id !== b.id)) {
    return kind === 'blank' ? 'มีจุดเว้นแถวว่างสำหรับช่วงนี้แล้ว' : 'มีจุดใส่แถวว่างสำหรับวันนี้แล้ว';
  }
  return '';
}

export function blankRowsForBreak(br, rowsBefore) {
  if (br?.kind === 'blank') return Math.max(1, Math.min(PAGE_SIZE - 1, Math.round(Number(br.blankRows) || 1)));
  if (br?.mode === 'manual') return Math.max(0, Math.min(PAGE_SIZE - 1, Math.round(Number(br.blankRows) || 0)));
  return (PAGE_SIZE - (rowsBefore % PAGE_SIZE)) % PAGE_SIZE;
}

// แทรกแถวว่างลงในลำดับflightก่อนวันที่ที่กำหนด (ไม่แตะ state.flights)
export function expandRowsWithBreaks(sorted = [], breaks = null) {
  const rules = normalizePageBreaks(breaks || pageBreaks);
  const out = [];
  let bi = 0;
  for (const f of sorted) {
    while (bi < rules.length && rules[bi].beforeDate <= f.date) {
      const br = rules[bi++];
      // ระบุช่วง "หลังวันที่ A" → ถ้าไม่มีเที่ยวบินก่อน/ถึง A จริง ๆ ไม่ใส่แถวว่างตรงหัวสมุด
      if (br.afterDate && !sorted.some((x) => x.date <= br.afterDate)) continue;
      const count = blankRowsForBreak(br, out.length);
      for (let j = 1; j <= count; j++) {
        out.push({
          __blank: true, id: `blank:${br.id}:${j}`, no: 0, date: br.beforeDate,
          breakId: br.id, kind: br.kind, afterDate: br.afterDate, mode: br.mode, blankRows: count, blankIndex: j, hours: 0,
        });
      }
    }
    out.push(f);
  }
  return out;
}

// ช่อง "สภาพการบิน" ที่เก็บเป็นชั่วโมง
export const CONDS = [
  { key: 'xc', label: 'X-Country' },
  { key: 'nightUn', label: 'Night Un-aided' },
  { key: 'nvg', label: 'Night NVG' },
  { key: 'ifr', label: 'IFR Training' },
  { key: 'imc', label: 'IMC' },
];

export const num = (v) => {
  const n = typeof v === 'number' ? v : parseFloat(String(v ?? '').replace(',', '.'));
  return Number.isFinite(n) ? n : 0;
};

export function fmt(x) {
  const tenths = hoursToTenths(x);
  if (tenths !== null) return (tenths / 10).toFixed(1);
  const r = Number(num(x).toPrecision(15));
  return new Intl.NumberFormat('en-US', { useGrouping: false, maximumSignificantDigits: 15 }).format(r);
}

export function emptyTotals() {
  // hours = ชั่วโมงบินจริง (SIM นอก SP ตัดออก), loggedHours = ชั่วโมงที่กรอกทั้งหมด (ยังใช้แยก SIM)
  return {
    hours: 0, loggedHours: 0, single: 0, multi: 0, sim: 0,
    xc: 0, nightUn: 0, nvg: 0, ifr: 0, imc: 0,
    note: '',
    simCount: '',
    simNote: '',
    byType: {}, byTypeDuty: {}, byAircraftDuty: {}, byAircraftCondition: {},
  };
}

export function addFlight(t, f, idx = index) {
  const h10 = hoursToTenths(f.hours);
  if (h10 === null || h10 <= 0 || h10 > 240) return t;
  const h = h10 / 10;
  const a = resolveAircraft(f, idx);
  const key = typeKey(f, idx);

  t.loggedHours = addHours(t.loggedHours, h);
  if (a?.kind === 'sim') {
    t.sim = addHours(t.sim, h); // SIM total = ชั่วโมงที่กรอกทั้งหมด (คอลัมน์ N)
    const count = simCountOf(f);
    if (count === 'single') { t.single = addHours(t.single, h); t.hours = addHours(t.hours, h); }
    else if (count === 'multi') { t.multi = addHours(t.multi, h); t.hours = addHours(t.hours, h); }
    else if (!count && upper(f.duty) === 'SP') t.hours = addHours(t.hours, h); // legacy ก่อน migration
  } else {
    if (isRealFlight(f, idx)) t.hours = addHours(t.hours, h);
    if (a?.kind === 'single') t.single = addHours(t.single, h);
    if (a?.kind === 'multi') t.multi = addHours(t.multi, h);
  }
  for (const c of CONDS) t[c.key] = addHours(t[c.key], num(f[c.key]));

  t.byType[key] = addHours(t.byType[key] || 0, h);
  const k = `${key}|${f.duty ?? ''}`;
  t.byTypeDuty[k] = addHours(t.byTypeDuty[k] || 0, h);
  if (a?.id) {
    t.byAircraftDuty[a.id] ||= {};
    t.byAircraftDuty[a.id][f.duty ?? ''] = addHours(t.byAircraftDuty[a.id][f.duty ?? ''] || 0, h);
    // เก็บสภาพการบินต่อแบบอากาศยานด้วย (ยอดยกมา + เที่ยวบิน) เพื่อให้หน้าสรุป/Excel ตรงกัน
    t.byAircraftCondition[a.id] ||= {};
    for (const c of CONDS) {
      const v = num(f[c.key]);
      if (v > 0) t.byAircraftCondition[a.id][c.key] = addHours(t.byAircraftCondition[a.id][c.key] || 0, v);
    }
  }
  return t;
}

export function addTotals(a, b) {
  const t = emptyTotals();
  for (const k of ['hours', 'loggedHours', 'single', 'multi', 'sim', 'xc', 'nightUn', 'nvg', 'ifr', 'imc']) t[k] = addHours(num(a?.[k]), num(b?.[k]));
  t.note = clean(a?.note) || clean(b?.note);
  t.simCount = normalizeSimCount(a?.simCount) || normalizeSimCount(b?.simCount) || '';
  t.simNote = txt(a?.simNote, 500) || txt(b?.simNote, 500);
  t._dataIssues = [...(Array.isArray(a?._dataIssues) ? a._dataIssues : []), ...(Array.isArray(b?._dataIssues) ? b._dataIssues : [])];
  for (const src of [a, b]) {
    for (const [k, v] of Object.entries(src?.byType || {})) t.byType[k] = addHours(t.byType[k] || 0, num(v));
    for (const [k, v] of Object.entries(src?.byTypeDuty || {})) t.byTypeDuty[k] = addHours(t.byTypeDuty[k] || 0, num(v));
    for (const [id, duties] of Object.entries(src?.byAircraftDuty || {})) {
      t.byAircraftDuty[id] ||= {};
      for (const [duty, value] of Object.entries(duties || {})) t.byAircraftDuty[id][duty] = addHours(t.byAircraftDuty[id][duty] || 0, num(value));
    }
    for (const [id, conds] of Object.entries(src?.byAircraftCondition || {})) {
      t.byAircraftCondition[id] ||= {};
      for (const [key, value] of Object.entries(conds || {})) {
        if (CONDS.some((c) => c.key === key)) t.byAircraftCondition[id][key] = addHours(t.byAircraftCondition[id][key] || 0, num(value));
      }
    }
  }
  return t;
}

// สรุปชั่วโมง SIM แยกตามหน้าที่ (ไม่ปนกับชั่วโมงบินของเครื่องจริง)
// ใช้แสดงในหน้าสรุปของแอป; SP ยังคงเป็นชั่วโมงบินจริงตาม isRealFlight
export function simDutyBreakdown(t, aircraftList = null) {
  const idx = makeIndex(aircraftList || aircraftRecords);
  const out = {};
  for (const [key, value] of Object.entries(t?.byTypeDuty || {})) {
    const split = key.lastIndexOf('|');
    if (split < 0) continue;
    const ref = key.slice(0, split);
    const duty = key.slice(split + 1);
    const a = idx.byId.get(String(ref)) || idx.byName.get(upper(ref));
    // อย่าเดาจาก SIMS  global: config ปัจจุบันอาจไม่มี SIM แต่ยังมี key เก่าค้างอยู่
    const kind = a?.kind || null;
    if (kind !== 'sim') continue;
    out[duty] = addHours(out[duty] || 0, num(value));
  }
  return out;
}

// สรุปสภาพการบินแยกตามแบบอากาศยาน (ยอดยกมา + เที่ยวบิน) สำหรับแสดงในหน้าสรุป
// ค่าที่ได้ตรงกับช่อง I:M ของ Summary ใน Excel (ต่อ slot ตามลำดับแบบอากาศยาน)
export function conditionBreakdown(t, aircraftList = null) {
  const idx = makeIndex(aircraftList || aircraftRecords);
  const out = [];
  for (const [key, conds] of Object.entries(t?.byAircraftCondition || {})) {
    const a = idx.byId.get(String(key)) || idx.byName.get(upper(key));
    const parts = CONDS.filter((c) => num(conds?.[c.key]) > 0)
      .map((c) => ({ key: c.key, label: c.label, hours: num(conds[c.key]) }));
    if (!parts.length) continue;
    out.push({ id: a?.id || String(key), name: a?.name || String(key), parts });
  }
  return out.sort((x, y) => x.name.localeCompare(y.name));
}

// ยอดยกมาจาก "Total Last Page" ของ S1 แถว 23
const DUTY_BLOCKS = [
  ['CP/PI', 25, 8], ['PC', 33, 8], ['MP', 41, 8], ['IP', 49, 8], ['SP', 57, 8],
];
const SOLO_OPENING = [[65, 5], [66, 6]];
// S1 แถว 23: ฐานคอลัมน์สภาพการบินต่อ 8 slot (0-based index ของ row array)
// BQ=X-Country, BY=Night Un-aided, CG=NVG, CO=IFR, CW=IMC
const CONDITION_OPENING = [['xc', 68], ['nightUn', 76], ['nvg', 84], ['ifr', 92], ['imc', 100]];

// names = ชื่อหัวคอลัมน์ L3:S3 จากไฟล์; canonical key = aircraftId เมื่อรู้จัก
// หมายเหตุ: T:X เป็น "ยอดรวม" สภาพการบิน ส่วน BQ:DD เป็น "ยอดแยกตามแบบ"
// ถ้าไฟล์มีอย่างใดอย่างหนึ่งเพียงอย่างเดียว จะเก็บตามที่ไฟล์มีจริง ๆ
// (ห้ามเดา/จัดสรรเอง เพราะจะทำให้ตัวเลขที่ผู้ใช้ไม่ได้กรอกกลายเป็นข้อมูลปลอม)
export function parseOpening(row, names = AIRCRAFT, aircraftList = null) {
  const idx = makeIndex(aircraftList || aircraftRecords);
  const t = emptyTotals();
  const n = (i) => num(row[i]);
  const keyOf = (name) => idx.byName.get(upper(name))?.id || upper(name);
  t.hours = n(8); t.loggedHours = n(8);
  t.single = n(9); t.multi = n(10);
  names.forEach((a, i) => { if (a && i < 8 && n(11 + i)) t.byType[keyOf(a)] = n(11 + i); });
  t.xc = n(19); t.nightUn = n(20); t.nvg = n(21); t.ifr = n(22); t.imc = n(23);
  for (const [key, start] of CONDITION_OPENING) {
    for (let i = 0; i < 8; i++) {
      const v = n(start + i);
      if (!v || !names[i]) continue;
      const a = idx.byName.get(upper(names[i]));
      const k = a?.id || keyOf(names[i]);
      t.byAircraftCondition[k] ||= {};
      t.byAircraftCondition[k][key] = v;
    }
  }
  for (const [duty, start, count] of DUTY_BLOCKS) {
    for (let i = 0; i < count; i++) {
      const v = n(start + i);
      if (!v || !names[i]) continue;
      const k = keyOf(names[i]);
      t.byTypeDuty[`${k}|${duty}`] = v;
      const a = idx.byName.get(upper(names[i]));
      if (a) { t.byAircraftDuty[a.id] ||= {}; t.byAircraftDuty[a.id][duty] = v; }
    }
  }
  for (const [col, slot] of SOLO_OPENING) {
    const v = n(col);
    if (!v || !names[slot]) continue;
    const k = keyOf(names[slot]);
    t.byTypeDuty[`${k}|SOLO`] = v;
    const a = idx.byName.get(upper(names[slot]));
    if (a) { t.byAircraftDuty[a.id] ||= {}; t.byAircraftDuty[a.id].SOLO = v; }
  }
  t.sim = Object.entries(t.byType).reduce((s, [k, v]) => idx.byId.get(k)?.kind === 'sim' ? s + v : s, 0);
  // I23 เป็นชั่วโมงบินจริง; SIM นอก SP ยังอยู่ในคอลัมน์ L:S → เก็บยอดที่กรอกทั้งหมดแยกต่างหาก
  t.loggedHours = Math.max(t.hours, Object.values(t.byType).reduce((s, v) => addHours(s, v), 0));
  return t;
}

export const guessKind = (name) => (/(SIM|FFS|FTD|FNPT)/i.test(name) ? 'sim' : 'single');

export function sheetSlotNames(ws) {
  return ['L', 'M', 'N', 'O', 'P', 'Q', 'R', 'S'].map((c) => String(ws?.[`${c}3`]?.v ?? '').trim().toUpperCase());
}

export function sheetAircraft(ws, fallback = []) {
  // SheetJS มักคืน f เป็น HTML-escaped (&quot;) ในไฟล์ที่ส่งออกบางรุ่น → decode ก่อนอ่านชื่อ
  const decode = (f) => String(f || '')
    .replace(/&quot;|&#34;/gi, '"')
    .replace(/&apos;|&#39;/gi, "'")
    .replace(/&amp;/gi, '&')
    .replace(/\\(["'])/g, '$1');
  const quoted = (f) => [...decode(f).matchAll(/"([^"]+)"|'([^']+)'/g)]
    .map((m) => (m[1] || m[2]).trim().toUpperCase())
    .filter((n) => n && n !== '-');
  const single = new Set(quoted(ws?.J4?.f));
  const multi = new Set([...quoted(ws?.K4?.f), ...quoted(ws?.K5?.f)]);
  const fb = new Map(fallback.map((a) => [upper(a?.name), a]));
  const slots = sheetSlotNames(ws).filter(Boolean);
  // เคสไฟล์ส่งออกเก่าที่ somehow เขียนทุกแบบเป็น Single (K4=IF(FALSE...)):
  // ถ้า config ปัจจุบันยังมีแบบ multi อยู่ ให้เชื่อ config แทนสูตรที่เสียของไฟล์
  const fallbackHasMulti = slots.some((name) => fb.get(name)?.kind === 'multi');
  const trustEngineFormula = multi.size > 0 || !fallbackHasMulti;
  return slots.map((name) => {
    const kind = !trustEngineFormula ? (fb.get(name)?.kind || guessKind(name))
      : multi.has(name) ? 'multi'
        : single.has(name) ? 'single'
          : fb.get(name)?.kind || guessKind(name);
    return { name, kind };
  });
}

export function sumFlights(list, aircraftList = null) {
  const t = emptyTotals();
  for (const f of list) addFlight(t, f, makeIndex(aircraftList || aircraftRecords));
  return t;
}

// P1-3: ord หาย → sort ตามวันที่ก่อน id (ไม่ใช่ UUID ล้วน ๆ)
export function sortFlights(list) {
  return [...list].sort((a, b) =>
    (Number(a?.ord) || 0) - (Number(b?.ord) || 0)
    || String(a?.date ?? '').localeCompare(String(b?.date ?? ''))
    || String(a?.id ?? '').localeCompare(String(b?.id ?? '')),
  );
}

export function slotOrd(sorted, date) {
  if (!sorted.length) return Date.now();
  let at = -1;
  for (let i = sorted.length - 1; i >= 0; i--) if (sorted[i].date <= date) { at = i; break; }
  const last = sorted.length - 1;
  if (at === last) return Math.max(Date.now(), (sorted[last].ord ?? 0) + 1);
  if (at === -1) return (sorted[0].ord ?? 0) - 1;
  return ((sorted[at].ord ?? 0) + (sorted[at + 1].ord ?? 0)) / 2;
}

export const ORD_STEP = 1048576;

export function slotGapTooSmall(sorted, date) {
  let at = -1;
  for (let i = sorted.length - 1; i >= 0; i--) if (sorted[i].date <= date) { at = i; break; }
  if (at < 0 || at === sorted.length - 1) return false;
  return (sorted[at + 1].ord ?? 0) - (sorted[at].ord ?? 0) < 1e-3;
}

export function renumber(sorted) {
  return sorted.map((f, i) => ({ ...f, ord: i * ORD_STEP }));
}

export function countOutOfOrder(sorted) {
  let n = 0;
  for (let i = 1; i < sorted.length; i++) if (sorted[i].date < sorted[i - 1].date) n++;
  return n;
}

export function reorderByDate(sorted) {
  const byDate = sorted
    .map((f, i) => ({ f, i }))
    .sort((a, b) => (a.f.date < b.f.date ? -1 : a.f.date > b.f.date ? 1 : a.i - b.i))
    .map((x) => x.f);
  const changed = [];
  byDate.forEach((f, i) => { if (f.ord !== i * ORD_STEP) changed.push({ ...f, ord: i * ORD_STEP }); });
  return changed;
}

export function paginate(sorted, opening = null, breaks = null) {
  const pages = [];
  let forward = addTotals(opening, null);
  const expanded = expandRowsWithBreaks(sorted, breaks);
  for (let i = 0; i < expanded.length; i += PAGE_SIZE) {
    const rows = expanded.slice(i, i + PAGE_SIZE).map((f, j) => ({ ...f, no: i + j + 1 }));
    const thisPage = sumFlights(rows);
    const last = forward;
    forward = addTotals(last, thisPage);
    pages.push({ n: pages.length + 1, rows, thisPage, last, forward });
  }
  return pages;
}

// ---------- วันที่ ----------
export const todayISO = () => {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
};
export const dmy = (iso) => (iso ? iso.split('-').reverse().join('/') : '');

export function serialToISO(serial) {
  const ms = Math.round((serial - 25569) * 86400 * 1000);
  const d = new Date(ms);
  return `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, '0')}-${String(d.getUTCDate()).padStart(2, '0')}`;
}

const clean = (v) => (v === null || v === undefined ? '' : String(v).trim());
const txt = (v, n) => clean(v).slice(0, n);

export function parseDateText(str) {
  const t = String(str ?? '').trim();
  let y, m, d;
  let mt = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(t);
  if (mt) [y, m, d] = [+mt[1], +mt[2], +mt[3]];
  else if ((mt = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})$/.exec(t))) [d, m, y] = [+mt[1], +mt[2], +mt[3]];
  else return '';
  if (y < 100) y += 2000;
  if (y > 2400) y -= 543;
  const dt = new Date(Date.UTC(y, m - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== m - 1 || dt.getUTCDate() !== d) return '';
  return `${String(y).padStart(4, '0')}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
}

// คอลัมน์ตัวช่วยที่ส่งออกเอง: DE=aircraftId (0-based 108), DF=valid marker (109), DG=logged hours (110)
// I (index 8) = ชั่วโมงบินจริง → SIM นอก SP จะเป็น 0 ทั้งที่ DG มีค่า
function rowAircraft(row) {
  const id = clean(row[108]);
  return (id && aircraftById(id)) || aircraftByName(clean(row[2])) || null;
}
function rowIsSim(row) {
  return rowAircraft(row)?.kind === 'sim' || /(SIM|FFS|FTD|FNPT)/i.test(clean(row[2]));
}
export function rowLoggedHours(row) {
  const real = num(row[8]);
  if (real > 0) return real;
  const logged = num(row[110]);
  // เฉพาะ SIM ที่ส่งออกจากแอปเท่านั้นที่ I=0 แต่ DG>0 — ห้ามเดาจาก DG สำหรับแบบอากาศยานทั่วไป
  return logged > 0 && rowIsSim(row) && num(row[109]) === 1 ? logged : real;
}

export function rowToFlight(row) {
  const dateRaw = row[1];
  const hours = rowLoggedHours(row);
  if (!(hours > 0)) return null;
  let date = '';
  if (typeof dateRaw === 'number') date = dateRaw > 0 ? serialToISO(dateRaw) : '';
  else if (dateRaw instanceof Date) date = dateRaw.toISOString().slice(0, 10);
  else if (typeof dateRaw === 'string') date = parseDateText(dateRaw);
  if (!date) return null;
  const type = clean(row[2]).toUpperCase().slice(0, 12);
  if (!type) return null;
  const a = rowAircraft(row);
  const n = (v) => Math.max(0, num(v));
  const note = clean(row[67]) || clean(row[56]) || clean(row[54]);
  // Hidden helper DH (index 111) = 1 single / 2 multi / 3 legacy SP (นับจริงแต่ยังไม่ระบุเครื่องยนต์) / 0 none
  // DI (index 112) = sim note
  const rawCode = row[111];
  let simCount;
  if (rawCode !== null && rawCode !== undefined && String(rawCode).trim() !== '') {
    const code = Number(rawCode);
    if (code === 0) simCount = 'none';
    else if (code === 1) simCount = 'single';
    else if (code === 2) simCount = 'multi';
    // code 3 = legacy SP → คงเป็น undefined เพื่อใช้กติกาเดิม
  }
  const simNote = clean(row[112]);
  let mission = clean(row[6]);
  if (/^flight\s*trainni?ng$/i.test(mission)) mission = 'Flight Training';
  const out = {
    date, type,
    aircraftId: a?.id || clean(row[108]) || null,
    number: clean(row[3]), dep: clean(row[4]), dest: clean(row[5]), mission,
    duty: clean(row[7]), hours,
    xc: n(row[19]), nightUn: n(row[20]), nvg: n(row[21]), ifr: n(row[22]), imc: n(row[23]), note,
  };
  if (simCount) out.simCount = simCount;
  if (simNote) out.simNote = simNote;
  return out;
}

export function isUnreadableDataRow(row, rowIndex) {
  return rowIndex >= 3 && rowIndex <= 20 && (rowLoggedHours(row) > 0 || clean(row[2]) !== '' || row[1] != null) && !rowToFlight(row);
}

// ---------- ทำความสะอาดข้อมูลจาก backup/ภายนอก ----------
export function sanitizeFlight(f, aircraftList = null) {
  if (!f || typeof f !== 'object') return null;
  // กันเคส map(sanitizeFlight) ส่ง index เข้ามาเป็น aircraftList (ต้องเป็น array เท่านั้น)
  const idx = makeIndex(Array.isArray(aircraftList) ? aircraftList : aircraftRecords);
  const id = String(f.id ?? '').slice(0, 64);
  const date = String(f.date ?? '');
  const type = String(f.type ?? '').trim().toUpperCase().slice(0, 12);
  const hours = num(f.hours);
  if (!id || parseDateText(date) !== date || !type || !(hours > 0) || hours > 24) return null;
  const txt = (v, max) => String(v ?? '').trim().slice(0, max);
  const dutyRaw = txt(f.duty, 120);
  const dutyUpper = dutyRaw.toUpperCase();
  const duty = DUTIES.includes(dutyUpper) ? dutyUpper : dutyRaw;
  const matched = f.aircraftId ? idx.byId.get(String(f.aircraftId)) : idx.byName.get(type);
  const issues = Array.isArray(f._dataIssues) ? f._dataIssues.filter((item) => !(matched && item.code === 'UNKNOWN_AIRCRAFT') && !(matched?.duties.includes(duty) && item.code === 'UNCONFIGURED_DUTY')) : [];
  if (!isValidHourIncrement(hours, { max: 24 })) issues.push({ code: 'INVALID_HOUR_PRECISION', field: 'hours', value: hours });
  if (!duty) issues.push({ code: 'MISSING_DUTY', field: 'duty', value: duty });
  else if (!DUTIES.includes(duty)) issues.push({ code: 'LEGACY_DUTY', field: 'duty', value: duty });
  if (matched && !matched.duties.includes(duty)) issues.push({ code: 'UNCONFIGURED_DUTY', field: 'duty', value: duty });
  if (!matched) issues.push({ code: 'UNKNOWN_AIRCRAFT', field: f.aircraftId ? 'aircraftId' : 'type', value: f.aircraftId || type });
  for (const c of CONDS) { const value = Math.max(0, num(f[c.key])); if (value > 0 && !isValidHourIncrement(value, { max: 24 })) issues.push({ code: 'INVALID_HOUR_PRECISION', field: c.key, value }); }
  let mission = txt(f.mission, 120);
  if (/^flight\s*trainni?ng$/i.test(mission)) mission = 'Flight Training';
  const out = {
    id, date, type, aircraftId: matched?.id || (f.aircraftId ? txt(f.aircraftId, 80) : null), hours,
    number: txt(f.number, 20), dep: txt(f.dep, 120), dest: txt(f.dest, 120),
    mission, duty, note: txt(f.note, 500),
    ord: Number.isFinite(Number(f.ord)) ? Number(f.ord) : 0,
  };
  if (matched?.kind === 'sim') {
    const count = normalizeSimCount(f.simCount);
    if (count) out.simCount = count;
    else if (f.simCount != null && String(f.simCount).trim() !== '') {
      out.simCount = 'none';
      issues.push({ code: 'SIM_COUNT_INVALID', field: 'simCount', value: f.simCount });
    }
    out.simNote = txt(f.simNote, 500);
  }
  for (const c of CONDS) {
    const v = Math.max(0, num(f[c.key]));
    out[c.key] = Math.min(v, hours);
  }
  if (issues.length) out._dataIssues = issues.filter((item, i, all) => all.findIndex((x) => x.code === item.code && x.field === item.field && x.value === item.value) === i);
  return out;
}

// P1-2: ทุก key ของยอดยกมาถูกแปลงเป็น aircraftId; ถ้า name-map กับ id-map ขัดกันให้ flag แทนเลือกข้างเงียบ ๆ
export function sanitizeOpening(o, aircraftList = null) {
  if (!o || typeof o !== 'object') return null;
  const idx = makeIndex(aircraftList || aircraftRecords);
  const t = emptyTotals();
  t.note = clean(o.note).slice(0, 500);
  t.simCount = normalizeSimCount(o.simCount) || '';
  t.simNote = txt(o.simNote, 500);
  const invalid = Array.isArray(o._dataIssues) ? [...o._dataIssues] : [];
  const scalarKeys = ['hours', 'loggedHours', 'single', 'multi', 'sim', 'xc', 'nightUn', 'nvg', 'ifr', 'imc'];
  for (const k of scalarKeys) {
    const value = Math.max(0, num(o[k]));
    if (!isValidHourIncrement(value, { allowZero: true })) invalid.push({ code: 'INVALID_HOUR_PRECISION', field: k, value: o[k] });
    else t[k] = value;
  }
  if (!Object.prototype.hasOwnProperty.call(o, 'loggedHours')) t.loggedHours = t.hours;

  const putIssue = (field, value) => invalid.push({ code: 'INVALID_HOUR_PRECISION', field, value });
  const conflict = (field, value, canonical) => {
    if (!invalid.some((x) => x.code === 'OPENING_CONFLICT' && x.field === field && Math.abs(num(x.value) - num(value)) < 1e-8)) {
      invalid.push({ code: 'OPENING_CONFLICT', field, value, canonical });
    }
  };
  // ทุก map ต้องใช้ aircraftId เป็น key; name/legacy ถูกแปลง ส่วน unknown id คง case เดิมไว้ (UUID เป็นตัวพิมพ์เล็ก)
  const canonId = (raw) => {
    const s = String(raw ?? '').trim();
    const a = idx.byId.get(s) || idx.byName.get(upper(s));
    return a?.id || s;
  };
  const putMapValue = (map, id, key, value, field) => {
    const old = map[id]?.[key];
    if (old == null) { map[id] ||= {}; map[id][key] = value; return; }
    if (Math.abs(old - value) > 1e-8) { conflict(field, value, old); map[id][key] = Math.max(old, value); }
  };

  // byAircraftDuty คือแหล่งความจริงหลัก
  for (const [rawId, duties] of Object.entries(o.byAircraftDuty && typeof o.byAircraftDuty === 'object' ? o.byAircraftDuty : {})) {
    const id = canonId(rawId);
    if (!id || String(rawId).length > 120) continue;
    for (const [rawDuty, raw] of Object.entries(duties || {})) {
      const duty = upper(rawDuty);
      if (!duty) continue;
      const value = num(raw);
      if (value <= 0) continue;
      if (!isValidHourIncrement(value)) { putIssue(`byAircraftDuty.${rawId}.${rawDuty}`, raw); continue; }
      putMapValue(t.byAircraftDuty, id, duty, value, `byAircraftDuty.${id}.${duty}`);
    }
  }

  // สภาพการบินของยอดยกมาแยกตามแบบอากาศยาน (byAircraftCondition เป็นแหล่งความจริงเมื่อมี)
  const condKeys = CONDS.map((c) => c.key);
  for (const [rawId, rawConds] of Object.entries(o.byAircraftCondition && typeof o.byAircraftCondition === 'object' ? o.byAircraftCondition : {})) {
    const id = canonId(rawId);
    if (!id || String(rawId).length > 120) continue;
    for (const [key, raw] of Object.entries(rawConds || {})) {
      if (!condKeys.includes(key)) continue;
      const value = num(raw);
      if (value <= 0) continue;
      if (!isValidHourIncrement(value)) { putIssue(`byAircraftCondition.${rawId}.${key}`, raw); continue; }
      putMapValue(t.byAircraftCondition, id, key, value, `byAircraftCondition.${id}.${key}`);
    }
  }
  for (const c of CONDS) {
    const sum = Object.values(t.byAircraftCondition).reduce((s, m) => addHours(s, num(m?.[c.key])), 0);
    if (sum <= 0) continue;
    const scalar = num(t[c.key]);
    // แม่แบบ Excel มี 8 slot → ยอดรวมอาจมากกว่าผลรวม slot ที่อ่านได้ (แบบที่ 9+) ให้คงยอดรวมไว้
    // กรณียอดรวมน้อยกว่านี่คือความขัดแย้งจริง
    if (scalar > sum + 1e-8) continue;
    if (scalar > 0 && Math.abs(scalar - sum) > 1e-8 && !invalid.some((x) => x.code === 'OPENING_CONFLICT' && x.field === `byAircraftCondition.${c.key}`)) {
      invalid.push({ code: 'OPENING_CONFLICT', field: `byAircraftCondition.${c.key}`, value: scalar, canonical: sum });
    }
    t[c.key] = sum;
  }

  for (const [rawKey, raw] of Object.entries(o.byType && typeof o.byType === 'object' ? o.byType : {})) {
    const value = num(raw);
    if (String(rawKey).length > 120 || value <= 0) continue;
    if (!isValidHourIncrement(value)) { putIssue(`byType.${rawKey}`, raw); continue; }
    const id = canonId(rawKey);
    const old = t.byType[id];
    if (old != null && Math.abs(old - value) > 1e-8) conflict(`byType.${id}`, value, old);
    t.byType[id] = Math.max(old || 0, value);
  }

  for (const [rawKey, raw] of Object.entries(o.byTypeDuty && typeof o.byTypeDuty === 'object' ? o.byTypeDuty : {})) {
    const split = rawKey.lastIndexOf('|');
    if (split < 0) { putIssue(`byTypeDuty.${rawKey}`, rawKey); continue; }
    const ref = rawKey.slice(0, split);
    const duty = upper(rawKey.slice(split + 1));
    if (!duty) continue;
    const value = num(raw);
    if (String(rawKey).length > 120 || value <= 0) continue;
    if (!isValidHourIncrement(value)) { putIssue(`byTypeDuty.${rawKey}`, raw); continue; }
    const id = canonId(ref);
    const key = `${id}|${duty}`;
    const canonical = t.byAircraftDuty[id]?.[duty];
    if (canonical != null) {
      if (Math.abs(canonical - value) > 1e-8) conflict(`byTypeDuty.${key}`, value, canonical);
      t.byTypeDuty[key] = canonical;
    } else {
      const old = t.byTypeDuty[key];
      if (old != null && Math.abs(old - value) > 1e-8) conflict(`byTypeDuty.${key}`, value, old);
      t.byTypeDuty[key] = Math.max(old || 0, value);
      if (id) { t.byAircraftDuty[id] ||= {}; t.byAircraftDuty[id][duty] = t.byTypeDuty[key]; }
    }
  }

  // P1-2: byAircraftDuty เป็นแหล่งความจริง → derive byType ให้ตรงกันเสมอ
  for (const [id, duties] of Object.entries(t.byAircraftDuty)) {
    const sum = Object.values(duties).reduce((s, v) => addHours(s, v), 0);
    if (sum > 0) t.byType[id] = t.byType[id] != null ? Math.max(t.byType[id], sum) : sum;
  }
  const simFromType = Object.entries(t.byType).reduce((s, [k, v]) => idx.byId.get(k)?.kind === 'sim' ? s + v : s, 0);
  if (simFromType > 0) t.sim = simFromType;
  else t.sim = Object.entries(t.byTypeDuty).reduce((s, [k, v]) => idx.byId.get(String(k).split('|')[0])?.kind === 'sim' ? s + v : s, 0);
  const simSp = Object.entries(t.byAircraftDuty).reduce((s, [id, duties]) => idx.byId.get(id)?.kind === 'sim' ? addHours(s, num(duties.SP)) : s, 0);
  const sumByType = Object.values(t.byType).reduce((s, v) => addHours(s, v), 0);
  const simCount = normalizeSimCount(t.simCount);
  const simTypeTotal = Object.entries(t.byType).reduce((s, [id, v]) => idx.byId.get(id)?.kind === 'sim' ? addHours(s, v) : s, 0);
  // นำเข้า Excel แล้วช่อง Single/Multi ยอดยกมาว่าง → คำนวณจากยอดตามแบบทันที (แต่ละช่องแยกกัน)
  for (const kind of ['single', 'multi']) {
    let derived = Object.entries(t.byType).reduce((s, [id, v]) => idx.byId.get(id)?.kind === kind ? addHours(s, v) : s, 0);
    if (simCount === kind) derived = addHours(derived, simTypeTotal); // SIM นับเป็น single/multi ตามที่เลือก
    if (derived <= 0) continue;
    const scalar = num(t[kind]);
    if (scalar > derived + 1e-8) continue; // สันนิษฐานว่ามีแบบที่ 9+ → คงยอดรวมเดิมไว้
    if (scalar > 0 && Math.abs(scalar - derived) > 1e-8) conflict(`byType.${kind}`, scalar, derived);
    t[kind] = derived;
  }
  // I23 ว่างแต่มี duty slot → derive ชั่วโมงจริง (หัก SIM ที่ไม่นับจริง)
  let simReal = simSp; // legacy: นับเฉพาะ SIM SP
  if (simCount === 'single' || simCount === 'multi') simReal = t.sim;
  else if (simCount === 'none') simReal = 0;
  if (!t.hours && sumByType > 0) {
    t.hours = Math.round(Math.max(0, sumByType - Math.max(0, t.sim - simReal)) * 10) / 10;
  } else if (simCount === 'single' || simCount === 'multi') {
    t.hours = Math.max(num(t.hours), Math.round(Math.max(0, sumByType - Math.max(0, t.sim - simReal)) * 10) / 10);
  } else if (simCount === 'none') {
    t.hours = Math.min(num(t.hours) || 0, Math.round(Math.max(0, sumByType - t.sim) * 10) / 10);
  }
  // loggedHours ต้องมากกว่าหรือเท่าชั่วโมงจริง/ยอดที่กรอกทุกช่องเสมอ
  t.loggedHours = Math.max(t.loggedHours, t.hours, sumByType);

  if (invalid.length) t._dataIssues = invalid.filter((item, i, all) => all.findIndex((x) => x.code === item.code && x.field === item.field && JSON.stringify(x.value) === JSON.stringify(item.value)) === i);
  return t;
}
export const resolveOpening = (opening, aircraftList = null) => sanitizeOpening(opening, aircraftList);

// รวมการแก้ไขจากหน้าต่าง “แก้ไขยอดยกมา” เข้ากับข้อมูลเดิม
// - แบบอากาศยานที่ไม่มีในรายการปัจจุบัน (เช่นนำเข้าแล้วไม่ได้เพิ่มแบบ) ยังคงอยู่ ไม่หายตอนบันทึก
// - ยอดรวมสภาพการบินที่มากกว่าผลรวมตารางที่เห็น (แบบที่ 9+) ไม่ถูกเขียนทับ
export function mergeOpeningEdits(prev, edits, aircraftList = null) {
  const list = aircraftList || aircraftRecords;
  const idx = makeIndex(list);
  const previous = sanitizeOpening(prev, list) || emptyTotals();
  const known = new Set(list.map((a) => a.id));
  const t = emptyTotals();
  const round = (v) => Math.round(v * 10) / 10;
  const invalid = Array.isArray(previous._dataIssues) ? [...previous._dataIssues] : [];
  t.note = previous.note || '';
  t.simCount = normalizeSimCount(previous.simCount) || '';
  t.simNote = txt(previous.simNote, 500);
  const readEdit = (value, field) => {
    const n = num(value);
    if (!isValidHourIncrement(n, { allowZero: true })) {
      invalid.push({ code: 'INVALID_HOUR_PRECISION', field, value });
      return null;
    }
    return n;
  };

  // คงข้อมูลของแบบที่ไม่โชว์ในตารางไว้ก่อน
  for (const [id, duties] of Object.entries(previous.byAircraftDuty)) {
    if (!known.has(id)) t.byAircraftDuty[id] = { ...duties };
  }
  for (const [key, value] of Object.entries(previous.byTypeDuty)) {
    if (!known.has(key.slice(0, key.lastIndexOf('|')))) t.byTypeDuty[key] = value;
  }
  for (const [id, value] of Object.entries(previous.byType)) {
    if (!known.has(id)) t.byType[id] = value;
  }
  for (const [id, conds] of Object.entries(previous.byAircraftCondition)) {
    if (!known.has(id)) t.byAircraftCondition[id] = { ...conds };
  }

  // ยอดที่แก้ในตาราง (รวมช่องที่ disabled เพราะยังโชว์ค่าอยู่ → ต้องคงไว้)
  for (const e of edits?.duties || []) {
    if (!e.id || !e.duty) continue;
    const v = readEdit(e.hours, `byAircraftDuty.${e.id}.${e.duty}`);
    if (v == null || v <= 0) continue;
    const duty = upper(e.duty);
    t.byAircraftDuty[e.id] ||= {};
    // ใช้ max แทนบวกกัน เผื่อช่องเดียวถูกส่งซ้ำ
    t.byAircraftDuty[e.id][duty] = Math.max(t.byAircraftDuty[e.id][duty] || 0, v);
  }
  // byType ที่มีอยู่โดยไม่มี duty break down (เช่น SIM จาก Excel) ต้องไม่หายตอนเปิด/บันทึก dialog
  for (const [id, value] of Object.entries(previous.byType)) {
    if (!known.has(id)) continue;
    const hasBreakdown = Object.keys(previous.byAircraftDuty[id] || {}).length > 0
      || Object.keys(previous.byTypeDuty).some((k) => k.startsWith(`${id}|`));
    if (!hasBreakdown) t.byType[id] = Math.max(t.byType[id] || 0, value);
  }
  for (const [id, duties] of Object.entries(t.byAircraftDuty)) {
    const sum = round(Object.values(duties).reduce((s, v) => addHours(s, num(v)), 0));
    t.byType[id] = Math.max(t.byType[id] || 0, sum);
    for (const [duty, value] of Object.entries(duties)) t.byTypeDuty[`${id}|${duty}`] = value;
  }

  const visiblePrev = Object.fromEntries(CONDS.map((c) => [c.key, 0]));
  for (const [id, conds] of Object.entries(previous.byAircraftCondition)) {
    if (!known.has(id)) continue;
    for (const c of CONDS) visiblePrev[c.key] = addHours(visiblePrev[c.key], num(conds?.[c.key]));
  }
  const hiddenScalar = Object.fromEntries(CONDS.map((c) => [c.key, round(Math.max(0, num(previous[c.key]) - visiblePrev[c.key]))]));
  for (const e of edits?.conditions || []) {
    if (!e.id || !CONDS.some((c) => c.key === e.key)) continue;
    const v = readEdit(e.hours, `byAircraftCondition.${e.id}.${e.key}`);
    if (v == null || v <= 0) continue;
    t.byAircraftCondition[e.id] ||= {};
    t.byAircraftCondition[e.id][e.key] = Math.max(t.byAircraftCondition[e.id][e.key] || 0, v);
  }

  const general = edits?.general || {};
  if (Object.prototype.hasOwnProperty.call(general, 'note')) t.note = clean(general.note).slice(0, 500);
  if (Object.prototype.hasOwnProperty.call(general, 'simCount')) t.simCount = normalizeSimCount(general.simCount) || '';
  if (Object.prototype.hasOwnProperty.call(general, 'simNote')) t.simNote = txt(general.simNote, 500);
  for (const k of ['loggedHours', 'single', 'multi']) t[k] = num(general[k]);
  t.hours = num(general.hours);
  for (const c of CONDS) {
    const knownSum = round(Object.entries(t.byAircraftCondition).reduce((s, [id, m]) => known.has(id) ? addHours(s, num(m?.[c.key])) : s, 0));
    const hiddenSum = round(Object.entries(t.byAircraftCondition).reduce((s, [id, m]) => !known.has(id) ? addHours(s, num(m?.[c.key])) : s, 0));
    const submittedForThisKey = (edits?.conditions || []).some((e) => e.key === c.key && known.has(e.id) && num(e.hours) > 0);
    // hiddenScalar คือส่วนของยอดรวมที่อยู่นอกตารางที่เห็นอยู่แล้ว (แบบที่ 9+)
    // byAircraftCondition ของแบบที่ไม่โชว์ก็คือส่วนนั้น → ห้ามบวกซ้ำกับ hiddenScalar
    const hiddenResidual = round(Math.max(hiddenSum, hiddenScalar[c.key]));
    if (visiblePrev[c.key] > 0 && !submittedForThisKey) {
      // ผู้ใช้ล้างค่าทุกช่องของแบบที่โชว์อยู่ → อย่าให้ยอดรวมเก่าค้าง
      t[c.key] = hiddenResidual;
    } else if (knownSum > 0) {
      t[c.key] = round(knownSum + hiddenResidual);
    } else {
      t[c.key] = round(Math.max(num(general[c.key]), hiddenResidual));
    }
  }

  const sumTypes = round(Object.values(t.byType).reduce((s, v) => addHours(s, v), 0));
  const simSp = round(Object.entries(t.byAircraftDuty).reduce((s, [id, duties]) =>
    idx.byId.get(id)?.kind === 'sim' ? addHours(s, num(duties.SP)) : s, 0));
  t.sim = round(Object.entries(t.byType).reduce((s, [id, v]) => idx.byId.get(id)?.kind === 'sim' ? addHours(s, v) : s, 0));
  const simCount = normalizeSimCount(t.simCount);
  // simCount: single/multi = นับ SIM ทั้งหมดเป็นชั่วโมงจริง, none = ไม่นับ, ไม่ระบุ = legacy (นับเฉพาะ SP)
  let simReal = simSp;
  if (simCount === 'single' || simCount === 'multi') simReal = t.sim;
  else if (simCount === 'none') simReal = 0;
  const simNonCounted = Math.max(0, round(t.sim - simReal));
  const hasDutyEdits = (edits?.duties || []).some((e) => e.id && e.duty && num(e.hours) > 0);
  // ตาราง duty คือแหล่งความจริง → ปรับ hours ตามที่แก้ (ห้ามปล่อย scalar เก่าค้าง)
  if (hasDutyEdits) t.hours = Math.max(0, round(sumTypes - simNonCounted));
  if (!t.hours) t.hours = Math.max(0, round(sumTypes - simNonCounted));
  t.loggedHours = Math.max(round(num(general.loggedHours)), round(t.hours + simNonCounted));
  if (!t.single && !t.multi) {
    for (const [id, v] of Object.entries(t.byType)) {
      const kind = idx.byId.get(id)?.kind;
      if (kind === 'single') t.single = addHours(t.single, v);
      if (kind === 'multi') t.multi = addHours(t.multi, v);
    }
  }
  // ถ้าเลือกให้นับ SIM เป็น single/multi ให้รวมยอด SIM เข้า bucket และชั่วโมงจริงด้วย (เมื่อยังไม่ได้กรอกแยกเอง)
  if ((simCount === 'single' || simCount === 'multi') && t.sim > 0) {
    const simAsKind = Object.entries(t.byType).reduce((s, [id, v]) => idx.byId.get(id)?.kind === 'sim' ? addHours(s, v) : s, 0);
    if (simAsKind > 0) {
      if (simCount === 'single') {
        if (!(num(general.single) > 0)) t.single = addHours(t.single, simAsKind);
      } else {
        if (!(num(general.multi) > 0)) t.multi = addHours(t.multi, simAsKind);
      }
      t.hours = Math.max(t.hours, round(sumTypes));
    }
  } else if (simCount === 'none' && t.sim > 0) {
    t.hours = Math.max(0, round(sumTypes - t.sim));
  }
  if (invalid.length) t._dataIssues = invalid;
  return sanitizeOpening(t, list);
}

// ใช้ตัดสินใจว่ามีข้อมูลยอดยกมาอยู่จริงไหม (รวมกรณีมีแต่สภาพการบินแยกตามแบบ)
export function hasOpeningData(o) {
  if (!o || typeof o !== 'object') return false;
  if (num(o.hours) > 0 || num(o.loggedHours) > 0 || (Array.isArray(o._dataIssues) && o._dataIssues.length)) return true;
  const hasPositive = (map) => Object.values(map && typeof map === 'object' ? map : {}).some((v) =>
    v && typeof v === 'object' ? Object.values(v).some((x) => num(x) > 0) : num(v) > 0);
  if (hasPositive(o.byType) || hasPositive(o.byTypeDuty) || hasPositive(o.byAircraftDuty) || hasPositive(o.byAircraftCondition)) return true;
  return CONDS.some((c) => num(o[c.key]) > 0);
}

// ---------- Migration v1 -> v2 (pure) ----------
export function prepareMigrationV2({ aircraft = DEFAULT_AIRCRAFT, flights = [], opening = null, pageBreaks: breaks = [], simCountMigration = 0 } = {}) {
  const config = normalizeAircraft(aircraft);
  const idx = makeIndex(config);
  const quarantine = [];
  const migratedFlights = flights.map((source, i) => {
    const f = sanitizeFlight(source, config);
    if (!f) {
      const rawId = String(source?.id ?? '').replace(/[^A-Za-z0-9_-]/g, '_').slice(0, 60);
      quarantine.push({ id: rawId || `unreadable_${i + 1}`, issue: 'UNREADABLE_FLIGHT', source });
      return { source, migrated: null, issue: 'UNREADABLE_FLIGHT' };
    }
    const a = resolveAircraft(f, idx);
    if (a) {
      f.aircraftId = a.id;
      f._dataIssues = (f._dataIssues || []).filter((item) => item.code !== 'UNKNOWN_AIRCRAFT' && !(item.code === 'UNCONFIGURED_DUTY' && a.duties.includes(f.duty)));
      if (!a.duties.includes(f.duty) && !f._dataIssues.some((item) => item.code === 'UNCONFIGURED_DUTY')) f._dataIssues.push({ code: 'UNCONFIGURED_DUTY', field: 'duty', value: f.duty });
    } else if (!f._dataIssues?.some((item) => item.code === 'UNKNOWN_AIRCRAFT')) {
      f._dataIssues = [...(f._dataIssues || []), { code: 'UNKNOWN_AIRCRAFT', field: 'type', value: f.type }];
    }
    return { source, migrated: f, issue: null };
  });

  const valid = migratedFlights.filter((x) => x.migrated).map((x) => x.migrated);
  const anchored = valid.filter((f) => Number(f.ord) > 0);
  const missingOrd = valid.filter((f) => !(Number(f.ord) > 0));
  const withoutOrd = missingOrd.length;
  if (withoutOrd) {
    const byDate = missingOrd
      .map((f, i) => ({ f, i }))
      .sort((a, b) => String(a.f.date).localeCompare(String(b.f.date)) || a.i - b.i);
    if (!anchored.length) {
      // ไม่มีลำดับเดิมเลย → ใช้วันที่เป็นแกน (ไม่ใช่ UUID)
      byDate.forEach((e, i) => { e.f.ord = i * ORD_STEP; });
    } else {
      // มีลำดับอยู่แล้ว → เติมเฉพาะรายการที่หาย ต่อท้ายโดยไม่ขยับของเดิม
      let next = Math.max(...anchored.map((f) => Number(f.ord))) + ORD_STEP;
      byDate.forEach((e) => { e.f.ord = next; next += ORD_STEP; });
    }
  }

  const oldOpening = opening ? sanitizeOpening(opening, config) : null;
  const byAircraftDuty = Object.fromEntries(Object.entries(oldOpening?.byAircraftDuty || {}).map(([id, duties]) => [id, { ...(duties || {}) }]));
  const unresolvedOpening = {};
  for (const [key, value] of Object.entries(oldOpening?.byTypeDuty || {})) {
    const split = key.lastIndexOf('|');
    const ref = key.slice(0, split);
    const duty = key.slice(split + 1);
    const a = idx.byId.get(String(ref)) || idx.byName.get(upper(ref));
    if (a) {
      byAircraftDuty[a.id] ||= {};
      if (byAircraftDuty[a.id][duty] == null) byAircraftDuty[a.id][duty] = value;
    } else unresolvedOpening[key] = value;
  }
  const migratedOpening = oldOpening ? {
    ...oldOpening,
    version: 2,
    byTypeDuty: Object.fromEntries(Object.entries(oldOpening.byTypeDuty || {}).filter(([k]) => !(k in unresolvedOpening))),
    byAircraftDuty,
    _unresolvedByTypeDuty: unresolvedOpening,
    _dataIssues: [...(oldOpening._dataIssues || []), ...Object.entries(unresolvedOpening).map(([field, value]) => ({ code: 'UNKNOWN_AIRCRAFT_OPENING', field, value }))],
  } : null;

  const dataQuality = {
    invalidFlights: migratedFlights.filter((x) => !x.migrated).length,
    invalidHourFlights: migratedFlights.filter((x) => x.migrated?._dataIssues?.some((i) => i.code === 'INVALID_HOUR_PRECISION')).length,
    legacyDutyFlights: migratedFlights.filter((x) => x.migrated?._dataIssues?.some((i) => i.code === 'LEGACY_DUTY' || i.code === 'UNCONFIGURED_DUTY')).length,
    unknownAircraftFlights: migratedFlights.filter((x) => x.migrated?._dataIssues?.some((i) => i.code === 'UNKNOWN_AIRCRAFT')).length,
    unresolvedOpeningEntries: Object.keys(unresolvedOpening).length,
    openingIssues: oldOpening?._dataIssues?.length || 0,
    ordBackfilled: withoutOrd,
  };
  return {
    version: 2,
    config: { version: 2, v: 2, aircraft: config, pageBreaks: normalizePageBreaks(breaks), simCountMigration: Number(simCountMigration) || 0 },
    flights: migratedFlights,
    quarantine,
    opening: migratedOpening,
    dataQuality,
    requiresReview: Object.values(dataQuality).some((n) => n > 0),
  };
}

// กันกรณีแบบอากาศยานคนละลำแต่ชื่อเดียวกันถูกตัดทิ้งเป็น duplicate
export const flightKey = (f) => [
  f.date, f.type, f.aircraftId || '', f.number, f.dep, f.dest, f.duty, num(f.hours),
  normalizeSimCount(f.simCount) || '',
  ...CONDS.map((c) => num(f[c.key])),
].join('|');

export function filterNew(existing, incoming) {
  const seen = new Map();
  for (const f of existing) seen.set(flightKey(f), (seen.get(flightKey(f)) || 0) + 1);
  const out = [];
  for (const f of incoming) {
    const k = flightKey(f);
    if (seen.get(k) > 0) seen.set(k, seen.get(k) - 1);
    else out.push(f);
  }
  return out;
}

// ตั้งค่าการนับ SIM ให้เที่ยวบิน SIM เดิมทั้งหมดครั้งเดียว (ใช้ในหน้าต่างถามครั้งแรกหลังอัปเดต)
// onlyMissing = true (ค่าเริ่มต้น): แตะเฉพาะเที่ยว SIM ที่ยังไม่มี simCount เพื่อไม่ทับค่าที่ผู้ใช้เลือกใหม่แล้ว
export function applySimCountToSimFlights(flights = [], mode = 'none', aircraftList = null, { onlyMissing = true } = {}) {
  const count = normalizeSimCount(mode) || 'none';
  const idx = makeIndex(aircraftList || aircraftRecords);
  const updated = [];
  const out = (Array.isArray(flights) ? flights : []).map((f) => {
    if (!f || typeof f !== 'object' || !isSimFlight(f, idx)) return f;
    const cur = normalizeSimCount(f.simCount);
    if (onlyMissing ? cur !== null : cur === count) return f;
    const next = { ...f, simCount: count };
    updated.push(next);
    return next;
  });
  return { flights: out, updated };
}

// จำนวนเที่ยวบิน SIM ที่ยังไม่ระบุการนับ (ใช้ตัดสินว่าจะแสดงหน้าต่างถามครั้งแรกหรือไม่)
export function simCountPending(flights = [], aircraftList = null) {
  const idx = makeIndex(aircraftList || aircraftRecords);
  return (Array.isArray(flights) ? flights : []).filter((f) => f && typeof f === 'object' && isSimFlight(f, idx) && normalizeSimCount(f.simCount) === null).length;
}
