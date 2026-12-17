// xlsxfill.js — กรอกข้อมูลลงไฟล์แม่แบบ (template.xlsx = ไฟล์ต้นฉบับที่ล้างข้อมูลแล้ว)
// แก้เฉพาะค่าในช่องข้อมูล สูตร/สี/เส้น/dropdown ของต้นฉบับอยู่ครบ ไม่ใช้ DOM จึงทดสอบด้วย Node ได้
import {
  AIRCRAFT, CONDS, DUTIES, PAGE_SIZE, addTotals, getAircraft, isDefaultAircraft,
  isRealFlight, isSimFlight, isValidHourIncrement, normalizeSimCount, num, parseDateText, resolveAircraft, simCountOf,
} from './logic.js';

export const MAX_PAGES = 200;
// สูตรยอดสะสมใน Summary ต้องอ้างชีตหน้าสุดท้ายของแม่แบบ (เดิม S50 → ตอนนี้ S200)
const LAST_SHEET = `S${MAX_PAGES}`;
const FIRST_ROW = 4;

// ---------- ตัวช่วยคอลัมน์ ----------
export function colNum(letters) {
  let n = 0;
  for (const ch of letters) n = n * 26 + ch.charCodeAt(0) - 64;
  return n;
}
export function colLetters(n) {
  let s = '';
  while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

// Hidden export helpers: DE=aircraftId, DF=valid marker, DG=logged hours, DH=sim count code, DI=sim note
// Helper cumulative totals per aircraft slot (0..7) on hidden columns DJ:EG:
// DJ:DQ = SIM counted single, DR:DY = SIM counted multi, DZ:EG = legacy SIM SP / opening SP (counted real but uncategorized)
const SIM_SINGLE_BASE = colNum('DJ');
const SIM_MULTI_BASE = colNum('DR');
const SIM_LEGACY_BASE = colNum('DZ');
export const simHelperCol = (kind, slot) => colLetters((kind === 'single' ? SIM_SINGLE_BASE : kind === 'multi' ? SIM_MULTI_BASE : SIM_LEGACY_BASE) + slot);
export const simHiddenMaxCol = simHelperCol('legacy', 7); // EG

const CELL_MAX = 30000; // Excel รับข้อความในเซลล์ได้ไม่เกิน 32,767 ตัวอักษร
const xmlEsc = (s) => String(s).slice(0, CELL_MAX).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
// สตริงในสูตร Excel ใช้ "..." และเขียน " ภายในด้วย "" (ไม่ใช้ &quot; เพราะ formulaCell ใช้ xmlEsc อีกชั้น)
const fq = (x) => `"${String(x ?? '').replace(/"/g, '""')}"`;

export function isoToSerial(iso) {
  const text = parseDateText(iso);
  if (!text) return 0;
  const [y, m, d] = text.split('-').map(Number);
  return Math.round(Date.UTC(y, m - 1, d) / 86400000) + 25569;
}

// ---------- สร้าง XML ของเซลล์ ----------
const excelNumber = (v) => Number.isFinite(Number(v)) ? String(Number(Number(v).toPrecision(15))) : '0';
const numXml = (ref, s, v) => `<c r="${ref}"${s}><v>${excelNumber(v)}</v></c>`;
const strXml = (ref, s, v) => `<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${xmlEsc(v)}</t></is></c>`;
const cellXml = (ref, s, v) => (typeof v === 'number' ? numXml(ref, s, v) : strXml(ref, s, v));

// ---------- ใส่ค่าเข้าชีต ----------
// values: { 'B4': 45486, 'C4': 'AW139', ... }
export function fillSheetXml(xml, values) {
  const byRow = new Map();
  for (const [ref, v] of Object.entries(values)) {
    const m = /^([A-Z]+)(\d+)$/.exec(ref);
    const row = Number(m[2]);
    if (!byRow.has(row)) byRow.set(row, []);
    byRow.get(row).push({ ref, col: colNum(m[1]), v });
  }
  for (const [row, cells] of byRow) {
    const rowRe = new RegExp(`<row r="${row}"(?:\\s[^>]*)?>([\\s\\S]*?)</row>`);
    const rm = rowRe.exec(xml);
    if (!rm) throw new Error(`ไม่พบแถว ${row} ในแม่แบบ`);
    let inner = rm[1];
    for (const { ref, col, v } of cells) {
      const cellRe = new RegExp(`<c r="${ref}"((?:\\s+[A-Za-z:]+="[^"]*")*)\\s*(?:/>|>([\\s\\S]*?)</c>)`);
      const cm = cellRe.exec(inner);
      if (cm) {
        if (cm[2] && cm[2].includes('<f')) continue; // ไม่เขียนทับสูตร
        const st = /s="(\d+)"/.exec(cm[1]);
        const nx = cellXml(ref, st ? ` s="${st[1]}"` : '', v);
        inner = inner.replace(cm[0], () => nx);
      } else {
        // ไม่มีเซลล์นี้ในแถว → แทรกตามลำดับคอลัมน์
        const re = /<c r="([A-Z]+)\d+"/g;
        let at = inner.length, x;
        while ((x = re.exec(inner))) { if (colNum(x[1]) > col) { at = x.index; break; } }
        inner = inner.slice(0, at) + cellXml(ref, '', v) + inner.slice(at);
      }
    }
    const open = rm[0].slice(0, rm[0].indexOf('>') + 1);
    xml = xml.replace(rm[0], () => `${open}${inner}</row>`);
  }
  return xml;
}

// ---------- ค่าของแต่ละหน้า (ช่องที่ผู้ใช้กรอกในต้นฉบับ) ----------
// B=วันที่ C=แบบ D=หมายเลข E=ต้นทาง F=ปลายทาง G=ภารกิจ H=หน้าที่ I=ชั่วโมง
// T=X-Country U=Night Un-aided V=NVG W=IFR Training X=IMC
// BN–BO=SOLO (สูตรคำนวณเอง) BP=หมายเหตุ
const COND_COL = { xc: 'T', nightUn: 'U', nvg: 'V', ifr: 'W', imc: 'X' };
// ฐานคอลัมน์สภาพการบินต่อ 1 slot ใน S1/หน้าสุดท้าย (ใช้ทั้งยอดยกมาและ Summary)
// Summary I:M = NVG / Night Un-aided / X-Country / IFR / IMC
const CONDITION_SHEET_BASE = { nvg: 'CG', nightUn: 'BY', xc: 'BQ', ifr: 'CO', imc: 'CW' };
const CONDITION_SUMMARY_COL = { nvg: 'I', nightUn: 'J', xc: 'K', ifr: 'L', imc: 'M' };

export function pageValues(page, aircraft = []) {
  const v = {};
  const idx = {
    byId: new Map(aircraft.map((a) => [a.id, a])),
    byName: new Map(aircraft.map((a) => [a.name, a])),
  };
  page.rows.forEach((f, i) => {
    if (f.__blank) return; // แถวว่างในสมุดจริง: ปล่อยให้เซลล์ว่าง ไม่เขียนข้อมูล/ตัวช่วย
    const r = FIRST_ROW + i;
    v[`B${r}`] = isoToSerial(f.date);
    v[`C${r}`] = f.type;
    if (f.number !== '' && f.number != null) v[`D${r}`] = /^\d+$/.test(String(f.number)) ? Number(f.number) : String(f.number);
    if (f.dep) v[`E${r}`] = f.dep;
    if (f.dest) v[`F${r}`] = f.dest;
    if (f.mission) v[`G${r}`] = f.mission;
    if (f.duty) v[`H${r}`] = f.duty;
    // I = ชั่วโมงบินจริง (SIM จะนับเมื่อผู้ใช้เลือก single/multi; legacy SP นับจริง)
    v[`I${r}`] = isRealFlight(f, idx) ? num(f.hours) : 0;
    // Hidden export helpers: DE=stable Aircraft ID, DF=valid 0.1-hour marker,
    // DG=ชั่วโมงที่กรอกทั้งหมด, DH=sim count code, DI=sim note
    const matchedAircraft = resolveAircraft(f, idx);
    v[`DE${r}`] = matchedAircraft?.id || f.aircraftId || '';
    v[`DF${r}`] = isValidHourIncrement(f.hours) ? 1 : 0;
    v[`DG${r}`] = num(f.hours);
    if (matchedAircraft?.kind === 'sim') {
      const explicit = simCountOf(f);
      v[`DH${r}`] = explicit === 'single' ? 1 : explicit === 'multi' ? 2 : explicit === 'none' ? 0 : (String(f.duty || '').trim().toUpperCase() === 'SP' ? 3 : 0);
      if (f.simNote) v[`DI${r}`] = String(f.simNote).slice(0, 500);
    }
    for (const c of CONDS) if (num(f[c.key]) > 0) v[`${COND_COL[c.key]}${r}`] = num(f[c.key]);
    if (f.note) v[`BP${r}`] = f.note;
  });
  return v;
}

// ---------- ยอดยกมา (S1 แถว 23) ----------
const DUTY_BLOCKS = [
  ['CP/PI', 'Z', 8],
  ['PC', 'AH', 8],
  ['MP', 'AP', 8],
  ['IP', 'AX', 8],
  ['SP', 'BF', 8],
];
// SOLO: BN=ช่อง5, BO=ช่อง6
const SOLO_COLS = { 5: 'BN', 6: 'BO' };
export function openingValues(o, aircraft = null) {
  const t = o || {};
  const list = aircraft || getAircraft();
  const v = {};
  const put = (col, x) => { v[`${col}23`] = num(x); };
  // I23 = ยอดยกมา "ชั่วโมงบินจริง"; J/K ไม่รวม SIM อยู่แล้ว
  put('I', t.hours); put('J', t.single); put('K', t.multi);
  // ยอด SIM ยกมาเขียนผ่าน slot จริงของแบบ (L:S = slot 1..8) ด้านล่างนี้
  // ห้ามเขียนทับ S23 เพราะ S คือ slot ที่ 8 ไม่ใช่คอลัมน์ยอดรวม SIM เสมอไป
  const val = (a, duty) => {
    if (!a) return 0;
    const byId = duty ? t.byAircraftDuty?.[a.id]?.[duty] : t.byType?.[a.id];
    const canonical = duty ? t.byTypeDuty?.[`${a.id}|${duty}`] : undefined;
    const legacy = duty ? t.byTypeDuty?.[`${a.name}|${duty}`] : t.byType?.[a.name];
    return byId ?? canonical ?? legacy ?? 0;
  };
  for (let i = 0; i < 8; i++) put(colLetters(colNum('L') + i), val(list[i]));
  // สภาพการบิน: เขียนทั้งยอดรวม (T:X) และยอดแยกตาม slot (BQ/CG/BY/CO/CW + slot)
  // → Summary ทั้งแถวรวมและแถวต่อแบบอากาศยานเห็นยอดยกมาเดียวกัน
  for (const c of CONDS) {
    const base = CONDITION_SHEET_BASE[c.key];
    let perAircraftSum = 0;
    for (let i = 0; i < 8; i++) {
      const a = list[i];
      const raw = a
        ? (t.byAircraftCondition?.[a.id]?.[c.key]
            ?? t.byTypeCondition?.[`${a.id}|${c.key}`]
            ?? t.byTypeCondition?.[`${a.name}|${c.key}`]
            ?? 0)
        : 0;
      const value = num(raw);
      perAircraftSum = Math.round((perAircraftSum + value) * 10) / 10;
      put(colLetters(colNum(base) + i), value);
    }
    put(COND_COL[c.key], t[c.key] != null ? t[c.key] : perAircraftSum);
  }
  for (const [duty, start, count] of DUTY_BLOCKS) {
    for (let i = 0; i < count; i++) put(colLetters(colNum(start) + i), val(list[i], duty));
  }
  for (const [slot, col] of Object.entries(SOLO_COLS)) put(col, val(list[Number(slot)], 'SOLO'));
  // Opening SIM SP ยังนับเป็นชั่วโมงบินจริงตามกติกา legacy → เก็บใน helper แยกเพื่อให้ Summary Q20 ตรงกับแอป
  for (let k = 0; k < 8; k++) {
    const a = list[k];
    v[`${simHelperCol('legacy', k)}23`] = a?.kind === 'sim' ? val(a, 'SP') : 0;
  }
  return v;
}


// S1-S200: จัดกึ่งกลางแนวนอนทุก cell; แนวตั้งเฉพาะแถว 1–2 และ 29–34 (ยกเว้น BP4-BP21 ที่คงแนวนอนเดิม)
// คง style เดิมต่อ cell (ขอบ/สี/รูปแบบตัวเลข/แบบตัวอักษร) แล้วเพิ่มเฉพาะ alignment โดยไม่ทับ
const CELL_RE = /<c\b[^>]*\/>|<c\b[^>]*>[\s\S]*?<\/c>/g;
const DELETE_IN_S = new Set(['B26', 'C26', 'C27', 'C28']);
const CENTER_EXCEPT = new Set(Array.from({ length: 18 }, (_, i) => `BP${i + 4}`)); // BP4-BP21 หมายเหตุไม่จัดกึ่งกลาง
// v44 (ยึด Book2): แถว 3–28 ของ S1–S200 ไม่จัดกึ่งกลางแนวตั้ง (ชิดล่างตามค่าเริ่มต้น)
// แถว 1–2 และ 29–34 ยังคงกึ่งกลางทั้งแนวนอนและแนวตั้ง
const NO_VERTICAL_FROM = 3;
const NO_VERTICAL_TO = 28;
const rowOf = (ref) => Number(/\d+/.exec(ref)?.[0] ?? 0);
const wantsVertical = (ref) => {
  const r = rowOf(ref);
  return r < NO_VERTICAL_FROM || r > NO_VERTICAL_TO;
};
function centeredXf(sourceXf, vertical) {
  const m = /<xf\b([^>]*?)(\/?)>([\s\S]*?)(?:<\/xf>)?$/.exec(sourceXf || '');
  const attrs = (m?.[1] || '')
    .replace(/\sapplyAlignment="[^"]*"/g, '')
    .replace(/\sapplyAlignment='[^']*'/g, '');
  const inner = (m?.[3] || '')
    .replace(/<alignment\b[^>]*\/>/g, '')
    .replace(/<alignment\b[^>]*>[\s\S]*?<\/alignment>/g, '');
  const align = vertical
    ? '<alignment horizontal="center" vertical="center"/>'
    : '<alignment horizontal="center"/>';
  return `<xf${attrs} applyAlignment="1">${inner}${align}</xf>`;
}
// คงแนวนอนเดิม (เช่น BP = left) แล้วเพิ่ม/ตัดแนวตั้งตามแถว
function preservedAlignmentXf(sourceXf, vertical) {
  const m = /<xf\b([^>]*?)(\/?)>([\s\S]*?)(?:<\/xf>)?$/.exec(sourceXf || '');
  const attrs = (m?.[1] || '')
    .replace(/\sapplyAlignment="[^"]*"/g, '')
    .replace(/\sapplyAlignment='[^']*'/g, '');
  let inner = m?.[3] || '';
  const alignment = /<alignment\b([^>]*)\/>|<alignment\b([^>]*)>[\s\S]*?<\/alignment>/.exec(inner);
  const alignmentAttrs = (alignment?.[1] || alignment?.[2] || '')
    .replace(/\svertical="[^"]*"/g, '')
    .replace(/\svertical='[^']*'/g, '');
  inner = inner.replace(/<alignment\b[^>]*\/>/g, '').replace(/<alignment\b[^>]*>[\s\S]*?<\/alignment>/g, '').trim();
  const v = vertical ? ' vertical="center"' : '';
  return `<xf${attrs} applyAlignment="1"><alignment${alignmentAttrs}${v}/>${inner}</xf>`;
}
function cellRef(cell) { return /\br="([A-Z]+\d+)"/.exec(cell)?.[1] || ''; }
function cellStyle(cell) { return Number(/\bs="(\d+)"/.exec(cell)?.[1] ?? 0); }
function withStyle(cell, styleIndex) {
  if (/\bs=("[^"]*"|'[^']*')/.test(cell)) return cell.replace(/\bs=("[^"]*"|'[^']*')/, `s="${styleIndex}"`);
  return cell.replace(/<c\b/, `<c s="${styleIndex}"`);
}
async function centerS1S200(io, sheetPathsList) {
  const { getText, setText } = io;
  const stylesPath = 'xl/styles.xml';
  const styles = await getText(stylesPath);
  const cellXfs = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(styles);
  if (!cellXfs) return;
  const xfs = [...cellXfs[1].matchAll(/<xf\b(?:[^>]*\/>|[^>]*>[\s\S]*?<\/xf>)/g)].map((m) => m[0]);
  const baseIndex = xfs.length;
  const newXfs = [];
  const styleCache = new Map();
  const preservedCache = new Map();
  const addStyle = (cache, key, build) => {
    if (cache.has(key)) return cache.get(key);
    const index = baseIndex + newXfs.length;
    newXfs.push(build());
    cache.set(key, index);
    return index;
  };
  const styleFor = (sourceIndex, vertical) => {
    const xf = xfs[sourceIndex] || xfs[0] || '';
    const hasH = xf.includes('horizontal="center"');
    const hasV = xf.includes('vertical="center"');
    if (hasH && (vertical ? hasV : !hasV)) return sourceIndex;
    return addStyle(styleCache, `${sourceIndex}|${vertical ? 1 : 0}`, () => centeredXf(xf, vertical));
  };
  const preservedStyleFor = (sourceIndex, vertical) => {
    const xf = xfs[sourceIndex] || xfs[0] || '';
    const hasV = xf.includes('vertical="center"');
    if (vertical ? hasV : !hasV) return sourceIndex;
    return addStyle(preservedCache, `${sourceIndex}|${vertical ? 1 : 0}`, () => preservedAlignmentXf(xf, vertical));
  };
  // อ่าน sheet ทั้งหมดก่อน แล้วเขียน styles ทีหลัง เพื่อไม่ให้ index เพี้ยนระหว่าง process
  const sheets = [];
  for (const path of sheetPathsList) sheets.push({ path, xml: await getText(path) });
  const updatedSheets = sheets.map(({ path, xml }) => {
    const withoutDeleted = xml.replace(CELL_RE, (cell) => DELETE_IN_S.has(cellRef(cell)) ? '' : cell);
    const out = withoutDeleted.replace(CELL_RE, (cell) => {
      const ref = cellRef(cell);
      if (!ref) return cell;
      const vertical = wantsVertical(ref);
      if (CENTER_EXCEPT.has(ref)) return withStyle(cell, preservedStyleFor(cellStyle(cell), vertical));
      return withStyle(cell, styleFor(cellStyle(cell), vertical));
    });
    return { path, out };
  });
  const newStyles = styles
    .replace(/<cellXfs\b([^>]*)count="\d+"([^>]*)>/, (m, a, b) => `<cellXfs${a}count="${baseIndex + newXfs.length}"${b}>`)
    .replace(/<cellXfs\b([^>]*)count='\d+'([^>]*)>/, (m, a, b) => `<cellXfs${a}count='${baseIndex + newXfs.length}'${b}>`)
    .replace(/<\/cellXfs>/, `${newXfs.join('')}</cellXfs>`);
  const fixedStyles = /<cellXfs\b[^>]*count=/.test(newStyles) ? newStyles : newStyles.replace(/<cellXfs\b/, `<cellXfs count="${baseIndex + newXfs.length}"`);
  setText(stylesPath, fixedStyles);
  for (const { path, out } of updatedSheets) setText(path, out);
}
// ---------- ปรับแม่แบบให้ตรงกับรายการแบบอากาศยานของผู้ใช้ ----------
// แม่แบบมี 8 ช่องแบบอากาศยาน (ชื่อฝังอยู่ในสูตรและหัวคอลัมน์) → เปลี่ยนชื่อ/ชนิดเครื่องยนต์ตามที่ผู้ใช้ตั้ง
const TPL_NAMES = ['AW139', 'AW149', 'AS550', 'BELL212', 'UH1', 'H269', 'EN48', 'SIM']; // ชื่อในสูตร
const TPL_HEADERS = ['AW139', 'AW149', 'AS550', 'Bell212', 'UH1', 'H269', 'EN48', 'SIM']; // ชื่อในหัวคอลัมน์
const UNUSED = '?'; // ช่องที่ไม่ได้ใช้: ชื่อที่ไม่มีทางตรงกับเที่ยวบินใด
const q = (x) => fq(x);
const F_OPEN = '<f(?:\\s[^>]*[^/>])?>'; // แท็ก <f> ที่มีเนื้อหา (ไม่ใช่ <f .../> ของสูตรร่วม)

// เปลี่ยนชื่อในสูตรทุกที่พร้อมกัน (ผ่านโทเค็น กันกรณีสลับชื่อกันระหว่างช่อง)
export function renameFormulaNames(xml, slotNames) {
  return xml.replace(new RegExp(`(${F_OPEN})([\\s\\S]*?)(</f>)`, 'g'), (m, a, body, z) => {
    let b = body;
    // แม่แบบ (หลัง Excel re-save) เก็บ string literal ในสูตรเป็น "NAME" (ไม่ใช่ &quot;NAME&quot;)
    // รองรับทั้งสอง encoding เพื่อไม่ให้การเปลี่ยนชื่อแบบกลายเป็น no-op
    TPL_NAMES.forEach((old, i) => {
      b = b.split(`&quot;${old}&quot;`).join(`\uE000${i}\uE000`);
      b = b.split(q(old)).join(`\uE000${i}\uE000`);
    });
    slotNames.forEach((nw, i) => { b = b.split(`\uE000${i}\uE000`).join(q(nw)); });
    return a + b + z;
  });
}

export function setFormulaText(xml, ref, text) {
  const re = new RegExp(`(<c r="${ref}"(?:\\s+[A-Za-z:]+="[^"]*")*>\\s*${F_OPEN})([\\s\\S]*?)(</f>)`);
  return xml.replace(re, (m, a, b, z) => a + text + z);
}

// S4:S21 คือสูตรดึงยอด SIM ไปรวมที่ S24 → เปลี่ยนจาก I (ชั่วโมงจริง) ไป DG (ชั่วโมงที่กรอกทั้งหมด)
// เปลี่ยนเฉพาะ reference $I4 เพื่อไม่ให้ทับชื่อแบบอากาศยานที่ customizeTemplate เปลี่ยนไว้แล้ว
export function retargetSimHoursColumn(xml) {
  const re = new RegExp(`(<c r="S4"(?:\\s+[A-Za-z:]+="[^"]*")*>\\s*${F_OPEN})([\\s\\S]*?)(</f>)`);
  return xml.replace(re, (m, a, body, z) => a + body.replace(/\$I4\b/g, '$DG4') + z);
}

// SIM อยู่ slot ใดก็ได้ (ไม่จำเป็นต้อง slot สุดท้าย) → เปลี่ยน I ของ slot SIM เป็น DG ทุกแถวข้อมูล
export function retargetSimHoursColumns(xml, aircraft = null) {
  if (!Array.isArray(aircraft)) return retargetSimHoursColumn(xml);
  const simCols = new Set(aircraft.map((a, i) => (a?.kind === 'sim' && i < 8 ? colLetters(colNum('L') + i) : null)).filter(Boolean));
  if (!simCols.size) return xml;
  return xml.replace(/<c r="([A-Z]+)(\d+)"([^>]*)>(<f[^>]*>)([\s\S]*?)(<\/f>)<\/c>/g, (m, col, r, attrs, fo, body, z) => {
    const row = Number(r);
    if (!simCols.has(col) || row < 4 || row > 21) return m;
    const next = body.replace(new RegExp(`\\$?I${row}\\b`, 'g'), `$DG${row}`);
    return next === body ? m : `<c r="${col}${r}"${attrs}>${fo}${next}${z}</c>`;
  });
}

const engineFormula = (names, r) =>
  (names.length ? `IF(OR(${names.map((n) => `C${r}=${q(n)}`).join(',')}), I${r},${q('-')})` : `IF(FALSE, I${r},${q('-')})`);

// ชั่วโมงบินเป็นตัวเลข Decimal Hours ไม่ใช่รายการ dropdown แบบเพิ่มทีละ 0.1
export function retargetHoursValidation(xml) {
  return xml.replace(/<dataValidation\b([^>]*\bsqref="I4:I21"[^>]*)><formula1>[\s\S]*?<\/formula1>(?:<formula2>[\s\S]*?<\/formula2>)?<\/dataValidation>/, (m, rawAttrs) => {
    let attrs = rawAttrs.replace(/\s+type="[^"]*"/, '').replace(/\s+operator="[^"]*"/, '');
    attrs += ' type="decimal" operator="between"';
    return `<dataValidation${attrs}><formula1>0</formula1><formula2>24</formula2></dataValidation>`;
  });
}

// รายการ dropdown ของช่อง "Type" (C)
export function retargetTypeValidation(xml, names) {
  return xml.replace(
    /(<dataValidation [^>]*sqref="C\d+:C\d+"[^>]*><formula1>)[\s\S]*?(<\/formula1>)/g,
    (m, a, z) => `${a}AircraftTypeList${z}`,
  );
}

export function renameSharedStrings(sst, slotNames) {
  return sst.split(/(<si>[\s\S]*?<\/si>)/).map((p) => {
    if (!p.startsWith('<si>')) return p;
    const i = TPL_HEADERS.indexOf(p.replace(/<[^>]+>/g, ''));
    if (i < 0) return p;
    return slotNames[i] === UNUSED ? '<si><t/></si>' : `<si><t>${xmlEsc(slotNames[i])}</t></si>`;
  }).join('');
}

// ชีต Summary: เขียนแถวแบบอากาศยาน (แถว 5–12) ใหม่ตามรายการของผู้ใช้
// SOLO อยู่ในคอลัมน์ C ของ Summary และอ้าง BC/BD ของหน้าสุดท้ายเท่านั้น (ช่อง 5 และ 6)
const DUTY_FIRST_COL = { 'CP/PI': 'Z', PC: 'AH', MP: 'AP', IP: 'AX', SP: 'BF' };
const DUTY_SUMMARY_COL = { SOLO: 'C', 'CP/PI': 'D', PC: 'E', MP: 'F', IP: 'G', SP: 'H' };
const SOLO_SHEET_COL = { 5: 'BN', 6: 'BO' };
function dutySheetRef(duty, slotIndex) {
  if (duty === 'SOLO') {
    const col = SOLO_SHEET_COL[slotIndex];
    return col ? `'${LAST_SHEET}'!${col}24` : null;
  }
  const base = DUTY_FIRST_COL[duty];
  if (!base) return null;
  return `'${LAST_SHEET}'!${colLetters(colNum(base) + slotIndex)}24`;
}

function setSummaryCell(xml, ref, spec) {
  const re = new RegExp(`<c r="${ref}"((?:\\s+[A-Za-z:]+="[^"]*")*)\\s*(?:/>|>[\\s\\S]*?</c>)`);
  const m = re.exec(xml);
  if (!m) return xml;
  const st = /s="(\d+)"/.exec(m[1]);
  const s = st ? ` s="${st[1]}"` : '';
  let out;
  if (!spec) out = `<c r="${ref}"${s}/>`;
  else if (spec.text !== undefined) out = `<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${xmlEsc(spec.text)}</t></is></c>`;
  else {
    // แม่แบบใช้ shared formula (Q5:Q19 si=0) → ต้องตัด t/ref/si ออกทุกครั้งที่เขียนทับ
    // ไม่เช่นนั้น Q13:Q19 ที่ยังเป็น follower จะเหลือ but ไม่มี master → Excel แจ้ง repair
    out = `<c r="${ref}"${s}><f>${spec.f}</f></c>`;
  }
  return xml.replace(m[0], () => out);
}

// P0-4: คอลัมน์ engine ของ Summary = N:SIM, O:SINGLE, P:MULTI (ไม่ใช่ M/N/O)
// แม่แบบอ้าง S24 เพราะ SIM อยู่ slot สุดท้าย; config v2 ย้าย slot ได้ → ต้องคำนวณจากตำแหน่งจริง
const engineSlotRef = (slotIndex) => `'${LAST_SHEET}'!${colLetters(colNum('L') + slotIndex)}24`;

export function rebuildSummary(xml, aircraft) {
  const simRows = [];
  const simSlots = [];
  for (let k = 0; k < 8; k++) {
    const r = 5 + k;
    const a = aircraft[k];
    const cells = {};
    if (a) {
      cells.B = { text: a.name };
      // SIM: แสดงชั่วโมงแยกตามทุกหน้าที่ในแถวของตัวเอง (ไม่ปนกับชั่วโมงเครื่องจริง)
      // N = SIM total (ชั่วโมงที่กรอกทั้งหมด), O/P = SIM ที่ผู้ใช้เลือกนับเป็น Single/Multi ต่อเที่ยว
      const summaryDuties = a.kind === 'sim' ? DUTIES : (a.duties || []);
      const refs = summaryDuties.map((d) => ({ d, ref: dutySheetRef(d, k) })).filter((x) => x.ref);
      for (const x of refs) {
        const col = DUTY_SUMMARY_COL[x.d];
        if (col) cells[col] = { f: x.ref };
      }
      if (a.kind === 'sim') {
        cells.N = { f: engineSlotRef(k) };
        cells.O = { f: `'${LAST_SHEET}'!${simHelperCol('single', k)}24` };
        cells.P = { f: `'${LAST_SHEET}'!${simHelperCol('multi', k)}24` };
        simRows.push(r);
        simSlots.push({ r, k });
      } else if (a.kind === 'single') {
        cells.O = { f: `SUM(C${r}:H${r})` };
      } else if (a.kind === 'multi') {
        cells.P = { f: `SUM(C${r}:H${r})` };
      }
    }
    // แม่แบบจัดลำดับแถว 5–12 ไม่ตรงกับ slot (5,6,4,3,2,0,1,7)
    // → ต้องเขียน I:M ใหม่ให้ตรง slot เดียวกับ duty/engine ไม่งั้น condition จะไปตกเครื่องอื่น
    for (const { key } of CONDS) {
      const col = CONDITION_SUMMARY_COL[key];
      if (col) cells[col] = { f: `'${LAST_SHEET}'!${colLetters(colNum(CONDITION_SHEET_BASE[key]) + k)}24` };
    }
    for (const col of 'BCDEFGHIJKLMNOP') xml = setSummaryCell(xml, `${col}${r}`, cells[col] || null);
  }
  // แถว 20 (ยอดรวมสภาพการบิน) ในแม่แบบอ้าง T:X ของ S50 → ต้องขยับมาที่หน้าสุดท้าย (S200)
  // COND_COL T:X เป็นยอดรวมทั้งหมด ต่างจาก BQ:DD ที่เป็นยอดแยกตามแบบในแถว 5–12
  for (const { key } of CONDS) {
    const col = CONDITION_SUMMARY_COL[key];
    if (col) xml = setSummaryCell(xml, `${col}20`, { f: `'${LAST_SHEET}'!${COND_COL[key]}24` });
  }
  // Q ของแต่ละแถวต้องเป็นยอด "จริง" ของแถวนั้น:
  // เครื่องจริง = ผลรวมหน้าที่; SIM = Single/Multi ที่เลือกนับ + legacy SP/ยอดยกมา SP
  for (let k = 0; k < 8; k++) {
    const r = 5 + k;
    const sim = simSlots.find((x) => x.r === r);
    xml = setSummaryCell(xml, `Q${r}`, {
      f: sim
        ? `O${r}+P${r}+'${LAST_SHEET}'!${simHelperCol('legacy', sim.k)}24`
        : `SUM(C${r}:H${r})`,
    });
  }
  // Q13:Q19 เป็น follower ของ shared formula เดิม → เขียนให้เป็นสูตรปกติเพื่อไม่ให้ค้าง si ที่ไม่มี master
  for (let r = 13; r <= 19; r++) xml = setSummaryCell(xml, `Q${r}`, { f: `SUM(C${r}:H${r})` });
  // ยอดรวมตามหน้าที่ (แถว 20) ต้องหักแถว SIM ออก — ไม่นำ SIM ไปบวกกับชั่วโมงบินเครื่องจริง
  for (const col of 'CDEFGH') {
    const minus = simRows.length ? simRows.map((r) => `-${col}${r}`).join('') : '';
    xml = setSummaryCell(xml, `${col}20`, { f: `SUM(${col}5:${col}19)${minus}` });
  }
  // N20/O20/P20 เป็นยอดรวมต่อ engine — แม่แบบฝัง <v>0</v> ไว้
  // ถ้าไม่เขียนทับ โปรแกรมที่อ่าน cached value (ไม่ recalculation) จะเห็น O/P = 0 ทั้งที่สูตรถูกต้อง
  for (const col of 'NOP') xml = setSummaryCell(xml, `${col}20`, { f: `SUM(${col}5:${col}19)` });
  // Q20 (คอลัมน์ TOTAL = "ชั่วโมงบินรวม") = O20:P20 (รวม SIM ที่เลือก single/multi)
  // + helper legacy ของ SIM (SIM SP ก่อน migration / ยอดยกมา SP) โดยไม่บวกซ้ำกับ O/P
  const legacyRefs = simSlots.map((x) => `'${LAST_SHEET}'!${simHelperCol('legacy', x.k)}24`);
  xml = setSummaryCell(xml, 'Q20', { f: `SUM(O20:P20${legacyRefs.length ? `,${legacyRefs.join(',')}` : ''})` });
  return xml;
}

// ช่อง (แบบ|หน้าที่) ที่ชีต Summary ต้นฉบับอ้างถึง — นอกจากนี้ต้นฉบับไม่รวมไว้
const ORIGINAL_SUMMARY_COVERED = new Set([
  'AW139|CP/PI', 'AW139|PC', 'AW139|MP', 'AW139|IP', 'AW139|SP',
  'AW149|CP/PI', 'AW149|PC', 'AW149|MP', 'AW149|IP', 'AW149|SP',
  'AS550|CP/PI', 'AS550|PC', 'AS550|MP', 'AS550|IP', 'AS550|SP',
  'BELL212|CP/PI', 'BELL212|PC', 'BELL212|MP', 'BELL212|IP', 'BELL212|SP',
  'UH1|CP/PI', 'UH1|PC', 'UH1|MP', 'UH1|IP', 'UH1|SP',
  'H269|CP/PI', 'H269|PC', 'H269|SOLO',
  'EN48|CP/PI', 'EN48|SOLO',
  'SIM|CP/PI',
]);

// เปลี่ยนหัวคอลัมน์ที่แม่แบบเก็บเป็น inlineStr (ไม่ใช่ sharedStrings)
function setInlineHeader(xml, ref, value) {
  const re = new RegExp(`<c r="${ref}"((?:\\s+[A-Za-z:]+="[^"]*")*)\\s*(?:/>|>([\\s\\S]*?)</c>)`);
  const m = re.exec(xml);
  if (!m) return xml;
  const style = /\bs="(\d+)"/.exec(m[1]);
  const attrs = style ? ` s="${style[1]}"` : '';
  const cell = value
    ? `<c r="${ref}"${attrs} t="inlineStr"><is><t xml:space="preserve">${xmlEsc(value)}</t></is></c>`
    : `<c r="${ref}"${attrs} t="inlineStr"><is><t></t></is></c>`;
  return xml.replace(m[0], () => cell);
}

const HEADER_GROUPS = [
  ['L', 8, 0],       // Aircraft type totals
  ['Z', 8, 0],       // CP/PI
  ['AH', 8, 0],      // PC
  ['AP', 8, 0],      // MP
  ['AX', 8, 0],      // IP
  ['BF', 8, 0],      // SP
];
function retargetInlineHeaders(xml, aircraft) {
  for (const [start, count, offset] of HEADER_GROUPS) {
    for (let i = 0; i < count; i++) {
      const name = aircraft[i + offset]?.name || '';
      xml = setInlineHeader(xml, `${colLetters(colNum(start) + i)}3`, name);
    }
  }
  // SOLO รองรับเฉพาะช่องแบบอากาศยานลำดับ 5 และ 6 ในโครงสร้าง Excel นี้
  xml = setInlineHeader(xml, 'BN3', aircraft[5]?.name || '');
  xml = setInlineHeader(xml, 'BO3', aircraft[6]?.name || '');
  return xml;
}

export async function customizeTemplate({ getText, setText }, aircraft) {
  const paths = sheetPaths(await getText('xl/workbook.xml'), await getText('xl/_rels/workbook.xml.rels'));
  const slotNames = Array.from({ length: 8 }, (_, i) => aircraft[i]?.name ?? UNUSED);
  const names = aircraft.map((a) => a.name);
  const singles = aircraft.filter((a) => a.kind === 'single').map((a) => a.name);
  const multis = aircraft.filter((a) => a.kind === 'multi').map((a) => a.name);

  for (let n = 1; n <= MAX_PAGES; n++) {
    const path = paths[`S${n}`];
    if (!path) continue;
    let x = renameFormulaNames(await getText(path), slotNames);
    x = setFormulaText(x, 'J4', engineFormula(singles, 4));
    x = setFormulaText(x, 'K4', engineFormula(multis, 4));
    x = setFormulaText(x, 'K5', engineFormula(multis, 5));
    x = retargetTypeValidation(x, names);
    x = retargetInlineHeaders(x, aircraft);
    setText(path, x);
  }
  // แม่แบบรุ่นนี้ใช้ inline strings และไม่มี sharedStrings.xml; รองรับทั้งสองแบบ
  try {
    const shared = await getText('xl/sharedStrings.xml');
    setText('xl/sharedStrings.xml', renameSharedStrings(shared, slotNames));
  } catch (e) {
    if (!/not found|ENOENT|missing|undefined/i.test(String(e?.message || e))) throw e;
  }
  // Rebuild Summary from each Aircraft's own Duty configuration; formulas still use cumulative last-sheet cells.
  if (paths.Summary) setText(paths.Summary, rebuildSummary(await getText(paths.Summary), aircraft));
}

// ---------- หา path ของชีตจากชื่อ ----------
export function sheetPaths(workbookXml, relsXml) {
  const rid2t = {};
  for (const m of relsXml.matchAll(/<Relationship\s[^>]*>/g)) {
    const id = /Id="([^"]+)"/.exec(m[0]);
    const tg = /Target="([^"]+)"/.exec(m[0]);
    if (id && tg) rid2t[id[1]] = tg[1];
  }
  const out = {};
  for (const m of workbookXml.matchAll(/<sheet\s[^>]*\/>/g)) {
    const name = /name="([^"]+)"/.exec(m[0])?.[1];
    const rid = /r:id="([^"]+)"/.exec(m[0])?.[1];
    if (name && rid && rid2t[rid]) out[name] = 'xl/' + rid2t[rid].replace(/^\/?(xl\/)?/, '');
  }
  return out;
}


// ---------- Dynamic Excel sheets: รองรับ Aircraft/Duty มากกว่า 8 ช่องในแม่แบบเดิม ----------
const xEscAttr = (s) => xmlEsc(s).replace(/"/g, '&quot;');
const inlineCell = (ref, value, style='') => `<c r="${ref}"${style} t="inlineStr"><is><t xml:space="preserve">${xmlEsc(value ?? '')}</t></is></c>`;
const numberCell = (ref, value, style='') => `<c r="${ref}"${style}><v>${excelNumber(value)}</v></c>`;
const formulaCell = (ref, formula, style='') => `<c r="${ref}"${style}><f>${xmlEsc(formula)}</f></c>`;
function worksheetXml(rows, lastCol, lastRow, colsXml = '') {
  const body = rows.map((cells, i) => `<row r="${i+1}">${cells.join('')}</row>`).join('');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:${lastCol}${lastRow}"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="18"/>${colsXml}<sheetData>${body}</sheetData><autoFilter ref="A1:${lastCol}${lastRow}"/><pageMargins left="0.25" right="0.25" top="0.5" bottom="0.5" header="0.2" footer="0.2"/></worksheet>`;
}
function registerSheet(workbookXml, relsXml, contentTypesXml, name, target) {
  const sheetIds = [...workbookXml.matchAll(/<sheet\b[^>]*sheetId="(\d+)"/g)].map(m => Number(m[1]));
  const relIds = [...relsXml.matchAll(/\bId="rId(\d+)"/g)].map(m => Number(m[1]));
  const sheetId = Math.max(0, ...sheetIds) + 1;
  const relId = Math.max(0, ...relIds) + 1;
  const rid = `rId${relId}`;
  const sheetTag = `<sheet name="${xEscAttr(name)}" sheetId="${sheetId}" r:id="${rid}"/>`;
  workbookXml = workbookXml.replace('</sheets>', `${sheetTag}</sheets>`);
  relsXml = relsXml.replace('</Relationships>', `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="${target.replace(/^xl\//,'')}"/></Relationships>`);
  contentTypesXml = contentTypesXml.replace('</Types>', `<Override PartName="/${target}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`);
  return { workbookXml, relsXml, contentTypesXml };
}
// Excel จำกัดสูตรให้สั้นกว่า 8,192 ตัวอักษร → ห้ามรวม 200 SUMIFS ในสูตรเดียว
// แบ่งเป็นชุดละ 40 ชีต เก็บในคอลัมน์ตัวช่วย I:M แล้วค่อย SUM อีกทีที่ E
const SHEETS_PER_CHUNK = 40;
function formulaChunksForDuty(aircraftIdCell, dutyCell, hoursCol = 'I') {
  const chunks = [];
  for (let start = 1; start <= MAX_PAGES; start += SHEETS_PER_CHUNK) {
    const end = Math.min(MAX_PAGES, start + SHEETS_PER_CHUNK - 1);
    const parts = [];
    for (let n = start; n <= end; n++) {
      const sh = `'S${n}'`;
      // Aggregate by stable Aircraft ID, not the editable display name.
      // SIM ใช้ DG (ชั่วโมงที่กรอกทั้งหมด) เพื่อยังเห็นยอดจำลองแม้ไม่นับเป็นชั่วโมงบินจริง
      // DF=1 excludes invalid precision values even if this module is called outside the UI guard.
      parts.push(`SUMIFS(${sh}!$${hoursCol}$4:$${hoursCol}$21,${sh}!$DE$4:$DE$21,$${aircraftIdCell},${sh}!$H$4:$H$21,$${dutyCell},${sh}!$DF$4:$DF$21,1)`);
    }
    chunks.push(parts.join('+'));
  }
  return chunks;
}
const HELPER_COLS = ['I', 'J', 'K', 'L', 'M']; // 5 ชุด × 40 ชีต = 200
const HELPER_COLS_XML = '<col min="9" max="13" width="0" hidden="1" customWidth="1"/>';
export function buildDynamicAircraftSummary(aircraft, opening = null, flights = []) {
  const rows = [[
    inlineCell('A1','Aircraft'), inlineCell('B1','Kind'), inlineCell('C1','Flight Duty'),
    inlineCell('D1','Opening Balance (h)'), inlineCell('E1','Flight Hours (h)'), inlineCell('F1','Total Hours (h)'),
    inlineCell('G1','Aircraft ID'), inlineCell('H1','Aircraft Type List'),
    ...HELPER_COLS.map((c) => inlineCell(`${c}1`, 'Part')),
  ]];
  let r = 2;
  const idx = {
    byId: new Map((aircraft || []).map((a) => [a.id, a])),
    byName: new Map((aircraft || []).map((a) => [a.name, a])),
  };
  const openingById = opening?.byAircraftDuty || {};
  const openingByType = opening?.byTypeDuty || {};
  for (const a of aircraft || []) {
    const dutySet = new Set(a.duties || []);
    for (const f of flights || []) {
      const belongs = resolveAircraft(f, idx)?.id === a.id;
      if (belongs && f.duty) dutySet.add(f.duty);
    }
    for (const key of Object.keys(openingByType)) {
      const split = key.lastIndexOf('|');
      if (split < 0) continue;
      const ref = key.slice(0, split);
      const owner = idx.byId.get(ref) || idx.byName.get(String(ref).trim().toUpperCase());
      if (owner?.id === a.id || ref === a.name) dutySet.add(key.slice(split + 1));
    }
    for (const duty of Object.keys(openingById[a.id] || {})) dutySet.add(duty);
    for (const duty of dutySet) {
      const open = Number(openingById[a.id]?.[duty]
        ?? openingByType[`${a.id}|${duty}`]
        ?? openingByType[`${a.name}|${duty}`]
        ?? 0);
      const ar = String(r);
      const hoursCol = a.kind === 'sim' ? 'DG' : 'I';
      const chunks = formulaChunksForDuty(`G${ar}`, `C${ar}`, hoursCol);
      rows.push([
        inlineCell(`A${r}`,a.name), inlineCell(`B${r}`,a.kind), inlineCell(`C${r}`,duty),
        numberCell(`D${r}`,open), formulaCell(`E${r}`,`SUM(${HELPER_COLS[0]}${r}:${HELPER_COLS[HELPER_COLS.length-1]}${r})`),
        formulaCell(`F${r}`,`D${r}+E${r}`),
        inlineCell(`G${r}`,a.id || ''), inlineCell(`H${r}`,a.name),
        ...HELPER_COLS.map((col, i) => formulaCell(`${col}${r}`, chunks[i] || '0')),
      ]);
      r++;
    }
  }
  if (r === 2) rows.push([inlineCell('A2','No aircraft configured')]);
  return worksheetXml(rows, 'M', Math.max(r-1,(aircraft||[]).length+1), HELPER_COLS_XML);
}
export function buildDynamicDataQuality(flights, opening = null) {
  const rows = [[inlineCell('A1','Record'),inlineCell('B1','Aircraft'),inlineCell('C1','Date / Field'),inlineCell('D1','Issue Code'),inlineCell('E1','Original Value')]];
  let r=2;
  for (const f of flights || []) for (const issue of f._dataIssues || []) {
    rows.push([inlineCell(`A${r}`,f.id || 'Flight'),inlineCell(`B${r}`,f.type || ''),inlineCell(`C${r}`,`${f.date || ''} ${issue.field || ''}`),inlineCell(`D${r}`,issue.code || 'DATA_QUALITY'),inlineCell(`E${r}`,String(issue.value ?? ''))]); r++;
  }
  for (const issue of opening?._dataIssues || []) {
    rows.push([inlineCell(`A${r}`,'Opening Balance'),inlineCell(`B${r}`,''),inlineCell(`C${r}`,issue.field || ''),inlineCell(`D${r}`,issue.code || 'DATA_QUALITY'),inlineCell(`E${r}`,String(issue.value ?? ''))]); r++;
  }
  if (r===2) rows.push([inlineCell('A2','No data quality issues')]);
  return worksheetXml(rows,'E',r-1);
}
async function addDynamicSheets(io, aircraft, opening, flights) {
  const {getText,setText}=io;
  let wb=await getText('xl/workbook.xml');
  let rels=await getText('xl/_rels/workbook.xml.rels');
  let ct=await getText('[Content_Types].xml');
  const paths=sheetPaths(wb,rels);
  const nextNum=Math.max(0,...Object.values(paths).map(x=>Number(/sheet(\d+)\.xml$/.exec(x)?.[1]||0)))+1;
  const defs=[['Aircraft Summary',`xl/worksheets/sheet${nextNum}.xml`,buildDynamicAircraftSummary(aircraft,opening,flights)],['Data Quality',`xl/worksheets/sheet${nextNum+1}.xml`,buildDynamicDataQuality(flights,opening)]];
  for (const [name,path,xml] of defs) {
    const found=paths[name];
    if (found) setText(found,xml);
    else {
      const reg=registerSheet(wb,rels,ct,name,path);
      wb=reg.workbookXml; rels=reg.relsXml; ct=reg.contentTypesXml;
      setText(path,xml);
    }
  }
  const listEnd=Math.max(2,(aircraft||[]).length+1);
  const defined=`<definedName name="AircraftTypeList">'Aircraft Summary'!$H$2:$H$${listEnd}</definedName>`;
  if (/<definedNames>/.test(wb)) {
    wb = wb.replace(/<definedName\b[^>]*\bname="AircraftTypeList"[^>]*>[\s\S]*?<\/definedName>/g, '');
    wb = wb.replace('</definedNames>',`${defined}</definedNames>`);
  } else wb=wb.replace('</sheets>',`</sheets><definedNames>${defined}</definedNames>`);
  setText('xl/workbook.xml',wb); setText('xl/_rels/workbook.xml.rels',rels); setText('[Content_Types].xml',ct);
}


// Reserve hidden columns DE:EG for export-only metadata; visible logbook layout remains unchanged.
// DE=Aircraft ID, DF=0.1-hour marker, DG=logged hours, DH=sim count code, DI=sim note
// DJ:EG = helper cumulative totals for SIM single/multi/legacy per aircraft slot.
export function addHiddenExportColumns(xml) {
  xml = xml.replace(/(<dimension\b[^>]*\bref="[A-Z]+\d+:)([A-Z]+)(\d+)("[^>]*\/>)/, (m, a, lastCol, row, z) => {
    const current = colNum(lastCol);
    return a + colLetters(Math.max(current, colNum(simHiddenMaxCol))) + row + z;
  });
  const colXml = `<col min="109" max="${colNum(simHiddenMaxCol)}" width="0" hidden="1" customWidth="1"/>`;
  if (/<cols>[\s\S]*?<\/cols>/.test(xml)) {
    if (!new RegExp(`<col\\b[^>]*\\bmin="109"[^>]*\\bmax="${colNum(simHiddenMaxCol)}"[^>]*\\bhidden="1"`).test(xml)) {
      xml = xml.replace('</cols>', `${colXml}</cols>`);
    }
  } else {
    xml = xml.replace(/<sheetFormatPr\b[^>]*\/>/, (m) => `${m}<cols>${colXml}</cols>`);
  }
  return xml;
}

// เพิ่มคอลัมน์ตัวช่วย SIM (DJ:EG) ทุกชีต S: row 23 = ยอดยกมาชีตก่อนหน้า (S1 เป็นค่า opening),
// row 4–21 = สะสมตาม slot/duty + ค่าที่ตรงเงื่อนไข, row 22/24 = ผลต่าง/ยอดสะสมส่งต่อ
export function addSimHelperColumns(xml, sheetNo, aircraft = []) {
  const helperDefs = [];
  for (let k = 0; k < 8; k++) {
    const name = aircraft[k]?.name || UNUSED;
    helperDefs.push({ col: simHelperCol('single', k), code: 1, name });
    helperDefs.push({ col: simHelperCol('multi', k), code: 2, name });
    helperDefs.push({ col: simHelperCol('legacy', k), code: 3, name });
  }
  // Excel ต้องการให้ลำดับ <c> ใน row เรียงตามคอลัมน์จากซ้ายไปขวา (DJ..DQ, DR..DY, DZ..EG)
  helperDefs.sort((a, b) => colNum(a.col) - colNum(b.col));
  const cellsFor = (row) => helperDefs.map(({ col, code, name }) => {
    if (row >= 4 && row <= 21) {
      const prev = row === 4 ? 23 : row - 1;
      const f = `IF(AND(C${row}=${q(name)},$DH${row}=${code}),I${row}+${col}${prev},${col}${prev})`;
      return `<c r="${col}${row}"><f>${xmlEsc(f)}</f></c>`;
    }
    if (row === 22) return `<c r="${col}22"><f>${col}21-${col}23</f></c>`;
    if (row === 23) {
      if (Number(sheetNo) === 1) return `<c r="${col}23"><v>0</v></c>`;
      return `<c r="${col}23"><f>'S${Number(sheetNo) - 1}'!${col}24</f></c>`;
    }
    if (row === 24) return `<c r="${col}24"><f>${col}22+${col}23</f></c>`;
    return '';
  }).join('');
  return xml.replace(/<row\b([^>]*)>([\s\S]*?)<\/row>/g, (m, attrs, inner) => {
    const rowNo = Number(/\br="(\d+)"/.exec(attrs)?.[1]);
    if (rowNo < 4 || rowNo > 24) return m;
    return `<row${attrs}>${inner}${cellsFor(rowNo)}</row>`;
  });
}

// ---------- รวมทั้งหมด ----------
// getText(path) → Promise<string>, setText(path, string)
// บังคับให้ Excel คำนวณสูตรทั้งหมดตอนเปิดไฟล์ (แอปเขียนสูตรแบบไม่มี cached value)
// แก้เคสแม่แบบมี calcMode="manual" ที่ทำให้ Excel แสดงค่าว่าง/0 (แต่ Google Sheets คำนวณให้อยู่)
export function ensureFullCalcOnLoad(wbXml) {
  if (/<calcPr\b/.test(wbXml)) {
    return wbXml.replace(/<calcPr\b[^>]*\/?>/, (m) => {
      let attrs = m.replace(/^<calcPr\b/, '').replace(/\/?>$/, '');
      attrs = attrs.replace(/\s*calcMode="[^"]*"/, ''); // ตัด manual ออก
      if (!/fullCalcOnLoad=/.test(attrs)) attrs += ' fullCalcOnLoad="1"';
      return `<calcPr${attrs}/>`;
    });
  }
  return wbXml.replace(/<\/workbook>/, '<calcPr calcId="124519" fullCalcOnLoad="1"/></workbook>');
}

// อัปเดต metadata ให้ตรงกับชีตจริงหลังเติมข้อมูล/เพิ่มชีตแบบไดนามิก
// - docProps/app.xml: จำนวนและรายชื่อ Worksheet ต้องตรงกับ workbook.xml
// - sharedStrings.xml: count = จำนวน cell ที่อ้าง shared string จริง
async function syncPackageMetadata(io) {
  const { getText, setText } = io;
  const wb = await getText('xl/workbook.xml');
  const rels = await getText('xl/_rels/workbook.xml.rels');
  const paths = sheetPaths(wb, rels);
  const names = [...wb.matchAll(/<sheet\b[^>]*\bname="([^"]*)"/g)].map((m) => m[1]);
  try {
    const app = await getText('docProps/app.xml');
    if (app) {
      const titles = `<TitlesOfParts><vt:vector size="${names.length}" baseType="lpstr">${names.map((n) => `<vt:lpstr>${n}</vt:lpstr>`).join('')}</vt:vector></TitlesOfParts>`;
      const next = app
        .replace(/<TitlesOfParts>[\s\S]*?<\/TitlesOfParts>/, titles)
        .replace(/(<vt:lpstr>Worksheets<\/vt:lpstr><\/vt:variant><vt:variant><vt:i4>)\d+(<\/vt:i4>)/, `$1${names.length}$2`);
      if (next !== app) await setText('docProps/app.xml', next);
    }
  } catch { /* ไม่มี docProps/app.xml ก็ข้าม */ }
  try {
    const ss = await getText('xl/sharedStrings.xml');
    if (ss && /\bcount="/.test(ss)) {
      let refs = 0;
      for (const p of Object.values(paths)) refs += ((await getText(p)).match(/<c\b[^>]*\bt="s"/g) || []).length;
      await setText('xl/sharedStrings.xml', ss.replace(/(<sst\b[^>]*\bcount=")\d+(")/, `$1${refs}$2`));
    }
  } catch { /* ไม่มี sharedStrings.xml ก็ข้าม */ }
}

// ---------- Excel comment: หมายเหตุชั่วโมง SIM ที่ Summary!N20 ----------
export function simCommentText(flights = [], aircraft = []) {
  const idx = {
    byId: new Map((aircraft || []).map((a) => [a.id, a])),
    byName: new Map((aircraft || []).map((a) => [a.name, a])),
  };
  const modeLabel = (f) => {
    const c = simCountOf(f);
    if (c === 'single') return 'นับเป็น Single engine';
    if (c === 'multi') return 'นับเป็น Multi engine';
    if (c === 'none') return 'ไม่นับเป็นชั่วโมงจริง';
    return String(f.duty || '').toUpperCase() === 'SP' ? 'นับจริงตามกติกาเดิม (SP)' : 'ไม่นับ (กติกาเดิม)';
  };
  const lines = [];
  for (const f of flights || []) {
    const a = resolveAircraft(f, idx);
    if (a?.kind !== 'sim') continue;
    const note = String(f.simNote ?? '').trim();
    if (!note) continue;
    const hrs = Number.isFinite(Number(f.hours)) ? Number(f.hours).toFixed(1) : String(f.hours ?? '');
    lines.push(`- ${f.date || ''} ${f.type || a.name || 'SIM'} ${f.duty || ''} ${hrs} ชม. [${modeLabel(f)}]: ${note}`);
  }
  if (!lines.length) return '';
  const head = `หมายเหตุชั่วโมง SIM (Pilot Logbook) — ${lines.length} รายการ`;
  return `${head}\n${lines.join('\n')}`.slice(0, 30000);
}

function vmlCommentShape() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xml xmlns:ns0="urn:schemas-microsoft-com:office:office" xmlns:ns1="urn:schemas-microsoft-com:vml" xmlns:ns2="urn:schemas-microsoft-com:office:excel"><ns0:shapelayout ns1:ext="edit"><ns0:idmap ns1:ext="edit" data="1"/></ns0:shapelayout><ns1:shapetype id="_x0000_t202" coordsize="21600,21600" ns0:spt="202" path="m,l,21600r21600,l21600,xe"><ns1:stroke joinstyle="miter"/><ns1:path gradientshapeok="t" ns0:connecttype="rect"/></ns1:shapetype><ns1:shape type="#_x0000_t202" style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:200px;height:120px;z-index:1;visibility:hidden" fillcolor="#ffffe1" ns0:insetmode="auto" id="_x0000_s1025"><ns1:fill color2="#ffffe1"/><ns1:shadow color="black" obscured="t"/><ns1:path ns0:connecttype="none"/><ns1:textbox style="mso-direction-alt:auto"><div style="text-align:left"/></ns1:textbox><ns2:ClientData ObjectType="Note"><ns2:MoveWithCells/><ns2:SizeWithCells/><ns2:AutoFill>False</ns2:AutoFill><ns2:Row>19</ns2:Row><ns2:Column>13</ns2:Column></ns2:ClientData></ns1:shape></xml>`;
}

async function writeSimComment(io, paths, flights, aircraft) {
  const text = simCommentText(flights, aircraft);
  if (!text || !paths?.Summary) return;
  const { getText, setText } = io;
  const summaryPath = paths.Summary;
  let sheetXml = await getText(summaryPath);
  if (/<legacyDrawing\b/.test(sheetXml)) return;
  const relsPath = summaryPath.replace(/^(.+\/)([^/]+)$/, '$1_rels/$2.rels');
  let relsXml = '';
  try { relsXml = await getText(relsPath); } catch { /* ยังไม่มี rels */ }
  const usedIds = new Set([...relsXml.matchAll(/\bId="([^"]+)"/g)].map((m) => m[1]));
  const nextRid = () => { let n = 1; while (usedIds.has(`rId${n}`)) n++; const id = `rId${n}`; usedIds.add(id); return id; };
  const commentRid = nextRid();
  const vmlRid = nextRid();
  const relHeader = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const relOpen = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">';
  const base = relsXml || `${relHeader}${relOpen}</Relationships>`;
  const newRels = `${base.replace('</Relationships>', '')}<Relationship Id="${commentRid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="/xl/comments1.xml"/><Relationship Id="${vmlRid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="/xl/drawings/vmlDrawing1.vml"/></Relationships>`;
  setText(relsPath, newRels);
  sheetXml = sheetXml.replace('</worksheet>', `<legacyDrawing r:id="${vmlRid}"/></worksheet>`);
  setText(summaryPath, sheetXml);
  setText('xl/comments1.xml', `${relHeader}<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Pilot Logbook</author></authors><commentList><comment ref="N20" authorId="0" shapeId="0"><text><t xml:space="preserve">${xmlEsc(text)}</t></text></comment></commentList></comments>`);
  setText('xl/drawings/vmlDrawing1.vml', vmlCommentShape());
  const ct = await getText('[Content_Types].xml');
  let nextCt = ct;
  if (!/<Default\b[^>]*\bExtension="vml"/i.test(nextCt)) {
    nextCt = nextCt.replace('</Types>', '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/></Types>');
  }
  if (!/PartName="\/xl\/comments1\.xml"/i.test(nextCt)) {
    nextCt = nextCt.replace('</Types>', '<Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/></Types>');
  }
  setText('[Content_Types].xml', nextCt);
}

export async function fillWorkbook(io, pages, opening, aircraft = null, flights = []) {
  const { getText, setText } = io;
  if (pages.length > MAX_PAGES) {
    throw new Error(`ข้อมูลเกิน ${MAX_PAGES * PAGE_SIZE} รายการ (${MAX_PAGES} ชีต) — ต้องเพิ่มชีตในแม่แบบก่อน`);
  }
  // รายการแบบอากาศยานไม่ใช่ค่าเริ่มต้น → ปรับสูตร/หัวคอลัมน์ในแม่แบบก่อนกรอก
  const effectiveAircraft = aircraft || getAircraft();
  if (aircraft && !isDefaultAircraft(aircraft)) await customizeTemplate(io, aircraft);
  const wbXml0 = await getText('xl/workbook.xml');
  const paths = sheetPaths(wbXml0, await getText('xl/_rels/workbook.xml.rels'));
  setText('xl/workbook.xml', ensureFullCalcOnLoad(wbXml0)); // ให้ Excel recalc ตอนเปิด
  // Summary ต้องถูก rebuild ทุกครั้ง แม้ใช้ config เริ่มต้น (แม่แบบดั้งเดิมยังให้ SIM เข้า C:H ทุก duty)
  if (paths.Summary) setText(paths.Summary, rebuildSummary(await getText(paths.Summary), effectiveAircraft));
  // ทุกชีตใช้ช่อง Hours เป็นตัวเลขทศนิยม 0–24 ไม่ใช่ dropdown 0.1–5.0
  const sSheetPaths = [];
  for (let n = 1; n <= MAX_PAGES; n++) {
    const path = paths[`S${n}`];
    if (!path) continue;
    sSheetPaths.push(path);
    let x = await getText(path);
    x = retargetSimHoursColumns(x, effectiveAircraft);
    x = retargetHoursValidation(x);
    x = addHiddenExportColumns(x);
    x = addSimHelperColumns(x, n, effectiveAircraft);
    setText(path, x);
  }
  for (const p of pages) {
    const path = paths[`S${p.n}`];
    if (!path) throw new Error(`ไม่พบชีต S${p.n} ในแม่แบบ`);
    let values = pageValues(p, effectiveAircraft);
    if (p.n === 1 && opening) values = { ...values, ...openingValues(opening, effectiveAircraft) };
    setText(path, fillSheetXml(await getText(path), values));
  }
  // ยอดยกมาต้องใส่แม้ยังไม่มีเที่ยวบิน
  if (!pages.length && opening) {
    const path = paths.S1;
    setText(path, fillSheetXml(await getText(path), openingValues(opening, effectiveAircraft)));
  }
  await writeSimComment(io, paths, flights, effectiveAircraft);
  await centerS1S200(io, sSheetPaths);
  if (aircraft) await addDynamicSheets(io, aircraft, opening, flights);
  await syncPackageMetadata(io);
}
