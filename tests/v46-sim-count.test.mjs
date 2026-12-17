import test from 'node:test';
import assert from 'node:assert/strict';
import {
  DEFAULT_AIRCRAFT, applySimCountToSimFlights, isRealFlight, normalizeSimCount,
  paginate, prepareMigrationV2, rowToFlight, sanitizeFlight, setAircraft,
  simCountOf, simCountPending, sumFlights,
} from '../logic.js';
import {
  addSimHelperColumns, openingValues, pageValues, rebuildSummary, simCommentText,
  simHelperCol, simHiddenMaxCol,
} from '../xlsxfill.js';

const config = [
  { id: 'ac_aw139', name: 'AW139', kind: 'multi', duties: ['CP/PI', 'PC', 'SP'] },
  { id: 'sim_1', name: 'SIM', kind: 'sim', duties: ['CP/PI', 'IP', 'SP'] },
];

const sampleFlights = () => [
  sanitizeFlight({ id: 's-single', date: '2026-01-01', type: 'SIM', aircraftId: 'sim_1', duty: 'CP/PI', hours: 1.2, simCount: 'single', simNote: 'FFS recurrent' }, config),
  sanitizeFlight({ id: 's-multi', date: '2026-01-02', type: 'SIM', aircraftId: 'sim_1', duty: 'CP/PI', hours: 0.8, simCount: 'multi' }, config),
  sanitizeFlight({ id: 's-none', date: '2026-01-03', type: 'SIM', aircraftId: 'sim_1', duty: 'SP', hours: 1.0, simCount: 'none' }, config),
  sanitizeFlight({ id: 's-legacy-sp', date: '2026-01-04', type: 'SIM', aircraftId: 'sim_1', duty: 'SP', hours: 0.5 }, config),
  sanitizeFlight({ id: 's-legacy-ip', date: '2026-01-05', type: 'SIM', aircraftId: 'sim_1', duty: 'IP', hours: 0.4 }, config),
  sanitizeFlight({ id: 'real', date: '2026-01-06', type: 'AW139', aircraftId: 'ac_aw139', duty: 'CP/PI', hours: 1.5 }, config),
];

test('v46: normalizeSimCount รับเฉพาะ none/single/multi', () => {
  assert.equal(normalizeSimCount('single'), 'single');
  assert.equal(normalizeSimCount(' MULTI '), 'multi');
  assert.equal(normalizeSimCount('none'), 'none');
  assert.equal(normalizeSimCount(''), null);
  assert.equal(normalizeSimCount('sp'), null);
  assert.equal(normalizeSimCount(undefined), null);
});

test('v46: SIM เลือก single/multi นับเป็นชั่วโมงจริง, none ไม่นับ, legacy SP ยังนับจริง', () => {
  setAircraft(config);
  const list = sampleFlights();
  const t = sumFlights(list);
  // จริง: 1.2 (single) + 0.8 (multi) + 0.5 (legacy SP) + 1.5 (AW139) = 4.0
  assert.equal(t.hours, 4.0);
  // กรอกทั้งหมด: 1.2 + 0.8 + 1.0 + 0.5 + 0.4 + 1.5 = 5.4
  assert.equal(t.loggedHours, 5.4);
  // SIM ทั้งหมด (N): 1.2 + 0.8 + 1.0 + 0.5 + 0.4 = 3.9
  assert.equal(t.sim, 3.9);
  assert.equal(t.byType.sim_1, 3.9);
  assert.equal(t.byType.ac_aw139, 1.5);
  assert.equal(t.single, 1.2); // AW139 เป็น multi → single มีเฉพาะ SIM single
  assert.equal(t.multi, 0.8 + 1.5);
  assert.equal(isRealFlight(list[0]), true);
  assert.equal(isRealFlight(list[1]), true);
  assert.equal(isRealFlight(list[2]), false);
  assert.equal(isRealFlight(list[3]), true);
  assert.equal(isRealFlight(list[4]), false);
  assert.equal(simCountOf(list[2]), 'none');
  assert.equal(simCountOf(list[3]), null);
  setAircraft(DEFAULT_AIRCRAFT);
});

test('v46: pageValues เขียน I ตามการนับจริง, DH รหัสการนับ, DI หมายเหตุ SIM', () => {
  setAircraft(config);
  const values = pageValues(paginate(sampleFlights(), null)[0], config);
  const simCols = config.map((a) => a.id);
  assert.deepEqual(simCols, ['ac_aw139', 'sim_1']);
  // row4 = s-single
  assert.equal(values.I4, 1.2);
  assert.equal(values.DH4, 1);
  assert.equal(values.DI4, 'FFS recurrent');
  // row5 = s-multi
  assert.equal(values.I5, 0.8);
  assert.equal(values.DH5, 2);
  assert.equal(values.DI5, undefined);
  // row6 = s-none (SP แต่เลือกไม่นับ → I=0, DH=0)
  assert.equal(values.I6, 0);
  assert.equal(values.DH6, 0);
  assert.equal(values.DG6, 1);
  // row7 = s-legacy-sp (ไม่มี simCount → DH=3, I ยังนับจริง)
  assert.equal(values.I7, 0.5);
  assert.equal(values.DH7, 3);
  // row8 = s-legacy-ip (ไม่มี simCount, ไม่ใช่ SP → DH=0, I=0)
  assert.equal(values.I8, 0);
  assert.equal(values.DH8, 0);
  // row9 = AW139 เครื่องจริง → ไม่มี DH/DI
  assert.equal(values.I9, 1.5);
  assert.equal(values.DH9, undefined);
  assert.equal(values.DI9, undefined);
  setAircraft(DEFAULT_AIRCRAFT);
});

test('v46: helper ซ่อน DJ:EG — คอลัมน์ครบ, สูตรสะสม single/multi/legacy และแถว 22–24', () => {
  assert.equal(simHelperCol('single', 0), 'DJ');
  assert.equal(simHelperCol('multi', 0), 'DR');
  assert.equal(simHelperCol('legacy', 0), 'DZ');
  assert.equal(simHelperCol('single', 7), 'DQ');
  assert.equal(simHelperCol('multi', 7), 'DY');
  assert.equal(simHelperCol('legacy', 7), 'EG');
  assert.equal(simHiddenMaxCol, 'EG');

  let xml = '<sheetData>';
  for (let r = 3; r <= 24; r++) xml += `<row r="${r}"><c r="A${r}"/></row>`;
  xml += '</sheetData>';
  const s1 = addSimHelperColumns(xml, 1, config).replace(/&quot;/g, '"').replace(/&amp;/g, '&');
  assert.match(s1, /<c r="DJ4"><f>IF\(AND\(C4="AW139",\$DH4=1\),I4\+DJ23,DJ23\)<\/f><\/c>/);
  assert.match(s1, /<c r="DR4"><f>IF\(AND\(C4="AW139",\$DH4=2\),I4\+DR23,DR23\)<\/f><\/c>/);
  assert.match(s1, /<c r="DZ4"><f>IF\(AND\(C4="AW139",\$DH4=3\),I4\+DZ23,DZ23\)<\/f><\/c>/);
  assert.match(s1, /<c r="DK4"><f>IF\(AND\(C4="SIM",\$DH4=1\),I4\+DK23,DK23\)<\/f><\/c>/);
  assert.match(s1, /<c r="DS4"><f>IF\(AND\(C4="SIM",\$DH4=2\),I4\+DS23,DS23\)<\/f><\/c>/);
  assert.match(s1, /<c r="EA4"><f>IF\(AND\(C4="SIM",\$DH4=3\),I4\+EA23,EA23\)<\/f><\/c>/);
  assert.match(s1, /<c r="DJ22"><f>DJ21-DJ23<\/f><\/c>/);
  assert.match(s1, /<c r="DJ23"><v>0<\/v><\/c>/);
  assert.match(s1, /<c r="DJ24"><f>DJ22\+DJ23<\/f><\/c>/);
  assert.match(s1, /<c r="EG24"><f>EG22\+EG23<\/f><\/c>/);
  assert.doesNotMatch(s1, /<c r="A3">/); // แถวนอกช่วง 4–24 ไม่ถูกแตะ

  const s2 = addSimHelperColumns(xml, 2, config).replace(/&quot;/g, '"');
  assert.match(s2, /<c r="DJ23"><f>'S1'!DJ24<\/f><\/c>/);
  assert.match(s2, /<c r="EG23"><f>'S1'!EG24<\/f><\/c>/);
  // ลำดับ <c> ในแต่ละแถวต้องเรียงตามคอลัมน์ซ้าย→ขวา (Excel ไม่ยอมเปิดถ้าไม่เรียง)
  const rowCols = (out, r) => [...(new RegExp(`<row r="${r}"[^>]*>([\\s\\S]*?)</row>`).exec(out)?.[1] || '').matchAll(/<c r="([A-Z]+)\d+"/g)].map((m) => m[1]);
  for (const r of [4, 22, 23, 24]) {
    const cn = (s) => [...s].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
    const cols = rowCols(s1, r);
    assert.ok(cols.length >= 24, `row ${r} helper count`);
    assert.ok(cols.every((c, i) => i === 0 || cn(cols[i - 1]) < cn(c)), `row ${r} sorted: ${cols.join(',')}`);
  }
});

test('v46: openingValues เขียน SIM SP ยกมาไว้ใน helper legacy ของ slot SIM', () => {
  setAircraft(config);
  const o = {
    hours: 10, single: 2, multi: 8, loggedHours: 10,
    byAircraftDuty: { sim_1: { SP: 0.5, 'CP/PI': 2 } },
    byType: { ac_aw139: 7.5, sim_1: 2.5 },
  };
  const v = openingValues(o, config);
  assert.equal(v[`${simHelperCol('legacy', 0)}23`], 0); // AW139 ไม่ใช่ SIM
  assert.equal(v[`${simHelperCol('legacy', 1)}23`], 0.5); // SIM slot 1 → EA23
  assert.equal(v['EA23'], 0.5);
  assert.equal(v[`${simHelperCol('single', 1)}23`], undefined); // single/multi ไม่มียอดยกมา
  setAircraft(DEFAULT_AIRCRAFT);
});

test('v46: Summary 3 โหมด — N=SIM, O=single helper, P=multi helper, Q=O+P+legacy, Q20 รวม legacy', () => {
  const cols = 'BCDEFGHNOPQ'.split('');
  let xml = '';
  for (let r = 5; r <= 12; r++) xml += `<row r="${r}">${cols.map((c) => `<c r="${c}${r}"><v>0</v></c>`).join('')}</row>`;
  xml += `<row r="20">${cols.map((c) => `<c r="${c}20"><f>SUM(C20:H20,N20)</f><v>0</v></c>`).join('')}</row>`;
  const cell = (out, ref) => new RegExp(`<c r="${ref}"(?:\\s[^>]*)?(?:/>|>([\\s\\S]*?)</c>)`).exec(out)?.[0] || '';

  const out = rebuildSummary(xml, config); // SIM = slot 1 → row 6
  assert.match(cell(out, 'N6'), /'S200'!M24/); // SIM total = slot engine column
  assert.match(cell(out, 'O6'), /'S200'!DK24/); // helper single slot 1 = DJ+1
  assert.match(cell(out, 'P6'), /'S200'!DS24/); // helper multi slot 1 = DR+1
  assert.match(cell(out, 'Q6'), /O6\+P6\+'S200'!EA24/); // + helper legacy slot 1 = DZ+1
  assert.match(cell(out, 'Q20'), /SUM\(O20:P20,'S200'!EA24\)/);
  assert.match(cell(out, 'P5'), /SUM\(C5:H5\)/); // AW139 multi
  assert.match(cell(out, 'D20'), /SUM\(D5:D19\)-D6/);
});

test('v46: rowToFlight อ่าน DH (111) และ DI (112) — 0/1/2/3/ไม่มี', () => {
  setAircraft(config);
  const baseRow = () => {
    const r = new Array(113).fill(null);
    r[1] = 46027; // 2026-01-05
    r[2] = 'SIM';
    r[3] = '1';
    r[7] = 'SP';
    r[8] = 0;
    r[108] = 'sim_1';
    r[109] = 1;
    r[110] = 1.5;
    return r;
  };
  const mk = (dh, di) => { const r = baseRow(); if (dh !== undefined) r[111] = dh; if (di !== undefined) r[112] = di; return rowToFlight(r); };
  assert.equal(mk(0).simCount, 'none');
  assert.equal(mk(1).simCount, 'single');
  assert.equal(mk(2).simCount, 'multi');
  const legacy = mk(3);
  assert.equal(legacy.simCount, undefined);
  assert.equal(legacy.simNote, undefined);
  assert.equal(mk(undefined).simCount, undefined);
  const noted = mk(1, 'FFS session 2');
  assert.equal(noted.simCount, 'single');
  assert.equal(noted.simNote, 'FFS session 2');
  assert.equal(noted.hours, 1.5);
  setAircraft(DEFAULT_AIRCRAFT);
});

test('v46: sanitizeFlight เก็บ simCount/simNote เฉพาะ SIM, ค่าเสีย → none + issue, ตัดความยาว', () => {
  setAircraft(config);
  const base = { id: 'x', date: '2026-01-01', type: 'SIM', aircraftId: 'sim_1', duty: 'CP/PI', hours: 1.0 };
  assert.equal(sanitizeFlight({ ...base, simCount: 'multi' }, config).simCount, 'multi');
  const bad = sanitizeFlight({ ...base, simCount: 'banana', simNote: 'a'.repeat(600) }, config);
  assert.equal(bad.simCount, 'none');
  assert.equal(bad.simNote.length, 500);
  assert.ok(bad._dataIssues.some((i) => i.code === 'SIM_COUNT_INVALID' && i.field === 'simCount'));
  const real = sanitizeFlight({ id: 'r', date: '2026-01-01', type: 'AW139', aircraftId: 'ac_aw139', duty: 'CP/PI', hours: 1.0, simCount: 'single', simNote: 'nope' }, config);
  assert.equal(real.simCount, undefined);
  assert.equal(real.simNote, undefined);
  setAircraft(DEFAULT_AIRCRAFT);
});

test('v46: simCommentText รวมเฉพาะเที่ยว SIM ที่มี simNote และระบุโหมดการนับ', () => {
  setAircraft(config);
  const list = [
    ...sampleFlights(),
    sanitizeFlight({ id: 's-single2', date: '2026-01-07', type: 'SIM', aircraftId: 'sim_1', duty: 'IP', hours: 2.0, simCount: 'single', simNote: 'Annual recurrent' }, config),
  ];
  const txt = simCommentText(list, config);
  assert.match(txt, /^หมายเหตุชั่วโมง SIM \(Pilot Logbook\) — 2 รายการ/);
  assert.match(txt, /2026-01-01 SIM CP\/PI 1\.2 ชม\. \[นับเป็น Single engine\]: FFS recurrent/);
  assert.match(txt, /2026-01-07 SIM IP 2\.0 ชม\. \[นับเป็น Single engine\]: Annual recurrent/);
  assert.doesNotMatch(txt, /2026-01-02/); // ไม่มี simNote
  assert.equal(simCommentText(sampleFlights().filter((f) => !f.simNote), config), '');
  setAircraft(DEFAULT_AIRCRAFT);
});

test('v46: applySimCountToSimFlights ตั้งค่าเฉพาะที่ยังไม่มี (onlyMissing) และไม่แตะเครื่องจริง', () => {
  setAircraft(config);
  const list = sampleFlights();
  const res = applySimCountToSimFlights(list, 'multi', config);
  assert.deepEqual(res.updated.map((f) => f.id).sort(), ['s-legacy-ip', 's-legacy-sp']);
  assert.equal(res.updated.every((f) => f.simCount === 'multi'), true);
  // ค่าเดิมที่ผู้ใช้เลือกไว้ (single/none) ต้องไม่ถูกทับ
  const byId = Object.fromEntries(res.flights.map((f) => [f.id, f]));
  assert.equal(byId['s-single'].simCount, 'single');
  assert.equal(byId['s-none'].simCount, 'none');
  assert.equal(byId.real.simCount, undefined);
  // onlyMissing: false → ทับทุกเที่ยว SIM
  const all = applySimCountToSimFlights(list, 'none', config, { onlyMissing: false });
  assert.equal(all.updated.length, 4); // s-none เป็น none อยู่แล้วจึงไม่นับเป็น updated
  assert.equal(all.flights.filter((f) => f.id.startsWith('s-')).every((f) => f.simCount === 'none'), true);
  // เที่ยว SIM ที่ไม่มี simCount (legacy) = 2 รายการ
  assert.equal(simCountPending(list, config), 2);
  assert.equal(simCountPending(res.flights, config), 0);
  setAircraft(DEFAULT_AIRCRAFT);
});

test('v46: prepareMigrationV2 ส่งต่อ simCountMigration ใน config (ค่าเริ่มต้น 0)', () => {
  const p0 = prepareMigrationV2({ aircraft: config, flights: [] });
  assert.equal(p0.config.simCountMigration, 0);
  const p1 = prepareMigrationV2({ aircraft: config, flights: [], simCountMigration: 1 });
  assert.equal(p1.config.simCountMigration, 1);
});
