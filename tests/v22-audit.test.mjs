import test from 'node:test';
import assert from 'node:assert/strict';
import {
  DEFAULT_AIRCRAFT, filterNew, flightKey, hasOpeningData, isUnreadableDataRow,
  isValidHourIncrement, mergeOpeningEdits, parseDateText, rowToFlight,
  sanitizeFlight, sanitizeOpening, setAircraft,
} from '../logic.js';
import {
  buildDynamicAircraftSummary, colNum, isoToSerial,
  pageValues, renameFormulaNames, rebuildSummary,
} from '../xlsxfill.js';

const config = [
  { id: 'aw', name: 'AW139', kind: 'multi', duties: ['CP/PI'] },
  { id: 'sim_1', name: 'SIM', kind: 'sim', duties: ['CP/PI', 'SP'] },
];
const withConfig = (fn) => { setAircraft(config); try { return fn(); } finally { setAircraft(DEFAULT_AIRCRAFT); } };

test('Audit v22: ส่งออก→นำเข้า SIM นอก SP ไม่หาย (I=0 แต่ DG มีค่า)', () => withConfig(() => {
  const f = sanitizeFlight({ id: 'sim-cp', date: '2026-01-01', type: 'SIM', aircraftId: 'sim_1', duty: 'CP/PI', hours: 1.2 }, config);
  const values = pageValues({ rows: [f] }, config);
  assert.equal(values.I4, 0, 'ชั่วโมงบินจริงต้องเป็น 0');
  assert.equal(values.DG4, 1.2, 'ชั่วโมงที่กรอกต้องอยู่ใน DG');
  const row = Array(111).fill(null);
  for (const [ref, v] of Object.entries(values)) {
    const m = /^([A-Z]+)4$/.exec(ref);
    if (m) row[colNum(m[1]) - 1] = v;
  }
  const back = rowToFlight(row);
  assert.equal(back?.hours, 1.2);
  assert.equal(back?.aircraftId, 'sim_1');
  assert.equal(isUnreadableDataRow(row, 3), false);
}));

test('Audit v22: DG ห้ามถูกใช้เดาเป็นชั่วโมงของ aircraft ที่ไม่ใช่ SIM', () => withConfig(() => {
  const row = Array(111).fill(null);
  row[1] = 46023; row[2] = 'AW139'; row[7] = 'CP/PI';
  row[110] = 1.2; row[109] = 1; // DG/DF มีค่า แต่ I=0 และเป็นเครื่องจริง
  assert.equal(rowToFlight(row), null);
}));

test('Audit v22: flightKey แยก aircraftId ที่ชื่อเดียวกัน', () => {
  const a = { id: 'a', date: '2026-01-01', type: 'X', number: '1', duty: 'CP/PI', hours: 1 };
  const b = { ...a, aircraftId: 'bb' };
  const c = { ...a, aircraftId: 'cc' };
  assert.notEqual(flightKey(b), flightKey(c));
  assert.equal(filterNew([b], [c]).length, 1);
});

test('Audit v22: วันที่ต้องเป็นวันที่จริง (2026-02-30 ไม่ผ่าน)', () => {
  assert.equal(parseDateText('2026-02-30'), '');
  assert.equal(sanitizeFlight({ id: 'x', date: '2026-02-30', type: 'AW139', duty: 'CP/PI', hours: 1 }), null);
});

test('Audit v22: 0.04 ชม. ไม่ผ่าน แต่ 0.0 ผ่านเมื่อ allowZero', () => {
  assert.equal(isValidHourIncrement(0.04), false);
  assert.equal(isValidHourIncrement(0, { allowZero: true }), true);
});

test('Audit v22: hasOpeningData ตรวจ loggedHours/duty แม้ hours=0', () => {
  assert.equal(hasOpeningData({ loggedHours: 1.2 }), true);
  assert.equal(hasOpeningData({ byAircraftDuty: { sim_1: { SP: 0.5 } } }), true);
  assert.equal(hasOpeningData({ byAircraftCondition: { aw: { xc: 0.4 } } }), true);
  assert.equal(hasOpeningData({ hours: 0 }), false);
});

test('Audit v22: mergeOpeningEdits ไม่ทำให้ยอด byType ของ SIM หาย', () => withConfig(() => {
  const prev = sanitizeOpening({ hours: 1, byType: { sim_1: 1.2 } }, config);
  const merged = mergeOpeningEdits(prev, {
    duties: [], conditions: [], general: { hours: 1, loggedHours: 1.2 },
  }, config);
  assert.equal(merged.byType.sim_1, 1.2);
  assert.equal(merged.sim, 1.2);
  assert.ok(merged.loggedHours >= merged.hours);
}));

test('Audit v22: สูตร Aircraft Summary สั้นกว่า 8,192 ตัวอักษรและอ้าง S200', () => withConfig(() => {
  const xml = buildDynamicAircraftSummary(config, null, []);
  const lens = [...xml.matchAll(/<f>([\s\S]*?)<\/f>/g)].map((m) => m[1].length);
  assert.ok(lens.length > 0);
  assert.ok(Math.max(...lens) < 8192, `สูตรยาวสุด ${Math.max(...lens)} ตัวอักษร`);
  assert.match(xml, /'S200'/);
  assert.match(xml, /SUM\(I2:M2\)/);
}));

test('Audit v22: Summary N อ้าง slot จริงของ SIM ไม่ใช่ S24 คงที่', () => withConfig(() => {
  const xml = '<worksheet><row r="6"><c r="N6"><v>0</v></c></row></worksheet>';
  const out = rebuildSummary(xml, config); // SIM อยู่ index 1 → คอลัมน์ M
  assert.match(out, /<c r="N6"[^>]*><f>'S200'!M24<\/f><\/c>/);
}));

test('Audit v22: Q13:Q19 ไม่เหลือ shared-formula follower ที่ไม่มี master', () => {
  const row = (r, f) => `<row r="${r}"><c r="Q${r}" s="11">${f}<v>0</v></c></row>`;
  const xml = `<worksheet><sheetData>${row(5, '<f t="shared" ref="Q5:Q19" si="0">SUM(C5:H5)</f>')}${row(13, '<f t="shared" si="0"/>')}${row(19, '<f t="shared" si="0"/>')}</sheetData></worksheet>`;
  const out = rebuildSummary(xml, DEFAULT_AIRCRAFT);
  assert.doesNotMatch(out, /t="shared"/);
  assert.match(out, /<c r="Q13" s="11"><f>SUM\(C13:H13\)<\/f><\/c>/);
});

test('Audit v22: ชื่อ aircraft มี " ต้องเขียนเป็น "" ในสูตร Excel', () => {
  const out = renameFormulaNames('<f>C4="AW139"</f>', ['A"B']);
  assert.equal(out, '<f>C4="A""B"</f>');
});

test('Audit v22: isoToSerial กันวันที่ว่าง/ไม่ใช่สตริง', () => {
  assert.equal(isoToSerial(null), 0);
  assert.equal(isoToSerial(undefined), 0);
  assert.equal(colNum('DG'), 111);
});
