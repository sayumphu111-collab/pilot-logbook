import test from 'node:test';
import assert from 'node:assert/strict';
import {
  CONDS, DEFAULT_AIRCRAFT, mergeOpeningEdits, parseOpening,
  sanitizeOpening, setAircraft,
} from '../logic.js';
import { openingValues } from '../xlsxfill.js';

const config = [
  { id: 'custom_aw', name: 'AW139', kind: 'multi', duties: ['CP/PI'] },
  { id: 'custom_sim', name: 'SIM', kind: 'sim', duties: ['SP'] },
];

function rowWithTotalsOnly() {
  const row = new Array(110).fill(0);
  row[8] = 2.5;            // I23: ชั่วโมงบินจริง
  row[9] = 1.5;            // J23: single
  row[10] = 1.0;           // K23: multi (หรือสลับตามslot)
  row[11] = 1.5;           // L23: AW139
  row[12] = 1.0;           // M23: SIM
  row[19] = 0.5;           // T23: XC รวม (BQ:BX ว่าง)
  row[25] = 1.5;           // Z23: CP/PI slot0
  row[58] = 1.0;           // BF+1 = SP slot1
  return row;
}

test('นำเข้า Excel ที่มีเฉพาะ T:X → แยกสภาพการบินยกมาตามแบบตามสัดส่วนชั่วโมง', () => {
  const parsed = parseOpening(rowWithTotalsOnly(), ['AW139', 'SIM'], config);
  assert.equal(parsed.xc, 0.5);
  assert.equal(parsed.byAircraftCondition.custom_aw.xc, 0.3);
  assert.equal(parsed.byAircraftCondition.custom_sim.xc, 0.2);
  assert.ok(parsed._dataIssues.some((x) => x.code === 'OPENING_CONDITION_ALLOCATED' && x.field === 'xc'));

  const clean = sanitizeOpening(parsed, config);
  assert.equal(clean.xc, 0.5);
  assert.equal(clean.byAircraftCondition.custom_aw.xc, 0.3);
  assert.equal(clean.byAircraftCondition.custom_sim.xc, 0.2);
});

test('นำเข้าแล้วเปิด/บันทึกยอดยกมา → ยอดที่จัดสรรไม่หาย', () => {
  const parsed = sanitizeOpening(parseOpening(rowWithTotalsOnly(), ['AW139', 'SIM'], config), config);
  const edits = { duties: [], conditions: [], general: {} };
  for (const [id, duties] of Object.entries(parsed.byAircraftDuty)) {
    for (const [duty, hours] of Object.entries(duties)) edits.duties.push({ id, duty, hours });
  }
  for (const [id, conds] of Object.entries(parsed.byAircraftCondition)) {
    for (const c of CONDS) if (conds[c.key] > 0) edits.conditions.push({ id, key: c.key, hours: conds[c.key] });
  }
  for (const k of ['hours', 'loggedHours', 'single', 'multi', ...CONDS.map((c) => c.key)]) edits.general[k] = parsed[k];

  const saved = mergeOpeningEdits(parsed, edits, config);
  assert.equal(saved.xc, 0.5);
  assert.equal(saved.byAircraftCondition.custom_aw.xc, 0.3);
  assert.equal(saved.byAircraftCondition.custom_sim.xc, 0.2);
});

test('ส่งออกกลับ: ยอดที่จัดสรรถูกเขียนลง BQ/BR เพื่อให้ Excel เห็นเหมือนแอป', () => {
  setAircraft(config);
  try {
    const parsed = sanitizeOpening(parseOpening(rowWithTotalsOnly(), ['AW139', 'SIM'], config), config);
    const values = openingValues(parsed, config);
    assert.equal(values.BQ23, 0.3);
    assert.equal(values.BR23, 0.2);
    assert.equal(values.T23, 0.5);
  } finally {
    setAircraft(DEFAULT_AIRCRAFT);
  }
});
