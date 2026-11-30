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
  row[10] = 1.0;           // K23: multi
  row[11] = 1.5;           // L23: AW139
  row[12] = 1.0;           // M23: SIM
  row[19] = 0.5;           // T23: XC รวม (BQ:BX ว่าง)
  row[25] = 1.5;           // Z23: CP/PI slot0
  row[58] = 1.0;           // BF+1 = SP slot1
  return row;
}

test('นำเข้า Excel ที่มีเฉพาะ T:X → เก็บยอดรวมไว้ แต่ไม่เดาสภาพการบินแยกตามแบบ', () => {
  const parsed = parseOpening(rowWithTotalsOnly(), ['AW139', 'SIM'], config);
  assert.equal(parsed.xc, 0.5);
  assert.equal(Object.keys(parsed.byAircraftCondition).length, 0);
  assert.equal(parsed._dataIssues, undefined);

  const clean = sanitizeOpening(parsed, config);
  assert.equal(clean.xc, 0.5);
  assert.equal(Object.keys(clean.byAircraftCondition).length, 0);
});

test('นำเข้าแล้วเปิด/บันทึกยอดยกมา → ยอดรวมที่ยังไม่แยกแบบไม่หาย', () => {
  const parsed = sanitizeOpening(parseOpening(rowWithTotalsOnly(), ['AW139', 'SIM'], config), config);
  const edits = { duties: [], conditions: [], general: {} };
  for (const [id, duties] of Object.entries(parsed.byAircraftDuty)) {
    for (const [duty, hours] of Object.entries(duties)) edits.duties.push({ id, duty, hours });
  }
  // ผู้ใช้ยังไม่กรอกตารางสภาพการบิน → ไม่มี edits.conditions
  for (const k of ['hours', 'loggedHours', 'single', 'multi', ...CONDS.map((c) => c.key)]) edits.general[k] = parsed[k];

  const saved = mergeOpeningEdits(parsed, edits, config);
  assert.equal(saved.xc, 0.5);
  assert.equal(Object.keys(saved.byAircraftCondition).length, 0);
});

test('ส่งออกกลับ: ยอดรวมอยู่ที่ T23 ส่วน BQ/BR คงว่าง (ไม่เขียนตัวเลขที่ผู้ใช้ไม่ได้กรอก)', () => {
  setAircraft(config);
  try {
    const parsed = sanitizeOpening(parseOpening(rowWithTotalsOnly(), ['AW139', 'SIM'], config), config);
    const values = openingValues(parsed, config);
    assert.equal(values.T23, 0.5);
    assert.equal(values.BQ23, 0);
    assert.equal(values.BR23, 0);
  } finally {
    setAircraft(DEFAULT_AIRCRAFT);
  }
});
