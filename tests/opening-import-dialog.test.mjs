import test from 'node:test';
import assert from 'node:assert/strict';
import {
  DEFAULT_AIRCRAFT, CONDS, mergeOpeningEdits, parseOpening,
  sanitizeOpening, setAircraft,
} from '../logic.js';
import { colNum, openingValues } from '../xlsxfill.js';

const config = [
  { id: 'aw', name: 'AW139', kind: 'multi', duties: ['CP/PI'] },
  { id: 'sim', name: 'SIM', kind: 'sim', duties: ['CP/PI', 'SP'] },
];

test('นำเข้า Excel → เปิด “แก้ไขยอดยกมา” → บันทึก โดยยอดไม่เปลี่ยน', () => {
  setAircraft(config);
  try {
    const original = sanitizeOpening({
      hours: 2.5,
      byAircraftDuty: { aw: { 'CP/PI': 1.5 }, sim: { SP: 1.0 } },
      byAircraftCondition: { aw: { xc: 0.4, nvg: 0.3 }, sim: { xc: 0.6, imc: 0.2 } },
    }, config);
    assert.equal(original.multi, 1.5); // คำนวณจาก byType ทันทีหลัง sanitize

    // ส่งออก: openingValues เขียน S1 แถว 23 เหมือนไฟล์ Excel จริง
    const values = openingValues(original, config);
    const row = new Array(110).fill(0);
    for (const [ref, value] of Object.entries(values)) {
      const m = /^([A-Z]+)23$/.exec(ref);
      if (m) row[colNum(m[1]) - 1] = value;
    }

    // นำเข้า: parseOpening อ่านแถว 23 ด้วยชื่อแบบจาก S1 แล้ว sanitize ด้วย config ที่จะใช้จริง
    const parsed = sanitizeOpening(parseOpening(row, config.map((a) => a.name), config), config);
    assert.equal(parsed.hours, original.hours);
    assert.equal(parsed.multi, 1.5);
    assert.equal(parsed.byAircraftDuty.aw['CP/PI'], 1.5);
    assert.equal(parsed.byAircraftDuty.sim.SP, 1.0);
    assert.equal(parsed.byAircraftCondition.aw.xc, 0.4);
    assert.equal(parsed.byAircraftCondition.sim.xc, 0.6);
    assert.equal(parsed.xc, 1.0);

    // จำลองสิ่งที่ dialog โชว์/อ่าน แล้วบันทึกกลับ
    const edits = { duties: [], conditions: [], general: {} };
    for (const [id, duties] of Object.entries(parsed.byAircraftDuty)) {
      for (const [duty, hours] of Object.entries(duties)) edits.duties.push({ id, duty, hours });
    }
    for (const [id, conds] of Object.entries(parsed.byAircraftCondition)) {
      for (const c of CONDS) if (conds[c.key] > 0) edits.conditions.push({ id, key: c.key, hours: conds[c.key] });
    }
    for (const k of ['hours', 'loggedHours', 'single', 'multi', ...CONDS.map((c) => c.key)]) edits.general[k] = parsed[k];

    const saved = mergeOpeningEdits(parsed, edits, config);
    for (const k of ['hours', 'single', 'multi', 'sim', 'xc', 'nvg', 'imc']) assert.equal(saved[k], original[k], `scalar ${k}`);
    assert.equal(saved.byAircraftDuty.sim.SP, 1.0);
    assert.equal(saved.byAircraftCondition.aw.xc, 0.4);
    assert.equal(saved.byAircraftCondition.sim.imc, 0.2);
  } finally {
    setAircraft(DEFAULT_AIRCRAFT);
  }
});
