import test from 'node:test';
import assert from 'node:assert/strict';
import { addTotals, DEFAULT_AIRCRAFT, hasOpeningData, parseOpening, sanitizeOpening, setAircraft } from '../logic.js';
import { openingValues } from '../xlsxfill.js';

const config = [
  { id: 'aw', name: 'AW139', kind: 'multi', duties: ['CP/PI'] },
  { id: 'sim', name: 'SIM', kind: 'sim', duties: ['SP'] },
];

test('ยอดยกมา: สภาพการบินแยกตามแบบอากาศยานรวมเป็นยอดรวมและแจ้งความขัดแย้ง', () => {
  setAircraft(config);
  try {
    const o = sanitizeOpening({
      hours: 1,
      byAircraftCondition: { aw: { xc: 0.4, nvg: 0.3 }, sim: { xc: 0.2, imc: 0.1 } },
    }, config);
    assert.equal(o.byAircraftCondition.aw.xc, 0.4);
    assert.equal(o.xc, 0.6);
    assert.equal(o.nvg, 0.3);
    assert.equal(o.imc, 0.1);

    const conflict = sanitizeOpening({ hours: 1, xc: 0.1, byAircraftCondition: { aw: { xc: 0.4 }, sim: { xc: 0.2 } } }, config);
    assert.ok(conflict._dataIssues.some((x) => x.code === 'OPENING_CONFLICT' && x.field === 'byAircraftCondition.xc'));
    assert.equal(conflict.xc, 0.6); // แหล่งความจริงคือแยกตามแบบ

    // ยอดรวมมากกว่าผลรวม 8 slot → สันนิษฐานว่ามีแบบที่ 9+ ในแอป ให้คงยอดรวมไว้
    const beyondEight = sanitizeOpening({ hours: 1, xc: 1.0, byAircraftCondition: { aw: { xc: 0.4 } } }, config);
    assert.ok(!beyondEight._dataIssues?.some((x) => x.code === 'OPENING_CONFLICT' && x.field === 'byAircraftCondition.xc'));
    assert.equal(beyondEight.xc, 1.0);
  } finally {
    setAircraft(DEFAULT_AIRCRAFT);
  }
});

test('Excel ยอดยกมาเขียนสภาพการบินต่อ slot และแถวรวมให้ตรงกัน', () => {
  setAircraft(config);
  try {
    const o = sanitizeOpening({
      hours: 1,
      byAircraftCondition: { aw: { xc: 0.4, nvg: 0.3 }, sim: { xc: 0.2 } },
    }, config);
    const v = openingValues(o, config);
    // slot 0 (AW139): BQ=X-Country, CG=NVG
    assert.equal(v.BQ23, 0.4);
    assert.equal(v.CG23, 0.3);
    // slot 1 (SIM): BR=X-Country, CH=NVG
    assert.equal(v.BR23, 0.2);
    assert.equal(v.CH23, 0);
    // ยอดรวม T=X-Country, V=NVG
    assert.equal(v.T23, 0.6);
    assert.equal(v.V23, 0.3);
  } finally {
    setAircraft(DEFAULT_AIRCRAFT);
  }
});

test('parseOpening อ่านสภาพการบินต่อ slot จาก S1 แถว 23', () => {
  const names = ['AW139', 'SIM'];
  const row = new Array(110).fill(0);
  row[19] = 0.6; // T = X-Country รวม
  row[21] = 0.3; // V = NVG รวม
  row[68] = 0.4; // BQ = X-Country slot 0
  row[69] = 0.2; // BR = X-Country slot 1
  row[84] = 0.3; // CG = NVG slot 0
  const o = sanitizeOpening(parseOpening(row, names, config), config);
  assert.equal(o.byAircraftCondition.aw.xc, 0.4);
  assert.equal(o.byAircraftCondition.sim.xc, 0.2);
  assert.equal(o.xc, 0.6);
  assert.equal(o.nvg, 0.3);
});

test('addTotals รวม byAircraftCondition จากยอดยกมาและข้อมูลอื่น', () => {
  const a = sanitizeOpening({ note: 'หมายเหตุยอดยกมาสำหรับแสดงผล', byAircraftCondition: { aw: { xc: 0.2 } } }, config);
  const b = sanitizeOpening({ byAircraftCondition: { aw: { xc: 0.3 } } }, config);
  const t = addTotals(a, b);
  assert.equal(t.byAircraftCondition.aw.xc, 0.5);
  assert.equal(t.xc, 0.5);
  assert.equal(t.note, 'หมายเหตุยอดยกมาสำหรับแสดงผล'); // note แสดงผล ไม่เปลี่ยนยอด
});

test('hasOpeningData ตรวจพบยอดยกมาที่มีแต่สภาพการบิน (ไม่ต้องมี hours/duty)', () => {
  setAircraft(config);
  try {
    const onlyConditions = sanitizeOpening({ byAircraftCondition: { aw: { nvg: 0.3 } } }, config);
    assert.equal(hasOpeningData(onlyConditions), true);
    assert.equal(hasOpeningData({ hours: 0, byAircraftCondition: {} }), false);
    assert.equal(hasOpeningData({ hours: 2 }), true);
  } finally {
    setAircraft(DEFAULT_AIRCRAFT);
  }
});
