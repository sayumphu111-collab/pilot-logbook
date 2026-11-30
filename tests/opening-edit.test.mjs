import test from 'node:test';
import assert from 'node:assert/strict';
import {
  DEFAULT_AIRCRAFT, mergeOpeningEdits, sanitizeOpening, setAircraft,
} from '../logic.js';

const config = [
  { id: 'aw', name: 'AW139', kind: 'multi', duties: ['CP/PI'] },
  { id: 'sim', name: 'SIM', kind: 'sim', duties: ['CP/PI', 'SP'] },
];

test('แก้ยอดยกมา: ไม่เขียนทับยอดรวมสภาพการบินที่มากกว่าตารางที่เห็น (แบบที่ 9+)', () => {
  setAircraft(config);
  try {
    const prev = sanitizeOpening({ hours: 2, xc: 1.0, byAircraftCondition: { aw: { xc: 0.4 } } }, config);
    const merged = mergeOpeningEdits(prev, {
      duties: [],
      conditions: [{ id: 'aw', key: 'xc', hours: 0.4 }],
      general: { hours: 2, xc: 1.0 },
    }, config);
    assert.equal(merged.xc, 1.0);
    assert.equal(merged.byAircraftCondition.aw.xc, 0.4);
  } finally {
    setAircraft(DEFAULT_AIRCRAFT);
  }
});

test('แก้ยอดยกมา: คงแบบอากาศยานที่ไม่มีในรายการปัจจุบันไว้ ไม่หายตอนบันทึก', () => {
  setAircraft(config);
  try {
    const prev = sanitizeOpening({
      hours: 3,
      byAircraftDuty: { OLD: { 'CP/PI': 2 } },
      byTypeDuty: { 'OLD|CP/PI': 2 },
      byType: { OLD: 2 },
      byAircraftCondition: { OLD: { xc: 0.5 }, aw: { xc: 0.4 } },
      xc: 0.9,
    }, config);
    const merged = mergeOpeningEdits(prev, {
      duties: [{ id: 'aw', duty: 'CP/PI', hours: 1 }],
      conditions: [{ id: 'aw', key: 'xc', hours: 0.4 }],
      general: { hours: 3, xc: 0.9 },
    }, config);
    assert.equal(merged.byAircraftDuty.OLD['CP/PI'], 2);
    assert.equal(merged.byTypeDuty['OLD|CP/PI'], 2);
    assert.equal(merged.byAircraftCondition.OLD.xc, 0.5);
    assert.equal(merged.xc, 0.9);
    assert.equal(merged.byAircraftDuty.aw['CP/PI'], 1);
  } finally {
    setAircraft(DEFAULT_AIRCRAFT);
  }
});

test('แก้ยอดยกมา: ลดค่าสภาพการบินในตารางแล้ว ยอดรวมลดตาม', () => {
  setAircraft(config);
  try {
    const prev = sanitizeOpening({ hours: 1, byAircraftCondition: { aw: { xc: 0.3 }, sim: { xc: 0.3 } } }, config);
    const merged = mergeOpeningEdits(prev, {
      duties: [{ id: 'sim', duty: 'SP', hours: 0.5 }],
      conditions: [{ id: 'aw', key: 'xc', hours: 0.1 }, { id: 'sim', key: 'xc', hours: 0.2 }],
      general: { hours: 1, xc: 0.6 },
    }, config);
    assert.equal(merged.xc, 0.3);
    assert.equal(merged.byAircraftCondition.aw.xc, 0.1);
    assert.equal(merged.byAircraftCondition.sim.xc, 0.2);
    assert.equal(merged.byAircraftDuty.sim.SP, 0.5);
  } finally {
    setAircraft(DEFAULT_AIRCRAFT);
  }
});
