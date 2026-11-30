import test from 'node:test';
import assert from 'node:assert/strict';
import {
  DEFAULT_AIRCRAFT, addTotals, conditionBreakdown, sanitizeFlight,
  sanitizeOpening, setAircraft, sumFlights,
} from '../logic.js';

const config = [
  { id: 'aw', name: 'AW139', kind: 'multi', duties: ['CP/PI'] },
  { id: 'sim', name: 'SIM', kind: 'sim', duties: ['CP/PI', 'SP'] },
];
const flights = () => [
  sanitizeFlight({ id: 'a1', date: '2026-01-01', type: 'AW139', aircraftId: 'aw', duty: 'CP/PI', hours: 1.0, xc: 0.4, nvg: 0.2 }),
  sanitizeFlight({ id: 's1', date: '2026-01-02', type: 'SIM', aircraftId: 'sim', duty: 'CP/PI', hours: 0.5, imc: 0.3 }),
  sanitizeFlight({ id: 's2', date: '2026-01-03', type: 'SIM', aircraftId: 'sim', duty: 'SP', hours: 0.5, xc: 0.1 }),
];

test('สรุป: sumFlights เก็บสภาพการบินต่อแบบอากาศยาน (รวม SIM ทุกหน้าที่ตาม Excel)', () => {
  setAircraft(config);
  try {
    const t = sumFlights(flights(), config);
    assert.equal(t.hours, 1.5); // เครื่องจริง 1.0 + SIM SP 0.5
    assert.equal(t.sim, 1.0);   // SIM CP/PI + SP ยังอยู่ในยอด Simulator
    assert.equal(t.byAircraftCondition.aw.xc, 0.4);
    assert.equal(t.byAircraftCondition.aw.nvg, 0.2);
    assert.equal(t.byAircraftCondition.sim.imc, 0.3);
    assert.equal(t.byAircraftCondition.sim.xc, 0.1);

    const rows = conditionBreakdown(t, config);
    assert.deepEqual(rows.map((r) => r.name), ['AW139', 'SIM']);
    const sim = rows.find((r) => r.name === 'SIM');
    assert.equal(sim.parts.find((p) => p.key === 'imc').hours, 0.3);
    assert.equal(sim.parts.find((p) => p.key === 'xc').hours, 0.1);
  } finally {
    setAircraft(DEFAULT_AIRCRAFT);
  }
});

test('สรุป: ยอดรวม = ยอดยกมา + เที่ยวบิน และตรงกับผลรวมสภาพการบินต่อแบบ', () => {
  setAircraft(config);
  try {
    const opening = sanitizeOpening({
      hours: 1,
      byAircraftCondition: { aw: { xc: 0.2 }, sim: { xc: 0.1 } },
    }, config);
    const total = addTotals(opening, sumFlights(flights(), config));
    assert.equal(total.xc, 0.8); // 0.2 + 0.1 (ยกมา) + 0.4 + 0.1 (เที่ยวบิน)
    assert.equal(total.byAircraftCondition.aw.xc, 0.6);
    assert.equal(total.byAircraftCondition.sim.xc, 0.2);

    const sumByAircraft = conditionBreakdown(total, config)
      .flatMap((r) => r.parts)
      .filter((p) => p.key === 'xc')
      .reduce((s, p) => s + p.hours, 0);
    assert.ok(Math.abs(sumByAircraft - total.xc) < 1e-8);
  } finally {
    setAircraft(DEFAULT_AIRCRAFT);
  }
});

test('สรุป: ไม่โชว์แบบที่ไม่มีสภาพการบิน และใช้ชื่อแบบจาก config ให้ตรงกับ Excel', () => {
  setAircraft(config);
  try {
    const t = sanitizeOpening({ hours: 1, byAircraftCondition: { aw: { nvg: 0.3 } } }, config);
    const rows = conditionBreakdown(t, config);
    assert.equal(rows.length, 1);
    assert.equal(rows[0].name, 'AW139');
    assert.equal(rows[0].parts[0].label, 'Night NVG');
  } finally {
    setAircraft(DEFAULT_AIRCRAFT);
  }
});
