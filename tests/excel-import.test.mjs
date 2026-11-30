import test from 'node:test';
import assert from 'node:assert/strict';
import {
  DEFAULT_AIRCRAFT, parseOpening, rowToFlight, sanitizeOpening,
  setAircraft, sheetAircraft, sheetSlotNames,
} from '../logic.js';

const config = [
  { id: 'ac_aw139', name: 'AW139', kind: 'multi', duties: ['CP/PI'] },
  { id: 'ac_sim', name: 'SIM', kind: 'sim', duties: ['SP'] },
];

test('นำเข้า: อ่านชื่อ/ชนิดแบบอากาศยานจากหัวตาราง S1', () => {
  const ws = {
    L3: { v: 'AW139' }, M3: { v: 'SIM' },
    J4: { f: 'IF(OR(C4="UH1"), I4,"-")' },
    K4: { f: 'IF(OR(C4="AW139"), I4,"-")' },
    K5: { f: 'IF(OR(C4="BELL212"), I4,"-")' },
  };
  assert.deepEqual(sheetSlotNames(ws).slice(0, 2), ['AW139', 'SIM']);
  const list = sheetAircraft(ws);
  assert.equal(list[0].name, 'AW139');
  assert.equal(list[0].kind, 'multi');
  assert.equal(list[1].name, 'SIM');
  assert.equal(list[1].kind, 'sim'); // ไม่อยู่ในสูตร J/K → guessKind('SIM')
});

test('นำเข้า: อ่านชื่อ/ชนิดจากสูตรที่เป็น HTML-escaped และ K5', () => {
  const ws = {
    L3: { v: 'AW139' }, M3: { v: 'AS550' }, N3: { v: 'SIM' },
    J4: { f: 'IF(OR(C4=&quot;AS550&quot;), I4, &quot;-&quot;)' },
    K4: { f: 'IF(OR(C4=&quot;AW139&quot;), I4, &quot;-&quot;)' },
    K5: { f: 'IF(OR(C4=&quot;BELL212&quot;), I4, &quot;-&quot;)' },
  };
  const list = sheetAircraft(ws);
  assert.deepEqual(list.map((a) => a.kind), ['multi', 'single', 'sim']);
});

test('นำเข้า: ไฟล์ส่งออกเก่าที่ K4=IF(FALSE) ไม่ทำให้ multi กลายเป็น single', () => {
  const names = DEFAULT_AIRCRAFT.map((a) => a.name);
  const ws = {
    L3: { v: names[0] }, M3: { v: names[1] }, N3: { v: names[2] }, O3: { v: names[3] },
    P3: { v: names[4] }, Q3: { v: names[5] }, R3: { v: names[6] }, S3: { v: names[7] },
    J4: { f: `IF(OR(${names.map((n) => `C4="${n}"`).join(',')}), I4,"-")` },
    K4: { f: 'IF(FALSE, I4,"-")' },
    K5: { f: 'IF(FALSE, I5,"-")' },
  };
  assert.deepEqual(sheetAircraft(ws, DEFAULT_AIRCRAFT).map((a) => a.kind), DEFAULT_AIRCRAFT.map((a) => a.kind));
});

test('นำเข้า: rowToFlight อ่านสภาพการบินจาก T:X (0-based 19–23)', () => {
  const row = new Array(68).fill(null);
  row[1] = 45000;
  row[2] = 'AW139';
  row[7] = 'CP/PI';
  row[8] = 1.2;
  row[19] = 0.4; row[20] = 0.2; row[21] = 0.1; row[22] = 0.3; row[23] = 0.2;
  const f = rowToFlight(row);
  assert.equal(f.date, '2023-03-15');
  assert.equal(f.hours, 1.2);
  assert.equal(f.xc, 0.4);
  assert.equal(f.nightUn, 0.2);
  assert.equal(f.nvg, 0.1);
  assert.equal(f.ifr, 0.3);
  assert.equal(f.imc, 0.2);
});

test('นำเข้า: parseOpening จับคู่สภาพการบินต่อ slot ด้วยชื่อจากไฟล์ ไม่ใช่ config ปัจจุบัน', () => {
  setAircraft(DEFAULT_AIRCRAFT); // ตั้งใจให้ id คนละกับ config ที่จะใช้ sanitize
  const row = new Array(110).fill(0);
  row[8] = 1.0;
  row[19] = 0.5; // รวม XC
  row[68] = 0.3; // BQ slot 0
  row[69] = 0.2; // BR slot 1
  const parsed = parseOpening(row, ['AW139', 'SIM']);
  const o = sanitizeOpening(parsed, config);
  assert.equal(o.byAircraftCondition.ac_aw139.xc, 0.3);
  assert.equal(o.byAircraftCondition.ac_sim.xc, 0.2);
  assert.equal(o.xc, 0.5);
  setAircraft(DEFAULT_AIRCRAFT);
});
