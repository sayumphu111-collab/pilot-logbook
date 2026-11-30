import test from 'node:test';
import assert from 'node:assert/strict';
import {
  DEFAULT_AIRCRAFT, PAGE_SIZE, setPageBreaks, getPageBreaks, normalizePageBreaks,
  validatePageBreak, blankRowsForBreak, expandRowsWithBreaks, paginate,
  sanitizeFlight, sumFlights, prepareMigrationV2,
} from '../logic.js';
import { pageValues } from '../xlsxfill.js';

const F = (id, date, hours = 1) => sanitizeFlight({ id, date, type: 'AW139', duty: 'CP/PI', hours }, DEFAULT_AIRCRAFT);

test('Audit v24: normalizePageBreaks กรองวันที่ผิด/ซ้ำ และจำกัดจำนวนแถวให้ 0–17', () => {
  const list = normalizePageBreaks([
    { beforeDate: '2026-01-10', mode: 'manual', blankRows: 99 },
    { beforeDate: '2026-01-02', afterDate: '2026-01-01', mode: 'auto' },
    { beforeDate: '2026-02-30', mode: 'auto' },
    { beforeDate: '2026-01-10', mode: 'manual', blankRows: 2 },
  ]);
  assert.equal(list.length, 2);
  assert.equal(list[0].beforeDate, '2026-01-02');
  assert.equal(list[1].blankRows, 17); // รายการแรกที่ซ้ำวันที่ถูกเก็บ (99 → 17)
  setPageBreaks(list);
  assert.deepEqual(getPageBreaks(), list);
});

test('Audit v24: validatePageBreak ตรวจวันที่จริง ช่วงวันที่ และซ้ำจุด', () => {
  setPageBreaks([]);
  assert.equal(validatePageBreak({ beforeDate: '2026-01-10', mode: 'auto' }), '');
  assert.match(validatePageBreak({ beforeDate: '2026-02-30', mode: 'auto' }), /วันที่ที่ต้องการ/);
  assert.match(validatePageBreak({ beforeDate: '2026-01-10', afterDate: '2026-01-10', mode: 'auto' }), /น้อยกว่า/);
  assert.match(validatePageBreak({ beforeDate: '2026-01-10', mode: 'manual', blankRows: 18 }), /0–17/);
  setPageBreaks([{ id: 'pb_1', beforeDate: '2026-01-10', mode: 'auto' }]);
  assert.match(validatePageBreak({ id: 'other', beforeDate: '2026-01-10', mode: 'auto' }), /มีจุด/);
  assert.equal(validatePageBreak({ id: 'pb_1', beforeDate: '2026-01-10', mode: 'auto' }), '');
});

test('Audit v24: โหมดอัตโนมัติใส่แถวว่างจนวันที่เลือกเป็นแถวแรกของหน้าใหม่', () => {
  const flights = Array.from({ length: 6 }, (_, i) => F(`f${i + 1}`, `2026-01-0${i + 1}`));
  const pages = paginate(flights, null, [{ id: 'pb1', beforeDate: '2026-01-06', mode: 'auto' }]);
  assert.equal(pages.length, 2);
  assert.equal(pages[0].rows.length, PAGE_SIZE);
  assert.equal(pages[0].rows.filter((r) => r.__blank).length, 13);
  assert.equal(pages[1].rows[0].date, '2026-01-06');
  assert.equal(pages[1].rows[0].__blank, undefined);
  // แถวว่างไม่เปลี่ยนยอด
  assert.deepEqual(sumFlights(expandRowsWithBreaks(flights, [{ id: 'pb1', beforeDate: '2026-01-06', mode: 'auto' }])), sumFlights(flights));
});

test('Audit v24: โหมดกำหนดเองและช่วงวันที่ A→B ใส่แถวว่างหลัง A ก่อน B เท่านั้น', () => {
  const flights = [F('a', '2026-01-01'), F('b', '2026-01-03'), F('c', '2026-01-09')];
  const rule = [{ id: 'pb1', afterDate: '2026-01-01', beforeDate: '2026-01-09', mode: 'manual', blankRows: 3 }];
  assert.deepEqual(expandRowsWithBreaks(flights, rule).map((r) => (r.__blank ? 'B' : r.id)), ['a', 'b', 'B', 'B', 'B', 'c']);
  assert.equal(blankRowsForBreak(rule[0], 4), 3);
  // ไม่มีเที่ยวบินก่อน/ถึง A → ไม่ใส่แถวว่างตรงหัวสมุด
  assert.equal(expandRowsWithBreaks(flights, [{ id: 'pb2', afterDate: '2025-12-31', beforeDate: '2026-01-09', mode: 'manual', blankRows: 3 }]).length, 3);
});

test('Audit v24: ส่งออกข้ามแถวว่างโดยเลื่อนแถวถัดไปให้ถูกช่อง (ไม่เขียนทับ/ไม่ทิ้งช่อง)', () => {
  const flights = [F('a', '2026-01-01'), F('b', '2026-01-03'), F('c', '2026-01-09')];
  const page = paginate(flights, null, [{ id: 'pb1', beforeDate: '2026-01-09', mode: 'manual', blankRows: 2 }])[0];
  const v = pageValues(page, DEFAULT_AIRCRAFT);
  assert.ok(!('C6' in v)); // แถวว่าง
  assert.ok(!('C7' in v)); // แถวว่าง
  assert.equal(v.C8, 'AW139'); // เที่ยวบินถัดไปเลื่อนมาแถว 8
  assert.equal(v.I8, 1);
});

test('Audit v24: Migration v2 เก็บ pageBreaks ลง config', () => {
  const out = prepareMigrationV2({
    aircraft: DEFAULT_AIRCRAFT,
    flights: [],
    opening: null,
    pageBreaks: [{ beforeDate: '2026-01-09', mode: 'manual', blankRows: 2 }],
  });
  assert.deepEqual(out.config.pageBreaks, [{ id: 'pb_1', kind: 'page', afterDate: '', beforeDate: '2026-01-09', mode: 'manual', blankRows: 2 }]);
});

test('Audit v27: แยกชนิด page/blank และอนุญาตสองจุดที่วันเดียวกันได้', () => {
  const list = normalizePageBreaks([
    { id: 'p1', kind: 'page', beforeDate: '2026-01-09', mode: 'manual', blankRows: 2 },
    { id: 'b1', kind: 'blank', beforeDate: '2026-01-09', blankRows: 1 },
    { id: 'b2', kind: 'blank', beforeDate: '2026-01-09', blankRows: 3 }, // ซ้ำชนิด/วันที่ → ถูกกรอง
  ]);
  assert.equal(list.length, 2);
  assert.deepEqual(list.map((b) => b.kind), ['page', 'blank']);
  assert.equal(list[1].blankRows, 1);
  assert.equal(list[1].mode, 'manual');

  setPageBreaks(list);
  assert.equal(validatePageBreak({ id: 'p1', kind: 'page', beforeDate: '2026-01-09', mode: 'manual', blankRows: 2 }), '');
  assert.equal(validatePageBreak({ id: 'b1', kind: 'blank', beforeDate: '2026-01-09', blankRows: 1 }), '');
  assert.match(validatePageBreak({ id: 'b2', kind: 'blank', beforeDate: '2026-01-09', blankRows: 2 }), /มีจุดเว้นแถวว่าง/);
  assert.match(validatePageBreak({ kind: 'blank', beforeDate: '2026-01-09', blankRows: 0 }), /1–17/);
  setPageBreaks([]);
});

test('Audit v27: โหมดเว้นบรรทัดใส่แถวว่างตามจำนวน ไม่บังคับขึ้นหน้า', () => {
  const flights = [F('a', '2026-01-01'), F('b', '2026-01-09')];
  const rules = [
    { id: 'p1', kind: 'page', beforeDate: '2026-01-09', mode: 'manual', blankRows: 2 },
    { id: 'b1', kind: 'blank', beforeDate: '2026-01-09', blankRows: 1 },
  ];
  const expanded = expandRowsWithBreaks(flights, rules);
  assert.deepEqual(expanded.map((r) => (r.__blank ? `${r.kind}:${r.blankIndex}` : r.id)), ['a', 'page:1', 'page:2', 'blank:1', 'b']);
  assert.equal(blankRowsForBreak(rules[1], 3), 1);
  // ไม่บังคับขึ้นหน้าใหม่: ยังอยู่หน้าเดียวกัน (ข้อมูล 2 + ว่าง 3 = 5 แถว)
  const pages = paginate(flights, null, rules);
  assert.equal(pages.length, 1);
  assert.equal(pages[0].rows.length, 5);
  assert.deepEqual(sumFlights(expanded), sumFlights(flights));
});
