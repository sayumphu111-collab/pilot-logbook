import test from 'node:test';
import assert from 'node:assert/strict';
import { DEFAULT_AIRCRAFT, prepareMigrationV2, setAircraft } from '../logic.js';
import { rebuildSummary } from '../xlsxfill.js';
import { computeSyncStatus } from '../backend.js';

const snapshot = (fromCache, pending = false) => ({ fromCache, pending });

test('P0-2: sync status reflects the current snapshots and pending writes', () => {
  const fresh = {
    flights: snapshot(false),
    config: snapshot(false),
    opening: snapshot(false),
    quarantine: snapshot(false),
  };
  assert.equal(computeSyncStatus(fresh), 'synced');

  // เคยเจอ server มาก่อน แต่ snapshot ล่าสุดมาจาก cache → ต้องเป็น offline
  assert.equal(computeSyncStatus({ ...fresh, flights: snapshot(true) }), 'offline');

  // hasPendingWrites หรือ write ที่ยังไม่ ack → pending มีลำดับสูงสุด
  assert.equal(computeSyncStatus({ ...fresh, opening: snapshot(false, true) }), 'pending');
  assert.equal(computeSyncStatus(fresh, 1), 'pending');
});

test('P0-3: unreadable flights are surfaced, quarantined and never silently dropped', () => {
  setAircraft(DEFAULT_AIRCRAFT);
  const flights = [
    { id: 'ok', date: '2024-01-01', type: 'AW139', hours: 1.2, duty: 'CP/PI' },
    { id: 'bad-hours', date: '2024-01-02', type: 'AW139', hours: 25, duty: 'CP/PI' },
    { id: 'bad-date', date: 'not-a-date', type: 'AW139', hours: 1.0, duty: 'CP/PI' },
    { id: 'zero-hours', date: '2024-01-03', type: 'AW139', hours: 0, duty: 'CP/PI' },
  ];

  const preview = prepareMigrationV2({ flights });
  assert.equal(preview.dataQuality.invalidFlights, 3);
  assert.equal(preview.flights.filter((x) => x.migrated).length, 1);
  assert.equal(preview.flights.filter((x) => !x.migrated).length, 3);
  assert.equal(preview.quarantine.length, 3);
  assert.deepEqual(preview.quarantine.map((q) => q.id).sort(), ['bad-date', 'bad-hours', 'zero-hours']);
  assert.ok(preview.quarantine.every((q) => q.issue === 'UNREADABLE_FLIGHT' && q.source));
  assert.equal(preview.requiresReview, true);
});

test('P0-4: legacy Summary maps SIM/SINGLE/MULTI to N/O/P and remaps conditions to the same aircraft slot', () => {
  const cols = 'BCDEFGHIJKLMNOPQ'.split('');
  let xml = '';
  for (let r = 5; r <= 7; r++) {
    xml += `<row r="${r}">${cols.map((c) => `<c r="${c}${r}"><v>0</v></c>`).join('')}</row>`;
  }
  xml += `<row r="20">${'IJKLM'.split('').map((c) => `<c r="${c}20"><v>0</v></c>`).join('')}</row>`;
  const out = rebuildSummary(xml, [
    { id: 's1', name: 'AS550', kind: 'single', duties: ['CP/PI'] },
    { id: 'm1', name: 'AW139', kind: 'multi', duties: ['CP/PI', 'PC'] },
    { id: 'sim1', name: 'SIM', kind: 'sim', duties: ['CP/PI', 'IP'] },
  ]);
  const cell = (ref) => {
    const m = new RegExp(`<c r="${ref}"(?:\\s[^>]*)?(?:/>|>([\\s\\S]*?)</c>)`).exec(out);
    return m ? m[0] : '';
  };

  assert.match(cell('D5'), /'S200'!Z24/);
  assert.match(cell('O5'), /SUM\(C5:H5\)/);       // SINGLE → O
  assert.equal(cell('N5'), '<c r="N5"/>');        // SIM คอลัมน์ต้องว่างในแถว single
  assert.match(cell('P6'), /SUM\(C6:H6\)/);       // MULTI → P
  assert.equal(cell('O6'), '<c r="O6"/>');
  assert.match(cell('N7'), /'S200'!N24/);          // SIM → N อ้าง slot จริง (index 2 = N) ยังนับทุก duty
  // SIM แสดงทุกหน้าที่แยกต่างหากในแถวของตัวเอง (ไม่ปนกับชั่วโมงเครื่องจริง)
  assert.match(cell('D7'), /'S200'!AB24/); // CP/PI (Z+2)
  assert.match(cell('G7'), /'S200'!AZ24/); // IP (AX+2)
  assert.match(cell('H7'), /'S200'!BH24/); // SP (BF+2)
  assert.equal(cell('C7'), '<c r="C7"/>'); // SOLO ไม่มีช่องใน slot 2
  // I:M = NVG/Un-Aided/X-Country/IFR/IMC ต้อง rebuild ตาม slot เดียวกับ duty
  // (slot 0 → CG/BY/BQ/CO/CW, slot 2 → CI/CA/BS/CQ/CY)
  assert.match(cell('I5'), /'S200'!CG24/);
  assert.match(cell('J5'), /'S200'!BY24/);
  assert.match(cell('I7'), /'S200'!CI24/);
  assert.match(cell('M7'), /'S200'!CY24/);
  // แถว 20 (ยอดรวม) ต้องอ้าง T:X ของหน้าสุดท้าย ไม่ใช่ slot BQ:DD
  assert.match(cell('I20'), /'S200'!V24/);
  assert.match(cell('J20'), /'S200'!U24/);
  assert.match(cell('K20'), /'S200'!T24/);
  assert.match(cell('L20'), /'S200'!W24/);
  assert.match(cell('M20'), /'S200'!X24/);
  // Q ต่อแถว: เครื่องจริง = ผลรวม duty, SIM = Single/Multi ที่เลือกนับ (helper) + legacy SP (helper)
  assert.match(cell('Q5'), /SUM\(C5:H5\)/);
  assert.match(cell('O7'), /'S200'!DL24/); // helper SIM single slot 2 (DJ+2)
  assert.match(cell('P7'), /'S200'!DT24/); // helper SIM multi slot 2 (DR+2)
  assert.match(cell('Q7'), /O7\+P7\+'S200'!EB24/); // legacy helper slot 2 (DZ+2)
});

test('P1-SIM: SIM แสดงทุกหน้าที่แยกต่างหากใน Summary', () => {
  const cols = 'BCDEFGHIJKLMNOPQ'.split('');
  let xml = '';
  for (let r = 5; r <= 7; r++) xml += `<row r="${r}">${cols.map((c) => `<c r="${c}${r}"><v>0</v></c>`).join('')}</row>`;
  const out = rebuildSummary(xml, [
    { id: 'a', name: 'AW139', kind: 'multi', duties: ['CP/PI'] },
    { id: 'm', name: 'AW149', kind: 'multi', duties: ['CP/PI'] },
    { id: 's', name: 'SIM', kind: 'sim', duties: ['CP/PI', 'IP', 'SP'] },
  ]);
  const cell = (ref) => new RegExp(`<c r="${ref}"(?:\\s[^>]*)?(?:/>|>([\\s\\S]*?)</c>)`).exec(out)?.[0] || '';
  // SIM อยู่ช่องที่ 3 (index 2) → SP อยู่ BF+2 = BH, CP/PI อยู่ Z+2 = AB, IP อยู่ AX+2 = AZ
  assert.match(cell('H7'), /'S200'!BH24/);
  assert.match(cell('D7'), /'S200'!AB24/);
  assert.match(cell('G7'), /'S200'!AZ24/);
  assert.match(cell('N7'), /'S200'!N24/); // SIM อยู่ slot 2 (column N) → N ต้องอ้าง N24 ไม่ใช่ S24 คงที่
  // condition (NVG/Un-Aided/X-Country/IFR/IMC) ต้องอยู่ slot เดียวกับ duty (slot 2)
  // ไม่ใช่ตามลำดับแถวเดิมของแม่แบบ
  assert.match(cell('I7'), /'S200'!CI24/);
  assert.match(cell('K7'), /'S200'!BS24/);
  assert.match(cell('M7'), /'S200'!CY24/);
  // Q ของแถว SIM = Single/Multi ที่เลือกนับ + legacy SP (helper) ไม่ใช่ SUM(C:H)
  assert.match(cell('Q7'), /O7\+P7\+'S200'!EB24/);
});
