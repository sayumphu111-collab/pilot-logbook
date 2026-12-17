import test from 'node:test';
import assert from 'node:assert/strict';
import { DEFAULT_AIRCRAFT } from '../logic.js';
import { rebuildSummary } from '../xlsxfill.js';

const cell = (xml, ref) => new RegExp(`<c r="${ref}"(?:\\s+[A-Za-z:]+="[^"]*")*(?:/>|>([\\s\\S]*?)</c>)`).exec(xml)?.[0] || '';

function summaryXml() {
  const cols = 'BCDEFGHIJKLMNOPQ'.split('');
  let xml = '';
  for (let r = 5; r <= 12; r++) xml += `<row r="${r}">${cols.map((c) => `<c r="${c}${r}" s="8"><v>0</v></c>`).join('')}</row>`;
  // แม่แบบทิ้ง cached value ไว้ในแถวรวม — ต้องถูก rebuild ล้างออก
  for (const c of 'NOPQ') xml += `<c r="${c}20" s="32"><f>SUM(${c}5:${c}19)</f><v>0</v></c>`;
  return `<worksheet><sheetData>${xml}</sheetData></worksheet>`;
}

test('Audit v23: Summary O20/P20 ไม่เหลือ cached <v>0</v> ที่ทำให้ยอด SINGLE/MULTI โชว์ 0', () => {
  const out = rebuildSummary(summaryXml(), DEFAULT_AIRCRAFT);
  for (const ref of ['N20', 'O20', 'P20']) {
    const c = cell(out, ref);
    assert.match(c, /<f>SUM\([NOP]5:[NOP]19\)<\/f>/, `${ref} ต้องมีสูตรอยู่`);
    assert.doesNotMatch(c, /<v>/, `${ref} ห้ามเหลือ cached value`);
  }
  assert.match(cell(out, 'Q20'), /SUM\(O20:P20,'S200'!EG24\)/);
});

test('Audit v23: คอลัมน์ O = SINGLE, P = MULTI, N = SIM ตาม slot ของแม่แบบ', () => {
  const out = rebuildSummary(summaryXml(), DEFAULT_AIRCRAFT);
  // slot: 1=AS550(row7), 3=UH1(row9), 4=H269(row10), 5=EN48(row11) เป็น single
  for (const r of [7, 9, 10, 11]) assert.match(cell(out, `O${r}`), /<f>SUM\(C\d+:H\d+\)<\/f>/);
  // slot: 0=AW139(row5), 1=AW149(row6), 3=BELL212(row8) เป็น multi
  for (const r of [5, 6, 8]) assert.match(cell(out, `P${r}`), /<f>SUM\(C\d+:H\d+\)<\/f>/);
  assert.match(cell(out, 'N12'), /'S200'!S24/); // SIM อยู่ slot สุดท้ายของแม่แบบ
  assert.match(cell(out, 'O12'), /'S200'!DQ24/); // helper SIM single slot 7
  assert.match(cell(out, 'P12'), /'S200'!DY24/); // helper SIM multi slot 7
  assert.match(cell(out, 'Q12'), /O12\+P12\+'S200'!EG24/);
});
