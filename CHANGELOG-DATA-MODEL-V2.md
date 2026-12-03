# Pilot Logbook B1 — Data Model v2 Development Build

สถานะ: Development build ที่ผ่านการทดสอบ **75/75** และส่งออก Excel ได้แล้ว ยังไม่ประกาศเป็น Production แบบสมบูรณ์ — ยังรองาน P2-1 (คุมสิทธิ์ Firestore) และการทดสอบ end-to-end บน Firebase project จริง

## สรุปแพตช์ล่าสุด

- **ความสูงแถว S1–S200 เท่ากันทุกชีต 25 pt (v42):** วัดด้วย Excel จริงพบว่า `IBM Plex Sans Thai` 14 ต้องใช้ความสูง 25 (Montserrat 14 = 21.5, Calibri 14 = 18.5) และพื้นที่พิมพ์ A4 นอนเหลือ 487 pt; v41 มี 6 ชีต (`S1, S8, S18, S28, S38, S48`) ตั้ง 21.5 โดยไม่มี `customHeight` → Excel ขยายเป็น 25 เอง ส่วนอีก 194 ชีตตรึง 15 + `customHeight=1` → ข้อความไทยและตัวเลขถูกตัด; v42 ตั้งแถว 1–28 ของ `S1`–`S200` เป็น `ht="25" customHeight="1"` ครบ 200 ชีต (5,600 แถว) ให้แสดงเท่ากันทุกโปรแกรม เลือกแนวทาง A (ไม่เน้นพิมพ์) จึงพิมพ์ 2 หน้า/ชีต; ไม่แตะข้อมูล/สูตร/สไตล์/ฟอนต์/alignment; `APP_VERSION`/`CACHE` บั้มป์เป็น v42
- **ฟอนต์คอลัมน์วันที่ `B4:B21` เป็น IBM Plex Sans Thai (v41):** เปลี่ยน `fontId` ของ 4 style ที่ใช้เฉพาะคอลัมน์ B (`151, 161, 172, 173`) ไปใช้ฟอนต์ IBM Plex Sans Thai 14 สีน้ำเงิน (`fontId=13`) ที่เพิ่มไว้ใน v40; คงขนาด/สี/รูปแบบวันที่/ขอบ/พื้น/alignment เดิม; ไม่กระทบ `C` (Type), `H` (Duty), `B3` และ `B22`; `APP_VERSION`/`CACHE` บั้มป์เป็น v41
- **ฟอนต์ไทยใน Excel: IBM Plex Sans Thai เฉพาะคอลัมน์ที่อาจมีข้อความไทย (v40):** เพิ่มฟอนต์ `IBM Plex Sans Thai` 3 น้ำหนัก/สี (14 ดำ, 14 น้ำเงิน, 12 น้ำเงิน) โดยไม่แก้ฟอนต์เดิม; เปลี่ยนเฉพาะ `Summary!B22`, `BP1:BP28` ทุกชีต S1–S200, `G4:G21` (แยก style ใหม่จาก C ไม่กระทบ Type), และ `E4:F21` (ต้นทาง/ปลายทาง) — คง Montserrat ใน `C` (Type), `H` (Duty), หัวตาราง และตัวเลข; ไม่แตะข้อมูล/สูตร/merge/validation/alignment; `APP_VERSION`/`CACHE` บั้มป์เป็น v40
- **คืน `sheetViews` ของ Summary เป็นค่าเริ่มต้น (v39):** กลับไปใช้ `<sheetView tabSelected="1" workbookViewId="0"/>` ไม่กำหนด `topLeftCell`/`zoomScale`/`selection` เอง เพื่อให้เปิดชีต Summary ที่มุมซ้ายบน (A1) และ zoom ปกติ; คง width `K:N` และความสูงแถว 22 ตาม v38; `APP_VERSION`/`CACHE` บั้มป์เป็น v39
- **ปรับ layout หน้า Summary ให้ตรงกับไฟล์ master ที่แนบ (v38):** คืนค่า width `Summary!K:N` เป็น `K=18.26953125`, `L:M=19.26953125`, `N=17.36328125`; คืนความสูงแถว 22 เป็น `21.5` (ไม่บังคับ `customHeight`); คืน `sheetViews` ของ Summary เป็น `topLeftCell="A16"`, `zoomScale=80`, `zoomScaleNormal=80`, selection `K1010`; ไม่แตะข้อมูล/สูตร/สไตล์/merge/validation; `APP_VERSION`/`CACHE` บั้มป์เป็น v38
- **แก้ Excel เปิดไฟล์ไม่ได้จาก `styles.xml` ซ้ำ attribute + sync metadata (v37):** ตรวจด้วย Excel COM พบ v36 มี `applyFont` ซ้ำใน `<xf>` 16 จุด ทำให้ Excel เปิด `template.xlsx` และไฟล์ส่งออกไม่ได้; v37 ลบ attribute ซ้ำ, ลบ content-type override ของ `calcChain.xml` ที่ไม่มี part, sync `docProps/app.xml` เป็น 201 ชีต และ sync `sharedStrings count` ให้ตรงจำนวน cell ที่อ้างจริง; คงฟอนต์/alignment/width ของ v36 ทั้งหมด; ตรวจ Excel เปิดได้ 201 ชีต, recalc เต็ม, formula error 0; `APP_VERSION`/`CACHE` บั้มป์เป็น v37
- **Montserrat 14 คอลัมน์ T:X แถว 18–21 + คอลัมน์ BP + ปรับ width Summary!K:N (v36):** `template.xlsx` และไฟล์ส่งออกใช้ `fontId=1` `Montserrat 14` สำหรับ `T18:X21` และทุก cell คอลัมน์ BP ใน S1–S200; คง style/ขอบ/สี/alignment/`applyFont` เดิม; Summary `K=12.36328125`, `L=24.7265625`, `M=N=12.36328125`, แยก `I:J` และ `K:N`; `APP_VERSION`/`CACHE` บั้มป์เป็น v36
- **ตรวจฟอนต์ทั้งหมด + จัดกึ่งกลางแนวตั้ง BP4:BP21 (v35):** ตรวจ `<fonts>` ทั้ง 12 ชุดและ `fontId`/`applyFont` ทุก cell ใน S1–S200 ไม่พบ fontId ผิด/ไม่ครบ; ชุดหลัก `Montserrat 14`, `BP` ใช้ `Ubuntu 14`, BP4:BP21 ใช้ style เดิมแต่เพิ่ม `vertical="center"` (ไม่บังคับแนวนอน BP notes); ไม่แก้ฟอนต์อื่น; `APP_VERSION`/`CACHE` บั้มป์เป็น v35
- **จัดกึ่งกลางข้อมูลทั้งหมด S1–S200 + ล้าง B26/C26-C28 + ข้อความ Summary!B22 (v34):** `template.xlsx` และ `fillWorkbook()` จัดกึ่งกลางทุก cell ใน S1–S200 `horizontal="center"` + `vertical="center"` ยกเว้น `BP4:BP21` (หมายเหตุ); คง style เดิมต่อ cell; ลบ `B26`, `C26`, `C27`, `C28` ใน S1–S200; Summary!B22 = “วิธีใช้ สำหรับเริ่มใช้งานครั้งแรก ให้ใส่ข้อมูลในชีท S1 แถว Total Lastpage ให้ครบ หลังจากนั้นหากมีข้อมูลเปลี่ยนแปลง จะมีการสรุปเองอัตโนมัติ”; คง entry `/`, `fullCalcOnLoad`; `APP_VERSION`/`CACHE` บั้มป์เป็น v34
- **จัดกึ่งกลาง F19 ใน S1–S200 (v33):** ปรับ `template.xlsx` และ `xlsxfill.js` ให้ F19 ใน S1–S200 ใช้ style ใหม่ที่ `horizontal="center"` + `vertical="center"` ทั้งแม่แบบและไฟล์ส่งออก; ไม่ทับขอบ/สี/แบบตัวอักษรเดิม; คง entry `/`, `fullCalcOnLoad`; `APP_VERSION`/`CACHE` บั้มป์เป็น v33
- **ชั่วโมงบินล่าสุดแยกแบบอากาศยาน (v32):** `ชั่วโมงบินล่าสุด` 30/90/365 วัน แสดงยอดรวมและยอดย่อยต่อแบบอากาศยาน; ผลรวมย่อยเท่ากับยอดรวม; ใช้ชั่วโมงบินจริง (SIM นอก SP ไม่นับ), กรอง `f.date > วันตั้งแต่ && f.date <= วันนี้`, ไม่รวมยอดยกมา; `APP_VERSION`/`CACHE` บั้มป์เป็น v32
- **ขยับตำแหน่งหมายเหตุอดยกมา (v31):** การ์ด `หมายเหตุยอดยกมา` ย้ายมาอยู่ถัดจาก `ประเภทการบิน` และก่อน `ชั่วโมงบินล่าสุด`; ไม่เปลี่ยนข้อมูลหรือยอด; `APP_VERSION`/`CACHE` บั้มป์เป็น v31
- **หมายเหตุอดยกมา (v30):** เพิ่ม `opening.note` (สูงสุด 500 ตัวอักษร) ช่อง `หมายเหตุยอดยกมา` ในยอดยกมา และการ์ด `หมายเหตุยอดยกมา` บนหน้าสรุปในแอป; คงค่าไว้ใน `sanitizeOpening()`, `mergeOpeningEdits()`, `addTotals()`, สำรอง JSON/Migration; เป็นข้อมูลแสดงผลเท่านั้น ไม่เปลี่ยนชั่วโมง/Single/Multi/SIM/Q และไม่ได้ส่งออก Excel; `APP_VERSION`/`CACHE` บั้มป์เป็น v30
- **โมเดล SIM:** แยก `hours` (ชั่วโมงบินจริง) ออกจาก `loggedHours` (ชั่วโมงที่กรอกทั้งหมด) SIM หน้าที่ `SP` นับเป็นชั่วโมงบินจริงตั้งแต่เป็นนักเรียน; SIM หน้าที่ `CP/PI`, `PC`, `MP`, `IP` อยู่ในยอดจำลอง/ยอดที่กรอก แต่ไม่นับเข้า `hours`, ยอดต่อหน้า หรือ `Q`
- **หน้าสรุปในแอป:** แสดงยอด SIM แยกตามหน้าที่เป็นหมายเหตุใต้ตารางเดิม ไม่เพิ่มตารางใหม่ และไม่นำ SIM นอก `SP` ไปบวกกับชั่วโมงเครื่องจริง
- **Excel `Summary`:** แถว SIM แสดงทุก Duty แยกกัน; แถว 20 หักแถว SIM ออก; `Q20 = SUM(O20:P20,H12)` ตรงกับชั่วโมงบินรวมในแอป; คอลัมน์ `N` ของแถว SIM อ้าง slot จริงของแบบ (`'S200'!{L+slot}24`) ไม่ใช่ `S24` คงที่; คอลัมน์ซ่อน `DG` เก็บ logged hours
- **P0:** แก้เคสออฟไลน์แล้วบันทึกแล้วหายหลัง refresh (`list.map(L.sanitizeFlight)` ส่ง `index` เป็น aircraft list) และแยกสถานะ `error` ออกจาก `offline` ใน `backend.js` (ใช้ `onSnapshot()` แบบไม่ถอด)
- **P1-1/2/3:** ใช้ `aircraftId` เป็น primary key; ยอดยกมาขัดกันขึ้น `OPENING_CONFLICT`; เติม `ord` ที่หายและให้ `sortFlights()` fallback `date → id`
- **ตาราง Excel:** เปลี่ยนสีพื้นหลังแถว 11 ของ `Summary` ให้ตรงกับแถว 13 ครบ `B:Q` โดยยังคงสูตรเดิม
- **เชื่อมโยง Summary:** rebuild คอลัมน์ I:M (X-Country/Night Un-aided/NVG/IFR/IMC) ให้ตรง slot เดียวกับ duty/engine — แม่แบบเดิมจัดลำดับแถว 5–12 เป็น `5,6,4,3,2,0,1,7` จึงเคยทำให้ condition ไปตกคนละแบบ; Q ต่อแถวถูกเขียนใหม่เป็น `SUM(C:H)` สำหรับเครื่องจริง และ `H{r}` (SP) สำหรับ SIM; แถบ “สัดส่วนตามแบบอากาศยาน” ในแอปใช้ยอดจริงของแถวนั้นเหมือนตาราง/Excel
- **ยอดยกมาสภาพการบินแยกตามแบบ:** เพิ่ม `byAircraftCondition` ใน Data Model v2; หน้าต่างแก้ยอดยกมามีตาราง XC/Night/NVG/IFR/IMC ต่อแบบอากาศยาน ยอดรวมคำนวณอัตโนมัติ; `openingValues()` เขียนลง `S1!BQ/BY/CG/CO/CW + slot` ทำให้ Excel `Summary` เหมือนกันทั้งแถวรวมและแถวต่อเครื่อง; นำเข้า Excel อ่านกลับจากช่องเดียวกัน; ความขัดกันกับยอดรวมเดิมขึ้น `OPENING_CONFLICT`
- **ตรวจสอบนำเข้า Excel:** ตรวจเส้นทาง S1–S200 → `rowToFlight()` (T:X) → `parseOpening()` → `sanitizeOpening()`; เพิ่ม `hasOpeningData()` เพื่อไม่ให้ไฟล์ที่มีแต่สภาพการบิน (ไม่มีชั่วโมงรวม/หน้าที่) ถูกข้าม; นับ aircraftId จาก `byAircraftCondition` ด้วยตอนตรวจแบบที่ยังไม่มีในรายการ; ยอดรวมที่มากกว่าผลรวม 8 slot ถูกสันนิษฐานว่าเป็นแบบที่ 9+ จึงคงไว้ไม่ตัดทิ้ง
- **สรุปสภาพการบินต่อแบบอากาศยาน (ข้อมูลยังอยู่ในโมเดล/Excel):** `addFlight()` รวมสภาพการบินของแต่ละเที่ยวบินเข้า `byAircraftCondition` (รวม SIM ทุกหน้าที่ตามที่ Excel นับ); ยอดรวม = ยอดยกมา + เที่ยวบิน และตรงกับ `Summary!I:M` (อ้าง S200 slot เดียวกับ duty/engine) — **ถอดตาราง “สภาพการบินตามแบบอากาศยาน” ออกจากหน้าสรุปตามคำขอ** (ดู/แก้ได้ในหน้าต่างยอดยกมาและใน Excel แทน); `conditionBreakdown()` ยังใช้ทดสอบอยู่
- **ตรวจสอบยอดยกมาหลังนำเข้า Excel:** `sanitizeOpening()` คำนวณ Single/Multi จากยอดตามแบบทันที (ไม่ต้องรอกดบันทึก); เพิ่ม `mergeOpeningEdits()` ใช้ตอนบันทึกจาก dialog — คงแบบอากาศยาน/หน้าที่/สภาพการบินที่ไม่โชว์ในตารางไว้ และไม่เขียนทับยอดรวมที่มากกว่าผลรวม slot; dialog แจ้งแบบที่คงไว้แต่แก้ไม่ได้; ทดสอบ round-trip ส่งออก→นำเข้า→เปิด dialog→บันทึก
- **ตรวจซ้ำตารางสภาพการบินยกมาว่างหลังนำเข้า (แก้ความมั่วจาก v18):** ถอยการ “จัดสรรยอดรวมตามสัดส่วน” ออก — เป็นการเดาค่าที่ผู้ใช้ไม่ได้กรอก ทำให้ตารางมีตัวเลขปลอม; กลับมาเก็บเฉพาะสิ่งที่ไฟล์มีจริง: `T:X` = ยอดรวม, `BQ:DD` = ยอดแยกตามแบบ; หน้าคอนเฟิร์ม/หน้าต่างยอดยกมาแจ้งชัดว่าไฟล์มีเฉพาะยอดรวมและช่องแยกแบบว่าง (ยอดรวมใน `Summary!I:M` ยังถูกต้อง); คงการอ่านแถว 23 ด้วย `aircraftId` ของรายการที่จะใช้จริง (ไม่ใช่ config เดิม) ส่วนการทดสอบ round-trip ยังผ่าน
- **หน้าตั้งค่า:** เพิ่มการ์ด “เวอร์ชันแอป” แสดง `Pilot Logbook 2.1.1-dev-v28 · Data Model v2` ที่ด้านบนสุด เพื่อให้ทราบว่ากำลังใช้แพ็กเกจไหน
- **แม่แบบ 200 หน้า:** ขยาย `template.xlsx` เป็น `Summary` + `S1`–`S200` (3,600 เที่ยวบิน); โคลน `S50` เป็น `S51`–`S200` โดยเปลี่ยนสูตรยอดยกมาจาก `'S49'!` เป็น `'S(n-1)'!` ต่อเนื่อง; อัปเดต unique id ของแต่ละชีต; ลบ `calcChain.xml` เดิม (ใช้ `fullCalcOnLoad` แทน) เพราะ chain ของ 50 ชีตใช้กับ 200 ชีตไม่ได้
- **Summary ตามหน้าสุดท้าย:** `MAX_PAGES=200` และทุกสูตรสะสมที่เคยอ้าง `'S50'!` ถูกเปลี่ยนเป็น `'S200'!` (duty, engine, condition slot, และ `I20:M20` ที่อ้าง `T:X`); `formulaChunksForDuty()` ใน `Aircraft Summary` รวมทุกชีต `S1`–`S200` แบบแบ่งชุด 40 ชีต
- **แพ็กเกจ:** rezip `template.xlsx` ให้ใช้ entry path แบบ `/` (`xl/workbook.xml`) เพื่อให้ JSZip/open export ไม่ขึ้น `Not found`; `sw.js` บั้มป์เป็น `pilot-logbook-v28-help-cache` และลบเฉพาะแคชที่ขึ้นต้น `pilot-logbook-`
- **แถวว่างเพื่อขึ้นหน้าใหม่ (v25):** ไม่สร้าง flight ปลอม — เก็บ “จุดใส่แถวว่าง” ใน config (`afterDate`, `beforeDate`, `mode`, `blankRows`) และขยายเฉพาะตอนแสดงรายการ/ส่งออก; รองรับทั้งวันที่เดียว (ให้วันนั้นเป็นแถวแรกของหน้าใหม่) และช่วงวันที่ A→B; โหมดอัตโนมัติคำนวณแถวว่างให้ครบ 18 แถว/หน้า โหมดกำหนดเองใส่ 0–17 แถว; แถวว่างโชว์ในรายการและ Excel แต่ `hours`/ยอด/ `Q` ไม่เปลี่ยน; รวมในสำรอง JSON/migration v2 และลบพร้อมข้อมูลทั้งหมด
- **แสดงหมายเหตุในหน้ารายการ (v29):** หมายเหตุจากช่อง `BP` แสดงเป็นบรรทัดแยกใต้ภารกิจในรายการและ “เที่ยวบินล่าสุด” พร้อมป้าย “หมายเหตุ:” อ่านง่ายและตัดบรรทัดได้ ไม่รวมกับบรรทัดภารกิจเหมือนเดิม; ยังค้นหาได้และส่งออกกลับ `BP` ตามเดิม; `APP_VERSION`/`CACHE` บั้มป์เป็น v29
- **ขยายหน้า “วิธีใช้” ให้เป็นคู่มือเต็ม (v28):** เพิ่มหัวข้อ แถวว่าง 2 แบบ, ใช้ไฟล์แม่แบบ (คอลัมน์ B–I, T:X, BP, แถว 23/24), Summary N/O/P/Q, 3,600 แถว, จุดแถวว่างใน JSON/Migration, และแก้ข้อมูลเก่าที่คลาดเคลื่อน (900 ชีต → 3,600, ตารางสภาพการบินในสรุป → อยู่ใน Excel I:M, multi ตก O → ใช้ชุดเริ่มต้น); `APP_VERSION`/`CACHE` บั้มป์เป็น v28
- **เว้นบรรทัดว่างแบบไม่บังคับขึ้นหน้า (v27):** เพิ่ม `kind: 'page' | 'blank'` ในจุดแถวว่าง — `page` คือของเดิม (auto/manual ให้ขึ้นหน้าใหม่), `blank` ใส่แถวว่าง 1–17 แถวตามจำนวนที่ระบุโดยไม่คำนวณ 18 แถว/หน้า; อนุญาตให้มีสองจุดคนละชนิดที่วันเดียวกันได้ (ใส่ page ก่อนแล้ว blank ตามหลัง); UI เพิ่ม selector ประเภท ปรับ label/validation, แสดงคำว่า “เว้นบรรทัดว่าง” ในรายการ; รวมใน config/send-out Excel เหมือนเดิม
- **แก้การนำเข้า Excel ทำให้ Summary O/P สลับ (v26):** `sheetAircraft()` decode ชื่อในสูตรที่เป็น `&quot;` / escaped quote, อ่าน `K5` ด้วย และใช้ config ปัจจุบันเป็น fallback เมื่อไฟล์เก่าเขียน `K4=IF(FALSE,…)` (ทุกแบบถูกจัดเป็น Single) → ป้องกันการเซฟ config ผิดแล้วส่งออกโดย multi ไปตกคอลัมน์ `O` แทน `P`; เพิ่มทดสอบ 2 เคส
- **ตรวจ Summary คอลัมน์ O/P (v23):** `rebuildSummary()` เขียนทับ `N20/O20/P20` ให้เป็นสูตรที่ไม่มี cached `<v>0</v>` — โปรแกรมที่อ่านค่า script-cache โดยไม่ recalc จะไม่เห็นยอด SINGLE/MULTI เป็น 0 อีกต่อไป; เพิ่ม test ตรง O/P ต่อ slot และแถวรวม
- **ตรวจฟังก์ชันทั้งหมด (v22):** `sanitizeOpening()` canonicalize ทุก map ด้วย aircraftId และกันยอดยกมาซ้อนกัน; `mergeOpeningEdits()` คง `byType`/hours เดิมและไม่นับ hidden condition ซ้ำ; `rowToFlight()` อ่าน SIM นอก SP จาก `DG` กลับมาได้ (ส่งออก→นำเข้าไม่หาย); `formulaChunksForDuty()` แบ่งเป็นชุดละ 40 ชีตในคอลัมน์ตัวช่วย I:M ของ `Aircraft Summary` (สูตรยาวสุด ~3.8k ตัวอักษร ต่ำกว่า 8,192); `rebuildSummary()` เขียน `Q13:Q19` ให้เป็นสูตรปกติ ไม่ทิ้ง shared-formula follower; ชื่อ aircraft ที่มี `"` ถูก escape เป็น `""` ในสูตร; `isoToSerial()` กันวันที่ว่าง; ตรวจวันที่จริงด้วย `parseDateText()`; `flightKey()` รวม aircraftId; dialog ยอดยกมา/แบบอากาศยาน validate ก่อนปิด; `allowedDuties()` อ่านจาก config ปัจจุบัน; backend write ทุกจุดที่ไม่ได้ await ถูกกัน unhandled rejection; `usedAircraftCount()` รวม `byAircraftCondition`; `manifest.webmanifest` ใช้ `theme_color` ตรง `index.html`; เพิ่มสี `.chip-status.error`

## สิ่งที่เปลี่ยนแปลงตั้งแต่ Data Model v2

- Aircraft v2: `id`, `name`, `kind`, `duties`, `active`, `sortOrder` และใช้ Stable Aircraft ID เชื่อม Flight/Opening (เก็บ `type` ไว้เพื่อ backward compatibility)
- Flight Duty แยกตาม Aircraft; ปิดใช้งาน Aircraft แทนการลบ; Legacy Duty ไม่ถูกแปลงเป็น CP/PI อัตโนมัติและขึ้น Data Quality
- Decimal Hours 1 ตำแหน่ง คำนวณด้วย integer tenths ค่าความละเอียดผิดข้อกำหนดคงต้นฉบับและขึ้น Data Quality issue โดยไม่ปัดเศษ/ไม่นำมารวม
- Migration v1 → v2 มี Preview → JSON Backup → Commit และรอ Firebase streams ให้ sync สำเร็จ + ไม่มี pending writes
- Dynamic Excel: เพิ่ม `Aircraft Summary` และ `Data Quality` อัตโนมัติ รองรับ Aircraft เกิน 8 แบบและ Duty เพิ่มเติม; ใช้ named range `AircraftTypeList` สำหรับ dropdown
- Hidden helper `DE` = Aircraft ID, `DF` = marker 0.1 ชม., `DG` = logged hours; สูตร Dynamic Summary aggregate ด้วย ID ไม่ใช่ชื่อที่แก้ได้
- ปรับโครงสร้างชีต S1–S200 ให้เขียนชั่วโมงจริงลง `I` และชั่วโมงที่กรอกทั้งหมดลง `DG`

## ผลทดสอบล่าสุด

คำสั่ง: `node --test tests/*.test.mjs`

ผลล่าสุด: **75 tests passed, 0 failed**

ตรวจเพิ่มเติม (v42): hash ของ `firebase-config.js` ยังเป็น `41608F2DCC48C2A49A990C96225B656693AD551FD30CADCD07C6829B916AA131`; `template.xlsx` entry path เป็น `/`, มี `xl/workbook.xml`, 201 ชีต (`Summary` + `S1`–`S200`) และแถว 1–28 ของทุกชีต S เป็น `ht="25" customHeight="1"` (5,600 แถว) ตรงกันหมด; Excel COM เปิด `template.xlsx` และไฟล์ส่งออกได้ (201/203 ชีต), ความสูงแถวที่วัดได้ 25 ทุกชีตที่สุ่มตรวจ, formula error 0, `Summary!B22` ยาว 138 ตัวอักษร, `Q20=3844.3`; ZIP 34 entries, ไม่มี entry ที่ใช้ `\`

## สิ่งที่ยังค้าง

- **P2-1:** ยังไม่เลือกโมเดลคุมสิทธิ์ระหว่าง email allowlist กับ custom claims และยังไม่ได้รับรายชื่ออีเมล/UID จึงยังไม่แก้ `firestore.rules` จริง (กฎปัจจุบันคือเจ้าของข้อมูลเข้าถึงเฉพาะ `users/{uid}` ของตัวเอง)
- เอกสาร `README.md` และไฟล์นี้เพิ่งอัปเดตให้ตรงโมเดล SIM/Excel แล้ว แต่ยังควรทบทวนก่อนปล่อยให้ผู้ใช้ภายนอก
- ยังไม่มี Git repository/commit history สำหรับ workspace นี้; เก็บสำรองเป็น ZIP ตามรุ่นแทนไปก่อน
- ยังไม่ได้ทดสอบ end-to-end บน Firebase project จริง/อุปกรณ์จริงทุกแพลตฟอร์ม (โดยเฉพาะการล็อกอินใน PWA บน iOS)

## ความปลอดภัยของไฟล์

ไฟล์ต้นฉบับ ZIP ไม่ถูกแก้ไข การพัฒนาทั้งหมดทำในสำเนาแยกต่างหาก `firebase-config.js` ไม่ถูกแตะและ hash ตรงกับเดิมทุกครั้งหลัง rebuild

## ประวัติการพัฒนา (ย่อ)

- Data Model v2 เบื้องต้น: 14/14 → 19/19 → 33/33 → 37/37 → 41/41 → 44/44 → 48/48 → 51/51 → 63/63 → 65/65 → 71/71 → 73/73 → **75/75** ตามลำดับแพตช์
- Dynamic Aircraft Summary เดิม aggregate ด้วยชื่อ/จำกัด 8 ช่อง → ปัจจุบันใช้ ID, hidden `DE:DF:DG` และรองรับ Aircraft/Duty เกินแม่แบบเดิม
- Excel Summary เดิมให้ SIM เข้า C:H ทุก Duty → ปัจจุบันแยก Duty, หักแถว SIM ออกจากยอดรวม และให้ `Q20` เป็นชั่วโมงบินจริงตามโมเดล `SP`
