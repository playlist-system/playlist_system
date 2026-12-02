/*
 * ======================================================================
 *  PHOTO CHECK STUDIO (ระบบเติมใบเช็ครูปอัตโนมัติ) — โค้ด JavaScript ของระบบ
 *  เวอร์ชัน 4.0.3 • 26 ต.ค. 2569
 *  ระบบ : https://playlist-system.github.io/playlist_system/
 *  โค้ด : https://github.com/playlist-system/playlist_system
 * ======================================================================
 *
 *  ไฟล์นี้คือโค้ดทั้งหมดที่เขียนขึ้นสำหรับระบบ ดึงออกมาจาก playlist_system.html
 *  (ในไฟล์ HTML โค้ดชุดนี้อยู่ในแท็ก <script> อันสุดท้าย) จัดย่อหน้าใหม่ให้อ่านง่าย
 *  การทำงานเหมือนเดิมทุกอย่าง
 *
 *  ต้องใช้ร่วมกับ
 *    - SheetJS (xlsx) 0.18.5  → ตัวแปร XLSX   ใช้อ่านไฟล์ Excel
 *    - JSZip 3.10.1           → ตัวแปร JSZip  ใช้เปิด/บันทึกไฟล์ .xlsm โดยมาโครอยู่ครบ
 *      (ไลบรารี open source ทั้งสองตัวฝังอยู่ใน playlist_system.html แล้ว ไม่ได้รวมในไฟล์นี้)
 *    - โครง HTML + CSS ของ playlist_system.html  (#steps #app #stat #ovl #msg)
 *
 *  ถ้าจะใช้ไฟล์นี้แยกจาก HTML ให้โหลดตามลำดับนี้ ไว้ท้าย <body>
 *    <script src="xlsx.full.min.js"></script>
 *    <script src="jszip.min.js"></script>
 *    <script src="playlist_system.js"></script>
 *
 *  สารบัญ (ค้นด้วยชื่อฟังก์ชัน)
 *    1. ค่าพื้นฐาน รหัสจอ คอลัมน์ Excel สื่อ ......... codeOf, col2n, n2col, mediaOf
 *    2. แก้ XML ของชีตในไฟล์ใบเช็คโดยตรง ............. class Sheet, mkStyles
 *    3. จับคู่จอ Signature Max / Show DC ........... namedScreen, SIGAL, noteSkip
 *    4. วันที่ (ชื่อไฟล์ / ข้อมูล / วันทำงาน) ......... parseD, fullNameDate, nameDate, workDate
 *    5. จัดใบเช็คแบบที่ทำด้วยมือ (กฎทั้งหมด) ........ layoutChk
 *    6. เปิดใบเช็ค จับคู่ชีตกับจอ แล้วเติม ............ fillWb, avCols, screen10
 *    7. อ่าน Playlist 5 รูปแบบ + ด่านตรวจ Playlist .... parseSig, parseMetro, parseSplit, parsePlaylist,
 *                                                     parseSect, parseMco, slimXlsx, plCheck, noteQ, addFiles
 *    8. เช็กลิสต์ Playlist 11 แบบ / ความพร้อมใบเช็ค .... KINDS, kState, sheetNeeds, readyOf
 *    9. หน้าจอ 4 ขั้นตอน ............................. vData, vWall, vPl, vEd, vTl, vFl, vRes
 *   10. วิธีใช้ / ต้อนรับ / ระบบทำงานอย่างไร ............ vHelp, vWelcome, vHow
 *   11. ทัวร์แนะนำ ................................... TOURS, tourStart, tourDraw
 *   12. ปุ่มและเหตุการณ์ .............................. view, ACT, document.addEventListener
 *  (เวอร์ชัน 2.4 ปรับกฎในส่วน 3, 5 และ 7 จากการเทียบกับใบเช็คที่ทีมทำมือเดือน ก.ย.–ต.ค. 2569
 *   เช่น วันที่ 16 ทำต่อในรายการเดิม หมายเหตุ BKJ / Metro LED — ดูประวัติเวอร์ชันใน README.md
 *   เวอร์ชัน 2.5 แก้ส่วน 2, 5 และ 6: จอที่ไม่มีใน Playlist ของวันนั้นคงรายการเดิมไว้ในชีต
 *   ให้แถบวันที่ตรงกันทั้งชีต อ่านแถบวันที่ที่เป็นสูตร =F45 ได้ และลบ calcChain กัน Excel ซ่อมไฟล์
 *   เวอร์ชัน 2.6 แก้ส่วน 5: หนังเรื่องเดียวมีหลายแถวใน Playlist ไม่ลงซ้ำใต้วันเริ่มสัญญาที่เก่ากว่า
 *   และหนังที่ออกแล้วกลับมาในครึ่งเดือนเดียวกันใช้แถวเดิม
 *   เวอร์ชัน 2.7 แก้ส่วน 5, 6 และ 9: แถบวันที่ทุกวัน, ไม่เตือนหมายเหตุ 16:9 / 4:3, จอ Spare ใช้รายการสื่ออื่นได้
 *   และ 2.7.1: จอ CITY ที่ไม่มีใน Playlist ใช้รายการ THE CITY เป็นเรื่องปกติ
 *   เวอร์ชัน 2.8 แก้ส่วน 5: ต่อสัญญาวันที่ 16 พอหนังถอดจริง ใส่วันถอดทั้งแถวเดิมและแถวใต้ 16
 *   เวอร์ชัน 2.9 เพิ่มในส่วน 9 และ 12: บันทึกทับไฟล์เดิม (Chrome / Edge) เปิดใบเช็คทั้งโฟลเดอร์ และใช้ผลเติมวันถัดไป
 *   2.9.1: วันที่ไม่มีหนังใหม่ไม่ต้องมีแถบวันที่ (ยกเลิกแถบทุกวันของ 2.7)
 *   2.9.2: ไม่เขียนลงชีต Analysis / XXXX / ชีตสรุป ไม่ว่าจะจัดหน้าแบบไหน
 *   เวอร์ชัน 3.0 เพิ่มในส่วน 6, 7, 9 และ 12: ด่านตรวจ Playlist — อ่านคอลัมน์ตามชื่อหัวตาราง
 *   เตือนสถานะ / วันที่ / สื่อที่ไม่รู้จักก่อนเติม และหมายเหตุที่อ่านไม่ออกใน “ควรตรวจ”
 *   3.0.1 แก้ส่วน 5: วันที่ 16 สถานะต่อสัญญาที่ Playlist ยังลงวันที่สัญญาเดิม (หมด 15) ถือเป็นสัญญาใหม่เริ่ม 16
 *   3.0.2 แก้ส่วน 5: แถวว่างใต้แถบสุดท้ายในช่องชื่อหนังมีเส้นตารางตามช่องนับ
 *   3.0.3 แก้ส่วน 5: สีแถบรอบ 2 แบบ “สีตามชีต” ใช้สีแถบรอบ 2 เดิมของชีต (อ่านก่อนล้างแถว) ถ้ายังไม่มีใช้ฟ้า
 *   เวอร์ชัน 3.1 แก้ส่วน 1, 5, 7 และ 9: Metro LED อ่านสถานะจากสีแถวและอ่านระยะสัญญา (parseMetro)
 *   แถว #FAST_ADS / FastAd ไม่ใส่จาก Playlist และลบออกจากใบเช็คตอนเติม (FASTN)
 *   เวอร์ชัน 3.2 แก้ส่วน 5 และ 9: วันที่ถ่าย (ช่องหลังชื่อหนัง) ของบล็อกที่มีหลายจอ เช่น BKJ / Metro LED
 *   ย้ายตามชื่อหนังครบทุกคอลัมน์ และขึ้นเดือนใหม่ล้างทุกคอลัมน์ (b.pcs ใน layoutChk)
 *   3.2.1 แก้ส่วน 5: ครึ่งเดือนหลัง หนังใหม่ที่หมายเหตุ “ขึ้นระหว่างวัน วันที่ …” ลงวันที่ 1–15 ลงใต้แถบ 16
 *   เวอร์ชัน 3.3 แก้ส่วน 7: อ่าน Playlist เร็วขึ้น — ตัดช่องว่างที่มีแต่รูปแบบออกก่อนให้ SheetJS อ่าน (slimXlsx)
 *   เวอร์ชัน 3.4 แก้ส่วน 4, 5, 6, 7, 8 และ 9: Playlist เพิ่มเติม 5 แบบ (Rama9 Connect / Digital MRT / Gateway X: parseSect,
 *   Air Traveller / The 20: parseMco) และใบเช็คแบบใหม่ที่แถวสูตรวิเคราะห์อยู่แถว 10 (CCTV / MRT / Gateway X / Rama9 Connect /
 *   Air Traveller / THE 20: avCols, screen10)
 *   3.4.1 แก้ส่วน 3: หมายเหตุ “ทุกจอยกเว้น <ชื่อย่อจอ>” ของ Signature Max / Show DC (noteSkip)
 *   เวอร์ชัน 3.5 แก้ส่วน 5, 6, 7 และ 8: Playlist LA PlanB (parseSig, laDate — ไม่ได้ส่งทุกวัน ใช้ฉบับล่าสุด) และชีต LA PLANB
 *   (kind10, screen10) • คำในช่องออกตามแบบที่ใบเช็คใช้ทั้งไฟล์ (OSW, OSH) • รหัสจอที่ขีดต่างกัน (DGT-174 = DGT174)
 *   • หนัง Content ที่ใบเช็คเขียนไว้แบบไม่มี # ใช้แถวเดิม
 *   เวอร์ชัน 3.6 แก้ส่วน 5 และ 9: แถบวันที่ตามแบบของแต่ละใบ — แถบวันถัดไปท้ายตาราง (TRAIL) และวันที่ในแถบของจอที่ 2
 *   เป็นตัวเลขหรือสูตร (BVAL) • ตัวเลือกรายไฟล์ “ต่อสัญญาวันที่ 16 แถวเดิมไม่ใส่ออก” (k16 ใน fcol)
 *   เวอร์ชัน 3.7 เพิ่มในส่วน 5, 6, 9 และ 12: สร้างโฟลเดอร์แยกรูปของรอบปัจจุบันจากใบเช็คที่เติมแล้ว (picId, picPlan, picMake, vPic)
 *   เวอร์ชัน 3.8 เพิ่มในส่วนเดียวกัน: ตรวจโฟลเดอร์เทียบจอ — เทียบใบเช็คที่เติมแล้วกับโฟลเดอร์รอบ → แพค → จอในเครื่อง (cmpCK, cmpCheck, vCmp)
 *   เวอร์ชัน 3.9 เพิ่มในส่วน 5 และ 12: เลือกสีช่องว่างเหนือแถบวันที่ได้ (PADS, effPad, PADK / MARK.p ใน layoutChk))
 *   เวอร์ชัน 3.10 เพิ่มในส่วน 6, 9 และ 12: สร้างโฟลเดอร์แยกรูปเลือกรอบ 1–15 / ทั้ง 2 รอบ และเอาหนังที่เริ่มถึงวันที่ … (picPlan rs, upto / PICR, PICU)
 *   เวอร์ชัน 3.11 เพิ่มในส่วน 6, 9 และ 12: สร้างโฟลเดอร์แยกรูปจากใบเช็คอย่างเดียว ไม่ต้องใส่ Playlist (chkFold, vPicCk, PICX)
 *   เวอร์ชัน 3.12 เพิ่มในส่วน 6, 9 และ 12: ใส่วันที่ถ่ายจากโฟลเดอร์แยกรูป (chkRead, exifDay, shotScan, shotApply, vShot / picScreens, picTg)
 *   เวอร์ชัน 4.1 เพิ่มในส่วน 6, 9 และ 12: จัดจอเข้าชีตตามแพค — จอที่ Playlist ย้ายแพค ย้ายบล็อกจอไปชีตของแพคนั้นก่อนเติม
 *   สร้างชีตใหม่ เรียงตามเลขจอ แก้ป้ายแพค และสูตร Analysis (arrangeWb, arrOn, vArr, arrTxt)
 *   เวอร์ชัน 4.1.1 เพิ่มในส่วน 12: ลากไฟล์ .zip ลงขั้นที่ 1 / 3 ได้เลย ระบบใช้ไฟล์ Excel ข้างใน (isZip, unzipFiles)
 *   เวอร์ชัน 4.1.2: จอที่ย้ายเข้าชีตมีเส้นตารางเหมือนจออื่น (arrangeWb) • งาน Freeze Screen ติ๊กให้ใส่ได้ (FRZIN, isFrz, frzOn, vFrz)
 *   เวอร์ชัน 4.1.3: สร้างโฟลเดอร์แยกรูป — ปุ่มสร้างกดไม่ได้ระหว่างตรวจรายการใหม่ และตรวจซ้ำก่อนสร้าง (picRe, picSig, ACT.picmake)
 *   เวอร์ชัน 4.2: สร้างโฟลเดอร์แยกรูปแบบ Gallary แพค → รอบ → จอ → หนัง (rndF, rndName, reTag, picScreens, picPlan, picMake) ใส่วันที่ถ่ายอ่านได้ 2 แบบ
 *   เวอร์ชัน 4.2.1: บอกรายชื่อกันตกหล่น / ขึ้นซ้ำ สรุปตัวเลขและเวลา (fillSum, isInfo, picMadeTxt)
 *   เวอร์ชัน 4.3: เติมหลายวันในครั้งเดียว — Playlist แยกตามวัน เติมต่อกันทีละวัน เตือนวันที่ขาด (PFS, plDays, plSync, fillRun, fillDays, vDays, thruSet)
 *   เวอร์ชัน 4.4: ใบเช็คจอในห้าง / อาคาร — Playlist ใหม่ 11 สื่อ จับคู่ชีตกับกลุ่มจอ (VEN, parseVen, venK, VMAP, venScreen) • ออก วันที่เต็ม • BKJ สูตรแถว 10 แบบอื่น • NTW อ่านได้
 *   เวอร์ชัน 4.4.1: ใบเช็ค Central Network ชีตละห้าง (CNM, venScreen M1 / M4 / VDO Wall) • ไฟล์วันเดียวกันของจอชุดเดียวกัน ใช้ฉบับที่ชื่อมีข้อความต่อท้าย (addFiles) • ชีต ### ไม่ขึ้นควรตรวจ
 *   เวอร์ชัน 4.4.2: Siam Paragon in mall ตามตารางรหัสจอ — GlassLift_Jewel = Glass_Lift_GM, M3M5 คอลัมน์ M5 = 55x5 (VMAP, venScreen)
 *   เวอร์ชัน 4.5: สวิตช์ “เพิ่มหนังกันตกหล่นให้เอง” (OP.nostAdd, ps_nost) — layoutChk ลงใต้แถบวันที่เติม, fillWb บอกในควรตรวจ
 *   เวอร์ชัน 4.5.1: อ่าน Playlist เร็วขึ้น — slimXlsx ตัดสูตร (FORMC) และแถว 13+ ของชีตช่วยคำนวณ (HELPSH, ROWC)
 *   เวอร์ชัน 4.6: ผู้ช่วยตัวการ์ตูนหน้าตาใหม่ — รูป 11 ท่า (MQIMG ในสคริปต์แยกของหน้า HTML, MQP, mqPic)
 *   เวอร์ชัน 4.6.1: ผู้ช่วยตัวการ์ตูนชื่อใหม่ “น้องโฟกัส” (เดิมน้องเช็ค)
 *   เวอร์ชัน 4.6.2: น้องโฟกัสพูดลงท้าย “ครับ” (mqKrub ใน mqShow)
 *   เวอร์ชัน 4.7: กันเติมย้อนหลัง (layoutChk back skip, fillWb BKH → ไฟล์เดิม, ขั้นที่ 3 เตือน BK) • Central Network ชีตละห้างไม่เขียน “ออก” (noExit) • ใบเปล่า: วันที่ในแถบมีรูปแบบวันที่ (numFmt 14)
 *   เวอร์ชัน 4.7.1: ใบเปล่าต้นเดือน — แถบวันแรกตามช่วงสูตรนับในหัวชีต (layoutChk hr), แถบสีตามการตั้งค่าทั้งแถว (hdr)
 *   เวอร์ชัน 4.8: ใบเปล่าเดือนใหม่ (blankWb, หน้างานโฟลเดอร์ vBlank) • ฐานข้อมูลจอ (sdbRead / sdbCheck, vSdb, ขั้นที่ 3 + รายงาน) • แถบวันที่: ช่องวันที่ไม่มีรูปแบบวันที่ → numFmt 14 (hdr)
 *   เวอร์ชัน 4.8.1: เพิ่มจอที่ขาดลงใบเปล่า (arrangeWb opt.adds, blankHr, sdbAddPlan / sdbApply, vBlankAdd / vSdbAdd)
 *   เวอร์ชัน 4.9: ปรับหน้าจอ — ขั้นที่ 3 ตั้งค่าเฉพาะไฟล์พับไว้ (CKX) ปุ่มเติมอยู่ล่างจอ (fillgo) คำอธิบายซ่อนได้ (HLP) • ควรตรวจแบ่ง ต้องแก้ / แจ้งให้ทราบ (isMust / isNote) • น้องโฟกัสเล็กลง • ตัวหนังสือเล็กอ่านง่ายขึ้น
 *   เวอร์ชัน 5.0: หน้าตาใหม่รอบ 1 — CSS ชั้น 5.0 (โหมดมืดดำ แสงเรืองม่วง-ฟ้า / โหมดสว่างพาสเทล, ปุ่มไล่สี --grad, ฟอนต์ Space Grotesk + Noto Sans Thai, โลโก้ .logo5) • ไม่แก้ส่วนเติม
 *   เวอร์ชัน 5.1: หน้าตาใหม่รอบ 2 — หน้าหลักใหม่ (h5hero / h5box / h5must / h5log) • คำเตือนขั้นที่ 3 แยกเป็น flAlerts() ใช้ร่วมกับหน้าหลัก • บันทึกการทำงาน logTick() • ค้นหา Ctrl K (FIND / findRes / vFind) • ไม่แก้ส่วนเติม
 *   เวอร์ชัน 5.2: หน้าตาใหม่รอบ 3 — หน้าผลการเติมใหม่ (r5hero / r5rep / r5side) • ต้องแก้เรียงเป็นข้อ (rx5 เปิดไฟล์) • แจ้งให้ทราบแยกประเภท • ไม่แก้ส่วนเติม
 *   เวอร์ชัน 5.3: หน้าตาใหม่รอบ 4 — CSS ชั้น 5.3 (ปุ่มทรงเม็ดยา กล่องลากไฟล์ การ์ดเครื่องมือ สวิตช์ไล่สี) • ไม่แก้ส่วนเติม
 *   เวอร์ชัน 5.3.1: ลากโฟลเดอร์มาวางได้ (walkEntries) • ปุ่มเลือกทั้งโฟลเดอร์ (#pickdir) • ไฟล์ที่เปิดไม่ได้ขึ้นข้อความ • ไม่แก้ส่วนเติม
 *   เวอร์ชัน 5.3.2: แบ่งวันจาก Playlist เพิ่มเติม (pfX) เมื่อไม่มีไฟล์ 6 สื่อหลักและไฟล์ห้าง • กล่องวันบอก “Playlist เพิ่มเติม” • ไม่แก้ส่วนเติม
 *   เวอร์ชัน 5.3.3: Digital MRT / Gateway X / The 20 ตั้งเป็นไม่ได้ส่งทุกวัน (latest) • ไม่แก้ส่วนเติม
 *   เวอร์ชัน 5.4: ย้ายจอตามฐานข้อมูลจอ (sdbMovePlan / sdbMoveApply, arrangeWb opt.dels) ในใบเปล่า • ไม่แก้ส่วนเติม
 *   เวอร์ชัน 5.5: ดาวน์โหลดโครงโฟลเดอร์แยกรูปเป็น .zip (pzPlan / pzZip) • #Fast Ads ทุกจอ • สร้างโฟลเดอร์จอที่ยังไม่มี (picNew) • ไม่แก้ส่วนเติม
 *   เวอร์ชัน 5.5.1: ชื่อโฟลเดอร์จอใน .zip เลือกได้ ตามใบเช็ค / ตามโฟลเดอร์ที่มีอยู่ (pzPlan X, อ่านอย่างเดียว) • ไม่แก้ส่วนเติม
 *   เวอร์ชัน 5.5.2: ใบเปล่าใส่วันที่ 1 ของเดือนใหม่ที่แถบแรก (blankWb d1) • เส้นตารางใบเปล่าเท่ากันทุกแถว • ใบเปล่าที่มีวันที่ 1 ยังเพิ่ม / ย้ายจอได้ • ไม่แก้ส่วนเติม
 *   เวอร์ชัน 5.5.3: ย้ายจอสุดท้ายของชีตได้ (arrangeWb opt.empty, ซ่อนชีตว่าง) • แก้ชีต Analysis ตอนย้าย / เพิ่มจอ (wbPost) • ไม่แก้ส่วนเติม (ยกเว้นไม่เตือนชีตซ่อนที่ไม่มีจอ)
 *   เวอร์ชัน 5.5.4: ย้ายจอได้โดยไม่ต้องมีใบของคนใหม่ (sdbMovePlan out = เอาออกอย่างเดียว) • ชีตที่จอจะหมดแต่ใบนี้ยังขาดจอแพคเดียวกัน เพิ่มจอที่ขาดในรอบเดียวกัน • ไม่แก้ส่วนเติม
 *   เวอร์ชัน 5.5.5: ย้าย / เพิ่มจอในใบเปล่าแบบเก่า (readSheet r10 เฉพาะตอนเพิ่ม / ย้ายตามฐานข้อมูล) • Analysis แบบเก่า (anaGeo ไม่มี TOTAL, แถว % 9/10) • ปุ่มย้ายขึ้นเมื่อมีใบเปล่าอย่างน้อย 1 ไฟล์ • ไม่แก้ส่วนเติม
 *   เวอร์ชัน 5.5.6: จอที่ย้ายเข้า / เพิ่ม ใส่ตามลำดับเลขจอ (arrangeWb opt.ins, Analysis แทรกตามเลขจอ) • ช่วงคะแนนเฉลี่ยครอบแถวจอที่อยู่ติดกัน • บอกจอที่ไม่มีในฐานข้อมูล • ไม่แก้ส่วนเติม
 *   เวอร์ชัน 5.5.7: ตรวจ / ย้าย / เพิ่มจอ Bangkok Jams / Metro LED ตามฐานข้อมูล (sdbK BKJ/METRO, sheetNeeds X, colWb, arrX) • ไม่แก้ส่วนเติม
 *   เวอร์ชัน 5.5.8: เลือกเพิ่ม / ย้าย / เอาออกทีละจอ (SDX, sdbOps) • เอาจอที่ไม่มีในฐานข้อมูลออกได้ • ชีต Bangkok Jams ที่จอจะหมดเติมจอที่ขาดในรอบเดียวกัน • ไม่แก้ส่วนเติม
 *   เวอร์ชัน 5.5.9: คำอธิบายการ์ดตรวจจอเข้าใจง่าย • สร้างชีตที่ใบเช็คไม่มี (cloneSheet: คัดลอกชีตแบบเดียวกันในใบเดียวกัน) • ไม่แก้ส่วนเติม
 *   เวอร์ชัน 5.5.10: ชีตแพค DGT / ID แบบ 1 คอลัมน์ต่อจอ ย้าย / เพิ่มได้ (colWb kind COL) • ไม่แก้ส่วนเติม
 *   เวอร์ชัน 5.5.11: แก้สูตรคะแนน Analysis (#REF! / ชี้ผิดช่อง) อัตโนมัติ • zipTidy (ไฟล์ไม่ต้องซ่อมใน Excel) • unshare สูตรใน colWb / Analysis • ไม่แก้ส่วนเติม
 *   เวอร์ชัน 5.5.12: Playlist Rama9 Connect ตัด BMN_ หน้าชื่อหนัง (parseSect + ชื่อเดิมในใบเช็ค Rama9) • ส่วนเติมแก้เฉพาะชื่อของใบ Rama9
 *   เวอร์ชัน 5.5.13: แถว # ของ Bangkok Jams / Metro อยู่เหนือแถบวันแรก • JUNK: On d-d Mon / แจ้งHOLD • nameHit (จอตั้งชื่อเอง) • เติมครั้งแรกของรอบหลังวันที่ 1 • ส่วนเติมผลชุดทดสอบเดิมเหมือนเดิม
 *   เวอร์ชัน 5.5.14: ตัวเลขวันที่บนแถบสีเข้มเป็นสีขาว • Bravo BKK = ShowDC / Sathorn Saint Louise = PrudentialSathorn • ชื่อจอแถว 10 • ส่วนเติมผลชุดทดสอบเดิมเหมือนเดิม
 *   เวอร์ชัน 5.5.15: Signature Max / Show DC ข้ามแถวที่จำนวนครั้งว่างและไม่มีหมายเหตุ (sigNoCnt) • JUNK: ออนเมื่อ… • ส่วนเติมผลชุดทดสอบเดิมเหมือนเดิม
 *   เวอร์ชัน 5.5.16: “ออกวันที่ N” แบบเดียวกันทุกใบ • ส่วนเติมผลชุดทดสอบเดิมเหมือนเดิม
 *   เวอร์ชัน 5.5.17: จอชื่อเฉพาะ (ไม่มีรหัส DGT) ในชีตแพคที่รหัสจออยู่แถว 10 • ส่วนเติมผลชุดทดสอบเดิมเหมือนเดิม
 *   เวอร์ชัน 5.5.18: ฟอนต์ Calibri ในส่วนรายการทุกใบที่เติม • ไม่มีรายการโฟลเดอร์ในไฟล์ zip • ชุดทดสอบใหม่ (ใบสำรองก่อนเติม 27 ต.ค.) ผลเหมือน 5.5.10
 *   เวอร์ชัน 5.5.19: ช่องวันที่ถ่ายพื้นดำ ตัวเลขขาว (shotOk / SHOTBW) • แก้สีช่องที่ใส่ไว้แล้ว (R.sty)
 *   เวอร์ชัน 5.5.20: จอย่อยในโฟลเดอร์รูป (Pic @ BASE / 1. SCREEN A - B) — picScreens / picPlan / picNew / pzPlan
 *   เวอร์ชัน 5.5.21: ย้ายจอตามฐานข้อมูลให้เองก่อนเติม (autoMv / OP.amv) — ใบเปล่า
 *   เวอร์ชัน 5.5.22: หน้างานโฟลเดอร์และรูป เรียงเป็นกลุ่ม ทุกวัน / ต้นเดือน / ตรวจเป็นครั้งคราว
 *   เวอร์ชัน 5.5.23: ปุ่มแจ้งปัญหา / เสนอแนะ (vFb / FB_URL → apps_script/feedback.gs)
 *   เวอร์ชัน 5.5.24: ย้ายจอกลางเดือนทั้งก้อน (arrangeWb opt.filled + add.hist, autoMv)
 *   เวอร์ชัน 5.5.25: แถว # เหนือแถบแรก (BKJ / Metro) ในโฟลเดอร์แยกรูป • เลขจอ BKJ1_04 / METRO_05 (scrNum)
 *   เวอร์ชัน 5.5.26: หลายวันจากไฟล์ที่ไม่ได้ส่งทุกวัน (pfXL / pfVL)
 *   เวอร์ชัน 5.5.27: ชื่อโฟลเดอร์ BKJ ตามกลุ่มในใบเช็ค (BANGKOK JAM2_R → (R)) (bkjAB / abTag)
 *   เวอร์ชัน 5.5.28: วันที่ Playlist ผิด (sdOf) • ย้าย BKJ / Metro กลางเดือน (xHist) • สร้างใบเปล่าคนใหม่ (sdbNewFile) • หัวตารางแบบเก่า (oldHdrFix)
 *   เวอร์ชัน 5.5.29: สร้างโฟลเดอร์แยกรูปจากใบเปล่า (chkRead blank) • ชื่อจอใบเปล่าแถวเลื่อน (pzScr)
 *   เวอร์ชัน 5.5.30: โฟลเดอร์แยกรูปแพค Digital MRT / The 20 / Air Traveller / Gateway X / Rama 9 (FXP, fxScr, fxIdx)
 *   เวอร์ชัน 5.5.31: แถวหมายเหตุในช่องชื่อหนังของ Playlist ไม่ใส่ บอกใน ต้องแก้ (RMK)
 *   เวอร์ชัน 5.5.32: แถว Playlist ช่องเลื่อน — ช่องสถานะเป็นวันที่ (stDate, r.shf)
 *   เวอร์ชัน 5.5.33: ชื่อหนังมีเลขเกินท้าย “_15s 15” ตัดออก ทั้ง Playlist และใบเช็ค (durTail)
 *   เวอร์ชัน 5.5.34: เตือนแถวหมายเหตุเฉพาะแถวที่จะถูกใส่จริง (ไม่นับ เวลารวม …)
 *   เวอร์ชัน 5.5.35: ปุ่มแจ้งปัญหาส่งแบบฟอร์มในแท็บใหม่ (ที่รับแบบทุกคนในบริษัท)
 *   เวอร์ชัน 5.5.36: ตั้งที่รับฟีดแบ็กของบริษัทในระบบแล้ว (ปุ่มแจ้งปัญหาพร้อมใช้)
 *   เวอร์ชัน 5.5.37: ลิงก์ใช้เวอร์ชันก่อนหน้า (versions/) ท้ายหน้า + แถบบอกเมื่อเปิดเวอร์ชันเก่า
 *   เวอร์ชัน 5.5.38: ปุ่มเปิดหน้า Playlist รายวัน (Apps Script ของบริษัท) ในขั้นใส่ Playlist และหน้าหลัก
 *   เวอร์ชัน 5.5.39: แพค CITY → โฟลเดอร์ “Pic @ City TV” (ชื่อใหม่ใน Gallary)
 *   เวอร์ชัน 5.5.40: ข้อความวันที่ผิดใน Playlist บอกว่าใส่แล้ว / ยังไม่ใส่ ตามจริง
 *   เวอร์ชัน 5.5.41: ปุ่มดึง Playlist วันนี้ (รับไฟล์จากหน้า Playlist รายวันทาง postMessage)
 *   เวอร์ชัน 5.5.42: ไอคอนแท็บ (icons/)
 *   เวอร์ชัน 5.5.43: อ่านวันที่ที่พิมพ์ตกเครื่องหมาย / (เช่น 30/112026) เมื่อได้วันที่จริงแบบเดียว
 *   เวอร์ชัน 5.5.44: ปุ่ม/ข้อความ “เปิด PLAYLIST INBOX” (หน้าดึง Playlist แบบใหม่ใน apps_script/Code.gs)
 *   เวอร์ชัน 5.5.45: ดึง Playlist วันนี้ ได้ Playlist เพิ่มเติมด้วย (ข้อความบอกจำนวนแยก)
 *   เวอร์ชัน 5.5.46: ข้ามไฟล์ที่ไม่ใช่ Excel (PDF ฯลฯ) ตอนลากไฟล์/โฟลเดอร์ ไม่ต้องอ่าน
 *   เวอร์ชัน 5.5.47: Exchange Tower, ไฟล์วันถัดไป, ไฟล์ระหว่างวัน, CTW 360 W98 + NONE
 *   เวอร์ชัน 5.5.48: Emsphere Pylon = Pylon PlanB + Pylon Em
 *   เวอร์ชัน 5.5.49: อ่าน Playlist หลายไฟล์พร้อมกัน
 *   เวอร์ชัน จัดจอเข้าชีตตามแพค อ่านชีตแบบรหัสจอแถว 10 และใบเปล่า
 *   เวอร์ชัน ชีต CITY ใหม่ชื่อ City TV
 *   เวอร์ชัน ย้ายจอ / เพิ่มจอ / แก้สูตร แล้วบันทึกครั้งเดียว
 *   เวอร์ชัน บันทึกไม่ได้ → บอกสาเหตุ เตือนไฟล์ที่เปิดอยู่ใน Excel
 *   เวอร์ชัน ใส่วันที่ถ่าย: ตามวันที่ของไฟล์รูป
 *   เวอร์ชัน 5.5.55: ดึง Playlist หลายวันจาก PLAYLIST INBOX (วันจันทร์ / หลังวันหยุด)
 *   เวอร์ชัน 5.5.56: ข้อความหลังดึง Playlist จาก PLAYLIST INBOX (ต้องมาทุกวัน / ไม่ได้ส่งทุกวัน / ฉบับแก้ไข)
 *   เวอร์ชัน 5.5.57: BKJ2 ชีต RED/BLUE, ข้ามไฟล์ลำดับฉาย (Playlist Planner)
 *   เวอร์ชัน 5.5.58: เตือนเมื่อวันไหนไม่มี Show DC ของวันนั้นตอนเติมหลายวัน
 *   เวอร์ชัน 5.5.59: เช็กลิสต์ Playlist หลายวัน (แถววันที่ในการ์ด เลือกดูทีละวัน สรุปทีละวัน) + ตารางไฟล์ที่ใส่แล้ว แบบ × วัน
 *   เวอร์ชัน 5.5.60: หมายเหตุที่มีชื่อหนังหลายเรื่อง — แต่ละประโยคใช้กับหนังที่เขียนไว้หน้าประโยค
 *   เวอร์ชัน 5.5.61: ใส่ “ออกวันที่” ให้หนังที่หายไปจาก Playlist ของจอนั้น
 *   เวอร์ชัน 5.5.62: บันทึกลงโฟลเดอร์ใบเช็คแบบ 2 ขั้น เมื่อ Chrome ไม่ให้แก้ไฟล์ + รายละเอียดสาเหตุ
 *   เวอร์ชัน 5.5.63: จอ Metro / BKJ ไม่สร้างโฟลเดอร์แถว #
 *   เวอร์ชัน 5.5.64: โฟลเดอร์ # ของ Metro / BKJ — รอบ 1–15 ยังสร้าง
 *   เวอร์ชัน 5.5.65: จอแพค Nation ในฐานข้อมูลจอ = คน … Nation
 *   เวอร์ชัน 5.5.66: ใบเปล่าที่มีแถบวันที่แล้ว อ่านจอได้
 *   เวอร์ชัน 5.5.67: อ่าน Playlist ทีละไฟล์ + เวลาที่เหลือ + ยกเลิก
 *   เวอร์ชัน 5.5.68: เส้นตารางใต้แถบวันที่สุดท้ายไม่หาย
 *   เวอร์ชัน 5.5.69: Signature Max แบ่งช่วงเวลา
 *   เวอร์ชัน 5.5.70: ไฟล์ BKJ2 ลงวันที่ล่วงหน้าไม่ถูกทิ้งเพราะ BKJ1 / วันที่เติมไม่เลื่อนตามไฟล์ล่วงหน้า / หนังขึ้นใหม่ของวันถัดไปยังไม่ใส่
 *   เวอร์ชัน 5.5.71: จอปิดถาวร — ปุ่มที่ข้อความไม่พบจอ / เอาจอออกจากใบเช็คก่อนเติม / ใบเปล่าเดือนใหม่ไม่ใส่
 *   เวอร์ชัน 5.5.72: ปุ่มส่งเข้าใบเช็ค MRT (Google Sheets) ในหน้าผลการเติม
 *   เวอร์ชัน 5.5.73: ใส่วันที่ถ่าย อ่านโฟลเดอร์ MRT ใน Gallary
 *   เวอร์ชัน 5.5.74: ใส่วันที่ถ่าย บอกความคืบหน้าตั้งแต่อ่านโฟลเดอร์
 *   เวอร์ชัน 5.5.75: ใส่วันที่ถ่าย เลือกแบบอัปโหลดโฟลเดอร์ (ไดรฟ์เครือข่าย)
 *   เวอร์ชัน 5.5.76: บอกเหตุเมื่อปุ่มเลือกไฟล์กดไม่ขึ้นเพราะ Chrome ค้างโฟลเดอร์เครือข่าย
 *   เวอร์ชัน 5.5.77: ดึง Playlist วันจันทร์ไม่ถูกตัดที่ 3 นาที + ปุ่มบอกสถานะของ PLAYLIST INBOX
 *   เวอร์ชัน 5.5.78: ใส่งาน Freeze Screen อัตโนมัติ (เอาติ๊กออกได้)
 *   เวอร์ชัน 5.5.79: ชีตที่ไม่ใช่ชีตจอ แจ้งเป็นข้อมูล ไม่ขึ้นต้องแก้
 *   เวอร์ชัน 5.5.80: ออกวันที่ไม่ย้อนก่อนวันที่ยังฉาย + อ่านชื่อไฟล์ On22 Nov 26
 *   เวอร์ชัน 5.5.81: กล่องบอกสถานะตอนกดบันทึก + สาเหตุที่บันทึกไม่ได้
 *   เวอร์ชัน 5.5.82: หน้างานโฟลเดอร์และรูปแบบใหม่ (แถบ 3 ขั้น • วิธีทำ + ภาพตัวอย่าง • การ์ดเครื่องมืออื่น) แค่หน้าตา
 *   เวอร์ชัน 5.5.83: ภาพ “จะได้แบบนี้” ใช้ข้อมูลจริง (โครงโฟลเดอร์ของจอจริง • รูปจริง + แถวจริงในใบเช็ค)
 *   เวอร์ชัน 5.5.84: เครื่องมือสีใบเช็ค — เปลี่ยนชุดสีแถบทุกไฟล์ จดชุดสีในไฟล์ให้การเติม/ใบเปล่าใช้
 *   เวอร์ชัน 5.5.85: หน้ามือถือคนถ่ายรูป — ปุ่มส่งเข้าหน้ามือถือ (phSnap / phCard / PHW)
 *   เวอร์ชัน 5.5.86: แอปในมือถือ (phone/) — โค้ดระบบไม่เปลี่ยน นอกจากเลขเวอร์ชัน
 *   เวอร์ชัน 5.5.87: หน้ามือถือแบบลิงก์อย่างเดียว — โค้ดระบบไม่เปลี่ยน นอกจากเลขเวอร์ชัน
 *   เวอร์ชัน 5.5.88: ขั้นที่ 4 ส่งเข้าหน้ามือถือ (vPh / phSt / phFig) • phSnap มี TYPE จอ และวันที่ออกของหนังที่ถ่ายแล้ว
 *   เวอร์ชัน 5.5.89: หนังที่มาช้าใน Playlist (วันเริ่มสัญญาเป็นวันที่เติมไปแล้ว) ลงใต้แถบวันที่ในชื่อหนัง ไม่ย้อนไปแถบวันเริ่มสัญญา • รายงาน “มาช้า”
 *   เวอร์ชัน 5.5.90: จอใหม่ + ฐานข้อมูลจอของเรา (โยนใบเช็คของคนที่ดูแล ใส่ช่องจอใหม่ในใบที่เติมแล้ว)
 *   เวอร์ชัน 5.5.91: ชื่อสถานที่ของจอ (Playlist / ฐานข้อมูล / ชื่อโฟลเดอร์ / พิมพ์เอง)
 *   เวอร์ชัน 5.5.92: ชื่อจอให้ตรงกับโฟลเดอร์ (สถานที่ + Format)
 *   เวอร์ชัน 5.5.93: จอใหม่ รอรายการหนัง (แจ้งให้ทราบ แทนต้องแก้)
 *   เวอร์ชัน 5.5.94: หน้ามือถือ ดู Playlist ของจอ + อ่านหัวจอทุกแบบใบ
 *   เวอร์ชัน 5.5.95: บันทึกทับไฟล์เดิมไม่ค้าง (เปิดหน้าต่างเลือกโฟลเดอร์แทนกล่องถามสิทธิ์)
 *   เวอร์ชัน 5.5.96: บอกโฟลเดอร์ที่จะบันทึก + เลือกโฟลเดอร์อื่น
 *   เวอร์ชัน 5.5.97: Bangkok Jam หนังที่ Playlist ออนบางจอ
 *   เวอร์ชัน 5.5.98: หน้าตาใหม่แนว ข รอบที่ 1 — หน้าเติมใบเช็ค ผลการเติม ดู Playlist (ดูอย่างเดียว) • ผลการเติมเหมือนเดิม
 *   เวอร์ชัน 5.5.99: แสดง BKJ2-A เป็น BKJ2-R ในผลการเติมและหน้าดู Playlist
 *   เวอร์ชัน 5.6.0: ธีมขาว / น้ำเงินกรม / ฟ้า • หน้าแรกหน้าเดียว (หน้าเริ่มงาน + รวมหน้าจัดการไฟล์ Playlist) • ดูทีละจอเป็นแผงเลื่อน
 *   เวอร์ชัน 5.6.1: น้องโฟกัสท่าดีใจแบบเคลื่อนไหว • ข้อความของน้องโฟกัสเป็นแถบในหน้า ไม่ลอยบัง • ปุ่มเปิด/ปิดผู้ช่วยกลับมา
 *   เวอร์ชัน 5.6.2: หน้าตาแบบผู้ช่วย (ตามภาพตัวอย่าง) หน้าเติมใบเช็ค / โฟลเดอร์และรูป / เครื่องมือ
 *   เวอร์ชัน 5.6.3: ย้ายจอจากใบของคนที่ไม่อยู่ในตารางถ่ายงานแล้วไปใบของคนที่ตารางให้
 *   เวอร์ชัน 5.6.4: แก้ด่วน MRT รายการเดียว + ช่องรวมหัวชีตซ้อน (Repaired)
 *   เวอร์ชัน 5.6.5: ตัวกันไฟล์ Excel ก่อนบันทึก + แถว Analysis เลยขีด + หมายเหตุ ออนแค่
 *   เวอร์ชัน 5.6.6: ใบเปล่า เพิ่มจอไม่ใส่วันที่หลง + สูตรแถบแรก + ล้างวันที่ถ่ายแถว # + แถว Analysis แพคใหม่
 *   เวอร์ชัน 5.6.7: ตรวจสูตร Analysis ที่ชี้ชีตไม่มีจอ
 *   เวอร์ชัน 5.6.8: ลบชีตที่ไม่เหลือจอ • สร้างชีตแพค / Metro LED ให้เอง • ลำดับแพคในชีต Analysis
 * ======================================================================
 */

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
  RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CODEX = /^(DGT[-A-Za-z0-9]*|ID-\d+[A-Za-z0-9-]*)(?![A-Za-z0-9])/i,
  FIRST = 22;
const codeOf = v => {
  const m = cl(v).replace(/^\s+/, '').match(CODEX);
  return m ? m[1].toUpperCase() : '';
};
const cl = v => {
  if (v == null) return '';
  v = String(v).trim();
  return v === '#N/A' || v === '#REF!' || v === '#VALUE!' || v === '0' ? '' : v;
};
const col2n = s => [...s].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
const n2col = n => {
  let s = '';
  while (n) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = (n - r - 1) / 26;
  }
  return s;
};
function mediaOf(t) {
  const n = t.replace(/[^A-Za-z0-9]/g, '').toUpperCase();
  if (n.includes('CITY') || n.includes('CYTY')) return 'CITY';
  if (n.includes('SPARE')) return 'Spare';
  for (const z of ['40', '80']) {
    if (n.includes(z) && n.includes('BLUE')) return z + 'Blue';
    if (n.includes(z) && n.includes('RED')) return z + 'Red';
  }
  return null;
}
/* ชีตสรุป/ชีตว่างของแม่แบบ ไม่ใช่ชีตจอ: ไม่อ่านและไม่เขียนเลย ไม่ว่าจะจัดหน้าแบบไหน (ใบเช็คแต่ละคนจัดชีต Analysis ไม่เหมือนกัน) */
const notChk = sn => {
  const u = String(sn)
    .toUpperCase()
    .replace(/[^A-Z]/g, '');
  return /^X+$/.test(u) || /ANALYS|SUMMARY|DASHBOARD/.test(u) || /^\s*(สรุป|วิเคราะห์|ผลวิเคราะห์)/.test(sn);
};
/* ---------- check sheet xml ---------- */
class Sheet {
  constructor(xml) {
    this.doc = new DOMParser().parseFromString(xml, 'application/xml');
    this.sd = this.doc.getElementsByTagNameNS(NS, 'sheetData')[0];
    this.rows = new Map();
    for (const r of this.sd.children) this.rows.set(+r.getAttribute('r'), r);
  }
  row(n, mk = true) {
    if (this.rows.has(n)) return this.rows.get(n);
    if (!mk) return null;
    const el = this.doc.createElementNS(NS, 'row');
    el.setAttribute('r', n);
    let nxt = null;
    for (const r of this.sd.children) {
      if (+r.getAttribute('r') > n) {
        nxt = r;
        break;
      }
    }
    this.sd.insertBefore(el, nxt);
    this.rows.set(n, el);
    return el;
  }
  cell(col, n, mk = true) {
    const row = this.row(n, mk);
    if (!row) return null;
    row.removeAttribute('spans');
    const ref = col + n,
      cn = col2n(col);
    let nxt = null;
    for (const c of row.children) {
      const cc = col2n(c.getAttribute('r').match(/[A-Z]+/)[0]);
      if (c.getAttribute('r') === ref) return c;
      if (cc > cn) {
        nxt = c;
        break;
      }
    }
    if (!mk) return null;
    const el = this.doc.createElementNS(NS, 'c');
    el.setAttribute('r', ref);
    row.insertBefore(el, nxt);
    return el;
  }
  setText(col, n, t) {
    const c = this.cell(col, n);
    while (c.firstChild) c.removeChild(c.firstChild);
    c.setAttribute('t', 'inlineStr');
    const is = this.doc.createElementNS(NS, 'is'),
      te = this.doc.createElementNS(NS, 't');
    te.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
    te.textContent = t;
    is.appendChild(te);
    c.appendChild(is);
  }
  clear(col, n) {
    const c = this.cell(col, n, false);
    if (!c) return;
    while (c.firstChild) c.removeChild(c.firstChild);
    c.removeAttribute('t');
  }
  getS(col, n) {
    const c = this.cell(col, n, false);
    return c ? c.getAttribute('s') : null;
  }
  take(col, n) {
    const c = this.cell(col, n, false);
    if (
      !c ||
      c.getElementsByTagNameNS(NS, 'f').length ||
      !(c.getElementsByTagNameNS(NS, 'v').length || c.getElementsByTagNameNS(NS, 'is').length)
    )
      return null;
    const k = c.cloneNode(true);
    while (c.firstChild) c.removeChild(c.firstChild);
    c.removeAttribute('t');
    return k;
  }
  give(col, n, k) {
    const c = this.cell(col, n);
    while (c.firstChild) c.removeChild(c.firstChild);
    c.removeAttribute('t');
    if (k.getAttribute('t')) c.setAttribute('t', k.getAttribute('t'));
    if (k.getAttribute('s') != null) c.setAttribute('s', k.getAttribute('s'));
    for (const ch of [...k.childNodes]) c.appendChild(ch.cloneNode(true));
  }
  has(col, n) {
    const c = this.cell(col, n, false);
    return (
      !!c && (c.getElementsByTagNameNS(NS, 'v').length > 0 || c.getElementsByTagNameNS(NS, 'is').length > 0)
    );
  }
  setS(col, n, s) {
    const c = this.cell(col, n);
    if (s == null) s = this.defS(col, n);
    if (s != null) c.setAttribute('s', s);
    else c.removeAttribute('s');
  }
  defS(col, n) {
    const R = this.row(n, false);
    if (R && R.getAttribute('customFormat') === '1' && R.getAttribute('s') != null)
      return R.getAttribute('s');
    if (!this._cs) {
      this._cs = [];
      for (const e of this.doc.getElementsByTagNameNS(NS, 'col')) {
        const st = e.getAttribute('style');
        if (st == null || st === '0') continue;
        for (let i = +e.getAttribute('min'); i <= +e.getAttribute('max'); i++) this._cs[i] = st;
      }
    }
    const v = this._cs[col2n(col)];
    return v == null ? null : v;
  } /* 5.5.68: ช่องว่างที่ไม่มีแบบของตัวเอง ใช้แบบของคอลัมน์ / แถว (เหมือนที่ Excel แสดงก่อนเติม) — กันเส้นตารางใต้แถบวันที่สุดท้ายหาย เมื่อชีตตีเส้นตารางไว้ที่ทั้งคอลัมน์ */
  setNum(col, n, v) {
    const c = this.cell(col, n);
    while (c.firstChild) c.removeChild(c.firstChild);
    c.removeAttribute('t');
    const e = this.doc.createElementNS(NS, 'v');
    e.textContent = String(v);
    c.appendChild(e);
  }
  setF(col, n, f, v) {
    const c = this.cell(col, n);
    while (c.firstChild) c.removeChild(c.firstChild);
    c.removeAttribute('t');
    const e = this.doc.createElementNS(NS, 'f');
    e.textContent = f;
    c.appendChild(e);
    if (v != null) {
      const x = this.doc.createElementNS(NS, 'v');
      x.textContent = String(v);
      c.appendChild(x);
    }
  }
  numRow(col, a, b) {
    for (let r = a; r <= b; r++) {
      const c = this.cell(col, r, false);
      if (
        c &&
        !c.getAttribute('t') &&
        c.getElementsByTagNameNS(NS, 'v').length &&
        !c.getElementsByTagNameNS(NS, 'f').length
      )
        return r;
    }
    return 0;
  }
  xml() {
    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      new XMLSerializer().serializeToString(this.doc.documentElement)
    );
  }
}
const nrm = t =>
  String(t == null ? '' : t)
    .replace(/[^A-Za-z0-9\u0E00-\u0E7F]/g, '')
    .toUpperCase();
function namedScreen(label, code, sn) {
  if (/^BASE$/.test(nrm(sn || ''))) {
    const h = DB.filter(s => !/^(40|80)/.test(s.m) && /BASE/.test(nrm(s.c + ' ' + s.n)));
    return h.length === 1 ? h[0] : h.find(s => nrm(s.c) === 'BASE') || null;
  }
  const n = nrm(label + code),
    by = nm => DB.find(s => (s.m === 'Signature Max' || s.m === 'Show DC / Prudential') && s.c === nm);
  if (/BIGY/.test(n)) return by('The Big Y');
  if (/SOBANGKOK|SOBKK/.test(n)) return by('So BKK -H-V-');
  if (/TWINTUBE|TWT/.test(n)) return by('Twin Tube');
  if (/PLOENCHIT/.test(n)) return by('Ploenchit Interchange');
  if (/NARONG/.test(n)) return by('At Narong Interchange');
  if (/AIRTRAVELL/.test(n)) return by('Air Traveller Gateway');
  if (/BRAVO/.test(n)) return by('ShowDC');
  if (/SATHORN|SAINTLOUIS|STLOUIS/.test(n)) return by('PrudentialSathorn');
  /* 5.5.14 */ if (/SHOWDC/.test(n)) return by('ShowDC');
  if (/PRUDENTIAL/.test(n)) return by('PrudentialSathorn');
  if (/DUSITCENTRAL/.test(n)) return by('Dusit Central Park');
  if (/EXCHANGETOWER/.test(n))
    return by(
      /SM.*2|2.*SM/.test(n)
        ? 'Exchange Tower (SM) 2'
        : /SM/.test(n)
          ? 'Exchange Tower (SM)'
          : 'Exchange Tower',
    );
  const L = nrm(label);
  if (L.length >= 4) {
    const h = DB.filter(
      s =>
        (s.m === 'Signature Max' || s.m === 'Show DC / Prudential') &&
        (nrm(s.c).includes(L) || L.includes(nrm(s.c))),
    );
    if (h.length === 1) return h[0];
  }
  return null;
}
const jamList = (s, o) =>
  listOf(s, o).filter(a => !/^BJ\d*_\d+_/i.test(a) && !/weather/i.test(a) && !/^เวลารวม|^รวมทุกแพค/.test(a));
/* ---------- แบบใบเช็คที่ทำด้วยมือ: # ก่อน → A-Z, แยกตามวันเริ่ม, ออกวันที่ ---------- */
const SCR = new Map(),
  MON = { jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5, jul: 6, aug: 7, sep: 8, oct: 9, nov: 10, dec: 11 };
/* 5.5.43: วันที่ที่พิมพ์ตกเครื่องหมาย / (เช่น “30/112026” “02/92026” “2710/2026”) — อ่านได้ถ้าได้วันที่จริงแบบเดียว ปี 2020–2099 (หรือ พ.ศ.) • บอกใน “ข้อมูล” */
function dTypo(t) {
  const x = String(t == null ? '' : t).trim(),
    ok = (d, m, y) => {
      if (y > 2400) y -= 543;
      if (y < 2020 || y > 2099 || m < 1 || m > 12 || d < 1) return null;
      const D = new Date(Date.UTC(y, m - 1, d));
      return D.getUTCDate() === d ? D : null;
    };
  let q = x.match(/^(\d{1,2})[-\/.](\d{1,2})(\d{4})$/);
  if (q) return ok(+q[1], +q[2], +q[3]);
  q = x.match(/^(\d{3,4})[-\/.](\d{4})$/);
  if (q) {
    const a = q[1],
      L = [
        ok(+a.slice(0, 2), +a.slice(2), +q[2]),
        a.length === 3 ? ok(+a.slice(0, 1), +a.slice(1), +q[2]) : null,
      ].filter(Boolean);
    return L.length === 1 ? L[0] : null;
  }
  return null;
}
function parseD(t) {
  return parseD0(t) || (t ? dTypo(t) : null);
}
function parseD0(t) {
  if (!t) return null;
  {
    const x = String(t).trim();
    let q = x.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
    if (q) return new Date(Date.UTC(+q[1], +q[2] - 1, +q[3]));
    q = x.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{2,4})$/);
    if (q) {
      let y = +q[3];
      if (y < 100) y += 2000;
      if (y > 2400) y -= 543;
      if (+q[2] >= 1 && +q[2] <= 12) return new Date(Date.UTC(y, +q[2] - 1, +q[1]));
    }
  }
  const m = String(t)
    .trim()
    .match(/^(\d{1,2})[-\/ ]([A-Za-z]{3})[A-Za-z]*[-\/ ](\d{2,4})$/);
  if (!m || !(m[2].toLowerCase() in MON)) return null;
  let y = +m[3];
  if (y < 100) y += 2000;
  if (y > 2400) y -= 543;
  return new Date(Date.UTC(y, MON[m[2].toLowerCase()], +m[1]));
}
const serial = d => Math.round((d - Date.UTC(1899, 11, 30)) / 864e5),
  addD = (d, n) => new Date(d.getTime() + n * 864e5);
const JUNK =
    /^(เวลา|รวม|หนังโฆษณา|Version$)|^\d+(\.\d+)?$|^Programm?atic|^ไม่มีไฟล์|เมื่อมีไฟล์|^เริ่มออน|^รอ\s*Memo|^Content\s.*นาที|^On\s*\d{1,2}(?:\s*[-–]\s*\d{1,2})?\s*[A-Za-z]{3}|^แจ้ง\s*HOLD|^HOLD$|^รอ\s*ไฟล์|^ออน(?:แอร์)?\s*เมื่อ/i,
  MTP = /^(Traffic MTP|PLACE MTP|ETA MTP|EDA)\s*$/i,
  FASTN = /(^|[^a-z])Fast[\s_-]*Ads?/i; /* FastAd4-3_V2, #FAST_ADS: ไม่ใช่หนังโฆษณา ไม่ลงใบเช็ค */
/* เรียงแบบ Excel (A→Z): ไม่สนตัวพิมพ์, ข้าม - และ ', เครื่องหมายอื่น < ตัวเลข < A-Z < ภาษาไทย */
const xk = s => {
  s = s.toLowerCase().replace(/[-']/g, '');
  let k = '';
  for (const ch of s) {
    const c = ch.codePointAt(0),
      r = /[0-9]/.test(ch) ? 1 : /[a-z]/.test(ch) ? 2 : /\p{L}/u.test(ch) ? 3 : 0;
    k += String.fromCharCode(48 + r) + String.fromCharCode(c < 0xffff ? c : 0xffff);
  }
  return k;
};
const cmpN = (a, b) => {
  const x = xk(a),
    y = xk(b);
  return x < y ? -1 : x > y ? 1 : a < b ? -1 : a > b ? 1 : 0;
};
/* วันที่ทำงาน = วันของ Playlist: จากชื่อไฟล์ (…แยกจอ_DD_…, …_1-10-26) หรือที่พิมพ์เอง */
let PLD = null,
  PLM = {},
  PLX = [],
  PLI = [];
let PFS = [],
  PSEQ = 0,
  PDC =
    null; /* 4.3: Playlist ทุกไฟล์ที่ใส่ไว้ {f,p,d,I,q} แยกวันได้ → เติมหลายวันต่อกัน */ /* PLI: ด่านตรวจ Playlist {f,lv:'stop'|'info',t} */ /* PLM: สื่อ → {f:ชื่อไฟล์, d:วันที่} • PLX: ไฟล์ที่อ่านไม่ได้ */
const THM = {
  'ม.ค.': 0,
  'ก.พ.': 1,
  'มี.ค.': 2,
  'เม.ย.': 3,
  'พ.ค.': 4,
  'มิ.ย.': 5,
  'ก.ค.': 6,
  'ส.ค.': 7,
  'ก.ย.': 8,
  'ต.ค.': 9,
  'พ.ย.': 10,
  'ธ.ค.': 11,
};
const yy = y => {
  y = +y;
  if (y < 100) y += y >= 60 ? 2500 : 2000;
  if (y > 2400) y -= 543;
  return y;
};
/* วันที่ที่เขียนไว้ชัดในชื่อไฟล์ เช่น 2-10-26, 02.10.2026, 2 ต.ค. 69, 2Oct26 */
function fullNameDate(n) {
  const d0 = fullNameDate0(n);
  if (d0) return d0;
  const q = String(n).match(/(?:^|[^\d])(20\d{2})(\d{2})(\d{2})(?!\d)/);
  return q && +q[2] >= 1 && +q[2] <= 12 && +q[3] >= 1 && +q[3] <= 31
    ? new Date(Date.UTC(+q[1], +q[2] - 1, +q[3]))
    : null;
}
function fullNameDate0(n) {
  n = String(n).replace(/\.xls[xm]?$/i, '');
  const now = new Date().getFullYear();
  let m = n.match(/(?:^|[^\d])(\d{4})[-_. ](\d{1,2})[-_. ](\d{1,2})(?!\d)/);
  if (m) {
    const y = yy(m[1]),
      mo = +m[2] - 1,
      d = +m[3];
    if (mo >= 0 && mo < 12 && d >= 1 && d <= 31) return new Date(Date.UTC(y, mo, d));
  }
  m = n.match(
    /(?:^|[^\d])(\d{4})[-_. ]?(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*[-_. ]?(\d{1,2})(?!\d)/i,
  );
  if (m) return new Date(Date.UTC(yy(m[1]), MON[m[2].toLowerCase()], +m[3]));
  m = n.match(/(?:^|[^\d])(\d{1,2})[-_.](\d{1,2})[-_.](\d{2,4})(?!\d)/);
  if (m) {
    const mo = +m[2] - 1,
      d = +m[1];
    if (mo >= 0 && mo < 12 && d >= 1 && d <= 31) return new Date(Date.UTC(yy(m[3]), mo, d));
  }
  m = n
    .replace(/\s+/g, '')
    .match(
      /(\d{1,2})(ม\.?ค\.?|ก\.?พ\.?|มี\.?ค\.?|เม\.?ย\.?|พ\.?ค\.?|มิ\.?ย\.?|ก\.?ค\.?|ส\.?ค\.?|ก\.?ย\.?|ต\.?ค\.?|พ\.?ย\.?|ธ\.?ค\.?)(\d{2,4})?/,
    );
  if (m) {
    const k = Object.keys(THM).find(x => x.replace(/\./g, '') === m[2].replace(/\./g, ''));
    if (k) return new Date(Date.UTC(m[3] ? yy(m[3]) : now, THM[k], +m[1]));
  }
  m = n.match(
    /(?:^|[^A-Za-z\d])(?:On\s*)?(\d{1,2})[-_ ]?(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*[-_ ]?(\d{2,4})?(?![A-Za-z])/i,
  ); /* 5.5.80: “…Dusit  On22 Nov 26” (ไม่มีวรรคหลัง On) เดิมอ่านไม่ออก → ไปใช้วันเริ่มล่าสุดในไฟล์ (21) ผิดวัน */
  if (m) return new Date(Date.UTC(m[3] ? yy(m[3]) : now, MON[m[2].toLowerCase()], +m[1]));
  return null;
}
const today0 = () => {
  const n = new Date();
  return Date.UTC(n.getFullYear(), n.getMonth(), n.getDate());
};
/* วันที่จากข้อมูลในไฟล์: วันเริ่มล่าสุดของหนังที่ออนอยู่ (ไม่เกินวันนี้) */
function dataDate(p) {
  let b = 0;
  const cap = today0();
  for (const s of p)
    for (const r of s.rows) {
      if (r.off || !r.ad || JUNK.test(r.ad.trim()) || /เมื่อมีไฟล์/.test(r.ad)) continue;
      const d = parseD(r.s);
      if (d && +d <= cap && +d > b) b = +d;
    }
  return b ? new Date(b) : null;
}
function nameDate(n, ref) {
  const d = fullNameDate(n);
  if (d) return d;
  const m = String(n).match(/แยกจอ_?(\d{1,2})_/);
  if (m && ref && +m[1] >= 1 && +m[1] <= 31)
    return new Date(Date.UTC(ref.getUTCFullYear(), ref.getUTCMonth(), +m[1]));
  return null;
}
const plDate = () => {
  const W = plWork();
  let b = 0,
    a = 0;
  for (const s of DB) {
    if (s.pd > a) a = s.pd;
    if (!KINDS.some(K => K.latest && K.has(s)) && s.pd > b && !(W && s.pd > W)) b = s.pd;
  }
  b = b || a;
  return b ? new Date(b) : null;
}; /* 5.5.70: ไฟล์ที่ลงวันที่ล่วงหน้า (เช่น BKJ2 ลงวันพรุ่งนี้) ที่ใช้แทนเพราะไม่มีไฟล์ของวันที่เติม ไม่เลื่อนวันที่เติม */ /* Show DC / LA PlanB ไม่ได้ส่งทุกวัน (อาจเป็นฉบับเก่าหรือของรอบถัดไป) จึงไม่ใช้กำหนดวันทำงาน */
const workDate = () => parseD(OP.base) || PLD || autoBase();
/* 4.3: เติมหลายวันต่อกัน — วันทำงาน = วันที่มีไฟล์ สรุปรายการหนังแยกจอ (6 แพค) • ไฟล์แบบอื่น (Show DC, Metro LED, BKJ …) อยู่กับวันแรกที่ไม่ก่อนวันของไฟล์ (ไม่มี → วันล่าสุด)
   แต่ละวันใช้ไฟล์ของวันนั้น แบบที่วันนั้นไม่มี ใช้ของวันก่อนหน้าทั้งแบบ — ถ้าทุกวันมีครบ ผลเหมือนเติมทีละวัน */
const pfG = e => e.d > 0 && e.p.some(s => KINDS.some(K => K.g && K.has(s))),
  pfV = e => e.d > 0 && e.p.some(s => KINDS.some(K => K.day && K.has(s))),
  pfX = e =>
    e.d > 0 &&
    e.p.some(s =>
      KINDS.some(K => K.x && !K.v && !K.latest && K.has(s)),
    ); /* 5.3.2: Playlist เพิ่มเติม (CCTV / MRT) */
/* 5.5.26: ใส่แต่ Playlist ที่ไม่ได้ส่งทุกวัน (Digital MRT / Gateway X / The 20 / LA PlanB หรือห้างที่ไม่ได้ส่งทุกวัน) หลายวัน → วันที่ของไฟล์พวกนี้เป็นวันที่เติม (เดิมไม่นับ เลยเติมแค่วันล่าสุด) */
const pfXL = e => e.d > 0 && e.p.some(s => KINDS.some(K => K.x && !K.v && !K.n && K.has(s))),
  pfVL = e => e.d > 0 && e.p.some(s => KINDS.some(K => K.v && K.has(s)));
const pfPut = (db, p) => {
  if (p.every(x => x.rep === 'screen')) {
    const ks = new Set(p.map(x => x.m + '|' + x.c));
    db = db.filter(x => !ks.has(x.m + '|' + x.c));
  } else {
    const ms = new Set(p.map(x => x.m));
    db = db.filter(x => !ms.has(x.m));
  }
  return db.concat(p);
};
const plFull = () => {
  const vd = !PFS.some(pfG),
    xm = vd && !PFS.some(pfV),
    xl = xm && !PFS.some(pfX),
    vl = xl && !PFS.some(pfXL);
  return { vd, xm, xl, vl, F: !vd ? pfG : !xm ? pfV : !xl ? pfX : !vl ? pfXL : pfVL };
};
/* 5.5.47: ไฟล์ของวันหลังวันที่เติมวันสุดท้าย (เช่น Parc Paragon “02 November” ปนมากับไฟล์วันที่ 1) ไม่ใช้ ถ้ามีไฟล์จอชุดเดียวกันของวันนั้นแล้ว — ฉบับวันถัดไปลงถอดเรื่องที่ยังออนวันนี้ไว้ */
const plWork = () => {
  const F = plFull().F,
    ds = PFS.filter(F)
      .map(e => e.d)
      .filter(d => d > 0);
  return ds.length ? Math.max(...ds) : 0;
};
/* 5.5.70: เทียบจอชุดเดียวกันทีละจอสำหรับไฟล์ที่แยกจอ (เช่น BKJ1 กับ BKJ2 ชื่อสื่อเดียวกัน “Bangkok Jams” แต่คนละไฟล์คนละจอ) — เดิมเทียบแค่ชื่อสื่อ ไฟล์ BKJ2 ของวันถัดไปจึงถูกทิ้ง เพราะมี BKJ1 ของวันที่เติม */
const plSame = (a, b) => a.m === b.m && (a.rep !== 'screen' || b.rep !== 'screen' || a.c === b.c);
function plLater(W) {
  const sk = new Set();
  if (!W) return sk;
  for (const e of PFS) {
    if (!(e.d > W)) continue;
    if (PFS.some(o => o !== e && o.d === W && o.p.some(s => e.p.some(t => plSame(s, t))))) sk.add(e);
  }
  return sk;
}
const plLaterMsg = (sk, W) =>
  [...sk].map(e => ({
    f: e.f,
    lv: 'info',
    t: `เป็นไฟล์ของวันที่ ${thd(new Date(e.d))} ซึ่งเลยวันที่เติม (${thd(new Date(W))}) — ระบบใช้ไฟล์ของวันที่ ${new Date(W).getUTCDate()} ของจอชุดเดียวกันแทน • เก็บไฟล์นี้ไว้ใช้ตอนเติมวันที่ ${new Date(e.d).getUTCDate()}`,
  }));
const plAheadMsg = (sk, W) =>
  W
    ? PFS.filter(
        e => e.d > W && !sk.has(e) && DB.some(s => s.pf === e.f && !KINDS.some(K => K.latest && K.has(s))),
      ).map(e => ({
        f: e.f,
        lv: 'info',
        ahead: 1,
        t: `เป็นไฟล์ของวันที่ ${thd(new Date(e.d))} ซึ่งเลยวันที่เติม (${thd(new Date(W))}) แต่ไม่มีไฟล์ของวันที่ ${new Date(W).getUTCDate()} ของจอชุดนี้ — ระบบใช้ไฟล์นี้เติมวันที่ ${new Date(W).getUTCDate()} ไปก่อน หนังที่เริ่มหลังวันที่ ${new Date(W).getUTCDate()} ยังไม่ใส่ • ถ้ามีไฟล์ของวันที่ ${new Date(W).getUTCDate()} ใส่เพิ่มได้ ระบบจะใช้ไฟล์นั้นแทน`,
      }))
    : []; /* 5.5.70 */
function plFix() {
  const W = plWork(),
    sk = plLater(W);
  PLI = PLI.filter(x => !x.ahead);
  if (!sk.size) {
    PLI = PLI.concat(plAheadMsg(sk, W));
    return;
  }
  const bad = new Set([...sk].map(e => e.f)),
    ms = new Set(DB.filter(s => bad.has(s.pf)).map(s => s.m));
  if (ms.size) {
    let db = DB.filter(s => !bad.has(s.pf));
    for (const e of [...PFS].filter(e => !sk.has(e)).sort((a, b) => a.d - b.d || a.q - b.q)) {
      const p = e.p.filter(s => ms.has(s.m));
      if (p.length) db = pfPut(db, p);
    }
    DB = db;
    PLD = plDate();
  }
  PLI = PLI.filter(x => !bad.has(x.f)).concat(plLaterMsg(sk, W), plAheadMsg(sk, W));
}
function plDays() {
  const sig = PFS.map(e => e.q).join(',');
  if (PDC && PDC.sig === sig) return PDC.G;
  let G = null;
  const { vd, xm, xl, vl, F: pfFull } = plFull(),
    ds = [...new Set(PFS.filter(pfFull).map(e => e.d))].sort((a, b) => a - b);
  if (ds.length > 1) {
    G = ds.map(d => ({ d, E: [] }));
    G.v = (vd && !xm) || vl;
    G.x = xm && !vl;
    G.xl = xl && !vl;
    G.vl = vl;
    const sk = plLater(ds[ds.length - 1]);
    for (const e of PFS) {
      if (sk.has(e)) continue;
      let i = pfFull(e) ? ds.indexOf(e.d) : e.d > 0 ? ds.findIndex(d => d >= e.d) : -1;
      if (i < 0) i = ds.length - 1;
      G[i].E.push(e);
    }
    let db = [];
    for (const g of G) {
      g.E.sort((a, b) => a.d - b.d || a.q - b.q);
      const ks = new Set(g.E.flatMap(e => e.p.map(kindOfS)));
      db = db.filter(s => !ks.has(kindOfS(s)));
      for (const e of g.E) db = pfPut(db, e.p);
      g.db = db;
    }
  }
  PDC = { sig, G };
  return G;
}
function plSync() {
  const G = plDays(),
    W = G ? G[G.length - 1].d : plWork(),
    sk = plLater(W);
  if (G) DB = G[G.length - 1].db;
  else {
    let db = [];
    for (const e of [...PFS].filter(e => !sk.has(e)).sort((a, b) => a.d - b.d || a.q - b.q))
      db = pfPut(db, e.p);
    DB = db;
  }
  PLD = plDate();
  const live = new Set([...DB.map(s => s.pf), ...(G ? PFS.map(e => e.f) : [])]);
  PLI = PFS.flatMap(e => e.I || [])
    .filter(x => live.has(x.f) && !(sk.size && [...sk].some(e => e.f === x.f)))
    .concat(plLaterMsg(sk, W), plAheadMsg(sk, W));
}
const THW = ['อา.', 'จ.', 'อ.', 'พ.', 'พฤ.', 'ศ.', 'ส.'];
const rngTxt = G => {
  const a = new Date(G[0].d),
    b = new Date(G[G.length - 1].d);
  return a.getUTCMonth() === b.getUTCMonth() && a.getUTCFullYear() === b.getUTCFullYear()
    ? `${a.getUTCDate()}–${thd(b)}`
    : `${thdS(a)} – ${thd(b)}`;
};
/* 4.3: วันที่เติมล่าสุดของใบเช็คแต่ละชื่อ (จำไว้ในเครื่องนี้ ตอนบันทึก / ดาวน์โหลด) → เตือนถ้าข้ามวัน */
const thruAll = () => {
  try {
    const o = JSON.parse(store.get('ps_thru') || '{}');
    return o && typeof o === 'object' ? o : {};
  } catch (_) {
    return {};
  }
};
const thruSet = (res, W) => {
  try {
    const o = thruAll();
    for (const r of res) if (r && r.blob) o[r.name] = +(r.thru || W);
    const k = Object.keys(o);
    if (k.length > 300) for (const x of k.slice(0, k.length - 300)) delete o[x];
    store.set('ps_thru', JSON.stringify(o));
  } catch (_) {}
};
function autoBase() {
  const c = new Map();
  for (const s of DB)
    for (const r of s.rows)
      if (!r.off && isNew(r)) {
        const d = parseD(r.s);
        if (d) c.set(+d, (c.get(+d) || 0) + 1);
      }
  let best = 0,
    bn = 0;
  for (const [k, v] of c)
    if (v > bn) {
      bn = v;
      best = k;
    }
  return best ? new Date(best) : null;
}
/* 5.5.28: วันเริ่มออนแอร์อยู่หลังวันสิ้นสุด (Playlist พิมพ์ผิด เช่น เริ่ม 30/11 สิ้นสุด 1/11) → ใช้วันที่ในชื่อหนัง (…_30Oct26_…) ถ้าไม่เกินวันสิ้นสุด • บอกใน “ต้องแก้” ทุกครั้ง */
const adDate = a => {
    const m = String(a).match(
      /(?:^|[^A-Za-z\d])(\d{1,2})[-_ ]?(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*[-_ ]?(\d{2}|\d{4})(?![A-Za-z\d])/i,
    );
    return m && +m[1] >= 1 && +m[1] <= 31 ? Date.UTC(yy(m[3]), MON[m[2].toLowerCase()], +m[1]) : 0;
  },
  sdOf = r => {
    const sd = parseD(r.s),
      ed = parseD(r.e);
    if (!sd || !ed || +sd <= +ed) return { sd, ed };
    const nd = adDate(r.ad),
      ok = nd && nd <= +ed;
    return { sd: ok ? new Date(nd) : sd, ed, bd: { s: sd, e: ed, nd: ok ? nd : 0 } };
  };
/* 5.5.31: ช่องชื่อหนังใน Playlist เป็นหมายเหตุ (เช่น “ให้ขึ้นสื่อทั้งหมดวันที่ 4 Nov’26 ทบสปอต”) — ภาษาไทย มีเว้นวรรค ไม่มี _ (ชื่อหนังจริงมี _ ทุกเรื่อง) → ไม่ใส่ บอกใน “ต้องแก้” */
const RMK = v => {
  const t = String(v == null ? '' : v).trim();
  return !!t && !t.includes('_') && !/^#/.test(t) && /[\u0E00-\u0E7F]/.test(t) && /\s/.test(t);
};
function chkRows(scr, o, kind) {
  let L = scr.rows.filter(r => o.off || !r.off);
  if (o.newOnly) L = L.filter(isNew);
  const stl = !!(o.W && scr.pd && +scr.pd < +o.W && KINDS.some(K => K.v && K.has(scr))); /* 4.4 */
  const RM =
    new Set(); /* 5.5.34: แถวหมายเหตุที่ระบบตัดออกจริง (แถวที่กฎอื่นตัดอยู่แล้ว เช่น “เวลารวม 00:30:00” จำนวนครั้ง 0 ไม่นับ) */
  const OUT = L.filter(
    r =>
      r.ad &&
      !JUNK.test(r.ad.trim()) &&
      r.ad !== scr.c &&
      !FASTN.test(r.ad) &&
      !skipRow(scr, r) &&
      !(SIGAL[scr.c] && r.cnt == null && /^Content/i.test(r.ty || '')) &&
      !(kind === 'jam' && (/^BJ\d*_\d+_/i.test(r.ad) || /weather/i.test(r.ad))) &&
      !(kind === 'jam' && o.nums && o.nums.size && r.scrs && !r.scrs.some(x => o.nums.has(x))) &&
      !(RMK(r.ad) && (r.off || RM.add(String(r.ad).trim()))),
  ).map(r => ({
    ...(r.scrs ? { scrs: r.scrs } : {}),
    ad: (kind === 'jam' ? r.ad.replace(/^BKJ[12]?_/i, '') : r.ad).replace(
      /\s*\((?:O\/A|ออน)[^)]*\)\s*$/i,
      '',
    ),
    hash: /^Content/i.test(r.ty || ''),
    sp: kind === 'metro' && MTP.test(r.ad.trim()),
    ...sdOf(r),
    st: stl && /ขึ้นใหม่|สัญญาใหม่/.test(r.st || '') ? 'ฉบับก่อนหน้า' : r.st || '',
    off: r.off,
    shf: r.shf ? 1 : 0,
    note: r.note || '',
    loc: r.loc || '',
    frz: isFrz(r) ? 1 : 0,
  }));
  OUT.rmk = [...RM];
  return OUT;
}
function mkStyles(doc) {
  const g = n => doc.getElementsByTagNameNS(NS, n)[0],
    cache = {},
    XS = new XMLSerializer(),
    ser = e => XS.serializeToString(e);
  const addU = (par, el) => {
    const t = ser(el),
      ch = par.children;
    for (let i = 0; i < ch.length; i++) if (ser(ch[i]) === t) return i;
    par.appendChild(el);
    par.setAttribute('count', ch.length);
    return ch.length - 1;
  };
  return {
    doc,
    fillOf(st) {
      const xf = g('cellXfs').children[+st || 0];
      if (!xf) return '';
      const fl = g('fills').children[+xf.getAttribute('fillId') || 0];
      const fg = fl && fl.getElementsByTagNameNS(NS, 'fgColor')[0];
      return fg ? (fg.getAttribute('rgb') || '').toUpperCase() : '';
    },
    hasBorder(st) {
      const xf = g('cellXfs').children[+st || 0];
      if (!xf) return false;
      const bo = g('borders').children[+xf.getAttribute('borderId') || 0];
      return !!bo && [...bo.children].some(e => e.getAttribute('style'));
    },
    derive(base, key, opt) {
      const k = base + '|' + key;
      if (k in cache) return cache[k];
      const xfs = g('cellXfs'),
        xf = xfs.children[+base || 0].cloneNode(true);
      if (opt.fill) {
        const fl = g('fills'),
          f = doc.createElementNS(NS, 'fill'),
          pf = doc.createElementNS(NS, 'patternFill');
        pf.setAttribute('patternType', 'solid');
        const fg = doc.createElementNS(NS, 'fgColor');
        fg.setAttribute('rgb', opt.fill);
        const bg = doc.createElementNS(NS, 'bgColor');
        bg.setAttribute('indexed', '64');
        pf.appendChild(fg);
        pf.appendChild(bg);
        f.appendChild(pf);
        xf.setAttribute('fillId', addU(fl, f));
        xf.setAttribute('applyFill', '1');
      }
      if (opt.color) {
        const fo = g('fonts'),
          bf = fo.children[+xf.getAttribute('fontId') || 0].cloneNode(true);
        for (const c of [...bf.getElementsByTagNameNS(NS, 'color')]) bf.removeChild(c);
        const c = doc.createElementNS(NS, 'color');
        c.setAttribute('rgb', opt.color);
        const sz = bf.getElementsByTagNameNS(NS, 'sz')[0];
        if (sz) bf.insertBefore(c, sz.nextSibling);
        else bf.appendChild(c);
        xf.setAttribute('fontId', addU(fo, bf));
        xf.setAttribute('applyFont', '1');
      }
      if (opt.border) {
        const bs = g('borders'),
          bo = doc.createElementNS(NS, 'border');
        for (const k of ['left', 'right', 'top', 'bottom']) {
          const e = doc.createElementNS(NS, k);
          e.setAttribute('style', 'thin');
          const co = doc.createElementNS(NS, 'color');
          co.setAttribute('indexed', '64');
          e.appendChild(co);
          bo.appendChild(e);
        }
        bo.appendChild(doc.createElementNS(NS, 'diagonal'));
        xf.setAttribute('borderId', addU(bs, bo));
        xf.setAttribute('applyBorder', '1');
      }
      if (opt.numFmt != null) {
        xf.setAttribute('numFmtId', String(opt.numFmt));
        xf.setAttribute('applyNumberFormat', '1');
      } /* 4.7 */
      if (opt.nofill) {
        xf.setAttribute('fillId', '0');
        xf.removeAttribute('applyFill');
      } /* 5.5.13 */
      if (opt.fontName) {
        const fo = g('fonts'),
          bf = fo.children[+xf.getAttribute('fontId') || 0].cloneNode(true);
        let nm = bf.getElementsByTagNameNS(NS, 'name')[0];
        if (!nm) {
          nm = doc.createElementNS(NS, 'name');
          bf.insertBefore(
            nm,
            bf.getElementsByTagNameNS(NS, 'family')[0] ||
              bf.getElementsByTagNameNS(NS, 'charset')[0] ||
              bf.getElementsByTagNameNS(NS, 'scheme')[0] ||
              null,
          );
        }
        nm.setAttribute('val', opt.fontName);
        for (const e of [
          ...bf.getElementsByTagNameNS(NS, 'scheme'),
          ...bf.getElementsByTagNameNS(NS, 'charset'),
        ])
          bf.removeChild(e);
        const fam = bf.getElementsByTagNameNS(NS, 'family')[0];
        if (fam) fam.setAttribute('val', '2');
        xf.setAttribute('fontId', addU(fo, bf));
        xf.setAttribute('applyFont', '1');
      } /* 5.5.18 */
      if (opt.center) {
        let al = xf.getElementsByTagNameNS(NS, 'alignment')[0];
        if (!al) {
          al = doc.createElementNS(NS, 'alignment');
          xf.appendChild(al);
        }
        al.setAttribute('horizontal', 'center');
        xf.setAttribute('applyAlignment', '1');
      } /* 5.5.19 */
      if (opt.right) {
        let al = xf.getElementsByTagNameNS(NS, 'alignment')[0];
        if (!al) {
          al = doc.createElementNS(NS, 'alignment');
          xf.appendChild(al);
        }
        al.setAttribute('horizontal', 'right');
        xf.setAttribute('applyAlignment', '1');
      }
      return (cache[k] = addU(xfs, xf));
    },
    fillKey(st) {
      const xf = g('cellXfs').children[+st || 0];
      if (!xf) return '';
      const fl = g('fills').children[+xf.getAttribute('fillId') || 0];
      if (!fl) return '';
      const pt = fl.getElementsByTagNameNS(NS, 'patternFill')[0];
      return fl.getElementsByTagNameNS(NS, 'gradientFill')[0] ||
        (pt && pt.getAttribute('patternType') && pt.getAttribute('patternType') !== 'none')
        ? ser(fl)
        : '';
    },
    plain(base) {
      const k = base + '|plain';
      if (k in cache) return cache[k];
      const xfs = g('cellXfs'),
        x0 = xfs.children[+base || 0];
      if (!x0) return (cache[k] = +base || 0);
      const fl = g('fills').children[+x0.getAttribute('fillId') || 0],
        pt = fl && fl.getElementsByTagNameNS(NS, 'patternFill')[0],
        hasF =
          !!fl &&
          (!!fl.getElementsByTagNameNS(NS, 'gradientFill')[0] ||
            !!(pt && pt.getAttribute('patternType') && pt.getAttribute('patternType') !== 'none'));
      const fo = g('fonts').children[+x0.getAttribute('fontId') || 0],
        co = fo && fo.getElementsByTagNameNS(NS, 'color')[0],
        wh =
          !!co && (co.getAttribute('theme') === '0' || /^(FF)?FFFFFF$/i.test(co.getAttribute('rgb') || ''));
      if (!hasF && !wh) return (cache[k] = +base);
      const xf = x0.cloneNode(true);
      if (hasF) {
        xf.setAttribute('fillId', '0');
        xf.removeAttribute('applyFill');
      }
      if (wh) {
        const bf = fo.cloneNode(true);
        for (const c of [...bf.getElementsByTagNameNS(NS, 'color')]) bf.removeChild(c);
        xf.setAttribute('fontId', addU(g('fonts'), bf));
        xf.setAttribute('applyFont', '1');
      }
      return (cache[k] = addU(xfs, xf));
    } /* 4.8 */,
    fcOf(st) {
      const xf = g('cellXfs').children[+st || 0];
      if (!xf) return '';
      const fo = g('fonts').children[+xf.getAttribute('fontId') || 0],
        c = fo && fo.getElementsByTagNameNS(NS, 'color')[0];
      return c
        ? c.getAttribute('rgb')
          ? String(c.getAttribute('rgb')).toUpperCase()
          : 'T' + (c.getAttribute('theme') || '')
        : '';
    },
    /* 5.5.14 */ isDate(st) {
      const xf = g('cellXfs').children[+st || 0];
      if (!xf) return false;
      const id = +xf.getAttribute('numFmtId') || 0;
      if (
        (id >= 14 && id <= 22) ||
        (id >= 27 && id <= 36) ||
        (id >= 45 && id <= 47) ||
        (id >= 50 && id <= 58)
      )
        return true;
      const nf = g('numFmts');
      if (!nf) return false;
      for (const e of nf.children)
        if (+e.getAttribute('numFmtId') === id)
          return /[dmy]/i.test(String(e.getAttribute('formatCode') || '').replace(/\[[^\]]*\]|"[^"]*"/g, ''));
      return false;
    },
    xml() {
      return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        new XMLSerializer().serializeToString(doc.documentElement)
      );
    },
  };
}
const modeS = (sh, col, a, b) => {
  const c = new Map();
  for (let r = a; r <= b; r++) {
    const v = sh.getS(col, r);
    if (v != null) c.set(v, (c.get(v) || 0) + 1);
  }
  let best = null,
    bn = 0;
  for (const [k, v] of c)
    if (v > bn) {
      bn = v;
      best = k;
    }
  return best;
};
/* สไตล์ของช่องที่มีชื่อหนัง (มีเส้นตาราง) กับช่องว่าง แยกกัน — กันเส้นตารางหายเมื่อรายการสั้น */
const MARK = {
  x: new Set(),
  test(v) {
    v = String(v || '').toUpperCase();
    const h = v.length === 8 ? v.slice(2) : v;
    return (
      /^(8AEDFE|82ECFE|002060|375623|FFFF00|4472C4|2F5597|203864|1F4E79)$/.test(h) ||
      this.x.has(h) ||
      !!(this.p && this.p.has(h)) ||
      !!(this.q && this.q.has(h))
    );
  },
}; /* 5.5.84: q = สีของชุดสีที่จดไว้ในไฟล์ */ /* สีที่ถือว่าเป็นแถบ/ไฮไลต์ รวมสีที่ผู้ใช้เลือก */
const modeF = (sh, col, a, b, f, ST, inc) => {
  const c = new Map();
  for (let r = a; r <= b; r++) {
    if (f != null && sh.has(col, r) !== f) continue;
    const v = sh.getS(col, r);
    if (v == null) {
      if (inc) c.set('N', (c.get('N') || 0) + 1);
      continue;
    }
    if (ST && MARK.test(ST.fillOf(v))) continue;
    c.set(v, (c.get(v) || 0) + 1);
  }
  let best = null,
    bn = 0;
  for (const [k, v] of c)
    if (v > bn) {
      bn = v;
      best = k;
    }
  return best === 'N' ? null : best;
};
/* ---------- รอบครึ่งเดือน: 1–15 แถบวันที่สีน้ำเงิน / 16–สิ้นเดือน แถบสีเขียว ต่อท้ายรอบแรกในชีตเดียวกัน ---------- */
const NAVY = 'FF002060',
  GRN = 'FF375623',
  DKB = /^(FF)?(002060|375623)$/i,
  ISG = /375623$/i;
const per = W => {
  const y = W.getUTCFullYear(),
    m = W.getUTCMonth(),
    two = W.getUTCDate() >= 16;
  return {
    two,
    P1: new Date(Date.UTC(y, m, 1)),
    P: new Date(Date.UTC(y, m, two ? 16 : 1)),
    E: two ? new Date(Date.UTC(y, m + 1, 0)) : new Date(Date.UTC(y, m, 15)),
  };
};
const s2d = v => new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 864e5);
/* สถานะที่แปลว่าเป็นไฟล์เดิมต่อเนื่อง (ขึ้นใหม่ไฟล์เดิม / ต่อสัญญา / อัปเดตเอกสาร) → ไม่ใส่ออกวันที่ ไม่เพิ่มแถวซ้ำ */
const CONT = /ไฟล์เดิม|ต่อสัญญา|อัปเดต/,
  NEWST = /ขึ้นใหม่/;
function layoutChk(sh, jobs, o, ST, W, wsv) {
  const PAL = o.pal || null,
    NAVYo = PAL ? 'FF' + PAL.m : NAVY,
    DKBo = PAL ? new RegExp('^(FF)?(002060|375623|' + PAL.m + '|' + PAL.g + ')$', 'i') : DKB,
    ISGo = PAL ? new RegExp(PAL.g + '$', 'i') : ISG,
    YELo = PAL ? 'FF' + PAL.y : 'FFFFFF00',
    YELk = PAL ? 'yel' + PAL.y : 'yel',
    YELRo = PAL ? new RegExp('(FFFF00|' + PAL.y + ')$', 'i') : /FFFF00$/i;
  MARK.q = palSet(PAL); /* 5.5.84: ชุดสีของไฟล์ (สีหลัก / แถบรอบ 2 / ไฮไลต์ / ช่องว่าง) */
  jobs.sort((x, y) => col2n(x[1]) - col2n(y[1]));
  const pv = c => n2col(col2n(c) - 1),
    nx = c => n2col(col2n(c) + 1);
  let hr = 0;
  for (const j of jobs) {
    hr = sh.numRow(pv(j[1]), 14, 40);
    if (hr) break;
  }
  if (!hr) {
    let cs = 0;
    {
      const M = new Map();
      for (const k in wsv || {}) {
        const m = k.match(/^[A-Z]{1,3}(\d+)$/);
        if (!m || +m[1] > 10) continue;
        const f = wsv[k] && wsv[k].f,
          x = f && String(f).match(/COUNTA?\(\$?[A-Z]{1,3}\$?(\d+)\s*:/);
        if (x) M.set(+x[1], (M.get(+x[1]) || 0) + 1);
      }
      let bn = 0;
      for (const [v, n] of M)
        if (n > bn && v >= 13 && v <= 40) {
          bn = n;
          cs = v;
        }
    }
    let lh = 0;
    for (const k in wsv || {}) {
      const m = k.match(/^[A-Z]{1,3}(\d+)$/);
      if (!m) continue;
      const r = +m[1];
      if (r < 11 || r > 20 || r <= lh) continue;
      const x = wsv[k];
      if (x && !x.f && cl(x.v)) lh = r;
    }
    hr = cs && cs <= 18 ? Math.max(cs - 1, lh + 2) : Math.max(FIRST - 1, cs ? cs - 1 : 0, lh + 2);
    if (jobs.length && jobs.every(j => j[4] === 'jam' || j[4] === 'metro')) {
      const lc = jobs[0][1];
      let k = 0;
      while (k < 8) {
        const x = wsv && wsv[lc + (hr + 1 + k)];
        if (x && typeof x.v === 'string' && /^#/.test(x.v.trim())) k++;
        else break;
      }
      if (k) hr += k + 1;
    }
  } /* 5.5.13: แถว # ของ Bangkok Jams / Metro LED อยู่เหนือแถบวันที่แรก */ /* 4.7.1: ใบเปล่า (ยังไม่มีหัววันที่) — แถบวันแรกตามช่วงสูตรนับในหัวชีต หนังจะอยู่ในช่วงที่สูตรนับเสมอ */
  let { two, P1, P, E } = per(W);
  const P2 = two ? P : null,
    SCAN = 1500,
    dd = +W,
    noNotes = W.getUTCDate() === 1;
  const PADK = [
      ...new Set([
        '8AEDFE',
        '82ECFE',
        ...(PAL ? [PAL.p] : []),
        ...PADS.slice(1).map(x => x[0].slice(-6)),
        ...(o.padh || []).map(c => String(c).slice(-6).toUpperCase()),
      ]),
    ],
    PADO = o.padc ? String(o.padc).toUpperCase() : '',
    PADRE = new RegExp('^(FF)?(' + PADK.join('|') + ')$', 'i');
  MARK.p = new Set(
    PADO ? [...PADK, PADO.slice(-6)] : PADK,
  ); /* สีช่องว่างเหนือแถบวันที่ (3.9): สีที่เลือก / สีชุดให้เลือก / สีที่เคยเลือกในเครื่องนี้ ถือเป็นสีแถบ */
  const B = jobs.map(j => {
    const kind = j[4],
      jc = kind === 'jam' && j[6] instanceof Map && j[6].size ? j[6] : null,
      all =
        kind === 'keep'
          ? []
          : chkRows(j[3], { ...o, off: true, nums: jc ? new Set(jc.values()) : null }, kind),
      rmk = kind === 'keep' ? [] : all.rmk || [],
      lc = j[1],
      nc = pv(lc),
      pc = nx(lc);
    return {
      lc,
      nc,
      pc,
      kind,
      n: j[5] || 1,
      all,
      rmk,
      scr: j[3],
      jc,
      zm: jc ? new Map(all.filter(r => r.scrs).map(r => [r.ad, r.scrs])) : null,
      rows: o.off ? all : all.filter(r => !r.off),
      bl: modeF(sh, lc, hr + 1, hr + 400, true, ST),
      be: modeF(sh, lc, hr + 1, hr + 400, false, ST),
      bn: modeF(sh, nc, hr + 1, hr + 400, false, ST, true),
      bp: modeF(sh, pc, hr + 1, hr + 400, null, ST),
      hs: [sh.getS(nc, hr), sh.getS(lc, hr), sh.getS(pc, hr)],
    };
  });
  {
    const any = (B.find(b => b.bl != null) || {}).bl;
    for (const b of B) if (b.bl == null) b.bl = any != null ? any : b.be || sh.getS(b.lc, hr + 1) || '0';
    for (const b of B) if (!ST.hasBorder(b.bl)) b.bl = ST.derive(b.bl, 'bord', { border: true });
    for (const b of B)
      if (YELRo.test(ST.fillOf(b.bl) || '')) b.bl = ST.derive(b.bl, 'nofill', { nofill: true });
  } /* 5.5.13 */
  var PADC = PADO || (PAL ? 'FF' + PAL.p : 'FF8AEDFE');
  if (!PADO) {
    padscan: for (const b of B)
      for (let r = hr + 1; r <= hr + 400; r++)
        for (const L of [b.lc, b.pc]) {
          const st = sh.getS(L, r);
          if (st == null) continue;
          const fc = ST.fillOf(st);
          if (PADRE.test(fc)) {
            PADC = (fc.length === 6 ? 'FF' + fc : fc).toUpperCase();
            break padscan;
          }
        }
  } /* เลือกสีไว้ = ใช้สีนั้น • ตามชีต = สีที่ชีตใช้อยู่ ไม่มีใช้ฟ้าอ่อน */
  /* อ่านของเดิมในชีต: แถบวันที่ (คอลัมน์วันที่ของบล็อกแรก) ชื่อหนัง และ “ออกวันที่” */
  const vOf = (c, r) => {
      const x = wsv && wsv[c + r];
      return x ? cl(x.v) : '';
    },
    b0 = B[0];
  /* ปีในหัววันที่ที่พิมพ์ผิด (เช่น 2025 แทน 2026) ให้ถือเป็นปีของรอบนี้ */
  const fOf = (c, r) => {
    const x = wsv && wsv[c + r];
    if (x && typeof x.f === 'string') return x.f;
    const e = sh.cell(c, r, false),
      f = e && e.getElementsByTagNameNS(NS, 'f')[0];
    return f ? f.textContent : null;
  }; /* SheetJS ไม่อ่านช่องสูตรที่ไม่มีค่าที่คำนวณไว้ → ดูสูตรจาก XML ของชีต */
  /* ช่องหลังชื่อหนัง (วันที่ถ่าย) ของจอที่มีหลายจอในบล็อกเดียว เช่น BKJ / Metro LED: คอลัมน์ติดกันที่แถว 9 เป็นสูตร AVERAGE เป็นของบล็อกเดียวกัน → ย้ายตามชื่อหนังทุกช่อง */
  let AR10 = false;
  {
    const fr = (c, rw) => {
        const x = wsv && wsv[c + rw];
        if (x && typeof x.f === 'string') return x.f;
        const R = sh.row(rw, false);
        if (R)
          for (const e of R.children)
            if (e.getAttribute('r') === c + rw) {
              const f = e.getElementsByTagNameNS(NS, 'f')[0];
              return f ? f.textContent : null;
            }
        return null;
      },
      AR = B.some(b => /^=?\s*AVERAGE/i.test(fr(b.pc, 9) || ''))
        ? 9
        : B.some(b => BLKAVG(fr(b.pc, 10)))
          ? 10
          : 9,
      avg = c => (AR === 9 ? /^=?\s*AVERAGE/i.test(fr(c, 9) || '') : BLKAVG(fr(c, 10))),
      ownC = new Set(B.flatMap(b => [b.nc, b.lc]));
    AR10 = AR === 10;
    for (const b of B) {
      b.pcs = [b.pc];
      if (avg(b.pc))
        for (let c = col2n(b.pc) + 1; c < col2n(b.pc) + 60; c++) {
          const L = n2col(c);
          if (!avg(L) || ownC.has(L)) break;
          b.pcs.push(L);
        }
      if (AR10) {
        const L = n2col(col2n(b.pcs[b.pcs.length - 1]) + 1);
        if (!ownC.has(L) && !fr(L, 10)) {
          let t = false;
          for (let r = hr + 1; r <= hr + 400 && !t; r++) {
            const x = wsv && wsv[L + r];
            if (x && typeof x.v === 'string' && cl(x.v) && !/^Folder/i.test(x.v)) t = true;
          }
          if (t) b.pcs.push(L);
        }
      }
      /* ใบเช็คแบบใหม่: ช่องหมายเหตุที่ทีมพิมพ์ต่อท้าย (เช่น “กลับมาออนใหม่วันที่ 12”) ย้ายตามชื่อหนังด้วย */ b.bps =
        b.pcs.map((L, i) => (i ? modeF(sh, L, hr + 1, hr + 400, null, ST) : b.bp));
      b.hss = b.pcs.map((L, i) => (i ? sh.getS(L, hr) : b.hs[2]));
    }
  }
  const PCZ = Math.max(
    Math.max(...B.map(b => col2n(b.pc))) + 12,
    ...B.map(b => col2n(b.pcs[b.pcs.length - 1])),
  );
  const numAt = (c, r, k = 0) => {
    const f = k < 4 && fOf(c, r),
      m = f && f.replace(/^=/, '').match(/^\$?([A-Z]{1,3})\$?(\d+)\s*(?:([+-])\s*(\d+))?$/);
    if (m) {
      const v = numAt(m[1], +m[2], k + 1);
      if (v != null) return v + (m[3] ? (m[3] === '-' ? -1 : 1) * +m[4] : 0);
    }
    const x = wsv && wsv[c + r];
    return x && typeof x.v === 'number' ? x.v : null;
  }; /* แถบวันที่ที่เป็นสูตรอ้างช่องอื่น (เช่น =F45) อ่านจากช่องต้นทาง */
  const inB = n => n != null && n > 20000 && n < 80000,
    barD = r => {
      let v = numAt(b0.nc, r);
      if (!inB(v)) {
        v = null;
        if (!B.some(b => vOf(b.lc, r)))
          for (const b of B.slice(1)) {
            const n = numAt(b.nc, r);
            if (inB(n)) {
              v = n;
              break;
            }
          }
      }
      if (v == null) return null;
      const d = s2d(v),
        y = P.getUTCFullYear();
      return Math.abs(d.getUTCFullYear() - y) === 1
        ? new Date(Date.UTC(y, d.getUTCMonth(), d.getUTCDate()))
        : d;
    };
  const isBar = r => {
    if (barD(r)) return true;
    const st = sh.getS(b0.lc, r);
    return st != null && DKBo.test(ST.fillOf(st));
  };
  const bars = [];
  let last = hr;
  for (let r = hr; r <= hr + SCAN; r++) {
    if (isBar(r)) {
      bars.push([r, barD(r)]);
      last = r;
      continue;
    }
    if (B.some(b => vOf(b.lc, r) || /^ออก(วันที่)?\s*\d/.test(vOf(b.nc, r)))) last = r;
  }
  let THRU = null; /* 5.5.80: ชีตนี้เติมถึงวันไหนแล้ว (ใช้กันวันออกย้อนไปก่อนวันที่เติมไว้) */
  {
    let th = null;
    for (let i = 0; i < bars.length; i++) {
      const [r0, d] = bars[i];
      if (!d) continue;
      const r1 = i + 1 < bars.length ? bars[i + 1][0] : last + 1;
      let has = false;
      for (let r = r0 + 1; r < r1 && !has; r++) if (B.some(b => vOf(b.lc, r))) has = true;
      if (has && (!th || +d > +th)) th = d;
    }
    {
      const Wd = bars.length && bars[0][1] ? bars[0][1] : new Date(dd);
      for (let r = hr; r <= last; r++)
        for (const b of B) {
          const m = vOf(b.nc, r).match(/^ออก(?:วันที่)?\s*(\d{1,2})(?:\s*\/\s*(\d{1,2})\s*\/\s*(\d{2,4}))?/);
          if (!m) continue;
          const x = m[2]
            ? new Date(Date.UTC(yy(m[3]), +m[2] - 1, +m[1]))
            : new Date(Date.UTC(Wd.getUTCFullYear(), Wd.getUTCMonth(), +m[1]));
          if (!isNaN(+x) && (!th || +x > +th)) th = x;
        }
    } /* “ออกวันที่” ที่ลงไว้แล้ว = เติมถึงวันนั้นแล้ว (ออก 19 แบบไม่มีเดือน = เดือนของแถบแรกในชีต) */
    for (let i = 0; i < bars.length; i++) {
      const [r0, d] = bars[i];
      if (!d || +d >= dd) continue;
      let has = i + 1 < bars.length;
      const r1 = has ? bars[i + 1][0] : last + 1;
      for (let r = r0 + 1; r < r1 && !has; r++) if (B.some(b => vOf(b.lc, r))) has = true;
      if (has && (!THRU || +d > +THRU)) THRU = d;
    } /* 5.5.80: แถบก่อนวันที่เติมที่มีหนังข้างใต้ หรือมีแถบถัดไปแล้ว = เติมวันนั้นแล้ว • แถบสุดท้ายที่ว่าง (แถบรอวันถัดไป) ไม่นับ */
    if (th && +th > dd)
      return {
        skip: `ชีตนี้เติมถึงวันที่ ${thd(th)} แล้ว แต่ Playlist ที่เติมเป็นวันที่ ${thd(new Date(dd))} (ย้อนหลัง) — ไม่ได้แก้ชีตนี้ เพื่อไม่ให้รายการที่ลงไว้แล้วเพี้ยน • ถ้าใส่ Playlist วันเก่าปนมา เอาวันนั้นออกในขั้นที่ 1 • ถ้าตั้งใจเติมวันนั้นใหม่ ใช้ใบเช็คก่อนเติมวันนั้น (โฟลเดอร์ สำรองก่อนเติม)`,
        back: 1,
      };
  } /* 4.7: กันเติมย้อนหลัง */
  const TRAIL =
    !bars.length ||
    bars[bars.length - 1][0] >=
      last; /* แถบสุดท้ายของชีตไม่มีหนังข้างใต้ (ใส่แถบวันถัดไปรอไว้) หรือยังไม่มีแถบเลย → ใส่แถบรอแบบเดิม; แถบสุดท้ายมีหนังแล้ว → คนทำใบนี้ไม่ใส่แถบรอ */
  let BV = 0,
    BF = 0;
  for (const [r] of bars)
    for (const b of B.slice(1)) {
      const x = wsv && wsv[b.nc + r];
      if (!x) continue;
      if (typeof x.f === 'string') BF++;
      else if (typeof x.v === 'number') BV++;
    }
  const BVAL =
    BV >
    BF; /* วันที่ในแถบของจอที่ 2 เป็นต้นไป: ชีตพิมพ์เป็นตัวเลข → ใส่ตัวเลข ถ้าไม่ใช่ใช้สูตร =C25 แบบเดิม */
  const F = bars.length && bars[0][0] === hr ? bars[0][1] : null;
  let S = hr,
    hist = false,
    frozen = false;
  const CONTM = two && o.r2 !== 'new' && !!F && +F === +P1;
  if (CONTM) {
    P = P1;
    two = false;
  } /* วันที่ 16 เป็นต้นไป: ทำต่อในรายการเดิม (แบบที่ทีมทำ) */
  if (two && F && +F === +P1) {
    /* มีรอบ 1–15 ของเดือนนี้อยู่แล้ว → ไม่แตะ แล้วเริ่มรอบ 16 ต่อข้างล่าง */
    frozen = true;
    const b2 = bars.find(([r, d]) => r > hr && d && +d >= +P);
    if (b2) {
      S = b2[0];
      hist = true;
    } else {
      let ln = hr;
      for (let r = hr + 1; r <= last; r++) if (B.some(b => vOf(b.lc, r))) ln = r;
      const lb = bars.find(([r]) => r > ln);
      S = lb ? lb[0] : ln + 1;
    }
  } else if (!F || +F === +P) hist = true; /* อ่านวันที่หัวตารางไม่ได้ → ถือว่ารอบเดียวกัน (ไม่ล้างของเดิม) */
  if (
    !CONTM &&
    !two &&
    F &&
    +F === +P1 &&
    bars.some(
      ([r, d], i) =>
        r > hr &&
        d &&
        d.getUTCMonth() === P1.getUTCMonth() &&
        d.getUTCDate() >= 16 &&
        (i < bars.length - 1 || ISG.test(ST.fillOf(sh.getS(b0.lc, r) || '0'))),
    )
  )
    return {
      skip: 'ชีตนี้มีรอบ 16–สิ้นเดือนแล้ว แต่วันที่ทำงานอยู่ในรอบ 1–15 — ไม่ได้แก้ชีตนี้ ตรวจวันที่ทำงานอีกครั้ง',
    };
  const KB = B.filter(
    b => b.kind === 'keep',
  ); /* จอในชีตเดียวกันใช้แถวและแถบวันที่ร่วมกัน: จอที่ไม่มีใน Playlist ต้องคงรายการเดิมไว้ในแถวที่ตรงกัน */
  if (KB.length && !hist)
    return {
      skip:
        'ไม่พบจอ ' +
        KB.map(b => b.scr.c).join(', ') +
        ' ใน Playlist ที่ใส่มา และชีตนี้กำลังเริ่มรอบใหม่' +
        ' — ไม่ได้แก้ชีตนี้ (จอในชีตเดียวกันใช้แถบวันที่ร่วมกัน) ใส่ Playlist ที่มีจอนี้ด้วย เช่นไฟล์ล่าสุดของวันก่อน แล้วเติมใหม่',
    };
  const Z = Math.max(last + 2, S + 400),
    lim = Math.min(+addD(W, +o.days || 0), +E),
    H = lim; /* แบบที่ทำด้วยมือ: ใส่หนังที่เริ่มถึงวันนี้ และ “ออกวันที่” ถึงวันนี้ ไม่ใส่ล่วงหน้า */
  const exitOf = (n, ref) => {
    let d = new Date(Date.UTC(ref.getUTCFullYear(), ref.getUTCMonth(), n));
    if (n < ref.getUTCDate()) d = new Date(Date.UTC(ref.getUTCFullYear(), ref.getUTCMonth() + 1, n));
    return +addD(d, -1);
  };
  /* เก็บวันที่ถ่าย/ตัวเลขที่ใส่ไว้ในช่องหลังชื่อหนัง (ทุกจอของบล็อก) — ย้ายตามชื่อหนังเฉพาะในเดือนเดียวกัน ขึ้นเดือนใหม่ล้างทุกช่อง */
  let moved = 0,
    dropped = 0,
    cleared = 0,
    kept = 0,
    merged = 0,
    gone = 0,
    today = 0,
    nost = 0,
    renew = 0,
    back = 0,
    fdrop = 0,
    lateA = 0;
  /* BKJ: หมายเหตุ “ขึ้นเฉพาะ BKJ2-24,…” / “ยกเว้นจอ BKJ-12,…” / “ไม่ออน BKJ2-35” เทียบกับเลขจอที่หัวคอลัมน์ของใบเช็ค */
  const jamNums = b => {
    const s = new Set(),
      c0 = col2n(b.lc);
    for (let r = 8; r <= 14; r++) {
      const x = wsv && wsv[b.lc + r];
      if (!(x && /BANGKOK|BKJ|JAM|METRO/i.test(cl(x.v)))) continue;
      for (let c = c0 + 1; c < c0 + 60; c++) {
        const y = wsv[n2col(c) + r],
          v = y ? cl(y.v) : '';
        if (!/^\d{1,3}$/.test(v)) break;
        s.add(+v);
      }
      break;
    }
    return s;
  };
  const nameSkip = (ad, nums) => {
    const m = String(ad || '').match(/Screen\s*(\d+(?:\s*(?:and|&|,|_)\s*\d+)*)/i);
    if (!m || !nums || !nums.size) return false;
    const s = new Set(m[1].split(/\D+/).filter(Boolean).map(Number));
    return ![...nums].some(x => s.has(x));
  };
  const locSkip = (loc, nums) => {
    if (!loc || !nums || !nums.size) return false;
    const inc = new Set(),
      exc = new Set();
    for (const m of String(loc).matchAll(/(!)?LEDMETRO_?(\d+)/gi)) (m[1] ? exc : inc).add(+m[2]);
    return (
      (inc.size > 0 && ![...nums].some(x => inc.has(x))) || (exc.size > 0 && [...nums].every(x => exc.has(x)))
    );
  };
  const jamSkip = (note, nums) => {
    if (!nums || !nums.size) return false;
    const n = String(note || ''),
      L = t => {
        const s = new Set();
        for (const m of t.matchAll(/BKJ\s*\d?\s*-\s*(\d{1,3})/gi)) s.add(+m[1]);
        return s;
      };
    let m = n.match(/(?:ขึ้น|ออน)เ?ฉพาะ(.*)/);
    if (m) {
      const s = L(m[1]);
      return s.size > 0 && ![...nums].some(x => s.has(x));
    }
    m = n.match(/(?:ยกเว้น(?:จอ)?|ไม่ออน(?:จอ)?)(.*)/);
    if (m) {
      const s = L(m[1].split(/ชดเชย/)[0]);
      return s.size > 0 && [...nums].every(x => s.has(x));
    }
    return false;
  };
  for (const b of B) {
    b.cnt = new Map();
    b.hist = [];
    let g = +P;
    for (let r = S + 1; r <= last; r++) {
      if (isBar(r)) {
        const d = barD(r);
        if (d) g = Math.max(+d, +P);
        continue;
      }
      let nm = vOf(b.lc, r);
      if (!nm || /^ออก(วันที่)?\s*\d/.test(nm)) continue;
      if (b.scr && b.scr.m === 'Rama9 Connect') nm = bmnCut(nm); /* 5.5.12 */
      {
        const n2 = durTail(nm);
        if (n2 !== nm) {
          (b.tailFix || (b.tailFix = new Set())).add(nm + ' → ' + n2);
          nm = n2;
        }
      } /* 5.5.33: แถวในใบเช็คที่ชื่อมีเลขเกินท้าย → เขียนชื่อที่ถูก วันที่ถ่ายตามไปด้วย */
      const fx = FASTN.test(nm);
      let t = null;
      for (let i = 0; i < b.pcs.length; i++) {
        const k = sh.take(b.pcs[i], r);
        if (k) {
          sh.setS(b.pcs[i], r, b.bps[i]);
          if (hist && !fx) (t || (t = b.pcs.map(() => null)))[i] = k;
          else if (!hist) cleared++;
        }
      }
      if (t) {
        t.nn = b.pcs.map(L => /^none$/i.test(vOf(L, r)));
        if (!b.cnt.has(nm)) b.cnt.set(nm, []);
        b.cnt.get(nm).push(t);
      } /* 5.5.47: จำช่อง NONE เดิม (หนังที่ออกแล้วยังอยู่กลุ่มจอเดิม) */
      if (fx) {
        if (hist) fdrop++;
        continue;
      } /* แถว #FAST_ADS ที่มีอยู่ในใบเช็ค → ลบออก */
      if (hist) {
        const m = vOf(b.nc, r).match(/^ออก(?:วันที่)?\s*(\d{1,2})/);
        b.hist.push({ nm, g, ned: m ? exitOf(+m[1], P) : 0, raw: m ? vOf(b.nc, r) : '' });
      }
    }
  }
  if (!hist && !frozen)
    for (const b of B)
      for (let r = Math.min(FIRST, S + 1); r <= last; r++)
        if (r > S || vOf(b.lc, r))
          for (const L of b.pcs)
            if (sh.take(L, r))
              cleared++; /* ขึ้นเดือนใหม่: ล้างวันที่ถ่ายที่เหลือด้วย — แถว # เหนือหัววันที่ (เช่น #BANGKOK JAM_ETA, #EDA) และตัวเลขที่ค้างในแถวที่ไม่มีชื่อหนัง (สูตรไม่แตะ) */
  /* รวมรายการ: ของเดิมในชีต + Playlist วันนี้ */
  for (const b of B) {
    const offEd = new Map(),
      pl = [],
      ent = [];
    b.later = [];
    b.ratio = [];
    b.sp = b.rows.filter(r => r.sp);
    {
      const cap = b.scr.pd
        ? b.scr.pd - 864e5
        : Infinity; /* อยู่ในรายการถอดของ Playlist วันไหน = ออกไม่เกินวันนั้น */
      for (const r of b.scr.rows)
        if (r.off && r.ad) {
          const e0 = parseD(r.e),
            ed = Math.min(e0 && +e0 >= +P ? +e0 : Infinity, cap);
          if (!isFinite(ed) || ed < +P) continue;
          const k =
            (/^Content/i.test(r.ty || '') ? '#' : '') +
            (b.kind === 'jam' ? r.ad.replace(/^BKJ[12]?_/i, '') : r.ad);
          offEd.set(k, Math.max(offEd.get(k) || 0, ed));
        }
    } /* วันหมดของหนังที่ถอดแล้ว (ใช้ทำ “ออกวันที่”) */
    const jn = b.kind === 'jam' || b.kind === 'metro' ? jamNums(b) : null,
      fam = n => String(n).replace(/^#/, '').trim().toUpperCase(),
      hb0 = b.hist.length > 0,
      P0b =
        !hb0 && CONTM && dd >= +P2 && THRU && +THRU >= +P && b.kind !== 'jam' && b.kind !== 'metro'
          ? +P2
          : 0; /* 5.5.90: จอใหม่ที่เพิ่มลงชีตที่เติมแล้วในครึ่งเดือนหลัง (ช่องยังไม่มีหนัง) → หนังที่เริ่มก่อน 16 ลงใต้แถบ 16 (ต้นรอบที่เพิ่มจอ) ไม่ใช่วันที่ 1 */
    for (const r of b.rows) {
      if (r.sp) continue;
      if (jn && (b.kind === 'jam' ? jamSkip(r.note, jn) || nameSkip(r.ad, jn) : locSkip(r.loc, jn))) continue;
      if (r.bd) (b.badD || (b.badD = [])).push(r);
      if (r.shf)
        (b.shfD || (b.shfD = [])).push(r); /* ยังอยู่ใน Playlist = ยังออนอยู่ แม้วันหมดในไฟล์ผ่านไปแล้ว */
      let g = r.sd && +r.sd > +P ? +r.sd : +P;
      if (P0b && g < P0b) g = P0b;
      const stl =
        CONTM &&
        dd >= +P2 &&
        /ต่อสัญญา/.test(r.st || '') &&
        r.ed &&
        +r.ed === +P2 - 864e5 &&
        !(r.sd && +r.sd >= +P2);
      if (stl)
        g = +P2; /* ต่อสัญญาวันที่ 16 แต่ Playlist ยังลงวันที่สัญญาเดิม (หมด 15) → ถือเป็นสัญญาใหม่เริ่ม 16 */
      const mid = String(r.note || '').match(
          /(?:ออนแอร์|ขึ้น)ระหว่างวัน\s*(?:วันที่)?\s*(\d{1,2})\/(\d{1,2})\/(\d{2,4})/,
        ),
        md = mid ? +new Date(Date.UTC(yy(mid[3]), +mid[2] - 1, +mid[1])) : 0;
      if (md >= +P && md <= dd)
        g =
          CONTM && dd >= +P2 && md < +P2 && !b.hist.some(h => fam(h.nm) === fam(r.ad))
            ? +P2
            : md; /* หมายเหตุ “ออนแอร์ระหว่างวันวันที่ …” → ลงใต้แถบวันนั้น — ครึ่งเดือนหลัง: หนังใหม่ที่หมายเหตุลงวันที่ 1–15 ลงใต้แถบ 16 (รอบ 1–15 ปิดแล้ว แบบที่ทีมทำ) */
      else if (NEWST.test(r.st || '') && g !== dd) {
        if (g > dd) g = Math.max(dd, +P, b.scr.pd && +b.scr.pd > dd ? Math.min(g, +b.scr.pd) : 0);
        else if (hb0 && g > +P && !b.hist.some(h => h.g === g && fam(h.nm) === fam(r.ad))) g = dd;
        else if (!hb0 && dd > +P && b.scr.pd && +b.scr.pd === dd) g = dd;
      } /* 5.5.13: เติมครั้งแรกหลังวันที่ 1 */ /* “ขึ้นใหม่” = ขึ้นวันนี้ */
      if (r.bd)
        r.bdG =
          g > lim
            ? 0
            : g; /* 5.5.40: จำว่าวันที่ผิดแล้วใส่จริงไหม (ใส่ตามวันเริ่มออนแอร์ ถ้าถึงแล้ว) — ข้อความ “ต้องแก้” เดิมบอก “ยังไม่ใส่” ทั้งที่ใส่แล้ว */
      if (g > lim) {
        if (!r.bd && !b.hist.some(h => fam(h.nm) === fam(r.ad))) b.later.push(r);
        continue;
      } /* 5.5.28: วันที่ผิดบอกใน “ต้องแก้” แทน */
      const rnw =
        CONTM &&
        dd === +P2 &&
        (NEWST.test(r.st || '') || CONT.test(r.st || '')) &&
        ((r.sd && +r.sd === +P2) ||
          stl); /* วันที่ 16: ต่อสัญญา/ขึ้นใหม่ที่เริ่ม 16 → แถวใหม่ใต้ 16 แถวเดิมใส่ “ออก 16” */
      pl.push({
        nm: (r.hash ? '#' : '') + r.ad,
        hash: r.hash,
        g,
        ed: r.ed && +r.ed >= dd ? +r.ed : Infinity,
        st: r.st || '',
        rnw,
        note: r.note || '',
        sd: r.sd ? +r.sd : 0,
        mid: md >= +P && md <= dd,
        frz: !!r.frz,
      });
    }
    if (!hb0 && dd > +P && b.kind !== 'jam' && b.kind !== 'metro')
      for (const r of b.scr.rows) {
        if (!r.off || !r.ad || JUNK.test(String(r.ad).trim()) || FASTN.test(r.ad) || skipRow(b.scr, r))
          continue;
        const k = (/^Content/i.test(r.ty || '') ? '#' : '') + r.ad,
          x = offEd.get(k);
        if (!x || x < +P || pl.some(q => q.nm === k)) continue;
        const s0 = parseD(r.s);
        if (P0b && x < P0b) continue;
        pl.push({
          nm: k,
          hash: k.startsWith('#'),
          g: Math.max(s0 && +s0 > +P && +s0 <= x ? +s0 : +P, P0b),
          ed: x,
          st: '',
          rnw: false,
          note: '',
          sd: s0 ? +s0 : 0,
        });
      } /* 5.5.13: เติมครั้งแรกของรอบหลังวันที่ 1 — หนังที่ออนในรอบนี้แล้วถูกถอดไปก่อน ลงไว้พร้อม “ออกวันที่” */
    pl.sort((x, y) => x.g - y.g);
    for (const h of b.hist) {
      let x =
        h.ned || offEd.get(h.nm) || (!h.nm.startsWith('#') && !offEd.has(h.nm) && offEd.get('#' + h.nm)) || 0;
      if (!h.ned && x && h.g >= +P2 && x < h.g)
        x = Math.max(
          h.g,
          (b.scr.pd || dd) - 864e5,
        ); /* ถอดแล้วแต่วันหมดยังเป็นของสัญญาเดิม (ก่อนแถบนี้) → ออกวันที่ของ Playlist ที่ถอด */
      if (!h.ned && x && THRU && x < +THRU && h.g <= +THRU && +THRU < dd)
        x = Math.max(
          +THRU,
          (b.scr.pd || dd) - 864e5,
        ); /* 5.5.80: ใบเช็คเติมถึงวัน THRU แล้วหนังเรื่องนี้ยังไม่มี “ออก” = ยังฉายอยู่ถึงวันนั้น → วันหมดสัญญาในรายการปลดที่เก่ากว่านั้นใช้ไม่ได้ (เช่น หมด 15 แต่ออนจริงถึง 21) → ใช้วันของ Playlist ที่ถอด (แบบเดียวกับบรรทัดบน) และไม่ก่อนวันที่เติมไว้ */
      ent.push({ nm: h.nm, hash: h.nm.startsWith('#'), g: h.g, ed: x, raw: h.raw, h: true, m: false });
    }
    /* หนังที่ยังไม่เคยลงในชีต: เริ่มก่อน/ในวันแรกของรอบ → ลงใต้แถบ “วันนี้” (ถ้าชีตมีรายการของรอบนี้อยู่แล้ว) ไม่เอาไปรวมกับวันแรก */
    const hb = b.hist.length > 0,
      gate =
        hb &&
        dd > +P &&
        b.all.some(
          r => r.st,
        ); /* ตั้งแต่วันที่ 2 ของรอบ: หนังที่ยังไม่มีในใบเช็ค เพิ่มเฉพาะสถานะ “ขึ้นใหม่…” (หรือเริ่มวันนี้/ล่วงหน้า) */
    for (const p of pl) {
      if (p.hash && !ent.some(e => e.nm === p.nm) && ent.some(e => e.h && e.nm === p.nm.slice(1))) {
        p.nm = p.nm.slice(1);
        p.hash = false;
      } /* หนัง Content ที่ใบเช็คเขียนไว้แล้วแบบไม่มี # (เช่น MD_…) → แถวเดิม ไม่เพิ่ม #MD_… ซ้ำ */
      const c = ent.filter(e => e.nm === p.nm),
        tg = p.g > +P ? p.g : hb ? dd : +P;
      {
        const hs = c.filter(e => e.h && !e.m);
        if (hb && hs.length && NEWST.test(p.st) && !p.rnw) {
          const last = hs.reduce((a, e) => (e.g > a.g ? e : a));
          if (
            CONTM &&
            dd >= +P2 &&
            last.g < +P2 &&
            last.ed &&
            last.ed < dd - 864e5 &&
            !c.some(e => e.g === dd)
          ) {
            ent.push({ nm: p.nm, hash: p.hash, g: dd, ed: p.ed, m: true });
            back++;
            continue;
          }
        } /* ครึ่งเดือนหลัง: หนังที่ลงไว้ในรอบ 1–15 ออกไปแล้วกลับมาขึ้นใหม่ → แถวใหม่ใต้วันนี้ (ในรอบ 1–15 ใช้แถวเดิม) */
        const op = hs.filter(e => !(e.ed && e.ed < dd));
        if (!p.rnw && op.length === 1 && hs.length > 1) {
          op[0].ed = p.ed;
          op[0].m = true;
          continue;
        }
      } /* มีหลายแถว: ใช้แถวล่าสุดที่ยังไม่ออก */
      if (p.rnw) {
        for (const e of c)
          if (e.g < +P2) {
            e.m = true;
            if (!o.k16 && !(e.ed && e.ed < +P2)) e.ed = +P2 - 864e5;
          }
        const t = c.find(e => e.g === +P2);
        if (t) {
          t.ed = p.ed;
          t.m = true;
        } else {
          ent.push({ nm: p.nm, hash: p.hash, g: +P2, ed: p.ed, m: true });
          renew++;
        }
        continue;
      }
      let t = c.find(e => e.g === p.g && !e.m) || (o.dedupe && c.find(e => e.g === p.g && e.m));
      if (t) {
        t.ed = t.m ? Math.max(t.ed, p.ed) : p.ed;
        t.m = true;
        continue;
      }
      if (p.g <= dd) {
        t = c.find(e => e.h && !e.m && e.g <= dd && e.g >= p.g); /* ลงไว้แล้วในวันก่อนหน้า → อยู่ที่เดิม */
        if (t) {
          t.ed = p.ed;
          t.m = true;
          continue;
        }
        if (o.dedupe) {
          t = c.find(e => e.m && e.g > p.g && e.g <= dd);
          if (t) {
            t.ed = Math.max(t.ed || 0, p.ed);
            continue;
          }
        }
      } /* Playlist มีหนังเรื่องเดียวกันหลายแถว (วันเริ่มสัญญาต่างกัน) และลงไว้แล้วใต้แถบที่หลังกว่า → ใช้แถวนั้น ไม่เพิ่มแถวซ้ำใต้วันเริ่มสัญญาที่เก่ากว่า */
      t = c.find(e => e.h && !e.m && e.g > dd); /* เคยวางล่วงหน้าไว้ แต่วันเริ่มเปลี่ยน → ย้ายตาม Playlist */
      if (t) {
        t.g = tg;
        t.ed = p.ed;
        t.m = true;
        continue;
      }
      t = c.filter(e => e.g <= tg).pop(); /* ไฟล์เดิมต่อเนื่อง หรือยังออนอยู่ → แถวเดิม ไม่เพิ่มซ้ำ */
      if (t && (CONT.test(p.st) || !t.ed || t.ed >= p.g || t.g >= +P2 === tg >= +P2)) {
        t.ed = t.ed && t.ed < p.g ? p.ed : Math.max(t.ed || 0, p.ed);
        t.m = true;
        merged++;
        (b.mergedL || (b.mergedL = [])).push(p.nm + (p.st ? ' (' + p.st + ')' : ''));
        continue;
      } /* ครึ่งเดือนเดียวกัน: หนังที่ออกไปแล้วกลับมาขึ้นอีก ใช้แถวเดิม (แบบที่ทีมทำ — ใบเช็คมือ ก.ย. ไม่มีหนังซ้ำ 2 แถวในครึ่งเดือนเดียวกัน) */
      if (gate && !NEWST.test(p.st) && p.g === +P) {
        nost++;
        (b.nostL || (b.nostL = [])).push(
          p.nm +
            (p.sd
              ? ' (เริ่ม ' + new Date(p.sd).getUTCDate() + '/' + (new Date(p.sd).getUTCMonth() + 1) + ')'
              : ''),
        );
        if (o.nostAdd) ent.push({ nm: p.nm, hash: p.hash, g: tg, ed: p.ed, m: true });
        continue;
      } /* 4.5: เปิด “เพิ่มหนังกันตกหล่นให้เอง” → ลงใต้แถบวันที่เติม */ /* สัญญาเริ่มก่อนรอบนี้ แต่ไม่เคยลงและไม่ได้ “ขึ้นใหม่” → ไม่เพิ่ม; ถ้าเริ่มในรอบนี้ ลงตามวันเริ่ม (กันพลาดเมื่อข้ามวัน) */
      let tz = tg;
      if (hb && THRU && !p.mid && !p.frz && p.g > +P && p.g < dd && p.g <= +THRU) {
        const nd = adDate(String(p.nm).replace(/^#/, '')),
          byN = !!(nd && nd >= p.g && nd <= dd);
        tz = byN ? (CONTM && dd >= +P2 && nd < +P2 ? +P2 : nd) : dd;
        lateA++;
        (b.lateAL || (b.lateAL = [])).push(
          p.nm +
            ' (เริ่มสัญญา ' +
            thdS(new Date(p.g)) +
            ' → ลงใต้ ' +
            thdS(new Date(tz)) +
            (byN ? ' ตามวันที่ในชื่อ' : ' วันที่เติม') +
            ')',
        );
      } /* 5.5.89: ชีตเติมวันเริ่มสัญญาไปแล้วแต่ตอนนั้นยังไม่มีหนังเรื่องนี้ = เพิ่งมีใน Playlist (ทีม Playlist ลืมใส่ / ใส่ทีหลัง / สถานะไม่ได้เขียน “ขึ้นใหม่”) → ลงใต้แถบวันที่ในชื่อหนัง (…_24Nov26_… ตามที่ทีมตกลง) ถ้าวันนั้นอยู่ระหว่างวันเริ่มสัญญากับวันที่เติม (ครึ่งเดือนหลัง: วันที่ 1–15 → แถบ 16 แบบหมายเหตุออนแอร์ระหว่างวัน) • ชื่อไม่มีวันที่ / วันที่ในชื่ออยู่นอกช่วง → แถบวันที่เติม • ไม่ย้อนไปแถบวันเริ่มสัญญา • งาน Freeze Screen (จำนวนครั้ง 0 ติ๊กเลือกได้ในขั้นที่ 3) ลงตามวันเริ่มเหมือนเดิม — ไม่มีในใบเช็คเพราะเอาติ๊กออกไว้ ไม่ใช่เพราะเพิ่งมีใน Playlist */ else if (
        tg !== p.g
      )
        today++;
      ent.push({ nm: p.nm, hash: p.hash, g: tz, ed: p.ed, m: true });
    }
    /* 5.5.61: หนังในใบเช็คที่ยังไม่มี “ออกวันที่” แต่ไม่มีใน Playlist ของจอนี้แล้ว (ไม่อยู่ทั้งรายการออนและรายการปลด) → ใส่ “ออกวันที่” = วันที่เติม
     (ไฟล์ Playlist ของจอนี้เก่ากว่าวันที่เติม → วันที่ของไฟล์) • ไม่แตะหนัง # (Content) • ไฟล์เก่ากว่าวันที่หนังขึ้น → ไม่แตะ • ใบที่ทีมไม่เขียน “ออก” ไม่แตะ */
    if (b.kind !== 'keep' && hb0 && !noNotes && !b.scr.noExit) {
      const allN = new Set();
      for (const r of b.scr.rows)
        if (r.ad) {
          const a = String(r.ad).trim();
          allN.add(fam(a));
          allN.add(fam(a.replace(/^BKJ[12]?_/i, '')));
        }
      const pd = b.scr.pd || 0,
        ref = Math.min(dd, pd || dd),
        sk = n =>
          fam(n)
            .replace(/\d{1,2}(?:JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[A-Z]*\d{0,4}/g, '')
            .replace(/[^A-Zก-๙]/g, ''),
        on = new Set(ent.filter(e => e.m).map(e => fam(e.nm))),
        pend = new Set([
          ...pl.filter(q => !on.has(fam(q.nm))).map(q => sk(q.nm)),
          ...b.later.map(r => sk(r.ad)),
        ]); /* หนังชื่อคล้ายกัน (ต่างแค่วันที่/เลขเวอร์ชันในชื่อ) ที่ออนอยู่แต่ระบบไม่ได้ลงให้ → อาจเป็นเรื่องเดียวกันที่ชื่อเปลี่ยน ไม่ใส่ออก (กันจอไม่มีหนังเรื่องนั้นเลย) */
      for (const e of ent) {
        if (
          !e.h ||
          e.m ||
          e.ed ||
          e.hash ||
          e.g > dd ||
          (pd && pd < e.g) ||
          allN.has(fam(e.nm)) ||
          pend.has(sk(e.nm)) ||
          FASTN.test(e.nm) ||
          JUNK.test(e.nm)
        )
          continue;
        const ed = Math.max(e.g, ref - 864e5),
          nd = +addD(new Date(ed), 1);
        if (!(nd > +P && nd <= H)) continue;
        e.ed = ed;
        e.m = true;
        (b.axL || (b.axL = [])).push(e.nm + ' (ออกวันที่ ' + new Date(nd).getUTCDate() + ')');
      }
    }
    b.ent =
      b.kind === 'keep'
        ? ent
        : ent.filter(e => {
            if (e.m) return true;
            if (e.g > dd) {
              gone++;
              return false;
            }
            kept++;
            return true;
          });
  }
  if (CONTM)
    for (const b of B) {
      if (b.kind === 'keep') continue;
      const nw = new Map();
      for (const e of b.ent)
        if (e.g === +P2 && e.ed && isFinite(e.ed) && +addD(new Date(e.ed), 1) <= H) nw.set(e.nm, e.ed);
      for (const e of b.ent) if (e.g < +P2 && e.ed === +P2 - 864e5 && nw.has(e.nm)) e.ed = nw.get(e.nm);
    } /* ต่อสัญญาวันที่ 16: แถวเดิม “ออกวันที่ 16” ไว้ก่อน พอหนังถอดจริง ใส่วันถอดจริงทั้งแถวเดิมและแถวใต้ 16 (แบบที่ทีมทำ) */
  const seen = new Set();
  for (const b of B) for (const e of b.ent) if (e.g > +P) seen.add(e.g);
  const dates = [...seen].sort((x, y) => x - y);
  const covI = (b, nm) => {
    const cv = b.scr && b.scr.cov;
    if (!cv) return 0;
    const n = String(nm).replace(/^#/, ''),
      i = b.pcs.findIndex(L => cv[L] && cv[L].has(n));
    if (i >= 0) return i;
    const q = (b.cnt.get(nm) || [])[0],
      j = q && q.nn && q.nn.some(Boolean) ? q.nn.findIndex(x => !x) : -1;
    return j < 0 ? 0 : j;
  }; /* 5.5.47: CTW 360 — หนังจอแรก (มุมบน/ล่าง) ก่อน แล้วหนังที่ออนเฉพาะ W98 */
  const srt = (L, b) =>
    L.sort((x, y) => y.hash - x.hash || covI(b, x.nm) - covI(b, y.nm) || cmpN(x.nm, y.nm));
  for (const b of B) {
    b.main = srt(
      b.ent.filter(e => e.g === +P),
      b,
    );
    b.grp = new Map(
      dates.map(k => [
        k,
        srt(
          b.ent.filter(e => e.g === k),
          b,
        ),
      ]),
    );
  }
  const OSH = { s: false, p: false, f: false };
  {
    let s = 0,
      l = 0,
      n1 = 0,
      p = 0,
      f = 0;
    for (const b of B)
      for (let r = hr + 1; r <= last; r++) {
        const t = vOf(b.nc, r),
          m = t.match(/^ออก(วันที่)?\s*(\d{1,2})/);
        if (!m) continue;
        m[1] ? l++ : s++;
        if (/^ออก(วันที่)?\s*\d{1,2}\/\d{1,2}\/\d{2,4}/.test(t)) f++;
        if (+m[2] < 10) {
          n1++;
          if (/^0/.test(m[2])) p++;
        }
      }
    const lg = B.some(b => /^(Air Traveller|The 20|Rama9 Connect)$/.test((b.scr || {}).m || '')),
      la = B.every(b => ((b.scr || {}).m || '') === 'LA PlanB'),
      w = o.osw || { s: 0, l: 0 };
    if (AR10) {
      OSH.s = s + l ? s > l : la ? w.s > w.l : !lg;
      OSH.p = n1 ? p * 2 > n1 : lg && !OSH.s;
    } else OSH.s = s + l ? s > l : w.s > w.l;
    OSH.f = s + l ? f * 2 > s + l : (w.f || 0) * 2 > w.s + w.l + (w.f || 0);
  } /* ยังไม่มีหมายเหตุให้ดูแบบ (เช่นต้นเดือน): ใบ Air Traveller / THE 20 / Rama9 ทีมเขียน “ออกวันที่ 04” ใบ MRT / Gateway X / CCTV เขียน “ออก 4” */
  const note = (b, r, row) => {
    if (noNotes || !r.ed || !isFinite(r.ed) || (b.scr && b.scr.noExit)) return;
    /* 4.7: ใบเช็คที่ทีมไม่เขียน “ออก” (Central Network ชีตละห้าง) */ const nd = +addD(new Date(r.ed), 1);
    if (nd > +P && nd <= H) {
      {
        const dn = new Date(nd).getUTCDate();
        sh.setText(b.nc, row, 'ออกวันที่ ' + dn);
      }
      /* 5.5.16: เขียนแบบเดียวกันทุกใบ */ sh.setS(
        b.nc,
        row,
        ST.derive(b.bn, 'red', { color: 'FFFF0000', right: true }),
      );
    }
  };
  const put = (b, r, row) => {
    const q = b.cnt.get(r.nm),
      gv = q && q.length ? q.shift() : [];
    gv.forEach((k, i) => {
      if (k) {
        sh.give(b.pcs[i], row, k);
        moved++;
      }
    });
    {
      const cv = b.scr && b.scr.cov,
        n0 = String(r.nm).replace(/^#/, '');
      if (cv && b.pcs.some(L => cv[L] && cv[L].has(n0)))
        b.pcs.forEach((L, i) => {
          if (cv[L] && !cv[L].has(n0) && !gv[i]) sh.setText(L, row, 'NONE');
        });
    }
    /* 5.5.47: ช่องจอที่หนังไม่ออน → NONE (แบบที่ทีมทำ เฉพาะหนังที่ยังอยู่ใน Playlist วันนี้ ช่องที่มีค่าแล้วไม่แตะ) */ {
      const zs = b.zm && b.zm.get(String(r.nm).replace(/^#/, ''));
      if (zs)
        b.pcs.forEach((L, i) => {
          const nu = b.jc.get(L);
          if (nu == null || zs.includes(nu) || gv[i] || sh.has(L, row)) return;
          const s0 = sh.getS(L, row);
          sh.setNum(L, row, 0);
          sh.setS(
            L,
            row,
            ST.derive(s0 == null ? (b.bp != null ? b.bp : '0') : s0, 'jam0', {
              fill: 'FFD9D9D9',
              color: 'FF808080',
            }),
          );
        });
    }
    /* 5.5.97: BKJ ออนเฉพาะบางจอ → 0 พื้นเทาในช่องของจอที่ไม่ออน */ sh.setText(b.lc, row, r.nm);
    if (r.hash) sh.setS(b.lc, row, ST.derive(b.bl, YELk, { fill: YELo }));
    else sh.setS(b.lc, row, b.bl);
    if (b.kind !== 'keep') note(b, r, row);
    else if (r.raw) {
      sh.setText(b.nc, row, r.raw);
      sh.setS(b.nc, row, ST.derive(b.bn, 'red', { color: 'FFFF0000', right: true }));
    }
  };
  for (const c of [o.col1, o.col2]) if (c) MARK.x.add(String(c).toUpperCase().slice(-6));
  /* แถบรอบ 2 ที่ชีตมีอยู่แล้ว (สีต่างจากหัวตาราง): จำสไตล์ไว้ก่อนล้างแถว */
  const E2 =
      (two || CONTM) && !o.col2
        ? bars.find(
            ([r, d]) =>
              r > hr &&
              d &&
              +d >= +(CONTM ? P2 : P) &&
              +d <= +E &&
              sh.getS(b0.lc, r) != null &&
              sh.getS(b0.lc, r) !== b0.hs[1],
          )
        : null,
    SNAP = {};
  if (E2) {
    const a = Math.min(...B.map(b => col2n(b.nc))),
      z = PCZ;
    for (let c = a; c <= z; c++) {
      const L = n2col(c);
      SNAP[L] = sh.getS(L, E2[0]);
    }
  }
  const BS = new Set();
  for (const [br] of bars)
    for (const b of B)
      for (const c of [b.nc, ...b.pcs]) {
        const x = sh.getS(c, br);
        if (x != null && x !== b.bp && !b.bps.includes(x) && x !== b.bn && x !== b.be && x !== b.bl)
          BS.add(x);
      } /* สไตล์ของแถบเดิมทุกสี (รวมสีธีม) */
  for (const b of B) {
    const beNo = b.be == null || !ST.hasBorder(b.be);
    for (let r = S + 1; r <= Z; r++) {
      const ps0 = sh.getS(b.pc, r);
      {
        const ps = ps0;
        if (ps != null && (ps === b.hs[2] || MARK.test(ST.fillOf(ps)) || BS.has(ps))) sh.setS(b.pc, r, b.bp);
      }
      for (let i = 1; i < b.pcs.length; i++) {
        const ps = sh.getS(b.pcs[i], r);
        if (ps != null && (ps === b.hss[i] || MARK.test(ST.fillOf(ps)) || BS.has(ps)))
          sh.setS(b.pcs[i], r, b.bps[i]);
      }
      sh.clear(b.lc, r);
      sh.clear(b.nc, r);
      sh.setS(b.lc, r, beNo && ps0 != null && ST.hasBorder(ps0) && !ST.fillOf(ps0) ? b.bl : b.be);
      /* ช่องว่างไม่มีเส้น แต่ช่องนับข้างๆ เป็นตาราง (มีเส้น ไม่มีสี) → ใช้เส้นแบบแถวหนัง ให้ตารางต่อเนื่อง */ {
        const ns = sh.getS(b.nc, r);
        if (b.bn != null) sh.setS(b.nc, r, b.bn);
        else if (ns != null && (MARK.test(ST.fillOf(ns)) || BS.has(ns))) sh.setS(b.nc, r, null);
      }
    }
    if (b.kind === 'metro' && hr > FIRST && !frozen)
      for (let i = 0; i < hr - FIRST; i++) {
        const r = b.sp[i];
        if (r)
          (sh.setText(b.lc, FIRST + i, '#' + r.ad),
            sh.setS(b.lc, FIRST + i, ST.derive(b.bl, YELk, { fill: YELo })));
      }
  }
  /* แถบหัววันที่ให้ยาวเท่าแถบเดิมของชีต (เช่น Metro ที่มีช่องนับหลายจอ) */
  const c0 = Math.min(...B.map(b => col2n(b.nc))),
    c1 = PCZ,
    own = new Set(B.flatMap(b => [b.nc, b.lc, ...b.pcs])),
    HX = [];
  for (let c = c0; c <= c1; c++) {
    const L = n2col(c),
      st = sh.getS(L, hr);
    if (!own.has(L) && st != null && DKBo.test(ST.fillOf(st))) HX.push([L, st]);
  }
  for (const [L] of HX) {
    const base = modeF(sh, L, hr + 1, hr + 400, null, ST);
    for (let r = S + 1; r <= Z; r++) {
      const st = sh.getS(L, r);
      if (st != null && (MARK.test(ST.fillOf(st)) || BS.has(st))) sh.setS(L, r, base);
    }
  }
  /* สีแถบ: เลือกเองได้ ถ้าไม่เลือก รอบ 1 ใช้สีหัวตารางเดิม รอบ 2 ใช้สีของแถบรอบ 2 ที่ชีตมีอยู่แล้ว ถ้ายังไม่มีใช้ฟ้า 4472C4 */
  const R2 = {},
    KEEP2 = two && !o.col2 && F && +F >= +P;
  if ((two || CONTM) && !o.col2 && !KEEP2) {
    const e = E2;
    if (e) {
      for (const b of B) for (const c of [b.nc, b.lc, ...b.pcs]) R2[c] = SNAP[c];
      for (const [L] of HX) R2[L] = SNAP[L];
    }
  }
  const C2 = o.col2 || (PAL ? 'FF' + PAL.g : 'FF4472C4'),
    fx = (st, c, k) =>
      String(ST.fillOf(st) || '')
        .toUpperCase()
        .slice(-6) === String(c).toUpperCase().slice(-6)
        ? st
        : ST.derive(st, k + c, { fill: c });
  const hsx = (st, L, r2) => {
    if (st == null) return st;
    if (two || r2) {
      if (KEEP2) return st;
      return !o.col2 && L && R2[L] != null ? R2[L] : fx(st, C2, 'c2');
    }
    if (o.col1) return fx(st, o.col1, 'c1');
    return ISGo.test(ST.fillOf(st)) ? ST.derive(st, PAL ? 'nvy' + PAL.m : 'nvy', { fill: NAVYo }) : st;
  };
  const HXA = [...HX, ...B.flatMap(b => b.pcs.slice(1).map((L, i) => [L, b.hss[i + 1]]))].sort(
    (x, y) => col2n(x[0]) - col2n(y[0]),
  ); /* แถบวันที่คลุมทุกช่องวันที่ถ่ายของบล็อก (และคอลัมน์หัวสีเข้มอื่นที่เป็นส่วนของแถบ) */
  const hdr = (row, d) => {
    const r2 = CONTM && +d >= +P2;
    for (const [L, st] of HXA) {
      sh.clear(L, row);
      if (st != null) sh.setS(L, row, hsx(st, L, r2));
    }
    B.forEach((b, i) => {
      sh.clear(b.lc, row);
      if (i === 0 || BVAL) sh.setNum(b.nc, row, serial(d));
      else sh.setF(b.nc, row, B[i - 1].nc + row, serial(d));
      if (b.hs[0] != null) sh.setS(b.nc, row, hsx(b.hs[0], b.nc, r2));
      if (b.hs[1] != null) sh.setS(b.lc, row, hsx(b.hs[1], b.lc, r2));
      sh.clear(b.pc, row);
      if (b.hs[2] != null) sh.setS(b.pc, row, hsx(b.hs[2], b.pc, r2));
      if (b.hs[0] == null) {
        const bc = two || r2 ? C2 : o.col1 || NAVYo;
        sh.setS(b.nc, row, ST.derive(sh.getS(b.nc, row) || 0, 'bkd' + bc, { numFmt: 14, fill: bc }));
        for (const L of [b.lc, ...b.pcs])
          if (L) sh.setS(L, row, ST.derive(sh.getS(L, row) || 0, 'bkf' + bc, { fill: bc }));
      } else {
        const sc = sh.getS(b.nc, row);
        if (!ST.isDate(sc)) {
          const lf = String(ST.fillOf(sh.getS(b.lc, row) || 0) || ''),
            nf = String(ST.fillOf(sc) || '');
          sh.setS(
            b.nc,
            row,
            ST.derive(sc || 0, 'bkn' + (nf ? '' : lf), nf || !lf ? { numFmt: 14 } : { numFmt: 14, fill: lf }),
          );
        }
      } /* 4.8: ช่องวันที่ไม่มีรูปแบบวันที่ → ใส่รูปแบบวันที่ (และสีแถบตามช่องข้าง ๆ) */ /* 4.7: ใบเปล่า (ยังไม่มีแถบให้ดูแบบ) — แถบวันที่สีตามการตั้งค่า (ค่าเริ่มต้นน้ำเงินเข้มแบบที่ทีมใช้) + รูปแบบวันที่ */
      {
        const sc = sh.getS(b.nc, row),
          fl = String(ST.fillOf(sc || 0) || '').slice(-6),
          fc = ST.fcOf(sc || 0);
        if (
          /^[0-9A-F]{6}$/i.test(fl) &&
          0.299 * parseInt(fl.slice(0, 2), 16) +
            0.587 * parseInt(fl.slice(2, 4), 16) +
            0.114 * parseInt(fl.slice(4, 6), 16) <
            128 &&
          !/FFFFFF$/.test(fc) &&
          fc !== 'T0'
        )
          sh.setS(b.nc, row, ST.derive(sc || 0, 'wfont', { color: 'FFFFFFFF' }));
      } /* 5.5.14: ตัวเลขวันที่บนแถบสีเข้มเป็นสีขาว */
    });
  };
  hdr(S, P);
  const pad = (b, a, z) => {
    for (let row = a; row <= z; row++) {
      sh.setS(b.lc, row, ST.derive(b.bl, 'pad' + PADC, { fill: PADC, border: true }));
      b.pcs.forEach((L, i) =>
        sh.setS(
          L,
          row,
          ST.derive(b.bps[i] != null ? b.bps[i] : '0', 'pad' + PADC, { fill: PADC, border: true }),
        ),
      );
    }
  }; /* แถบสีฟ้าในช่องว่างต่อจากรายการที่สั้นกว่า */
  const mainLen = Math.max(0, ...B.map(b => b.main.length));
  for (const b of B) {
    b.main.forEach((r, i) => put(b, r, S + 1 + i));
    pad(b, S + 1 + b.main.length, S + mainLen);
  }
  let cur = S + 1 + mainLen;
  for (const k of dates) {
    const n = Math.max(...B.map(b => (b.grp.get(k) || []).length));
    hdr(cur, new Date(k));
    for (const b of B) {
      const g = b.grp.get(k) || [];
      g.forEach((r, i) => put(b, r, cur + 1 + i));
      pad(b, cur + 1 + g.length, cur + n);
    }
    cur += 1 + n;
  }
  if (TRAIL)
    hdr(
      cur,
      addD(new Date(Math.max(dates.length ? dates[dates.length - 1] : +P, dd)), 1),
    ); /* แถบว่างท้ายตาราง = วันถัดจากวันที่เติม (เติมวันที่ 2 → แถบ 3) */ /* ปิดท้ายด้วยแถบวันถัดไปเสมอ ไว้ใส่หนังของวันพรุ่งนี้ */
  if (o.off) {
    let row = cur + 2;
    for (const b of B) {
      let q = row;
      for (const r of b.rows.filter(x => x.off)) sh.setText(b.lc, q++, r.ad);
    }
  }
  {
    const cols = new Set();
    for (const b of B) {
      cols.add(b.lc);
      cols.add(b.nc);
      for (const L of b.pcs) cols.add(L);
    }
    for (const [L] of HXA) cols.add(L);
    const end = Math.max(Z, cur + 2);
    for (let r = Math.min(hr, FIRST); r <= end; r++) {
      const R = sh.row(r, false);
      if (!R) continue;
      for (const c of R.children) {
        const L = (c.getAttribute('r') || '').match(/[A-Z]+/);
        if (!L || !cols.has(L[0])) continue;
        const st = c.getAttribute('s');
        if (st == null && !c.firstChild) {
          const d = r > cur ? sh.defS(L[0], r) : null;
          if (d != null) c.setAttribute('s', d);
          continue;
        }
        /* 5.5.68: ช่องว่างใต้แถบสุดท้ายที่เวอร์ชันก่อนทำเส้นหาย → คืนแบบของคอลัมน์ */ c.setAttribute(
          's',
          ST.derive(st || 0, 'calibri', { fontName: 'Calibri' }),
        );
      }
    }
  } /* 5.5.18: ฟอนต์ Calibri ทุกใบตอนเติม */
  for (const b of B) for (const q of b.cnt.values()) for (const t of q) dropped += t.filter(Boolean).length;
  return {
    hr,
    S,
    H,
    P,
    E,
    two,
    contm: CONTM,
    trail: TRAIL,
    bval: BVAL,
    fold: B.map(b => ({ lc: b.lc, items: (b.ent || []).map(e => [e.nm, e.g]) })),
    fdrop,
    keep: KB.map(b => b.scr.c).join(', '),
    renew,
    back,
    frozen,
    noNotes,
    hist,
    dates: dates.length,
    later: B.reduce((n, b) => n + b.later.length, 0),
    rmkL: B.filter(b => b.rmk && b.rmk.length).map(b => [b.scr.c, b.rmk]),
    tailL: B.filter(b => b.tailFix && b.tailFix.size).map(b => [b.scr.c, [...b.tailFix]]),
    shfL: B.filter(b => b.shfD && b.shfD.length).map(b => [
      b.scr.c,
      [
        ...new Set(
          b.shfD.map(
            r =>
              r.ad + ' (เริ่ม ' + (r.sd ? thdS(r.sd) : '?') + ' สิ้นสุด ' + (r.ed ? thdS(r.ed) : '?') + ')',
          ),
        ),
      ],
    ]),
    badDL: B.map(b => [
      b.scr.c,
      [
        ...new Map(
          (b.badD || []).map(r => [
            r.ad,
            r.ad +
              ' (เริ่ม ' +
              thdS(r.bd.s) +
              ' หลังสิ้นสุด ' +
              thdS(r.bd.e) +
              (r.bd.nd
                ? ' → ใส่ตามวันที่ในชื่อหนัง ' + thdS(new Date(r.bd.nd))
                : r.bdG
                  ? ' → ใส่แล้วตามวันเริ่มออนแอร์ ' + thdS(new Date(r.bdG))
                  : ' → ยังไม่ใส่ เพราะวันเริ่มยังไม่ถึง') +
              ')',
          ]),
        ).values(),
      ],
    ]).filter(x => x[1].length),
    laterL: B.map(b => [b.scr.c, b.later.map(r => r.ad + (r.s ? ' (เริ่ม ' + r.s + ')' : ''))]).filter(
      x => x[1].length,
    ),
    ratioL: B.map(b => [b.scr.c, b.ratio]).filter(x => x[1].length),
    nostL: B.map(b => [b.scr.c, [...new Set(b.nostL || [])]]).filter(x => x[1].length),
    lateA,
    lateAL: B.map(b => [b.scr.c, [...new Set(b.lateAL || [])]]).filter(x => x[1].length),
    mergedL: B.map(b => [b.scr.c, [...new Set(b.mergedL || [])]]).filter(x => x[1].length),
    axL: B.map(b => [b.scr.c, [...new Set(b.axL || [])]]).filter(x => x[1].length),
    moved,
    dropped,
    cleared,
    kept,
    merged,
    gone,
    today,
    nost,
    W: dd,
    end: cur,
  };
}

/* ใบเช็คแบบใหม่ (3.4): แถวสูตรวิเคราะห์ (AVERAGE) แบบเดิมอยู่แถว 9 • แบบใหม่ (CCTV / MRT / Gateway X / Rama9 Connect / Air Traveller / THE 20) อยู่แถว 10 และตารางเริ่มแถว 17 หรือ 23
   ช่องสรุปรวมของสถานี MRT (=AVERAGE(E10:F10)) ไม่ใช่คอลัมน์ของจอ */
const JAM10 =
    /^=?\s*\(\s*\$?[A-Z]+\$?7\s*\+\s*\$?[A-Z]+\$?8\s*\)\s*\/\s*\(\s*\$?[A-Z]+\$?6\s*\)\s*\*\s*100\s*$/i,
  BLKAVG = f =>
    (/^=?\s*AVERAGE/i.test(f || '') && !/AVERAGE\(\s*\$?[A-Z]+\$?10\s*:/i.test(f)) ||
    JAM10.test(f || ''); /* 4.4: ชีต BKJ บางไฟล์ใช้สูตร =(E$7+E$8)/(E$6)*100 แทน AVERAGE */
const avRowOf = ws => {
  let r10 = false;
  for (const k of Object.keys(ws)) {
    const m = k.match(/^[A-Z]+(9|10)$/);
    if (!m || !ws[k].f) continue;
    if (!/^AVERAGE/.test(ws[k].f)) {
      if (m[1] === '10' && JAM10.test(ws[k].f)) r10 = true;
      continue;
    }
    if (m[1] === '9') return 9;
    if (BLKAVG(ws[k].f)) r10 = true;
  }
  return r10 ? 10 : 9;
};
const avCols = ws => {
  const R = avRowOf(ws),
    re = new RegExp('^([A-Z]+)' + R + '$'),
    av = [];
  for (const k of Object.keys(ws)) {
    const m = k.match(re);
    if (m && ws[k].f && (R === 9 ? /^AVERAGE/.test(ws[k].f) : BLKAVG(ws[k].f))) av.push(col2n(m[1]));
  }
  return av;
};
/* จับคู่ชีตแบบใหม่กับจอ: สถานี MRT ส่วนต่อขยาย 20 สถานี (สายสีน้ำเงินฝั่งท่าพระ–หลักสอง / เตาปูน–ท่าพระ) ใช้รายการ “ส่วนต่อขยาย” สถานีอื่นใช้ “18 สถานีเดิม” */
const MRTX = new Set(
  'ท่าพระ จรัญ13 จรัญฯ13 จรัญสนิทวงศ์13 ไฟฉาย บางขุนนนท์ บางยี่ขัน สิรินธร บางพลัด บางอ้อ บางโพ เตาปูน วัดมังกร สามยอด สนามไชย อิสรภาพ บางไผ่ บางหว้า เพชรเกษม48 ภาษีเจริญ บางแค หลักสอง'
    .split(' ')
    .map(s => nrm(s)),
);
const txt10 = (ws, cn) => {
    const g = a => cl((ws[a] || {}).v),
      T = [];
    for (const c of [cn - 1, cn]) for (let r = 11; r <= 14; r++) T.push(g(n2col(c) + r));
    return T;
  },
  ttl10 = (ws, sn) => nrm(sn + ' ' + ['A1', 'B1', 'C1', 'D1'].map(a => cl((ws[a] || {}).v)).join(' ')),
  lab10 = (ws, sn, cn) => txt10(ws, cn).filter(t => t && !/^CCTV$/i.test(t))[0] || sn,
  kind10 = (ws, sn, cn) => {
    const t = ttl10(ws, sn),
      b = nrm(txt10(ws, cn).join(' '));
    return /MRT/.test(t)
      ? 'Digital MRT'
      : /AIRTRAVELLERSERIES/.test(t + b)
        ? 'Air Traveller'
        : /THE20/.test(t)
          ? 'The 20'
          : /RAMA9CONNECT/.test(t)
            ? 'Rama9 Connect'
            : /GATEWAYX/.test(t)
              ? 'Gateway X'
              : /LAPLANB/.test(t)
                ? 'LA PlanB'
                : /AIRTRAVELL/.test(b)
                  ? 'Signature Max'
                  : venK(t, b);
  };
function screen10(ws, sn, cn) {
  const b = nrm(txt10(ws, cn).join(' ')),
    k = kind10(ws, sn, cn);
  if (VKS.has(k)) return venScreen(ws, sn, cn, k);
  const one = (m, re) => {
    const L = DB.filter(s => s.m === m && (!re || re.test(s.c)));
    return L.length === 1 || (!re && L.length) ? L[0] : null;
  };
  if (k === 'Digital MRT')
    return (
      one(k, MRTX.has(nrm(sn)) ? /ต่อขยาย|ใหม่/ : /เดิม/) || one(k, /^(?!.*(เดิม|ต่อขยาย|ใหม่))/)
    ); /* 5.6.4: Playlist MRT ที่มีรายการเดียว (ธ.ค. 69 ไม่แยก 18 สถานีเดิม / ส่วนต่อขยาย) ใช้กับทุกสถานี */
  if (k === 'Air Traveller')
    return one(k, /AIRPORTIN|TOAIRPORT/.test(b) ? /IN$/ : /CITYOUT|TOCITY/.test(b) ? /OUT$/ : /^$/);
  if (k === 'The 20' || k === 'Rama9 Connect' || k === 'Gateway X' || k === 'LA PlanB') return one(k);
  return null;
}
/* ----- โฟลเดอร์แยกรูป (ขั้นที่ 4) 4.2: แบบ Gallary แยกรูป\Pic @ สื่อ\10 Oct 2026 16-31\จอ\ชื่อหนัง (แบบเดิม แยกรูป\Pic @ สื่อ\จอ\10 OCT 26\16-31\ชื่อหนัง ยังอ่านได้ และสร้างต่อเฉพาะรอบที่เริ่มแบบเดิมไว้แล้ว)
   รอบ 1–15 = หนังใต้แถบวันที่ 1–15 ของใบเช็ค • รอบ 16–สิ้นเดือน = หนังใต้แถบ 16 ขึ้นไป (แบบที่ทีมทำ) • สร้างเฉพาะที่ยังไม่มี ไม่ลบ ไม่ย้าย ไม่เปลี่ยนชื่อ
   ช่วงวันที่ 16 ขึ้นไปเลือกได้ (3.10): rs = 'cur' รอบ 16–สิ้นเดือน (ค่าเริ่มต้น) / '1' รอบ 1–15 / 'both' ทั้ง 2 รอบ — รอบ 1–15 ข้ามจอที่ไม่มีหนังรอบนั้น
   upto = เอาหนังที่เริ่ม (แถบวันที่) ไม่เกินวันนี้ของเดือน 0 = ทั้งหมด • upto ก่อนวันที่ 16 ไม่สร้างรอบ 16
   จับคู่จอกับโฟลเดอร์: DGT / ID ดูรหัสหน้าชื่อโฟลเดอร์ • BKJ1_04 / BKJ2_20 ดูเลขจอในหัวคอลัมน์ • METRO_07 ดู 007 • จออื่น (So Bangkok, Twin Tube, The Big Y, BASE) ดูชื่อ ----- */
const pzFilm = (b, n, R) => !(R && R.t && (b.jam || b.metro) && /^#/.test(n));
/* 5.5.63–64: จอ BKJ / Metro รอบ 16–สิ้นเดือน ไม่สร้างโฟลเดอร์แถว # (#BANGKOK JAM_ETA / #EDA / #Traffic MTP …) • รอบ 1–15 ยังสร้างเหมือนเดิม • #Fast Ads / #Module ยังสร้างทุกรอบ */ const PMON =
    ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'],
  PMOD = ['#Fast Ads', '#Module ขาว', '#Module ดำ', '#Module สี'] /* 5.5: #Fast Ads ทุกจอ */,
  p2 = n => String(n).padStart(2, '0'),
  fsafe = n =>
    String(n)
      .replace(/[<>:"\/\\|?*\u0000-\u001f]/g, '_')
      .replace(/[\s.]+$/, '')
      .trim(),
  isMonD = n => /^\d{1,2}\s*[A-Za-z]{3}[A-Za-z]*\s*\d{2,4}$/.test(String(n).trim()),
  pck = c => String(c).replace(/-/g, '').toUpperCase(),
  pnm = t => nrm(t).replace(/^PIC/, '').replace(/^\d+/, '');
/* 5.5.27: กลุ่มจอ BKJ ตามใบเช็ค — ป้ายแถว 10 “BANGKOK JAM2_R” ก่อน แล้วชื่อชีต (BangkokJams2R / BANGKOK_JAM2_B) • ตัวอักษรอะไรก็ได้ (A / B / R …) */
const bkjAB = b => {
    if (!b || !b.jam) return '';
    const h = String((b.px && b.px.hd) || '').toUpperCase(),
      q =
        h.match(new RegExp('JAMS?\\s*' + b.jam + '\\s*[_.\\-]?\\s*([A-Z])(?![A-Z])')) ||
        String(b.sn)
          .toUpperCase()
          .replace(/[^A-Z0-9]/g, '')
          .match(new RegExp('(?:JAMS?|BKJ)' + b.jam + '([A-Z])(?![A-Z])'));
    return q ? q[1] : '';
  },
  abTag = (nm, ab) =>
    ab
      ? String(nm)
          .replace(/\s*\([A-Z]\)\s*$/i, '')
          .trim() +
        ' (' +
        ab +
        ')'
      : nm; /* ชื่อเดิม “… (A)” → “… (R)” ตามใบเช็ค */
const scrNum = v => {
  const q = String(v == null ? '' : v)
    .replace(/\s+/g, '')
    .match(/^(?:(?:BKJ|BANGKOKJAMS?)[12]?[_.\-]?|(?:LED)?METRO[_.\-]?)?0*(\d{1,3})$/i);
  return q ? +q[1] : null;
}; /* 5.5.25: 04 / BKJ1_04 / METRO_05 / LEDMETRO_002 / BANGKOKJAM2_01 → เลขจอ */
function picKey(n) {
  const s = String(n).trim(),
    c = codeOf(s);
  let m;
  if (c) return { code: pck(c) };
  if ((m = s.match(/^BKJ\s*([12])\s*_\s*(\d+)/i))) return { jam: m[1] + '_' + +m[2] };
  if ((m = s.match(/^METRO\s*_?\s*(\d+)/i))) return { metro: +m[1] };
  return { nm: pnm(s) };
}
function picId(ws, sn, lc) {
  const av = avCols(ws),
    cs = [];
  for (let c = col2n(lc) + 1; av.includes(c); c++) cs.push(c);
  const g = a => cl((ws[a] || {}).v),
    T = [],
    nums = [];
  let code = '';
  for (const c of cs) {
    const L = n2col(c);
    for (const r of [10, 11, 12]) {
      const t = g(L + r);
      if (!t) continue;
      T.push(t);
      if (!code) code = codeOf(t);
    }
    const n = scrNum(g(L + '10') || g(L + '11'));
    if (n != null) nums.push(n);
  }
  for (const r of [10, 11, 12]) {
    const t = g(lc + r);
    if (t) T.push(t);
  }
  const U = String(sn)
      .toUpperCase()
      .replace(/[^A-Z0-9]/g, ''),
    jm = !code && U.match(/(?:JAMS?|BKJ)([12])/);
  return {
    code: code ? pck(code) : '',
    jam: jm ? jm[1] : '',
    metro: !code && !jm && /METRO/.test(U),
    nums,
    labels: [...new Set(T.map(pnm))].filter(t => t.length >= 4),
    raw: T.find(t => codeOf(t)) || T[0] || '',
    media: mediaOf(sn) || '',
    px: {
      hd: g(lc + '10') || g(lc + '11'),
      cols: cs.map(c => {
        const L = n2col(c);
        return [10, 11, 12, 13].map(r => g(L + r));
      }),
      l11: g(lc + '11'),
      r11: cs.map(c => g(n2col(c) + '11')),
      r14: cs.map(c => g(n2col(c) + '14')),
    },
  };
} /* 5.5.30: แถว 11 / 14 = ชื่อจอของ MRT / The 20 / Air Traveller / Gateway X / Rama9 */ /* 5.5: หัวบล็อก + แถว 10–13 ของแต่ละคอลัมน์ (รหัส / Format / สถานที่ / เลขจอ) */
/* 5.5.30: แพคที่โครงใน Gallary ไม่เหมือน Plan B TV
   Digital MRT          → รอบ → “01_บางซื่อ(5)” (เลขสถานี_ชื่อ(จำนวนจอ)) → “001 บางซื่อ DBH-CC-01” (ชื่อจอแถว 14) → หนัง
   The 20               → รอบ → “1_เลียบทางด่วนพระราม 4 (มุ่งหน้าบางนา) มุม A” (แถว 14 + ป้ายแถว 11) → #Module / หนัง
   Air Traveller Series → รอบ → “Air Traveller Series (To Airport In) A” (แถว 14) → #Module / หนัง
   Digital Gateway X    → รอบ → “01_Sirat Expressway@Srinagarindra …” (ชื่อเดิมในโฟลเดอร์ ตามเลขหน้า) → หนัง
   Rama 9 Connected     → รอบ → #Module / หนัง (ไม่มีชั้นจอ) */
const FXP = {
    mrt: 'Pic @ Digital MRT',
    the20: 'Pic @ The 20',
    air: 'Pic @ Air Traveller Series',
    gwx: 'Pic @ Digital Gateway X',
    r9: 'Pic @ Rama 9 Connected',
  },
  FXMOD = ['#Module ขาว', '#Module ดำ', '#Module สี'],
  MRTST =
    '01 บางซื่อ 5|02 กำแพงเพชร 8|03 สวนจตุจักร 9|04 พหลโยธิน 10|05 ลาดพร้าว 9|06 รัชดาภิเษก 6|07 สุทธิสาร 4|08 ห้วยขวาง 6|09 ศูนย์วัฒนธรรม 7|10 พระราม9 7|11 เพชรบุรี 10|12 สุขุมวิท 10|13 ศูนย์ประชุมแห่งชาติสิริกิติ์ 5|14 คลองเตย 2|15 ลุมพินี 4|16 สีลม 3|17 สามย่าน 5|18 หัวลำโพง 4|19 ท่าพระ 2|20 จรัญ13 2|21 ไฟฉาย 2|22 บางขุนนนท์ 2|23 บางยี่ขัน 2|24 สิรินธร 2|25 บางพลัด 2|26 บางอ้อ 2|27 บางโพ 2|28 เตาปูน 1|29 วัดมังกร 1|30 สามยอด 1|31 สนามไชย 1|32 อิสรภาพ 1|33 บางไผ่ 2|34 บางหว้า 2|35 เพชรเกษม48 2|36 ภาษีเจริญ 2|37 บางแค 2|38 หลักสอง 2'
      .split('|')
      .map(x => x.split(' ')),
  mrtN = v =>
    String(v || '')
      .replace(/^\d+_/, '')
      .replace(/\(\d+\)\s*$/, '')
      .replace(/[\sฯ.()]/g, ''),
  fxKind = b => {
    const U = nrm(b.sn);
    if (/^THE20/.test(U)) return 'the20';
    if (/AIRTRAVEL/.test(U)) return 'air';
    if (/GATEWAYX/.test(U)) return 'gwx';
    if (/^RAMA9/.test(U)) return 'r9';
    const r = (b.px && b.px.r14) || [];
    return r.length && r.every(v => /^\d{3}(?:-\d+)?\s+\S/.test(v || '')) ? 'mrt' : '';
  },
  fxCtx = res => {
    const c = new Map();
    for (const r of res || [])
      for (const b of r.fold || [])
        if (fxKind(b) === 'mrt')
          for (const v of b.px.r14) {
            const st = mrtN(String(v).trim().split(/\s+/)[1]);
            if (!c.has(st)) c.set(st, new Set());
            c.get(st).add(String(v).trim());
          }
    return c;
  },
  fxScr = (b, k, ctx) => {
    const X = b.px || {},
      T = v => pzT(v),
      r14 = X.r14 || [],
      r11 = X.r11 || [];
    if (k === 'the20')
      return [
        [
          T(r14[0]) + ' ' + T(X.l11),
          { nm: 'FX|the20|' + nrm(r14[0]) + nrm(X.l11) },
          [T(r14[0]) + (T(X.l11) ? ' ' + T(X.l11) : '')],
          FXMOD,
        ],
      ];
    if (k === 'air') return [[T(r14[0]), { nm: 'FX|air|' + nrm(r14[0]) }, [T(r14[0])], FXMOD]];
    if (k === 'r9') return [[FXP.r9, { nm: 'FX|r9' }, [], FXMOD]];
    if (k === 'gwx')
      return r14
        .map((v, i) => {
          const a = T(r11[i]),
            z = T(v),
            q = a.match(/^(\d+)_/);
          return a || z
            ? [
                a + (z ? '@' + z : ''),
                { nm: 'FX|gwx|' + (q ? +q[1] : nrm(a + z)) },
                [a + (z ? '@' + z : '')],
                [],
              ]
            : null;
        })
        .filter(Boolean);
    if (k === 'mrt')
      return r14
        .map(v => {
          const scr = T(v),
            st = scr.split(/\s+/)[1] || '',
            t = MRTST.find(x => mrtN(x[1]) === mrtN(st)),
            n = ((ctx && ctx.get(mrtN(st))) || new Set()).size || (t ? +t[2] : 0);
          return scr
            ? [
                scr,
                { nm: 'FX|mrt|' + scr.split(/\s+/)[0] },
                [(t ? t[0] + '_' + t[1] : st) + (n ? '(' + n + ')' : ''), scr],
                [],
              ]
            : null;
        })
        .filter(Boolean);
    return [];
  },
  fxPick = (k, j, kids, want) => {
    if (!kids || !kids.length || !want) return null;
    const N = kids.map(x => x[0]);
    if (k === 'mrt' && j === 1)
      return (
        N.find(n => n === want) || N.find(n => n.split(/\s+/)[0] === String(want).split(/\s+/)[0]) || null
      );
    if (k === 'mrt') return N.find(n => /^\d+_/.test(n) && mrtN(n) === mrtN(want)) || null;
    if (k === 'gwx' || k === 'the20') {
      const q = String(want).match(/^(\d+)_/);
      return q
        ? N.find(n => {
            const z = n.match(/^(\d+)_/);
            return z && +z[1] === +q[1];
          }) || null
        : null;
    }
    if (k === 'air') return N.find(n => n.toLowerCase() === String(want).toLowerCase()) || null;
    return null;
  },
  fxModL = n => fsafe(n).toLowerCase().replace(/^#\s+/, '#'); /* “# Module ขาว” = “#Module ขาว” */
/* zip + โฟลเดอร์ที่เลือก: ชื่อเดิมของแพคใหม่ (ชั้นแรกในรอบล่าสุดที่มีโฟลเดอร์) */
async function fxIdx(RF, W) {
  const D = new Date(W),
    y = D.getUTCFullYear(),
    m = D.getUTCMonth(),
    h = D.getUTCDate() >= 16 ? 2 : 1,
    o = {};
  for (const k of Object.keys(FXP)) {
    const L = RF.filter(r => r.pp.length && nrm(r.pp[r.pp.length - 1]) === nrm(FXP[k])).sort(
      (a, b) => b.y * 24 + b.m * 2 + b.hf - (a.y * 24 + a.m * 2 + a.hf),
    );
    if (!L.length) continue;
    let best = null;
    for (const r of L) {
      if (r.y * 24 + r.m * 2 + r.hf > y * 24 + m * 2 + h) continue;
      if (!r.kids) r.kids = await picDirs(r.h);
      if (r.kids.length) {
        best = r.kids;
        break;
      }
    }
    o[k] = { best };
  }
  return o;
}
const picDirs = async h => {
  const o = [];
  for await (const [n, x] of h.entries()) if (x.kind === 'directory') o.push([n, x]);
  return o;
};
/* 4.2: แบบโฟลเดอร์ Gallary — แพค → รอบ (“10 Oct 2026 16-31” = เดือน ปี ช่วงวันในชื่อเดียว) → จอ → หนัง
   แบบเดิม — แพค → จอ → 10 OCT 26 → 16-31 → หนัง (ยังอ่านได้ และสร้างต่อแบบเดิมเฉพาะรอบที่เริ่มแบบเดิมไว้แล้ว) */
const rndF = n => {
  const q = String(n)
    .trim()
    .match(/^(\d{1,2})\s+([A-Za-z]{3,9})\.?\s+(\d{4}|\d{2})\s+(\d{1,2})\s*-\s*(\d{1,2})$/);
  if (!q) return null;
  const mi = PMON.indexOf(q[2].slice(0, 3).toUpperCase()),
    a = +q[4],
    b = +q[5];
  if (mi < 0 || !((a === 1 && b === 15) || (a === 16 && b >= 28 && b <= 31))) return null;
  return { y: q[3].length === 2 ? 2000 + +q[3] : +q[3], m: mi, hf: a === 16 ? 2 : 1, mon: q[2], yy: q[3] };
};
const rndK = (y, m, h) => y + '-' + m + '-' + h;
/* ชื่อโฟลเดอร์รอบใหม่ตามแบบที่โฟลเดอร์รอบอื่นใช้อยู่ (ตัวพิมพ์ของเดือน ปี 2 / 4 หลัก) ค่าเริ่มต้น “10 Oct 2026 16-31” */
const rndName = (y, m, h, smp) => {
  const M = PMON[m],
    ld = new Date(Date.UTC(y, m + 1, 0)).getUTCDate(),
    mon =
      smp && /^[A-Z]+$/.test(smp.mon)
        ? M
        : smp && /^[a-z]+$/.test(smp.mon)
          ? M.toLowerCase()
          : M[0] + M.slice(1).toLowerCase(),
    yy = smp && smp.yy.length === 2 ? String(y).slice(-2) : String(y);
  return p2(m + 1) + ' ' + mon + ' ' + yy + ' ' + (h === 2 ? '16-' + ld : '1-15');
};
/* ป้ายแพคในชื่อโฟลเดอร์จอ (40B) (40R) (80B) (80R) ให้ตรงกับแพคที่จะสร้าง • แพคอื่น (CITY / Other) ไม่มีป้าย */
const pkTag = n => {
  const s = nrm(n);
  return /40BLUE/.test(s)
    ? '40B'
    : /40RED/.test(s)
      ? '40R'
      : /80BLUE/.test(s)
        ? '80B'
        : /80RED/.test(s)
          ? '80R'
          : '';
};
const reTag = (name, pk) => {
  const t = pkTag(pk),
    n = String(name);
  if (/\((?:40|80)\s*[BR]\)/i.test(n))
    return n
      .replace(/\s*\((?:40|80)\s*[BR]\)/i, t ? ' (' + t + ')' : '')
      .replace(/\s{2,}/g, ' ')
      .trim();
  if (!t) return n;
  const m = n.match(
    /^(.*?)((?:\s*\([^()]*\))+)\s*$/,
  ); /* ไม่มีป้ายแพค → ใส่ก่อนวงเล็บท้ายชื่อ เช่น “… (16-9)” → “… (40R) (16-9)” */
  return m ? m[1].trim() + ' (' + t + ')' + m[2] : n.trim() + ' (' + t + ')';
};
const sameK = (a, b) => JSON.stringify(a) === JSON.stringify(b);
/* โฟลเดอร์จอในโฟลเดอร์แยกรูป (ลึกไม่เกิน 3 ชั้น) จอปิดถาวร และโฟลเดอร์รอบแบบ Gallary
   S = จอ: แบบเดิม {path, h, k, hm, kids, ph, pp} • แบบ Gallary {g: true, path, k, ph, pp, rounds: รอบ → โฟลเดอร์จอในรอบนั้น, name = ชื่อล่าสุด} */
async function picScreens(root, onDir) {
  /* 5.5.74: onDir(จำนวนโฟลเดอร์ที่อ่านแล้ว, ชื่อ) — บอกความคืบหน้า (ไดรฟ์เครือข่ายอ่านช้า) */
  let nd = 0;
  const ls = async h => {
    const o = await picDirs(h);
    nd++;
    if (onDir) await onDir(nd, h.name);
    return o;
  };
  const S = [],
    shut = [],
    RF = [],
    tops = [];
  const walk = async (h, path, dep) => {
    for (const [n, x] of await ls(h)) {
      if (dep === 0) tops.push([n, x]);
      const rf = rndF(n);
      if (rf) {
        RF.push({ ...rf, name: n, h: x, ph: h, pp: path });
        continue;
      }
      if (isMonD(n)) continue;
      if (dep === 0 && /ปิดถาวร/.test(n)) {
        for (const [c] of await ls(x)) shut.push(picKey(c));
        continue;
      }
      const k = picKey(n),
        kids = await ls(x),
        hm = kids.some(([c]) => isMonD(c));
      if (k.code || k.jam || k.metro != null || hm)
        S.push({ path: [...path, n], h: x, k, hm, kids, ph: h, pp: path });
      else if (dep < 2) await walk(x, [...path, n], dep + 1);
    }
  };
  const rr = rndF(root.name); /* เลือกโฟลเดอร์รอบ (เช่น 10 Oct 2026 16-31) มาเลย → จอข้างในเป็นจอของรอบนั้น */
  if (rr) RF.push({ ...rr, name: root.name, h: root, ph: null, pp: [] });
  else await walk(root, [], 0);
  const G = new Map();
  for (const r of RF)
    for (const [n, x] of await ls(r.h)) {
      if (/^#/.test(n) || isMonD(n) || rndF(n)) continue;
      /* 5.5.20: โฟลเดอร์ “Pic @ …” ที่ข้างในเป็นจอย่อย (ไม่มี #Fast Ads / #Module / โฟลเดอร์หนัง) เช่น Pic @ BASE → 1. SCREEN A - B • จอย่อย = จอ */
      let subs = null;
      if (/^Pic\s*@/i.test(n)) {
        const ks = await ls(x);
        if (ks.length && !ks.some(([c]) => /^#/.test(c) || /_/.test(c))) subs = ks;
      }
      for (const [nn, xx, mid, mh] of subs ? subs.map(([c, h]) => [c, h, n, x]) : [[n, x, '', null]]) {
        const k = picKey(nn),
          gk = r.pp.join('/') + '|' + (mid ? mid + '/' : '') + JSON.stringify(k),
          o = r.y * 24 + r.m * 2 + r.hf,
          pth = mid ? [...r.pp, mid, nn] : [...r.pp, nn];
        let e = G.get(gk);
        if (!e)
          G.set(
            gk,
            (e = {
              g: true,
              path: pth,
              h: null,
              k,
              hm: false,
              kids: [],
              ph: r.ph,
              pp: r.pp,
              rounds: new Map(),
              name: nn,
              last: -1,
              mid,
            }),
          );
        e.rounds.set(rndK(r.y, r.m, r.hf), { h: xx, name: nn, rf: r, mh });
        if (o > e.last) {
          e.last = o;
          e.name = nn;
          e.path = pth;
        }
      }
    }
  for (const e of G.values()) S.push(e);
  return { S, shut, RF, tops };
}
/* จอของบล็อกในใบเช็ค → โฟลเดอร์จอ: [ชื่อที่แสดง, คีย์, โฟลเดอร์ (null = ไม่เจอ)] */
function picTg(b, S) {
  const best = (L, media) => {
    if (!L.length) return null;
    const w = L.filter(s => s.hm || s.g),
      C = w.length ? w : L;
    return C.find(s => media && nrm(s.path.join(' ')).includes(nrm(media))) || C[0];
  };
  if (b.code)
    return [
      [
        b.code,
        { code: b.code },
        best(
          S.filter(s => s.k.code === b.code),
          b.media,
        ),
      ],
    ];
  if (b.jam)
    return b.nums.map(n => [
      'BKJ' + b.jam + '_' + p2(n),
      { jam: b.jam + '_' + n },
      best(
        S.filter(s => s.k.jam === b.jam + '_' + n),
        '',
      ),
    ]);
  if (b.metro)
    return b.nums.map(n => [
      'METRO_' + p2(n),
      { metro: n },
      best(
        S.filter(s => s.k.metro === n),
        '',
      ),
    ]);
  const L = S.filter(
    s =>
      s.k.nm &&
      s.k.nm.length >= 4 &&
      b.labels.some(
        t =>
          s.k.nm === t || (t.length >= 6 && s.k.nm.includes(t)) || (s.k.nm.length >= 6 && t.includes(s.k.nm)),
      ),
  );
  return [[b.labels[0] || b.sn, null, best(L, '')]];
}
/* ----- 5.5: โครงโฟลเดอร์แยกรูปจากใบเช็คอย่างเดียว (ไม่ต้องเลือกโฟลเดอร์) — ดาวน์โหลดเป็น .zip
   แบบ Gallary: Pic @ แพค → รอบ (11 Nov 2026 1-15) → จอ → #Fast Ads / #Module ขาว / ดำ / สี / หนังทุกเรื่องของรอบ
   ชื่อจอ = จากหัวบล็อกในใบเช็ค: DGT / ID “รหัส สถานที่ (40B) (Format)” • BKJ “BKJ1_04 @ สถานที่” (BKJ2 ต่อท้าย (A) / (B) ตามชีต) • METRO “METRO_07 @ สถานที่”
   Signature Max “Pic @ ชื่อจอ” (BASE → Pic @ BASE / 1. SCREEN A - B) • แพคไม่รู้ (ไม่ใช่ Plan B TV / CITY / Spare / BKJ / Metro / Signature) ไม่ใส่ บอกไว้ ----- */
const PZP = {
  '40Blue': 'Pic @ Plan B TV 40 BLUE',
  '40Red': 'Pic @ Plan B TV 40 RED',
  '80Blue': 'Pic @ Plan B TV 80 BLUE',
  '80Red': 'Pic @ Plan B TV 80 RED',
  CITY: 'Pic @ City TV',
  Spare: 'Pic @ Other',
}; /* 5.5.39: Gallary เปลี่ยนชื่อ “Pic @ CITY TV 25” → “Pic @ City TV” (โครงเก่ายังหาเจอผ่าน PKM) */
const pzT = v =>
  String(v == null ? '' : v)
    .replace(/[\\/:*?"<>|\u0000-\u001f]/g, '')
    .replace(/\s+/g, ' ')
    .trim();
const pzDb = c => {
  const D = sdb();
  if (!D || !c) return null;
  const k = sdbK(c);
  return D.rows.find(x => x.k === k) || null;
};
const pzPack = b => {
  if (PZP[b.media]) return PZP[b.media];
  if (b.jam) return 'Pic @ Bangkok Jams ' + b.jam;
  if (b.metro) return 'Pic @ Metro LED';
  {
    const fk = fxKind(b);
    if (fk) return FXP[fk];
  } /* 5.5.30 */
  const u = nrm(b.sn + ' ' + ((b.px && b.px.hd) || ''));
  if (/SIGNATURE|SOBANGKOK|TWINTUBE|BIGY|BASE/.test(u)) return 'Pic @ Signature Max';
  const d = b.code && pzDb(b.code),
    md = d && mediaOf(d.pk || '');
  return PZP[md] || '';
}; /* ชีตไม่บอกแพค (เช่น ชีต PBTV) → แพคตามฐานข้อมูลจอ (ถ้าใส่ไว้) */
/* จอในบล็อก → [[รหัสที่แสดง, คีย์, ชื่อโฟลเดอร์ทีละชั้น]] */
function pzScr(b, pack, ctx) {
  const fk = fxKind(b);
  if (fk) return fxScr(b, fk, ctx);
  const X = b.px || { hd: '', cols: [] },
    t = pkTag(pack),
    num = v => scrNum(v),
    out = [];
  if (b.code) {
    for (const r of X.cols) {
      const i = r.findIndex((v, j) => j < 3 && codeOf(v));
      if (i < 0) continue;
      const code = codeOf(r[i]),
        d = pzDb(code),
        cf = v =>
          pzT(v)
            .replace(/^\(+|\)+$/g, '')
            .replace(/\s+/g, ''),
        [f1, l1] = pzT(r[i + 1]) ? [r[i + 1], r[i + 2]] : [r[i + 2], r[i + 3]],
        fm = cf(f1) || cf(d && d.fmt),
        lc =
          pzT(l1) ||
          pzT(
            d && d.loc,
          ); /* 5.5.29: ใบเปล่าบางแบบ แถวถัดจากรหัสว่าง (Format / สถานที่ เลื่อนลง 1 แถว) */ /* ใบเช็คไม่มีสถานที่ / Format → ใช้จากฐานข้อมูลจอ */
      return [
        [
          code,
          { code: b.code },
          [
            code +
              (lc ? ' ' + lc : '') +
              (t ? ' (' + t + ')' : '') +
              (fm && !codeOf(fm) ? ' (' + fm + ')' : ''),
          ],
        ],
      ];
    }
    return [[b.code, { code: b.code }, [b.code]]];
  }
  if (PZP[b.media]) {
    const r = X.cols.find(r => r[1] || r[3]) || [],
      fm = pzT(r[2])
        .replace(/^\(+|\)+$/g, '')
        .replace(/\s+/g, ''),
      lc = pzT(r[3]) || pzT(r[1]); /* จอไม่มีรหัส เช่น Eastin Makkasan (80R) (Eastin) */
    return lc
      ? [[lc, { nm: nrm(r[1] || lc) }, [lc + (t ? ' (' + t + ')' : '') + (fm ? ' (' + fm + ')' : '')]]]
      : [];
  }
  if (b.jam || b.metro) {
    const ab = bkjAB(b);
    for (const r of X.cols) {
      const a = num(r[0]),
        n = a != null ? a : num(r[1]);
      if (n == null) continue;
      const lc = pzT(r.slice(a != null ? 1 : 2).find(v => v && num(v) == null && !codeOf(v)) || ''),
        id = b.jam ? 'BKJ' + b.jam + '_' + p2(n) : 'METRO_' + p2(n);
      out.push([
        id,
        b.jam ? { jam: b.jam + '_' + n } : { metro: n },
        [id + (lc ? ' @ ' + lc : '') + (ab ? ' (' + ab + ')' : '')],
      ]);
    }
    return out;
  }
  const hd = pzT(X.hd) || pzT(b.sn);
  if (/BASE/.test(nrm(b.sn)) || /^BASE/.test(nrm(hd))) {
    const q = hd.toUpperCase().replace(/\s*-\s*/g, ' - '),
      m = q.match(/SCREEN\s+([A-Z])\b/),
      i = m ? m[1].charCodeAt(0) - 64 : 0;
    return [[hd, { nm: 'BASE|' + nrm(hd) }, ['Pic @ BASE', (i ? i + '. ' : '') + q]]];
  }
  return [[hd, { nm: nrm(hd) }, ['Pic @ ' + hd]]];
}
function pzPlan(W, res, rs, upto, X) {
  /* 5.5.1: X = {S, shut, dir} จากโฟลเดอร์ที่เลือก (อ่านอย่างเดียว) → ชื่อจอตามโฟลเดอร์ที่มีอยู่ (ชื่อเดิมทุกตัวอักษร • แก้ป้ายแพคเฉพาะจอที่อยู่คนละแพค) */ const D =
      new Date(W),
    y = D.getUTCFullYear(),
    m = D.getUTCMonth(),
    two = D.getUTCDate() >= 16,
    cut = Date.UTC(y, m, 16),
    RS = (two ? (rs === '1' ? [false] : rs === 'both' ? [false, true] : [true]) : [false])
      .map(t => ({ t, h: t ? 2 : 1, cur: t === two }))
      .filter(R => !(upto > 0 && R.t && upto < 16)),
    capT = upto > 0 ? Date.UTC(y, m, upto + 1) : Infinity,
    m0 = Date.UTC(y, m, 1),
    m1 = Date.UTC(y, m + 1, 1);
  const T = new Map(),
    skip = [],
    closed = [],
    FXC = fxCtx(res); /* 5.5.30: จำนวนจอต่อสถานี MRT */
  for (const r of res || [])
    for (const b of r.fold || []) {
      const pack = pzPack(b);
      if (!pack) {
        skip.push({ f: r.name, sn: b.sn, id: b.code ? codeOf(b.raw) || b.code : '' });
        continue;
      }
      const fs = RS.map(R => [
        ...new Set(
          (b.items || [])
            .filter(
              ([n, g, , , pre]) => n && (pre || (R.t ? g >= cut : g < cut)) && g < capT && g >= m0 && g < m1,
            )
            .map(([n]) => String(n).trim())
            .filter(n => n && pzFilm(b, n, R)),
        ),
      ]);
      const fk = fxKind(b),
        Ls = pzScr(b, pack, FXC),
        T0 = X && !fk ? picTg(b, X.S) : [];
      for (let [id, key, path, mods] of Ls) {
        let ns = 'ck';
        if (fk) {
          const I = X && X.fx && X.fx[fk],
            p0 = I && fxPick(fk, 0, I.best, path[0]);
          if (p0) {
            path = [p0, ...path.slice(1)];
            ns = 'fd';
          }
        } /* 5.5.30: แพคใหม่ → ชื่อเดิมในโฟลเดอร์ที่เลือก */ else if (X) {
          const t =
              T0.find(x => x[1] && sameK(x[1], key)) ||
              (Ls.length === 1 && T0.length === 1 && !T0[0][1] ? T0[0] : null),
            z = t && t[2];
          if (z) {
            const g = z.g ? (z.mid ? [z.mid, z.name] : [z.name]) : z.path.slice(z.pp.length ? 1 : 0);
            if (g.length) {
              if (z.pp.length && nrm(z.pp[0]) !== nrm(pack)) g[g.length - 1] = reTag(g[g.length - 1], pack);
              const ab = bkjAB(b);
              if (ab && z.g && !RS.some(R => z.rounds.has(rndK(y, m, R.h))))
                g[g.length - 1] = abTag(
                  g[g.length - 1],
                  ab,
                ); /* 5.5.27: รอบนี้ยังไม่มีโฟลเดอร์ → กลุ่ม (R) / (B) ตามใบเช็ค ไม่ใช่ตามรอบก่อน */
              path = g;
              ns = 'fd';
            }
          } else if (X.shut.some(q => sameK(q, key))) {
            closed.push({ f: r.name, sn: b.sn, id });
            continue;
          }
        }
        const k = (pack + '/' + path.join('/')).toLowerCase(),
          e = T.get(k) || {
            id,
            pack,
            path,
            ns,
            films: RS.map(() => new Set()),
            src: new Set(),
            mods: mods || PMOD,
          };
        fs.forEach((L, i) => L.forEach(f => e.films[i].add(f)));
        e.src.add(r.name + ' • ' + b.sn);
        T.set(k, e);
      }
    }
  const list = [];
  for (const e of T.values())
    RS.forEach((R, i) => {
      if (!R.cur && !e.films[i].size)
        return; /* รอบ 1–15 ที่จอนี้ไม่มีหนัง ไม่ทำ (แบบเดียวกับตอนสร้างลงโฟลเดอร์) */
      const sub = [...(e.mods || PMOD), ...[...e.films[i]].sort((a, b) => a.localeCompare(b, 'th'))]
        .map(fsafe)
        .filter(Boolean);
      list.push({
        id: e.id,
        pack: e.pack,
        ns: e.ns,
        rnd: rndName(y, m, R.h, null),
        path: e.path.map(fsafe),
        sub: [...new Map(sub.map(x => [x.toLowerCase(), x])).values()],
        films: e.films[i].size,
        src: [...e.src],
      });
    });
  list.sort(
    (a, b) =>
      a.pack.localeCompare(b.pack) ||
      a.rnd.localeCompare(b.rnd) ||
      a.path.join('/').localeCompare(b.path.join('/'), 'th'),
  );
  const dirs = new Set();
  for (const x of list) {
    let p = '';
    for (const q of [x.pack, x.rnd, ...x.path]) {
      p += (p ? '/' : '') + q;
      dirs.add(p.toLowerCase());
    }
    for (const q of x.sub) dirs.add((p + '/' + q).toLowerCase());
  }
  const cs = new Map();
  for (const x of list) cs.set((x.pack + '/' + x.path.join('/')).toLowerCase(), x.ns);
  return {
    list,
    skip,
    closed,
    dir: X ? X.dir : '',
    cnt: {
      fd: [...cs.values()].filter(v => v === 'fd').length,
      ck: [...cs.values()].filter(v => v === 'ck').length,
    },
    n: dirs.size,
    rounds: [...new Set(list.map(x => x.rnd))].sort(),
    scr: new Set(list.map(x => (x.pack + '/' + x.path.join('/')).toLowerCase())).size,
    upto: capT < Infinity ? upto : 0,
  };
}
async function pzZip(P) {
  const z = new JSZip(),
    seen = new Set(),
    add = p => {
      const l = p.toLowerCase();
      if (!seen.has(l)) {
        seen.add(l);
        z.folder(p);
      }
    };
  for (const x of P.list) {
    const base = [x.pack, x.rnd, ...x.path].join('/');
    add(base);
    for (const q of x.sub) add(base + '/' + q);
  }
  return z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
/* 5.5: จอที่ยังไม่มีโฟลเดอร์เลย (ตอนสร้างลงโฟลเดอร์) → ตั้งชื่อจากใบเช็ค แล้วสร้างแบบ Gallary ในโฟลเดอร์แพค (ต้องมีโฟลเดอร์แพคนั้นอยู่แล้ว) */
function picNew(b, id, k, tops) {
  const pack = pzPack(b);
  if (!pack || !tops.length) return null;
  const top =
    tops.find(([n]) => nrm(n) === nrm(pack)) ||
    (PKM[b.media] && tops.find(([n]) => PKM[b.media].test(nrm(n))));
  if (!top) return null;
  const L = pzScr(b, pack),
    e = L.find(x => x[0] === id) || (L.length === 1 ? L[0] : null);
  if (!e || (e[2].length !== 1 && e[2].length !== 2)) return null;
  const two = e[2].length === 2; /* 5.5.20: จอย่อย (Pic @ BASE / 1. SCREEN A - B) */
  return {
    g: true,
    syn: true,
    path: [top[0], ...e[2]],
    h: null,
    k: k || e[1],
    hm: false,
    kids: [],
    ph: top[1],
    pp: [top[0]],
    rounds: new Map(),
    name: e[2][e[2].length - 1],
    mid: two ? e[2][0] : '',
    last: -1,
  };
}
/* แพคตามสื่อของชีต (จอแยก) → โฟลเดอร์แพคชั้นบนสุด เช่น 40Blue → “Pic @ Plan B TV 40 BLUE”, Spare → “Pic @ Other” */
const PKM = {
  '40Blue': /40BLUE/,
  '40Red': /40RED/,
  '80Blue': /80BLUE/,
  '80Red': /80RED/,
  CITY: /CITYTV/,
  Spare: /OTHER|SPARE/,
}; /* 5.5.39: CITY ต้องเป็น CITY TV — ไม่ให้ไปโดน “Pic @ BTS & City Sync” */
async function picPlan(root, W, res, rs, upto) {
  const D = new Date(W),
    y = D.getUTCFullYear(),
    m = D.getUTCMonth(),
    two = D.getUTCDate() >= 16,
    cut = Date.UTC(y, m, 16),
    ld = new Date(Date.UTC(y, m + 1, 0)).getUTCDate(),
    monN = p2(m + 1) + ' ' + PMON[m] + ' ' + String(y).slice(-2),
    rndN = two ? '16-' + ld : '1-15',
    RS = (two ? (rs === '1' ? [false] : rs === 'both' ? [false, true] : [true]) : [false])
      .map(t => ({
        t,
        h: t ? 2 : 1,
        cur: t === two,
        rndN: t ? '16-' + ld : '1-15',
        isRnd: n =>
          t ? /^16\s*-\s*(2[89]|3[01])$/.test(String(n).trim()) : /^0?1\s*-\s*15$/.test(String(n).trim()),
      }))
      .filter(R => !(upto > 0 && R.t && upto < 16)),
    capT = upto > 0 ? Date.UTC(y, m, upto + 1) : Infinity,
    m0 = Date.UTC(y, m, 1),
    m1 = Date.UTC(y, m + 1, 1); /* เฉพาะหนังของเดือนนี้ */
  const { S, shut, RF, tops } = await picScreens(root),
    rr0 = !!rndF(root.name);
  const smp = RF.slice().sort((a, b) => b.y * 24 + b.m * 2 + b.hf - (a.y * 24 + a.m * 2 + a.hf))[0] || null;
  const T = new Map(),
    miss = [],
    closed = [];
  const FXG = new Map(),
    FXC = fxCtx(res); /* 5.5.30: แพคใหม่ (MRT / The 20 / Air Traveller / Gateway X / Rama9) ทำแยกด้านล่าง */
  for (const r of res || [])
    for (const b of r.fold || []) {
      const fk = fxKind(b);
      if (fk) {
        const fs0 = RS.map(R => [
          ...new Set(
            (b.items || [])
              .filter(
                ([n, g, , , pre]) =>
                  n && (pre || (R.t ? g >= cut : g < cut)) && g < capT && g >= m0 && g < m1,
              )
              .map(([n]) => String(n).trim())
              .filter(Boolean),
          ),
        ]);
        for (const [id, key, path, mods] of fxScr(b, fk, FXC)) {
          const gk = fk + '|' + JSON.stringify(key),
            e = FXG.get(gk) || { fk, id, key, path, mods, films: RS.map(() => new Set()), src: new Set() };
          fs0.forEach((L, i) => L.forEach(f => e.films[i].add(f)));
          e.src.add(r.name + ' • ' + b.sn);
          FXG.set(gk, e);
        }
        continue;
      }
      const fs = RS.map(R => [
        ...new Set(
          (b.items || [])
            .filter(
              ([n, g, , , pre]) => n && (pre || (R.t ? g >= cut : g < cut)) && g < capT && g >= m0 && g < m1,
            )
            .map(([n]) => String(n).trim())
            .filter(n => n && pzFilm(b, n, R)),
        ),
      ]);
      for (let [id, k, s] of picTg(b, S)) {
        if (!s) {
          if (k && shut.some(x => sameK(x, k))) {
            closed.push({ f: r.name, sn: b.sn, id });
            continue;
          }
          const ns = rr0 ? null : picNew(b, id, k, tops); /* 5.5 */
          if (!ns) {
            miss.push({ f: r.name, sn: b.sn, id });
            continue;
          }
          s = ns;
        }
        const key = JSON.stringify(s.k) + '|' + (PKM[b.media] ? b.media : ''),
          e = T.get(key) || {
            s,
            media: PKM[b.media] ? b.media : '',
            films: RS.map(() => new Set()),
            src: new Set(),
          };
        if (!e.ab) e.ab = bkjAB(b); /* 5.5.27 */
        fs.forEach((L, i) => L.forEach(f => e.films[i].add(f)));
        e.src.add(r.name + ' • ' + b.sn);
        T.set(key, e);
      }
    }
  const oldR = new Map();
  const oldRound = async (z, R) => {
    const ck = z.path.join('/') + '|' + R.h;
    if (oldR.has(ck)) return oldR.get(ck);
    const mon = z.kids.find(([n]) => {
      const q = String(n)
        .trim()
        .match(/^(\d{1,2})\s*([A-Za-z]{3})[A-Za-z]*\s*(\d{2,4})$/);
      return q && PMON.indexOf(q[2].toUpperCase()) === m && +q[3] % 100 === y % 100;
    });
    const v = { mon, md: mon ? mon[1] : null, rd: null };
    if (v.md)
      for (const [n, x] of await picDirs(v.md))
        if (R.isRnd(n)) {
          v.rd = x;
          break;
        }
    oldR.set(ck, v);
    return v;
  };
  const pkOld =
    new Map(); /* แพคที่รอบนี้เริ่มแบบเดิมไว้แล้ว (มีจอที่มีโฟลเดอร์รอบนี้แบบเดิม) → สร้างต่อแบบเดิมจนจบรอบ */
  const oldPkg = async (pp, R) => {
    const ck = pp.join('/') + '|' + R.h;
    if (pkOld.has(ck)) return pkOld.get(ck);
    let v = false;
    for (const z of S)
      if (!z.g && z.pp.join('/') === pp.join('/') && (await oldRound(z, R)).rd) {
        v = true;
        break;
      }
    pkOld.set(ck, v);
    return v;
  };
  const rfOf = (pp, R) =>
    RF.find(r => r.pp.join('/') === pp.join('/') && r.y === y && r.m === m && r.hf === R.h) || null;
  const plan = [];
  for (const e of T.values()) {
    const all = S.filter(z => sameK(z.k, e.s.k)),
      gs = all.filter(z => z.g),
      os = all.filter(z => !z.g);
    const pkMedia = e.media ? tops.find(([n]) => PKM[e.media].test(nrm(n))) : null;
    const prefer = L => (pkMedia && L.find(z => z.pp[0] === pkMedia[0])) || (L.includes(e.s) ? e.s : L[0]);
    let mkMonDone = false;
    for (let i = 0; i < RS.length; i++) {
      const R = RS[i],
        rk = rndK(y, m, R.h);
      if (!R.cur && !e.films[i].size) continue; /* รอบ 1–15 ที่จอนี้ไม่มีหนัง ไม่สร้าง */
      let P = null;
      const gHave = gs.filter(z => z.rounds.has(rk));
      if (gHave.length) {
        const z = prefer(gHave),
          q = z.rounds.get(rk);
        P = {
          lay: 'B',
          base: z.ph,
          pp: z.pp,
          chain: [[q.rf.name, q.rf.h, 'rnd'], ...(z.mid ? [[z.mid, q.mh, 'scr']] : []), [q.name, q.h, 'scr']],
          fin: q.h,
          label: q.name,
        }; /* 5.5.20: จอย่อย */
      } else {
        let oz = null,
          oq = null;
        for (const z of [prefer(os), ...os].filter(Boolean)) {
          const q = await oldRound(z, R);
          if (q.rd) {
            oz = z;
            oq = q;
            break;
          }
        }
        if (!oz)
          for (const z of [prefer(os), ...os].filter(Boolean))
            if (await oldPkg(z.pp, R)) {
              oz = z;
              oq = await oldRound(z, R);
              break;
            }
        if (oz) {
          P = {
            lay: 'A',
            base: oz.h,
            pp: oz.path,
            chain: [
              [oq.mon ? oq.mon[0] : monN, oq.md, 'mon'],
              [oq.rd ? oq.rd.name : R.rndN, oq.rd, 'rnd'],
            ],
            fin: oq.rd,
            label: oz.path[oz.path.length - 1],
            mkMonOnce: !oq.md && !mkMonDone,
          };
          if (!oq.md) mkMonDone = true;
        } else {
          /* แบบ Gallary: แพค = ตามสื่อของชีต (จอแยก) หรือแพคที่จอนี้อยู่ล่าสุด • ชื่อโฟลเดอร์จอ = ชื่อในรอบก่อนของแพคนั้น หรือชื่อที่มีอยู่ (แก้ป้ายแพคให้ตรง) */
          const gz = gs.slice().sort((a, b) => b.last - a.last);
          let pp, ph;
          if (pkMedia) {
            pp = [pkMedia[0]];
            ph = pkMedia[1];
          } else {
            const z = gz[0] || prefer(os) || e.s;
            pp = z.pp;
            ph = z.ph;
          }
          const inG = gz.find(z => z.pp.join('/') === pp.join('/')),
            inO = os.find(z => z.pp.join('/') === pp.join('/')),
            name = abTag(
              inG
                ? inG.name
                : inO
                  ? inO.path[inO.path.length - 1]
                  : reTag(
                      (gz[0] && gz[0].name) || e.s.path[e.s.path.length - 1],
                      pp[pp.length - 1] || root.name,
                    ),
              e.ab,
            ) /* 5.5.27: รอบใหม่ BKJ → (R) / (B) ตามใบเช็ค */,
            rf = rfOf(pp, R);
          const mid = (inG && inG.mid) || (!inG && !inO && ((gz[0] && gz[0].mid) || e.s.mid)) || '';
          let mh = null; /* 5.5.20: จอย่อย → สร้าง Pic @ BASE / 1. SCREEN A - B */
          if (mid && rf) {
            try {
              mh = await rf.h.getDirectoryHandle(mid);
            } catch (_) {}
          }
          P = {
            lay: 'B',
            base: ph,
            pp,
            chain: [
              [rf ? rf.name : rndName(y, m, R.h, smp), rf ? rf.h : null, 'rnd'],
              ...(mid ? [[fsafe(mid), mh, 'scr']] : []),
              [fsafe(name), null, 'scr'],
            ],
            fin: null,
            label: name,
          };
        }
      }
      if (!P.base && !P.chain[0][1]) {
        miss.push({
          f: [...e.src][0] || '',
          sn:
            'เลือกโฟลเดอร์รอบ “' +
            root.name +
            '” ไว้ — สร้างรอบอื่นไม่ได้ ให้เลือกโฟลเดอร์ชั้นบน (ที่มี Pic @ …)',
          id: P.label,
        });
        continue;
      }
      const have = new Set();
      if (P.fin) for await (const [n] of P.fin.entries()) have.add(n.toLowerCase());
      const need = [],
        nn = new Set();
      for (const n of [...PMOD, ...[...e.films[i]].sort((a, b) => a.localeCompare(b, 'th'))]) {
        const f = fsafe(n),
          l = f.toLowerCase();
        if (!f || have.has(l) || nn.has(l)) continue;
        if (n === PMOD[0] && [...have].some(h => /^#\s*fast[\s_-]*ads?$/.test(h)))
          continue; /* 5.5: มี #Fast_ads อยู่แล้ว ไม่สร้างซ้ำ */
        nn.add(l);
        need.push([n, f]);
      }
      const ch = P.chain;
      plan.push({
        s: e.s,
        src: [...e.src],
        lay: P.lay,
        base: P.base,
        bk: P.pp.join('/'),
        chain: ch.map(([n, h, t]) => [n, h, t]),
        label: P.label,
        have: [...new Set([...PMOD, ...e.films[i]].map(n => fsafe(n).toLowerCase()))].filter(l => have.has(l))
          .length,
        disp: [...P.pp, ...ch.map(c => c[0])].join(' › '),
        mk: ch.filter(c => !c[1] && (c[2] !== 'mon' || P.mkMonOnce)).map(c => [c[2], c[0]]),
        mon: P.lay === 'A' ? ch[0][0] : '',
        rnd: ch[P.lay === 'A' ? 1 : 0][0],
        mkMon: P.lay === 'A' && !ch[0][1],
        mkRnd: !ch[P.lay === 'A' ? 1 : 0][1],
        mkScr: P.lay === 'B' && !ch[1][1],
        need,
        films: e.films[i].size,
        r: R.rndN,
        cur: R.cur,
        syn: !!e.s.syn,
      });
    }
  }
  /* 5.5.30: แพคใหม่ — รอบ → ชั้นจอตามแบบของแพค (ชื่อเดิมในรอบนี้ หรือรอบล่าสุดที่มีโฟลเดอร์) → #Module / หนัง */
  if (FXG.size) {
    const DC = new Map(),
      dirs = async h => {
        if (!h) return null;
        if (!DC.has(h)) DC.set(h, await picDirs(h));
        return DC.get(h);
      };
    for (const e of FXG.values()) {
      const pk = FXP[e.fk];
      let top = rr0 ? null : tops.find(([n]) => nrm(n) === nrm(pk)) || null,
        pp = top ? [top[0]] : [];
      if (!top && !rr0 && nrm(root.name) === nrm(pk)) {
        top = [root.name, root];
        pp = [];
      }
      if (!top) {
        miss.push({
          f: [...e.src][0] || '',
          sn: 'ไม่มีโฟลเดอร์ “' + pk + '” ในโฟลเดอร์ที่เลือก',
          id: e.path.join(' / ') || pk,
        });
        continue;
      }
      const RFp = RF.filter(q => q.pp.join('/') === pp.join('/')).sort(
        (a, b) => b.y * 24 + b.m * 2 + b.hf - (a.y * 24 + a.m * 2 + a.hf),
      );
      for (let i = 0; i < RS.length; i++) {
        const R = RS[i];
        if (!R.cur && !e.films[i].size) continue;
        const rf = RFp.find(q => q.y === y && q.m === m && q.hf === R.h) || null;
        let best = null;
        for (const q of RFp) {
          if (q.y * 24 + q.m * 2 + q.hf > y * 24 + m * 2 + R.h) continue;
          const ks = await dirs(q.h);
          if (ks && ks.length) {
            best = ks;
            break;
          }
        }
        const chain = [[rf ? rf.name : rndName(y, m, R.h, smp), rf ? rf.h : null, 'rnd']];
        let parent = rf ? rf.h : null;
        for (let j = 0; j < e.path.length; j++) {
          const want = e.path[j],
            here = await dirs(parent),
            pick = fxPick(e.fk, j, here, want) || (j === 0 ? fxPick(e.fk, 0, best, want) : null),
            hit = here && pick ? here.find(([n]) => n === pick) : null;
          chain.push([fsafe(hit ? hit[0] : pick || want), hit ? hit[1] : null, 'scr']);
          parent = hit ? hit[1] : null;
        }
        const have = new Set(((await dirs(parent)) || []).map(([n]) => fxModL(n))),
          need = [],
          nn = new Set();
        for (const n of [...e.mods, ...[...e.films[i]].sort((a, b) => a.localeCompare(b, 'th'))]) {
          const f = fsafe(n),
            l = fxModL(n);
          if (!f || have.has(l) || nn.has(l)) continue;
          nn.add(l);
          need.push([n, f]);
        }
        const label = e.path.length ? e.path[e.path.length - 1] : pk;
        plan.push({
          s: { k: e.key, syn: false },
          src: [...e.src],
          lay: 'B',
          base: top[1],
          bk: pp.join('/'),
          chain,
          label,
          have: [...new Set([...e.mods, ...e.films[i]].map(fxModL))].filter(l => have.has(l)).length,
          disp: [...pp, ...chain.map(c => c[0])].join(' › '),
          mk: chain.filter(c => !c[1]).map(c => [c[2], c[0]]),
          mon: '',
          rnd: chain[0][0],
          mkMon: false,
          mkRnd: !chain[0][1],
          mkScr: chain.slice(1).some(c => !c[1]),
          need,
          films: e.films[i].size,
          r: R.rndN,
          cur: R.cur,
          syn: false,
        });
      }
    }
  }
  plan.sort((a, b) => a.disp.localeCompare(b.disp, 'th') || (a.r < b.r ? -1 : a.r > b.r ? 1 : 0));
  const mk = new Set();
  for (const p of plan) {
    let k = p.bk;
    for (const [n, h] of p.chain) {
      k += '/' + n;
      if (!h) mk.add(k.toLowerCase());
    }
  }
  return {
    plan,
    miss,
    closed,
    two,
    monN,
    rndN,
    rounds: RS.map(R => R.rndN),
    upto: capT < Infinity ? upto : 0,
    scr: T.size + FXG.size,
    dir: root.name,
    lay: { A: plan.filter(p => p.lay === 'A').length, B: plan.filter(p => p.lay === 'B').length },
    n: plan.reduce((t, p) => t + p.need.length, 0) + mk.size,
    have: plan.reduce((t, p) => t + p.have, 0),
  };
}
/* สร้างตามแผน: โฟลเดอร์ที่ยังไม่มีตามลำดับชั้น (รอบ / จอ / เดือน) แล้วโฟลเดอร์หนัง — ไม่ลบ ไม่ย้าย ไม่เปลี่ยนชื่อ */
async function picMake(P) {
  let n = 0;
  const bad = [],
    C = new Map(),
    c = { rnd: 0, scr: 0, mon: 0, film: 0, mod: 0 }; /* 4.2.1: นับแยกชนิด */
  for (const p of P.plan) {
    if (!p.need.length && !p.chain.some(c => !c[1])) continue;
    try {
      let h = p.base,
        k = p.bk;
      for (const [nm, hh, ty] of p.chain) {
        k += '/' + nm;
        if (hh) {
          h = hh;
          continue;
        }
        const kk = k.toLowerCase();
        if (C.has(kk)) h = C.get(kk);
        else {
          h = await h.getDirectoryHandle(nm, { create: true });
          C.set(kk, h);
          n++;
          if (ty in c) c[ty]++;
        }
      }
      for (const [q, f] of p.need) {
        try {
          await h.getDirectoryHandle(f, { create: true });
          n++;
          c[PMOD.includes(q) ? 'mod' : 'film']++;
        } catch (_) {
          bad.push(p.label + ' / ' + f);
        }
      }
    } catch (_) {
      bad.push(p.disp);
    }
  }
  return { n, bad, c };
}
/* ----- อ่านรายชื่อหนังจากใบเช็คที่เติมแล้ว ไม่ต้องใช้ Playlist (3.11) — ใช้สร้างโฟลเดอร์แยกรูปจากใบเช็คอย่างเดียว อ่านอย่างเดียว ไม่เขียนลงใบเช็ค
   จอ = คอลัมน์ก่อนรหัสจอ DGT / ID (แถว 10–12) และก่อนคอลัมน์ผลวิเคราะห์แรกของแต่ละช่วง (BKJ / Metro / จอที่ไม่มีรหัส) แบบเดียวกับตอนเติม
   หัววันที่ = ตัวเลขแรกในคอลัมน์หน้าชื่อหนัง แถว 14–40 • แถบวันที่ = แถวที่คอลัมน์หน้าชื่อหนังเป็นวันที่ (สูตร =C25 อ่านจากช่องต้นทาง) • หนังใต้แถบ = เริ่มวันนั้น ----- */
async function chkFold(f) {
  const R = await chkRead(f, { blank: 1 }),
    fold =
      []; /* 5.5.29: ชีตใบเปล่า (ยังไม่มีรายการหนัง) → จอก็สร้างโฟลเดอร์ได้ (พร้อม #Fast Ads / #Module และแถว # ของจอ) */
  const none =
    R.sheets.some(x => x.blocks.length) &&
    R.sheets.every(
      x => x.blank || x.blocks.every(b => !b.items.some(i => !i[4])),
    ); /* 5.5.66: ทั้งไฟล์ไม่มีหนังเลย แต่มีแถบวันที่แล้ว (ใบเปล่าแบบเก่า) → ถือเป็นใบเปล่า อ่านจอได้ */
  for (const x of R.sheets)
    for (const b of x.blocks)
      if (b.items.some(i => !i[4]) || x.blank || none)
        fold.push({
          sn: x.sn,
          lc: b.lc,
          items: b.items
            .filter(i => !RMK(i[0]))
            .map(i => [durTail(i[0]), ...(none && !x.blank ? [null, ...i.slice(2)] : i.slice(1))]),
          /* 5.5.31 • 5.5.33 */ blank: x.blank || none ? 1 : 0,
          ...picId(x.ws, x.sn, b.lc),
        });
  return { fold, mx: R.mx };
}
async function chkRead(f, o) {
  const sheets = [];
  let mx = 0;
  const wb = XLSX.read(f.buf, { type: 'array' }),
    zip = await JSZip.loadAsync(f.buf.slice(0));
  const wx = new DOMParser().parseFromString(
      await zip.file('xl/workbook.xml').async('string'),
      'application/xml',
    ),
    rels = new DOMParser().parseFromString(
      await zip.file('xl/_rels/workbook.xml.rels').async('string'),
      'application/xml',
    );
  const rid = {};
  for (const r of rels.getElementsByTagName('Relationship'))
    rid[r.getAttribute('Id')] = r.getAttribute('Target');
  const path = {};
  for (const s of wx.getElementsByTagNameNS(NS, 'sheet')) {
    const t = rid[s.getAttributeNS(RNS, 'id')];
    path[s.getAttribute('name')] = t.startsWith('/') ? t.slice(1) : 'xl/' + t;
  }
  for (const sn of wb.SheetNames) {
    if (notChk(sn) || /^(ANALYSIS|X+)$/.test(sn.toUpperCase().replace(/[^A-Z]/g, ''))) continue;
    const ws = wb.Sheets[sn],
      av = avCols(ws).sort((x, y) => x - y);
    if (!av.length) continue;
    const cs = new Set(av.filter(c => !av.includes(c - 1)));
    for (const rw of [11, 10, 12]) {
      let hit = 0;
      for (const k of Object.keys(ws)) {
        const m = k.match(new RegExp('^([A-Z]+)' + rw + '$'));
        if (m && codeOf(ws[k].v)) {
          cs.add(col2n(m[1]));
          hit++;
        }
      }
      if (hit) break;
    }
    if (mediaOf(sn))
      for (const cn of av) {
        const raw = cl((ws[n2col(cn) + '11'] || {}).v);
        if (raw && nrm(raw).length >= 3) cs.add(cn);
      }
    const L = [...cs]
      .filter(c => c > 2)
      .sort((a, b) => a - b)
      .map(c => {
        const sc = [];
        for (let k = c; av.includes(k); k++) sc.push(k);
        if (!sc.length) sc.push(c);
        return {
          lc: n2col(c - 1),
          nc: n2col(c - 2),
          items: [],
          cs: sc,
          cn: sc.map(k => scrNum(cl((ws[n2col(k) + '10'] || {}).v) || cl((ws[n2col(k) + '11'] || {}).v))),
        };
      });
    if (!L.length)
      continue; /* cs = ช่องวันที่ถ่ายของแต่ละจอ (คอลัมน์ผลวิเคราะห์ติดกันหลังชื่อหนัง) cn = เลขจอที่หัวคอลัมน์ */
    const zx = path[sn] && zip.file(path[sn]),
      sh = zx ? new Sheet(await zx.async('string')) : null;
    const fOf = (c, r) => {
      const x = ws[c + r];
      if (x && typeof x.f === 'string') return x.f;
      const e = sh && sh.cell(c, r, false),
        q = e && e.getElementsByTagNameNS(NS, 'f')[0];
      return q ? q.textContent : null;
    };
    const num = (c, r, k = 0) => {
      const x = ws[c + r];
      if (x && typeof x.v === 'number') return x.v;
      const fm = k < 4 && fOf(c, r),
        m = fm && fm.replace(/^=/, '').match(/^\$?([A-Z]{1,3})\$?(\d+)\s*(?:([+-])\s*(\d+))?$/);
      if (m) {
        const v = num(m[1], +m[2], k + 1);
        if (v != null) return v + (m[3] ? (m[3] === '-' ? -1 : 1) * +m[4] : 0);
      }
      return null;
    };
    const inB = n => n != null && n > 20000 && n < 80000,
      vOf = (c, r) => {
        const x = ws[c + r];
        return x ? cl(x.v) : '';
      };
    let hr = 0;
    for (const b of L) {
      for (let r = 14; r <= 40 && !hr; r++) {
        const x = ws[b.nc + r];
        if (x && x.t === 'n' && !x.f && inB(x.v)) hr = r;
      }
      if (hr) break;
    }
    if (!hr) {
      const WSH = (wb.Workbook && wb.Workbook.Sheets) || [],
        hid = !!(WSH[wb.SheetNames.indexOf(sn)] || {})
          .Hidden; /* 5.5.29: o.blank = ชีตยังไม่มีแถบวันที่ (ใบเปล่า) ก็ส่งจอกลับไป ไม่มีหนัง (ชีตที่ซ่อนไว้ไม่เอา) */
      if (o && o.blank && !hid) {
        for (const b of L)
          for (let r = 12; r <= 45; r++) {
            const nm = vOf(b.lc, r);
            if (
              nm &&
              /^#/.test(nm) &&
              !FASTN.test(nm) &&
              !/^#\s*module/i.test(nm) &&
              !b.items.some(i => i[0] === nm)
            )
              b.items.push([nm, null, r, 0, 1]);
          }
        sheets.push({ sn, ws, sh, blocks: L, blank: 1 });
      }
      continue;
    }
    const rg = ws['!ref'] ? XLSX.utils.decode_range(ws['!ref']) : null,
      end = Math.min(rg ? rg.e.r + 1 : hr + 1500, hr + 1500),
      hy = s2d(num(L.find(b => inB(num(b.nc, hr))).nc, hr)).getUTCFullYear();
    const barD = r => {
      let v = num(L[0].nc, r);
      if (!inB(v)) {
        v = null;
        if (!L.some(b => vOf(b.lc, r)))
          for (const b of L.slice(1)) {
            const n = num(b.nc, r);
            if (inB(n)) {
              v = n;
              break;
            }
          }
      }
      if (v == null) return null;
      const d = s2d(v);
      return Math.abs(d.getUTCFullYear() - hy) === 1 ? Date.UTC(hy, d.getUTCMonth(), d.getUTCDate()) : +d;
    };
    {
      let g0 = null;
      for (let r = hr; r <= hr + 3 && g0 == null; r++)
        g0 =
          barD(
            r,
          ); /* 5.5.25: แถว # เหนือแถบวันที่แรก (เช่น #BANGKOK JAM_ETA / #Traffic MTP) = รายการประจำของจอ ใช้ทุกรอบ */
      if (g0 != null)
        for (let r = hr - 1; r >= 14; r--) {
          let any = false;
          for (const b of L) {
            const nm = vOf(b.lc, r);
            if (nm && /^#/.test(nm) && !FASTN.test(nm) && !/^#\s*module/i.test(nm)) {
              b.items.push([nm, g0, r, 0, 1]);
              any = true;
            }
          }
          if (!any) break;
        }
    }
    let g = null;
    for (let r = hr; r <= end; r++) {
      const d = barD(r);
      if (d != null) {
        g = d;
        continue;
      }
      if (g == null) continue;
      for (const b of L) {
        const nm = vOf(b.lc, r);
        if (!nm || /^ออก(วันที่)?\s*\d/.test(nm) || FASTN.test(nm)) continue;
        const ox = vOf(b.nc, r).match(/^ออก(?:วันที่)?\s*(\d{1,2})/);
        let ed = 0;
        if (ox) {
          const G = new Date(g),
            dd = +ox[1];
          ed = Date.UTC(G.getUTCFullYear(), G.getUTCMonth() + (dd < G.getUTCDate() ? 1 : 0), dd);
        }
        b.items.push([nm, g, r, ed]);
        if (g > mx) mx = g;
      }
    }
    sheets.push({ sn, ws, sh, blocks: L });
  }
  const sx = zip.file('xl/styles.xml'); /* 5.5.19: สไตล์ของไฟล์ (ดูสีช่องวันที่ถ่าย) */
  return {
    sheets,
    mx,
    sty: sx ? mkStyles(new DOMParser().parseFromString(await sx.async('string'), 'application/xml')) : null,
  };
}
/* ----- ใส่วันที่ถ่ายจากโฟลเดอร์แยกรูป (3.12) อ่านรูปอย่างเดียว เขียนเฉพาะช่องวันที่ถ่ายที่ยังว่างในใบเช็ค
   แถวหนังใต้แถบวันที่ 1–15 → โฟลเดอร์รอบ 1-15 (ไม่มีรูปที่ใช้ได้ ดู 16-30 / 16-31 ด้วย รวมหนังชื่อซ้ำที่ต่อสัญญา 3.12.3), ใต้แถบ 16 ขึ้นไป → 16-30 / 16-31
   วันที่ที่ใช้ได้ = เดือนเดียวกัน ไม่ก่อนวันที่หนังขึ้น และไม่หลังวันที่ออก (3.12.2) • ชื่อโฟลเดอร์หนัง = ชื่อหนังในใบเช็ค (แบบที่ระบบสร้าง)
   วันที่ถ่าย = วันที่ล่าสุดในรูป (EXIF — รูปที่ไม่มีวันที่ถ่ายในไฟล์ไม่เดา บอกไว้ให้ตรวจ) ที่อยู่ในรอบนั้น และไม่ก่อนวันที่หนังขึ้น • อ่านรูปไม่เกิน 6 รูปต่อโฟลเดอร์ ----- */
async function exifDay(file) {
  try {
    const b = new DataView(await file.slice(0, 131072).arrayBuffer());
    if (b.byteLength < 4 || b.getUint16(0) !== 0xffd8) return 0;
    let o = 2;
    while (o + 4 < b.byteLength) {
      const mk = b.getUint16(o),
        len = b.getUint16(o + 2);
      if (mk === 0xffe1 && b.getUint32(o + 4) === 0x45786966) {
        const t = o + 10,
          le = b.getUint16(t) === 0x4949,
          u16 = p => b.getUint16(t + p, le),
          u32 = p => b.getUint32(t + p, le);
        const rd = (ifd, tag) => {
          const n = u16(ifd);
          for (let i = 0; i < n; i++) {
            const e = ifd + 2 + i * 12;
            if (u16(e) === tag) return e;
          }
          return -1;
        };
        const str = e => {
          const c = u32(e + 4),
            off = c > 4 ? u32(e + 8) : e + 8;
          let s = '';
          for (let i = 0; i < c - 1; i++) s += String.fromCharCode(b.getUint8(t + off + i));
          return s;
        };
        const i0 = u32(4);
        let s = '';
        const ex = rd(i0, 0x8769);
        if (ex >= 0) {
          const e = rd(u32(ex + 8), 0x9003);
          if (e >= 0) s = str(e);
        }
        if (!s) {
          const e = rd(i0, 0x0132);
          if (e >= 0) s = str(e);
        }
        const q = s.match(/(\d{4}):(\d\d):(\d\d)/);
        return q && +q[1] > 2000 ? Date.UTC(+q[1], q[2] - 1, +q[3]) : 0;
      }
      if ((mk & 0xff00) !== 0xff00) break;
      o += 2 + len;
    }
  } catch (_) {}
  return 0;
}
const IMGX = /\.(jpe?g|png|heic|heif|webp)$/i,
  RND1 = n => /^0?1\s*-\s*15$/.test(String(n).trim()),
  RND2 = n => /^16\s*-\s*(2[89]|3[01])$/.test(String(n).trim());
/* 5.5.19: ช่องวันที่ถ่ายแบบของทีม = พื้นดำ ตัวเลขขาว (ใบเช็คจริงทุกใบ) • shotOk = สไตล์นี้เป็นพื้นเข้ม + ตัวอักษรสีอ่อนอยู่แล้ว */
const shotOk = (ST, st) => {
  if (!ST || st == null) return false;
  const d = ST.doc,
    g = n => d.getElementsByTagNameNS(NS, n)[0],
    xf = g('cellXfs').children[+st || 0];
  if (!xf) return false;
  const lum = h => {
    h = String(h).slice(-6);
    return (
      0.299 * parseInt(h.slice(0, 2), 16) +
      0.587 * parseInt(h.slice(2, 4), 16) +
      0.114 * parseInt(h.slice(4, 6), 16)
    );
  };
  const fl = g('fills').children[+xf.getAttribute('fillId') || 0],
    pf = fl && fl.getElementsByTagNameNS(NS, 'patternFill')[0];
  if (!pf || (pf.getAttribute('patternType') || 'none') === 'none') return false;
  const fg = pf.getElementsByTagNameNS(NS, 'fgColor')[0];
  if (!fg) return false;
  const th = fg.getAttribute('theme'),
    tn = +(fg.getAttribute('tint') || 0),
    rgb = fg.getAttribute('rgb'),
    ix = fg.getAttribute('indexed');
  const dk = th != null ? (th === '1' || th === '3') && tn < 0.35 : rgb ? lum(rgb) < 100 : ix === '8';
  if (!dk) return false;
  const fc = ST.fcOf(st);
  return fc === 'T0' || fc === 'T2' || (/^[0-9A-F]{6,8}$/.test(fc) && lum(fc) > 160);
};
const SHOTBW = { fill: 'FF000000', color: 'FFFFFFFF', fontName: 'Calibri', center: true };
/* 5.5.75: ตัวเลือกโฟลเดอร์ที่จับเวลา — หน้าต่างเลือกปิดแล้ว (หน้าเว็บได้โฟกัสกลับ) แต่ Chrome ยังไม่ส่งโฟลเดอร์มาเกิน 6 วินาที → บอกให้ใช้แบบอัปโหลด */
let SHOTPK = false,
  SHOTSLOW = false,
  SHOTUP = false;
/* 5.5.76: Chrome เปิดหน้าต่างเลือกไฟล์ได้ทีละอัน — ถ้าโฟลเดอร์ที่เลือกก่อนหน้า (ไดรฟ์เครือข่าย) ยังเปิดไม่เสร็จ ปุ่มเลือกไฟล์อื่นจะกดไม่ขึ้น → บอกเหตุแทนการเงียบ */
const pkStuck = () =>
  SHOTPK || SHOTUP
    ? 'Chrome ยังเปิดโฟลเดอร์ที่เลือกไว้ก่อนหน้านี้ไม่เสร็จ (ไดรฟ์เครือข่ายอ่านช้า) — ระหว่างนี้ Chrome จะไม่เปิดหน้าต่างเลือกไฟล์อื่น รอสักครู่ หรือกด F5 โหลดหน้าใหม่ แล้วเลือกโฟลเดอร์ที่เล็กลง'
    : '';
async function shotPick(st) {
  let done = false,
    tm = null;
  const onF = () => {
    if (done) return;
    clearTimeout(tm);
    tm = setTimeout(() => {
      if (done) return;
      SHOTSLOW = true;
      MQN = 'warn';
      note =
        'Chrome ยังไม่ส่งโฟลเดอร์ที่เลือกมาให้ระบบ — ไดรฟ์เครือข่ายบางแห่งเปิดแบบนี้ไม่ได้ ใช้ปุ่ม “เลือกแบบอัปโหลดโฟลเดอร์” แทน';
      view();
    }, 6000);
  };
  SHOTPK = true;
  addEventListener('focus', onF);
  try {
    return await showDirectoryPicker({ id: 'pic', mode: 'read', ...fsAt(st) });
  } finally {
    done = true;
    SHOTPK = false;
    clearTimeout(tm);
    removeEventListener('focus', onF);
  }
}
/* รายการไฟล์จาก input webkitdirectory → โฟลเดอร์เสมือน (entries / getFile แบบเดียวกับ File System Access) — มีเฉพาะโฟลเดอร์ที่มีรูป */
function vDir(files) {
  let root = null;
  const mk = (d, n) => {
    let x = d.kids.get(n);
    if (!x) {
      x = { kind: 'directory', name: n, kids: new Map() };
      d.kids.set(n, x);
    }
    return x;
  };
  for (const f of files) {
    const p = String(f.webkitRelativePath || f.name)
        .split('/')
        .filter(Boolean),
      nm = p[p.length - 1];
    if (p.length < 2 || !IMGX.test(nm) || nm.startsWith('.')) continue;
    if (!root) root = { kind: 'directory', name: p[0], kids: new Map() };
    let d = root;
    for (const q of p.slice(1, -1)) d = mk(d, q);
    d.kids.set(nm, { kind: 'file', name: nm, getFile: async () => f });
  }
  if (!root) return null;
  const wrap = d => {
    d.entries = async function* () {
      for (const kv of d.kids) yield kv;
    };
    d.queryPermission = d.requestPermission = async () => 'granted';
    d.vdir = true;
    for (const v of d.kids.values()) if (v.kind === 'directory') wrap(v);
    return d;
  };
  return wrap(root);
}
async function shotRun(d) {
  SHOTSLOW = false;
  let wt = 0;
  const wprog = async (cnt, nm) => {
    const t = performance.now();
    if (cnt > 1 && t - wt < 250) return;
    wt = t;
    BUSY = { t: `กำลังอ่านโฟลเดอร์ใน “${d.name}”`, i: 0, n: 0, f: nm, cnt };
    busyPaint();
    $('.wrap').inert = true;
    await new Promise(r => requestAnimationFrame(() => setTimeout(r, 0)));
  };
  await wprog(0, d.name);
  let R;
  try {
    R = await shotScan(
      d,
      TC,
      async (i, n, nm) => {
        if (typeof busyStep === 'function') await busyStep('กำลังดูรูปในโฟลเดอร์แยกรูป', i, n, nm);
      },
      wprog,
    );
  } catch (e) {
    MQN = 'warn';
    note = 'อ่านโฟลเดอร์ “' + d.name + '” ไม่ได้ (' + errN(e) + ') — ไดรฟ์เครือข่ายอาจหลุด ลองกดตรวจอีกครั้ง';
    return;
  } finally {
    if (typeof busyDone === 'function') busyDone();
  }
  SHOT = { sig: ckSig(), d, R, done: null };
  MQN = R.cells && !(R.has.length + R.diff.length + R.bad.length) ? 'done' : 'warn';
  note = R.cells
    ? R.n
      ? `ตรวจแล้ว จะใส่วันที่ถ่าย ${R.n.toLocaleString()} ช่อง`
      : 'ตรวจแล้ว ไม่มีช่องที่ต้องใส่'
    : `ไม่พบจอในใบเช็คที่ตรงกับโฟลเดอร์ “${d.name}” — เลือกโฟลเดอร์แยกรูปที่มีโฟลเดอร์ Pic @ …`;
}
async function shotScan(root, files, prog, wprog) {
  const { S, shut, RF } = await picScreens(root, wprog),
    same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
  /* 5.5.73: แพคที่โครงใน Gallary ไม่เหมือน Plan B TV (Digital MRT / The 20 / Air Traveller / Gateway X / Rama 9 — ดู FXP) หาโฟลเดอร์แบบเดียวกับตอนสร้าง:
    แพค → รอบ → (สถานี →) จอ → หนัง • MRT / Gateway X แต่ละคอลัมน์ในบล็อก = จอหนึ่งจอ • เดิมจับคู่ด้วยป้ายหัวบล็อก (เช่น ชื่อคน) จึงหาไม่เจอ */
  const DC = new Map(),
    dirs = async h => {
      if (!DC.has(h)) DC.set(h, await picDirs(h));
      return DC.get(h);
    },
    fxPk = (r, fk) => !r.pp.length || nrm(r.pp[r.pp.length - 1]) === nrm(FXP[fk]),
    fxHas = fk => RF.some(r => fxPk(r, fk));
  const R = {
    fill: [],
    has: [],
    diff: [],
    bad: [],
    none: [],
    miss: [],
    closed: [],
    read: [],
    sty: [],
    n: 0,
    dir: root.name,
    cells: 0,
  };
  const CM = new Map(),
    CF = new Map();
  /* 4.2: โฟลเดอร์หนังของจอในรอบนั้น — แบบเดิม (จอ → เดือน → รอบ) และแบบ Gallary (แพค → รอบ → จอ) ของจอเดียวกัน รวมกัน (โฟลเดอร์ของจอที่จับคู่ได้มาก่อน) */
  const rdir = async (s, y, m, two) => {
    const k = s.path.join('/') + '|' + y + '|' + m + '|' + two;
    if (CM.has(k)) return CM.get(k);
    let v = null;
    if (s.fx) {
      for (const r of RF.filter(r => r.y === y && r.m === m && r.hf === (two ? 2 : 1) && fxPk(r, s.fx))) {
        let h = r.h,
          ok = true;
        for (let j = 0; j < s.want.length; j++) {
          const kids = await dirs(h),
            n = fxPick(s.fx, j, kids, s.want[j]);
          if (!n) {
            ok = false;
            break;
          }
          h = kids.find(q => q[0] === n)[1];
        }
        if (ok) {
          if (!v) v = new Map();
          for (const [f, zz] of await dirs(h)) if (!v.has(f.toLowerCase())) v.set(f.toLowerCase(), zz);
        }
      }
      CM.set(k, v);
      return v;
    }
    for (const z of [s, ...S.filter(q => q !== s && (q.g || s.g) && sameK(q.k, s.k))]) {
      let rd = null;
      if (z.g) {
        const q = z.rounds.get(rndK(y, m, two ? 2 : 1));
        if (q) rd = q.h;
      } else {
        const mon = z.kids.find(([n]) => {
          const q = String(n)
            .trim()
            .match(/^(\d{1,2})\s*([A-Za-z]{3})[A-Za-z]*\s*(\d{2,4})$/);
          return q && PMON.indexOf(q[2].toUpperCase()) === m && +q[3] % 100 === y % 100;
        });
        if (mon)
          for (const [n, x] of await picDirs(mon[1]))
            if (two ? RND2(n) : RND1(n)) {
              rd = x;
              break;
            }
      }
      if (rd) {
        if (!v) v = new Map();
        for (const [f, zz] of await picDirs(rd)) if (!v.has(f.toLowerCase())) v.set(f.toLowerCase(), zz);
      }
    }
    CM.set(k, v);
    return v;
  };
  const pics = async (dh, k) => {
    if (CF.has(k)) return CF.get(k);
    const fs = [];
    for await (const [n, x] of dh.entries())
      if (x.kind === 'file' && IMGX.test(n) && !n.startsWith('.')) fs.push(x);
    fs.sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true }));
    const ix = [
      ...new Set(
        fs.length <= 6
          ? fs.map((_, i) => i)
          : [0, 1, Math.floor(fs.length / 3), Math.floor((fs.length * 2) / 3), fs.length - 2, fs.length - 1],
      ),
    ];
    const days = [],
      fdays = [],
      pd = [];
    for (const i of ix) {
      try {
        const f = await fs[i].getFile(),
          e = await exifDay(f);
        if (e) {
          days.push(e);
          pd.push([e, fs[i]]);
        } else {
          const d = new Date(f.lastModified);
          fdays.push(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
        }
      } catch (_) {}
    }
    const v = { n: fs.length, days, fdays, pd };
    CF.set(k, v);
    return v;
  }; /* 5.5.83: pd = [วันที่ถ่าย, ไฟล์รูป] ใช้แสดงรูปจริงในหน้างานโฟลเดอร์ */ /* รูปที่ไม่มีวันที่ถ่ายในไฟล์ (เช่น ส่งต่อทาง LINE) ไม่เดาจากวันที่ของไฟล์ */
  let bi = 0;
  const tot = files.reduce((t, f) => t + 1, 0);
  for (const f of files) {
    let X;
    try {
      X = await chkRead(f);
    } catch (_) {
      R.read.push(f.name);
      continue;
    }
    const M = new Date(X.mx || Date.now()),
      y = M.getUTCFullYear(),
      m = M.getUTCMonth(),
      m0 = Date.UTC(y, m, 1),
      cut = Date.UTC(y, m, 16),
      m1 = Date.UTC(y, m + 1, 1),
      ld = new Date(m1 - 864e5).getUTCDate();
    bi++;
    if (prog) await prog(bi, tot, f.name);
    for (const x of X.sheets) {
      if (prog) await prog(bi, tot, f.name + ' • ชีต ' + x.sn);
      /* 5.5.74: บอกทีละชีต (ใบ MRT ไฟล์หนึ่งอาจใช้หลายนาทีบนไดรฟ์เครือข่าย) */ const stOf = (col, rows) => {
        const m = new Map();
        for (const r of rows) {
          const xv = x.ws[col + r];
          if (xv && /^\d{1,2}$/.test(String(xv.v).trim())) {
            const e = x.sh && x.sh.cell(col, r, false),
              st = e && e.getAttribute('s');
            if (st != null) m.set(st, (m.get(st) || 0) + 1);
          }
        }
        let bs = null,
          bn = 0;
        for (const [k, v] of m)
          if (v > bn) {
            bs = k;
            bn = v;
          }
        return bs;
      };
      let shS;
      const sheetSt = () => {
        if (shS === undefined) {
          const m = new Map();
          for (const b of x.blocks)
            for (const c of b.cs) {
              const st = stOf(
                n2col(c),
                b.items.map(q => q[2]),
              );
              if (st != null) m.set(st, (m.get(st) || 0) + 1);
            }
          shS = null;
          let bn = 0;
          for (const [k, v] of m)
            if (v > bn) {
              shS = k;
              bn = v;
            }
        }
        return shS;
      };
      for (const b of x.blocks) {
        if (!b.items.some(i => !i[4])) continue;
        for (const cn of b.cs) {
          const L = n2col(cn);
          for (const it of b.items) {
            const r = it[2],
              xv = x.ws[L + r];
            if (!xv || xv.t !== 'n' || xv.f || !Number.isInteger(xv.v) || xv.v < 1 || xv.v > 31) continue;
            const e = x.sh && x.sh.cell(L, r, false);
            if (!e || e.getElementsByTagNameNS(NS, 'f').length) continue;
            if (!shotOk(X.sty, e.getAttribute('s'))) R.sty.push({ f: f.name, sn: x.sn, c: L, r });
          }
        } /* 5.5.19: วันที่ถ่ายที่ใส่ไว้แล้ว แต่ยังไม่ใช่พื้นดำตัวเลขขาว → แก้สี (ไม่แตะเลข) */
        const id = picId(x.ws, x.sn, b.lc),
          bb = { ...id, sn: x.sn };
        const cols = [],
          fk = fxKind(bb);
        if (fk) {
          const per = fk === 'mrt' || fk === 'gwx';
          b.cs.forEach((c, i) => {
            if (!per && i) return;
            const X0 = bb.px || {},
              one = per ? { ...bb, px: { ...X0, r14: [(X0.r14 || [])[i]], r11: [(X0.r11 || [])[i]] } } : bb,
              L = fxScr(one, fk, null)[0];
            if (!L) return;
            cols.push({ c: n2col(c), id: L[0], s: { fx: fk, want: L[2], path: ['FX', fk, ...L[2]] } });
          });
          for (const C of [...cols]) {
            if (fxHas(fk) && ((await rdir(C.s, y, m, false)) || (await rdir(C.s, y, m, true)))) continue;
            cols.splice(cols.indexOf(C), 1);
            const z = { f: f.name, sn: x.sn, id: C.id };
            if (!R.miss.some(q => q.f === z.f && q.sn === z.sn && q.id === z.id)) R.miss.push(z);
          }
        } else
          b.cs.forEach((c, i) => {
            let tb;
            if (bb.jam || bb.metro) {
              const n = b.cn[i];
              if (n == null) return;
              tb = { ...bb, nums: [n] };
            } else {
              if (i) return;
              tb = bb;
            }
            const t = picTg(tb, S)[0];
            if (!t) return;
            if (!t[2]) {
              const z = { f: f.name, sn: x.sn, id: t[0] };
              if (!R.miss.concat(R.closed).some(q => q.f === z.f && q.sn === z.sn && q.id === z.id))
                (t[1] && shut.some(q => same(q, t[1])) ? R.closed : R.miss).push(z);
              return;
            }
            cols.push({ c: n2col(c), id: t[0], s: t[2] });
          });
        for (const C of cols) {
          C.st = stOf(
            C.c,
            b.items.map(q => q[2]),
          );
          if (C.st == null) C.st = sheetSt();
        } /* สีช่องที่มีวันที่ถ่ายแล้วในคอลัมน์นี้ (ส่วนใหญ่) */
        const ren = new Set(
          b.items.filter(q => q[1] >= cut && q[1] < m1).map(q => String(q[0]).trim().toLowerCase()),
        ); /* หนังที่มีแถวใต้แถบ 16 (ต่อสัญญา / ขึ้นใหม่) */
        for (const [nm, g, r, ed] of b.items) {
          if (g < m0 || g >= m1) continue;
          const two = g >= cut,
            rn = two ? '16-' + ld : '1-15',
            fk = fsafe(nm).toLowerCase(),
            late = !two,
            isRen = ren.has(String(nm).trim().toLowerCase());
          for (const C of cols) {
            R.cells++;
            const xv = x.ws[C.c + r],
              e = x.sh && x.sh.cell(C.c, r, false),
              hasF = !!(e && e.getElementsByTagNameNS(NS, 'f').length),
              val = xv && xv.v != null && String(xv.v).trim() !== '' ? xv.v : null;
            if (hasF || val === 0) continue; /* 5.5.97: 0 = จอนี้ไม่ออนหนังเรื่องนี้ ไม่ต้องหารูป */
            const look = async t => {
              const rd = await rdir(C.s, y, m, t),
                fh = rd && rd.get(fk);
              return {
                rd,
                fh,
                P: fh
                  ? await pics(fh, C.s.path.join('/') + '|' + t + '|' + fk)
                  : { n: 0, days: [], fdays: [] },
              };
            };
            const okD = (P, ie) =>
              P.days.filter(
                d => d >= g && d < m1 && (ie || !ed || d <= ed),
              ); /* ie: หนังชื่อซ้ำ (ต่อสัญญา) — “ออก 16” ของแถวเดิมเป็นวันจบสัญญาเดิม ไม่ใช้ตัดรูปรอบ 16 */
            const A = await look(two);
            let B = null;
            if (late && !okD(A.P).length)
              B =
                await look(
                  true,
                ); /* หนังรอบ 1–15 ที่ถ่ายตอนรอบ 16 (รวมหนังชื่อซ้ำที่ต่อสัญญา) → รูปอยู่โฟลเดอร์ 16-30 / 16-31 */
            const okA = okD(A.P),
              okB = B ? okD(B.P, isRen) : [],
              src = okA.length ? '' : okB.length ? '16-' + ld : '',
              ok = okA.length ? okA : okB,
              day = ok.length ? new Date(Math.max(...ok)).getUTCDate() : 0;
            const n = A.P.n + (B ? B.P.n : 0),
              days = [...A.P.days, ...(B ? B.P.days : [])],
              fdays = [...A.P.fdays, ...(B ? B.P.fdays : [])];
            const fok = fdays.filter(d => d >= g && d < m1 && (!ed || d <= ed)),
              row = {
                f: f.name,
                sn: x.sn,
                scr: C.id,
                nm,
                r,
                c: C.c,
                rnd: rn,
                v: val,
                day,
                n,
                ld,
                fd: fdays.length,
                fday: fok.length ? new Date(Math.max(...fok)).getUTCDate() : 0,
                /* 5.5.54: วันที่ของไฟล์รูป (รูปไม่มีวันที่ถ่ายในไฟล์) — ใช้เมื่อผู้ใช้เลือก “ตามวันที่ของไฟล์” */ nofold:
                  !A.fh && !(B && B.fh),
                nornd: !A.rd && !(B && B.rd),
                st: C.st,
                src,
                ph: day
                  ? ((okA.length ? A.P : B.P).pd || [])
                      .filter(q => new Date(q[0]).getUTCDate() === day)
                      .map(q => q[1])[0] || null
                  : null,
              };
            if (val != null) {
              if (!n) R.has.push(row);
              else if (day && /^\d{1,2}$/.test(String(val).trim()) && +val !== day) R.diff.push(row);
            } else if (!n) R.none.push(row);
            else if (day) {
              R.fill.push(row);
              R.n++;
            } else {
              const inM = days.filter(d => d >= m0 && d < m1);
              row.why = !days.length
                ? 'ไม่มีวันที่ถ่ายในไฟล์รูป' +
                  (fdays.length ? ' (วันที่ของไฟล์ ' + thdS(new Date(Math.max(...fdays))) + ')' : '')
                : !inM.length
                  ? 'วันที่ในรูปไม่อยู่ในเดือนนี้ (' + thdS(new Date(Math.max(...days))) + ')'
                  : inM.some(d => d < g) && !inM.some(d => d >= g)
                    ? 'รูปถ่ายก่อนวันที่หนังขึ้น (' +
                      new Date(Math.max(...inM)).getUTCDate() +
                      ' ' +
                      TH[m] +
                      ')'
                    : 'รูปถ่ายหลังวันที่หนังออก (' +
                      new Date(Math.max(...inM)).getUTCDate() +
                      ' ' +
                      TH[m] +
                      ')';
              R.bad.push(row);
            }
          }
        }
      }
    }
  }
  return R;
}
async function shotApply(R, files) {
  const out = [];
  for (const f of files) {
    const L = R.fill.filter(x => x.f === f.name),
      LS = (R.sty || []).filter(x => x.f === f.name);
    if (!L.length && !LS.length) continue;
    const zip = await JSZip.loadAsync(f.buf.slice(0)),
      wx = new DOMParser().parseFromString(
        await zip.file('xl/workbook.xml').async('string'),
        'application/xml',
      ),
      rels = new DOMParser().parseFromString(
        await zip.file('xl/_rels/workbook.xml.rels').async('string'),
        'application/xml',
      );
    const rid = {};
    for (const r of rels.getElementsByTagName('Relationship'))
      rid[r.getAttribute('Id')] = r.getAttribute('Target');
    const path = {};
    for (const s of wx.getElementsByTagNameNS(NS, 'sheet')) {
      const t = rid[s.getAttributeNS(RNS, 'id')];
      path[s.getAttribute('name')] = t.startsWith('/') ? t.slice(1) : 'xl/' + t;
    }
    const sx = zip.file('xl/styles.xml'),
      ST = sx ? mkStyles(new DOMParser().parseFromString(await sx.async('string'), 'application/xml')) : null,
      bw = b => (ST ? ST.derive(b == null ? 0 : b, 'shotbw', SHOTBW) : b); /* 5.5.19 */
    let n = 0,
      ns = 0;
    for (const sn of [...new Set([...L, ...LS].map(x => x.sn))]) {
      const zx = path[sn] && zip.file(path[sn]);
      if (!zx) continue;
      const sh = new Sheet(await zx.async('string'));
      for (const x of L.filter(q => q.sn === sn)) {
        const c = sh.cell(x.c, x.r, false);
        if (c && (sh.has(x.c, x.r) || c.getElementsByTagNameNS(NS, 'f').length)) continue;
        let st = x.st != null ? x.st : c ? c.getAttribute('s') : null;
        for (let k = 1; k <= 40 && st == null; k++)
          for (const rr of [x.r - k, x.r + k])
            if (rr > 0 && st == null && sh.has(x.c, rr)) {
              const s2 = sh.getS(x.c, rr);
              if (s2 != null) st = s2;
            }
        sh.setNum(x.c, x.r, x.day);
        const s2 = shotOk(ST, st) ? st : bw(st);
        if (s2 != null) sh.setS(x.c, x.r, s2);
        n++;
      }
      for (const x of LS.filter(q => q.sn === sn)) {
        const c = sh.cell(x.c, x.r, false);
        if (!c) continue;
        const st = c.getAttribute('s');
        if (shotOk(ST, st)) continue;
        sh.setS(x.c, x.r, bw(st));
        ns++;
      } /* 5.5.19 */
      zip.file(path[sn], sh.xml(), { createFolders: false });
    }
    if (ST) zip.file('xl/styles.xml', ST.xml(), { createFolders: false });
    let cp = wx.getElementsByTagNameNS(NS, 'calcPr')[0];
    if (!cp) {
      cp = wx.createElementNS(NS, 'calcPr');
      let after = null;
      for (const nn of ['sheets', 'functionGroups', 'externalReferences', 'definedNames']) {
        const e = wx.getElementsByTagNameNS(NS, nn)[0];
        if (e) after = e;
      }
      if (after) after.parentNode.insertBefore(cp, after.nextSibling);
      else wx.documentElement.appendChild(cp);
    }
    cp.setAttribute('fullCalcOnLoad', '1');
    if (zip.file('xl/calcChain.xml')) {
      zip.remove('xl/calcChain.xml');
      for (const r of [...rels.getElementsByTagName('Relationship')])
        if (/calcChain$/i.test(r.getAttribute('Type') || '')) r.parentNode.removeChild(r);
      zip.file(
        'xl/_rels/workbook.xml.rels',
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
          new XMLSerializer().serializeToString(rels.documentElement),
        { createFolders: false },
      );
      const ct = zip.file('[Content_Types].xml');
      if (ct)
        zip.file(
          '[Content_Types].xml',
          (await ct.async('string')).replace(/<Override[^>]*PartName="\/xl\/calcChain\.xml"[^>]*\/>/gi, ''),
          { createFolders: false },
        );
    }
    zip.file(
      'xl/workbook.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        new XMLSerializer().serializeToString(wx.documentElement),
      { createFolders: false },
    );
    for (const k of Object.keys(zip.files)) if (zip.files[k].dir) delete zip.files[k];
    out.push({
      name: f.name,
      n,
      ns,
      blob: await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }),
    });
  }
  return out;
}
const shotTxt = R => {
  const L = ['รายงานใส่วันที่ถ่ายจากโฟลเดอร์แยกรูป', `โฟลเดอร์ ${R.dir}`, ''],
    ln = (t, A, fx) => {
      L.push(`${t} (${A.length})`);
      for (const x of A) L.push(`  ${x.f} | ${x.sn} | ${x.scr} | ${x.nm} | ${fx(x)}`);
      L.push('');
    };
  ln(
    'ใส่วันที่ถ่ายแล้ว',
    R.fill,
    x =>
      'รอบ ' +
      x.rnd +
      ' = ' +
      x.day +
      (x.man === 2
        ? ' (วันที่ของไฟล์รูป — เลือกเอง)'
        : x.man
          ? ' (เลือกวันที่เอง)'
          : x.src
            ? ' (รูปในโฟลเดอร์ ' + x.src + ')'
            : ''),
  );
  ln(
    'มีเลขในใบเช็ค แต่ไม่พบรูปในโฟลเดอร์',
    R.has,
    x => 'ใบเช็ค ' + x.v + (x.nofold ? ' (ไม่มีโฟลเดอร์หนังนี้)' : ' (โฟลเดอร์ว่าง)'),
  );
  ln('เลขในใบเช็คไม่ตรงกับวันที่ในรูป (ไม่ได้แก้)', R.diff, x => 'ใบเช็ค ' + x.v + ' • รูป ' + x.day);
  ln(
    'มีรูป แต่ใส่วันที่ให้ไม่ได้',
    R.bad.filter(x => !R.fill.some(q => q.f === x.f && q.sn === x.sn && q.c === x.c && q.r === x.r)),
    x => x.why,
  );
  ln(
    'ยังไม่มีรูป',
    R.none,
    x =>
      'รอบ ' +
      x.rnd +
      (x.nornd ? ' (ยังไม่มีโฟลเดอร์รอบ)' : x.nofold ? ' (ไม่มีโฟลเดอร์หนังนี้)' : ' (โฟลเดอร์ว่าง)'),
  );
  {
    const A = R.sty || [],
      by = new Map();
    for (const x of A) {
      const k = x.f + ' | ' + x.sn;
      by.set(k, (by.get(k) || 0) + 1);
    }
    L.push(
      `แก้สีช่องวันที่ถ่ายเป็นพื้นดำ ตัวเลขขาว (${A.length})`,
      ...[...by].map(([k, v]) => `  ${k} | ${v} ช่อง`),
      '',
    );
  }
  L.push(`หาโฟลเดอร์จอไม่เจอ (${R.miss.length})`, ...R.miss.map(x => `  ${x.f} | ${x.sn} | ${x.id}`));
  return L.join('\n');
};

/* ----- ตรวจโฟลเดอร์เทียบจอ (3.8) อ่านอย่างเดียว: โฟลเดอร์รอบ (เช่น 10 Oct 1-15 / 10 Oct 16-31) → แพค (Plan B TV 40 BLUE / 40 RED / 80 BLUE / 80 RED / 240, CITY TV 25, Spare) → โฟลเดอร์จอ
   เทียบกับใบเช็ครูปที่เติมแล้ว: จอในชีต PBTV 40 BLUE ต้องมีโฟลเดอร์ในโฟลเดอร์แพค 40 BLUE ฯลฯ • Plan B TV 240 = โฟลเดอร์รวมไว้ดูรายชื่อจอ ตรวจแค่ชื่อว่าตรงกับโฟลเดอร์แพค
   • Playlist ของวันทำงานใช้บอกเพิ่มว่าฝั่งไหน (ใบเช็ค / โฟลเดอร์) ตรงกับรอบนี้ ----- */
const CPN = {
    '40Blue': '40 BLUE',
    '40Red': '40 RED',
    '80Blue': '80 BLUE',
    '80Red': '80 RED',
    CITY: 'CITY',
    Spare: 'Spare',
  },
  CPB = ['40Blue', '40Red', '80Blue', '80Red'],
  cpkOf = n => {
    const u = String(n)
      .toUpperCase()
      .replace(/[^A-Z0-9]/g, '');
    if (u.includes('240')) return 'ALL';
    if (/C[IY]TY/.test(u)) return 'CITY';
    if (u.includes('SPARE')) return 'Spare';
    for (const z of ['40', '80'])
      if (u.includes(z)) {
        if (u.includes('BLUE')) return z + 'Blue';
        if (u.includes('RED')) return z + 'Red';
      }
    return '';
  },
  cTag = n => {
    const m = String(n).match(/\(\s*(40|80)\s*([BR])\s*\)/i);
    return m ? m[1] + (/B/i.test(m[2]) ? 'Blue' : 'Red') : '';
  },
  cRnd = n => {
    const q = String(n)
      .trim()
      .match(/^(\d{1,2})\s*([A-Za-z]{3})[A-Za-z]*\.?\s*(?:(\d{2}|\d{4})\s+)?(\d{1,2})\s*[-–]\s*(\d{1,2})$/);
    if (!q) return null;
    const m = PMON.indexOf(q[2].toUpperCase());
    return m < 0 ? null : { m, y: q[3] ? +q[3] % 100 : null, a: +q[4], b: +q[5] };
  },
  cScr = n => {
    const c = codeOf(n);
    return { nm: n, key: c ? pck(c) : '', base: nrm(String(n).replace(/\([^)]*\)/g, ' ')), tag: cTag(n) };
  },
  cId = s => s.key || 'N:' + s.base,
  cLab = (a, b) => a === b || (a.length >= 6 && b.includes(a)) || (b.length >= 6 && a.includes(b)),
  cpl = k => [...k].map(x => CPN[x] || x).join(' / '),
  cFn = n => String(n).replace(/\.xls[xm]?$/i, '');
/* จอในใบเช็ค (ชีตของ 6 แพค) จากผลการเติม: รหัสจอ หรือชื่อจอในหัวคอลัมน์ (เช่น Eastin Makkasan) */
function cmpCK(res) {
  const K = [];
  for (const r of res || [])
    for (const b of r.fold || []) {
      if (!CPN[b.media]) continue;
      const lab = b.code ? [] : (b.labels || []).filter(t => !cpkOf(t));
      if (!b.code && !lab.length) continue;
      let e = b.code
        ? K.find(x => x.key === b.code)
        : K.find(x => !x.key && x.lab.some(t => lab.includes(t)));
      if (!e) {
        e = {
          key: b.code || '',
          lab: lab.slice(),
          nm: cl(b.raw) || b.code || lab[0],
          pk: new Set(),
          src: [],
        };
        K.push(e);
      }
      e.pk.add(b.media);
      e.src.push({ f: cFn(r.name), sn: b.sn, m: b.media });
    }
  return K;
}
/* แพคของจอใน Playlist วันนี้ (ไว้บอกว่าฝั่งไหนตรงกับรอบนี้) */
function cPl(key, lab) {
  const S = new Set();
  let city = false;
  for (const s of DB) {
    if (!CPN[s.m]) continue;
    if (s.m === 'CITY' && nrm(s.c) === 'THECITY') {
      city = true;
      continue;
    }
    const c = codeOf(s.c) || codeOf(s.n);
    if (
      key
        ? c && pck(c) === key
        : !c &&
          lab.some(t =>
            [
              nrm(s.c),
              ...String(s.n || '')
                .split(/_+/)
                .map(nrm),
            ].some(u => u.length >= 4 && cLab(u, t)),
          )
    )
      S.add(s.m);
  }
  if (!S.size && city && /^ID/.test(key || '')) S.add('CITY');
  return S;
}
async function cmpCheck(root, W, res) {
  const D = new Date(W),
    Y = D.getUTCFullYear() % 100,
    M = D.getUTCMonth(),
    d = D.getUTCDate(),
    two = d >= 16,
    ld = new Date(Date.UTC(D.getUTCFullYear(), M + 1, 0)).getUTCDate(),
    want =
      p2(M + 1) +
      ' ' +
      PMON[M].charAt(0) +
      PMON[M].slice(1).toLowerCase() +
      ' ' +
      (two ? '16-' + ld : '1-15');
  const R = [],
    top = cRnd(root.name);
  if (top) R.push({ h: root, path: [root.name], r: top });
  else {
    const walk = async (h, path, dep) => {
      for (const [n, x] of await picDirs(h)) {
        const r = cRnd(n);
        if (r) R.push({ h: x, path: [...path, n], r });
        else if (dep < 2) await walk(x, [...path, n], dep + 1);
      }
    };
    await walk(root, [], 0);
  }
  const yy = r => (r.y != null ? r.y : r.m <= M ? Y : Y - 1),
    rk = r => (yy(r) * 12 + r.m) * 2 + (r.a >= 16 ? 1 : 0),
    now = (Y * 12 + M) * 2 + (two ? 1 : 0);
  const cur = R.filter(x => rk(x.r) === now);
  let rd = cur.find(x => x.r.y === Y) || cur[0],
    prev = false;
  if (!rd) {
    const old = R.filter(x => rk(x.r) < now).sort((a, b) => rk(b.r) - rk(a.r));
    rd = old[0];
    prev = !!rd;
  }
  if (!rd) return { err: true, dir: root.name, want };
  const PK = [],
    other = [];
  for (const [n, x] of await picDirs(rd.h)) {
    const k = cpkOf(n);
    if (!k) {
      other.push(n);
      continue;
    }
    const S = [];
    for (const [sn] of await picDirs(x)) S.push(cScr(sn));
    S.sort((a, b) => a.nm.localeCompare(b.nm, 'th'));
    PK.push({ n, k, S });
  }
  PK.sort((a, b) => a.n.localeCompare(b.n));
  const K = cmpCK(res),
    pkF = k => PK.filter(p => p.k === k).map(p => p.n),
    ALL = PK.filter(p => p.k === 'ALL');
  /* โฟลเดอร์จอในโฟลเดอร์แพค (ไม่นับ 240) */
  const IX = new Map();
  for (const p of PK)
    if (p.k !== 'ALL')
      for (const sc of p.S) {
        const id = cId(sc);
        if (!IX.has(id)) IX.set(id, []);
        IX.get(id).push({ p, sc });
      }
  const fFind = e =>
    e.key
      ? IX.get(e.key) || []
      : [...IX.entries()]
          .filter(([id]) => id.startsWith('N:') && e.lab.some(t => cLab(t, id.slice(2))))
          .flatMap(([, v]) => v);
  const kOf = id =>
      K.find(x => (x.key ? x.key === id : id.startsWith('N:') && x.lab.some(t => cLab(t, id.slice(2))))),
    plOf = id => (id.startsWith('N:') ? cPl('', [id.slice(2)]) : cPl(id, []));
  /* แต่ละเรื่อง: g = ck (แก้ในใบเช็ค) / fd (แก้ในโฟลเดอร์) / chk (ให้ตรวจเอง) • act = สิ่งที่ต้องทำ • now = ตอนนี้เป็นอย่างไร */
  const dn = n =>
      String(n)
        .replace(/\([^)]*\)/g, ' ')
        .replace(/\s+/g, ' ')
        .trim(),
    who = L => [...new Set(L.map(s => '“' + s.f + '”'))].join(', '),
    shs = L => [...new Set(L.map(s => s.sn))].join(', '),
    fq = L => '“' + [...new Set(L)].join('” / “') + '”',
    plS = S => (S.size ? ' • Playlist วันนี้อยู่ ' + cpl(S) : '');
  const iss = [],
    inv = new Set(),
    rows = new Map(PK.map(p => [p.n, { n: p.n, k: p.k, nf: p.S.length, nk: 0, ok: 0, bad: 0 }])),
    add = (g, p, nm, act, now, id, pair, oth) => {
      iss.push({ g, p, nm: dn(nm), act, now: now || '', pair, oth: !!oth });
      if (id) inv.add(id);
      const r = rows.get(p);
      if (r && !oth) r.bad++;
    }; /* oth = จอที่ไม่อยู่ในใบเช็คที่เติม (แยกไว้ ไม่นับรวม) */
  let okK = 0;
  const nopk = new Map();
  /* 1) จอในใบเช็ค → โฟลเดอร์ */
  for (const e of K) {
    const H = fFind(e),
      pl = cPl(e.key, e.lab),
      eid = e.key || 'N:' + (e.lab[0] || ''),
      nm = H.length ? H[0].sc.nm : e.nm;
    for (const m of e.pk) {
      const cf = pkF(m);
      for (const f of cf) rows.get(f).nk++;
      if (!cf.length) nopk.set(m, (nopk.get(m) || 0) + 1);
      for (const x of H) if (x.p.k === m) rows.get(x.p.n).ok++;
    }
    if (e.pk.size > 1) {
      const P1 = pl.size === 1 ? [...pl][0] : '',
        Wr = P1 && e.pk.has(P1) ? e.src.filter(s => s.m !== P1) : [],
        now =
          'ใบเช็คแต่ละไฟล์ใส่จอนี้ไว้คนละแพค: ' + e.src.map(s => s.f + ' = ' + CPN[s.m]).join(', ') + plS(pl);
      if (Wr.length)
        add(
          'ck',
          '',
          nm,
          'ใบเช็ค ' + who(Wr) + ' ใส่จอนี้ไว้ชีต ' + shs(Wr) + ' แต่ควรอยู่แพค ' + CPN[P1],
          now,
          eid,
        );
      else add('chk', '', nm, 'ใบเช็คใส่จอนี้ไว้คนละแพค ดูว่าจอนี้อยู่แพคไหน แล้วแก้ใบเช็คที่ผิด', now, eid);
      continue;
    }
    const m = [...e.pk][0],
      cf = pkF(m);
    if (!cf.length) continue;
    const ok = H.filter(x => x.p.k === m),
      bad = H.filter(x => x.p.k !== m && x.p.k !== 'ALL'),
      src = 'ใบเช็ค ' + who(e.src) + ' ชีต ' + shs(e.src);
    if (!H.length) {
      if (pl.size && !pl.has(m))
        add(
          'chk',
          cf[0],
          nm,
          'ไม่มีโฟลเดอร์จอนี้ และ Playlist วันนี้ไม่ได้อยู่แพค ' + CPN[m] + ' ดูว่าจอนี้อยู่แพคไหน',
          src + ' (แพค ' + CPN[m] + ')' + plS(pl),
          eid,
        );
      else
        add(
          'fd',
          cf[0],
          nm,
          'สร้างโฟลเดอร์จอนี้ใน “' + cf[0] + '”',
          src + ' มีจอนี้ แต่ในเครื่องยังไม่มีโฟลเดอร์' + plS(pl),
          eid,
        );
      continue;
    }
    if (!ok.length) {
      const ks = [...new Set(bad.map(x => x.p.k))],
        fn = fq(bad.map(x => x.p.n)),
        hit = ks.filter(k => pl.has(k)),
        now = 'ใบเช็คอยู่ ' + CPN[m] + ' • โฟลเดอร์อยู่ ' + fn + plS(pl);
      for (const x of bad) inv.add(cId(x.sc));
      if (hit.length && !pl.has(m))
        add(
          'ck',
          bad[0].p.n,
          nm,
          'ใบเช็ค ' + who(e.src) + ' ใส่จอนี้ไว้ชีต ' + shs(e.src) + ' แต่ควรอยู่แพค ' + cpl(hit),
          now,
          eid,
        );
      else if (pl.has(m) && !hit.length)
        add('fd', bad[0].p.n, nm, 'ย้ายโฟลเดอร์จาก ' + fn + ' ไป “' + cf[0] + '”', now, eid);
      else
        add(
          'chk',
          bad[0].p.n,
          nm,
          'ใบเช็คกับโฟลเดอร์อยู่คนละแพค ดูว่าจอนี้อยู่แพคไหน แล้วแก้ฝั่งที่ผิด',
          now,
          eid,
        );
      continue;
    }
    if (bad.length) {
      for (const x of bad)
        add(
          'fd',
          x.p.n,
          x.sc.nm,
          'เอาโฟลเดอร์ใน “' + x.p.n + '” ออก',
          'จอนี้อยู่แพค ' + CPN[m] + ' ตามใบเช็ค และมีโฟลเดอร์ใน “' + ok[0].p.n + '” แล้ว' + plS(pl),
          cId(x.sc),
        );
      continue;
    }
    okK++;
  }
  for (const [k, n] of nopk)
    add(
      'fd',
      '',
      'แพค ' + CPN[k],
      'สร้างโฟลเดอร์แพค ' + CPN[k] + ' ในโฟลเดอร์รอบ “' + rd.path[rd.path.length - 1] + '”',
      'ใบเช็คมีจอของแพคนี้ ' + n + ' จอ แต่รอบนี้ยังไม่มีโฟลเดอร์แพค',
      '',
    );
  /* 2) จอเดียวกันมีโฟลเดอร์หลายแพค (ไม่นับ 240) ที่ไม่ได้บอกไว้ในข้อ 1 */
  for (const [id, L] of IX) {
    if (new Set(L.map(x => x.p.k)).size < 2 || inv.has(id)) continue;
    const e = kOf(id);
    if (e && e.pk.size === 1) continue;
    const pl = plOf(id),
      nm = L[0].sc.nm,
      now = 'มีโฟลเดอร์ทั้งใน ' + fq(L.map(x => x.p.n)).replace(/” \/ “/g, '” และ “') + plS(pl),
      bad = L.filter(x => !pl.has(x.p.k)),
      to = [...pl].flatMap(pkF);
    if (pl.size && bad.length && bad.length < L.length)
      for (const x of bad) add('fd', x.p.n, nm, 'เอาโฟลเดอร์ใน “' + x.p.n + '” ออก', now, id, 0, 1);
    else if (pl.size && bad.length === L.length && to.length)
      add(
        'fd',
        L[0].p.n,
        nm,
        'ย้ายโฟลเดอร์จาก ' + fq(L.map(x => x.p.n)) + ' ไปไว้ที่ “' + to[0] + '” ที่เดียว',
        now,
        id,
        0,
        1,
      );
    else add('chk', L[0].p.n, nm, 'จอนี้มีโฟลเดอร์หลายแพค ดูว่าควรอยู่แพคไหน', now, id, 0, 1);
  }
  /* 3) Plan B TV 240 = โฟลเดอร์รวมไว้ดูรายชื่อจอ: ชื่อในนั้นต้องตรงกับชื่อในโฟลเดอร์แพค (ไม่ตัดสินแพคจากโฟลเดอร์นี้) */
  const sp = n => String(n).replace(/\s+/g, ' ').trim();
  for (const A of ALL) {
    const got = new Set(),
      rw = rows.get(A.n);
    rw.nk = rw.ok = null;
    for (const sc of A.S) {
      const id = cId(sc),
        L = IX.get(id) || [];
      got.add(id);
      if (inv.has(id)) continue;
      if (!L.length) {
        add('nm', A.n, sc.nm, 'ชื่อนี้ไม่มีในโฟลเดอร์แพค', 'ใน “' + A.n + '”: ' + sc.nm, id, 0, !kOf(id));
        continue;
      }
      if (L.some(x => sp(x.sc.nm) === sp(sc.nm))) continue;
      const x = L.find(y => CPB.includes(y.p.k)) || L[0];
      add(
        'nm',
        A.n,
        sc.nm,
        'ชื่อใน “' + A.n + '” ไม่ตรงกับโฟลเดอร์ “' + x.p.n + '”',
        'ใน “' + A.n + '”: ' + sc.nm + '\nใน “' + x.p.n + '”: ' + x.sc.nm,
        id,
        [
          [A.n, sc.nm],
          [x.p.n, x.sc.nm],
        ],
        !kOf(id),
      );
    }
    for (const [id, L] of IX)
      for (const x of L)
        if (CPB.includes(x.p.k) && !got.has(id)) {
          got.add(id);
          if (inv.has(id)) continue;
          add(
            'nm',
            A.n,
            x.sc.nm,
            'ยังไม่มีชื่อนี้ใน “' + A.n + '”',
            'ใน “' + x.p.n + '”: ' + x.sc.nm,
            id,
            0,
            !kOf(id),
          );
        }
  }
  const G = [
    ['ck', 'ต้องแก้ในใบเช็ค', 'แก้ในไฟล์ใบเช็คของคนที่ระบุ'],
    ['fd', 'ต้องแก้ในโฟลเดอร์', 'แก้ในโฟลเดอร์เทียบจอในเครื่อง'],
    ['chk', 'ให้ตรวจเอง', 'ระบบบอกไม่ได้ว่าฝั่งไหนถูก ดูแล้วแก้ฝั่งที่ผิด'],
    [
      'nm',
      'ชื่อจอใน Plan B TV 240',
      'โฟลเดอร์รวมไว้ดูรายชื่อจอ • ชื่อที่ไม่ตรงกับชื่อในโฟลเดอร์แพค (ส่วนที่ต่างมีแถบสี)',
    ],
  ];
  const RW = [...rows.values()],
    rdn = rd.path[rd.path.length - 1],
    OWN = iss.filter(x => !x.oth),
    OTH = iss.filter(x => x.oth);
  const T = [
    'ตรวจโฟลเดอร์เทียบจอ รอบ “' + rdn + '”' + (prev ? ' (ยังไม่มีรอบ ' + want + ' จึงใช้รอบล่าสุด)' : ''),
    'ตรวจจอในใบเช็ค ' +
      K.length +
      ' จอ • ' +
      (OWN.length ? 'ถูกต้อง ' + okK + ' จอ • ต้องแก้ ' + OWN.length + ' เรื่อง' : 'ถูกต้องทั้งหมด'),
  ];
  for (const [g, lb] of G) {
    const I = OWN.filter(x => x.g === g);
    if (!I.length) continue;
    T.push('', lb + ' (' + I.length + ')');
    I.forEach((x, i) => {
      T.push(i + 1 + '. ' + x.nm + ' — ' + x.act);
      if (x.now) T.push('   ' + x.now.replace(/\n/g, '\n   '));
    });
  }
  return {
    dir: root.name,
    rd: rd.path.join(' / '),
    rdn,
    prev,
    want,
    rows: RW,
    iss: OWN,
    oth: OTH,
    other,
    nk: K.length,
    okK,
    G,
    n: OWN.length,
    txt: T.join('\n'),
  };
}
/* ---------- จัดจอเข้าชีตตามแพค (4.1): จอที่ Playlist ย้ายแพค → ย้ายบล็อกจอ (3 คอลัมน์) ไปชีตของแพคนั้น ---------- */
const arrangeWb = (() => {
  const XNS = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
  const PKG = ['40Blue', '40Red', '80Blue', '80Red', 'CITY', 'Spare'];
  const CANON = {
    '40Blue': 'PBTV 40 BLUE',
    '40Red': 'PBTV 40 RED',
    '80Blue': 'PBTV 80 BLUE',
    '80Red': 'PBTV 80 RED',
    CITY: 'City TV' /* 5.5.51: แพคเปลี่ยนชื่อจาก CITY TV 25 เป็น City TV */,
    Spare: 'SPARE',
  };
  const SHEETNAME = { CITY: 'City TV', Spare: 'Spare' };
  const nk = c => String(c).replace(/-/g, '').toUpperCase();
  const qn = n => (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(n) ? n : "'" + n.replace(/'/g, "''") + "'");
  const unq = s => (s.startsWith("'") ? s.slice(1, -1).replace(/''/g, "'") : s);
  const parseRef = r => {
    const m = /^([A-Z]+)(\d+)$/.exec(r);
    return m ? [col2n(m[1]), +m[2]] : null;
  };
  const elts = (el, ln) => [...el.getElementsByTagNameNS(NS, ln)];
  const kids = (el, ln) => [...el.children].filter(c => c.localName === ln);

  /* ---------- formula translation ---------- */
  const REF =
    /(?<![A-Za-z0-9_.$฀-๿])((?:'(?:[^']|'')+'|[A-Za-z_฀-๿][A-Za-z0-9_.฀-๿]*)!)?(\$?)([A-Z]{1,3})(\$?)(\d+)(?::(\$?)([A-Z]{1,3})(\$?)(\d+))?(?![A-Za-z0-9_(!])/g;
  /* map(sheetName, col) → [sheetName, col] | null ; ctxSheet = sheet the formula text refers to without prefix; dst = sheet the cell now lives in */
  function trF(f, ctxSheet, dst, map, opt = {}) {
    let bad = false;
    const parts = f.split('"');
    for (let i = 0; i < parts.length; i += 2)
      parts[i] = parts[i].replace(REF, (all, pre, a1, c1, b1, r1, a2, c2, b2, r2) => {
        const sh = pre ? unq(pre.slice(0, -1)) : ctxSheet;
        const m1 = map(sh, col2n(c1)),
          m2 = c2 ? map(sh, col2n(c2)) : m1;
        if (!m1 || !m2) {
          bad = true;
          return all;
        }
        if (!pre && m1[0] !== dst && opt.local) bad = true;
        let out = (m1[0] === dst ? '' : qn(m1[0]) + '!') + a1 + n2col(m1[1]) + b1 + r1;
        if (c2) out += ':' + a2 + n2col(m2[1]) + b2 + r2;
        return out;
      });
    return { f: parts.join('"'), bad };
  }
  /* shift relative refs of a shared-formula master by (dr, dc) */
  function shiftRel(f, dr, dc) {
    const parts = f.split('"');
    for (let i = 0; i < parts.length; i += 2)
      parts[i] = parts[i].replace(REF, (all, pre, a1, c1, b1, r1, a2, c2, b2, r2) => {
        const s1 = (a1 ? c1 : n2col(col2n(c1) + dc)) + b1 + (b1 ? r1 : +r1 + dr);
        let out = (pre || '') + a1 + s1;
        if (c2) out += ':' + a2 + (a2 ? c2 : n2col(col2n(c2) + dc)) + b2 + (b2 ? r2 : +r2 + dr);
        return out;
      });
    return parts.join('"');
  }
  function unshare(doc) {
    const M = {};
    for (const c of elts(doc, 'c')) {
      const f = c.getElementsByTagNameNS(NS, 'f')[0];
      if (f && f.getAttribute('t') === 'shared' && f.getAttribute('ref') && f.textContent)
        M[f.getAttribute('si')] = [parseRef(c.getAttribute('r')), f.textContent];
    }
    let n = 0;
    for (const c of elts(doc, 'c')) {
      const f = c.getElementsByTagNameNS(NS, 'f')[0];
      if (!f || f.getAttribute('t') !== 'shared') continue;
      const m = M[f.getAttribute('si')];
      if (!m) continue;
      const [cc, rr] = parseRef(c.getAttribute('r'));
      f.textContent = shiftRel(m[1], rr - m[0][1], cc - m[0][0]);
      f.removeAttribute('t');
      f.removeAttribute('si');
      f.removeAttribute('ref');
      n++;
    }
    return n;
  }

  /* ---------- read a check-sheet ---------- */
  function readSheet(doc, wsv, r10) {
    /* 5.5.5: r10 = ลองแถว 10 ด้วย (ใบแบบเก่า ป้ายแพคกับรหัสจออยู่แถว 10) */
    const rows = new Map();
    for (const r of kids(doc.getElementsByTagNameNS(NS, 'sheetData')[0], 'row')) {
      const m = new Map();
      for (const c of kids(r, 'c')) m.set(col2n(c.getAttribute('r').match(/[A-Z]+/)[0]), c);
      rows.set(+r.getAttribute('r'), { el: r, cells: m });
    }
    const blocks = [];
    let crow = 11; /* 5.5.50: แถวที่มีรหัสจอ (10 หรือ 11) */
    for (const rw of r10 ? [11, 10] : [11]) {
      if (blocks.length) break;
      const rr = rows.get(rw);
      if (rr)
        for (const [cn] of rr.cells) {
          const x = wsv[n2col(cn) + rw],
            code = x ? codeOf(x.v) : '';
          if (code) (blocks.push({ code, cc: cn, s: cn - 2 }), (crow = rw));
        }
    }
    blocks.sort((a, b) => a.s - b.s);
    return { rows, blocks, crow };
  }
  const hasVal = c =>
    !!c && (c.getElementsByTagNameNS(NS, 'v').length > 0 || c.getElementsByTagNameNS(NS, 'is').length > 0);
  const numV = (wsv, col, r) => {
    const x = wsv[n2col(col) + r];
    return x && typeof x.v === 'number' && x.v > 20000 && x.v < 80000 ? x.v : null;
  };
  const strV = (wsv, col, r) => {
    const x = wsv[n2col(col) + r];
    return x && x.v != null ? String(x.v).trim() : '';
  };

  async function arrangeWb(buf, on, opt = {}) {
    opt = { mk: true, sort: true, ...opt };
    const moves = [],
      notes = [];
    const wb = XLSX.read(buf, { type: 'array', cellFormula: true });
    const zip = await JSZip.loadAsync(buf.slice(0));
    const P = new DOMParser(),
      S = new XMLSerializer();
    const ser = d =>
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + S.serializeToString(d.documentElement);
    const wx = P.parseFromString(await zip.file('xl/workbook.xml').async('string'), 'application/xml');
    const relsX = P.parseFromString(
      await zip.file('xl/_rels/workbook.xml.rels').async('string'),
      'application/xml',
    );
    const rid = {};
    for (const r of relsX.getElementsByTagName('Relationship'))
      rid[r.getAttribute('Id')] = r.getAttribute('Target');
    const sheetEls = [...wx.getElementsByTagNameNS(NS, 'sheet')];
    const path = {};
    for (const s of sheetEls) {
      const t = rid[s.getAttributeNS(RNS, 'id')];
      path[s.getAttribute('name')] = t.startsWith('/') ? t.slice(1) : 'xl/' + t;
    }
    const names = sheetEls.map(s => s.getAttribute('name'));
    /* ชีตจอแยก: ชื่อชีตบอกแพค และมีรหัสจอในแถว 11 */
    const info = {};
    for (const sn of names) {
      const media = !notChk(sn) && mediaOf(sn);
      if (!media || !PKG.includes(media)) continue;
      const xml = await zip.file(path[sn]).async('string');
      const src = P.parseFromString(xml, 'application/xml');
      const wsv = wb.Sheets[sn];
      const R = readSheet(src, wsv, opt.r10);
      if (!R.blocks.length) continue;
      let ok = true;
      R.blocks.forEach((b, i) => {
        if (i && b.s !== R.blocks[i - 1].s + 3) ok = false;
      });
      const nc0 = R.blocks[0].s;
      let hr = 0;
      for (let r = 14; r <= 40 && !hr; r++) if (numV(wsv, nc0, r)) hr = r;
      const filled =
        !!hr &&
        R.blocks.some(b => {
          for (let r = hr + 1; r <= hr + 600; r++) {
            const t = strV(wsv, b.s + 1, r);
            if (t && !FIXR.test(t)) return true;
          }
          return false;
        }); /* 5.5.2: ใบเปล่าที่แถบแรกมีวันที่ 1 แล้ว (ยังไม่มีหนัง) ยังนับเป็นใบเปล่า */
      if (!hr && (opt.blank || (opt.adds && opt.adds.length) || (opt.dels && opt.dels.length)))
        hr =
          blankHr(
            wsv,
          ); /* 4.8.1: ใบเปล่า (ยังไม่มีแถบวันที่) ใช้แถวแถบแรกแบบเดียวกับตอนเติม • 5.4: ตอนเอาจอออกด้วย • 5.5.50: opt.blank = ตอนเติมครั้งแรก ใบเปล่าก็จัดจอเข้าชีตตามแพค */
      if (!ok || !hr) {
        notes.push([sn, 'ไม่ได้จัด (รูปแบบชีตไม่ตรงแบบบล็อก 3 คอลัมน์)']);
        continue;
      }
      info[sn] = {
        sn,
        media,
        xml,
        src,
        wsv,
        ...R,
        hr,
        filled,
        base: nc0,
        end: R.blocks[R.blocks.length - 1].s + 2,
      };
    }
    /* แพคของแต่ละจอจาก Playlist */
    const mediaOfCode = code => {
      const ms = new Set();
      for (const k of on.keys()) {
        const [m, c] = k.split('|');
        if (PKG.includes(m) && nk(c) === nk(code)) ms.add(m);
      }
      return ms.size === 1 ? [...ms][0] : ms.size ? 'many' : null;
    };
    const hasMedia = m => [...on.keys()].some(k => k.startsWith(m + '|'));
    const plan = {}; /* sn → [{code, from, s(old start in from)}] */
    for (const sn in info) plan[sn] = info[sn].blocks.map(b => ({ code: b.code, from: sn, s: b.s }));
    const bySheetMedia = m =>
      Object.keys(info).find(sn => info[sn].media === m) ||
      names.find(sn => !notChk(sn) && mediaOf(sn) === m);
    const created = {};
    for (const sn in info)
      for (const b of info[sn].blocks) {
        const m = mediaOfCode(b.code);
        if (!m) {
          notes.push([sn, b.code + ' — ไม่พบใน Playlist ไม่ได้ย้าย']);
          continue;
        }
        if (m === 'many') {
          notes.push([sn, b.code + ' — อยู่หลายแพคใน Playlist ไม่ได้ย้าย']);
          continue;
        }
        if (m === info[sn].media) continue;
        if (!hasMedia(info[sn].media)) {
          notes.push([sn, b.code + ' — ยังไม่ได้ใส่ Playlist แพค ' + info[sn].media + ' ไม่ได้ย้าย']);
          continue;
        }
        let to = bySheetMedia(m);
        if (to && !info[to]) {
          notes.push([sn, b.code + ' → ' + m + ': ชีต ' + to + ' ไม่ใช่แบบบล็อกจอ ไม่ได้ย้าย']);
          continue;
        }
        if (to && info[to].crow !== info[sn].crow) {
          /* 5.5.50: ชีตต้นทาง / ปลายทางเขียนรหัสจอคนละแถว — ย้ายแล้วระบบจะอ่านจอนั้นไม่เจอ */
          notes.push([
            sn,
            b.code +
              ' → ' +
              m +
              ': ชีต ' +
              to +
              ' เขียนรหัสจอแถว ' +
              info[to].crow +
              ' แต่ชีตนี้แถว ' +
              info[sn].crow +
              ' ไม่ได้ย้าย — ย้ายเองในใบเช็ค',
          ]);
          continue;
        }
        if (!to) {
          if (!opt.mk) {
            notes.push([sn, b.code + ' ควรอยู่แพค ' + m + ' แต่ไฟล์นี้ไม่มีชีตแพคนี้']);
            continue;
          }
          to = created[m] || (created[m] = { m, from: sn, s: b.s, code: b.code });
          to = '\u0000new:' + m;
        }
        plan[sn] = plan[sn].filter(x => x.code !== b.code);
        (plan[to] = plan[to] || []).push({ code: b.code, from: sn, s: b.s });
        moves.push({ code: b.code, from: sn, to, m, s: b.s });
      }
    /* 4.8.1: เพิ่มจอใหม่ต่อท้ายชีตแพค (จากฐานข้อมูลจอ) — หัวตารางใช้แบบของจอสุดท้ายในชีต • เฉพาะชีตที่ยังไม่มีแถบวันที่ (ใบเปล่า) */
    const ADD = {},
      IX = k => info[k] || ADD[k],
      added = [];
    for (const A of opt.adds || []) {
      const I = info[A.sn];
      if (!I) {
        notes.push([
          A.sn,
          A.code +
            ' — เพิ่มให้ไม่ได้: ชีตนี้ไม่ใช่แบบบล็อกจอ 3 คอลัมน์ (รหัสจอแถว 10 หรือ 11) ใส่เองในใบเช็ค',
        ]);
        continue;
      }
      if (I.filled && !opt.filled) {
        /* 5.5.24: opt.filled = ย้ายกลางเดือน (ชีตที่เติมแล้ว) */
        notes.push([
          A.sn,
          A.code + ' — เพิ่มให้ไม่ได้: ชีตนี้เติมไปแล้ว (เพิ่มได้เฉพาะใบเปล่า) ใส่เองในใบเช็ค',
        ]);
        continue;
      }
      if (plan[A.sn].some(x => nk(x.code) === nk(A.code))) continue;
      const t = I.blocks[I.blocks.length - 1],
        k = '\u0001add:' + A.code;
      ADD[k] = I;
      const e = { code: A.code, from: k, s: t.s, add: A },
        gi = opt.ins
          ? plan[A.sn].findIndex(x => cmpN(x.code, A.code) > 0)
          : -1; /* 5.5.6: opt.ins = แทรกก่อนจอแรกที่เลขมากกว่า (ไม่เรียงจอเดิมใหม่) */
      if (gi >= 0) plan[A.sn].splice(gi, 0, e);
      else plan[A.sn].push(e);
    }
    /* 5.4: เอาจอออกจากชีต (ย้ายไปใบของคนอื่นตามฐานข้อมูลจอ) — เฉพาะชีตที่ยังไม่มีแถบวันที่ (ใบเปล่า) • ไม่เอาจอสุดท้ายของชีตออก */
    const removed = [];
    for (const D of opt.dels || []) {
      const I = info[D.sn];
      if (!I) {
        notes.push([
          D.sn,
          D.code +
            ' — เอาออกไม่ได้: ชีตนี้ไม่ใช่แบบบล็อกจอ 3 คอลัมน์ (รหัสจอแถว 10 หรือ 11) เอาออกเองในใบเช็ค',
        ]);
        continue;
      }
      if (I.filled && !opt.filled) {
        /* 5.5.24: opt.filled = ย้ายกลางเดือน (ชีตที่เติมแล้ว) */
        notes.push([
          D.sn,
          D.code + ' — เอาออกไม่ได้: ชีตนี้เติมไปแล้ว (ย้ายได้เฉพาะใบเปล่า) เอาออกเองในใบเช็ค',
        ]);
        continue;
      }
      const keep = plan[D.sn].filter(x => nk(x.code) !== nk(D.code));
      if (keep.length === plan[D.sn].length) continue;
      if (!keep.length && !opt.empty) {
        /* 5.5.3: opt.empty = ย้ายจอสุดท้ายของชีตได้ (ชีตนั้นซ่อนไว้หลังย้าย) */
        notes.push([D.sn, D.code + ' — เอาออกไม่ได้: เป็นจอเดียวในชีตนี้ เอาออกเองในใบเช็ค']);
        continue;
      }
      plan[D.sn] = keep;
      removed.push({ sheet: D.sn, code: D.code });
    }
    /* ชื่อชีตใหม่ */
    const newName = {};
    for (const m in created) {
      let nm = SHEETNAME[m];
      if (!nm) {
        const sib = Object.keys(info).find(sn => /40|80/.test(sn));
        nm = sib
          ? sib.replace(/40|80/, m.slice(0, 2)).replace(/blue|red/i, w => {
              const t = m.slice(2).toUpperCase();
              return w === w.toUpperCase()
                ? t
                : w[0] === w[0].toUpperCase()
                  ? t[0] + t.slice(1).toLowerCase()
                  : t.toLowerCase();
            })
          : CANON[m];
      }
      while (names.includes(nm)) nm += ' (2)';
      newName['\u0000new:' + m] = nm;
    }
    for (const mv of moves) if (newName[mv.to]) ((mv.to = newName[mv.to]), (mv.created = true));
    for (const k in newName) ((plan[newName[k]] = plan[k]), delete plan[k]);
    /* เรียงตามเลขจอ */
    for (const sn in plan) if (opt.sort) plan[sn].sort((a, b) => cmpN(a.code, b.code));
    /* ชีตที่ต้องแก้ */
    const touched = new Set();
    for (const sn in plan) {
      if (!info[sn]) {
        touched.add(sn);
        continue;
      }
      const old = info[sn].blocks.map(b => b.code).join('|'),
        nw = plan[sn].map(x => x.code).join('|');
      if (old !== nw) touched.add(sn);
    }
    /* แผนที่คอลัมน์: (sheet, col) → [sheet, col] */
    const dstOf = {}; /* from|s → [sheet, newStart] */
    for (const sn in plan) {
      const base = info[sn]
        ? info[sn].base
        : info[created[Object.keys(created).find(m => newName['\u0000new:' + m] === sn)].from].base;
      plan[sn].forEach((x, i) => (dstOf[x.from + '|' + x.s] = [sn, base + 3 * i]));
    }
    const tailShift = sn => (plan[sn].length - info[sn].blocks.length) * 3;
    const map = (sh, c) => {
      const I = info[sh];
      if (!I || (!touched.has(sh) && !moves.some(m => m.from === sh))) return [sh, c];
      if (c < I.base) return [sh, c];
      if (c > I.end) return [sh, c + tailShift(sh)];
      const s = I.base + Math.floor((c - I.base) / 3) * 3,
        d = dstOf[sh + '|' + s];
      return d ? [d[0], d[1] + (c - s)] : null;
    };
    /* ---------- ป้ายแพค ---------- */
    const labelOf = {};
    for (const sn in info) {
      const I = info[sn];
      for (const b of I.blocks) {
        const t = strV(I.wsv, b.s + 1, 10);
        if (t && mediaOf(t) === I.media) labelOf[I.media] = labelOf[I.media] || t;
      }
    }
    const lab = m => labelOf[m] || CANON[m];
    const badLab = Object.keys(info).some(sn =>
      info[sn].blocks.some(b => {
        const x = strV(info[sn].wsv, b.s + 1, 10);
        return x && mediaOf(x) && mediaOf(x) !== info[sn].media;
      }),
    );
    if (!touched.size && !badLab) return { buf, moves, notes, relabeled: [], sorted: [], ana: 0 };
    /* ---------- เขียนชีต ---------- */
    const out = {}; /* sn → { doc, isNew, baseSn, L, drawing } */
    const relabeled = [];
    const txtCell = (doc, c, text) => {
      while (c.firstChild) c.removeChild(c.firstChild);
      c.setAttribute('t', 'inlineStr');
      const is = doc.createElementNS(NS, 'is'),
        t = doc.createElementNS(NS, 't');
      t.textContent = text;
      is.appendChild(t);
      c.appendChild(is);
    };
    const valCell = (doc, c, v) => {
      while (c.firstChild) c.removeChild(c.firstChild);
      c.removeAttribute('t');
      if (v == null) return;
      if (typeof v === 'number') {
        const e = doc.createElementNS(NS, 'v');
        e.textContent = String(v);
        c.appendChild(e);
      } else txtCell(doc, c, String(v));
    };
    const layoutOf = sn => {
      const isNew = !info[sn];
      const m0 = isNew ? Object.keys(created).find(m => newName['\u0000new:' + m] === sn) : null;
      const baseSn = isNew ? created[m0].from : sn;
      const I = info[baseSn];
      const nNew = plan[sn].length,
        tail = (nNew - I.blocks.length) * 3;
      const colOwn = c => {
        if (c < I.base) return c;
        if (c > I.end) return c + tail;
        const q = map(baseSn, c);
        return q && q[0] === sn ? q[1] : null;
      };
      return {
        sn,
        isNew,
        m0,
        baseSn,
        I,
        nNew,
        tail,
        colOwn,
        media: isNew ? m0 : I.media,
        base: I.base,
        end: I.end,
        newEnd: I.base + nNew * 3 - 1,
      };
    };
    const mapRangeL = (L, c1, c2, r1) => {
      if (c2 < L.base || c1 > L.end) {
        const a = L.colOwn(c1),
          b = L.colOwn(c2);
        return a != null && b != null ? [a, b] : null;
      }
      const bi = c => Math.floor((c - L.base) / 3);
      if (r1 != null && r1 <= 5 && c2 === L.end && L.nNew) {
        /* แถบหัวชีต (แถว 1–5) คลุมถึงจอสุดท้าย → ยาวตามจำนวนจอใหม่ */
        const a = c1 < L.base ? c1 : L.base + ((c1 - L.base) % 3);
        return [a, L.newEnd];
      }
      if (c1 >= L.base && c2 <= L.end && bi(c1) === bi(c2)) {
        const a = L.colOwn(c1),
          b = L.colOwn(c2);
        return a != null && b != null ? [a, b] : null;
      }
      if (!L.nNew) return null;
      const a = c1 < L.base ? c1 : L.base + ((c1 - L.base) % 3);
      const b = c2 > L.end ? c2 + L.tail : L.newEnd - (2 - ((c2 - L.base) % 3));
      return a <= b ? [a, b] : null;
    };
    const mapSqL = (L, sq, banner) =>
      sq
        .split(/\s+/)
        .filter(Boolean)
        .map(rg => {
          const m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(rg);
          if (!m) return rg;
          const c1 = col2n(m[1]),
            c2 = m[3] ? col2n(m[3]) : c1;
          const R = mapRangeL(L, Math.min(c1, c2), Math.max(c1, c2), banner ? +m[2] : null);
          if (!R) return null;
          return m[3] ? n2col(R[0]) + m[2] + ':' + n2col(R[1]) + m[4] : n2col(R[0]) + m[2];
        })
        .filter(Boolean)
        .join(' ');
    for (const sn of Object.keys(plan)) {
      if (!touched.has(sn)) continue;
      const L = layoutOf(sn),
        I = L.I,
        baseSn = L.baseSn;
      const doc = P.parseFromString(I.xml, 'application/xml');
      unshare(doc);
      const W = doc.documentElement;
      const sd = doc.getElementsByTagNameNS(NS, 'sheetData')[0];
      const grid = new Map(),
        rowAttr = new Map();
      const put = (r, c, el) => {
        if (!grid.has(r)) grid.set(r, new Map());
        el.setAttribute('r', n2col(c) + r);
        grid.get(r).set(c, el);
      };
      /* refs in own cells: base sheet columns follow this sheet's layout; anything that ends up elsewhere → keep the cached value */
      const refOwn = (sh, c) => {
        if (sh === baseSn) {
          const n = L.colOwn(c);
          return n != null ? [sn, n] : map(sh, c) || [sh, c];
        }
        return map(sh, c);
      };
      for (const re of kids(sd, 'row')) {
        const r = +re.getAttribute('r');
        rowAttr.set(r, re);
        for (const c of kids(re, 'c')) {
          const n = L.colOwn(col2n(c.getAttribute('r').match(/[A-Z]+/)[0]));
          if (n == null) continue;
          const f = c.getElementsByTagNameNS(NS, 'f')[0];
          if (f && f.textContent) {
            const t = trF(f.textContent, baseSn, sn, refOwn, { local: true });
            if (t.bad) valCell(doc, c, (I.wsv[c.getAttribute('r')] || {}).v);
            else f.textContent = t.f;
          }
          put(r, n, c);
        }
      }
      /* จอที่ย้ายเข้ามาจากชีตอื่น */
      const incoming = plan[sn].filter(x => x.from !== baseSn);
      if (incoming.length) {
        const hrT = I.hr;
        let lastV = hrT,
          lastBar = hrT;
        for (const [r, row] of I.rows)
          if (r > hrT)
            for (const [cn, el] of row.cells)
              if (cn >= I.base && cn <= I.end + 3 && hasVal(el)) {
                lastV = Math.max(lastV, r);
                break;
              }
        for (const [r] of I.rows) if (r > lastBar && numV(I.wsv, I.base, r)) lastBar = r;
        const trail = lastBar >= lastV;
        let R0 = lastV + 3;
        const b0 = L.base;
        /* 4.1.2: แบบช่องว่างของแต่ละคอลัมน์ในจอเดิมของชีตนี้ (ช่องที่ไม่มีค่า ไม่ใช่แถบวันที่) — ใช้ทำเส้นตารางให้จอที่ย้ายเข้ามา */
        const GS = [0, 1, 2].map(i => {
          const m = new Map();
          for (const [r, row] of I.rows) {
            if (r <= hrT || numV(I.wsv, I.base, r)) continue;
            const el = row.cells.get(I.base + i),
              s = el && !hasVal(el) ? el.getAttribute('s') : null;
            if (s) m.set(s, (m.get(s) || 0) + 1);
          }
          let b = null,
            n = 0;
          for (const [s, c] of m)
            if (c > n) {
              n = c;
              b = s;
            }
          return b;
        });
        for (const x of incoming) {
          const Sx = IX(x.from),
            dS = dstOf[x.from + '|' + x.s][1];
          const cp = (r, c, nr, nc) => {
            const row = Sx.rows.get(r),
              el = row && row.cells.get(c);
            if (!el) return null;
            const k = doc.importNode(el, true);
            const f = k.getElementsByTagNameNS(NS, 'f')[0];
            if (f) {
              const t = f.textContent
                ? x.add
                  ? trF(
                      f.textContent,
                      sn,
                      sn,
                      (sh, cc) =>
                        sh === sn && cc >= x.s && cc <= x.s + 2 ? [sn, dS + cc - x.s] : map(sh, cc),
                      { local: true },
                    )
                  : trF(f.textContent, x.from, sn, map, { local: true })
                : { bad: true };
              if (t.bad) valCell(doc, k, (Sx.wsv[n2col(c) + r] || {}).v);
              else f.textContent = t.f;
            }
            put(nr, nc, k);
            return k;
          };
          for (let r = 1; r <= Sx.hr; r++) for (let i = 0; i < 3; i++) cp(r, x.s + i, r, dS + i);
          /* 4.1.2: แถวข้อมูลของจอที่ย้ายเข้ามามีเส้นตารางเหมือนจอเดิมของชีตนี้ ตลอดความยาวตาราง (เดิมช่องว่างไม่มีเส้น เหลือเส้นเฉพาะช่องที่มีค่า) */
          for (const [r, row] of I.rows) {
            if (r <= hrT || r > hrT + 3000) continue;
            const bar = !!numV(
              I.wsv,
              I.base,
              r,
            ); /* แถบวันที่ของชีตนี้ → ใช้สีแถบแบบจอเดิม (ตอนเติมระบบจัดแถบใหม่ แถบที่เลื่อนไปกลายเป็นแถวหนังตามปกติ) */
            for (let i = 0; i < 3; i++) {
              const ref = row.cells.get(I.base + i),
                st = ref && ref.getAttribute('s');
              if (!st || (!bar && GS[i] == null) || (grid.get(r) && grid.get(r).has(dS + i))) continue;
              const e = doc.createElementNS(NS, 'c');
              e.setAttribute('s', bar ? st : GS[i]);
              put(r, dS + i, e);
            }
          }
          if (x.add) {
            /* 4.8.1: หัวตารางของจอใหม่ = แบบของจอสุดท้าย แล้วเปลี่ยนรหัส / Format / สถานที่ เป็นของจอใหม่ ข้อความอื่นในคอลัมน์รหัสเอาออก */
            const A = x.add,
              cc = x.s + 2,
              hv = [];
            for (let r = 9; r <= Sx.hr; r++) {
              const x0 = Sx.wsv[n2col(cc) + r];
              if (x0 && x0.v != null && !x0.f && String(x0.v).trim()) hv.push([r, String(x0.v).trim()]);
            }
            const setT = (r, t) => {
              let e = grid.get(r) && grid.get(r).get(dS + 2);
              if (!e) {
                e = doc.createElementNS(NS, 'c');
                const tc = Sx.rows.get(r) && Sx.rows.get(r).cells.get(cc);
                if (tc && tc.getAttribute('s')) e.setAttribute('s', tc.getAttribute('s'));
                put(r, dS + 2, e);
              }
              if (t == null || t === '') {
                while (e.firstChild) e.removeChild(e.firstChild);
                e.removeAttribute('t');
              } else txtCell(doc, e, t);
            };
            const cr = (hv.find(([, v]) => codeOf(v)) || [])[0] || 11;
            setT(cr, A.code);
            const af = hv.filter(([r]) => r > cr);
            let fr = 0,
              lr = 0;
            if (af.length >= 2) {
              fr = af[0][0];
              lr = af[1][0];
            } else if (af.length === 1) {
              if (/[\u0E00-\u0E7F]/.test(af[0][1]) || af[0][1].length > 14) lr = af[0][0];
              else fr = af[0][0];
            }
            if (fr) {
              const old = af.find(([r]) => r === fr)[1];
              setT(fr, A.fmt ? (/^\(/.test(old) ? '(' + A.fmt + ')' : A.fmt) : '');
            }
            if (lr) setT(lr, A.loc || '');
            for (const [r] of af) if (r !== fr && r !== lr) setT(r, '');
            let pr = 9; /* 5.5.5: แถวผลวิเคราะห์ (%) ของชีตนี้ */
            for (let r = 5; r <= 13; r++)
              if (/ผลวิเคราะห์/.test(strV(Sx.wsv, x.s + 1, r))) {
                pr = r;
                break;
              }
            if (A.hist && A.hist.length) {
              /* 5.5.24: ย้ายกลางเดือน — หนังเดิมของจอนี้จากใบของคนเดิม (ตามแถบวันที่) วางไว้ท้ายชีต แบบเดียวกับจอที่ย้ายเข้ามาจากชีตอื่น ตอนเติมระบบจัดแถวให้ตรงกับแถบของชีตนี้ */
              if (I._phs === undefined) {
                const m = new Map();
                for (const [r, row] of I.rows) {
                  if (r <= hrT) continue;
                  for (const [cn, el] of row.cells) {
                    if (cn < I.base || (cn - I.base) % 3 !== 2) continue;
                    const xv = I.wsv[n2col(cn) + r];
                    if (
                      xv &&
                      typeof xv.v === 'number' &&
                      Number.isInteger(xv.v) &&
                      xv.v >= 1 &&
                      xv.v <= 31 &&
                      el.getAttribute('s')
                    )
                      m.set(el.getAttribute('s'), (m.get(el.getAttribute('s')) || 0) + 1);
                  }
                }
                let b = null,
                  n = 0;
                for (const [k, c] of m)
                  if (c > n) {
                    n = c;
                    b = k;
                  }
                I._phs = b; /* สีช่องวันที่ถ่ายที่ชีตนี้ใช้ (พื้นดำ ตัวเลขขาว) */
              }
              const cell = (i, v) => {
                let e = grid.get(R0) && grid.get(R0).get(dS + i);
                if (!e) {
                  e = doc.createElementNS(NS, 'c');
                  put(R0, dS + i, e);
                }
                const st = i === 2 && typeof v === 'number' && I._phs != null ? I._phs : GS[i];
                if (st != null) e.setAttribute('s', st);
                if (typeof v === 'number') valCell(doc, e, v);
                else txtCell(doc, e, String(v));
              };
              for (const [d, rows] of A.hist) {
                const bc = doc.createElementNS(NS, 'c');
                valCell(doc, bc, d);
                put(R0, b0, bc);
                if (dS !== b0) {
                  const xc = doc.createElementNS(NS, 'c'),
                    xf = doc.createElementNS(NS, 'f'),
                    xv = doc.createElementNS(NS, 'v');
                  xf.textContent = n2col(b0) + R0;
                  xv.textContent = String(d);
                  xc.appendChild(xf);
                  xc.appendChild(xv);
                  put(R0, dS, xc);
                }
                R0++;
                for (const q of rows) {
                  if (q.note) cell(0, q.note);
                  cell(1, q.nm);
                  if (q.ph != null && q.ph !== '') cell(2, q.ph);
                  R0++;
                }
              }
              R0 += 2;
            }
            added.push({ sheet: sn, code: A.code, col: n2col(dS + 2), pr });
            continue;
          }
          /* หนังของจอนี้ตามแถบวันที่ของชีตเดิม → วางไว้ท้ายชีต พร้อมแถบวันที่ (ตอนเติม ระบบจัดแถวให้ตรงกับแถบของชีตนี้) */
          const bars = [];
          for (let r = Sx.hr; r <= Sx.hr + 1500; r++) {
            const v = numV(Sx.wsv, Sx.base, r) || numV(Sx.wsv, x.s, r);
            if (v) bars.push([r, v]);
          }
          let lastSrc = Sx.hr;
          for (const [r, row] of Sx.rows)
            if ([0, 1, 2].some(i => hasVal(row.cells.get(x.s + i)))) lastSrc = Math.max(lastSrc, r);
          for (let i = 0; i < bars.length; i++) {
            const [br, d] = bars[i],
              nxt = i + 1 < bars.length ? bars[i + 1][0] : lastSrc + 1;
            const ent = [];
            for (let r = br + 1; r < nxt; r++)
              if (strV(Sx.wsv, x.s + 1, r) || /^ออก/.test(strV(Sx.wsv, x.s, r))) ent.push(r);
            if (!ent.length) continue;
            const bc = doc.createElementNS(NS, 'c');
            valCell(doc, bc, d);
            put(R0, b0, bc);
            if (dS !== b0) {
              const xc = doc.createElementNS(NS, 'c'),
                xf = doc.createElementNS(NS, 'f'),
                xv = doc.createElementNS(NS, 'v');
              xf.textContent = n2col(b0) + R0;
              xv.textContent = String(d);
              xc.appendChild(xf);
              xc.appendChild(xv);
              put(R0, dS, xc);
            }
            R0++;
            for (const r of ent) {
              for (let k = 0; k < 3; k++) cp(r, x.s + k, R0, dS + k);
              R0++;
            }
          }
          R0 += 2;
        }
        if (trail && lastBar > hrT && R0 > lastV + 3) {
          /* 5.6.6: เดิมใบเปล่า (มีแค่แถบแรก) ก็ใส่ — วันที่หลงที่แถว 24 เป็นตัวเลข 46357 */
          const v = numV(I.wsv, I.base, lastBar);
          if (v) {
            const bc = doc.createElementNS(NS, 'c');
            valCell(doc, bc, v);
            put(R0, b0, bc);
          }
        }
      }
      /* ป้ายแพค (แถว 10 ช่องชื่อหนัง) ให้ตรงกับชีต */
      plan[sn].forEach((x, i) => {
        const S0 = IX(x.from),
          rr =
            mediaOf(strV(S0.wsv, x.s + 1, 10)) || !mediaOf(strV(S0.wsv, x.s + 1, 11)) ? 10 : 11 /* 5.5.5 */,
          col = L.base + 3 * i + 1,
          c = grid.get(rr) && grid.get(rr).get(col);
        if (!c) return;
        const cur = strV(S0.wsv, x.s + 1, rr);
        if (cur && mediaOf(cur) === L.media) return;
        txtCell(doc, c, lab(L.media));
        if (!moves.some(m => m.code === x.code && m.from === x.from))
          relabeled.push({ sheet: sn, code: x.code, from: cur, to: lab(L.media) });
      });
      /* 5.5.2: ใบเปล่าที่แถบแรกมีวันที่แล้ว — หลังเพิ่ม / เอาจอออก สูตรต่อกันของแถบแรก (=C21, =F21 …) อ้างจอก่อนหน้าตามลำดับใหม่ */
      if ((opt.adds || opt.dels) && !I.filled && I.hr && grid.get(I.hr)) {
        const brow = grid.get(I.hr),
          dv = numV(I.wsv, I.base, I.hr),
          isRef = f => !!f && /^\$?[A-Z]{1,3}\$?\d+$/.test(f.textContent.trim().replace(/^=/, ''));
        plan[sn].forEach((x, i) => {
          const c = brow.get(L.base + 3 * i),
            f = c && c.getElementsByTagNameNS(NS, 'f')[0];
          if (!c) return;
          if (!i) {
            if (isRef(f) && dv) valCell(doc, c, dv);
            return;
          } /* 5.6.6: จอที่แทรกเป็นจอแรกของชีต (เช่น DGT040 ก่อน DGT041) ได้สูตรของจออื่นมา (=L21) → ใส่วันที่ */
          if (isRef(f)) f.textContent = n2col(L.base + 3 * (i - 1)) + I.hr;
          else if (!f && dv && !c.getAttribute('t')) {
            const v0 = c.getElementsByTagNameNS(NS, 'v')[0];
            if (v0 && +v0.textContent === dv) {
              /* จอแรกเดิมที่เลื่อนไปทางขวา มีวันที่เป็นค่า → สูตรอ้างจอก่อนหน้าแบบจออื่น */
              valCell(doc, c, null);
              const xf = doc.createElementNS(NS, 'f'),
                xv = doc.createElementNS(NS, 'v');
              xf.textContent = n2col(L.base + 3 * (i - 1)) + I.hr;
              xv.textContent = String(dv);
              c.appendChild(xf);
              c.appendChild(xv);
            }
          }
        });
      }
      /* sheetData ใหม่ */
      while (sd.firstChild) sd.removeChild(sd.firstChild);
      const rowsAll = new Set([...grid.keys()]);
      for (const [r, old] of rowAttr) if (old.getAttribute('ht') || old.getAttribute('s')) rowsAll.add(r);
      for (const r of [...rowsAll].sort((a, b) => a - b)) {
        const old = rowAttr.get(r);
        const re = old ? old.cloneNode(false) : doc.createElementNS(NS, 'row');
        re.removeAttribute('spans');
        re.setAttribute('r', r);
        const row = grid.get(r);
        if (row) for (const c of [...row.keys()].sort((a, b) => a - b)) re.appendChild(row.get(c));
        sd.appendChild(re);
      }
      const kill = ln => {
        for (const e of [...W.children]) if (e.localName === ln) W.removeChild(e);
      };
      kill('dimension');
      kill('sortState');
      /* merge */
      const mcs = W.getElementsByTagNameNS(NS, 'mergeCells')[0];
      if (mcs) {
        for (const mc of kids(mcs, 'mergeCell')) {
          const q = mapSqL(L, mc.getAttribute('ref'), true);
          if (q && !/\s/.test(q) && q.includes(':')) mc.setAttribute('ref', q);
          else mcs.removeChild(mc);
        }
        for (const x of incoming) {
          const Sx = IX(x.from),
            dS = dstOf[x.from + '|' + x.s][1];
          const sm = Sx.src.getElementsByTagNameNS(NS, 'mergeCells')[0];
          if (sm)
            for (const mc of kids(sm, 'mergeCell')) {
              const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(mc.getAttribute('ref'));
              if (!m) continue;
              const c1 = col2n(m[1]),
                c2 = col2n(m[3]);
              if (c1 >= x.s && c2 <= x.s + 2 && +m[4] <= Sx.hr) {
                const e = doc.createElementNS(NS, 'mergeCell');
                e.setAttribute('ref', n2col(dS + c1 - x.s) + m[2] + ':' + n2col(dS + c2 - x.s) + m[4]);
                mcs.appendChild(e);
              }
            }
        }
        mcs.setAttribute('count', kids(mcs, 'mergeCell').length);
        mcDedupe(mcs); /* 5.6.4 */
      }
      /* conditional formatting */
      for (const cf of kids(W, 'conditionalFormatting')) {
        const q = mapSqL(L, cf.getAttribute('sqref'));
        if (q) cf.setAttribute('sqref', q);
        else W.removeChild(cf);
      }
      /* ความกว้างคอลัมน์ */
      const cols = kids(W, 'cols')[0];
      if (cols) {
        const list = [];
        for (const e of kids(cols, 'col')) {
          const a = +e.getAttribute('min'),
            b = +e.getAttribute('max');
          if (a < L.base) list.push([a, Math.min(b, L.base - 1), e]);
          if (b > L.end) {
            const lo = Math.max(a, L.end + 1) + L.tail,
              hi = Math.min(16384, b + L.tail);
            if (lo <= hi) list.push([lo, hi, e]);
          }
          for (let c = Math.max(a, L.base); c <= Math.min(b, L.end); c++) {
            const n = L.colOwn(c);
            if (n != null) list.push([n, n, e]);
          }
        }
        for (const x of incoming) {
          const Sx = IX(x.from),
            dS = dstOf[x.from + '|' + x.s][1];
          const sc = Sx.src.getElementsByTagNameNS(NS, 'col');
          for (let i = 0; i < 3; i++) {
            const e = [...sc].find(
              z => +z.getAttribute('min') <= x.s + i && +z.getAttribute('max') >= x.s + i,
            );
            if (e) list.push([dS + i, dS + i, doc.importNode(e, true)]);
          }
        }
        list.sort((p, q) => p[0] - q[0]);
        while (cols.firstChild) cols.removeChild(cols.firstChild);
        let last = 0;
        for (const [a, b, e0] of list) {
          const lo = Math.max(a, last + 1);
          if (lo > b) continue;
          const e = e0.cloneNode(true);
          e.setAttribute('min', lo);
          e.setAttribute('max', b);
          cols.appendChild(e);
          last = b;
        }
      }
      /* ปุ่ม ActiveX ของจอที่ย้ายออก (ปุ่มอยู่กับโค้ดของชีตเดิม ย้ายไปชีตอื่นไม่ได้) */
      const dead = new Set();
      if (L.isNew) {
        for (const ln of ['legacyDrawing', 'legacyDrawingHF', 'controls', 'picture', 'oleObjects']) kill(ln);
        for (const e of [...W.children])
          if (e.localName === 'AlternateContent' && e.getElementsByTagNameNS(NS, 'controls').length)
            W.removeChild(e);
        const sp = W.getElementsByTagNameNS(NS, 'sheetPr')[0];
        if (sp) sp.removeAttribute('codeName');
        for (const ln of ['tableParts', 'hyperlinks']) kill(ln);
        for (const e of W.getElementsByTagName('*'))
          if (e.hasAttributeNS(RNS, 'id'))
            e.removeAttributeNS(RNS, 'id'); /* ชีตใหม่ไม่มีไฟล์ rels เดิม (เช่น printerSettings) */
        for (const sv of W.getElementsByTagNameNS(NS, 'sheetView')) sv.removeAttribute('tabSelected');
      } else {
        for (const ctl of [...W.getElementsByTagNameNS(NS, 'control')]) {
          const an = ctl.getElementsByTagNameNS(NS, 'anchor')[0];
          if (!an) continue;
          const cs = [...an.getElementsByTagNameNS(XNS, 'col')];
          if (!cs.length) continue;
          if (L.colOwn(+cs[0].textContent + 1) == null) {
            dead.add(ctl.getAttribute('shapeId'));
            dead.add(ctl.getAttribute('name'));
            continue;
          }
          for (const e of cs) {
            const n = L.colOwn(+e.textContent + 1);
            if (n != null) e.textContent = n - 1;
          }
        }
        for (const ac of [
          ...W.getElementsByTagNameNS(
            'http://schemas.openxmlformats.org/markup-compatibility/2006',
            'AlternateContent',
          ),
        ]) {
          const ctl = ac.getElementsByTagNameNS(NS, 'control')[0];
          if (ctl && (dead.has(ctl.getAttribute('shapeId')) || dead.has(ctl.getAttribute('name'))))
            ac.parentNode.removeChild(ac);
        }
      }
      out[sn] = { doc, L, dead };
    }
    /* drawing / VML ของชีตที่จัดใหม่: เลื่อนตามคอลัมน์ ลบปุ่มของจอที่ย้ายออก — ชีตใหม่ได้สำเนารูปที่ไม่ใช่ปุ่ม */
    const relOf = p => p.replace(/[^/]+$/, m => '_rels/' + m + '.rels');
    const resolve = (base, t) => {
      const a = base.split('/').slice(0, -1);
      for (const s of t.split('/')) s === '..' ? a.pop() : a.push(s);
      return a.join('/');
    };
    const ctype = P.parseFromString(await zip.file('[Content_Types].xml').async('string'), 'application/xml');
    let nextDrawing = 1,
      ctChanged = false;
    for (const k of Object.keys(zip.files)) {
      const m = k.match(/^xl\/drawings\/drawing(\d+)\.xml$/);
      if (m) nextDrawing = Math.max(nextDrawing, +m[1] + 1);
    }
    const fixDrawing = (d, L, dead, isNew) => {
      const anchors = [
        ...d.documentElement.getElementsByTagNameNS(XNS, 'twoCellAnchor'),
        ...d.documentElement.getElementsByTagNameNS(XNS, 'oneCellAnchor'),
      ];
      for (const a of anchors) {
        const cnv = a.getElementsByTagNameNS(XNS, 'cNvPr')[0],
          nm = cnv ? cnv.getAttribute('name') : '',
          id = cnv ? cnv.getAttribute('id') : '';
        const holder = a.parentNode && a.parentNode.localName === 'Choice' ? a.parentNode.parentNode : a;
        const isCtl =
          /^CommandButton|^ToggleButton|^CheckBox/i.test(nm) || (cnv && cnv.getAttribute('hidden') === '1');
        if (dead.has(nm) || dead.has(id) || (isNew && isCtl)) {
          if (holder.parentNode) holder.parentNode.removeChild(holder);
          continue;
        }
        const cs = [...a.children]
          .filter(e => e.localName === 'from' || e.localName === 'to')
          .map(e => e.getElementsByTagNameNS(XNS, 'col')[0]);
        if (!cs[0]) continue;
        const n0 = L.colOwn(+cs[0].textContent + 1);
        if (n0 == null) {
          const w = cs[1] ? +cs[1].textContent - +cs[0].textContent : 0;
          cs[0].textContent = L.base;
          if (cs[1]) cs[1].textContent = L.base + w;
          continue;
        }
        for (const e of cs) {
          if (!e) continue;
          const n = L.colOwn(+e.textContent + 1);
          if (n != null) e.textContent = n - 1;
        }
      }
    };
    for (const sn in out) {
      const O = out[sn],
        L = O.L;
      const rp = relOf(path[L.baseSn]),
        rf = zip.file(rp);
      if (!rf) continue;
      const rels = P.parseFromString(await rf.async('string'), 'application/xml');
      for (const r of [...rels.getElementsByTagName('Relationship')]) {
        const ty = r.getAttribute('Type'),
          tp = resolve(path[L.baseSn], r.getAttribute('Target'));
        const f = zip.file(tp);
        if (!f) continue;
        if (/\/drawing$/.test(ty)) {
          const d = P.parseFromString(await f.async('string'), 'application/xml');
          fixDrawing(d, L, O.dead, L.isNew);
          if (!L.isNew) zip.file(tp, ser(d));
          else if ([...d.documentElement.children].length) {
            const np = 'xl/drawings/drawing' + nextDrawing++ + '.xml';
            zip.file(np, ser(d));
            const dr = zip.file(relOf(tp));
            if (dr) zip.file(relOf(np), await dr.async('string'));
            const ov = ctype.createElementNS(ctype.documentElement.namespaceURI, 'Override');
            ov.setAttribute('PartName', '/' + np);
            ov.setAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.drawing+xml');
            ctype.documentElement.appendChild(ov);
            ctChanged = true;
            O.drawing = '../drawings/' + np.split('/').pop();
          }
        } else if (/\/vmlDrawing$/.test(ty) && !L.isNew) {
          let v = await f.async('string');
          v = v.replace(/<v:shape\b[\s\S]*?<\/v:shape>/g, sh => {
            const id = (sh.match(/\bid="([^"]+)"/) || [])[1],
              spid = (sh.match(/o:spid="_x0000_s(\d+)"/) || [])[1] || '';
            if (O.dead.has(id) || O.dead.has(spid)) return '';
            return sh.replace(/<x:Anchor>\s*([\d\s,]+)<\/x:Anchor>/, (all, a) => {
              const n = a.split(',').map(s => +s.trim());
              for (const k of [0, 4]) {
                const q = L.colOwn(n[k] + 1);
                if (q != null) n[k] = q - 1;
              }
              return '<x:Anchor>\n    ' + n.join(', ') + '</x:Anchor>';
            });
          });
          zip.file(tp, v);
        }
      }
      if (L.isNew) {
        const W = O.doc.documentElement;
        for (const e of [...W.children]) if (e.localName === 'drawing') W.removeChild(e);
        if (O.drawing) {
          const de = O.doc.createElementNS(NS, 'drawing');
          de.setAttributeNS(RNS, 'r:id', 'rId1');
          const after = [...W.children].find(e =>
            [
              'legacyDrawing',
              'legacyDrawingHF',
              'picture',
              'oleObjects',
              'controls',
              'webPublishItems',
              'tableParts',
              'extLst',
            ].includes(e.localName),
          );
          W.insertBefore(de, after || null);
        }
      }
    }
    if (ctChanged) zip.file('[Content_Types].xml', ser(ctype));
    /* ชีตใหม่: ไฟล์ส่วนต่าง ๆ ของ workbook */
    let nextSheet = 1;
    for (const k of Object.keys(zip.files)) {
      const m = k.match(/^xl\/worksheets\/sheet(\d+)\.xml$/);
      if (m) nextSheet = Math.max(nextSheet, +m[1] + 1);
    }
    const ct = P.parseFromString(await zip.file('[Content_Types].xml').async('string'), 'application/xml');
    const wbSheets = wx.getElementsByTagNameNS(NS, 'sheets')[0];
    for (const sn in out) {
      const O = out[sn];
      if (!O.L.isNew) {
        zip.file(path[sn], ser(O.doc));
        continue;
      }
      const part = 'xl/worksheets/sheet' + nextSheet++ + '.xml';
      zip.file(part, ser(O.doc));
      if (O.drawing)
        zip.file(
          relOf(part),
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="' +
            O.drawing +
            '"/></Relationships>',
        );
      let id = 1;
      for (const r of relsX.getElementsByTagName('Relationship'))
        id = Math.max(id, +(r.getAttribute('Id').replace(/\D/g, '') || 0) + 1);
      const rel = relsX.createElementNS(relsX.documentElement.namespaceURI, 'Relationship');
      rel.setAttribute('Id', 'rId' + id);
      rel.setAttribute(
        'Type',
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet',
      );
      rel.setAttribute('Target', part.replace(/^xl\//, ''));
      relsX.documentElement.appendChild(rel);
      const ov = ct.createElementNS(ct.documentElement.namespaceURI, 'Override');
      ov.setAttribute('PartName', '/' + part);
      ov.setAttribute(
        'ContentType',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
      );
      ct.documentElement.appendChild(ov);
      let sid = 1;
      for (const s of wbSheets.children) sid = Math.max(sid, +s.getAttribute('sheetId') + 1);
      const se = wx.createElementNS(NS, 'sheet');
      se.setAttribute('name', sn);
      se.setAttribute('sheetId', sid);
      se.setAttributeNS(RNS, 'r:id', 'rId' + id);
      /* ตำแหน่งแท็บ: ต่อจากชีตจอแยกที่อยู่ก่อนตามลำดับ 40B 40R 80B 80R CITY Spare */
      const m = mediaOf(sn),
        rank = x => PKG.indexOf(mediaOf(x) || ''),
        list = [...wbSheets.children];
      let pos = -1;
      list.forEach((s, i) => {
        const nm = s.getAttribute('name');
        if (!notChk(nm) && PKG.includes(mediaOf(nm) || '') && rank(nm) <= PKG.indexOf(m)) pos = i;
      });
      if (pos < 0)
        pos =
          list.findIndex(
            s => !notChk(s.getAttribute('name')) && PKG.includes(mediaOf(s.getAttribute('name')) || ''),
          ) - 1;
      const at = list[pos + 1] || null;
      wbSheets.insertBefore(se, at);
      const idx = pos + 1;
      for (const dn of wx.getElementsByTagNameNS(NS, 'definedName')) {
        const l = dn.getAttribute('localSheetId');
        if (l != null && +l >= idx) dn.setAttribute('localSheetId', +l + 1);
      }
      for (const bv of wx.getElementsByTagNameNS(NS, 'workbookView')) {
        const a = bv.getAttribute('activeTab');
        if (a != null && +a >= idx) bv.setAttribute('activeTab', +a + 1);
      }
      const app = zip.file('docProps/app.xml');
      if (app) {
        let a = await app.async('string');
        a = a.replace(
          /(<vt:lpstr>Worksheets<\/vt:lpstr><\/vt:variant><vt:variant><vt:i4>)(\d+)/,
          (x, p, n) => p + (+n + 1),
        );
        a = a.replace(/(<TitlesOfParts><vt:vector size=")(\d+)("[^>]*>)/, (x, p, n, q) => p + (+n + 1) + q);
        const prev = idx > 0 ? list[idx - 1].getAttribute('name') : null;
        const esc = s => s.replace(/&/g, '&amp;').replace(/</g, '&lt;');
        if (prev && a.includes('<vt:lpstr>' + esc(prev) + '</vt:lpstr>'))
          a = a.replace(
            '<vt:lpstr>' + esc(prev) + '</vt:lpstr>',
            '<vt:lpstr>' + esc(prev) + '</vt:lpstr><vt:lpstr>' + esc(sn) + '</vt:lpstr>',
          );
        else a = a.replace(/(<TitlesOfParts><vt:vector[^>]*>)/, '$1<vt:lpstr>' + esc(sn) + '</vt:lpstr>');
        zip.file('docProps/app.xml', a);
      }
    }
    /* สูตรในชีตอื่น (เช่น Analysis) ที่ชี้ไปยังจอที่ย้าย/เลื่อน + ชื่อแพคในคอลัมน์ PACK */
    const ANY = new Set(Object.keys(out));
    let ana = 0;
    for (const sn of names) {
      if (ANY.has(sn)) continue;
      const f = zip.file(path[sn]);
      if (!f) continue;
      const xml = await f.async('string');
      if (!/<f[ >]/.test(xml) || !xml.includes('!')) continue;
      const d = P.parseFromString(xml, 'application/xml');
      let ch = 0;
      const packCol = (() => {
        for (const c of elts(d, 'c')) {
          const x = wb.Sheets[sn][c.getAttribute('r')];
          if (x && typeof x.v === 'string' && /^PACK$/i.test(x.v.trim()))
            return col2n(c.getAttribute('r').match(/[A-Z]+/)[0]);
        }
        return 0;
      })();
      const packRow = {};
      for (const c of elts(d, 'c')) {
        const fe = c.getElementsByTagNameNS(NS, 'f')[0];
        if (!fe || !fe.textContent.includes('!')) continue;
        const t = trF(fe.textContent, sn, sn, (sh, cc) => map(sh, cc));
        if (!t.bad && t.f !== fe.textContent) {
          const r = +c.getAttribute('r').match(/\d+/)[0];
          let mv = null;
          for (const mm of fe.textContent
            .split('"')
            .filter((_, i) => i % 2 === 0)
            .join(' ')
            .matchAll(REF)) {
            if (!mm[1]) continue;
            const sh = unq(mm[1].slice(0, -1)),
              I2 = info[sh],
              cc = col2n(mm[3]);
            if (!I2 || cc < I2.base || cc > I2.end) continue;
            const s0 = I2.base + Math.floor((cc - I2.base) / 3) * 3;
            mv = moves.find(q => q.from === sh && q.s === s0) || mv;
          }
          if (mv) packRow[r] = mv;
          fe.textContent = t.f;
          const v = c.getElementsByTagNameNS(NS, 'v')[0];
          if (v) c.removeChild(v);
          ch++;
        }
      }
      if (packCol)
        for (const r in packRow) {
          const mv = packRow[r];
          const want = lab(mv.m);
          const cell = elts(d, 'c').find(c => c.getAttribute('r') === n2col(packCol) + r);
          if (!cell) continue;
          const cur = (wb.Sheets[sn][n2col(packCol) + r] || {}).v;
          if (cur && mediaOf(String(cur)) === mv.m) continue;
          while (cell.firstChild) cell.removeChild(cell.firstChild);
          cell.setAttribute('t', 'inlineStr');
          const is = d.createElementNS(NS, 'is'),
            tt = d.createElementNS(NS, 't');
          tt.textContent = want;
          is.appendChild(tt);
          cell.appendChild(is);
        }
      if (ch) {
        zip.file(path[sn], ser(d));
        ana += ch;
      }
    }
    /* ป้ายแพคผิดในชีตที่ไม่ได้ย้าย */
    for (const sn in info) {
      if (out[sn] || opt.adds || opt.dels)
        continue; /* 4.8.1: ตอนเพิ่มจอ ไม่แก้ชีตอื่น • 5.4: ตอนเอาจอออกก็เช่นกัน */
      const I = info[sn];
      const bad = I.blocks.filter(b => {
        const t = strV(I.wsv, b.s + 1, 10);
        return t && mediaOf(t) && mediaOf(t) !== I.media;
      });
      if (!bad.length) continue;
      const d = P.parseFromString(I.xml, 'application/xml');
      for (const b of bad) {
        const c = elts(d, 'c').find(e => e.getAttribute('r') === n2col(b.s + 1) + '10');
        if (!c) continue;
        const from = strV(I.wsv, b.s + 1, 10);
        while (c.firstChild) c.removeChild(c.firstChild);
        c.setAttribute('t', 'inlineStr');
        const is = d.createElementNS(NS, 'is'),
          t = d.createElementNS(NS, 't');
        t.textContent = lab(I.media);
        is.appendChild(t);
        c.appendChild(is);
        relabeled.push({ sheet: sn, code: b.code, from, to: lab(I.media) });
      }
      zip.file(path[sn], ser(d));
    }
    if (Object.keys(created).length) {
      zip.file('xl/workbook.xml', ser(wx));
      zip.file('xl/_rels/workbook.xml.rels', ser(relsX));
      zip.file('[Content_Types].xml', ser(ct));
    }
    /* calcChain ไม่ตรงแล้ว → ลบ (Excel สร้างใหม่เอง) */
    if (zip.file('xl/calcChain.xml')) {
      zip.remove('xl/calcChain.xml');
      for (const r of [...relsX.getElementsByTagName('Relationship')])
        if (/calcChain/.test(r.getAttribute('Type'))) r.parentNode.removeChild(r);
      for (const o of [...ct.getElementsByTagName('Override')])
        if (/calcChain/.test(o.getAttribute('PartName'))) o.parentNode.removeChild(o);
      zip.file('xl/_rels/workbook.xml.rels', ser(relsX));
      zip.file('[Content_Types].xml', ser(ct));
    }
    const nb = await zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
    const sorted = [...touched].filter(sn => info[sn] && !moves.some(m => m.from === sn || m.to === sn));
    return {
      buf: nb,
      moves,
      notes,
      relabeled,
      sorted,
      ana,
      added,
      removed,
      emptied: Object.keys(plan).filter(sn => info[sn] && !plan[sn].length),
    };
  }
  arrangeWb.unshare = unshare; /* 5.5.11: ใช้กับ colWb / ชีต Analysis ด้วย */
  return arrangeWb;
})();
async function fillWb(f, on, metro, o) {
  const rep = [],
    FOLD = [];
  const buf = f.buf.slice(0);
  if (f.oh)
    for (const [sn, d] of f.oh)
      rep.push([
        sn,
        'รูปแบบ',
        `ข้อมูล: หัวตารางชีตนี้เป็นแบบเก่า (สูงกว่าชีตอื่น ${d} แถว) ระบบแทรกแถวว่างบนสุดให้ จึงอ่านจอและเติมได้ (ตั้งแต่ 5.5.28)`,
        0,
      ]);
  const wb = XLSX.read(f.buf, { type: 'array' }),
    zip = await JSZip.loadAsync(buf),
    HIDN = new Set(
      ((wb.Workbook || {}).Sheets || []).filter(s => s && s.Hidden).map(s => s.name),
    ); /* 5.5.3 */
  const wx = new DOMParser().parseFromString(
    await zip.file('xl/workbook.xml').async('string'),
    'application/xml',
  );
  {
    const pal = palOf(wx);
    if (pal) o = { ...o, pal };
  } /* 5.5.84: ชุดสีที่จดไว้ในไฟล์ */
  const rels = new DOMParser().parseFromString(
    await zip.file('xl/_rels/workbook.xml.rels').async('string'),
    'application/xml',
  );
  const rid = {};
  for (const r of rels.getElementsByTagName('Relationship'))
    rid[r.getAttribute('Id')] = r.getAttribute('Target');
  const path = {};
  for (const s of wx.getElementsByTagNameNS(NS, 'sheet')) {
    const t = rid[s.getAttributeNS(RNS, 'id')];
    path[s.getAttribute('name')] = t.startsWith('/') ? t.slice(1) : 'xl/' + t;
  }
  const jobs = [];
  for (const sn of wb.SheetNames) {
    if (notChk(sn)) continue;
    const ws = wb.Sheets[sn],
      media = mediaOf(sn),
      blocks = [];
    let brow = 0;
    for (const rw of [11, 10, 12]) {
      if (blocks.length) break;
      for (const k of Object.keys(ws)) {
        const m = k.match(new RegExp('^([A-Z]+)' + rw + '$')),
          c = m && codeOf(ws[k].v);
        if (c) blocks.push([col2n(m[1]), c]);
      }
      if (blocks.length) brow = rw;
    }
    if (blocks.length && !media && !avCols(ws).length) {
      const zx = path[sn] && zip.file(path[sn]),
        xs = zx ? await zx.async('string') : '';
      if (!/<c r="[A-Z]+(?:9|10)"[^>]*>\s*<f[^>]*>\s*AVERAGE/.test(xs)) {
        rep.push([sn, '-', 'ข้าม (มีรหัสจอแต่ไม่มีคอลัมน์ผลวิเคราะห์ในแถว 9 — ไม่ใช่ชีตจอ)', 0]);
        continue;
      }
    }
    if (media && (brow === 11 || brow === 10)) {
      const av = avCols(ws); /* 5.5.17: แถว 10 ด้วย */
      for (const cn of av) {
        if (blocks.some(x => x[0] === cn)) continue;
        const raw = cl((ws[n2col(cn) + brow] || {}).v);
        if (!raw || nrm(raw).length < 3) continue;
        const hit = nameHit([...on.keys()], raw),
          own = hit.filter(k => k.startsWith(media + '|')),
          pick = own.length === 1 ? own[0] : hit.length === 1 ? hit[0] : null;
        if (pick) blocks.push([cn, pick.split('|')[1]]);
        else
          rep.push([
            sn,
            raw,
            hit.length > 1
              ? 'ชื่อจอนี้อยู่ในหลายสื่อ (' +
                hit.map(k => k.split('|')[0]).join(', ') +
                ') — ตั้งชื่อชีตให้ระบุสื่อ'
              : 'ไม่พบจอนี้ใน Playlist (ยังไม่ได้เติม)',
            0,
          ]);
      }
      blocks.sort((x, y) => x[0] - y[0]);
    }
    const mediaB = cn =>
      media || (avRowOf(ws) === 10 ? mediaOf(cl((ws[n2col(cn - 1) + '11'] || {}).v)) : null) || media;
    for (const [cn, code] of blocks) {
      const media = mediaB(cn);
      let key = media + '|' + code,
        ads = on.get(key);
      let fb = '';
      if (!ads) {
        const nk = c => c.replace(/-/g, ''),
          h = media
            ? [...on.keys()].filter(k => k.startsWith(media + '|') && nk(k.split('|')[1]) === nk(code))
            : [];
        if (h.length === 1) {
          key = h[0];
          ads = on.get(key);
          fb = ' (ใบเช็คเขียน ' + code + ' = ' + key.split('|')[1] + ' ใน Playlist)';
        }
      } /* รหัสที่ขีดต่างกัน เช่น ใบเช็ค DGT-174 / Playlist DGT174 */
      if (!ads && media === 'CITY' && on.has('CITY|THE CITY')) {
        key = 'CITY|THE CITY';
        ads = on.get(key);
        fb = ' (จอ CITY ใช้รายการ THE CITY)';
      }
      if (!ads) {
        const hit = [...on.keys()].filter(k => k.split('|')[1] === code);
        if (hit.length === 1) {
          key = hit[0];
          ads = on.get(key);
          fb =
            media === 'Spare'
              ? ' (จอ Spare ใช้รายการของสื่อ ' + hit[0].split('|')[0] + ')'
              : ' (ใช้รายการของสื่อ ' +
                hit[0].split('|')[0] +
                (media ? ' เพราะสื่อ ' + media + ' ไม่มีจอนี้' : ' เพราะชื่อชีตไม่ระบุสื่อ') +
                ' — โปรดตรวจ)';
        }
      }
      if (!ads && shutHas(code)) {
        rep.push([sn, code, 'ข้อมูล: จอปิดถาวร (จดไว้ในเครื่องนี้) — ไม่เติม', 0]);
        continue;
      }
      if (!ads) {
        const hit = [...on.keys()].filter(k => k.split('|')[1] === code),
          hasF = c2 => {
            const L = n2col(c2 - 1);
            return Object.keys(ws).some(k => {
              const m = k.match(/^([A-Z]+)(\d+)$/);
              return !!m && m[1] === L && +m[2] > 14 && !!cl(ws[k].v);
            });
          },
          wbF = () => {
            if (wb.__nwF == null)
              wb.__nwF = wb.SheetNames.some(s2 => {
                if (notChk(s2) || !mediaOf(s2)) return false;
                const w2 = wb.Sheets[s2];
                return Object.keys(w2).some(k => {
                  const m = k.match(/^[A-Z]+(\d+)$/);
                  return !!m && +m[1] > 14 && /_\d{1,3}s\b/i.test(String((w2[k] || {}).v || ''));
                });
              });
            return wb.__nwF;
          },
          emp =
            !!media &&
            [...on.keys()].some(k => k.startsWith(media + '|')) &&
            !hasF(cn) &&
            (blocks.some(([c2]) => c2 !== cn && hasF(c2)) ||
              wbF()); /* 5.5.93: จอใหม่ที่รอรายการหนัง = ช่องจอนี้ยังไม่มีหนังเลย แต่จออื่นในชีตนี้ (หรือชีตอื่นในใบเดียวกัน) เติมแล้ว และ Playlist ของแพคนี้ใส่ไว้แล้ว (มีจออื่นของแพค) → แจ้งให้ทราบ • ใบเปล่าทั้งใบ / ลืมใส่ไฟล์ Playlist ของแพค ยังเป็นต้องแก้ “ไม่พบจอนี้ใน Playlist” */
        rep.push([
          sn,
          code,
          hit.length > 1
            ? 'รหัสนี้อยู่ในหลายสื่อ (' +
              hit.map(k => k.split('|')[0]).join(', ') +
              ') แต่ชื่อชีตไม่ระบุสื่อ — ตั้งชื่อชีตให้มี 40/80 + Blue/Red, CITY หรือ Spare'
            : emp
              ? 'ตรวจ: จอใหม่ รอรายการหนัง — Playlist ยังไม่มีจอนี้ และช่องยังไม่มีหนัง • วันที่ Playlist มีจอนี้ กดเติมตามปกติ หนังลงให้เอง (ถ้ารอนานผิดปกติ ตรวจว่ารหัสจอพิมพ์ถูก)'
              : 'ไม่พบจอนี้ใน Playlist',
          0,
        ]);
        continue;
      }
      jobs.push([sn, n2col(cn - 1), ads, DB.find(s => s.m + '|' + s.c === key), '']);
      rep.push([sn, code, 'เติมแล้ว' + fb, ads.length]);
    }
    if (blocks.length && avRowOf(ws) === 10) {
      const av = avCols(ws);
      for (const cn of av.filter(c => !av.includes(c - 1))) {
        if (blocks.some(x => x[0] === cn)) continue;
        const lc = n2col(cn - 1),
          label = lab10(ws, sn, cn),
          scr = screen10(ws, sn, cn) || namedScreen(txt10(ws, cn).join(' '), '', sn);
        if (!scr) {
          rep.push([sn, label, 'ไม่พบจอนี้ใน Playlist', 0]);
          continue;
        }
        const ads = listOf(scr, o);
        jobs.push([sn, lc, ads, scr, '']);
        rep.push([sn, label + ' → ' + scr.c, 'เติมแล้ว', ads.length]);
      }
    } /* ใบเช็คแบบใหม่ที่มีทั้งจอ DGT และจอที่ไม่มีรหัส (เช่น CCTV: Signature Max – Air Traveller Gateway) */
    if (!blocks.length && /METRO/i.test(sn.replace(/[^A-Za-z]/g, '')) && metro.length) {
      let first = 0;
      for (const n of avCols(ws)) if (!first || n < first) first = n;
      if (first) {
        jobs.push([sn, n2col(first - 1), metro, DB.find(s => s.m === 'MetroLED'), 'metro']);
        rep.push([sn, 'ทั้งแพค', 'เติมแล้ว', metro.length]);
      }
    } else if (
      !blocks.length &&
      !media &&
      /(JAMS?|BKJ)[12]([AB]|(?![0-9]))/.test(sn.toUpperCase().replace(/[^A-Z0-9]/g, ''))
    ) {
      const jm = sn
          .toUpperCase()
          .replace(/[^A-Z0-9]/g, '')
          .match(/(?:JAMS?|BKJ)([12])([AB])?/),
        key = jm[1] === '1' ? 'BKJ1 ALL' : 'BKJ2-' + (jm[2] || 'A'),
        scr = DB.find(x => x.m === 'Bangkok Jams' && x.c === key);
      const av = avCols(ws);
      av.sort((x, y) => x - y);
      if (!av.length && HIDN.has(sn));
      else if (!scr) rep.push([sn, key, 'ไม่พบจอนี้ใน Playlist', 0]);
      else if (!av.length)
        rep.push([
          sn,
          key,
          'ข้าม (ไม่พบคอลัมน์ผลวิเคราะห์ในแถว 9)',
          0,
        ]); /* 5.5.7: ชีต Bangkok Jams ที่ซ่อนไว้เพราะไม่เหลือจอ ไม่เตือน */
      else {
        const base = jamList(scr, o);
        for (const cn of av.filter(c => !av.includes(c - 1))) {
          const lc = n2col(cn - 1),
            ph = [];
          for (let r = FIRST; r < FIRST + 10; r++) {
            const c = ws[lc + r];
            if (c && typeof c.v === 'string' && c.v.startsWith('#')) ph.push(c.v);
          }
          const jc = jamColsOf(ws, lc),
            nums = new Set(jc.values()),
            so = nums.size
              ? scr.rows.filter(r => r.scrs && !r.off && !/^BJ\d*_\d+_/i.test(r.ad) && !/weather/i.test(r.ad))
              : [],
            nm = r =>
              String(r.ad)
                .trim()
                .replace(/^BKJ[12]?_/i, '')
                .replace(/\s*\((?:O\/A|ออน)[^)]*\)\s*$/i, ''),
            sc = r => ' (จอ ' + r.scrs.map(p2).join(' ') + ')';
          const exR = so.filter(r => !r.scrs.some(x => nums.has(x))),
            ex = new Set(exR.map(r => String(r.ad).trim())),
            ptR = so.filter(r => r.scrs.some(x => nums.has(x)) && [...nums].some(x => !r.scrs.includes(x)));
          const ads = [...ph, ...base.filter(a => !ex.has(String(a).trim()))];
          jobs.push([sn, lc, ads, scr, 'jam', undefined, nums.size ? jc : null]);
          rep.push([sn, key + ' (คอลัมน์ ' + lc + ')', 'เติมแล้ว', ads.length]);
          if (exR.length)
            rep.push([
              sn,
              key,
              'ข้อมูล: Playlist ออนเฉพาะบางจอ — ชีตนี้ไม่มีจอที่ออน จึงไม่ใส่ → ' +
                [...new Set(exR.map(r => nm(r) + sc(r)))].join(', '),
              0,
            ]);
          if (ptR.length)
            rep.push([
              sn,
              key,
              'ข้อมูล: Playlist ออนเฉพาะบางจอ — ใส่ชื่อหนัง และใส่ 0 (พื้นเทา) ในช่องของจอที่ไม่ออน → ' +
                [
                  ...new Set(
                    ptR.map(
                      r =>
                        nm(r) +
                        ' (ไม่ออนจอ ' +
                        [...nums]
                          .filter(x => !r.scrs.includes(x))
                          .sort((p, q) => p - q)
                          .map(p2)
                          .join(' ') +
                        ')',
                    ),
                  ),
                ].join(', '),
              0,
            ]);
        }
      }
    } else if (
      !blocks.length &&
      !media &&
      !/^(ANALYSIS|X+)$/.test(sn.toUpperCase().replace(/[^A-Z]/g, '')) &&
      !/^[^\p{L}\p{N}]*$/u.test(sn)
    ) {
      /* 4.4.1: ชีต ### */
      const av = avCols(ws);
      av.sort((x, y) => x - y);
      if (!av.length && /METRO/i.test(sn.replace(/[^A-Za-z]/g, '')) && !metro.length)
        rep.push([
          sn,
          'METRO LED',
          'ไม่พบจอนี้ใน Playlist — ยังไม่ได้ใส่ Playlist 7-Eleven Metro LED ของวันนี้',
          0,
        ]); /* 5.5.79: เดิมขึ้นว่า “ไม่พบรหัสจอ…” ซึ่งชวนงง */
      else if (!av.length)
        rep.push([
          sn,
          '-',
          looksScr(ws)
            ? 'ข้าม (ไม่พบรหัสจอ และไม่พบคอลัมน์ผลวิเคราะห์ในแถว 9)'
            : 'ข้อมูล: ไม่ใช่ชีตจอ (ไม่มีรหัสจอและแถวผลวิเคราะห์) — ระบบข้ามไป ไม่เกี่ยวกับ Playlist ไม่ต้องแก้',
          0,
        ]);
      const r10 = avRowOf(ws) === 10;
      for (const cn of av.filter(c => !av.includes(c - 1))) {
        const lc = n2col(cn - 1),
          label = r10 ? lab10(ws, sn, cn) : cl((ws[lc + '10'] || {}).v),
          code =
            cl((ws[n2col(cn) + '11'] || {}).v) + cl((ws[n2col(cn) + '12'] || {}).v) ||
            cl((ws[n2col(cn) + '10'] || {}).v) ||
            cl((ws[n2col(cn) + '13'] || {}).v),
          scr = (r10 && screen10(ws, sn, cn)) || namedScreen(label, code, sn);
        if (!scr) {
          const emp =
            r10 &&
            VKS.has(kind10(ws, sn, cn)) &&
            !Object.keys(ws).some(k => {
              const m = k.match(/^([A-Z]+)(\d+)$/);
              return !!m && m[1] === lc && +m[2] > 14 && !!cl(ws[k].v);
            });
          rep.push([
            sn,
            label || code || n2col(cn),
            emp
              ? 'ข้อมูล: ชีตนี้ยังไม่มีรายชื่อหนัง และไม่พบจอนี้ใน Playlist — ข้ามไว้ก่อน'
              : /^BASE$/.test(nrm(sn))
                ? 'ไม่พบจอ Base ใน Playlist — นำเข้า Playlist ที่มีจอ Base ก่อน แล้วเติมใหม่'
                : 'ไม่พบจอนี้ใน Playlist',
            0,
          ]);
          continue;
        }
        const ads = listOf(scr, o);
        jobs.push([sn, lc, ads, scr, '']);
        rep.push([sn, label + ' → ' + scr.c, 'เติมแล้ว', ads.length]);
      }
    } else if (!blocks.length && media && !HIDN.has(sn))
      rep.push([sn, '-', 'ข้าม (ไม่พบรหัสจอ DGT/ID-xx ในแถว 10-11)', 0]);
  }
  for (const j of jobs) {
    if (!j[3] || !j[3].rows) continue;
    const nq = noteQ(j[3], j[4], j[4] === 'jam' ? jamNumsOf(wb.Sheets[j[0]], j[1]) : null);
    if (nq.length)
      rep.push([
        j[0],
        j[3].c,
        'ตรวจ: หมายเหตุใน Playlist ที่ระบบยังอ่านไม่ออก แต่พูดถึงจอนี้ → ' + nq.join(' • '),
        0,
      ]);
  }
  const by = {};
  for (const j of jobs) (by[j[0]] = by[j[0]] || []).push(j);
  const KEEP = {};
  for (const sn in by) {
    const ws = wb.Sheets[sn],
      av = avCols(ws);
    av.sort((x, y) => x - y);
    const own = by[sn].map(j => col2n(j[1]));
    for (const cs of av.filter(c => !av.includes(c - 1))) {
      let ce = cs;
      while (av.includes(ce + 1)) ce++;
      if (own.some(l => l >= cs - 1 && l <= ce)) continue;
      const lc = n2col(cs - 1);
      let has = false;
      for (let r = FIRST; r < FIRST + 400 && !has; r++) {
        const x = ws[lc + r];
        if (x && typeof x.v === 'string' && x.v.trim() && !/^ออก/.test(x.v.trim())) has = true;
      }
      if (!has) continue;
      const label = cl((ws[lc + '10'] || {}).v) || cl((ws[n2col(cs) + '11'] || {}).v) || lc;
      (KEEP[sn] = KEEP[sn] || []).push([sn, lc, [], { c: label, rows: [], pd: 0 }, 'keep', ce - cs + 1]);
    }
  } /* จอที่ไม่มีใน Playlist วันนี้ แต่อยู่ในชีตเดียวกับจอที่เติม */
  const OSW = { s: 0, l: 0, f: 0 };
  for (const sn of wb.SheetNames) {
    if (notChk(sn)) continue;
    const ws = wb.Sheets[sn];
    for (const k in ws) {
      if (k[0] === '!') continue;
      const v = ws[k].v,
        m = typeof v === 'string' && v.trim().match(/^ออก(วันที่)?\s*\d{1,2}$/);
      if (m) m[1] ? OSW.l++ : OSW.s++;
      else if (typeof v === 'string' && /^ออก(วันที่)?\s*\d{1,2}\/\d{1,2}\/\d{2,4}$/.test(v.trim())) OSW.f++;
    }
  } /* แบบหมายเหตุของทั้งไฟล์ (“ออก 5” หรือ “ออกวันที่ 5”) ใช้กับชีตที่ยังไม่มีหมายเหตุ */
  const ST = o.hand
      ? mkStyles(
          new DOMParser().parseFromString(await zip.file('xl/styles.xml').async('string'), 'application/xml'),
        )
      : null,
    W = o.hand ? o.W : null;
  let BKH = 0; /* 4.7: ชีตที่เติมไปถึงวันหลังกว่า Playlist แล้ว */
  for (const sn in by) {
    const sh = new Sheet(await zip.file(path[sn]).async('string'));
    if (ST && W && by[sn].every(j => j[3])) {
      const L = layoutChk(sh, [...by[sn], ...(KEEP[sn] || [])], { ...o, osw: OSW }, ST, W, wb.Sheets[sn]);
      if (L.skip) {
        if (L.back) BKH++;
        rep.push([sn, 'รูปแบบ', (L.back ? 'ตรวจ: ข้ามวันย้อนหลัง — ' : 'ตรวจ: ') + L.skip, 0]);
      } else {
        for (const x of L.fold || [])
          FOLD.push({ sn, lc: x.lc, items: x.items, ...picId(wb.Sheets[sn], sn, x.lc) });
        if (L.dropped)
          rep.push([
            sn,
            'วันที่ถ่าย',
            'ตรวจ: มีวันที่ถ่าย/ตัวเลขที่ใส่ไว้ ' +
              L.dropped +
              ' ช่องของหนังที่ไม่อยู่ในรายการแล้ว จึงไม่ได้ย้ายมา',
            0,
          ]);
        const rd = d => new Date(d).getUTCDate();
        rep.push([
          sn,
          'รูปแบบ',
          (L.contm
            ? 'ทั้งเดือน (วันที่ 16 เป็นต้นไปทำต่อในรายการเดิม แถบวันที่สีรอบ 2) หัววันที่แถว ' +
              L.hr +
              (L.renew
                ? ' • ต่อสัญญา/ขึ้นใหม่วันที่ 16 ' +
                  L.renew +
                  ' เรื่อง ลงใหม่ใต้แถบ 16 ' +
                  (o.k16 ? '(แถวเดิมไม่ใส่ออก ตามที่ตั้งไว้ของไฟล์นี้)' : '(แถวเดิมใส่ออกวันที่ 16)')
                : '')
            : L.two
              ? 'รอบ 16–' +
                rd(L.E) +
                ' (แถบวันที่รอบ 2) เริ่มแถว ' +
                L.S +
                (L.frozen ? ' ต่อท้ายรอบ 1–15 (รอบแรกไม่ถูกแก้)' : '')
              : 'รอบ 1–15 หัววันที่แถว ' + L.hr) +
            (L.noNotes ? ' • วันที่ 1 ยังไม่ใส่ “ออกวันที่”' : '') +
            (L.moved ? ' • ย้ายวันที่ถ่ายตามชื่อหนัง ' + L.moved + ' ช่อง (ทุกจอ)' : '') +
            (L.today ? ' • หนังใหม่ของวันนี้ ' + L.today + ' เรื่อง ลงใต้แถบวันที่ ' + rd(L.W) : '') +
            (L.nost
              ? o.nostAdd
                ? ' • เพิ่มหนังกันตกหล่น ' + L.nost + ' เรื่อง ใต้แถบวันที่ ' + rd(L.W)
                : ' • ไม่เพิ่ม ' + L.nost + ' เรื่องที่ยังไม่มีในใบเช็คแต่สถานะไม่ใช่ “ขึ้นใหม่”'
              : '') +
            (L.lateA
              ? ' • หนังที่มาช้า (เพิ่งมีใน Playlist แต่วันเริ่มสัญญาเติมไปแล้ว) ' +
                L.lateA +
                ' เรื่อง ลงตามวันที่ในชื่อหนัง'
              : '') +
            (L.dates ? ' • แยกวันเริ่ม ' + L.dates + ' กลุ่ม' : '') +
            (L.trail ? '' : ' • ไม่ใส่แถบวันถัดไปท้ายตาราง (ตามแบบของชีตนี้)') +
            (L.bval ? ' • วันที่ในแถบของจอที่ 2 เป็นต้นไปใส่เป็นตัวเลข (ตามแบบของชีตนี้)' : '') +
            (L.merged ? ' • ไฟล์เดิม/ต่อสัญญา ' + L.merged + ' แถว ใช้แถวเดิม ไม่ใส่ออกวันที่' : '') +
            (L.kept ? ' • เก็บหนังที่ลงไว้แล้วแต่ไม่มีใน Playlist วันนี้ ' + L.kept + ' แถว' : '') +
            (L.cleared ? ' • ขึ้นรอบใหม่ ล้างวันที่ถ่ายของรอบก่อน ' + L.cleared + ' ช่อง (ทุกจอ)' : '') +
            (L.back
              ? ' • หนังที่เคยออกแล้วกลับมาขึ้นใหม่ ' +
                L.back +
                ' เรื่อง ลงแถวใหม่ใต้แถบวันที่ ' +
                new Date(L.W).getUTCDate()
              : '') +
            (L.later ? ' • ยังไม่ใส่ ' + L.later + ' เรื่องที่เริ่มหลัง ' + fd(new Date(L.H)) : '') +
            (L.keep
              ? ' • คงรายการเดิมของ ' + L.keep + ' (ไม่มีใน Playlist ที่ใส่มา) แถบวันที่ยังตรงกันทั้งชีต'
              : '') +
            (L.fdrop ? ' • ลบแถว #FAST_ADS ' + L.fdrop + ' แถว (ไม่ใช่หนังโฆษณา)' : '') +
            (n => (n ? ' • ใส่งาน Freeze Screen ' + n + ' เรื่อง' : ''))(
              new Set(
                by[sn].flatMap(j =>
                  SIGAL[j[3].c] ? [] : j[3].rows.filter(r => !r.off && frzOn(r)).map(r => r.ad.trim()),
                ),
              ).size,
            ),
          0,
        ]);
        for (const [c, l] of L.tailL || [])
          rep.push([
            sn,
            c,
            'ข้อมูล: แก้ชื่อหนังในใบเช็คที่มีเลขเกินท้ายชื่อ (Playlist พิมพ์เกิน) → ' + l.join(', '),
            0,
          ]); /* 5.5.33 */
        for (const [c, l] of L.shfL || [])
          rep.push([
            sn,
            c,
            'ตรวจ: แถวใน Playlist ช่องเลื่อน (ช่องสถานะเป็นวันที่) ระบบใช้วันสิ้นสุดเป็นวันเริ่ม — ตรวจกับ Playlist → ' +
              l.join(', '),
            0,
          ]); /* 5.5.32 */
        for (const [c, l] of L.rmkL || [])
          rep.push([
            sn,
            c,
            'ตรวจ: ช่องชื่อหนังใน Playlist เป็นข้อความหมายเหตุ ระบบไม่ใส่ (ถามทีม Playlist ว่าหนังชื่ออะไร แล้วใส่เอง) → “' +
              l.join('”, “') +
              '”',
            0,
          ]); /* 5.5.31 */
        for (const [c, l] of L.badDL || [])
          rep.push([
            sn,
            c,
            'ตรวจ: วันที่ใน Playlist ผิด — วันเริ่มออนแอร์อยู่หลังวันสิ้นสุด (แจ้งทีม Playlist ให้แก้) → ' +
              l.join(', '),
            0,
          ]); /* 5.5.28 */
        for (const [c, l] of L.laterL || [])
          rep.push([sn, c, 'ตรวจ: ยังไม่ใส่ เพราะวันเริ่มในไฟล์ยังไม่ถึง → ' + l.join(', '), 0]);
        for (const [c, l] of L.lateAL || [])
          rep.push([
            sn,
            c,
            'ตรวจ: มาช้า — เพิ่งมีใน Playlist แต่วันเริ่มสัญญาเป็นวันที่เติมไปแล้ว ระบบลงใต้แถบวันที่ในชื่อหนัง (ชื่อไม่มีวันที่ ลงใต้แถบวันที่เติม) ไม่ย้อนไปแถบวันเริ่มสัญญา → ' +
              l.join(', '),
            0,
          ]); /* 5.5.89 */
        for (const [c, l] of L.nostL || [])
          rep.push([
            sn,
            c,
            (o.nostAdd
              ? 'ตรวจ: กันตกหล่น — เพิ่มให้แล้วใต้แถบวันที่ ' +
                thdS(new Date(L.W)) +
                ' (มีใน Playlist แต่ยังไม่เคยลงใบเช็ค และวันนี้ไม่ได้ “ขึ้นใหม่”) ถ้าไม่ต้องมี ลบแถวนั้นออก → '
              : 'ตรวจ: กันตกหล่น — มีใน Playlist แต่ยังไม่เคยลงใบเช็ค และวันนี้ไม่ได้ “ขึ้นใหม่” ระบบจึงไม่เพิ่ม (ถ้าต้องมี ลงเองในใบเช็ค) → ') +
              l.join(', '),
            0,
          ]); /* 4.2.1 */
        for (const [c, l] of L.axL || [])
          rep.push([
            sn,
            c,
            'ตรวจ: ใส่ “ออกวันที่” ให้เอง — หนังไม่มีใน Playlist ของจอนี้แล้ว (ไม่อยู่ทั้งรายการออนและรายการปลด) ใช้วันที่เติม ถ้ารู้วันออกจริงแก้ได้ ถ้ายังออนอยู่ลบออก → ' +
              l.join(', '),
            0,
          ]); /* 5.5.61 */
        for (const [c, l] of L.mergedL || [])
          rep.push([
            sn,
            c,
            'ข้อมูล: ขึ้นซ้ำ / ต่อสัญญา — มีในใบเช็คแล้ว ใช้แถวเดิม ไม่เพิ่มแถวใหม่ → ' + l.join(', '),
            0,
          ]); /* 4.2.1: บอกเฉย ๆ ไม่นับเป็นควรตรวจ */
        for (const [c, l] of L.ratioL || [])
          rep.push([
            sn,
            c,
            'ตรวจ: หนังใหม่วันนี้มีหมายเหตุระบุชนิดจอ (16:9 / 4:3) ระบบไม่รู้ว่าจอนี้เป็นแบบไหน จึงใส่ไว้ก่อน → ' +
              l.join(', '),
            0,
          ]);
        for (const j of by[sn]) {
          const sig = !!SIGAL[j[3].c],
            z = [
              ...new Set(
                j[3].rows
                  .filter(
                    r =>
                      !r.off &&
                      (sig ? noteSkip(j[3], r) : skipRow(j[3], r)) &&
                      r.ad &&
                      r.ad !== j[3].c &&
                      !/เมื่อมีไฟล์/.test(r.ad) &&
                      !JUNK.test(r.ad.trim()) &&
                      !MTP.test(r.ad.trim()) &&
                      !FASTN.test(r.ad),
                  )
                  .map(r => r.ad),
              ),
            ];
          if (z.length)
            rep.push([
              sn,
              j[3].c,
              (sig
                ? 'ตรวจ: ไม่ใส่ตามหมายเหตุ “ไม่ออน/ออนเฉพาะ/ยกเว้น” → '
                : 'ตรวจ: ไม่ใส่เพราะจำนวนครั้ง = 0 → ') +
                z.join(', ') +
                (!sig && j[3].rows.some(r => !r.off && isFrz(r) && z.includes(r.ad))
                  ? ' (มีงาน Freeze Screen ที่เอาติ๊กออกไว้ในขั้นที่ 3)'
                  : ''),
              0,
            ]);
          if (sig) {
            const z2 = [
              ...new Set(
                j[3].rows
                  .filter(
                    r =>
                      !r.off &&
                      !noteSkip(j[3], r) &&
                      sigNoCnt(j[3], r) &&
                      r.ad &&
                      r.ad !== j[3].c &&
                      !JUNK.test(r.ad.trim()) &&
                      !FASTN.test(r.ad),
                  )
                  .map(r => r.ad),
              ),
            ];
            if (z2.length)
              rep.push([
                sn,
                j[3].c,
                'ตรวจ: ไม่ใส่เพราะจำนวนครั้งว่าง (จอนี้ไม่ได้ออน) → ' + z2.join(', '),
                0,
              ]);
          } /* 5.5.15 */
        }
      }
    } else
      for (const [, col, ads] of by[sn]) {
        for (let r = FIRST; r < FIRST + 300; r++) sh.clear(col, r);
        ads.forEach((a, i) => sh.setText(col, FIRST + i, a));
      }
    zip.file(path[sn], sh.xml(), { createFolders: false });
  }
  if (ST) zip.file('xl/styles.xml', ST.xml(), { createFolders: false });
  let cp = wx.getElementsByTagNameNS(NS, 'calcPr')[0];
  if (!cp) {
    cp = wx.createElementNS(NS, 'calcPr');
    let after = null;
    for (const n of ['sheets', 'functionGroups', 'externalReferences', 'definedNames']) {
      const e = wx.getElementsByTagNameNS(NS, n)[0];
      if (e) after = e;
    }
    if (after) after.parentNode.insertBefore(cp, after.nextSibling);
    else wx.documentElement.appendChild(cp);
  }
  cp.setAttribute('fullCalcOnLoad', '1');
  if (zip.file('xl/calcChain.xml')) {
    zip.remove('xl/calcChain.xml');
    for (const r of [...rels.getElementsByTagName('Relationship')])
      if (/calcChain$/i.test(r.getAttribute('Type') || '')) r.parentNode.removeChild(r);
    zip.file(
      'xl/_rels/workbook.xml.rels',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        new XMLSerializer().serializeToString(rels.documentElement),
      { createFolders: false },
    );
    const ct = zip.file('[Content_Types].xml');
    if (ct)
      zip.file(
        '[Content_Types].xml',
        (await ct.async('string')).replace(/<Override[^>]*PartName="\/xl\/calcChain\.xml"[^>]*\/>/gi, ''),
        { createFolders: false },
      );
  } /* ลบลำดับการคำนวณเดิม (Excel สร้างใหม่เอง) กัน Excel ขึ้น “ซ่อมแซมไฟล์” */
  zip.file(
    'xl/workbook.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      new XMLSerializer().serializeToString(wx.documentElement),
    { createFolders: false },
  );
  if (BKH)
    return {
      rep: [
        ...rep.filter(x => /^ตรวจ: ข้ามวันย้อนหลัง/.test(x[2])),
        [
          'ทั้งไฟล์',
          'รูปแบบ',
          'ตรวจ: ไม่ได้แก้ไฟล์นี้ — มีชีตที่เติมไปถึงวันหลังกว่า Playlist ที่เติมแล้ว (ดูด้านบน) ไฟล์เดียวกันเติมวันเดียวกันทั้งไฟล์ ระบบจึงไม่แก้ชีตอื่นด้วย ไฟล์ที่ได้เหมือนไฟล์เดิมทุกอย่าง',
          0,
        ],
      ],
      fold: [],
      blob: new Uint8Array(f.buf.slice(0)),
    }; /* 4.7: ไม่แก้ทั้งไฟล์ */
  for (const k of Object.keys(zip.files)) if (zip.files[k].dir) delete zip.files[k]; /* 5.5.18 */
  return { rep, fold: FOLD, blob: await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }) };
}

/* ===== 4.8: ใบเปล่าเดือนใหม่ — ทำสำเนาจากใบเช็คเดือนล่าสุด: ทุกชีตจอล้างตั้งแต่แถบวันที่แถวแรกลงไป (ค่า สูตร สีพื้น) แบบเดียวกับใบเปล่าที่ทีมทำ
   หัวตาราง (ชื่อจอ รหัส Format สถานที่ สูตรแถว 6–10) ชีต Analysis และชีตอื่นที่ไม่ใช่ชีตจอ ไม่แตะ • ไฟล์เดิมไม่ถูกแก้ ===== */
const FIXR = /^#\s*(BANGKOK\s*JAM|TRAFFIC\s*MTP|PLACE(\s*MTP)?|ETA(\s*MTP)?|EDA)(?![A-Za-z])/i,
  DSER = v => typeof v === 'number' && v >= 43831 && v <= 54789; /* วันที่ 2020–2049 ในรูปเลขวันของ Excel */
const bandRow = (ws, ca, cb) => {
  let r0 = 0;
  for (const k of Object.keys(ws)) {
    if (k[0] === '!') continue;
    const m = k.match(/^([A-Z]+)(\d+)$/);
    if (!m) continue;
    const r = +m[2],
      cn = col2n(m[1]);
    if (r < 12 || r > 200 || (r0 && r >= r0) || cn < ca || cn > cb) continue;
    const x = ws[k];
    if (x.t === 'n' && DSER(x.v)) r0 = r;
  }
  return r0;
};
/* 5.5.2: วันที่ 1 ของเดือนใหม่ (serial) จากวันที่ล่าสุดในใบเดิม — ถึงวันที่ 5 = เดือนเดียวกัน (แบบเดียวกับชื่อเดือนในการ์ด) */
const blkD1 = mx => {
  if (!mx) return 0;
  const D = s2d(mx),
    t =
      D.getUTCDate() <= 5
        ? Date.UTC(D.getUTCFullYear(), D.getUTCMonth(), 1)
        : Date.UTC(D.getUTCFullYear(), D.getUTCMonth() + 1, 1);
  return Math.round(t / 864e5) + 25569;
};
/* 5.5.2: ช่องวันที่ของแถบแรก = ช่องที่เดิมเป็นวันที่ หรือสูตรอ้างช่องในแถวเดียวกัน (เช่น =C21) */
const blkDc = (c, ws, r0) => {
  const x = ws[c.getAttribute('r')],
    f = c.getElementsByTagNameNS(NS, 'f')[0],
    ft = f && !f.getAttribute('t') ? f.textContent.trim().replace(/^=/, '') : '',
    rf = new RegExp('^\\$?[A-Z]{1,3}\\$?' + r0 + '$').test(ft);
  return rf ? { f: ft } : !!x && x.t === 'n' && DSER(x.v) ? { f: '' } : null;
}; /* {f: สูตรเดิม (=C21) เก็บไว้ หรือ '' = ใส่ค่าวันที่} */
async function blankWb(f, d1f) {
  /* 5.5.2: d1f = วันที่ 1 ที่ใช้ทุกไฟล์ (ไม่ส่ง = ตามวันที่ล่าสุดของไฟล์นี้) */ const wb = XLSX.read(f.buf, {
      type: 'array',
    }),
    zip = await JSZip.loadAsync(f.buf.slice(0));
  const P = new DOMParser(),
    wx = P.parseFromString(await zip.file('xl/workbook.xml').async('string'), 'application/xml'),
    rels = P.parseFromString(await zip.file('xl/_rels/workbook.xml.rels').async('string'), 'application/xml'),
    rid = {},
    path = {};
  for (const r of rels.getElementsByTagName('Relationship'))
    rid[r.getAttribute('Id')] = r.getAttribute('Target');
  for (const x of wx.getElementsByTagNameNS(NS, 'sheet')) {
    const t = rid[x.getAttributeNS(RNS, 'id')];
    if (t) path[x.getAttribute('name')] = t.startsWith('/') ? t.slice(1) : 'xl/' + t;
  }
  const ST = mkStyles(P.parseFromString(await zip.file('xl/styles.xml').async('string'), 'application/xml')),
    rep = [];
  let n = 0,
    mx = 0,
    d1n = 0;
  MARK.q = palSet(palOf(wx)); /* 5.5.84: สีของชุดสีในไฟล์ = สีแถบ / ไฮไลต์ ล้างออกในใบเปล่า */
  let mxP = 0;
  for (const sn of wb.SheetNames) {
    const ws = wb.Sheets[sn];
    if (!ws || notChk(sn) || !path[sn] || !avCols(ws).length) continue;
    const av = avCols(ws),
      q0 = bandRow(ws, Math.max(1, Math.min(...av) - 2), Math.max(...av) + 1);
    if (!q0) continue;
    for (const k in ws) {
      if (k[0] === '!') continue;
      const m = k.match(/^[A-Z]+(\d+)$/),
        x = ws[k];
      if (m && +m[1] >= q0 && x && x.t === 'n' && DSER(x.v) && x.v > mxP) mxP = x.v;
    }
  }
  const d1 = d1f != null ? d1f : blkD1(mxP);
  for (const sn of wb.SheetNames) {
    const ws = wb.Sheets[sn];
    if (!ws || notChk(sn) || !path[sn] || !zip.file(path[sn]) || !avCols(ws).length) continue;
    const av = avCols(ws);
    let ca = Math.max(1, Math.min(...av) - 2),
      cb = Math.max(...av);
    const r0 = bandRow(ws, ca, cb + 1);
    if (!r0) {
      rep.push([sn, 'ไม่มีแถบวันที่ (เป็นใบเปล่าอยู่แล้ว) — ไม่ได้แก้']);
      continue;
    }
    const DR = new Set(),
      RT = new Map();
    for (const k of Object.keys(ws)) {
      if (k[0] === '!') continue;
      const m = k.match(/^[A-Z]+(\d+)$/);
      if (!m) continue;
      const r = +m[1];
      if (r < r0 - 1) continue;
      const x = ws[k];
      if (x.t === 'n' && DSER(x.v)) {
        if (r >= r0) {
          DR.add(r);
          if (x.v > mx) mx = x.v;
        }
        continue;
      }
      const t = cl(x.v);
      if (t) (RT.get(r) || RT.set(r, []).get(r)).push(t);
    }
    let fe = r0;
    while (RT.has(fe + 1) && RT.get(fe + 1).some(t => FIXR.test(t))) fe++;
    const fixed = fe > r0,
      keepB =
        fixed ||
        !RT.has(r0 - 1) ||
        (d1 > 0 &&
          RT.get(r0 - 1).some(t =>
            FIXR.test(t),
          )); /* 5.5.2: แถวบนเป็น #BANGKOK JAM / #Traffic MTP ที่ทีมใส่ไว้ทุกเดือน → แถบแรกอยู่ใต้แถวนั้น เก็บแถบไว้ */ /* แถบแรกเก็บสีไว้ (ล้างแค่วันที่) ถ้าแถวบนว่าง • แถว #BANGKOK JAM ใต้แถบแรก (ทีมใส่ไว้ทุกเดือน) เก็บไว้ทั้งแถว */
    let n1 = 0;
    const sh = new Sheet(await zip.file(path[sn]).async('string')),
      BF = new Set(),
      rr = sh.rows.get(r0),
      cnOf = c => col2n(c.getAttribute('r').match(/[A-Z]+/)[0]),
      hasF = c => c.getElementsByTagNameNS(NS, 'f').length > 0;
    if (rr) {
      let bfk = '';
      for (const c of rr.children) {
        const x = ws[c.getAttribute('r')];
        if (x && x.t === 'n' && DSER(x.v)) {
          bfk = ST.fillKey(c.getAttribute('s') || 0);
          break;
        }
      }
      for (const c of rr.children) {
        const cn = cnOf(c),
          st = c.getAttribute('s'),
          x = ws[c.getAttribute('r')];
        if (hasF(c) || (x && x.t === 'n' && DSER(x.v)) || (bfk && st && ST.fillKey(st) === bfk)) {
          if (cn < ca) ca = cn;
          if (cn > cb) cb = cn;
        }
      }
    } /* ช่วงคอลัมน์ของตาราง = ความกว้างแถบวันที่แรก (ไม่แตะคำอธิบายสี / คอลัมน์อื่นด้านข้าง) */
    for (const r of DR) {
      const row = sh.rows.get(r);
      if (row)
        for (const c of row.children) {
          const st = c.getAttribute('s'),
            fk = st ? ST.fillKey(st) : '';
          if (fk) BF.add(fk);
        }
    }
    const rmC = new Map(),
      rm = st => {
        if (rmC.has(st)) return rmC.get(st);
        const fk = ST.fillKey(st),
          h = (fk.match(/rgb="([0-9A-Fa-f]{6,8})"/) || [])[1] || '',
          v =
            !!fk &&
            !/theme="0"(?![^>]*tint)|rgb="(FF)?FFFFFF"/i.test(fk) &&
            (BF.has(fk) || (!!h && MARK.test(h)) || /^(FF)?000000$/i.test(h) || /theme="1"/.test(fk));
        rmC.set(st, v);
        return v;
      }; /* เอาออกเฉพาะสีแถบวันที่ ไฮไลต์ และช่องจำนวนครั้งสีดำ — สีพื้นที่เป็นแบบของชีตเก็บไว้ */
    const NSC = new Map();
    {
      const pl = st => (st != null && st !== '0' && rm(st) ? String(ST.plain(st)) : st),
        cnt = new Map(); /* 5.5.2: แบบช่องของแถวปกติ (ไม่ใช่แถบวันที่) ของแต่ละคอลัมน์ */
      for (const [r, row] of sh.rows) {
        if (r <= r0 || DR.has(r) || (fixed && r <= fe)) continue;
        for (const c of row.children) {
          const cn = cnOf(c);
          if (cn < ca || cn > cb) continue;
          const s = pl(c.getAttribute('s'));
          if (s == null) continue;
          const m = cnt.get(cn) || cnt.set(cn, new Map()).get(cn);
          m.set(s, (m.get(s) || 0) + 1);
        }
      }
      for (const [cn, m] of cnt) {
        let b = null,
          k = 0;
        for (const [s, v] of m)
          if (v > k) {
            k = v;
            b = s;
          }
        if (b != null) NSC.set(cn, b);
      }
    }
    for (const [r, row] of sh.rows) {
      if (r < r0 || (fixed && r > r0 && r <= fe)) continue;
      for (const c of [...row.children]) {
        const cn = cnOf(c);
        if (cn < ca || cn > cb || (!DR.has(r) && hasF(c)))
          continue; /* สูตรที่ไม่ได้อยู่ในแถบวันที่ (สูตรช่วยของชีต) เก็บไว้ */
        const dc = r === r0 && keepB && d1 && blkDc(c, ws, r0);
        while (c.firstChild) c.removeChild(c.firstChild);
        c.removeAttribute('t');
        if (dc) {
          if (dc.f) {
            const e = sh.doc.createElementNS(NS, 'f');
            e.textContent = dc.f;
            c.appendChild(e);
          }
          const v = sh.doc.createElementNS(NS, 'v');
          v.textContent = String(d1);
          c.appendChild(v);
          n1++;
        }
        if (r === r0 && keepB) continue;
        const st = c.getAttribute('s');
        if (st != null && st !== '0' && rm(st)) {
          const p = ST.plain(st);
          if (String(p) !== st) c.setAttribute('s', p);
        }
        if (r > r0 && NSC.has(cn)) c.setAttribute('s', NSC.get(cn));
      }
    }
    let nP = 0;
    {
      const FR = [];
      for (let r = r0 - 1; r >= Math.max(1, r0 - 12); r--) {
        let hit = false;
        for (let c = ca; c <= cb && !hit; c++) {
          const x = ws[n2col(c) + r];
          if (x && typeof x.v === 'string' && FIXR.test(cl(x.v))) hit = true;
        }
        if (hit) FR.push(r);
        else break;
      } /* 5.6.6: แถวที่ทีมใส่ไว้ทุกเดือน เหนือ / ใต้แถบแรก — เดิมวันที่ถ่ายของเดือนก่อนค้างอยู่ */
      if (fixed) for (let r = r0 + 1; r <= fe; r++) FR.push(r);
      for (const r of FR) {
        const row = sh.rows.get(r);
        if (!row) continue;
        for (const c of row.children) {
          const cn = cnOf(c);
          if (cn < ca || cn > cb || hasF(c)) continue;
          const x = ws[c.getAttribute('r')];
          if (!(x && x.t === 'n' && Number.isInteger(x.v) && x.v >= 1 && x.v <= 31)) continue;
          while (c.firstChild) c.removeChild(c.firstChild);
          c.removeAttribute('t');
          const st = c.getAttribute('s');
          if (st != null && st !== '0' && rm(st)) {
            const p = ST.plain(st);
            if (String(p) !== st) c.setAttribute('s', p);
          }
          nP++;
        }
      }
    }
    for (const [r, row] of sh.rows) {
      if (r <= r0 || (fixed && r <= fe)) continue;
      const have = new Set();
      for (const c of row.children) {
        const cn = cnOf(c);
        if (cn >= ca && cn <= cb) have.add(cn);
      }
      if (!have.size) continue;
      for (const [cn, s] of NSC)
        if (!have.has(cn) && s != null && s !== '0') sh.cell(n2col(cn), r).setAttribute('s', s);
    } /* 5.5.2: ช่องที่หายไปในแถวของตาราง ใส่แบบช่องเดียวกับคอลัมน์ */
    zip.file(path[sn], sh.xml(), { createFolders: false });
    n++;
    d1n += n1 ? 1 : 0;
    rep.push([
      sn,
      'ล้างตั้งแต่แถว ' +
        r0 +
        ' ลงไป' +
        (fixed ? ` (เก็บแถว #BANGKOK JAM ใต้แถบแรกไว้ ${fe - r0} แถว)` : '') +
        (n1 ? ' • แถบแรกใส่วันที่ ' + thd(s2d(d1)) : '') +
        (nP ? ` • ล้างวันที่ถ่ายในแถว # ${nP} ช่อง` : ''),
    ]);
  }
  if (!n) return { rep, n: 0, mx, blob: null, d1, d1n: 0 };
  zip.file('xl/styles.xml', ST.xml(), { createFolders: false });
  let cp = wx.getElementsByTagNameNS(NS, 'calcPr')[0];
  if (!cp) {
    cp = wx.createElementNS(NS, 'calcPr');
    let after = null;
    for (const q of ['sheets', 'functionGroups', 'externalReferences', 'definedNames']) {
      const e = wx.getElementsByTagNameNS(NS, q)[0];
      if (e) after = e;
    }
    if (after) after.parentNode.insertBefore(cp, after.nextSibling);
    else wx.documentElement.appendChild(cp);
  }
  cp.setAttribute('fullCalcOnLoad', '1');
  if (zip.file('xl/calcChain.xml')) {
    zip.remove('xl/calcChain.xml');
    for (const r of [...rels.getElementsByTagName('Relationship')])
      if (/calcChain$/i.test(r.getAttribute('Type') || '')) r.parentNode.removeChild(r);
    zip.file(
      'xl/_rels/workbook.xml.rels',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        new XMLSerializer().serializeToString(rels.documentElement),
      { createFolders: false },
    );
    const ct = zip.file('[Content_Types].xml');
    if (ct)
      zip.file(
        '[Content_Types].xml',
        (await ct.async('string')).replace(/<Override[^>]*PartName="\/xl\/calcChain\.xml"[^>]*\/>/gi, ''),
        { createFolders: false },
      );
  }
  zip.file(
    'xl/workbook.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      new XMLSerializer().serializeToString(wx.documentElement),
    { createFolders: false },
  );
  return {
    rep,
    n,
    mx,
    d1,
    d1n,
    blob: await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }),
  };
}
/* 4.8.1: แถวแถบวันที่แรกของใบเปล่า (สูตรเดียวกับ layoutChk ตอนเติมใบเปล่า) */
function blankHr(wsv) {
  let cs = 0;
  {
    const M = new Map();
    for (const k in wsv || {}) {
      const m = k.match(/^[A-Z]{1,3}(\d+)$/);
      if (!m || +m[1] > 10) continue;
      const f = wsv[k] && wsv[k].f,
        x = f && String(f).match(/COUNTA?\(\$?[A-Z]{1,3}\$?(\d+)\s*:/);
      if (x) M.set(+x[1], (M.get(+x[1]) || 0) + 1);
    }
    let bn = 0;
    for (const [v, n] of M)
      if (n > bn && v >= 13 && v <= 40) {
        bn = n;
        cs = v;
      }
  }
  let lh = 0;
  for (const k in wsv || {}) {
    const m = k.match(/^[A-Z]{1,3}(\d+)$/);
    if (!m) continue;
    const r = +m[1];
    if (r < 11 || r > 20 || r <= lh) continue;
    const x = wsv[k];
    if (x && !x.f && cl(x.v)) lh = r;
  }
  return cs && cs <= 18 ? Math.max(cs - 1, lh + 2) : Math.max(FIRST - 1, cs ? cs - 1 : 0, lh + 2);
}
const u8buf = b => b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength);
/* 4.8.1: แผนเพิ่มจอที่ขาด — จอที่ฐานข้อมูลบอกว่าเป็นของคนนี้ แต่ไม่มีในใบไหนเลย • ชีตปลายทางตามแพคในฐานข้อมูล (หรือแพคใน Playlist ที่ใส่ไว้) */
function sdbAddPlan(files) {
  const Q = sdbCheck(files.map(f => ({ name: f.name, codes: ndCodesX(f.nd) }))) || [],
    out = [];
  for (const x of Q) {
    if (!x.who) continue;
    const f = files.find(z => z.name === x.name),
      S = (f.nd && f.nd.S) || [],
      adds = [],
      skip = [];
    for (const r of x.miss) {
      if (r.at) continue;
      if (isXk(r.k)) {
        const kd = xKd(r.k),
          c = ((f.nd && f.nd.X) || []).filter(z => z.kind.startsWith(kd)),
          ab = /^[A-Z]$/i.test(r.pk || '') ? String(r.pk).toUpperCase() : '',
          t = xPick(c, kd, ab); /* 5.5.7 */
        if (!t) {
          const kind = kd === 'BKJ2' ? (ab ? 'BKJ2' + ab : '') : kd,
            ex0 = kind && ((f.nd && f.nd.names) || []).find(n => xKindOf(n) === kind),
            b = kind && !ex0 && !(kd === 'BKJ2' && !ab && c.length) ? xBase(f.nd && f.nd.X, kind) : '';
          if (ex0) {
            const b2 = xBase(f.nd && f.nd.X, kind);
            if (b2 && b2 !== ex0) {
              adds.push({ sn: ex0, code: xName(r.k), fmt: '', loc: r.loc, k: r.k, mk: b2, rep: ex0 });
              continue;
            } /* 5.6.8: ชีตเดิมว่าง → ลบแล้วสร้างใหม่ชื่อเดิม (ตอนทำ ตรวจอีกครั้งว่าว่างจริง) */
            skip.push({
              code: r.c,
              why: `มีชีต ${ex0} อยู่แล้ว แต่ระบบอ่านจอในชีตนั้นไม่ได้ (ชีตว่าง / ซ่อนไว้ หรือแถวเลื่อน) —`,
            });
            continue;
          }
          if (b) {
            adds.push({
              sn: shUniq(xNameFor(kind, b), (f.nd && f.nd.names) || []),
              code: xName(r.k),
              fmt: '',
              loc: r.loc,
              k: r.k,
              mk: b,
            });
            continue;
          }
        } /* 5.5.9: ไม่มีชีต → สร้างจากชีต Bangkok Jams ที่มีอยู่ */
        if (t) adds.push({ sn: t.sn, code: xName(r.k), fmt: '', loc: r.loc, k: r.k });
        else
          skip.push({
            code: r.c,
            why:
              kd === 'BKJ2' && c.length && !ab
                ? 'ฐานข้อมูลไม่ระบุว่าเป็นชีต A หรือ B'
                : `ไฟล์นี้ไม่มีชีต ${XN[kd]}${kd === 'BKJ2' && ab ? ' ' + ab : ''} (หรือชีตนั้นไม่มีจอให้ใช้เป็นแบบ)`,
          });
        continue;
      }
      let m = mediaOf(r.pk || '');
      if (!m) {
        const p = DB.find(z => sdbK(z.c) === r.k);
        if (p) m = mediaOf(String(p.m || '')) || (/spare/i.test(p.m || '') ? 'Spare' : null);
      }
      const sn = m && (S.find(z => z.media === m) || {}).sn,
        ex0 = !sn && m && ((f.nd && f.nd.names) || []).find(n => !notChk(n) && mediaOf(n) === m),
        b = !sn && m && PKGS.has(m) ? blkBase(S, m) : ''; /* 5.5.9: ไม่มีชีตแพค → สร้างจากชีตแพคที่มีอยู่ */
      if (sn) adds.push({ sn, code: r.c, fmt: r.fmt, loc: r.loc, k: r.k });
      else if (ex0 && b && b !== ex0)
        adds.push({ sn: ex0, code: r.c, fmt: r.fmt, loc: r.loc, k: r.k, mk: b, rep: ex0 });
      else if (ex0)
        skip.push({
          code: r.c,
          why: `มีชีต ${ex0} อยู่แล้ว แต่ระบบอ่านจอในชีตนั้นไม่ได้ (ชีตว่าง / ซ่อนไว้ หรือแถวเลื่อน) —`,
        });
      else if (b)
        adds.push({
          sn: shUniq(blkNameFor(m, (f.nd && f.nd.names) || []), (f.nd && f.nd.names) || []),
          code: r.c,
          fmt: r.fmt,
          loc: r.loc,
          k: r.k,
          mk: b,
        });
      else
        skip.push({
          code: r.c,
          why: m
            ? `ไฟล์นี้ไม่มีชีตแพค ${m}`
            : 'ฐานข้อมูลไม่ระบุแพค (ใส่ Playlist วันนี้ในขั้นที่ 1 ระบบจะรู้แพค)',
        });
    }
    if (adds.length || skip.length) out.push({ name: x.name, adds, skip });
  }
  return out;
}
/* 5.4: ย้ายจอตามฐานข้อมูลจอ (ใบเปล่า) — จอที่อยู่ในใบของ ก แต่ฐานข้อมูลบอกว่าเป็นของ ข → เอาออกจากใบของ ก แล้วเพิ่มต่อท้ายชีตแพคเดียวกันในใบของ ข */
/* 5.5.21: ย้ายจอตามฐานข้อมูลให้เองก่อนเติม — เฉพาะใบเปล่า (ยังไม่มีแถบวันที่) ในชุดที่เติม • ย้ายเฉพาะจอที่ทั้งเอาออกจากใบเดิม และใส่ในใบของคนใหม่ได้ (จอไม่หาย ไม่ซ้ำ)
   • จอที่ใบของคนใหม่ไม่อยู่ในชุด (หรือเติมแล้ว) ไม่เอาออก บอกไว้ • แล้วเพิ่มจอที่ยังไม่มีในใบของใคร (แบบปุ่ม “เพิ่มจอที่ขาด”) */
let AMV0 = null,
  OHX = [];
/* 5.5.28: ใบแบบเก่า (เช่น ใบคุณแนน) — หัวตารางสูงกว่าแบบมาตรฐาน: แถว % อยู่แถว 8 (รหัสจอแถว 9) ระบบเลยหาจอไม่เจอ ข้ามชีตนั้นตอนเติม
   ตอนเติม: แทรกแถวว่างบนสุดของชีตนั้น ให้แถว % อยู่แถว 9 รหัสจออยู่แถว 10 แบบชีตอื่น (สูตรในชีต / ชีต Analysis / ปุ่ม เลื่อนตาม) • ไฟล์ที่เติมแล้วเป็นแบบมาตรฐาน ครั้งต่อไปไม่ต้องแก้ */
const xShiftR = (f, fn) => String(f).replace(XREF, (w, a, c, b, r) => a + c + b + fn(+r)),
  xShiftXR = (f, sn, fn) => {
    const q = String(sn)
        .replace(/'/g, "''")
        .replace(/[.*+?^${}()|[\]\\]/g, '\\$&'),
      bare = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(sn) ? '|' + q : '';
    const re = new RegExp(
      `((?:'${q}'${bare})!)(\\$?)([A-Z]{1,3})(\\$?)([0-9]+)(?::(\\$?)([A-Z]{1,3})(\\$?)([0-9]+))?`,
      'g',
    );
    return String(f).replace(
      re,
      (w, p, a1, c1, b1, r1, a2, c2, b2, r2) =>
        p + a1 + c1 + b1 + fn(+r1) + (c2 ? ':' + a2 + c2 + b2 + fn(+r2) : ''),
    );
  };
function xRowTop(doc, d) {
  const fn = r => Math.min(r + d, XMAXR),
    sh = g => ({ ...g, r1: fn(g.r1), r2: fn(g.r2) }),
    shs = a =>
      a
        .split(/\s+/)
        .map(x => {
          const g = rgP(x);
          return g ? rgS(sh(g)) : x;
        })
        .join(' ');
  arrangeWb.unshare(doc);
  const sd = doc.getElementsByTagNameNS(NS, 'sheetData')[0];
  for (const row of [...sd.getElementsByTagNameNS(NS, 'row')]) {
    if (+row.getAttribute('r') + d > XMAXR) {
      sd.removeChild(row);
      continue;
    }
    row.setAttribute('r', +row.getAttribute('r') + d);
    row.removeAttribute('spans');
    for (const c of row.getElementsByTagNameNS(NS, 'c')) {
      const m = c.getAttribute('r').match(/^([A-Z]+)(\d+)$/);
      if (m) c.setAttribute('r', m[1] + (+m[2] + d));
    }
  }
  for (const tag of ['f', 'formula', 'formula1', 'formula2'])
    for (const f of [...doc.getElementsByTagNameNS(NS, tag)])
      if (f.textContent) f.textContent = xShiftR(f.textContent, fn);
  for (const mc of [...doc.getElementsByTagNameNS(NS, 'mergeCell')]) {
    const g = rgP(mc.getAttribute('ref'));
    if (!g) continue;
    if (g.r1 + d > XMAXR) {
      mc.parentNode.removeChild(mc);
      continue;
    }
    mc.setAttribute('ref', rgS(sh(g)));
  }
  for (const tag of ['conditionalFormatting', 'dataValidation', 'selection', 'protectedRange'])
    for (const e of [...doc.getElementsByTagNameNS(NS, tag)]) {
      const a = e.getAttribute('sqref');
      if (a) e.setAttribute('sqref', shs(a));
    }
  for (const e of [...doc.getElementsByTagNameNS(NS, 'selection')]) {
    const a = e.getAttribute('activeCell'),
      g = a && rgP(a);
    if (g) e.setAttribute('activeCell', rgS(sh(g)));
  }
  for (const tag of ['hyperlink', 'autoFilter', 'sortState', 'sortCondition'])
    for (const e of [...doc.getElementsByTagNameNS(NS, tag)]) {
      const a = e.getAttribute('ref');
      if (a) e.setAttribute('ref', shs(a));
    }
  for (const p of [...doc.getElementsByTagNameNS(NS, 'pane')]) {
    const y = +(p.getAttribute('ySplit') || 0);
    if (y && p.getAttribute('state') !== 'split') p.setAttribute('ySplit', y + d);
    const t = p.getAttribute('topLeftCell'),
      g = t && rgP(t);
    if (g) p.setAttribute('topLeftCell', rgS(sh(g)));
  }
  for (const b of [...doc.getElementsByTagNameNS(NS, 'rowBreaks')])
    for (const x of b.getElementsByTagNameNS(NS, 'brk')) {
      const i = +x.getAttribute('id');
      if (i) x.setAttribute('id', i + d);
    }
  for (const e of [...doc.getElementsByTagNameNS(NS, 'dimension')]) e.parentNode.removeChild(e);
}
async function oldHdrFix(buf) {
  let wb = null;
  try {
    wb = XLSX.read(buf, { type: 'array', cellFormula: true });
  } catch (_) {
    return { buf, fixed: [] };
  }
  const hasP = (ws, r) =>
      Object.keys(ws).some(k => {
        const m = k.match(/^[A-Z]+(\d+)$/);
        if (!m || +m[1] !== r) return false;
        const f = ws[k].f;
        return !!f && (/^=?\s*AVERAGE/i.test(f) || JAM10.test(f));
      }),
    fix = [];
  for (const sn of wb.SheetNames) {
    if (notChk(sn)) continue;
    const ws = wb.Sheets[sn];
    if (!ws || !(mediaOf(sn) || xKindOf(sn))) continue;
    if (hasP(ws, 9) || hasP(ws, 10)) continue;
    for (const r of [8, 7])
      if (hasP(ws, r)) {
        fix.push([sn, 9 - r]);
        break;
      }
  }
  if (!fix.length) return { buf, fixed: [] };
  const zip = await JSZip.loadAsync(buf.slice(0)),
    P = new DOMParser(),
    S = new XMLSerializer(),
    ser = d =>
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + S.serializeToString(d.documentElement);
  const wx = P.parseFromString(await zip.file('xl/workbook.xml').async('string'), 'application/xml'),
    rels = P.parseFromString(await zip.file('xl/_rels/workbook.xml.rels').async('string'), 'application/xml'),
    rid = {};
  for (const r of rels.getElementsByTagName('Relationship'))
    rid[r.getAttribute('Id')] = r.getAttribute('Target');
  const SH = [...wx.getElementsByTagNameNS(NS, 'sheet')],
    pathOf = e => {
      const t = rid[e.getAttributeNS(RNS, 'id')];
      return t ? (t.startsWith('/') ? t.slice(1) : 'xl/' + t) : null;
    },
    done = [];
  for (const [sn, d] of fix) {
    const e = SH.find(x => x.getAttribute('name') === sn),
      p = e && pathOf(e);
    if (!p || !zip.file(p)) continue;
    const doc = P.parseFromString(await zip.file(p).async('string'), 'application/xml');
    xRowTop(doc, d);
    zip.file(p, ser(doc), { createFolders: false });
    const rp = p.replace(/worksheets\/([^/]+)$/, 'worksheets/_rels/$1.rels'),
      rf = zip.file(rp); /* ปุ่ม / รูปบนชีต เลื่อนลงตามแถว */
    if (rf) {
      const rx = await rf.async('string');
      for (const m of rx.matchAll(/Target="([^"]+)"/g)) {
        if (!/drawing/i.test(m[1])) continue;
        const dp = ('xl/' + m[1].replace(/^\.\.\//, '')).replace('xl/xl/', 'xl/'),
          df = zip.file(dp);
        if (!df) continue;
        let tx = await df.async('string');
        tx = /\.vml$/i.test(dp)
          ? tx.replace(/(<x:Anchor>\s*)([^<]+)(<\/x:Anchor>)/g, (w, a, v, b) => {
              const q = v.split(',').map(z => z.trim());
              if (q.length === 8) {
                q[2] = String(+q[2] + d);
                q[6] = String(+q[6] + d);
              }
              return a + q.join(', ') + b;
            })
          : tx.replace(/(<xdr:row>)(\d+)(<\/xdr:row>)/g, (w, a, v, b) => a + (+v + d) + b);
        zip.file(dp, tx, { createFolders: false });
      }
    }
    for (const e2 of SH) {
      const p2 = pathOf(e2),
        f2 = p2 && zip.file(p2);
      if (!f2) continue;
      const x = await f2.async('string');
      if (
        !x.includes(String(sn).replace(/&/g, '&amp;').replace(/'/g, '&apos;')) &&
        !x.includes(String(sn).replace(/&/g, '&amp;'))
      )
        continue;
      const d2 = P.parseFromString(x, 'application/xml');
      let ch = false; /* สูตรที่อ้างชีตนี้ (เช่น ชีต Analysis ='PBTV 40 Blue'!$C$8) */
      for (const fe of [...d2.getElementsByTagNameNS(NS, 'f')]) {
        const t = fe.textContent;
        if (!t) continue;
        const t2 = xShiftXR(t, sn, r => r + d);
        if (t2 !== t) {
          fe.textContent = t2;
          ch = true;
        }
      }
      if (ch) zip.file(p2, ser(d2), { createFolders: false });
    }
    for (const dn of [...wx.getElementsByTagNameNS(NS, 'definedName')]) {
      const t = dn.textContent,
        t2 = xShiftXR(t, sn, r => r + d);
      if (t2 !== t) dn.textContent = t2;
    }
    done.push([sn, d]);
  }
  if (!done.length) return { buf, fixed: [] };
  let cp = wx.getElementsByTagNameNS(NS, 'calcPr')[0];
  if (!cp) {
    cp = wx.createElementNS(NS, 'calcPr');
    let after = null;
    for (const q of ['sheets', 'functionGroups', 'externalReferences', 'definedNames']) {
      const e = wx.getElementsByTagNameNS(NS, q)[0];
      if (e) after = e;
    }
    if (after) after.parentNode.insertBefore(cp, after.nextSibling);
    else wx.documentElement.appendChild(cp);
  }
  cp.setAttribute('fullCalcOnLoad', '1');
  if (zip.file('xl/calcChain.xml')) {
    zip.remove('xl/calcChain.xml');
    for (const r of [...rels.getElementsByTagName('Relationship')])
      if (/calcChain$/i.test(r.getAttribute('Type') || '')) r.parentNode.removeChild(r);
    zip.file('xl/_rels/workbook.xml.rels', ser(rels), { createFolders: false });
    const ct = zip.file('[Content_Types].xml');
    if (ct)
      zip.file(
        '[Content_Types].xml',
        (await ct.async('string')).replace(/<Override[^>]*PartName="\/xl\/calcChain\.xml"[^>]*\/>/gi, ''),
        { createFolders: false },
      );
  }
  zip.file('xl/workbook.xml', ser(wx), { createFolders: false });
  return { buf: u8buf(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })), fixed: done };
}
const ohTxt = () =>
  OHX.length
    ? [
        '',
        `ปรับหัวตารางแบบเก่า (ก่อนเติม): ${OHX.map(([n, F]) => amvNm(n) + ' › ' + F.map(x => x[0]).join(', ')).join(' • ')} — แทรกแถวว่างบนสุดของชีต ให้อ่านจอและเติมได้`,
        '',
      ]
    : [];
const amvNm = n => String(n || '').replace(/\.xls[xm]?$/i, '');
async function autoMv(list) {
  const E = { list, go: [], no: [], add: [], bad: [], names: [] };
  if (!OP.amv || !sdb() || !list.length) return E;
  const nd = f => {
    if (!f.nd) {
      try {
        f.nd = sheetNeeds(f.buf, f.name);
      } catch (_) {
        f.nd = { S: [] };
      }
    }
    return f.nd;
  };
  let Q = [];
  try {
    Q = sdbCheck(list.map(f => ({ name: f.name, codes: ndCodesX(nd(f)) }))) || [];
  } catch (_) {
    Q = [];
  }
  if (!Q.some(x => (x.who || x.gone) && ((x.moved || []).length || (x.miss || []).some(r => !r.at))))
    return E; /* ไม่มีจอผิดคน / ขาด → ไม่ต้องอ่านไฟล์ */
  note = 'กำลังย้ายจอตามฐานข้อมูล …';
  view();
  await new Promise(r => setTimeout(r, 30));
  const fs = [],
    blank = new Set(),
    RD = new Map();
  for (const f of list) {
    let X = null;
    try {
      X = await chkRead(f);
    } catch (_) {
      X = null;
    }
    if (!X) continue;
    if (!X.sheets.some(x => x.blocks.some(b => b.items.some(i => !i[4])))) blank.add(f.name);
    RD.set(f.name, X);
    fs.push({ name: f.name, buf: f.buf, nd: nd(f) });
  }
  if (!fs.length) return E;
  /* 5.5.24: หนังเดิมของจอในใบที่เติมแล้ว → [[แถบวันที่ (serial), [{nm, note, ph}]]] ตามลำดับแถว */
  const histOf = (X, sn, code) => {
    const x = X && X.sheets.find(z => z.sn === sn);
    if (!x) return null;
    const k = sdbK(code),
      b = x.blocks.find(bb => {
        try {
          return sdbK(picId(x.ws, x.sn, bb.lc).code) === k;
        } catch (_) {
          return false;
        }
      });
    if (!b) return null;
    const H = new Map(),
      v = (c, r) => {
        const q = x.ws[c + r];
        return q && q.v != null && String(q.v).trim() !== '' ? q.v : null;
      };
    for (const [nm, g, r] of [...b.items].sort((a, c) => a[2] - c[2])) {
      const d = Math.round(g / 864e5) + 25569,
        nt = v(b.nc, r),
        ph = b.cs.length ? v(n2col(b.cs[0]), r) : null;
      if (!H.has(d)) H.set(d, []);
      H.get(d).push({
        nm,
        note: typeof nt === 'string' && !/^=/.test(nt) ? nt.trim() : '',
        ph: typeof ph === 'number' || typeof ph === 'string' ? ph : null,
      });
    }
    return [...H];
  };
  /* 5.5.28: Bangkok Jams / Metro LED — วันที่ถ่ายในคอลัมน์ของจอนี้ ตามแถวหนัง [{nm, g, ph, pre}] */
  const histX = (X, sn, code) => {
    const x = X && X.sheets.find(z => z.sn === sn);
    if (!x) return null;
    const n = +(String(sdbK(code)).match(/-(\d+)$/) || [])[1];
    let b = null,
      i = -1;
    for (const bb of x.blocks) {
      const j = (bb.cn || []).indexOf(n);
      if (j >= 0) {
        b = bb;
        i = j;
        break;
      }
    }
    if (!b) return null;
    const pc = n2col(b.cs[i]),
      v = r => {
        const q = x.ws[pc + r];
        return q && q.v != null && String(q.v).trim() !== '' ? q.v : null;
      };
    return [...b.items]
      .sort((a, c) => a[2] - c[2])
      .map(([nm, g, r, ed, pre]) => ({ nm, g, ph: v(r), pre: !!pre }));
  };
  let M = { mv: [] };
  try {
    M = sdbMovePlan(fs, []);
  } catch (_) {
    M = { mv: [] };
  }
  const no = M.mv
      .filter(m => m.out)
      .map(m => ({
        ...m,
        why: `ใบของ${m.who || 'คนที่รับจอนี้'}ไม่อยู่ในชุดที่เติม — ระบบไม่เอาออกจากใบนี้ (จอจะได้ไม่หาย)`,
      })),
    names = new Set(),
    mv = [];
  let go = [];
  for (const m of M.mv.filter(m => !m.out)) {
    const fF = !blank.has(m.from),
      fT = !blank.has(m.to);
    if ((fF || fT) && isXk(sdbK(m.code))) {
      if (fF) {
        const h = histX(RD.get(m.from), m.fsn, m.code);
        if (!h) {
          no.push({ ...m, why: 'อ่านคอลัมน์ของจอนี้ในใบเดิมไม่ได้ — ย้ายเองในใบเช็ค' });
          continue;
        }
        mv.push({ ...m, hist: h, hx: 1, filled: true });
      } else mv.push({ ...m, filled: true });
      continue;
    } /* 5.5.28 */
    if (fF) {
      const h = histOf(RD.get(m.from), m.fsn, m.code);
      if (!h) {
        no.push({ ...m, why: 'อ่านหนังเดิมของจอนี้ในใบเดิมไม่ได้ — ย้ายเองในใบเช็ค' });
        continue;
      }
      mv.push({ ...m, hist: h, filled: true });
    } else mv.push({ ...m, filled: fT });
  }
  for (const k of M.skip || []) no.push({ ...k, why: k.why || 'ย้ายไม่ได้' });
  if (mv.length) {
    let R = null;
    try {
      R = await sdbMoveApply(fs, mv, null, { filled: true });
    } catch (e) {
      R = { err: String((e && e.message) || e) };
    }
    if (R.err) no.push(...mv.map(m => ({ ...m, why: 'ย้ายไม่ได้ (' + R.err + ') — ไม่ได้แก้ใบไหน' })));
    else {
      go = R.go;
      no.push(...R.no);
      for (const n of R.names) names.add(n);
    }
  }
  let AP = [];
  try {
    AP = sdbAddPlan(fs).filter(x => blank.has(x.name));
  } catch (_) {
    AP = [];
  } /* เพิ่มจอที่ขาด: เฉพาะใบเปล่า */
  const done = AP.some(x => x.adds.length) ? await sdbApply(fs, AP) : [],
    add = [],
    bad = [];
  for (const x of AP)
    for (const k of x.skip || [])
      bad.push({
        name: x.name,
        t: k.code + ' — ' + String(k.why || '').replace(/\s*—\s*$/, '') + ' ใส่เองในใบเช็ค',
      });
  for (const d of done) {
    for (const a of d.ok) {
      add.push({ name: d.name, code: a.code, sheet: a.sheet });
      names.add(d.name);
    }
    for (const b of d.bad) bad.push({ name: d.name, t: String(b[1] || '') });
  }
  E.list = list.map(f => {
    const g = fs.find(z => z.name === f.name);
    return names.has(f.name) && g ? { ...f, buf: g.buf, nd: g.nd } : f;
  });
  Object.assign(E, { go, no, add, bad, names: [...names] });
  return E;
}
const amvTxt = A => {
  if (!A || !(A.go.length + A.add.length + A.no.length + A.bad.length)) return [];
  return [
    '',
    `ย้ายจอตามฐานข้อมูล (ก่อนเติม): ย้าย ${A.go.length} จอ • เพิ่ม ${A.add.length} จอ • ทำให้ไม่ได้ ${A.no.length + A.bad.length} รายการ`,
    ...A.go.map(
      m =>
        `  ย้าย ${m.code}: ${amvNm(m.from)} › ${m.fsn} → ${amvNm(m.to)} › ${m.tsn}${m.hist && m.hist.length ? (m.hx ? ` (พร้อมวันที่ถ่าย ${m.hist.filter(h => h.ph != null).length} ช่อง)` : ` (พร้อมหนังเดิม ${m.hist.reduce((t, h) => t + h[1].length, 0)} แถว และวันที่ถ่าย)`) : ''}`,
    ),
    ...A.add.map(x => `  เพิ่ม ${x.code}: ${amvNm(x.name)}${x.sheet ? ' › ' + x.sheet : ''}`),
    ...A.no.map(m => `  ทำให้ไม่ได้ ${m.code}: ${amvNm(m.from)} — ${m.why || 'ย้ายไม่ได้'}`),
    ...A.bad.map(x => `  ทำให้ไม่ได้: ${amvNm(x.name)} — ${x.t}`),
    '',
  ];
};
const amvHTML = A => {
  if (!A) return '';
  const n = A.go.length + A.add.length,
    nb = A.no.length + A.bad.length;
  if (!n && !nb) return '';
  const li = t => `<li>${t}</li>`,
    g = A.go
      .map(m =>
        li(
          `<b>${esc(m.code)}</b> ${esc(amvNm(m.from))} → <b>${esc(amvNm(m.to))}</b> · ชีต ${esc(m.tsn || m.fsn || '')}${m.hist && m.hist.length ? (m.hx ? ` · ย้ายทั้งคอลัมน์ พร้อมวันที่ถ่าย ${m.hist.filter(h => h.ph != null).length} ช่อง` : ` · ย้ายทั้งก้อน พร้อมหนังเดิม ${m.hist.reduce((t, h) => t + h[1].length, 0)} แถว และวันที่ถ่าย`) : ''}`,
        ),
      )
      .join(''),
    a = A.add
      .map(x =>
        li(
          `<b>${esc(x.code)}</b> เพิ่มในใบ <b>${esc(amvNm(x.name))}</b>${x.sheet ? ' · ชีต ' + esc(x.sheet) : ''}`,
        ),
      )
      .join(''),
    b = [
      ...A.no.map(m => li(`<b>${esc(m.code)}</b> ใบ${esc(amvNm(m.from))} — ${esc(m.why || 'ย้ายไม่ได้')}`)),
      ...A.bad.map(x => li(`ใบ${esc(amvNm(x.name))} — ${esc(x.t)}`)),
    ].join('');
  return alertHTML(
    n ? 'ok' : 'wr',
    n
      ? `ย้ายจอตามฐานข้อมูลให้แล้ว ${n} จอ` + (nb ? ` • ทำให้ไม่ได้ ${nb} รายการ` : '')
      : `ย้ายจอตามฐานข้อมูลไม่ได้ ${nb} รายการ`,
    `${n ? `<ul>${g}${a}</ul>` : ''}${nb ? `<p><b>ทำให้ไม่ได้ — แก้เองในใบเช็ค</b></p><ul>${b}</ul>` : ''}<p class="hint">ทำก่อนเติม • ใบที่เติมแล้ว ย้ายทั้งก้อนพร้อมหนังและวันที่ถ่ายเดิม แล้วเติมต่อในใบของคนใหม่ • ไฟล์ก่อนเติมอยู่ในโฟลเดอร์สำรองก่อนเติม • ปิดได้ที่สวิตช์ “ย้ายจอตามฐานข้อมูลให้เอง” ในขั้นที่ 4</p>`,
  );
};
function sdbMovePlan(files, fail = []) {
  const Q = sdbCheck(files.map(f => ({ name: f.name, codes: ndCodesX(f.nd) }))) || [],
    mv = [],
    skip = [];
  for (const x of Q) {
    if (!x.who && !x.gone) continue;
    /* 5.6.3 */ const fx = files.find(z => z.name === x.name),
      S0 = (fx && fx.nd && fx.nd.S) || [];
    for (const r of x.moved) {
      const k = sdbK(r.c),
        T = Q.filter(q => q.who && q.who === r.to && q.name !== x.name),
        src = S0.find(z => z.sn === r.sn);
      const outOf = w => {
        const D = sdb(),
          dr = D && D.rows.find(z => z.k === k);
        return {
          code: r.c,
          k,
          loc: (dr && dr.loc) || '',
          fmt: '',
          from: x.name,
          fsn: r.sn,
          to: '',
          tsn: '',
          who: r.to,
          out: true,
          why0: w,
        };
      }; /* 5.5.4: เอาออกจากใบนี้อย่างเดียว — ใบของคนใหม่ได้จอนี้ตอนกด “เพิ่มจอที่ขาด” */
      if (!T.length) {
        const o = outOf(`ใบของ${r.to}ไม่ได้อยู่ในชุดนี้ — ใบนั้นได้จอนี้ตอนกด “เพิ่มจอที่ขาด”`),
          fz = fail.find(z => z.code === o.code && z.from === o.from && z.out);
        if (fz) skip.push({ code: o.code, from: o.from, why: fz.why });
        else mv.push(o);
        continue;
      }
      let ok = null,
        why = '',
        has = false;
      for (const y of T) {
        const mi = y.miss.find(z => z.k === k);
        if (!mi) {
          why = `ใบของ${r.to}มีจอนี้อยู่แล้ว`;
          has = true;
          continue;
        }
        if (isXk(k)) {
          const kd = xKd(k),
            fy = files.find(z => z.name === y.name),
            c = ((fy && fy.nd && fy.nd.X) || []).filter(z => z.kind.startsWith(kd)),
            sk = (((fx && fx.nd && fx.nd.X) || []).find(z => z.sn === r.sn) || {}).kind || '',
            ab = /^[A-Z]$/i.test(mi.pk || '') ? String(mi.pk).toUpperCase() : sk.slice(4);
          let t = xPick(c, kd, ab); /* 5.5.7 */
          let mk = '',
            ex0 = '';
          if (!t) {
            const kind = kd === 'BKJ2' ? (ab ? 'BKJ2' + ab : '') : kd;
            ex0 = (kind && ((fy && fy.nd && fy.nd.names) || []).find(n => xKindOf(n) === kind)) || '';
            const b = kind && !ex0 ? xBase(fy && fy.nd && fy.nd.X, kind) : '';
            if (b) {
              t = { sn: shUniq(xNameFor(kind, b), (fy && fy.nd && fy.nd.names) || []) };
              mk = b;
            }
          } /* 5.5.9 */
          let rp = '';
          if (!t && ex0) {
            const b2 = xBase(fy && fy.nd && fy.nd.X, kd === 'BKJ2' ? (ab ? 'BKJ2' + ab : '') : kd);
            if (b2 && b2 !== ex0) {
              t = { sn: ex0 };
              mk = b2;
              rp = ex0;
            }
          } /* 5.6.8 */
          if (!t && ex0) {
            why = `ใบของ${r.to}มีชีต ${ex0} แต่ระบบอ่านจอในชีตนั้นไม่ได้`;
            continue;
          }
          if (!t) {
            why =
              kd === 'BKJ2' && c.length && !ab
                ? `ไม่รู้ว่าใบของ${r.to}ใช้ชีต A หรือ B`
                : `ใบของ${r.to}ไม่มีชีต ${XN[kd]}${kd === 'BKJ2' && ab ? ' ' + ab : ''}`;
            continue;
          }
          ok = {
            code: r.c,
            k,
            loc: mi.loc || '',
            fmt: '',
            from: x.name,
            fsn: r.sn,
            to: y.name,
            tsn: t.sn,
            who: r.to,
            mk,
            rep: rp,
          };
          break;
        }
        let m = mediaOf(mi.pk || '');
        if (!m) {
          const p = DB.find(z => sdbK(z.c) === k);
          if (p) m = mediaOf(String(p.m || '')) || (/spare/i.test(p.m || '') ? 'Spare' : null);
        }
        const m0 = (S0.find(z => z.sn === r.sn) || {}).media || null;
        if (!m) m = m0; /* ไม่รู้แพคจากฐานข้อมูล → ใช้แพคของชีตเดิม */
        const fy = files.find(z => z.name === y.name),
          S = ((fy && fy.nd && fy.nd.S) || []).filter(z => (z.codes || []).length);
        let sn = m && (S.find(z => z.media === m) || {}).sn; /* 5.5.3: ชีตที่มีจออยู่ */
        if (!sn && m0 && m0 !== m) {
          sn = (S.find(z => z.media === m0) || {}).sn;
          if (sn) m = m0;
        } /* ใบใหม่ไม่มีชีตแพคตามฐานข้อมูล → ใช้แพคเดียวกับชีตเดิม (ตอนเติม ระบบจัดจอเข้าชีตตามแพคใน Playlist อีกครั้ง) */
        let mk = '',
          ex0 = '';
        if (!sn && m && PKGS.has(m)) {
          ex0 = ((fy && fy.nd && fy.nd.names) || []).find(n => !notChk(n) && mediaOf(n) === m) || '';
          const b = ex0 ? '' : blkBase(S, m);
          if (b) {
            sn = shUniq(
              blkNameFor(m, (fy && fy.nd && fy.nd.names) || []),
              (fy && fy.nd && fy.nd.names) || [],
            );
            mk = b;
          }
        } /* 5.5.9: ใบใหม่ไม่มีชีตแพค → สร้าง */
        let rp = '';
        if (!sn && ex0) {
          const b2 = blkBase(S, m);
          if (b2 && b2 !== ex0) {
            sn = ex0;
            mk = b2;
            rp = ex0;
          }
        } /* 5.6.8 */
        if (!sn && ex0) {
          why = `ใบของ${r.to}มีชีต ${ex0} แต่ระบบอ่านจอในชีตนั้นไม่ได้`;
          continue;
        }
        if (!sn) {
          why = m ? `ใบของ${r.to}ไม่มีชีตแพค ${m}` : 'ไม่รู้ว่าจอนี้อยู่แพคไหน';
          continue;
        }
        ok = {
          code: r.c,
          k,
          loc: mi.loc || '',
          fmt: mi.fmt,
          from: x.name,
          fsn: r.sn,
          to: y.name,
          tsn: sn,
          who: r.to,
          mk,
          rep: rp,
        };
        break;
      }
      if (!ok && has) ok = outOf(`ใบของ${r.to}มีจอนี้อยู่แล้ว`); /* 5.5.4: ซ้ำ 2 ใบ → เอาออกจากใบนี้ */
      if (ok) {
        const fz = fail.find(
          z => z.code === ok.code && z.from === ok.from && z.to === ok.to && !!z.out === !!ok.out,
        );
        if (fz) skip.push({ code: ok.code, from: ok.from, why: fz.why });
        else mv.push(ok);
      } else skip.push({ code: r.c, from: x.name, why });
    }
  } /* ครั้งก่อนย้ายไม่ได้ → แสดงเหตุผล ไม่ให้กดซ้ำ */
  return { mv, skip };
}
async function sdbMoveApply(files, mv, sel, mo = {}) {
  const by = n => files.find(z => z.name === n),
    run = async (f, adds, dels) => {
      try {
        return await arrX(f.buf, {
          mk: false,
          sort: false,
          adds,
          dels,
          empty: true,
          r10: true,
          ins: true,
          filled: !!mo.filled,
        });
      } catch (e) {
        return null;
      }
    },
    add1 = m => ({
      sn: m.tsn,
      code: m.code,
      fmt: m.fmt,
      loc: m.loc,
      k: m.k,
      mk: m.mk,
      rep: m.rep,
      hist: m.hist,
      hx: m.hx,
    }),
    /* 5.5.24: mo.filled + hist = ย้ายกลางเดือนทั้งก้อน */ del1 = m => ({ sn: m.fsn, code: m.code }),
    key = (n, c) => n + '|' + sdbK(c);
  /* ลองทีละฝั่งก่อน — ย้ายเฉพาะจอที่ทั้งเอาออกจากใบเดิม และเพิ่มในใบใหม่ได้ (จอจะไม่หาย และไม่ซ้ำ 2 ใบ) */
  const okA = new Set(),
    okD = new Set(),
    why = new Map();
  for (const n of new Set(mv.filter(m => !m.out).map(m => m.to))) {
    const A = await run(by(n), mv.filter(m => m.to === n && !m.out).map(add1), []);
    for (const a of (A && A.added) || []) okA.add(key(n, a.code));
    for (const t of (A && A.notes) || [])
      if (/เพิ่มให้ไม่ได้/.test(t[1]))
        why.set(
          key(n, String(t[1]).split(' — ')[0]),
          String(t[1])
            .split(' — ')
            .slice(1)
            .join(' — ')
            .replace(/\s*(เอาออก|ใส่)เองในใบเช็ค$/, ''),
        );
  }
  for (const n of new Set(mv.map(m => m.from))) {
    const A = await run(by(n), [], mv.filter(m => m.from === n).map(del1));
    for (const d of (A && A.removed) || []) okD.add(key(n, d.code));
    for (const t of (A && A.notes) || [])
      if (/เอาออกไม่ได้/.test(t[1]))
        why.set(
          key(n, String(t[1]).split(' — ')[0]),
          String(t[1])
            .split(' — ')
            .slice(1)
            .join(' — ')
            .replace(/\s*(เอาออก|ใส่)เองในใบเช็ค$/, ''),
        );
  }
  const go = mv.filter(m => okD.has(key(m.from, m.code)) && (m.out || okA.has(key(m.to, m.code)))),
    no = mv
      .filter(m => !go.includes(m))
      .map(m => ({ ...m, why: why.get(key(m.from, m.code)) || why.get(key(m.to, m.code)) || 'ย้ายไม่ได้' }));
  const R = new Map(),
    AP = (() => {
      try {
        return sdbAddPlan(files).map(x => ({
          ...x,
          adds: sel ? x.adds.filter(a => sel(sdbKy(x.name, a.code))) : x.adds,
        }));
      } catch (_) {
        return [];
      }
    })(),
    EX = new Map(); /* 5.5.4: AP = จอที่ขาดของแต่ละใบ (เหมือนปุ่ม “เพิ่มจอที่ขาด”) */
  const exOf = n => {
    const f = by(n),
      S = [...((f && f.nd && f.nd.S) || []), ...((f && f.nd && f.nd.X) || [])],
      dl = go.filter(m => m.from === n),
      E = new Set(); /* ชีตที่จอจะหมดหลังเอาออก */
    for (const sn of new Set(dl.map(m => m.fsn))) {
      const cs = (S.find(z => z.sn === sn && (z.codes || []).length) || {}).codes || [];
      if (
        cs.length &&
        cs.every(c => dl.some(m => m.fsn === sn && sdbK(m.code) === sdbK(c))) &&
        !go.some(m => !m.out && m.to === n && m.tsn === sn)
      )
        E.add(sn);
    }
    return E.size ? ((AP.find(z => z.name === n) || {}).adds || []).filter(a => E.has(a.sn)) : [];
  };
  for (const n of new Set(go.flatMap(m => (m.out ? [m.from] : [m.from, m.to])))) {
    const adds = go.filter(m => m.to === n && !m.out).map(add1),
      dels = go.filter(m => m.from === n).map(del1);
    let ex = exOf(n).filter(a => !adds.some(b => sdbK(b.code) === sdbK(a.code))),
      A = await run(by(n), adds.concat(ex), dels);
    if (
      ex.length &&
      (!A || (A.added || []).length !== adds.length + ex.length || (A.removed || []).length !== dels.length)
    ) {
      ex = [];
      A = await run(by(n), adds, dels);
    } /* เพิ่มไม่ได้ → ย้ายอย่างเดียวแบบเดิม */
    if (!A || (A.added || []).length !== adds.length + ex.length || (A.removed || []).length !== dels.length)
      return { err: n, go: [], no: mv, names: [] };
    for (const a of ex) EX.set(key(n, a.code), a);
    R.set(n, A);
  }
  const AN = new Map();
  for (const n of new Set(go.map(m => m.from))) {
    try {
      for (const [k, v] of anaRead(by(n).buf)) AN.set(k, v);
    } catch (_) {}
  } /* 5.5.3: ชื่อ / หมายเหตุ / สถานะของจอในชีต Analysis ของใบเดิม */
  const post = [];
  for (const [n, A] of R) {
    const f = by(n),
      add = (A.added || []).map(a => {
        const m =
            go.find(q => !q.out && q.to === n && sdbK(q.code) === sdbK(a.code)) ||
            EX.get(key(n, a.code)) ||
            {},
          v = AN.get(sdbK(a.code));
        return {
          ...a,
          name: v && v.name ? reTag(v.name, a.sheet) : anaName(a.code, m.loc, m.fmt, a.sheet),
          note: v ? v.note : '',
          status: v ? v.status : null,
        };
      });
    let P2 = { buf: A.buf, hid: [], rm: 0, add: 0, ana: '' };
    try {
      P2 = await wbPost(A.buf, { rm: (A.removed || []).map(d => d.code), add });
    } catch (_) {}
    const X = await dropEmpty(P2.buf, A.emptied || []);
    P2.buf = X.buf; /* 5.6.8: เอาแถว Analysis ออกก่อน แล้วค่อยลบชีตที่ว่าง */
    f.buf = P2.buf;
    f.nd = null;
    try {
      f.nd = sheetNeeds(f.buf, f.name);
    } catch (_) {
      f.nd = { S: [] };
    }
    post.push({
      name: n,
      hid: X.hid,
      del: X.del,
      rm: P2.rm,
      add: P2.add,
      fix: P2.fix || 0,
      fixes: P2.fixes || [],
      ana: P2.ana,
      made: A.made || [],
      ex: (A.added || []).filter(a => EX.has(key(n, a.code))).map(a => ({ code: a.code, sheet: a.sheet })),
    });
  }
  return { go, no, names: [...R.keys()], post };
}
/* 5.5.3: แถวจอในชีต Analysis — แถวตารางอยู่ในช่วง AVERAGE ของแถว TOTAL • คืน รหัสจอ → {ชื่อ, หมายเหตุ, สถานะ} */
function anaGeo(ws) {
  if (!ws) return null;
  const T = Object.keys(ws).find(k => k[0] !== '!' && /^\s*TOTAL\s*$/i.test(cl((ws[k] || {}).v)));
  let tr = T ? +T.match(/\d+$/)[0] : 0,
    F = null;
  if (!T) {
    for (const k in ws) {
      if (k[0] === '!') continue;
      const x = ws[k],
        q = x && x.f && String(x.f).match(/^AVERAGE\(\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)\)$/i),
        m = k.match(/^([A-Z]+)(\d+)$/);
      if (!q || !m || m[1] !== q[1].toUpperCase() || +q[4] < +q[2] || +m[2] <= +q[4])
        continue; /* 5.5.5: Analysis แบบเก่า (ไม่มีคำว่า TOTAL) */
      let n = 0;
      for (let r = +q[2]; r <= +q[4]; r++) {
        const y = ws[q[1].toUpperCase() + r];
        if (y && y.f && /!\$?[A-Z]+\$?(?:9|10)$/.test(String(y.f))) n++;
      }
      if (n >= 2 || (n && +q[4] === +q[2])) {
        tr = +m[2];
        break;
      }
    }
    if (!tr) return null;
  }
  for (const k in ws) {
    if (k[0] === '!') continue;
    const m = k.match(/^([A-Z]+)(\d+)$/);
    if (!m || +m[2] !== tr) continue;
    const x = ws[k],
      q = x && x.f && String(x.f).match(/^AVERAGE\(\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)\)$/i);
    if (q) {
      F = { ref: k, cA: q[1], cB: q[3], a: +q[2], b: +q[4] };
      break;
    }
  }
  if (!F || F.b < F.a) return null;
  {
    const isS = r => {
      const y = ws[F.cA + r];
      return !!(y && y.f && /!\$?[A-Z]+\$?\d+$/.test(String(y.f)));
    };
    while (F.a > 1 && isS(F.a - 1)) F.a--;
    while (F.b + 1 < tr && isS(F.b + 1)) F.b++;
  } /* 5.5.6 */
  const hd = F.a - 1,
    col = re => {
      for (const k in ws) {
        const m = k.match(/^([A-Z]+)(\d+)$/);
        if (m && +m[2] === hd && re.test(cl((ws[k] || {}).v))) return m[1];
      }
      return '';
    };
  let cN = col(/^NAME/i);
  if (!cN) {
    const cnt = new Map();
    for (const k in ws) {
      const m = k.match(/^([A-Z]+)(\d+)$/);
      if (m && +m[2] >= F.a && +m[2] <= F.b && codeOf((ws[k] || {}).v))
        cnt.set(m[1], (cnt.get(m[1]) || 0) + 1);
    }
    let b = 0;
    for (const [c, v] of cnt)
      if (v > b) {
        b = v;
        cN = c;
      }
  }
  return { tr, F, cN, cP: col(/^PACK/i), cS: col(/^STATUS/i), cT: col(/^NOTE/i) };
}
function anaRead(buf) {
  const wb = XLSX.read(buf, { type: 'array', sheetStubs: true }),
    sn = wb.SheetNames.find(n => /ANALYS|วิเคราะห์/i.test(n)),
    ws = sn && wb.Sheets[sn],
    G = anaGeo(ws),
    M = new Map();
  if (!G || !G.cN) return M;
  for (let r = G.F.a; r <= G.F.b; r++) {
    const nm = cl((ws[G.cN + r] || {}).v),
      c = anaCode(nm);
    if (c)
      M.set(sdbK(c), {
        name: nm,
        note: G.cT ? cl((ws[G.cT + r] || {}).v) : '',
        status: G.cS ? cl((ws[G.cS + r] || {}).v) : '',
      });
  }
  return M;
}
const anaName = (code, loc, fmt, sheet) => {
  if (isXk(sdbK(code))) return code + (loc ? ' @ ' + String(loc).replace(/\s+/g, ' ').trim() : '');
  /* 5.5.7 */ const t = pkTag(sheet || ''),
    fm = String(fmt || '')
      .replace(/^\(+|\)+$/g, '')
      .replace(/\s+/g, ''),
    lc = String(loc || '')
      .replace(/\s+/g, ' ')
      .trim();
  return code + (lc ? ' ' + lc : '') + (t ? ' (' + t + ')' : '') + (fm ? ' (' + fm + ')' : '');
};
/* 5.5.3: หลังย้าย / เพิ่มจอ — ชีตที่ไม่เหลือจอซ่อนไว้ (ไม่ลบ: มาโครในไฟล์ผูกกับชีต) • Analysis: ลบแถวของจอที่ย้ายออก เพิ่มแถวของจอใหม่ต่อท้ายกลุ่มชีตเดียวกัน แล้วแก้ช่วง TOTAL */
/* 5.5.11: ก่อนส่งไฟล์คืน — เอาส่วนว่างที่ Excel ไม่ยอมรับออก (กลุ่มปุ่ม / ช่องรวม / ความกว้างคอลัมน์ที่ไม่เหลืออะไร • โฟลเดอร์ใน zip) ไม่งั้นเปิดแล้วขึ้น [Repaired] ต้องซ่อมไฟล์ • คืน {n: จุดที่แก้ในชีต, d: โฟลเดอร์ที่เอาออก} */
async function zipTidy(zip) {
  const R = { n: 0, d: 0 },
    relOf = p => p.replace(/([^/]+)$/, '_rels/$1.rels');
  for (const k of Object.keys(zip.files))
    if (zip.files[k].dir) {
      delete zip.files[k];
      R.d++;
    }
  for (const k of Object.keys(zip.files)) {
    if (!/^xl\/worksheets\/sheet\d+\.xml$/.test(k)) continue;
    const x = await zip.file(k).async('string');
    let y = x;
    y = y
      .replace(/<controls\s*\/>|<controls>\s*<\/controls>/g, '')
      .replace(
        /<mc:AlternateContent\b[^>]*>\s*<mc:Choice\b[^>]*>\s*<\/mc:Choice>\s*(?:<mc:Fallback\b[^>]*>\s*<\/mc:Fallback>\s*|<mc:Fallback\s*\/>\s*)?<\/mc:AlternateContent>/g,
        '',
      );
    for (const t of ['mergeCells', 'cols', 'dataValidations', 'hyperlinks', 'oleObjects', 'tableParts'])
      y = y.replace(new RegExp('<' + t + '\\b[^>]*?(?:\\/>|>\\s*<\\/' + t + '>)', 'g'), '');
    y = y
      .replace(/<conditionalFormatting\b[^>]*?\/>/g, '')
      .replace(/<conditionalFormatting\s+sqref=""[^>]*>[\s\S]*?<\/conditionalFormatting>/g, '');
    if (!/<control\b/.test(y)) {
      const m = y.match(/<legacyDrawing\s+r:id="([^"]+)"\s*\/>/),
        rp = relOf(k),
        rf = m && zip.file(rp); /* ปุ่มบนชีตไม่เหลือแล้ว แต่ยังผูกไฟล์ปุ่ม (VML) เปล่า */
      if (rf) {
        const rx = await rf.async('string'),
          rm = [...rx.matchAll(/<Relationship\b[^>]*\/>/g)]
            .map(z => z[0])
            .find(z => z.includes('Id="' + m[1] + '"')),
          tg = rm && (rm.match(/Target="([^"]+)"/) || [])[1],
          vp =
            tg && (tg.startsWith('/') ? tg.slice(1) : ('xl/worksheets/' + tg).replace(/[^/]+\/\.\.\//g, '')),
          vf = vp && zip.file(vp);
        if (vf && !/<v:shape[\s>]/.test(await vf.async('string'))) {
          y = y.replace(m[0], '');
          zip.file(rp, rx.replace(rm, ''), { createFolders: false });
          let used = false;
          for (const q of Object.keys(zip.files))
            if (
              q !== rp &&
              /\.rels$/.test(q) &&
              (await zip.file(q).async('string')).includes(vp.split('/').pop())
            ) {
              used = true;
              break;
            }
          if (!used) delete zip.files[vp];
        }
      }
    }
    if (y !== x) {
      zip.file(k, y, { createFolders: false });
      R.n++;
    }
  }
  return R;
}
/* 5.5.11: ช่องคะแนน (%) ของจอแต่ละจอในชีต — M: รหัสจอ → [{sheet, col, pr, hid}] • C: 'ชีต|คอลัมน์' → รหัสจอ • PR: ชีต → แถว % */
function scoreMapWb(wb) {
  const M = new Map(),
    C = new Map(),
    RC = new Map(),
    PR = new Map(),
    WS = (wb.Workbook && wb.Workbook.Sheets) || [];
  wb.SheetNames.forEach((sn, i) => {
    const ws = wb.Sheets[sn];
    if (!ws || notChk(sn)) return;
    const av = avCols(ws);
    if (!av.length) return;
    const pr = avRowOf(ws),
      kind = xKindOf(sn),
      hid = !!(WS[i] && WS[i].Hidden);
    let cols = [],
      codes = [];
    if (kind) ({ cols, codes } = xColsOf(ws, kind, av));
    else
      for (const c of [...av].sort((a, b) => a - b)) {
        let v = '';
        for (const r of [pr + 1, pr + 2]) if (!v) v = codeOf((ws[n2col(c) + r] || {}).v);
        if (v) {
          cols.push(c);
          codes.push(v);
        }
      }
    if (!cols.length) return;
    PR.set(sn, pr);
    cols.forEach((c, j) => {
      const k = sdbK(codes[j]) || String(codes[j]).toUpperCase(),
        v = { sheet: sn, col: n2col(c), pr, hid };
      (M.get(k) || M.set(k, []).get(k)).push(v);
      C.set(sn + '|' + v.col, k);
      RC.set(sn + '|' + v.col, codes[j]);
    });
  });
  return { M, C, RC, PR, names: new Set(wb.SheetNames) };
}
async function wbPost(buf, o) {
  const zip = await JSZip.loadAsync(buf),
    P = new DOMParser(),
    out = { buf, hid: [], rm: 0, add: 0, ana: '' };
  const wx = P.parseFromString(await zip.file('xl/workbook.xml').async('string'), 'application/xml'),
    rels = P.parseFromString(await zip.file('xl/_rels/workbook.xml.rels').async('string'), 'application/xml'),
    rid = {};
  for (const r of rels.getElementsByTagName('Relationship'))
    rid[r.getAttribute('Id')] = r.getAttribute('Target');
  const SH = [...wx.getElementsByTagNameNS(NS, 'sheet')],
    pathOf = e => {
      const t = rid[e.getAttributeNS(RNS, 'id')];
      return t ? (t.startsWith('/') ? t.slice(1) : 'xl/' + t) : null;
    };
  let ch = false;
  for (const sn of o.hide || []) {
    const e = SH.find(x => x.getAttribute('name') === sn);
    if (!e || e.getAttribute('state') || !SH.some(x => x !== e && !x.getAttribute('state'))) continue;
    e.setAttribute('state', 'hidden');
    ch = true;
    out.hid.push(sn);
    const p = pathOf(e),
      f = p && zip.file(p);
    if (f)
      zip.file(p, (await f.async('string')).replace(/(<sheetView\b[^>]*?)\s+tabSelected="1"/, '$1'), {
        createFolders: false,
      });
  }
  if (out.hid.length) {
    const vi = SH.findIndex(x => !x.getAttribute('state'));
    for (const v of wx.getElementsByTagNameNS(NS, 'workbookView')) {
      const a = +(v.getAttribute('activeTab') || 0);
      if (SH[a] && SH[a].getAttribute('state')) {
        v.setAttribute('activeTab', vi);
        const p = pathOf(SH[vi]),
          f = p && zip.file(p);
        if (f) {
          const x = await f.async('string');
          if (!/tabSelected="1"/.test(x))
            zip.file(p, x.replace(/<sheetView\b/, '<sheetView tabSelected="1"'), { createFolders: false });
        }
      }
      const fs = +(v.getAttribute('firstSheet') || 0);
      if (SH[fs] && SH[fs].getAttribute('state')) v.setAttribute('firstSheet', vi);
    }
  }
  const AE = SH.find(x => /ANALYS|วิเคราะห์/i.test(x.getAttribute('name') || ''));
  if (AE && ((o.rm || []).length || (o.add || []).length || o.fixAll !== false || o.sortAna)) {
    /* 5.5.11: ตรวจสูตรคะแนนทุกครั้ง */ const p = pathOf(AE),
      af = p && zip.file(p),
      an = AE.getAttribute('name');
    const wb = XLSX.read(buf, { type: 'array', sheets: [an], sheetStubs: true }),
      ws = wb.Sheets[an],
      G = anaGeo(ws); /* sheetStubs: ช่องสูตรที่ยังไม่มีค่า (แถวที่ระบบเพิ่ม) */
    if (!af || !G || !G.cN) {
      if ((o.rm || []).length || (o.add || []).length)
        out.ana = 'ไม่พบตาราง Analysis (แถว TOTAL) — แก้แถวเอง';
    } else {
      const sh = new Sheet(await af.async('string')),
        cnOf = c => c.getAttribute('r').match(/[A-Z]+/)[0];
      arrangeWb.unshare(sh.doc); /* 5.5.11 */
      const tc = sh.cell(G.F.ref.match(/[A-Z]+/)[0], G.tr, false);
      const L = [];
      for (let r = G.F.a; r <= G.F.b; r++) {
        const f = ws[G.F.cA + r] && ws[G.F.cA + r].f,
          q = f && String(f).match(/^'?(.+?)'?!\$?[A-Z]+\$?\d+$/);
        L.push({
          r,
          code: anaCode((ws[G.cN + r] || {}).v),
          sheet: q ? q[1].replace(/''/g, "'") : '',
          pack: G.cP ? cl((ws[G.cP + r] || {}).v) : '',
        });
      }
      const mcs = () => sh.doc.getElementsByTagNameNS(NS, 'mergeCells')[0];
      const shift = (at, d) => {
        /* d = -1 ลบแถว at • +1 แทรกแถวว่างที่ at */
        if (d < 0) {
          const e = sh.rows.get(at);
          if (e) {
            sh.sd.removeChild(e);
            sh.rows.delete(at);
          }
        }
        const rs = [...sh.rows.keys()]
          .filter(r => (d < 0 ? r > at : r >= at))
          .sort((a, b) => (d > 0 ? b - a : a - b));
        for (const r of rs) {
          const e = sh.rows.get(r),
            nr = r + d;
          sh.rows.delete(r);
          if (nr > XMAXR) {
            sh.sd.removeChild(e);
            continue;
          }
          /* 5.6.5: แถวที่เลยแถวสุดท้ายของ Excel (แถวจัดรูปแบบท้ายชีต) ตัดออก ไม่งั้นไฟล์ขึ้น Repaired */ e.setAttribute(
            'r',
            nr,
          );
          for (const c of e.children) c.setAttribute('r', cnOf(c) + nr);
          sh.rows.set(nr, e);
        }
        const M = mcs();
        if (M) {
          for (const mc of [...M.getElementsByTagNameNS(NS, 'mergeCell')]) {
            const m = mc.getAttribute('ref').match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
            if (!m) continue;
            let a = +m[2],
              b = +m[4];
            if (d < 0 && a === at && b === at) {
              M.removeChild(mc);
              continue;
            }
            const lim = d < 0 ? at + 1 : at;
            if (a >= lim) a += d;
            if (b >= lim) b += d;
            if (a > XMAXR) {
              M.removeChild(mc);
              continue;
            }
            mc.setAttribute('ref', m[1] + a + ':' + m[3] + Math.min(b, XMAXR));
          }
          M.setAttribute('count', M.getElementsByTagNameNS(NS, 'mergeCell').length);
        }
        for (const x of L) {
          if (d < 0 ? x.r > at : x.r >= at) x.r += d;
        }
      };
      const gone = new Map();
      for (const code of o.rm || []) {
        const i = L.findIndex(x => x.code && sdbK(x.code) === sdbK(code));
        if (i < 0) continue;
        const at = L[i].r;
        if (!gone.has(L[i].sheet) || !L.some((x, j) => j !== i && x.sheet === L[i].sheet))
          gone.set(L[i].sheet, { pack: L[i].pack, next: L[i + 1] || null });
        const xo = L[i];
        L.splice(i, 1);
        for (const g of gone.values()) if (g.next === xo) g.next = L[i] || null;
        shift(at, -1);
        out.rm++;
      } /* gone = กลุ่มชีตที่แถวสุดท้ายถูกเอาออก → จอใหม่ของชีตนั้นใส่ที่ตำแหน่งเดิม */
      const txt = (c, t) => {
        while (c.firstChild) c.removeChild(c.firstChild);
        c.removeAttribute('t');
        if (t == null || t === '') return;
        c.setAttribute('t', 'inlineStr');
        const is = sh.doc.createElementNS(NS, 'is'),
          te = sh.doc.createElementNS(NS, 't');
        te.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
        te.textContent = t;
        is.appendChild(te);
        c.appendChild(is);
      };
      const scF = A => "'" + String(A.sheet).replace(/'/g, "''") + "'!$" + A.col + '$' + (A.pr || 9);
      for (const A of o.add || []) {
        const ex0 = L.find(x => x.code && sdbK(x.code) === sdbK(A.code));
        if (ex0) {
          const ce = sh.cell(G.F.cA, ex0.r, false),
            f0 = ce && ce.getElementsByTagNameNS(NS, 'f')[0];
          if (ce && (!f0 || f0.textContent.replace(/^=/, '') !== scF(A))) {
            while (ce.firstChild) ce.removeChild(ce.firstChild);
            ce.removeAttribute('t');
            const f = sh.doc.createElementNS(NS, 'f');
            f.textContent = scF(A);
            ce.appendChild(f);
            out.fix = (out.fix || 0) + 1;
            (out.fixes = out.fixes || []).push({
              code: A.code,
              from: f0 ? '=' + f0.textContent : '',
              to: '=' + scF(A),
              why: 'add',
            });
          }
          continue;
        }
        /* 5.5.5 */ const same = L.filter(x => x.sheet === A.sheet),
          g = !same.length && gone.get(A.sheet),
          gi = g && g.next ? L.indexOf(g.next) : -1;
        let tp, at, ix;
        const gt = same.find(
          x => x.code && cmpN(x.code, A.code) > 0,
        ); /* 5.5.6: ตามลำดับเลขจอในกลุ่มชีตเดียวกัน */
        if (gt) {
          tp = gt;
          at = gt.r;
          ix = L.indexOf(gt);
        } else if (same.length) {
          tp = same[same.length - 1];
          at = tp.r + 1;
          ix = L.indexOf(tp) + 1;
        } else if (gi >= 0) {
          tp = L[gi];
          at = tp.r;
          ix = gi;
        } else {
          /* 5.6.6: แพคใหม่ (เช่น ชีต 40Red ที่ระบบเพิ่งสร้าง) → ต่อจากแพคที่อยู่ก่อนหน้าในแถบชีต (40Blue) • ไม่มี → ก่อนแพคถัดไป • ไม่มีทั้งคู่ → ท้ายตาราง */
          const rA = anaRk(A.sheet);
          let k =
            -1; /* 5.6.8: แพคที่รู้ลำดับ (anaRk) → ต่อจากแพคที่มาก่อนตามลำดับของทีม (80 Red → 80 Blue → 40 Red → 40 Blue → Spare → BKJ → Metro) */
          if (rA != null) {
            const rs = L.map(x => anaRk(x.sheet) ?? anaRk(x.pack));
            for (let q = L.length - 1; q >= 0; q--)
              if (rs[q] != null && rs[q] <= rA) {
                k = q;
                break;
              } /* ต่อจากแถวสุดท้ายที่ลำดับไม่เกินแพคนี้ (ใบที่เรียงไม่ตรงลำดับ = ตำแหน่งที่ผิดลำดับน้อยที่สุด) */
            if (k >= 0) {
              tp = L[k];
              at = tp.r + 1;
              ix = k + 1;
            } else {
              k = rs.findIndex(v => v != null && v > rA);
              if (k >= 0) {
                tp = L[k];
                at = tp.r;
                ix = k;
              }
            }
          }
          const on = SH.map(e => e.getAttribute('name')),
            oi = on.indexOf(A.sheet);
          if (k < 0 && oi >= 0) {
            for (let j = oi - 1; j >= 0 && k < 0; j--)
              for (let q = L.length - 1; q >= 0; q--)
                if (L[q].sheet === on[j]) {
                  k = q;
                  break;
                }
            if (k >= 0) {
              tp = L[k];
              at = tp.r + 1;
              ix = k + 1;
            } else {
              for (let j = oi + 1; j < on.length && k < 0; j++) k = L.findIndex(z => z.sheet === on[j]);
              if (k >= 0) {
                tp = L[k];
                at = tp.r;
                ix = k;
              }
            }
          }
          if (k < 0) {
            tp = L[L.length - 1];
            if (!tp) continue;
            at = tp.r + 1;
            ix = L.length;
          }
        }
        shift(at, 1);
        const te = sh.rows.get(tp.r);
        if (!te) continue;
        const ne = te.cloneNode(true);
        ne.setAttribute('r', at);
        for (const c of ne.children) c.setAttribute('r', cnOf(c) + at);
        let nxt = null;
        for (const e of sh.sd.children) {
          if (+e.getAttribute('r') > at) {
            nxt = e;
            break;
          }
        }
        sh.sd.insertBefore(ne, nxt);
        sh.rows.set(at, ne);
        const M = mcs();
        if (M)
          for (const mc of [...M.getElementsByTagNameNS(NS, 'mergeCell')]) {
            const m = mc.getAttribute('ref').match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
            if (m && +m[2] === tp.r && +m[4] === tp.r) {
              const k = sh.doc.createElementNS(NS, 'mergeCell');
              k.setAttribute('ref', m[1] + at + ':' + m[3] + at);
              M.appendChild(k);
            }
          }
        if (M) M.setAttribute('count', M.getElementsByTagNameNS(NS, 'mergeCell').length);
        const pk = same.length ? same[0].pack : g ? g.pack : A.sheet;
        for (const c of ne.children) {
          const cc = cnOf(c);
          if (cc === G.cN) txt(c, A.name);
          else if (cc === G.F.cA) {
            while (c.firstChild) c.removeChild(c.firstChild);
            c.removeAttribute('t');
            const f = sh.doc.createElementNS(NS, 'f');
            f.textContent = "'" + String(A.sheet).replace(/'/g, "''") + "'!$" + A.col + '$' + (A.pr || 9);
            c.appendChild(f);
          } else if (G.cP && cc === G.cP) {
            if (!same.length) txt(c, pk);
          } else if (G.cT && cc === G.cT) txt(c, A.note || '');
          else if (G.cS && cc === G.cS) {
            if (A.status) txt(c, A.status);
          } else if (cc !== G.cS && cc !== G.cP) {
            const hv =
              c.getElementsByTagNameNS(NS, 'v').length ||
              c.getElementsByTagNameNS(NS, 'is').length ||
              c.getElementsByTagNameNS(NS, 'f').length;
            if (hv) txt(c, '');
          }
        }
        L.splice(ix, 0, { r: at, code: A.code, sheet: A.sheet, pack: pk, add: 1 });
        out.add++;
      }
      /* 5.6.8: เรียงแถวตามลำดับแพคของทีม (เมื่อสั่ง sortAna) — ย้ายทั้งแถว (ค่า สูตร รูปแบบ ช่องรวม) • แถวที่ไม่รู้แพคติดไปกับแถวก่อนหน้า • ไม่ทำถ้ามีอะไรชี้ช่องแถวใดแถวหนึ่งในตาราง (เรียงแล้วจะชี้ผิดจอ) */
      if (o.sortAna && L.length > 1) {
        const rws = L.map(x => x.r).sort((a, b) => a - b),
          r0 = rws[0],
          r1 = rws[rws.length - 1];
        let pv = -1;
        const ky = L.map((x, i) => {
            const v = anaRk(x.sheet) ?? anaRk(x.pack);
            if (v != null) pv = v;
            return [v != null ? v : pv + 0.5, x.r];
          }),
          ord = L.map((x, i) => i).sort((a, b) => ky[a][0] - ky[b][0] || ky[a][1] - ky[b][1]),
          src = ord.map(i => L[i].r);
        const an2 = String(an).replace(/'/g, "''"),
          esc = t => t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'),
          bare = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(an) ? '|' + esc(an) : '';
        const inB = r => r >= r0 && r <= r1,
          rgOK = (a, b) => b < r0 || a > r1 || (a <= r0 && b >= r1);
        const refRe = () =>
            new RegExp(
              `(?:'${esc(an2)}'${bare})!\\$?[A-Z]{1,3}\\$?(\\d+)(?::\\$?[A-Z]{1,3}\\$?(\\d+))?`,
              'g',
            ),
          xOK = t => {
            for (const m of String(t).matchAll(refRe())) {
              const a = +m[1],
                b = m[2] ? +m[2] : a;
              if (!rgOK(Math.min(a, b), Math.max(a, b))) return false;
            }
            return true;
          };
        let why = '';
        if (rws.some((r, i) => i && r !== rws[i - 1] + 1)) why = 'แถวในตารางไม่ต่อกัน';
        if (!why && src.some((r, i) => r !== rws[i])) {
          const M = mcs(),
            mm = M
              ? [...M.getElementsByTagNameNS(NS, 'mergeCell')]
                  .map(mc => [mc, mc.getAttribute('ref').match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/)])
                  .filter(z => z[1])
              : [];
          if (mm.some(([, m]) => +m[2] !== +m[4] && !rgOK(+m[2], +m[4]))) why = 'มีช่องรวมหลายแถวในตาราง';
          for (const tg of ['hyperlink', 'conditionalFormatting', 'dataValidation', 'selection']) {
            if (why || tg === 'selection') continue;
            for (const e of sh.doc.getElementsByTagNameNS(NS, tg))
              for (const q of String(e.getAttribute('ref') || e.getAttribute('sqref') || '').split(/\s+/)) {
                const m = q.match(/^[A-Z]+(\d+)(?::[A-Z]+(\d+))?$/);
                if (m && !rgOK(+m[1], +(m[2] || m[1]))) why = 'มีลิงก์ / รูปแบบตามเงื่อนไขในบางแถวของตาราง';
              }
          }
          for (const [r, e] of sh.rows) {
            if (why) break;
            for (const fe of e.getElementsByTagNameNS(NS, 'f')) {
              const t = fe.textContent;
              for (const m of t.matchAll(
                /(?<![A-Za-z0-9_!'.$])\$?[A-Z]{1,3}\$?(\d+)(?::\$?[A-Z]{1,3}\$?(\d+))?(?![0-9A-Za-z_(!])/g,
              )) {
                const a = +m[1],
                  b = m[2] ? +m[2] : a;
                if (
                  inB(r)
                    ? !(a === r && b === r) && !(b < r0 || a > r1)
                    : !rgOK(Math.min(a, b), Math.max(a, b))
                )
                  why = 'มีสูตรชี้ช่องในตาราง (เรียงแล้วจะชี้ผิดจอ)';
              }
            }
          }
          if (!why) {
            for (const f of Object.keys(zip.files)) {
              if (f === p || !/^xl\/(worksheets|charts|chartsheets|pivotCache|drawings)\/[^/]+\.xml$/.test(f))
                continue;
              const t = await zip.file(f).async('string');
              if (t.includes(an + '!') || t.includes("'" + an2 + "'!")) {
                if (!xOK(t.replace(/&apos;/g, "'"))) {
                  why = 'ชีต / กราฟอื่นชี้ช่องในตาราง';
                  break;
                }
              }
            }
            for (const dn of wx.getElementsByTagNameNS(NS, 'definedName'))
              if (!xOK(dn.textContent)) {
                why = 'ชื่อช่วง (Name) ชี้ช่องในตาราง';
                break;
              }
          }
          if (!why) {
            const mp = new Map(src.map((r, i) => [r, rws[i]])),
              els = rws.map(r => sh.rows.get(r) || null);
            let nxt = null;
            for (const e of sh.sd.children) {
              if (+e.getAttribute('r') > r1) {
                nxt = e;
                break;
              }
            }
            for (const e of els) if (e) sh.sd.removeChild(e);
            for (const r of rws) sh.rows.delete(r);
            for (const r of rws) {
              const e = els[rws.indexOf(r)];
              if (!e) continue;
              const nr = mp.get(r);
              e.setAttribute('r', nr);
              for (const c of e.children) {
                c.setAttribute('r', cnOf(c) + nr);
                for (const fe of c.getElementsByTagNameNS(NS, 'f'))
                  fe.textContent = fe.textContent.replace(
                    /(?<![A-Za-z0-9_!'.$])(\$?[A-Z]{1,3}\$?)(\d+)(?![0-9A-Za-z_(!])/g,
                    (w, a, b) => (+b === r ? a + nr : w),
                  );
              }
              sh.rows.set(nr, e);
            }
            for (const r of rws) {
              const e = sh.rows.get(r);
              if (e) sh.sd.insertBefore(e, nxt);
            }
            for (const [mc, m] of mm)
              if (+m[2] === +m[4] && inB(+m[2]))
                mc.setAttribute('ref', m[1] + mp.get(+m[2]) + ':' + m[3] + mp.get(+m[2]));
            for (const x of L) x.r = mp.get(x.r);
            L.sort((a, b) => a.r - b.r);
            out.sorted = 1;
          } else out.sortWhy = why;
        }
      }
      /* 5.5.11: ช่อง Score ที่เป็น #REF! หรือชี้ช่องของจออื่น → ชี้ช่อง % ของจอนั้นในชีต (แก้เฉพาะเมื่อหาช่องเจอที่เดียว) */
      if (o.fixAll !== false) {
        let SM = o.sm;
        try {
          if (!SM) SM = scoreMapWb(XLSX.read(buf, { type: 'array', sheetRows: 15 }));
        } catch (_) {
          SM = null;
        }
        out.fixes = out.fixes || [];
        out.anaBad = [];
        if (SM)
          for (const x of L) {
            if (!x.code || x.add) continue;
            const ce = sh.cell(G.F.cA, x.r, false),
              fe = ce && ce.getElementsByTagNameNS(NS, 'f')[0];
            if (!fe) continue;
            const ft = fe.textContent.replace(/^=/, ''),
              isR = /#REF!/i.test(ft),
              q = ft.match(/^(?:'((?:[^']|'')+)'|([^'!:]+))!\$?([A-Z]{1,3})\$?(\d+)$/),
              qs = q ? (q[1] != null ? q[1].replace(/''/g, "'") : q[2]) : '',
              k = sdbK(x.code) || String(x.code).toUpperCase();
            if (!isR) {
              if (!q) continue;
              if (SM.names.has(qs)) {
                if (!SM.PR.has(qs) && !(SM.M.get(k) || []).length) continue;
                if (SM.PR.has(qs) && SM.C.get(qs + '|' + q[3]) === k && +q[4] === SM.PR.get(qs)) continue;
              }
            } /* 5.6.7: ชี้ชีตที่ไม่มีจอ (ชีตที่ระบบซ่อนตอนย้ายจอออกหมด) แต่จอนี้อยู่อีกชีต → แก้ */
            let c = SM.M.get(k) || [];
            if (c.length > 1) {
              const v = c.filter(z => !z.hid);
              if (v.length) c = v;
            }
            if (c.length > 1 && qs) {
              const v = c.filter(z => z.sheet === qs);
              if (v.length) c = v;
            }
            const was = isR
              ? 'เป็น #REF! (ช่องที่เคยชี้ถูกลบไปแล้ว)'
              : !SM.names.has(qs)
                ? `ชี้ชีต ${qs} ที่ไม่มีแล้ว`
                : !SM.PR.has(qs)
                  ? `ชี้ชีต ${qs} ที่ไม่มีจอ (ชีตว่าง / ซ่อนไว้)`
                  : SM.RC.get(qs + '|' + q[3]) && SM.C.get(qs + '|' + q[3]) !== k
                    ? `ชี้ช่องของจอ ${SM.RC.get(qs + '|' + q[3])}`
                    : SM.C.get(qs + '|' + q[3]) === k
                      ? 'ชี้ผิดแถว (ไม่ใช่แถว %)'
                      : 'ชี้ช่องว่าง';
            if (c.length !== 1) {
              out.anaBad.push({
                code: x.code,
                f: '=' + ft,
                why:
                  was +
                  ' — ' +
                  (c.length
                    ? 'พบจอนี้หลายช่อง ระบบไม่รู้ว่าช่องไหน'
                    : 'และไม่พบจอนี้ในชีตไหนเลย (จออาจถูกเอาออกจากใบแล้ว)'),
              });
              continue;
            }
            const nf = scF(c[0]);
            if (nf === ft) continue;
            while (ce.firstChild) ce.removeChild(ce.firstChild);
            ce.removeAttribute('t');
            const f = sh.doc.createElementNS(NS, 'f');
            f.textContent = nf;
            ce.appendChild(f);
            out.fix = (out.fix || 0) + 1;
            out.fixes.push({ code: x.code, from: '=' + ft, to: '=' + nf, why: isR ? 'ref' : 'wrong', was });
          }
      }
      if ((out.rm || out.add) && tc) {
        const f = tc.getElementsByTagNameNS(NS, 'f')[0];
        if (f && L.length) {
          const a = Math.min(...L.map(x => x.r)),
            b = Math.max(...L.map(x => x.r));
          f.textContent = 'AVERAGE(' + G.F.cA + a + ':' + G.F.cB + b + ')';
          for (const v of [...tc.getElementsByTagNameNS(NS, 'v')]) tc.removeChild(v);
        }
      }
      if (out.rm || out.add || out.fix || out.sorted) {
        zip.file(p, sh.xml(), { createFolders: false });
        ch = true;
      }
    }
  }
  const td = o.tidy === false ? { n: 0, d: 0 } : await zipTidy(zip);
  out.tidy = td.n;
  if (!ch && !td.n && !td.d) return out; /* 5.5.11 */
  if (ch) {
    let cp = wx.getElementsByTagNameNS(NS, 'calcPr')[0];
    if (!cp) {
      cp = wx.createElementNS(NS, 'calcPr');
      wx.documentElement.appendChild(cp);
    }
    cp.setAttribute('fullCalcOnLoad', '1');
    zip.file(
      'xl/workbook.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        new XMLSerializer().serializeToString(wx.documentElement),
      { createFolders: false },
    );
  }
  out.buf = u8buf(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
  return out;
}
/* ===== 5.5.7: จอ Bangkok Jams / Metro LED ในฐานข้อมูลจอ — ชีตแบบ 1 คอลัมน์ต่อจอ (สูตร % แถว 9 • รหัสแถว 10 เช่น BKJ1_22 หรือเลข 22 • สถานที่แถว 11) ===== */
const xKindOf = sn => {
  const U = String(sn || '')
      .toUpperCase()
      .replace(/[^A-Z0-9]/g, ''),
    j = U.match(/(?:JAMS?|BKJ)([12])(?:([A-Z])(?![A-Z])|(?![0-9]))/);
  return j ? 'BKJ' + j[1] + (j[2] || '') : /METRO/.test(U) ? 'METRO' : '';
};
const xKd = k => (String(k).startsWith('METRO') ? 'METRO' : String(k).slice(0, 4));
const isXk = k => /^(BKJ[12]|METRO)-/.test(String(k || ''));
const xName = k => {
  const m = String(k).match(/^(BKJ[12]|METRO)-(\d+)$/);
  return m ? m[1] + '_' + String(m[2]).padStart(2, '0') : '';
};
const XN = { BKJ1: 'Bangkok Jams 1', BKJ2: 'Bangkok Jams 2', METRO: 'Metro LED' };
const xDisp = (kind, v) => {
  const s = cl(v);
  if (!s || !kind) return '';
  const kd = xKd(kind),
    k = sdbK(s);
  if (isXk(k)) {
    const kk = xKd(k);
    return kk === kd ? xName(k) : kk.startsWith('BKJ') && kd.startsWith('BKJ') ? xName(kd + k.slice(4)) : '';
  }
  return /^\d{1,3}$/.test(s) ? xName(kd + '-' + +s) : '';
}; /* ชนิดชีตสำคัญกว่าตัวเลข 1/2 ในรหัส (BKJ1_14 ในชีต Bangkok Jams 2 = BKJ2_14) */
const XAB = { A: 'R', R: 'A' },
  xPick = (c, kd, ab) =>
    kd === 'BKJ2'
      ? ab
        ? c.find(z => z.kind === 'BKJ2' + ab) ||
          (XAB[ab] ? c.find(z => z.kind === 'BKJ2' + XAB[ab]) : null) ||
          null
        : c.length === 1
          ? c[0]
          : null
      : c[0]; /* 5.5.28: ชีต A เปลี่ยนชื่อเป็น R (กลุ่มเดียวกัน) */ /* Bangkok Jams 2 ต้องตรงชีต A / B */
/* 5.5.10: ชีตแพค (DGT / ID) ที่เป็นแบบ 1 คอลัมน์ต่อจอ — รหัสจอแถวถัดจากแถว % อยู่คอลัมน์ติดกัน */
const colCodesOf = ws => {
  const cr = avRowOf(ws) + 1,
    cols = [],
    codes = [];
  for (const c of [...avCols(ws)].sort((a, b) => a - b)) {
    const v = codeOf((ws[n2col(c) + cr] || {}).v);
    if (v) {
      cols.push(c);
      codes.push(v);
    }
  }
  return { cols, codes, cr };
};
const isColLayout = ws => {
  const { cols } = colCodesOf(ws);
  return cols.length >= 2 && cols.some((c, i) => i && c - cols[i - 1] === 1);
};
const xColsOf = (ws, kind, av) => {
  const cr = avRowOf(ws) + 1,
    cols = [],
    codes = [];
  for (const c of [...av].sort((a, b) => a - b)) {
    const d = xDisp(kind, (ws[n2col(c) + cr] || {}).v);
    if (d) {
      cols.push(c);
      codes.push(d);
    }
  }
  return { cols, codes, cr };
}; /* รหัสจออยู่แถวถัดจากแถว % (แถว 10 • ใบแบบมีแถว None แถว 11) */
const ndCodesX = nd => [...ndCodes(nd), ...((nd && nd.X) || []).flatMap(x => x.codes.map(c => [x.sn, c]))];
/* 5.6.8: ลำดับแพคในชีต Analysis ของทีม 80 Red → 80 Blue → 40 Red → 40 Blue → City TV → Spare → Bangkok Jams 1 → Bangkok Jams 2 → Metro LED • แพคอื่น = null (ไม่รู้ลำดับ) */
const anaRk = s => {
  const U = String(s || '')
    .toUpperCase()
    .replace(/[^A-Z0-9]/g, '');
  if (!U) return null;
  if (/SPARE/.test(U)) return 5;
  if (/CITY/.test(U)) return 4;
  const k = xKindOf(s);
  if (k) return k === 'BKJ1' ? 6 : k === 'METRO' ? 8 : 7;
  const m = U.match(/(?<![0-9])([48]0)(RED|BLUE|R(?![A-Z])|B(?![A-Z]))/);
  return m ? (m[1] === '80' ? 0 : 2) + (m[2][0] === 'B' ? 1 : 0) : null;
};
/* ชื่อในชีต Analysis → รหัส (DGT / ID / BKJ1_22 / METRO_02) */
const anaCode = v => {
  const t = cl(v).replace(/^\s+/, ''),
    c = codeOf(t);
  if (c) return c;
  const m = t.match(/^([A-Za-z.]*(?:JAMS?|BKJ|METRO)[12]?[_.\-]?\d+)(?!\d)/i);
  return m && isXk(sdbK(m[1])) ? m[1].toUpperCase() : '';
};
/* อ้างอิงช่องในสูตร: ช่องในชีตเดียวกัน (ไม่มีชื่อชีตนำหน้า) */
const XREF = /(?<![A-Za-z0-9_!'.$])(\$?)([A-Z]{1,3})(\$?)([0-9]+)(?![0-9A-Za-z_(])/g;
const xShiftF = (f, fn) =>
  String(f).replace(XREF, (w, a, c, b, r) => {
    const n = fn(col2n(c));
    return n == null ? '#REF!' : a + n2col(n) + b + r;
  });
/* อ้างอิงช่องของชีต sn จากชีตอื่น ('ชื่อ ชีต'!$C$9 หรือ ชีต!C9 และช่วง :D10) */
const xShiftX = (f, sn, fn) => {
  const q = String(sn)
      .replace(/'/g, "''")
      .replace(/[.*+?^${}()|[\]\\]/g, '\\$&'),
    bare = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(sn) ? '|' + q : '';
  const re = new RegExp(
    `((?:'${q}'${bare})!)(\\$?)([A-Z]{1,3})(\\$?)([0-9]+)(?::(\\$?)([A-Z]{1,3})(\\$?)([0-9]+))?`,
    'g',
  );
  return String(f).replace(re, (w, p, a1, c1, b1, r1, a2, c2, b2, r2) => {
    const n1 = fn(col2n(c1));
    if (n1 == null) return '#REF!';
    let s = p + a1 + n2col(n1) + b1 + r1;
    if (c2) {
      const n2 = fn(col2n(c2));
      if (n2 == null) return '#REF!';
      s += ':' + a2 + n2col(n2) + b2 + r2;
    }
    return s;
  });
};
const rgP = s => {
  const m = String(s || '').match(/^\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/);
  return m ? { c1: col2n(m[1]), r1: +m[2], c2: col2n(m[3] || m[1]), r2: +(m[4] || m[2]) } : null;
};
const rgS = g => n2col(g.c1) + g.r1 + (g.c1 === g.c2 && g.r1 === g.r2 ? '' : ':' + n2col(g.c2) + g.r2);
/* 5.6.4: ช่องรวม (merge) ที่ซ้อนกัน Excel ถือว่าไฟล์เสีย ต้องซ่อม (ชื่อไฟล์ขึ้น Repaired) — เก็บอันแรก ตัดอันที่ซ้อนทีหลังออก (เช่น หัวชีตยาวทุกจอ + หัวของจอที่เพิ่มเข้ามา) */
const mcDedupe = M => {
  if (!M) return;
  const keep = [];
  for (const mc of [...M.getElementsByTagNameNS(NS, 'mergeCell')]) {
    const g = rgP(mc.getAttribute('ref'));
    if (!g || keep.some(h => !(g.c2 < h.c1 || h.c2 < g.c1 || g.r2 < h.r1 || h.r2 < g.r1))) {
      M.removeChild(mc);
      continue;
    }
    keep.push(g);
  }
  if (keep.length) M.setAttribute('count', keep.length);
  else if (M.parentNode) M.parentNode.removeChild(M);
};
const XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
/* 5.6.5: ตรวจทุกชีตก่อนบันทึกไฟล์ Excel ทุกไฟล์ที่ระบบสร้าง (เติม / ย้ายจอ / แก้สูตร / เปลี่ยนสี / ใบเปล่า …)
   เรื่องที่ Excel ถือว่าไฟล์เสียแล้วต้องซ่อม (Repaired): แถวเลยแถวสุดท้าย (1048576) • แถว/ช่องเรียงผิดลำดับหรือซ้ำ • ช่องรวมซ้อนกัน / ช่องเดียว / เลยขีด • ช่วงของสีตามเงื่อนไข / รายการให้เลือก เลยขีด
   ตรวจด้วยการค้นข้อความก่อน (เร็ว) แก้เฉพาะชีตที่เจอปัญหา • ชีตที่ไม่มีปัญหาไม่แตะ */
const XMAXR = 1048576,
  XMAXC = 16384,
  XLG = [];
function xlGuardX(x) {
  const R = [];
  let cur = 0,
    lc = 0;
  for (const m of x.matchAll(/<row\b[^>]*?\sr="(\d+)"|<c\b[^>]*?\sr="([A-Z]{1,3})(\d+)"/g)) {
    if (m[1]) {
      const r = +m[1];
      if (r > XMAXR) R.push('แถวเลยขีด');
      else if (r <= cur) R.push('แถวเรียงผิด');
      cur = r;
      lc = 0;
    } else {
      const c = col2n(m[2]),
        r = +m[3];
      if (r !== cur || c <= lc || c > XMAXC) R.push('ช่องผิดแถว/ลำดับ');
      lc = c;
    }
    if (R.length) break;
  }
  const G = [];
  for (const m of x.matchAll(/<mergeCell\b[^>]*?\sref="([^"]*)"/g)) {
    const g = rgP(m[1]);
    if (
      !g ||
      g.r1 > g.r2 ||
      g.c1 > g.c2 ||
      (g.r1 === g.r2 && g.c1 === g.c2) ||
      g.r2 > XMAXR ||
      g.c2 > XMAXC
    ) {
      R.push('ช่องรวมผิด');
      break;
    }
    G.push(g);
  }
  if (G.length > 1) {
    G.sort((a, b) => a.r1 - b.r1);
    let hit = false;
    for (let i = 0; i < G.length && !hit; i++)
      for (let j = i + 1; j < G.length && G[j].r1 <= G[i].r2; j++) {
        const a = G[i],
          b = G[j];
        if (!(b.c2 < a.c1 || a.c2 < b.c1)) {
          hit = true;
          break;
        }
      }
    if (hit) R.push('ช่องรวมซ้อน');
  }
  for (const m of x.matchAll(
    /\ssqref="([^"]*)"|<xm:sqref>([^<]*)<\/xm:sqref>|<dimension\b[^>]*?\sref="([^"]*)"/g,
  )) {
    if (
      (m[1] || m[2] || m[3] || '').split(/\s+/).some(t => {
        const g = rgP(t);
        return g && (g.r2 > XMAXR || g.c2 > XMAXC);
      })
    ) {
      R.push('ช่วงเลยขีด');
      break;
    }
  }
  return R;
}
function xlGuardFix(doc) {
  const sd = doc.getElementsByTagNameNS(NS, 'sheetData')[0],
    rn = e => +e.getAttribute('r') || 0,
    cp = c => {
      const m = (c.getAttribute('r') || '').match(/^([A-Z]+)(\d+)$/);
      return m ? [col2n(m[1]), +m[2]] : null;
    };
  if (sd) {
    const rows = [...sd.children].filter(e => e.localName === 'row'),
      by = new Map();
    let pr = 0;
    for (const e of rows) {
      if (!e.getAttribute('r')) e.setAttribute('r', pr + 1);
      pr = rn(e);
      let pc = 0;
      for (const c of e.children) {
        if (c.localName !== 'c') continue;
        if (!c.getAttribute('r')) c.setAttribute('r', n2col(pc + 1) + pr);
        const q = cp(c);
        pc = q ? q[0] : pc + 1;
      }
    } /* แถว/ช่องที่ไม่มีเลขกำกับ = ต่อจากก่อนหน้า */
    for (const e of rows) {
      const r = rn(e);
      if (!r || r > XMAXR) {
        sd.removeChild(e);
        continue;
      }
      const o = by.get(r);
      if (o) {
        for (const c of [...e.children]) o.appendChild(c);
        sd.removeChild(e);
      } else by.set(r, e);
    } /* แถวซ้ำ → รวมเป็นแถวเดียว */
    const ks = [...by.keys()].sort((a, b) => a - b);
    for (const r of ks) sd.appendChild(by.get(r));
    for (const r of ks) {
      const e = by.get(r),
        cs = new Map(),
        ex = [];
      for (const c of [...e.children]) {
        if (c.localName !== 'c') {
          ex.push(c);
          continue;
        }
        const q = cp(c);
        if (!q) {
          if (c.getAttribute('r')) e.removeChild(c);
          else ex.push(c);
          continue;
        }
        if (q[1] !== r) c.setAttribute('r', n2col(q[0]) + r);
        if (q[0] > XMAXC) {
          e.removeChild(c);
          continue;
        }
        cs.set(q[0], c);
      } /* ช่องซ้ำ → เก็บอันหลัง */
      for (const c of [...e.children]) e.removeChild(c);
      for (const k of [...cs.keys()].sort((a, b) => a - b)) e.appendChild(cs.get(k));
      for (const c of ex) e.appendChild(c);
      e.removeAttribute('spans');
    }
  }
  for (const M of [...doc.getElementsByTagNameNS(NS, 'mergeCells')]) {
    for (const mc of [...M.getElementsByTagNameNS(NS, 'mergeCell')]) {
      const g = rgP(mc.getAttribute('ref'));
      if (!g) {
        M.removeChild(mc);
        continue;
      }
      const h = {
        c1: Math.min(g.c1, g.c2),
        c2: Math.min(Math.max(g.c1, g.c2), XMAXC),
        r1: Math.min(g.r1, g.r2),
        r2: Math.min(Math.max(g.r1, g.r2), XMAXR),
      };
      if (h.r1 > XMAXR || h.c1 > XMAXC || (h.r1 === h.r2 && h.c1 === h.c2)) {
        M.removeChild(mc);
        continue;
      }
      mc.setAttribute('ref', rgS(h));
    }
    mcDedupe(M);
  }
  const cl = t =>
    t
      .split(/\s+/)
      .map(z => {
        const g = rgP(z);
        if (!g) return z;
        if (g.r1 > XMAXR || g.c1 > XMAXC) return '';
        return rgS({ ...g, r2: Math.min(g.r2, XMAXR), c2: Math.min(g.c2, XMAXC) });
      })
      .filter(Boolean)
      .join(' ');
  for (const e of [...doc.getElementsByTagName('*')]) {
    const a = e.getAttribute('sqref');
    if (a == null) continue;
    const b = cl(a);
    if (b === a) continue;
    if (b) e.setAttribute('sqref', b);
    else if (e.localName === 'selection') {
      e.setAttribute('sqref', 'A1');
      e.setAttribute('activeCell', 'A1');
    } else e.parentNode.removeChild(e);
  }
  for (const e of [...doc.getElementsByTagName('xm:sqref')]) {
    const a = e.textContent,
      b = cl(a);
    if (b === a) continue;
    if (b) e.textContent = b;
    else {
      const o = e.parentNode;
      if (o && o.parentNode) o.parentNode.removeChild(o);
    }
  }
  for (const e of [...doc.getElementsByTagNameNS(NS, 'dimension')]) e.parentNode.removeChild(e);
}
async function xlGuard(zip) {
  for (const p of Object.keys(zip.files)) {
    if (zip.files[p].dir || !/^xl\/worksheets\/[^/]+\.xml$/i.test(p)) continue;
    const x = await zip.file(p).async('string'),
      R = xlGuardX(x);
    if (!R.length) continue;
    const doc = new DOMParser().parseFromString(x, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) continue;
    xlGuardFix(doc);
    zip.file(
      p,
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        new XMLSerializer().serializeToString(doc.documentElement),
      { createFolders: false },
    );
    XLG.push([p, R.join(', ')]);
    console.info('xlGuard', p, R);
  }
}
{
  const g0 = JSZip.prototype.generateAsync;
  JSZip.prototype.generateAsync = async function (o, cb) {
    if (this.file('xl/workbook.xml'))
      try {
        await xlGuard(this);
      } catch (e) {
        console.warn('xlGuard', e);
      }
    return g0.call(this, o, cb);
  };
}
/* เลื่อนคอลัมน์ทั้งชีต: fn = คอลัมน์เดิม → ใหม่ (null = ลบ) • rng = แปลงช่วง (null = ลบช่วง) */
function xColOp(doc, fn, rng) {
  const sd = doc.getElementsByTagNameNS(NS, 'sheetData')[0];
  for (const row of [...sd.getElementsByTagNameNS(NS, 'row')]) {
    row.removeAttribute('spans');
    for (const c of [...row.getElementsByTagNameNS(NS, 'c')]) {
      const m = c.getAttribute('r').match(/^([A-Z]+)(\d+)$/),
        o = col2n(m[1]),
        n = fn(o);
      if (n == null) {
        row.removeChild(c);
        continue;
      }
      if (n !== o) c.setAttribute('r', n2col(n) + m[2]);
    }
  }
  for (const f of [...doc.getElementsByTagNameNS(NS, 'f')])
    if (f.textContent) f.textContent = xShiftF(f.textContent, fn);
  for (const f of [...doc.getElementsByTagNameNS(NS, 'formula')])
    if (f.textContent) f.textContent = xShiftF(f.textContent, fn);
  const MC = doc.getElementsByTagNameNS(NS, 'mergeCells')[0];
  if (MC) {
    for (const mc of [...MC.getElementsByTagNameNS(NS, 'mergeCell')]) {
      const g = rgP(mc.getAttribute('ref')),
        h = g && rng(g);
      if (!h || (h.c1 === h.c2 && h.r1 === h.r2)) MC.removeChild(mc);
      else mc.setAttribute('ref', rgS(h));
    }
    const n = MC.getElementsByTagNameNS(NS, 'mergeCell').length;
    if (n) MC.setAttribute('count', n);
    else MC.parentNode.removeChild(MC);
  }
  for (const tag of ['conditionalFormatting', 'dataValidation', 'selection'])
    for (const e of [...doc.getElementsByTagNameNS(NS, tag)]) {
      const a = e.getAttribute('sqref');
      if (!a) continue;
      const v = a.split(/\s+/).map(rgP).filter(Boolean).map(rng).filter(Boolean).map(rgS).join(' ');
      if (v) e.setAttribute('sqref', v);
      else if (tag === 'selection') e.setAttribute('sqref', 'A1');
      else e.parentNode.removeChild(e);
    }
  for (const tag of ['sortState', 'sortCondition', 'autoFilter', 'hyperlink'])
    for (const e of [...doc.getElementsByTagNameNS(NS, tag)]) {
      const g = rgP(e.getAttribute('ref')),
        h = g && rng(g);
      if (h) e.setAttribute('ref', rgS(h));
    }
  for (const d of [...doc.getElementsByTagNameNS(NS, 'dimension')]) d.parentNode.removeChild(d);
  for (const e of [...doc.getElementsByTagNameNS(XDR, 'col')]) {
    const o = +e.textContent + 1,
      n = fn(o);
    e.textContent = String(Math.max(0, (n == null ? o : n) - 1));
  }
}
/* ความกว้างคอลัมน์: {del:c} • {ins:p,tpl:T} (แทรก) • {set:p,tpl:T} (ไม่เลื่อน แค่ใช้ความกว้างแบบ T) */
function xCols(doc, op) {
  const CL = doc.getElementsByTagNameNS(NS, 'cols')[0];
  if (!CL) return;
  const L = [...CL.getElementsByTagNameNS(NS, 'col')].map(e => ({
      a: +e.getAttribute('min'),
      b: +e.getAttribute('max'),
      e,
    })),
    T = op.tpl,
    te = T ? (L.find(x => x.a <= T && T <= x.b) || {}).e : null,
    out = [],
    p = op.ins != null ? op.ins : op.set;
  for (const x of L) {
    let a = x.a,
      b = x.b;
    if (op.del != null) {
      const c = op.del;
      if (a > c) {
        a--;
        b--;
      } else if (b >= c) {
        b--;
        if (b < a) continue;
      }
    } else if (op.ins != null) {
      if (a >= p) {
        a++;
        b++;
      } else if (b >= p) {
        out.push([x.e, a, p - 1]);
        a = p + 1;
        b++;
      }
    } else if (a <= p && p <= b) {
      if (a < p) out.push([x.e, a, p - 1]);
      if (b > p) out.push([x.e, p + 1, b]);
      continue;
    }
    out.push([x.e, a, b]);
  }
  if (te && p != null) out.push([te, p, p]);
  while (CL.firstChild) CL.removeChild(CL.firstChild);
  for (const [e, a, b] of out.filter(z => z[1] <= z[2]).sort((u, v) => u[1] - v[1])) {
    const n = e.cloneNode(true);
    n.setAttribute('min', a);
    n.setAttribute('max', b);
    CL.appendChild(n);
  }
}
const xTxt = (doc, row, ref, t, num) => {
  let c = [...row.getElementsByTagNameNS(NS, 'c')].find(e => e.getAttribute('r') === ref);
  if (!c) {
    c = doc.createElementNS(NS, 'c');
    c.setAttribute('r', ref);
    const cn = col2n(ref.match(/[A-Z]+/)[0]),
      nx = [...row.getElementsByTagNameNS(NS, 'c')].find(
        e => col2n(e.getAttribute('r').match(/[A-Z]+/)[0]) > cn,
      );
    row.insertBefore(c, nx || null);
  }
  while (c.firstChild) c.removeChild(c.firstChild);
  c.removeAttribute('t');
  if (t == null || t === '') return;
  if (num) {
    const v = doc.createElementNS(NS, 'v');
    v.textContent = String(t);
    c.appendChild(v);
    return;
  }
  c.setAttribute('t', 'inlineStr');
  const is = doc.createElementNS(NS, 'is'),
    te = doc.createElementNS(NS, 't');
  te.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
  te.textContent = t;
  is.appendChild(te);
  c.appendChild(is);
};
/* คัดลอกคอลัมน์จอ T ไปคอลัมน์ p: หัวตาราง (ถึงแถว HR) คัดลอกค่า / สูตร (สูตรที่อ้างคอลัมน์ T เปลี่ยนเป็น p) • แถวข้อมูลคัดลอกเฉพาะรูปแบบเส้น / สี */
function xCopyCol(doc, T, p, HR, c0) {
  const sd = doc.getElementsByTagNameNS(NS, 'sheetData')[0],
    tc = n2col(T),
    pc = n2col(p);
  for (const row of [...sd.getElementsByTagNameNS(NS, 'row')]) {
    const r = +row.getAttribute('r'),
      cs = [...row.getElementsByTagNameNS(NS, 'c')],
      src = cs.find(c => c.getAttribute('r') === tc + r);
    if (!src) continue;
    const k = src.cloneNode(true);
    k.setAttribute('r', pc + r);
    if (r > HR) {
      for (const ch of [...k.childNodes]) k.removeChild(ch);
      k.removeAttribute('t');
    } else {
      const f = k.getElementsByTagNameNS(NS, 'f')[0];
      if (f && f.textContent) f.textContent = xShiftF(f.textContent, n => (n === T ? p : n));
    } /* ค่าเดิมของสูตรเก็บไว้ (Excel คำนวณใหม่ตอนเปิด) — ระบบอ่านคอลัมน์จอจากสูตรแถว % ได้ */
    const ex = cs.find(c => c.getAttribute('r') === pc + r);
    if (ex) row.replaceChild(k, ex);
    else row.insertBefore(k, cs.find(c => col2n(c.getAttribute('r').match(/[A-Z]+/)[0]) > p) || null);
  }
  const MC = doc.getElementsByTagNameNS(NS, 'mergeCells')[0];
  if (MC) {
    for (const mc of [...MC.getElementsByTagNameNS(NS, 'mergeCell')]) {
      const g = rgP(mc.getAttribute('ref'));
      if (!g) continue;
      if (g.c1 === T && g.c2 === T && g.r2 <= HR) {
        const n = doc.createElementNS(NS, 'mergeCell');
        n.setAttribute('ref', rgS({ ...g, c1: p, c2: p }));
        MC.appendChild(n);
      } else if (g.c2 === T && g.c1 < c0) {
        g.c2 = p;
        mc.setAttribute('ref', rgS(g));
      }
    }
    MC.setAttribute('count', MC.getElementsByTagNameNS(NS, 'mergeCell').length);
    mcDedupe(MC);
  }
  for (const e of [...doc.getElementsByTagNameNS(NS, 'conditionalFormatting')]) {
    const a = e.getAttribute('sqref');
    if (a)
      e.setAttribute(
        'sqref',
        a
          .split(/\s+/)
          .map(s => {
            const g = rgP(s);
            if (g && g.c2 === T && g.c1 <= T) g.c2 = p;
            return g ? rgS(g) : s;
          })
          .join(' '),
      );
  }
  for (const e of [...doc.getElementsByTagNameNS(NS, 'sortState')]) {
    const g = rgP(e.getAttribute('ref'));
    if (g && g.c2 === T) {
      g.c2 = p;
      e.setAttribute('ref', rgS(g));
    }
  }
}
/* เพิ่ม / เอาจอ Bangkok Jams / Metro LED ออก (เฉพาะใบเปล่า) — คืนแบบเดียวกับ arrangeWb: {buf, added, removed, notes, emptied} */
/* 5.5.28: ย้ายจอ Bangkok Jams / Metro LED กลางเดือน — คอลัมน์จอใหม่ในชีตที่มีรายการแล้ว: วันที่ถ่ายของจอนี้จากใบเดิมลงแถวหนังเรื่องเดียวกัน (แถบวันที่เดียวกัน)
   หนังที่ชีตนี้ยังไม่มี (มีวันที่ถ่าย) → ต่อท้ายตารางพร้อมแถบวันที่ แล้วตอนเติม ระบบจัดแถวให้ (แบบเดียวกับจอ DGT ที่ย้ายกลางเดือน) */
function xHist(doc, ws, rows, row, cols, T, q, H) {
  let s = T;
  while (cols.includes(s - 1)) s--;
  const LC = n2col(s - 1),
    QC = n2col(q),
    TC = n2col(T),
    inB = v => typeof v === 'number' && v > 20000 && v < 80000,
    vv = a => {
      const x = ws[a];
      return x ? cl(x.v) : '';
    },
    NCs = cols.filter(c => !cols.includes(c - 1)).map(c => n2col(c - 2)),
    barV = r => {
      for (const C of NCs) {
        const x = ws[C + r];
        if (x && inB(x.v)) return x.v;
      }
      return null;
    },
    cellAt = (r, C) => {
      const R = rows.get(r);
      return R
        ? [...R.getElementsByTagNameNS(NS, 'c')].find(e => e.getAttribute('r') === C + r) || null
        : null;
    },
    hasV = e =>
      !!e && [...e.childNodes].some(n => n.localName === 'v' || n.localName === 'is' || n.localName === 'f'),
    set = (r, C, v, st) => {
      xTxt(doc, row(r), C + r, v, typeof v === 'number');
      const e = cellAt(r, C);
      if (e && st != null) e.setAttribute('s', st);
      return e;
    },
    bump = (m, k) => {
      if (k != null) m.set(k, (m.get(k) || 0) + 1);
    },
    mode = m => {
      let b = null,
        n = 0;
      for (const [k, c] of m)
        if (c > n) {
          n = c;
          b = k;
        }
      return b;
    };
  const rg = ws['!ref'] ? XLSX.utils.decode_range(ws['!ref']) : null,
    end = Math.min(rg ? rg.e.r + 1 : 700, 2500),
    P = H.filter(h => h.ph != null);
  let hr = 0;
  for (let r = 12; r <= 60 && !hr; r++) if (barV(r) != null && !vv(LC + r)) hr = r;
  if (!hr) return { car: 0, app: 0, lost: P.length };
  const items = [],
    pre = [];
  let g = null,
    lastR = hr,
    lastBar = hr,
    lastIt = 0;
  for (let r = hr; r <= end; r++) {
    const bv = barV(r),
      nm = vv(LC + r);
    if (bv != null && !nm) {
      g = +s2d(bv);
      lastBar = r;
      lastR = r;
      continue;
    }
    if (nm && g != null && !/^ออก(วันที่)?\s*\d/.test(nm)) {
      items.push({ nm, g, r });
      lastR = r;
      lastIt = r;
    }
  }
  for (let r = hr - 1; r >= 12; r--) {
    const nm = vv(LC + r);
    if (nm && /^#/.test(nm)) pre.push({ nm, r });
    else break;
  }
  const RR = [...pre.map(p => p.r), ...items.map(i => i.r)],
    M = new Map(),
    M0 = new Map();
  for (const r of RR)
    for (const c of cols) {
      const x = ws[n2col(c) + r];
      if (x && typeof x.v === 'number' && Number.isInteger(x.v) && x.v >= 1 && x.v <= 31) {
        const e = cellAt(r, n2col(c));
        if (e) bump(M, e.getAttribute('s'));
      }
    }
  for (const r of RR) {
    const e = cellAt(r, TC);
    if (e && !hasV(e)) bump(M0, e.getAttribute('s'));
  }
  const PS = mode(M),
    BS0 = mode(M0); /* PS = ช่องวันที่ถ่ายของชีตนี้ (พื้นดำ ตัวเลขขาว) • BS0 = ช่องว่าง */
  for (const r of RR) {
    const t = cellAt(r, TC),
      e = cellAt(r, QC);
    if (!e) continue;
    if (hasV(e)) {
      while (e.firstChild) e.removeChild(e.firstChild);
      e.removeAttribute('t');
    }
    if (hasV(t) && BS0 != null) e.setAttribute('s', BS0);
  } /* คอลัมน์แบบมีวันที่ถ่ายของจออื่น → ล้าง */
  const used = new Set(),
    byK = new Map();
  for (const it of items) {
    const k = it.nm + '|' + it.g;
    if (!byK.has(k)) byK.set(k, []);
    byK.get(k).push(it);
  }
  let car = 0,
    lost = 0;
  const app = [];
  for (const h of P) {
    let t = null;
    if (h.pre) t = pre.find(p => p.nm === h.nm && !used.has(p.r)) || null;
    else {
      t = (byK.get(h.nm + '|' + h.g) || []).find(z => !used.has(z.r)) || null;
      if (!t) {
        const L = items.filter(z => z.nm === h.nm && !used.has(z.r));
        if (L.length === 1) t = L[0];
      }
    }
    if (t) {
      used.add(t.r);
      set(t.r, QC, h.ph, typeof h.ph === 'number' ? PS : null);
      car++;
    } else if (h.pre) lost++;
    else app.push(h);
  }
  if (app.length) {
    const BR = rows.get(lastBar),
      bc = BR ? [...BR.getElementsByTagNameNS(NS, 'c')] : [],
      ne = cellAt(lastIt || lastR, LC),
      nmSt = ne ? ne.getAttribute('s') : null,
      ser = d => Math.round(d / 864e5) + 25569;
    const bar = (r, d) => {
      for (const c of bc) {
        const C = c.getAttribute('r').match(/^[A-Z]+/)[0];
        set(r, C, NCs.includes(C) ? ser(d) : '', c.getAttribute('s'));
      }
    };
    let R = lastR + 1;
    for (const d of [...new Set(app.map(h => h.g))].sort((a, b) => a - b)) {
      bar(R++, d);
      for (const h of app.filter(z => z.g === d)) {
        set(R, LC, h.nm, nmSt);
        set(R, QC, h.ph, typeof h.ph === 'number' ? PS : null);
        R++;
      }
    }
    if (lastBar >= lastIt) {
      const x = barV(lastBar);
      if (x != null) bar(R++, +s2d(x));
    } /* แถบรอวันถัดไปท้ายตาราง (แบบเดิมของชีต) */
    for (const d of [...doc.getElementsByTagNameNS(NS, 'dimension')]) d.parentNode.removeChild(d);
  }
  return { car, app: app.length, lost };
}
async function colWb(buf, o) {
  const out = { buf, added: [], removed: [], notes: [], emptied: [] },
    adds = o.adds || [],
    dels = o.dels || [];
  if (!adds.length && !dels.length) return out;
  const zip = await JSZip.loadAsync(buf),
    P = new DOMParser(),
    S = new XMLSerializer(),
    ser = d =>
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + S.serializeToString(d.documentElement);
  const wx = P.parseFromString(await zip.file('xl/workbook.xml').async('string'), 'application/xml'),
    rels = P.parseFromString(await zip.file('xl/_rels/workbook.xml.rels').async('string'), 'application/xml'),
    rid = {};
  for (const r of rels.getElementsByTagName('Relationship'))
    rid[r.getAttribute('Id')] = r.getAttribute('Target');
  const SH = [...wx.getElementsByTagNameNS(NS, 'sheet')],
    pathOf = e => {
      const t = rid[e.getAttributeNS(RNS, 'id')];
      return t ? (t.startsWith('/') ? t.slice(1) : 'xl/' + t) : null;
    };
  const wb = XLSX.read(buf, { type: 'array', cellFormula: true }),
    shifts = [],
    bad = (x, a, w) =>
      out.notes.push([x.sn, x.code + ' — ' + (a ? 'เพิ่มให้ไม่ได้' : 'เอาออกไม่ได้') + ': ' + w]);
  for (const sn of [...new Set([...adds, ...dels].map(x => x.sn))]) {
    const e = SH.find(x => x.getAttribute('name') === sn),
      p = e && pathOf(e),
      ws = wb.Sheets[sn],
      myA = adds.filter(x => x.sn === sn),
      myD = dels.filter(x => x.sn === sn),
      kind = xKindOf(sn) || (ws && isColLayout(ws) ? 'COL' : ''); /* 5.5.10 */
    if (!p || !ws || !zip.file(p) || !kind) {
      myA.forEach(x => bad(x, 1, 'ไม่พบชีต Bangkok Jams / Metro LED'));
      myD.forEach(x => bad(x, 0, 'ไม่พบชีต Bangkok Jams / Metro LED'));
      continue;
    }
    let { cols, codes } = kind === 'COL' ? colCodesOf(ws) : xColsOf(ws, kind, avCols(ws));
    if (!cols.length) {
      myA.forEach(x => bad(x, 1, 'ชีตนี้ไม่มีจอให้ใช้เป็นแบบ ใส่เองในใบเช็ค'));
      myD.forEach(x => bad(x, 0, 'ไม่พบจอในชีตนี้'));
      continue;
    }
    const pr = avRowOf(ws),
      cr = pr + 1,
      HR = Math.max(cr + 3, Math.min(30, blankHr(ws) || 21)),
      nc = cols[0] - 1,
      c0 = cols[0];
    let filled = false;
    for (let r = HR + 1; r <= HR + 800 && !filled; r++) {
      const t = cl((ws[n2col(nc) + r] || {}).v);
      if (t && /[A-Za-z0-9\u0E00-\u0E7F]/.test(t) && !FIXR.test(t) && !/^#/.test(t)) filled = true;
    } /* “.” ที่ทีมใส่กันแถวว่าง ไม่นับเป็นหนัง */
    if (filled && !o.filled) {
      myA.forEach(x => bad(x, 1, 'ชีตนี้เติมไปแล้ว (เพิ่มได้เฉพาะใบเปล่า) ใส่เองในใบเช็ค'));
      myD.forEach(x => bad(x, 0, 'ชีตนี้เติมไปแล้ว (ย้ายได้เฉพาะใบเปล่า) เอาออกเองในใบเช็ค'));
      continue;
    } /* 5.5.28: o.filled = ย้ายจอก่อนเติม (ย้ายทั้งคอลัมน์พร้อมวันที่ถ่าย) */
    const doc = P.parseFromString(await zip.file(p).async('string'), 'application/xml');
    let ch = false;
    arrangeWb.unshare(
      doc,
    ); /* 5.5.11: สูตรใช้ร่วม (shared) ถ้าคัดลอก / ลบคอลัมน์ทั้งแบบนั้น Excel ต้องซ่อมไฟล์ */
    const myAdded = [],
      T0 =
        cols[
          cols.length - 1
        ]; /* 5.5.7: เพิ่มก่อน (ใช้จอเดิมเป็นแบบ) แล้วค่อยเอาออก • 5.6.8: T0 = จอเดิมในชีต ใช้ดูรูปแบบรหัส / แถวสถานที่ (ws อ่านไว้ก่อนเพิ่ม จอที่เพิ่งเพิ่มไม่มีใน ws) */
    const nOf = a => +((String(sdbK(a.code)).match(/-(\d+)$/) || [])[1] || 1e9);
    for (const A of [...myA].sort((a, b) => nOf(a) - nOf(b))) {
      if (codes.some(c => sdbK(c) === sdbK(A.code))) continue;
      if (!cols.length) {
        bad(A, 1, 'ชีตนี้ไม่มีจอให้ใช้เป็นแบบ ใส่เองในใบเช็ค');
        continue;
      }
      const T = cols[cols.length - 1],
        q = T + 1,
        sd = doc.getElementsByTagNameNS(NS, 'sheetData')[0],
        used =
          [...sd.getElementsByTagNameNS(NS, 'c')].some(
            c => col2n(c.getAttribute('r').match(/[A-Z]+/)[0]) === q && c.childNodes.length,
          ) ||
          [...doc.getElementsByTagNameNS(NS, 'mergeCell')].some(m => {
            const g = rgP(m.getAttribute('ref'));
            return g && g.c1 <= q && q <= g.c2;
          });
      if (used) {
        const fn = n => (n >= q ? n + 1 : n);
        xColOp(doc, fn, g => {
          const h = { ...g };
          if (h.c1 >= q) {
            h.c1++;
            h.c2++;
          } else if (h.c2 >= q) h.c2++;
          return h;
        });
        xCols(doc, { ins: q, tpl: T });
        shifts.push([sn, fn]);
      } else xCols(doc, { set: q, tpl: T });
      xCopyCol(doc, T, q, HR, c0);
      const rows = new Map([...sd.getElementsByTagNameNS(NS, 'row')].map(r => [+r.getAttribute('r'), r])),
        row = r => {
          if (rows.has(r)) return rows.get(r);
          const el = doc.createElementNS(NS, 'row');
          el.setAttribute('r', r);
          sd.insertBefore(
            el,
            [...rows.keys()]
              .sort((a, b) => a - b)
              .map(k => rows.get(k))
              .find(x => +x.getAttribute('r') > r) || null,
          );
          rows.set(r, el);
          return el;
        };
      const tv = ws[n2col(T0) + cr] || {},
        tt = cl(tv.v),
        num = /^\d+$/.test(tt),
        nn = (String(sdbK(A.code)).match(/-(\d+)$/) || [])[1] || '';
      let lr = cr + 1;
      for (let r = cr + 1; r <= cr + 5; r++) {
        const y = ws[n2col(T0) + r];
        if (y && !y.f && cl(y.v)) {
          lr = r;
          break;
        }
      } /* แถวสถานที่ของแบบ */
      xTxt(
        doc,
        row(cr),
        n2col(q) + cr,
        num && nn ? (tv.t === 'n' ? nn : nn.padStart(tt.length, '0')) : A.code,
        num && nn && tv.t === 'n',
      );
      xTxt(doc, row(lr), n2col(q) + lr, A.loc || '');
      for (let r = cr + 1; r <= cr + 5; r++)
        if (r !== lr && rows.has(r)) {
          const c = [...rows.get(r).getElementsByTagNameNS(NS, 'c')].find(
            x => x.getAttribute('r') === n2col(q) + r,
          );
          if (c) {
            while (c.firstChild) c.removeChild(c.firstChild);
            c.removeAttribute('t');
          }
        }
      const hx = A.hx && A.hist && A.hist.length ? xHist(doc, ws, rows, row, cols, T, q, A.hist) : {};
      cols.push(q);
      codes.push(A.code);
      myAdded.push({ sheet: sn, code: A.code, n: q, pr, ...hx });
      ch = true;
    }
    for (const D of myD) {
      const i = codes.findIndex(c => sdbK(c) === sdbK(D.code));
      if (i < 0) continue;
      if (cols.length === 1 && !o.empty) {
        bad(D, 0, 'เป็นจอเดียวในชีตนี้ เอาออกเองในใบเช็ค');
        continue;
      }
      const c = cols[i],
        fn = n => (n === c ? null : n > c ? n - 1 : n);
      xColOp(doc, fn, g => {
        if (g.c1 === c && g.c2 === c) return null;
        const h = { ...g };
        if (h.c1 > c) {
          h.c1--;
          h.c2--;
        } else if (h.c2 >= c) h.c2--;
        return h;
      });
      xCols(doc, { del: c });
      shifts.push([sn, fn]);
      for (const z of myAdded) if (z.n > c) z.n--;
      cols.splice(i, 1);
      codes.splice(i, 1);
      cols = cols.map(x => (x > c ? x - 1 : x));
      out.removed.push({ sheet: sn, code: D.code });
      ch = true;
    }
    if (myD.length && !cols.length) out.emptied.push(sn);
    for (const z of myAdded)
      out.added.push({
        sheet: z.sheet,
        code: z.code,
        col: n2col(z.n),
        pr: z.pr,
        car: z.car,
        app: z.app,
        lost: z.lost,
      });
    if (ch) zip.file(p, ser(doc), { createFolders: false });
    if (ch && shifts.some(s => s[0] === sn)) {
      const rp = p.replace(/worksheets\/([^/]+)$/, 'worksheets/_rels/$1.rels'),
        rf = zip.file(rp); /* ปุ่มบนชีต (รูปวาด) เลื่อนตามคอลัมน์ */
      if (rf) {
        const rx = await rf.async('string');
        for (const m of rx.matchAll(/Target="([^"]*drawings\/drawing\d+\.xml)"/g)) {
          const dp = ('xl/' + m[1].replace(/^\.\.\//, '')).replace('xl/xl/', 'xl/'),
            df = zip.file(dp);
          if (!df) continue;
          const dd = P.parseFromString(await df.async('string'), 'application/xml');
          for (const [s2, fn] of shifts.filter(s => s[0] === sn))
            for (const c of [...dd.getElementsByTagNameNS(XDR, 'col')]) {
              const o2 = +c.textContent + 1,
                n = fn(o2);
              c.textContent = String(Math.max(0, (n == null ? o2 : n) - 1));
            }
          zip.file(dp, ser(dd), { createFolders: false });
        }
      }
    }
  }
  if (shifts.length) {
    for (const e of SH) {
      const p = pathOf(e),
        f = p && zip.file(p);
      if (!f) continue;
      const x = await f.async('string');
      if (!shifts.some(([sn]) => x.includes(String(sn).replace(/&/g, '&amp;')))) continue;
      const d = P.parseFromString(x, 'application/xml');
      let ch = false;
      for (const fe of [...d.getElementsByTagNameNS(NS, 'f')]) {
        let t = fe.textContent;
        if (!t) continue;
        for (const [sn, fn] of shifts) t = xShiftX(t, sn, fn);
        if (t !== fe.textContent) {
          fe.textContent = t;
          ch = true;
        }
      }
      if (ch) zip.file(p, ser(d), { createFolders: false });
    }
  }
  if (out.added.length || out.removed.length) {
    let cp = wx.getElementsByTagNameNS(NS, 'calcPr')[0];
    if (!cp) {
      cp = wx.createElementNS(NS, 'calcPr');
      wx.documentElement.appendChild(cp);
    }
    cp.setAttribute('fullCalcOnLoad', '1');
    zip.file('xl/workbook.xml', ser(wx), { createFolders: false });
    out.buf = u8buf(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
  }
  return out;
}
/* ===== 5.5.9: ใบเช็คไม่มีชีตของแพคที่ต้องใส่จอ → สร้างชีตใหม่โดยคัดลอกชีตแบบเดียวกันในไฟล์เดียวกัน (สีเส้น / สูตร / หัวตารางเหมือนใบนั้น) ===== */
const PKGS = new Set(['40Blue', '40Red', '80Blue', '80Red', 'CITY', 'Spare']);
const shUniq = (want, names) => {
  const ex = new Set((names || []).map(n => String(n).toLowerCase()));
  let nm = want,
    i = 2;
  while (ex.has(nm.toLowerCase())) nm = want + ' (' + i++ + ')';
  return nm;
};
/* ชื่อชีตแพคใหม่ตามแบบชื่อในไฟล์นั้น (PBTV 80 Blue → PBTV 40 Red • PBTV80 BLUE → PBTV40 RED) */
const blkNameFor = (m, names) => {
  const N = names || [],
    sib = N.find(n => /40|80/.test(n) && mediaOf(n)),
    st = N.some(n => /_/.test(n)) ? 'u' : N.some(n => /^PBTV ?\d\d ?[A-Z][a-z]/.test(n)) ? 't' : 'c';
  if (m === 'CITY')
    return st === 'u' ? 'City_TV' : 'City TV'; /* 5.5.51: ชื่อแพคใหม่ (เดิม CITY TV 25 / The City 25) */
  if (m === 'Spare') return st === 't' ? 'PBTV BKK Spare' : 'Spare';
  if (sib)
    return sib.replace(/40|80/, m.slice(0, 2)).replace(/blue|red/i, w => {
      const t = m.slice(2);
      return w === w.toUpperCase()
        ? t.toUpperCase()
        : w[0] === w[0].toUpperCase()
          ? t[0].toUpperCase() + t.slice(1).toLowerCase()
          : t.toLowerCase();
    });
  return 'PBTV ' + m.slice(0, 2) + ' ' + m.slice(2);
};
/* ชื่อชีต Bangkok Jams ใหม่ตามแบบชื่อชีต Bangkok Jams ที่มีอยู่ (Bangkok Jams 2 A → Bangkok Jams 1 • BANGKOK_JAM2_A → BANGKOK_JAM1) */
const xNameFor = (kind, base) => {
  if (kind === 'METRO')
    return /_/.test(base) || base === String(base).toUpperCase() ? 'LEDMETRO' : 'MetroLED';
  const m = String(base).match(/^(.*?JAMS?)([\s_]*)([12])(?:([\s_]*)([AB]))?(.*)$/i);
  if (!m) return kind === 'BKJ1' ? 'Bangkok Jams 1' : 'Bangkok Jams 2 ' + kind.slice(4);
  const s2 = m[4] != null ? m[4] : /_/.test(base) ? '_' : /\s/.test(base) ? ' ' : '';
  return m[1] + m[2] + (kind === 'BKJ1' ? '1' : '2' + s2 + kind.slice(4)) + m[6];
};
const blkBase = (S, m) => {
  const L = (S || []).filter(z => z.media && PKGS.has(z.media) && (z.codes || []).length);
  return (
    (
      L.find(z => z.media.slice(0, 2) === String(m).slice(0, 2)) ||
      L.find(z => /^(40|80)/.test(z.media)) ||
      L[0] ||
      {}
    ).sn || ''
  );
};
const xBase = (X, kind) => {
  if (!/^(BKJ|METRO)/.test(kind || '')) return '';
  const L = (X || []).filter(z => (z.codes || []).length && z.kind.startsWith('BKJ'));
  return (L[0] || {}).sn || '';
}; /* 5.6.8: Metro LED ที่ไม่มีชีต → สร้างจากชีต Bangkok Jam */
/* 5.6.8: ลบชีตออกจากไฟล์ (ชีตที่ไม่เหลือจอแล้ว) แทนการซ่อน — เอาชีต + ไฟล์ปุ่ม / รูป / ภาพวาดที่ผูกกับชีตนั้นออก ปรับชื่อที่ตั้งไว้ (definedName) และแท็บที่เลือก
   ไม่ลบเมื่อ: เป็นชีตสุดท้ายที่มองเห็น • มีสูตรในชีตอื่นหรือชื่อที่ตั้งไว้อ้างชีตนี้ • คืน {buf, del:[ชื่อ], keep:[{sn, why}]} */
async function delSheets(buf, names) {
  const out = { buf, del: [], keep: [] };
  if (!(names || []).length) return out;
  const zip = await JSZip.loadAsync(buf),
    P = new DOMParser(),
    S = new XMLSerializer(),
    ser = d =>
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + S.serializeToString(d.documentElement);
  const wx = P.parseFromString(await zip.file('xl/workbook.xml').async('string'), 'application/xml'),
    relsX = P.parseFromString(
      await zip.file('xl/_rels/workbook.xml.rels').async('string'),
      'application/xml',
    ),
    ctf = zip.file('[Content_Types].xml'),
    ct = ctf ? P.parseFromString(await ctf.async('string'), 'application/xml') : null;
  const abs = (from, t) => {
      if (!t) return '';
      if (t.startsWith('/')) return t.slice(1);
      const a = from.split('/');
      a.pop();
      for (const q of t.split('/')) {
        if (q === '..') a.pop();
        else if (q && q !== '.') a.push(q);
      }
      return a.join('/');
    },
    relOf = p => p.replace(/([^/]+)$/, '_rels/$1.rels');
  const relsOf = async p => {
    const f = zip.file(relOf(p));
    if (!f) return [];
    const x = P.parseFromString(await f.async('string'), 'application/xml');
    return [...x.getElementsByTagName('Relationship')]
      .filter(r => r.getAttribute('TargetMode') !== 'External')
      .map(r => abs(p, r.getAttribute('Target')));
  };
  const esc = t => t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'),
    refRe = n =>
      new RegExp("(^|[^A-Za-z0-9_.'])(?:'" + esc(n.replace(/'/g, "''")) + "'|" + esc(n) + ')!', 'i');
  let ch = false;
  for (const name of names) {
    const SH = [...wx.getElementsByTagNameNS(NS, 'sheet')],
      e = SH.find(x => x.getAttribute('name') === name);
    if (!e) {
      out.keep.push({ sn: name, why: 'ไม่พบชีต' });
      continue;
    }
    if (!SH.some(x => x !== e && !x.getAttribute('state'))) {
      out.keep.push({ sn: name, why: 'เป็นชีตเดียวที่เหลือ' });
      continue;
    }
    const rid = e.getAttributeNS(RNS, 'id'),
      rl = [...relsX.getElementsByTagName('Relationship')].find(r => r.getAttribute('Id') === rid),
      sp = rl ? abs('xl/workbook.xml', rl.getAttribute('Target')) : '';
    const re = refRe(name);
    let used = '';
    for (const dn of wx.getElementsByTagNameNS(NS, 'definedName'))
      if (re.test(' ' + dn.textContent) && dn.getAttribute('localSheetId') !== String(SH.indexOf(e)))
        used = 'ชื่อที่ตั้งไว้ ' + dn.getAttribute('name');
    if (!used)
      for (const x of SH) {
        if (x === e) continue;
        const r2 = [...relsX.getElementsByTagName('Relationship')].find(
            r => r.getAttribute('Id') === x.getAttributeNS(RNS, 'id'),
          ),
          p2 = r2 && abs('xl/workbook.xml', r2.getAttribute('Target')),
          f2 = p2 && zip.file(p2);
        if (!f2) continue;
        const t = await f2.async('string');
        for (const m of t.matchAll(/<f\b[^>]*>([^<]*)<\/f>/g))
          if (re.test(' ' + m[1].replace(/&amp;/g, '&').replace(/&apos;/g, "'"))) {
            used = 'สูตรในชีต ' + x.getAttribute('name');
            break;
          }
        if (used) break;
      }
    if (used) {
      out.keep.push({ sn: name, why: 'มี' + used + 'อ้างชีตนี้' });
      continue;
    }
    const ix = SH.indexOf(e);
    /* ส่วนที่ผูกกับชีตนี้ (ปุ่ม / ภาพวาด / รูป / ตั้งค่าพิมพ์ …) */ const mine = new Set(),
      q = sp ? [sp] : [];
    while (q.length) {
      const p = q.shift();
      if (mine.has(p)) continue;
      mine.add(p);
      for (const t of await relsOf(p)) if (!mine.has(t)) q.push(t);
    }
    e.parentNode.removeChild(e);
    if (rl) rl.parentNode.removeChild(rl);
    for (const dn of [...wx.getElementsByTagNameNS(NS, 'definedName')]) {
      const l = dn.getAttribute('localSheetId');
      if (l == null) continue;
      if (+l === ix) dn.parentNode.removeChild(dn);
      else if (+l > ix) dn.setAttribute('localSheetId', String(+l - 1));
    }
    {
      const dns = wx.getElementsByTagNameNS(NS, 'definedNames')[0];
      if (dns && !dns.getElementsByTagNameNS(NS, 'definedName').length) dns.parentNode.removeChild(dns);
    }
    const SH2 = [...wx.getElementsByTagNameNS(NS, 'sheet')],
      vis = i => SH2[i] && !SH2[i].getAttribute('state');
    for (const v of wx.getElementsByTagNameNS(NS, 'workbookView')) {
      for (const a of ['activeTab', 'firstSheet']) {
        const x = v.getAttribute(a);
        if (x != null && +x > ix) v.setAttribute(a, String(+x - 1));
        else if (x != null && +x === ix) v.setAttribute(a, String(Math.min(ix, SH2.length - 1)));
      }
      let at = +(v.getAttribute('activeTab') || 0);
      if (!vis(at)) {
        at = SH2.findIndex((z, i) => vis(i));
        if (at >= 0) v.setAttribute('activeTab', String(at));
      }
    }
    /* ส่วนที่ผูกกับชีตนี้ และไม่มีส่วนอื่นใช้ร่วม → เอาออก */
    const keepRef = new Set();
    for (const r of relsX.getElementsByTagName('Relationship'))
      if (r.getAttribute('TargetMode') !== 'External')
        keepRef.add(abs('xl/workbook.xml', r.getAttribute('Target')));
    for (const k of Object.keys(zip.files)) {
      if (!/\.rels$/.test(k) || k === 'xl/_rels/workbook.xml.rels') continue;
      const src = k.replace(/_rels\/([^/]+)\.rels$/, '$1');
      if (mine.has(src)) continue;
      for (const t of await relsOf(src)) keepRef.add(t);
    }
    for (const p of mine) {
      if (keepRef.has(p)) continue;
      delete zip.files[p];
      delete zip.files[relOf(p)];
      if (ct)
        for (const o of [...ct.getElementsByTagName('Override')])
          if (o.getAttribute('PartName') === '/' + p) o.parentNode.removeChild(o);
    }
    out.del.push(name);
    ch = true;
  }
  if (!ch) return out;
  if (zip.file('xl/calcChain.xml')) {
    zip.remove('xl/calcChain.xml');
    for (const r of [...relsX.getElementsByTagName('Relationship')])
      if (/calcChain$/i.test(r.getAttribute('Type') || '')) r.parentNode.removeChild(r);
    if (ct)
      for (const o of [...ct.getElementsByTagName('Override')])
        if (o.getAttribute('PartName') === '/xl/calcChain.xml') o.parentNode.removeChild(o);
  }
  {
    const ap = zip.file('docProps/app.xml');
    if (ap)
      try {
        const d = P.parseFromString(await ap.async('string'), 'application/xml');
        if (!d.getElementsByTagName('parsererror').length) {
          const L = n => [...d.getElementsByTagName('*')].filter(e => e.localName === n);
          const tp = L('TitlesOfParts')[0],
            vec = tp && [...tp.getElementsByTagName('*')].find(e => e.localName === 'vector');
          if (vec) {
            for (const n of out.del) {
              const it = [...vec.children].find(e => e.textContent === n);
              if (it) vec.removeChild(it);
            }
            vec.setAttribute('size', String(vec.children.length));
          }
          const hp = L('HeadingPairs')[0],
            hv = hp && [...hp.getElementsByTagName('*')].find(e => e.localName === 'vector');
          if (hv) {
            const V = [...hv.children];
            for (let i = 0; i + 1 < V.length; i++)
              if (/^(Worksheets|แผ่นงาน|ワークシート)$/.test(V[i].textContent.trim())) {
                const i4 = [...V[i + 1].getElementsByTagName('*')].find(e => e.localName === 'i4');
                if (i4) i4.textContent = String(Math.max(0, +i4.textContent - out.del.length));
              }
          }
          zip.file('docProps/app.xml', ser(d), { createFolders: false });
        }
      } catch (_) {}
  } /* รายชื่อชีตในคุณสมบัติไฟล์ (ไม่จำเป็นต่อการเปิด แต่ให้ตรง) */
  zip.file('xl/workbook.xml', ser(wx), { createFolders: false });
  zip.file('xl/_rels/workbook.xml.rels', ser(relsX), { createFolders: false });
  if (ct) zip.file('[Content_Types].xml', ser(ct), { createFolders: false });
  for (const k of Object.keys(zip.files)) if (zip.files[k].dir) delete zip.files[k];
  out.buf = u8buf(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
  return out;
}
/* 5.6.8: ชีตว่างจริงไหม — ไม่มีรหัสจอ (แถว 10–11) และไม่มีชื่อหนังตั้งแต่แถว 21 ลงไป (แถว # ที่ทีมใส่ทุกเดือนไม่นับ) */
function shEmpty(buf, sn) {
  let ws = null;
  try {
    ws = XLSX.read(buf, { type: 'array', sheets: [sn] }).Sheets[sn];
  } catch (_) {
    return false;
  }
  if (!ws) return false;
  const kind = xKindOf(sn);
  if (kind) {
    let c = [];
    try {
      c = xColsOf(ws, kind, avCols(ws)).codes;
    } catch (_) {
      c = [];
    }
    if (c.length) return false;
  }
  let wm = 4;
  for (const k in ws) {
    const m = k.match(/^([A-Z]+)(\d+)$/);
    if (m && +m[2] >= 6 && +m[2] <= 10 && cl((ws[k] || {}).v)) wm = Math.max(wm, col2n(m[1]));
  } /* ความกว้างตาราง (ช่องที่มาโครเขียนไว้ไกล ๆ เช่น “Folder Already avilable” ไม่นับ) */
  for (const k in ws) {
    if (k[0] === '!') continue;
    const m = k.match(/^([A-Z]+)(\d+)$/);
    if (!m || col2n(m[1]) > wm + 3) continue;
    const r = +m[2],
      v = cl((ws[k] || {}).v);
    if (!v) continue;
    if (!kind && (r === 10 || r === 11) && codeOf(v)) return false;
    if (
      r >= 21 &&
      /[A-Za-z0-9\u0E00-\u0E7F]/.test(v) &&
      typeof ws[k].v === 'string' &&
      !FIXR.test(v) &&
      !/^#/.test(v)
    )
      return false;
  }
  return true;
}
/* 5.6.8: ชีตที่ไม่เหลือจอหลังย้าย / เอาจอออก → ลบชีต (ลบไม่ได้ → ซ่อนแบบเดิม) */
async function dropEmpty(buf, emptied) {
  const o = { buf, del: [], hid: [], keep: [] };
  if (!(emptied || []).length) return o;
  let D = null;
  try {
    D = await delSheets(buf, emptied);
  } catch (_) {
    D = null;
  }
  if (D) {
    o.buf = D.buf;
    o.del = D.del;
    o.keep = D.keep;
  }
  const rest = emptied.filter(n => !o.del.includes(n));
  if (rest.length)
    try {
      const P = await wbPost(o.buf, { hide: rest, fixAll: false, tidy: false });
      o.buf = P.buf;
      o.hid = P.hid;
    } catch (_) {}
  return o;
}
/* 5.6.8: ใบไม่มีชีต Metro LED → คัดลอกชีต Bangkok Jam (โครงเดียวกัน: % แถว 9 • รหัสแถว 10 • สถานที่แถว 11 • รายชื่อหนังคอลัมน์ D)
   แล้วทำเป็นชีต Metro: ป้ายหัว → METRO LED • แถวคงที่เหนือแถบแรก → #Traffic MTP / #PLACE MTP / #ETA MTP / #EDA • ล้างหนังใต้แถบแรก (จอใหม่ เติมครั้งถัดไปลงตั้งแต่ต้นรอบ) */
function cloneMetro(d, ws0) {
  const W = d.documentElement,
    sd = W.getElementsByTagNameNS(NS, 'sheetData')[0];
  if (!sd) return false;
  let r0 = 0;
  for (let r = 14; r <= 80 && !r0; r++) {
    const x = ws0['C' + r];
    if (x && DSER(x.v)) r0 = r;
  }
  if (!r0) return false; /* ไม่รู้แถบแรก → ไม่สร้าง */
  const rn = e => +e.getAttribute('r'),
    cn = c => (c.getAttribute('r') || '').replace(/\d+$/, ''),
    rows = () => [...sd.children].filter(e => e.localName === 'row');
  const setT = (c, t) => {
    while (c.firstChild) c.removeChild(c.firstChild);
    c.removeAttribute('t');
    if (t == null) return;
    c.setAttribute('t', 'inlineStr');
    const is = d.createElementNS(NS, 'is'),
      te = d.createElementNS(NS, 't');
    te.textContent = t;
    is.appendChild(te);
    c.appendChild(is);
  };
  const cell = k => [...W.getElementsByTagNameNS(NS, 'c')].find(e => e.getAttribute('r') === k);
  for (const k in ws0) {
    const m = k.match(/^([A-Z]+)(\d+)$/);
    if (!m || +m[2] > 20) continue;
    if (/BANGKOK\s*JAMS?/i.test(cl((ws0[k] || {}).v))) {
      const c = cell(k);
      if (c) setT(c, 'METRO LED');
    }
  }
  const fx = [];
  let lc = '';
  for (let r = r0 - 1; r >= Math.max(15, r0 - 10); r--) {
    let hit = '';
    for (const k in ws0) {
      const m = k.match(/^([A-Z]+)(\d+)$/);
      if (m && +m[2] === r && FIXR.test(cl((ws0[k] || {}).v))) hit = m[1];
    }
    if (!hit) break;
    fx.unshift(r);
    lc = hit;
  }
  for (const e of rows()) if (rn(e) > r0) sd.removeChild(e);
  const LB = ['#Traffic MTP', '#PLACE MTP', '#ETA MTP', '#EDA'],
    top = fx.length ? fx[0] : r0,
    dl = fx.length ? LB.length - fx.length : 0;
  lc = lc || 'D';
  if (dl > 0) {
    const br = rows().find(e => rn(e) === r0),
      last = rows().find(e => rn(e) === r0 - 1);
    if (br) {
      br.setAttribute('r', r0 + dl);
      for (const c of br.children) if (c.getAttribute('r')) c.setAttribute('r', cn(c) + (r0 + dl));
    }
    for (let i = 0; i < dl; i++)
      if (last) {
        const nr = last.cloneNode(true),
          R = r0 + i;
        nr.setAttribute('r', R);
        for (const c of nr.children)
          if (c.getAttribute('r')) {
            c.setAttribute('r', cn(c) + R);
            setT(c, null);
          }
        sd.insertBefore(nr, br || null);
      }
    for (const mc of [...W.getElementsByTagNameNS(NS, 'mergeCell')]) {
      const g = rgP(mc.getAttribute('ref'));
      if (g && g.r1 >= r0) mc.setAttribute('ref', rgS({ ...g, r1: g.r1 + dl, r2: g.r2 + dl }));
    }
  }
  for (const e of rows()) {
    const r = rn(e);
    if (r < top || r >= r0 + Math.max(0, dl)) continue;
    const i = r - top;
    for (const c of e.children) {
      if (!c.getAttribute('r') || c.getElementsByTagNameNS(NS, 'f').length) continue;
      setT(c, cn(c) === lc && i < LB.length ? LB[i] : null);
    }
    if (i < LB.length && ![...e.children].some(c => cn(c) === lc)) {
      const c = d.createElementNS(NS, 'c');
      c.setAttribute('r', lc + r);
      setT(c, LB[i]);
      e.insertBefore(c, [...e.children].find(z => col2n(cn(z)) > col2n(lc)) || null);
    }
  }
  for (const mc of [...W.getElementsByTagNameNS(NS, 'mergeCell')]) {
    const g = rgP(mc.getAttribute('ref'));
    if (g && g.r1 > r0 + Math.max(0, dl)) mc.parentNode.removeChild(mc);
  }
  {
    const M = W.getElementsByTagNameNS(NS, 'mergeCells')[0];
    if (M) {
      const n = M.getElementsByTagNameNS(NS, 'mergeCell').length;
      if (n) M.setAttribute('count', n);
      else M.parentNode.removeChild(M);
    }
  }
  for (const e of [...W.getElementsByTagNameNS(NS, 'dimension')]) e.parentNode.removeChild(e);
  return true;
}
/* คัดลอกชีต base เป็นชีตใหม่ name (ต่อจาก base) — ไม่เอาปุ่ม / รูป / มาโครของชีตเดิม • lab = เปลี่ยนป้ายที่เขียนชื่อชีตเดิมเป็นชื่อใหม่ */
async function cloneSheet(buf, base, name, lab, op) {
  const zip = await JSZip.loadAsync(buf),
    P = new DOMParser(),
    S = new XMLSerializer(),
    ser = d =>
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + S.serializeToString(d.documentElement);
  const wx = P.parseFromString(await zip.file('xl/workbook.xml').async('string'), 'application/xml'),
    relsX = P.parseFromString(
      await zip.file('xl/_rels/workbook.xml.rels').async('string'),
      'application/xml',
    ),
    ct = P.parseFromString(await zip.file('[Content_Types].xml').async('string'), 'application/xml'),
    rid = {};
  for (const r of relsX.getElementsByTagName('Relationship'))
    rid[r.getAttribute('Id')] = r.getAttribute('Target');
  const SH = [...wx.getElementsByTagNameNS(NS, 'sheet')],
    be = SH.find(e => e.getAttribute('name') === base);
  if (!be || SH.some(e => e.getAttribute('name').toLowerCase() === String(name).toLowerCase())) return null;
  const t = rid[be.getAttributeNS(RNS, 'id')],
    bp = t && (t.startsWith('/') ? t.slice(1) : 'xl/' + t);
  if (!bp || !zip.file(bp)) return null;
  let n = 1;
  for (const k of Object.keys(zip.files)) {
    const m = k.match(/^xl\/worksheets\/sheet(\d+)\.xml$/);
    if (m) n = Math.max(n, +m[1] + 1);
  }
  const np = 'xl/worksheets/sheet' + n + '.xml';
  const d = P.parseFromString(await zip.file(bp).async('string'), 'application/xml'),
    W = d.documentElement,
    kill = ln => {
      for (const e of [...W.getElementsByTagNameNS(NS, ln)]) if (e.parentNode) e.parentNode.removeChild(e);
    };
  for (const ln of [
    'legacyDrawing',
    'legacyDrawingHF',
    'controls',
    'picture',
    'oleObjects',
    'drawing',
    'tableParts',
    'hyperlinks',
  ])
    kill(ln);
  for (const e of [...W.children]) if (e.localName === 'AlternateContent') W.removeChild(e);
  const sp = W.getElementsByTagNameNS(NS, 'sheetPr')[0];
  if (sp) sp.removeAttribute('codeName');
  for (const e of [...W.getElementsByTagName('*')])
    if (e.hasAttributeNS(RNS, 'id')) e.removeAttributeNS(RNS, 'id');
  for (const sv of W.getElementsByTagNameNS(NS, 'sheetView')) sv.removeAttribute('tabSelected');
  if (lab) {
    const ws = XLSX.read(buf, { type: 'array', sheets: [base] }).Sheets[base] || {},
      bm = mediaOf(base);
    for (const k in ws) {
      if (k[0] === '!') continue;
      const m = k.match(/^([A-Z]+)(\d+)$/);
      if (!m || +m[2] > 15) continue;
      const v = cl((ws[k] || {}).v);
      if (lab === 'x' ? nrm(v) === nrm(base) : !!bm && v.length <= 24 && mediaOf(v) === bm) {
        /* ป้ายชื่อชีต / ป้ายแพคของชีตเดิม → ชื่อชีตใหม่ */ const c = [
          ...W.getElementsByTagNameNS(NS, 'c'),
        ].find(e => e.getAttribute('r') === k);
        if (c) {
          while (c.firstChild) c.removeChild(c.firstChild);
          c.setAttribute('t', 'inlineStr');
          const is = d.createElementNS(NS, 'is'),
            te = d.createElementNS(NS, 't');
          te.textContent = name;
          is.appendChild(te);
          c.appendChild(is);
        }
      }
    }
  }
  if (op && op.metro && !cloneMetro(d, XLSX.read(buf, { type: 'array', sheets: [base] }).Sheets[base] || {}))
    return null; /* 5.6.8 */
  zip.file(np, ser(d));
  let ri = 1;
  const ids = new Set([...relsX.getElementsByTagName('Relationship')].map(r => r.getAttribute('Id')));
  while (ids.has('rId' + ri)) ri++;
  const rel = relsX.createElementNS(relsX.documentElement.namespaceURI, 'Relationship');
  rel.setAttribute('Id', 'rId' + ri);
  rel.setAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet');
  rel.setAttribute('Target', 'worksheets/sheet' + n + '.xml');
  relsX.documentElement.appendChild(rel);
  const bo = [...ct.getElementsByTagName('Override')].find(o => o.getAttribute('PartName') === '/' + bp),
    ov = ct.createElementNS(ct.documentElement.namespaceURI, 'Override');
  ov.setAttribute('PartName', '/' + np);
  ov.setAttribute(
    'ContentType',
    bo
      ? bo.getAttribute('ContentType')
      : 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
  );
  ct.documentElement.appendChild(ov);
  const ix = SH.indexOf(be) + 1,
    se = wx.createElementNS(NS, 'sheet');
  se.setAttribute('name', name);
  se.setAttribute('sheetId', String(Math.max(0, ...SH.map(e => +e.getAttribute('sheetId') || 0)) + 1));
  se.setAttributeNS(RNS, 'r:id', 'rId' + ri);
  be.parentNode.insertBefore(se, be.nextSibling);
  for (const dn of wx.getElementsByTagNameNS(NS, 'definedName')) {
    const l = dn.getAttribute('localSheetId');
    if (l != null && +l >= ix) dn.setAttribute('localSheetId', String(+l + 1));
  }
  for (const v of wx.getElementsByTagNameNS(NS, 'workbookView'))
    for (const a of ['activeTab', 'firstSheet']) {
      const x = v.getAttribute(a);
      if (x != null && +x >= ix) v.setAttribute(a, String(+x + 1));
    }
  zip.file('xl/workbook.xml', ser(wx));
  zip.file('xl/_rels/workbook.xml.rels', ser(relsX));
  zip.file('[Content_Types].xml', ser(ct));
  for (const k of Object.keys(zip.files)) if (zip.files[k].dir) delete zip.files[k]; /* 5.5.18 */
  return u8buf(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}

/* เพิ่ม / เอาออกตามฐานข้อมูล: DGT / ID → arrangeWb • Bangkok Jams / Metro LED → colWb */
async function arrX(buf, opt) {
  const mkA = (opt.adds || []).filter(a => a.mk),
    tpl = new Set(),
    made = [],
    repd = [];
  opt = { ...opt, dels: [...(opt.dels || [])] }; /* 5.5.9 */
  for (const sn of new Set(mkA.map(a => a.sn))) {
    const a = mkA.find(z => z.sn === sn),
      xk = isXk(sdbK(a.code));
    let b2 = null;
    if (a.rep) {
      if (!shEmpty(buf, a.rep)) continue;
      let D = null;
      try {
        D = await delSheets(buf, [a.rep]);
      } catch (_) {
        D = null;
      }
      if (!D || !D.del.length) continue;
      buf = D.buf;
      repd.push(a.rep);
    }
    /* 5.6.8: ชีตเดิมไม่มีจอและไม่มีหนัง → ลบ แล้วสร้างใหม่ชื่อเดิม */ try {
      b2 = await cloneSheet(
        buf,
        a.mk,
        sn,
        xk ? 'x' : 'b',
        xKindOf(sn) === 'METRO' && xKindOf(a.mk) !== 'METRO' ? { metro: 1 } : null,
      );
    } catch (_) {
      b2 = null;
    }
    if (!b2) continue;
    buf = b2;
    made.push(sn);
    const ws = XLSX.read(buf, { type: 'array', cellFormula: true, sheets: [sn] }).Sheets[sn];
    let cs = [];
    if (ws && xk) cs = xColsOf(ws, xKindOf(sn), avCols(ws)).codes;
    else if (ws)
      for (const rw of [11, 10]) {
        cs = Object.keys(ws)
          .filter(k => new RegExp('^[A-Z]+' + rw + '$').test(k))
          .map(k => codeOf(ws[k].v))
          .filter(Boolean);
        if (cs.length) break;
      }
    for (const c of cs)
      if (!(opt.adds || []).some(z => z.sn === sn && sdbK(z.code) === sdbK(c))) {
        tpl.add(sn + '|' + sdbK(c));
        opt.dels.push({ sn, code: c });
      }
  }
  const cS = new Set();
  {
    const ns = [
      ...new Set([...(opt.adds || []), ...(opt.dels || [])].filter(x => !isXk(sdbK(x.code))).map(x => x.sn)),
    ];
    if (ns.length) {
      let wb0 = null;
      try {
        wb0 = XLSX.read(buf, { type: 'array', cellFormula: true, sheets: ns });
      } catch (_) {}
      if (wb0)
        for (const sn of ns) {
          const ws = wb0.Sheets[sn];
          if (ws && isColLayout(ws)) cS.add(sn);
        }
    }
  } /* 5.5.10 */
  const ia = x => !isXk(sdbK(x.code)) && !cS.has(x.sn),
    A1 = (opt.adds || []).filter(ia),
    D1 = (opt.dels || []).filter(ia),
    A2 = (opt.adds || []).filter(x => !ia(x)),
    D2 = (opt.dels || []).filter(x => !ia(x));
  let R = { buf, added: [], removed: [], notes: [], emptied: [] };
  if (A1.length || D1.length) {
    const A = await arrangeWb(buf, new Map(), { ...opt, adds: A1, dels: D1 });
    R = {
      buf: A.buf,
      added: [...(A.added || [])],
      removed: [...(A.removed || [])],
      notes: [...(A.notes || [])],
      emptied: [...(A.emptied || [])],
    };
  }
  if (A2.length || D2.length) {
    const B = await colWb(R.buf, { adds: A2, dels: D2, empty: opt.empty, filled: !!opt.filled });
    R.buf = B.buf;
    R.added.push(...B.added);
    R.removed.push(...B.removed);
    R.notes.push(...B.notes);
    R.emptied.push(...B.emptied);
  }
  R.removed = R.removed.filter(d => !tpl.has(d.sheet + '|' + sdbK(d.code)));
  R.emptied = R.emptied.filter(x => !made.includes(x));
  R.made = made;
  R.repd = repd;
  R.notes = R.notes.filter(n => !(made.includes(n[0]) && /เอาออกไม่ได้/.test(n[1])));
  return R;
}

/* 5.5.8: งานตามที่เลือก — M แผนย้ายเต็ม • mv = ย้าย / เอาออกที่เลือก (รวมจอที่ไม่มีในฐานข้อมูลที่เลือกเอาออก) • P แผนเพิ่มเต็ม • P2 = เพิ่มที่เลือก */
function sdbOps() {
  const fs = TC.map(f => ({ name: f.name, buf: f.buf, nd: f.nd || { S: [] } })),
    A = SDA && SDA.sig === ckSig() ? SDA : null,
    PX = PICX && PICX.sig === ckSig() ? PICX : null,
    blank = !!PX && PX.res.filter(r => !r.blank).length < TC.length;
  const M = sdbMovePlan(fs, A && A.kind === 'move' ? A.no : []),
    P = sdbAddPlan(fs),
    Q = (SDQ && SDQ.sig === sdbSig() ? SDQ.r : null) || [];
  const U = Q.filter(x => x.who).flatMap(x =>
    (x.unk || []).map(r => ({
      code: r.c,
      k: sdbK(r.c),
      loc: '',
      fmt: '',
      from: x.name,
      fsn: r.sn,
      to: '',
      tsn: '',
      who: '',
      out: true,
      unk: true,
      why0: 'ไม่มีในฐานข้อมูล',
    })),
  );
  return {
    fs,
    blank,
    M,
    P,
    U,
    mv: [
      ...M.mv.filter(m => !SDX.no.has(sdbKy(m.from, m.code))),
      ...U.filter(m => SDX.rm.has(sdbKy(m.from, m.code))),
    ],
    P2: P.map(x => ({ ...x, adds: x.adds.filter(a => !SDX.no.has(sdbKy(x.name, a.code))) })),
  };
}
async function sdbApply(files, plan) {
  const done = [];
  for (const P0 of plan) {
    if (!P0.adds.length) continue;
    const f = files.find(z => z.name === P0.name);
    if (!f) continue;
    note = `กำลังเพิ่มจอในใบ ${f.name} …`;
    view();
    await new Promise(r => setTimeout(r, 30));
    let A = null,
      PF = null;
    try {
      A = await arrX(f.buf, { mk: false, sort: false, adds: P0.adds, r10: true, ins: true });
    } catch (e) {
      A = null;
    }
    const ok = (A && A.added) || [],
      bad = A
        ? A.notes.filter(n => /เพิ่มให้ไม่ได้/.test(n[1]))
        : [['', 'เพิ่มไม่ได้ (ไฟล์เสีย หรือรูปแบบไม่รองรับ)']];
    if (ok.length) {
      let b = A.buf;
      if ((A.made || []).length) ok.made = A.made;
      try {
        PF = await wbPost(A.buf, {
          add: ok.map(a => {
            const q = P0.adds.find(z => sdbK(z.code) === sdbK(a.code)) || {};
            return { ...a, name: anaName(a.code, q.loc, q.fmt, a.sheet), note: '', status: null };
          }),
        });
        b = PF.buf;
      } catch (_) {} /* 5.5.3: แถว Analysis */
      f.buf = b;
      f.nd = null;
      try {
        f.nd = sheetNeeds(f.buf, f.name);
      } catch (_) {
        f.nd = { S: [] };
      }
    }
    done.push({
      name: f.name,
      ok,
      bad,
      made: (A && A.made) || [],
      fix: (PF && PF.fix) || 0,
      fixes: (PF && PF.fixes) || [],
    });
  }
  return done;
}
/* 5.5.28: คนในฐานข้อมูลที่ยังไม่มีใบเช็ค → สร้างใบเปล่าใหม่จากใบเปล่าของคนอื่นที่มีชีตแพคตรงที่สุด
   ใส่จอของคนนี้ตามฐานข้อมูล (จอที่อยู่ในใบของคนอื่นในชุดนี้ ย้ายมา • จอที่ไม่อยู่ในใบไหน เพิ่มให้) แล้วเอาจอของใบแบบออกทั้งหมด (ชีตที่ไม่มีจอ ซ่อนไว้) */
async function sdbNewFile(w, files, blankNames) {
  const D = sdb();
  if (!D) return { err: 'ยังไม่ได้ใส่ฐานข้อมูลจอ' };
  const p = sdbP(w),
    mine = D.rows.filter(r => r.p === p);
  if (!mine.length) return { err: 'ฐานข้อมูลไม่มีจอของ' + sdbW(w) };
  const nm = sdbW(w) + '.xlsm';
  if (files.some(f => f.name.toLowerCase() === nm.toLowerCase())) return { err: 'มีใบ ' + nm + ' อยู่แล้ว' };
  const kindOf = r => {
    if (isXk(r.k)) return xKd(r.k);
    let m = mediaOf(r.pk || '');
    if (!m) {
      const q = DB.find(z => sdbK(z.c) === r.k);
      if (q) m = mediaOf(String(q.m || '')) || (/spare/i.test(q.m || '') ? 'Spare' : null);
    }
    return m || '';
  };
  const need = mine.map(kindOf).filter(Boolean),
    Q = sdbCheck(files.map(f => ({ name: f.name, codes: ndCodesX(f.nd) }))) || [];
  const cand = files
    .filter(f => blankNames.includes(f.name) && (Q.find(x => x.name === f.name) || {}).who)
    .map(f => {
      const S = (f.nd && f.nd.S) || [],
        X = (f.nd && f.nd.X) || [],
        has = k => S.some(z => z.media === k) || X.some(z => z.kind.startsWith(k));
      return { f, sc: need.filter(has).length, n: S.length + X.length };
    })
    .sort((a, b) => b.sc - a.sc || b.n - a.n);
  if (!cand.length) return { err: 'ไม่มีใบเปล่าของคนอื่นในชุดนี้ให้ใช้เป็นแบบ' };
  const dn = cand[0].f,
    nf = { name: nm, buf: u8buf(new Uint8Array(dn.buf.slice(0))), nd: null };
  try {
    nf.nd = sheetNeeds(nf.buf, nm);
  } catch (_) {
    return { err: 'อ่านใบแบบไม่ได้' };
  }
  const fs = [...files.map(f => ({ name: f.name, buf: f.buf, nd: f.nd })), nf],
    M = sdbMovePlan(fs, []),
    Q2 = sdbCheck(fs.map(f => ({ name: f.name, codes: ndCodesX(f.nd) }))) || [],
    me = Q2.find(x => x.name === nm) || { unk: [] };
  const mvIn = M.mv.filter(m => m.to === nm && !m.out),
    mvOut = [
      ...M.mv.filter(m => m.from === nm).map(m => (m.out ? m : { ...m, out: true, to: '', tsn: '' })),
      ...(me.unk || []).map(r => ({
        code: r.c,
        k: sdbK(r.c),
        loc: '',
        fmt: '',
        from: nm,
        fsn: r.sn,
        to: '',
        tsn: '',
        who: '',
        out: true,
        unk: true,
      })),
    ]; /* จอของใบแบบ (รวมจอที่ไม่มีในฐานข้อมูล) เอาออกจากใบใหม่ */
  /* ใส่จอของคนนี้ก่อน (ใช้จอของใบแบบเป็นแบบ และแถวในชีต Analysis) แล้วค่อยเอาจอของใบแบบออก */
  let R = { go: [], no: [], names: [], post: [] };
  if (mvIn.length) {
    R = await sdbMoveApply(fs, mvIn, null, {});
    if (R.err) return { err: 'สร้างไม่ได้ (' + R.err + ')' };
  }
  let done = [];
  try {
    const AP = sdbAddPlan(fs).filter(x => x.name === nm);
    if (AP.some(x => x.adds.length)) done = await sdbApply(fs, AP);
  } catch (_) {
    done = [];
  }
  if (mvOut.length) {
    const R2 = await sdbMoveApply(fs, mvOut, null, {});
    if (R2.err) return { err: 'เอาจอของใบแบบออกไม่ได้ (' + R2.err + ')' };
    R.post = [...(R.post || []), ...(R2.post || [])];
  }
  const g = fs.find(z => z.name === nm),
    left = (() => {
      try {
        return ndCodesX(sheetNeeds(g.buf, nm)).length;
      } catch (_) {
        return 0;
      }
    })(),
    bad = done.flatMap(d => d.bad.map(b => String(b[1] || '')));
  for (const sk of (sdbAddPlan(fs).find(x => x.name === nm) || { skip: [] }).skip)
    bad.push(sk.code + ' — ' + String(sk.why || '').replace(/\s*—\s*$/, ''));
  return {
    nf: g,
    from: dn.name,
    n: left,
    want: mine.length,
    fs,
    names: [
      ...new Set([
        nm,
        ...R.names.filter(n => n !== nm),
        ...done.filter(d => d.ok.length && d.name !== nm).map(d => d.name),
      ]),
    ],
    go: R.go.filter(m => !(m.from === nm && m.out)),
    no: R.no.filter(m => m.from !== nm),
    post: R.post,
    bad,
  };
}
/* ===== 4.8: ฐานข้อมูลจอ — ไฟล์รายชื่อจอทั้งหมดพร้อมคนรับผิดชอบ (ชีต Data Base: Code / Location / New package / Format / รายชื่อคนรับผิดชอบ)
   ใส่ครั้งเดียว จำไว้ในเครื่อง (ps_sdb) • เทียบเฉพาะจอที่มีรหัส DGT / ID: ใบเช็คของคนนั้นขาดจอไหน มีจอที่ฐานข้อมูลบอกว่าเป็นของคนอื่นไหม ===== */
const sdbK = c => {
  const s = String(c == null ? '' : c)
      .toUpperCase()
      .replace(/\s+/g, ''),
    m = s.match(/^(DGT-?A|DGT|ID)-?(\d+)(?:-?([AB]))?$/);
  if (m)
    return (
      (m[1].replace('-', '') === 'DGTA' ? 'DGT-A' : m[1].replace('-', '')) + +m[2] + (m[3] ? '-' + m[3] : '')
    );
  const j = s.match(/^(?:BANGKOKJAMS?|BKJ)([12])?[_.\-]?0*(\d+)$/);
  if (j) return 'BKJ' + (j[1] || '1') + '-' + +j[2]; /* 5.5.7: BANGKOKJAM_22 / BANGKOKJAM2_01 / BKJ1_22 */
  const t = s.match(/^(?:LED)?\.?METRO[_.\-]?0*(\d+)(?:\/.*)?$/);
  return t ? 'METRO-' + +t[1] : '';
}; /* LEDMETRO_002 / A34 • METRO_02 */
const sdbP = x =>
  String(x == null ? '' : x)
    .replace(/\.(xlsx|xlsm|xls)$/i, '')
    .replace(/^\s*คุณ/, '')
    .replace(/hello|in\s*mall/gi, '')
    .replace(/[\s_()\-.]+/g, '')
    .replace(/ฮัจ/g, 'ฮัส')
    .toLowerCase();
const sdbW = w =>
  'คุณ' +
  String(w || '')
    .replace(/hello|in\s*mall/gi, '')
    .trim()
    .replace(/^คุณ\s*/, ''); /* 5.5.28: ชื่อในฐานข้อมูลมีคำว่า คุณ อยู่แล้ว ไม่ใส่ซ้ำ */
const ndCodes = nd => ((nd && nd.S) || []).flatMap(x => (x.codes || []).map(c => [x.sn, c]));
/* 5.5.71: จอปิดถาวร — จดไว้ในเครื่องนี้ (กดจากข้อความ “ไม่พบจอนี้ใน Playlist”) → เติมครั้งต่อไปเอาจอออกจากใบเช็คทั้งช่อง • ทำใบเปล่าเดือนใหม่ไม่ใส่ • ไม่นับเป็นจอที่ขาดตามฐานข้อมูล • เฉพาะจอ DGT / ID */
let SHUT = null,
  SHX0 = null;
const shutL = () => {
  if (!SHUT) {
    try {
      SHUT = JSON.parse(store.get('ps_shut') || '[]');
    } catch (_) {
      SHUT = [];
    }
    if (!Array.isArray(SHUT)) SHUT = [];
  }
  return SHUT;
};
const shutOk = c => /^(DGT|ID)/.test(sdbK(c) || ''),
  shutHas = c => {
    const k = sdbK(c);
    return !!k && shutOk(c) && shutL().some(x => x.k === k);
  };
const shutSet = (c, on) => {
  const k = sdbK(c);
  SHUT = shutL().filter(x => x.k !== k);
  if (on) SHUT.push({ k, c: String(c).trim(), at: Date.now() });
  store.set('ps_shut', JSON.stringify(SHUT));
};
async function shutCut(f) {
  let nd = f.nd;
  if (!nd) {
    try {
      nd = sheetNeeds(f.buf, f.name);
    } catch (_) {
      nd = { S: [] };
    }
  }
  const dels = ndCodesX(nd)
    .filter(([, c]) => shutHas(c))
    .map(([sn, c]) => ({ sn, code: c }));
  if (!dels.length) return null;
  let A = null;
  try {
    A = await arrX(f.buf, {
      mk: false,
      sort: false,
      adds: [],
      dels,
      empty: true,
      r10: true,
      ins: true,
      filled: true,
    });
  } catch (_) {
    A = null;
  }
  const ok = new Set(((A && A.removed) || []).map(d => sdbK(d.code))),
    go = dels.filter(d => ok.has(sdbK(d.code))),
    why = c => {
      const t = ((A && A.notes) || []).find(t => sdbK(String(t[1]).split(' — ')[0]) === sdbK(c));
      return t
        ? String(t[1])
            .split(' — ')
            .slice(1)
            .join(' — ')
            .replace(/\s*(เอาออก|ใส่)เองในใบเช็ค$/, '')
        : 'เอาออกไม่ได้';
    };
  const no = dels.filter(d => !ok.has(sdbK(d.code))).map(d => ({ ...d, why: why(d.code) }));
  if (!go.length) return { f, go, no };
  let P2 = { buf: A.buf };
  try {
    P2 = await wbPost(A.buf, { rm: go.map(d => d.code) });
  } catch (_) {}
  try {
    P2.buf = (await dropEmpty(P2.buf, A.emptied || [])).buf;
  } catch (_) {}
  return { f: { ...f, buf: P2.buf, nd: null }, go, no };
}
async function shutRun(list) {
  const R = { go: [], no: [] };
  if (!shutL().length) return R;
  for (let i = 0; i < list.length; i++) {
    const x = await shutCut(list[i]);
    if (!x) continue;
    list[i] = x.f;
    for (const d of x.go) R.go.push({ name: list[i].name, ...d });
    for (const d of x.no) R.no.push({ name: list[i].name, ...d });
  }
  return R;
}
const shutTxt = S =>
  !S || !(S.go.length + S.no.length)
    ? []
    : [
        '',
        `จอปิดถาวร (จดไว้ในเครื่องนี้) — เอาออกจากใบเช็คก่อนเติม ${S.go.length} จอ${S.no.length ? ` • เอาออกไม่ได้ ${S.no.length} จอ` : ''}`,
        ...S.go.map(d => `  เอาออก ${d.code}: ${amvNm(d.name)} › ${d.sn}`),
        ...S.no.map(
          d => `  เอาออกไม่ได้ ${d.code}: ${amvNm(d.name)} › ${d.sn} — ${d.why} (เอาออกเองในใบเช็ค)`,
        ),
        '',
      ];
const shutHTML = S => {
  if (!S || !(S.go.length + S.no.length)) return '';
  const li = (d, t) =>
    `<li><b>${esc(d.code)}</b> ใบ${esc(amvNm(d.name))} · ชีต ${esc(d.sn)}${t ? ' — ' + esc(t) : ''}</li>`;
  return alertHTML(
    S.go.length ? 'ok' : 'wr',
    S.go.length
      ? `เอาจอปิดถาวรออกจากใบเช็คแล้ว ${S.go.length} จอ` +
          (S.no.length ? ` • เอาออกไม่ได้ ${S.no.length} จอ` : '')
      : `เอาจอปิดถาวรออกไม่ได้ ${S.no.length} จอ`,
    `${S.go.length ? `<ul>${S.go.map(d => li(d)).join('')}</ul>` : ''}${S.no.length ? `<p><b>เอาออกไม่ได้ — เอาออกเองในใบเช็ค</b></p><ul>${S.no.map(d => li(d, d.why)).join('')}</ul>` : ''}<p class="hint">เอาออกทั้งช่อง รวมหนังที่ถ่ายแล้ว และแก้ชีต Analysis ให้ • ไฟล์ก่อนเติมอยู่ในโฟลเดอร์สำรองก่อนเติม • จอที่จดไว้: ${shutL()
      .map(
        x =>
          `<button class="r5go" data-a="shutmk" data-k="${esc(x.c)}" title="ยกเลิกจอปิดถาวร">${esc(x.c)} ✕</button>`,
      )
      .join(' ')}</p>`,
  );
};
let SDB,
  SDQ = null,
  SDA = null,
  SDX = {
    no: new Set(),
    rm: new Set(),
  }; /* 5.5.8: SDX.no = จอที่เลือกไม่เพิ่ม / ไม่ย้าย • SDX.rm = จอที่ไม่มีในฐานข้อมูลแต่เลือกเอาออก (คีย์ ไฟล์|รหัส) */
/* 5.5.52: ย้ายจอ → เพิ่มจอที่ขาด → แก้สูตร หลายขั้นแล้วกดบันทึกครั้งเดียว — SDA.pend = ทุกไฟล์ที่แก้แต่ยังไม่ได้บันทึก • SDA.kinds = ขั้นที่ทำ */
const SDAK = { move: 'ย้ายจอ', add: 'เพิ่มจอ', fix: 'แก้สูตร', new: 'ใส่จอใหม่', loc: 'ใส่ชื่อสถานที่' },
  sdaL = A => A.pend || A.names,
  sdaKs = A => A.kinds || [A.kind || 'add'],
  sdaWhat = A =>
    sdaKs(A)
      .map(k => SDAK[k])
      .join(' + ');
const sdaPrev = () =>
  SDA && SDA.sig === ckSig() && !SDA.sv && sdaL(SDA).length
    ? SDA
    : null; /* เรียกก่อนแก้ไฟล์ (ckSig เปลี่ยนเมื่อไฟล์เปลี่ยน) */
const sdaJoin = (P0, kind, names) => ({
  pend: [...new Set([...(P0 ? sdaL(P0) : []), ...names])],
  kinds: [...new Set([...(P0 ? sdaKs(P0) : []), kind])],
});
const sdaBk = A => {
  const k = sdaKs(A);
  return k.includes('move')
    ? 'สำรองก่อนย้ายจอ'
    : k.includes('add') || k.includes('new')
      ? 'สำรองก่อนเพิ่มจอ'
      : k.includes('loc')
        ? 'สำรองก่อนใส่ชื่อจอ'
        : 'สำรองก่อนแก้สูตร';
};
function sdaBtns(A) {
  const L = sdaL(A);
  if (A.sv || !L.length) return '';
  const more = L.length > A.names.length || sdaKs(A).length > 1;
  return `${more ? `<p class="hint">ยังไม่ได้บันทึก ${L.length} ไฟล์ (${esc(sdaWhat(A))}) — กดบันทึกครั้งเดียวได้ครบทุกขั้น: ${esc(L.join(', '))}</p>` : ''}<div class="picb">${FSA ? `<button class="btn primary" data-a="sdbsave">${IC.save}${A.pick ? 'บันทึกลงโฟลเดอร์ (เลือกโฟลเดอร์ของใบนี้)' : `บันทึกลงโฟลเดอร์ใบเช็ค${CKDIR ? ` (${esc(CKDIR.name)})` : ''}`}</button>` : ''}<button class="btn ${FSA ? 'secondary' : 'primary'}" data-a="sdbdl">${IC.dl}ดาวน์โหลด (.zip)</button>${FSA && !A.pick ? '<button class="linkb" data-a="sdbsave" data-k="pick">บันทึกไปโฟลเดอร์อื่น</button>' : ''}</div>`;
}
const sdbKy = (n, c) => n + '|' + sdbK(c); /* 4.8.1: SDA = ผลเพิ่มจอในใบเช็คของหน้านี้ {done,names,sv} */
const sdb = () => {
  if (SDB === undefined) {
    try {
      SDB = JSON.parse(store.get('ps_sdb') || 'null');
    } catch (_) {
      SDB = null;
    }
    if (SDB && !Array.isArray(SDB.rows)) SDB = null;
    if (SDB) sdbNat(SDB);
  }
  return SDB;
};
/* 5.5.65: จอแพค Nation เป็นของทีม Nation (ชื่อเล่นซ้ำกับคนในกรุงเทพฯ ได้ เช่น เดฟ) → นับเป็นคน “<ชื่อ> Nation” แยกจากใบเช็คของคนชื่อเดียวกัน */ function sdbNat(
  D,
) {
  for (const r of D.rows || [])
    if (/nation/i.test(r.pk) && !/nation/i.test(r.w)) {
      r.w = r.w + ' Nation';
      r.p = sdbP(r.w);
    }
  return D;
}
function sdbRead(buf, name) {
  const wb = XLSX.read(buf, { type: 'array' }),
    ord = [...wb.SheetNames].sort(
      (a, b) => (/data\s*base/i.test(b) ? 1 : 0) - (/data\s*base/i.test(a) ? 1 : 0),
    );
  for (const sn of ord) {
    const A = XLSX.utils.sheet_to_json(wb.Sheets[sn], {
      header: 1,
      raw: true,
      defval: null,
      blankrows: false,
    });
    for (let h = 0; h < Math.min(8, A.length); h++) {
      const H = (A[h] || []).map(v => String(v == null ? '' : v).trim()),
        ix = re => H.findIndex(v => re.test(v)),
        cC = ix(/^code$/i),
        cW = ix(/รับผิดชอบ/);
      if (cC < 0 || cW < 0) continue;
      const cL = ix(/^location$/i),
        cP = ix(/new\s*package/i),
        cF = ix(/^format$/i),
        cN = ix(/หมายเหตุ/),
        tx = (R, i) => (i >= 0 && R[i] != null ? String(R[i]).trim() : ''),
        rows = [],
        ign = []; /* 5.5.90: ign = จอที่จดว่าไม่ใช่ของทีมเรา (ไฟล์ที่ดาวน์โหลดจากระบบ) */
      for (let i = h + 1; i < A.length; i++) {
        const R = A[i] || [],
          k = sdbK(R[cC]),
          w = tx(R, cW);
        if (k && w === NSIGN) {
          ign.push({ k, c: String(R[cC]).trim(), pk: tx(R, cP) });
          continue;
        }
        if (k && w && !/รับผิดชอบ/.test(w))
          rows.push({
            c: String(R[cC]).trim(),
            k,
            w,
            p: sdbP(w),
            pk: tx(R, cP),
            loc: tx(R, cL),
            fmt: tx(R, cF),
            nt: tx(R, cN),
          });
      }
      if (rows.length >= 10) {
        const dm = String(name || '').match(/(\d{1,2})[-_.](\d{1,2})[-_.](\d{2,4})/);
        return sdbNat({
          name: String(name || ''),
          sn,
          date: dm ? dm[1] + '-' + dm[2] + '-' + dm[3] : '',
          at: Date.now(),
          rows,
          ...(ign.length ? { ign } : {}),
        });
      }
    }
  }
  return null;
}
function sdbCheck(files) {
  const D = sdb();
  if (!D) return null;
  const own = new Map(),
    byP = new Map();
  for (const r of D.rows) {
    if (!own.has(r.k)) own.set(r.k, r);
    const L = byP.get(r.p) || byP.set(r.p, []).get(r.p);
    if (!L.some(x => x.k === r.k)) L.push(r);
  }
  const plk = new Set(DB.map(x => sdbK(x.c)).filter(Boolean)),
    out = [],
    at = new Map();
  for (const f of files)
    for (const [, c] of f.codes) {
      const k = sdbK(c);
      if (k && !at.has(k)) at.set(k, f.name);
    }
  for (const f of files) {
    const p = sdbP(f.name),
      mine = byP.get(p),
      have = new Map();
    for (const [sn, c] of f.codes) {
      const k = sdbK(c);
      if (k && !have.has(k)) have.set(k, { sn, c });
    }
    if (!mine) {
      const st = String(f.name || '')
          .replace(/\.xls[xm]?$/i, '')
          .trim(),
        PK = [...byP.keys()].filter(
          Boolean,
        ); /* 5.6.3: ใบของคนที่ไม่อยู่ในตารางแล้ว (ชื่อไฟล์ คุณ… ที่ไม่ตรงกับใครในฐานข้อมูล ไม่ใช่ไฟล์ MRT / CCTV / ห้าง) */
      if (
        /^คุณ/.test(st) &&
        p &&
        !/mrt|cctv|big\s*y|ห้าง|in\s*mall/i.test(st) &&
        !PK.some(q => p.startsWith(q) || q.startsWith(p))
      ) {
        const moved = [],
          unk = [];
        for (const [k, x] of have) {
          const r = own.get(k);
          if (!r) unk.push(x);
          else moved.push({ ...x, to: sdbW(r.w) });
        }
        if (moved.length) {
          out.push({ name: f.name, who: '', gone: sdbW(st), n: have.size, miss: [], moved, unk });
          continue;
        }
      }
      out.push({ name: f.name, who: '', n: have.size, miss: [], moved: [], unk: [] });
      continue;
    }
    const moved = [],
      unk = [];
    for (const [k, x] of have) {
      const r = own.get(k);
      if (!r) unk.push(x);
      else if (r.p !== p) moved.push({ ...x, to: sdbW(r.w) });
    }
    out.push({
      name: f.name,
      who: sdbW(mine[0].w),
      n: have.size,
      miss: mine
        .filter(r => !have.has(r.k) && !/s[ai]gnature/i.test(r.pk) && !shutHas(r.c || r.k))
        .map(r => ({ ...r, pl: plk.has(r.k), at: at.get(r.k) || '' })),
      moved,
      unk,
    });
  }
  return out;
}
const sdbSig = () => ckSig() + '|' + (sdb() ? sdb().at : 0) + '|' + DB.length;
async function sdbRun() {
  try {
    await anaRun();
  } catch (_) {
    ANQ = null;
  }
  const D = sdb();
  if (!D || !TC.length) {
    SDQ = null;
    return;
  }
  const sig = sdbSig();
  if (SDQ && SDQ.sig === sig) return;
  const fs = [];
  for (const f of TC) {
    if (!f.nd) {
      await new Promise(r => setTimeout(r, 0));
      try {
        f.nd = sheetNeeds(f.buf, f.name);
      } catch (_) {
        f.nd = { S: [] };
      }
    }
    fs.push({ name: f.name, codes: ndCodesX(f.nd) });
  }
  SDQ = { sig, r: sdbCheck(fs) };
}
async function sdbLoad(files) {
  const f = files.find(x => /\.xls[xm]?$/i.test(x.name));
  if (!f) {
    say('ใส่ได้เฉพาะไฟล์ Excel (.xlsx) ของฐานข้อมูลจอ');
    return;
  }
  let D = null;
  try {
    D = sdbRead(await f.arrayBuffer(), f.name);
  } catch (_) {
    D = null;
  }
  if (!D) {
    MQN = 'warn';
    note = `อ่านฐานข้อมูลจอจากไฟล์ “${f.name}” ไม่ได้ — ต้องมีชีตที่มีหัวคอลัมน์ Code และ รายชื่อคนรับผิดชอบ`;
    view();
    return;
  }
  SDB = D;
  store.set('ps_sdb', JSON.stringify(D));
  SDQ = null;
  if (BLK) {
    BLK.plan = null;
    BLK.mplan = null;
  }
  TOOLV = 'sdb';
  await sdbRun();
  MQN = 'catch';
  note = `ใส่ฐานข้อมูลจอแล้ว ${D.rows.length.toLocaleString()} จอ (${new Set(D.rows.map(r => r.p)).size} คน) — ระบบจำไว้ในเครื่องนี้`;
  view();
}
/* ===== 5.5.90: จอใหม่ + ฐานข้อมูลจอของเรา =====
   จอใหม่ = จอ DGT / ID ใน Playlist ที่ยังไม่อยู่ในใบเช็คที่ใส่ไว้ ไม่มีในฐานข้อมูลจอ ไม่ได้จดว่า “ไม่ใช่จอของทีมเรา” (D.ign) และไม่ใช่จอปิดถาวร
   ผู้ใช้โยนใบเช็คของคนที่ดูแลจอนั้น → ระบบใส่ช่องจอใหม่ลงชีตแพคเดียวกัน (ใบที่เติมแล้วก็ได้: ช่องใหม่ยังไม่มีหนัง เติมครั้งถัดไประบบลงหนังให้ตั้งแต่ต้นรอบ)
   + แถวในชีต Analysis แล้วจดในฐานข้อมูลจอ (ps_sdb) ว่าเป็นของคนนั้น • ไม่มีไฟล์ฐานข้อมูลจากบริษัท → ทำของทีมเองจากใบเช็คที่ใส่ไว้ (D.own) • ดาวน์โหลดเป็น Excel แบบ Data Base ได้ */
let NWS = {
  pick: {},
  not: new Set(),
  cur: '',
  res: null,
  sel: new Set(),
  loc: {},
  fold: null,
  fdirs: null,
  blank: null,
  locres: null,
  diff: null,
  dsel: new Map(),
  fv: 0,
}; /* pick: รหัส → {f,plan} • not: จอที่เลือกว่าไม่ใช่ของทีม • res: ผลที่ใส่แล้ว • sel: จอใหม่ที่เลือกตอนทำฐานข้อมูลครั้งแรก */
const NSIGN = 'ไม่ใช่จอของทีมเรา';
const nsK = c => {
  const k = sdbK(c);
  return /^(DGT|ID)/.test(k || '') ? k : '';
};
const nsLoc = s => {
  const n = String(s.n || '').trim(),
    c = String(s.c || '').trim();
  return c && n.toUpperCase().startsWith(c.toUpperCase())
    ? n
        .slice(c.length)
        .replace(/^[\s_:\-]+/, '')
        .trim()
    : '';
};
const nsStem = n =>
  String(n || '')
    .replace(/\.xls[xm]?$/i, '')
    .trim();
const nsNd = f => {
  if (!f.nd) {
    try {
      f.nd = sheetNeeds(f.buf, f.name);
    } catch (_) {
      f.nd = { S: [] };
    }
  }
  return f.nd;
};
const nsPk = pk => mediaOf(pk || '') || (/spare/i.test(pk || '') ? 'Spare' : null);
/* 5.5.92: Format แบบชื่อโฟลเดอร์จอ — Playlist เขียนจอใหม่เป็น _43 / 4:3 → 43 / 4-3 */
const nsFmt = f =>
  String(f || '')
    .trim()
    .replace(/^\(+|\)+$/g, '')
    .trim()
    .replace(/^_+/, '')
    .replace(/:/g, '-');
function nsPl() {
  const seen = new Set(),
    out = [];
  for (const s of DB) {
    const k = nsK(s.c);
    if (!k || seen.has(k)) continue;
    seen.add(k);
    const loc = nsLoc(s);
    out.push({
      k,
      c: String(s.c).trim(),
      pk: String(s.m || ''),
      fmt: nsFmt(s.f),
      loc,
      pd: s.pd || 0,
      bare: !loc,
    });
  }
  return out;
}
function nsHave() {
  const H = new Map();
  for (const f of TC)
    for (const [sn, c] of ndCodesX(nsNd(f))) {
      const k = sdbK(c);
      if (k && !H.has(k)) H.set(k, { name: f.name, sn });
    }
  return H;
}
function nsFind() {
  const D = sdb();
  if (!D || !DB.length) return [];
  const H = nsHave(),
    inD = new Set(D.rows.map(r => r.k)),
    ig = new Set((D.ign || []).map(x => x.k));
  return nsPl().filter(x => !H.has(x.k) && !inD.has(x.k) && !ig.has(x.k) && !shutHas(x.c));
}
/* ชีตที่จอใหม่จะไปอยู่ในใบนี้: ชีตแพคเดียวกับจอใน Playlist (ไม่มี → สร้างชีตแพคนั้นจากชีตแพคอื่นในใบ) • at = ตำแหน่งที่แทรก (ก่อนจอแรกที่เลขมากกว่า) */
function nsPlan(f, x) {
  const nd = nsNd(f),
    S = nd.S || [],
    m = nsPk(x.pk);
  if (!m) return { why: `ไม่รู้แพคของจอนี้ (${x.pk || 'Playlist ไม่บอกแพค'}) — เพิ่มเองในใบเช็ค` };
  if (ndCodesX(nd).some(([, c]) => sdbK(c) === x.k)) return { why: 'ใบนี้มีจอนี้อยู่แล้ว' };
  const t = S.find(z => z.media === m);
  if (t) {
    const cs = (t.codes || []).slice(),
      i = cs.findIndex(c => cmpN(c, x.c) > 0);
    return { sn: t.sn, codes: cs, at: i < 0 ? cs.length : i };
  }
  const ex = (nd.names || []).find(n => !notChk(n) && mediaOf(n) === m);
  if (ex) return { why: `มีชีต ${ex} แต่ระบบอ่านจอในชีตนั้นไม่ได้ — เพิ่มเองในใบเช็ค` };
  const b = PKGS.has(m) ? blkBase(S, m) : '';
  if (!b) return { why: `ใบนี้ไม่มีชีตแพค ${m} และไม่มีชีตแพคอื่นให้ใช้เป็นแบบ — เพิ่มเองในใบเช็ค` };
  return { sn: shUniq(blkNameFor(m, nd.names || []), nd.names || []), mk: b, codes: [], at: 0 };
}
/* ชีตแพคที่สร้างใหม่ในครึ่งเดือนหลัง: แถบวันที่แรก (วันที่ 1 จากชีตแบบ) → วันที่ 16 = ชีตเริ่มรอบ 16 (หนังที่เริ่มก่อน 16 ลงใต้แถบ 16 เหมือนช่องจอใหม่ในชีตเดิม) */
async function nwBand16(buf, sn) {
  const d = new Date(Date.now() + 7 * 36e5);
  if (d.getUTCDate() < 16) return buf;
  const s1 = Math.round(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), 1) / 864e5) + 25569;
  const zip = await JSZip.loadAsync(buf),
    wx = await zip.file('xl/workbook.xml').async('string'),
    rl = await zip.file('xl/_rels/workbook.xml.rels').async('string'),
    xn = String(sn).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
  const m = [...wx.matchAll(/<sheet\b[^>]*\/>/g)]
    .map(x => x[0])
    .find(t => {
      const n = (t.match(/name="([^"]*)"/) || [])[1];
      return n === xn || n === xn.replace(/'/g, '&apos;');
    });
  if (!m) return buf;
  const rid = (m.match(/r:id="([^"]+)"/) || [])[1],
    rel = [...rl.matchAll(/<Relationship\b[^>]*\/>/g)].map(x => x[0]).find(t => t.includes(`Id="${rid}"`));
  if (!rel) return buf;
  const tg = (rel.match(/Target="([^"]+)"/) || [])[1] || '',
    p = tg.startsWith('/') ? tg.slice(1) : 'xl/' + tg.replace(/^\.\//, ''),
    f = zip.file(p);
  if (!f) return buf;
  let x = await f.async('string'),
    done = false;
  x = x.replace(/<c r="([A-Z]+)(\d+)"([^>]*)><v>(\d+(?:\.0+)?)<\/v><\/c>/g, (a, col, r, at, val) => {
    if (done || +r < 14 || +r > 60 || Math.round(+val) !== s1 || /\bt="/.test(at)) return a;
    done = true;
    return `<c r="${col}${r}"${at}><v>${s1 + 15}</v></c>`;
  });
  if (!done) return buf;
  zip.file(p, x, { createFolders: false });
  return u8buf(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
}
/* ใส่ช่องจอใหม่ (ใบที่เติมแล้วก็ได้) + แถว Analysis • items: [{k,c,pk,fmt,loc,f:{name,buf,nd},plan}] */
async function nsApply(items) {
  const by = new Map();
  for (const x of items) {
    if (!by.has(x.f.name)) by.set(x.f.name, []);
    by.get(x.f.name).push(x);
  }
  const done = [];
  for (const [name, L] of by) {
    const f = L[0].f,
      adds = L.map(x => {
        const a = { sn: x.plan.sn, code: x.c, fmt: x.fmt, loc: x.loc, k: x.k };
        if (x.plan.mk) a.mk = x.plan.mk;
        return a;
      });
    note = `กำลังใส่จอใหม่ในใบ ${name} …`;
    view();
    await new Promise(r => setTimeout(r, 30));
    let A = null,
      PF = null;
    try {
      A = await arrX(f.buf, { mk: false, sort: false, adds, r10: true, ins: true, filled: true });
    } catch (_) {
      A = null;
    }
    const ok = (A && A.added) || [],
      bad = A
        ? A.notes.filter(n => /เพิ่มให้ไม่ได้/.test(n[1])).map(n => n[1])
        : ['เพิ่มไม่ได้ (ไฟล์เสีย หรือรูปแบบไม่รองรับ)'];
    let buf = f.buf;
    if (ok.length) {
      buf = A.buf;
      for (const sn of A.made || [])
        try {
          buf = await nwBand16(buf, sn);
        } catch (_) {}
      try {
        PF = await wbPost(buf, {
          add: ok.map(a => {
            const q = L.find(z => sdbK(z.c) === sdbK(a.code)) || {};
            return { ...a, name: anaName(a.code, q.loc, q.fmt, a.sheet), note: '', status: null };
          }),
        });
        buf = PF.buf;
      } catch (_) {
        PF = null;
      }
    }
    done.push({ name, buf, ok, bad, made: (A && A.made) || [], ana: !!(PF && PF.add), L });
  }
  return done;
}
/* ฐานข้อมูลจอ: จดจอใหม่เป็นของคนที่โยนใบเช็คมา • จดจอที่ไม่ใช่ของทีม */
function nsDbPut(own, not) {
  const D = sdb();
  if (!D) return;
  const ks = new Set([...own.map(x => x.k), ...not.map(x => x.k)]),
    dt = thd(new Date(Date.now() + 7 * 36e5));
  D.rows = D.rows.filter(r => !own.some(x => x.k === r.k));
  for (const x of own) {
    const w = nsStem(x.name);
    D.rows.push({
      c: x.c,
      k: x.k,
      w,
      p: sdbP(w),
      pk: x.pk,
      loc: x.loc || '',
      fmt: x.fmt || '',
      nt: 'เพิ่มเอง ' + dt,
    });
  }
  D.ign = (D.ign || []).filter(z => !ks.has(z.k)).concat(not.map(x => ({ k: x.k, c: x.c, pk: x.pk })));
  D.at = Date.now();
  sdbNat(D);
  store.set('ps_sdb', JSON.stringify(D));
  SDQ = null;
}
/* ฐานข้อมูลจอของทีมจากใบเช็คที่ใส่ไว้: จอในใบ = ของคนนั้น (ชื่อไฟล์) • ทำครั้งแรก: จอ DGT / ID อื่นใน Playlist = ไม่ใช่ของทีม ยกเว้นที่เลือกว่าเป็นจอใหม่ (keep) • old = อัปเดตฐานข้อมูลเดิม (จอที่ไม่อยู่ในใบชุดนี้ คงไว้) */
function nsMkDb(keep, old) {
  const P = new Map(nsPl().map(x => [x.k, x])),
    rows = [],
    seen = new Set();
  for (const f of TC) {
    const w = nsStem(f.name),
      S = nsNd(f).S || [];
    for (const [sn, c] of ndCodesX(nsNd(f))) {
      const k = sdbK(c);
      if (!k || seen.has(k)) continue;
      seen.add(k);
      const x = P.get(k) || {},
        z = S.find(q => q.sn === sn) || {};
      rows.push({
        c: String(c).trim(),
        k,
        w,
        p: sdbP(w),
        pk: x.pk || z.media || sn,
        loc: x.loc || '',
        fmt: x.fmt || '',
        nt: '',
      });
    }
  }
  if (old)
    for (const r of old.rows || [])
      if (!seen.has(r.k)) {
        seen.add(r.k);
        rows.push(r);
      }
  const ign = old
    ? (old.ign || []).filter(z => !seen.has(z.k) && !keep.has(z.k))
    : [...P.values()]
        .filter(x => !seen.has(x.k) && !keep.has(x.k))
        .map(x => ({
          k: x.k,
          c: x.c,
          pk: x.pk,
        })); /* อัปเดต: จอที่ไม่ใช่ของทีมใช้รายการเดิม (จอใหม่ใน Playlist ยังเตือนเหมือนเดิม) */
  return sdbNat({ name: 'ฐานข้อมูลจอของเรา', own: 1, sn: 'Data Base', date: '', at: Date.now(), rows, ign });
}
function nsXlsxBuf() {
  const D = sdb();
  if (!D) return null;
  const A = [
    ['Code', 'Location', 'New package', 'Format', 'รายชื่อคนรับผิดชอบ', 'หมายเหตุ'],
    ...[...D.rows]
      .sort((a, b) => String(a.w).localeCompare(String(b.w), 'th') || cmpN(a.c, b.c))
      .map(r => [
        r.c,
        r.loc || '',
        r.pk || '',
        r.fmt || '',
        String(r.w || '').replace(/ Nation$/, ''),
        r.nt || '',
      ]),
    ...(D.ign || [])
      .slice()
      .sort((a, b) => cmpN(a.c, b.c))
      .map(z => [z.c, '', z.pk || '', '', NSIGN, '']),
  ];
  const ws = XLSX.utils.aoa_to_sheet(A);
  ws['!cols'] = [{ wch: 12 }, { wch: 44 }, { wch: 14 }, { wch: 10 }, { wch: 22 }, { wch: 22 }];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Data Base');
  return XLSX.write(wb, { type: 'array', bookType: 'xlsx', compression: true });
}
function nsXlsx() {
  const b = nsXlsxBuf();
  if (!b) return;
  const d = new Date(Date.now() + 7 * 36e5);
  saveBlob(`ฐานข้อมูลจอ_${d.getUTCDate()}-${d.getUTCMonth() + 1}-${d.getUTCFullYear() + 543}.xlsx`, b);
}
/* ===== 5.5.91: ชื่อสถานที่ของจอ — หาจาก Playlist → ฐานข้อมูลจอ → ชื่อโฟลเดอร์จอ (Gallary / โฟลเดอร์เทียบจอ) → พิมพ์เอง
   ใส่ลงช่องสถานที่ในหัวตาราง (เฉพาะช่องที่ยังว่าง) + ชื่อจอในชีต Analysis + ฐานข้อมูลจอ ===== */
/* ชื่อโฟลเดอร์จอ “DGT999 สถานที่ตัวอย่าง (40R) (16-9)” → {k, c, loc} • ตัดแท็กแพค (40R) และ Format ท้ายชื่อ (วงเล็บภาษาอังกฤษ/ตัวเลขที่มีช่องว่างนำหน้า) */
const NWNF = /^(?:CCTV|Spare|SP)$/i,
  NWFF = /^(?:AT)?\d{1,2}-\d{1,2}$|^_?\d{2,3}$|^[A-Za-z][A-Za-z0-9-]{1,9}$/;
const nsFolderLoc = n => {
  const s = String(n || '')
      .replace(/\)\s*\(/g, ') (')
      .replace(/\s+/g, ' ')
      .trim(),
    t = (s.match(/^[^\s_]+/) || [''])[0],
    k = nsK(t);
  if (!k || k !== sdbK(t)) return null;
  let r = s.slice(t.length).replace(/^[\s_]+/, '');
  const G =
    []; /* วงเล็บท้ายชื่อ (มีช่องว่างนำหน้า) จากขวา: Format / CCTV / Spare จนถึงแท็กแพค (40R) — ไม่มีแท็ก ตัดเฉพาะที่หน้าตาเป็น Format */
  for (let i = 0; i < 5; i++) {
    const m = r.match(/\s\(([A-Za-z0-9:\-_.+]{1,12})\)$/);
    if (!m) break;
    const g = m[1];
    if (/^(?:40|80)\s*[BR]$/i.test(g)) {
      r = r.slice(0, m.index);
      break;
    }
    if (!NWNF.test(g) && !NWFF.test(g.replace(/:/g, '-'))) break;
    G.unshift(g);
    r = r.slice(0, m.index);
  }
  r = r.trim();
  return r ? { k, c: t, loc: r, fmt: nsFmt(G.find(g => !NWNF.test(g)) || '') } : null;
};
/* อ่านชื่อจอจากโฟลเดอร์ (อ่านอย่างเดียว): หาโฟลเดอร์รอบ (เช่น 11 Nov 2026 16-30 / 10 Oct 16-31) ลึกไม่เกิน 3 ชั้น ใช้เฉพาะรอบล่าสุด ~2 เดือน
   รอบ → จอ หรือ รอบ → แพค → จอ • ชื่อเดียวกันหลายรอบ ใช้รอบใหม่สุด • คืน Map(รหัส → {loc, o, src}) */
async function nsNameScan(root, quiet) {
  const M = new Map(),
    d0 = new Date(Date.now() + 7 * 36e5),
    Y = d0.getUTCFullYear() % 100,
    now = (Y * 12 + d0.getUTCMonth()) * 2 + (d0.getUTCDate() >= 16 ? 1 : 0);
  let nd = 0;
  const ls = async h => {
    nd++;
    if (!quiet && nd % 15 === 0) {
      note = `กำลังอ่านชื่อจอจากโฟลเดอร์ “${root.name}” … ${nd} โฟลเดอร์`;
      view();
      await new Promise(r => setTimeout(r, 0));
    }
    try {
      return await picDirs(h);
    } catch (_) {
      return [];
    }
  };
  const rkOf = r => {
    const y = r.y != null ? r.y : r.m <= d0.getUTCMonth() ? Y : Y - 1;
    return (y * 12 + r.m) * 2 + (r.a >= 16 ? 1 : 0);
  };
  const take = (n, o, src) => {
    const x = nsFolderLoc(n);
    if (!x) return false;
    const e = M.get(x.k);
    if (!e || o > e.o) M.set(x.k, { loc: x.loc, fmt: x.fmt, o, src, nm: n });
    return true;
  };
  const scr = async (h, o, src, dep) => {
    for (const [n, x] of await ls(h)) {
      if (take(n, o, src)) continue;
      if (dep < 1 && cpkOf(n)) await scr(x, o, src, dep + 1);
    }
  };
  const walk = async (h, dep) => {
    for (const [n, x] of await ls(h)) {
      if (/^[.#]/.test(n)) continue;
      const r = cRnd(n);
      if (r) {
        const o = rkOf(r);
        if (o >= now - 3 && o <= now + 1) await scr(x, o, n, 0);
        continue;
      }
      if (take(n, -9, h.name)) continue;
      if (dep < 3) await walk(x, dep + 1);
    }
  };
  const r0 = cRnd(root.name);
  if (r0) await scr(root, rkOf(r0), root.name, 0);
  else await walk(root, 0);
  return M;
}
/* ชื่อสถานที่ของจอ: พิมพ์เอง → ชื่อโฟลเดอร์ที่อ่านไว้ → Playlist → ฐานข้อมูลจอ */
function nsLocOf(x) {
  const t = NWS.loc[x.k];
  if (t) return { loc: t, src: 'พิมพ์เอง' };
  const f = NWS.fold && NWS.fold.get(x.k);
  if (f && f.loc) return { loc: f.loc, src: 'โฟลเดอร์ ' + f.src };
  if (x.loc) return { loc: x.loc, src: 'Playlist' };
  const D = sdb(),
    r = D && D.rows.find(z => z.k === x.k && z.loc);
  return r ? { loc: r.loc, src: 'ฐานข้อมูลจอ' } : { loc: '', src: '' };
} /* 5.5.92: ชื่อโฟลเดอร์จอมาก่อน Playlist (ทีมใช้ชื่อโฟลเดอร์เป็นหลัก) */
function nsFmtOf(x) {
  const f = NWS.fold && NWS.fold.get(x.k);
  if (f && f.fmt) return { fmt: f.fmt, src: 'โฟลเดอร์ ' + f.src };
  if (x.fmt) return { fmt: nsFmt(x.fmt), src: 'Playlist' };
  const D = sdb(),
    r = D && D.rows.find(z => z.k === x.k && z.fmt);
  return r ? { fmt: nsFmt(r.fmt), src: 'ฐานข้อมูลจอ' } : { fmt: '', src: '' };
}
/* จอในใบเช็คที่ช่องสถานที่ยังว่าง (ชีตแพค Plan B TV): ช่องรหัสแถว 9–12 = รหัสจอพอดี → สถานที่ = 2 แถวถัดไป • ทั้ง 3 คอลัมน์ของจอ 2 แถว (สถานที่ + แถวถัดไป) ต้องไม่มีข้อความ */
function nsBlank(f) {
  const nd = nsNd(f),
    S = (nd.S || []).filter(z => z.media && PKGS.has(z.media) && (z.codes || []).length);
  if (!S.length) return [];
  let wb;
  try {
    wb = XLSX.read(f.buf, { type: 'array', sheetRows: 16, sheets: S.map(z => z.sn) });
  } catch (_) {
    return [];
  }
  const out = [],
    E = XLSX.utils.encode_cell;
  for (const z of S) {
    const ws = wb.Sheets[z.sn];
    if (!ws || !ws['!ref']) continue;
    const M = ws['!merges'] || [],
      tx = (c, r) => {
        const q = ws[E({ c, r })];
        return q && q.v != null ? String(q.v).trim() : '';
      },
      inM = (c, r) =>
        M.some(m => m.s.c <= c && c <= m.e.c && m.s.r <= r && r <= m.e.r && !(m.s.c === c && m.s.r === r)),
      rg = XLSX.utils.decode_range(ws['!ref']);
    for (let c = 1; c <= Math.min(rg.e.c, 600); c++)
      for (let r = 8; r <= 11; r++) {
        const v = tx(c, r);
        if (!v || /\s/.test(v)) continue;
        const k = nsK(v);
        if (!k || k !== sdbK(v)) continue;
        const lr = r + 2;
        let ok = true;
        if (inM(c, lr)) ok = false;
        for (let cc = Math.max(0, c - 2); cc <= c && ok; cc++)
          for (let rr = lr; rr <= lr + 1; rr++)
            if (tx(cc, rr)) ok = false; /* ช่องสถานที่ต้องไม่อยู่กลางช่องรวม (ต้นช่องรวมได้ เช่น N13:N16) */
        if (ok)
          out.push({
            name: f.name,
            sn: z.sn,
            col: XLSX.utils.encode_col(c),
            r: lr + 1,
            code: v,
            k,
            fmt: tx(c, r + 1).replace(/^\(+|\)+$/g, ''),
          });
        break;
      }
  }
  return out;
}
/* เขียนชื่อสถานที่ลงหัวตาราง + เปลี่ยนชื่อจอในชีต Analysis (แถวที่ขึ้นต้นด้วยรหัสจอ และยังไม่มีชื่อสถานที่) • items: [{sn,col,r,code,fmt,loc}] */
async function nsLocWrite(buf, items) {
  const zip = await JSZip.loadAsync(buf),
    P = new DOMParser(),
    XS = new XMLSerializer(),
    XN = 'http://www.w3.org/XML/1998/namespace';
  const wx = P.parseFromString(await zip.file('xl/workbook.xml').async('string'), 'application/xml'),
    rels = P.parseFromString(await zip.file('xl/_rels/workbook.xml.rels').async('string'), 'application/xml'),
    rid = {};
  for (const r of rels.getElementsByTagName('Relationship'))
    rid[r.getAttribute('Id')] = r.getAttribute('Target');
  const SH = [...wx.getElementsByTagNameNS(NS, 'sheet')],
    pathOf = e => {
      const t = rid[e.getAttributeNS(RNS, 'id')];
      return t ? (t.startsWith('/') ? t.slice(1) : 'xl/' + t) : null;
    },
    ser = d =>
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + XS.serializeToString(d.documentElement);
  const cn = ref => col2n(ref.replace(/\d+/g, ''));
  const put = (doc, ref, text) => {
    const rn = +ref.match(/\d+/)[0],
      sd = doc.getElementsByTagNameNS(NS, 'sheetData')[0];
    if (!sd) return false;
    const rows = [...sd.getElementsByTagNameNS(NS, 'row')];
    let row = rows.find(x => +x.getAttribute('r') === rn);
    if (!row) {
      row = doc.createElementNS(NS, 'row');
      row.setAttribute('r', rn);
      sd.insertBefore(row, rows.find(x => +x.getAttribute('r') > rn) || null);
    }
    let c = [...row.getElementsByTagNameNS(NS, 'c')].find(x => x.getAttribute('r') === ref);
    if (!c) {
      c = doc.createElementNS(NS, 'c');
      c.setAttribute('r', ref);
      row.insertBefore(
        c,
        [...row.getElementsByTagNameNS(NS, 'c')].find(x => cn(x.getAttribute('r')) > cn(ref)) || null,
      );
    }
    const sp = row.getAttribute('spans');
    if (sp) {
      const [a, b] = sp.split(':').map(Number),
        ci = cn(ref);
      if (ci < a || ci > b) row.setAttribute('spans', Math.min(a, ci) + ':' + Math.max(b, ci));
    }
    while (c.firstChild) c.removeChild(c.firstChild);
    c.setAttribute('t', 'inlineStr');
    const is = doc.createElementNS(NS, 'is'),
      t = doc.createElementNS(NS, 't');
    t.setAttributeNS(XN, 'xml:space', 'preserve');
    t.textContent = text;
    is.appendChild(t);
    c.appendChild(is);
    return true;
  };
  let n = 0,
    ana = 0;
  const by = new Map();
  for (const x of items) {
    if (!by.has(x.sn)) by.set(x.sn, []);
    by.get(x.sn).push(x);
  }
  for (const [sn, L] of by) {
    const e = SH.find(x => x.getAttribute('name') === sn),
      p = e && pathOf(e),
      f = p && zip.file(p);
    if (!f) continue;
    const doc = P.parseFromString(await f.async('string'), 'application/xml');
    let ch = false;
    for (const x of L) {
      if (x.wLoc !== false && x.loc && put(doc, x.col + x.r, x.loc)) {
        n++;
        ch = true;
      }
      if (x.wFmt && put(doc, x.col + (x.r - 1), x.wFmt)) {
        n++;
        ch = true;
      }
    }
    if (ch) zip.file(p, ser(doc), { createFolders: false });
  }
  const AE = SH.find(x => /ANALYS|วิเคราะห์/i.test(x.getAttribute('name') || '')),
    ap = AE && pathOf(AE),
    af = ap && zip.file(ap);
  if (af && n) {
    const sf = zip.file('xl/sharedStrings.xml'),
      SST = sf
        ? [
            ...P.parseFromString(await sf.async('string'), 'application/xml').getElementsByTagNameNS(
              NS,
              'si',
            ),
          ].map(si => [...si.getElementsByTagNameNS(NS, 't')].map(t => t.textContent).join(''))
        : [];
    const doc = P.parseFromString(await af.async('string'), 'application/xml'),
      txt = c => {
        const t = c.getAttribute('t'),
          v = c.getElementsByTagNameNS(NS, 'v')[0];
        if (c.getElementsByTagNameNS(NS, 'f')[0]) return '';
        if (t === 's') return v ? SST[+v.textContent] || '' : '';
        if (t === 'inlineStr') return [...c.getElementsByTagNameNS(NS, 't')].map(q => q.textContent).join('');
        if (t === 'str') return v ? v.textContent : '';
        return '';
      };
    let ch = false;
    const cells = [...doc.getElementsByTagNameNS(NS, 'c')];
    for (const x of items) {
      const re = new RegExp('^' + String(x.code).replace(/[-]/g, '\\-') + '(?:\\s|\\(|$)', 'i'),
        nm = anaName(x.code, x.loc, x.fmt, x.sn),
        c = cells.find(q => re.test(txt(q).trim()));
      if (!c || txt(c).trim() === nm) continue;
      while (c.firstChild) c.removeChild(c.firstChild);
      c.setAttribute('t', 'inlineStr');
      const is = doc.createElementNS(NS, 'is'),
        t = doc.createElementNS(NS, 't');
      t.setAttributeNS(XN, 'xml:space', 'preserve');
      t.textContent = nm;
      is.appendChild(t);
      c.appendChild(is);
      ana++;
      ch = true;
    }
    if (ch) zip.file(ap, ser(doc), { createFolders: false });
  }
  if (!n) return { buf, n: 0, ana: 0 };
  return { buf: u8buf(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })), n, ana };
}
/* ก่อนเติม (เมื่อมีฐานข้อมูลจอ): จอที่ช่องสถานที่ยังว่าง และ Playlist / ฐานข้อมูลจอมีชื่อแล้ว → ใส่ให้ (ไม่ทับชื่อที่มีอยู่) */
let LOC0 = null;
async function autoLoc(list) {
  const R = { go: [] };
  const D = sdb();
  if (!D || !DB.length) return R;
  const P = new Map(nsPl().map(x => [x.k, x]));
  const src = k => {
    const x = P.get(k);
    if (x && x.loc) return [x.loc, 'Playlist'];
    const r = D.rows.find(z => z.k === k && z.loc);
    return r ? [r.loc, 'ฐานข้อมูลจอ'] : null;
  };
  for (let i = 0; i < list.length; i++) {
    const f = list[i];
    let B = [];
    try {
      B = nsBlank(f);
    } catch (_) {
      B = [];
    }
    const it = B.map(b => {
      const s = src(b.k);
      return s ? { ...b, loc: s[0], from: s[1] } : null;
    }).filter(Boolean);
    if (!it.length) continue;
    let W = null;
    try {
      W = await nsLocWrite(f.buf, it);
    } catch (_) {
      W = null;
    }
    if (!W || !W.n) continue;
    list[i] = { ...f, buf: W.buf, nd: null };
    for (const x of it) R.go.push({ name: f.name, code: x.code, sn: x.sn, loc: x.loc, from: x.from });
  }
  return R;
}
const locTxt = L =>
  !L || !L.go.length
    ? []
    : [
        '',
        `ใส่ชื่อสถานที่ของจอ (ก่อนเติม — ช่องที่ยังว่าง) ${L.go.length} จอ`,
        ...L.go.map(d => `  ${d.code}: ${amvNm(d.name)} › ${d.sn} → ${d.loc} (จาก${d.from})`),
        '',
      ];
const locHTML = L =>
  !L || !L.go.length
    ? ''
    : alertHTML(
        'ok',
        `ใส่ชื่อสถานที่ให้จอที่ยังไม่มีชื่อแล้ว ${L.go.length} จอ`,
        `<ul>${L.go.map(d => `<li><b>${esc(d.code)}</b> ${esc(d.loc)} · ใบ${esc(amvNm(d.name))} · ชีต ${esc(d.sn)} <small>(จาก${esc(d.from)})</small></li>`).join('')}</ul><p class="hint">ใส่เฉพาะช่องสถานที่ที่ยังว่าง และชื่อจอในชีต Analysis • ชื่อที่มีอยู่แล้วไม่เปลี่ยน</p>`,
      );
/* อ่านชื่อจอจากโฟลเดอร์ที่ระบบจำไว้ (Gallary / โฟลเดอร์แยกรูป / โฟลเดอร์เทียบจอ) หรือเลือกใหม่ → NWS.fold • จดชื่อลงฐานข้อมูลจอให้จอที่ยังไม่มีชื่อ */
async function nsFold(pick, quiet) {
  if (!FSA) {
    if (!quiet) {
      MQN = 'warn';
      note = NOFSA;
    }
    return;
  }
  const hs = [];
  let st = null;
  try {
    if (!pick)
      for (const key of ['pzn', 'cmp', 'pic']) {
        const h = await HDB.get(key).catch(() => null);
        if (!h || hs.some(x => x.name === h.name)) continue;
        if (await fsHas(h, 'read')) hs.push(h);
        else if (!st) st = h;
      } /* 5.5.95: ไม่ขอสิทธิ์ผ่านกล่องเล็กของ Chrome — ไม่มีโฟลเดอร์ที่ได้สิทธิ์ → เปิดหน้าต่างเลือกที่โฟลเดอร์เดิม */
    if (!hs.length) {
      if (quiet) return;
      hs.push(await showDirectoryPicker({ id: 'nwfd', mode: 'read', ...fsAt(st) }));
    }
  } catch (e) {
    if (quiet || (e && e.name === 'AbortError')) return;
    MQN = 'warn';
    note = 'เลือกโฟลเดอร์ไม่ได้';
    return;
  }
  const M = new Map();
  for (const h of hs) {
    let X = null;
    try {
      X = await nsNameScan(h, quiet);
    } catch (_) {
      X = null;
    }
    if (X) for (const [k, v] of X) if (!M.has(k) || v.o > M.get(k).o) M.set(k, v);
  }
  NWS.fold = M;
  NWS.fdirs = hs.map(h => h.name);
  NWS.fv = (NWS.fv || 0) + 1;
  NWS.blank = null;
  const D = sdb();
  let nd = 0;
  if (D) {
    for (const r of D.rows) {
      const x = M.get(r.k);
      if (!x) continue;
      if (!r.loc && x.loc) {
        r.loc = x.loc;
        nd++;
      }
      if (!r.fmt && x.fmt) r.fmt = x.fmt;
    }
    if (nd) {
      D.at = Date.now();
      store.set('ps_sdb', JSON.stringify(D));
      SDQ = null;
    }
  }
  if (quiet) return;
  MQN = M.size ? 'find' : 'warn';
  note = M.size
    ? `อ่านชื่อจอจากโฟลเดอร์ ${hs.map(h => '“' + h.name + '”').join(', ')} แล้ว พบ ${M.size.toLocaleString()} จอ${nd ? ` • จดชื่อสถานที่ลงฐานข้อมูลจอ ${nd} จอ` : ''}`
    : `ไม่พบโฟลเดอร์จอที่มีรหัส DGT / ID ใน ${hs.map(h => '“' + h.name + '”').join(', ')} — กด “เลือกโฟลเดอร์อื่น” แล้วเลือก Gallary หรือโฟลเดอร์เทียบจอ`;
}
/* 5.5.92: จอที่ชื่อในหัวตารางไม่ตรงกับชื่อโฟลเดอร์จอ — สถานที่ต่าง (ไม่นับช่องว่าง / ขีด) หรือ Format ต่าง / ว่าง • Format แบบ Playlist (_43) แก้เป็น 43 แม้ไม่มีโฟลเดอร์ */
const nwNz = s =>
  String(s || '')
    .replace(/[\s\/\\:*?"<>|]+/g, '')
    .replace(/[–—]/g, '-')
    .toLowerCase(); /* ไม่นับช่องว่าง และตัวอักษรที่ชื่อโฟลเดอร์ใช้ไม่ได้ (/ : ? …) */
function nsDiff(f) {
  const nd = nsNd(f),
    S = (nd.S || []).filter(z => z.media && PKGS.has(z.media) && (z.codes || []).length);
  if (!S.length) return [];
  let wb;
  try {
    wb = XLSX.read(f.buf, { type: 'array', sheetRows: 16, sheets: S.map(z => z.sn) });
  } catch (_) {
    return [];
  }
  const out = [],
    E = XLSX.utils.encode_cell;
  for (const z of S) {
    const ws = wb.Sheets[z.sn];
    if (!ws || !ws['!ref']) continue;
    const M = ws['!merges'] || [],
      tx = (c, r) => {
        const q = ws[E({ c, r })];
        return q && q.v != null ? String(q.v).trim() : '';
      },
      inM = (c, r) =>
        M.some(m => m.s.c <= c && c <= m.e.c && m.s.r <= r && r <= m.e.r && !(m.s.c === c && m.s.r === r)),
      rg = XLSX.utils.decode_range(ws['!ref']);
    for (let c = 1; c <= Math.min(rg.e.c, 600); c++)
      for (let r = 8; r <= 11; r++) {
        const v = tx(c, r);
        if (!v || /\s/.test(v)) continue;
        const k = nsK(v);
        if (!k || k !== sdbK(v)) continue;
        const cl = tx(c, r + 2),
          fr = tx(c, r + 1),
          cf = nsFmt(fr),
          F = NWS.fold && NWS.fold.get(k),
          why = [];
        let nl = null,
          nf = null;
        if (cl && F && F.loc && nwNz(cl) !== nwNz(F.loc) && !inM(c, r + 2)) {
          nl = F.loc;
          why.push('loc');
        }
        const rf = fr.replace(/^\(+|\)+$/g, '').trim(),
          wf = F && F.fmt ? F.fmt : /^_/.test(rf) ? cf : '';
        if (
          wf &&
          rf.replace(/\s+/g, '').replace(/:/g, '-').toLowerCase() !== wf.replace(/\s+/g, '').toLowerCase() &&
          !/^=/.test(fr) &&
          !inM(c, r + 1)
        ) {
          nf = wf;
          why.push(F && F.fmt ? 'fmt' : 'us');
        }
        if (why.length)
          out.push({
            name: f.name,
            sn: z.sn,
            col: XLSX.utils.encode_col(c),
            r: r + 3,
            code: v,
            k,
            curLoc: cl,
            curFmt: fr,
            newLoc: nl,
            newFmt: nf,
            why,
            src: F ? F.src : '',
            key: f.name + '|' + z.sn + '|' + k,
          });
        break;
      }
  }
  return out;
}
const nsDiffAll = () => {
  const s = ckSig() + '|' + (NWS.fv || 0);
  if (NWS.diff && NWS.diff.sig === s) return NWS.diff.L;
  const L = [];
  for (const f of TC) {
    try {
      L.push(...nsDiff(f));
    } catch (_) {}
  }
  NWS.diff = { sig: s, L };
  return L;
};
const nwDsel = x =>
  NWS.dsel.has(x.key)
    ? NWS.dsel.get(x.key)
    : !x.why.includes('loc') &&
      !!x.curFmt; /* ค่าเริ่ม: Format ที่เขียนต่าง (เช่น _43) แก้ให้เลย • ชื่อสถานที่ต่าง / ช่อง Format ว่าง ให้เลือกเอง */
/* จอในใบเช็คชุดนี้ที่ช่องสถานที่ยังว่าง (เก็บไว้ตามชุดใบเช็ค) */
const nsBlankAll = () => {
  const s = ckSig();
  if (NWS.blank && NWS.blank.sig === s) return NWS.blank.L;
  const L = [];
  for (const f of TC) {
    try {
      L.push(...nsBlank(f));
    } catch (_) {}
  }
  NWS.blank = { sig: s, L };
  return L;
};
const blkTxt = B =>
  [
    'รายงานใบเปล่าเดือนใหม่' + (B.mon ? ' (' + B.mon + ')' : ''),
    `ทำจากใบเช็ค ${B.res.length} ไฟล์ • ทำได้ ${B.ok} ไฟล์`,
    ...B.res.flatMap(r => [
      '',
      r.name + (r.mx ? ' (วันที่ล่าสุดในใบเดิม ' + thd(s2d(r.mx)) + ')' : ''),
      ...r.rep.map(x => '  ' + x[0] + ' | ' + x[1]),
    ]),
  ].join('\r\n');
const $ = s => document.querySelector(s),
  esc = s =>
    String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const TABS = [
  ['dat', '① ข้อมูล'],
  ['pl', '② แก้ไขรายจอ'],
  ['tl', '③ แก้ทุกจอ'],
  ['fl', '④ เติมใบเช็ครูป'],
];
const OP = {
  media: 'ทั้งหมด',
  sort: 'orig',
  newOnly: false,
  dedupe: true,
  off: false,
  hand: true,
  base: '',
  r2: 'cont',
  arr: true,
  arrMk: true,
  arrSort: true,
};
let DB = [],
  tab = 'home',
  fm = 'ทั้งหมด',
  q = '',
  cs = null,
  C = [],
  last = null,
  note = '',
  dirty = 0;
const FSA =
  typeof window.showDirectoryPicker === 'function'; /* บันทึกทับไฟล์เดิมได้เฉพาะ Chrome / Edge บนคอม */
/* 5.5.95: โฟลเดอร์ที่จำไว้ แต่ Chrome ยังไม่ให้สิทธิ์ในรอบนี้ — ไม่ขอผ่านกล่องเล็กข้างแถบที่อยู่ (บางเครื่องกล่องไม่ขึ้น กดบันทึกแล้วค้างที่ “ยังไม่ได้คำตอบจาก Chrome”)
   เปิดหน้าต่างเลือกโฟลเดอร์ที่โฟลเดอร์เดิมแทน → กด “เลือกโฟลเดอร์” แล้ว Chrome ถามกลางจอ • โฟลเดอร์ที่ให้สิทธิ์แล้ว (เช่น “อนุญาตทุกครั้ง”) ใช้ต่อได้เลยเหมือนเดิม */
const fsHas = async (d, mode) => {
    try {
      return !!d && (await d.queryPermission({ mode })) === 'granted';
    } catch (_) {
      return false;
    }
  },
  fsAt = d => (d && !d.vdir ? { startIn: d } : {});
/* 5.5.96: โฟลเดอร์ที่จะบันทึกผลการเติม — last.dst = {name, n: ใบที่ชื่อตรงในโฟลเดอร์นั้น, miss: ไม่มีใบไหนเลย (อาจเป็นโฟลเดอร์รอบก่อน)} • {} = ยังไม่เคยเลือก
   ตรวจชื่อไฟล์ได้เมื่อ Chrome ให้สิทธิ์โฟลเดอร์นั้นอยู่แล้ว (ไม่ถามสิทธิ์เอง) */
async function svDst() {
  const L = last;
  if (!FSA || !L) return;
  let d = CKDIR;
  if (!d) d = await HDB.get('ck').catch(() => null);
  const D = {};
  if (d) {
    D.name = d.name;
    if (await fsHas(d, 'read')) {
      const ns = L.res.filter(r => r.blob).map(r => r.name);
      let n = 0;
      for (const x of ns) {
        try {
          await d.getFileHandle(x);
          n++;
        } catch (_) {}
      }
      D.n = n;
      D.miss = ns.length > 0 && n === 0;
    }
  }
  if (last === L && !L.dst) {
    L.dst = D;
    if (tab === 'res') view();
  }
}
const r5dst = () => {
  const D = last.dst;
  if (!D) return '';
  if (!D.name)
    return `<div class="r5dst">${IC.folder}<span>เลือกโฟลเดอร์ใบเช็คของรอบนี้ ครั้งต่อไประบบจำไว้ให้</span></div>`;
  if (D.miss)
    return `<div class="r5dst wr">${IC.folder}<span>โฟลเดอร์ที่จำไว้ <b>${esc(D.name)}</b> ไม่มีใบนี้ (อาจเป็นรอบก่อน) — เลือกโฟลเดอร์ของรอบนี้</span></div>`;
  return `<div class="r5dst">${IC.folder}<span>บันทึกลงโฟลเดอร์ <b>${esc(D.name)}</b></span><button class="linkb" data-a="savedir" data-k="pick">เลือกโฟลเดอร์อื่น</button></div>`;
};
let CKDIR = null;
const HDB = {
  p: null,
  db() {
    return (
      this.p ||
      (this.p = new Promise((ok, no) => {
        const r = indexedDB.open('ps_fs', 1);
        r.onupgradeneeded = () => r.result.createObjectStore('h');
        r.onsuccess = () => ok(r.result);
        r.onerror = () => no(r.error);
      }))
    );
  },
  async get(k) {
    const d = await this.db();
    return new Promise(ok => {
      const q = d.transaction('h').objectStore('h').get(k);
      q.onsuccess = () => ok(q.result || null);
      q.onerror = () => ok(null);
    });
  },
  async set(k, v) {
    const d = await this.db();
    return new Promise(ok => {
      const t = d.transaction('h', 'readwrite');
      t.objectStore('h').put(v, k);
      t.oncomplete = () => ok();
      t.onerror = () => ok();
    });
  },
}; /* จำโฟลเดอร์ใบเช็คไว้ในเครื่องนี้ */
const isoD = d =>
  d.getUTCFullYear() +
  '-' +
  String(d.getUTCMonth() + 1).padStart(2, '0') +
  '-' +
  String(d.getUTCDate()).padStart(2, '0');
/* 5.5.53: ไฟล์ที่เปิดค้างใน Excel (มีไฟล์ ~$ชื่อไฟล์ ในโฟลเดอร์) เขียนทับไม่ได้ — ถามก่อนบันทึก ไม่ให้บันทึกได้ครึ่ง ๆ • errN = ชื่อข้อผิดพลาดที่บอกในข้อความ */
async function xlOpen(dir, names) {
  const out = [];
  for (const n of names) {
    for (const t of ['~$' + n, ...(String(n).length >= 10 ? ['~$' + String(n).slice(2)] : [])]) {
      try {
        await dir.getFileHandle(t);
        out.push(n);
        break;
      } catch (_) {}
    }
  }
  return out;
}
async function xlAsk(dir, names) {
  const L = await xlOpen(dir, names);
  return (
    !L.length ||
    confirm(
      `ไฟล์นี้เปิดอยู่ใน Excel (เจอไฟล์ ~$ ในโฟลเดอร์ “${dir.name}”):\n${L.join('\n')}\n\nไฟล์ที่เปิดอยู่ ระบบเขียนทับไม่ได้ — ปิดไฟล์ใน Excel ก่อน แล้วกด OK เพื่อบันทึก\n(กด Cancel = ยังไม่บันทึก ไม่มีไฟล์ไหนถูกแก้)`,
    )
  );
}
const errN = e => {
  const n = e && e.name;
  return n && n !== 'Error' ? n : String((e && e.message) || e || '');
};
/* 5.5.62: รายละเอียดเมื่อเลือกโฟลเดอร์ / ขอสิทธิ์แก้ไฟล์ไม่ได้ — ให้ผู้ใช้ส่งภาพมาให้ผู้ดูแลดูได้ */
const pkInfo = (e, t0) => {
  const v = navigator.userAgent.match(/(Edg|Chrome)\/(\d+)/) || [];
  let f = '';
  try {
    f = window.top !== window.self ? ' • เปิดอยู่ในกรอบ' : '';
  } catch (_) {
    f = ' • เปิดอยู่ในกรอบ';
  }
  return `${typeof e === 'string' ? e : errN(e) + (e && e.message && e.message !== errN(e) ? ': ' + e.message : '')}${t0 ? ` • ${((Date.now() - t0) / 1000).toFixed(1)} วินาที` : ''} • ${v[1] === 'Edg' ? 'Edge' : v[1] ? 'Chrome' : 'เบราว์เซอร์'} ${v[2] || ''}${location.protocol === 'file:' ? ' • เปิดจากไฟล์ในเครื่อง' : ''}${f}`;
};
const xlWhy = W => (W.length ? ' — ' + W.map(([n, e]) => n + (e ? ' (' + e + ')' : '')).join(', ') : '');
const saveBlob = (n, d) => {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([d]));
  a.download = n;
  document.body.appendChild(a);
  a.click();
  setTimeout(() => {
    URL.revokeObjectURL(a.href);
    a.remove();
  }, 1500);
};
/* วันที่จาก Excel: แปลงแบบ UTC กันวันเลื่อน 1 วันในเขตเวลาไทย */
const fdU = d =>
  String(d.getUTCDate()).padStart(2, '0') +
  '-' +
  'JanFebMarAprMayJunJulAugSepOctNovDec'.substr(d.getUTCMonth() * 3, 3) +
  '-' +
  String(d.getUTCFullYear()).slice(2);
const fd = v => {
  if (typeof v === 'number' && v > 20000 && v < 80000)
    return fdU(new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 864e5));
  if (v instanceof Date) {
    const d = new Date(v.getTime() + 432e5);
    return fdU(new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate())));
  }
  return cl(v);
};
const isNew = r => /ขึ้นใหม่/.test(r.st || '');
const stable = rows => [...rows.filter(r => !r.off), ...rows.filter(r => r.off)];
function fixMetro(s) {
  if (s.m !== 'MetroLED') return s;
  let v = 0,
    ps = '',
    pe = '';
  for (const r of s.rows) {
    if (/^Version$/i.test(r.ad.trim())) {
      v++;
      continue;
    }
    if (v >= 2) r.off = true;
    if (r.s || r.e) {
      ps = r.s;
      pe = r.e;
    } else {
      r.s = ps;
      r.e = pe;
    }
  }
  s.rows = stable(s.rows.filter(r => !/^Version$/i.test(r.ad.trim())));
  return s;
}
function fromData(D) {
  const T = D.t;
  DB = D.s.map(s => ({
    m: s[0],
    c: s[1],
    n: s[2],
    f: s[3],
    ed: 0,
    rows: D.r
      .slice(s[4], s[4] + s[5] + s[6])
      .map((r, i) => ({
        ad: T[r[0]],
        ty: T[r[1]],
        len: r[2],
        cnt: r[3],
        st: T[r[4]],
        s: T[r[5]],
        e: T[r[6]],
        note: T[r[7]],
        off: i >= s[5],
      })),
  }));
  DB = DB.map(fixMetro);
}
/* ---------- Signature Max / Show DC: กติกาจากหมายเหตุ “ไม่ออน …” และ “ออนเฉพาะ …” ---------- */
const SIGAL = {
  'So BKK -H-V-': ['SO', 'SOBKK', 'SOBANGKOK'],
  'Twin Tube': ['TWT', 'TWINTUBE'],
  PrudentialSathorn: ['สาทร', 'สาธร', 'TWTPLUS', 'PRUDENTIAL', 'PRUDENTIALSATHORN', 'SATHORN', 'SAINTLOUIS'],
  'Air Traveller Gateway': ['AOT'],
  'The Big Y': ['BIGY', 'THEBIGY'],
  'Ploenchit Interchange': ['PJ', 'PLOENCHIT'],
  'At Narong Interchange': ['AN', 'NARONG', 'ATNARONG'],
  'Exchange Tower': ['EXT', 'EXCHANGE', 'EXCHANGETOWER'],
  'Exchange Tower (SM)': ['EXT', 'EXCHANGE', 'EXCHANGETOWER'],
  'Exchange Tower (SM) 2': ['EXT', 'EXCHANGE', 'EXCHANGETOWER'],
  Base: ['BASE'],
  ShowDC: ['SDC', 'SHOWDC', 'BRAVO', 'BRAVOBKK'],
  'Dusit Central Park': ['DS', 'DUSIT', 'CENTRALPARKDUSIT'],
};
const ntk = t =>
  String(t)
    .toUpperCase()
    .replace(/^\s*(จอ|แอร์)+/, '')
    .replace(/[^A-Z0-9฀-๿]/g, '');
const ntoks = seg => {
  const out = [];
  for (const p of seg.split(/[,\/]+/)) {
    const w = p.trim();
    if (!w) continue;
    out.push(ntk(w));
    for (const x of w.split(/\s+/)) out.push(ntk(x));
  }
  return out.filter(Boolean);
};
/* 5.5.60: หมายเหตุที่ระบุชื่อหนังหลายเรื่อง เช่น “A_30s ออนเฉพาะ สาธร และ B_15s ออนเฉพาะ Twin Tube” / “ออนเฉพาะ SDC / AOT 15 วินาที จออื่นออน C_30s”
   → แต่ละประโยคใช้กับหนังที่เขียนไว้หน้าประโยคนั้นเท่านั้น • ประโยคที่บอกความยาว (15 วินาที) ใช้กับหนังความยาวนั้น • “จออื่นออน <หนัง>” = หนังเรื่องนั้นออนจอที่ไม่อยู่ในรายการ “ออนเฉพาะ”
   (เดิมอ่านประโยคแรกประโยคเดียว → หนัง 15s ที่ระบุให้ลง Twin Tube ไม่ลง และหนัง 30s ของ “จออื่นออน” ไม่ลงจออื่น) */
const FILMRE = /[A-Za-z0-9#][\w#.+&-]*_\d+s(?![A-Za-z0-9])/gi,
  fnm = t =>
    String(t)
      .toUpperCase()
      .replace(/[^A-Z0-9]/g, '');
function noteFilm(al, r, n) {
  const F = [...n.matchAll(FILMRE)];
  if (!F.length) return null;
  const M = [
    ...n.matchAll(
      /ไม่ออน(?:แอร์|จอ)*|ยกเว\u0e49+น(?:จอ)?|(?:(?:ออน|ขึ้น)?เ?ฉพาะ|(?:ออน|ขึ้น)(?:แอร์)?\s*(?:แค่|เพียง))(?:จอ)?/g,
    ),
  ];
  if (!M.length) return null;
  const me = fnm(r.ad),
    len = +r.len || 0,
    only = [];
  let pe = 0;
  for (let i = 0; i < M.length; i++) {
    const m = M[i],
      at = m.index,
      e = at + m[0].length,
      nx = i + 1 < M.length ? M[i + 1].index : n.length,
      nf = F.find(f => f.index >= e),
      sub = F.filter(f => f.index >= pe && f.index < at).pop();
    pe = e;
    let L = n
      .slice(e, Math.min(nx, nf ? nf.index : n.length))
      .split('//')[0]
      .split(/จออื่น/)[0];
    const dm = L.match(/(\d+)\s*(?:วินาที|วิ|sec)/i);
    L = L.replace(/\d+\s*(?:วินาที|วิ|sec)/gi, ' ');
    const t = ntoks(L);
    if (!t.some(x => ALLAL.has(x))) continue;
    const hit = t.some(x => al.includes(x)),
      k = /^ไม่ออน/.test(m[0]) ? 'not' : /^ยกเว/.test(m[0]) ? 'exc' : 'only';
    if (k === 'only') only.push(hit);
    if (sub ? fnm(sub[0]) !== me : dm && len && +dm[1] !== len) continue;
    return k === 'only' ? !hit : hit;
  }
  const o = n.match(/จออื่น\s*ๆ?\s*(?:ออน|ใช้|เป็น)?\s*([A-Za-z0-9#][\w#.+&-]*_\d+s)/i);
  if (o && fnm(o[1]) === me && only.length) return only.some(Boolean);
  return false;
}
function noteSkip(scr, r) {
  const al = SIGAL[scr.c];
  if (!al) return false;
  const n = String(r.note || '');
  {
    const v = noteFilm(al, r, n);
    if (v !== null) return v;
  }
  let m = n.match(/ไม่ออน(?:แอร์|จอ)*\s*(.*)/);
  if (m) return ntoks(m[1].split('//')[0]).some(t => al.includes(t));
  m = n.match(/ยกเว\u0e49+น(?:จอ)?\s*(.*)/);
  if (m)
    return ntoks(m[1].split('//')[0].split(/ชดเชย/)[0]).some(t =>
      al.includes(t),
    ); /* “ทุกจอยกเว้น SO TWT สาทร” / “ออนทุกจอยกเว้น THE BIGY” (ชื่อย่อจอ) → ไม่ใส่ในจอที่ยกเว้น (เขียนผิดเป็น ยกเว้้น ก็อ่านได้) */
  m = n.match(/(?:(?:ออน|ขึ้น)?เ?ฉพาะ|(?:ออน|ขึ้น)(?:แอร์)?\s*(?:แค่|เพียง))(?:จอ)?\s*(.*)/);
  if (m) {
    /* 5.6.5: “ออนแค่ BASE,AOT” = ออนเฉพาะ */ const t = ntoks(m[1].split('//')[0]);
    return t.some(x => ALLAL.has(x)) && !t.some(x => al.includes(x));
  }
  return false;
}
const ALLAL = new Set(Object.values(SIGAL).flat());
/* 4.1.2: งาน Freeze Screen = จำนวนครั้ง 0 และหมายเหตุ/ชื่อมีคำว่า Freeze (ขึ้นจอเฉพาะช่วงเวลา)
   5.5.78: หัวหน้าให้ใส่สินค้า Freeze Screen ด้วย → ใส่ทุกเรื่องอัตโนมัติ (รวมเรื่องใหม่วันต่อไป) • เรื่องที่ผู้ใช้เอาติ๊กออกเก็บใน FRZOUT (ps_frzout) */
let FRZOUT = new Set();
const isFrz = r => r.cnt === 0 && /freeze/i.test(String(r.note || '') + ' ' + String(r.ad || ''));
const frzIn = ad => !FRZOUT.has(String(ad).trim());
const frzOn = r => isFrz(r) && frzIn(r.ad);
const sigNoCnt = (scr, r) => !!SIGAL[scr.c] && r.cnt == null && !String(r.note || '').trim(); /* 5.5.15 */
const skipRow = (scr, r) =>
  SIGAL[scr.c] ? noteSkip(scr, r) || sigNoCnt(scr, r) : r.cnt === 0 && !MTP.test(r.ad.trim()) && !frzOn(r);
/* ไฟล์ Playlist แบบ Signature Max: 1 ชีต = 1 จอ หัวตารางมีคำว่า หนังโฆษณา และ “รายการปลด” แยกส่วนที่ถอดแล้ว */
const SIGCODE = { 'Exchange Tower': 'Exchange Tower (SM)', 'Exchange Tower (2)': 'Exchange Tower (SM) 2' };
/* ไฟล์แบบ Signature Max / Show DC / BKJ: 1 ชีต = 1 จอ หัวตารางมีคำว่า หนังโฆษณา และ “รายการปลด” แยกส่วนที่ถอดแล้ว */
/* ---------- 4.4: Playlist ห้าง / อาคาร (ใบเช็คจอในห้าง) และ NTW ----------
   ชื่อสื่อจากชื่อไฟล์ • cont = หนัง Content ของห้าง (เลขที่ PB = Content): 'hash' ใส่ # (แบบที่ทีมทำ) / 'skip' ไม่ลงใบเช็ค
   pre / suf = ตัดคำหน้า-ท้ายชื่อหนังที่ Playlist ใส่แต่ใบเช็คไม่ใส่ (auto = คำหน้าที่ซ้ำกันเกือบทุกเรื่องในจอนั้น)
   day = ส่งมาเกือบทุกวัน (ใช้กำหนดวันเมื่อเติมหลายวันแต่ไม่มีไฟล์สรุปรายการหนังแยกจอ) • NTW / Customize Looker: รู้จักไฟล์ ยังไม่มีใบเช็ค */
const VEN = [
  { k: 'NTW', re: /\bNTW\b/i, ntw: 1 },
  { k: 'Customize Looker', re: /Customize[\s_]*Looker/i, ntw: 1 },
  { k: 'Central Network', re: /Central\s*Network/i, cont: 'skip', keep: /^W98$/i },
  { k: 'Parc Paragon / Interchange', re: /Parc\s*Paragon/i, cont: 'hash' },
  { k: 'EMS 5M', re: /EMS\s*5M/i, cont: 'hash', pre: /^EMS_5M_/i },
  { k: 'LIDO Connect', re: /LIDO/i, cont: 'hash', suf: /_LIDO$/i },
  { k: 'Paragon Max', re: /Paragon\s*Max/i, cont: 'skip', pre: 'auto' },
  { k: 'Siam Paragon Facade', re: /Fa[cç]ade/i, cont: 'hash', pre: /^PRGFC_/i },
  { k: 'Siam Paragon In Mall', re: /Paragon\s*in\s*mall/i, cont: 'skip' },
  { k: 'Nextopia', re: /Nextopia/i, cont: 'hash', pre: /^NEX_/i },
  { k: 'The District EM', re: /District\s*EM/i, cont: 'hash' },
  { k: 'The Panoramix', re: /Panoramix/i, cont: 'skip' },
  { k: 'UOB Live', re: /UOB\s*Live/i, cont: 'hash', pre: /^UOB_LIVE_/i },
];
const venOf = fn => VEN.find(v => v.re.test(String(fn || ''))) || null,
  VSKIP = /^(ต้นฉบับ|รายการหนังประจำวัน|รายการหนังรายจอ|รายการหนัง\s*NTW|สูตร|Dropdown|pack$|บันทึก)/i,
  VSECT_OFF = /^(AD\.?\s*ออก|Ads?\.?\s*(ออก|ถอด)|Remove\s*Ads|รายการ\s*(ปลด|ถอด))/i;
const venPre = rows => {
  const U = [...new Set(rows.map(r => r.ad))],
    c = new Map();
  for (const a of U) {
    const p = a.split('_');
    for (let i = 1; i < p.length; i++) {
      const k = p.slice(0, i).join('_') + '_';
      c.set(k, (c.get(k) || 0) + 1);
    }
  }
  let best = '';
  for (const [k, n] of c) if (n >= Math.max(3, U.length * 0.8) && k.length > best.length) best = k;
  return best;
};
function parseVen(f, wb, V, I) {
  let L = isSectWb(wb)
    ? parseSect(XLSX.read(f.buf, { type: 'array', cellStyles: true }), f.name, I, { ven: 1, media: V.k })
    : parseSig(wb, V.k, null, { ven: 1 });
  L = L.filter(s => !VSKIP.test(String(s.c).trim()));
  for (const s of L) {
    s.m = V.k;
    s.c = String(s.c).trim();
    s.n = s.c;
    if (V.ntw) continue;
    const pre = V.pre === 'auto' ? venPre(s.rows) : '',
      none = r => {
        const m = String(r.note || '').match(/^None\s+(.+)$/i);
        return !!m && nrm(s.c).includes(nrm(m[1]));
      },
      keep = new Map();
    for (const r of s.rows) {
      if (!r.ad || JUNK.test(r.ad.trim()) || none(r)) continue;
      const ct =
        /^content/i.test(r.pb || '') || /^Content/i.test(r.ty || '') || /^Content/i.test(r.sec || '');
      if (ct && V.cont === 'skip' && !(V.keep && V.keep.test(s.c))) continue;
      /* 5.5.47: CTW 360 — ทีมลงหนัง Content ของจอ W98 (ไม่ใส่ #) */ let ad = r.ad;
      if (pre && ad.startsWith(pre)) ad = ad.slice(pre.length);
      else if (V.pre instanceof RegExp) ad = ad.replace(V.pre, '');
      if (V.suf) ad = ad.replace(V.suf, '');
      ad = ad.trim();
      if (!ad) continue;
      const x = {
        ...r,
        ad,
        ty: ct && V.cont !== 'skip' ? 'Content' : /^Content/i.test(r.ty || '') ? '' : r.ty,
        st: /สัญญาใหม่/.test(r.st || '') && !/ขึ้นใหม่/.test(r.st) ? 'ขึ้นใหม่ (สัญญาใหม่)' : r.st,
      };
      delete x.pb;
      delete x.sec;
      const o = keep.get(ad);
      if (!o || (o.off && !x.off)) keep.set(ad, x);
    } /* ชื่อซ้ำในจอเดียวกัน (เช่น เรื่องเดียว 24 แถว) เก็บแถวเดียว */
    s.rows = stable([...keep.values()]);
  }
  return L.filter(s => s.rows.length);
}
/* ใบเช็คจอในห้าง: ชีตแบบแถว 10 (ผลวิเคราะห์) จอที่อยู่ติดกันใช้รายชื่อหนังร่วมกัน • หาว่าเป็นสื่อไหนจากชื่อชีต/หัวชีต แล้วจับคู่กลุ่มจอใน Playlist */
const venK = (t, b) =>
  /PARAGON90|PARCPARAGON/.test(t)
    ? 'Parc Paragon / Interchange'
    : /FACADE|FAADE/.test(t)
      ? 'Siam Paragon Facade'
      : /NEXTOPIA/.test(t)
        ? 'Nextopia'
        : /MOTIONBLOCK|PARAGONMAX|LUXURYPARKING/.test(t)
          ? 'Paragon Max'
          : /SIAMPARAGONINMALL/.test(t)
            ? 'Siam Paragon In Mall'
            : /PANORAMIX/.test(t) || /CENTRALWORLDCONNECT/.test(b)
              ? 'The Panoramix'
              : /CENTRALWORLD360|CTW360|CENTRALNETWORK/.test(t)
                ? 'Central Network'
                : /LIDO/.test(t)
                  ? 'LIDO Connect'
                  : /EMWONDER|EMS5M/.test(t + b)
                    ? 'EMS 5M'
                    : /UOBLIVE/.test(t)
                      ? 'UOB Live'
                      : /THEDISTRICTEM|DISTRICTEMINMALL/.test(t)
                        ? 'The District EM'
                        : /^CENTRAL/.test(b) && /M[14]/.test(b) && CNM.some(x => x[0].test(b))
                          ? 'Central Network'
                          : ''; /* 4.4.1: ชีตห้าง Central ที่หัวชีตเลื่อนไปคอลัมน์ E (เช่น Chonburi) */
const VMAP = {
  'Siam Paragon In Mall': {
    m: [
      [/GLASSLIFTJEWEL/, ['Glass_Lift_GM', 'Glass Lift']],
      [/GLASSLIFT/, 'Glass Lift'],
      [/POSTER|PTS/, 'Poster LED'],
      [/DIRECTORY|SPD/, 'Directory70_30'],
      [/FASHION/, 'Fashion Hall'],
      [/CURVEJEWEL/, 'Jewel'],
      [/STARDOME/, 'Stardome'],
      [/BULKHEAD/, 'Bulkhead'],
      [/LIFTLOBBY|M3M5/, 'Lift,33x3'],
      [/TOILET|ห้องน้ำ/, 'M1_restroom'],
      [/LINK/, 'M Link'],
    ],
  },
  'Paragon Max': {
    col: 1,
    m: [
      [/PYLON/, 'Pylon @ Parking Entrance'],
      [/PARKINGENTRANCE/, 'Paragon Parking Entrance'],
      [/ENTRANCEBANNER/, 'Paragon Entrance Banner'],
      [/SKYWALK/, 'Siam Kempinski sky walk'],
      [/KEMPINSKI/, 'Siam Kempinski Entrance Wall'],
      [/ENTRANCEWALL/, 'Paragon Entrance Wall'],
      [/POLES|WALKWAY/, 'Walkway'],
      [/SIAMCENTER/, 'G Siam Center'],
      [/LUXURY/, 'Parking Luxury'],
    ],
  },
  'The Panoramix': {
    m: [
      [/ZEN/, 'Zen'],
      [/./, 'Panoramix & Pylon'],
    ],
  },
  'Central Network': {
    col: 1,
    none: 1,
    m: [
      [/W98/, 'W98'],
      [/./, 'CTW360'],
    ],
  },
  'The District EM': {
    m: [
      [/PYLON/, { all: ['Pylon PlanB', 'Pylon Em'] }],
      [/EMPORIUM/, 'Emporium'],
      [/EMQUARTIER/, 'Emquartier'],
      [/EMSPHERE/, 'Emsphere'],
    ],
  },
  'Parc Paragon / Interchange': {
    m: [
      [/INTERCHANGE/, 'Interchange21'],
      [/./, 'Parc Paragon'],
    ],
  },
};
const VKS = new Set(VEN.filter(v => !v.ntw).map(v => v.k));
/* 4.4.1: ใบเช็ค Central Network ชีตละห้าง — ชื่อชีต / ชื่อห้าง → ชื่อห้างใน Playlist (M1-Rama3, M4-Nakhonratchasima …) • หัวคอลัมน์ M1 / M4 / VDO Wall (= M4(3x1)) บอกกลุ่มจอ */
const CNM = [
  [/FLORESTA/, 'Phuket Floresta'],
  [/PHUKETFESTIVAL|FESTIVALPHUKET/, 'CentralPhuketFestival'],
  [/RAMA3/, 'Rama3'],
  [/RAMA9/, 'Rama9'],
  [/PINKLAO/, 'Pinklao'],
  [/LADPRAO/, 'Ladprao'],
  [/BANGNA/, 'Bangna'],
  [/WESTGATE/, 'Westgate'],
  [/EASTVILLE/, 'Eastville'],
  [/KORAT|NAKHONRATCHASIMA/, 'Nakhonratchasima'],
  [/MAHACHAI/, 'Mahachai'],
  [/CHIANGRAI/, 'Chiangrai'],
  [/CHONBURI/, 'Chonburi'],
  [/^CTW|CENTRALWORLD/, 'CTW'],
];
function venScreen(ws, sn, cn, k) {
  const L = DB.filter(s => s.m === k);
  if (!L.length) return null;
  const av = avCols(ws),
    cols = [];
  for (let c = cn; av.includes(c); c++) cols.push(c);
  const g = a => cl((ws[a] || {}).v),
    T = c => nrm([11, 12, 13, 14].map(r => g(n2col(c) + r)).join(' ')),
    head = nrm(sn) + T(cn - 1),
    R = VMAP[k],
    by = nm => L.find(s => nrm(s.c) === nrm(nm)),
    P = [];
  let cnx = false;
  if (k === 'Central Network') {
    const ml = CNM.find(x => x[0].test(head));
    if (ml)
      for (const c of cols) {
        const t = T(c),
          ty = /3X1|VDOWALL/.test(t) ? 'M4(3x1)' : /M4/.test(t) ? 'M4' : /M1/.test(t) ? 'M1' : '',
          s = ty && by(ty + '-' + ml[1]);
        if (s && !P.includes(s)) P.push(s);
      }
    cnx = P.length > 0;
  }
  if (k === 'Siam Paragon In Mall' && /M3M5|LIFTLOBBY/.test(head) && cols.length > 1)
    for (const c of cols) {
      const s = (/M5/.test(T(c)) && by('55x5')) || by('Lift,33x3');
      if (s && !P.includes(s)) P.push(s);
    } /* 4.4.2: ชีต M3M5 — คอลัมน์ M5 = กลุ่มจอ 55x5 ที่เหลือ = Lift,33x3 */
  const CS = {};
  if (R && !P.length)
    for (const c of R.col ? cols : [cn]) {
      const t = R.col ? T(c) + head : head;
      for (const [re, nm] of R.m)
        if (re.test(t)) {
          for (const s of nm && nm.all
            ? nm.all.map(by).filter(Boolean)
            : [[].concat(nm).map(by).find(Boolean)]) {
            if (s && R.col) CS[n2col(c)] = s;
            if (s && !P.includes(s)) P.push(s);
          }
          break;
        }
    } /* 4.4.2: ชื่อกลุ่มจอสำรอง (ไม่มีกลุ่มแรกใช้กลุ่มถัดไป) • 5.5.48: {all:[…]} = ใช้ทุกกลุ่มรวมกัน */
  if (!P.length) return L.length === 1 ? L[0] : null;
  if (P.length === 1) return cnx ? { ...P[0], noExit: 1 } : P[0];
  const seen = new Map(),
    rows = [],
    sc = r => (r.off ? 0 : 2) + (r.cnt === 0 ? 0 : 1);
  for (const s of P)
    for (const r of s.rows) {
      const i = seen.get(r.ad);
      if (i == null) {
        seen.set(r.ad, rows.length);
        rows.push(r);
      } else if (sc(r) > sc(rows[i])) rows[i] = r;
    } /* คอลัมน์ของหลายกลุ่มจอใช้รายชื่อร่วมกัน → รวมรายชื่อของทุกกลุ่ม • 5.5.48: เรื่องเดียวกันหลายกลุ่ม ใช้แถวที่ยังออน / จำนวนครั้งไม่เป็น 0 */
  const cov =
    R && R.none && !cnx && Object.keys(CS).length
      ? Object.fromEntries(Object.entries(CS).map(([L, s]) => [L, new Set(s.rows.map(r => r.ad))]))
      : null; /* 5.5.47: คอลัมน์ไหนเป็นจอไหน (ใส่ NONE) */
  return {
    m: k,
    c: P.map(s => s.c).join(' + '),
    n: P.map(s => s.n).join(' + '),
    f: '',
    ed: 0,
    pd: Math.max(0, ...P.map(s => s.pd || 0)),
    rows: stable(rows),
    ...(cnx ? { noExit: 1 } : {}),
    ...(cov ? { cov } : {}),
  };
}
function parseSig(wb, media, map, opt) {
  media = media || 'Signature Max';
  const out = [],
    ven = !!(opt && opt.ven);
  for (const sn of wb.SheetNames) {
    const ws = wb.Sheets[sn];
    if (
      !ws ||
      !(media === 'LA PlanB' ? LAT : ven ? /^รายการ(หนัง)?โฆษณา/ : /^รายการหนังโฆษณา/).test(
        cl((ws.A1 || {}).v),
      )
    )
      continue;
    const code = map ? map(sn) : media === 'Signature Max' ? SIGCODE[sn] || sn : sn;
    if (!code) continue;
    const R = XLSX.utils.decode_range(ws['!ref'] || 'A1');
    R.e.c = Math.min(R.e.c, 30);
    R.e.r = Math.min(R.e.r, 3000);
    const A = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', blankrows: true, range: R });
    const h = A.slice(0, 12).findIndex(r => r.some(x => cl(x) === 'หนังโฆษณา'));
    if (h < 0) continue;
    const H = A[h].map(x => cl(x)),
      ix = re => H.findIndex(x => re.test(x));
    const c = {
      ad: ix(/^หนังโฆษณา$/),
      ty: ix(/^Type$/i),
      len: ix(/^ความยาว/),
      cnt: ix(/^จำนวน\s*ครั้ง/),
      s: ix(/^วันเริ่มสัญญา/),
      e: ix(/^วันหมดสัญญา/),
      os: ix(/^เริ่ม\s*On-?Air/i),
      oe: ix(/^สิ้นสุด\s*On-?Air/i),
      st: ix(/^สถานะ/),
      note: ix(/^หมายเหตุ/),
    };
    if (ven) c.pb = ix(/^No\.?\s*PB|^เลขที่\s*PB/i);
    const g = (row, k) => (c[k] < 0 ? '' : row[c[k]]);
    let off = false;
    const rows = [];
    for (let r = h + 1; r < A.length; r++) {
      const row = A[r];
      if (row.some(x => /^รายการปลด/.test(cl(x)))) {
        off = true;
        continue;
      }
      const ad = cl(g(row, 'ad'));
      if (!ad || ad === 'หนังโฆษณา' || /^[\d.]+$/.test(ad) || /^เวลา\s/.test(ad)) continue;
      const st = cl(g(row, 'st')),
        cn = g(row, 'cnt');
      rows.push({
        ad,
        ty: cl(g(row, 'ty')),
        len: +g(row, 'len') || 0,
        cnt: cn === '' || cn == null ? null : +cn || 0,
        st,
        s: fd(g(row, 'os')) || fd(g(row, 's')),
        e: fd(g(row, 'oe')) || fd(g(row, 'e')),
        note: cl(g(row, 'note')),
        off: off || /^ถอด/.test(st),
        ...(ven ? { pb: cl(g(row, 'pb')) } : {}),
      });
    }
    if (rows.length) out.push({ m: media, c: code, n: sn, f: '', ed: 0, rep: 'screen', rows: stable(rows) });
  }
  return out;
}
/* Bangkok Jams รายวัน: ชีต BKJ ALL (BKJ1) • BKJ2-A • BKJ2-B
   5.5.57: Playlist BKJ2 ตั้งแต่ 13 พ.ย. 2569 เปลี่ยนชื่อชีต BKJ 2-A → BKJ 2-RED และ BKJ 2-B → BKJ 2-BLUE (จอชุดเดิมทุกจอ เทียบชีต pack แล้ว)
   ใช้รหัสเดิม BKJ2-A / BKJ2-B ต่อ — ใบเช็คชีต …JAM2_A / _R = A, _B = B เหมือนเดิม */
/* 5.5.97: หนังที่ Playlist ออนบางจอ — ช่อง Type เป็นจอทีละจอ (BKJ-14_… / BKJ2-45_…) ไม่ใช่ทั้งแพค (Bangkok Jams1 / BKJ 2-FULL)
   → r.scrs = เลขจอที่ออน [14, 15, …] (รวมทุกแถวของหนังเรื่องเดียวกัน เหลือแถวเดียว) • BKJ2: แถวรายจออยู่ในชีตรายการหนังรายวัน (ชีต BKJ 2-RED / BLUE ไม่มี) → เพิ่มให้ทั้ง A และ B
   ตอนเติม: ชีตที่ไม่มีจอนั้นเลย ไม่ใส่ • มีบางจอ ใส่ชื่อหนัง และใส่ 0 (พื้นเทา) ในช่องของจอที่ไม่ออน (สูตร % ของชีตนับ 0 เป็นตัวเลข จอนั้นจึงไม่ค้าง) */
const BKJSC = /^BKJ\s*2?\s*-\s*(\d{1,3})(?![\d])/i;
function bkjSome(L, wb) {
  const dn = wb.SheetNames.find(n => /รายการหนังรายวัน/.test(n) && /BKJ\s*2/i.test(n));
  if (dn && L.some(s => /^BKJ2-/.test(s.c))) {
    let D = [];
    try {
      D = parseSig(wb, 'Bangkok Jams', n => (n === dn ? 'BKJ2-D' : null));
    } catch (_) {
      D = [];
    }
    const per = ((D[0] || {}).rows || []).filter(r => BKJSC.test(String(r.ty || '').trim()));
    if (per.length)
      for (const s of L)
        if (/^BKJ2-/.test(s.c)) {
          const full = new Set(s.rows.map(r => String(r.ad || '').trim()));
          s.rows = stable([
            ...s.rows,
            ...per.filter(r => !full.has(String(r.ad || '').trim())).map(r => ({ ...r })),
          ]);
        }
  }
  for (const s of L) {
    const M = new Map();
    for (const r of s.rows) {
      const a = String(r.ad || '').trim();
      if (!a) continue;
      const m = String(r.ty || '')
        .trim()
        .match(BKJSC);
      let x = M.get(a);
      if (!x) M.set(a, (x = { n: new Set(), full: false }));
      if (m) x.n.add(+m[1]);
      else x.full = true;
    }
    const seen = new Set();
    s.rows = s.rows.filter(r => {
      const a = String(r.ad || '').trim(),
        x = M.get(a);
      if (!x || x.full || !x.n.size) return true;
      const k = a + '|' + (r.off ? 1 : 0);
      if (seen.has(k)) return false;
      seen.add(k);
      r.scrs = [...x.n].sort((p, q) => p - q);
      return true;
    });
  }
}
const bkjCode = sn => {
  if (/^BKJ\s*1?\s*ALL$/i.test(sn)) return 'BKJ1 ALL';
  const m = sn.match(/^BKJ\s*2\s*-\s*(A|B|R|RED|BLUE)$/i);
  return m ? 'BKJ2-' + (/^B/i.test(m[1]) ? 'B' : 'A') : null;
};
/* 5.5.57: ไฟล์ลำดับฉาย (Playlist Planner: ชีต Final_Playlist / input … / Repeat_Report) ไม่ใช่รายการหนัง — รายการหนังของจอเหล่านี้มาจาก Signature Max */
const isOrderWb = wb =>
    wb.SheetNames.includes('Final_Playlist') ||
    (wb.SheetNames.includes('Repeat_Report') && wb.SheetNames.some(n => /^input\s/i.test(n))),
  orderScr = wb =>
    wb.SheetNames.filter(
      n => !/^(input\s|Final_Playlist$|Repeat_Report$|LOG$|Version\s|วิธี|ฟอร์ม|Sheet\d*$)/i.test(n),
    ),
  plSkip = (why, info) => {
    const o = [];
    o.why = why;
    o.info = !!info;
    return o;
  }; /* ไม่ใช้ไฟล์นี้: บอกเหตุผล (info = ข้ามได้ ไม่ใช่ข้อผิดพลาด) */
/* 7-Eleven Metro LED: ใช้ชีตของวันล่าสุด (เช่น “2 Oct”) และหาคอลัมน์จากหัวตาราง (การออกอากาศ Start/End, ระยะสัญญา Start/End) */
/* สถานะของ Metro อยู่ที่สีแถว: อ่านคำอธิบายสีในหัวชีต (เช่น Q1–Q3) แล้วเทียบกับสีช่อง Version ของแต่ละแถว */
const MCOL = t =>
    /ไฟล์เก่า|กลับมา/.test(t)
      ? 'ขึ้นใหม่ไฟล์เดิม'
      : /ต่อสัญญา/.test(t)
        ? 'ต่อสัญญา'
        : /ไฟล์ใหม่/.test(t)
          ? 'ขึ้นใหม่'
          : '',
  fillKey = x => {
    const s = x && x.s,
      g = s && s.patternType && s.patternType !== 'none' && s.fgColor;
    return !g
      ? ''
      : g.rgb
        ? String(g.rgb).slice(-6).toUpperCase()
        : g.theme != null
          ? 't' + g.theme + '/' + (+g.tint || 0).toFixed(2)
          : g.indexed != null
            ? 'i' + g.indexed
            : '';
  },
  laterD = (a, b) => {
    const x = parseD(a),
      y = parseD(b);
    return !x ? b : !y ? a : +y > +x ? b : a;
  };
function parseMetro(wb, I) {
  let sn = wb.SheetNames[wb.SheetNames.length - 1],
    best = -1;
  for (const n of wb.SheetNames) {
    const d = fullNameDate(n);
    if (d && +d > best) {
      best = +d;
      sn = n;
    }
  }
  const ws = wb.Sheets[sn],
    A = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' }),
    R0 = XLSX.utils.decode_range(ws['!ref'] || 'A1').s,
    at = (r, c) => ws[XLSX.utils.encode_cell({ r: r + R0.r, c: c + R0.c })];
  const h = A.slice(0, 15).findIndex(r => r.some(x => cl(x) === 'Version'));
  let cV = 5,
    oS = 14,
    oE = 15,
    cS = -1,
    cE = -1;
  const LEG = {};
  for (let r = 0; r < (h >= 0 ? h : 5); r++)
    (A[r] || []).forEach((x, c) => {
      const t = cl(x),
        st = t && MCOL(t),
        k = st && fillKey(at(r, c));
      if (k) LEG[k] = st;
    });
  if (h >= 0) {
    cV = A[h].findIndex(x => cl(x) === 'Version');
    const st = [],
      en = [];
    (A[h + 1] || []).forEach((x, i) => {
      if (/^Start$/i.test(cl(x))) st.push(i);
      if (/^End$/i.test(cl(x))) en.push(i);
    });
    if (st.length) {
      oS = st[0];
      oE = en[0] != null ? en[0] : oS + 1;
      cS = st[1] != null ? st[1] : -1;
      cE = en[1] != null ? en[1] : -1;
    }
  }
  const g = (row, i) => (i < 0 ? '' : row[i]);
  let off = false,
    gs = '',
    ge = '',
    nocol = 0;
  const rows = [];
  const cT = h >= 0 ? A[h].findIndex(x => /^Time$/i.test(cl(x))) : -1,
    cG = h >= 0 ? A[h].findIndex(x => /^Tags?$/i.test(cl(x))) : -1;
  for (let r = h >= 0 ? h + 2 : 5; r < A.length; r++) {
    const row = A[r] || [];
    const c0 = cl(row[0]);
    if (/^รายการถอด/.test(c0)) {
      off = true;
      continue;
    }
    const ad = cl(row[cV]);
    if (!ad) continue;
    if (c0) {
      gs = fd(g(row, cS));
      ge = fd(g(row, cE));
    }
    const fk = fillKey(at(r, cV));
    if (fk && !LEG[fk] && ad !== 'Version') nocol++;
    const cs = fd(g(row, cS)) || gs,
      ce = fd(g(row, cE)) || ge; /* ระยะสัญญาของแถวนี้ (แถวแรกของสัญญามีวันที่ แถวถัดไปใช้ของสัญญาเดียวกัน) */
    rows.push({
      ad,
      ty: cl(row[3]),
      len: +row[cV + 1] || 0,
      cnt: +row[cV + 2] || 0,
      st: LEG[fk] || '',
      s: laterD(fd(g(row, oS)), cs),
      e: fd(g(row, oE)) || fd(g(row, cE)) || ge,
      cs,
      ce,
      note: cl(row[2]),
      loc: [cl(g(row, cT)), cl(g(row, cG))].filter(x => /LEDMETRO/i.test(x)).join(' '),
      off,
    });
  }
  if (I && !Object.keys(LEG).length && rows.some(r => r.ad !== 'Version'))
    I.push({
      lv: 'info',
      t:
        'Metro LED: ไม่พบคำอธิบายสี (ต่อสัญญา / ไฟล์ใหม่ / ไฟล์เก่ากลับมาออกอากาศใหม่) ในหัวชีต ' +
        sn +
        ' ระบบจึงไม่ได้อ่านสถานะจากสีแถว',
    });
  return [fixMetro({ m: 'MetroLED', c: 'METRO', n: '7-Eleven Metro LED', f: 'LED', ed: 0, rows })];
}
/* ด่านตรวจ Playlist (3.0): สรุปรายการหนังแยกจอ อ่านคอลัมน์ตามชื่อหัวตาราง ถ้าทีม Playlist แทรก/สลับคอลัมน์ก็ยังอ่านถูก หาไม่เจอ → ใช้ตำแหน่งเดิมและเตือน */
const SPLIT_DEF = { ty: 1, len: 2, cnt: 3, st: 4, s: 6, e: 7, note: 8 },
  SPLIT_L = {
    ty: [/^Type$/i, 'Type'],
    len: [/^ความยาว/, 'ความยาว'],
    cnt: [/^จำนวน/, 'จำนวนครั้ง'],
    st: [/^สถานะ/, 'สถานะ spot'],
    s: [/^วันเริ่ม/, 'วันเริ่มสัญญา'],
    e: [/^วันหมด/, 'วันหมดสัญญา'],
    note: [/^(ข้อมูลการออน|หมายเหตุ)/, 'ข้อมูลการออน'],
  },
  SPLIT_KNOWN = /^(หนังโฆษณา|Type|ความยาว|จำนวน|สถานะ|เวลา|วันเริ่ม|วันหมด|ข้อมูลการออน|หมายเหตุ)/i;
const splitSheet = sn => !(sn === 'Index' || sn.startsWith('data') || sn.startsWith('Blank'));
const splitMedia = wb => {
  const ms = [...new Set(wb.SheetNames.filter(splitSheet).map(mediaOf).filter(Boolean))];
  return ms.length === 1 ? ms[0] : null;
};
const isSplitWb = wb =>
  wb.SheetNames.some(sn => {
    const ws = wb.Sheets[sn];
    if (!ws || !splitSheet(sn) || /^รายการหนังโฆษณา/.test(cl((ws.A1 || {}).v))) return false;
    const A = XLSX.utils.sheet_to_json(ws, {
      header: 1,
      defval: '',
      range: { s: { r: 0, c: 0 }, e: { r: 1, c: 60 } },
    });
    return (A[1] || []).some((x, i) => cl(x) === 'หนังโฆษณา' && codeOf((A[0] || [])[i]));
  });
function parseSplit(wb, media, I) {
  const out = [],
    names = {},
    iss = (lv, t) => {
      if (!I.some(x => x.t === t)) I.push({ lv, t });
    };
  if (wb.Sheets.Index)
    for (const r of XLSX.utils.sheet_to_json(wb.Sheets.Index, { header: 1, defval: '' }).slice(2))
      for (const i of [1, 5, 9]) {
        const nm = cl(r[i]);
        if (nm) names[nm.split(/[_ ]/)[0]] = nm;
      }
  for (const sn of wb.SheetNames) {
    if (!splitSheet(sn)) continue;
    const A = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: '' });
    if (!A.length) continue;
    const hr = A.slice(0, 6).findIndex(r => r.some(x => cl(x) === 'หนังโฆษณา')),
      blocks = [];
    if (hr < 1) {
      if (A[0].length > 1)
        iss('stop', `ชีต ${sn}: ไม่พบหัวตาราง “หนังโฆษณา” จึงอ่านตามตำแหน่งคอลัมน์เดิม อาจอ่านผิด`);
      for (let c0 = 1; c0 < A[0].length; c0 += 9) blocks.push([c0, SPLIT_DEF, 1]);
    } else {
      const H = A[hr].map(x => cl(x)),
        st = H.map((x, i) => (x === 'หนังโฆษณา' ? i : -1)).filter(i => i >= 0);
      if (hr !== 1)
        iss('info', `ชีต ${sn}: หัวตารางย้ายไปอยู่แถว ${hr + 1} (เดิมแถว 2) ระบบอ่านตามหัวตารางแล้ว`);
      st.forEach((c0, k) => {
        const end = k + 1 < st.length ? st[k + 1] : H.length,
          o = {};
        for (const key in SPLIT_L) {
          let x = -1;
          for (let c = c0 + 1; c < end; c++)
            if (SPLIT_L[key][0].test(H[c])) {
              x = c - c0;
              break;
            }
          if (x < 0) {
            o[key] = SPLIT_DEF[key];
            iss('stop', `ชีต ${sn}: หาคอลัมน์ “${SPLIT_L[key][1]}” ไม่เจอ จึงอ่านตามตำแหน่งเดิม อาจอ่านผิด`);
          } else o[key] = x;
        }
        for (let c = c0 + 1; c < end; c++)
          if (H[c] && !SPLIT_KNOWN.test(H[c]))
            iss('info', `ชีต ${sn}: มีคอลัมน์ใหม่ “${H[c]}” ระบบไม่ได้ใช้`);
        if (Object.keys(SPLIT_DEF).some(key => o[key] !== SPLIT_DEF[key]))
          iss('info', `ชีต ${sn}: คอลัมน์ย้ายตำแหน่งจากแบบเดิม ระบบอ่านตามชื่อหัวตารางแล้ว`);
        blocks.push([c0, o, hr]);
      });
    }
    for (const [c0, o, h] of blocks) {
      const top = A[h - 1] || [],
        code = cl(top[c0]);
      if (!code) continue;
      let off = false;
      const rows = [];
      for (let r = h + 1; r < A.length; r++) {
        const R = A[r],
          ad = cl(R[c0]);
        if (!ad) continue;
        if (ad === 'หนังโฆษณา') {
          off = true;
          continue;
        }
        if (/^[\d.]+$/.test(ad) && !cl(R[c0 + o.ty])) continue;
        if (cl(R[c0 + o.st]) === 'ถอด') off = true;
        rows.push({
          ad,
          ty: cl(R[c0 + o.ty]),
          len: +R[c0 + o.len] || 0,
          cnt: +R[c0 + o.cnt] || 0,
          st: cl(R[c0 + o.st]),
          s: fd(R[c0 + o.s]),
          e: fd(R[c0 + o.e]),
          note: cl(R[c0 + o.note]),
          off,
        });
      }
      out.push({
        m: media,
        c: code,
        n: names[code] || code,
        f: cl(top[c0 + o.len]).replace(/[, ]+$/, ''),
        ed: 0,
        rows,
      });
    }
  }
  return out;
}
/* อ่าน Playlist ให้เร็วขึ้น (3.3): ชีตใน Playlist โดยเฉพาะ Signature Max มีช่องว่างที่มีแต่รูปแบบเป็นล้านช่อง (ข้อมูลจริงไม่ถึง 3,000 ช่อง) → ตัดช่องที่ไม่มีค่าออกก่อนให้ SheetJS อ่าน และคลายไฟล์ด้วยตัวคลายของเบราว์เซอร์ (เร็วกว่า) — ค่าที่อ่านได้เหมือนเดิมทุกช่อง ถ้ามีปัญหาใช้ไฟล์เดิม */
const EMPTYC = /<c r="[A-Z]{1,3}\d+"(?: s="\d+")?\/>/g,
  WSX = /^xl\/worksheets\/[^/]+\.xml$/;
/* 4.5.1: สูตรในช่อง (ระบบใช้แค่ค่าที่คำนวณไว้) และแถวที่ 13 ลงไปของชีตช่วยคำนวณ ตัดออกก่อนอ่าน — เร็วขึ้นราว 30–40% ค่าที่อ่านได้เหมือนเดิม (เทียบ Playlist จริง 197 ไฟล์) */
const FORMC = /<f\b[^>]*\/>|<f\b[^>]*>[^<]*<\/f>/g,
  ROWC = /<row r="(\d+)"[^>]*\/>|<row r="(\d+)"[^>]*>[\s\S]*?<\/row>/g,
  HELPSH = /^(สูตร\s*(ON|OFF)|รายการหนังรายจอและ\s*playlist|Dropdownlist|pack|ข้อมูลสำหรับฟอร์ม\s*Playlist)/i;
async function slimXlsx(buf) {
  try {
    const u = new Uint8Array(buf),
      dv = new DataView(buf),
      raw = {},
      td = new TextDecoder();
    if (typeof DecompressionStream === 'function') {
      let e = u.length - 22;
      while (e >= 0 && dv.getUint32(e, true) !== 0x06054b50) e--;
      if (e >= 0) {
        const cnt = dv.getUint16(e + 10, true);
        let p = dv.getUint32(e + 16, true);
        for (let i = 0; i < cnt && p + 46 <= u.length && dv.getUint32(p, true) === 0x02014b50; i++) {
          const m = dv.getUint16(p + 10, true),
            cs = dv.getUint32(p + 20, true),
            nl = dv.getUint16(p + 28, true),
            xl = dv.getUint16(p + 30, true),
            kl = dv.getUint16(p + 32, true),
            lo = dv.getUint32(p + 42, true),
            name = td.decode(u.subarray(p + 46, p + 46 + nl));
          if (WSX.test(name) && (m === 8 || m === 0) && dv.getUint32(lo, true) === 0x04034b50) {
            const ds = lo + 30 + dv.getUint16(lo + 26, true) + dv.getUint16(lo + 28, true);
            raw[name] = [m, u.subarray(ds, ds + cs)];
          }
          p += 46 + nl + xl + kl;
        }
      }
    }
    const z = await JSZip.loadAsync(buf),
      inf = async d =>
        new Uint8Array(
          await new Response(
            new Blob([d]).stream().pipeThrough(new DecompressionStream('deflate-raw')),
          ).arrayBuffer(),
        );
    let cut = 0;
    const HELP = new Set();
    try {
      const wx = await z.file('xl/workbook.xml').async('string'),
        rx = await z.file('xl/_rels/workbook.xml.rels').async('string'),
        T = {}; /* 4.5.1: ชีตช่วยคำนวณ ระบบอ่านแค่หัวชีต */
      for (const m of rx.matchAll(/<Relationship\b[^>]*>/g)) {
        const id = (m[0].match(/\bId="([^"]+)"/) || [])[1],
          t = (m[0].match(/\bTarget="([^"]+)"/) || [])[1];
        if (id && t) T[id] = t.replace(/^\/?(xl\/)?/, 'xl/');
      }
      for (const m of wx.matchAll(/<sheet\b[^>]*>/g)) {
        const nm = (m[0].match(/\bname="([^"]+)"/) || [])[1],
          id = (m[0].match(/\br:id="([^"]+)"/) || [])[1];
        if (nm && id && T[id] && HELPSH.test(nm.replace(/&amp;/g, '&').trim())) HELP.add(T[id]);
      }
    } catch (_) {}
    for (const k of Object.keys(z.files)) {
      if (!WSX.test(k)) continue;
      const r = raw[k],
        x = r ? td.decode(r[0] === 8 ? await inf(r[1]) : r[1]) : await z.file(k).async('string'),
        y = x
          .replace(EMPTYC, '')
          .replace(FORMC, '')
          .replace(HELP.has(k) ? ROWC : /$^/g, (m, a, b) => (+(a || b) <= 12 ? m : ''));
      cut += x.length - y.length;
      z.file(k, y);
    }
    return cut > 0 ? await z.generateAsync({ type: 'arraybuffer', compression: 'STORE' }) : buf;
  } catch (e) {
    return buf;
  }
}
/* Playlist แบบแบ่งกลุ่ม (3.4): Rama9 Connect / Digital MRT / Gateway X — ชีต “รายการหนัง…” มีหลายกลุ่ม (Plan B, BMN, Content …) แต่ละกลุ่มมีหัวตาราง “รายชื่อหนังโฆษณา”
   กลุ่ม “AD.ออก / Ads ถอด” = หนังที่ถอด • ไม่มีช่องสถานะ: ช่องชื่อหนังสีเหลือง = ขึ้นใหม่ สีชมพู = ขึ้นใหม่ไฟล์เดิม (ตามคำอธิบายสีท้ายตาราง) และรายชื่อใต้ “รายการขึ้นใหม่” (ชีต Playlist ของ Rama9)
   Content อาคาร / Content Plan B ไม่ลงใบเช็ค (ใบเช็ค MRT ไม่มี) • Content อื่น เช่น Content กทพ. ลงเป็นหนัง # (ใบเช็ค Gateway X มี) • แถวที่ยังไม่มีชื่อไฟล์ เช่น “Onair 19/10/2026” ไม่ใส่ */
const bmnCut = t => {
  const m = String(t).match(/^BMN[\s_\-]+(\S.*)$/i);
  return m ? m[1] : t;
}; /* 5.5.12: BMN_ชื่อหนัง_1Nov26_15s → ชื่อหนัง_1Nov26_15s */
const SECT_SKIP = /^Content\s*(อาคาร|Plan\s*B)/i,
  SECT_OFF = /^(AD\.?\s*ออก|Ads?\.?\s*ถอด|รายการ\s*(ปลด|ถอด))/i,
  SECT_JUNK = /^(on\s*-?\s*air|วันที่)\s*\d|\d{1,2}\/\d{1,2}\/\d{2,4}/i,
  SECT_NEW = /^(FFFF00)$/,
  SECT_BACK = /^(FF66CC|FF99CC|FF66FF|FF99FF)$/;
const sectHead = ws => {
  for (let r = 0; r < 8; r++)
    for (let c = 0; c < 14; c++) {
      const x = ws[XLSX.utils.encode_cell({ r, c })];
      if (x && cl(x.v) === 'รายชื่อหนังโฆษณา') return true;
    }
  return false;
};
const isSectWb = wb =>
  wb.SheetNames.some(n => {
    const ws = wb.Sheets[n];
    return !!ws && /^รายการหนังโฆษณา/.test(cl((ws.A1 || {}).v)) && sectHead(ws);
  });
const sectMedia = (wb, fn) => {
  const t = nrm(
    fn +
      ' ' +
      wb.SheetNames.map(
        n => cl(((wb.Sheets[n] || {}).A1 || {}).v) + ' ' + cl(((wb.Sheets[n] || {}).F1 || {}).v),
      ).join(' '),
  );
  return /RAMA9/.test(t)
    ? 'Rama9 Connect'
    : /MRT/.test(t)
      ? 'Digital MRT'
      : /GATEWAY/.test(t)
        ? 'Gateway X'
        : '';
};
function parseSect(wb, fn, I, opt) {
  const ven = !!(opt && opt.ven),
    media = ven ? opt.media : sectMedia(wb, fn),
    out = [],
    NEWS = new Set(),
    E = XLSX.utils.encode_cell;
  if (!media)
    I.push({
      lv: 'stop',
      t: 'อ่านไฟล์แบบแบ่งกลุ่มได้ แต่ไม่รู้ว่าเป็นสื่อไหน (Rama9 Connect / Digital MRT / Gateway X) — หนังในไฟล์นี้ยังไม่ได้ใช้เติม ส่งไฟล์ให้ผู้ดูแลระบบ',
    });
  for (const sn of wb.SheetNames) {
    const ws = wb.Sheets[sn];
    if (!ws || !ws['!ref']) continue;
    const R = XLSX.utils.decode_range(ws['!ref']);
    for (let r = R.s.r; r <= Math.min(R.e.r, 12); r++)
      for (let c = R.s.c; c <= Math.min(R.e.c, 40); c++) {
        const x = ws[E({ r, c })];
        if (x && /^รายการขึ้นใหม่$/.test(cl(x.v)))
          for (let q = r + 1; q <= Math.min(R.e.r, r + 300); q++) {
            const y = ws[E({ r: q, c })];
            if (y && cl(y.v)) NEWS.add(cl(y.v));
          }
      }
  }
  const W = (wb.Workbook || {}).Sheets || [],
    hid = n => {
      const S = W[wb.SheetNames.indexOf(n)];
      return !!(S && S.Hidden);
    },
    lists = wb.SheetNames.filter(n => {
      const ws = wb.Sheets[n];
      return ws && !hid(n) && /^รายการหนังโฆษณา/.test(cl((ws.A1 || {}).v)) && sectHead(ws);
    });
  for (const sn of lists) {
    const ws = wb.Sheets[sn],
      R = XLSX.utils.decode_range(ws['!ref'] || 'A1');
    R.e.c = Math.min(R.e.c, 30);
    R.e.r = Math.min(R.e.r, 800);
    const A = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', blankrows: true, range: R }),
      at = (r, c) => ws[E({ r: r + R.s.r, c: c + R.s.c })];
    let lab = '';
    for (let r = 1; r < 4 && r < A.length && !lab; r++) {
      const t = A[r].map(cl).find(x => /สถานี|ส่วนต่อ/.test(x));
      if (t) lab = t.replace(/\s+/g, ' ').trim();
    }
    const code = ven ? String(sn).trim() : lists.length > 1 && lab ? lab : media || sn;
    let H = null,
      sec = '',
      off = false,
      skip = false;
    const rows = [];
    for (let r = 0; r < A.length; r++) {
      const T = A[r].map(cl),
        hc = T.indexOf('รายชื่อหนังโฆษณา');
      if (hc >= 0) {
        let t = '';
        for (let q = r - 1; q >= Math.max(0, r - 2) && !t; q--) t = cl(A[q][0]) || cl(A[q][hc]);
        sec = t;
        off = (ven ? VSECT_OFF : SECT_OFF).test(t);
        skip =
          !ven &&
          SECT_SKIP.test(
            t,
          ); /* 4.4 สื่อห้าง: ส่วน Content ไม่ข้าม (ใบเช็คบางสื่อใส่ # ไว้) • Remove Ads / Ads. ออก = ถอด */
        const sub = (A[r + 1] || []).map(cl),
          hd = T.map((x, i) => (x + (sub[i] || '')).replace(/\s+/g, '')),
          ix = re => hd.findIndex(x => re.test(x));
        H = {
          ad: hc,
          ty: ix(/^Type$/i),
          len: ix(/^Spot/i),
          cnt: ix(/^จำนวนครั้ง/),
          os: ix(/^เริ่มการออนแอร์/),
          oe: ix(/^สิ้นสุดการออนแอร์/),
          s: ix(/^วันเริ่มสัญญา/),
          e: ix(/^วันหมดสัญญา/),
          note: ix(/^หมายเหตุ/),
        };
        if (ven) H.pb = ix(/^เลขที่PB|^No\.?PB/i);
        r++;
        continue;
      }
      if (!H) continue;
      if (!/^\d+$/.test(T[0])) {
        if (T.some(x => /^Total$/i.test(x))) H = null;
        continue;
      }
      if (skip) continue;
      const ad = T[H.ad];
      if (!ad || SECT_JUNK.test(ad) || JUNK.test(ad)) continue;
      const g = k => (H[k] < 0 ? '' : A[r][H[k]]),
        fk = fillKey(at(r, H.ad)),
        cn = g('cnt'),
        adn = !ven && media === 'Rama9 Connect' ? bmnCut(ad) : ad; /* 5.5.12 */
      const st = off
        ? 'ถอด'
        : NEWS.has(ad) || SECT_NEW.test(fk)
          ? 'ขึ้นใหม่'
          : SECT_BACK.test(fk)
            ? 'ขึ้นใหม่ไฟล์เดิม'
            : '';
      rows.push({
        ad: adn,
        ty: /^Content/i.test(sec) ? 'Content' : cl(g('ty')),
        len: +g('len') || 0,
        cnt: cn === '' || cn == null ? null : +cn || 0,
        st,
        s: fd(g('os')) || fd(g('s')),
        e: fd(g('oe')) || fd(g('e')),
        note: '',
        off,
        ...(ven ? { pb: cl(g('pb')), sec } : {}),
      });
    }
    if (rows.length)
      out.push({
        m: media || 'อื่นๆ',
        c: code,
        n: media === 'Digital MRT' ? 'MRT ' + code : code,
        f: '',
        ed: 0,
        rows: stable(rows),
      });
  }
  return out;
}
/* Air Traveller / The 20 (3.4): หน้าตาแบบ Signature Max แต่ไฟล์ละสื่อเดียว — ใช้ชื่อสื่อของตัวเอง ไม่ปนกับ Signature Max • ข้ามชีตสรุป (ต้นฉบับรายการหนังแยกจอ, รายการหนังประจำวัน) และชีตที่ไม่มีหนังจริง */
const MCO_SKIP = /^(ต้นฉบับ|รายการหนังประจำวัน|รายการหนังรายจอ)/,
  mcoOf = t =>
    /AIRTRAVELLERSERIES|AIRTRAVELLER(?!GATEWAY)/.test(nrm(t))
      ? 'Air Traveller'
      : /^THE20|THE20/.test(nrm(t))
        ? 'The 20'
        : '';
const isMcoWb = wb => wb.SheetNames.includes('รายการหนังประจำวัน');
function parseMco(wb, fn) {
  const own = mcoOf(fn) || '',
    L = parseSig(wb, 'Media Co').filter(
      s => !MCO_SKIP.test(s.c) && s.rows.some(r => !r.off && r.ad && !JUNK.test(r.ad.trim())),
    );
  const by = new Map();
  for (const s of L) {
    const m = mcoOf(s.c);
    if (m) (by.get(m) || by.set(m, []).get(m)).push(s);
  }
  const m = own && by.has(own) ? own : [...by.keys()].sort((a, b) => by.get(b).length - by.get(a).length)[0];
  const prog = sn => {
    const ws = wb.Sheets[sn],
      A = ws
        ? XLSX.utils.sheet_to_json(ws, {
            header: 1,
            defval: '',
            range: { s: { r: 0, c: 0 }, e: { r: 400, c: 20 } },
          })
        : [],
      h = A.slice(0, 12).findIndex(r => r.some(x => cl(x) === 'หนังโฆษณา'));
    if (h < 0) return new Set();
    const H = A[h].map(cl),
      pa = H.indexOf('สินค้า'),
      aa = H.indexOf('หนังโฆษณา');
    return new Set(
      pa < 0
        ? []
        : A.slice(h + 1)
            .filter(r => /^Programm?atic/i.test(cl(r[pa])))
            .map(r => cl(r[aa])),
    );
  }; /* โฆษณาแบบ Programmatic (เช่น Vistar) ไม่ลงใบเช็ค (ใบเช็ค Air Traveller ของทีมไม่มี) */
  return m
    ? by.get(m).map(s => {
        const P = prog(s.c);
        return { ...s, m, n: s.c, rep: undefined, rows: s.rows.filter(r => !P.has(r.ad)) };
      })
    : [];
}
/* LA PlanB: ชีตเดียว “รายการโฆษณาประจำวันสื่อ LA PlanB เริ่มตั้งแต่ 20 ตุลาคม 2569” มีรายการที่ออน + “รายการปลด” ส่งเฉพาะวันที่รายการเปลี่ยน (ไม่ได้ส่งทุกวัน → ใช้ฉบับล่าสุด) วันของไฟล์ = วันที่แถว 2 / “เริ่มตั้งแต่” ไม่ใช่วันเริ่มของหนัง • ใบเช็ค: ชีต LA PLANB จอ LA PlanB 1 และ 2 ใช้รายการเดียวกัน */
const LAT = /^รายการ(?:หนัง)?โฆษณา.*LA\s*Plan\s*B/i,
  THMF = [
    'มกราคม',
    'กุมภาพันธ์',
    'มีนาคม',
    'เมษายน',
    'พฤษภาคม',
    'มิถุนายน',
    'กรกฎาคม',
    'สิงหาคม',
    'กันยายน',
    'ตุลาคม',
    'พฤศจิกายน',
    'ธันวาคม',
  ];
const isLaWb = wb => wb.SheetNames.some(n => LAT.test(cl(((wb.Sheets[n] || {}).A1 || {}).v)));
function laDate(wb) {
  for (const n of wb.SheetNames) {
    const ws = wb.Sheets[n];
    if (!ws || !LAT.test(cl((ws.A1 || {}).v))) continue;
    const v = (ws.A2 || {}).v;
    if (v instanceof Date) return new Date(Date.UTC(v.getFullYear(), v.getMonth(), v.getDate()));
    if (typeof v === 'number' && v > 40000 && v < 80000) return s2d(v);
    const m = cl(ws.A1.v).match(/(\d{1,2})\s*([\u0E01-\u0E4E]+)\s*(\d{4})/),
      i = m ? THMF.indexOf(m[2]) : -1;
    if (i >= 0) return new Date(Date.UTC(yy(m[3]), i, +m[1]));
  }
  return null;
}
function parsePlaylist(f) {
  const I = [],
    ret = x => {
      if (x && x.length) {
        x.iss = I;
        return x;
      }
      return null;
    };
  if (/Metro.*LED/i.test(f.name))
    return ret(parseMetro(XLSX.read(f.buf, { type: 'array', cellDates: true, cellStyles: true }), I));
  if (!/แยกจอ/.test(f.name)) {
    const wb = f.wb || XLSX.read(f.buf, { type: 'array' });
    {
      const V = venOf(f.name);
      if (V) return ret(parseVen(f, wb, V, I));
    } /* 4.4 */
    if (wb.SheetNames.some(n => bkjCode(n))) {
      const L = parseSig(wb, 'Bangkok Jams', bkjCode);
      bkjSome(L, wb);
      return ret(L);
    }
    if (/BKJ|Bangkok\s*Jam/i.test(f.name) || wb.SheetNames.some(n => /^BKJ\s*\d/i.test(n)))
      return plSkip(
        `ไฟล์ BKJ แต่ชื่อชีตไม่ตรงแบบที่ระบบรู้จัก (${
          wb.SheetNames.filter(n => /BKJ/i.test(n))
            .slice(0, 4)
            .join(', ') || 'ไม่มีชีต BKJ'
        }) — ไม่ได้นำเข้า เพื่อไม่ให้ปนกับ Signature Max ส่งไฟล์ให้ผู้ดูแลระบบ`,
      ); /* 5.5.57: เดิมตกไปอ่านเป็น Signature Max */
    if (isOrderWb(wb)) {
      const S = orderScr(wb);
      return plSkip(
        `ไฟล์ลำดับฉาย (Playlist Planner)${S.length ? ' ของจอ ' + S.join(', ') : ''} — ไม่ใช่รายการหนัง ระบบไม่ได้ใช้ ข้ามให้แล้ว (รายการหนังของจอเหล่านี้มาจากไฟล์ Signature Max)`,
        1,
      );
    }
    if (isLaWb(wb)) {
      const p = parseSig(wb, 'LA PlanB', () => 'LA PlanB');
      if (p.length) {
        p.dt = laDate(wb);
        return ret(p);
      }
    }
    if (isSectWb(wb)) return ret(parseSect(XLSX.read(f.buf, { type: 'array', cellStyles: true }), f.name, I));
    if (isMcoWb(wb)) {
      const p = parseMco(wb, f.name);
      if (p.length) return ret(p);
    }
    if (isSplitWb(wb) && splitMedia(wb)) {
      const m =
        splitMedia(
          wb,
        ); /* 5.5.69: Signature Max 20-11-26 ชีต “ข้อมูลสำหรับฟอร์ม Playlist” มีรหัส DGT265 เหนือคำว่า หนังโฆษณา → เคยถูกมองเป็นไฟล์แยกจอ แล้วไม่อ่าน • ไม่รู้สื่อ → อ่านแบบ Signature Max ต่อ */
      I.push({
        lv: 'info',
        t: `ชื่อไฟล์ไม่มีคำว่า “แยกจอ” แต่เนื้อในเป็นสรุปรายการหนังแยกจอ (${m}) ระบบอ่านให้แล้ว`,
      });
      return ret(parseSplit(wb, m, I));
    }
    return ret(
      parseSig(wb, /show\s*_*\s*dc|prudential/i.test(f.name) ? 'Show DC / Prudential' : 'Signature Max'),
    );
  }
  /* สรุปรายการหนังแยกจอ: สื่ออยู่ในชื่อไฟล์ เช่น …แยกจอ_01_40Blue, …แยกจอ_2026_10_02_80Red ถ้าชื่อไฟล์ไม่บอก ใช้ชื่อชีต (40Blue, 80Red_1 …) */
  const bn = f.name.replace(/\.xlsx$/i, '').replace(/\s*\(\d+\)$/, ''),
    rest = bn
      .replace(/^.*แยกจอ/, '')
      .replace(/\d{4}[-_.]\d{1,2}[-_.]\d{1,2}/g, '')
      .replace(/\d{1,2}[-_.]\d{1,2}[-_.]\d{2,4}/g, '')
      .replace(/^[_\s]+|[_\s]+$/g, '')
      .replace(/^\d{1,2}[_\s]+(?=\D)/, '');
  const wb = f.wb || XLSX.read(f.buf, { type: 'array' }),
    sm = splitMedia(wb);
  let media = mediaOf(rest);
  if (media && sm && sm !== media)
    I.push({
      lv: 'stop',
      t: `ชื่อไฟล์บอกสื่อ ${media} แต่ชีตในไฟล์เป็น ${sm} ระบบใช้ตามชื่อไฟล์ ตรวจว่าใส่ไฟล์ถูก`,
    });
  if (!media && sm) {
    media = sm;
    I.push({ lv: 'info', t: `ชื่อไฟล์ไม่บอกสื่อ ระบบใช้ชื่อชีตในไฟล์ (${sm}) แทน` });
  }
  if (!media) {
    if (!rest) return null;
    media = rest.replace(/^\d{4}[-_. ]\d{1,2}[-_. ]\d{1,2}[_\s]*/, '') || rest;
    I.push({
      lv: 'stop',
      t: `สื่อ “${media}” ระบบยังไม่รู้จัก หนังในไฟล์นี้จึงยังไม่ได้ใช้เติม ส่งไฟล์ให้ผู้ดูแลระบบ`,
    });
  }
  return ret(parseSplit(wb, media, I));
}
/* ด่านตรวจ Playlist: สถานะที่ไม่รู้จัก และวันที่ที่อ่านไม่ได้ (ทุกแบบไฟล์) */
const KST = /ขึ้นใหม่|ไฟล์เดิม|ต่อสัญญา|อัปเดต|ถอด|ปรับความถี่|ชดเชย|On-?Air/i,
  NOEND = /กำหนด|จนกว่า|ปลด|ไม่มี|^x{3,}$|^\*{3,}$/i;
/* 5.5.32: ช่องสถานะเป็นวันที่ (Excel เก็บเป็นเลข เช่น 46341 = 15/11/2569) = แถวใน Playlist เลื่อนไป 1 ช่อง (เริ่ม / สิ้นสุด / สถานะ)
   ถ้า วันเริ่ม ≤ วันสิ้นสุด ≤ วันในช่องสถานะ → เริ่ม = วันสิ้นสุด • สิ้นสุด = วันในช่องสถานะ • สถานะว่าง แล้วบอกให้ตรวจ (ไม่หยุดการเติม) */
/* 5.5.33: ชื่อหนังมีเลขเกินท้ายชื่อ (Playlist พิมพ์เกิน เช่น “…_9Nov26_15s 15” วันถัดไปแก้เป็น “…_9Nov26_15s”) → ตัดออก ทั้งใน Playlist และในใบเช็ค */
const durTail = v => (typeof v === 'string' ? v.replace(/(_\d+s)\s+\d+\s*$/i, '$1') : v);
const stDate = v => {
  const x = String(v == null ? '' : v).trim();
  if (/^\d{5}(\.\d+)?$/.test(x) && +x > 20000 && +x < 80000)
    return new Date(Date.UTC(1899, 11, 30) + Math.round(+x) * 864e5);
  return /^\d{1,2}[-\/.](\d{1,2}|[A-Za-z]{3})[-\/.]\d{2,4}$/.test(x) ? parseD(x) : null;
};
function plCheck(p, I) {
  const st = new Map(),
    bad = new Map(),
    all = new Set(),
    shf = [],
    tl = new Set(),
    typo = new Map();
  for (const s of p)
    for (const r of s.rows) {
      {
        const a = durTail(r.ad);
        if (a !== r.ad) {
          tl.add(String(r.ad).trim() + ' → ' + a);
          r.ad = a;
        }
      }
      if (!r.ad || r.ad === s.c || JUNK.test(String(r.ad).trim())) continue;
      all.add(r.ad);
      {
        const sd = stDate(r.st);
        if (sd) {
          const a = parseD(r.s),
            b = parseD(r.e);
          if (a && b && +a <= +b && +b <= +sd) {
            r.shf = { s: r.s, e: r.e, st: r.st };
            r.s = r.e;
            r.e = fdU(sd);
            r.st = '';
            shf.push(`${s.c}: ${r.ad} → เริ่ม ${thdS(b)} สิ้นสุด ${thdS(sd)}`);
          } else r.st = 'วันที่ ' + thdS(sd) + ' ' + sd.getUTCFullYear();
        }
      }
      const x = String(r.st || '').trim();
      if (x && !KST.test(x)) {
        if (!st.has(x)) st.set(x, new Set());
        st.get(x).add(r.ad);
      }
      for (const k of ['s', 'e']) {
        const v = String(r[k] || '').trim();
        if (v && !parseD0(v) && !NOEND.test(v)) {
          const fx = dTypo(v);
          if (fx) {
            if (!typo.has(v)) typo.set(v, thd(fx));
            continue;
          }
          if (!bad.has(r.ad)) bad.set(r.ad, (k === 's' ? 'วันเริ่ม' : 'วันหมด') + ' “' + v + '”');
          break;
        }
      }
    }
  if (typo.size)
    I.push({
      lv: 'info',
      t: `วันที่ในไฟล์พิมพ์ตกเครื่องหมาย ${typo.size} แบบ ระบบอ่านให้แล้ว: ${[...typo]
        .slice(0, 3)
        .map(([v, d]) => '“' + v + '” = ' + d)
        .join(', ')}${typo.size > 3 ? ' …' : ''}`,
    }); /* 5.5.43 */
  if (tl.size)
    I.push({
      lv: 'info',
      t: `ชื่อหนังมีเลขเกินท้ายชื่อ ${tl.size} เรื่อง ระบบตัดออกให้: ${[...tl].slice(0, 2).join(' • ')}${tl.size > 2 ? ' …' : ''}`,
    }); /* 5.5.33 */
  if (shf.length)
    I.push({
      lv: 'info',
      t: `แถวที่ช่องเลื่อน ${shf.length} เรื่อง (ช่องสถานะเป็นวันที่): ระบบใช้วันสิ้นสุดเป็นวันเริ่ม และวันในช่องสถานะเป็นวันสิ้นสุด — ${shf.slice(0, 3).join(' • ')}${shf.length > 3 ? ' …' : ''}`,
    }); /* 5.5.32 */
  for (const [x, a] of st)
    I.push({
      lv: 'stop',
      t: `สถานะ “${x}” ระบบไม่รู้จัก (${a.size} เรื่อง เช่น ${[...a].slice(0, 2).join(', ')}) หนังเหล่านี้จะไม่ถูกนับว่า “ขึ้นใหม่” จึงไม่ลงใต้แถบของวันนี้`,
    });
  if (bad.size) {
    const many = bad.size >= 10 || bad.size >= all.size * 0.1,
      ex = [...bad]
        .slice(0, 3)
        .map(([a, v]) => `${a} (${v})`)
        .join(', ');
    I.push({
      lv: many ? 'stop' : 'info',
      t: `อ่านวันที่ไม่ได้ ${bad.size} เรื่อง${many ? ' รูปแบบวันที่อาจเปลี่ยน' : ''}: ${ex}${bad.size > 3 ? ' …' : ''}`,
    });
  }
}
/* 4.1.2: งาน Freeze Screen ใน Playlist วันนี้ (จำนวนครั้ง = 0) • 5.5.78: ใส่ทุกเรื่อง เรื่องที่เอาติ๊กออก ระบบจำไว้ในเครื่อง (ps_frzout) */
const frzList = (S = DB) => {
  const M = new Map();
  for (const s of S) {
    if (SIGAL[s.c]) continue;
    for (const r of s.rows) {
      if (r.off || !isFrz(r)) continue;
      const k = String(r.ad).trim();
      let x = M.get(k);
      if (!x) M.set(k, (x = { ad: k, n: new Set(), t: '' }));
      x.n.add(s.m + '|' + s.c);
      if (!x.t) {
        const m = String(r.note || '').match(/(\d{1,2}[.:]\d{2})\s*[-–]\s*(\d{1,2}[.:]\d{2})/);
        if (m) x.t = m[1] + ' – ' + m[2] + ' น.';
      }
    }
  }
  return [...M.values()].sort((a, b) => cmpN(a.ad, b.ad));
};
const frzSave = () => store.set('ps_frzout', JSON.stringify([...FRZOUT].slice(-300)));
const frzRep = () => {
  const L = frzList();
  return L.length
    ? [
        '',
        'งาน Freeze Screen (จำนวนครั้ง = 0)',
        ...L.map(
          x =>
            `  ${frzIn(x.ad) ? 'ใส่' : 'ไม่ใส่ (เอาติ๊กออก)'} | ${x.ad}${x.t ? ' | ' + x.t : ''} | ${x.n.size} จอ`,
        ),
      ]
    : [];
};
const frzAll = () => {
  const G = plDays();
  return G ? [...new Set(G.flatMap(g => g.db))] : DB;
}; /* 4.3 */
const vFrz = () => {
  const L = frzList(frzAll());
  if (!L.length) return '';
  const on = L.filter(x => frzIn(x.ad)).length;
  return `<div class="cols frz"><p class="cl">งาน Freeze Screen <span class="frzn">${on === L.length ? `ใส่ทั้ง ${on} เรื่อง` : `ใส่ ${on} จาก ${L.length} เรื่อง`}</span></p><small>หนังที่ขึ้นจอเฉพาะช่วงเวลา (Playlist ใส่จำนวนครั้ง = 0 และหมายเหตุ Freeze Screen) ระบบใส่ลงใบเช็คให้ทุกเรื่อง เรื่องไหนไม่ต้องการ เอาติ๊กออก ระบบจำไว้ใช้วันต่อไป</small>${L.map(x => `<label class="cb frzi"><input type="checkbox" data-frz="${esc(x.ad)}"${frzIn(x.ad) ? ' checked' : ''}><span>${esc(x.ad)}<small>${x.t ? esc(x.t) + ' • ' : ''}${x.n.size} จอ</small></span></label>`).join('')}</div>`;
};
const plRepOf = I =>
    I.length
      ? [
          '',
          'ด่านตรวจ Playlist',
          ...I.map(
            x =>
              `  ${x.lv === 'stop' ? 'ต้องตรวจ' : 'ข้อสังเกต'}${x.ack ? ' (กดตรวจแล้ว)' : ''} | ${x.f} | ${x.t}`,
          ),
        ]
      : [],
  plRep = () => plRepOf(PLI);
/* ตอนเติม: หมายเหตุที่พูดถึงจอที่กำลังเติม (ไม่ออน / ยกเว้น / เฉพาะ …) แต่ระบบอ่านกติกาไม่ออก → ขึ้นใน “ควรตรวจ” ไม่เปลี่ยนผลการเติม */
const RULEW = /ยกเว้น|ไม่ออน|ไม่ขึ้น|ไม่รับ|ฉพาะ|ห้าม|งด/,
  NORMN = t => String(t || '').replace(/([ัิ-ฺ็-๎])\1+/g, '$1');
const jamColsOf = (ws, lc) => {
  const m = new Map(),
    c0 = col2n(lc);
  if (!ws) return m; /* 5.5.97: คอลัมน์ของแต่ละจอในบล็อก BKJ → เลขจอ (แถวที่มีป้าย BANGKOK / BKJ / JAM) */
  for (let r = 8; r <= 14; r++) {
    const x = ws[lc + r];
    if (!(x && /BANGKOK|BKJ|JAM/i.test(cl(x.v)))) continue;
    for (let c = c0 + 1; c < c0 + 60; c++) {
      const y = ws[n2col(c) + r],
        v = y ? cl(y.v) : '';
      if (!/^\d{1,3}$/.test(v)) break;
      m.set(n2col(c), +v);
    }
    break;
  }
  return m;
};
const jamNumsOf = (ws, lc) => {
  const s = new Set(),
    c0 = col2n(lc);
  if (!ws) return s;
  for (let r = 8; r <= 14; r++) {
    const x = ws[lc + r];
    if (!(x && /BANGKOK|BKJ|JAM|METRO/i.test(cl(x.v)))) continue;
    for (let c = c0 + 1; c < c0 + 60; c++) {
      const y = ws[n2col(c) + r],
        v = y ? cl(y.v) : '';
      if (!/^\d{1,3}$/.test(v)) break;
      s.add(+v);
    }
    break;
  }
  return s;
};
function noteQ(scr, kind, nums) {
  const out = new Map(),
    al = SIGAL[scr.c];
  for (const r of scr.rows || []) {
    if (
      r.off ||
      !r.ad ||
      r.ad === scr.c ||
      JUNK.test(String(r.ad).trim()) ||
      FASTN.test(r.ad) ||
      MTP.test(String(r.ad).trim()) ||
      (kind === 'jam' && (/^BJ\d*_\d+_/i.test(r.ad) || /weather/i.test(r.ad)))
    )
      continue;
    const n0 = String(r.note || ''),
      n = NORMN(n0);
    if (!n.trim()) continue;
    let hit = false;
    if (kind === 'jam') {
      if (nums && nums.size) {
        const L = new Set([...n.matchAll(/BKJ\s*\d?\s*-\s*(\d{1,3})/gi)].map(m => +m[1]));
        hit =
          RULEW.test(n) &&
          [...nums].every(x => L.has(x)) &&
          !/(?:ขึ้น|ออน)เ?ฉพาะ/.test(n0) &&
          !/ยกเว้น|ไม่ออน/.test(n0);
      }
    } else if (al)
      hit =
        RULEW.test(n) &&
        ntoks(n).some(t => al.includes(t)) &&
        !/ไม่ออน/.test(n0) &&
        !/ยกเว\u0e49+น/.test(n0) &&
        !/(?:ออน|ขึ้น)?เ?ฉพาะ/.test(n0);
    if (
      !hit &&
      /(?:ออนแอร์|ขึ้น)ระหว่างวัน/.test(n) &&
      /\d/.test(n) &&
      !/(?:ออนแอร์|ขึ้น)ระหว่างวัน\s*(?:วันที่)?\s*(\d{1,2})\/(\d{1,2})\/(\d{2,4})/.test(n0)
    )
      hit = true;
    if (hit && !out.has(r.ad)) out.set(r.ad, n0.trim().replace(/\s+/g, ' '));
  }
  return [...out].map(([a, x]) => `${a}: “${x.length > 90 ? x.slice(0, 90) + '…' : x}”`);
}
function listOf(s, o) {
  let L = s.rows.filter(r => o.off || !r.off);
  if (o.newOnly) L = L.filter(isNew);
  if (o.sort === 'az') L = [...L].sort((a, b) => a.ad.localeCompare(b.ad, 'th'));
  if (o.sort === 'new') L = [...L].sort((a, b) => isNew(b) - isNew(a));
  const n = L.map(r => r.ad);
  return o.dedupe ? [...new Set(n)] : n;
}
/* 5.5.13: ชื่อจอในใบเช็ค → คีย์ media|code (ตรงรหัส หรือชื่อในใบเช็คอยู่ในชื่อจอของ Playlist เช่น The Prime 9 ↔ EkamaiExpressway_ThePrime9) */
const nameHit = (keys, raw) => {
  const q = nrm(raw).toUpperCase();
  let h = keys.filter(k => nrm(k.split('|')[1]).toUpperCase() === q);
  if (!h.length && q.length >= 5)
    h = keys.filter(k => {
      const s = DB.find(z => z.m + '|' + z.c === k);
      return (
        !!s &&
        nrm(s.n || '')
          .toUpperCase()
          .includes(q)
      );
    });
  return h;
};
function buildOn(o) {
  const on = new Map();
  for (const s of DB) {
    if (s.m === 'MetroLED' || !/^(40|80|CITY|Spare)/.test(s.m)) continue;
    if (o.media !== 'ทั้งหมด' && s.m !== o.media) continue;
    on.set(s.m + '|' + s.c, listOf(s, o));
  }
  return on;
}
/* 5.5.49: อ่าน Playlist หลายไฟล์พร้อมกัน — ตัดช่องว่าง (slimXlsx) + SheetJS อ่านไฟล์ในเบื้องหลัง (Web Worker) หลายตัวพร้อมกัน แล้วหน้าหลักอ่านรายการหนังต่อทีละไฟล์ตามลำดับเดิม
   ผลเหมือนอ่านทีละไฟล์ทุกช่อง • ไฟล์น้อยกว่า 3 ไฟล์ / Metro LED / เบราว์เซอร์ที่ใช้ Worker ไม่ได้ / Worker มีปัญหา → อ่านแบบเดิม */
const PLW = { src: null };
function plwSrc() {
  if (PLW.src !== null) return PLW.src;
  let u = '';
  try {
    const sc = [...document.scripts].map(x => x.textContent || ''),
      xs = sc.find(t => /^\/\*! xlsx\.js/.test(t)),
      jz = sc.find(t => /JSZip v\d/.test(t.slice(0, 200)));
    if (
      xs &&
      jz &&
      typeof Worker === 'function' &&
      typeof Blob === 'function' &&
      typeof DecompressionStream === 'function'
    )
      u = URL.createObjectURL(
        new Blob(
          [
            xs,
            '\n;',
            jz,
            '\n;const EMPTYC=',
            String(EMPTYC),
            ',WSX=',
            String(WSX),
            ',FORMC=',
            String(FORMC),
            ',ROWC=',
            String(ROWC),
            ',HELPSH=',
            String(HELPSH),
            ';\n',
            String(slimXlsx),
            '\nonmessage=async e=>{const{id,buf}=e.data;try{const s=await slimXlsx(buf),wb=XLSX.read(s,{type:"array"});postMessage({id,buf:s,wb},[s])}catch(err){postMessage({id,err:String(err&&err.message||err)})}};',
          ],
          { type: 'text/javascript' },
        ),
      );
  } catch (_) {
    u = '';
  }
  return (PLW.src = u);
}
const plBuf = async x => x.buf || (x.buf = await x.file.arrayBuffer());
let PLSTOP = false;
/* 5.5.67: Playlist อ่านทีละไฟล์ • PLSTOP = กดยกเลิกระหว่างอ่าน */ function plwRead(arr) {
  const M = new Map(),
    todo = arr.filter(f => !/Metro.*LED/i.test(f.name)),
    src = todo.length >= 3 ? plwSrc() : '';
  if (!src) return M;
  const n = Math.min(4, todo.length, Math.max(2, (navigator.hardwareConcurrency || 2) - 1)),
    ws = [];
  try {
    for (let i = 0; i < n; i++) ws.push(new Worker(src));
  } catch (_) {
    ws.forEach(w => w.terminate());
    return M;
  }
  const res = [],
    q = todo.map((f, i) => i);
  let left = todo.length,
    dead = false,
    ahead = 0;
  const idle = [],
    LIM = n + 4;
  todo.forEach((f, i) =>
    M.set(f, new Promise(r => (res[i] = r))),
  ); /* 5.5.67: อ่านไฟล์ตอนส่งให้ worker และอ่านล่วงหน้าไม่เกิน LIM ไฟล์ (Playlist ทั้งเดือนไม่ต้องอยู่ในหน่วยความจำพร้อมกัน) */
  const stop = () => {
    if (dead) return;
    dead = true;
    ws.forEach(w => w.terminate());
    res.forEach(r => r(null));
  }; /* พัง → ไฟล์ที่ยังไม่เสร็จอ่านแบบเดิม */
  const next = async w => {
    if (dead) return;
    if (ahead >= LIM) {
      idle.push(w);
      return;
    }
    const i = q.shift();
    if (i == null) return;
    ahead++;
    let c;
    try {
      c = (await plBuf(todo[i])).slice(0);
      if (todo[i].file) todo[i].buf = null;
    } catch (_) {
      res[i](null);
      left--;
      ahead--;
      return next(w);
    }
    if (dead) return;
    w.postMessage({ id: i, buf: c }, [c]);
  };
  M.free = () => {
    ahead--;
    if (idle.length && !dead) next(idle.shift());
  };
  M.stop = stop;
  for (const w of ws) {
    w.onmessage = e => {
      const d = e.data;
      res[d.id](d.err ? null : { name: todo[d.id].name, buf: d.buf, wb: d.wb });
      if (--left <= 0) {
        dead = true;
        ws.forEach(x => x.terminate());
      } else next(w);
    };
    w.onerror = ev => {
      try {
        ev.preventDefault();
      } catch (_) {}
      stop();
    };
    next(w);
  }
  return M;
}
async function addFiles(kind, files) {
  const arr = [],
    rb = [];
  if (kind === 'pl')
    for (const f of files)
      arr.push({
        name: f.name,
        file: f,
        buf: null,
      }); /* 5.5.67: Playlist อ่านทีละไฟล์ในลูป (แถบขยับตั้งแต่ไฟล์แรก) */
  else
    for (const f of files) {
      try {
        arr.push({ name: f.name, buf: await f.arrayBuffer() });
      } catch (_) {
        rb.push(f.name);
      }
    } /* 5.3.1: ไฟล์ที่เปิดไม่ได้ ไม่ทำให้หยุดเงียบ */
  if (rb.length) {
    say(
      `เปิดไฟล์ไม่ได้ ${rb.length} ไฟล์: ${rb.join(', ')} — ถ้าลากจากในไฟล์ .zip ที่เปิดดูใน Windows ให้ลากไฟล์ .zip มาทั้งไฟล์ หรือแตกไฟล์ก่อน`,
    );
    if (!arr.length) return view();
  }
  if (kind === 'ck') {
    C.push(...arr);
    MQN = 'catchck';
    note = `เพิ่มใบเช็ครูป ${arr.length} ไฟล์`;
    return view();
  }
  if (kind === 'pj') {
    PLI = [];
    try {
      const o = JSON.parse(new TextDecoder().decode(arr[0].buf));
      PFS = [];
      if (Array.isArray(o)) {
        DB = o;
        PLD = null;
        PLM = {};
      } else {
        DB = o.DB || [];
        PLD = plDate() || (o.PLD ? new Date(o.PLD) : null);
      }
      note = 'เปิดโปรเจกต์แล้ว';
    } catch (e) {
      note = 'ไฟล์โปรเจกต์ไม่ถูกต้อง';
    }
    return view();
  }
  note = 'กำลังอ่าน Playlist …';
  view();
  await new Promise(r => setTimeout(r, 30));
  let n = 0,
    skip = [],
    info = [];
  const ok = [],
    emp = [],
    got = [],
    PW = plwRead(arr),
    PLX0 = PLX.slice(),
    PLI0 = PLI.slice(),
    t0 = performance.now();
  let _i = 0;
  PLSTOP = false;
  for (const f of arr) {
    if (PLSTOP) break;
    _i++;
    if (typeof busyStep === 'function') await busyStep('กำลังอ่าน Playlist', _i, arr.length, f.name, t0);
    let p;
    try {
      const inW = PW.has(f),
        g = inW ? await PW.get(f) : null;
      if (inW && PW.free) PW.free();
      if (PLSTOP) break;
      if (!g) {
        try {
          await plBuf(f);
        } catch (_) {
          rb.push(f.name);
          continue;
        }
      }
      p = parsePlaylist(/Metro.*LED/i.test(f.name) ? f : g || { name: f.name, buf: await slimXlsx(f.buf) });
    } catch (e) {
      p = null;
    }
    if (f.file) f.buf = null;
    PLX = PLX.filter(x => x.f !== f.name);
    PLI = PLI.filter(x => x.f !== f.name);
    if (p && p.why) {
      (p.info ? info : skip).push(f.name);
      PLX.push({ f: f.name, why: p.why, info: p.info });
      continue;
    }
    if (!p) {
      skip.push(f.name);
      PLX.push({
        f: f.name,
        why: 'ไม่รู้จักรูปแบบไฟล์ (ไม่ใช่ สรุปรายการหนังแยกจอ / Signature Max / Show DC / BKJ / Metro LED)',
      });
      continue;
    }
    if (!p.some(s => s.rows.some(r => !r.off))) {
      emp.push(f.name);
      PLX.push({ f: f.name, why: 'อ่านได้แต่ไม่พบรายการหนัง (รูปแบบไฟล์อาจเปลี่ยน) — ใช้ข้อมูลเดิมไว้ก่อน' });
      continue;
    } /* อ่านได้แต่ไม่มีรายการหนังเลย → ไม่ลบข้อมูลเดิม */
    const fd0 = p.dt || fullNameDate(f.name) || dataDate(p) || nameDate(f.name, autoBase());
    for (const x of p) {
      x.pf = f.name;
      x.pd = fd0 ? +fd0 : 0;
    }
    let I2 = [];
    {
      const I = p.iss || [];
      plCheck(p, I);
      I2 = I.map(x => ({ f: f.name, ...x }));
      PLI.push(...I2);
    }
    got.push({ f, p, d: fd0 ? +fd0 : 0, I: I2 });
  }
  if (PLSTOP) {
    if (PW.stop) PW.stop();
    PLSTOP = false;
    PLX = PLX0;
    PLI = PLI0;
    MQN = 'warn';
    note = `ยกเลิกแล้ว — ยังไม่ได้นำเข้า Playlist ชุดนี้ (อ่านไป ${_i} จาก ${arr.length} ไฟล์)`;
    if (typeof busyDone === 'function') busyDone();
    return view();
  }
  /* 5.5.67: ยกเลิก → ไม่นำเข้าอะไรจากชุดนี้ */ if (kind === 'pl' && rb.length)
    say(`เปิดไฟล์ไม่ได้ ${rb.length} ไฟล์: ${rb.join(', ')}`);
  got.sort((a, b) => a.d - b.d);
  /* โยนไฟล์หลายวันพร้อมกัน → จอเดียวกันใช้ไฟล์ของวันล่าสุด */ {
    const SLT = /(\d{1,2})[.:](\d{2})[\s_]*[-–][\s_]*(\d{1,2})[.:](\d{2})/,
      slot = n => {
        const m = String(n).match(SLT);
        return m ? +m[1] * 60 + +m[2] : null;
      },
      ks = g => [...new Set(g.p.map(x => x.m + '|' + x.c))].sort().join('\n'),
      G =
        new Map(); /* 5.5.69: Playlist แบ่งช่วงเวลาของวันเดียวกัน (เช่น Signature Max 06.00-17.59 / 18.00-23.59) = รายการเดียวกัน → รวมหนังทุกช่วง (ออนช่วงไหนก็นับว่าออน) ไม่ใช่ฉบับแก้ไข */
    for (const g of got) {
      const t = slot(g.f.name);
      if (t == null || !g.d) continue;
      const k = g.d + '\n' + ks(g);
      (G.get(k) || G.set(k, []).get(k)).push([t, g]);
    }
    for (const L of G.values()) {
      if (L.length < 2) continue;
      L.sort((a, b) => a[0] - b[0]);
      const M = new Map();
      for (const [, g] of L)
        for (const s of g.p) {
          const k = s.m + '|' + s.c;
          let t = M.get(k);
          if (!t) {
            t = { ...s, rows: [] };
            M.set(k, t);
          }
          const by = new Map(t.rows.map((r, i) => [r.ad, i]));
          for (const r of s.rows) {
            const i = by.get(r.ad);
            if (i == null) {
              by.set(r.ad, t.rows.length);
              t.rows.push({ ...r });
            } else if (t.rows[i].off && !r.off) t.rows[i] = { ...r };
          }
        }
      const sl = L.map(([, g]) => (g.f.name.match(SLT) || [''])[0]).join(' + ');
      for (const [, g] of L) {
        const dt = g.p.dt,
          iss = g.p.iss;
        g.p.splice(
          0,
          g.p.length,
          ...[...M.values()].map(s => ({ ...s, pf: g.f.name, rows: stable(s.rows.map(r => ({ ...r }))) })),
        );
        g.p.dt = dt;
        g.p.iss = iss;
        g.slot = 1;
        const x = {
          f: g.f.name,
          lv: 'info',
          t: `Playlist แบ่งช่วงเวลา ${L.length} ไฟล์ของวันเดียวกัน (${sl}) — ระบบรวมหนังทุกช่วงเวลาเป็นรายการเดียว`,
        };
        if (!g.I.some(y => y.t === x.t)) {
          g.I.push(x);
          PLI.push(x);
        }
      }
    }
  }
  {
    const kk = g => new Set(g.p.map(x => x.m + '|' + x.c)),
      rv = g => g.f.name.replace(/\.[^.]+$/, '').length,
      ov = (a, b) => {
        const A = kk(a),
          B = kk(b);
        return A.size === B.size && [...A].every(k => B.has(k));
      }; /* จอชุดเดียวกันทั้งไฟล์เท่านั้น (ไฟล์ NTW แต่ละแพ็กที่มีจอบางจอซ้ำกันไม่นับ) */
    for (let i = 0; i < got.length; i++)
      for (let j = i + 1; j < got.length && got[j].d === got[i].d; j++)
        if (
          got[i].d &&
          got[i].f.name !== got[j].f.name &&
          !(got[i].slot && got[j].slot) &&
          ov(got[i], got[j])
        ) {
          if (rv(got[i]) > rv(got[j])) [got[i], got[j]] = [got[j], got[i]];
          const w = got[j],
            x = {
              f: w.f.name,
              lv: 'info',
              t: `มีไฟล์วันเดียวกันของจอชุดเดียวกัน 2 ไฟล์ — ระบบใช้ไฟล์นี้ ${rv(w) > rv(got[i]) ? '(ชื่อมีข้อความต่อท้าย ถือเป็นฉบับแก้ไข) ' : ''}แทน “${got[i].f.name}” • ถ้าไม่ถูก ให้เอาไฟล์ที่ไม่ใช้ออกแล้วโยนใหม่`,
            };
          w.I.push(x);
          PLI.push(x);
        }
  } /* 4.4.1 */
  {
    const kk = g => [...new Set(g.p.map(x => x.m + '|' + x.c))].sort().join('\n'),
      gone = (w, l) => {
        for (const s of w.p) {
          const o = l.find(x => x.m === s.m && x.c === s.c);
          if (!o) continue;
          const have = new Set(s.rows.map(r => r.ad));
          for (const r of o.rows)
            if (r.ad && !have.has(r.ad)) {
              s.rows.push({ ...r, off: true });
              have.add(r.ad);
            }
        }
      };
    for (let j = 0; j < got.length; j++) {
      const w = got[j];
      if (!w.d) continue;
      const k = kk(w);
      for (const l of [
        ...PFS.filter(e => e.f !== w.f.name && e.d === w.d && kk(e) === k).map(e => e.p),
        ...got
          .slice(0, j)
          .filter(x => x.d === w.d && x.f.name !== w.f.name && kk(x) === k)
          .map(x => x.p),
      ])
        gone(w, l);
    }
  } /* 5.5.47: ไฟล์ระหว่างวันไม่มีเรื่องที่จบไปแล้ว → จำวันจบจากฉบับก่อน (ไฟล์รอบเช้า) เป็นแถวถอด เพื่อเขียน “ออกวันที่” */
  for (const { f, p } of got) {
    if (p.every(x => x.rep === 'screen')) {
      const ks = new Set(p.map(x => x.m + '|' + x.c));
      DB = DB.filter(x => !ks.has(x.m + '|' + x.c));
    } else {
      const ms = new Set(p.map(x => x.m));
      DB = DB.filter(x => !ms.has(x.m));
    }
    DB.push(...p);
    n += p.length;
    ok.push(f.name);
  }
  for (const g of got) {
    PFS = PFS.filter(e => !(e.f === g.f.name && e.d === g.d));
    PFS.push({ f: g.f.name, p: g.p, d: g.d, I: g.I, q: ++PSEQ });
  } /* 4.3 */
  if (ok.length) {
    PLD = plDate();
    OP.base = '';
  }
  {
    const live = new Set(DB.map(s => s.pf));
    PLI = PLI.filter(x => live.has(x.f));
  }
  if (plDays()) plSync();
  else plFix(); /* 4.3: หลายวัน → Playlist ของวันล่าสุด (แบบที่วันนั้นไม่มี ใช้ของวันก่อนหน้า) */
  MQN = skip.length || emp.length ? 'warn' : 'catch';
  note =
    `นำเข้า ${new Set(got.flatMap(x => x.p.map(s => s.m + '|' + s.c))).size} จอ` +
    (skip.length ? ` • ข้าม ${skip.length} ไฟล์ที่ไม่รู้จัก` : '') +
    (info.length ? ` • ข้ามไฟล์ที่ไม่ได้ใช้ ${info.length} ไฟล์` : '') +
    (emp.length
      ? ` • ${emp.join(', ')}: อ่านได้แต่ไม่พบรายการหนัง (รูปแบบไฟล์อาจเปลี่ยน) จึงใช้ข้อมูลเดิมไว้ก่อน`
      : '');
  if (typeof busyDone === 'function') busyDone();
  view();
}
/* ---------- หน้าจอ v2.1: ธีมสว่าง/มืด • เช็กลิสต์ Playlist 11 แบบ • ความพร้อมของใบเช็ค • ทัวร์แนะนำ • ระบบทำงานอย่างไร ---------- */
/* ส่วนนี้คือหน้าจอ ส่วนอ่าน Playlist และเติมใบเช็ค (ด้านบน) แก้เพียงเล็กน้อย (แถบความคืบหน้า และ Show DC ไม่กำหนดวันทำงาน) — ผลการเติมของไฟล์ชุดเดียวกันเหมือนเวอร์ชัน 1.0 ทุกไบต์ */
const VERTXT = 'PHOTO CHECK STUDIO (ระบบเติมใบเช็ครูป) เวอร์ชัน 5.6.8 (2 ธ.ค. 2569)';
const IC = {
  up: '<svg viewBox="0 0 24 24"><path d="M12 15V4m0 0L7.5 8.5M12 4l4.5 4.5M4 15v3.5A1.5 1.5 0 0 0 5.5 20h13a1.5 1.5 0 0 0 1.5-1.5V15"/></svg>',
  folder:
    '<svg viewBox="0 0 24 24"><path d="M3 7.5A1.5 1.5 0 0 1 4.5 6H9l2 2h8.5A1.5 1.5 0 0 1 21 9.5v8a1.5 1.5 0 0 1-1.5 1.5h-15A1.5 1.5 0 0 1 3 17.5z"/></svg>',
  save: '<svg viewBox="0 0 24 24"><path d="M5 4h11l3 3v12a1 1 0 0 1-1 1H6a1 1 0 0 1-1-1zM8 4v5h7V4M8 20v-6h8v6"/></svg>',
  dl: '<svg viewBox="0 0 24 24"><path d="M12 4v11m0 0-4.5-4.5M12 15l4.5-4.5M4 19h16"/></svg>',
  reset: '<svg viewBox="0 0 24 24"><path d="M4.5 12a7.5 7.5 0 1 0 2.2-5.3M4.5 4v3.5H8"/></svg>',
  search: '<svg viewBox="0 0 24 24"><circle cx="11" cy="11" r="6.5"/><path d="m20 20-4.2-4.2"/></svg>',
  x: '<svg viewBox="0 0 24 24"><path d="M7 7l10 10M17 7 7 17"/></svg>',
  trash:
    '<svg viewBox="0 0 24 24"><path d="M4.5 7h15M10 11v6m4-6v6M6.5 7l.8 12.2a1 1 0 0 0 1 .8h7.4a1 1 0 0 0 1-.8L17.5 7M9.5 7V4.5h5V7"/></svg>',
  au: '<svg viewBox="0 0 24 24"><path d="m6.5 14.5 5.5-5.5 5.5 5.5"/></svg>',
  ad: '<svg viewBox="0 0 24 24"><path d="m6.5 9.5 5.5 5.5 5.5-5.5"/></svg>',
  chev: '<svg viewBox="0 0 24 24"><path d="m6.5 9.5 5.5 5.5 5.5-5.5"/></svg>',
  check: '<svg viewBox="0 0 24 24"><path d="m5.5 12.5 4.5 4.5 8.5-9.5"/></svg>',
  back: '<svg viewBox="0 0 24 24"><path d="M19 12H5m0 0 6-6m-6 6 6 6"/></svg>',
  sheet:
    '<svg viewBox="0 0 48 48"><path d="M28 5H13a3 3 0 0 0-3 3v32a3 3 0 0 0 3 3h22a3 3 0 0 0 3-3V15z" fill="#eef2f7" stroke="none"/><path d="M28 5v10h10" fill="#c8d2e0" stroke="none"/><rect x="4" y="17" width="20" height="18" rx="2.5" fill="#21a366" stroke="none"/><path d="m9 21 10 10m0-10L9 31" stroke="#fff" stroke-width="2.6"/><path d="M27 22h7M27 27h7M27 32h7" stroke="#7c8aa0" stroke-width="2"/></svg>',
  sun: '<svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="4"/><path d="M12 2.5v2.2M12 19.3v2.2M2.5 12h2.2M19.3 12h2.2M5.3 5.3l1.6 1.6M17.1 17.1l1.6 1.6M5.3 18.7l1.6-1.6M17.1 6.9l1.6-1.6"/></svg>',
  moon: '<svg viewBox="0 0 24 24"><path d="M19.5 14.6A8 8 0 0 1 9.4 4.5a8 8 0 1 0 10.1 10.1z"/></svg>',
  tour: '<svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="8.5"/><path d="m15.4 8.6-2.1 4.7-4.7 2.1 2.1-4.7z"/></svg>',
  book: '<svg viewBox="0 0 24 24"><path d="M4 5.5A1.5 1.5 0 0 1 5.5 4H11v16H5.5A1.5 1.5 0 0 1 4 18.5zM20 5.5A1.5 1.5 0 0 0 18.5 4H13v16h5.5a1.5 1.5 0 0 0 1.5-1.5z"/></svg>',
  how: '<svg viewBox="0 0 24 24"><rect x="3" y="4" width="7" height="6" rx="1.5"/><rect x="14" y="14" width="7" height="6" rx="1.5"/><path d="M10 7h3.5A2.5 2.5 0 0 1 16 9.5V14"/></svg>',
  warn: '<svg viewBox="0 0 24 24"><path d="M12 3.8 2.6 20h18.8z"/><path d="M12 10v4.6M12 17.3v.2"/></svg>',
  okc: '<svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="8.5"/><path d="m8.2 12.3 2.6 2.6 5-5.4"/></svg>',
  info: '<svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="8.5"/><path d="M12 11v5.5M12 7.8v.2"/></svg>',
};

/* ----- จำค่าในเครื่อง (ถ้าเบราว์เซอร์ไม่ให้เก็บ ใช้ค่าชั่วคราวแทน) ----- */
const MEM = {},
  store = {
    get: k => {
      try {
        const v = localStorage.getItem(k);
        return v == null ? (MEM[k] ?? null) : v;
      } catch (_) {
        return MEM[k] ?? null;
      }
    },
    set: (k, v) => {
      MEM[k] = v;
      try {
        localStorage.setItem(k, v);
      } catch (_) {}
    },
  };
let THEME = document.documentElement.dataset.theme === 'dark' ? 'dark' : 'light';
const setTheme = t => {
  THEME = t;
  document.documentElement.dataset.theme = t;
};
/* 3.14: ค่าเริ่มต้น = โหมดมืดโทนน้ำเงินกรม (ไม่ตามธีมของเครื่อง) เลือกเองแล้วระบบจำไว้ใน ps_theme */

OP.col1 = store.get('ps_col1') || '';
OP.nostAdd = store.get('ps_nost') === '1';
/* 4.5 */ OP.amv = store.get('ps_amv') !== '0';
/* 5.5.21: ย้ายจอตามฐานข้อมูลให้เอง (ค่าเริ่มต้น เปิด) */ OP.col2 = store.get('ps_col2') || '';
OP.padc = store.get('ps_padc') || '';
try {
  FRZOUT = new Set(JSON.parse(store.get('ps_frzout') || '[]'));
} catch (_) {
  FRZOUT = new Set();
}
let adv = false,
  HELP = false,
  HOW = false,
  PASTE = false,
  WELCOME = !store.get('ps_welcomed'),
  TOUR = null,
  pendTour = null,
  SCANNING = false,
  LIT = new Set();
const RO = new Set();
let FOCUSSEL = null,
  TOURWAS = false,
  BUSY = null,
  FILLING = false,
  BASEERR = '',
  TQ = '',
  FLOPEN = false,
  RETF = null,
  FOCUSNEW = null,
  MDOWN = null,
  PTR = false,
  DEFER = false,
  TDRAWN = '',
  OVK = '',
  WDAY = null,
  FLV = 'k',
  FLQ = ''; /* 5.5.59: WDAY = วันที่เลือกดูในเช็กลิสต์หลายวัน • FLV/FLQ = มุมมอง/คำค้นของตารางไฟล์ Playlist */
const TH = [
  'ม.ค.',
  'ก.พ.',
  'มี.ค.',
  'เม.ย.',
  'พ.ค.',
  'มิ.ย.',
  'ก.ค.',
  'ส.ค.',
  'ก.ย.',
  'ต.ค.',
  'พ.ย.',
  'ธ.ค.',
];
const thd = d => (d ? `${d.getUTCDate()} ${TH[d.getUTCMonth()]} ${d.getUTCFullYear() + 543}` : '-');
const thdS = d => (d ? `${d.getUTCDate()} ${TH[d.getUTCMonth()]}` : '-');
const end = d =>
  d
    ? `${d.getUTCDate()}-${'JanFebMarAprMayJunJulAugSepOctNovDec'.substr(d.getUTCMonth() * 3, 3)}-${String(d.getUTCFullYear()).slice(2)}`
    : '';
function say(t) {
  const m = $('#msg');
  m.textContent = t;
  m.classList.add('show');
  clearTimeout(say.t);
  say.t = setTimeout(() => m.classList.remove('show'), 4500);
}
const esc2 = v => esc(v ?? '');
const OPDEF = {
  hand: true,
  arr: true,
  media: 'ทั้งหมด',
  sort: 'orig',
  newOnly: false,
  dedupe: true,
  off: false,
  r2: 'cont',
  arrMk: true,
  arrSort: true,
};
const OPNAME = {
  hand: 'เติมแบบที่ทีมทำมือ',
  media: 'สื่อ',
  sort: 'เรียงลำดับ',
  newOnly: 'เฉพาะหนัง “ขึ้นใหม่”',
  dedupe: 'ตัดชื่อซ้ำในจอเดียวกัน',
  off: 'รวมรายการปลดต่อท้าย',
  r2: 'วันที่ 16 เป็นต้นไป',
  arr: 'จอย้ายแพค ย้ายชีตให้',
  arrMk: 'สร้างชีตใหม่ถ้าไม่มีชีตของแพคนั้น',
  arrSort: 'เรียงจอในชีตตามเลขจอ',
};
const advChg = () => optChanged().filter(k => k !== 'hand' && k !== 'arr').length;
const optChanged = () =>
  Object.keys(OPDEF)
    .filter(k => (k !== 'sort' || !OP.hand) && (k !== 'r2' || OP.hand) && (!/^arr./.test(k) || OP.arr))
    .filter(k => OP[k] !== OPDEF[k]);
const arrOn = o =>
  !!(
    o.arr &&
    o.hand &&
    o.media === 'ทั้งหมด'
  ); /* จัดจอได้เมื่อเติมแบบที่ทีมทำมือ และเติมทุกสื่อ (ระบบจัดแถวของจอที่ย้ายตอนเติม) */
/* ----- สีแถบวันที่: ค่ากลาง (OP.col1/col2) และแยกรายไฟล์ (จำไว้ในเครื่องตามชื่อไฟล์) ----- */
const COLS = [
  ['', 'ตามชีต'],
  ['FF002060', 'น้ำเงินเข้ม'],
  ['FF4472C4', 'ฟ้า'],
  ['FF2F5597', 'ฟ้าเข้ม'],
  ['FF375623', 'เขียว'],
];
const swHex = c => (c ? '#' + String(c).slice(-6) : '');
const colName = c => (COLS.find(x => x[0] === c) || [0, 'สีที่เลือกเอง'])[1];
const fkey = n => 'ps_fcol:' + String(n).replace(/\.(xlsm|xlsx)$/i, '');
const fcol = n => {
  try {
    const o = JSON.parse(store.get(fkey(n)) || '{}');
    return { ...o, 1: o[1] || '', 2: o[2] || '' };
  } catch (_) {
    return { 1: '', 2: '' };
  }
}; /* k16 = ต่อสัญญาวันที่ 16 แถวเดิมไม่ใส่ออก */
const effCol = (r, f) => (f && fcol(f.name)[r]) || OP['col' + r] || '';
/* ----- สีช่องว่างเหนือแถบวันที่ (3.9): ค่ากลาง OP.padc และแยกรายไฟล์ (fcol .p) ----- */
const PADS = [
  ['', 'ตามชีต'],
  ['FF8AEDFE', 'ฟ้าอ่อน'],
  ['FFFFF2A8', 'เหลืองอ่อน'],
  ['FFC9F2C7', 'เขียวอ่อน'],
  ['FFFFD6E7', 'ชมพูอ่อน'],
  ['FFFFDDB8', 'ส้มอ่อน'],
  ['FFE2E5EA', 'เทาอ่อน'],
];
const padName = c => (PADS.find(x => x[0] === c) || [0, 'สีที่เลือกเอง'])[1];
const padHist = () => {
  try {
    const a = JSON.parse(store.get('ps_padh') || '[]');
    return Array.isArray(a) ? a : [];
  } catch (_) {
    return [];
  }
};
const padAdd = c => {
  const x = String(c || '')
    .slice(-6)
    .toUpperCase();
  if (!/^[0-9A-F]{6}$/.test(x)) return;
  const a = padHist();
  if (!a.includes(x)) {
    a.push(x);
    store.set('ps_padh', JSON.stringify(a.slice(-12)));
  }
}; /* สีที่เคยเลือกเอง: ชีตที่ใช้สีนั้นอยู่ ตอนตั้งกลับเป็น “ตามชีต” ระบบยังอ่านออก */
const effPad = f => (f && fcol(f.name).p) || OP.padc || '';
const shownCol = (r, f) => effCol(r, f) || (r === 2 ? 'FF4472C4' : 'FF002060');
function vPadPick() {
  const cur = OP.padc || '',
    custom = cur && !PADS.some(x => x[0] === cur);
  return `<div class="swl" role="group" aria-label="สีช่องว่างเหนือแถบวันที่">${PADS.map(([c, t]) => `<button class="swb ${cur === c ? 'on' : ''}" data-a="padc" data-k="${c}" aria-pressed="${cur === c}" title="${t}">${c ? `<i style="background:${swHex(c)}"></i>` : '<i class="autop"></i>'}<span>${t}</span></button>`).join('')}<button class="swb ${custom ? 'on' : ''}" data-a="padcc" aria-pressed="${!!custom}" title="เลือกสีเอง"><i class="${custom ? '' : 'rb'}" style="${custom ? 'background:' + swHex(cur) : ''}"></i><span>เลือกเอง</span></button></div>`;
}
function vColPick(k) {
  const cur = OP['col' + k],
    custom = cur && !COLS.some(x => x[0] === cur);
  return `<div class="swl" role="group" aria-label="สีแถบรอบ ${k === 2 ? '16–สิ้นเดือน' : '1–15'}">${COLS.map(([c, t]) => `<button class="swb ${cur === c ? 'on' : ''}" data-a="col" data-k="${k}|${c}" aria-pressed="${cur === c}" title="${t}">${c ? `<i style="background:${swHex(c)}"></i>` : '<i class="auto"></i>'}<span>${t}</span></button>`).join('')}<button class="swb ${custom ? 'on' : ''}" data-a="colc" data-k="${k}" aria-pressed="${!!custom}" title="เลือกสีเอง"><i class="${custom ? '' : 'rb'}" style="${custom ? 'background:' + swHex(cur) : ''}"></i><span>เลือกเอง</span></button></div>`;
}

/* ----- วันที่ทำงานที่พิมพ์เอง: ตรวจให้เข้มงวด รองรับปี พ.ศ. 2 หลัก (69 = 2569) และเดือนภาษาไทย ----- */
function parseUserDate(s) {
  s = String(s).trim().replace(/\s+/g, ' ');
  let d,
    m,
    y = null,
    q;
  if ((q = s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})$/))) {
    y = yy(q[1]);
    m = +q[2] - 1;
    d = +q[3];
  } else if ((q = s.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{2}|\d{4})$/))) {
    d = +q[1];
    m = +q[2] - 1;
    y = yy(q[3]);
  } else if ((q = s.match(/^(\d{1,2})[-\/ ]?([A-Za-z]{3,9})\.?(?:[-\/ ]?(\d{2}|\d{4}))?$/))) {
    const k = q[2].slice(0, 3).toLowerCase();
    if (!(k in MON)) return null;
    d = +q[1];
    m = MON[k];
    if (q[3]) y = yy(q[3]);
  } else if (
    (q = s
      .replace(/\s/g, '')
      .match(
        /^(\d{1,2})-?(ม\.?ค\.?|ก\.?พ\.?|มี\.?ค\.?|เม\.?ย\.?|พ\.?ค\.?|มิ\.?ย\.?|ก\.?ค\.?|ส\.?ค\.?|ก\.?ย\.?|ต\.?ค\.?|พ\.?ย\.?|ธ\.?ค\.?)-?(\d{2}|\d{4})?$/,
      ))
  ) {
    const k = Object.keys(THM).find(x => x.replace(/\./g, '') === q[2].replace(/\./g, ''));
    if (!k) return null;
    d = +q[1];
    m = THM[k];
    if (q[3]) y = yy(q[3]);
  } else return null;
  if (y == null) y = (PLD || new Date()).getUTCFullYear();
  if (!(m >= 0 && m <= 11) || d < 1 || y < 2000 || y > 2100) return null;
  const D = new Date(Date.UTC(y, m, d));
  return D.getUTCMonth() === m && D.getUTCDate() === d ? D : null;
}

/* ----- Playlist 11 แบบที่ระบบใช้ ----- */
const KINDS = [
  { k: '40Blue', c: 'b', g: 1, has: s => s.m === '40Blue' },
  { k: '40Red', c: 'r', g: 1, has: s => s.m === '40Red' },
  { k: '80Blue', c: 'b', g: 1, has: s => s.m === '80Blue' },
  { k: '80Red', c: 'r', g: 1, has: s => s.m === '80Red' },
  { k: 'CITY', c: 'c', g: 1, has: s => s.m === 'CITY' },
  { k: 'Spare', c: 's', g: 1, has: s => s.m === 'Spare' },
  { k: 'Signature Max', c: 'g', has: s => s.m === 'Signature Max' },
  { k: 'Show DC', c: 'p', latest: true, tip: 'ไม่ได้ส่งทุกวัน', has: s => s.m === 'Show DC / Prudential' },
  { k: 'BKJ1', c: 'j', has: s => s.m === 'Bangkok Jams' && s.c === 'BKJ1 ALL' },
  { k: 'BKJ2', c: 'j', has: s => s.m === 'Bangkok Jams' && /^BKJ2/.test(s.c) },
  { k: 'Metro LED', c: 'm', tip: 'มาทางอีเมล (ตั้งแต่ พ.ย. 2569)', has: s => s.m === 'MetroLED' },
  { k: 'Rama9 Connect', c: 'g', x: 1, has: s => s.m === 'Rama9 Connect' },
  { k: 'Digital MRT', c: 'b', x: 1, latest: true, tip: 'ไม่ได้ส่งทุกวัน', has: s => s.m === 'Digital MRT' },
  { k: 'Gateway X', c: 'p', x: 1, latest: true, tip: 'ไม่ได้ส่งทุกวัน', has: s => s.m === 'Gateway X' },
  { k: 'Air Traveller', c: 'c', x: 1, has: s => s.m === 'Air Traveller' },
  {
    k: 'The 20',
    c: 'r',
    x: 1,
    latest: true,
    tip: 'ไม่ได้ส่งทุกวัน',
    has: s => s.m === 'The 20',
  } /* 5.3.3: Digital MRT / Gateway X / The 20 ไม่ได้ส่งทุกวัน */,
  { k: 'LA PlanB', c: 'm', x: 1, latest: true, tip: 'ไม่ได้ส่งทุกวัน', has: s => s.m === 'LA PlanB' },
  /* 4.4: ห้าง / อาคาร (v) — ไม่นับใน 11 แบบ • ไฟล์บางแบบไม่ได้ส่งทุกวัน จึงใช้ฉบับล่าสุดที่มีได้ (latest) */
  {
    k: 'Siam Paragon In Mall',
    c: 'g',
    x: 1,
    v: 1,
    day: 1,
    latest: true,
    has: s => s.m === 'Siam Paragon In Mall',
  },
  {
    k: 'Siam Paragon Facade',
    c: 'p',
    x: 1,
    v: 1,
    day: 1,
    latest: true,
    has: s => s.m === 'Siam Paragon Facade',
  },
  { k: 'Paragon Max', c: 'r', x: 1, v: 1, day: 1, latest: true, has: s => s.m === 'Paragon Max' },
  {
    k: 'Parc Paragon / Interchange',
    c: 'b',
    x: 1,
    v: 1,
    day: 1,
    latest: true,
    has: s => s.m === 'Parc Paragon / Interchange',
  },
  { k: 'Central Network', c: 'c', x: 1, v: 1, day: 1, latest: true, has: s => s.m === 'Central Network' },
  {
    k: 'The District EM',
    c: 's',
    x: 1,
    v: 1,
    latest: true,
    tip: 'ไม่ได้ส่งทุกวัน',
    has: s => s.m === 'The District EM',
  },
  {
    k: 'The Panoramix',
    c: 'p',
    x: 1,
    v: 1,
    latest: true,
    tip: 'ไม่ได้ส่งทุกวัน',
    has: s => s.m === 'The Panoramix',
  },
  { k: 'EMS 5M', c: 'm', x: 1, v: 1, latest: true, tip: 'ไม่ได้ส่งทุกวัน', has: s => s.m === 'EMS 5M' },
  { k: 'UOB Live', c: 'b', x: 1, v: 1, latest: true, tip: 'ไม่ได้ส่งทุกวัน', has: s => s.m === 'UOB Live' },
  { k: 'Nextopia', c: 'j', x: 1, v: 1, latest: true, tip: 'ไม่ได้ส่งทุกวัน', has: s => s.m === 'Nextopia' },
  {
    k: 'LIDO Connect',
    c: 'g',
    x: 1,
    v: 1,
    latest: true,
    tip: 'ไม่ได้ส่งทุกวัน',
    has: s => s.m === 'LIDO Connect',
  },
  { k: 'NTW', c: 'b', x: 1, n: 1, latest: true, has: s => s.m === 'NTW' },
  { k: 'Customize Looker', c: 'c', x: 1, n: 1, latest: true, has: s => s.m === 'Customize Looker' },
];
const kindOn = k => {
  const K = KINDS.find(x => x.k === k);
  return !!K && DB.some(K.has);
};
const kindOfS = s => (KINDS.find(K => K.has(s)) || {}).k || s.m;
function kState(K, wd, db = DB) {
  const L = db.filter(K.has);
  if (!L.length) return { on: false };
  const fm = new Map();
  for (const s of L) if (s.pf) fm.set(s.pf, Math.max(fm.get(s.pf) || 0, s.pd || 0));
  const d = Math.max(0, ...fm.values()),
    ads = L.reduce((n, s) => n + s.rows.filter(r => !r.off).length, 0);
  let st = 'ok';
  if (wd && d && d !== +wd) st = K.latest ? (d < +wd ? 'old' : 'next') : 'mis';
  return { on: true, d, scr: L.length, ads, st };
}

/* ----- ใบเช็คแต่ละไฟล์ใช้ Playlist แบบไหน: อ่านโครงไฟล์ครั้งเดียว แล้วจับคู่จอด้วยกติกาเดียวกับ fillWb ----- */
function sheetNeeds(buf, name) {
  const u = new Uint8Array(buf, 0, Math.min(4, buf.byteLength));
  if (!(u[0] === 0x50 && u[1] === 0x4b)) return { bad: 'ไม่ใช่ไฟล์ Excel (.xlsm / .xlsx) หรือไฟล์เสีย' };
  let wb;
  try {
    wb = XLSX.read(buf.slice(0), { type: 'array', sheetRows: 15 });
  } catch (e) {
    return { bad: 'ไฟล์เสียหรือเปิดไม่ได้' };
  }
  if (!wb || !wb.SheetNames || !wb.SheetNames.length) return { bad: 'ไม่พบชีตในไฟล์นี้' };
  if (
    wb.SheetNames.includes('Index') ||
    wb.SheetNames.some(n => /^รายการหนังโฆษณา/.test(cl(((wb.Sheets[n] || {}).A1 || {}).v))) ||
    isLaWb(wb) ||
    /สรุปรายการหนัง|รายการหนัง/.test(String(name || ''))
  )
    return { bad: 'ไฟล์นี้เป็นไฟล์ Playlist ไม่ใช่ใบเช็ครูป (ใส่ไว้ในขั้นที่ 1)' };
  const S = [],
    named = [],
    X = [],
    avOf = ws => avCols(ws).sort((x, y) => x - y);
  for (const sn of wb.SheetNames) {
    const ws = wb.Sheets[sn];
    if (!ws || notChk(sn)) continue;
    const media = mediaOf(sn),
      blocks = [];
    let brow = 0;
    for (const rw of [11, 10, 12]) {
      if (blocks.length) break;
      for (const k of Object.keys(ws)) {
        const m = k.match(new RegExp('^([A-Z]+)' + rw + '$')),
          c = m && codeOf(ws[k].v);
        if (c) blocks.push([col2n(m[1]), c]);
      }
      if (blocks.length) brow = rw;
    }
    if (blocks.length && !media && !avOf(ws).length) blocks.length = 0;
    const names = [];
    if (media && (brow === 11 || brow === 10))
      for (const cn of avOf(ws)) {
        if (blocks.some(x => x[0] === cn)) continue;
        const raw = cl((ws[n2col(cn) + brow] || {}).v);
        /* 5.5.17 */ if (raw && nrm(raw).length >= 3) names.push(raw);
      }
    if (blocks.length && avRowOf(ws) === 10) {
      const av = avOf(ws);
      for (const cn of av.filter(c => !av.includes(c - 1)))
        if (!blocks.some(x => x[0] === cn))
          named.push({ sn, label: lab10(ws, sn, cn), code: txt10(ws, cn).join(' '), k: kind10(ws, sn, cn) });
    }
    if (blocks.length && !media && avRowOf(ws) === 10) {
      const G = new Map();
      for (const [cn, c] of blocks) {
        const m = mediaOf(cl((ws[n2col(cn - 1) + '11'] || {}).v));
        (G.get(m) || G.set(m, []).get(m)).push(c);
      }
      for (const [m, cs] of G) S.push({ sn, media: m, codes: cs, names: [] });
      continue;
    }
    if (blocks.length || names.length) {
      S.push({ sn, media, codes: blocks.map(b => b[1]), names });
      continue;
    }
    if (media) continue; /* fillWb: ข้าม (ไม่พบรหัสจอ) */
    const U = sn.toUpperCase().replace(/[^A-Z0-9]/g, ''),
      av = avOf(ws);
    {
      const xk = xKindOf(sn);
      if (xk && av.length) {
        const xc = xColsOf(ws, xk, av);
        if (xc.codes.length) X.push({ sn, kind: xk, codes: xc.codes });
      }
    } /* 5.5.7: รหัสจอ Bangkok Jams / Metro LED สำหรับตรวจกับฐานข้อมูลจอ */
    if (/METRO/i.test(sn.replace(/[^A-Za-z]/g, '')) && av.length && kindOn('Metro LED')) {
      S.push({ sn, kind: 'Metro LED' });
      continue;
    }
    const jm = U.match(/(?:JAMS?|BKJ)([12])([AB]|(?![0-9]))/);
    if (jm) {
      if (av.length) S.push({ sn, kind: 'BKJ' + jm[1] });
      continue;
    }
    if (/^(ANALYSIS|X+)$/.test(sn.toUpperCase().replace(/[^A-Z]/g, ''))) continue;
    if (/METRO/i.test(sn.replace(/[^A-Za-z]/g, '')) && av.length) {
      S.push({ sn, kind: 'Metro LED' });
      continue;
    }
    const r10 = avRowOf(ws) === 10;
    for (const cn of av.filter(c => !av.includes(c - 1))) {
      const lc = n2col(cn - 1);
      named.push({
        sn,
        label: r10 ? lab10(ws, sn, cn) : cl((ws[lc + '10'] || {}).v),
        code: r10
          ? txt10(ws, cn).join(' ')
          : cl((ws[n2col(cn) + '11'] || {}).v) + cl((ws[n2col(cn) + '12'] || {}).v) ||
            cl((ws[n2col(cn) + '10'] || {}).v) ||
            cl((ws[n2col(cn) + '13'] || {}).v),
        k: r10 ? kind10(ws, sn, cn) : '',
      });
    }
  }
  return {
    S,
    named,
    X,
    names: [...wb.SheetNames],
    sheets: wb.SheetNames.length,
    SM: (() => {
      try {
        return scoreMapWb(wb);
      } catch (_) {
        return null;
      }
    })(),
  };
}
const guessNamed = b => {
  const n = nrm(b.label + ' ' + b.code + ' ' + b.sn);
  return /SHOWDC|SDC|BRAVO|PRUDENTIAL|SATHORN|SAINTLOUIS|สาทร|สาธร|TWINTUBE|TWT|DUSIT|CENTRALPARK/.test(n) ||
    (/EXCHANGETOWER/.test(n) && !/SM/.test(n))
    ? 'Show DC'
    : 'Signature Max';
};
function readyOf(f) {
  const nd = f.nd;
  if (!nd) return null;
  if (nd.bad) return { bad: nd.bad };
  const on = buildOn(OP),
    keys = [...on.keys()],
    all = OP.media === 'ทั้งหมด' ? on : buildOn({ ...OP, media: 'ทั้งหมด' }),
    M = new Map(),
    nf = [],
    warn = [],
    skip = [];
  const add = (k, sn, ok) => {
    const x = M.get(k) || { k, ok: true, sheets: new Set() };
    x.sheets.add(sn);
    x.ok = x.ok && ok;
    M.set(k, x);
  };
  for (const e of nd.S) {
    if (e.kind) {
      add(e.kind, e.sn, kindOn(e.kind));
      continue;
    }
    for (const code of e.codes) {
      if (on.has(e.media + '|' + code)) {
        add(e.media, e.sn, true);
        continue;
      }
      {
        const nk = c => c.replace(/-/g, ''),
          h = e.media
            ? keys.filter(k => k.startsWith(e.media + '|') && nk(k.split('|')[1]) === nk(code))
            : [];
        if (h.length === 1) {
          add(h[0].split('|')[0], e.sn, true);
          continue;
        }
      }
      if (e.media === 'CITY' && on.has('CITY|THE CITY')) {
        add('CITY', e.sn, true);
        continue;
      }
      const h = keys.filter(k => k.split('|')[1] === code);
      if (h.length === 1) {
        const m = h[0].split('|')[0];
        add(m, e.sn, true);
        if (e.media !== 'Spare') warn.push(`${code} (${e.sn}) ใช้รายการของ ${m}`);
        continue;
      }
      if (all !== on && [...all.keys()].some(k => k.split('|')[1] === code)) {
        skip.push(code);
        continue;
      }
      if (e.media && !kindOn(e.media)) add(e.media, e.sn, false);
      else nf.push(`${code} (${e.sn})`);
    }
    for (const raw of e.names) {
      const hit = nameHit(keys, raw),
        own = hit.filter(k => k.startsWith(e.media + '|')),
        pick = own.length === 1 ? own[0] : hit.length === 1 ? hit[0] : null;
      if (pick) add(pick.split('|')[0], e.sn, true);
      else if (!kindOn(e.media)) add(e.media, e.sn, false);
      else nf.push(`${raw} (${e.sn})`);
    }
  }
  for (const b of nd.named) {
    if (b.k && b.k !== 'Signature Max') {
      add(b.k, b.sn, kindOn(b.k));
      continue;
    }
    const s = namedScreen(b.label, b.code, b.sn);
    if (s) {
      add(kindOfS(s), b.sn, true);
      continue;
    }
    const g = guessNamed(b);
    if (!kindOn(g)) add(g, b.sn, false);
    else nf.push(`${b.label || b.code || b.sn} (${b.sn})`);
  }
  const ord = k => {
    const i = KINDS.findIndex(K => K.k === k);
    return i < 0 ? 99 : i;
  };
  const items = [...M.values()]
      .map(x => ({ ...x, sheets: [...x.sheets] }))
      .sort((a, b) => ord(a.k) - ord(b.k)),
    miss = items.filter(x => !x.ok).length;
  return {
    items,
    miss,
    nf,
    warn,
    skip,
    empty: !items.length && !nf.length && !skip.length,
    ok: (items.length > 0 || skip.length > 0) && !miss && !nf.length,
    sheets: nd.sheets,
  };
}
function scanLater() {
  if (SCANNING || BUSY) return;
  const f = C.find(x => !x.nd);
  if (!f) return;
  SCANNING = true;
  setTimeout(() => {
    try {
      f.nd = sheetNeeds(f.buf, f.name);
    } catch (e) {
      f.nd = { bad: 'ไฟล์เสียหรือเปิดไม่ได้' };
    }
    SCANNING = false;
    if (tab === 'fl' || tab === 'home') softView();
    else scanLater();
  }, 30);
}

/* ----- ชิ้นส่วนหน้าจอ ----- */
const STEPS = [
  ['dat', 'ใส่ Playlist'],
  ['pl', 'ตรวจ / แก้ไข'],
  ['fl', 'เติมใบเช็ครูป'],
  ['res', 'ผลการเติม'],
];
const stepKey = () => (tab === 'tl' ? 'pl' : tab);
const tourKey = () => (tab === 'tl' ? 'pl' : tab === 'pl' && cs != null && DB[cs] ? 'ed' : tab);
const stepIx = () => STEPS.findIndex(s => s[0] === stepKey());
function stepSub(k) {
  if (k === 'dat') {
    const n = KINDS.filter(K => !K.x && DB.some(K.has)).length;
    return DB.length ? `${n} จาก 11 แบบ` : 'ยังไม่ได้ใส่';
  }
  if (k === 'pl') {
    const e = DB.filter(s => s.ed).length;
    return e ? `แก้แล้ว ${e} จอ` : 'ไม่บังคับ';
  }
  if (k === 'fl') return C.length ? `ใบเช็ค ${C.length} ไฟล์` : 'ยังไม่ได้ใส่ใบเช็ค';
  return last ? `เติมแล้ว ${last.res.filter(r => r.blob).length} ไฟล์` : 'รอเติม';
}
const stepDone = (k, i, cur) =>
  i < cur &&
  (k === 'dat'
    ? DB.length > 0
    : k === 'pl'
      ? DB.some(s => s.ed)
      : k === 'fl'
        ? C.length > 0 || !!last
        : true);
const vSteps = () => {
  const cur = stepIx();
  return STEPS.map(([k, t], i) => {
    const dn = stepDone(k, i, cur);
    return `<button class="bs ${i === cur ? 'on' : dn ? 'done' : ''}" data-a="tab" data-k="${k}" ${k === 'res' && !last ? 'disabled' : ''} ${i === cur ? 'aria-current="step"' : ''}><span class="n">${dn ? IC.check : i + 1}</span><span><b>${t}</b><small>${stepSub(k)}</small></span></button>`;
  }).join('');
};
const vNav = () => {
  const tl = THEME === 'dark' ? 'เปลี่ยนเป็นโหมดสว่าง' : 'เปลี่ยนเป็นโหมดมืด',
    t = tab === 'tools',
    tk = t && B5TK.includes(TOOLV),
    wd = DB.length ? workDate() : null; /* 5.5.98: 3 เมนู + ช่วยเหลือ */
  const nb = (on, a, tx, ic) =>
    `<button class="${on ? 'on' : ''}" data-a="${a}" ${on ? 'aria-current="page"' : ''}>${ic || ''}<span>${tx}</span></button>`; /* 5.6.2: ไอคอนหน้าเมนู */
  return `<div class="b5nav" role="navigation" aria-label="ส่วนของระบบ" data-tour="sect">${nb(!t, 'fillsec', 'เติมใบเช็ค', IC.fillI)}${nb(t && !tk, 'b5fold', 'โฟลเดอร์และรูป', IC.folder)}${nb(tk, 'b5tool', 'เครื่องมือ', IC.wrench)}</div>
 <div class="b5hr" data-tour="hdr">${wd && !BASEERR ? (G => `<span class="b5dc">Playlist <b>${G ? rngTxt(G) : thd(wd)}</b> • รอบ ${rndOf(+wd)}</span>`)(plDays()) : ''}<button class="b5hb" data-a="help" aria-haspopup="dialog" aria-label="ช่วยเหลือ: วิธีใช้">${IC.book}<span class="b5t">ช่วยเหลือ</span></button><button class="b5hb" data-a="fb" aria-haspopup="dialog" aria-label="แจ้งปัญหา / เสนอแนะ">${IC.chat}<span class="b5t">แจ้งปัญหา</span></button>${(o => `<button class="b5hb ic${o ? '' : ' off'}" data-a="mqtoggle" aria-pressed="${o}" aria-label="ผู้ช่วยน้องโฟกัส: ${o ? 'เปิดอยู่ กดเพื่อปิด' : 'ปิดอยู่ กดเพื่อเปิด'}" title="ผู้ช่วยน้องโฟกัส: ${o ? 'เปิดอยู่' : 'ปิดอยู่'}">${IC.smile}</button>`)(mqOn())}<button class="b5hb ic" data-a="theme" aria-label="${tl}" title="${tl}">${THEME === 'dark' ? IC.sun : IC.moon}</button></div>`;
};
const shead = (t, p, extra = '') =>
  `<div class="shead"><div><h1>${t}</h1>${p ? `<p>${p}</p>` : ''}</div>${extra}</div>`;
const PICK = {
  pl: ['.xlsx,.xlsm,.zip', true],
  ck: ['.xlsx,.xlsm,.zip', true],
  tc: ['.xlsx,.xlsm', true],
  pj: ['.json', false],
  any: ['.xlsx,.xlsm,.zip,.json', true],
  sdb: ['.xlsx,.xlsm,.xls', false],
  nwck: ['.xlsx,.xlsm', false],
};
function openPicker(k) {
  const p = $('#picker');
  if (!p || !PICK[k]) return;
  p.dataset.k = k;
  p.accept = PICK[k][0];
  p.multiple = PICK[k][1];
  p.value = '';
  p.click();
}
const drop = (k, t, s, acc, tour, sm) =>
  `<div class="drop${sm ? ' sm' : ''}" data-dz="${k}" data-a="pick" data-k="${k}" data-tour="${tour}" tabindex="0" role="button" aria-label="${esc(t)} (กด Enter เพื่อเลือกไฟล์)"><span class="dic">${k === 'ck' ? IC.sheet : IC.up}</span><span class="dt"><b>${t}</b><span class="ds">${s}</span></span>${!sm && mqOn() ? `<span class="dmq" aria-hidden="true"><span class="mq mq-i">${mqPic('idle')}</span><span class="mq mq-c">${mqPic(k === 'ck' ? 'catchck' : 'catch')}</span></span>` : ''}</div>`;
const alertHTML = (k, t, body) =>
  `<div class="alert ${k}" role="${k === 'er' ? 'alert' : 'status'}">${k === 'ok' ? IC.okc : k === 'info' ? IC.info : IC.warn}<b>${t}</b><div>${body}</div></div>`;
const rndHTML = wd => {
  const pr = per(wd),
    c = shownCol(pr.two ? 2 : 1);
  return `<span class="rnd"><i style="background:${swHex(c)}">${end(wd)}</i>${pr.two ? (OP.r2 === 'new' ? `รอบ 16–${pr.E.getUTCDate()} ${TH[pr.E.getUTCMonth()]} เริ่มรายการใหม่ ต่อท้ายรอบ 1–15 ในชีตเดิม` : `วันที่ 16–${pr.E.getUTCDate()} ${TH[pr.E.getUTCMonth()]} ทำต่อในรายการเดิม (แถบวันที่สีรอบ 2)`) : `รอบ 1–15 ${TH[pr.E.getUTCMonth()]}`}${effCol(pr.two ? 2 : 1) ? '' : ' (สีตามชีต)'}</span>`;
};
const vBusy = () =>
  BUSY
    ? `<div class="busy" role="status" aria-live="polite"><div class="bbox${mqOn() ? ' mqb' : ''}">${mqOn() ? `<span class="mq" aria-hidden="true">${mqPic('scan')}</span>` : ''}<div class="bin">${vBusyIn()}</div></div></div>`
    : '';
function busyDone() {
  if (BUSY && !FILLING) {
    BUSY = null;
    $('.wrap').inert = false;
  }
}
/* 5.5.81: ปุ่มบันทึก (บันทึกทับไฟล์เดิม / วันที่ถ่าย / ใบเปล่า / ย้ายจอ) — เดิมระหว่างรอ Chrome ถามสิทธิ์ เลือกโฟลเดอร์ หรือเขียนไฟล์ หน้าจอไม่เปลี่ยนเลย ดูเหมือนกดแล้วไม่มีอะไรเกิดขึ้น
   → ขึ้นกล่องบอกทันทีว่ากำลังทำขั้นไหน • ค้างนานบอกวิธีแก้ • กดยกเลิกได้ • บันทึกไม่ได้บอกสาเหตุตามชนิดข้อผิดพลาด */
let SVW = null;
const SVA = new Set(['savedir', 'shotsave', 'blksave', 'sdbsave', 'clrsave']);
const SVTXT = {
  start: ['กำลังเตรียมบันทึก …', ''],
  perm: [
    'รอสิทธิ์แก้ไขไฟล์จาก Chrome',
    'ถ้ามีกล่องเล็ก ๆ ถามใต้แถบที่อยู่ด้านบน ให้กด “แก้ไขไฟล์” หรือ “อนุญาต”',
  ],
  pick: [
    'รอเลือกโฟลเดอร์',
    'หน้าต่างเลือกโฟลเดอร์เปิดอยู่ — เลือกโฟลเดอร์ของใบเช็ค กด “เลือกโฟลเดอร์” แล้วกด “แก้ไขไฟล์”',
  ],
  xl: ['ตรวจว่ามีใบเช็คเปิดอยู่ใน Excel ไหม', ''],
  write: ['กำลังบันทึก', ''],
};
const SVSLOW = {
  start: 'ยังเตรียมไม่เสร็จ — ถ้าค้างนาน กดยกเลิกแล้วกดบันทึกใหม่ หรือใช้ปุ่มดาวน์โหลด',
  perm: 'ยังไม่ได้คำตอบจาก Chrome — กล่องถามสิทธิ์อาจถูกบังหรือถูกปิดไป ลองคลิกไอคอนทางซ้ายของแถบที่อยู่ด้านบน • ถ้าไม่เจอ กด “ยกเลิก” แล้วกดบันทึกใหม่ หรือใช้ปุ่มดาวน์โหลด',
  pick: 'หน้าต่างเลือกโฟลเดอร์ยังไม่ปิด — อาจซ่อนอยู่หลังหน้าจอ (กด Alt+Tab ดู) หรือ Chrome กำลังอ่านโฟลเดอร์บนไดรฟ์เครือข่ายซึ่งช้า',
  xl: 'ตรวจโฟลเดอร์ช้า — โฟลเดอร์อาจอยู่บนไดรฟ์เครือข่าย รอสักครู่',
  write: 'บันทึกช้ากว่าปกติ — ไฟล์อยู่บนไดรฟ์เครือข่าย หรือโปรแกรมสแกนไวรัสกำลังตรวจไฟล์ รอสักครู่',
};
const SVWHY = {
  NotAllowedError:
    'Chrome ไม่ได้ให้สิทธิ์แก้ไฟล์ในโฟลเดอร์นี้ (อาจกด “ไม่อนุญาต” ไป หรือคอมเครื่องนี้ถูกตั้งไม่ให้เว็บแก้ไฟล์) — กดบันทึกใหม่แล้วกด “แก้ไขไฟล์” หรือใช้ปุ่มดาวน์โหลด',
  NoModificationAllowedError:
    'ไฟล์ถูกล็อก — เปิดอยู่ใน Excel หรือเป็นไฟล์อ่านอย่างเดียว ปิดไฟล์ก่อนแล้วกดบันทึกอีกครั้ง',
  NotFoundError:
    'หาโฟลเดอร์หรือไฟล์ไม่เจอ (อาจถูกย้าย ลบ หรือเปลี่ยนชื่อ) — กด “บันทึกไปโฟลเดอร์อื่น” แล้วเลือกโฟลเดอร์ใหม่',
  InvalidModificationError: 'ไฟล์ถูกแก้จากที่อื่นระหว่างบันทึก — กดบันทึกอีกครั้ง',
  InvalidStateError: 'ไฟล์ถูกแก้จากที่อื่นระหว่างบันทึก — กดบันทึกอีกครั้ง',
  QuotaExceededError: 'พื้นที่ดิสก์เต็ม — ลบไฟล์ที่ไม่ใช้ก่อน หรือใช้ปุ่มดาวน์โหลด',
  SecurityError: 'Chrome ไม่ยอมเปิดหน้าต่างเลือกโฟลเดอร์ — กดปุ่มบันทึกอีกครั้ง',
  TypeMismatchError: 'ชื่อนี้เป็นโฟลเดอร์ ไม่ใช่ไฟล์ — ตรวจโฟลเดอร์ที่เลือก',
};
const NOFSA =
  'เบราว์เซอร์นี้บันทึกทับไฟล์ในเครื่องไม่ได้ — เปิดระบบใน Chrome หรือ Edge บนคอมพิวเตอร์ (ไม่ใช่เปิดจาก LINE / Outlook) หรือใช้ปุ่มดาวน์โหลด';
const svWhy = W => {
  const t = [...new Set(W.map(([, e]) => SVWHY[e]).filter(Boolean))];
  return t.length ? t.join(' • ') : 'ปิดไฟล์ใน Excel ก่อน แล้วกดบันทึกอีกครั้ง หรือใช้ปุ่มดาวน์โหลด';
};
const svPick = e =>
  `เลือกโฟลเดอร์ไม่ได้ (${errN(e)}) — ${SVWHY[e && e.name] || 'เลือกโฟลเดอร์ของใบเช็ค เช่น 11 NOV 26\\1-15 (เลือก Desktop ตรง ๆ ไม่ได้)'}`;
function svBegin() {
  SVW = { k: 'start', i: 0, n: 0, f: '', t0: Date.now(), t1: Date.now() };
  BUSY = { sv: 1 };
  $('.wrap').inert = true;
  busyPaint();
  SVW.iv = setInterval(() => {
    if (BUSY && BUSY.sv) busyPaint();
  }, 1000);
}
function svEnd() {
  if (!SVW) return;
  clearInterval(SVW.iv);
  SVW = null;
  if (BUSY && BUSY.sv) {
    BUSY = null;
    $('.wrap').inert = false;
    busyPaint();
  }
}
const svSt = (k, i, n, f) => {
  if (!SVW) return;
  if (SVW.k !== k) SVW.t1 = Date.now();
  Object.assign(SVW, { k, i: i || 0, n: n || 0, f: f || '' });
  busyPaint();
};
const svX = () => !!(SVW && SVW.stop); /* กดยกเลิกแล้ว → หยุดก่อนเขียนไฟล์ถัดไป */
const vSv = () => {
  const w = SVW;
  if (!w) return '';
  const [t, h] = SVTXT[w.k] || SVTXT.start,
    sec = Math.max(0, Math.round((Date.now() - w.t1) / 1000)),
    wr = w.k === 'write' && w.n,
    slow = sec >= 10 && SVSLOW[w.k];
  return `<b>${esc2(wr ? `${t} ${w.i} จาก ${w.n} ไฟล์` : t)}</b>${wr ? `<div class="bar"><i style="width:${Math.round((100 * Math.max(0, w.i - 1)) / Math.max(1, w.n))}%"></i></div>` : ''}${w.f ? `<small>${esc2(w.f)}</small>` : ''}${h ? `<small>${esc2(h)}</small>` : ''}${slow ? `<small class="svslow"><b>${esc2(SVSLOW[w.k])}</b></small>` : ''}<small>ผ่านไป ${sec} วินาที</small><button class="btn secondary bxstop" data-a="svstop">ยกเลิก</button>`;
};
async function busyStep(t, i, n, f, t0) {
  BUSY = { t, i, n, f, t0, stop: !!t0 && n >= 20 };
  busyPaint();
  $('.wrap').inert = true;
  await new Promise(r => requestAnimationFrame(() => setTimeout(r, 0)));
}

/* ----- ขั้นที่ 1 ----- */
/* 4.3: Playlist หลายวัน — รายการวัน แบบที่ขาด และวันที่ขาดไป */
/* 5.5.58: แบบที่ไม่ได้ส่งทุกวัน (Show DC / LA PlanB) ที่วันนั้นไม่มีเลย แต่มีของวันหลัง → [[แบบ, วันที่มี]] (เช่น ใส่ Show DC “On17” ไว้ในชุดวันที่ 16) */
const dayLate = (G, g) =>
  KINDS.filter(K => K.latest && !g.db.some(K.has))
    .map(K => {
      const h = G.find(h => h.d > g.d && h.db.some(K.has));
      return h ? [K.k, h.d] : null;
    })
    .filter(Boolean);
/* 5.5.59: แบบที่ต้องมีทุกวัน (เหมือนเดิมใน vDays) */
const dayCore = G =>
  G.x
    ? KINDS.filter(K => K.x && !K.v && (G.xl || !K.latest) && PFS.some(e => e.p.some(K.has)))
    : G.vl
      ? KINDS.filter(K => K.v && PFS.some(e => e.p.some(K.has)))
      : G.v
        ? KINDS.filter(K => K.day)
        : KINDS.filter(K => !K.x && !K.latest);
const thdW = d => `${THW[d.getUTCDay()]} ${thd(d)}`;
/* 5.5.59: สถานะของแบบ K ในวันที่ i — ok มีไฟล์ของวันนั้น • car ไม่มี ใช้ของวันก่อนหน้า • miss ไม่มี (late = วันหลังที่มีไฟล์ ถ้าเป็นแบบที่ไม่ได้ส่งทุกวัน)
   part มีไม่ครบทุกจอ (แบบที่มาหลายไฟล์ต่างจอกัน เช่น NTW) • old ฉบับเก่า (แบบที่ไม่ได้ส่งทุกวัน) • mis / next ไฟล์เป็นของวันก่อน / หลังวันนั้น */
function kDay(K, G, i) {
  const g = G[i],
    L = g.db.filter(K.has),
    own = g.E.filter(e => e.p.some(K.has));
  if (!L.length) {
    if (own.length) return { st: 'next', fd: Math.max(0, ...own.map(e => e.d)), own };
    const h = K.latest ? G.find((h, j) => j > i && h.E.some(e => e.p.some(K.has))) : null;
    return { st: 'miss', late: h ? h.d : 0 };
  }
  const fd = Math.max(0, ...L.map(s => s.pd || 0));
  if (!own.length) return { st: 'car', fd };
  if (fd && g.d && fd < g.d) return { st: K.latest ? 'old' : 'mis', fd, own };
  if (fd && g.d && fd > g.d) return { st: 'next', fd, own };
  if (
    G.length > 1 &&
    G.some(h => {
      const o = h.E.filter(e => e.p.some(K.has));
      return (
        o.length > 1 &&
        new Set(
          o.map(e =>
            e.p
              .filter(K.has)
              .map(s => s.c)
              .sort()
              .join('|'),
          ),
        ).size > 1
      );
    })
  ) {
    const U = new Set(G.flatMap(h => h.E.flatMap(e => e.p.filter(K.has).map(s => s.c))));
    if (L.length < U.size) return { st: 'part', fd, own, oc: L.length, n: U.size };
  }
  return { st: 'ok', fd, own };
}
/* 5.5.59: ทุกวันใช้ไฟล์ฉบับเก่าไฟล์เดียวกัน (เช่น LA PlanB ฉบับ 12 พ.ย.) → วันที่ของฉบับนั้น */
function kOld(K, G, A) {
  if (!K.latest || A[0].st !== 'old' || !A.every(x => x.st === 'old' || x.st === 'car')) return 0;
  return new Set(
    G.map(g =>
      g.db
        .filter(K.has)
        .map(s => s.pf)
        .sort()
        .join('|'),
    ),
  ).size === 1
    ? A[0].fd
    : 0;
}
const KDT = {
  ok: 'มี',
  car: 'ใช้ของวันก่อน',
  miss: 'ไม่มี',
  part: 'ไม่ครบ',
  old: 'ฉบับเก่า',
  mis: 'วันที่ไม่ตรง',
  next: 'วันที่ไม่ตรง',
};
function vDays(G) {
  if (!G) return '';
  const core = dayCore(G),
    gaps = [];
  for (let i = 1; i < G.length; i++) for (let t = G[i - 1].d + 864e5; t < G[i].d; t += 864e5) gaps.push(t);
  const row = (g, i) => {
    const D = new Date(g.d),
      own = new Set(g.E.flatMap(e => e.p.map(kindOfS))),
      miss = core.filter(K => !own.has(K.k)),
      car = miss.filter(K => g.db.some(K.has)).map(K => K.k),
      non = miss.filter(K => !g.db.some(K.has)).map(K => K.k),
      n = KINDS.filter(K => (G.x ? K.x && !K.v : G.v ? K.v : !K.x) && g.db.some(K.has)).length,
      lat = dayLate(G, g);
    return `<li class="drow${non.length || lat.length ? ' wr' : ''}"><span class="dn">${i + 1}</span><span class="dd"><b>${THW[D.getUTCDay()]} ${thd(D)}</b><small>${g.E.length} ไฟล์ • ${G.x ? n + ' แบบ (Playlist เพิ่มเติม)' : G.v ? n + ' แบบ (ห้าง / อาคาร)' : n + ' จาก 11 แบบ'}</small></span><span class="dk">${car.length ? `<span>ใช้ของวันก่อนหน้า: ${esc(car.join(', '))}</span>` : ''}${non.length ? `<span class="no">ไม่มี: ${esc(non.join(', '))}</span>` : ''}${lat.map(([k, d]) => `<span class="no">ไม่มี ${esc(k)} ของวันนี้ (ไฟล์ที่ใส่เป็นของ ${thdS(new Date(d))}) — ใส่ไฟล์ ${esc(k)} ของวันที่ ${thdS(D)}</span>`).join('')}${!car.length && !non.length && !lat.length ? '<span class="okk">ครบ</span>' : ''}</span><button class="ib" data-a="plday" data-k="${g.d}" aria-label="เอา Playlist วันที่ ${thd(D)} ออก" title="เอาวันนี้ออก">${IC.x}</button></li>`;
  };
  return `<section class="panel days" aria-label="Playlist หลายวัน"><h3 class="sec-t">${IC.cal}ใส่ Playlist ไว้ ${G.length} วัน — ระบบจะเติมต่อกันทีละวัน</h3><p class="dsub">เรียงจากวันแรกไปวันล่าสุด ใบเช็คที่ได้ของแต่ละวันเป็นไฟล์ตั้งต้นของวันถัดไปให้เอง กดเติมครั้งเดียว บันทึกครั้งเดียว • ใส่วันไหนผิด กด × เพื่อเอาออก</p><ol class="dlist">${G.map(row).join('')}</ol>${
    gaps.length
      ? alertHTML(
          'wr',
          `ขาด Playlist ${gaps.length} วัน: ${gaps
            .map(t => {
              const D = new Date(t);
              return THW[D.getUTCDay()] + ' ' + thdS(D);
            })
            .join(', ')}`,
          '<p>ถ้ามี Playlist ของวันนั้น ลากเพิ่มลงกล่องด้านบน ระบบจะแทรกให้ตามวัน ถ้าไม่ใส่ หนังที่ขึ้นใหม่วันนั้นจะไม่ได้ลงใบเช็ค (หนังที่ยังฉายอยู่จะขึ้นใน “กันตกหล่น” หลังเติม)</p>',
        )
      : ''
  }</section>`;
}
function vDateCard(wd, has) {
  if (!has)
    return `<aside class="panel datecard dc0" data-tour="date"><span class="lbl">Playlist วันที่</span><b class="big">ยังไม่มี Playlist</b><span class="src">วันที่จะขึ้นเมื่อใส่ไฟล์ ระบบอ่านจากชื่อไฟล์ให้เอง</span></aside>`;
  {
    const G = plDays();
    if (G)
      return `<aside class="panel datecard" data-tour="date"><span class="lbl">Playlist หลายวัน</span><b class="big">${rngTxt(G)}</b><span class="src">เติมต่อกัน ${G.length} วัน ทีละวัน ตามวันที่ในไฟล์</span>${rndHTML(new Date(G[G.length - 1].d))}</aside>`;
  } /* 4.3 */
  return `<aside class="panel datecard" data-tour="date"><span class="lbl">Playlist วันที่</span><b class="big">${wd ? thd(wd) : 'ไม่พบวันที่'}</b><span class="src">${OP.base ? 'ตามที่พิมพ์ไว้ในขั้นที่ 3' : PLD ? 'จากไฟล์ Playlist ถ้าไม่ตรง แก้ได้ที่หน้าเติมใบเช็ค' : wd ? 'คาดจากวันเริ่มของหนังในไฟล์ ตรวจให้แน่ใจ หรือแก้ในหน้าเติมใบเช็ค' : 'ใส่วันที่เองได้ในขั้นที่ 3'}</span>${BASEERR ? `<span class="src" style="color:var(--er);font-weight:600">วันที่ที่พิมพ์ในขั้นที่ 3 อ่านไม่ได้ ตอนนี้ใช้วันที่จาก Playlist</span>` : ''}${wd ? rndHTML(wd) : ''}</aside>`;
}
/* 5.5.59: เช็กลิสต์หลายวัน — การ์ดแต่ละแบบมีช่องวัน (วันละ 1 แถว) • ปุ่มเลือกดูวัน • สรุปทีละวัน */
function vWallDays(G, wd) {
  const di = G.findIndex(g => g.d === WDAY),
    sel = di >= 0 ? [di] : G.map((_, i) => i),
    dbS = di >= 0 ? G[di].db : DB,
    wdS = di >= 0 ? new Date(G[di].d) : wd,
    two = !G.x && !G.v;
  const kin = K => G.some(g => g.db.some(K.has)),
    ST = new Map(KINDS.map(K => [K, G.map((g, i) => kDay(K, G, i))])),
    core = dayCore(G),
    bad = x => x.st === 'miss' || x.st === 'part' || x.st === 'mis' || x.st === 'next';
  const S = KINDS.filter(K => !K.x),
    SX = KINDS.filter(K => K.x && !K.v && !K.n),
    SV = KINDS.filter(K => K.v),
    SN = KINDS.filter(K => K.n && kin(K));
  const now = new Set(S.filter(K => DB.some(K.has)).map(K => K.k)),
    pow = new Set([...now].filter(k => !LIT.has(k)));
  LIT = now;
  const chip = (x, i) => {
    const D = new Date(G[i].d),
      c = {
        ok: 'dc-ok',
        car: 'dc-car',
        miss: 'dc-miss',
        part: 'dc-part',
        mis: 'dc-part',
        next: 'dc-part',
        old: 'dc-old',
      }[x.st],
      ic = { ok: IC.check, car: IC.reset, miss: IC.x, old: IC.info }[x.st] || IC.warn,
      em =
        x.st === 'part'
          ? `มี ${x.oc} จาก ${x.n} จอ`
          : x.st === 'mis' || x.st === 'next'
            ? 'ไฟล์เป็นของ ' + thd(new Date(x.fd))
            : x.st === 'old'
              ? 'ใช้ฉบับ ' + thd(new Date(x.fd))
              : '',
      ti =
        x.st === 'car'
          ? `ไม่มีไฟล์ของวันนี้ ใช้ของ ${thd(new Date(x.fd))}`
          : x.st === 'miss'
            ? x.late
              ? `ไม่มีของวันนี้ (ไฟล์ที่ใส่เป็นของ ${thd(new Date(x.late))})`
              : 'ไม่มีไฟล์ของวันนี้'
            : x.st === 'ok'
              ? 'มีไฟล์ของวันนี้'
              : x.st === 'part'
                ? `มีไม่ครบทุกจอ (${x.oc} จาก ${x.n} จอ)`
                : x.st === 'old'
                  ? `ไม่ได้ส่งทุกวัน ใช้ฉบับ ${thd(new Date(x.fd))}`
                  : `ไฟล์เป็นของ ${thd(new Date(x.fd))} ไม่ตรงวันนี้`;
    return `<span class="dc ${c}${em ? ' dc2' : ''}" title="${thdW(D)}: ${ti}">${ic}<span><i class="wd">${THW[D.getUTCDay()]} </i>${thd(D)}</span>${em ? `<em>${em}</em>` : ''}</span>`;
  };
  const tile = K => {
    const s = kState(K, wdS, dbS),
      A = ST.get(K),
      on = kin(K),
      w = on && sel.some(i => bad(A[i])),
      oa = kOld(K, G, A);
    const st = !s.on
      ? on
        ? 'ไม่มีของวันนี้'
        : K.tip
          ? `ยังไม่ได้ใส่ (${K.tip})`
          : 'ยังไม่ได้ใส่'
      : `${s.scr.toLocaleString()} จอ · ${s.ads.toLocaleString()} รายการ`;
    const strip =
      oa && di < 0
        ? `<span class="dc dc-old dc-all" title="ไม่ได้ส่งทุกวัน ใช้ฉบับ ${thd(new Date(oa))} ทุกวัน"><span>${IC.info}ฉบับ ${thd(new Date(oa))}</span><small>ใช้ทั้ง ${G.length} วัน</small></span>`
        : sel.map(i => chip(A[i], i)).join('');
    return `<div class="tile k-${K.c}${on ? ' on' : ''}${w ? ' wr' : ''}${pow.has(K.k) ? ' pow' : ''}" role="listitem" aria-label="${K.k}: ${st} — ${sel.map(i => thdW(new Date(G[i].d)) + ' ' + KDT[A[i].st]).join(', ')}"><span class="led" aria-hidden="true"></span><b>${K.k}</b><small>${st}</small><div class="kdays" aria-hidden="true">${strip}</div></div>`;
  };
  const cnt = g => KINDS.filter(K => (G.x ? K.x && !K.v : G.v ? K.v : !K.x) && g.db.some(K.has)).length;
  const prob = i => {
    const g = G[i],
      miss = [],
      lat = [],
      warn = [];
    for (const K of KINDS) {
      const x = ST.get(K)[i];
      if (x.st === 'miss') {
        if (x.late) lat.push([K.k, x.late]);
        else if (kin(K) || core.includes(K)) miss.push(K.k);
      } else if (x.st === 'part') warn.push(`${K.k} มีไม่ครบ (${x.oc} จาก ${x.n} จอ)`);
      else if (x.st === 'mis' || x.st === 'next') warn.push(`${K.k} เป็นไฟล์ของ ${thd(new Date(x.fd))}`);
    }
    return { miss, lat, warn, n: cnt(g) };
  };
  const P = G.map((_, i) => prob(i)),
    okDay = i => !P[i].miss.length && !P[i].lat.length && !P[i].warn.length;
  const D0 = new Date(G[0].d),
    D1 = new Date(G[G.length - 1].d),
    rng =
      D0.getUTCMonth() === D1.getUTCMonth() && D0.getUTCFullYear() === D1.getUTCFullYear()
        ? `${THW[D0.getUTCDay()]} ${D0.getUTCDate()} – ${thdW(D1)}`
        : `${thdW(D0)} – ${thdW(D1)}`;
  const tabs = `<div class="dtabs" role="group" aria-label="เลือกดูวัน"><button class="dtab${di < 0 ? ' on' : ''}" data-a="wday" data-k="" aria-pressed="${di < 0}">ทุกวัน</button>${G.map((g, i) => `<button class="dtab${di === i ? ' on' : ''}" data-a="wday" data-k="${g.d}" aria-pressed="${di === i}">${thdW(new Date(g.d))} <span class="n ${(two ? P[i].n === 11 : true) && okDay(i) ? 'ok' : 'wr'}">${two ? P[i].n + '/11' : P[i].n + ' แบบ'}</span></button>`).join('')}</div>`;
  const grp = (t, L, six) =>
    `<div class="wg${six ? '' : ' o'}"><p>${t}</p><div class="wgrid" role="list">${L.map(tile).join('')}</div></div>`;
  const sums = sel.map(i => {
    const D = new Date(G[i].d),
      { miss, lat, warn, n } = P[i],
      nm = [...miss, ...lat.map(y => y[0])];
    if (okDay(i))
      return `<div class="wsum ok">${IC.okc}<div><b>${thdW(D)} ${!two ? 'ครบ' : n === 11 ? 'ครบ 11 แบบ' : `ไม่มีแบบที่ขาด (${n} จาก 11 แบบ)`}</b></div></div>`;
    return `<div class="wsum wr">${IC.warn}<div><b>${thdW(D)} ${nm.length ? 'ยังขาด ' + esc(nm.join(', ')) : 'ต้องตรวจ'}</b>${lat.map(([k, d]) => `<span>${esc(k)}: ไฟล์ที่ใส่เป็นของ ${thd(new Date(d))} — ใส่ไฟล์ ${esc(k)} ของวันที่ ${thd(D)} ก่อนกดเติม ไม่งั้นจอของ ${esc(k)} วันนั้นจะไม่ได้เติม</span>`).join('')}${warn.length ? `<span>${esc(warn.join(' • '))}</span>` : ''}</div></div>`;
  });
  const leg = `<div class="dlegend" aria-label="ความหมายของช่องวัน">${[
    ['dc-ok', IC.check, 'มีไฟล์ของวันนั้น'],
    ['dc-car', IC.reset, 'ไม่มีของวันนั้น ใช้ของวันก่อนหน้า'],
    ['dc-miss', IC.x, 'ไม่มี'],
    ['dc-part', IC.warn, 'มีไม่ครบ หรือวันที่ไม่ตรง'],
    ['dc-old', IC.info, 'ไม่ได้ส่งทุกวัน ใช้ฉบับล่าสุด'],
  ]
    .map(
      ([c, ic, t]) =>
        `<span><span class="dlk"><span class="dc ${c}">${ic}<span>${c === 'dc-old' ? 'ฉบับเก่า' : thd(D0)}</span></span></span>${t}</span>`,
    )
    .join('')}</div>`;
  const extra = [...new Set(DB.filter(s => !KINDS.some(K => K.has(s))).map(s => s.m))];
  return `<section class="wall" data-tour="wall" aria-label="เช็กลิสต์ Playlist"><div class="wtop md"><div><h2>เช็กลิสต์ Playlist</h2><p class="wsub2">ใส่ไว้ ${G.length} วัน · ${rng} · ระบบเติมต่อกันทีละวัน</p></div>${tabs}</div>
 ${grp(
   'สรุปรายการหนังแยกจอ 6 ไฟล์',
   S.filter(K => K.g),
   1,
 )}${grp(
   'Playlist อื่น 5 ไฟล์',
   S.filter(K => !K.g),
 )}${SX.some(kin) ? grp('Playlist เพิ่มเติม (ใบเช็ค CCTV / MRT / LA PlanB — ไม่นับใน 11 แบบ)', SX) : ''}${SV.some(kin) ? grp('Playlist ห้าง / อาคาร (ใบเช็คจอในห้าง — ไม่นับใน 11 แบบ)', SV) : ''}${SN.length ? grp('NTW (Nationwide) — ระบบอ่านไฟล์ได้แล้ว ยังไม่มีใบเช็คให้เติม', SN) : ''}
 ${leg}<div class="wsums">${sums.join('')}</div>
 ${extra.length ? `<p class="wnote">ไฟล์อื่นที่อ่านได้: ${extra.map(esc).join(', ')}</p>` : ''}</section>`;
}
function vWall(wd) {
  {
    const G = plDays();
    if (G) return vWallDays(G, wd);
  }
  const SX = KINDS.filter(K => K.x && !K.v && !K.n).map(K => ({ K, s: kState(K, wd) })),
    SV = KINDS.filter(K => K.v).map(K => ({ K, s: kState(K, wd) })),
    SN = KINDS.filter(K => K.n).map(K => ({ K, s: kState(K, wd) })),
    S = KINDS.filter(K => !K.x).map(K => ({ K, s: kState(K, wd) })),
    n = S.filter(x => x.s.on).length,
    miss = S.filter(x => !x.s.on).map(x => x.K.k),
    mis = S.filter(x => x.s.on && x.s.st === 'mis').map(x => x.K.k);
  const now = new Set(S.filter(x => x.s.on).map(x => x.K.k)),
    pow = new Set([...now].filter(k => !LIT.has(k)));
  LIT = now;
  const tile = ({ K, s }) => {
    let st,
      w = '';
    if (!s.on) st = K.tip ? `ยังไม่ได้ใส่ (${K.tip})` : 'ยังไม่ได้ใส่';
    else if (s.st === 'mis') {
      w = ' wr';
      st = 'วันที่ไม่ตรงวันทำงาน';
    } else if (s.st === 'next') {
      w = ' wr';
      st = 'ไฟล์ของรอบถัดไป ตรวจว่าตั้งใจใช้';
    } else if (s.st === 'old') st = 'ใช้ฉบับล่าสุดที่มี';
    else st = `${s.scr.toLocaleString()} จอ ${s.ads.toLocaleString()} รายการ`;
    return `<div class="tile k-${K.c}${s.on ? ' on' : ''}${w}${pow.has(K.k) ? ' pow' : ''}" role="listitem" aria-label="${K.k}: ${s.on && s.d ? thd(new Date(s.d)) + ' ' : ''}${st}"><span class="led" aria-hidden="true"></span><b>${K.k}</b>${s.on && s.d ? `<small>${thd(new Date(s.d))}</small>` : ''}<span class="st">${st}</span></div>`;
  };
  const extra = [...new Set(DB.filter(s => !KINDS.some(K => K.has(s))).map(s => s.m))];
  const sum =
    n === 11 && !mis.length
      ? `<div class="wsum ok">${IC.okc}<b>ครบ 11 แบบแล้ว</b><span>ไปเติมใบเช็ครูปได้เลย</span></div>`
      : n
        ? `<div class="wsum">${miss.length ? `<b>ยังขาด ${miss.length} แบบ</b><span>${miss.join(', ')}</span>` : '<b>ครบ 11 แบบ</b>'}${mis.length ? `<b>วันที่ไม่ตรง ${mis.length} แบบ</b><span>${mis.join(', ')} (ช่องไฟเหลือง)</span>` : ''}</div>`
        : `<div class="wsum"><span>ยังไม่ได้ใส่ Playlist ช่องจะสว่างทีละแบบเมื่อใส่ไฟล์</span></div>`;
  return `<section class="wall" data-tour="wall" aria-label="เช็กลิสต์ Playlist"><div class="wtop"><h2>เช็กลิสต์ Playlist${wd && plDays() ? `<small class="wsub"> • วันล่าสุด ${thdS(wd)}</small>` : ''}</h2><span class="wcount"><b>${n}</b>จาก 11 แบบ</span></div>
 <div class="wg"><p>สรุปรายการหนังแยกจอ 6 ไฟล์</p><div class="wgrid" role="list">${S.filter(x => x.K.g)
   .map(tile)
   .join('')}</div></div>
 <div class="wg o"><p>Playlist อื่น 5 ไฟล์</p><div class="wgrid" role="list">${S.filter(x => !x.K.g)
   .map(tile)
   .join(
     '',
   )}</div></div>${SX.some(x => x.s.on) ? `<div class="wg o"><p>Playlist เพิ่มเติม (ใบเช็ค CCTV / MRT / LA PlanB — ไม่นับใน 11 แบบ)</p><div class="wgrid" role="list">${SX.map(tile).join('')}</div></div>` : ''}${SV.some(x => x.s.on) ? `<div class="wg o"><p>Playlist ห้าง / อาคาร (ใบเช็คจอในห้าง — ไม่นับใน 11 แบบ)</p><div class="wgrid" role="list">${SV.map(tile).join('')}</div></div>` : ''}${
   SN.some(x => x.s.on)
     ? `<div class="wg o"><p>NTW (Nationwide) — ระบบอ่านไฟล์ได้แล้ว ยังไม่มีใบเช็คให้เติม</p><div class="wgrid" role="list">${SN.filter(
         x => x.s.on,
       )
         .map(tile)
         .join('')}</div></div>`
     : ''
 }
 ${sum}
 ${n && n < 11 ? `<p class="wnote">ถ้าเติมเฉพาะใบเช็คของตัวเอง ใส่เฉพาะแบบที่ใบเช็คนั้นใช้ก็ได้ หน้าเติมใบเช็คจะบอกว่าใบเช็คแต่ละไฟล์ต้องใช้แบบไหน</p>` : ''}
 ${mis.length ? `<p class="wnote">ไฟล์ที่ใส่ทีหลังจะแทนที่ไฟล์เดิมของจอเดียวกัน ใส่ไฟล์ของวันที่ถูกต้องอีกครั้งเพื่อแทนที่</p>` : ''}
 ${extra.length ? `<p class="wnote">ไฟล์อื่นที่อ่านได้: ${extra.map(esc).join(', ')}</p>` : ''}</section>`;
}
const vPLI = () => {
  const P = PLI.filter(x => !x.ack);
  if (!P.length) return '';
  const st = P.filter(x => x.lv === 'stop'),
    inf = P.filter(x => x.lv !== 'stop'),
    grp = a => {
      const M = new Map();
      for (const x of a) {
        if (!M.has(x.f)) M.set(x.f, []);
        M.get(x.f).push(x.t);
      }
      return `<ul>${[...M].map(([f, t]) => `<li><b>${esc(f)}</b><ul>${t.map(y => `<li>${esc(y)}</li>`).join('')}</ul></li>`).join('')}</ul>`;
    };
  return (
    (st.length
      ? alertHTML(
          'wr',
          `ด่านตรวจ Playlist: ต้องตรวจ ${st.length} เรื่องก่อนเติม`,
          grp(st) +
            '<p>ระบบยังเติมได้ แต่ส่วนนี้อาจอ่านผิด ตรวจกับไฟล์ Playlist ก่อน ถ้ารูปแบบไฟล์เปลี่ยนจริง ส่งไฟล์ให้ผู้ดูแลระบบ ตอนกดเติม ระบบจะถามยืนยันอีกครั้ง</p><button class="btn quiet" data-a="clri">ตรวจแล้ว ซ่อนรายการนี้</button>',
        )
      : '') +
    (inf.length
      ? alertHTML(
          'info',
          `ด่านตรวจ Playlist: ข้อสังเกต ${inf.length} เรื่อง`,
          grp(inf) + '<p>ระบบจัดการให้แล้ว หรือไม่กระทบการเติม แจ้งไว้ให้รู้</p>',
        )
      : '')
  );
};
/* 5.5.59: ไฟล์ Playlist ที่ใส่แล้ว — ตาราง แบบ × วัน (เดิมเป็นชิปเรียงต่อกัน) */
const FGRP = [
  ['สรุปรายการหนังแยกจอ', 'blue', K => K.g],
  ['Playlist อื่น', 'gold', K => !K.x && !K.g && !K.ex],
  ['Playlist เพิ่มเติม (CCTV / MRT / LA PlanB)', 'teal', K => K.x && !K.v && !K.n],
  ['ห้าง / อาคาร', 'rose', K => K.v],
  ['NTW (Nationwide) และอื่น ๆ', 'blue', K => K.n],
  ['แบบอื่นที่อ่านได้', 'slate', K => K.ex],
];
const ICDASH = '<svg viewBox="0 0 24 24"><path d="M6 12h12"/></svg>';
function vFiles(MD, wd) {
  let G = MD;
  if (!G) {
    const E = PFS.length
      ? [...PFS].sort((a, b) => a.d - b.d || a.q - b.q)
      : [...new Set(DB.map(s => s.pf).filter(Boolean))].map((f, q) => {
          const p = DB.filter(s => s.pf === f);
          return { f, p, d: Math.max(0, ...p.map(s => s.pd || 0)), q };
        });
    G = [{ d: wd ? +wd : 0, E, db: DB }];
  }
  const nF = G.reduce((n, g) => n + g.E.length, 0),
    skip = PLX.filter(x => x.info);
  if (!nF && !skip.length) return '';
  const multi = G.length > 1,
    V = FLV === 'd' && multi ? 'd' : FLV === 'w' ? 'w' : 'k',
    allE = G.flatMap(g => g.E);
  const ex = [...new Set(allE.flatMap(e => e.p.filter(s => !KINDS.some(K => K.has(s))).map(s => s.m)))].map(
    m => ({ k: m, c: 's', ex: 1, has: s => s.m === m && !KINDS.some(K => K.has(s)) }),
  );
  const R = [...KINDS, ...ex]
    .filter(K => allE.some(e => e.p.some(K.has)) || G.some(g => g.db.some(K.has)))
    .map(K => {
      const S = G.map((g, i) => kDay(K, G, i));
      return {
        K,
        S,
        hl: S.some(x => x.st === 'miss' || x.st === 'part' || x.st === 'mis' || x.st === 'next'),
        oa: multi ? kOld(K, G, S) : 0,
      };
    });
  const nW = R.filter(r => r.hl).length,
    q = FLQ.trim().toLowerCase();
  const tag = (t, c, ti) =>
    `<span class="ftag${c ? ' ' + c : ''}"${ti ? ` title="${esc(ti)}"` : ''}>${esc(t)}</span>`;
  const fl = (f, tg = '', c = '', ic = IC.sheet, b = '') =>
    `<span class="fli${c ? ' ' + c : ''}"><span class="fic${b}">${ic}</span><span class="fnm" title="${esc(f)}">${esc(f)}</span>${tg}</span>`;
  const msg = (t, c, ic) =>
    `<span class="fli ${c}"><span class="fic b">${ic}</span><span class="fnm">${esc(t)}</span></span>`;
  const srt = o => [...o].sort((a, b) => a.d - b.d || a.q - b.q);
  const cell = (K, x) => {
    if (x.st === 'car') return msg(`ไม่มีไฟล์ของวันนี้ — ใช้ของ ${thd(new Date(x.fd))}`, 'car', IC.reset);
    if (x.st === 'miss')
      return x.late
        ? msg(`ไม่มีของวันนี้ — ไฟล์ที่ใส่เป็นของ ${thd(new Date(x.late))}`, 'wrd', IC.warn)
        : msg('ไม่มีไฟล์', 'miss', IC.x);
    const o = srt(x.own),
      le = o[o.length - 1],
      sc = e => e.p.filter(K.has).map(s => s.c),
      ls = new Set(sc(le)),
      rev = o.every(e => sc(e).every(c => ls.has(c)));
    const t =
      x.st === 'old'
        ? tag('ฉบับ ' + thd(new Date(x.fd)), 'in', 'ไม่ได้ส่งทุกวัน ใช้ฉบับล่าสุดที่มี')
        : x.st === 'mis' || x.st === 'next'
          ? tag(
              'ไฟล์ ' + thd(new Date(x.fd)),
              'wr',
              x.st === 'next' ? 'เป็นไฟล์ของวันหลังวันนี้' : 'วันที่ของไฟล์ไม่ตรงวันนี้',
            )
          : x.st === 'part'
            ? tag(`${x.oc}/${x.n} จอ`, 'wr', 'บางจอไม่มีในไฟล์ของวันนี้')
            : '';
    if (rev)
      return fl(
        le.f,
        (o.length > 1
          ? tag(
              `+${o.length - 1} ฉบับ`,
              '',
              `ระบบใช้ไฟล์ที่ใส่ทีหลัง • ฉบับก่อนหน้า: ${o
                .slice(0, -1)
                .map(e => e.f)
                .join(' • ')}`,
            )
          : '') + t,
      );
    return o.map((e, j) => fl(e.f, j === o.length - 1 ? t : '')).join('');
  };
  const key = r => (r.K.k + ' ' + r.S.flatMap(x => (x.own || []).map(e => e.f)).join(' ')).toLowerCase(),
    hid = k => (q && !k.includes(q) ? ' hidden' : '');
  const cols = V === 'd' ? 1 : G.length,
    style = `style="--fcols:minmax(120px,170px) repeat(${cols},minmax(220px,1fr));min-width:${170 + cols * 220}px"`;
  let body = '';
  const row = (r, cells, gi, hl) => {
    const k = key(r);
    return `<div class="ftr${hl ? ' hl' : ''}" role="row" data-g="${gi}" data-s="${esc(k)}"${hid(k)}><div class="fkind" role="cell">${esc(r.K.k)}</div>${cells}</div>`;
  };
  if (V === 'd')
    G.forEach((g, i) => {
      const D = new Date(g.d),
        rs = R.filter(r => r.S[i].st !== 'miss' || r.hl),
        vis = rs.filter(r => !hid(key(r))).length;
      body += `<div class="ftr tg" data-g="${i}"${vis ? '' : ' hidden'} style="--x:var(--blue)"><div><i></i>${thdW(D)}<small>${g.E.length} ไฟล์</small></div></div>`;
      for (const r of rs) {
        const x = r.S[i];
        body += row(
          r,
          `<div class="fcell" role="cell">${cell(r.K, x)}</div>`,
          i,
          x.st === 'miss' || x.st === 'part' || x.st === 'mis' || x.st === 'next',
        );
      }
    });
  else {
    FGRP.forEach(([t, c, f], gi) => {
      const rs = R.filter(r => f(r.K) && (V !== 'w' || r.hl));
      if (!rs.length) return;
      const vis = rs.filter(r => !hid(key(r))).length;
      body += `<div class="ftr tg" data-g="${gi}"${vis ? '' : ' hidden'} style="--x:var(--${c})"><div><i></i>${t}<small>${rs.length} แบบ</small></div></div>`;
      for (const r of rs) {
        const le = r.oa ? srt(r.S[0].own).pop() : null;
        body += row(
          r,
          le
            ? `<div class="fcell span" role="cell">${fl(le.f, tag(`ฉบับ ${thd(new Date(r.oa))} · ใช้ทั้ง ${G.length} วัน`, 'in', 'ไม่ได้ส่งทุกวัน ใช้ฉบับล่าสุดที่มีทุกวัน'))}</div>`
            : r.S.map(x => `<div class="fcell" role="cell">${cell(r.K, x)}</div>`).join(''),
          gi,
          r.hl,
        );
      }
    });
    if (skip.length && V === 'k') {
      const gi = FGRP.length,
        ks = skip.map(x => ({ x, k: (x.f + ' ' + x.why).toLowerCase() })),
        vis = ks.filter(y => !hid(y.k)).length;
      body += `<div class="ftr tg" data-g="${gi}"${vis ? '' : ' hidden'} style="--x:var(--slate)"><div><i></i>ไม่ได้ใช้ — ระบบข้ามให้<small>${skip.length} ไฟล์</small></div></div>`;
      for (const { x, k } of ks)
        body += `<div class="ftr" role="row" data-g="${gi}" data-s="${esc(k)}"${hid(k)}><div class="fkind" role="cell">${esc(
          String(x.why)
            .split(/\s*[—(]/)[0]
            .slice(0, 40) || 'ไม่ได้ใช้',
        )}</div><div class="fcell span" role="cell">${fl(x.f, tag('ข้าม', '', x.why), 'skip', ICDASH, ' b')}</div></div>`;
    }
  }
  const head =
    V === 'd'
      ? ''
      : `<div class="ftr th" role="row"><div role="columnheader">แบบ</div>${G.map(g => `<div role="columnheader"><b>${g.d ? thdW(new Date(g.d)) : 'ไฟล์ที่ใส่'}</b>${g.E.length} ไฟล์</div>`).join('')}</div>`;
  const seg = `<div class="fseg" role="group" aria-label="มุมมองของตารางไฟล์">${[['k', 'ตามแบบ'], ...(multi ? [['d', 'ตามวัน']] : []), ['w', `เฉพาะที่ต้องดู (${nW})`]].map(([k, t]) => `<button class="${V === k ? 'on' : ''}" data-a="flv" data-k="${k}" aria-pressed="${V === k}">${t}</button>`).join('')}</div>`;
  return `<details class="files" ${FLOPEN ? 'open' : ''}><summary>ไฟล์ Playlist ที่ใส่แล้ว ${nF} ไฟล์${multi ? ` · ${G.length} วัน` : ''}${nW ? ` · <span class="fwarn">ต้องดู ${nW} แบบ</span>` : ''}</summary>
 <div class="ftools">${seg}<label class="fsearch">${IC.search}<input id="flq" type="search" placeholder="ค้นชื่อไฟล์หรือแบบ" value="${esc(FLQ)}" aria-label="ค้นชื่อไฟล์หรือแบบ" autocomplete="off"></label></div>
 ${body ? `<div class="ftbl"><div role="table" aria-label="ไฟล์ Playlist ที่ใส่แล้ว" ${style}>${head}${body}</div></div>` : `<p class="fempty">${V === 'w' ? 'ไม่มีแบบที่ต้องดู — ไฟล์ครบทุกวัน' : 'ยังไม่มีไฟล์'}</p>`}
 <div class="ffoot"><span>ชี้ที่ชื่อไฟล์เพื่อดูชื่อเต็ม · “+2 ฉบับ” = ใส่ไฟล์แบบเดียวกันวันเดียวกันหลายไฟล์ ระบบใช้ไฟล์ที่ใส่ทีหลัง</span>${nW ? '<span>แถวสีเหลือง = ต้องดูก่อนเติม</span>' : ''}</div></details>`;
}
function flApply() {
  const q = FLQ.trim().toLowerCase();
  document.querySelectorAll('.ftbl .ftr[data-s]').forEach(r => {
    r.hidden = !!q && !r.dataset.s.includes(q);
  });
  document.querySelectorAll('.ftbl .ftr.tg[data-g]').forEach(h => {
    h.hidden = ![...document.querySelectorAll(`.ftbl .ftr[data-s][data-g="${h.dataset.g}"]`)].some(
      r => !r.hidden,
    );
  });
}
function vData(part) {
  /* 5.6.0: รวมเข้าหน้าเติมใบเช็คแล้ว — part=alerts / more ใช้ในหน้าเติมใบเช็ค */ const has = DB.length > 0,
    wd = has ? workDate() : null,
    sdc = KINDS.filter(K => K.latest),
    MD = plDays(); /* 5.6.0: หน้าจัดการไฟล์ Playlist แบบใหม่ */
  const fl = MD
    ? PFS.map(e => [e.f, e.d]).sort((a, b) => a[1] - b[1] || (a[0] < b[0] ? -1 : 1))
    : (() => {
        const M = new Map();
        for (const x of DB) if (x.pf && (!M.has(x.pf) || x.pd > M.get(x.pf))) M.set(x.pf, x.pd || 0);
        return [...M];
      })();
  const isSdc = ([f]) =>
    DB.some(
      s => s.pf === f && sdc.some(K => K.has(s)),
    ); /* Show DC / LA PlanB มีช่องบอกสถานะของตัวเอง ไม่นับเป็น “หลายวันปนกัน” */
  const ds = [
    ...new Set(
      fl
        .filter(x => !isSdc(x))
        .map(x => x[1])
        .filter(Boolean),
    ),
  ].sort((a, b) => a - b);
  const KS = KINDS.filter(K => !K.x || DB.some(K.has)),
    nk = KINDS.filter(K => !K.x && DB.some(K.has)).length;
  const item = K => {
    const A = DB.filter(K.has),
      D = [...new Set(A.map(s => s.pd).filter(Boolean))],
      odd = !!(A.length && wd && !MD && !K.latest && D.some(d => Math.abs(d - wd) > 432e5));
    return `<li class="${A.length ? '' : 'miss'}${odd ? ' odd' : ''}" style="--c:${b5c(K.k)}"><span class="b5dot" aria-hidden="true"></span><b>${esc(K.k)}${A.length ? (odd || MD ? `<small>${D.map(d => thdS(new Date(d))).join(', ')}${odd ? ' • คนละวันกับแพคอื่น' : ''}</small>` : '') : `<small>${K.tip ? esc(K.tip) : 'ยังไม่ได้ใส่'}</small>`}</b><span class="b5n">${A.length ? A.length.toLocaleString() + ' จอ' : '—'}</span></li>`;
  };
  const dd = MD ? new Date(MD[MD.length - 1].d) : wd;
  const AL = ` <div class="stack">${
    PLX.some(x => x.info)
      ? alertHTML(
          'info',
          `ไม่ได้ใช้ ${PLX.filter(x => x.info).length} ไฟล์ — ระบบข้ามให้แล้ว`,
          `<ul>${PLX.filter(x => x.info)
            .map(x => `<li><b>${esc(x.f)}</b><br>${esc(x.why)}</li>`)
            .join('')}</ul><button class="btn quiet" data-a="clrx">ซ่อนรายการนี้</button>`,
        )
      : ''
  }${
    PLX.some(x => !x.info)
      ? alertHTML(
          'er',
          `อ่านไม่ได้ ${PLX.filter(x => !x.info).length} ไฟล์ ไฟล์เหล่านี้ยังไม่ได้นำเข้าระบบ`,
          `<ul>${PLX.filter(x => !x.info)
            .map(x => `<li><b>${esc(x.f)}</b><br>${esc(x.why)}</li>`)
            .join(
              '',
            )}</ul><p>ตรวจว่าเป็นไฟล์ Playlist .xlsx ที่ถูกต้อง ไม่ใช่ PDF หรือไฟล์อื่นที่แนบมาในอีเมลเดียวกัน ถ้าถูกแล้วแต่ยังอ่านไม่ได้ ส่งไฟล์ให้ผู้ดูแลระบบ</p><button class="btn quiet" data-a="clrx">ซ่อนรายการนี้</button>`,
        )
      : ''
  }
 ${vPLI()}
 ${!MD && ds.length > 1 ? alertHTML('wr', `ไฟล์ Playlist มีหลายวันปนกัน (${ds.map(d => thd(new Date(d))).join(', ')})`, `<p>ระบบใช้ ${thd(wd)} เป็นวันทำงาน ช่องไฟเหลืองในเช็กลิสต์คือแบบที่ไฟล์เป็นวันอื่น ใส่ไฟล์ของวันที่ถูกต้องแทน หรือกด “ล้าง Playlist (เริ่มวันใหม่)” แล้วใส่เฉพาะไฟล์ของวันนั้น</p>`) : ''}</div>`;
  const OTH = `<section class="b5pn b5oth" aria-labelledby="b5d4"><h2 id="b5d4">อื่น ๆ เกี่ยวกับ Playlist<small>ใช้เป็นครั้งคราว</small></h2><div class="b5bt"><button class="btn secondary" data-a="pickdir" data-k="pl">${IC.folder}เลือก Playlist ทั้งโฟลเดอร์</button>${plwBtn('secondary')}${has ? `<button class="btn secondary" data-a="savepj">${IC.save}บันทึกงานไว้ทำต่อ</button>` : ''}<button class="btn secondary" data-a="pick" data-k="pj">${IC.folder}เปิดงานที่บันทึกไว้</button>${has ? `<button class="btn secondary" data-a="expx">${IC.dl}ส่งออก Playlist (.xlsx)</button><button class="btn secondary" data-a="reset">${IC.reset}ล้าง Playlist (เริ่มวันใหม่)</button>` : ''}</div></section>`;
  if (part === 'alerts') return AL;
  if (part === 'more') return `${vDays(MD)}${AL}${vFiles(MD, wd)}${OTH}`;
  return `<div class="b5head"><div><h1>จัดการไฟล์ Playlist</h1><p>ลากไฟล์ Playlist ทุกไฟล์ของวันมาวางตรงไหนก็ได้ในหน้านี้ • หยุดหลายวัน ใส่ของทุกวันพร้อมกันได้ ระบบเติมต่อกันให้ทีละวัน</p></div><button class="btn secondary" data-a="tab" data-k="fl">${IC.back}กลับไปหน้าเติมใบเช็ค</button></div>
 <div class="b5dg"><section class="b5pn b5pl" data-dz="pl" data-tour="drop-pl" aria-labelledby="b5d1"><h2 id="b5d1">Playlist ทุกแพค<small>${nk} จาก 11 แบบ</small></h2>
  ${b5gauge()}${has ? `<ul class="b5ln">${KS.map(item).join('')}</ul>` : `<button class="b5emp" data-a="pick" data-k="pl">${IC.up}<b>ลาก Playlist มาวางที่นี่</b><span>หรือคลิกเพื่อเลือกไฟล์ .xlsx / .xls / .zip ไม่ต้องแตกไฟล์</span></button>`}</section>
 <div class="b5dc2"><section class="b5pn b5dt2" aria-labelledby="b5d2"><h2 id="b5d2">วันที่ของ Playlist</h2>
  ${has && dd ? `<p class="b5big">${MD ? rngTxt(MD) : thd(dd)}</p>${MD ? `<p class="b5dts">เติมต่อกัน ${MD.length} วัน ทีละวัน ตามวันที่ในไฟล์</p>` : '<p class="b5dts">ระบบอ่านจากไฟล์ Playlist ถ้าไม่ตรง แก้ได้ที่หน้าเติมใบเช็ค</p>'}${rndHTML(dd)}` : '<p class="b5big b5mut">ยังไม่มี Playlist</p><p class="b5dts">วันที่จะขึ้นเองเมื่อใส่ไฟล์ ระบบอ่านจากไฟล์ให้</p>'}</section>
 <section class="b5pn" aria-labelledby="b5d3"><h2 id="b5d3">เพิ่มไฟล์</h2>
  <div class="b5bt b5col"><button class="btn primary" data-a="pick" data-k="pl">${IC.up}${has ? 'เพิ่มหรือเปลี่ยนไฟล์ Playlist' : 'เลือกไฟล์ Playlist'}</button>${plpBtn('secondary')}<button class="btn secondary" data-a="pickdir" data-k="pl">${IC.folder}เลือกทั้งโฟลเดอร์</button>${plwBtn('secondary')}</div>
  <p class="b5dts">ไฟล์ใหม่ของจอเดียวกันจะแทนที่ของเดิม • เลือกทั้งโฟลเดอร์ได้ เช่น โฟลเดอร์วันที่ 1 กับ 2 หรือโฟลเดอร์เดือน</p></section></div></div>
 ${vDays(MD)}${AL}${vFiles(MD, wd)}${OTH}`;
}

/* ----- ขั้นที่ 2 ----- */
const mediaChips = () =>
  ['ทั้งหมด', ...new Set(DB.map(s => s.m))]
    .map(
      m =>
        `<button class="chip ${m === fm ? 'on' : ''}" data-a="media" data-k="${esc(m)}" aria-pressed="${m === fm}">${esc(m)}</button>`,
    )
    .join('');
const badge = m =>
  `<span class="bd ${/red/i.test(m) ? 'r' : /blue/i.test(m) ? 'b' : /city/i.test(m) ? 'c' : ''}">${esc(m)}</span>`;
const scrName = s =>
  (s.n || '').startsWith(s.c) ? s.n.slice(s.c.length).replace(/^[\s_\-–]+/, '') || s.n : s.n || '';
const sub = () =>
  `<div class="seg" role="tablist" data-tour="plseg"><button role="tab" aria-selected="${tab === 'pl'}" class="${tab === 'pl' ? 'on' : ''}" data-a="tab" data-k="pl">แก้รายจอ</button><button role="tab" aria-selected="${tab === 'tl'}" class="${tab === 'tl' ? 'on' : ''}" data-a="tab" data-k="tl">แก้ทุกจอพร้อมกัน</button></div>`;
const STS =
  '<datalist id="sts"><option>ขึ้นใหม่<option>ขึ้นใหม่ไฟล์เดิม<option>ต่อสัญญา + ขึ้นใหม่ไฟล์เดิม<option>ถอด</datalist>';
const nav2 = () =>
  `<div class="go" data-tour="plnext"><button class="btn secondary" data-a="tab" data-k="dat">${IC.back}ขั้นที่ 1</button><button class="btn primary" data-a="tab" data-k="fl">ไปเติมใบเช็ครูป</button></div>`;
function vEd(s) {
  const stc = t => (/ถอด/.test(t || '') ? 'bad' : /ใหม่/.test(t || '') ? 'new' : ''),
    MC = s.rows.some(r => r.cs || r.ce);
  return `${shead('แก้หนังในจอ', 'สวิตช์เปิด = ออนแอร์ ปิด = ปลด (ใส่สถานะ “ถอด” ก็ปลดให้เช่นกัน) แก้ชื่อ สถานะ ความยาว และจำนวนครั้งได้ในตาราง ใช้ลูกศรเลื่อนลำดับ หรือถังขยะลบแถว', `<div class="go" data-tour="edback"><button class="btn secondary" data-a="back">${IC.back}กลับไปรายการจอ</button></div>`)}
 <section class="panel"><div class="edhead" data-tour="edhead"><h2>${esc(s.c)}</h2><span class="enm">${esc(scrName(s))}</span>${badge(s.m)}${s.f ? `<span class="fmt">Format ${esc(s.f)}</span>` : ''}</div>${s.m === 'MetroLED' ? '<p class="hint">สถานะอ่านจากสีแถวใน Playlist: เหลือง (ไฟล์ใหม่) = ขึ้นใหม่ • ส้ม (ไฟล์เก่ากลับมาออกอากาศใหม่) = ขึ้นใหม่ไฟล์เดิม • ฟ้าอ่อน = ต่อสัญญา — ระยะสัญญาอ่านจากคอลัมน์ “ระยะสัญญา” ถ้าสัญญาเริ่มหลังวันออกอากาศ ใช้วันเริ่มสัญญาจัดแถบวันที่</p>' : ''}
 <div class="tools" data-tour="edtools"><button class="btn primary" data-a="add">+ เพิ่มหนัง</button><button class="btn quiet" data-a="paste">วางรายชื่อหลายบรรทัด</button></div>
 <div class="tbl" data-tour="edtbl"><table><thead><tr><th>ออนแอร์</th><th>ชื่อหนัง</th><th>Type</th><th>สถานะ</th><th class="n">วิ</th><th class="n">ครั้ง</th><th>หมดสัญญา</th>${MC ? '<th>ระยะสัญญา</th>' : ''}<th>หมายเหตุ</th><th><span class="sr">จัดการ</span></th></tr></thead><tbody>
 ${s.rows
   .map(
     (
       r,
       i,
     ) => `<tr class="${r.off ? 'off' : ''}"><td><label class="sw"><input type="checkbox" data-f="on" data-i="${i}" ${r.off ? '' : 'checked'} aria-label="ออนแอร์ ${esc(r.ad)}"><span></span></label></td>
 <td><input class="w-ad" data-f="ad" data-i="${i}" value="${esc2(r.ad)}" placeholder="ชื่อหนังโฆษณา" aria-label="ชื่อหนัง"></td>
 <td><input class="w-ty" data-f="ty" data-i="${i}" value="${esc2(r.ty)}" placeholder="Type" aria-label="Type"></td>
 <td class="cst ${stc(r.st)}"><input class="w-st" data-f="st" data-i="${i}" value="${esc2(r.st)}" placeholder="-" list="sts" aria-label="สถานะ"></td>
 <td class="n"><input data-f="len" data-i="${i}" value="${esc2(r.len)}" inputmode="numeric" aria-label="ความยาว"></td><td class="n"><input data-f="cnt" data-i="${i}" value="${esc2(r.cnt)}" placeholder="-" inputmode="numeric" aria-label="จำนวนครั้ง"></td>
 <td><input class="w-e" data-f="e" data-i="${i}" value="${esc2(r.e)}" placeholder="-" aria-label="หมดสัญญา"></td>${MC ? `<td class="cper">${esc(r.cs || '-')} – ${esc(r.ce || '-')}</td>` : ''}<td><input class="w-nt" data-f="note" data-i="${i}" value="${esc2(r.note)}" placeholder="-" aria-label="หมายเหตุ"></td>
 <td class="acts"><button class="ib" data-a="up" data-k="${i}" aria-label="เลื่อนขึ้น">${IC.au}</button><button class="ib" data-a="dn" data-k="${i}" aria-label="เลื่อนลง">${IC.ad}</button><button class="ib del" data-a="del" data-k="${i}" aria-label="ลบแถว">${IC.trash}</button></td></tr>`,
   )
   .join('')}
 </tbody></table></div></section>${STS}`;
}
const tlHits = () => {
  const t = TQ.toLowerCase();
  if (!t) return { n: 0, sc: 0 };
  let n = 0,
    sc = 0;
  for (const s of DB) {
    const h = s.rows.filter(r => String(r.ad).toLowerCase().includes(t)).length;
    n += h;
    if (h) sc++;
  }
  return { n, sc };
};
function vTl() {
  const H = tlHits(),
    d = H.n ? '' : 'disabled';
  return `${shead('ตรวจ / แก้ไข Playlist', 'ขั้นนี้ไม่บังคับ ค้นชื่อหนังแล้วปลด คืน ลบ หรือเปลี่ยนชื่อในทุกจอที่พบ หรือเพิ่มหนังเรื่องใหม่เข้าทุกจอของสื่อในครั้งเดียว', nav2())}
 <section class="panel">${sub()}<div class="two">
 <div class="box"><h3>ค้นหาหนังแล้วแก้ทุกจอ</h3><label class="search">${IC.search}<input id="tq" placeholder="ค้นหาชื่อหนัง" value="${esc(TQ)}" aria-label="ค้นหาชื่อหนัง"></label>
 <p class="found">${TQ ? `พบ <em>${H.n.toLocaleString()}</em> แถว ใน <em>${H.sc}</em> จอ` : 'พิมพ์ส่วนหนึ่งของชื่อหนังเพื่อค้นหา'}</p>
 <label class="fld"><span>เปลี่ยนชื่อเป็น</span><input id="rn" placeholder="ใส่ชื่อใหม่"></label>
 <div class="row3"><button class="btn g" data-a="gOff" ${d}>ปลดทุกจอ</button><button class="btn b" data-a="gOn" ${d}>คืนเป็นออนแอร์</button><button class="btn r" data-a="gDel" ${d}>ลบทิ้ง</button></div>
 <button class="btn secondary" data-a="gRn" ${d}>เปลี่ยนชื่อทุกจอที่พบ</button></div>
 <div class="box"><h3>เพิ่มหนังเข้าทุกจอของสื่อ</h3>
 <label class="fld"><span>สื่อ</span><select id="am">${[...new Set(DB.map(s => s.m))].map(m => `<option>${esc(m)}</option>`).join('')}</select></label>
 <label class="fld"><span>ชื่อหนัง</span><input id="an" placeholder="ใส่ชื่อหนัง"></label>
 <label class="fld"><span>Type</span><input id="at" placeholder="เช่น PBTV40Blue"></label>
 <label class="fld"><span>สถานะ</span><input id="as" list="sts" placeholder="เช่น ขึ้นใหม่"></label>
 <button class="btn primary" data-a="gAdd">เพิ่มเข้าทุกจอ</button><p class="hint">หนังจะต่อท้ายรายการออนแอร์ของทุกจอในสื่อที่เลือก</p></div>
 </div></section>${STS}`;
}

/* ----- ขั้นที่ 3 ----- */
function vCk(f, r, i, rk) {
  const fp = fcol(f.name).p || '',
    pcu = fp && !PADS.some(x => x[0] === fp),
    psel = `<label class="fcol"><span>สีช่องว่างเหนือแถบวันที่</span><select data-fpad="${esc(f.name)}" aria-label="สีช่องว่างเหนือแถบวันที่ของ ${esc(f.name)}"><option value="" ${fp ? '' : 'selected'}>ตามการตั้งค่า (${padName(OP.padc || '')})</option>${PADS.slice(
      1,
    )
      .map(([c, t]) => `<option value="${c}" ${fp === c ? 'selected' : ''}>${t}</option>`)
      .join(
        '',
      )}${pcu ? `<option value="${fp}" selected>สีที่เลือกเอง</option>` : ''}</select><i class="dot" style="background:${swHex(effPad(f) || 'FF8AEDFE')}"></i></label>`,
    fc = fcol(f.name)[rk],
    cust = fc && !COLS.some(x => x[0] === fc),
    sel = `<label class="fcol"><span>สีแถบรอบ ${rk === 2 ? '16–สิ้นเดือน' : '1–15'}</span><select data-fcol="${esc(f.name)}" data-r="${rk}" aria-label="สีแถบของ ${esc(f.name)}"><option value="" ${fc ? '' : 'selected'}>ตามการตั้งค่า (${colName(OP['col' + rk])})</option>${COLS.slice(
      1,
    )
      .map(([c, t]) => `<option value="${c}" ${fc === c ? 'selected' : ''}>${t}</option>`)
      .join(
        '',
      )}${cust ? `<option value="${fc}" selected>สีที่เลือกเอง</option>` : ''}</select><i class="dot" style="background:${swHex(shownCol(rk, f))}"></i></label>`;
  const rm = `<button class="ib" data-a="rm" data-k="${i}" aria-label="เอา ${esc(f.name)} ออก" title="เอาไฟล์นี้ออก">${IC.x}</button>`;
  let pill,
    body = '';
  if (!r) pill = '<span class="pill">กำลังตรวจไฟล์…</span>';
  else if (r.bad) {
    pill = '<span class="pill er">จะไม่ถูกเติม</span>';
    body = `<p class="nfline">${esc(r.bad)} เอาไฟล์นี้ออกด้วยปุ่ม × แล้วใส่ใบเช็ครูปที่ถูกต้องแทน</p>`;
  } else if (r.empty) {
    pill = '<span class="pill er">ไม่พบชีตของใบเช็ครูป</span>';
    body =
      '<p class="nfline">ไฟล์นี้อาจไม่ใช่ใบเช็ครูป (เช่น เป็นไฟล์ Playlist) ระบบจะไม่เติมอะไรในไฟล์นี้ ตรวจว่าใส่ถูกไฟล์</p>';
  } else {
    pill = r.ok
      ? `<span class="pill ok">${IC.check}พร้อมเติม</span>`
      : (r.miss ? `<span class="pill wr">ยังขาด Playlist ${r.miss} แบบ</span>` : '') +
        (r.nf.length ? `<span class="pill wr">หาไม่พบ ${r.nf.length} จอ</span>` : '');
    body = `<div class="needs">${r.items.map(x => `<span class="need${x.ok ? '' : ' miss'}" style="--c:${b5c(x.k)}" title="ชีต: ${esc(x.sheets.join(', '))}">${esc(x.k)}${x.ok ? '' : ' ยังไม่ได้ใส่'}</span>`).join('')}${r.nf
      .slice(0, 12)
      .map(x => `<span class="need miss">ไม่พบจอ ${esc(x)}</span>`)
      .join(
        '',
      )}${r.nf.length > 12 ? `<span class="need miss">และอีก ${r.nf.length - 12} จอ</span>` : ''}</div>${r.warn.length ? `<p class="nfline">ใช้รายการแทน (จะขึ้นใน “ต้องแก้”): ${esc(r.warn.join(', '))}</p>` : ''}${r.skip.length ? `<p class="hint" style="margin-top:6px">ข้าม ${r.skip.length} จอตามตัวเลือก “สื่อ” (จะขึ้นใน “ต้องแก้” ว่าไม่พบจอ)</p>` : ''}`;
  }
  const fx = fcol(f.name),
    chg = !!(fx[rk] || fx.p || (rk === 2 && fx.k16)),
    op = CKX.has(f.name);
  return `<div class="ck"><div class="ckh"><span class="nm">${esc(f.name)}${r && !r.bad && !r.empty ? `<small>${r.sheets} ชีต ใช้ Playlist ${r.items.length} แบบ</small>` : ''}</span>${pill}${rm}</div>${body}${r && !r.bad && !r.empty ? `<div class="ckx"><button class="linkb" data-a="ckx" data-k="${esc(f.name)}" aria-expanded="${op}">${op ? 'ซ่อนการตั้งค่าของไฟล์นี้' : 'ตั้งค่าเฉพาะไฟล์นี้'}${chg ? ' <em class="chg">ตั้งไว้แล้ว</em>' : ''}</button>${op ? `<div class="ckxb">${sel + psel + (rk === 2 && OP.r2 !== 'new' ? `<div class="f16"><label class="fcol"><span>แถวเดิมของหนังต่อสัญญาวันที่ 16</span><select data-f16="${esc(f.name)}" aria-label="แถวเดิมของหนังต่อสัญญาวันที่ 16 ใน ${esc(f.name)}"><option value="0" ${fcol(f.name).k16 ? '' : 'selected'}>เขียน “ออก 16” (ปกติ)</option><option value="1" ${fcol(f.name).k16 ? 'selected' : ''}>ไม่ต้องเขียน</option></select></label><small>หนังที่ต่อสัญญาวันที่ 16 ระบบลงแถวใหม่ใต้แถบ 16 ให้อยู่แล้ว ช่องนี้คือแถวเดิมของเรื่องนั้น เลือกให้ตรงกับที่ใบนี้ทำ (ระบบจำไว้สำหรับไฟล์นี้)</small></div>` : '')}</div>` : ''}</div>` : ''}</div>`;
}
/* 5.1: คำเตือนก่อนเติม (เดิมอยู่ใน vFl) — คืน [{lv,t,b}] • lv: er / wr / ok / info / hint */
function flAlerts() {
  const wd = workDate(),
    MD = plDays(),
    R = C.map(readyOf),
    busy = R.some(r => !r),
    nBad = R.filter(r => r && (r.bad || r.empty)).length,
    nMiss = R.filter(r => r && !r.bad && !r.empty && !r.ok).length,
    nOk = R.filter(r => r && r.ok).length,
    AL = (lv, t, b) => ({ lv, t, b });
  const lines = [];
  if (!DB.length && C.length)
    lines.push(
      AL(
        'wr',
        'ยังไม่ได้ใส่ Playlist',
        '<p>กลับไปใส่ Playlist ของวันนี้ก่อน แล้วปุ่มเติมจะกดได้</p>' +
          (FSA
            ? '<p>ถ้าจะสร้างโฟลเดอร์แยกรูป หรือใส่วันที่ถ่ายอย่างเดียว ไม่ต้องใส่ Playlist: ไปที่เมนู “โฟลเดอร์และรูป” ด้านบน</p>'
            : ''),
      ),
    );
  else if (C.length && busy)
    lines.push(AL('hint', '', '<p class="hint">กำลังตรวจว่าใบเช็คแต่ละไฟล์ใช้ Playlist แบบไหน…</p>'));
  else if (C.length) {
    if (nBad)
      lines.push(
        AL(
          'er',
          `${nBad} ไฟล์เปิดไม่ได้หรือไม่ใช่ใบเช็ครูป`,
          '<p>ไฟล์เหล่านี้จะไม่ถูกเติม ไฟล์อื่นยังเติมได้ตามปกติ เอาออกด้วยปุ่ม × แล้วใส่ไฟล์ที่ถูกต้องแทน</p>',
        ),
      );
    if (nMiss)
      lines.push(
        AL(
          'wr',
          `ใบเช็ค ${nMiss} ไฟล์ยังขาด Playlist หรือหาจอไม่พบ`,
          '<p>กดเติมได้เลย แต่จอที่ไม่มีใน Playlist จะไม่ถูกเติม และจะขึ้นในรายการ “ต้องแก้” ถ้าต้องการให้ครบ กลับไปใส่ Playlist ที่ขาดก่อน</p>',
        ),
      );
    if (nOk && !nBad && !nMiss)
      lines.push(AL('ok', `ใบเช็ค ${nOk} ไฟล์พร้อมเติม`, '<p>มี Playlist ครบทุกจอที่ใบเช็คเหล่านี้ใช้</p>'));
  }
  {
    const ps = PLI.filter(x => x.lv === 'stop' && !x.ack).length;
    if (DB.length && ps)
      lines.push(
        AL(
          'wr',
          `ด่านตรวจ Playlist: ต้องตรวจ ${ps} เรื่อง`,
          '<p>ดูรายละเอียดในขั้นที่ 1 ระบบเติมได้ แต่ส่วนนั้นอาจอ่านผิด ตอนกดเติมจะถามยืนยันอีกครั้ง</p>',
        ),
      );
  }
  {
    const t0 = MD ? MD[0].d : wd && !BASEERR ? +wd : 0,
      T = thruAll(),
      G = [],
      BK = [];
    if (t0 && DB.length)
      for (const f of C) {
        const t = +(f.thru || T[f.name] || 0);
        if (t && t0 - t > 1.5 * 864e5 && t0 - t < 40 * 864e5) G.push([f.name, t]);
        if (t && t - t0 > 0.5 * 864e5 && t - t0 < 40 * 864e5) BK.push([f.name, t]);
      } /* 4.3: ข้ามวัน • 4.7: ย้อนหลัง */
    if (BK.length) {
      const M = new Map();
      for (const [n, t] of BK) {
        if (!M.has(t)) M.set(t, []);
        M.get(t).push(n);
      }
      lines.push(
        AL(
          'wr',
          `Playlist อาจเป็นวันที่เติมไปแล้ว (ใบเช็ค ${BK.length} ไฟล์)`,
          `<ul>${[...M].map(([t, N]) => `<li><b>${esc(N.join(', '))}</b> บันทึกครั้งล่าสุดเติมถึงวันที่ ${thd(new Date(t))}</li>`).join('')}</ul><p>Playlist ที่ใส่${MD ? 'เริ่ม' : 'เป็น'}วันที่ ${thd(new Date(t0))} ซึ่งก่อนวันนั้น ตรวจว่าไม่ได้ใส่ Playlist วันเก่าปนมา (เอาวันที่ไม่ใช้ออกได้ที่กล่องวันในขั้นที่ 1) • ตอนเติม ชีตที่เติมไปถึงวันหลังกว่า Playlist แล้วจะถูกข้าม ไม่แก้ให้ • ถ้าตั้งใจเติมวันเก่าใหม่จากใบเช็คก่อนเติม ข้ามข้อความนี้ได้</p>`,
        ),
      );
    }
    if (sdb() && C.length) {
      const Q =
          sdbCheck(C.filter(f => f.nd && !f.nd.bad).map(f => ({ name: f.name, codes: ndCodesX(f.nd) }))) ||
          [],
        M = Q.filter(x => x.who),
        mi = M.flatMap(x => x.miss.filter(r => (!DB.length || r.pl) && !r.at).map(r => [x, r])),
        mv = M.flatMap(x => x.moved.map(r => [x, r]));
      if (mi.length || mv.length)
        lines.push(
          AL(
            'wr',
            `ฐานข้อมูลจอ: ${[mi.length ? `ใบเช็คขาด ${mi.length} จอ` : '', mv.length ? `จออยู่ผิดคน ${mv.length} จอ` : ''].filter(Boolean).join(' • ')}`,
            `<ul>${mi.map(([x, r]) => `<li><b>${esc(x.name)}</b> ไม่มีจอ <b>${esc(r.c)}</b> ${esc(r.loc)}${DB.length ? ' — มีหนังใน Playlist วันนี้ จะไม่ถูกเติม' : ''}</li>`).join('')}${mv.map(([x, r]) => `<li><b>${esc(x.name)}</b> มีจอ <b>${esc(r.c)}</b> ที่ฐานข้อมูลบอกว่าเป็นของ${esc(r.to)}</li>`).join('')}</ul><p>เทียบกับฐานข้อมูลจอ “${esc(sdb().name)}” • กดเติมได้ตามปกติ ระบบเติมตามใบเช็คที่ใส่ ถ้าต้องแก้ แก้ในใบเช็คแล้วใส่ใหม่ • ดูทั้งหมดที่หน้างานโฟลเดอร์และรูป → จอใหม่ / ฐานข้อมูลจอ</p>`,
          ),
        );
    } /* 4.8 */
    if (G.length) {
      const miss = t => {
          const a = new Date(t + 864e5),
            b = new Date(t0 - 864e5),
            n = Math.round((t0 - t) / 864e5) - 1;
          return n < 2
            ? thdS(a)
            : (a.getUTCMonth() === b.getUTCMonth()
                ? `${a.getUTCDate()}–${thdS(b)}`
                : `${thdS(a)} – ${thdS(b)}`) + ` (${n} วัน)`;
        },
        M = new Map();
      for (const [n, t] of G) {
        if (!M.has(t)) M.set(t, []);
        M.get(t).push(n);
      }
      lines.push(
        AL(
          'wr',
          `ใบเช็ค ${G.length} ไฟล์อาจข้ามวัน`,
          `<ul>${[...M].map(([t, N]) => `<li><b>${esc(N.join(', '))}</b> เติมล่าสุดถึงวันที่ ${thd(new Date(t))} — ขาดวันที่ ${miss(t)}</li>`).join('')}</ul><p>Playlist ที่ใส่${MD ? 'เริ่ม' : 'เป็น'}วันที่ ${thd(new Date(t0))} ถ้ายังไม่ได้เติมวันที่ขาด ใส่ Playlist ของวันนั้นเพิ่มในขั้นที่ 1 ระบบจะเติมต่อกันให้ (ระบบจำวันที่บันทึกล่าสุดไว้ในเครื่องนี้ ถ้าเติมจากเครื่องอื่นไปแล้ว ข้ามข้อความนี้ได้)</p>`,
        ),
      );
    }
  }
  {
    const ch = optChanged();
    if (ch.length)
      lines.push(
        AL(
          'wr',
          `ตั้งค่าไม่ตรงกับค่าแนะนำ ${ch.length} ข้อ`,
          `<p>${ch.map(k => OPNAME[k]).join(', ')} ตรวจว่าตั้งใจเปลี่ยนจริง ถ้าไม่แน่ใจ กด “คืนค่าแนะนำ”</p><button class="btn quiet" data-a="optreset">คืนค่าแนะนำ</button>`,
        ),
      );
  }
  if (OP.nostAdd && OP.hand)
    lines.push(
      AL(
        'info',
        'เปิด “ลงหนังที่ยังไม่เคยลงให้เอง” อยู่',
        '<p>หนังที่ยังไม่เคยลงใบเช็คแต่วันนี้ไม่ได้ “ขึ้นใหม่” ระบบจะลงให้ใต้แถบวันที่ที่เติม และบอกใน “แจ้งให้ทราบ” ปิดได้ที่สวิตช์ด้านบน</p>',
      ),
    ); /* 4.5 */
  if (OP.media !== 'ทั้งหมด')
    lines.push(
      AL(
        'info',
        `ตั้งค่าให้เติมจอแยกเฉพาะสื่อ ${esc(OP.media)}`,
        '<p>จอแยกของสื่ออื่น (40/80 Blue/Red, CITY, Spare) จะไม่ถูกเติม ส่วน Signature Max, Show DC, BKJ และ Metro LED ยังเติมตามปกติ เปลี่ยนได้ใน “ตัวเลือกเพิ่มเติม”</p>',
      ),
    );
  return lines;
}
/* ===== 5.5.98: หน้าตาแนว ข “สายจอ” — 1 แพค = 1 สาย มีสีประจำ ใช้สีเดียวกันทุกหน้า =====
   หน้าเติมใบเช็ค = เส้นทาง 4 สถานี (Playlist › ใบเช็ครูป › เติม › บันทึก) + 3 แผง • ตั้งค่าอยู่ในแผงเลื่อนจากขวา
   ผลการเติม = “ต้องตรวจ” จัดกลุ่มตามหนัง จอเป็นสถานีบนสายแพค • ดู Playlist = ดูอย่างเดียว */
let B5SET = false,
  B5DT = false,
  B5COL = false,
  B5PV = false;
const b5pvDw = () =>
  `<div class="b5dw b5pvw"><button class="b5scr" data-a="b5pv" tabindex="-1" aria-label="ปิดดู Playlist"></button><aside class="b5dwp b5pvp" role="dialog" aria-modal="true" aria-labelledby="b5pvt"><div class="b5dwh"><div><h2 id="b5pvt">ดู Playlist ทีละจอ</h2><small>ดูอย่างเดียว ระบบเติมตาม Playlist ที่ใส่เสมอ ถ้า Playlist ผิด ให้แก้ที่ไฟล์แล้วใส่ใหม่</small></div><button class="ib" data-a="b5pv" aria-label="ปิด">${IC.x}</button></div><div class="b5dwb">${vPl(1)}</div></aside></div>`;
const B5C = {
  '40Blue': 'l40b',
  '40Red': 'l40r',
  '80Blue': 'l80b',
  '80Red': 'l80r',
  CITY: 'lcity',
  Spare: 'lspare',
  'Signature Max': 'lsig',
  'Show DC': 'lshow',
  BKJ1: 'lbkj1',
  BKJ2: 'lbkj2',
  'Metro LED': 'lmetro',
};
const B5O = Object.keys(B5C),
  B5TK = ['blank', 'sdb', 'clr', 'cmp'];
const b5c = k => `var(--${B5C[k] || 'loth'})`;
const b5k = s => {
  const K = KINDS.find(K => K.has(s));
  return K ? K.k : String(s.m || '');
};
const B5PK = {
  '40blue': '40Blue',
  '40red': '40Red',
  '80blue': '80Blue',
  '80red': '80Red',
  city: 'CITY',
  spare: 'Spare',
};
/* แพคของจอในรายงานการเติม: หาจากรหัสจอใน Playlist ก่อน ไม่พบค่อยดูจากชื่อชีต */
function b5pack(sh, code) {
  const c = String(code || '').trim(),
    n = String(sh || ''),
    nz = x =>
      String(x)
        .toUpperCase()
        .replace(/^DGT-?/, '')
        .replace(/[\s_]+/g, '');
  if (c) {
    const s = DB.find(s => s.c === c) || DB.find(s => nz(s.c) === nz(c));
    if (s) return b5k(s);
  }
  const m = n.match(/(40|80)\s*(blue|red)|city|spare/i);
  if (m) return B5PK[m[0].replace(/\s+/g, '').toLowerCase()];
  const t = n + ' ' + c;
  if (/jams?\s*2|bkj\s*2/i.test(t)) return 'BKJ2';
  if (/jams?|bkj/i.test(t)) return 'BKJ1';
  if (/metro/i.test(t)) return 'Metro LED';
  if (/show\s*dc|prudential/i.test(t)) return 'Show DC';
  if (/signature/i.test(t)) return 'Signature Max';
  return n || 'อื่น ๆ';
}
const b5lb = k => `<span class="b5lb${/^BKJ/.test(k) ? ' lt' : ''}" style="--c:${b5c(k)}">${esc(k)}</span>`;
const b5code = c =>
  String(c == null ? '' : c).replace(
    /^(BKJ\s*2)[-_ ]?A$/i,
    'BKJ2-R',
  ); /* 5.5.99: แสดง BKJ2-A เป็น BKJ2-R ตามชื่อชีต / Playlist (BKJ 2-RED) */
const b5ord = k => {
  const i = B5O.indexOf(k);
  return i < 0 ? 99 : i;
};
function b5route(cur) {
  const nk = KINDS.filter(K => !K.x && DB.some(K.has)).length,
    lf = !!(last && C.length && last.csig === sigOf(C));
  const S = [
    ['fl', 'Playlist', DB.length > 0, DB.length ? `${nk} จาก 11 แบบ` : 'ยังไม่ได้ใส่'],
    ['fl', 'ใบเช็ครูป', C.length > 0, C.length ? `${C.length} ไฟล์` : 'ยังไม่ได้ใส่'],
    ['fl', 'เติม', lf, lf ? 'เติมแล้ว' : 'กดปุ่มเติม'],
    [
      'res',
      'บันทึก',
      !!(last && last.saved),
      last ? (last.saved ? 'บันทึกแล้ว' : 'ยังไม่ได้บันทึก') : 'หลังเติม',
    ],
  ];
  if (cur == null) {
    cur = S.findIndex(x => !x[2]);
    if (cur < 0 || cur > 2) cur = 2;
  }
  const hi = !DB.length ? 0 : !C.length ? 1 : !lf ? 2 : 3,
    sv = !!(last && last.saved) /* 5.6.2: น้องโฟกัสบอกขั้นต่อไป */,
    H = [
      ['catch', 'ต่อไป: ลาก Playlist ของวันนี้มาวาง (ลากใบเช็ครูปมาพร้อมกันได้ ระบบแยกให้เอง)'],
      ['catchck', 'ต่อไป: ลากใบเช็ครูปของวันก่อนหน้ามาวาง'],
      ['list', 'ต่อไป: กดปุ่ม “เติมใบเช็ค”'],
      sv
        ? ['done', 'บันทึกแล้ว — ต่อไปทำงานโฟลเดอร์และรูปได้เลย']
        : cur === 3
          ? ['list', 'ต่อไป: ดูเรื่อง “ต้องตรวจ” ให้ครบ แล้วกดบันทึกที่มุมขวาบน']
          : ['list', 'เติมแล้ว — กดขั้น “บันทึก” ด้านบน เพื่อดูผลการเติมและบันทึก'],
    ][hi];
  return `<ol class="b5rt" aria-label="ขั้นตอน">${S.map(([k, t, dn, sub], i) => `<li class="${i === cur ? 'on' : dn ? 'done' : ''}"><button data-a="tab" data-k="${k}" ${k === 'res' && !last ? 'disabled' : ''} ${i === cur ? 'aria-current="step"' : ''}><span class="b5no">${dn && i !== cur ? IC.check + '<span class="sr">ทำแล้ว</span>' : i + 1}</span><b>${i + 1}. ${t}</b><small>${sub}</small>${i === cur ? '<span class="b5here">อยู่ตรงนี้</span>' : ''}</button></li>`).join('')}</ol>${mqSlot(H)}`;
}
/* 5.6.0: วงแหวนแพค — 11 ช่อง ช่องละ 1 แพค สีประจำแพค ช่องเส้นประ = ยังไม่มี Playlist ของแพคนั้น */
function b5gauge() {
  const K = KINDS.filter(K => !K.x),
    n = K.length,
    R = 74,
    C = 100,
    gap = 4,
    sg = 360 / n,
    rad = a => ((a - 90) * Math.PI) / 180,
    pt = (a, r) => [(C + r * Math.cos(rad(a))).toFixed(1), (C + r * Math.sin(rad(a))).toFixed(1)];
  const arcs = K.map((k, i) => {
    const [x0, y0] = pt(i * sg + gap / 2, R),
      [x1, y1] = pt((i + 1) * sg - gap / 2, R),
      on = DB.some(k.has);
    return `<path d="M${x0} ${y0}A${R} ${R} 0 0 1 ${x1} ${y1}" class="${on ? '' : 'off'}" style="stroke:${b5c(k.k)}"><title>${esc(k.k)}${on ? '' : ' — ยังไม่มี'}</title></path>`;
  }).join('');
  const ticks = Array.from({ length: 60 }, (_, i) => {
    const [x0, y0] = pt(i * 6, R + 13),
      [x1, y1] = pt(i * 6, R + (i % 5 ? 17 : 22));
    return `<line x1="${x0}" y1="${y0}" x2="${x1}" y2="${y1}"/>`;
  }).join('');
  const nk = K.filter(k => DB.some(k.has)).length;
  return `<div class="b5gz"><svg viewBox="0 0 200 200" role="img" aria-label="Playlist ${nk} จาก ${n} แบบ"><g class="b5gt" aria-hidden="true">${ticks}</g><circle cx="100" cy="100" r="${R - 15}" class="b5gi" aria-hidden="true"/><g class="b5ga">${arcs}</g></svg><div class="b5gc" aria-hidden="true"><b>${nk}<small>/${n}</small></b><span>แบบ</span></div></div>`;
}
function vFl() {
  const ms = ['ทั้งหมด', ...new Set(DB.filter(s => /^(40|80|CITY|Spare)/.test(s.m)).map(s => s.m))];
  if (!ms.includes(OP.media)) OP.media = 'ทั้งหมด';
  const ab = PLD || autoBase(),
    wd = workDate(),
    MD = plDays();
  const R = C.map(readyOf),
    busy = R.some(r => !r),
    nOk = R.filter(r => r && r.ok).length;
  const lines = flAlerts().map(x => (x.lv === 'hint' ? x.b : alertHTML(x.lv, x.t, x.b)));
  const can = C.length && DB.length && (MD || !BASEERR),
    has = DB.length > 0;
  let dmsg;
  if (BASEERR)
    dmsg = `<small class="err">อ่านวันที่ “${esc(BASEERR)}” ไม่ได้ พิมพ์แบบ 12-Oct-26, 12/10/2569 หรือ 12 ต.ค. 69 หรือลบออกเพื่อใช้วันที่จาก Playlist</small>`;
  else if (OP.base)
    dmsg = `<small>ใช้วันที่ ${thd(wd)} ตามที่พิมพ์ ลบออกเพื่อกลับไปใช้วันที่จาก Playlist</small>${PLD && Math.abs(wd - PLD) > 20 * 864e5 ? `<small class="wrn">ห่างจากวันของ Playlist (${thd(PLD)}) มาก ตรวจอีกครั้ง</small>` : ''}`;
  else
    dmsg = ab
      ? `<small>เว้นว่าง = ใช้ ${thd(ab)} จากไฟล์ Playlist ถ้าจะเปลี่ยน พิมพ์ เช่น 12-Oct-26 หรือ 12/10/2569</small>`
      : '<small>ไม่พบวันที่ใน Playlist กรุณาใส่เอง เช่น 12-Oct-26</small>';
  /* แผง 1: Playlist ทุกแพค */
  const need = new Set(R.filter(r => r && !r.bad && !r.empty && r.items).flatMap(r => r.items.map(q => q.k))),
    ready = C.length && !busy;
  const KS = KINDS.filter(K => !K.x || DB.some(K.has)),
    miss = KINDS.filter(K => !K.x && !DB.some(K.has)).map(K => K.k),
    mN = miss.filter(k => need.has(k)),
    mO = miss.filter(k => !need.has(k));
  const pnote = !miss.length
    ? `<p class="b5note ok">${IC.okc}<span><b>ครบ 11 แบบ</b>${MD ? ` • ${MD.length} วัน` : ''}</span></p>`
    : ready && mN.length
      ? `<p class="b5note">${IC.warn}<span><b>ขาด ${esc(mN.join(', '))}</b> ใบเช็คที่ใส่ต้องใช้ ใส่ไฟล์นี้ก่อนเติม${mO.length ? ` • ขาด ${esc(mO.join(', '))} ด้วย แต่ใบเช็คที่ใส่ไม่ได้ใช้` : ''}</span></p>`
      : `<p class="b5note in">${IC.info}<span><b>ขาด ${esc(miss.join(', '))}</b> ${ready ? 'ใบเช็คที่ใส่ไม่ได้ใช้ เติมได้' : 'ถ้าใบเช็คไม่ได้ใช้ ไม่ต้องใส่'}</span></p>`;
  const lnL = KS.map(K => {
    const n = DB.filter(K.has).length,
      nd = !n && ready && need.has(K.k);
    return `<li class="${n ? '' : 'miss'}${nd ? ' need' : ''}" style="--c:${b5c(K.k)}"><span class="b5dot" aria-hidden="true"></span><b>${esc(K.k)}${!n && K.tip ? `<small>${esc(K.tip)}</small>` : ''}</b><span class="b5n">${n ? n.toLocaleString() + ' จอ' : nd ? 'ยังไม่มี • ต้องใช้' : 'ยังไม่มี'}</span></li>`;
  }).join('');
  const plP = `<section class="b5pn b5pl" data-dz="pl" data-tour="drop-pl" aria-labelledby="b5h1"><h2 id="b5h1">${IC.folder}Playlist ทุกแพค<small>แต่ละแพคมีสีประจำ</small></h2>
 ${has ? pnote + `<div class="b5plg">${b5gauge()}<ul class="b5ln">${lnL}</ul></div>` : b5gauge() + `<div class="b5emp">${IC.up}<b>ลาก Playlist มาวางที่นี่</b><span>ไฟล์ .xlsx หรือ .zip ทั้งโฟลเดอร์ก็ได้</span></div>`}
 <div class="b5bt"><button class="btn secondary" data-a="pick" data-k="pl">${IC.up}${has ? 'เพิ่มไฟล์ Playlist' : 'เลือกไฟล์ Playlist'}</button>${plpBtn('secondary')}</div>
 ${has ? `<div class="b5bt b5lks"><button class="b5lk" data-a="b5pv" aria-haspopup="dialog">ดูทีละจอ</button><button class="b5lk" data-a="b5files">ไฟล์ที่ใส่แล้ว</button></div>` : ''}</section>`;
  /* แผง 2: ใบเช็ครูป */
  const ckP = `<section class="b5pn b5ck" data-tour="ready" aria-labelledby="b5h2"><h2 id="b5h2">${IC.fillI}ใบเช็ครูป<small>${C.length ? C.length + ' ไฟล์' : 'ของวันก่อนหน้า'}</small></h2>
 ${C.length ? `<div class="ckl">${C.map((f, i) => vCk(f, R[i], i, wd && per(wd).two ? 2 : 1)).join('')}</div>` : ''}
 ${drop('ck', C.length ? 'ลากใบเช็คมาวางเพิ่ม' : 'ลากใบเช็ครูปมาวางที่นี่', C.length ? 'หรือคลิกเพื่อเลือกไฟล์ (.xlsm / .xlsx) ไฟล์ชื่อซ้ำจะแทนที่ของเดิม' : 'ใบเช็คของวันก่อนหน้า (.xlsm หรือ .xlsx) ของทุกคนพร้อมกัน หรือเฉพาะของคุณก็ได้ คลิกเพื่อเลือกไฟล์ก็ได้', '.xlsx,.xlsm', 'drop-ck', C.length > 0)}
 ${FSA ? `<div class="b5bt"><button class="btn secondary" data-a="ckdir">${IC.folder}เปิดใบเช็คทั้งโฟลเดอร์${CKDIR ? ` (ล่าสุด: ${esc(CKDIR.name)})` : ''}</button></div>` : ''}
 ${lines.length ? `<div class="stack b5al">${lines.join('')}</div>` : ''}</section>`;
  /* แผง 3: เติม */
  const LF = last && C.length && last.csig === sigOf(C) ? last : null,
    dOpen = B5DT || !!BASEERR || !!OP.base || !ab;
  const colOwn = !!(OP.col1 || OP.col2 || OP.padc),
    nset = optChanged().length + (OP.nostAdd ? 1 : 0) + (OP.amv ? 0 : 1);
  const dateRow = !has
    ? '<div class="b5kv"><span>วันที่ทำงาน</span><b>รอ Playlist</b><span></span><small>วันที่ขึ้นเองเมื่อใส่ Playlist</small></div>'
    : MD
      ? `<div class="b5kv"><span>วันที่ทำงาน</span><b>${rngTxt(MD)} • ${MD.length} วัน</b><span></span><small>เติมต่อกันทีละวันตามวันที่ในไฟล์ Playlist (${MD.map(g => thdS(new Date(g.d))).join(' → ')}) ถ้าจะเติมวันเดียว เอาวันอื่นออกที่ “ไฟล์ Playlist ที่ใส่แล้ว” ด้านล่าง</small>${rndHTML(new Date(MD[MD.length - 1].d))}</div>`
      : `<div class="b5kv"><span>วันที่ทำงาน</span><b>${wd && !BASEERR ? thd(wd) : 'ยังไม่รู้วันที่'}</b>${ab && !BASEERR && !OP.base ? `<button class="b5lk" data-a="b5dt" aria-expanded="${dOpen}">${dOpen ? 'ปิด' : 'เปลี่ยน'}</button>` : '<span></span>'}${!dOpen && ab ? '<small>จากไฟล์ Playlist</small>' : ''}
   <label class="b5din" ${dOpen ? '' : 'hidden'}><span class="sr">วันที่ทำงาน</span><input id="o_base" class="${BASEERR ? 'bad' : ''}" placeholder="${end(ab) || 'เช่น 12-Oct-26'}" autocomplete="off" aria-invalid="${!!BASEERR}">${dmsg}</label>
   ${wd && !BASEERR ? rndHTML(wd) + (wd.getUTCDate() === 1 ? '<small>วันที่ 1 ยังไม่ใส่ “ออกวันที่”</small>' : '') : ''}</div>`;
  const colRow = `<div class="b5kv"><span>สีแถบวันที่</span><b>${colOwn ? 'เลือกเอง' : 'ตามใบเช็ค'}</b><button class="b5lk" data-a="b5col" aria-expanded="${B5COL}">${B5COL ? 'ปิด' : 'เปลี่ยน'}</button>
  <div class="b5more" ${B5COL ? '' : 'hidden'}><div class="cols"><div class="crow"><span>รอบ 1–15</span>${vColPick(1)}</div><div class="crow"><span>รอบ 16–สิ้นเดือน</span>${vColPick(2)}</div><small>“ตามชีต” = ใช้สีที่ชีตนั้นใช้อยู่ (รอบ 16 ถ้าชีตยังไม่มีแถบรอบ 2 ใช้สีฟ้า) เลือกสีแยกรายไฟล์ได้ในรายการใบเช็ค ระบบจำไว้ใช้ครั้งต่อไป</small></div>
  <div class="cols"><p class="cl">สีช่องว่างเหนือแถบวันที่</p><div class="crow">${vPadPick()}</div><small>แถบสีในช่องว่างใต้รายการของจอที่หนังน้อยกว่า ก่อนถึงแถบวันที่ถัดไป (ปกติสีฟ้าอ่อน)</small></div></div></div>`;
  const setRow = `<div class="b5kv"><span>ตั้งค่าอื่น</span><b>${nset ? `เปลี่ยนแล้ว ${nset} ข้อ` : 'ใช้ค่าที่แนะนำ'}</b><button class="b5lk" data-a="b5set" aria-haspopup="dialog">ดู 4 ข้อ</button></div>`;
  const goB = `<div class="b5gob">${C.length && can ? `<p class="b5gs">${busy ? 'กำลังตรวจใบเช็ค…' : nOk === C.length ? `พร้อมเติมทั้ง ${C.length} ไฟล์` : `พร้อมเติม ${nOk} จาก ${C.length} ไฟล์`}</p>` : ''}<span class="b5bigw b5gow"><button class="btn primary big b5go" data-a="fill" data-tour="fill" ${can ? '' : 'disabled'}>${IC.fillI}เติมใบเช็ค${C.length ? ` ${C.length} ไฟล์` : ''}${MD ? ` • ${MD.length} วัน` : ''}</button></span>${BASEERR && !MD ? '<p class="hint">แก้วันที่ทำงานให้ถูกต้องก่อน แล้วปุ่มนี้จะกดได้</p>' : !has ? '<p class="hint">ใส่ Playlist ก่อน แล้วปุ่มนี้จะกดได้</p>' : !C.length ? '<p class="hint">ใส่ใบเช็ครูปอย่างน้อย 1 ไฟล์ แล้วปุ่มนี้จะกดได้</p>' : FSA ? `<p class="b5pnote b5bk">${IC.info}<span>ตอนบันทึกทับ ระบบเก็บไฟล์เดิมไว้ในโฟลเดอร์ “สำรองก่อนเติม” ก่อนเสมอ</span></p>` : ''}</div>`;
  const flP = `<section class="b5pn b5fill" aria-labelledby="b5h3"><h2 id="b5h3">${IC.cog}เติม</h2>
 ${LF ? `<p class="b5note ok">${IC.okc}<span><b>เติมชุดนี้แล้ว</b>${LF.saved ? ' และบันทึกแล้ว' : ' ยังไม่ได้บันทึก'}<button class="b5lk" data-a="tab" data-k="res">ดูผลการเติม</button></span></p>` : ''}
 ${dateRow}${colRow}${setRow}${OP.hand ? '' : alertHTML('wr', 'ปิด “เติมแบบที่ทีมทำมือ” อยู่', '<p>ใบเช็คจะไม่มีแถบวันที่และ “ออกวันที่” ถ้าจะส่งงานจริง เปิดไว้ที่ “ตั้งค่าอื่น”</p>')}${goB}</section>`;
  /* แผงตั้งค่า (อยู่ในหน้าเสมอ ซ่อนไว้จนกว่าจะเปิด) */
  const tg = (id, t, rec, d, x, ad) =>
    `<label class="tgl"><span>${t} <em class="rec">${rec}</em><small>${d}</small>${x || ''}</span><span class="sw"><input type="checkbox" id="${id}"${ad || ''}><span></span></span></label>`;
  const drw = `<div class="b5dw" ${B5SET ? '' : 'hidden'}><button class="b5scr" data-a="b5set" tabindex="-1" aria-label="ปิดตั้งค่า"></button><aside class="b5dwp" role="dialog" aria-modal="true" aria-labelledby="b5dwt" data-tour="settings">
 <div class="b5dwh"><h2 id="b5dwt">ตั้งค่าการเติม</h2><button class="ib" data-a="b5set" aria-label="ปิด">${IC.x}</button></div>
 <div class="b5dwb"><p class="b5dwi">ปกติไม่ต้องเปลี่ยน ระบบใช้ค่าที่แนะนำอยู่แล้ว และจำค่าที่เลือกไว้ในเครื่องนี้</p>
 ${tg('o_hand', 'เติมแบบที่ทีมทำมือ', 'แนะนำ: เปิด', 'มีแถบวันที่ หนัง # ขึ้นก่อน (ไฮไลต์เหลือง) แล้วเรียง A–Z หนังใหม่ลงใต้แถบวันที่ของวันนั้น ใส่ “ออกวันที่” และย้ายวันที่ถ่าย (ช่องหลังชื่อหนัง) ตามชื่อหนังให้ • ถ้าปิด: ลบรายชื่อเดิมแล้ววางรายชื่อเรียงลงมาอย่างเดียว ไม่เหมาะกับไฟล์ส่งงาน', OP.hand ? '' : '<small class="wrn" id="o_hand_d">ปิดอยู่: ใบเช็คจะไม่มีแถบวันที่และ “ออกวันที่” และวันที่ถ่ายจะไม่ย้ายตามชื่อหนัง</small>', OP.hand ? '' : ' aria-describedby="o_hand_d"')}
 ${tg('o_arr', 'จอย้ายแพค ย้ายชีตให้', 'แนะนำ: เปิด', 'Playlist วันนี้ย้ายจอไปแพคอื่น (เช่น Spare → 40Red) ระบบย้ายจอไปชีตของแพคนั้น พร้อมหนัง วันที่ถ่าย และ “ออกวันที่” • แก้ป้ายแพคที่เขียนผิดให้ • บอกในผลการเติมว่าย้ายอะไรไปไหน', OP.arr && !arrOn(OP) ? '<small class="wrn">ตอนนี้ยังไม่ย้าย — ใช้ได้เมื่อเปิด “เติมแบบที่ทีมทำมือ” และเลือกสื่อ “ทั้งหมด”</small>' : '')}
 ${tg('o_amv', 'จออยู่ผิดใบ ย้ายไปใบของคนดูแล', 'ปกติ: เปิด', 'ก่อนเติม ระบบเทียบใบเช็คกับรายชื่อจอของทีม จออยู่ผิดคนย้ายไปใบของคนที่ดูแล (ทั้งสองใบต้องเติมพร้อมกัน) ย้ายทั้งก้อนพร้อมหนังและวันที่ถ่าย • จอที่ยังไม่มีในใบของใครเพิ่มให้ แล้วบอกในผลการเติม', OP.amv && !sdb() ? '<small class="wrn">ยังไม่ได้ใส่รายชื่อจอของทีม — ใส่ได้ที่ เครื่องมือ › จอใหม่ / ฐานข้อมูลจอ</small>' : '')}
 ${tg('o_nost', 'ลงหนังที่ยังไม่เคยลงให้เอง', 'ปกติ: ปิด', 'หนังที่มีใน Playlist แต่ยังไม่เคยลงในใบเช็คของจอนั้น และวันนี้ไม่ได้ “ขึ้นใหม่” (ปกติขึ้นเป็น “กันตกหล่น” ให้ลงเอง) • ถ้าเปิด: ระบบลงให้ใต้แถบวันที่ที่เติม แล้วบอกใน “แจ้งให้ทราบ” ว่าเพิ่มเรื่องไหนในจอไหน', OP.nostAdd && !OP.hand ? '<small class="wrn">ใช้ได้เมื่อเปิด “เติมแบบที่ทีมทำมือ”</small>' : '')}
 ${vFrz()}
 <button class="adv" data-a="adv" aria-expanded="${adv}"><span>ตัวเลือกเพิ่มเติม${advChg() ? ` <em class="chg">เปลี่ยนจากค่าแนะนำ ${advChg()} ข้อ</em>` : ''}</span>${IC.chev}</button>
 <div class="advb" ${adv ? '' : 'hidden'}>
 <div class="opt"><label class="fld"><span>สื่อ</span><select id="o_media" aria-describedby="d_media">${ms.map(m => `<option>${esc(m)}</option>`).join('')}</select></label><small id="d_media">เติมจอแยก (40/80 Blue/Red, CITY, Spare) เฉพาะสื่อที่เลือก ชีตจอแยกของสื่ออื่นจะไม่ถูกเติม ส่วน Signature Max, Show DC, BKJ และ Metro LED เติมตามปกติ ใช้เมื่ออยากเติมใหม่แค่สื่อเดียว <b>แนะนำ: ทั้งหมด</b></small></div>
 <div class="opt"><label class="fld"><span>เรียงลำดับ</span><select id="o_sort" aria-describedby="d_sort" ${OP.hand ? 'disabled' : ''}><option value="orig">ตามไฟล์ Playlist</option><option value="az">ก-ฮ / A-Z</option><option value="new">ขึ้นใหม่ก่อน</option></select></label><small id="d_sort">${OP.hand ? 'ใช้ได้เฉพาะตอนปิด “เติมแบบที่ทีมทำมือ” ตอนเปิด ระบบเรียง # ก่อน แล้ว A–Z ให้อยู่แล้ว' : 'ลำดับรายชื่อตอนวางเรียงลงมา: ตามไฟล์ Playlist / ตามตัวอักษร / หนังขึ้นใหม่อยู่บนสุด'}</small></div>
 <div class="opt"><label class="cb"><input type="checkbox" id="o_new" aria-describedby="d_new"> เฉพาะหนัง “ขึ้นใหม่”</label><small id="d_new">ใส่เฉพาะหนังที่สถานะมีคำว่า “ขึ้นใหม่” หนังที่ออนต่อเนื่องจะถูกข้าม ใช้ดูว่าวันนี้มีหนังใหม่เรื่องไหน ไม่ใช่สำหรับไฟล์ส่งงาน <b>แนะนำ: ไม่ติ๊ก</b></small></div>
 <div class="opt"><label class="cb"><input type="checkbox" id="o_dd" aria-describedby="d_dd"> ตัดชื่อซ้ำในจอเดียวกัน</label><small id="d_dd">หนังชื่อเดียวกันที่อยู่ใน Playlist 2 แถวในจอเดียว (เช่น ออน 2 ช่วงเวลา) ลงใบเช็คแถวเดียว ถ้าไม่ติ๊กจะลง 2 แถวซ้ำกัน <b>แนะนำ: ติ๊ก</b></small></div>
 <div class="opt"><label class="fld"><span>วันที่ 16 เป็นต้นไป</span><select id="o_r2" aria-describedby="d_r2" ${OP.hand ? '' : 'disabled'}><option value="cont">ทำต่อในรายการเดิม</option><option value="new">เริ่มรายการใหม่ใต้แถบ 16</option></select></label><small id="d_r2"><b>ทำต่อในรายการเดิม</b> = แบบที่ทีมทำ: หนังเดิมอยู่ที่เดิม หนังที่ต่อสัญญา / ขึ้นใหม่วันที่ 16 ลงแถวใหม่ใต้แถบ 16 และแถวเดิมใส่ “ออกวันที่ 16” พอหนังถอดจริง ใส่วันถอดทั้งสองแถว <b>เริ่มรายการใหม่</b> = แบบเวอร์ชัน 2.3: ลงหนังที่ออนอยู่ทั้งหมดใหม่ใต้แถบ 16 ต่อท้ายรอบ 1–15 <b>แนะนำ: ทำต่อในรายการเดิม</b></small></div>
 <div class="opt"><label class="cb"><input type="checkbox" id="o_arrmk" aria-describedby="d_arrmk" ${OP.arr ? '' : 'disabled'}> สร้างชีตใหม่ถ้าไม่มีชีตของแพคนั้น</label><small id="d_arrmk">จอย้ายแพค ย้ายชีตให้: ถ้าไฟล์ไม่มีชีตของแพคใหม่ (เช่น ไม่มีชีต CITY) ระบบสร้างชีตให้จากหน้าตาของชีตเดิม ถ้าไม่ติ๊ก จอนั้นอยู่ที่เดิมและขึ้นในรายการ “ไม่ได้ย้าย” <b>แนะนำ: ติ๊ก</b></small></div>
 <div class="opt"><label class="cb"><input type="checkbox" id="o_arrsort" aria-describedby="d_arrsort" ${OP.arr ? '' : 'disabled'}> เรียงจอในชีตตามเลขจอ</label><small id="d_arrsort">จอย้ายแพค ย้ายชีตให้: จอที่ย้ายเข้ามาวางตามลำดับเลขจอ (ชีตที่จอยังไม่เรียงจะถูกเรียงให้ด้วย) ถ้าไม่ติ๊ก จอที่ย้ายเข้ามาต่อท้ายทางขวา <b>แนะนำ: ติ๊ก</b></small></div>
 <div class="opt"><label class="cb"><input type="checkbox" id="o_off" aria-describedby="d_off"> รวมรายการปลดต่อท้าย</label><small id="d_off">เขียนรายชื่อหนังที่ปลด/ถอดแล้วต่อท้ายตาราง ใช้ตรวจว่าเรื่องไหนถอดไปแล้ว อย่าใช้กับไฟล์ที่จะส่งงาน <b>แนะนำ: ไม่ติ๊ก</b></small></div>
 </div></div>
 <div class="b5dwf"><button class="btn secondary" data-a="optreset" ${optChanged().length ? '' : 'disabled'}>คืนค่าแนะนำทั้งหมด</button><button class="btn primary" data-a="b5set">เสร็จ</button></div></aside></div>`;
  /* 5.6.0: ยังไม่มีไฟล์เลย = หน้าเริ่มงาน (ช่องวางไฟล์ใหญ่ช่องเดียว ระบบแยก Playlist / ใบเช็คให้เอง) */
  if (!has && !C.length)
    return `<div class="b5head"><div><h1>${IC.fillI}เริ่มงานเติมใบเช็ควันนี้</h1><p>ใส่ Playlist ของวันนี้ กับใบเช็ครูปของวันก่อนหน้า แล้วกดเติม</p></div></div>
 ${b5route(0)}<section class="b5pn b5start" data-dz="any" data-tour="hflow" aria-labelledby="b5s1">${b5gauge()}
 <div class="b5stx"><h2 id="b5s1">ลาก Playlist และใบเช็ครูปมาวางที่นี่</h2><p>วางพร้อมกันได้ทั้งหมด หรือทั้งโฟลเดอร์ ระบบแยกให้เอง: ไฟล์ Playlist (.xlsx / .zip) เข้าแผง Playlist • ไฟล์ใบเช็ค (.xlsm) เข้าแผงใบเช็ครูป</p>
 <div class="b5bt"><button class="btn primary" data-a="pick" data-k="any">${IC.up}เลือกไฟล์</button>${plpBtn('secondary')}${FSA ? `<button class="btn secondary" data-a="ckdir">${IC.folder}เปิดใบเช็คทั้งโฟลเดอร์${CKDIR ? ` (ล่าสุด: ${esc(CKDIR.name)})` : ''}</button>` : ''}</div></div></section>
 <div class="b5bt b5stl"><button class="btn quiet" data-a="pickdir" data-k="pl">${IC.folder}เลือก Playlist ทั้งโฟลเดอร์</button>${plwBtn('quiet')}<button class="btn quiet" data-a="pick" data-k="pj">${IC.folder}เปิดงานที่บันทึกไว้</button></div>${vData('alerts')}
 <div class="b5tri"><section class="b5pn"><h2>Playlist</h2><p>ยังไม่มี • ใส่ Playlist ของวันนี้ ใบเช็คใช้แพคไหน ต้องมี Playlist ของแพคนั้น</p></section>
 <section class="b5pn"><h2>ใบเช็ครูป</h2><p>ยังไม่มี • ใส่ใบเช็คของวันก่อนหน้า ของทุกคนพร้อมกัน หรือเฉพาะของคุณก็ได้</p></section>
 <section class="b5pn"><h2>ต้นเดือน?</h2><p>ยังไม่มีใบเช็คของเดือนใหม่ ทำใบเปล่าจากใบเดือนก่อนได้</p><button class="b5lk" data-a="htool" data-k="blank">ไปที่ เครื่องมือ › ใบเปล่าเดือนใหม่</button></section></div>${drw}`;
  return `<div class="b5head"><div><h1>${IC.fillI}เติมใบเช็ค${wd && !BASEERR ? ` <span class="b5hd">วันที่ ${MD ? rngTxt(MD) : thd(wd)}</span>` : ''}</h1><p>ลากไฟล์มาวางตรงไหนก็ได้ในหน้านี้ ระบบแยก Playlist กับใบเช็คให้เอง</p></div></div>
 ${b5route()}<div class="b5g">${plP}${ckP}${flP}</div>${has ? vData('more') : vData('alerts')}${drw}${B5PV ? b5pvDw() : ''}`;
}
const b5txt = h =>
  h.replace(
    />([^<]+)</g,
    (m, t) => '>' + t.replace(/\bBKJ\s?2-A\b/g, 'BKJ2-R') + '<',
  ); /* 5.5.99: เฉพาะข้อความที่แสดง ไม่แตะค่าในปุ่ม */
function vRes() {
  return b5txt(vRes0());
}
function vRes0() {
  if (!last) return vFl();
  const R = last.res.map(r => ({
    ok: r.rep.filter(isFilled).length,
    bad: r.rep.filter(isMust),
    nts: r.rep.filter(isNote),
    inf: r.rep.filter(x => x[1] === 'รูปแบบ' && !/^ตรวจ/.test(x[2])),
    info: r.rep.filter(isInfo),
    scr: r.rep.filter(isFilled),
    sh: new Set(r.rep.filter(isFilled).map(x => x[0])).size,
  }));
  const tot = R.reduce((n, r) => n + r.ok, 0),
    nb = R.reduce((n, r) => n + r.bad.length, 0),
    nf = last.res.filter(r => r.blob).length,
    ne = last.res.length - nf,
    nn = R.reduce((n, r) => n + r.nts.length, 0);
  const dtx =
    last.W0 && last.W0 !== last.W
      ? `${thdS(new Date(last.W0))} – ${thd(new Date(last.W))}`
      : last.W
        ? thd(new Date(last.W))
        : '';
  const allBad = ne > 0 && !nf,
    multi = last.res.length > 1;
  const btns = FSA
    ? `<button class="btn secondary" data-a="dlz" data-tour="dlz" ${nf ? '' : 'disabled'}>${IC.dl}ดาวน์โหลด (.zip)</button><button class="btn primary" data-a="savedir" ${nf ? '' : 'disabled'}>${last.dst && (!last.dst.name || last.dst.miss) ? IC.folder + 'เลือกโฟลเดอร์แล้วบันทึก' : IC.save + 'บันทึกทับไฟล์เดิม'}</button>`
    : `<button class="btn primary" data-a="dlz" data-tour="dlz" ${nf ? '' : 'disabled'}>${IC.dl}ดาวน์โหลดทั้งหมด (.zip)</button>`;
  /* จัดกลุ่ม: เหตุผลเดียวกัน + หนังเรื่องเดียวกัน = 1 เรื่อง แล้วเรียงจอตามสายแพค */
  const sp = t => {
    t = String(t || '').replace(/^ตรวจ:\s*/, '');
    const j = t.indexOf(' → ');
    return j < 0 ? [t, ''] : [t.slice(0, j), t.slice(j + 3)];
  };
  const fmS = f => {
    const m = String(f).match(/^(.*?)\s*\(([^()]*)\)\s*$/);
    return m ? [m[1], m[2]] : [String(f), ''];
  };
  const grp = pick => {
    const G = new Map();
    last.res.forEach((r, i) =>
      pick(R[i]).forEach(x => {
        const [why, fm] = sp(x[2]),
          k = i + '\u0001' + why + '\u0001' + fm;
        let g = G.get(k);
        if (!g) G.set(k, (g = { i, why, fm, rows: [] }));
        g.rows.push(x);
      }),
    );
    return [...G.values()];
  };
  const lns = rows => {
    const M = new Map();
    for (const x of rows) {
      const k = b5pack(x[0], x[1]);
      if (!M.has(k)) M.set(k, new Set());
      M.get(k).add(b5code(x[1] || x[0]));
    }
    return [...M].sort((a, b) => b5ord(a[0]) - b5ord(b[0]));
  };
  const nScr = rows => new Set(rows.map(x => x[0] + '|' + x[1])).size,
    cutL = (A, n) => (A.length > n ? A.slice(0, n).join(', ') + ` และอีก ${A.length - n} จอ` : A.join(', '));
  const MG = grp(o => o.bad),
    NG = grp(o => o.nts);
  let pw = '';
  const mHTML = MG.map(g => {
    const [f, tag] = fmS(g.fm),
      head = g.why.split(' — ')[0],
      rest = g.why.slice(head.length).replace(/^\s*—\s*/, ''),
      same = pw === g.why;
    pw = g.why;
    const why = g.fm ? (same ? head + ' — เหตุผลเดียวกับเรื่องบน' : g.why) : rest;
    return `<div class="b5gp"><div class="b5gt"><div>${g.fm ? `<span class="b5fm">${esc(f)}</span>${tag ? `<span class="b5tag">${esc(tag)}</span>` : ''}` : `<b>${esc(head)}</b>`}${multi ? `<small class="b5fn">${esc(last.res[g.i].name)}</small>` : ''}</div><button class="btn secondary b5sm" data-a="rx5" data-k="${g.i}">ดูในไฟล์</button></div>
  ${why ? `<p class="b5why">${esc(why)}</p>` : ''}${lns(g.rows)
    .map(
      ([k, S]) =>
        `<div class="b5lr">${b5lb(k)}<span class="b5sts">${[...S].map(c => `<span><i style="--c:${b5c(k)}" aria-hidden="true"></i>${esc(c)}</span>`).join('')}</span></div>`,
    )
    .join('')}</div>`;
  }).join('');
  const mSec = nb
    ? `<section class="b5pn b5chk" aria-labelledby="b5mh"><h2 id="b5mh">ต้องตรวจ ${MG.length} เรื่อง<small>${MG.reduce((t, g) => t + nScr(g.rows), 0)} จอ</small></h2><p>ระบบใส่ให้แล้ว แค่ดูว่าถูกไหม ถ้าไม่ถูก แก้ในใบเช็คได้เลย</p>${mHTML}</section>`
    : allBad
      ? ''
      : `<section class="b5pn b5okp"><h2>ไม่มีเรื่องต้องตรวจ</h2><p>เปิดใบเช็คใน Excel ดูความถูกต้องอีกครั้งก่อนส่งงาน</p></section>`;
  /* แจ้งให้ทราบ: บอกเป็นประโยคว่าระบบทำอะไร เพราะอะไร แล้วตามด้วยจอ (5.5.98) */
  const NL = [
    [
      /^จอใหม่ รอรายการหนัง/,
      'จอใหม่ ยังไม่มีหนัง',
      'Playlist ยังไม่มีจอนี้ วันที่ Playlist มีจอนี้ กดเติมตามปกติ หนังจะลงให้เอง',
    ],
    [
      /^มาช้า/,
      'ลงใต้แถบวันที่ที่เติม',
      'หนังเพิ่งมีใน Playlist แต่สัญญาเริ่มก่อนหน้านั้น ระบบจึงลงใต้แถบวันที่ที่เติม ไม่ย้อนไปลงใต้วันเริ่มสัญญา',
    ],
    [
      /^ยังไม่ใส่ เพราะวันเริ่ม/,
      'ยังไม่ลง เพราะยังไม่ถึงวันเริ่ม',
      'วันเริ่มในไฟล์ Playlist ยังไม่ถึง พอถึงวันนั้นกดเติมตามปกติ ระบบจะลงให้เอง',
    ],
    [
      /^กันตกหล่น — เพิ่มให้แล้ว/,
      'ลงให้แล้ว: หนังที่ยังไม่เคยลงในจอนี้',
      'มีใน Playlist แต่ยังไม่เคยลงในใบเช็คของจอนี้ ระบบลงให้แล้วใต้แถบวันที่ที่เติม ถ้าไม่ต้องมี ลบแถวนั้นออก',
    ],
    [
      /^กันตกหล่น/,
      'ยังไม่ได้ลง: หนังที่ยังไม่เคยลงในจอนี้',
      'มีใน Playlist แต่ยังไม่เคยลงในใบเช็คของจอนี้ และวันนี้ไม่ได้ขึ้นใหม่ ระบบจึงไม่ลงให้ ถ้าต้องมี ลงเองได้',
    ],
    [
      /^ไม่ใส่ตามหมายเหตุ/,
      'ไม่ลง ตามหมายเหตุใน Playlist',
      'หมายเหตุในไฟล์ Playlist เขียนว่าไม่ออน ออนเฉพาะบางจอ หรือยกเว้นจอนี้',
    ],
    [
      /^ไม่ใส่เพราะจำนวนครั้ง = 0/,
      'ไม่ลง เพราะ Playlist ให้ออน 0 ครั้ง',
      'ช่องจำนวนครั้งในไฟล์ Playlist ของจอนี้เป็น 0 จึงไม่ลงในใบเช็ค ถ้าหนังออนจริง ลงเองได้',
    ],
    [
      /^ไม่ใส่เพราะจำนวนครั้งว่าง/,
      'ไม่ลง เพราะช่องจำนวนครั้งว่าง',
      'ช่องจำนวนครั้งในไฟล์ Playlist ว่าง แปลว่าจอนี้ไม่ได้ออนหนังเรื่องนี้',
    ],
  ];
  const nOf = w => {
    const k = NL.findIndex(([re]) => re.test(w));
    if (k >= 0) return [k, NL[k][1], NL[k][2]];
    const h = w.split(' — ')[0];
    return [NL.length, h, w.slice(h.length).replace(/^\s*—\s*/, '')];
  };
  const NGs = NG.map(g => ({ g, n: nOf(g.why) })).sort((a, b) => a.n[0] - b.n[0]);
  const nHTML = NGs.slice(0, 40)
    .map(({ g, n }) => {
      const [f, tag] = fmS(g.fm);
      return `<div class="b5gp b5ng"><p class="b5nq">${esc(n[1])}</p>${g.fm ? `<div class="b5nf">${esc(f)}</div>` : ''}${multi ? `<small class="b5fn">${esc(last.res[g.i].name)}</small>` : ''}
  <p class="b5why">${esc(n[2])}${tag ? `<span class="b5nd">${esc(tag)}</span>` : ''}</p>${lns(g.rows)
    .map(
      ([k, S]) =>
        `<div class="b5lr">${b5lb(k)}<span class="b5sts">${[...S]
          .slice(0, 24)
          .map(c => `<span><i style="--c:${b5c(k)}" aria-hidden="true"></i>${esc(c)}</span>`)
          .join('')}${S.size > 24 ? `<span>และอีก ${S.size - 24} จอ</span>` : ''}</span></div>`,
    )
    .join('')}</div>`;
    })
    .join('');
  const nSec = nn
    ? `<section class="b5pn b5ntc" aria-labelledby="b5nh"><h2 id="b5nh">แจ้งให้ทราบ ${NG.length} เรื่อง<small>ระบบตั้งใจทำแบบนี้ ไม่ต้องแก้</small></h2>${nHTML}${NGs.length > 40 ? `<p class="hint">และอีก ${NGs.length - 40} เรื่อง ดูได้ในรายละเอียดทีละไฟล์ด้านล่าง</p>` : ''}</section>`
    : '';
  const FL = new Map();
  last.res.forEach(r =>
    r.rep.filter(isFilled).forEach(x => {
      const k = b5pack(x[0], x[1]);
      FL.set(k, (FL.get(k) || 0) + 1);
    }),
  );
  const fSec = tot
    ? `<section class="b5pn" aria-labelledby="b5fh"><h2 id="b5fh">เติมแล้ว ${tot.toLocaleString()} จอ<small>${last.W ? `หนังใหม่ลงใต้แถบวันที่ ${new Date(last.W).getUTCDate()}` : ''}</small></h2><ul class="b5fl">${[
        ...FL,
      ]
        .sort((a, b) => b5ord(a[0]) - b5ord(b[0]))
        .map(
          ([k, n]) => `<li style="--c:${b5c(k)}"><b>${esc(k)}</b><span>${n.toLocaleString()} จอ</span></li>`,
        )
        .join('')}</ul></section>`
    : '';
  const nx = `<section class="b5pn b5next" aria-labelledby="b5xh"><h2 id="b5xh">ทำต่อ</h2>${mrtCard()}<div class="b5bt"><button class="btn secondary" data-a="next" ${nf ? '' : 'disabled'}>ใช้ผลนี้เติมวันถัดไป</button>${FSA ? '<button class="btn secondary" data-a="tools" data-k="last" data-tour="tlink">ทำต่อ: โฟลเดอร์และรูป</button>' : ''}<button class="btn secondary" data-a="tab" data-k="fl">กลับไปเติมใหม่</button></div></section>`;
  return `<div class="b5rh" data-tour="sum"><div><small class="b5sub">ผลการเติม${dtx ? ' · ' + dtx : ''}${last.days ? ` · ${last.days.length} วัน` : ''} · ${nf} ไฟล์</small><h1>${allBad ? 'เติมไม่ได้' : `เติมเสร็จ ${tot.toLocaleString()} จอ`}<span class="b5sv${last.saved ? ' ok' : ''}">${last.saved ? 'บันทึก / ดาวน์โหลดแล้ว' : 'ยังไม่ได้บันทึก'}</span></h1></div><div class="b5act"><div class="b5ab">${btns}</div>${FSA && nf ? r5dst() : ''}</div></div>
 ${b5route(3)}
 <div class="stack">${last.sv ? (last.sv.bad.length ? alertHTML('er', `บันทึกไม่ได้ ${last.sv.bad.length} ไฟล์`, `<p>${esc(last.sv.bad.join(', '))} อาจเปิดอยู่ใน Excel ปิดไฟล์ก่อน แล้วกด “บันทึกทับไฟล์เดิม” อีกครั้ง ไฟล์อื่นบันทึกแล้ว ${last.sv.ok} ไฟล์</p>`) : alertHTML('ok', `บันทึกทับ ${last.sv.ok} ไฟล์ในโฟลเดอร์ “${esc(last.sv.dir)}” แล้ว`, `<p>ไฟล์ก่อนเติมเก็บไว้ที่โฟลเดอร์ สำรองก่อนเติม/${last.sv.day} พร้อม รายงาน.txt${last.sv.neu ? ` • ${last.sv.neu} ไฟล์ไม่มีในโฟลเดอร์เดิม จึงสร้างใหม่` : ''} <button class="linkb" data-a="savedir" data-k="pick">บันทึกไปโฟลเดอร์อื่น</button></p>`)) : ''}
 ${ne ? alertHTML('er', `${ne} ไฟล์ไม่ได้เติม`, '<p>ไฟล์เหล่านี้เสีย หรือไม่ใช่ใบเช็ครูป และไม่อยู่ในไฟล์ zip ไฟล์อื่นเติมตามปกติ ดูเหตุผลในรายการของไฟล์นั้น แล้วใส่ไฟล์ที่ถูกต้องและเติมใหม่</p>') : ''}${amvHTML(last.amv)}${shutHTML(last.shx)}${locHTML(last.loc)}${nwHTML()}</div>
 <div class="b5rg"><div class="b5rc">${mSec}${!nb ? nSec : ''}</div><div class="b5rc">${nb ? nSec : ''}${fSec}</div></div>
 ${vArr()}${nx}
 <h2 class="r5lh">รายละเอียดทีละไฟล์<small>${last.res.length} ไฟล์</small></h2><div class="rlist" data-tour="rlist">${last.res
   .map((r, i) => {
     const o = R[i],
       open = RO.has(i),
       am = r.arr && r.arr.moves ? r.arr.moves.length : 0;
     return `<div class="rfile"><div class="rhead"><span class="fn"><b>${esc(r.name)}</b><small>${r.blob ? o.sh + ' ชีต' : 'ไม่ได้เติม'}</small></span>${r.blob ? `<span class="pill ok">เติมแล้ว ${o.ok} จอ</span>` : '<span class="pill er">ไม่ได้เติม</span>'}${am ? `<span class="pill ac">ย้ายจอ ${am}</span>` : ''}${o.bad.length ? `<span class="pill wr">ต้องตรวจ ${o.bad.length}</span>` : ''}${o.nts.length ? `<span class="pill mu">แจ้ง ${o.nts.length}</span>` : ''}
 <button class="ib" data-a="dlf" data-k="${i}" aria-label="ดาวน์โหลด ${esc(r.name)}" title="ดาวน์โหลดไฟล์นี้" ${r.blob ? '' : 'disabled'}>${IC.dl}</button><button class="ib tog" data-a="rx" data-k="${i}" aria-expanded="${open}" aria-label="ดูรายละเอียด ${esc(r.name)}" title="ดูรายละเอียด">${IC.chev}</button></div>
 ${
   open
     ? `<div class="issues">${o.bad.map(x => (/^ไม่พบจอนี้ใน Playlist/.test(x[2]) && shutOk(x[1]) ? (shutHas(x[1]) ? `<div class="iss shx"><b>${esc(b5code(x[1]))}</b><span>${esc(x[0])}: จดเป็นจอปิดถาวรแล้ว — กด “กลับไปเติมใหม่” แล้วเติมอีกครั้ง ระบบจะเอาจอนี้ออกจากใบเช็คทั้งช่อง</span><button class="r5go" data-a="shutmk" data-k="${esc(x[1])}">ยกเลิก</button></div>` : `<div class="iss shx"><b>${esc(b5code(x[1]))}</b><span>${esc(x[0])}: ${esc(x[2])}</span><button class="r5go" data-a="shutmk" data-k="${esc(x[1])}" title="จอนี้ปิดถาวรแล้ว — เติมครั้งต่อไปเอาออกจากใบเช็ค">จอนี้ปิดถาวร</button></div>`) : `<div class="iss"><b>${esc(b5code(x[1]))}</b><span>${esc(x[0])}: ${esc(x[2])}</span></div>`)).join('')}${o.nts.length ? `<details class="isn"><summary>แจ้งให้ทราบ ${o.nts.length} รายการ <small>ระบบตั้งใจไม่ใส่ / ยังไม่ถึงวันเริ่ม / กันตกหล่น / มาช้า — ไม่ต้องแก้</small></summary>${o.nts.map(x => `<div class="iss nt"><b>${esc(b5code(x[1]))}</b><span>${esc(x[0])}: ${esc(x[2])}</span></div>`).join('')}</details>` : ''}${
         o.scr.length
           ? `<p class="ish">สรุปการจัดแต่ละชีต</p>${[...new Set(o.scr.map(x => x[0]))]
               .map(sn => {
                 const L = o.scr.filter(x => x[0] === sn),
                   f = o.inf.find(x => x[0] === sn),
                   I = o.info.filter(x => x[0] === sn);
                 return `<div class="iss inf"><b>${esc(sn)}</b><span><span class="scrs">เติม ${L.length} จอ: ${L.map(
                   x => {
                     const m = x[2].match(/จอ (?:Spare ใช้รายการของสื่อ|CITY ใช้รายการ) ([^)]+)/);
                     return (
                       esc(String(x[1]).split(' → ')[0]) +
                       ' (' +
                       x[3] +
                       ' เรื่อง' +
                       (m ? ' จากรายการ ' + esc(m[1]) : '') +
                       ')'
                     );
                   },
                 ).join(
                   ', ',
                 )}</span>${f ? esc(f[2]) : ''}${I.map(x => `<span class="infx"><b>${esc(b5code(x[1]))}</b> ${esc(x[2].replace(/^ข้อมูล:\s*/, ''))}</span>`).join('')}</span></div>`;
               })
               .join('')}`
           : ''
       }</div>`
     : ''
 }</div>`;
   })
   .join('')}</div>
 <p class="hint r5foot">${FSA ? '“บันทึกทับไฟล์เดิม” เขียนใบเช็คที่เติมแล้วทับไฟล์ในโฟลเดอร์เดิม (เลือกโฟลเดอร์ครั้งแรกครั้งเดียว) และเก็บไฟล์ก่อนเติมไว้ใน สำรองก่อนเติม ส่วน zip มีใบเช็คทุกไฟล์และ รายงาน.txt' : 'ไฟล์ zip มีใบเช็ครูปทุกไฟล์ที่เติมได้ (ชื่อเดิม) และ รายงาน.txt'} ใบเช็คที่ได้วันนี้คือไฟล์ตั้งต้นของวันพรุ่งนี้</p>`;
}
function vPl(inner) {
  if (fm !== 'ทั้งหมด' && !DB.some(s => s.m === fm))
    fm = 'ทั้งหมด'; /* 5.6.0: inner = เนื้อหาในแผงเลื่อนของหน้าแรก */
  const hd = `<div class="b5head"><div><h1>ดู Playlist ทีละจอ</h1><p>ดูอย่างเดียว ระบบเติมตาม Playlist ที่ใส่เสมอ ถ้า Playlist ผิด ให้แก้ที่ไฟล์แล้วใส่ใหม่</p></div><button class="btn secondary" data-a="tab" data-k="fl">${IC.back}กลับไปหน้าเติมใบเช็ค</button></div>`;
  if (!DB.length && inner) return '<p class="empty">ยังไม่ได้ใส่ Playlist</p>';
  if (!DB.length)
    return (
      hd +
      `<section class="b5pn"><p class="empty">ยังไม่ได้ใส่ Playlist</p><div class="b5bt"><button class="btn primary" data-a="pick" data-k="pl">${IC.up}เลือกไฟล์ Playlist</button></div></section>`
    );
  const ms = [...new Set(DB.map(s => s.m))].sort(
    (a, b) => b5ord(b5k(DB.find(s => s.m === a))) - b5ord(b5k(DB.find(s => s.m === b))),
  );
  const L = DB.map((s, i) => [s, i])
    .filter(
      ([s]) =>
        (fm === 'ทั้งหมด' || s.m === fm) &&
        (String(s.c) + String(s.n || '')).toLowerCase().includes(q.toLowerCase()),
    )
    .sort((a, b) => b5ord(b5k(a[0])) - b5ord(b5k(b[0])) || a[1] - b[1]);
  const sel = cs != null && DB[cs] && L.some(x => x[1] === cs) ? cs : L.length ? L[0][1] : null,
    S = sel != null ? DB[sel] : null;
  const chip = (m, t, n, k) =>
    `<button class="b5chip${m === fm ? ' on' : ''}" data-a="media" data-k="${esc(m)}" aria-pressed="${m === fm}"${k ? ` style="--c:${b5c(k)}"` : ''}>${k ? '<i aria-hidden="true"></i>' : ''}${esc(t)}<em>${n.toLocaleString()}</em></button>`;
  const chips =
    chip('ทั้งหมด', 'ทั้งหมด', DB.length, '') +
    ms
      .map(m => {
        const A = DB.filter(s => s.m === m),
          K = [...new Set(A.map(b5k))];
        return chip(m, K.length === 1 ? K[0] : K.join(' / '), A.length, K[0]);
      })
      .join('');
  const stc = t => (/ถอด/.test(t || '') ? 'bad' : /ใหม่/.test(t || '') ? 'new' : '');
  const on = S ? S.rows.filter(r => !r.off) : [],
    off = S ? S.rows.filter(r => r.off) : [],
    MC = !!S && S.rows.some(r => r.cs || r.ce);
  const tr = r =>
    `<tr><td class="f">${esc(r.ad || '–')}</td><td class="${stc(r.st)}">${esc(r.st || '–')}</td><td class="n" data-l="วิ">${esc(r.len || '–')}</td><td class="n" data-l="ครั้ง">${esc(r.cnt == null || r.cnt === '' ? '–' : r.cnt)}</td><td class="d" data-l="หมดสัญญา">${esc(r.e || '–')}</td>${MC ? `<td>${esc(r.cs || '-')} – ${esc(r.ce || '-')}</td>` : ''}<td>${esc(r.note || '')}</td></tr>`;
  const th = `<thead><tr><th>ชื่อหนัง</th><th>สถานะ</th><th class="n">วิ</th><th class="n">ครั้ง</th><th>หมดสัญญา</th>${MC ? '<th>ระยะสัญญา</th>' : ''}<th>หมายเหตุ</th></tr></thead>`;
  const det = S
    ? `<section class="b5pn b5dt" aria-labelledby="b5dh"><div class="b5dth"><h2 id="b5dh">${esc(b5code(S.c))}</h2>${b5lb(b5k(S))}<span class="b5dtn">${esc(scrName(S))}</span></div>
  <p class="b5dts">ออนแอร์ <b>${on.length}</b> เรื่อง${off.length ? ` • ปลดแล้ว ${off.length} เรื่อง (ไม่ลงใบเช็ค)` : ''}${S.f ? ` • Format ${esc(S.f)}` : ''}${S.ed ? ' • แก้ไว้ในงานที่บันทึกจากเวอร์ชันก่อน' : ''}</p>
  ${on.length ? `<div class="b5tw"><table class="b5nt b5pt">${th}<tbody>${on.map(tr).join('')}</tbody></table></div>` : '<p class="empty">จอนี้ไม่มีหนังออนแอร์</p>'}
  ${off.length ? `<details class="b5off"><summary>ปลดแล้ว ${off.length} เรื่อง</summary><div class="b5tw"><table class="b5nt b5pt">${th}<tbody>${off.map(tr).join('')}</tbody></table></div></details>` : ''}</section>`
    : '<section class="b5pn"><p class="empty">ไม่พบจอที่ค้นหา ลองพิมพ์คำอื่น หรือเลือก “ทั้งหมด”</p></section>';
  const list = `<section class="b5pn b5ls"><label class="search">${IC.search}<input id="q" placeholder="ค้นหาจอ เช่น DGT009 หรือ สีลม" value="${esc(q)}" aria-label="ค้นหาจอ"></label><p class="count">${L.length.toLocaleString()} จอ</p>
  <div class="b5list">${L.slice(0, 400)
    .map(
      ([s, i]) =>
        `<button class="b5sc${i === sel ? ' on' : ''}" data-a="open" data-k="${i}" aria-pressed="${i === sel}" style="--c:${b5c(b5k(s))}"><i aria-hidden="true"></i><b>${esc(b5code(s.c))}</b><span>${esc(scrName(s))}</span><em>${s.rows.filter(r => !r.off).length}</em></button>`,
    )
    .join(
      '',
    )}</div>${L.length > 400 ? '<p class="hint">แสดง 400 จอแรก พิมพ์ค้นหาเพื่อกรองให้แคบลง</p>' : ''}</section>`;
  const pv = `<div class="b5chips" role="group" aria-label="เลือกแพค">${chips}</div><div class="b5pv">${list}${det}</div>`;
  return inner ? pv : hd + pv;
}

/* ----- ขั้นที่ 4 ----- */
const isFilled = x => x[2].startsWith('เติมแล้ว');
/* 5.5.79: ชีตที่ไม่มีรหัสจอและไม่มีคอลัมน์ผลวิเคราะห์ (เช่น ชีต Ads ที่ทีมทำไว้ใช้เอง) = ไม่ใช่ชีตจอ → แค่แจ้งเป็นข้อมูล
   แต่ถ้าแถว 1–20 ยังมีร่องรอยชีตจอ (รหัส DGT / ID-xx หรือคำ จำนวนสินค้า / ผลวิเคราะห์ / คงเหลือ) = ชีตจอที่หัวตารางเสีย → ยังขึ้น “ต้องแก้” เหมือนเดิม */
const looksScr = ws =>
  Object.keys(ws).some(k => {
    const m = k.match(/^[A-Z]+(\d+)$/);
    return (
      !!m &&
      +m[1] <= 20 &&
      /DGT|ID-?\d|จำนวนสินค้า|จำนวนภาพถ่าย|ผลวิเคราะห์|คงเหลือ/.test(
        String((ws[k] || {}).v == null ? '' : ws[k].v),
      )
    );
  });
const isInfo = x => /^ข้อมูล:/.test(x[2]);
/* 4.2.1: สรุปท้าย รายงาน.txt — ไฟล์ จอ ควรตรวจ กันตกหล่น ขึ้นซ้ำ เวลา */
const fillSum = (res, n, sec) => {
  const A = res.flatMap(r => r.rep),
    c = re => A.filter(x => re.test(x[2])),
    nl = L => L.reduce((t, x) => t + (x[2].split(' → ')[1] || '').split(', ').filter(Boolean).length, 0),
    g = c(/^ตรวจ: กันตกหล่น/),
    m = c(/^ข้อมูล: ขึ้นซ้ำ/),
    bk = c(/^ตรวจ: ข้ามวันย้อนหลัง/);
  return [
    '',
    'สรุป',
    `  เติมแล้ว ${res.filter(r => r.blob).length} จาก ${n} ไฟล์ • ${A.filter(isFilled).length.toLocaleString()} จอ • ควรตรวจ ${A.filter(isWarn).length} รายการ (ต้องตรวจ ${A.filter(isMust).length} • แจ้งให้ทราบ ${A.filter(isNote).length})`,
    `  กันตกหล่น ${g.length} จอ (${nl(g)} เรื่อง) • ขึ้นซ้ำ / ต่อสัญญา ใช้แถวเดิม ${m.length} จอ (${nl(m)} เรื่อง)`,
    ...(bk.length ? [`  ⚠ ข้ามชีตที่เติมไปแล้ว ${bk.length} ชีต (Playlist ย้อนหลัง)`] : []),
    `  ⏱ ใช้เวลารวม ${sec} วินาที`,
  ];
}; /* 4.2.1: บรรทัดบอกข้อมูล (เช่น ขึ้นซ้ำ ใช้แถวเดิม) ไม่ใช่ควรตรวจ */
const isWarn = x =>
  isFilled(x)
    ? /ใช้รายการ/.test(x[2]) && !/จอ (Spare|CITY) ใช้รายการ/.test(x[2])
    : !isInfo(x) && (x[1] !== 'รูปแบบ' || /^ตรวจ/.test(x[2]));
/* 4.9: ควรตรวจ แบ่ง 2 กลุ่ม — แจ้งให้ทราบ = ระบบตั้งใจไม่ใส่ / ยังไม่ถึงวันเริ่ม / กันตกหล่น • ต้องแก้ = ที่เหลือ (เติมไม่ได้ ใช้รายการอื่นแทน จอขาด ชีตที่ข้าม ฯลฯ) */
const isNote = x =>
    isWarn(x) &&
    /^ตรวจ: (จอใหม่ รอรายการหนัง|มาช้า|กันตกหล่น|ยังไม่ใส่ เพราะวันเริ่ม|ไม่ใส่ตามหมายเหตุ|ไม่ใส่เพราะจำนวนครั้ง)/.test(
      x[2],
    ),
  isMust = x => isWarn(x) && !isNote(x);
let PICR = 'cur',
  PICU = 0,
  PICX = null,
  PICD = null,
  PZN = null,
  PZM =
    store.get('ps_pzm') === 'fd'
      ? 'fd'
      : 'ck'; /* 5.5.1: PZM = ชื่อโฟลเดอร์จอใน .zip ck ตามใบเช็ค / fd ตามโฟลเดอร์ที่มีอยู่ • PZN = โฟลเดอร์ที่อ่านชื่อ */ /* PICX = รายชื่อหนังของใบเช็คในหน้างานโฟลเดอร์และรูป {W,res,bad,n,sig,pic,cmp} (3.13: ผลตรวจโฟลเดอร์เทียบจออยู่ใน cmp) • PICD = โฟลเดอร์แยกรูปที่เลือกล่าสุด */
let TC = [],
  TCS = '',
  TCK = null,
  TCL = null,
  TCN = '',
  FTAB =
    'home'; /* ใบเช็คของหน้างานโฟลเดอร์และรูป (3.13): TCS = last ใบที่เพิ่งเติม / c ใบในขั้นที่ 3 / dir เปิดทั้งโฟลเดอร์ / own เพิ่มเอง • TCK = ต้นทางตอนเลือก • TCL = ผลการเติมตอนเลือก • FTAB = ขั้นที่ค้างไว้ */
const sigOf = A => A.map(f => f.name + ':' + f.buf.byteLength).join('|'),
  picS = () => PICX,
  ckSig = () =>
    sigOf(
      TC,
    ); /* โฟลเดอร์แยกรูป (3.10): PICR รอบ cur = รอบนี้ / 1 = รอบ 1–15 / both = ทั้ง 2 รอบ (เลือกได้เมื่อวันทำงานเป็นวันที่ 16 ขึ้นไป) • PICU เอาหนังที่เริ่มถึงวันที่ (0 = ทั้งหมด) */
/* 4.1.3: ระหว่างตรวจใหม่ตามตัวเลือก (รอบ / ถึงวันที่) ปุ่มสร้างกดไม่ได้ — เดิมกดได้ระหว่างนั้นและสร้างตามรายการเก่า (เช่น เลือกถึงวันที่ 26 แต่ได้หนังวันที่ 27 ด้วย) */
/* 4.2.1: สรุปหลังสร้างโฟลเดอร์ แยกชนิด + เวลา */
const picMadeTxt = r => {
  const c = r.c || {},
    a = [
      c.rnd ? `รอบ ${c.rnd}` : '',
      c.mon ? `เดือน ${c.mon}` : '',
      c.scr ? `จอ ${c.scr}` : '',
      c.film ? `หนัง ${c.film.toLocaleString()}` : '',
      c.mod ? `#Fast Ads / #Module ${c.mod}` : '',
    ].filter(Boolean);
  return `<p>${a.length ? 'สร้าง: ' + a.join(' • ') : ''}${r.miss ? ` • หาจอไม่เจอ ${r.miss} จอ (ไม่ได้สร้าง)` : ''}${r.bad && r.bad.length ? ` • สร้างไม่ได้ ${r.bad.length}` : ''}${r.sec != null ? ` • ใช้เวลา ${r.sec} วินาที` : ''}</p>`;
};
const picSig = P =>
  P
    ? P.plan
        .map(p => p.disp + '|' + p.mk.map(q => q.join(':')).join(',') + '|' + p.need.map(q => q[1]).join(','))
        .join('\n') +
      '|' +
      P.upto +
      '|' +
      (P.rounds || []).join(',')
    : '';
const picRe = async () => {
  const L = picS();
  if (!L || !L.pic || !L.pic.d) return;
  note = 'กำลังตรวจโฟลเดอร์แยกรูป …';
  const o = L.pic;
  o.busy = true;
  view();
  try {
    const P = await picPlan(o.d, L.W, L.res, PICR, picUp());
    L.pic = { d: o.d, P, made: null };
    note = P.n ? `ตรวจแล้ว จะสร้าง ${P.n.toLocaleString()} โฟลเดอร์` : 'โฟลเดอร์แยกรูปครบแล้ว';
  } finally {
    o.busy = false;
  }
};
const picRng = () => {
    const D = new Date(picS().W),
      wd = D.getUTCDate(),
      two = wd >= 16,
      rs = two ? PICR : 'cur';
    return rs === 'cur' && two ? [16, wd] : rs === '1' ? [1, 15] : [1, wd];
  },
  picUp = () => {
    const [lo, hi] = picRng();
    return PICU >= lo && PICU <= hi ? PICU : 0;
  };
/* 5.5.1: ตัวเลือกชื่อโฟลเดอร์จอใน .zip */
const pzOpt = () => {
  const fd = PZM === 'fd',
    nm = PZN ? PZN.name : store.get('ps_pznm') || '';
  return `<div class="picr"><span>ชื่อโฟลเดอร์จอใน .zip</span><div class="seg" role="radiogroup" aria-label="ชื่อโฟลเดอร์จอใน .zip">${[
    ['ck', 'ตามใบเช็ค'],
    ['fd', 'ตามโฟลเดอร์ที่มีอยู่'],
  ]
    .map(
      ([k, t]) =>
        `<button role="radio" aria-checked="${PZM === k}" class="${PZM === k ? 'on' : ''}" data-a="pzmode" data-k="${k}"${k === 'fd' && !FSA ? ' disabled' : ''}>${t}</button>`,
    )
    .join('')}</div></div>
 <small class="pich">${fd ? `ระบบอ่านชื่อจอจากโฟลเดอร์แยกรูป / Gallary ที่เลือก (อ่านอย่างเดียว ไม่สร้าง ไม่แก้อะไรในโฟลเดอร์นั้น) จอที่ยังไม่มีโฟลเดอร์ใช้ชื่อจากใบเช็ค • จอที่อยู่ในจอปิดถาวรไม่ใส่${nm ? ` • โฟลเดอร์ที่อ่าน: <b>“${esc(nm)}”</b> <button class="linkb" data-a="pzdir">เปลี่ยนโฟลเดอร์</button>` : ' • กดดาวน์โหลดแล้วเลือกโฟลเดอร์ (เช่น 2.Gallary 2026) ครั้งแรกครั้งเดียว'}` : `ชื่อจอจากหัวบล็อกในใบเช็คของแต่ละคน: รหัส สถานที่ (ป้ายแพค) (Format)${FSA ? ' • เลือก “ตามโฟลเดอร์ที่มีอยู่” เพื่อใช้ชื่อเดียวกับโฟลเดอร์ในไดรฟ์' : ''}`}</small>`;
};
/* 5.5: ผลการดาวน์โหลด .zip */
const vPz = L => {
  const Z = L && L.zip;
  if (!Z) return '';
  const by = new Map();
  for (const x of Z.list) {
    if (!by.has(x.pack)) by.set(x.pack, new Set());
    by.get(x.pack).add(x.path.join('/'));
  }
  return `${Z.name ? alertHTML('ok', `ดาวน์โหลด “${esc(Z.name)}” แล้ว`, `<p>${Z.scr} จอ • ${Z.n.toLocaleString()} โฟลเดอร์ • รอบ ${esc(Z.rounds.join(', '))}${Z.upto ? ' • หนังที่ขึ้นถึงวันที่ ' + Z.upto : ''}</p><p>${Z.dir ? `ชื่อจอตามโฟลเดอร์ “${esc(Z.dir)}” ${Z.cnt.fd} จอ • ชื่อจากใบเช็ค ${Z.cnt.ck} จอ (ยังไม่มีโฟลเดอร์)` : 'ชื่อจอตามใบเช็ค'}</p><p>${[...by].map(([k, v]) => esc(k.replace(/^Pic @ /, '')) + ' ' + v.size + ' จอ').join(' • ')}</p><p>เปิดไฟล์ .zip เลือกโฟลเดอร์ Pic @ ทั้งหมด แล้วคัดลอกไปวางในโฟลเดอร์ Gallary (เช่น 2.Gallary 2026) โฟลเดอร์ที่มีอยู่แล้วจะรวมกัน รูปเดิมไม่หาย</p>`) : alertHTML('wr', 'ไม่มีจอที่ทำโฟลเดอร์ได้', '<p>ดูรายการด้านล่าง</p>')}
 ${Z.list.length ? `<details class="picd"><summary>จอใน .zip (${Z.scr} จอ)</summary><ul>${Z.list.map(x => `<li><b>${esc(x.path[x.path.length - 1])}</b>${Z.dir && x.ns === 'ck' ? '<span class="rtag">ชื่อจากใบเช็ค</span>' : ''} ${x.sub.length} โฟลเดอร์ (หนัง ${x.films} เรื่อง)<small class="pth">${esc([x.pack, x.rnd, ...x.path].join(' › '))}</small><small>${esc(x.src.join(' / '))}</small></li>`).join('')}</ul></details>` : ''}
 ${Z.closed && Z.closed.length ? `<p class="hint">จอปิดถาวร ไม่ใส่: ${esc([...new Set(Z.closed.map(x => x.id))].join(', '))}</p>` : ''}
 ${Z.skip.length ? `<details class="picd"><summary>ไม่ได้ใส่ใน .zip ${Z.skip.length} จอ (ไม่รู้ว่าอยู่แพคไหน เช่น จอห้าง / ชีตที่ไม่บอกแพค)</summary><ul>${Z.skip.map(x => `<li><b>${esc(x.id || 'ชีต ' + x.sn)}</b><small>${esc(x.f)}${x.id ? ' • ชีต ' + esc(x.sn) : ''}</small></li>`).join('')}</ul></details>` : ''}`;
};
const vPic = () => {
  const L = picS();
  if (!L || !L.res.some(r => r.fold && r.fold.length)) return '';
  const D = new Date(L.W),
    two = D.getUTCDate() >= 16,
    ld = new Date(Date.UTC(D.getUTCFullYear(), D.getUTCMonth() + 1, 0)).getUTCDate(),
    rs = two ? PICR : 'cur',
    r2 = '16–' + ld,
    up = picUp(),
    [lo, hi] = picRng(),
    rn =
      (two
        ? rs === '1'
          ? '1–15'
          : rs === 'both' && !(up && up < 16)
            ? '1–15 และ ' + r2
            : rs === 'both'
              ? '1–15'
              : r2
        : '1–15') +
      ' ' +
      TH[D.getUTCMonth()] +
      (up ? ' • หนังที่ขึ้นถึง ' + up + ' ' + TH[D.getUTCMonth()] : ''),
    p = L.pic,
    P = p && p.P,
    dsc =
      rs === '1'
        ? 'รอบ 1-15 → #Fast Ads, #Module ขาว / ดำ / สี และหนังทุกเรื่องที่อยู่ใต้แถบวันที่ 1–15 (สำหรับจอที่ยังไม่ได้สร้างโฟลเดอร์รอบ 1–15)'
        : rs === 'both'
          ? 'รอบ 1-15 และรอบ 16-' +
            ld +
            ' → #Fast Ads, #Module ขาว / ดำ / สี และหนังของแต่ละรอบ (รอบ 1–15 = ใต้แถบวันที่ 1–15, รอบ 16 = ใต้แถบ 16 ขึ้นไป)'
          : two
            ? 'รอบ 16-' + ld + ' → #Fast Ads, #Module ขาว / ดำ / สี และหนังทุกเรื่องที่อยู่ใต้แถบ 16 ขึ้นไป'
            : 'รอบ 1-15 → #Fast Ads, #Module ขาว / ดำ / สี และหนังทุกเรื่องของรอบ 1–15',
    dup = up
      ? ` — เฉพาะหนังที่ขึ้นจอถึงวันที่ ${up} ${TH[D.getUTCMonth()]}${rs === 'both' && up < 16 ? ' (ยังไม่ถึงวันที่ 16 จึงไม่สร้างรอบ ' + r2 + ')' : ''}`
      : '',
    mo = D.getUTCMonth(),
    TM = TH[mo],
    dc = new Map(),
    late = new Set(),
    _dc = (() => {
      for (const r of L.res)
        for (const b of r.fold || [])
          for (const [n, g] of b.items || []) {
            if (!n) continue;
            const d = new Date(g),
              dd = d.getUTCDate();
            if (d.getUTCFullYear() !== D.getUTCFullYear() || d.getUTCMonth() !== mo || dd < lo || dd > hi)
              continue;
            const k = String(n).trim();
            if (!dc.has(dd)) dc.set(dd, new Set());
            dc.get(dd).add(k);
            if (up && dd > up) late.add(k);
          }
    })(),
    days = [...new Set([...dc.keys(), ...(up ? [up] : [])])].sort((a, b) => a - b),
    ex = days.length > 1 ? days[days.length - 2] : 0,
    exn = ex ? days[days.length - 1] : 0,
    uhelp = up
      ? `สร้างเฉพาะหนังที่ขึ้นจอ (อยู่ใต้แถบวันที่ในใบเช็ค) ตั้งแต่ต้นรอบ<b>ถึงวันที่ ${up} ${TM}</b>${late.size ? ` • <b>ยังไม่สร้าง</b>หนังที่ขึ้นหลังวันที่ ${up} อีก ${late.size} เรื่อง (เช่น ${esc([...late].slice(0, 3).join(', '))}${late.size > 3 ? ' …' : ''})` : ' • ไม่มีหนังที่ขึ้นหลังวันนี้'} • เลือก “ทุกเรื่องในรอบ” เมื่อจะสร้างให้ครบ`
      : `<b>ค่าปกติ</b> = สร้างให้หนังทุกเรื่องของรอบที่เลือก • ถ้าเลือกวันที่ ระบบสร้างเฉพาะหนังที่ขึ้นจอ (อยู่ใต้แถบวันที่ในใบเช็ค) ตั้งแต่ต้นรอบจนถึงวันนั้น${ex ? ` เช่น เลือก ${ex} ${TM} หนังที่ขึ้นวันที่ ${exn} ${TM} จะยังไม่สร้าง` : ''} — ใช้ตอนที่หนังที่ขึ้นทีหลังยังไม่ได้ถ่ายรูป`,
    usel = `<label class="picr"><span>หนังที่ขึ้นจอถึงวันที่</span><select id="picupto" aria-label="หนังที่ขึ้นจอถึงวันที่" aria-describedby="picuh"><option value="0" ${up ? '' : 'selected'}>ทุกเรื่องในรอบ (ค่าปกติ)</option>${days.map(d => `<option value="${d}" ${up === d ? 'selected' : ''}>${d} ${TM}${dc.has(d) ? (d === lo ? ` • ต้นรอบ ${dc.get(d).size} เรื่อง` : ` • ขึ้น ${dc.get(d).size} เรื่อง`) : ''}</option>`).join('')}</select></label><small class="pich" id="picuh">${uhelp}</small>`,
    sel = two
      ? `<div class="picr"><span>สร้างโฟลเดอร์ของ</span><div class="seg" role="radiogroup" aria-label="รอบที่จะสร้างโฟลเดอร์">${[
          ['cur', 'รอบ ' + r2 + ' (รอบนี้)'],
          ['1', 'รอบ 1–15'],
          ['both', 'ทั้ง 2 รอบ'],
        ]
          .map(
            ([k, t]) =>
              `<button role="radio" aria-checked="${rs === k}" class="${rs === k ? 'on' : ''}" data-a="picround" data-k="${k}">${t}</button>`,
          )
          .join('')}</div></div>`
      : '';
  let b = '';
  if (!P) {
    const Z = (() => {
        const zk = PICR + '|' + picUp();
        if (L.tvzk !== zk) {
          L.tvzk = zk;
          try {
            L.tvz = pzPlan(L.W, L.res, PICR, picUp(), null);
          } catch (_) {
            L.tvz = null;
          }
        }
        return L.tvz;
      })(),
      npk = Z ? new Set(Z.list.map(x => x.pack)).size : 0 /* 5.6.2: แบบภาพที่ 2 */,
      osum = [
        two
          ? rs === '1'
            ? 'รอบ 1–15'
            : rs === 'both'
              ? 'ทั้ง 2 รอบ'
              : 'รอบ ' + r2 + ' (รอบนี้)'
          : 'รอบ 1–15',
        up ? 'หนังที่ขึ้นถึงวันที่ ' + up : 'ทุกเรื่องในรอบ',
        PZM === 'fd' ? 'ชื่อจอตามโฟลเดอร์ที่มีอยู่' : 'ชื่อจอตามใบเช็ค',
      ].join(' • ');
    b = `<div class="b5cks"><h3>${IC.layers}รายการใบเช็คที่ใช้</h3><ul>${L.res
      .slice(0, 6)
      .map(
        r => `<li><span title="${esc(r.name)}">${esc(r.name)}</span><b>${(r.fold || []).length} จอ</b></li>`,
      )
      .join('')}${L.res.length > 6 ? `<li class="b5cksm">… และอีก ${L.res.length - 6} ไฟล์</li>` : ''}</ul>
 <p class="b5ckss">${IC.folder}<span>${Z && Z.n ? `<span>จะสร้าง <b>${Z.n.toLocaleString()}</b> โฟลเดอร์ ใน ${npk} แพค</span><small>รอบ ${esc(rn)}</small>` : `<span>ยังไม่มีโฟลเดอร์ที่ต้องสร้าง</span><small>รอบ ${esc(rn)}</small>`}</span></p></div>
 <div class="b5pgo"><span class="b5bigw">${FSA ? `<button class="btn primary b5bigb" data-a="picscan">${IC.folder}เลือกโฟลเดอร์แล้วสร้าง</button>` : `<button class="btn primary b5bigb" data-a="piczip">${IC.dl}ดาวน์โหลดโครงโฟลเดอร์ (.zip)</button>`}</span>
 <p class="b5pgn">${FSA ? 'เลือกโฟลเดอร์แยกรูป (Gallary) ระบบสร้างเฉพาะที่ยังไม่มี และให้ดูรายการก่อนกดสร้างจริง • ไม่ลบ ไม่ย้ายของเดิม' : 'ใช้ได้ทุกเบราว์เซอร์ เปิด .zip แล้วคัดลอกโฟลเดอร์ Pic @ ไปวางในโฟลเดอร์ Gallary'}</p>${FSA ? `<button class="btn secondary" data-a="piczip">${IC.dl}ดาวน์โหลดเป็น .zip แทน</button>` : ''}</div>
 <details class="b5opt"${PICOPT ? ' open' : ''}><summary>${IC.tvChv}ตัวเลือกเพิ่มเติม<small>${osum}</small></summary><div class="b5optb">${sel}${usel}${pzOpt()}<p class="hint"><b>ดาวน์โหลดเป็น .zip</b> (ไม่ต้องเลือกโฟลเดอร์): ระบบทำโฟลเดอร์ว่าง<b>แบบ Gallary: Pic @ แพค → ${esc(rndName(D.getUTCFullYear(), D.getUTCMonth(), two ? 2 : 1, null))} → จอ</b> (ชื่อจอ${PZM === 'fd' ? 'ตามโฟลเดอร์ที่มีอยู่ จอที่ยังไม่มีใช้ชื่อจากใบเช็ค' : 'จากใบเช็คของแต่ละคน'}) → ${dsc} • เปิดไฟล์ .zip แล้วคัดลอกโฟลเดอร์ Pic @ ไปวางในโฟลเดอร์ Gallary โฟลเดอร์ที่มีอยู่แล้วจะรวมกัน รูปเดิมไม่หาย</p><p class="hint">${FSA ? '<b>หรือเลือกโฟลเดอร์แยกรูป</b> ให้ระบบสร้างเฉพาะที่ยังไม่มีลงในโฟลเดอร์นั้นเลย (จอที่ยังไม่มีโฟลเดอร์ ระบบตั้งชื่อจากใบเช็ค) • ถ้ารอบนี้เริ่มแบบเดิมไว้แล้ว (จอ → เดือน → รอบ) สร้างต่อแบบเดิมจนจบรอบ • ไม่ลบ ไม่ย้าย ไม่เปลี่ยนชื่อโฟลเดอร์หรือรูปที่มีอยู่ ดูรายการก่อนกดสร้าง' : 'การเลือกโฟลเดอร์ให้ระบบสร้างเองใช้ได้ใน Chrome / Edge บนคอมพิวเตอร์'}</p></div></details>${vPz(L)}`;
  } else {
    const W = P.plan.filter(x => x.need.length || x.mk.length),
      nm = x => esc(x.label),
      nW = new Set(W.map(x => x.bk + '|' + x.label)).size,
      lay = P.lay || { A: 0, B: 0 },
      mkT = x =>
        x.mk
          .map(([k, n]) =>
            k === 'rnd'
              ? ` • โฟลเดอร์รอบ ${esc(n)}`
              : k === 'scr'
                ? ' • โฟลเดอร์จอในรอบนี้'
                : ` • โฟลเดอร์เดือน ${esc(n)}`,
          )
          .join(''),
      tg = (P.rounds || []).length > 1 || (P.rounds || [P.rndN])[0] !== P.rndN,
      rt = x => (tg ? `<span class="rtag">รอบ ${esc(x.r)}</span>` : '');
    b = `${p.made ? (p.made.bad.length ? alertHTML('er', `สร้างแล้ว ${p.made.n.toLocaleString()} โฟลเดอร์ สร้างไม่ได้ ${p.made.bad.length} โฟลเดอร์`, `${picMadeTxt(p.made)}<p>${esc(p.made.bad.slice(0, 8).join(', '))}${p.made.bad.length > 8 ? ' …' : ''}</p>`) : alertHTML('ok', `สร้างแล้ว ${p.made.n.toLocaleString()} โฟลเดอร์`, `${picMadeTxt(p.made)}<p>เปิดโฟลเดอร์แยกรูปดูได้เลย ถ้ามีหนังเพิ่มวันพรุ่งนี้ เติมใบเช็คแล้วกดตรวจอีกครั้ง ระบบจะสร้างเฉพาะเรื่องที่ยังไม่มี</p>`)) : ''}
 ${sel}${usel}<p class="hint">โฟลเดอร์ “${esc(P.dir)}” • พบโฟลเดอร์จอ ${P.scr != null ? P.scr : P.plan.length} จอ${P.n ? ` • จะสร้าง ${P.n.toLocaleString()} โฟลเดอร์ใน ${nW} จอ` : ' • ครบแล้ว ไม่มีโฟลเดอร์ที่ต้องสร้าง'}${P.have ? ` • มีอยู่แล้ว ${P.have.toLocaleString()} โฟลเดอร์` : ''}${P.miss.length ? ` • หาจอไม่เจอ ${P.miss.length} จอ` : ''}</p>
 ${lay.A || lay.B ? `<p class="hint piclay">${lay.B ? `<b>แบบ Gallary</b> (แพค → รอบ → จอ → หนัง) ${lay.B} จอ` : ''}${lay.A && lay.B ? ' • ' : ''}${lay.A ? `<b>แบบเดิม</b> (จอ → เดือน → รอบ → หนัง) ${lay.A} จอ — รอบนี้เริ่มแบบเดิมไว้แล้ว สร้างต่อแบบเดิมจนจบรอบ รอบหน้าเริ่มแบบ Gallary` : ''}</p>` : ''}
 ${
   W.length
     ? `<details class="picd" open><summary>จะสร้างในจอเหล่านี้ (${nW} จอ)</summary><ul>${W.map(
         x =>
           `<li><b>${nm(x)}</b>${rt(x)}${x.syn ? '<span class="rtag">จอใหม่ • ชื่อจากใบเช็ค</span>' : ''} ${x.need.length ? x.need.length + ' โฟลเดอร์' : ''}${mkT(x)}<small class="pth">${esc(x.disp)}</small><small>${esc(
             x.need
               .slice(0, 6)
               .map(q => q[1])
               .join(', '),
           )}${x.need.length > 6 ? ' …' : ''}</small></li>`,
       ).join('')}</ul></details>`
     : ''
 }
 ${P.miss.length ? `<details class="picd"><summary>สร้างให้ไม่ได้ ${P.miss.length} จอ (ยังไม่มีโฟลเดอร์ของจอนี้ และไม่รู้ว่าอยู่แพคไหน / ไม่มีโฟลเดอร์แพคนั้นในโฟลเดอร์ที่เลือก — สร้างโฟลเดอร์จอเอง แล้วกดตรวจอีกครั้ง)</summary><ul>${P.miss.map(x => `<li><b>${esc(x.id)}</b><small>${esc(x.f)} • ชีต ${esc(x.sn)}</small></li>`).join('')}</ul></details>` : ''}
 ${P.closed.length ? `<p class="hint">จอปิดถาวร ข้าม: ${esc(P.closed.map(x => x.id).join(', '))}</p>` : ''}
 <div class="picb">${P.n ? `<button class="btn primary" data-a="picmake"${p.busy ? ' disabled' : ''}>${p.busy ? 'กำลังตรวจตามตัวเลือกใหม่ …' : `สร้าง ${P.n.toLocaleString()} โฟลเดอร์`}</button>` : ''}<button class="btn secondary" data-a="picscan" data-k="again">ตรวจอีกครั้ง</button><button class="linkb" data-a="picscan" data-k="pick">เลือกโฟลเดอร์อื่น</button><button class="linkb" data-a="piczip">ดาวน์โหลดเป็น .zip แทน</button></div>${vPz(L)}`;
  }
  const srcL =
    L.bad && L.bad.length ? `<p class="hint">อ่านไม่ได้ / ไม่พบจอ: ${esc(L.bad.join(', '))}</p>` : '';
  return `<section class="pic${P ? '' : ' b5pic'}" data-tour="tpic">${P ? `<h3>${IC.folder}สร้างโฟลเดอร์แยกรูป รอบ ${rn}</h3>` : ''}${srcL}${b}</section>`;
};
let SHOT = null; /* ใส่วันที่ถ่าย (3.12): {sig, d = โฟลเดอร์แยกรูป, R = ผลตรวจ, done = ไฟล์ที่ใส่แล้ว} */
const shotFill = () => {
  if (!SHOT || !SHOT.R) return [];
  const M = SHOT.man || {};
  return [
    ...SHOT.R.fill,
    ...SHOT.R.bad
      .filter(x => {
        const v = M[x.scr + '|' + x.f + '|' + x.rnd];
        return v === 'f' ? x.fday > 0 : v;
      })
      .map(x => {
        const v = M[x.scr + '|' + x.f + '|' + x.rnd];
        return { ...x, day: v === 'f' ? x.fday : v, man: v === 'f' ? 2 : 1 };
      }),
  ];
};
const shotSlowH = () =>
  alertHTML(
    'wr',
    'Chrome ยังไม่ส่งโฟลเดอร์ที่เลือกมาให้',
    '<p>ไดรฟ์เครือข่ายบางแห่ง Chrome เปิดแบบเลือกโฟลเดอร์ไม่ได้ กด <b>เลือกแบบอัปโหลดโฟลเดอร์</b> แล้วเลือกโฟลเดอร์เดิม ตอน Chrome ถามให้กด “อัปโหลด” — ระบบอ่านรูปในเครื่องนี้ ไม่ได้ส่งไฟล์ไปไหน</p><p>ระหว่างที่ Chrome ค้าง ปุ่มเลือกไฟล์อื่น (เช่น ช่องลากใบเช็ค) จะกดไม่ขึ้น — ถ้าเป็นแบบนั้น กด <b>F5</b> โหลดหน้าใหม่ก่อน</p><p class="hint">แบบอัปโหลด Chrome ต้องนับไฟล์ทุกไฟล์ก่อน เลือกโฟลเดอร์ให้เล็ก เช่น โฟลเดอร์รอบ (11 Nov 2026 16-30) ใน Pic @ Digital MRT • โฟลเดอร์ที่ไม่มีรูปจะไม่เห็น</p>',
  );
const vShot = () => {
  if (!TC.length) return '';
  if (SHOT && SHOT.sig !== ckSig()) SHOT = null;
  const R = SHOT && SHOT.R,
    D = SHOT && SHOT.done,
    FL = shotFill(),
    NF = FL.length,
    NS = R && R.sty ? R.sty.length : 0,
    M = (SHOT && SHOT.man) || {};
  const lst = (A, fx, open) => {
    const by = new Map();
    for (const x of A) {
      const k = x.scr + '|' + x.f;
      if (!by.has(k)) by.set(k, []);
      by.get(k).push(x);
    }
    return `<ul>${[...by.values()]
      .slice(0, 150)
      .map(
        L =>
          `<li><b>${esc(L[0].scr)}</b> <span class="shm">${esc(L[0].f)}</span> — ${L.length} ช่อง<small>${esc(L.slice(0, 8).map(fx).join(' • '))}${L.length > 8 ? ' …' : ''}</small></li>`,
      )
      .join('')}${by.size > 150 ? `<li>… และอีก ${by.size - 150} จอ</li>` : ''}</ul>`;
  };
  const grp = (t, A, note, fx) =>
    A.length
      ? `<details class="picd"><summary><b>${t}</b> ${A.length} ช่อง</summary>${note ? `<p class="shm">${note}</p>` : ''}${lst(A, fx)}</details>`
      : '';
  let b = '';
  if (!R) {
    const L = PICX && PICX.res && PICX.res.length ? PICX : null,
      ns = L ? L.res.reduce((t, r) => t + (r.fold || []).length, 0) : 0; /* 5.6.2: แบบภาพที่ 2 */
    b = `${
      L
        ? `<div class="b5cks"><h3>${IC.layers}รายการใบเช็คที่ใช้</h3><ul>${L.res
            .slice(0, 6)
            .map(
              r =>
                `<li><span title="${esc(r.name)}">${esc(r.name)}</span><b>${(r.fold || []).length} จอ</b></li>`,
            )
            .join(
              '',
            )}${L.res.length > 6 ? `<li class="b5cksm">… และอีก ${L.res.length - 6} ไฟล์</li>` : ''}</ul><p class="b5ckss">${IC.cam}<span><span>จะตรวจวันที่ถ่ายของ <b>${ns.toLocaleString()}</b> จอ</span><small>ดูรูปในโฟลเดอร์แยกรูปของแต่ละจอ</small></span></p></div>`
        : ''
    }
 <div class="b5pgo"><span class="b5bigw"><button class="btn primary b5bigb" data-a="shotscan">${IC.folder}เลือกโฟลเดอร์แยกรูปแล้วตรวจ</button></span><p class="b5pgn">ระบบอ่านวันที่ถ่ายจากไฟล์รูป แล้วให้ดูรายการก่อนใส่ลงใบเช็ค • ไม่แก้รูปหรือโฟลเดอร์</p><button class="btn secondary" data-a="shotup">${IC.up}เลือกแบบอัปโหลดโฟลเดอร์</button></div>${SHOTSLOW ? shotSlowH() : ''}
 <details class="b5opt"${PICOPT ? ' open' : ''}><summary>${IC.tvChv}ดูคำอธิบาย<small>ระบบใส่อะไร ไม่ใส่อะไร และเมื่อไหร่ใช้แบบอัปโหลดโฟลเดอร์</small></summary><div class="b5optb"><p class="hint">ระบบดูรูปในโฟลเดอร์แยกรูปของแต่ละจอ (เดือน → รอบ → ชื่อหนัง) แล้วใส่วันที่ถ่ายจากไฟล์รูปลงช่องหลังชื่อหนังที่ยังว่าง <b>ช่องที่มีเลขอยู่แล้วไม่เปลี่ยนเลข</b> (ถ้ายังไม่ใช่พื้นดำตัวเลขขาว ระบบแก้สีให้) และบอกเรื่องที่น่าจะลืมใส่หรือใส่ผิด ก่อนใส่จะให้ดูก่อน ระบบไม่แก้รูปหรือโฟลเดอร์</p><p class="hint">ใช้ “เลือกแบบอัปโหลดโฟลเดอร์” เมื่อเลือกโฟลเดอร์บนไดรฟ์เครือข่าย (เช่น N:) แล้วไม่มีอะไรเกิดขึ้น</p></div></details>`;
  } else {
    const nr = new Set(FL.map(x => x.scr + '|' + x.f)).size,
      n1 = R.none.filter(x => x.rnd === '1-15').length,
      n2 = R.none.length - n1;
    const bg = new Map();
    for (const x of R.bad) {
      const k = x.scr + '|' + x.f + '|' + x.rnd;
      if (!bg.has(k)) bg.set(k, []);
      bg.get(k).push(x);
    }
    const badH = R.bad.length
      ? `<details class="picd" ${Object.keys(M).length ? 'open' : ''}><summary><b>มีรูป แต่ใส่วันที่ให้ไม่ได้</b> ${R.bad.length} ช่อง — เลือกวันที่ถ่ายเองได้</summary><p class="shm">เช่น รูปที่ส่งต่อทาง LINE (วันที่ถ่ายหายไป) หรือวันที่ในกล้องผิด เลือกวันที่ถ่ายของจอนั้น แล้วระบบใส่ให้ทุกเรื่องในรายการของจอนั้น • ถ่ายหลายวัน (เช่น บางเรื่องรูปวันที่ 3 บางเรื่องวันที่ 11) เลือก “ตามวันที่ของไฟล์รูป” ระบบใส่วันที่ของไฟล์รูปของแต่ละเรื่อง (เรื่องที่มีรูปหลายวัน ใช้วันล่าสุด)</p><ul>${[
          ...bg,
        ]
          .slice(0, 150)
          .map(([k, L]) => {
            const q = L[0],
              a = q.rnd === '1-15' ? 1 : 16,
              z = q.rnd === '1-15' ? q.ld || 31 : +q.rnd.split('-')[1];
            return `<li><b>${esc(q.scr)}</b> <span class="shm">${esc(q.f)} • รอบ ${esc(q.rnd)}</span> — ${L.length} ช่อง <label class="picr" style="display:inline-flex;margin-left:6px"><span>วันที่ถ่าย</span><select data-shotman="${esc(k)}" aria-label="วันที่ถ่ายของ ${esc(q.scr)} รอบ ${esc(q.rnd)}"><option value="">— เลือก —</option>${(() => {
              const fd = [...new Set(L.map(x => x.fday).filter(Boolean))].sort((p, q) => p - q);
              return fd.length
                ? `<option value="f" ${M[k] === 'f' ? 'selected' : ''}>ตามวันที่ของไฟล์รูป (${fd.join(' / ')})</option>`
                : '';
            })()}${Array.from({ length: z - a + 1 }, (_, i) => a + i)
              .map(d => `<option value="${d}" ${M[k] === d ? 'selected' : ''}>${d}</option>`)
              .join('')}</select></label><small>${esc(
              L.slice(0, 6)
                .map(x => x.nm + ': ' + x.why)
                .join(' • '),
            )}${L.length > 6 ? ' …' : ''}</small></li>`;
          })
          .join('')}</ul></details>`
      : '';
    b = `${D ? (D.bad ? alertHTML('er', 'บันทึกไม่ได้', `<p>${esc(D.bad)}</p>`) : alertHTML('ok', `${D.n && D.ns ? `ใส่วันที่ถ่ายแล้ว ${D.n.toLocaleString()} ช่อง • แก้สี ${D.ns.toLocaleString()} ช่อง` : D.n || !D.ns ? `ใส่วันที่ถ่ายแล้ว ${D.n.toLocaleString()} ช่อง` : `แก้สีช่องวันที่ถ่ายแล้ว ${D.ns.toLocaleString()} ช่อง`} ใน ${D.files.length} ไฟล์`, `<p>${TCS === 'c' ? 'ใบเช็คในหน้าเติมใบเช็คเป็นฉบับที่ใส่แล้วด้วย (ถ้ากดเติมต่อ ระบบใช้ฉบับนี้)' : TCS === 'last' ? 'ผลการเติม เป็นฉบับที่ใส่แล้วด้วย' : 'ใบเช็คชุดนี้เป็นฉบับที่ใส่แล้ว'} ${D.saved && D.sv ? `<b>บันทึกลงโฟลเดอร์ “${esc(D.sv.dir)}” แล้ว</b> (ทับ ${D.sv.ok - D.sv.neu} ไฟล์${D.sv.neu ? ` • ไฟล์ใหม่ ${D.sv.neu} ไฟล์ เพราะโฟลเดอร์นี้ไม่มีไฟล์ชื่อเดียวกัน` : ''}) — ไฟล์ก่อนใส่อยู่ในโฟลเดอร์ สำรองก่อนใส่วันที่ถ่าย/${esc(D.sv.day)}` : 'ดาวน์โหลด หรือบันทึกลงโฟลเดอร์ใบเช็คด้านล่าง'}</p>`)) : ''}
 ${D && !D.saved && (D.pkf || D.pk) ? alertHTML('wr', 'ยังบันทึกลงโฟลเดอร์ไม่ได้ — ลองบันทึกแบบ 2 ขั้น', `<p>ใบเช็คที่ใส่วันที่แล้วยังอยู่ครบ <b>1</b> กดเลือกโฟลเดอร์ใบเช็ค (เช่น 16-31) • <b>2</b> กดอนุญาตให้บันทึก — ถ้า Chrome ถาม ให้กดอนุญาตทั้ง 2 ครั้ง</p>` + `<div class="picb"><button class="btn secondary" data-a="shotpk1">${IC.folder}1. ${D.pk ? 'เลือกโฟลเดอร์ใหม่…' : 'เลือกโฟลเดอร์ใบเช็ค…'}</button><button class="btn ${D.pk ? 'primary' : 'secondary'}" data-a="shotpk2" ${D.pk ? '' : 'disabled'}>2. อนุญาตให้บันทึก${D.pk ? ` ในโฟลเดอร์ “${esc(D.pk.d.name)}”` : ''}</button></div>` + `<p>ถ้ายังไม่ได้ กด <b>ดาวน์โหลดใบเช็คที่ใส่แล้ว (.zip)</b> แล้วแตกไฟล์ไปวางทับในโฟลเดอร์ใบเช็ค (คัดลอกไฟล์เดิมเก็บไว้ก่อน)</p>${D.pkf ? `<p class="hint">รายละเอียด (ส่งภาพนี้ให้ผู้ดูแลได้): ${esc(D.pkf)}</p>` : ''}`) : ''}
 <p class="hint">โฟลเดอร์ “${esc(R.dir)}” • ตรวจ ${R.cells.toLocaleString()} ช่อง${R.read.length ? ` • เปิดไม่ได้: ${esc(R.read.join(', '))}` : ''}</p>
 ${D ? '' : NF ? `<details class="picd" open><summary><b>จะใส่วันที่ถ่าย ${NF.toLocaleString()} ช่อง</b> ใน ${nr} จอ</summary>${lst(FL, x => x.nm + ' = ' + x.day + (x.man === 2 ? ' (วันที่ของไฟล์รูป)' : x.man ? ' (เลือกเอง)' : x.src ? ' (รูปในโฟลเดอร์ ' + x.src + ')' : ''))}</details>` : '<p class="hint">ไม่มีช่องว่างที่มีรูปให้ใส่วันที่</p>'}${D || !NS ? '' : `<p class="hint">ช่องวันที่ถ่ายที่ใส่ไว้แล้ว <b>${NS.toLocaleString()} ช่อง</b> ยังไม่ใช่พื้นดำตัวเลขขาว — กดปุ่มด้านล่าง ระบบแก้สีให้ (เลขเหมือนเดิม)</p>`}
 <div class="shg">${grp('มีเลขในใบเช็ค แต่ไม่พบรูปในโฟลเดอร์', R.has, 'อาจลืมคัดลอกรูป หรือชื่อโฟลเดอร์ไม่ตรงกับชื่อหนัง', x => x.nm + ' (' + x.v + ')')}
 ${grp('เลขในใบเช็คไม่ตรงกับวันที่ในรูป', R.diff, 'ระบบไม่ได้แก้ ตรวจว่าเลขไหนถูก', x => x.nm + ': ใบเช็ค ' + x.v + ' / รูป ' + x.day)}
 ${badH}
 ${grp('ยังไม่มีรูป (ช่องยังว่าง)', R.none, `รอบ 1–15: ${n1} ช่อง • รอบ 16–สิ้นเดือน: ${n2} ช่อง`, x => x.nm + (x.nornd ? ' (ยังไม่มีโฟลเดอร์รอบ ' + x.rnd + ')' : x.nofold ? ' (ไม่มีโฟลเดอร์)' : ''))}
 ${R.miss.length ? `<details class="picd"><summary><b>หาโฟลเดอร์จอไม่เจอ</b> ${R.miss.length} จอ</summary><ul>${R.miss.map(x => `<li><b>${esc(x.id)}</b><small>${esc(x.f)} • ชีต ${esc(x.sn)}</small></li>`).join('')}</ul></details>` : ''}</div>
 ${D && !D.bad ? `<div class="tsb"><button class="btn primary" data-a="toolv" data-k="ph">ไปขั้นที่ 4 ส่งเข้าหน้ามือถือ</button></div>` : ''}<div class="picb">${D ? `<button class="btn secondary" data-a="shotdl">ดาวน์โหลดใบเช็คที่ใส่แล้ว (.zip)</button>${D.saved ? '' : CKDIR ? `<button class="btn secondary" data-a="shotsave">${IC.folder}บันทึกทับในโฟลเดอร์ “${esc(CKDIR.name)}”</button>` : `<button class="btn secondary" data-a="shotsave" data-k="pick">${IC.folder}บันทึกลงโฟลเดอร์ใบเช็ค…</button>`}${D.saved || CKDIR ? `<button class="linkb" data-a="shotsave" data-k="pick">${D.saved ? 'บันทึกไปโฟลเดอร์อื่นด้วย…' : 'บันทึกลงโฟลเดอร์อื่น…'}</button>` : ''}` : NF || NS ? `<button class="btn primary" data-a="shotapply">${NF && NS ? `ใส่วันที่ถ่าย ${NF.toLocaleString()} ช่อง + แก้สี ${NS.toLocaleString()} ช่อง` : NF ? `ใส่วันที่ถ่าย ${NF.toLocaleString()} ช่องลงใบเช็ค` : `แก้สีช่องวันที่ถ่าย ${NS.toLocaleString()} ช่อง`}</button>` : ''}<button class="btn secondary" data-a="shotscan" data-k="again">ตรวจอีกครั้ง</button><button class="linkb" data-a="shotscan" data-k="pick">เลือกโฟลเดอร์อื่น</button><button class="linkb" data-a="shotup">เลือกแบบอัปโหลดโฟลเดอร์</button></div>${SHOTSLOW ? shotSlowH() : ''}`;
  }
  return `<section class="pic${R ? '' : ' b5pic'}" data-tour="tshot">${R ? `<h3>${IC.folder}ใส่วันที่ถ่ายจากโฟลเดอร์แยกรูป</h3>` : ''}${b}</section>`;
};
const vPicCk = () => {
  if (!TC.length) return '';
  if (PICX && PICX.sig !== ckSig()) PICX = null;
  if (PICX && PICX.res.some(r => r.fold.length)) return vPic();
  return `<section class="pic" data-tour="tpic"><h3>${IC.folder}สร้างโฟลเดอร์แยกรูปจากใบเช็คนี้</h3><p class="hint">ไม่ต้องใส่ Playlist — ระบบอ่านรายชื่อหนังที่อยู่ในใบเช็คที่ใส่ไว้ (ใบที่เติมแล้ว • ใบเปล่าสร้างได้เฉพาะโฟลเดอร์จอ) แล้วสร้างโฟลเดอร์ที่ยังไม่มีในโฟลเดอร์แยกรูป เลือกรอบและวันที่ได้หลังอ่าน ระบบไม่แก้ใบเช็ค</p>${PICX ? alertHTML('wr', 'ไม่พบรายชื่อหนังในใบเช็คที่ใส่', `<p>${esc(PICX.bad.join(', ') || 'ตรวจว่าเป็นใบเช็ครูปที่มีแถบวันที่และรายชื่อหนัง')}</p>`) : ''}<div><button class="btn secondary" data-a="picck">${IC.folder}อ่านรายชื่อหนังจากใบเช็ค</button></div></section>`;
};
const cHl = (a, b) => {
  const B = new Set(String(b).split(/\s+/));
  return String(a)
    .split(/(\s+)/)
    .map(t => (!t.trim() || B.has(t) ? esc(t) : `<mark>${esc(t)}</mark>`))
    .join('');
}; /* คำที่ไม่มีในอีกชื่อ = ส่วนที่ต่าง */
const vCmp = () => {
  const L = PICX;
  if (!L || !L.res.some(r => (r.fold || []).some(b => CPN[b.media])))
    return L
      ? `<section class="pic cmp" data-tour="tcmp"><h3>${IC.folder}ตรวจโฟลเดอร์เทียบจอ Plan B TV BKK</h3><p class="hint">${L.res.length ? 'ไม่มีจอ Plan B TV (40 / 80 / CITY / Spare) ในใบเช็คชุดนี้' : 'อ่านจอจากใบเช็คที่เลือกไม่ได้'}${(L.bad || []).length ? ` • อ่านไม่ได้ ${L.bad.length} ไฟล์: ${L.bad.map(esc).join(', ')}` : ''}</p></section>`
      : '';
  const c = L.cmp,
    R = c && c.R;
  let b = '';
  const btn = `<div class="picb"><button class="btn secondary" data-a="cmpscan" data-k="again">ตรวจอีกครั้ง</button>${R && !R.err ? '<button class="btn quiet" data-a="cmpcopy">คัดลอกผลตรวจ</button>' : ''}<button class="linkb" data-a="cmpscan" data-k="pick">เลือกโฟลเดอร์อื่น</button></div>`;
  if (!FSA) b = '<p class="hint">ปุ่มนี้ใช้ได้ใน Chrome / Edge บนคอมพิวเตอร์</p>';
  else if (!R)
    b = `<p class="hint">ตรวจว่าจอในใบเช็คอยู่ในโฟลเดอร์แพคที่ถูกต้องไหม เช่น จอในชีต 80 RED ต้องมีโฟลเดอร์อยู่ใน Plan B TV 80 RED • ระบบดูอย่างเดียว ไม่ย้ายหรือแก้อะไรในเครื่อง</p><div><button class="btn secondary" data-a="cmpscan">${IC.folder}เลือกโฟลเดอร์เทียบจอแล้วตรวจ</button></div><p class="hint">ครั้งแรกให้เลือกโฟลเดอร์ “เทียบจอ Plan B TV BKK” (ที่มีโฟลเดอร์รอบ เช่น 10 Oct 16-31 อยู่ข้างใน) ครั้งต่อไประบบจำไว้</p>`;
  else if (R.err)
    b =
      alertHTML(
        'wr',
        `ไม่พบโฟลเดอร์รอบในโฟลเดอร์ “${esc(R.dir)}”`,
        `<p>เลือกโฟลเดอร์ที่มีโฟลเดอร์รอบ เช่น “${esc(R.want)}” อยู่ข้างใน (หรือเลือกโฟลเดอร์รอบนั้นเลย)</p>`,
      ) + btn;
  else {
    const li = x =>
        `<li><b>${esc(x.nm)}</b><span class="do">${esc(x.act)}</span>${x.pair ? `<small>${x.pair.map(([f, n], i) => 'ใน “' + esc(f) + '”: ' + cHl(n, x.pair[1 - i][1])).join('<br>')}</small>` : x.now ? `<small>${esc(x.now).replace(/\n/g, '<br>')}</small>` : ''}</li>`,
      grp = ([g, lb, ds]) => {
        const I = R.iss.filter(x => x.g === g);
        return I.length
          ? `<div class="cmpg g-${g}"><h4>${lb}<span>${I.length}</span></h4><p class="hint">${ds}</p><ol class="cmpl">${I.map(li).join('')}</ol></div>`
          : '';
      },
      OT = R.oth || [];
    b = `${R.prev ? alertHTML('wr', `ยังไม่มีโฟลเดอร์รอบ ${esc(R.want)}`, `<p>ระบบตรวจโฟลเดอร์รอบล่าสุด “${esc(R.rdn)}” แทน รายการด้านล่างคือสิ่งที่ต้องแก้ตอนทำโฟลเดอร์รอบใหม่</p>`) : ''}
 ${R.n ? alertHTML('wr', `ต้องแก้ ${R.n.toLocaleString()} เรื่อง`, `<p>รอบ “${esc(R.rdn)}” • ตรวจจอในใบเช็ค ${R.nk} จอ ถูกต้อง ${R.okK} จอ</p>`) : alertHTML('ok', 'ถูกต้องทั้งหมด', `<p>รอบ “${esc(R.rdn)}” • จอในใบเช็ค ${R.nk} จออยู่ในโฟลเดอร์แพคที่ถูกต้อง</p>`)}
 ${DB.length ? '' : '<p class="hint">ยังไม่ได้ใส่ Playlist ของวันนี้ (ขั้นที่ 1) — เรื่องที่ต้องใช้ Playlist ตัดสินว่าใบเช็คหรือโฟลเดอร์เป็นฝั่งที่ผิด จะขึ้นเป็น “ให้ตรวจเอง”</p>'}${R.G.map(grp).join('')}
 ${OT.length ? `<details class="picd cmpo"><summary>จออื่นที่ไม่อยู่ในใบเช็คที่เติม ${OT.length} รายการ (ไม่นับรวม)</summary><p class="hint">ระบบเจอตอนเทียบโฟลเดอร์ในเครื่อง เช่น ชื่อใน Plan B TV 240 ไม่ตรง หรือจอเดียวกันมีโฟลเดอร์ 2 แพค ไม่ใช่จอในใบเช็คที่เติม ดูไว้เผื่อแก้</p><ol class="cmpl g-oth">${OT.map(li).join('')}</ol></details>` : ''}
 <details class="picd"><summary>ดูจำนวนแต่ละแพค</summary><div class="cmpw"><table class="cmpt"><thead><tr><th>โฟลเดอร์แพค</th><th>โฟลเดอร์ในเครื่อง</th><th>จอในใบเช็ค</th><th>ถูกต้อง</th><th>ต้องแก้</th></tr></thead><tbody>${R.rows.map(r => `<tr><td>${esc(r.n)}</td><td>${r.nf}</td><td>${r.nk == null ? '–' : r.nk}</td><td>${r.ok == null ? '–' : r.ok}</td><td class="${r.bad ? 'bad' : ''}">${r.bad}</td></tr>`).join('')}</tbody></table></div></details>
 <p class="hint">ระบบดูอย่างเดียว ไม่ได้ย้ายหรือแก้อะไรในเครื่อง • ตรวจเฉพาะจอที่มีในใบเช็คที่เติม • แก้แล้วกด “ตรวจอีกครั้ง”${R.other.length ? ` • โฟลเดอร์อื่นในโฟลเดอร์รอบ (ข้าม): ${esc(R.other.join(', '))}` : ''}</p>${btn}`;
  }
  return `<section class="pic cmp" data-tour="tcmp"><h3>${IC.folder}ตรวจโฟลเดอร์เทียบจอ Plan B TV BKK</h3>${b}</section>`;
};
/* ===== หน้า "งานโฟลเดอร์และรูป" (3.13) — เครื่องมือ 3 อย่างย้ายมาจากขั้นที่ 3 / 4 การทำงานของแต่ละเครื่องมือเหมือนเดิม ===== */
const tcKey = k => (k === 'last' ? last : k === 'c' ? sigOf(C) : null);
const tcFrom = k =>
  k === 'last' && last
    ? last.res
        .filter(r => r.blob)
        .map(r => ({
          name: r.name,
          buf: r.blob.buffer.slice(r.blob.byteOffset, r.blob.byteOffset + r.blob.byteLength),
        }))
    : k === 'c'
      ? C.map(f => ({ name: f.name, buf: f.buf }))
      : [];
const tcMark = (k, n) => {
  TCS = k;
  TCK = tcKey(k);
  TCL = last;
  TCN = n || '';
};
const tcSet = k => {
  TC = tcFrom(k);
  tcMark(TC.length ? k : '');
  SHOT = null;
};
const tcBusy = () => !!(SHOT && SHOT.done && !SHOT.done.saved);
const tcOk = () =>
  !tcBusy() ||
  confirm(
    'ใส่วันที่ถ่ายไว้แล้วแต่ยังไม่ได้บันทึกลงโฟลเดอร์ เปลี่ยนชุดใบเช็คเลยไหม?\n(ดาวน์โหลดไว้แล้ว หรือไม่ต้องการแล้ว กด OK)',
  );
/* ชุดที่ควรใช้ตอนเปิดหน้านี้: ยังไม่มี → ใบที่เพิ่งเติม (ถ้ามี) ไม่งั้นใบในขั้นที่ 3 • เติมใหม่หลังเลือกชุด → ใบที่เพิ่งเติม • ใบในขั้นที่ 3 เปลี่ยน → ตามไป (ถ้ามีงานใส่วันที่ถ่ายที่ยังไม่บันทึก ไม่เปลี่ยนเอง) */
const tcWant = () =>
  !TC.length
    ? last
      ? 'last'
      : C.length
        ? 'c'
        : ''
    : tcBusy()
      ? ''
      : last && last !== TCL
        ? 'last'
        : TCS === 'c' && C.length && TCK !== sigOf(C)
          ? 'c'
          : '';
async function tcRead(keepCmp) {
  if (!TC.length) {
    PICX = null;
    return;
  }
  const keep = (PICX && PICX.pic && PICX.pic.d) || PICD,
    oc = keepCmp && PICX ? PICX.cmp : null;
  let res = [],
    bad = [],
    W;
  if (TCS === 'last' && last && TCK === last) {
    for (const r of last.res) if (r.blob && r.fold && r.fold.length) res.push({ name: r.name, fold: r.fold });
    W = last.W;
  } else {
    let mx = 0,
      i = 0;
    for (const f of TC) {
      i++;
      note = `กำลังอ่านใบเช็ค ${i} / ${TC.length} …`;
      view();
      await new Promise(r => setTimeout(r, 20));
      try {
        const x = await chkFold(f);
        if (x.fold.length) {
          res.push({ name: f.name, fold: x.fold });
          if (x.mx > mx) mx = x.mx;
        } else bad.push(f.name);
      } catch (_) {
        bad.push(f.name);
      }
    }
    const D = mx ? new Date(mx) : new Date(Date.now() + 7 * 36e5);
    W = Date.UTC(D.getUTCFullYear(), D.getUTCMonth(), D.getUTCDate());
    const m0 = Date.UTC(D.getUTCFullYear(), D.getUTCMonth(), 1);
    for (const r of res) {
      for (const b of r.fold) if (b.blank) for (const it of b.items) if (it[1] == null) it[1] = m0;
      r.blank = r.fold.every(b => b.blank);
    }
  } /* 5.5.29: ใบเปล่า → แถว # ใช้ได้ทุกรอบ • r.blank = ทั้งไฟล์ยังไม่มีรายการหนัง */
  PICX = { W, res, bad, n: res.length, sig: ckSig(), pic: null, cmp: oc };
  if (keep && res.length) {
    try {
      PICX.pic = { d: keep, P: await picPlan(keep, W, res, PICR, picUp()), made: null };
    } catch (_) {
      PICX.pic = null;
    }
  }
  note =
    res.length && res.every(r => r.blank)
      ? `อ่านใบเปล่าแล้ว ${res.reduce((t, r) => t + r.fold.length, 0)} จอ — ยังไม่มีรายชื่อหนัง สร้างได้เฉพาะโฟลเดอร์จอ (รอบ ${rndOf(W)})`
      : res.length
        ? `${TCS === 'last' ? 'ใช้ใบเช็คที่เพิ่งเติม' : 'อ่านใบเช็คแล้ว'} ${res.reduce((t, r) => t + r.fold.length, 0)} จอ (${TCS === 'last' ? 'วันที่ทำงาน' : 'ถึงวันที่'} ${thd(new Date(W))})`
        : 'ไม่พบรายชื่อหนังในใบเช็คที่ใส่';
  if (sdb()) await sdbRun();
}
async function tcAdd(files) {
  const fs = files.filter(f => /\.xls[xm]$/i.test(f.name) && !f.name.startsWith('~$'));
  if (!fs.length) {
    note = 'หน้านี้ใส่ได้เฉพาะใบเช็ครูป (.xlsm / .xlsx)';
    return view();
  }
  if (!tcOk()) return;
  const M = new Map(TC.map(f => [f.name, f]));
  for (const f of fs) M.set(f.name, { name: f.name, buf: await f.arrayBuffer() });
  TC = [...M.values()];
  tcMark('own');
  SHOT = null;
  await tcRead();
  MQN = PICX && PICX.res.length ? 'catchck' : 'warn';
  view();
}
const rndOf = W => {
  const D = new Date(W),
    ld = new Date(Date.UTC(D.getUTCFullYear(), D.getUTCMonth() + 1, 0)).getUTCDate();
  return (D.getUTCDate() >= 16 ? '16–' + ld : '1–15') + ' ' + TH[D.getUTCMonth()];
};
const vSect = () => {
  const t = tab === 'tools';
  return `<button class="sg${t ? '' : ' on'}" data-a="fillsec" ${t ? '' : 'aria-current="page"'}><svg viewBox="0 0 24 24"><rect x="5" y="3.5" width="14" height="17" rx="2"/><path d="M8.5 8.5h7M8.5 12h7M8.5 15.5h4"/></svg><span>เติมใบเช็ครูป</span></button><button class="sg${t ? ' on' : ''}" data-a="tools" ${t ? 'aria-current="page"' : ''}>${IC.folder}<span>งานโฟลเดอร์และรูป</span></button>`;
};
const tlinkHTML = (k, t, p, cls) =>
  `<div class="tlink"${k === 'last' ? ' data-tour="tlink"' : ''}><div><b>${t}</b><p class="hint">${p}</p></div><button class="btn ${cls}" data-a="tools" data-k="${k}">${IC.folder}ไปหน้างานโฟลเดอร์และรูป</button></div>`;
/* ===== 5.5.82: หน้างานโฟลเดอร์และรูปแบบใหม่ — แถบ 3 ขั้น (ใบเช็คที่ใช้ → สร้างโฟลเดอร์แยกรูป → ใส่วันที่ถ่าย) • แผงของเครื่องมือที่เปิด: วิธีทำ + ปุ่มของเครื่องมือ (เหมือนเดิม) + ภาพตัวอย่าง
   • การ์ดเครื่องมืออื่น (ต้นเดือน / ครั้งคราว) • ภาพตัวอย่างใช้ชื่อสมมุติ (A_30s, ST-01) ไม่ใช่ข้อมูลจริง ===== */
IC.tvArr = '<svg viewBox="0 0 24 24"><path d="M4 12h15M14 7l5 5-5 5"/></svg>';
IC.tvChv = '<svg viewBox="0 0 24 24"><path d="M9 6l6 6-6 6"/></svg>';
const TVK = ['src', 'pic', 'shot', 'ph', 'blank', 'sdb', 'cmp', 'clr'];
let TVFAQ = false,
  TVHOW = false,
  PICOPT = false; /* 5.6.2: วิธีทำทีละข้อ พับไว้ */ /* เปิด “ถ้าเจอปัญหา” ค้างไว้ระหว่างวาดหน้าใหม่ */
const tvSt = x =>
  x[1] === '—'
    ? x[3]
    : x[0] === 'ok' && x[1] === '0'
      ? String(x[3]).split(' • ')[0]
      : (x[1] + ' ' + x[2]).trim();
const TVFD =
  '<svg class="tv-fd" viewBox="0 0 26 20" aria-hidden="true"><path fill="#DDA42A" d="M1 3a2 2 0 0 1 2-2h6l2.4 2.6H23a2 2 0 0 1 2 2V17a2 2 0 0 1-2 2H3a2 2 0 0 1-2-2z"/><path fill="#F2BE45" d="M1 7a2 2 0 0 1 2-2h20a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2H3a2 2 0 0 1-2-2z"/></svg>';
const tvTree = rn =>
  `<div class="tv-tree">${[
    [0, 'Pic @ แพค A'],
    [1, rn],
    [2, 'ST-01 จอตัวอย่าง'],
    [3, '#Fast Ads', 'o'],
    [3, 'A_30s', 'n'],
    [3, 'B_15s', 'n'],
    [3, 'C_15s', 'o'],
    [2, 'ST-02 จอตัวอย่าง'],
    [3, 'A_30s', 'n'],
  ]
    .map(
      ([l, t, k]) =>
        `<div class="tv-tr l${l}${k === 'n' ? ' n' : ''}" style="--l:${l}">${TVFD}<span>${esc(t)}</span>${k ? `<em>${k === 'n' ? 'จะสร้าง' : 'มีแล้ว'}</em>` : ''}</div>`,
    )
    .join('')}</div>`;
const tvSheet = () =>
  `<div class="tv-sh"><div class="tv-ph2"><span class="tv-pic"></span><span><small>IMG_2041.jpg</small><b>ถ่ายวันที่ 24</b></span></div><span class="tv-ar">${IC.tvArr}</span><table class="tv-g"><thead><tr><th></th><th>ชื่อหนัง</th><th>วันที่ถ่าย</th><th class="tv-x"></th></tr></thead><tbody>${[
    ['12', 'A_30s', '22', ''],
    ['13', 'B_15s', '24', 'tv-in'],
    ['14', 'C_15s', '24', 'tv-in'],
    ['15', 'D_30s', '', 'tv-wn'],
  ]
    .map(
      ([r, f, d, k]) =>
        `<tr><td class="tv-rn">${r}</td><td class="tv-fm">${f}</td><td class="tv-dc${k ? ' ' + k : ''}">${d}</td><td class="tv-x${k ? ' ' + k : ''}">${k === 'tv-in' ? 'ใส่ให้' : k === 'tv-wn' ? 'ควรดู' : ''}</td></tr>`,
    )
    .join('')}</tbody></table></div>`;
const tvMs = a => `<div class="tv-ms">${a.map(c => `<i class="${c}"></i>`).join('')}</div>`;
const tvMini = (k, z) =>
  `<div class="tv-mini"${z ? ` style="zoom:${z}"` : ''}>${
    k === 'blank'
      ? tvMs(['h', 'f', 'd', 'f', 'd', 'f']) +
        `<span class="tv-ar">${IC.tvArr}</span>` +
        tvMs(['h', 'e', 'e', 'e', 'e', 'e'])
      : k === 'db'
        ? `<div class="tv-mc"><span><i class="tv-dot"></i>ST-01 ตรงกัน</span><span><i class="tv-dot w"></i>ST-07 ขาดในใบเช็ค</span><span><i class="tv-dot w"></i>ST-12 อยู่ใบของคนอื่น</span></div>`
        : k === 'cmp'
          ? `<div class="tv-mc"><b>ใบเช็ค</b><span>${TVFD}แพค 1</span><span>${TVFD}แพค 2</span></div><span class="tv-ar">${IC.tvArr}</span><div class="tv-mc"><b>โฟลเดอร์</b><span>${TVFD}แพค 1</span><span>${TVFD}แพค 3</span></div>`
          : `<div class="tv-mc"><span>${IC.fillI}ใบเช็ค A.xlsm</span><span>${IC.fillI}ใบเช็ค B.xlsm</span><span>${IC.fillI}ใบเช็ค C.xlsm</span></div><span class="tv-ar">${IC.tvArr}</span><div class="tv-mc"><b>อ่านได้</b><span>ST-01 • 6 เรื่อง</span><span>ST-02 • 4 เรื่อง</span><span>รอบ 16–31</span></div>`
  }</div>`;
const TVLG = {
  pic: '<p class="tv-lg"><span><i class="tv-k new"></i>โฟลเดอร์ที่ระบบจะสร้าง</span><span><i class="tv-k old"></i>มีอยู่แล้ว ไม่แตะ</span></p>',
  zip: '<p class="tv-lg"><span><i class="tv-k old"></i>โฟลเดอร์ที่จะอยู่ในไฟล์ .zip</span></p>',
  shotR:
    '<p class="tv-lg"><span><i class="tv-k ring"></i>ระบบจะใส่ให้</span><span><i class="tv-k w"></i>ควรดูก่อน</span></p>',
  shot: '<p class="tv-lg"><span><i class="tv-k cell"></i>มีเลขอยู่แล้ว ไม่เปลี่ยน</span><span><i class="tv-k ring"></i>ระบบใส่ให้</span><span><i class="tv-k w"></i>ควรดูก่อน</span></p>',
};
let TVI = 0,
  TVIMG = null; /* 5.5.83: จอที่แสดงในภาพโครงโฟลเดอร์ (กด “จอถัดไป”) • รูปจริงที่โหลดไว้ */
const tvTreeX = (lv, kids, more, have) =>
  `<div class="tv-tree">${lv.map(([t, k], l) => `<div class="tv-tr l${l}${k === 1 ? ' n' : ''}" style="--l:${l}" title="${esc(t)}">${TVFD}<span>${esc(t)}</span>${k === 1 ? '<em>จะสร้าง</em>' : ''}</div>`).join('')}${kids.map(([t, k]) => `<div class="tv-tr l${lv.length}${k === 1 ? ' n' : k === 2 ? ' z' : ''}" style="--l:${lv.length}" title="${esc(t)}">${TVFD}<span>${esc(t)}</span><em>${k === 1 ? 'จะสร้าง' : k === 2 ? 'ใน .zip' : 'มีแล้ว'}</em></div>`).join('')}${more > 0 ? `<div class="tv-tr more" style="--l:${lv.length}"><span>… และอีก ${more.toLocaleString()} โฟลเดอร์</span></div>` : ''}${have > 0 ? `<div class="tv-tr more" style="--l:${lv.length}"><span>มีอยู่แล้ว ${have.toLocaleString()} โฟลเดอร์ ไม่แตะ</span></div>` : ''}</div>`;
/* ภาพโครงโฟลเดอร์จากข้อมูลจริง: เลือกโฟลเดอร์แล้ว = จอที่ต้องสร้างโฟลเดอร์ (ของจริงในโฟลเดอร์ที่เลือก) • ยังไม่เลือก = โครงในไฟล์ .zip จากใบเช็ค */
function tvPicFig(L) {
  const P = L && L.pic && L.pic.P;
  if (P && P.plan && P.plan.length) {
    const W = P.plan.filter(x => x.need.length || x.mk.length),
      A = W.length ? W : P.plan,
      i = TVI % A.length,
      x = A[i];
    const lv = [
      [P.dir, 0],
      ...String(x.bk || '')
        .split('/')
        .filter(Boolean)
        .map(n => [n, 0]),
      ...x.chain.map(([n, h]) => [n, h ? 0 : 1]),
    ];
    return {
      n: A.length,
      cap: `จอ ${i + 1} จาก ${A.length.toLocaleString()}${W.length ? ' ที่ต้องสร้างโฟลเดอร์' : ''} • <b>${esc(x.label)}</b>`,
      html: tvTreeX(
        lv,
        x.need.slice(0, 6).map(([, f]) => [f, 1]),
        x.need.length - 6,
        x.have,
      ),
      src: 'จากโฟลเดอร์ที่เลือก',
    };
  }
  if (L && L.res && L.res.length) {
    const zk = PICR + '|' + picUp();
    if (L.tvzk !== zk) {
      L.tvzk = zk;
      try {
        L.tvz = pzPlan(L.W, L.res, PICR, picUp(), null);
      } catch (_) {
        L.tvz = null;
      }
    }
    const Z = L.tvz;
    if (Z && Z.list.length) {
      const i = TVI % Z.list.length,
        x = Z.list[i];
      return {
        n: Z.list.length,
        cap: `จอ ${i + 1} จาก ${Z.list.length.toLocaleString()} • <b>${esc(x.path[x.path.length - 1] || x.pack)}</b>`,
        html: tvTreeX(
          [[x.pack, 0], [x.rnd, 0], ...x.path.map(n => [n, 0])],
          x.sub.slice(0, 7).map(n => [n, 2]),
          x.sub.length - 7,
          0,
        ),
        src: 'จากใบเช็คของคุณ',
        zip: true,
      };
    }
  }
  return null;
}
/* รูปจริงของหนังเรื่องที่จะใส่วันที่ — โหลดจากไฟล์ในเครื่องครั้งเดียว (ไม่ส่งไปไหน) */
function tvImg(x) {
  const k = x.f + '|' + x.scr + '|' + x.nm;
  if (TVIMG && TVIMG.k === k) return TVIMG;
  const old = TVIMG,
    o = { k, url: '', name: (x.ph && x.ph.name) || '' };
  TVIMG = o;
  if (old && old.url) URL.revokeObjectURL(old.url);
  if (x.ph && /\.(jpe?g|png|webp)$/i.test(o.name))
    Promise.resolve()
      .then(() => x.ph.getFile())
      .then(f => {
        if (TVIMG !== o) return;
        o.url = URL.createObjectURL(f);
        view();
      })
      .catch(() => {});
  return o;
}
/* ภาพใบเช็คจากผลตรวจวันที่ถ่ายจริง: แถวจริงในใบเช็ค + รูปจริงที่อ่านวันที่ได้ */
function tvShotFig() {
  const R = SHOT && SHOT.R;
  if (!R) return null;
  const F = R.fill || [],
    W = [...R.has.map(x => [x, 'h']), ...R.bad.map(x => [x, 'b']), ...R.none.map(x => [x, 'n'])];
  const row = F.find(x => x.ph) || F[0];
  if (!row && !W.length) return null;
  const b = row || W[0][0],
    same = x => x.f === b.f && x.scr === b.scr,
    w = W.find(([x]) => same(x));
  const rows = [
    ...F.filter(same)
      .slice(0, 3)
      .map(x => [x, 'f']),
    ...(w ? [w] : []),
  ];
  const I = row ? tvImg(row) : null,
    ph = row
      ? `<div class="tv-ph2"><span class="tv-pic real"${I && I.url ? ` style="background-image:url('${I.url}')"` : ''}>${I && I.url ? '' : IC.cam}</span><span><small>${esc((I && I.name) || 'ไฟล์รูป')}</small><b>ถ่ายวันที่ ${row.day}</b><em>${esc(row.nm)}</em></span></div><span class="tv-ar">${IC.tvArr}</span>`
      : '';
  const tr = rows
    .map(([x, k]) => {
      const c = k === 'f' ? ' tv-in' : ' tv-wn',
        nt = k === 'f' ? 'ใส่ให้' : k === 'h' ? 'ไม่พบรูป' : k === 'b' ? 'รูปไม่มีวันที่' : 'ยังไม่มีรูป';
      return `<tr><td class="tv-rn">${esc(x.r)}</td><td class="tv-fm" title="${esc(x.nm)}">${esc(String(x.nm).length > 22 ? String(x.nm).slice(0, 21) + '…' : x.nm)}</td><td class="tv-dc${c}">${k === 'f' ? x.day : k === 'h' ? esc(x.v) : ''}</td><td class="tv-x${c}">${nt}</td></tr>`;
    })
    .join('');
  return {
    cap: `<b>${esc(b.f)}</b> • ชีต ${esc(b.sn)} • ${esc(b.scr)}`,
    html: `<div class="tv-sh">${ph}<table class="tv-g"><thead><tr><th></th><th>ชื่อหนัง</th><th>วันที่ถ่าย</th><th class="tv-x"></th></tr></thead><tbody>${tr}</tbody></table></div>`,
    src: 'จากใบเช็คและรูปจริงของคุณ',
  };
}
const TVHINT = {
  ph: 'ทำหลังใส่วันที่ถ่าย',
  clr: 'เปลี่ยนเมื่อไหร่ก็ได้ กลับเป็นสีเดิมได้',
  blank: 'ทำครั้งเดียวตอนขึ้นเดือนใหม่',
  sdb: 'ใส่ไฟล์ฐานข้อมูลครั้งเดียว ระบบจำไว้',
  cmp: 'ใช้เมื่อมีการย้ายจอระหว่างแพค',
};
function vTools() {
  const n = TC.length,
    L = PICX,
    src =
      TCS === 'last'
        ? 'ใบเช็คที่เพิ่งเติม (ผลการเติมล่าสุด)'
        : TCS === 'c'
          ? 'ใบเช็คที่ใส่ไว้ในขั้นที่ 3'
          : TCS === 'dir'
            ? `ใบเช็คทั้งโฟลเดอร์ “${esc(TCN)}”`
            : 'ไฟล์ที่เพิ่มในหน้านี้',
    info =
      L && L.res.length
        ? ` • ${L.res.reduce((t, r) => t + r.fold.length, 0)} จอ • ${TCS === 'last' ? 'วันที่ทำงาน' : 'ใบล่าสุดถึงวันที่'} ${thd(new Date(L.W))} = รอบ ${rndOf(L.W)}`
        : '',
    qb = [
      last && !(TCS === 'last' && TCK === last)
        ? `<button class="btn quiet" data-a="tcuse" data-k="last">ใช้ใบเช็คที่เพิ่งเติม (${last.res.filter(r => r.blob).length} ไฟล์)</button>`
        : '',
      C.length && !(TCS === 'c' && TCK === sigOf(C))
        ? `<button class="btn quiet" data-a="tcuse" data-k="c">ใช้ใบเช็คจากหน้าเติมใบเช็ค (${C.length} ไฟล์)</button>`
        : '',
    ].join('');
  const srcB = ` ${
    n
      ? `<p class="hint"><b>${src}</b>${info}</p><ul class="tsl">${TC.slice(0, 40)
          .map(f => `<li title="${esc(f.name)}">${esc(f.name)}</li>`)
          .join('')}${n > 40 ? `<li>… และอีก ${n - 40} ไฟล์</li>` : ''}</ul>`
      : `<p class="hint">ใช้ใบเช็คที่เติมแล้ว ไม่ต้องใส่ Playlist — กด “เปิดใบเช็คทั้งโฟลเดอร์” หรือลากไฟล์มาวาง</p>${drop('tc', 'ลากใบเช็ครูปมาวางที่นี่', 'ใบเช็คที่เติมแล้ว (.xlsm หรือ .xlsx) หรือคลิกเพื่อเลือกไฟล์ เลือกหลายไฟล์ได้', '.xlsx,.xlsm', 'drop-tc', true)}`
  }
 <div class="tsb">${FSA ? `<button class="btn secondary" data-a="tcdir">${IC.folder}เปิดใบเช็คทั้งโฟลเดอร์${CKDIR ? ` (ล่าสุด: ${esc(CKDIR.name)})` : ''}</button>` : ''}${n ? `<button class="btn quiet" data-a="pick" data-k="tc">${IC.up}เพิ่มไฟล์</button>` : ''}${qb}${n ? '<button class="linkb" data-a="tcclear">ล้างรายการ</button>' : ''}</div>`;
  const S = tcStat(),
    ok1 = !!(n && L && L.res.length),
    K = n ? (TVK.includes(TOOLV) ? TOOLV : 'pic') : 'src',
    nsc = ok1 ? L.res.reduce((t, r) => t + r.fold.length, 0) : 0,
    s1 = !n
      ? ['mu', '—', '', 'ยังไม่ได้เลือก']
      : [
          ok1 ? 'ok' : 'wr',
          `${n} ไฟล์` + (nsc ? ` • ${nsc} จอ` : ''),
          '',
          ok1 ? `รอบ ${rndOf(L.W)}` : 'อ่านรายชื่อหนังไม่ได้',
        ],
    D0 = ok1 ? new Date(L.W) : null,
    rnN = D0
      ? rndName(D0.getUTCFullYear(), D0.getUTCMonth(), D0.getUTCDate() >= 16 ? 2 : 1, null)
      : '11 Nov 2026 16-31',
    Rs = SHOT && SHOT.R,
    Ds = SHOT && SHOT.done,
    B0 = BLK && BLK.sig === ckSig() ? BLK : null,
    CR = L && L.cmp && L.cmp.R,
    Q = SDQ && SDQ.sig === sdbSig() ? SDQ.r : null,
    pk = !!(L && ((L.pic && L.pic.P) || (L.zip && L.zip.name))),
    stp = (k, i, t, sub, done) =>
      `<li><button class="tv-step${K === k ? ' on' : ''}${done ? ' tv-ok' : ''}" data-a="toolv" data-k="${k}"${K === k ? ' aria-current="step"' : ''}${k === 'src' ? ' data-tour="tsrc"' : ''}><span class="tv-n" aria-hidden="true">${done ? IC.check : i}</span><span class="tv-t"><b>${t}</b><small>${sub}</small></span>${done ? '<span class="sr">ทำแล้ว</span>' : ''}</button></li>`;
  const M = {
    src: {
      t: 'ใบเช็คที่ใช้',
      d: 'ทุกเครื่องมือในหน้านี้อ่านรายชื่อจอและหนังจากใบเช็คชุดนี้ ไม่ต้องใส่ Playlist',
      st: s1,
      how: [
        ['เลือกใบเช็คที่เติมแล้ว: กด “เปิดใบเช็คทั้งโฟลเดอร์” หรือลากไฟล์มาวาง', n > 0],
        ['ดูว่าจำนวนจอและรอบถูกต้อง', ok1],
        ['ไปขั้นที่ 2 สร้างโฟลเดอร์แยกรูป', S.pic[0] === 'ok'],
      ],
      faq: [
        [
          'ระบบใช้ใบเช็คชุดไหน',
          'เพิ่งเติมเสร็จ ระบบใช้ใบที่เพิ่งเติมให้เอง ยังไม่ได้เติม ใช้ใบในหน้าเติมใบเช็ค หรือกด “เปิดใบเช็คทั้งโฟลเดอร์” เลือกเองได้',
        ],
        ['อ่านใบเช็คไม่ได้', 'ใช้ได้เฉพาะใบเช็ค (.xlsm / .xlsx) ที่เติมแล้ว หรือใบเปล่า'],
      ],
      fig: tvMini('src'),
      dl: [
        ['ใบเช็คที่เพิ่งเติม', 'ผลการเติมล่าสุดในหน้าเติมใบเช็ครูป'],
        ['เปิดทั้งโฟลเดอร์', 'ใช้ใบเช็คทุกไฟล์ในโฟลเดอร์ที่เลือก'],
        ['รอบ', 'ดูจากวันที่ล่าสุดในใบเช็ค (ใบที่เพิ่งเติมใช้วันที่ทำงาน)'],
      ],
    },
    pic: {
      t: 'สร้างโฟลเดอร์แยกรูป',
      d: 'ทำโฟลเดอร์ว่างให้หนังทุกเรื่องในใบเช็ค ช่างภาพวางรูปลงโฟลเดอร์ของหนังเรื่องนั้นได้เลย',
      st: S.pic,
      how: [
        [
          FSA
            ? 'กด “เลือกโฟลเดอร์แล้วสร้าง” แล้วเลือกโฟลเดอร์แยกรูป (Gallary) — หรือดาวน์โหลด .zip แทน'
            : 'กด “ดาวน์โหลดโครงโฟลเดอร์ (.zip)”',
          pk,
        ],
        ['ดูรายการที่จะสร้าง แล้วกด “สร้าง … โฟลเดอร์”', S.pic[0] === 'ok'],
      ],
      faq: [
        [
          'เลือกโฟลเดอร์แล้วไม่มีอะไรเกิดขึ้น',
          'กด “ดาวน์โหลดโครงโฟลเดอร์ (.zip)” แทน แล้วคัดลอกโฟลเดอร์ Pic @ ไปวางในโฟลเดอร์ Gallary โฟลเดอร์ที่มีอยู่จะรวมกัน รูปเดิมไม่หาย',
        ],
        [
          'ชื่อจอใน .zip ไม่ตรงกับโฟลเดอร์ในไดรฟ์',
          'ที่ “ชื่อโฟลเดอร์จอใน .zip” เลือก “ตามโฟลเดอร์ที่มีอยู่”',
        ],
        ['อยากสร้างเฉพาะหนังที่ขึ้นจอแล้ว', 'เลือกวันที่ที่ “หนังที่ขึ้นจอถึงวันที่”'],
      ],
      fig: tvTree(rnN),
      lg: TVLG.pic,
      real: K === 'pic' ? tvPicFig(L) : null,
      ex: 'เลือกใบเช็คแล้ว ภาพตรงนี้จะเป็นโครงโฟลเดอร์ของจอจริง',
      dl: [
        ['Pic @ …', 'แพคของจอ'],
        [esc(rnN), 'เดือนและรอบที่เลือก'],
        ['ชื่อจอ', 'จอแต่ละจอ ชื่อจากใบเช็คของแต่ละคน'],
        ['#Fast Ads • #Module', 'โฟลเดอร์ที่มีในทุกจอ'],
        ['ชื่อหนัง', 'หนังแต่ละเรื่องของรอบ ช่างภาพวางรูปไว้ที่นี่'],
      ],
    },
    shot: {
      t: 'ใส่วันที่ถ่าย',
      d: 'อ่านวันที่ถ่ายจากไฟล์รูป ใส่ลงช่องหลังชื่อหนังที่ยังว่าง เป็นพื้นดำ ตัวเลขขาว ช่องที่มีเลขแล้วไม่เปลี่ยนเลข',
      st: S.shot,
      how: [
        ['เลือกโฟลเดอร์แยกรูปของรอบนี้', !!Rs],
        ['ดูช่องที่จะใส่ และช่องที่ระบบให้ดูก่อน', !!Ds],
        ['กดใส่วันที่ แล้วบันทึกทับในโฟลเดอร์ใบเช็ค (ไฟล์เดิมเก็บไว้ในโฟลเดอร์สำรอง)', !!(Ds && Ds.saved)],
      ],
      faq: [
        [
          'รูปที่ส่งต่อทาง LINE (วันที่ถ่ายหายไป)',
          'เปิดหัวข้อ “มีรูป แต่ใส่วันที่ให้ไม่ได้” แล้วเลือกวันที่ถ่ายของจอนั้นเอง',
        ],
        ['เลือกโฟลเดอร์บนไดรฟ์เครือข่ายแล้วไม่มีอะไรเกิดขึ้น', 'กด “เลือกแบบอัปโหลดโฟลเดอร์” แทน'],
        ['ช่องที่มีเลขอยู่แล้ว', 'ระบบไม่เปลี่ยนเลข ถ้ายังไม่เป็นพื้นดำ ตัวเลขขาว ระบบแก้สีให้'],
      ],
      fig: tvSheet(),
      lg: TVLG.shot,
      real: K === 'shot' ? tvShotFig() : null,
      ex: 'เลือกโฟลเดอร์แยกรูปแล้ว ภาพตรงนี้จะเป็นแถวจริงในใบเช็คและรูปจริงของคุณ',
      dl: [
        ['ตัวเลข', 'วันที่ถ่ายที่อ่านจากไฟล์รูปในโฟลเดอร์ของหนังเรื่องนั้น'],
        ['มีเลขแล้ว', 'ไม่เปลี่ยนเลข'],
        ['ไม่มีรูป', 'ไม่ใส่ ไม่เดา ระบบบอกให้ดู'],
      ],
    },
    blank: {
      t: 'ใบเปล่าเดือนใหม่',
      d: 'ทำใบเปล่าของเดือนใหม่จากใบเช็คเดือนล่าสุด ไฟล์เดิมไม่ถูกแก้',
      st: S.blank,
      how: [
        ['เลือกใบเช็คเดือนล่าสุดของทุกคนที่ “ใบเช็คที่ใช้” ด้านบน', ok1],
        ['กดทำใบเปล่า แล้วดูรายการ', !!(B0 && B0.ok)],
        ['บันทึกลงโฟลเดอร์ของเดือนใหม่ หรือดาวน์โหลด .zip', !!(B0 && B0.sv)],
      ],
      faq: [
        [
          'มีจอย้ายคน หรือจอใหม่',
          'ใส่ไฟล์ฐานข้อมูลจอที่ “จอใหม่ / ฐานข้อมูลจอ” ระบบจะบอกและเพิ่มจอที่ใบเปล่ายังขาดให้ได้ก่อนบันทึก',
        ],
        ['ไฟล์เดิมจะหายไหม', 'ไม่หาย ระบบทำสำเนาใหม่ ถ้าบันทึกทับ ไฟล์เดิมเก็บไว้ในโฟลเดอร์สำรอง'],
      ],
      fig: tvMini('blank', 1.35),
      dl: [
        ['ล้าง', 'รายชื่อหนัง แถบวันที่ วันที่ถ่าย และสีพื้น'],
        ['เก็บไว้', 'หัวตาราง จอ รหัส Format สถานที่ และสูตร'],
        ['แถบวันที่แรก', 'ใส่วันที่ 1 ของเดือนใหม่ให้'],
      ],
    },
    sdb: {
      t: 'จอใหม่ / ฐานข้อมูลจอ',
      d: 'มีจอใหม่ใน Playlist ใส่ลงใบเช็คของคนที่ดูแลได้เลย (ใบที่เติมแล้วก็ได้) • ทำฐานข้อมูลจอของทีมเองได้ ไม่ต้องรอไฟล์จากบริษัท • เทียบจอในใบเช็คของแต่ละคนกับฐานข้อมูลจอ',
      st: S.sdq,
      how: [
        ['ครั้งแรก: ใส่ใบเช็คของทุกคนในทีม แล้วกด “บันทึกฐานข้อมูลจอของเรา” (หรือใส่ไฟล์ของบริษัท)', !!sdb()],
        ['มีจอใหม่: โยนใบเช็คของคนที่ดูแลจอนั้น แล้วกด “ใส่ลงใบเช็ค”', !!sdb() && !(S.sdq[2] === 'จอใหม่')],
        ['บันทึกลงโฟลเดอร์ใบเช็ค แล้วเติมตามปกติ หนังของจอใหม่ลงให้เอง', !!Q && S.sdq[0] === 'ok'],
      ],
      faq: [
        [
          'จอใหม่ไม่ใช่ของทีมเรา',
          'กด “ไม่ใช่จอของทีมเรา” ระบบจดไว้ ไม่เตือนจอนั้นอีก เปลี่ยนใจได้ที่ “จอที่ไม่ใช่ของทีมเรา”',
        ],
        [
          'ใบที่เติมแล้วใส่จอใหม่ได้ไหม',
          'ได้ ช่องใหม่ยังไม่มีหนัง กดเติมครั้งถัดไป ระบบลงหนังให้ตั้งแต่ต้นรอบ (วันที่ 1 หรือ 16)',
        ],
        ['ใช้เครื่องอื่น', 'กด “ดาวน์โหลดเป็น Excel” แล้วใส่ไฟล์นั้นที่เครื่องอื่น'],
        ['มีไฟล์ฐานข้อมูลใหม่', 'กด “เปลี่ยนไฟล์ฐานข้อมูล” แล้วเลือกไฟล์ใหม่'],
        [
          'ใช้ไฟล์แบบไหน',
          'Excel ที่มีชีต Data Base (Code / Location / New package / Format / รายชื่อคนรับผิดชอบ)',
        ],
      ],
      fig: tvMini('db', 1.2),
      dl: [
        ['จอใหม่', 'จอ DGT / ID ใน Playlist ที่ยังไม่อยู่ในใบเช็คของใคร และไม่มีในฐานข้อมูลจอ'],
        ['ขาด', 'ฐานข้อมูลบอกว่าเป็นจอของคนนี้ แต่ใบเช็คยังไม่มี'],
        ['อยู่ผิดคน', 'จอในใบเช็คนี้ ฐานข้อมูลบอกว่าเป็นของคนอื่น'],
      ],
    },
    cmp: {
      t: 'ตรวจโฟลเดอร์เทียบจอ',
      d: 'เทียบจอในใบเช็คกับโฟลเดอร์เทียบจอ Plan B TV BKK ว่าอยู่ถูกแพคไหม อ่านอย่างเดียว ไม่ย้ายไฟล์',
      st: S.cmp,
      how: [
        ['เลือกโฟลเดอร์เทียบจอ (หรือโฟลเดอร์รอบในนั้น)', !!(CR && !CR.err)],
        ['ระบบเทียบจอในใบเช็คกับโฟลเดอร์แพคให้เอง', !!(CR && !CR.err)],
        ['แก้ตามรายการ แล้วกด “ตรวจอีกครั้ง”', S.cmp[0] === 'ok'],
      ],
      faq: [
        ['ไม่พบโฟลเดอร์รอบ', 'เลือกโฟลเดอร์ที่มีโฟลเดอร์รอบอยู่ข้างใน หรือเลือกโฟลเดอร์รอบนั้นเลย'],
        ['ไม่มีจอ Plan B TV ในใบเช็คชุดนี้', 'เครื่องมือนี้ใช้กับจอ Plan B TV (40 / 80 / CITY / Spare)'],
      ],
      fig: tvMini('cmp', 1.2),
      dl: [
        ['ใบเช็ค', 'แพคของจอตามชีตในใบเช็ค เช่น 80 RED'],
        ['โฟลเดอร์', 'โฟลเดอร์แพคที่จอนั้นอยู่ในเครื่อง ต้องตรงกัน'],
      ],
    },
    ph: {
      t: 'ส่งเข้าหน้ามือถือ',
      d: 'คัดรูปและใส่วันที่ถ่ายเสร็จแล้ว ส่งใบเช็คชุดนี้ให้คนถ่ายรูปดูในมือถือ ว่าถ่ายไปแล้วกี่ % และเรื่องไหนยังไม่ได้ถ่าย',
      st: phSt(),
      how: [
        [
          'ใส่วันที่ถ่ายในขั้นที่ 3 ให้เสร็จก่อน (ถ้ามีรูปใหม่)',
          !!(SHOT && SHOT.done && SHOT.sig === ckSig()),
        ],
        ['ครั้งแรก: วางลิงก์หน้ามือถือ แล้วกดบันทึกลิงก์', !!phUrl()],
        ['กด “ส่งเข้าหน้ามือถือ” — หน้าต่างเล็กเปิดขึ้นแล้วปิดเอง', phSt()[0] === 'ok'],
      ],
      faq: [
        ['หน้าต่างขึ้นหน้าล็อกอิน Google', 'ล็อกอินอีเมลบริษัท แล้วกดส่งอีกครั้ง'],
        [
          'ขึ้นว่าส่งไม่ได้',
          'คนกดส่งต้องเป็นเจ้าของชีตหน้ามือถือ หัวหน้า หรือคนคัดรูปของใบเช็คนั้น (อีเมลในแท็บ ผู้ใช้และสิทธิ์)',
        ],
        ['Chrome กันหน้าต่างเด้ง', 'กดอนุญาตป๊อปอัปของหน้านี้ ที่ไอคอนในช่องที่อยู่เว็บ แล้วกดส่งอีกครั้ง'],
      ],
      fig: '<p class="hint">เลือกใบเช็คแล้ว ภาพตรงนี้จะเป็นหน้ามือถือจากใบเช็คจริง</p>',
      real: K === 'ph' ? phFig() : null,
      dl: [
        ['ภาพรวม', '% ที่ถ่ายแล้วของใบเช็คนั้น'],
        ['รายชื่อจอ', 'จอที่ถ่ายน้อยอยู่บนสุด'],
        ['กดที่จอ', 'หนังที่ยังไม่ถ่าย / ถ่ายแล้ว ค้นหาชื่อหนังได้'],
        ['ใครเห็น', 'แต่ละคนเห็นเฉพาะใบเช็คของตัวเอง หัวหน้าเห็นทุกคน'],
      ],
    },
    clr: {
      t: 'สีใบเช็ค',
      d: 'เปลี่ยนสีแถบต่าง ๆ ในใบเช็คทุกไฟล์ของชุดนี้ให้เป็นชุดเดียวกัน ทุกชีตรวมหน้า Analysis ไฟล์เดิมเก็บไว้ในโฟลเดอร์สำรอง',
      st: clrSt(),
      how: [
        ['เลือกใบเช็คที่ “ใบเช็คที่ใช้” ด้านบน', ok1],
        ['เลือกชุดสี หรือกดที่ช่องสีเพื่อเลือกเอง ดูภาพด้านขวา', !!(CLR.done && CLR.sig === ckSig())],
        [
          'กด “เปลี่ยนสีใบเช็ค” แล้วบันทึกทับ (ไฟล์เดิมอยู่ในโฟลเดอร์สำรอง) หรือดาวน์โหลด .zip',
          !!(CLR.done && CLR.sig === ckSig() && CLR.done.saved),
        ],
      ],
      faq: [
        [
          'อยากกลับเป็นสีเดิม',
          'เลือก “ตามใบเช็คเดิม” แล้วกดเปลี่ยนสีอีกครั้ง หรือเอาไฟล์จากโฟลเดอร์ สำรองก่อนเปลี่ยนสี กลับมา',
        ],
        [
          'ทำไมช่องถ่ายแล้วเปลี่ยนสีไม่ได้',
          'ระบบใช้ช่องดำเลขขาวนับว่าจอไหนถ่ายแล้ว ถ้าเปลี่ยนสี ตัวเลขถ่ายแล้วจะนับผิด',
        ],
        [
          'ปุ่มเปลี่ยนสีกดไม่ได้',
          'ดูข้อความสีแดงใต้รายการสี เช่น แถบวันที่ต้องเป็นสีเข้ม แถบอื่นต้องเป็นสีอ่อน และสีต้องไม่ซ้ำกัน',
        ],
      ],
      fig: tvClrFig(CLR.P || CLR0),
      dl: [
        ['เปลี่ยน', 'สีพื้นของแถบทุกชีต รวมหน้า Analysis'],
        ['ไม่เปลี่ยน', 'ชื่อหนัง ตัวเลข สูตร วันที่ถ่าย ช่องดำ และตัวแดง “ออกวันที่”'],
        ['เติมครั้งต่อไป', 'แถบวันที่ใหม่ใช้สีชุดนี้ ระบบอ่านชุดสีจากไฟล์'],
      ],
    },
  }[K];
  const srcW = n
    ? `<div class="b5cks"><h3>${IC.layers}รายการใบเช็คที่ใช้</h3><ul>${(ok1
        ? L.res
        : TC.map(f => ({ name: f.name }))
      )
        .slice(0, 6)
        .map(
          r =>
            `<li><span title="${esc(r.name)}">${esc(r.name)}</span>${r.fold ? `<b>${r.fold.length} จอ</b>` : ''}</li>`,
        )
        .join(
          '',
        )}${(ok1 ? L.res.length : n) > 6 ? `<li class="b5cksm">… และอีก ${(ok1 ? L.res.length : n) - 6} ไฟล์</li>` : ''}</ul><p class="b5ckss">${IC.layers}<span>${ok1 ? `<span>อ่านได้ <b>${nsc.toLocaleString()}</b> จอ</span><small>${src} • ${s1[3]}</small>` : `<span>อ่านรายชื่อหนังไม่ได้</span><small>${src}</small>`}</span></p></div>
 ${ok1 ? `<div class="b5pgo"><span class="b5bigw"><button class="btn primary b5bigb" data-a="toolv" data-k="pic">${IC.folder}ไปขั้นที่ 2 สร้างโฟลเดอร์แยกรูป</button></span></div>` : ''}${srcB.slice(srcB.indexOf('<div class="tsb">'))}`
    : `<div class="b5pgo"><span class="b5bigw">${FSA ? `<button class="btn primary b5bigb" data-a="tcdir">${IC.folder}เปิดใบเช็คทั้งโฟลเดอร์</button>` : `<button class="btn primary b5bigb" data-a="pick" data-k="tc">${IC.up}เลือกไฟล์ใบเช็ค</button>`}</span><p class="b5pgn">ใช้ใบเช็คที่เติมแล้ว ไม่ต้องใส่ Playlist${CKDIR ? ` • ล่าสุด: ${esc(CKDIR.name)}` : ''} • หรือลากไฟล์มาวางในกล่องด้านล่าง</p>${qb ? `<div class="tsb">${qb}</div>` : ''}</div>${drop('tc', 'ลากใบเช็ครูปมาวางที่นี่', 'ใบเช็คที่เติมแล้ว (.xlsm หรือ .xlsx) หรือคลิกเพื่อเลือกไฟล์ เลือกหลายไฟล์ได้', '.xlsx,.xlsm', 'drop-tc', true)}`;
  const work =
    K === 'src'
      ? srcW
      : K === 'clr'
        ? vClr()
        : K === 'ph'
          ? vPh()
          : K === 'shot'
            ? vShot()
            : K === 'cmp'
              ? vCmp()
              : K === 'blank'
                ? vBlank()
                : K === 'sdb'
                  ? vSdb()
                  : vPicCk();
  const isT = B5TK.includes(TOOLV),
    FST = !isT && ['src', 'pic', 'shot', 'ph'].includes(K),
    nx = M.how.find(h => !h[1]),
    HP = {
      src: 'catchck',
      pic: 'photo',
      shot: 'photo',
      ph: 'list',
      blank: 'list',
      sdb: 'find',
      clr: 'list',
      cmp: 'find',
    } /* 5.6.2 */,
    hint = [
      HP[K] || 'idle',
      nx
        ? 'ต่อไป: ' +
          String(nx[0])
            .replace(/<[^>]+>/g, '')
            .replace(/: /g, ' — ')
        : K === 'ph'
          ? 'ส่งเข้าหน้ามือถือแล้ว งานโฟลเดอร์และรูปของรอบนี้ครบแล้ว'
          : isT
            ? 'เครื่องมือนี้ทำเสร็จแล้ว'
            : 'ขั้นนี้เรียบร้อยแล้ว ไปขั้นถัดไปได้เลย',
    ],
    RS = [
      ['src', 'ใบเช็คที่ใช้', ok1, n ? s1[1] : 'ยังไม่ได้เลือก'],
      [
        'pic',
        'สร้างโฟลเดอร์แยกรูป',
        S.pic[0] === 'ok',
        n ? tvSt(S.pic).split(' — ')[0] : 'ทำหลังเลือกใบเช็ค',
      ],
      [
        'shot',
        'ใส่วันที่ถ่าย',
        S.shot[0] === 'ok',
        n ? tvSt(S.shot).split(' — ')[0] : 'ทำหลังช่างภาพวางรูปครบ',
      ],
      [
        'ph',
        'ส่งเข้าหน้ามือถือ',
        phSt()[0] === 'ok',
        n ? tvSt(phSt()).split(' — ')[0] : 'ทำหลังใส่วันที่ถ่าย',
      ],
    ],
    ci = RS.findIndex(x => x[0] === K);
  const steps = `<ol class="b5rt b5rtf" data-tour="tsteps" aria-label="งานประจำวัน 4 ขั้น">${RS.map(([k, t, dn, sub], i) => `<li class="${i === ci ? 'on' : dn ? 'done' : ''}"><button data-a="toolv" data-k="${k}"${i === ci ? ' aria-current="step"' : ''}${k === 'src' ? ' data-tour="tsrc"' : ''}><span class="b5no">${dn && i !== ci ? IC.check + '<span class="sr">ทำแล้ว</span>' : i + 1}</span><b>${i + 1}. ${t}</b><small>${esc(sub)}</small>${i === ci ? '<span class="b5here">อยู่ตรงนี้</span>' : ''}</button></li>`).join('')}</ol>`;
  const pnl = `<section class="tv-pnl" id="tdetail" data-tour="tguide" aria-labelledby="tvh"><div class="tv-ph${FST ? ' b5phx' : ''}"><div><h2 id="tvh">${M.t}</h2><p>${M.d}</p></div><span class="tv-bd st-${M.st[0]}">${tvSt(M.st).split(' — ')[0]}</span></div>
 <div class="tv-cols"><div class="tv-l">${FST && K !== 'pic' ? `<p class="b5lead">${M.d}</p>` : ''}
 <div class="tv-work">${work}</div>
 <details class="tv-howd"${TVHOW ? ' open' : ''}><summary>${IC.tvChv}วิธีทำทีละข้อ<small>ทำแล้ว ${M.how.filter(h => h[1]).length} จาก ${M.how.length} ข้อ</small></summary><ol class="tv-how">${M.how.map(([t, d], i) => `<li${d ? ' class="tv-ok"' : ''}><span class="tv-sn" aria-hidden="true">${d ? IC.check : i + 1}</span><span>${t}${d ? '<span class="sr"> (ทำแล้ว)</span>' : ''}</span></li>`).join('')}</ol></details>
 <details class="tv-faq"${TVFAQ ? ' open' : ''}><summary>${IC.tvChv}ถ้าเจอปัญหา<small>${M.faq.length} เรื่อง</small></summary><ul>${M.faq.map(([q, x]) => `<li><b>${q}</b><span>${x}</span></li>`).join('')}</ul></details></div>
 <figure class="tv-fig${FST ? ' b5pfig' : ''}"><figcaption class="tv-cap">${FST ? IC.eye + { src: 'ใบเช็คที่ระบบอ่าน', pic: 'ตัวอย่างโครงสร้างโฟลเดอร์', shot: 'ตัวอย่างวันที่ที่จะใส่', ph: 'ตัวอย่างหน้ามือถือ' }[K] : 'จะได้แบบนี้'}<small>${M.real ? M.real.src : 'ภาพตัวอย่าง'}</small></figcaption>${M.real ? `<p class="tv-cap2"><span>${M.real.cap}</span>${M.real.n > 1 ? `<button class="linkb" data-a="${M.real.ph ? 'phnext' : 'tvnext'}">${M.real.ph ? 'คนถัดไป' : 'จอถัดไป'}</button>` : ''}</p>` : ''}<div class="tv-box">${M.real ? M.real.html : M.fig}</div>${M.real ? (K === 'shot' ? TVLG.shotR : M.real.zip ? TVLG.zip : M.lg || '') : M.lg || ''}${!M.real && M.ex ? `<p class="tv-note">${M.ex}</p>` : ''}${FST ? `<p class="b5pnote">${IC.info}<span>${{ src: 'ใช้ใบเช็คที่เติมแล้ว ไม่ต้องใส่ Playlist ทุกขั้นในหน้านี้อ่านใบเช็คชุดนี้', pic: 'รูปจะเก็บแยกตามแพค → รอบ → จอ → หนัง ช่างภาพวางรูปลงโฟลเดอร์ของหนังเรื่องนั้นได้เลย', shot: 'ใส่เฉพาะช่องที่ยังว่าง เป็นพื้นดำ ตัวเลขขาว ช่องที่มีเลขแล้วไม่เปลี่ยนเลข', ph: 'คนถ่ายรูปแต่ละคนเห็นเฉพาะใบเช็คของตัวเอง หัวหน้าเห็นทุกคน' }[K]}</span></p><details class="b5pdl"><summary>${IC.tvChv}ความหมายของแต่ละชั้น</summary><dl class="tv-dl">${M.dl.map(([x, y]) => `<dt>${x}</dt><dd>${y}</dd>`).join('')}</dl></details>` : `<dl class="tv-dl">${M.dl.map(([x, y]) => `<dt>${x}</dt><dd>${y}</dd>`).join('')}</dl>`}</figure></div></section>`;
  const fsa = FSA
      ? ''
      : alertHTML(
          'wr',
          'ใช้ได้ใน Chrome / Edge บนคอมพิวเตอร์',
          '<p>เครื่องมือในหน้านี้ต้องเปิดโฟลเดอร์ในเครื่อง ซึ่งเบราว์เซอร์นี้ทำไม่ได้</p>',
        ),
    safe = `<p class="hint tsafe">ไม่ลบ ไม่ย้ายรูปหรือโฟลเดอร์ที่มีอยู่ • บันทึกทับใบเช็คเมื่อไหร่ เก็บไฟล์เดิมไว้ในโฟลเดอร์สำรองเสมอ • กลับไปเติมใบเช็ค กด “เติมใบเช็ค” ด้านบน งานที่ค้างไว้ไม่หาย</p>`;
  if (isT) {
    const TK = [
        ['blank', 'ใบเปล่าเดือนใหม่', IC.fillI, S.blank],
        ['sdb', 'จอใหม่ / ฐานข้อมูลจอ', IC.clip, S.sdq],
        ['clr', 'สีใบเช็ค', IC.pal, clrSt()],
        ['cmp', 'ตรวจโฟลเดอร์เทียบจอ', IC.cmpi, S.cmp],
      ],
      btns = srcB.slice(srcB.indexOf('<div class="tsb">')),
      bar = `<section class="b5tsrc tsrc" aria-labelledby="b5tsh"><h2 id="b5tsh">${IC.layers}ใบเช็คที่ใช้${n ? `<small>${s1[1]}${ok1 ? ' • ' + s1[3] : ''}</small>` : ''}</h2>${
        n
          ? `<p class="hint"><b>${src}</b></p><details class="b5tsd"><summary>${IC.tvChv}ดูรายชื่อไฟล์ (${n})</summary><ul class="tsl">${TC.slice(
              0,
              40,
            )
              .map(f => `<li title="${esc(f.name)}">${esc(f.name)}</li>`)
              .join('')}${n > 40 ? `<li>… และอีก ${n - 40} ไฟล์</li>` : ''}</ul></details>${btns}`
          : srcB
      }</section>`;
    return `<div class="b5fp b5tp"><div class="b5head"><div><h1>${IC.wrench}เครื่องมือ</h1><p>ใช้ต้นเดือน และตรวจเป็นครั้งคราว • ทุกเครื่องมือให้ดูรายการก่อน แล้วค่อยกดยืนยัน</p></div></div>${fsa}
 <div class="b5tk" data-tour="tother" role="group" aria-label="เลือกเครื่องมือ">${TK.map(([k, t, ic, st]) => `<button class="b5tkb${TOOLV === k ? ' on' : ''}" data-a="toolv" data-k="${k}"${TOOLV === k ? ' aria-current="page"' : ''}><span class="b5tki" aria-hidden="true">${ic}</span><span><b>${t}</b><small>${tvSt(st).split(' — ')[0]}</small></span></button>`).join('')}</div>
 ${bar}${mqSlot(n ? hint : ['catchck', 'ต่อไป: เลือกใบเช็คที่ใช้ก่อน แล้วเครื่องมือจะขึ้นตรงนี้'])}${n ? pnl : ''}${safe}</div>`;
  }
  return `<div class="b5fp"><div class="b5head"><div><h1>${IC.folder}งานโฟลเดอร์และรูป</h1><p>หลังเติมใบเช็คแต่ละวัน ทำ 4 ขั้นนี้ตามลำดับ • ใช้ใบเช็คที่เติมแล้ว ไม่ต้องใส่ Playlist • ทุกขั้นให้ดูรายการก่อน แล้วค่อยกดยืนยัน</p></div></div>${fsa}
 ${steps}${K !== 'src' && qb ? `<div class="tv-qb"><span>มีใบเช็คชุดอื่นให้เลือก</span>${qb}</div>` : ''}${mqSlot(hint)}${pnl}${safe}</div>`;
}
/* ===== น้องโฟกัส (3.14): ผู้ช่วยตัวการ์ตูน (ออกแบบใหม่สำหรับระบบนี้) — โผล่มุมขวาล่างตอนรับไฟล์ ตอนเสร็จ และตอนมีเรื่องต้องดู แล้วหายเอง
   อยู่ในกล่องรอระหว่างทำงาน และในกล่องลากไฟล์ตอนยังว่าง • ปิด / เปิดได้ที่ปุ่มหน้ายิ้มมุมขวาบน (ps_mascot) • เครื่องที่ตั้งค่าลดการเคลื่อนไหว ตัวการ์ตูนไม่ขยับ ===== */
const mqOn = () => store.get('ps_mascot') !== 'off';
let MQN = null,
  MQT = 0; /* MQN = ท่าของน้องโฟกัสสำหรับข้อความ (note) ถัดไป: ดู MQP (4.6) */
/* 4.6: น้องโฟกัสแบบใหม่ — ท่า → รูป • idle ทักทาย, catch รับ Playlist (Excel), catchck รับใบเช็ค, scan ทำงานกับโน้ตบุ๊ก, find แว่นขยาย (ตรวจโฟลเดอร์), list เช็กลิสต์ (พร้อมเติม),
   photo กล้อง (งานรูป / โฟลเดอร์), warn สงสัย (มีเรื่องต้องดู), party ดีใจ (เติมเสร็จ / บันทึกแล้ว), done ยกนิ้วถูก, err กากบาท (บันทึกไม่ได้) */
const MQP = {
  idle: 'p01',
  scan: 'p02',
  find: 'p03',
  list: 'p04',
  catch: 'p05',
  catchck: 'p06',
  photo: 'p07',
  warn: 'p08',
  party: 'p09',
  done: 'p11',
  err: 'p12',
};
let MQU = null; /* รูปแปลงเป็น blob URL ครั้งเดียว — หน้าจอวาดใหม่บ่อย ไม่ต้องถอดรหัสรูปซ้ำ */
const mqURL = k => {
  if (!MQU) {
    MQU = {};
    try {
      for (const n in MQIMG) {
        const t = atob(MQIMG[n]),
          u = new Uint8Array(t.length);
        for (let i = 0; i < t.length; i++) u[i] = t.charCodeAt(i);
        MQU[n] = URL.createObjectURL(new Blob([u], { type: 'image/webp' }));
      }
    } catch (_) {}
  }
  return MQU[k] || 'data:image/webp;base64,' + MQIMG[k];
};
let MQVU = {}; /* 5.6.1: blob URL ของท่าเคลื่อนไหว */
const mqVid = p => {
  try {
    if (typeof MQV === 'undefined' || !MQV[p] || matchMedia('(prefers-reduced-motion: reduce)').matches)
      return '';
    if (!MQVU[p]) {
      const t = atob(MQV[p]),
        u = new Uint8Array(t.length);
      for (let i = 0; i < t.length; i++) u[i] = t.charCodeAt(i);
      MQVU[p] = URL.createObjectURL(new Blob([u], { type: 'image/webp' }));
    }
    return MQVU[p];
  } catch (_) {
    return '';
  }
};
function mqPic(p, still) {
  if (typeof MQIMG === 'undefined') return '';
  const v = still ? '' : mqVid(p);
  if (v) return `<img class="mq-pic mq-anim" src="${v}" alt="" draggable="false">`;
  const k = MQP[p] || MQP.idle;
  return `<img class="mq-pic mq-float" src="${mqURL(k)}" alt="" draggable="false">`;
}
const mqKrub = t => {
  t = String(t || '').replace(/[\s.!]+$/, '');
  return !t || /ครับ/.test(t) ? t : t + (/[)\]”"…\d]$/.test(t) ? ' ครับ' : 'ครับ');
}; /* 4.6.2: น้องโฟกัสพูดลงท้าย “ครับ” (เฉพาะข้อความในกล่องของน้องโฟกัส) */
let MQS = null,
  MQK =
    ''; /* 5.6.1: ข้อความล่าสุดของน้องโฟกัส {pose,text,t} — แสดงเป็นแถบในหน้า อยู่จนกว่าจะปิด / มีข้อความใหม่ / เปลี่ยนหน้า */
const MQAN = 4300; /* ท่าเคลื่อนไหวเล่นราว 3 รอบ แล้วเปลี่ยนเป็นรูปนิ่ง */
const mqStrip = () => {
  const S = MQS;
  if (!S || !mqOn()) return '';
  const an = Date.now() - S.t < MQAN;
  return `<div class="b5asb b5as-${S.pose}"><span class="mq b5asm" aria-hidden="true">${mqPic(S.pose, !an)}</span><p>${esc(S.text)}</p><button type="button" class="b5asx" data-a="mqx" aria-label="ปิดข้อความของน้องโฟกัส">ปิด</button></div>`;
};
const mqHint = h =>
  h && mqOn()
    ? `<div class="b5asb b5as-hint"><span class="mq b5asm" aria-hidden="true">${mqPic(h[0], 1)}</span><p>${esc(mqKrub(h[1]))}</p></div>`
    : ''; /* 5.6.2: ขั้นต่อไป [ท่า, ข้อความ] */
const mqSlot = h =>
  `<div class="b5as" id="mqslot" role="status" aria-live="polite">${mqStrip() || mqHint(h)}</div>`;
function mqShow(pose, text) {
  text = mqKrub(text);
  clearTimeout(MQT);
  const m = $('#msg');
  if (m) m.classList.remove('show');
  const d = $('#mqslot');
  if (!d) {
    MQS = null;
    say(text);
    return;
  }
  MQS = { pose, text, t: Date.now() };
  d.innerHTML = mqStrip();
  if (mqVid(pose))
    MQT = setTimeout(() => {
      const g = $('#mqslot .b5asm');
      if (g && MQS && MQS.pose === pose) g.innerHTML = mqPic(pose, 1);
    }, MQAN);
}
IC.eye =
  '<svg viewBox="0 0 24 24"><path d="M2 12s3.6-7 10-7 10 7 10 7-3.6 7-10 7S2 12 2 12z"/><circle cx="12" cy="12" r="3"/></svg>'; /* 5.6.2 */
IC.cog =
  '<svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="3.2"/><path d="M12 2.8v2.4M12 18.8v2.4M2.8 12h2.4M18.8 12h2.4M5.5 5.5l1.7 1.7M16.8 16.8l1.7 1.7M5.5 18.5l1.7-1.7M16.8 7.2l1.7-1.7"/><circle cx="12" cy="12" r="6.4"/></svg>'; /* 5.6.2 */
IC.wrench =
  '<svg viewBox="0 0 24 24"><path d="M14.7 6.3a4 4 0 0 0-5.4 5.1L4 16.7 7.3 20l5.3-5.3a4 4 0 0 0 5.1-5.4l-2.5 2.5-2.4-.6-.6-2.4z"/></svg>'; /* 5.6.2 */
IC.smile =
  '<svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="8.5"/><path d="M8.6 14c.9 1.3 2 2 3.4 2s2.5-.7 3.4-2M9.5 10h.01M14.5 10h.01"/></svg>'; /* 5.6.1 */
IC.bot =
  '<svg viewBox="0 0 24 24"><rect x="4.5" y="8" width="15" height="11" rx="4.5"/><path d="M12 8V5.5M9.5 13h.01M14.5 13h.01M10 16c1.2.8 2.8.8 4 0"/><circle cx="12" cy="4.5" r="1"/></svg>';
IC.cam = '<svg viewBox="0 0 24 24"><path d="M4 8h3l2-3h6l2 3h3v11H4z"/><circle cx="12" cy="13" r="4"/></svg>';
IC.cmpi = '<svg viewBox="0 0 24 24"><path d="M4 5h7v14H4zM13 5h7v14h-7zM7 9h1M16 9h1"/></svg>';
const busyLeft = () => {
  if (!BUSY.t0 || BUSY.i < 4) return '';
  const s = Math.round((((performance.now() - BUSY.t0) / (BUSY.i - 1)) * (BUSY.n - BUSY.i + 1)) / 1000);
  return s < 5 ? '' : s < 90 ? `เหลือประมาณ ${s} วินาที` : `เหลือประมาณ ${Math.round(s / 60)} นาที`;
};
/* 5.5.67 */ const vBusyIn = () =>
  BUSY.sv
    ? vSv()
    : BUSY.cnt != null
      ? `<b>${esc2(BUSY.t)}</b><small>อ่านแล้ว ${BUSY.cnt.toLocaleString()} โฟลเดอร์ — ${esc2(BUSY.f)}</small><small>ไดรฟ์เครือข่ายอาจใช้เวลาหลายนาที ไม่ต้องกดซ้ำ • เลือกโฟลเดอร์ให้เล็กลงจะเร็วขึ้น เช่น Pic @ Digital MRT</small>`
      : `<b>${BUSY.i ? `${BUSY.t} ${BUSY.i} จาก ${BUSY.n} ไฟล์` : `${BUSY.t} ${BUSY.n} ไฟล์ กำลังเตรียม…`}</b><div class="bar"><i style="width:${Math.round((100 * Math.max(0, BUSY.i - 1)) / Math.max(1, BUSY.n))}%"></i></div><small>${esc2(BUSY.f)}</small>${busyLeft() ? `<small><b>${busyLeft()}</b></small>` : ''}<small>ไฟล์ใหญ่อาจใช้เวลาหลายวินาที ระหว่างนี้หน้าจออาจขยับไม่ได้ ไม่ต้องกดซ้ำ</small>${BUSY.stop ? '<button class="btn secondary bxstop" data-a="plstop">ยกเลิก</button>' : ''}`;
/* วาดกล่องรอ: ถ้ามีกล่องอยู่แล้วเปลี่ยนเฉพาะข้อความ น้องโฟกัสจะได้ขยับต่อเนื่อง ไม่เริ่มใหม่ทุกไฟล์ */
function busyPaint() {
  const b = $('#busy');
  if (!b) return;
  if (!BUSY) {
    if (b.innerHTML) b.innerHTML = '';
    return;
  }
  const bi = b.querySelector('.bin');
  if (bi && !!b.querySelector('.bbox .mq') === mqOn()) bi.innerHTML = vBusyIn();
  else b.innerHTML = vBusy();
}

/* ===== 5.5.84: สีใบเช็ค — ชุดสีแถบในใบเช็ค (6 สี) • เปลี่ยนสีทุกไฟล์ในชุด • จดชุดสีไว้ในไฟล์ (ชื่อ PCS_COLORS) ให้การเติม / ใบเปล่ารู้สี (ทุกเครื่อง)
   ไม่เปลี่ยน: ช่องถ่ายแล้ว (ดำ เลขขาว — ระบบใช้นับว่าถ่ายแล้ว) และ “ออกวันที่” ตัวแดง • เปลี่ยนเฉพาะสีพื้น / สีตัวอักษรใน styles.xml และสีในข้อความหลายสี (บรรทัดวิธีอ่าน) ===== */
IC.pal =
  '<svg viewBox="0 0 24 24"><path d="M12 3a9 9 0 1 0 0 18c1.2 0 1.8-.8 1.8-1.7 0-1.2-1-1.5-1-2.6 0-1 .8-1.7 1.8-1.7H17a4 4 0 0 0 4-4C21 6.6 17 3 12 3z"/><circle cx="7.5" cy="11" r="1.2"/><circle cx="10" cy="7" r="1.2"/><circle cx="15" cy="7" r="1.2"/></svg>';
const CLRK6 = ['m', 'g', 'c', 'l', 'y', 'p'];
const CLRR = [
  ['m', 'สีหลัก', 'แถบชื่อชีต และแถบวันที่ 1–15 (สีเข้ม ตัวหนังสือขาว)'],
  ['g', 'แถบวันที่ 16 ขึ้นไป', 'แถบวันที่ของรอบ 2 (สีเข้ม ตัวหนังสือขาว)'],
  ['c', 'แถบรหัสจอ', 'รหัสจอ และแถวรูปแบบจอ (อ่อนลงให้เอง)'],
  ['l', 'แถบสถานที่', 'แถวใต้รหัสจอ'],
  ['y', 'แถวไฮไลต์', 'Content / เวลาการจราจร และสภาพอากาศ'],
  ['p', 'ช่องว่างท้ายรายการ', 'จอที่หนังน้อยกว่า ก่อนถึงแถบวันที่ถัดไป'],
];
const CLR0 = { m: '002060', g: '375623', c: '82ECFE', l: 'D6DCE4', y: 'FFFF00', p: '8AEDFE' };
const CLRS = {
  orig: { t: 'ตามใบเช็คเดิม', ...CLR0 },
  ocean: { t: 'ฟ้าทะเล', m: '1F4E79', g: '0E6E74', c: 'BDD7EE', l: 'E3E8EE', y: 'FFE699', p: 'DDEBF7' },
  forest: { t: 'เขียวป่า', m: '1E4D2B', g: '1F4E79', c: 'C6E8CF', l: 'E2E8E3', y: 'FFEB84', p: 'E2F0D9' },
  plum: { t: 'ม่วง', m: '3E2A6E', g: '7A2E46', c: 'D9CFF2', l: 'E6E2EC', y: 'FFF2A8', p: 'EEE8F7' },
  slate: { t: 'เทาเข้ม', m: '2F3A48', g: '1F6F5C', c: 'CDE2F2', l: 'E3E6EA', y: 'FFF59D', p: 'E8EEF4' },
};
const clrTint = (h, k) => {
  const n = parseInt(h, 16);
  return [(n >> 16) & 255, (n >> 8) & 255, n & 255]
    .map(c =>
      Math.round(c + (255 - c) * k)
        .toString(16)
        .padStart(2, '0'),
    )
    .join('')
    .toUpperCase();
};
const clrLum = h => {
  const n = parseInt(h, 16);
  return 0.299 * ((n >> 16) & 255) + 0.587 * ((n >> 8) & 255) + 0.114 * (n & 255);
};
const palC2 = P => (P.c === CLR0.c ? 'C5F6FF' : clrTint(P.c, 0.55)); /* แถวรูปแบบจอ (ใบแบบ B ใช้ C5F6FF) */
const palY2 = P =>
  P.y === CLR0.y ? 'E6D200' : P.y; /* ช่องสีเหลืองในบรรทัดวิธีอ่าน (เข้มกว่าเล็กน้อยให้เห็นบนพื้นขาว) */
const palEq = (a, b) => !!a && !!b && CLRK6.every(k => a[k] === b[k]);
const palName = P => {
  const k = Object.keys(CLRS).find(k => palEq(CLRS[k], P));
  return k ? CLRS[k].t : 'สีที่เลือกเอง';
};
const palParse = t => {
  const o = {};
  String(t || '')
    .replace(/^\s*=?"?|"?\s*$/g, '')
    .split(';')
    .forEach(kv => {
      const [k, v] = kv.split('=');
      if (CLRK6.includes(k) && /^[0-9A-Fa-f]{6}$/.test(v || '')) o[k] = v.toUpperCase();
    });
  return CLRK6.every(k => o[k]) ? o : null;
};
const palOf = wx => {
  if (!wx) return null;
  for (const d of wx.getElementsByTagNameNS(NS, 'definedName'))
    if (d.getAttribute('name') === 'PCS_COLORS') return palParse(d.textContent);
  return null;
};
const palSet = P =>
  P
    ? new Set([...CLRK6.map(k => P[k]), palC2(P), palY2(P)])
    : new Set(); /* สีของชุดนี้ถือเป็นสีแถบ / ไฮไลต์ (ตอนเติมและทำใบเปล่า) */
const clrBad = P => {
  const B = [],
    nm = k => (CLRR.find(r => r[0] === k) || [0, k])[1];
  for (const k of ['m', 'g'])
    if (clrLum(P[k]) >= 140) B.push(`${nm(k)} ต้องเป็นสีเข้ม — ตัวเลขวันที่สีขาวจะอ่านไม่ออก`);
  for (const k of ['c', 'l', 'y', 'p'])
    if (clrLum(P[k]) < 150) B.push(`${nm(k)} ต้องเป็นสีอ่อน — ตัวหนังสือสีเข้มจะอ่านไม่ออก`);
  const seen = new Map([
    ['000000', 'สีช่องถ่ายแล้ว (ดำ)'],
    ['FFFFFF', 'สีขาว'],
    ['FF0000', 'สีแดงของ “ออกวันที่”'],
  ]);
  for (const k of CLRK6) {
    const v = P[k];
    if (seen.has(v)) B.push(`${nm(k)} ซ้ำกับ${seen.get(v)} — เลือกสีอื่น ระบบจะแยกแถบไม่ได้`);
    else seen.set(v, nm(k));
  }
  return B;
};
/* เปลี่ยนสีไฟล์ใบเช็คหนึ่งไฟล์: สีเดิม (ตามชุดที่จดไว้ในไฟล์ ไม่มี = ชุดเดิมของใบเช็ค) → สีใหม่ • คืน {buf, n = จำนวนจุดสีที่เปลี่ยน, from = ชุดเดิม} */
async function clrWb(buf, NP) {
  const zip = await JSZip.loadAsync(buf.slice(0)),
    P = new DOMParser(),
    wxs = await zip.file('xl/workbook.xml').async('string'),
    wx = P.parseFromString(wxs, 'application/xml'),
    OP0 = palOf(wx) || CLR0;
  const mk = inl => {
      const M = new Map(),
        add = (a, b) => {
          if (a && b && a !== b && !M.has(a)) M.set(a, b);
        };
      if (inl) {
        add(palY2(OP0), palY2(NP));
        add(OP0.y, palY2(NP));
      }
      for (const k of CLRK6) add(OP0[k], NP[k]);
      add(palC2(OP0), palC2(NP));
      return M;
    },
    MS = mk(0),
    MI = mk(1); /* ในข้อความหลายสี สีเหลืองคือช่องสีในบรรทัดวิธีอ่าน (เข้มกว่าแถวไฮไลต์) */
  let n = 0;
  const sub = M => x =>
    x.replace(/(rgb=")(?:FF)?([0-9A-Fa-f]{6})"/g, (w, a, h) => {
      const v = M.get(h.toUpperCase());
      if (!v) return w;
      n++;
      return a + 'FF' + v + '"';
    });
  {
    const sx = await zip.file('xl/styles.xml').async('string');
    const y = sx.replace(/<(fonts|fills)\b[^>]*>[\s\S]*?<\/\1>/g, sub(MS));
    if (y !== sx) zip.file('xl/styles.xml', y, { createFolders: false });
  }
  for (const f of Object.keys(zip.files)) {
    if (!/^xl\/worksheets\/sheet\d+\.xml$/.test(f)) continue;
    const x = await zip.file(f).async('string');
    const y = x.replace(/<is>[\s\S]*?<\/is>/g, sub(MI)).replace(/<tabColor\b[^>]*\/>/g, sub(MS));
    if (y !== x) zip.file(f, y, { createFolders: false });
  } /* ข้อความหลายสี (บรรทัดวิธีอ่าน) และสีแท็บชีต */
  {
    let dn = wx.getElementsByTagNameNS(NS, 'definedNames')[0];
    if (dn)
      for (const d of [...dn.getElementsByTagNameNS(NS, 'definedName')])
        if (d.getAttribute('name') === 'PCS_COLORS') dn.removeChild(d);
    if (!palEq(NP, CLR0)) {
      if (!dn) {
        dn = wx.createElementNS(NS, 'definedNames');
        const sh = wx.getElementsByTagNameNS(NS, 'sheets')[0];
        sh.parentNode.insertBefore(dn, sh.nextSibling);
      }
      const d = wx.createElementNS(NS, 'definedName');
      d.setAttribute('name', 'PCS_COLORS');
      d.setAttribute('hidden', '1');
      d.textContent = '"' + CLRK6.map(k => k + '=' + NP[k]).join(';') + '"';
      dn.appendChild(d);
    } else if (dn && !dn.getElementsByTagNameNS(NS, 'definedName').length) dn.parentNode.removeChild(dn);
    zip.file(
      'xl/workbook.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        new XMLSerializer().serializeToString(wx.documentElement),
      { createFolders: false },
    );
  }
  return { buf: await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }), n, from: OP0 };
}
/* ชุดสีที่ใบเช็คในชุด “ใบเช็คที่ใช้” ใช้อยู่ (อ่านจากไฟล์) */
let CLR = { P: null, k: 'orig', cur: null, done: null, sig: '' };
async function clrScan() {
  const sig = ckSig();
  if (CLR.cur && CLR.cur.sig === sig) return;
  const L = [];
  for (const f of TC) {
    let P0 = null;
    try {
      const z = await JSZip.loadAsync(f.buf.slice(0)),
        x = z.file('xl/workbook.xml');
      if (x) P0 = palOf(new DOMParser().parseFromString(await x.async('string'), 'application/xml'));
    } catch (_) {}
    L.push({ name: f.name, P: P0 || CLR0 });
  }
  CLR.cur = { sig, L };
  const g = new Map();
  for (const x of L) {
    const k = CLRK6.map(r => x.P[r]).join('');
    if (!g.has(k)) g.set(k, { P: x.P, n: 0 });
    g.get(k).n++;
  }
  CLR.cur.g = [...g.values()].sort((a, b) => b.n - a.n);
  if (!CLR.P) {
    const P0 = CLR.cur.g.length ? CLR.cur.g[0].P : CLR0;
    CLR.P = { ...P0 };
    CLR.k = Object.keys(CLRS).find(k => palEq(CLRS[k], P0)) || 'custom';
  }
}
const clrSt = () => {
  const n = TC.length,
    D = CLR.done && CLR.sig === ckSig() ? CLR.done : null;
  if (!n) return ['mu', '—', '', 'ยังไม่ได้เลือกใบเช็ค'];
  if (D) return ['ok', `${D.files.length} ไฟล์`, 'เปลี่ยนสีแล้ว', D.saved ? 'บันทึกแล้ว' : 'ยังไม่ได้บันทึก'];
  const g = CLR.cur && CLR.cur.sig === ckSig() ? CLR.cur.g : null;
  return [
    'mu',
    '—',
    '',
    g
      ? g.length === 1
        ? 'ใช้สี' +
          (palEq(g[0].P, CLR0)
            ? 'ตามใบเช็คเดิม'
            : palName(g[0].P) === 'สีที่เลือกเอง'
              ? 'ที่เลือกเอง'
              : ' “' + palName(g[0].P) + '”')
        : `ใช้สี ${g.length} แบบ`
      : 'ใช้สีตามใบเช็คเดิม',
  ];
};
function tvClrFig(P) {
  const c2 = palC2(P),
    row = (e, nm, d, y) =>
      `<tr class="r"><td class="e">${e}</td><td class="n"${y ? ` style="background:#${P.y}"` : ''}>${nm}</td><td class="${d ? 'd' : 'o'}">${d || ''}</td></tr>`;
  return `<table class="pcf" aria-label="ตัวอย่างใบเช็คในชุดสีที่เลือก"><colgroup><col style="width:66px"><col><col style="width:66px"></colgroup>
 <tr class="t"><td colspan="3" style="background:#${P.m}">PBTV 40Blue<small>คุณ A</small></td></tr>
 <tr class="s"><td></td><td>ถ่ายแล้ว 74 จาก 102 &nbsp; คงเหลือ 28</td><td class="p" style="color:#${P.m}">73%</td></tr>
 <tr class="k"><td colspan="3" style="background:#${P.c};color:#${P.m}">DGT000</td></tr>
 <tr><td colspan="3" style="background:#${c2};color:#1F3C66;text-align:right;font-size:10px">(4-3)</td></tr>
 <tr><td colspan="3" style="background:#${P.l};text-align:right;font-size:10px">สถานที่ตัวอย่าง</td></tr>
 <tr class="h"><td style="text-align:right">ออก</td><td>ชื่อหนัง</td><td style="text-align:center">วันที่ถ่าย</td></tr>
 <tr class="b" style="background:#${P.m}"><td style="text-align:right">1/11/2026</td><td></td><td></td></tr>
 ${row('', '#Content_A_15s', '3', 1)}${row('ออกวันที่ 10', 'A_30s', '1')}${row('', 'B_15s', '1')}${row('ออกวันที่ 16', 'C_30s', '')}
 <tr><td></td><td class="n" style="background:#${P.p}"></td><td style="background:#${P.p}"></td></tr>
 <tr class="b" style="background:#${P.g}"><td style="text-align:right">16/11/2026</td><td></td><td></td></tr>
 ${row('', 'D_30s', '17')}${row('ออกวันที่ 23', 'E_15s', '')}</table>`;
}
const tvClrMini = () => {
  const P = CLR.P || CLR0;
  return `<span class="pc-chips" style="transform:scale(1.6)">${CLRK6.map(r => `<i style="background:#${P[r]}"></i>`).join('')}</span>`;
};
function vClr() {
  if (TC.length && !(CLR.cur && CLR.cur.sig === ckSig()) && !CLR.scan) {
    CLR.scan = 1;
    clrScan()
      .catch(() => {})
      .finally(() => {
        CLR.scan = 0;
        view();
      });
  }
  const n = TC.length,
    P = CLR.P || CLR0,
    D = CLR.done && CLR.sig === ckSig() ? CLR.done : null,
    bad = clrBad(P),
    g = CLR.cur && CLR.cur.sig === ckSig() ? CLR.cur.g : null;
  if (!n) return '<p class="hint">เลือกใบเช็คในขั้นที่ 1 “ใบเช็คที่ใช้” ก่อน แล้วกลับมาเลือกสีที่นี่</p>';
  const cur = g
    ? `<p class="pc-cur">ใบเช็คชุดนี้ตอนนี้: ${g.map(x => `<span><span class="pc-chips">${CLRK6.map(r => `<i style="background:#${x.P[r]}"></i>`).join('')}</span>${esc(palName(x.P))} ${x.n} ไฟล์</span>`).join('')}</p>`
    : '';
  let res = '';
  if (D) {
    const sv = D.sv;
    res = D.bad
      ? alertHTML('er', 'บันทึกไม่ได้', `<p>${esc(D.bad)}</p>`)
      : alertHTML(
          'ok',
          `เปลี่ยนสีแล้ว ${D.files.length} ไฟล์ — ชุดสี “${esc(palName(D.P))}”`,
          `<p>${D.saved && sv ? `<b>บันทึกลงโฟลเดอร์ “${esc(sv.dir)}” แล้ว</b> (ทับ ${sv.ok - sv.neu} ไฟล์${sv.neu ? ` • ไฟล์ใหม่ ${sv.neu} ไฟล์` : ''}) — ไฟล์ก่อนเปลี่ยนสีอยู่ในโฟลเดอร์ สำรองก่อนเปลี่ยนสี/${esc(sv.day)}` : 'ยังไม่ได้บันทึก — กดบันทึกทับในโฟลเดอร์ใบเช็ค หรือดาวน์โหลด .zip'} • ใบเช็คชุดนี้ในระบบเป็นฉบับที่เปลี่ยนสีแล้ว</p>`,
        ) +
        `<div class="picb"><button class="btn primary" data-a="clrdl">${IC.dl}ดาวน์โหลดใบเช็คที่เปลี่ยนสีแล้ว (.zip)</button>${D.saved ? '' : CKDIR ? `<button class="btn secondary" data-a="clrsave">${IC.folder}บันทึกทับในโฟลเดอร์ “${esc(CKDIR.name)}”</button>` : `<button class="btn secondary" data-a="clrsave" data-k="pick">${IC.folder}บันทึกลงโฟลเดอร์ใบเช็ค…</button>`}${D.saved || CKDIR ? `<button class="linkb" data-a="clrsave" data-k="pick">${D.saved ? 'บันทึกไปโฟลเดอร์อื่นด้วย…' : 'บันทึกลงโฟลเดอร์อื่น…'}</button>` : ''}</div>`;
  }
  const same = g && g.length === 1 && palEq(g[0].P, P);
  return `${res}${cur}<p class="pc-l">ชุดสี</p><div class="pc-sets" role="group" aria-label="ชุดสี">${Object.entries(
    CLRS,
  )
    .map(
      ([k, x]) =>
        `<button class="pc-set${CLR.k === k ? ' on' : ''}" data-a="clrset" data-k="${k}" aria-pressed="${CLR.k === k}"><span class="pc-chips" aria-hidden="true">${['m', 'g', 'c', 'y'].map(r => `<i style="background:#${x[r]}"></i>`).join('')}</span><b>${x.t}</b>${k === 'orig' ? '<small>ค่าเริ่มต้น</small>' : ''}</button>`,
    )
    .join('')}</div>
 <p class="pc-l">ปรับทีละสี<small>กดที่ช่องสีเพื่อเลือกเอง</small></p>
 <ul class="pc-roles">${CLRR.map(([r, t, d]) => `<li><label class="pc-sw" style="background:#${P[r]}"><input type="color" class="pc-in" data-k="${r}" value="#${P[r].toLowerCase()}" aria-label="เลือก${t}"></label><span><b>${t}</b><small>${d}</small></span><code>#${P[r]}</code></li>`).join('')}
 <li class="pc-fix"><span class="pc-lk" aria-hidden="true"><i style="background:#000"></i><i style="background:#fff"></i><i style="background:#E00000"></i></span><span><b>ไม่เปลี่ยน: ช่องถ่ายแล้ว (ดำ เลขขาว) และ “ออกวันที่” ตัวแดง</b><small>ระบบใช้ช่องดำเลขขาวนับว่าจอไหนถ่ายแล้ว</small></span><span class="pc-x">ล็อกไว้</span></li></ul>
 ${bad.length ? `<ul class="pc-bad" role="alert">${bad.map(x => `<li>${esc(x)}</li>`).join('')}</ul>` : ''}
 <div class="tsb"><button class="btn ${D ? 'secondary' : 'primary'}" data-a="clrapply" ${bad.length || same ? 'disabled' : ''}>${IC.pal}${same ? 'ใบเช็คชุดนี้ใช้สีนี้อยู่แล้ว' : `เปลี่ยนสีใบเช็ค ${n} ไฟล์`}</button></div>
 <p class="hint">กดแล้วระบบเปลี่ยนสีในใบเช็คชุดนี้ก่อน แล้วค่อยเลือกบันทึกทับ (ไฟล์เดิมเก็บไว้ในโฟลเดอร์ “สำรองก่อนเปลี่ยนสี”) หรือดาวน์โหลด .zip • ระบบจดชุดสีไว้ในไฟล์ด้วย เติมครั้งต่อไป แถบวันที่ใหม่ใช้สีเดียวกัน ทุกเครื่อง • ชื่อหนัง ตัวเลข สูตร และวันที่ถ่ายไม่เปลี่ยน</p>`;
}
const clrTxt = D =>
  [
    'รายงานเปลี่ยนสีใบเช็ค',
    'ชุดสี: ' + palName(D.P) + ' (' + CLRK6.map(k => k + '=#' + D.P[k]).join(' ') + ')',
    ...D.files.map(x => `${x.name}: จาก “${palName(x.from)}” เปลี่ยน ${x.n} จุด`),
  ].join('\n');
/* ===== 4.8: หน้ารายละเอียด ใบเปล่าเดือนใหม่ / จอใหม่ / ฐานข้อมูลจอ ===== */
function vBlank() {
  const B = BLK && BLK.sig === ckSig() ? BLK : null;
  let b = '';
  if (!B)
    b = `<p class="hint">ใช้ตอนขึ้นเดือนใหม่: เลือกใบเช็คเดือนล่าสุดของทุกคนในขั้น “ใบเช็คที่ใช้” ด้านบน (เช่น เปิดทั้งโฟลเดอร์ 10 OCT 26 / 16-30) แล้วกดปุ่มด้านล่าง ระบบทำสำเนาใหม่ทุกไฟล์ ชื่อไฟล์เดิม — ทุกชีตจอล้างตั้งแต่แถบวันที่แถวแรกลงไป (รายชื่อหนัง แถบวันที่ “ออกวันที่” วันที่ถ่าย และสีพื้น) เก็บหัวตาราง จอ รหัส Format สถานที่ และสูตรไว้ แบบเดียวกับใบเปล่าที่ทำเอง • <b>แถบวันที่แรกใส่วันที่ 1 ของเดือนใหม่ให้</b> (เช่น 1/11/2026) ไม่ต้องตั้งเอง • ชีต Analysis และชีตอื่นไม่แตะ • ไฟล์เดิมไม่ถูกแก้</p><div class="picb"><button class="btn primary" data-a="blkmake">${IC.fillI}ทำใบเปล่าจากใบเช็ค ${TC.length} ไฟล์</button></div><p class="hint">จอของแต่ละคนเป็นไปตามใบเช็คที่เลือก ถ้ามีจอย้ายคนหรือจอใหม่ ตรวจได้ที่ “จอใหม่ / ฐานข้อมูลจอ”</p>`;
  else {
    const rows = B.res
      .map(r => {
        const nt = r.rep
          .filter(x => !/^ล้างตั้งแต่/.test(x[1]))
          .map(x => x[0] + ': ' + x[1])
          .join(' • ');
        return `<tr><td>${esc(r.name)}</td><td>${r.blob ? r.n : '–'}</td><td>${r.mx ? thd(s2d(r.mx)) : '–'}</td><td class="${r.blob ? '' : 'bad'}">${esc(nt || (r.blob ? 'ล้างครบทุกชีตจอ' : 'ไม่พบชีตจอที่มีแถบวันที่ — ไม่ได้ทำ'))}</td></tr>`;
      })
      .join('');
    b = `${vBlankAdd(B)}${B.sv ? alertHTML('ok', `บันทึกใบเปล่า ${B.sv.ok} ไฟล์ลงโฟลเดอร์ “${esc(B.sv.dir)}” แล้ว`, `<p>${B.sv.ow ? `เขียนทับ ${B.sv.ow} ไฟล์ (ไฟล์เดิมเก็บไว้ในโฟลเดอร์ สำรองก่อนทำใบเปล่า) • ` : ''}เริ่มเดือนใหม่: ใส่ใบเช็คจากโฟลเดอร์นี้ในขั้นที่ 3 แล้วเติมตามปกติ</p>`) : B.ok ? alertHTML('wr', `ใบเปล่า${B.mon ? 'เดือน ' + esc(B.mon) : ''} พร้อมแล้ว ${B.ok} ไฟล์ — ยังไม่ได้บันทึก`, `${B.d1 ? `<p>แถบวันที่แรกของทุกชีตจอใส่วันที่ <b>${thd(s2d(B.d1))}</b> แล้ว</p>` : ''}<p>${FSA ? 'กด “บันทึกลงโฟลเดอร์ใหม่” แล้วเลือกโฟลเดอร์ของเดือนใหม่ (สร้างโฟลเดอร์ว่างไว้ก่อน เช่น 11 NOV 26 / 1-15) หรือ' : 'กด'}ดาวน์โหลดเป็น .zip</p>`) : alertHTML('er', 'ทำใบเปล่าไม่ได้', '<p>ไม่พบชีตจอที่มีแถบวันที่ในไฟล์ที่เลือก</p>')}
 <div class="cmpw"><table class="cmpt"><thead><tr><th>ไฟล์</th><th>ชีตที่ล้าง</th><th>วันที่ล่าสุดในใบเดิม</th><th>หมายเหตุ</th></tr></thead><tbody>${rows}</tbody></table></div>
 <div class="picb">${B.ok && FSA ? `<button class="btn primary" data-a="blksave">${IC.save}บันทึกลงโฟลเดอร์ใหม่</button>` : ''}${B.ok ? `<button class="btn ${FSA ? 'secondary' : 'primary'}" data-a="blkdl">${IC.dl}ดาวน์โหลดใบเปล่า (.zip)</button>` : ''}<button class="linkb" data-a="blkmake">ทำใหม่</button></div>`;
  }
  return `<section class="pic cmp"><h3>${IC.fillI}ใบเปล่าเดือนใหม่</h3>${b}</section>`;
}
const blkFiles = B =>
  B.res
    .filter(r => r.blob)
    .map(r => {
      if (!r.nd) {
        try {
          r.nd = sheetNeeds(u8buf(r.blob), r.name);
        } catch (_) {
          r.nd = { S: [] };
        }
      }
      return { name: r.name, buf: u8buf(r.blob), nd: r.nd };
    });
/* 5.4: ใบเปล่าเดือนใหม่ — จอที่อยู่ในใบของคนอื่นตามฐานข้อมูลจอ ย้ายให้ก่อนบันทึก */
/* 5.5.3: สรุปสิ่งที่ระบบแก้ให้หลังย้ายจอ */
const mvLine = m =>
  m.unk
    ? `<b>${esc(m.code)}</b> เอาออกจาก ${esc(m.from)} (ชีต ${esc(m.fsn)}) — ไม่มีในฐานข้อมูล`
    : m.out
      ? `<b>${esc(m.code)}</b> เอาออกจาก ${esc(m.from)} (ชีต ${esc(m.fsn)}) — เป็นของ${esc(m.who)}`
      : `<b>${esc(m.code)}</b> ${esc(m.from)} → ${esc(m.to)} (ชีต ${esc(m.tsn)})`; /* 5.5.4 */
const postTxt = P => {
  if (!P || !P.length) return '';
  const mk = P.filter(x => x.made && x.made.length).map(
      x => esc(x.name.replace(/\.xls[xm]$/i, '')) + ' › ' + esc(x.made.join(', ')),
    ),
    ex = P.filter(x => x.ex && x.ex.length).map(
      x =>
        esc(x.name.replace(/\.xls[xm]$/i, '')) +
        ' › ' +
        x.ex.map(e => `${esc(e.code)} (ชีต ${esc(e.sheet)})`).join(', '),
    ),
    h = P.filter(x => x.hid && x.hid.length).map(
      x => esc(x.name.replace(/\.xls[xm]$/i, '')) + ' › ' + esc(x.hid.join(', ')),
    ),
    dl = P.filter(x => x.del && x.del.length).map(
      x => esc(x.name.replace(/\.xls[xm]$/i, '')) + ' › ' + esc(x.del.join(', ')),
    ),
    rm = P.reduce((t, x) => t + (x.rm || 0), 0),
    ad = P.reduce((t, x) => t + (x.add || 0), 0),
    fx = P.reduce((t, x) => t + (x.fix || 0), 0),
    bad = P.filter(x => x.ana);
  return (
    (mk.length
      ? `<br>สร้างชีตใหม่ให้ (คัดลอกแบบจากชีตในใบเดียวกัน ไม่มีปุ่ม Add / Send): ${mk.join(' • ')}`
      : '') +
    (ex.length
      ? `<br>เพิ่มจอที่ขาดลงชีตเดียวกันให้ด้วย (ฐานข้อมูลบอกว่าเป็นจอของคนนี้ • ชีตจึงไม่ว่าง): ${ex.join(' • ')}`
      : '') +
    (dl.length ? `<br>ชีตที่ไม่เหลือจอ ลบออกให้: ${dl.join(' • ')}` : '') +
    (h.length ? `<br>ชีตที่ไม่เหลือจอ ซ่อนไว้ให้ (ลบไม่ได้ เพราะมีสูตรอ้างชีตนี้): ${h.join(' • ')}` : '') +
    (rm || ad
      ? `<br>ชีต Analysis แก้ให้แล้ว: เอาแถวจอที่ออก ${rm} แถว • เพิ่มแถวจอที่เข้ามา ${ad} แถว • ช่วง TOTAL ตามแถวใหม่`
      : '') +
    (fx
      ? `<br>แก้สูตรคะแนน (Score) ในชีต Analysis ${fx} แถว ให้ชี้ช่อง % ของจอนั้น: ${P.filter(
          x => x.fixes && x.fixes.length,
        )
          .map(x => esc(x.name.replace(/\.xls[xm]$/i, '')) + ' › ' + esc(x.fixes.map(z => z.code).join(', ')))
          .join(' • ')}`
      : '') +
    (bad.length ? `<br>${bad.map(x => esc(x.name) + ': ' + esc(x.ana)).join(' • ')}` : '')
  );
};
function vBlankMove(B) {
  if (!sdb() || !B.ok) return '';
  const M = B.mplan || (B.mplan = sdbMovePlan(blkFiles(B), (B.moved && B.moved.no) || [])),
    D = B.moved;
  let h = '';
  if (D)
    h += alertHTML(
      D.go.length ? 'ok' : 'wr',
      D.go.length ? `ย้ายจอในใบเปล่าแล้ว ${D.go.length} จอ` : 'ย้ายจอไม่ได้',
      `<p>${D.go.map(mvLine).join('<br>') || '–'}${D.no.length ? `<br>ย้ายไม่ได้: ${D.no.map(m => `<b>${esc(m.code)}</b> ${esc(m.why)}`).join(' • ')}` : ''}${postTxt(D.post)}</p>`,
    );
  if (M.mv.length || M.skip.length)
    h += alertHTML(
      'wr',
      `มี ${M.mv.length + M.skip.length} จออยู่ในใบของคนอื่นตามฐานข้อมูลจอ`,
      `<ul>${M.mv.map(m => (m.out ? `<li><b>${esc(m.code)}</b> ${esc(m.loc)} อยู่ใน <b>${esc(m.from)}</b> (ชีต ${esc(m.fsn)}) → เอาออก (ฐานข้อมูลบอกว่าเป็นของ${esc(m.who)} • ${esc(m.why0)})</li>` : `<li><b>${esc(m.code)}</b> ${esc(m.loc)} อยู่ใน <b>${esc(m.from)}</b> (ชีต ${esc(m.fsn)}) → ย้ายไปต่อท้ายชีต ${esc(m.tsn)} ใน <b>${esc(m.to)}</b></li>`)).join('')}${M.skip.map(z => `<li><b>${esc(z.code)}</b> ใน <b>${esc(z.from)}</b> — ${esc(z.why)} ย้ายเองในใบเช็ค</li>`).join('')}</ul><p>ระบบเอาจอออกจากใบเดิม แล้วเพิ่มต่อท้ายชีตแพคเดียวกันในใบของคนที่ฐานข้อมูลระบุ (หัวตารางใช้แบบของจอสุดท้ายในชีต ใส่รหัส Format และสถานที่ของจอ) • ใบของคนใหม่ไม่ต้องอยู่ในชุดนี้ก็ได้: ระบบเอาจอออกจากใบนี้ แล้วใบของคนใหม่ได้จอตอนกด “เพิ่มจอที่ขาด” • จอสุดท้ายของชีตย้ายได้ ชีตที่ไม่เหลือจอลบออกให้ • ชีต Analysis แก้แถวให้ด้วย</p>${M.mv.length ? `<div class="picb"><button class="btn primary" data-a="blkmove">ย้ายจอตามฐานข้อมูล (${M.mv.length} จอ)</button></div>` : ''}`,
    );
  return h;
}
function vBlankAdd(B) {
  return vBlankMove(B) + vBlankAdd0(B);
}
function vBlankAdd0(B) {
  if (!sdb())
    return B.ok
      ? '<p class="hint">ใส่ไฟล์ฐานข้อมูลจอที่ “จอใหม่ / ฐานข้อมูลจอ” (การ์ดด้านล่าง) ระบบจะบอกและเพิ่มจอที่ใบเปล่ายังขาดให้ได้ก่อนบันทึก</p>'
      : '';
  const P = B.plan || (B.plan = sdbAddPlan(blkFiles(B))),
    n = P.reduce((t, x) => t + x.adds.length, 0),
    sk = P.flatMap(x => x.skip.map(s => [x.name, s])),
    D = B.added || [];
  const li = D.length
    ? `<p class="hint">เพิ่มแล้ว: ${D.map(d => `<b>${esc(d.name)}</b> ${esc(d.ok.map(a => a.code + ' (ชีต ' + a.sheet + ')').join(', '))}${d.bad.length ? ' • เพิ่มไม่ได้: ' + esc(d.bad.map(z => z[1]).join(' / ')) : ''}`).join(' • ')}</p>`
    : '';
  if (!n && !sk.length)
    return D.length
      ? alertHTML(
          'ok',
          'เพิ่มจอที่ขาดแล้ว',
          li + '<p>ใบเปล่าทุกไฟล์มีจอครบตามฐานข้อมูล (เฉพาะจอ DGT / ID) — กดบันทึกด้านล่าง</p>',
        )
      : alertHTML(
          'ok',
          'ใบเปล่ามีจอครบตามฐานข้อมูลจอ',
          `<p>เทียบกับ “${esc(sdb().name)}” (เฉพาะจอ DGT / ID)</p>`,
        );
  return alertHTML(
    'wr',
    `ใบเปล่ายังขาดจอ ${n + sk.length} จอ ตามฐานข้อมูลจอ`,
    `${li}<ul>${P.flatMap(x => x.adds.map(a => `<li><b>${esc(x.name)}</b> ขาด <b>${esc(a.code)}</b> ${esc(a.loc)} → เพิ่มต่อท้ายชีต ${esc(a.sn)}</li>`)).join('')}${sk.map(([nm, s]) => `<li><b>${esc(nm)}</b> ขาด <b>${esc(s.code)}</b> — ${esc(s.why)} ใส่เองในใบเช็ค</li>`).join('')}</ul><p>ระบบเพิ่มจอต่อท้ายชีตแพค ใช้หัวตารางแบบเดียวกับจอสุดท้ายในชีต แล้วใส่รหัส Format และสถานที่ของจอใหม่ (ชีตแบบบล็อกจอ 3 คอลัมน์ รหัสจอแถว 10 หรือ 11) • จอที่อยู่ในใบของคนอื่น ย้ายได้ที่กล่องด้านบน</p>${n ? `<div class="picb"><button class="btn primary" data-a="blkadd">เพิ่มจอที่ขาดลงใบเปล่า (${n} จอ)</button></div>` : ''}`,
  );
}
/* 5.5.11: สูตรคะแนนในชีต Analysis */
function vAnaFix() {
  const A = SDA && SDA.sig === ckSig() && SDA.kind === 'fix' ? SDA : null,
    Q = ANQ && ANQ.sig === ckSig() ? ANQ.r : null;
  let h = '';
  if (A)
    h += alertHTML(
      A.sv ? 'ok' : 'wr',
      A.sv
        ? `บันทึกใบเช็คที่${esc(sdaWhat(A))}แล้ว ${sdaL(A).length} ไฟล์ลงโฟลเดอร์ “${esc(A.sv.dir)}”`
        : `แก้สูตรคะแนนแล้ว ${A.n} แถว (${A.names.length} ไฟล์) — ยังไม่ได้บันทึก`,
      `<p>${A.fx.map(x => `<b>${esc(x.name)}</b> ${esc(x.fixes.map(z => z.code).join(', '))}`).join('<br>') || '–'}${A.sv ? ` • ไฟล์เดิมเก็บไว้ในโฟลเดอร์ ${esc(A.sv.bk || sdaBk(A))}/${esc(A.sv.day)}` : ''}</p>${sdaBtns(A)}`,
    );
  if (!Q) return h + (ANQ && ANQ.run ? '<p class="hint">กำลังตรวจสูตรคะแนนในชีต Analysis …</p>' : '');
  const fx = Q.filter(x => x.fixes.length),
    nb = Q.flatMap(x => x.bad.map(b => [x.name, b])),
    n = fx.reduce((t, x) => t + x.fixes.length, 0);
  if (!n && !nb.length)
    return h + (A ? '' : '<p class="hint">ชีต Analysis: สูตรคะแนน (Score) ชี้ช่อง % ของจอถูกช่องทุกไฟล์</p>');
  return (
    h +
    `<div class="cmpg g-fix"><h4>สูตรคะแนนในชีต Analysis เสีย<span>${n + nb.length}</span></h4><p class="hint">ช่อง Score ขึ้น #REF! หรือชี้ไปช่องของจออื่น (มักเกิดตอนลบ / ย้ายชีตหรือคอลัมน์ใน Excel) — ระบบแก้ให้ชี้ช่อง % (ผลวิเคราะห์ข้อมูลงาน) ของจอนั้นในชีต • แก้แค่สูตรในชีต Analysis ไม่แตะหนังที่เติมไว้ ใช้ได้ทั้งใบเปล่าและใบที่เติมแล้ว</p><ol class="cmpl">${fx.flatMap(x => x.fixes.map(z => `<li><b>${esc(z.code)}</b> ${esc(x.name)}<span class="do">${esc(z.from)} → ${esc(z.to)}${z.was ? ` (เดิม${esc(z.was)})` : ''}</span></li>`)).join('')}${nb.map(([nm, b]) => `<li><b>${esc(b.code)}</b> ${esc(nm)}<span class="do">${esc(b.f)} ${esc(b.why)} — แก้เองในชีต Analysis (ลบแถว หรือใส่จอในชีต)</span></li>`).join('')}</ol>${n ? `<div class="picb"><button class="btn primary" data-a="anafix">แก้สูตรคะแนนให้ (${n} แถว)</button></div>` : ''}</div>`
  );
}
let ANQ = null; /* 5.5.11: ผลตรวจสูตรคะแนน {sig, r:[{name, fixes, bad}]} */
async function anaRun() {
  if (!TC.length) {
    ANQ = null;
    return;
  }
  const sig = ckSig();
  if (ANQ && ANQ.sig === sig) return;
  ANQ = { sig: '', run: 1, r: null };
  const r = [];
  for (const f of TC) {
    await new Promise(z => setTimeout(z, 0));
    if (!f.nd) {
      try {
        f.nd = sheetNeeds(f.buf, f.name);
      } catch (_) {
        f.nd = { S: [] };
      }
    }
    let P = null;
    try {
      P = await wbPost(f.buf, { sm: f.nd && f.nd.SM, tidy: false });
    } catch (_) {
      P = null;
    }
    if (P && ((P.fixes || []).length || (P.anaBad || []).length))
      r.push({ name: f.name, fixes: P.fixes || [], bad: P.anaBad || [] });
  }
  ANQ = { sig, r };
}
function vSdbAdd() {
  const A =
    SDA && SDA.sig === ckSig() && SDA.kind !== 'fix' && SDA.kind !== 'new' && SDA.kind !== 'loc' ? SDA : null;
  /* 5.5.90: ผลใส่จอใหม่แสดงในกล่องจอใหม่ */ let h = '';
  if (A && A.kind === 'move')
    h += alertHTML(
      A.sv ? 'ok' : 'wr',
      A.sv
        ? `บันทึกใบเช็คที่${esc(sdaWhat(A))}แล้ว ${sdaL(A).length} ไฟล์ลงโฟลเดอร์ “${esc(A.sv.dir)}”`
        : A.newf
          ? `สร้าง ${esc(A.newf.name)} แล้ว — ยังไม่ได้บันทึก`
          : `ย้ายจอแล้ว ${A.go.length} จอ — ยังไม่ได้บันทึก`,
      `<p>${A.newf ? `<b>${esc(A.newf.name)}</b> ใบเปล่าใหม่ แบบจากใบ ${esc(A.newf.from)} • จอ ${A.newf.n} จาก ${A.newf.want} จอในฐานข้อมูล${A.newf.bad.length ? ' • ใส่ไม่ได้: ' + esc(A.newf.bad.join(' / ')) + ' (ใส่เองในใบเช็ค)' : ''}<br>` : ''}${A.go.map(mvLine).join('<br>') || '–'}${A.no.length ? `<br>ย้ายไม่ได้: ${A.no.map(m => `<b>${esc(m.code)}</b> ${esc(m.why)}`).join(' • ')}` : ''}${postTxt(A.post)}${A.sv ? ` • ไฟล์เดิมเก็บไว้ในโฟลเดอร์ ${esc(A.sv.bk || sdaBk(A))}/${esc(A.sv.day)}` : ''}</p>${sdaBtns(A)}`,
    );
  else if (A)
    h += alertHTML(
      A.sv ? 'ok' : 'wr',
      A.sv
        ? `บันทึกใบเช็คที่${esc(sdaWhat(A))}แล้ว ${sdaL(A).length} ไฟล์ลงโฟลเดอร์ “${esc(A.sv.dir)}”`
        : `เพิ่มจอแล้ว ${A.done.reduce((t, d) => t + d.ok.length, 0)} จอ — ยังไม่ได้บันทึก`,
      `<p>${A.done.map(d => `<b>${esc(d.name)}</b> ${esc(d.ok.map(a => a.code + ' (ชีต ' + a.sheet + ')').join(', ') || '–')}${(d.made || []).length ? ' • สร้างชีตใหม่: ' + esc(d.made.join(', ')) : ''}${d.fix ? ' • แก้สูตรคะแนนในชีต Analysis ' + d.fix + ' แถว' : ''}${d.bad.length ? ' • เพิ่มไม่ได้: ' + esc(d.bad.map(z => z[1]).join(' / ')) : ''}`).join('<br>')}${A.sv ? ` • ไฟล์เดิมเก็บไว้ในโฟลเดอร์ ${esc(A.sv.bk || sdaBk(A))}/${esc(A.sv.day)}` : ''}</p>${sdaBtns(A)}`,
    );
  const PX = PICX && PICX.sig === ckSig() ? PICX : null,
    blank = !!PX && PX.res.filter(r => !r.blank).length < TC.length,
    FN = PX
      ? PX.res.filter(r => !r.blank).map(r => r.name)
      : []; /* 5.5.5: ใบที่เติมแล้วระบบไม่แก้อยู่แล้ว (ทีละชีต) */
  if (!blank)
    return (
      h +
      (A
        ? ''
        : '<p class="hint">ย้ายจอตามฐานข้อมูล และเพิ่มจอที่ขาด ทำให้อัตโนมัติได้เฉพาะใบเปล่า (ตอนทำใบเปล่าเดือนใหม่ หรือเปิดโฟลเดอร์ใบเปล่าของเดือนใหม่ไว้ในขั้น “ใบเช็คที่ใช้”) • ใบที่เติมแล้ว ให้เพิ่มจอเองในใบเช็ค</p>')
    );
  if (FN.length)
    h += `<p class="hint">ใบที่เติมแล้ว ${FN.length} ไฟล์ ระบบไม่ย้าย / ไม่เพิ่มจอในใบเหล่านี้: ${esc(FN.join(', '))}</p>`;
  {
    const O = sdbOps(),
      M = O.M,
      MV = O.mv,
      nNo = M.mv.filter(m => SDX.no.has(sdbKy(m.from, m.code))).length; /* 5.4 • 5.5.8: ตามที่เลือก */
    if (MV.length || M.skip.length || nNo)
      h += `<div class="cmpg g-fix"><h4>${MV.some(m => m.unk) ? 'ย้าย / เอาจอออก' : 'ย้ายจอตามฐานข้อมูลจอ'}<span>${MV.length}</span></h4><ol class="cmpl">${MV.map(m => (m.unk ? `<li><b>${esc(m.code)}</b><span class="do">เอาออกจาก ${esc(m.from)} (ชีต ${esc(m.fsn)}) — ไม่มีในฐานข้อมูล (เลือกเอาออก)</span></li>` : m.out ? `<li><b>${esc(m.code)}</b> ${esc(m.loc)}<span class="do">เอาออกจาก ${esc(m.from)} (ชีต ${esc(m.fsn)}) — ฐานข้อมูลบอกว่าเป็นของ${esc(m.who)} • ${esc(m.why0)}</span></li>` : `<li><b>${esc(m.code)}</b> ${esc(m.loc)}<span class="do">ย้ายจาก ${esc(m.from)} (ชีต ${esc(m.fsn)}) ไป ${esc(m.to)} (${m.mk ? `สร้างชีต “${esc(m.tsn)}” ใหม่` : `ต่อท้ายชีต ${esc(m.tsn)}`})</span></li>`)).join('')}${M.skip.map(z => `<li><b>${esc(z.code)}</b><span class="do">${esc(z.from)}: ${esc(z.why)} — ย้ายเองในใบเช็ค</span></li>`).join('')}</ol>${nNo ? `<p class="hint">เก็บไว้ ไม่ย้าย ${nNo} จอ ตามที่เลือกในรายการไฟล์ด้านบน</p>` : ''}${MV.length ? `<div class="picb"><button class="btn primary" data-a="sdbmove">${MV.some(m => m.unk) ? 'ย้าย / เอาจอออก' : 'ย้ายจอตามฐานข้อมูล'} (${MV.length} จอ)</button></div><p class="hint">เอาจอออกจากใบเดิม แล้วเพิ่มต่อท้ายชีตแพคเดียวกันในใบของคนที่ฐานข้อมูลระบุ (หัวตารางใช้แบบของจอสุดท้ายในชีต) • ใบของคนใหม่ไม่ต้องอยู่ในชุดนี้ก็ได้: ระบบเอาจอออกจากใบนี้ แล้วใบของคนใหม่ได้จอตอนกด “เพิ่มจอที่ขาด” • จอสุดท้ายของชีตย้ายได้ ชีตที่ไม่เหลือจอลบออกให้ • ชีต Analysis แก้แถวให้ด้วย • ยังไม่แก้ไฟล์ในเครื่องจนกว่าจะกดบันทึก (ไฟล์เดิมเก็บไว้ในโฟลเดอร์ สำรองก่อนย้ายจอ)</p>` : ''}</div>`;
  }
  const O2 = sdbOps(),
    P = O2.P,
    n = O2.P2.reduce((t, x) => t + x.adds.length, 0),
    n0 = P.reduce((t, x) => t + x.adds.length, 0),
    sk = P.flatMap(x => x.skip.map(z => [x.name, z])); /* 5.5.8: n = ที่เลือกเพิ่ม */
  if (n0 || sk.length)
    h += `<div class="cmpg g-fix"><h4>เพิ่มจอที่ขาดลงใบเปล่า<span>${n}</span></h4><ol class="cmpl">${P.flatMap(x => x.adds.map(a => `<li><b>${esc(a.code)}</b> ${esc(a.loc)}<span class="do">${SDX.no.has(sdbKy(x.name, a.code)) ? `ไม่เพิ่ม (เลือกไว้) — ${esc(x.name)}` : a.mk ? `สร้างชีต “${esc(a.sn)}” ใหม่ใน ${esc(x.name)} (แบบจากชีต ${esc(a.mk)}) แล้วเพิ่มจอ` : `เพิ่มต่อท้ายชีต ${esc(a.sn)} ใน ${esc(x.name)}`}</span></li>`)).join('')}${sk.map(([nm, z]) => `<li><b>${esc(z.code)}</b><span class="do">${esc(nm)}: ${esc(z.why)} ใส่เองในใบเช็ค</span></li>`).join('')}</ol>${n ? `<div class="picb"><button class="btn primary" data-a="sdbadd">เพิ่มจอที่ขาดลงใบเปล่า (${n} จอ)</button></div>` : ''}</div>`;
  return h;
}
function vSdb() {
  const D = sdb(),
    Q = D && SDQ && SDQ.sig === sdbSig() ? SDQ.r : null,
    pl = DB.length > 0;
  let b = '';
  b += vNs(); /* 5.5.90 */
  b += D
    ? vNsDbBar(D) +
      (Q
        ? ''
        : '<div class="picb"><button class="btn secondary" data-a="sdbrun">ตรวจใบเช็คกับฐานข้อมูล</button></div>')
    : `<p class="hint nw-or">หรือใส่ไฟล์ฐานข้อมูลจอจากบริษัท (Excel ที่มีชีต Data Base: Code / Location / New package / Format / รายชื่อคนรับผิดชอบ) ครั้งเดียว ระบบจำไว้ในเครื่องนี้</p>${drop('sdb', 'ลากไฟล์ฐานข้อมูลจอมาวางที่นี่', 'ไฟล์ Excel (.xlsx) หรือคลิกเพื่อเลือกไฟล์', '.xlsx,.xlsm,.xls', 'drop-sdb', true)}`;
  if (D && Q) {
    const M = Q.filter(x => x.who || x.gone),
      bad = M.filter(x => x.miss.length || x.moved.length || (x.unk || []).length),
      ok = M.filter(x => !x.miss.length && !x.moved.length && !(x.unk || []).length),
      nu = M.reduce((t, x) => t + (x.unk || []).length, 0),
      un = Q.filter(x => !x.who && !x.gone),
      nm = bad.reduce((t, x) => t + x.miss.length, 0),
      nv = bad.reduce((t, x) => t + x.moved.length, 0);
    const seen = new Set(M.filter(x => x.who).map(x => sdbP(x.name))),
      left = [...new Map(D.rows.filter(r => !seen.has(r.p)).map(r => [r.p, sdbW(r.w)])).values()];
    const O = sdbOps(),
      tg = (kind, key, on, a, b) =>
        O.blank
          ? `<span class="seg xs" role="radiogroup" aria-label="เลือก">${[
              [1, a],
              [0, b],
            ]
              .map(
                ([v, t]) =>
                  `<button role="radio" aria-checked="${!!v === on}" class="${!!v === on ? 'on' : ''}" data-a="sdbx" data-k="${v}|${kind}|${esc(key)}">${t}</button>`,
              )
              .join('')}</span>`
          : ''; /* 5.5.8 */
    const canA = (n, c) => O.P.some(x => x.name === n && x.adds.some(a => sdbK(a.code) === sdbK(c))),
      canM = (n, c) => O.M.mv.find(m => m.from === n && sdbK(m.code) === sdbK(c));
    const getA = (n, c) => {
        for (const x of O.P)
          if (x.name === n) {
            const a = x.adds.find(a => sdbK(a.code) === sdbK(c));
            if (a) return a;
          }
        return null;
      },
      tag = (t, c) => `<span class="rtag ${c || ''}">${t}</span>`; /* 5.5.9: คำอธิบายภาษาคน */
    const atLine = (r, x) => {
      const m = O.M.mv.find(q => q.from === r.at && sdbK(q.code) === sdbK(r.c));
      return m && SDX.no.has(sdbKy(r.at, r.c))
        ? ` — ตอนนี้อยู่ในใบ ${esc(r.at)} (เลือกเก็บไว้ที่ใบนั้น)`
        : m
          ? ` — ตอนนี้อยู่ในใบ ${esc(r.at)} จะย้ายมาให้เมื่อกดปุ่มย้ายจอด้านล่าง`
          : ` — ตอนนี้อยู่ในใบ ${esc(r.at)}`;
    };
    const li = x =>
      `<li><b>${esc(x.name)}</b> <small>${x.who ? esc(x.who) : esc(x.gone) + ' ไม่อยู่ในตารางถ่ายงานแล้ว — จอในใบนี้ย้ายไปใบของคนที่ตารางให้ได้'} • จอในใบ ${x.n}</small><span class="do">${[
        ...x.miss.map(r => {
          const k = sdbKy(x.name, r.c),
            a = !r.at && getA(x.name, r.c);
          return (
            `${tag('ขาด', 'r')} <b>${esc(r.c)}</b> ${esc(r.loc)} (${esc(r.pk || 'ไม่ระบุแพค')}) — ตารางให้${esc(x.who)} แต่ใบนี้ยังไม่มี${r.at ? atLine(r, x) : pl && r.pl ? ' • มีหนังใน Playlist วันนี้' : ''}${a && a.mk ? ` • ใบนี้ไม่มีชีต ${esc(XN[xKd(a.k)] || a.sn)} ระบบสร้างชีต “${esc(a.sn)}” ให้ (แบบจากชีต ${esc(a.mk)})` : ''}` +
            (a ? tg('a', k, !SDX.no.has(k), 'เพิ่มเข้าใบนี้', 'ไม่เพิ่ม') : '')
          );
        }),
        ...x.moved.map(r => {
          const k = sdbKy(x.name, r.c),
            m = canM(x.name, r.c);
          return (
            `${tag('เป็นของคนอื่นแล้ว', 'y')} <b>${esc(r.c)}</b> (ชีต ${esc(r.sn)}) — ตารางให้${esc(r.to)}แล้ว${m && m.out ? ` • ไม่ได้เปิดใบ${esc(r.to)} จึงเอาออกจากใบนี้ได้อย่างเดียว` : ''}${m && m.mk ? ` • ใบ${esc(r.to)}ไม่มีชีตนี้ ระบบสร้างชีต “${esc(m.tsn)}” ให้` : ''}` +
            (m
              ? tg(
                  'm',
                  k,
                  !SDX.no.has(k),
                  m.out ? 'เอาออกจากใบนี้' : 'ย้ายไปใบ' + esc(r.to),
                  'เก็บไว้ในใบนี้',
                )
              : '')
          );
        }),
        ...(x.unk || []).map(r => {
          const k = sdbKy(x.name, r.c);
          return (
            `${tag('ไม่มีในตาราง', 'g')} <b>${esc(r.c)}</b> (ชีต ${esc(r.sn)}) — ตารางถ่ายงานไม่มีรหัสนี้ อาจเลิกใช้แล้ว หรือยังไม่ได้ใส่ในตาราง` +
            (O.blank ? tg('u', k, SDX.rm.has(k), 'เอาออกจากใบนี้', 'เก็บไว้') : ' (ระบบไม่ย้าย ไม่เอาออก)')
          );
        }),
      ]
        .map(t => `<span class="ln">${t}</span>`)
        .join('')}</span></li>`;
    b +=
      (bad.length
        ? alertHTML(
            'wr',
            `ต้องดู ${(nm + nv + nu).toLocaleString()} จอ ใน ${bad.length} ไฟล์`,
            `<p>${nm ? `ขาด ${nm} จอ = ตารางถ่ายงานให้คนนี้ แต่ใบเช็คยังไม่มี (จอนี้จะไม่ถูกเติม) ` : ''}${nv ? `${nm ? '• ' : ''}เป็นของคนอื่นแล้ว ${nv} จอ = ใบเช็คยังมีจอที่ตารางให้คนอื่นแล้ว` : ''}${nu ? `${nm || nv ? ' • ' : ''}ไม่มีในตาราง ${nu} จอ = ใบเช็คมีจอนี้ แต่ตารางถ่ายงานไม่มีรหัสนี้` : ''}</p>`,
          )
        : alertHTML(
            'ok',
            `ใบเช็คที่ตรวจได้ ${M.length} ไฟล์ ตรงกับฐานข้อมูล`,
            '<p>จอ DGT / ID ของแต่ละคนครบ และไม่มีจอของคนอื่น</p>',
          )) +
      (bad.length
        ? `<div class="cmpg g-fix"><h4>ไฟล์ที่ต้องดู<span>${bad.length}</span></h4><p class="hint"><b>ทำไมต้องเพิ่ม / ย้าย / เอาจอออก:</b> ตารางถ่ายงาน (ฐานข้อมูลจอ) บอกว่าเดือนนี้ใครดูแลจอไหน เวลาสลับจอกัน ใบเช็คของแต่ละคนต้องเปลี่ยนตาม — <b>ขาด</b> = จอของเราแต่ใบเรายังไม่มี → เพิ่ม • <b>เป็นของคนอื่นแล้ว</b> = ใบเรายังมีจอที่ตารางให้คนอื่นแล้ว → ย้ายไปใบของเขา (ถ้าเปิดใบของเขาไว้ด้วย) หรือเอาออกจากใบเรา (เขาจะได้จอตอนเปิดใบของเขาแล้วกดเพิ่มจอที่ขาด) • <b>ไม่มีในตาราง</b> = ตารางไม่มีรหัสนี้ อาจเลิกใช้แล้ว เลือกเองว่าจะเก็บหรือเอาออก • ทุกข้อเลือกได้ว่าจะทำหรือไม่</p><ol class="cmpl">${bad.map(li).join('')}</ol></div>`
        : '') +
      (ok.length && bad.length
        ? `<p class="hint">ตรงกับฐานข้อมูล ${ok.length} ไฟล์: ${esc(ok.map(x => x.name).join(', '))}</p>`
        : '') +
      (un.length
        ? `<p class="hint">ไม่ได้ตรวจ ${un.length} ไฟล์ (ชื่อไฟล์ไม่ตรงกับรายชื่อในฐานข้อมูล เช่น ไฟล์ MRT / CCTV / จอห้าง): ${esc(un.map(x => x.name).join(', '))}</p>`
        : '') +
      (left.length && M.length
        ? `<p class="hint">ในฐานข้อมูลมีอีก ${left.length} คนที่ไม่ได้ใส่ใบเช็คในชุดนี้: ${esc(left.join(', '))}</p>${O.blank ? `<div class="cmpg"><h4>คนที่ยังไม่มีใบเช็ค (คนใหม่)</h4><p class="hint">ถ้าคนไหนยังไม่มีใบเช็คเลย กดสร้างใบเปล่าให้ได้ ระบบใช้ใบเปล่าของคนอื่นในชุดนี้เป็นแบบ ใส่จอของคนนั้นตามฐานข้อมูล (จอที่อยู่ในใบของคนอื่นในชุดนี้ ย้ายมาให้) • ถ้าคนนั้นมีใบเช็คอยู่แล้ว ให้ใส่ใบของเขาในชุดนี้แทน ไม่ต้องสร้าง</p><div class="picb">${[...new Map(D.rows.filter(r => !seen.has(r.p)).map(r => [r.p, r])).values()].map(r => `<button class="btn secondary" data-a="sdbnew" data-k="${esc(sdbW(r.w))}">สร้างใบเปล่าให้${esc(sdbW(r.w))} (${D.rows.filter(z => z.p === r.p).length} จอ)</button>`).join('')}</div></div>` : ''}`
        : '') +
      (pl
        ? ''
        : '<p class="hint">ยังไม่ได้ใส่ Playlist วันนี้ (ขั้นที่ 1) — ถ้าใส่ ระบบบอกได้ว่าจอที่ขาดมีหนังวันนี้ไหม</p>') +
      vSdbAdd();
  }
  b += vAnaFix();
  b +=
    '<p class="hint">ตรวจจอ DGT / ID / Bangkok Jams / Metro LED • Signature Max และจอที่ไม่มีรหัส ไม่ได้ตรวจ • ระบบแก้ใบเช็คเมื่อกดปุ่มเท่านั้น (ตอนบันทึก ไฟล์เดิมเก็บสำรองไว้) • ตอนเติมใบเช็ค (ขั้นที่ 3) ระบบเตือนเรื่องเดียวกันนี้ด้วย</p>';
  return `<section class="pic cmp"><h3>${IC.clip}จอใหม่ / ฐานข้อมูลจอ</h3>${b}</section>`;
}
/* 5.5.90: หน้าจอใหม่ (ในเครื่องมือ จอใหม่ / ฐานข้อมูลจอ) — ขั้น 1 โยนใบเช็คของคนที่ดูแลจอ (หรือ ไม่ใช่จอของทีมเรา) → ขั้น 2 ตรวจ แล้วบันทึก */
const nwBai = n => {
  const s = nsStem(n);
  return 'ใบ' + (/^[A-Za-z0-9]/.test(s) ? ' ' : '') + s;
};
const nwRnd = () => {
  const d = new Date(Date.now() + 7 * 36e5);
  return (d.getUTCDate() >= 16 ? 16 : 1) + ' ' + TH[d.getUTCMonth()];
};
const nwStrip = (codes, at, code) => {
  const L = codes.slice();
  L.splice(at, 0, null);
  const sh =
    L.length > 5
      ? (() => {
          const i = L.indexOf(null),
            a = Math.max(0, Math.min(i - 2, L.length - 5));
          return { a, b: a + 5 };
        })()
      : { a: 0, b: L.length };
  return `<div class="nw-strip" aria-label="ลำดับจอในชีต">${sh.a ? `<span class="nw-col nw-more">+${sh.a}</span>` : ''}${L.slice(
    sh.a,
    sh.b,
  )
    .map(c =>
      c === null
        ? `<span class="nw-col on"><b>${esc(code)}</b>ช่องใหม่</span>`
        : `<span class="nw-col"><b>${esc(c)}</b>เดิม</span>`,
    )
    .join('')}${L.length > sh.b ? `<span class="nw-col nw-more">+${L.length - sh.b}</span>` : ''}</div>`;
};
const nwLocIn = (x, lab) => {
  const L = nsLocOf(x);
  return `<input class="nw-loc" id="nwl_${esc(x.k)}" data-k="${esc(x.k)}" type="text" value="${esc(L.loc)}" placeholder="${L.loc ? '' : 'ยังไม่พบชื่อ — พิมพ์เอง'}" aria-label="${esc(lab)}" autocomplete="off" spellcheck="false">${L.src ? `<small class="nw-src">จาก${esc(L.src)}</small>` : ''}`;
};
const nwFacts = (x, ed) =>
  `<div class="nw-scr"><div class="nw-code">${esc(x.c)}</div><dl class="nw-dl"><dt>แพค</dt><dd>${esc(x.pk || '—')}</dd><dt>Format</dt><dd>${
    ed
      ? (() => {
          const F = nsFmtOf(x);
          return F.fmt
            ? esc(F.fmt) +
                (F.src && F.src !== 'Playlist' ? ` <small class="nw-src">จาก${esc(F.src)}</small>` : '')
            : '—';
        })()
      : esc(x.fmt || '—')
  }</dd><dt>สถานที่</dt><dd>${ed ? `<div class="nw-lv">${nwLocIn(x, 'ชื่อสถานที่ของ ' + x.c)}${!nsLocOf(x).loc && FSA ? '<button class="linkb" data-a="nwfd">หาชื่อจากโฟลเดอร์</button>' : ''}</div>` : x.loc ? esc(x.loc) : '<span class="nw-mu">ยังไม่มีชื่อ</span>'}</dd>${x.pd ? `<dt>Playlist</dt><dd>วันที่ ${thd(new Date(x.pd))}</dd>` : ''}</dl></div>`;
function vNsMk() {
  const P = nsPl(),
    H = nsHave(),
    pp = [...new Set(TC.filter(f => ndCodesX(nsNd(f)).length).map(f => nsStem(f.name)))],
    nr = H.size,
    C = P.filter(x => !H.has(x.k) && !shutHas(x.c)),
    bare = C.filter(x => x.bare),
    extra = C.filter(x => NWS.sel.has(x.k) && !x.bare),
    ch = x =>
      `<button class="nw-chip${NWS.sel.has(x.k) ? ' on' : ''}" data-a="nwsel" data-k="${esc(x.k)}" aria-pressed="${NWS.sel.has(x.k)}">${NWS.sel.has(x.k) ? IC.check : ''}<b>${esc(x.c)}</b><small>${esc(x.pk)}</small></button>`;
  if (!TC.length || !nr)
    return `<div class="nw-card"><h4 class="nw-h">ทำฐานข้อมูลจอของเราเอง</h4><p class="hint">ใส่ใบเช็คของทุกคนในทีมในขั้น “ใบเช็คที่ใช้” ก่อน ระบบจดจากใบที่ใส่ไว้ว่าจอไหนเป็นของใคร</p></div>`;
  return `<div class="nw-card"><div><h4 class="nw-h">ทำฐานข้อมูลจอของเราเอง</h4><p class="nw-sub">ไม่ต้องรอไฟล์จากบริษัท ระบบจดจากใบเช็คที่ใส่ไว้กับ Playlist วันนี้ ครั้งต่อไปมีจอใหม่ใน Playlist ระบบบอกเอง</p></div>
 <dl class="nw-dl nw-sum"><dt>จอของทีม</dt><dd><b>${nr.toLocaleString()} จอ</b> จากใบเช็ค ${pp.length} ไฟล์: ${esc(pp.join(', '))}</dd><dt>จอของทีมอื่น</dt><dd><b>${(C.length - NWS.sel.size).toLocaleString()} จอ</b> มีใน Playlist แต่ไม่อยู่ในใบเช็คชุดนี้</dd></dl>
 <p class="nw-q">มีจอใหม่ของทีมเราที่ยังไม่อยู่ในใบเช็คไหม</p><p class="hint">กดเลือกจอใหม่ ถ้าไม่มีก็ข้ามได้ • จอด้านล่าง Playlist ยังไม่มีชื่อสถานที่ มักเป็นจอเปิดใหม่</p>
 <div class="nw-chips">${bare.map(ch).join('')}${extra.map(ch).join('')}</div>
 <div class="nw-type"><label for="nwcode">จออื่น</label><input id="nwcode" type="text" autocomplete="off" placeholder="พิมพ์รหัสจอ เช่น DGT263" spellcheck="false"><button class="btn quiet" data-a="nwtype">เลือก</button></div>
 <div class="picb"><button class="btn primary" data-a="nwmk">${IC.save}บันทึกฐานข้อมูลจอของเรา${NWS.sel.size ? ` • จอใหม่ ${NWS.sel.size} จอ` : ''}</button></div>
 <p class="hint">ระบบจดจากใบที่ใส่ไว้เท่านั้น ใส่ใบของทุกคนในทีมก่อน • จำไว้ในเครื่องนี้ ดาวน์โหลดเป็น Excel เก็บไว้ได้</p></div>`;
}
function vNsDbBar(D) {
  const ig = D.ign || [],
    np = new Set(D.rows.map(r => r.p)).size;
  return `<div class="nw-db"><div class="nw-dbt"><b>${D.own ? 'ฐานข้อมูลจอของเรา' : 'ฐานข้อมูลจอ: ' + esc(D.name)}</b><span>${D.rows.length.toLocaleString()} จอ ${np} คน${ig.length ? ` • ไม่ใช่จอของทีม ${ig.length.toLocaleString()} จอ` : ''}${D.date ? ` • ข้อมูลวันที่ ${esc(D.date)}` : ''} • ${D.own ? 'แก้ล่าสุด' : 'ใส่เมื่อ'} ${thd(new Date(D.at + 7 * 36e5))} • จำไว้ในเครื่องนี้</span></div>
 <div class="picb"><button class="btn quiet" data-a="nwxl">${IC.dl}ดาวน์โหลดเป็น Excel</button>${D.own && TC.length ? '<button class="btn quiet" data-a="nwupd">อัปเดตจากใบเช็คที่ใส่ไว้</button>' : ''}<button class="btn quiet" data-a="pick" data-k="sdb">${IC.up}${D.own ? 'ใส่ไฟล์ฐานข้อมูลจากบริษัทแทน' : 'เปลี่ยนไฟล์ฐานข้อมูล'}</button><button class="linkb" data-a="sdbclear">ลบฐานข้อมูลจอ</button></div>
 ${
   ig.length
     ? `<details class="nw-ig"><summary>จอที่ไม่ใช่ของทีมเรา <small>${ig.length.toLocaleString()} จอ</small></summary><p class="hint">เปลี่ยนใจได้: พิมพ์รหัสจอแล้วกด “เอาออก” จอนั้นจะกลับมาเป็นจอใหม่ (ถ้ายังมีใน Playlist)</p><div class="nw-type"><label for="nwun">รหัสจอ</label><input id="nwun" type="text" autocomplete="off" placeholder="เช่น DGT264" spellcheck="false"><button class="btn quiet" data-a="nwunig">เอาออก</button></div><p class="nw-codes">${esc(
         ig
           .slice()
           .sort((a, b) => cmpN(a.c, b.c))
           .map(z => z.c)
           .join('  '),
       )}</p></details>`
     : ''
 }</div>`;
}
function vNsRes() {
  const R = NWS.res;
  if (!R) return '';
  const A = SDA && sdaKs(SDA).includes('new') && SDA.sig === ckSig() ? SDA : null,
    btn = A && SDA.kind === 'new',
    n = R.done.reduce((t, d) => t + d.ok.length, 0),
    sv = A && A.sv;
  const items = R.done
    .flatMap(d =>
      d.L.map(x => {
        const ok = d.ok.find(a => sdbK(a.code) === x.k);
        return ok
          ? `<div class="nw-ri"><div class="nw-rh"><b>${esc(x.c)} → ${esc(nwBai(d.name))}</b><span>ชีต ${esc(ok.sheet)}${x.plan.mk ? ' (ชีตใหม่)' : ''}</span></div>${nwStrip(x.plan.codes, x.plan.at, x.c)}<p class="nw-mu">${x.loc ? `สถานที่: ${esc(x.loc)} • ` : 'ยังไม่มีชื่อสถานที่ (ใส่ได้ที่ “จอที่ยังไม่มีชื่อสถานที่”) • '}${d.ana ? 'เพิ่มแถวในชีต Analysis แล้ว • ' : ''}หนังจะลงให้ตอนกดเติมครั้งถัดไป ตั้งแต่ ${nwRnd()}</p></div>`
          : `<div class="nw-ri nw-bad"><div class="nw-rh"><b>${esc(x.c)} → ${esc(nwBai(d.name))}</b><span>ใส่ไม่ได้</span></div><p class="nw-mu">${esc(d.bad.join(' / ') || 'ใส่ไม่ได้')} — ใส่เองในใบเช็ค</p></div>`;
      }),
    )
    .concat(
      R.not.map(
        x =>
          `<div class="nw-ri"><div class="nw-rh"><b>${esc(x.c)}</b><span>${NSIGN}</span></div><p class="nw-mu">จดไว้ในฐานข้อมูลแล้ว ระบบจะไม่เตือนจอนี้อีก • เปลี่ยนใจได้ที่ “จอที่ไม่ใช่ของทีมเรา” ด้านล่าง</p></div>`,
      ),
    );
  return `<div class="nw-card nw-step2">${n ? `<div class="nw-done${sv ? '' : ' wr'}">${IC.okc}<div><b>${sv ? `บันทึกใบเช็คแล้ว ${sdaL(A).length} ไฟล์` : `ใส่จอใหม่ลงใบเช็คแล้ว ${n} จอ`}</b><span>${sv ? `ลงโฟลเดอร์ “${esc(sv.dir)}” • ไฟล์เดิมอยู่ในโฟลเดอร์ ${esc(sv.bk || 'สำรองก่อนเพิ่มจอ')}/${esc(sv.day)}` : 'ยังไม่ได้บันทึก กดบันทึกด้านล่าง'}</span></div></div>` : R.not.length ? `<div class="nw-done">${IC.okc}<div><b>จดไว้แล้ว ${R.not.length} จอ</b><span>ไม่ใช่จอของทีมเรา</span></div></div>` : ''}
 <div class="nw-res">${items.join('')}</div>${btn && !sv ? sdaBtns(A) + '<p class="hint">ไฟล์เดิมเก็บไว้ในโฟลเดอร์ “สำรองก่อนเพิ่มจอ”</p>' : ''}${!btn || sv ? '<div class="picb"><button class="linkb" data-a="nwok">ปิดผลนี้</button></div>' : ''}</div>`;
}
function vNsMain(L) {
  const cur = L.find(x => x.k === NWS.cur) || L[0];
  NWS.cur = cur.k;
  const st = x => (NWS.not.has(x.k) ? 'not' : NWS.pick[x.k] && !NWS.pick[x.k].plan.why ? 'ok' : ''),
    p = NWS.pick[cur.k],
    go = L.filter(x => st(x) === 'ok'),
    no = L.filter(x => st(x) === 'not'),
    nx = L.find(x => x.k !== cur.k && !st(x)),
    dn = go.length + no.length;
  let body;
  if (NWS.not.has(cur.k))
    body = `<div class="nw-own nw-notb"><div><b>${NSIGN}</b><span>จะจดไว้ตอนกดปุ่มด้านล่าง ระบบจะไม่เตือนจอนี้อีก</span></div><button class="linkb" data-a="nwundo" data-k="${esc(cur.k)}">ยกเลิก</button></div>`;
  else if (p && !p.plan.why)
    body = `<div class="nw-own"><div class="nw-rh"><b>${esc(nwBai(p.f.name))}</b><span>ชีต ${esc(p.plan.sn)}${p.plan.mk ? ' (ชีตใหม่)' : ''}</span></div>${nwStrip(p.plan.codes, p.plan.at, cur.c)}${p.plan.mk ? `<p class="nw-mu">ใบนี้ยังไม่มีชีตแพค ${esc(nsPk(cur.pk))} ระบบสร้างชีต “${esc(p.plan.sn)}” ให้ (แบบจากชีต ${esc(p.plan.mk)})</p>` : ''}<button class="linkb" data-a="nwundo" data-k="${esc(cur.k)}">เปลี่ยนไฟล์</button></div>`;
  else
    body = `<p class="nw-q">ใครดูแลจอนี้</p>${p && p.plan.why ? alertHTML('wr', `ใส่ใน${esc(nwBai(p.f.name))}ไม่ได้`, `<p>${esc(p.plan.why)}</p>`) : ''}${drop('nwck', 'โยนใบเช็คของคนที่ดูแลจอนี้', 'ลากไฟล์ .xlsm ของคนนั้นมาวาง หรือคลิกเพื่อเลือกไฟล์', '.xlsx,.xlsm', 'drop-nw', true)}<div class="picb"><button class="btn quiet" data-a="nwnot" data-k="${esc(cur.k)}">${NSIGN}</button><span class="hint">จดไว้ ระบบจะไม่เตือนจอนี้อีก</span></div>`;
  return `<div class="nw-card"><div><h4 class="nw-h">มีจอใหม่ใน Playlist ${L.length} จอ</h4><p class="nw-sub">ยังไม่อยู่ในใบเช็คของใคร และยังไม่มีในฐานข้อมูลจอ</p></div>
 ${L.length > 1 ? `<div class="seg nw-seg" role="tablist" aria-label="จอใหม่">${L.map(x => `<button role="tab" aria-selected="${x.k === cur.k}" class="${x.k === cur.k ? 'on' : ''}" data-a="nwcur" data-k="${esc(x.k)}">${esc(x.c)}${st(x) === 'ok' ? '<i class="nw-ok" aria-label="เลือกใบแล้ว">✓</i>' : st(x) === 'not' ? '<i class="nw-mu" aria-label="ไม่ใช่จอของทีม">–</i>' : ''}</button>`).join('')}</div>` : ''}
 ${nwFacts(cur, 1)}${body}
 <div class="picb">${dn ? `<button class="btn primary" data-a="nwgo">${go.length ? `${IC.check}ใส่ลงใบเช็ค (${go.length} จอ)` : `จดไว้ (${no.length} จอ)`}</button>` : ''}${nx && st(cur) ? `<button class="btn ${dn ? 'secondary' : 'primary'}" data-a="nwcur" data-k="${esc(nx.k)}">ถัดไป: ${esc(nx.c)}</button>` : ''}${L.length > 1 ? `<span class="hint">เลือกแล้ว ${dn} จาก ${L.length} จอ</span>` : ''}</div>
 <p class="hint">ใบที่เติมแล้วก็ใส่ได้ ช่องใหม่ยังไม่มีหนัง • กดเติมครั้งถัดไป ระบบลงหนังให้ตั้งแต่ต้นรอบ (${nwRnd()}) • ยังไม่แก้ไฟล์ในเครื่องจนกว่าจะกดบันทึก</p></div>`;
}
/* หน้าผลการเติม: มีจอใหม่ใน Playlist (เมื่อมีฐานข้อมูลจอ) → บอก + ปุ่มไปใส่ */
const nwHTML = () => {
  const D = sdb();
  if (!D || !DB.length) return '';
  let L = [];
  try {
    L = nsFind();
  } catch (_) {
    L = [];
  }
  if (!L.length) return '';
  return alertHTML(
    'info',
    `มีจอใหม่ใน Playlist ${L.length} จอ ที่ยังไม่อยู่ในใบเช็คของใคร`,
    `<p>${esc(L.map(x => x.c + ' (' + x.pk + ')').join(' • '))} — จอนี้ยังไม่ถูกเติม ${last && last.saved ? 'กดปุ่มด้านล่าง แล้วโยนใบเช็คของคนที่ดูแลจอนั้น' : 'บันทึกผลการเติมก่อน แล้วกดปุ่มด้านล่าง โยนใบเช็คของคนที่ดูแลจอนั้น'} • หนังลงให้ตอนเติมครั้งถัดไป</p><div class="picb"><button class="btn secondary" data-a="nwtools"${last && last.saved ? '' : ' disabled'}>ไปใส่จอใหม่</button></div>`,
  );
};
function vNsLoc() {
  if (!TC.length || !sdb()) return '';
  const B = nsBlankAll(),
    DF = nsDiffAll(),
    R = NWS.locres,
    A = SDA && SDA.kind === 'loc' && SDA.sig === ckSig() ? SDA : null;
  if (!B.length && !DF.length && !R && !FSA) return '';
  const P = new Map(nsPl().map(x => [x.k, x])),
    rows = B.map(b => ({ ...b, L: nsLocOf({ k: b.k, loc: (P.get(b.k) || {}).loc || '' }) })),
    nOk = rows.filter(x => x.L.loc).length,
    nSel = DF.filter(nwDsel).length;
  const res = R
    ? `<div class="nw-done${A && !A.sv ? ' wr' : ''}">${IC.okc}<div><b>${A && A.sv ? `บันทึกใบเช็คแล้ว ${sdaL(A).length} ไฟล์` : `แก้ชื่อจอแล้ว ${R.L.length} จอ`}</b><span>${A && A.sv ? `ลงโฟลเดอร์ “${esc(A.sv.dir)}” • ไฟล์เดิมอยู่ในโฟลเดอร์ ${esc(A.sv.bk || sdaBk(A))}/${esc(A.sv.day)}` : esc(R.L.map(x => x.code + ' ' + [x.loc, x.fmt ? '(' + x.fmt + ')' : ''].filter(Boolean).join(' ')).join(' • ')) + (R.ana ? ` • ชื่อจอในชีต Analysis ${R.ana} แถว` : '') + (A ? ' • ยังไม่ได้บันทึก กดบันทึกด้านล่าง' : '')}</span></div></div>${A && !A.sv ? sdaBtns(A) : ''}`
    : '';
  const fd = FSA
    ? `<button class="btn ${B.length || DF.length ? 'quiet' : 'secondary'}" data-a="nwfd">${IC.folder}${NWS.fdirs ? 'อ่านชื่อจากโฟลเดอร์อีกครั้ง' : 'หาชื่อจากโฟลเดอร์'}</button>${NWS.fdirs ? '<button class="linkb" data-a="nwfd" data-k="pick">เลือกโฟลเดอร์อื่น</button>' : ''}`
    : '';
  const dli = x =>
    `<li><label class="nw-ck"><input type="checkbox" class="nw-dsel" data-k="${esc(x.key)}"${nwDsel(x) ? ' checked' : ''}><span class="nw-lc"><b>${esc(x.code)}</b><small>${esc(nwBai(x.name))} · ชีต ${esc(x.sn)}</small></span></label><div class="nw-chg">${x.newLoc ? `<span><small>สถานที่</small> <s>${esc(x.curLoc)}</s> → <b>${esc(x.newLoc)}</b></span>` : ''}${x.newFmt ? `<span><small>Format</small> ${x.curFmt ? `<s>${esc(x.curFmt)}</s>` : '<span class="nw-mu">ว่าง</span>'} → <b>(${esc(x.newFmt)})</b></span>` : ''}<small class="nw-src">${x.why.includes('us') && !x.src ? 'Format แบบ Playlist มีขีดล่าง' : 'จากโฟลเดอร์ ' + esc(x.src)}</small></div></li>`;
  return `<div class="nw-card"><div><h4 class="nw-h">ชื่อจอในใบเช็ค</h4><p class="nw-sub">${B.length || DF.length ? [B.length ? `ยังไม่มีชื่อสถานที่ ${B.length} จอ` : '', DF.length ? `ไม่ตรงกับชื่อโฟลเดอร์จอ ${DF.length} จอ` : ''].filter(Boolean).join(' • ') : NWS.fdirs ? 'ชื่อสถานที่และ Format ของทุกจอในใบเช็คชุดนี้ตรงกับชื่อโฟลเดอร์จอแล้ว' : 'ช่องสถานที่ครบ • กด “หาชื่อจากโฟลเดอร์” เพื่อเทียบชื่อจอในใบเช็คกับชื่อโฟลเดอร์จอ'}</p></div>${res}
 ${
   B.length
     ? `<h5 class="nw-h5">ยังไม่มีชื่อสถานที่</h5><ul class="nw-ll">${rows.map(x => `<li><div class="nw-lc"><b>${esc(x.code)}</b><small>${esc(nwBai(x.name))} · ชีต ${esc(x.sn)}</small></div><div class="nw-lv">${nwLocIn({ k: x.k, loc: (P.get(x.k) || {}).loc || '' }, 'ชื่อสถานที่ของ ' + x.code)}</div></li>`).join('')}</ul>
 <div class="picb"><button class="btn primary" data-a="nwlocgo">ใส่ชื่อสถานที่${nOk ? ` (${nOk} จอ)` : ''}</button></div>`
     : ''
 }
 ${
   DF.length
     ? `<h5 class="nw-h5">ไม่ตรงกับชื่อโฟลเดอร์จอ</h5><p class="hint">ติ๊กจอที่จะแก้ให้ตรงกับโฟลเดอร์ • Format ที่เขียนต่าง (เช่น _43) ติ๊กไว้ให้แล้ว • ชื่อสถานที่ต่าง หรือช่อง Format ว่าง ดูแล้วติ๊กเอง</p><ul class="nw-ll nw-dfl">${DF.map(dli).join('')}</ul>
 <div class="picb"><button class="btn primary" data-a="nwfix">แก้ให้ตรงโฟลเดอร์${nSel ? ` (${nSel} จอ)` : ''}</button></div>`
     : ''
 }
 <div class="picb">${fd}</div>
 <p class="hint">${NWS.fdirs ? `อ่านชื่อจากโฟลเดอร์: ${esc(NWS.fdirs.join(', '))} (รอบล่าสุด) • ` : 'หาชื่อจากโฟลเดอร์ = อ่านชื่อโฟลเดอร์จอใน Gallary / โฟลเดอร์เทียบจอที่เคยเลือกไว้ (อ่านอย่างเดียว) • '}แก้ช่องสถานที่ / Format ในหัวตาราง พร้อมชื่อจอในชีต Analysis • ยังไม่แก้ไฟล์ในเครื่องจนกว่าจะกดบันทึก</p></div>`;
}
function vNs() {
  const D = sdb(),
    pl = DB.length > 0;
  if (!D)
    return pl
      ? vNsMk()
      : `<div class="nw-card"><h4 class="nw-h">จอใหม่</h4><p class="hint">ใส่ Playlist วันนี้ก่อน (หน้าเติมใบเช็ค) ระบบจะหาจอใหม่ใน Playlist ที่ยังไม่อยู่ในใบเช็คของใคร และทำฐานข้อมูลจอของทีมให้</p></div>`;
  const L = pl ? nsFind() : [];
  return (
    vNsRes() +
    (L.length
      ? vNsMain(L)
      : pl && !NWS.res
        ? `<p class="hint nw-none">${IC.check}ไม่มีจอใหม่ใน Playlist วันนี้ — จอ DGT / ID ทุกจออยู่ในใบเช็ค หรือในฐานข้อมูลจอแล้ว</p>`
        : pl
          ? ''
          : '<p class="hint">ใส่ Playlist วันนี้ (หน้าเติมใบเช็ค) ระบบจะบอกจอใหม่ที่ยังไม่อยู่ในใบเช็คของใคร</p>') +
    vNsLoc()
  );
}
/* โยนใบเช็คของคนที่ดูแลจอ (ขั้น 1) */
async function nsDrop(files) {
  const f = files.find(x => /\.xls[xm]$/i.test(x.name) && !/^~\$/.test(x.name));
  if (!f) {
    say('ใส่ได้เฉพาะใบเช็ครูป (.xlsm / .xlsx)');
    return;
  }
  const L = nsFind(),
    x = L.find(z => z.k === NWS.cur) || L[0];
  if (!x) {
    view();
    return;
  }
  const name = f.name.normalize('NFC'),
    buf = await f.arrayBuffer(),
    g = { name, buf, nd: null };
  nsNd(g);
  if (!ndCodesX(g.nd).length && !(g.nd.S || []).length) {
    MQN = 'warn';
    note = `อ่านใบเช็ค “${name}” ไม่ได้ — ใช้ใบเช็ครูป (.xlsm) ของคนที่ดูแลจอ`;
    view();
    return;
  }
  const ex = Object.values(NWS.pick).find(q => q.f.name === name);
  const ff = ex ? ex.f : g; /* ใบเดียวกันหลายจอ → ใช้ไฟล์เดียวกัน */
  NWS.pick[x.k] = { f: ff, plan: nsPlan(ff, x) };
  NWS.not.delete(x.k);
  const nx = L.find(z => z.k !== x.k && !NWS.pick[z.k] && !NWS.not.has(z.k));
  MQN = NWS.pick[x.k].plan.why ? 'warn' : 'catchck';
  note = NWS.pick[x.k].plan.why
    ? `ใส่ ${x.c} ใน${nwBai(name)} ไม่ได้ — ${NWS.pick[x.k].plan.why}`
    : `${x.c} → ${nwBai(name)} ชีต ${NWS.pick[x.k].plan.sn}${nx ? ` • ต่อไป ${nx.c}` : ' • กด “ใส่ลงใบเช็ค”'}`;
  view();
}
/* ขั้น 2: ใส่จอที่เลือกใบแล้ว + จดจอที่ไม่ใช่ของทีม */
async function nsGo() {
  if (BUSY || FILLING) return;
  const L = nsFind(),
    go = L.filter(x => NWS.pick[x.k] && !NWS.pick[x.k].plan.why).map(x => ({
      ...x,
      ...NWS.pick[x.k],
      loc: nsLocOf(x).loc,
      fmt: nsFmtOf(x).fmt,
    })),
    not = L.filter(x => NWS.not.has(x.k));
  if (!go.length && !not.length) return;
  const P0 = sdaPrev();
  BUSY = true;
  let done = [];
  try {
    done = go.length ? await nsApply(go) : [];
  } finally {
    BUSY = false;
  }
  const names = [],
    own = [],
    had = new Set(TC.map(f => f.name));
  let added = false;
  for (const d of done) {
    if (!d.ok.length) continue;
    let f = TC.find(z => z.name === d.name);
    if (!f) {
      f = { name: d.name, buf: d.buf };
      TC.push(f);
      added = true;
    }
    f.buf = d.buf;
    f.nd = null;
    nsNd(f);
    names.push(d.name);
    for (const x of d.L) if (d.ok.some(a => sdbK(a.code) === x.k)) own.push({ ...x, name: d.name });
  }
  nsDbPut(own, not);
  NWS.pick = {};
  NWS.not = new Set();
  NWS.res = { done, not };
  if (added) {
    try {
      await tcRead(true);
    } catch (_) {}
  } else {
    const pv = PICX;
    if (pv) pv.sig = ckSig();
  }
  if (names.length)
    SDA = {
      done: done.map(d => ({ name: d.name, ok: d.ok, bad: d.bad.map(t => ['', t]), made: d.made })),
      names,
      ...sdaJoin(P0, 'new', names),
      kind: 'new',
      sv: null,
      sig: ckSig(),
      pick: names.some(n => !had.has(n)),
    };
  await sdbRun();
  const n = own.length;
  MQN = n ? 'done' : not.length ? 'catch' : 'warn';
  note = n
    ? `ใส่จอใหม่แล้ว ${n} จอ — บันทึก หรือดาวน์โหลด`
    : not.length
      ? `จดไว้แล้ว ${not.length} จอ — ไม่ใช่จอของทีมเรา`
      : 'ใส่จอใหม่ไม่ได้ — ดูรายละเอียดในกล่อง';
  view();
}
/* ===== สถานะเครื่องมือ (3.14 • 5.5.82 ใช้ในแถบ 3 ขั้น / การ์ดเครื่องมืออื่น / เมนูซ้าย) เปิดทีละอย่าง (TOOLV) ===== */
let CKX = new Set(),
  HLP =
    store.get('ps_hlp') ===
    '1'; /* 4.9: CKX = ไฟล์ที่เปิดการตั้งค่าเฉพาะไฟล์ไว้ • HLP = แสดงคำอธิบายในการตั้งค่าขั้นที่ 3 */
let BLK = null; /* 4.8: ผลทำใบเปล่า {sig,res,ok,mx,mon,sv} */
let TOOLV = 'pic';
function tcStat() {
  if (PICX && PICX.sig !== ckSig()) PICX = null;
  if (SHOT && SHOT.sig !== ckSig()) SHOT = null;
  if (!TC.length) {
    const z = ['mu', '—', '', 'เลือกใบเช็คก่อน'];
    return { pic: z, shot: z, cmp: z, blank: z, sdq: z };
  }
  const L = PICX,
    p = L && L.pic,
    P = p && p.P,
    R = SHOT && SHOT.R,
    D = SHOT && SHOT.done,
    NF = shotFill().length,
    CR = L && L.cmp && L.cmp.R,
    hasCP = !!L && L.res.some(r => (r.fold || []).some(b => CPN[b.media])),
    nIss = R ? R.has.length + R.diff.length + R.bad.length : 0;
  const pic =
    !L || !L.res.length
      ? ['mu', '—', '', 'อ่านรายชื่อหนังจากใบเช็คไม่ได้']
      : !P
        ? L.zip && L.zip.name
          ? ['ok', L.zip.n.toLocaleString(), 'โฟลเดอร์ใน .zip', `ดาวน์โหลด “${esc(L.zip.name)}” แล้ว`]
          : ['mu', '—', '', 'ยังไม่ได้ทำ — ดาวน์โหลด .zip หรือเลือกโฟลเดอร์']
        : P.n
          ? [
              'wr',
              P.n.toLocaleString(),
              'โฟลเดอร์ที่จะสร้าง',
              `โฟลเดอร์ “${esc(P.dir)}” • พบโฟลเดอร์จอ ${P.scr != null ? P.scr : P.plan.length} จอ`,
            ]
          : [
              'ok',
              p.made ? p.made.n.toLocaleString() : '0',
              p.made ? 'โฟลเดอร์ที่สร้างแล้ว' : 'โฟลเดอร์ที่ต้องสร้าง',
              `ครบแล้ว • โฟลเดอร์ “${esc(P.dir)}”`,
            ];
  const shot = !R
    ? ['mu', '—', '', 'ยังไม่ได้ตรวจวันที่ถ่าย']
    : D
      ? [
          D.saved ? 'ok' : 'wr',
          D.n.toLocaleString(),
          'ช่องที่ใส่แล้ว',
          D.saved && D.sv
            ? `บันทึกลงโฟลเดอร์ “${esc(D.sv.dir)}” แล้ว`
            : 'ยังไม่ได้บันทึก — ดาวน์โหลด หรือบันทึกลงโฟลเดอร์ใบเช็ค',
        ]
      : [
          NF ? 'wr' : 'ok',
          NF.toLocaleString(),
          'ช่องที่จะใส่',
          nIss ? `ควรดูอีก ${nIss.toLocaleString()} ช่อง` : 'ไม่มีช่องที่ต้องดูเพิ่ม',
        ];
  const cmp = !hasCP
    ? ['mu', '—', '', L && !L.res.length ? 'อ่านจอจากใบเช็คไม่ได้' : 'ไม่มีจอ Plan B TV ในใบเช็คชุดนี้']
    : !CR
      ? ['mu', '—', '', 'ยังไม่ได้ตรวจ']
      : CR.err
        ? ['er', '!', '', 'ไม่พบโฟลเดอร์รอบในโฟลเดอร์ที่เลือก']
        : CR.n
          ? ['er', CR.n.toLocaleString(), 'เรื่องที่ต้องแก้', `รอบ “${esc(CR.rdn)}”`]
          : ['ok', '0', 'เรื่องที่ต้องแก้', `ถูกต้องทั้งหมด • รอบ “${esc(CR.rdn)}”`];
  const B = BLK && BLK.sig === ckSig() ? BLK : null,
    blank = !B
      ? ['mu', '—', '', 'ยังไม่ได้ทำ']
      : B.sv
        ? ['ok', B.sv.ok.toLocaleString(), 'ไฟล์ที่บันทึกแล้ว', `โฟลเดอร์ “${esc(B.sv.dir)}”`]
        : B.ok
          ? [
              'wr',
              B.ok.toLocaleString(),
              'ไฟล์ใบเปล่าพร้อม',
              `${B.mon ? 'เดือน ' + esc(B.mon) + ' • ' : ''}ยังไม่ได้บันทึก`,
            ]
          : ['er', '0', 'ไฟล์', 'ทำใบเปล่าไม่ได้'];
  const Q = SDQ && SDQ.sig === sdbSig() ? SDQ.r : null,
    nq = Q ? Q.reduce((t, x) => t + x.miss.length + x.moved.length, 0) : 0,
    nnw = sdb() && DB.length ? nsFind().length : 0,
    sdq = !sdb()
      ? ['mu', '—', '', DB.length ? 'ทำฐานข้อมูลจอของเราได้ที่นี่' : 'ยังไม่มีฐานข้อมูลจอ']
      : nnw
        ? ['wr', nnw.toLocaleString(), 'จอใหม่', 'ยังไม่อยู่ในใบเช็คของใคร — โยนใบเช็คของคนที่ดูแล']
        : !Q
          ? ['mu', '—', '', 'ยังไม่ได้ตรวจ']
          : nq
            ? ['er', nq.toLocaleString(), 'จอที่ต้องดู', 'ขาด หรืออยู่ผิดคน']
            : ['ok', '0', 'จอที่ต้องดู', 'ตรงกับฐานข้อมูล'];
  return { pic, shot, cmp, blank, sdq };
}
/* ===== 4.0 PHOTO CHECK STUDIO: แถบบน / เมนูซ้าย / หน้าหลัก ===== */
IC.homeI = '<svg viewBox="0 0 24 24"><path d="M3 11l9-7 9 7M5 10v10h5v-6h4v6h5V10"/></svg>';
IC.editI = '<svg viewBox="0 0 24 24"><path d="M4 20h4L19 9l-4-4L4 16zM13.5 6.5l4 4"/></svg>';
IC.fillI = '<svg viewBox="0 0 24 24"><path d="M7 3.5h7l4 4V20.5H7zM14 3.5V8h4M10 13l2 2 3.5-4"/></svg>';
IC.resI = '<svg viewBox="0 0 24 24"><path d="M12 4v11M7.5 10.5L12 15l4.5-4.5M5 19h14"/></svg>';
IC.cal = '<svg viewBox="0 0 24 24"><path d="M4 6h16v14H4zM4 10h16M9 3v4M15 3v4"/></svg>';
IC.mon = '<svg viewBox="0 0 24 24"><path d="M3 5h18v11H3zM8 20h8M12 16v4"/></svg>';
IC.layers = '<svg viewBox="0 0 24 24"><path d="M12 3l9 5-9 5-9-5zM3 13l9 5 9-5"/></svg>';
IC.clip =
  '<svg viewBox="0 0 24 24"><path d="M9 4h6v3H9zM7 5.5H5.5V20.5h13V5.5H17M8.5 12l2.5 2.5 4.5-5"/></svg>';
IC.shield =
  '<svg viewBox="0 0 24 24"><path d="M12 3l7 3v6c0 4.5-3 7.5-7 9-4-1.5-7-4.5-7-9V6zM12 8.5v4M12 15.5h.01"/></svg>';
IC.grid = '<svg viewBox="0 0 24 24"><path d="M4 4h7v7H4zM13 4h7v7h-7zM4 13h7v7H4zM13 13h7v7h-7z"/></svg>';
let HTAB = 'all';
const sideFoot = () =>
  `<p class="sgrp">ตัวช่วย</p><button class="sh" data-a="how">${IC.how}ระบบทำงานอย่างไร</button><button class="sh" data-a="tour">${IC.tour}แนะนำการใช้</button><div class="sinfo"><b>ทำงานในเครื่อง 100%</b><small>ไม่อัปโหลดไฟล์ Playlist หรือใบเช็คขึ้นที่ใด</small></div>`;
function vSide() {
  if (tab === 'tools') {
    const S = tcStat(),
      sv = x => (x[1] !== '—' ? (x[1] + ' ' + x[2]).trim() : x[3]),
      it = (k, a, t, sub, ic, on) =>
        `<button class="si${on ? ' on' : ''}" data-a="${a}" data-k="${k}" ${on ? 'aria-current="page"' : ''}>${ic}<span><b>${t}</b><small>${esc(sub)}</small></span></button>`;
    return (
      it(
        'top',
        'tooltop',
        'ภาพรวม',
        TC.length ? `ใบเช็ค ${TC.length} ไฟล์` : 'เลือกใบเช็คที่ใช้',
        IC.grid,
        false,
      ) +
      '<p class="sgrp">ทุกวัน</p>' +
      it('pic', 'toolv', 'สร้างโฟลเดอร์แยกรูป', sv(S.pic), IC.folder, TOOLV === 'pic') +
      it('shot', 'toolv', 'ใส่วันที่ถ่าย', sv(S.shot), IC.cam, TOOLV === 'shot') +
      '<p class="sgrp">ต้นเดือน</p>' +
      it('blank', 'toolv', 'ใบเปล่าเดือนใหม่', sv(S.blank), IC.fillI, TOOLV === 'blank') +
      it('sdb', 'toolv', 'จอใหม่ / ฐานข้อมูลจอ', sv(S.sdq), IC.clip, TOOLV === 'sdb') +
      it('clr', 'toolv', 'สีใบเช็ค', sv(clrSt()), IC.pal, TOOLV === 'clr') +
      '<p class="sgrp">ตรวจเป็นครั้งคราว</p>' +
      it('cmp', 'toolv', 'ตรวจโฟลเดอร์เทียบจอ', sv(S.cmp), IC.cmpi, TOOLV === 'cmp') +
      sideFoot()
    ); /* 5.5.22 */
  }
  const sk = stepKey(),
    dn = { dat: DB.length > 0, pl: DB.some(s => s.ed), fl: !!last, res: !!(last && last.saved) };
  const it = (k, t, sub, ic) => {
    const on = k === 'home' ? tab === 'home' : sk === k,
      dis = k === 'res' && !last;
    return `<button class="si${on ? ' on' : ''}" data-a="tab" data-k="${k}" ${on ? 'aria-current="page"' : ''} ${dis ? 'disabled' : ''}>${ic}<span><b>${t}</b><small>${sub}</small></span>${dn[k] && !on ? `<span class="dn"><span class="sr">ทำแล้ว</span>${IC.check}</span>` : ''}</button>`;
  };
  return (
    it('home', 'หน้าหลัก', 'ภาพรวมวันนี้', IC.homeI) +
    it('dat', 'ใส่ Playlist', stepSub('dat'), IC.up) +
    it('pl', 'ตรวจ / แก้ไข', stepSub('pl'), IC.editI) +
    it('fl', 'เติมใบเช็ครูป', stepSub('fl'), IC.fillI) +
    it('res', 'ผลการเติม', stepSub('res'), IC.resI) +
    sideFoot()
  );
}
function vHome() {
  const has = DB.length > 0,
    nk = KINDS.filter(K => !K.x && DB.some(K.has)).length,
    L = last,
    LF = L && L.csig === sigOf(C) ? L : null,
    R = C.map(readyOf),
    busy = R.some(r => !r),
    nOk = R.filter(r => r && r.ok).length,
    nw = L ? L.res.reduce((t, r) => t + r.rep.filter(isMust).length, 0) : 0,
    nn = L ? L.res.reduce((t, r) => t + r.rep.filter(isNote).length, 0) : 0,
    nf = L ? L.res.filter(r => r.blob).length : 0,
    ns = L ? L.res.reduce((t, r) => t + r.rep.filter(isFilled).length, 0) : 0;
  /* สถานะของวันนี้ = สิ่งที่ควรทำต่อ */
  const st = !has
    ? ['in', 'ยังไม่ได้ใส่ Playlist', 'เริ่มจากใส่ไฟล์ Playlist ของวันนี้', 'dat', 'เริ่มใส่ Playlist']
    : nk < 11 && !C.length
      ? [
          'wr',
          `ใส่ Playlist แล้ว ${nk} จาก 11 แบบ`,
          'ใส่ไฟล์ที่ยังขาด หรือไปใส่ใบเช็คต่อได้ถ้าวันนี้ไม่มีไฟล์นั้น',
          'dat',
          'ดูเช็กลิสต์ Playlist',
        ]
      : !C.length
        ? ['in', 'รอใบเช็ครูป', 'ใส่ใบเช็คของวันก่อนหน้าในขั้นที่ 3', 'fl', 'ไปใส่ใบเช็ครูป']
        : LF && !LF.saved
          ? [
              'wr',
              'เติมแล้ว ยังไม่ได้บันทึก',
              'บันทึกทับไฟล์เดิม หรือดาวน์โหลดก่อนปิดหน้า',
              'res',
              'ไปผลการเติม',
            ]
          : LF
            ? ['ok', 'บันทึกแล้ว', 'ใบเช็คที่ได้คือไฟล์ตั้งต้นของวันถัดไป', 'res', 'ดูผลการเติม']
            : ['ok', 'พร้อมเติม', `ใบเช็ค ${C.length} ไฟล์ • พร้อมเติม ${nOk} ไฟล์`, 'fl', 'ไปเติมใบเช็ครูป'];
  /* 5.1: หัวหน้า + กล่องไฟล์ของวันนี้ */
  let G = null,
    wd = null;
  if (has) {
    try {
      G = plDays();
      wd = workDate();
    } catch (_) {}
  }
  const dtx = G ? rngTxt(G) : wd && !BASEERR ? thd(wd) : '';
  const FA = C.length && !LF ? flAlerts() : [],
    FI = FA.filter(x => x.lv === 'er' || x.lv === 'wr' || x.lv === 'info'),
    nI = FI.filter(x => x.lv !== 'info').length;
  const g = t => `<span class="g5">${t}</span>`;
  const hl = !has
    ? `เริ่มจากใส่ ${g('Playlist')}`
    : !C.length
      ? nk < 11
        ? `ใส่ Playlist แล้ว ${g(nk + ' จาก 11 แบบ')}`
        : `รอ${g('ใบเช็ครูป')}`
      : LF && !LF.saved
        ? `เติมแล้ว ${g('ยังไม่ได้บันทึก')}`
        : LF
          ? `บันทึกแล้ว ${g(nf + ' ไฟล์')}`
          : busy
            ? `กำลังตรวจ${g('ใบเช็ครูป')}`
            : nOk === C.length
              ? `พร้อมเติม ${g(C.length + ' ไฟล์')}`
              : `ใบเช็ค ${g(C.length + ' ไฟล์')}`;
  const chip = (k, ic, tone, t, sub) =>
    `<button class="h5c${tone ? ' ' + tone : ''}" data-a="tab" data-k="${k}"><span class="h5ci" aria-hidden="true">${ic}</span><span><b>${t}</b><small>${sub}</small></span></button>`;
  const chips =
    chip(
      'dat',
      IC.layers,
      has ? (nk >= 11 ? 'ok' : 'wr') : '',
      'Playlist',
      has ? `${nk}/11 แบบ · ${DB.length.toLocaleString()} จอ` : 'ยังไม่ได้ใส่',
    ) +
    chip(
      'fl',
      IC.clip,
      C.length && !busy && !LF ? (nI ? 'wr' : 'ok') : '',
      'ใบเช็ครูป',
      !C.length
        ? 'ยังไม่ได้ใส่'
        : busy
          ? `${C.length} ไฟล์ · กำลังตรวจ…`
          : LF
            ? `${C.length} ไฟล์`
            : `${C.length} ไฟล์ · ${nI ? 'ควรดู ' + nI + ' เรื่อง' : 'พร้อม ' + nOk}`,
    ) +
    (dtx ? chip('fl', IC.cal, '', 'วันที่ถ่าย', dtx) : '') +
    (L
      ? chip(
          'res',
          IC.fillI,
          nw ? 'wr' : 'ok',
          'ผลการเติม',
          `${nf} ไฟล์ · ${ns.toLocaleString()} จอ${nw ? ' · ต้องแก้ ' + nw : ''}${L.saved ? ' · บันทึกแล้ว' : ''}`,
        )
      : '');
  const go = st[3] === 'fl' && C.length && !LF ? `ไปเติม ${C.length} ไฟล์` : st[4];
  const TT = [
    ['blank', 'ทำใบเปล่าเดือนใหม่'],
    ['sdb', 'จอใหม่ / ฐานข้อมูลจอ'],
    ['pic', 'สร้างโฟลเดอร์แยกรูป'],
    ['shot', 'ใส่วันที่ถ่าย'],
    ['cmp', 'ตรวจโฟลเดอร์เทียบจอ'],
  ];
  const pose = !has
    ? 'idle'
    : st[0] === 'wr'
      ? 'warn'
      : !C.length && st[3] === 'fl'
        ? 'catchck'
        : LF
          ? 'party'
          : 'list';
  const hero = `<section class="h5hero" data-tour="hhero" aria-labelledby="hht">${mqOn() ? `<span class="h5mq" aria-hidden="true"><span class="mq">${mqPic(pose)}</span></span>` : ''}
  <span class="h5chip"><i class="${st[0]}"></i>${has ? `Playlist ${dtx ? dtx + ' · ' : ''}${nk}/11 แบบ` : 'ยังไม่ได้ใส่ Playlist'}</span>
  <h1 id="hht">${hl}</h1><p class="h5sub">${st[2]}</p>
  <div class="h5box" data-dz="any" data-tour="hflow"><p class="h5ph">${IC.up}<span>ลากไฟล์หรือทั้งโฟลเดอร์ของ Playlist และใบเช็ครูปมาวางที่นี่ ระบบแยกให้เอง (.xlsm = ใบเช็ค)</span></p>
   <div class="h5att">${chips}</div>
   <div class="h5bar"><div class="h5l"><button class="h5plus" data-a="pick" data-k="any" aria-label="เลือกไฟล์ Playlist หรือใบเช็ครูป" title="เลือกไฟล์"><svg viewBox="0 0 24 24"><path d="M12 5v14M5 12h14"/></svg></button>${FSA ? `<button class="h5q" data-a="ckdir">${IC.folder}เปิดใบเช็คทั้งโฟลเดอร์</button>` : ''}</div>
   <button class="btn primary h5go" data-a="tab" data-k="${st[3]}">${go}<span class="h5ar" aria-hidden="true"><svg viewBox="0 0 24 24"><path d="M5 12h14M13 6l6 6-6 6"/></svg></span></button></div></div>
  <div class="h5sc" role="group" aria-label="ทางลัดไปงานโฟลเดอร์และรูป">${TT.map(([k, t]) => `<button class="h5s" data-a="htool" data-k="${k}">${t}</button>`).join('')}</div></section>`;
  /* 5.1: เรื่องที่ควรดู — ก่อนเติม = คำเตือนของขั้นที่ 3 • หลังเติม = รายการต้องแก้ */
  const cut = (t, n) => {
    t = String(t || '');
    return t.length > n ? t.slice(0, n - 1) + '…' : t;
  };
  const MI = LF
    ? LF.res.flatMap(r =>
        r.rep
          .filter(isMust)
          .map(x => ({
            lv: 'wr',
            t: esc(cut(String(x[2]).replace(/^ตรวจ:\s*/, ''), 150)),
            p: esc([r.name, x[0], x[1]].filter(Boolean).join(' › ')),
          })),
      )
    : FI.map(x => ({ lv: x.lv, t: x.t, p: '' }));
  const LV = { er: ['er', 'ต้องแก้'], wr: LF ? ['wr', 'ต้องแก้'] : ['wr', 'ควรดู'], info: ['in', 'แจ้ง'] };
  const mh = LF
    ? nw
      ? `ต้องแก้ ${nw} เรื่อง`
      : 'ไม่มีเรื่องต้องตรวจ'
    : C.length
      ? busy
        ? 'กำลังตรวจใบเช็ค…'
        : MI.length
          ? `ก่อนเติม ลองดู ${MI.length} เรื่องนี้`
          : 'ไม่มีเรื่องที่ต้องดูก่อนเติม'
      : 'เรื่องที่ควรดูก่อนเติม';
  const mEmpty = `<p class="hint" style="margin:0">${LF ? (nn ? `มี “แจ้งให้ทราบ” ${nn} รายการ (ระบบตั้งใจไม่ใส่) ดูได้ในผลการเติม` : 'เปิดใบเช็คใน Excel ดูความถูกต้องอีกครั้งก่อนใช้งาน') : C.length ? (busy ? 'รอสักครู่ ระบบกำลังดูว่าใบเช็คแต่ละไฟล์ใช้ Playlist แบบไหน' : 'ใบเช็คทุกไฟล์มี Playlist ครบ ไม่มีคำเตือนในขั้นที่ 3') : 'ใส่ใบเช็ครูปแล้ว ระบบจะบอกตรงนี้ว่ามีอะไรควรดูก่อนกดเติม เช่น ขาด Playlist จอไม่ตรงฐานข้อมูล หรือใบเช็คข้ามวัน'}</p>`;
  const mt = LF ? (nw ? 'wr' : 'ok') : C.length && !busy ? (MI.some(x => x.lv !== 'info') ? 'wr' : 'ok') : '';
  const mustCard = `<section class="hcard h5must" data-tour="hkpi" aria-labelledby="hmu"><div class="hch"><h2 id="hmu"><i class="h5d ${mt}" aria-hidden="true"></i>${mh}</h2>${MI.length ? `<button class="linkb" data-a="tab" data-k="${LF ? 'res' : 'fl'}">${LF ? 'ดูในผลการเติม' : 'ไปขั้นที่ 3'}</button>` : ''}</div>
  ${
    MI.length
      ? MI.slice(0, 5)
          .map(
            x =>
              `<div class="h5it"><span class="hchip ${LV[x.lv][0]}">${LV[x.lv][1]}</span><span class="h5itx"><b>${x.t}</b>${x.p ? `<small>${x.p}</small>` : ''}</span></div>`,
          )
          .join('') +
        (MI.length > 5 ? `<p class="hint" style="margin:10px 0 0">และอีก ${MI.length - 5} เรื่อง</p>` : '')
      : mEmpty
  }</section>`;
  /* ตารางใบเช็ครูปวันนี้ */
  const rows = C.map((f, i) => {
    const r = R[i],
      x = LF && LF.res.find(q => q.name === f.name);
    let k,
      chip,
      note = '–',
      sc = '–',
      wn = '–',
      sub = '';
    if (r && !r.bad && !r.empty) sub = `${r.sheets} ชีต • ใช้ Playlist ${r.items.length} แบบ`;
    if (x) {
      const w = x.rep.filter(isMust).length;
      sc = x.rep.filter(isFilled).length;
      wn = w;
      if (!x.blob) {
        k = 'wait';
        chip = ['er', 'เติมไม่ได้'];
        note = (x.rep.find(isWarn) || [])[2] || 'ดูรายละเอียดในผลการเติม';
      } else if (w) {
        k = 'warn';
        chip = ['wr', 'ต้องแก้'];
      } else {
        k = 'done';
        chip = ['ok', 'เติมแล้ว'];
      }
    } else if (!r) {
      k = 'wait';
      chip = ['in', 'กำลังตรวจไฟล์…'];
    } else if (r.bad || r.empty) {
      k = 'wait';
      chip = ['er', 'ใช้ไม่ได้'];
      note = r.bad || 'ไม่พบชีตของใบเช็ครูป';
    } else if (r.ok) {
      k = 'ready';
      chip = ['in', 'พร้อมเติม'];
    } else {
      k = 'wait';
      chip = ['wr', 'ยังไม่พร้อม'];
      note =
        [
          r.miss
            ? 'ยังขาด Playlist ' +
              r.items
                .filter(q => !q.ok)
                .map(q => q.k)
                .join(', ')
            : '',
          r.nf.length ? `หาไม่พบ ${r.nf.length} จอ` : '',
        ]
          .filter(Boolean)
          .join(' • ') || '–';
    }
    return {
      k,
      h: `<div class="hrw" role="row"><span role="cell">${i + 1}</span><span role="cell" class="hfn"><b title="${esc(f.name)}">${esc(f.name)}</b>${sub ? `<small>${sub}</small>` : ''}</span><span role="cell">${sc}</span><span role="cell">${wn}</span><span role="cell"><span class="hchip ${chip[0]}">${chip[1]}</span></span><span role="cell" class="hnote">${esc(note)}</span></div>`,
    };
  });
  const T = [
      ['all', 'ทั้งหมด'],
      ['ready', 'พร้อมเติม'],
      ['warn', 'ต้องแก้'],
      ['done', 'เติมแล้ว'],
      ['wait', 'ยังไม่พร้อม'],
    ],
    cnt = { all: rows.length };
  for (const [k] of T.slice(1)) cnt[k] = rows.filter(r => r.k === k).length;
  if (!cnt[HTAB] && HTAB !== 'all') HTAB = 'all';
  const shown = rows.filter(r => HTAB === 'all' || r.k === HTAB);
  const table = C.length
    ? `<div class="htabs" role="tablist" aria-label="กรองใบเช็ครูป">${T.map(([k, t]) => `<button role="tab" aria-selected="${HTAB === k}" class="${HTAB === k ? 'on' : ''}" data-a="htab" data-k="${k}">${t}<em>${cnt[k]}</em></button>`).join('')}</div>
  <div class="htw"><div role="table" aria-label="ใบเช็ครูปวันนี้"><div class="hrw th" role="row"><span role="columnheader">#</span><span role="columnheader">ไฟล์ใบเช็ค</span><span role="columnheader">จอที่เติม</span><span role="columnheader">ต้องแก้</span><span role="columnheader">สถานะ</span><span role="columnheader">หมายเหตุ</span></div>${shown.map(r => r.h).join('')}</div></div>`
    : `<div class="hempty"><b>ยังไม่มีใบเช็ครูป</b><span>ใส่ใบเช็คของวันก่อนหน้าในขั้นที่ 3 หรือลากไฟล์ .xlsm มาวางที่หน้านี้</span><button class="btn secondary" data-a="tab" data-k="fl">${IC.fillI}ไปใส่ใบเช็ครูป</button></div>`;
  /* คอลัมน์ขวา */
  const fl = (() => {
    const M = new Map();
    for (const x of DB) if (x.pf && (!M.has(x.pf) || x.pd > M.get(x.pf))) M.set(x.pf, x.pd || 0);
    return [...M];
  })();
  const plCard = `<section class="hcard" aria-labelledby="hpl"><div class="hch"><h2 id="hpl">ไฟล์ Playlist</h2>${has ? '<button class="linkb" data-a="tab" data-k="dat">ดูทั้งหมด</button>' : ''}</div>${
    fl.length
      ? fl
          .slice(0, 4)
          .map(
            ([f, d]) =>
              `<div class="hfile"><span class="xi" aria-hidden="true">X</span><span><b title="${esc(f)}">${esc(f)}</b><small>${d ? 'วันที่ ' + thd(new Date(d)) : 'ใส่แล้ว'}</small></span><span class="hok" aria-hidden="true">${IC.okc}</span></div>`,
          )
          .join('') +
        `<p class="hint">${fl.length > 4 ? `และอีก ${fl.length - 4} ไฟล์ • ` : ''}ครบ ${nk} จาก 11 แบบ${PLX.some(x => !x.info) ? ` • อ่านไม่ได้ ${PLX.filter(x => !x.info).length} ไฟล์` : ''}</p>`
      : `<p class="hint" style="margin-top:0">ยังไม่ได้ใส่ Playlist ลากไฟล์มาวางที่หน้านี้ หรือ</p><div class="hbtns">${plpBtn('secondary')}<button class="btn secondary" data-a="tab" data-k="dat">${IC.up}ไปใส่ Playlist</button></div>`
  }</section>`;
  const resCard = `<section class="hcard" aria-labelledby="hrs"><h2 id="hrs">ผลการเติมล่าสุด</h2>${
    L
      ? `<div class="hfile"><span class="xi z" aria-hidden="true">${IC.fillI}</span><span><b>ใบเช็ครูป_เติมแล้ว.zip</b><small>${nf} ไฟล์ • ${ns.toLocaleString()} จอ${nw ? ` • ต้องแก้ ${nw}` : ''}</small></span><button class="ib" data-a="dlz" aria-label="ดาวน์โหลดใบเช็คที่เติมแล้ว (.zip)" title="ดาวน์โหลด (.zip)">${IC.dl}</button></div>${L.saved ? '<p class="hint">บันทึก / ดาวน์โหลดแล้ว</p>' : ''}<div class="hbtns">${FSA && !L.saved ? `<button class="btn primary" data-a="savedir">${IC.save}บันทึกทับไฟล์เดิม</button>` : ''}<button class="btn secondary" data-a="tab" data-k="res">ดูผลการเติม</button></div>`
      : '<p class="hint" style="margin-top:0">ยังไม่ได้เติมใบเช็คในรอบนี้ เติมเสร็จแล้วไฟล์จะขึ้นที่นี่</p>'
  }</section>`;
  const logCard = `<section class="hcard h5log" aria-labelledby="hlg"><div class="hch"><h2 id="hlg">บันทึกการทำงาน</h2><small class="h5lt">รอบนี้</small></div><ol>${LOG.slice(
    -8,
  )
    .map(x => `<li><time>${x.t}</time><span><b class="k ${x.c}">${x.k}</b> ${esc(x.m)}</span></li>`)
    .join('')}</ol></section>`;
  return `${hero}
 <div class="hrow h5row"><div class="h5main">${mustCard}<section class="hcard htbl" data-tour="htbl" aria-labelledby="htt"><div class="hch"><h2 id="htt">ใบเช็ครูปวันนี้</h2>${C.length ? '<button class="linkb" data-a="tab" data-k="fl">ไปขั้นเติมใบเช็ครูป</button>' : ''}</div>${table}</section></div><div class="hside" data-tour="hside">${logCard}${plCard}${resCard}</div></div>`;
}

/* ----- จอย้ายแพค ย้ายชีตให้ (4.1): สรุปในผลการเติม และในรายงาน.txt ----- */
const arrHas = a =>
  !!a &&
  (a.err ||
    a.moves.length ||
    a.relabeled.length ||
    a.sorted.length ||
    a.notes.some(x => !/ไม่พบใน Playlist/.test(x[1])));
const arrLab = a => {
  const g = new Map();
  for (const x of a.relabeled) {
    const k = x.sheet + '|' + x.from + '|' + x.to;
    if (!g.has(k)) g.set(k, { ...x, codes: [] });
    g.get(k).codes.push(x.code);
  }
  return [...g.values()];
};
const arrTxt = a => {
  if (!arrHas(a)) return [];
  const L = ['  จอย้ายแพค ย้ายชีตให้:'];
  if (a.err) L.push('    จัดจอไม่สำเร็จ — เติมแบบเดิม ไม่ได้ย้ายจอ');
  for (const m of a.moves) L.push(`    ย้าย ${m.code}: ${m.from} → ${m.to}${m.created ? ' (ชีตใหม่)' : ''}`);
  for (const x of arrLab(a))
    L.push(`    แก้ป้ายแพค ${x.codes.join(', ')} (ชีต ${x.sheet}): ${x.from} → ${x.to}`);
  for (const s of a.sorted) L.push(`    เรียงจอในชีต ${s} ตามเลขจอ`);
  for (const x of a.notes) L.push(`    ไม่ได้ย้าย ${x[0]}: ${x[1]}`);
  return L;
};
const vArr = () => {
  const F = last.res.filter(r => r.blob && arrHas(r.arr));
  if (!F.length) return '';
  const all = F.flatMap(r => r.arr.moves),
    nm = all.length,
    ns = new Set(F.flatMap(r => r.arr.moves.filter(m => m.created).map(m => r.name + '|' + m.to))).size,
    nl = F.reduce((t, r) => t + r.arr.relabeled.length, 0),
    nso = F.reduce((t, r) => t + r.arr.sorted.length, 0),
    ana = F.reduce((t, r) => t + (r.arr.ana || 0), 0),
    nt = F.flatMap(r => r.arr.notes.map(x => ({ sn: x[0], t: x[1], f: r.name })));
  const k = (n, t) => (n ? `<span><b>${n}</b>${t}</span>` : '');
  const grp = F.map(r => {
    const a = r.arr,
      rows = [
        ...a.moves.map(
          m =>
            `<li><b class="cd">${esc(m.code)}</b><span class="mv"><span>${esc(m.from)}</span><i aria-label="ไป">→</i><span>${esc(m.to)}</span>${m.created ? '<em>ชีตใหม่</em>' : ''}</span></li>`,
        ),
        ...arrLab(a).map(
          x =>
            `<li class="lb"><b class="cd">${esc(x.codes.join(', '))}</b><span class="mv">ป้ายแพคในชีต ${esc(x.sheet)}<s>${esc(x.from || '(ว่าง)')}</s><i aria-label="เป็น">→</i><span>${esc(x.to)}</span></span></li>`,
        ),
        ...a.sorted.map(
          s => `<li class="so"><b class="cd">${esc(s)}</b><span class="mv">เรียงจอในชีตตามเลขจอ</span></li>`,
        ),
        ...(a.err
          ? [
              '<li class="er"><b class="cd">ไม่ได้จัดจอ</b><span class="mv">จัดจอไฟล์นี้ไม่ได้ ระบบเติมแบบเดิมให้ (ไม่ได้ย้ายจอ ไม่แก้ป้ายแพค)</span></li>',
            ]
          : []),
      ];
    return rows.length
      ? `<div class="arf"><p class="arfn">${esc(r.name)}</p><ul class="arl">${rows.join('')}</ul></div>`
      : '';
  }).join('');
  const notes = [
    ana
      ? `หนัง วันที่ถ่าย และ “ออกวันที่” ย้ายตามจอครบ • ชีต Analysis แก้สูตรให้ชี้ตำแหน่งใหม่ ${ana} ช่อง`
      : nm
        ? 'หนัง วันที่ถ่าย และ “ออกวันที่” ย้ายตามจอครบ'
        : '',
    nm
      ? 'ปุ่มในใบเช็ค (คัดลอกชื่อหนัง / สร้างโฟลเดอร์) ของจอที่ย้ายไม่ได้ย้ายตาม เพราะปุ่มผูกกับโค้ดของชีตเดิม'
      : '',
    'ปิดได้ที่ “จอย้ายแพค ย้ายชีตให้” ใน “ตั้งค่าอื่น”',
  ].filter(Boolean);
  return `<section class="panel arr" aria-labelledby="arrt"><h3 class="sec-t" id="arrt">จอย้ายแพค ย้ายชีตให้<small>ตาม Playlist วันนี้</small></h3>
 <div class="arrk">${k(nm, 'จอย้ายชีต')}${k(ns, 'ชีตใหม่')}${k(nl, 'แก้ป้ายแพค')}${k(nso, 'ชีตที่เรียงใหม่')}${!nm && !nl && !nso && !grp ? '<span>ไม่มีจอที่ต้องย้าย</span>' : ''}</div>
 ${grp ? `<div class="arg">${grp}</div>` : ''}
 ${nt.length ? `<details class="arrd"><summary>ไม่ได้ย้าย ${nt.length} จอ</summary><ul>${nt.map(x => `<li>${esc(x.f)} • ชีต ${esc(x.sn)} • ${esc(x.t)}</li>`).join('')}</ul></details>` : ''}
 <ul class="arn">${notes.map(x => `<li>${x}</li>`).join('')}</ul></section>`;
};
/* ----- หน้าต่าง: วิธีใช้ / ต้อนรับ / วางรายชื่อ / ระบบทำงานอย่างไร ----- */
const vHelp =
  () => `<div class="ov"><div class="dlg" role="dialog" aria-modal="true" aria-labelledby="hlt"><div class="dlgh"><h2 id="hlt">วิธีใช้ประจำวัน</h2><button class="ib" data-a="help" aria-label="ปิด" data-focus>${IC.x}</button></div>
<ol class="hs">
<li><b>เตรียมไฟล์</b><span>Playlist ของวันนี้ 11 แบบ (สรุปรายการหนังแยกจอ 40Blue, 40Red, 80Blue, 80Red, CITY, Spare และ Signature Max, Show DC, BKJ1, BKJ2, Metro LED) กับใบเช็ครูปที่เติมแล้วของวันก่อนหน้า • ถ้ามีใบเช็ค CCTV / MRT ใส่ Playlist เพิ่มเติม Rama9 Connect, Digital MRT, Gateway X, Air Traveller, The 20 ด้วย (ไม่นับใน 11 แบบ)</span></li>
<li><b>1 ใส่ Playlist</b><span>ที่หน้า “เติมใบเช็ค” ลากไฟล์ Playlist ทั้งหมดมาวาง (ไฟล์ .zip เช่น จากหน้า PLAYLIST INBOX หรือดาวน์โหลดทั้งโฟลเดอร์จาก Google Drive ลากได้เลย ไม่ต้องแตกไฟล์) ดูว่าแผง “Playlist ทุกแพค” มีจอครบทุกแพคที่ใช้ และวันที่ด้านบนถูกต้อง • ถ้ามีงานของวันก่อนค้างอยู่ กด “ล้าง Playlist (เริ่มวันใหม่)” ที่ “อื่น ๆ เกี่ยวกับ Playlist” ด้านล่างของหน้าเติมใบเช็ค</span></li>
<li><b>หยุดหลายวัน (เช่น เสาร์–อาทิตย์)</b><span>วันทำงานถัดไป ลากไฟล์ .zip (หรือ Playlist) ของทุกวันที่หยุดลงขั้นที่ 1 พร้อมกัน ระบบเรียงวันให้ในกล่อง “ใส่ Playlist ไว้ … วัน” ตอนกดเติม ระบบเติมต่อกันทีละวันเอง (ใบเช็คที่ได้ของวันหนึ่งเป็นไฟล์ตั้งต้นของวันถัดไป) กดเติมครั้งเดียว บันทึกครั้งเดียว ผลเหมือนเติมทีละวัน • ถ้าขาดวันไหน หรือใบเช็คเติมล่าสุดไม่ถึงวันก่อนหน้า ระบบเตือนก่อนเติม</span></li>
<li><b>ใบเช็คจอในห้าง / อาคาร (ตั้งแต่ 4.4)</b><span>Siam Paragon (In Mall, Facade, Nextopia), Paragon Max, Parc Paragon / Interchange, Central Network (CTW 360), The District EM, The Panoramix, EMS 5M, UOB Live และ LIDO Connect — ใส่ Playlist ของสื่อเหล่านี้ในขั้นที่ 1 พร้อมไฟล์อื่น (ลาก .zip ได้) ระบบจับคู่ชีตในใบเช็คกับกลุ่มจอเอง ชื่อหนังตัดคำหน้าแบบที่ทีมเขียน (เช่น PRGFC_, EMS_5M_, UOB_LIVE_) • หนัง Content ของห้างใส่ # หรือไม่ใส่ตามแบบที่ทีมทำในแต่ละสื่อ • ไฟล์ที่ไม่ได้ส่งทุกวันใช้ฉบับล่าสุดที่มี • Playlist NTW (Nationwide) และ Customize Looker ระบบอ่านได้แล้ว แต่ยังไม่มีใบเช็คให้เติม</span></li>
<li><b>ดู Playlist ทีละจอ (ดูอย่างเดียว)</b><span>กด “ดูทีละจอ” ในแผง Playlist เพื่อดูหนังของแต่ละจอ เลือกแพคด้านบนหรือค้นรหัสจอได้ • ระบบเติมตาม Playlist ที่ใส่เสมอ ถ้า Playlist ผิด ให้แก้ที่ไฟล์แล้วใส่ใหม่</span></li>
<li><b>2 ใส่ใบเช็ครูป แล้วกดเติม</b><span>ลากใบเช็คของวันก่อนหน้าลงแผง “ใบเช็ครูป” ดูว่าแต่ละไฟล์ขึ้น “พร้อมเติม” วันที่ทำงานและรอบถูกต้อง แล้วกด “เติมใบเช็ค” • การตั้งค่าอยู่ที่ “ตั้งค่าอื่น” ปกติไม่ต้องเปลี่ยน</span></li>
<li><b>3 ดูผล แล้วบันทึก</b><span>ดู “ต้องตรวจ” (ระบบใส่ให้แล้ว แค่ดูว่าถูกไหม จัดกลุ่มตามหนัง) แล้วกด “บันทึกทับไฟล์เดิม” หรือ “ดาวน์โหลด (.zip)” • ใบเช็คที่ได้คือไฟล์ตั้งต้นของวันถัดไป</span></li></ol>
<h3>หน้าตาและผู้ช่วย</h3><ul class="hr2"><li>PHOTO CHECK STUDIO: แท็บด้านบน “เติมใบเช็ค” / “โฟลเดอร์และรูป” / “เครื่องมือ” • แต่ละหน้ามีเส้นทางขั้นตอนแบบวงกลมด้านบน บอกว่าทำถึงไหน กดที่ขั้นเพื่อไปขั้นนั้น • หน้าเติมใบเช็ค ลากไฟล์ Playlist และใบเช็คมาวางได้ ระบบแยกให้เอง • ทัวร์แนะนำ และ “ระบบทำงานอย่างไร” อยู่ในปุ่ม “ช่วยเหลือ” มุมขวาบน</li><li>โหมดมืดเป็นค่าเริ่มต้น สลับเป็นโหมดสว่างได้ที่ปุ่มมุมขวาบน (ระบบจำไว้ในเครื่อง)</li><li>“น้องโฟกัส” ผู้ช่วยตัวการ์ตูน บอกผลเป็นแถบในหน้า (ใต้เส้นทาง 4 ขั้น / ในแผงของเครื่องมือ) ตอนรับไฟล์ ตอนทำงานเสร็จ และตอนมีเรื่องต้องดู ไม่ลอยบังหน้า — แถบอยู่จนกว่าจะกด “ปิด” มีข้อความใหม่ หรือเปลี่ยนหน้า • ท่าดีใจ (เติมเสร็จ / บันทึกแล้ว) ขยับราว 4 วินาทีแล้วหยุด • อยู่ในกล่องรอระหว่างทำงาน • ปิด / เปิดได้ที่ปุ่มหน้ายิ้มมุมขวาบน • เครื่องที่ตั้งค่าลดการเคลื่อนไหวไว้ ตัวการ์ตูนจะไม่ขยับ</li></ul>
<h3>งานโฟลเดอร์และรูป (หน้าแยก, Chrome / Edge)</h3><ul class="hr2"><li>กดปุ่ม “งานโฟลเดอร์และรูป” ด้านบน (กลับมาเติมใบเช็ค กด “เติมใบเช็ครูป” งานที่ค้างไว้ไม่หาย) • แถบ 3 ขั้นด้านบน (5.5.82): ใบเช็คที่ใช้ → สร้างโฟลเดอร์แยกรูป → ใส่วันที่ถ่าย กดที่ขั้นเพื่อเปิดแผงวิธีทำ ปุ่มของเครื่องมือ และภาพตัวอย่าง • ขั้น “ใบเช็คที่ใช้” คือชุดที่ทุกเครื่องมือในหน้านี้อ่าน: ถ้าเพิ่งเติม ระบบใช้ใบที่เพิ่งเติมให้เลย ถ้ายังไม่เติม ใช้ใบในขั้นที่ 3 หรือกด “เปิดใบเช็คทั้งโฟลเดอร์” / ลากไฟล์มาวาง ไม่ต้องใส่ Playlist • เครื่องมือต้นเดือนและเครื่องมือที่ใช้เป็นครั้งคราวเป็นการ์ดด้านล่าง บอกสถานะ (เหลือง = รอทำ เขียว = เรียบร้อย แดง = ต้องแก้) กด “เปิด” แล้วเครื่องมือขึ้นในแผงด้านบน</li><li>สร้างโฟลเดอร์แยกรูป (4.2 แบบ Gallary • 5.5 ดาวน์โหลดเป็น .zip ได้): <b>ดาวน์โหลดโครงโฟลเดอร์ (.zip)</b> ไม่ต้องเลือกโฟลเดอร์ ชื่อจอจากใบเช็คของแต่ละคน แล้วคัดลอกโฟลเดอร์ Pic @ ไปวางในโฟลเดอร์ Gallary • หรือเลือกโฟลเดอร์แยกรูปครั้งแรกครั้งเดียว ระบบสร้างโฟลเดอร์ที่ยังไม่มีของรอบปัจจุบัน — แพค (Pic @ …) → รอบ (เช่น 10 Oct 2026 16-31) → จอ (ชื่อตามรอบก่อน จอที่ยังไม่มีโฟลเดอร์ตั้งชื่อจากใบเช็ค) → #Fast Ads, #Module ขาว / ดำ / สี • รอบที่เริ่มแบบเดิมไว้แล้ว (จอ → 10 OCT 26 → 16-31) สร้างต่อแบบเดิมจนจบรอบ และหนังทุกเรื่องของรอบนั้นตามใบเช็ค (รอบ 16–สิ้นเดือน = หนังใต้แถบ 16 ขึ้นไป) • ตั้งแต่วันที่ 16 เลือกได้ว่าจะสร้างรอบนี้ / รอบ 1–15 (จอที่ยังไม่ได้สร้างรอบแรก) / ทั้ง 2 รอบ • ช่อง “หนังที่ขึ้นจอถึงวันที่” = ทุกเรื่องในรอบ (ค่าปกติ) หรือเลือกวันที่ เพื่อสร้างเฉพาะหนังที่ขึ้นจอ (อยู่ใต้แถบวันที่) ไม่เกินวันนั้น • จับคู่จอจากรหัส DGT / ID, เลขจอ BKJ / METRO หรือชื่อจอ • ไม่ลบ ไม่ย้าย ไม่เปลี่ยนชื่อ และไม่แตะจอปิดถาวร</li><li>ใส่วันที่ถ่าย: ใส่วันที่ถ่ายจากไฟล์รูปลงช่องหลังชื่อหนังที่ยังว่าง ช่องที่มีเลขแล้วไม่แตะ และบอกเรื่องที่น่าจะลืมหรือใส่ผิด ดูรายการก่อนกดใส่ แล้วดาวน์โหลด หรือบันทึกทับในโฟลเดอร์ใบเช็ค (ไฟล์เดิมเก็บไว้ใน สำรองก่อนใส่วันที่ถ่าย) • ง่ายที่สุด: “เปิดใบเช็คทั้งโฟลเดอร์” เลือกโฟลเดอร์ใบเช็คจริงก่อน ระบบบันทึกกลับโฟลเดอร์เดิม</li><li>ตรวจโฟลเดอร์เทียบจอ: กด “เลือกโฟลเดอร์เทียบจอแล้วตรวจ” ระบบหาโฟลเดอร์รอบ (เช่น 10 Oct 16-31) แล้วเทียบว่าจอในชีต 40 BLUE / 40 RED / 80 BLUE / 80 RED / CITY / Spare ของใบเช็ค อยู่ในโฟลเดอร์แพคเดียวกันไหม จอไหนไม่มีโฟลเดอร์ จอไหนมีโฟลเดอร์หลายแพค และชื่อจอในโฟลเดอร์รวม Plan B TV 240 ตรงกับชื่อในโฟลเดอร์แพคไหม • ผลแยกเป็น “ต้องแก้ในใบเช็ค” / “ต้องแก้ในโฟลเดอร์” / “ให้ตรวจเอง” แต่ละจอบอกสิ่งที่ต้องทำ (ใช้ Playlist วันนี้ที่ใส่ไว้ตัดสินว่าฝั่งไหนผิด) • ยังไม่มีโฟลเดอร์รอบใหม่ ระบบตรวจรอบล่าสุดแทน • อ่านอย่างเดียว ไม่ย้าย ไม่สร้าง ไม่เปลี่ยนชื่อ</li><li>ใบเปล่าเดือนใหม่ (4.8): ขึ้นเดือนใหม่ เลือกใบเช็คเดือนล่าสุดของทุกคน (เช่น เปิดทั้งโฟลเดอร์ 10 OCT 26 / 16-30) แล้วกด “ทำใบเปล่าจากใบเช็ค” ระบบทำสำเนาใหม่ทุกไฟล์ (ชื่อเดิม) ล้างตั้งแต่แถบวันที่แถวแรกลงไปในทุกชีตจอ — รายชื่อหนัง แถบวันที่ “ออกวันที่” วันที่ถ่าย และสีพื้น — เก็บหัวตาราง จอ รหัส Format สถานที่ และสูตรไว้ แบบเดียวกับใบเปล่าที่ทำเอง จากนั้น “บันทึกลงโฟลเดอร์ใหม่” (เลือกโฟลเดอร์ว่างของเดือนใหม่ ระบบไม่ยอมบันทึกลงโฟลเดอร์ใบเช็คเดิม) หรือดาวน์โหลด .zip • ไฟล์เดิมไม่ถูกแก้</li><li>จอใหม่ / ฐานข้อมูลจอ (4.8): ใส่ไฟล์ฐานข้อมูลจอ (ชีต Data Base ที่มี Code และ รายชื่อคนรับผิดชอบ) ครั้งเดียว ระบบจำไว้ในเครื่อง แล้วเทียบกับใบเช็คในขั้น “ใบเช็คที่ใช้” ว่าใบของใครขาดจอ (จอนั้นจะไม่ถูกเติม) หรือมีจอที่ฐานข้อมูลบอกว่าเป็นของคนอื่น • จับคู่จากชื่อไฟล์ (คุณปัน.xlsm = ปัน) ตรวจจอ DGT / ID / Bangkok Jams / Metro LED • ตอนเติมใบเช็ค ขั้นที่ 3 ขึ้นเตือนเรื่องเดียวกัน และในรายงานมีบรรทัด “ฐานข้อมูลจอ” • ดูอย่างเดียว ไม่แก้ใบเช็ค</li><li>หน้าแบบเดิม (3.12.3) ยังเปิดได้ชั่วคราวจากลิงก์ “เปิดหน้าเดิม (3.12.3)” ท้ายหน้า (เปิดจากลิงก์ระบบ)</li></ul>
<h3>ระบบจัดให้อย่างไร</h3><ul class="hr2">
<li>วันที่ 1 ลงหนังที่ออนอยู่ทั้งหมด หนัง # ขึ้นก่อน (ไฮไลต์เหลือง) แล้วเรียง A–Z</li>
<li>จอย้ายแพค ย้ายชีตให้ (4.1): จอที่ Playlist วันนี้ย้ายแพค (เช่น อยู่ชีต Spare แต่ Playlist บอกว่า 40 RED) ระบบย้ายบล็อกจอไปชีตของแพคนั้นก่อนเติม หนัง วันที่ถ่าย และ “ออกวันที่” ไปด้วยครบ ไม่มีชีตของแพคนั้น = สร้างชีตใหม่ เรียงจอตามเลขจอ แก้ป้ายแพคที่เขียนผิด และแก้สูตรในชีต Analysis — ย้ายเฉพาะเมื่อใส่ Playlist ของแพคเดิมแล้วและจอไม่อยู่ในแพคเดิม แต่อยู่ในแพคใหม่แพคเดียว ปุ่มคัดลอก / สร้างโฟลเดอร์ของจอที่ย้ายไม่ย้ายตาม ปิดได้ในขั้นที่ 3</li>
<li>ด่านตรวจ Playlist: ระบบอ่านคอลัมน์ตามชื่อหัวตาราง ถ้าเจอสิ่งที่ไม่รู้จัก (หาคอลัมน์ไม่เจอ สถานะใหม่ วันที่อ่านไม่ได้ สื่อใหม่) จะเตือนในขั้นที่ 1 และถามยืนยันก่อนเติม หมายเหตุที่พูดถึงจอที่กำลังเติมแต่ระบบอ่านไม่ออกจะขึ้นใน “ควรตรวจ”</li>
<li>วันถัดไป หนังที่ยังไม่มีในใบเช็คและสถานะ “ขึ้นใหม่” จะลงใต้แถบวันที่ของวันนั้น หนังที่มีอยู่แล้วอยู่ที่เดิม ไม่ซ้ำ</li>
<li>หนังที่ยังอยู่ใน Playlist ถือว่ายังออนอยู่ “ออกวันที่ N” ใส่เมื่อหนังย้ายไปอยู่ในรายการถอด (วันที่ 1 ยังไม่ใส่) • หนังที่หายไปจาก Playlist ของจอนั้นเลย (ไม่อยู่ทั้งรายการออนและรายการถอด) ใส่ “ออกวันที่” = วันที่เติมให้ และบอกในผลการเติม ไฟล์เดิม / ต่อสัญญากลางรอบ ใช้แถวเดิม ไม่เพิ่มแถวซ้ำ</li>
<li>วันที่ถ่าย (ช่องหลังชื่อหนังที่ทีมใส่เอง) ย้ายตามชื่อหนังให้เอง ทุกคอลัมน์ — จอที่มีหลายจอในบล็อกเดียว (BKJ, Metro LED) ย้ายครบทุกจอ • ขึ้นเดือนใหม่ (วันที่ 1) ล้างวันที่ถ่ายของเดือนก่อนให้ • ระบบดูแลแค่รายชื่อหนังกับ “ออกวันที่” ไม่เขียนวันที่ถ่ายเอง</li>
<li>วันที่ 16 เป็นต้นไปทำต่อในรายการเดิม แถบวันที่เป็นอีกสี (เลือกสีได้ในขั้นที่ 3) หนังที่ต่อสัญญา / ขึ้นใหม่วันที่ 16 ลงแถวใหม่ใต้แถบ 16 แถวเดิมใส่ “ออกวันที่ 16” พอหนังถอดจริง ใส่วันถอดทั้งสองแถว (ถ้าต้องการเริ่มรายการใหม่ เปลี่ยนได้ใน “ตัวเลือกเพิ่มเติม”) แถบท้ายตารางเป็นวันถัดไปเสมอ</li>
<li>อ่านหมายเหตุใน Playlist ให้: ไม่ออน / ออนเฉพาะ / เฉพาะจอ / ทุกจอยกเว้น (Signature Max, Show DC — เทียบชื่อย่อจอ เช่น SO TWT สาทร AOT BIGY), ขึ้นเฉพาะ / ยกเว้นจอ (BKJ), Tags LEDMETRO (Metro LED)</li>
<li>Metro LED: สถานะอ่านจากสีแถว (เหลือง = ขึ้นใหม่, ส้ม = ขึ้นใหม่ไฟล์เดิม, ฟ้าอ่อน = ต่อสัญญา) และอ่านระยะสัญญา — วันเริ่มใช้วันที่ช้ากว่าระหว่างเริ่มออกอากาศกับเริ่มสัญญา</li>
<li>แถว #FAST_ADS / FastAd ไม่ใช่หนังโฆษณา: ไม่ใส่จาก Playlist และลบออกจากใบเช็คตอนเติม</li><li>Playlist Rama9 Connect / Digital MRT / Gateway X (ไม่มีช่องสถานะ): ช่องชื่อหนังสีเหลือง = ขึ้นใหม่ สีชมพู = ขึ้นใหม่ไฟล์เดิม กลุ่ม AD.ออก / Ads ถอด = หนังที่ถอด • Content อาคาร / Content Plan B ไม่ลงใบเช็ค Content อื่น (เช่น Content กทพ.) ลงเป็นหนัง # • MRT ส่วนต่อขยาย 20 สถานี (ท่าพระ–หลักสอง, เตาปูน–ท่าพระ) ใช้รายการส่วนต่อขยาย สถานีอื่นใช้ 18 สถานีเดิม</li><li>Air Traveller (IN = To Airport, OUT = To City) และ The 20 อ่านแบบ Signature Max แต่แยกเป็นสื่อของตัวเอง ไม่ใส่โฆษณา Programmatic (Vistar)</li><li>ใบเช็คแบบใหม่ (CCTV / MRT / Gateway X / Rama9 Connect / Air Traveller / THE 20): ช่องหมายเหตุต่อท้ายจอสุดท้ายย้ายตามชื่อหนัง และ “ออก N” เขียนแบบเดียวกับที่ชีตใช้อยู่</li><li>LA PlanB: Playlist ส่งเฉพาะวันที่รายการเปลี่ยน ใส่ฉบับล่าสุดที่มีได้ทุกวัน (เช็กลิสต์ขึ้น “ใช้ฉบับล่าสุดที่มี”) • ชีต LA PLANB จอ LA PlanB 1 และ 2 ใช้รายการเดียวกัน หนังใน “รายการปลด” ใส่ออกวันที่เป็นวันที่ไฟล์ใหม่เริ่ม หนังใหม่ลงใต้แถบวันนั้น</li><li>แถบวันที่ทำตามแบบของแต่ละใบ: ใบที่ใส่แถบวันถัดไปรอไว้ท้ายตาราง ระบบใส่ให้ ใบที่ไม่ใส่ ระบบก็ไม่ใส่ • วันที่ในแถบของจอที่ 2 เป็นต้นไปเป็นสูตร (=C25) หรือตัวเลขตามที่ใบนั้นใช้ • หนังต่อสัญญาวันที่ 16 ปกติแถวเดิมเขียน “ออก 16” ถ้าใบไหนไม่เขียน เลือก “ไม่ต้องเขียน” ที่ช่อง “แถวเดิมของหนังต่อสัญญาวันที่ 16” ใต้ชื่อไฟล์ในขั้นที่ 3 (ระบบจำไว้ตามชื่อไฟล์)</li><li>สีช่องว่างเหนือแถบวันที่ (แถบสีฟ้าอ่อนใต้รายการของจอที่หนังน้อยกว่า): เลือกได้ในขั้นที่ 3 ข้างสีแถบวันที่ และเลือกแยกรายไฟล์ได้ในรายการใบเช็ค • “ตามชีต” = ใช้สีที่ชีตใช้อยู่ (ปกติฟ้าอ่อน) ใบที่ไม่ได้เลือกสีได้ผลเหมือนเดิม</li><li>คำในช่องออกเขียนแบบเดียวกับที่ใบเช็คใช้อยู่ (“ออก 5” หรือ “ออกวันที่ 5”) ชีตที่ยังไม่มีหมายเหตุใช้แบบของชีตอื่นในไฟล์เดียวกัน • รหัสจอที่ขีดต่างจาก Playlist (ใบเช็ค DGT-174 / Playlist DGT174) จับคู่ให้ในสื่อเดียวกัน • หนัง Content ที่ใบเช็คเขียนไว้แบบไม่มี # ใช้แถวเดิม ไม่เพิ่มแถว # ซ้ำ</li></ul>
<h3>ข้อความ “ควรตรวจ” ที่พบบ่อย</h3><ul class="hr2">
<li><b>ต้องตรวจ / แจ้งให้ทราบ</b> (4.9) ผลการเติมแบ่งรายการควรตรวจเป็น 2 กลุ่ม: <b>ต้องตรวจ</b> = จอที่เติมไม่ได้ เติมจากรายการอื่นแทน จอที่ขาดตามฐานข้อมูล หรือชีตที่ระบบข้าม (ต้องดูทุกครั้ง) • <b>แจ้งให้ทราบ</b> = หนังที่ระบบตั้งใจไม่ใส่ (จำนวนครั้ง = 0 / ไม่ออน / ยกเว้น) ยังไม่ถึงวันเริ่ม หรือกันตกหล่น (พับไว้ ไม่ต้องแก้)</li>
<li><b>ไม่พบจอนี้ใน Playlist</b> ยังไม่ได้ใส่ Playlist ของสื่อนั้น หรือรหัสจอไม่ตรง ใส่ Playlist ให้ครบแล้วเติมใหม่</li>
<li><b>ใช้รายการของสื่ออื่น</b> ระบบเติมจากรายการใกล้เคียงให้ เทียบกับ Playlist อีกครั้ง (จอ Spare ที่ใช้รายการสื่ออื่น และจอ CITY ที่ใช้รายการ THE CITY เป็นเรื่องปกติ ไม่ขึ้นใน “ควรตรวจ”)</li>
<li><b>รหัสนี้อยู่ในหลายสื่อ</b> ตั้งชื่อชีตในใบเช็คให้มี 40/80 + Blue/Red, CITY หรือ Spare แล้วเติมใหม่</li>
<li><b>Bangkok Jam: หนังที่ Playlist ออนบางจอ</b> (5.5.97) ช่อง Type ใน Playlist เป็นจอทีละจอ (เช่น BKJ-14_… / BKJ2-45_…) → ชีตที่ไม่มีจอนั้นเลย ไม่ใส่หนังเรื่องนั้น • ชีตที่มีบางจอ ใส่ชื่อหนัง และใส่ <b>0 พื้นเทา</b> ในช่องของจอที่ไม่ออน (สูตร % นับ 0 เป็นตัวเลข จอนั้นจึงไม่ค้าง • หน้ามือถือและใส่วันที่ถ่ายไม่นับช่อง 0) • BKJ2 อ่านแถวรายจอจากชีตรายการหนังรายวันด้วย (เดิมไม่ลงเลย) • บอกในผลการเติมเป็น “ข้อมูล: Playlist ออนเฉพาะบางจอ”</li>
<li><b>บอกโฟลเดอร์ที่จะบันทึก</b> (5.5.96) ใต้ปุ่มบันทึกในหน้าผลการเติมบอกว่าจะบันทึกลงโฟลเดอร์ไหน พร้อมลิงก์ “เลือกโฟลเดอร์อื่น” • ถ้าโฟลเดอร์ที่จำไว้ไม่มีใบที่เติม (เช่น ยังจำโฟลเดอร์รอบก่อน) ปุ่มเปลี่ยนเป็น “เลือกโฟลเดอร์แล้วบันทึก” และขึ้นเตือนสีส้ม ระบบไม่บันทึกลงโฟลเดอร์นั้นเอง • ยังไม่เคยเลือกโฟลเดอร์ ปุ่มเป็น “เลือกโฟลเดอร์แล้วบันทึก” เลือกครั้งแรกแล้วระบบจำไว้</li>
<li><b>บันทึกทับไฟล์เดิมไม่ค้างแล้ว</b> (5.5.95) บางเครื่องกดบันทึกแล้วค้างที่ “ยังไม่ได้คำตอบจาก Chrome” เพราะกล่องถามสิทธิ์เล็ก ๆ ของ Chrome ไม่ขึ้น — ตอนนี้ถ้า Chrome ยังไม่ให้สิทธิ์ ระบบเปิดหน้าต่างเลือกโฟลเดอร์ที่โฟลเดอร์เดิมให้เลย กด “เลือกโฟลเดอร์” แล้วกด “แก้ไขไฟล์” ที่ Chrome ถามกลางจอ (ถ้ามีตัวเลือก “อนุญาตทุกครั้งที่เข้าชม” เลือกอันนั้น ครั้งหน้าไม่ต้องเลือกอีก) • ใช้กับบันทึกผลการเติม ใส่วันที่ถ่าย ใบเปล่าเดือนใหม่ จอใหม่ และการอ่านโฟลเดอร์รูป</li>
<li><b>หน้ามือถือ: ดู Playlist ของจอ</b> (5.5.94) กดจอแล้วกด “ดู Playlist ของจอนี้” เห็น Playlist ของจอนั้นตามลำดับในไฟล์ เรื่องที่ยังไม่ถ่ายเป็นแถบสีเหลือง (มีปุ่ม “ตัวถัดไป” และดูเฉพาะที่ยังไม่ถ่ายได้) • ท้ายรายการบอกเรื่องที่ Playlist ถอดแล้ว และชื่อในใบเช็คที่หาใน Playlist ไม่เจอ • ต้องใส่ Playlist ไว้ตอนกดส่งเข้าหน้ามือถือ • แก้รหัสจอในหน้ามือถือที่ขึ้นเป็นตัวเลข (เช่น 46.19…) และใบ MRT ที่ทุกจอขึ้นซ้ำกัน — อ่านหัวจอได้ทุกแบบใบ</li>
<li><b>จอใหม่ รอรายการหนัง</b> (5.5.93) ช่องจอที่ยังไม่มีหนัง และ Playlist ยังไม่มีจอนั้น (ใส่ Playlist ของแพคแล้ว ใบนี้เติมจออื่นแล้ว) ขึ้นเป็นแจ้งให้ทราบ ไม่ใช่ต้องแก้ — ไม่ต้องทำอะไร วันที่ Playlist มีจอนั้น กดเติมตามปกติ หนังลงให้เอง • อย่ากด “จอปิดถาวร”</li><li><b>ชื่อจอให้ตรงกับโฟลเดอร์</b> (5.5.92) ใส่จอใหม่ใช้ชื่อสถานที่และ Format จากชื่อโฟลเดอร์จอ (Gallary / โฟลเดอร์เทียบจอ) • Format จาก Playlist แปลงเป็นแบบโฟลเดอร์ (_43 → 43) • การ์ด “ชื่อจอในใบเช็ค” › “ไม่ตรงกับชื่อโฟลเดอร์จอ” ติ๊กแล้วกด “แก้ให้ตรงโฟลเดอร์”</li><li><b>ชื่อสถานที่ของจอ</b> (5.5.91) ระบบหาชื่อจาก Playlist → ฐานข้อมูลจอ → ชื่อโฟลเดอร์จอ (Gallary / โฟลเดอร์เทียบจอ) → พิมพ์เอง • จอที่ช่องสถานที่ยังว่าง ใส่ได้ที่ จอใหม่ / ฐานข้อมูลจอ › “จอที่ยังไม่มีชื่อสถานที่” • ตอนเติม (มีฐานข้อมูลจอ) ระบบใส่ชื่อในช่องที่ยังว่างให้เอง ไม่ทับชื่อเดิม</li><li><b>จอใหม่</b> (5.5.90) จอ DGT / ID ใน Playlist ที่ยังไม่อยู่ในใบเช็คของใคร และไม่มีในฐานข้อมูลจอ — ไปที่งานโฟลเดอร์และรูป › จอใหม่ / ฐานข้อมูลจอ แล้วโยนใบเช็คของคนที่ดูแลจอนั้น (ใบที่เติมแล้วก็ได้) ครั้งแรกกด “บันทึกฐานข้อมูลจอของเรา” ระบบจดจอของทีมจากใบเช็คที่ใส่ไว้ ไม่ต้องรอไฟล์จากบริษัท • เติมครั้งถัดไป หนังของจอใหม่ลงให้ตั้งแต่ต้นรอบ</li><li><b>มาช้า</b> (5.5.89) หนังที่เพิ่งมีใน Playlist แต่วันเริ่มสัญญาเป็นวันที่ใบเช็คเติมไปแล้ว (เช่น ทีม Playlist ลืมใส่แล้วมาใส่ทีหลัง หรือไม่ได้เขียน “ขึ้นใหม่”) ระบบลงใต้แถบวันที่ในชื่อหนัง เช่น …_24Nov26_… ลงใต้ 24 พ.ย. ไม่ย้อนไปแถบวันเริ่มสัญญา • ชื่อไม่มีวันที่ หรือวันที่ในชื่อก่อนวันเริ่มสัญญา / หลังวันที่เติม → ลงใต้แถบวันที่เติม • ครึ่งเดือนหลัง ชื่อที่เป็นวันที่ 1–15 ลงใต้แถบ 16 • งาน Freeze Screen ลงตามวันเริ่มเหมือนเดิม • วงเล็บท้ายชื่อบอกว่าลงใต้วันไหน ไม่ต้องแก้</li><li><b>กันตกหล่น</b> (4.2.1) หนังที่มีใน Playlist แต่ยังไม่เคยลงใบเช็คของจอนี้ และวันนี้ไม่ได้ “ขึ้นใหม่” ระบบจึงไม่เพิ่มให้ (วงเล็บบอกวันเริ่มในไฟล์) ดูว่าลืมลงไปหรือเปล่า ถ้าต้องมี ลงเองในใบเช็ค หรือเปิด “ลงหนังที่ยังไม่เคยลงให้เอง” ในขั้นที่ 3 (4.5) ระบบจะลงให้ใต้แถบวันที่ที่เติม • ส่วน “ขึ้นซ้ำ / ต่อสัญญา ใช้แถวเดิม” อยู่ในสรุปของชีต เป็นข้อมูลเฉย ๆ ไม่ต้องแก้</li>
<li><b>ไม่ใส่ตามหมายเหตุ / จำนวนครั้ง = 0</b> บอกหนังที่ระบบตั้งใจไม่ใส่ ดูว่าตรงกับ Playlist • งาน Freeze Screen (จำนวนครั้ง = 0) ติ๊กให้ใส่ได้ที่ขั้นที่ 3 ในการตั้งค่า</li>
<li><b>ยังไม่ใส่ เพราะวันเริ่มในไฟล์ยังไม่ถึง</b> หนังที่เริ่มหลังวันที่ทำงาน ระบบจะใส่ให้เองเมื่อถึงวันเริ่ม</li>

<li><b>มีรอบ 16–สิ้นเดือนแล้ว แต่วันที่ทำงานอยู่ในรอบ 1–15</b> วันที่ทำงานน่าจะผิด แก้ในขั้นที่ 3 แล้วเติมใหม่</li>
<li><b>ไม่ได้เติม / เติมไฟล์นี้ไม่ได้</b> ไฟล์เสีย หรือไม่ใช่ใบเช็ครูป (เช่น ใส่ไฟล์ Playlist ผิดขั้น) ไฟล์อื่นยังเติมตามปกติ ใส่ไฟล์ที่ถูกต้องแล้วเติมใหม่</li></ul>
<p class="hn">ถ้าผลไม่ตรง เก็บไฟล์ Playlist ใบเช็คก่อนเติม และไฟล์ zip ของวันนั้นไว้ส่งให้ผู้ดูแลระบบ</p>
<div class="dlgf"><button class="btn primary" data-a="htour">${IC.tour}ดูทัวร์แนะนำหน้านี้</button><button class="btn secondary" data-a="hhow">${IC.how}ระบบทำงานอย่างไร</button></div></div></div>`;
const vWelcome = () =>
  `<div class="ov"><div class="dlg welcome" role="dialog" aria-modal="true" aria-labelledby="wlt"><div class="wv" aria-hidden="true">${['l', 'l', 'l', '', 'l', 'l', 'l', '', 'l', 'a', 'l', ''].map(x => `<i class="${x}"></i>`).join('')}</div><div class="wb"><h2 id="wlt">ยินดีต้อนรับสู่ PHOTO CHECK STUDIO</h2><p>ใส่ Playlist ของวันนี้กับใบเช็ครูปของเมื่อวาน แล้วระบบจะเติมรายชื่อหนังลงใบเช็คให้ ไฟล์ทั้งหมดประมวลผลในเครื่องนี้ ไม่ถูกอัปโหลด</p><p>ใช้ครั้งแรก แนะนำให้ดูทัวร์สั้น ๆ ก่อน ใช้เวลาประมาณ 1 นาที</p><div class="dlgf"><button class="btn primary" data-a="wtour" data-focus>${IC.tour}เริ่มทัวร์แนะนำ</button><button class="btn secondary" data-a="whow">${IC.how}ระบบทำงานอย่างไร</button><button class="btn ghost" data-a="wskip">ข้าม เริ่มใช้งานเลย</button></div></div></div></div>`;
const vPaste = () =>
  `<div class="ov"><div class="dlg" role="dialog" aria-modal="true" aria-labelledby="pst"><div class="dlgh"><h2 id="pst">วางรายชื่อหนัง</h2><button class="ib" data-a="pastecancel" aria-label="ปิด">${IC.x}</button></div><p class="hint" style="margin-bottom:10px">วางรายชื่อหนัง บรรทัดละ 1 เรื่อง (คัดลอกจาก Excel หรือ Notepad ได้) หนังจะต่อท้ายรายการออนแอร์ของจอนี้</p><textarea id="pastebox" class="pastebox" aria-label="รายชื่อหนัง บรรทัดละ 1 เรื่อง" data-focus></textarea><div class="dlgf"><button class="btn primary" data-a="pasteok">เพิ่มเข้าจอนี้</button><button class="btn ghost" data-a="pastecancel">ยกเลิก</button></div></div></div>`;
function vHow() {
  const row = (g, c0, c1, c2, cls = '', k1 = '', k0 = '') =>
    `<tr class="${cls}"><td class="g">${g ? `<span class="cn">${g}</span>` : ''}</td><td class="c0 ${k0}">${c0}</td><td class="c1 ${k1}">${c1}</td><td class="c2">${c2}</td></tr>`;
  const sheet = `<div><div class="xl" role="img" aria-label="ตัวอย่างใบเช็ครูปหลังเติมวันที่ 3"><table><tbody><tr class="hdrrow"><td class="g"></td><td>วันที่ / หมายเหตุ</td><td>ชื่อหนังโฆษณา</td><td>นับ</td></tr>
 ${row(1, '1-Oct-26', '', '', 'xb')}${row(2, '', '#ประชาสัมพันธ์จอ', '12', '', 'y')}${row('', '', '#ข่าวสารเมือง', '12', '', 'y')}${row(3, '', 'กาแฟ ก รสใหม่', '11')}${row(4, 'ออกวันที่ 3', 'ธนาคาร ข แอปใหม่', '12', '', '', 'rd')}${row(5, '', 'รถยนต์ ค รุ่นใหม่', '10')}
 ${row(6, '2-Oct-26', '', '', 'xb')}${row('', '', 'ประกัน ง แผนครอบครัว', '6')}${row('', '3-Oct-26', '', '', 'xb')}${row('', '', 'มือถือ จ รุ่นพับได้', '3')}${row(7, '4-Oct-26', '', '', 'xb')}</tbody></table></div>
 <div class="xl" style="margin-top:10px" role="img" aria-label="แถบวันที่ของรอบ 16"><table><tbody>${row(8, '16-Oct-26', '', '', 'xb2')}</tbody></table></div><p class="fine">ตัวอย่างใบเช็คหลังเติมวันที่ 3 ชื่อหนังเป็นชื่อสมมติ</p></div>`;
  return `<div class="ov page"><div class="pg" role="dialog" aria-modal="true" aria-labelledby="howt"><div class="pgbar"><b>ระบบทำงานอย่างไร</b><button class="btn secondary" data-a="how" data-focus>${IC.x}ปิด</button></div><div class="pgin">
 <header class="pghero"><h1 id="howt">จาก Playlist 11 ไฟล์ ถึงใบเช็ครูปของทุกคน ในครั้งเดียว</h1><p>ทุกวันผู้ตรวจต้องนำรายชื่อหนังโฆษณาจาก Playlist ไปลงใบเช็ครูปของแต่ละคน ระบบนี้ทำส่วนนั้นให้ตามกฎที่ทีมใช้ทำมือ แล้วให้คนตรวจผลก่อนใช้งานจริง</p></header>
 <section class="flow" aria-label="เส้นทางของไฟล์">
 <div class="fnode"><span class="fic">11</span><b>Playlist ของวันนี้</b><small>ไฟล์ Excel จากอีเมลและ LINE ไม่ต้องเปลี่ยนชื่อไฟล์</small></div><div class="farrow" aria-hidden="true"></div>
 <div class="fnode main"><b>ระบบในเบราว์เซอร์</b><ol><li>อ่านรายชื่อหนังของทุกจอ</li><li>จับคู่จอกับชีตในใบเช็ครูป</li><li>จัดเรียงและใส่ “ออกวันที่” ตามกฎ</li></ol><small>ไฟล์ไม่ออกจากเครื่องนี้</small></div><div class="farrow" aria-hidden="true"></div>
 <div class="fnode"><span class="fic">.xlsm</span><b>ใบเช็ครูปของทุกคน</b><small>มาโคร รูปแบบ และสีเดิมอยู่ครบ ใช้ต่อได้ทันที พร้อมรายการ “ควรตรวจ”</small></div></section>
 <section class="pgsec"><h2>ก่อนและหลังใช้ระบบ</h2><div class="ba">
 <div class="bcol"><h3>เดิม ทำมือ</h3><ol><li>เปิด Playlist ทีละไฟล์</li><li>คัดลอกรายชื่อหนังลง Notepad</li><li>วางลงใบเช็คทีละจอ แล้วจัดเรียงและใส่ “ออกวันที่” เอง</li></ol><p class="tm"><b>1–2 ชม.</b>ต่อวัน รวมทุกคน</p></div>
 <div class="bcol after"><h3>ตอนนี้ ใช้ระบบ</h3><ol><li>ใส่ Playlist ของวันนี้</li><li>ตรวจ / แก้ไข (ไม่บังคับ)</li><li>ใส่ใบเช็คของเมื่อวาน แล้วกดเติม</li><li>อ่าน “ควรตรวจ” แล้วดาวน์โหลด</li></ol><p class="tm"><b>ประมาณ 10 นาที</b>ต่อวัน</p></div></div>
 <p class="fine">เวลาเป็นค่าประมาณ จะจับเวลาจริงช่วงทดลองใช้คู่ขนานกับการทำมือ</p></section>
 <section class="pgsec"><h2>ในใบเช็ครูป ระบบจัดให้แบบนี้</h2><div class="demo">${sheet}<ol class="callouts">
 <li><span class="cn">1</span><span><b>แถบวันที่สีน้ำเงิน</b> วันแรกของรอบ 1–15 ลงหนังที่ออนอยู่ทั้งหมด</span></li>
 <li><span class="cn">2</span><span><b>หนัง # ขึ้นก่อน</b> และไฮไลต์สีเหลือง</span></li>
 <li><span class="cn">3</span><span><b>หนังอื่นเรียง A–Z และ ก–ฮ</b> แบบเดียวกับที่ Excel เรียง</span></li>
 <li><span class="cn">4</span><span><b>“ออกวันที่ N” ตัวแดง</b> ใส่เมื่อถึงวันที่หนังออก ไฟล์เดิม / ต่อสัญญา ไม่ใส่</span></li>
 <li><span class="cn">5</span><span><b>วันที่ถ่ายในช่องหลังชื่อหนัง</b> (ทุกจอ) ย้ายตามชื่อหนังให้เอง ขึ้นเดือนใหม่ล้างให้</span></li>
 <li><span class="cn">6</span><span><b>หนังใหม่ของแต่ละวัน</b> (สถานะ “ขึ้นใหม่”) ลงใต้แถบวันที่ของวันนั้น ไม่ซ้ำกับของเดิม</span></li>
 <li><span class="cn">7</span><span><b>แถบท้ายตารางเป็นวันถัดไป</b> ไว้ลงหนังของพรุ่งนี้</span></li>
 <li><span class="cn">8</span><span><b>วันที่ 16 ทำต่อในรายการเดิม</b> แถบวันที่ 16 เป็นต้นไปเป็นอีกสี (ค่าเริ่มต้นสีฟ้า เลือกสีได้) หนังที่ต่อสัญญาวันที่ 16 ลงใหม่ใต้แถบ 16 แถวเดิมใส่ “ออกวันที่ 16” พอถอดจริงใส่วันถอดทั้งสองแถว</span></li></ol></div></section>
 <section class="pgtwo"><div><h2>ข้อมูลลูกค้าปลอดภัย</h2><ul><li>ไฟล์ Playlist และใบเช็คประมวลผลในเบราว์เซอร์ของเครื่องนี้ ไม่ถูกอัปโหลดไปที่ใด แม้เปิดระบบจากลิงก์</li><li>ใช้แบบออฟไลน์ได้ โดยดาวน์โหลดไฟล์ระบบไปเปิดในเครื่อง</li><li>ทุกครั้งที่เติม ระบบสรุปรายการ “ควรตรวจ” ให้คนตรวจซ้ำ คนเป็นผู้ตัดสินสุดท้ายก่อนใช้งานจริง</li></ul></div>
 <div><h2>สร้างด้วยอะไร</h2><ul><li><b>Claude</b> (AI ของ Anthropic) ช่วยถอดกฎจากใบเช็คที่ทีมทำมือ เขียนระบบ และทดสอบกับไฟล์จริง</li><li><b>SheetJS</b> อ่านไฟล์ Excel และ <b>JSZip</b> แก้ไฟล์ .xlsm โดยมาโครอยู่ครบ</li><li><b>n8n</b> (ไม่บังคับ) รวบรวม Playlist จาก Gmail ลง Google Drive ทุกชั่วโมง พร้อมอีเมลบอกว่าได้ครบหรือยัง</li></ul></div></section>
 <div class="pgcta"><button class="btn primary big" data-a="how">เริ่มใช้งาน</button><button class="btn secondary big" data-a="howtour">${IC.tour}ดูทัวร์แนะนำ</button></div>
 </div></div></div>`;
}

/* ----- ทัวร์แนะนำ: ชี้ทีละจุดในหน้าที่เปิดอยู่ ----- */
const TOURS = {
  dat: [
    {
      t: 'steps',
      h: 'เมนูด้านซ้าย = ขั้นของงาน',
      p: 'ไล่จากบนลงล่าง เมนูบอกว่าแต่ละขั้นทำไปถึงไหน (เช่น 11 จาก 11 แบบ) กดเพื่อไปขั้นนั้นได้ “หน้าหลัก” สรุปงานทั้งหมดของวันนี้',
    },
    {
      t: 'sect',
      h: '2 ส่วนของระบบ',
      p: '“เติมใบเช็ครูป” คืองานประจำวัน 4 ขั้น ส่วน “งานโฟลเดอร์และรูป” รวมเครื่องมือสร้างโฟลเดอร์แยกรูป ใส่วันที่ถ่าย และตรวจโฟลเดอร์เทียบจอ ไว้อีกหน้า กดสลับได้ตลอด งานที่ค้างไว้ไม่หาย',
    },
    {
      t: 'drop-pl',
      h: 'ใส่ Playlist ของวันนี้',
      p: 'ลากไฟล์ Playlist ทุกไฟล์มาวางพร้อมกัน หรือคลิกเพื่อเลือกไฟล์ ไม่ต้องเปลี่ยนชื่อไฟล์ ระบบอ่านวันที่จากชื่อไฟล์ให้',
    },
    {
      t: 'wall',
      h: 'เช็กลิสต์ 11 แบบ',
      p: 'แต่ละช่องคือ Playlist 1 แบบ ช่องจะสว่างพร้อมไฟเขียวเมื่อใส่ไฟล์แล้ว ช่องเส้นประคือแบบที่ยังขาด ไฟเหลืองคือวันที่ไม่ตรงกับวันทำงาน • ใส่หลายวัน: แถวล่างของช่องบอกทีละวัน (✓ มี ↺ ใช้ของวันก่อน ✕ ไม่มี)',
    },
    {
      t: 'date',
      h: 'วันที่ของ Playlist',
      p: 'ต้องเป็นวันที่จะเติม และบอกว่าเป็นรอบ 1–15 หรือ 16–สิ้นเดือน ถ้าไม่ตรง แก้ได้ในขั้นที่ 3',
    },
    {
      t: 'next1',
      h: 'ไปขั้นต่อไป',
      p: 'ใส่ครบแล้วกด “ไปเติมใบเช็ครูป” ได้เลย ถ้าต้องแก้รายการหนังก่อน กด “ตรวจ / แก้ไขก่อน”',
    },
    {
      t: 'hdr',
      h: 'มุมขวาบน',
      p: 'วันที่ของ Playlist และรอบที่ระบบใช้ • ปุ่มหน้ายิ้มเปิด / ปิดผู้ช่วย “น้องโฟกัส” • ปุ่มสุดท้ายสลับโหมดสว่างและมืด • “ระบบทำงานอย่างไร” และ “แนะนำการใช้” อยู่ใต้เมนูด้านซ้าย',
    },
  ],
  pl: [
    {
      t: 'plseg',
      h: 'แก้รายจอ หรือแก้ทุกจอพร้อมกัน',
      p: 'แก้รายจอ: เลือกจอแล้วแก้หนังในตาราง แก้ทุกจอพร้อมกัน: ค้นชื่อหนังแล้วปลด คืน ลบ หรือเปลี่ยนชื่อในทุกจอที่พบ',
    },
    {
      t: 'chips',
      h: 'กรองตามสื่อ',
      p: 'เลือกสื่อ หรือพิมพ์รหัสจอ เช่น DGT009 ในช่องค้นหา แล้วคลิกการ์ดจอเพื่อเปิดตาราง',
    },
    {
      t: 'plnext',
      h: 'ขั้นนี้ไม่บังคับ',
      p: 'ถ้า Playlist ถูกต้องแล้ว กด “ไปเติมใบเช็ครูป” ได้เลย ถ้าแก้ไว้และจะเก็บไว้ใช้ต่อ กด “บันทึกโปรเจกต์” ใน “อื่น ๆ เกี่ยวกับ Playlist” ด้านล่างของหน้าเติมใบเช็ค',
    },
  ],
  ed: [
    { t: 'edhead', h: 'จอที่กำลังแก้', p: 'รหัสจอ ชื่อจอ และสื่อของจอนี้ การแก้มีผลกับการเติมครั้งนี้ทันที' },
    {
      t: 'edtbl',
      h: 'ตารางหนังในจอ',
      p: 'สวิตช์เปิด = ออนแอร์ ปิด = ปลด แก้ชื่อหนังหรือสถานะได้ในช่อง ใส่สถานะ “ถอด” ก็ปลดให้ ลูกศรเลื่อนลำดับ ถังขยะลบแถว',
    },
    {
      t: 'edtools',
      h: 'เพิ่มหนัง',
      p: '“+ เพิ่มหนัง” เพิ่มทีละเรื่อง “วางรายชื่อหลายบรรทัด” วางรายชื่อที่คัดลอกจาก Excel หรือ Notepad ได้ทีเดียวหลายเรื่อง',
    },
    { t: 'edback', h: 'กลับไปรายการจอ', p: 'แก้เสร็จแล้วกลับไปเลือกจออื่น จอที่แก้แล้วจะมีป้าย “แก้แล้ว”' },
  ],
  fl: [
    {
      t: 'drop-ck',
      h: 'ใส่ใบเช็ครูปของเมื่อวาน',
      p: 'ลากใบเช็ครูปของวันก่อนหน้ามาวาง ใส่ของทุกคนพร้อมกัน หรือเฉพาะของคุณก็ได้',
    },
    {
      t: 'ready',
      h: 'ดูว่าแต่ละไฟล์พร้อมไหม',
      p: 'ระบบดูว่าใบเช็คแต่ละไฟล์ใช้ Playlist แบบไหน จุดเขียวคือมีแล้ว สีเหลืองคือยังขาดหรือหาจอไม่พบ ถ้าขาดยังกดเติมได้ แต่จอนั้นจะขึ้นใน “ควรตรวจ”',
    },
    {
      t: 'settings',
      h: 'วันที่และรอบ',
      p: 'ปกติเว้นว่างไว้ ระบบใช้วันที่จากชื่อไฟล์ Playlist ถ้าพิมพ์เอง ระบบจะบอกวันที่ที่อ่านได้ใต้ช่อง ดูว่ารอบถูกต้อง เปิด “เติมแบบที่ทีมทำมือ” ไว้เสมอ และเลือกสีแถบวันที่ได้ (ปกติใช้ “ตามชีต”) ตัวเลือกเพิ่มเติมทุกตัวมีคำอธิบายใต้ตัวเลือก',
    },
    { t: 'fill', h: 'กดเติม', p: 'ระบบเติมทุกไฟล์ในครั้งเดียว ใช้เวลาไม่กี่วินาที แล้วพาไปหน้าผลการเติม' },
  ],
  res: [
    {
      t: 'sum',
      h: 'สรุปผล',
      p: 'เติมไปกี่จอ บันทึกแล้วหรือยัง • ปุ่มดาวน์โหลด / บันทึกทับไฟล์เดิมอยู่ตรงนี้ • การ์ดด้านล่างสรุปเป็นประโยค รายการ “ต้องแก้” เรียงเป็นข้อ (กด “ดูในไฟล์”) และ “แจ้งให้ทราบ” แยกตามประเภท',
    },
    {
      t: 'rlist',
      h: 'ไฟล์ทั้งหมด',
      p: 'กดลูกศรท้ายแต่ละไฟล์เพื่อดูรายละเอียด (ต้องแก้ / แจ้งให้ทราบ / สรุปแต่ละชีต) แล้วตรวจในใบเช็คให้เรียบร้อยก่อนใช้งาน • ดาวน์โหลดทีละไฟล์ได้',
    },
    {
      t: 'dlz',
      h: 'ดาวน์โหลด',
      p: 'กดเพื่อบันทึกไฟล์ zip ที่มีใบเช็คทุกไฟล์ ไฟล์ยังไม่ถูกบันทึกจนกว่าจะกดปุ่มนี้ ใบเช็คที่ได้คือไฟล์ตั้งต้นของพรุ่งนี้',
    },
    {
      t: 'tlink',
      h: 'งานโฟลเดอร์และรูป',
      p: 'เติมเสร็จแล้ว ถ้าจะสร้างโฟลเดอร์แยกรูปของหนังใหม่ ใส่วันที่ถ่าย หรือตรวจโฟลเดอร์เทียบจอ กดปุ่มนี้ ระบบใช้ใบเช็คที่เพิ่งเติมให้เลย',
    },
  ],
  home: [
    {
      t: 'sect',
      h: 'แท็บด้านบน',
      p: '“เติมใบเช็ครูป” = งานประจำวัน • “งานโฟลเดอร์และรูป” = สร้างโฟลเดอร์แยกรูป ใส่วันที่ถ่าย ตรวจเทียบจอ • “วิธีใช้” = ขั้นตอนและกฎทั้งหมด',
    },
    { t: 'steps', h: 'เมนูด้านซ้าย', p: 'ขั้นของงานประจำวัน บอกว่าแต่ละขั้นทำไปถึงไหน กดเพื่อไปขั้นนั้น' },
    {
      t: 'hhero',
      h: 'หน้าหลัก',
      p: 'บอกว่าวันนี้ถึงไหนแล้ว • ลากไฟล์ Playlist และใบเช็คมาวางที่หน้านี้ได้เลย ระบบแยกให้เอง (.xlsm = ใบเช็ค) • ทางลัดด้านล่างพาไปงานโฟลเดอร์และรูป',
    },
    {
      t: 'hflow',
      h: 'กล่องไฟล์ของวันนี้',
      p: 'ป้ายบอก Playlist กี่แบบ (จาก 11) • ใบเช็คกี่ไฟล์ ควรดูกี่เรื่อง • วันที่ถ่าย • ผลการเติม กดป้ายเพื่อไปขั้นนั้น • ปุ่ม + เลือกไฟล์ • ปุ่มใหญ่พาไปสิ่งที่ควรทำต่อ',
    },
    {
      t: 'hkpi',
      h: 'เรื่องที่ควรดู',
      p: 'ก่อนเติม = คำเตือนเดียวกับขั้นที่ 3 (ขาด Playlist ฐานข้อมูลจอ ใบเช็คข้ามวัน ฯลฯ) • หลังเติม = รายการ “ต้องแก้”',
    },
    {
      t: 'htbl',
      h: 'ใบเช็ครูปวันนี้',
      p: 'แต่ละไฟล์พร้อมเติมไหม เติมแล้วกี่จอ ควรตรวจกี่รายการ กดแท็บเพื่อกรอง',
    },
    {
      t: 'hside',
      h: 'บันทึกการทำงานและไฟล์',
      p: 'บันทึกการทำงาน = ระบบทำอะไรไปแล้วในรอบนี้ (ปิดหน้าแล้วหาย) • ไฟล์ Playlist ที่ใส่แล้ว • ผลการเติมล่าสุด (ดาวน์โหลด / บันทึกทับได้จากตรงนี้)',
    },
    {
      t: 'hdr',
      h: 'มุมขวาบน',
      p: 'ค้นหา (Ctrl K) หาจอ ใบเช็ค หรือเครื่องมือ • วันที่ของ Playlist และรอบ • เปิด / ปิดน้องโฟกัส • สลับโหมดสว่าง / มืด',
    },
  ],
  tools: [
    {
      t: 'sect',
      h: 'หน้างานโฟลเดอร์และรูป',
      p: 'แยกออกจากการเติมใบเช็ค กด “เติมใบเช็ครูป” เพื่อกลับไปขั้นที่ค้างไว้ งานที่ทำไว้ไม่หาย',
    },
    {
      t: 'tsteps',
      h: 'งานประจำวัน 4 ขั้น',
      p: 'ใบเช็คที่ใช้ → สร้างโฟลเดอร์แยกรูป → ใส่วันที่ถ่าย → ส่งเข้าหน้ามือถือ ทำตามลำดับ วงมีเครื่องหมายถูก = ทำแล้ว กดที่ขั้นเพื่อเปิดวิธีทำ • ใต้เส้นทาง น้องโฟกัสบอกว่าต้องทำอะไรต่อ',
    },
    {
      t: 'tsrc',
      h: 'ใบเช็คที่ใช้',
      p: 'ทุกเครื่องมือในหน้านี้อ่านใบเช็คชุดนี้ ถ้าเพิ่งเติม ระบบใช้ใบที่เพิ่งเติมให้เลย จะใช้ใบในเครื่อง (เช่น ตอนใส่วันที่ถ่าย) กด “เปิดใบเช็คทั้งโฟลเดอร์” เลือกโฟลเดอร์ใบเช็ค',
    },
    {
      t: 'drop-tc',
      h: 'หรือลากไฟล์มาวาง',
      p: 'ลากใบเช็คที่เติมแล้วมาวาง หรือคลิกเพื่อเลือกไฟล์ ไม่ต้องใส่ Playlist',
    },
    {
      t: 'tguide',
      h: 'วิธีทำและภาพตัวอย่าง',
      p: 'ด้านซ้ายบอกวิธีทำทีละข้อ (วงสีเขียว = ทำแล้ว) ต่อด้วยปุ่มของเครื่องมือ ด้านขวาเป็นภาพตัวอย่างว่าจะได้อะไร ติดปัญหา เปิด “ถ้าเจอปัญหา”',
    },
    {
      t: 'tpic',
      h: 'สร้างโฟลเดอร์แยกรูป',
      p: 'กด “ดาวน์โหลดโครงโฟลเดอร์ (.zip)” ได้เลย แล้วคัดลอกโฟลเดอร์ Pic @ ไปวางในโฟลเดอร์ Gallary หรือเลือกโฟลเดอร์แยกรูปให้ระบบสร้างเฉพาะที่ยังไม่มี ไม่ลบ ไม่ย้ายของเดิม',
    },
    {
      t: 'tshot',
      h: 'ใส่วันที่ถ่าย',
      p: 'ระบบดูวันที่ถ่ายจากไฟล์รูป แล้วใส่ลงช่องหลังชื่อหนังที่ยังว่าง ดูรายการก่อนกดใส่ แล้วกดบันทึกทับ (ไฟล์เดิมเก็บไว้ในโฟลเดอร์สำรอง)',
    },
    {
      t: 'tcmp',
      h: 'ตรวจโฟลเดอร์เทียบจอ',
      p: 'เทียบจอในใบเช็คกับโฟลเดอร์เทียบจอ Plan B TV BKK ว่าอยู่ถูกแพคไหม อ่านอย่างเดียว ไม่ย้ายไฟล์',
    },
    {
      t: 'tother',
      h: 'เลือกเครื่องมือ',
      p: 'ใช้ต้นเดือน หรือเป็นครั้งคราว แต่ละปุ่มบอกสถานะ กดแล้วเครื่องมือนั้นขึ้นในแผงด้านล่าง',
    },
  ],
};
const tq = t => document.querySelector(`[data-tour="${t}"]`);
function tourStart(key, auto) {
  const L = (TOURS[key] || []).filter(s => tq(s.t));
  if (auto) store.set('ps_tour_' + key, '1');
  if (!L.length) {
    if (!auto) say('หน้านี้ยังไม่มีทัวร์แนะนำ');
    return;
  }
  store.set('ps_tour_' + key, '1');
  TOUR = { key, L, i: 0 };
  TDRAWN = '';
}
function tourDraw() {
  const box = $('#tour');
  if (!TOUR) {
    if (box.innerHTML) box.innerHTML = '';
    TDRAWN = '';
    return;
  }
  const s = TOUR.L[TOUR.i],
    el = tq(s.t);
  if (!el) {
    TOUR = null;
    box.innerHTML = '';
    return;
  }
  const n = TOUR.L.length,
    i = TOUR.i;
  box.innerHTML = `<div class="tcatch"></div><div class="thole"></div><div class="tbub" role="dialog" aria-modal="true" aria-labelledby="tbt" aria-describedby="tbp"><p class="tc">${i + 1} จาก ${n}</p><h3 id="tbt">${s.h}</h3><p id="tbp">${s.p}</p><div class="tdots" aria-hidden="true">${TOUR.L.map((_, j) => `<i class="${j === i ? 'on' : ''}"></i>`).join('')}</div><div class="tbtn"><button class="btn ghost" data-a="tend">ปิดทัวร์</button><span class="sp"></span>${i ? '<button class="btn secondary" data-a="tprev">ย้อนกลับ</button>' : ''}<button class="btn primary" data-a="tnext">${i === n - 1 ? 'เข้าใจแล้ว' : 'ถัดไป'}</button></div></div>`;
  const k = TOUR.key + ':' + i;
  if (TDRAWN !== k) {
    TDRAWN = k;
    const r = el.getBoundingClientRect();
    if (r.top < 8 || r.bottom > innerHeight - 200)
      el.scrollIntoView({ block: r.height > innerHeight * 0.55 ? 'start' : 'center' });
  }
  tourPlace();
  const b = box.querySelector('[data-a=tnext]');
  if (b) b.focus({ preventScroll: true });
}
function tourPlace() {
  if (!TOUR) return;
  const el = tq(TOUR.L[TOUR.i].t),
    h = $('#tour .thole'),
    b = $('#tour .tbub');
  if (!el || !h || !b) return;
  const r = el.getBoundingClientRect(),
    p = 6,
    vw = document.documentElement.clientWidth,
    vh = innerHeight;
  const T = Math.max(4, r.top - p),
    L = Math.max(4, r.left - p),
    Rr = Math.min(vw - 4, r.right + p),
    B = Math.min(vh - 4, r.bottom + p);
  Object.assign(h.style, {
    top: T + 'px',
    left: L + 'px',
    width: Math.max(0, Rr - L) + 'px',
    height: Math.max(0, B - T) + 'px',
  });
  const bw = b.offsetWidth,
    bh = b.offsetHeight;
  let y = B + 12;
  if (y + bh > vh - 8) {
    y = T - 12 - bh;
    if (y < 8) y = Math.max(8, vh - bh - 12);
  }
  b.style.top = y + 'px';
  b.style.left = Math.min(Math.max(8, L), vw - bw - 8) + 'px';
}
addEventListener('resize', tourPlace);
addEventListener('scroll', tourPlace, { passive: true });

/* ----- วาดหน้าจอ (เก็บโฟกัส ตำแหน่งเคอร์เซอร์ และตำแหน่งเลื่อนของตารางไว้) ----- */
const focusKey = el =>
  !el || el === document.body
    ? null
    : el.id
      ? { id: el.id }
      : el.dataset && el.dataset.f
        ? { f: el.dataset.f, i: el.dataset.i }
        : el.dataset && el.dataset.a
          ? { a: el.dataset.a, k: el.dataset.k }
          : null;
const findKey = k => {
  if (!k) return null;
  try {
    if (k.id) return document.getElementById(k.id);
    if (k.f) return document.querySelector(`[data-f="${CSS.escape(k.f)}"][data-i="${CSS.escape(k.i)}"]`);
    return document.querySelector(
      `[data-a="${CSS.escape(k.a)}"]${k.k != null ? `[data-k="${CSS.escape(k.k)}"]` : ''}`,
    );
  } catch (_) {
    return null;
  }
};
function softView() {
  if (PTR) DEFER = true;
  else view();
}
/* 5.1: บันทึกการทำงานของรอบนี้ — เทียบสถานะกับครั้งก่อนทุกครั้งที่วาดหน้า (อยู่ในหน่วยความจำ ปิดหน้าแล้วหาย) */
let LOG = [],
  LOGS = null;
const hm5 = () => {
  const d = new Date();
  return String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0');
};
function logTick() {
  try {
    const P = LOGS || {},
      add = (k, m, c) => {
        LOG.push({ t: hm5(), k, m, c: c || '' });
        if (LOG.length > 16) LOG.shift();
      };
    const nk = KINDS.filter(K => !K.x && DB.some(K.has)).length,
      R = C.map(readyOf),
      busy = R.some(r => !r);
    let dk = '';
    if (DB.length) {
      try {
        const G = plDays(),
          w = workDate();
        dk = G ? rngTxt(G) : w && !BASEERR ? thd(w) : '';
      } catch (_) {}
    }
    const S = {
      pl: DB.length ? DB.length + '|' + nk : '',
      d: dk,
      c: C.length,
      rd:
        C.length && !busy
          ? [
              R.filter(r => r && r.ok).length,
              R.filter(r => r && (r.bad || r.empty)).length,
              R.filter(r => r && !r.bad && !r.empty && !r.ok).length,
            ].join('|')
          : '',
      L: last,
      sv: !!(last && last.saved),
      db: (SDB && SDB.name) || '',
    };
    if (!LOGS) add('เปิด', 'หน้าระบบ');
    if (S.pl !== (P.pl || '')) {
      if (S.pl) add('อ่าน', `Playlist ${nk} จาก 11 แบบ · ${DB.length.toLocaleString()} จอ`, 'ok');
      else if (P.pl) add('ล้าง', 'Playlist');
    }
    if (S.d && S.d !== (P.d || '')) add('ตั้ง', 'วันที่ถ่าย ' + S.d, 'ok');
    if (S.c !== (P.c || 0)) {
      if (S.c) add('ใส่', `ใบเช็ครูป ${S.c} ไฟล์`, 'ok');
      else if (P.c) add('ล้าง', 'ใบเช็ครูป');
    }
    if (S.rd && S.rd !== (P.rd || '')) {
      const [o, b, m] = S.rd.split('|').map(Number);
      add(
        'ตรวจ',
        `ใบเช็คพร้อมเติม ${o} ไฟล์` +
          (m ? ` • ยังขาด Playlist ${m} ไฟล์` : '') +
          (b ? ` • เปิดไม่ได้ ${b} ไฟล์` : ''),
        m || b ? 'wr' : 'ok',
      );
    }
    if (S.db && S.db !== (P.db || '')) add('ใส่', `ฐานข้อมูลจอ “${S.db}”`, 'ok');
    if (S.L && S.L !== P.L) {
      const w = S.L.res.reduce((t, r) => t + r.rep.filter(isMust).length, 0),
        f = S.L.res.filter(r => r.blob).length,
        n = S.L.res.reduce((t, r) => t + r.rep.filter(isFilled).length, 0);
      add(
        'เติม',
        `เสร็จ ${f} ไฟล์ · ${n.toLocaleString()} จอ${S.L.sec != null ? ' · ' + S.L.sec + ' วินาที' : ''}`,
        'ok',
      );
      add('พบ', w ? `ต้องตรวจ ${w} รายการ` : 'ไม่มีเรื่องต้องตรวจ', w ? 'wr' : 'ok');
    }
    if (S.sv && !P.sv) add('บันทึก', 'ใบเช็คที่เติมแล้ว', 'ok');
    LOGS = S;
  } catch (_) {}
}
function view() {
  if (tab === 'home' || tab === 'dat') tab = 'fl';
  else if (tab === 'tl' || tab === 'pl') {
    tab = 'fl';
    if (DB.length) B5PV = true;
  }
  {
    const k = tab === 'tools' ? 'tools|' + TOOLV : tab;
    if (k !== MQK) {
      MQK = k;
      MQS = null;
    }
  }
  logTick();
  const ae = document.activeElement,
    fk = focusKey(ae);
  let sel = null;
  try {
    if (ae && typeof ae.selectionStart === 'number') sel = [ae.selectionStart, ae.selectionEnd];
  } catch (_) {}
  const kv = {};
  for (const id of ['rn', 'am', 'an', 'at', 'as', 'o_base']) if ($('#' + id)) kv[id] = $('#' + id).value;
  const tb = $('.tbl'),
    tbs = tb ? [tb.scrollTop, tb.scrollLeft] : null;
  $('#hnav').innerHTML = vNav();
  $('#sect').innerHTML = vSect();
  $('#side').innerHTML = '';
  {
    const sh = $('.shell');
    if (sh) sh.classList.add('b5w');
  }
  /* 5.6.2: หน้าโฟลเดอร์และรูป / เครื่องมือ ก็ไม่มีเมนูซ้าย */ $('#steps').innerHTML = vSteps();
  $('#steps').style.display = tab === 'tools' ? 'none' : '';
  $('#ver').textContent = VERTXT;
  {
    const h = { home: vHome, dat: vData, pl: vPl, tl: vTl, fl: vFl, res: vRes, tools: vTools }[tab]();
    $('#app').innerHTML = tab === 'tools' && !h.includes('id="mqslot"') ? mqSlot() + h : h;
  }
  if (tab === 'fl') {
    $('#o_media').value = OP.media;
    $('#o_sort').value = OP.sort;
    $('#o_new').checked = OP.newOnly;
    $('#o_dd').checked = OP.dedupe;
    $('#o_off').checked = OP.off;
    $('#o_hand').checked = OP.hand;
    $('#o_r2').value = OP.r2;
    $('#o_arr').checked = OP.arr;
    {
      const e = $('#o_nost');
      if (e) e.checked = !!OP.nostAdd;
    }
    {
      const e = $('#o_amv');
      if (e) e.checked = !!OP.amv;
    }
    $('#o_arrmk').checked = OP.arrMk;
    $('#o_arrsort').checked = OP.arrSort;
    {
      const b = $('#o_base');
      if (b) b.value = BASEERR || OP.base;
    }
  }
  for (const id in kv) {
    const el = $('#' + id);
    if (el && (id !== 'o_base' || (fk && fk.id === 'o_base'))) el.value = kv[id];
  }
  if (tbs) {
    const t2 = $('.tbl');
    if (t2) {
      t2.scrollTop = tbs[0];
      t2.scrollLeft = tbs[1];
    }
  }
  busyPaint();
  const ok = WELCOME ? 'w' : PASTE ? 'v' : HOW ? 'h' : HELP ? 'p' : FBK ? 'f' : FIND ? 'k' : '',
    o = $('#ovl'),
    was = OVK;
  if (OVK !== ok) {
    OVK = ok;
    o.innerHTML =
      ok === 'w'
        ? vWelcome()
        : ok === 'v'
          ? vPaste()
          : ok === 'h'
            ? vHow()
            : ok === 'p'
              ? vHelp()
              : ok === 'f'
                ? vFb()
                : ok === 'k'
                  ? vFind()
                  : '';
    if (ok === 'f') fbThumbs();
    if (ok) {
      if (!was) RETF = RETF || fk;
      const f = o.querySelector('[data-focus]') || o.querySelector('button');
      if (f) f.focus({ preventScroll: true });
    }
  }
  document.body.classList.toggle('lock', !!ok || !!BUSY);
  if (note) {
    if (MQN && mqOn() && !BUSY) mqShow(MQN, note);
    else say(note);
    note = '';
  }
  MQN = null;
  scanLater();
  if (pendTour) {
    const k = pendTour;
    pendTour = null;
    if (!TOUR) RETF = RETF || fk;
    tourStart(k, false);
  } else if (!TOUR && !ok && !BUSY && store.get('ps_tours') === 'on' && !store.get('ps_tour_' + tourKey()))
    tourStart(tourKey(), true);
  $('.wrap').inert = !!(ok || TOUR || BUSY);
  tourDraw();
  const tw = TOURWAS;
  TOURWAS = !!TOUR;
  if (!ok && !TOUR && !BUSY) {
    if (FOCUSSEL) {
      const e = document.querySelector(FOCUSSEL);
      FOCUSSEL = null;
      if (e) e.focus({ preventScroll: true });
    } else if (FOCUSNEW != null) {
      const e = $(`[data-f="ad"][data-i="${FOCUSNEW}"]`);
      FOCUSNEW = null;
      if (e) {
        e.scrollIntoView({ block: 'center' });
        e.focus();
      }
    } else if (was || tw) {
      const e = findKey(RETF);
      RETF = null;
      if (e) e.focus({ preventScroll: true });
    } else if (fk) {
      const e = findKey(fk);
      if (e && e !== document.activeElement) {
        e.focus({ preventScroll: true });
        if (sel)
          try {
            e.setSelectionRange(sel[0], sel[1]);
          } catch (_) {}
      }
    }
  }
}
/* 5.1: ค้นหา (Ctrl K) — หน้า / เครื่องมือ / ใบเช็คที่ใส่ / จอใน Playlist (รหัสหรือชื่อจอ) */
/* ===== 5.5.23: แจ้งปัญหา / เสนอแนะ — ส่งเข้า Google Drive ของบริษัท (Google Apps Script ดู apps_script/feedback.gs)
   ข้อความยาวไม่จำกัด แนบรูปได้หลายรูป (ลากมาวาง / Ctrl+V / เลือกไฟล์ — รูปใหญ่ย่อก่อนส่ง) แนบไฟล์ใบเช็คได้ • FB_URL = ที่อยู่ Web app ที่ deploy แล้ว (ยังไม่ตั้ง = ส่งไม่ได้ คัดลอกข้อความแทน) ===== */
/* 5.5.36: ที่รับของบริษัท (เปิดได้เฉพาะบัญชี Google ของบริษัท) */
const FB_URL =
  'https://script.google.com/a/macros/planbmedia.co.th/s/AKfycbyhGIBAGh4Bi2pFPtqiWYiPPPAZldjjnbH0kXZOl7TySZddGNmbP3Ga1sFMv3fkDu1F/exec';
/* 5.5.38: หน้า "Playlist รายวัน" (Apps Script ของบริษัท ดึง Playlist จากอีเมลลง Google Drive ทุกชั่วโมง) — ปุ่มในขั้นใส่ Playlist และหน้าหลัก */
const PLW_URL =
    'https://script.google.com/a/macros/planbmedia.co.th/s/AKfycbzQ1xQ1-tZMflduU9R6xqntXhieDfzR0cJsBwb1ymsn0jVIF-kOtx2Fo0ELrAFeekDjlA/exec',
  PLW_TIP =
    'ดาวน์โหลด Playlist ทุกไฟล์ของวันนี้จาก Google Drive ของบริษัทเป็น .zip ไฟล์เดียว แล้วลากมาวางที่นี่ (ต้องล็อกอินบัญชี Google ของบริษัท)',
  plwBtn = c =>
    PLW_URL
      ? `<a class="btn ${c}" href="${PLW_URL}" target="_blank" rel="noopener" title="${PLW_TIP}">${IC.dl}เปิด PLAYLIST INBOX</a>`
      : '',
  /* 5.5.41: ดึง Playlist วันนี้เข้าระบบเอง — เปิดหน้า Playlist รายวันด้วย ?send=studio หน้านั้นรวมไฟล์เป็น .zip แล้วส่งกลับมาทาง postMessage (ไม่ต้องดาวน์โหลด / ลากวาง) */
  plpBtn = c =>
    PLW_URL
      ? `<button class="btn ${c}" data-a="plpull" title="ดึง Playlist ของวันนี้ (11 แบบ + Playlist เพิ่มเติม) จาก Google Drive ของบริษัทเข้าระบบเลย — วันจันทร์ / หลังวันหยุด เลือกดึงวันที่ยังไม่ได้ดึงมาพร้อมกันได้ (ต้องล็อกอินบัญชี Google ของบริษัท)"${PLP && !PLP.late ? ' disabled' : ''}>${IC.up}<span class="plpl">${PLP ? PLP.lab || 'กำลังดึง Playlist …' : 'ดึง Playlist วันนี้'}</span></button>`
      : '';
let PLP =
  null; /* {w: หน้าต่างที่เปิด, t: เวลาที่ได้ข่าวล่าสุด, iv: ตัวจับเวลา, st: ขั้นที่หน้า INBOX บอกมา (load/ask/zip), lab: ข้อความบนปุ่ม, late: รอนานแล้ว (ปุ่มกดได้ = เปิดหน้านั้นขึ้นมา)} */
/* 5.5.77: ปุ่มบอกว่าหน้า PLAYLIST INBOX ทำอะไรอยู่ (INBOX ส่งสถานะมา) • รอนานก็ไม่ปิดหน้านั้นทิ้ง — วันจันทร์ต้องเลือกวันและรวมไฟล์หลายวัน */
const plpLab = t => {
  if (!PLP) return;
  PLP.lab = t;
  document.querySelectorAll('[data-a="plpull"] .plpl').forEach(e => (e.textContent = t));
};
/* 5.5.72: ส่งใบเช็ค MRT ที่เติมแล้วเข้า Google Sheets “ใบเช็ครูป MRT (ทดลอง)” — เปิดหน้ารับของเว็บแอปใบเช็ค MRT (?recv=studio) หน้านั้นบอก ready แล้วระบบส่งไฟล์ให้ทาง postMessage
   (แบบเดียวกับ “ดึง Playlist วันนี้” แต่กลับทาง) • หน้ารับเก็บไฟล์ลงโฟลเดอร์นำเข้าใน Drive แล้วนำเข้าเหมือนเมนู ขึ้นรอบใหม่ถามในหน้านั้น • ลิงก์เว็บแอปจำไว้ในเครื่องนี้ */
let MRTW = null,
  MRTSET = false; /* MRTW = {w, t, stage: open / send / ask, iv} */
const mrtUrl = () => store.get('ps_mrturl') || '',
  mrtFiles = () => (last && last.res ? last.res.filter(r => r.blob && /MRT/i.test(r.name)) : []),
  mrtOrg = o => /(^https:\/\/script\.google\.com$)|(\.googleusercontent\.com$)/.test(o || '');
function mrtEnd(msg) {
  if (!MRTW) return;
  clearInterval(MRTW.iv);
  MRTW = null;
  if (msg) {
    MQN = 'warn';
    note = msg;
  }
  view();
}
addEventListener('message', e => {
  const d = e.data;
  if (!d || !d.psMRT || !MRTW || !mrtOrg(e.origin)) return;
  if (d.t === 'ready') {
    if (MRTW.stage !== 'open') return;
    const files = mrtFiles().map(r => ({
      name: r.name,
      buf: r.blob.buffer.slice(r.blob.byteOffset, r.blob.byteOffset + r.blob.byteLength),
    }));
    try {
      e.source.postMessage({ psMRT: 1, t: 'files', files }, e.origin);
    } catch (x) {
      mrtEnd('ส่งไฟล์ให้หน้าใบเช็ค MRT ไม่ได้ (' + ((x && x.message) || x) + ') — กดส่งอีกครั้ง');
      return;
    }
    MRTW.stage = 'send';
    MRTW.t = Date.now();
    view();
    return;
  }
  if (d.t === 'ask') {
    MRTW.stage = 'ask';
    MRTW.t = Date.now();
    say('ใบเช็คที่ส่งไปเป็นรอบใหม่ — ตอบในหน้าใบเช็ค MRT ว่าจะขึ้นรอบใหม่ไหม');
    view();
    return;
  }
  if (d.t === 'done') {
    const w = MRTW.w;
    clearInterval(MRTW.iv);
    MRTW = null;
    if (last)
      last.mrt = d.ok
        ? {
            at: Date.now(),
            files: +d.files || 0,
            stations: +d.stations || 0,
            newFilms: +d.newFilms || 0,
            fresh: !!d.fresh,
            label: String(d.label || ''),
          }
        : { at: Date.now(), cancel: !!d.cancel, err: d.cancel ? '' : String(d.err || 'ไม่ทราบสาเหตุ') };
    if (d.ok) {
      MQN = 'party';
      note =
        `ส่งเข้าใบเช็ค MRT แล้ว — นำเข้า ${+d.files || 0} ไฟล์ ${+d.stations || 0} สถานี` +
        (d.fresh ? ` • เริ่ม${d.label || 'รอบใหม่'}` : ` • หนังใหม่ ${+d.newFilms || 0} เรื่อง`);
      setTimeout(() => {
        try {
          w && !w.closed && w.close();
        } catch (_) {}
      }, 3000);
    } else {
      MQN = 'warn';
      note = d.cancel
        ? 'ยังไม่ได้นำเข้าใบเช็ค MRT (เลือก “ยังไม่นำเข้า”)'
        : 'ส่งเข้าใบเช็ค MRT ไม่สำเร็จ — ' + (d.err || 'ดูรายละเอียดในหน้าใบเช็ค MRT');
    }
    view();
  }
});
const mrtCard = () => {
  const fs = mrtFiles();
  if (!fs.length) return '';
  const u = mrtUrl(),
    m = last.mrt,
    busy = !!MRTW;
  if (!u || MRTSET)
    return `<div class="mrtc"><b>ส่งเข้าใบเช็ค MRT (Google Sheets)</b><small>วางลิงก์หน้ามือถือ MRT ครั้งเดียว — ในชีตใบเช็ค MRT กดเมนู ใบเช็ครูป → ลิงก์หน้ามือถือคนถ่ายรูป แล้วคัดลอกมาวาง</small><label class="fld"><input id="mrturl" type="url" inputmode="url" autocomplete="off" placeholder="https://script.google.com/…/exec" value="${esc(u)}" aria-label="ลิงก์หน้ามือถือ MRT"></label><div class="mrtb"><button class="btn primary" data-a="mrtsave">บันทึกลิงก์</button>${u ? '<button class="btn secondary" data-a="mrtset">ยกเลิก</button>' : ''}</div></div>`;
  const ok = m && !m.err && !m.cancel;
  return `<div class="mrtc"><button class="btn ${ok ? 'secondary' : 'primary'}" data-a="mrtsend" ${busy ? 'disabled' : ''}>${busy ? (MRTW.stage === 'ask' ? 'รอตอบในหน้าใบเช็ค MRT…' : 'กำลังส่ง…') : ok ? 'ส่งเข้าใบเช็ค MRT อีกครั้ง' : 'ส่งเข้าใบเช็ค MRT'}</button>${ok ? `<p class="mrtok"><b aria-hidden="true">✓</b><span><b>ส่งแล้ว ${new Date(m.at).toLocaleTimeString('th-TH', { hour: '2-digit', minute: '2-digit' })}</b> — นำเข้า ${m.files} ไฟล์ ${m.stations} สถานี${m.fresh ? ' • เริ่ม' + esc(m.label || 'รอบใหม่') : ' • หนังใหม่ ' + m.newFilms + ' เรื่อง'}</span></p>` : m && m.err ? `<p class="mrter">ส่งไม่สำเร็จ — ${esc(m.err)}</p><button class="mrtl" data-a="mrtset">เปลี่ยนลิงก์ใบเช็ค MRT</button>` : `<small>ส่งใบเช็ค MRT ที่เติมแล้ว ${fs.length} ไฟล์ เข้า Google Sheets “ใบเช็ครูป MRT (ทดลอง)” • วันที่ที่คนคัดรูปพิมพ์ไว้ไม่หาย</small>`}</div>`;
};
/* 5.5.85: หน้ามือถือคนถ่ายรูป — ส่งสรุปใบเช็คที่เติมแล้วเข้าเว็บแอป “หน้ามือถือคนถ่ายรูป” (apps_script/phone_view) แบบเดียวกับส่งเข้าใบเช็ค MRT
   ส่งเฉพาะรายชื่อหนังต่อจอ (ถ่ายแล้ว + วันที่ถ่าย / ยังไม่ถ่าย + วันที่ออก) ไม่ส่งไฟล์ • นับแบบเดียวกับสูตรในใบเช็ค: หนังแถว 21 ลงไป (COUNTA), ถ่ายแล้ว = ช่องจอเป็นตัวเลข (COUNT)
   บล็อกที่หลายจอใช้รายชื่อเดียวกัน (BKJ / Metro / MRT) แยกจอละรายการตามคอลัมน์ • ชื่อคน = ชื่อไฟล์ใบเช็ค • เว็บแอปให้แต่ละคนเห็นเฉพาะของตัวเอง */
let PHW = null,
  PHSET = false,
  PHD = null,
  PHS =
    null; /* PHW = {w, t, stage: open / send, iv, snap} • PHD = ผลส่งล่าสุด {sig, at, people, screens, noMail | err} • PHS = ข้อมูลภาพตัวอย่าง {sig, snap} */
const phUrl = () => store.get('ps_phurl') || '',
  phFiles = () => TC;
/* 5.5.94: หน้ามือถือ — ระบุจอจากหัวคอลัมน์ได้ทุกแบบใบ: ไม่เอาตัวเลขในแถวผลวิเคราะห์ (เช่น 46.19 = %) มาเป็นรหัสจอ • รหัสจอแถว 9–13 แล้ว Format / สถานที่ในแถวถัดลงไป (บางแบบเว้น 1 แถว)
   MRT / The 20 / Air Traveller / Gateway X / Rama9: ชื่อจอแถว 14 (แถว 11 ของ MRT = ชื่อคนดูแล ไม่ใช่ชื่อจอ) • BKJ / Metro: เลขจอหัวคอลัมน์ */
const PHFMT = /^\(.*\)$|^(?:AT\s*)?\d{1,2}\s*[-:x]\s*\d{1,2}$/i,
  PHERR = /^#(DIV|N\/A|VALUE|REF|NAME|NUM|NULL)/i;
function phId(ws, sn, P, c, j) {
  const L = n2col(c),
    g = r => {
      const q = ws[L + r];
      if (!q || q.t === 'n' || q.t === 'e' || typeof q.v === 'number') return '';
      const t = pzT(q.v);
      return PHERR.test(t) ? '' : t;
    },
    X = P.px || {},
    nm = (v, ex) => {
      const t = pzT(v),
        m = t.match(/^(\d{1,3}(?:-\d+)?)[_\s]+(.+)$/);
      return m ? { c: m[1], y: '', l: m[2] + (ex ? ' ' + ex : '') } : { c: t || '—', y: '', l: ex || '' };
    };
  const fk = fxKind({ ...P, sn });
  if (fk === 'mrt') return nm((X.r14 || [])[j]);
  if (fk === 'gwx') {
    const z = pzT((X.r14 || [])[j]);
    return nm((X.r11 || [])[j], z ? '@ ' + z : '');
  }
  if (fk === 'the20') return nm((X.r14 || [])[0], pzT(X.l11));
  if (fk === 'air') {
    const t = pzT((X.r14 || [])[0]).replace(/^Air\s*Traveller\s*Series\s*/i, '');
    return { c: t.replace(/[()]/g, '').trim() || 'Air Traveller', y: '', l: 'Air Traveller Series' };
  }
  if (fk === 'r9') return { c: 'Rama9 Connect', y: '', l: pzT(X.l11) };
  for (let r = 9; r <= 13; r++) {
    const t = g(r),
      cd = t && codeOf(t);
    if (!cd) continue;
    let y = '',
      l = '';
    const B = [];
    for (let k = r + 1; k <= Math.min(r + 3, 15); k++) {
      const u = g(k);
      if (u && !codeOf(u)) B.push(u);
    }
    if (B.length > 1 && PHFMT.test(B[1]) && !PHFMT.test(B[0]))
      B.splice(0, 2, B[1], B[0]); /* สถานที่อยู่บน Format อยู่ล่าง */
    if (B.length > 1) {
      y = B[0];
      l = B[1];
    } else if (B.length && PHFMT.test(B[0])) y = B[0];
    else
      l =
        B[0] ||
        ''; /* 2 ช่อง = Format แล้วสถานที่ (เช่น VP37 / แยก…) • ช่องเดียว = สถานที่ ถ้าไม่ใช่ Format */
    return { c: cd, y: y.replace(/^\(+|\)+$/g, '').trim(), l };
  }
  if (P.jam || P.metro) {
    const n = scrNum(g(10) || g(11));
    if (n != null) {
      let l = '';
      for (let r = 10; r <= 14 && !l; r++) {
        const u = g(r);
        if (u && scrNum(u) == null && !codeOf(u)) l = u;
      }
      return { c: P.jam ? 'BKJ' + P.jam + '_' + p2(n) : 'METRO_' + p2(n), y: '', l };
    }
  }
  const T = [];
  for (let r = 9; r <= 14; r++) {
    const u = g(r);
    if (u && !T.includes(u)) T.push(u);
  }
  return T.length ? { c: T[0], y: '', l: T[1] || '' } : null;
}
/* Playlist ของจอ (ส่งไปพร้อมใบเช็ค ให้หน้ามือถือไฮไลท์เรื่องที่ยังไม่ถ่าย) — จับคู่จอแบบเดียวกับตอนเติม: รหัส + สื่อจากชื่อชีต / BKJ / Metro / ชื่อจอ (MRT ฯลฯ) */
function phPl(ws, sn, P, cn) {
  if (!DB.length) return null;
  const media = mediaOf(sn),
    code = codeOf(P.raw) || '';
  try {
    if (code) {
      const md = media || (avRowOf(ws) === 10 ? mediaOf(cl((ws[n2col(cn - 1) + '11'] || {}).v)) : null),
        nk = c => String(c).replace(/-/g, '').toUpperCase();
      let s = md && DB.find(x => x.m === md && x.c === code);
      if (!s && md) {
        const h = DB.filter(x => x.m === md && nk(x.c) === nk(code));
        if (h.length === 1) s = h[0];
      }
      if (!s && md === 'CITY') s = DB.find(x => x.m === 'CITY' && x.c === 'THE CITY');
      if (!s) {
        const h = DB.filter(x => x.c === code);
        if (h.length === 1) s = h[0];
      }
      return s || null;
    }
    const U = String(sn)
      .toUpperCase()
      .replace(/[^A-Z0-9]/g, '');
    if (/METRO/.test(U)) return DB.find(x => x.m === 'MetroLED') || null;
    if (!media) {
      const jm = U.match(/(?:JAMS?|BKJ)([12])([AB])?/);
      if (jm)
        return (
          DB.find(
            x => x.m === 'Bangkok Jams' && x.c === (jm[1] === '1' ? 'BKJ1 ALL' : 'BKJ2-' + (jm[2] || 'A')),
          ) || null
        );
    }
    if (media) return null;
    const r10 = avRowOf(ws) === 10,
      lc = n2col(cn - 1),
      label = r10 ? lab10(ws, sn, cn) : cl((ws[lc + '10'] || {}).v),
      cd =
        cl((ws[n2col(cn) + '11'] || {}).v) + cl((ws[n2col(cn) + '12'] || {}).v) ||
        cl((ws[n2col(cn) + '10'] || {}).v) ||
        cl((ws[n2col(cn) + '13'] || {}).v);
    return (r10 && screen10(ws, sn, cn)) || namedScreen(label, cd, sn) || null;
  } catch (_) {
    return null;
  }
}
const phRows = s => {
  const jam = s.m === 'Bangkok Jams';
  return (s.rows || [])
    .filter(r => r.ad && !JUNK.test(String(r.ad).trim()) && !codeOf(r.ad))
    .slice(0, 400)
    .map(r => {
      const a = String(r.ad).trim(),
        w = (jam ? a.replace(/^BKJ[12]?_/i, '') : a).replace(
          /\s*\((?:O\/A|ออน)[^)]*\)\s*$/i,
          '',
        ); /* ชื่อที่ระบบเขียนลงใบเช็ค (แบบเดียวกับ chkRows) ใช้จับคู่ไฮไลท์ */
      return [
        a,
        +r.len || 0,
        +r.cnt || 0,
        String(r.s || '').slice(0, 20),
        String(r.e || '').slice(0, 20),
        String(r.note || '').slice(0, 200),
        r.off ? 1 : 0,
        ...(w !== a ? [w] : []),
      ];
    });
};
async function phSnap(fs) {
  const people = [];
  for (const r of fs) {
    let X;
    try {
      X = await chkRead({
        name: r.name,
        buf: r.buf
          ? r.buf.slice(0)
          : r.blob.buffer.slice(r.blob.byteOffset, r.blob.byteOffset + r.blob.byteLength),
      });
    } catch (_) {
      continue;
    }
    const screens = [],
      pls = {};
    for (const x of X.sheets) {
      const ws = x.ws;
      for (const b of x.blocks) {
        const its = b.items.filter(i => i[2] >= 21),
          P = picId(ws, x.sn, b.lc),
          S = phPl(ws, x.sn, P, col2n(b.lc) + 1),
          k = S ? S.m + '|' + S.c : '';
        if (k && !pls[k]) {
          const rw = phRows(S);
          if (rw.length) pls[k] = { d: S.pd || 0, r: rw };
        }
        b.cs.forEach((c, j) => {
          const id = phId(ws, x.sn, P, c, j);
          if (!id && !its.length) return;
          const L = n2col(c);
          const t = [],
            d = [];
          for (const i of its) {
            const q = ws[L + i[2]];
            if (q && q.v === 0) continue;
            /* 5.5.97: 0 = จอนี้ไม่ออนหนังเรื่องนี้ (BKJ ออนบางจอ) ไม่นับ */ if (q && typeof q.v === 'number')
              d.push([i[0], Number.isInteger(q.v) && q.v >= 1 && q.v <= 31 ? q.v : 0, i[3] || 0]);
            else t.push([i[0], i[3] || 0]);
          }
          screens.push({
            c: (id && id.c) || '—',
            y: (id && id.y) || '',
            p: x.sn.trim(),
            l: (id && id.l) || '',
            n: t.length + d.length,
            s: d.length,
            t,
            d,
            ...(k && pls[k] ? { k } : {}),
          });
        });
      }
    }
    people.push({
      name: r.name.replace(/\.xls[xm]$/i, '').trim(),
      file: r.name,
      at: Date.now(),
      mx: X.mx || 0,
      screens,
      pls,
    });
  }
  return { v: 2, at: Date.now(), ver: VERTXT, people };
}
function phEnd(msg) {
  if (!PHW) return;
  clearInterval(PHW.iv);
  PHW = null;
  if (msg) {
    MQN = 'warn';
    note = msg;
  }
  view();
}
addEventListener('message', e => {
  const d = e.data;
  if (!d || !d.psPH || !PHW || !mrtOrg(e.origin)) return;
  if (d.t === 'ready') {
    if (PHW.stage !== 'open') return;
    PHW.stage = 'send';
    PHW.t = Date.now();
    view();
    const src = e.source,
      org = e.origin;
    PHW.snap.then(
      snap => {
        if (!PHW) return;
        if (!snap.people.length) {
          phEnd('อ่านใบเช็คที่เติมแล้วไม่ได้ — เติมใหม่แล้วกดส่งอีกครั้ง');
          return;
        }
        try {
          src.postMessage({ psPH: 1, t: 'data', snap }, org);
        } catch (x) {
          phEnd('ส่งข้อมูลให้หน้ามือถือไม่ได้ (' + ((x && x.message) || x) + ') — กดส่งอีกครั้ง');
        }
      },
      x => phEnd('อ่านใบเช็คที่เติมแล้วไม่ได้ (' + errN(x) + ')'),
    );
    return;
  }
  if (d.t === 'done') {
    const w = PHW.w,
      PHW0 = PHW.sig;
    clearInterval(PHW.iv);
    PHW = null;
    PHD = d.ok
      ? {
          sig: PHW0,
          at: Date.now(),
          people: +d.people || 0,
          screens: +d.screens || 0,
          noMail: Array.isArray(d.noMail) ? d.noMail.map(String) : [],
          skipped: Array.isArray(d.skipped) ? d.skipped.map(String) : [],
        }
      : { sig: PHW0, at: Date.now(), err: String(d.err || 'ไม่ทราบสาเหตุ') };
    if (d.ok) {
      MQN = 'party';
      note = `ส่งเข้าหน้ามือถือแล้ว — ${+d.people || 0} คน ${+d.screens || 0} จอ • คนถ่ายรูปเปิดลิงก์เดิมเห็นข้อมูลใหม่ทันที`;
      setTimeout(() => {
        try {
          w && !w.closed && w.close();
        } catch (_) {}
      }, 3000);
    } else {
      MQN = 'warn';
      note = 'ส่งเข้าหน้ามือถือไม่สำเร็จ — ' + (d.err || 'ดูรายละเอียดในหน้าต่างหน้ามือถือ');
    }
    view();
  }
});
/* แผงขั้นที่ 4 ในหน้างานโฟลเดอร์และรูป: วางลิงก์ครั้งแรก / ปุ่มส่ง / ผลส่ง • ส่งใบเช็คที่ใช้ชุดนี้ (หลังใส่วันที่ถ่ายเป็นฉบับที่ใส่แล้ว) */
const phSt = () => {
  const n = TC.length,
    m = PHD && PHD.sig === ckSig() ? PHD : null;
  if (!n) return ['mu', '—', '', 'ยังไม่ได้เลือกใบเช็ค'];
  if (m && !m.err)
    return [
      'ok',
      `${m.screens} จอ`,
      'ส่งแล้ว',
      `ส่งเมื่อ ${new Date(m.at).toLocaleTimeString('th-TH', { hour: '2-digit', minute: '2-digit' })} • ${m.people} คน`,
    ];
  if (m && m.err) return ['wr', '—', '', 'ส่งไม่สำเร็จ — ดูรายละเอียดด้านบน'];
  return phUrl()
    ? ['mu', '—', '', 'ยังไม่ได้ส่งใบเช็คชุดนี้']
    : ['wr', '—', '', 'ยังไม่ได้วางลิงก์หน้ามือถือ'];
};
const vPh = () => {
  const fs = phFiles();
  if (!fs.length) return '';
  const u = phUrl(),
    m = PHD && PHD.sig === ckSig() ? PHD : null,
    busy = !!PHW,
    D = SHOT && SHOT.done && SHOT.sig === ckSig() ? SHOT.done : null;
  if (!u || PHSET)
    return `<div class="mrtc"><b>วางลิงก์หน้ามือถือ (ครั้งแรกครั้งเดียว)</b><small>ในชีต “หน้ามือถือคนถ่ายรูป” กดเมนู หน้ามือถือ → ลิงก์หน้ามือถือ แล้วคัดลอกลิงก์แรกมาวาง</small><label class="fld"><input id="phurl" type="url" inputmode="url" autocomplete="off" placeholder="https://script.google.com/…/exec" value="${esc(u)}" aria-label="ลิงก์หน้ามือถือคนถ่ายรูป"></label><div class="mrtb"><button class="btn primary" data-a="phsave">บันทึกลิงก์</button>${u ? '<button class="btn secondary" data-a="phset">ยกเลิก</button>' : ''}</div></div>`;
  const ok = m && !m.err;
  return `${!D && !ok ? alertHTML('wr', 'ยังไม่ได้ใส่วันที่ถ่ายของใบเช็คชุดนี้', '<p>ส่งได้เลย แต่ถ้ามีรูปใหม่ ใส่วันที่ถ่ายในขั้นที่ 3 ก่อน คนถ่ายรูปจะได้เห็นว่าเรื่องไหนถ่ายได้แล้ว</p>') : ''}${ok ? alertHTML('ok', `ส่งแล้ว ${new Date(m.at).toLocaleTimeString('th-TH', { hour: '2-digit', minute: '2-digit' })} — ${m.people} คน ${m.screens} จอ`, `<p>คนถ่ายรูปเปิดลิงก์เดิมเห็นข้อมูลใหม่ทันที${m.noMail.length ? ` • ยังไม่มีอีเมลคนถ่ายรูปของ ${esc(m.noMail.join(', '))} — ใส่ในแท็บ ผู้ใช้และสิทธิ์` : ''}${m.skipped.length ? ` • ไม่ได้ส่ง ${esc(m.skipped.join(', '))} (ไม่ใช่ใบที่คุณเป็นคนคัดรูป)` : ''}</p>`) : m && m.err ? alertHTML('er', 'ส่งไม่สำเร็จ', `<p>${esc(m.err)}</p>`) : ''}
 <div class="b5pgo"><span class="b5bigw"><button class="btn ${ok ? 'secondary' : 'primary'} b5bigb" data-a="phsend" ${busy ? 'disabled' : ''}>${IC.up}${busy ? (PHW.stage === 'open' ? 'กำลังเปิดหน้ามือถือ…' : 'กำลังส่ง…') : ok ? 'ส่งอีกครั้ง' : `ส่งเข้าหน้ามือถือ (${fs.length} ไฟล์)`}</button></span><p class="b5pgn">ส่งเฉพาะรายชื่อหนังต่อจอ (ถ่ายแล้ว / ยังไม่ถ่าย / วันที่หนังออก) และ Playlist ของจอ ไม่ส่งไฟล์ใบเช็ค • หน้าต่างเล็กเปิดขึ้นแล้วปิดเอง</p><button class="linkb" data-a="phset">เปลี่ยนลิงก์หน้ามือถือ</button></div>
 ${phPlTxt()}`;
};
/* 5.5.94: บอกว่าส่ง Playlist ของจอไปด้วยไหม (หน้ามือถือใช้ทำปุ่ม “ดู Playlist ของจอนี้”) */
const phPlTxt = () => {
  const pd = DB.reduce((m, s) => Math.max(m, +s.pd || 0), 0);
  return DB.length
    ? `<p class="hint">ส่ง Playlist ${pd ? 'วันที่ ' + thd(new Date(pd)) + ' ' : ''}ไปด้วย — ในหน้ามือถือ กดจอแล้วกด “ดู Playlist ของจอนี้” เห็นเรื่องที่ยังไม่ถ่ายเป็นแถบสีเหลือง</p>`
    : alertHTML(
        'info',
        'ยังไม่ได้ใส่ Playlist',
        '<p>ส่งได้ แต่หน้ามือถือจะยังไม่มีปุ่ม “ดู Playlist ของจอนี้” — ใส่ Playlist ของวันนั้นที่หน้าเติมใบเช็ครูปก่อน แล้วกลับมากดส่ง</p>',
      );
};
/* ภาพ “จะได้แบบนี้”: หน้ามือถือของคนแรกในชุด จากใบเช็คจริง (อ่านครั้งเดียวต่อชุด) */
const phFig = () => {
  if (!PHS || PHS.sig !== ckSig()) {
    if (!PHS || !PHS.run || PHS.sig !== ckSig()) {
      const sg = ckSig();
      PHS = { sig: sg, run: true };
      phSnap(TC).then(
        sn => {
          if (PHS && PHS.sig === sg) {
            PHS = { sig: sg, snap: sn };
            view();
          }
        },
        () => {
          PHS = { sig: sg, snap: { people: [] } };
          view();
        },
      );
    }
    return { src: 'กำลังอ่านใบเช็ค…', cap: '', n: 1, html: '<p class="hint">กำลังอ่านใบเช็ค…</p>' };
  }
  const P = ((PHS.snap && PHS.snap.people) || []).filter(x => x.screens.length);
  if (!P.length) return null;
  const k0 = P.reduce((b, x, i) => (x.screens.length > P[b].screens.length ? i : b), 0),
    k = (k0 + (PHS.k || 0)) % P.length,
    p = P[k],
    N = p.screens.reduce((a, c) => a + c.n, 0),
    S = p.screens.reduce((a, c) => a + c.s, 0),
    pc = N ? Math.round((100 * S) / N) : 100;
  const sc = p.screens
      .map(c => ({ c, q: c.n ? c.s / c.n : 1 }))
      .sort((a, b) => a.q - b.q || b.c.n - b.c.s - (a.c.n - a.c.s))
      .slice(0, 5),
    C = 2 * Math.PI * 20,
    arc = C * 0.75;
  return {
    src: 'ใบเช็คที่ใช้ (ข้อมูลจริง)',
    cap: `หน้ามือถือของ ${esc(p.name)}`,
    n: P.length,
    ph: 1,
    html: `<div class="phx" aria-hidden="true"><div class="phx-h"><b>${esc(p.name)}</b><small>ข้อมูลวันที่ (วันที่กดส่ง)</small></div>
  <div class="phx-c"><div class="phx-r"><svg viewBox="0 0 48 48"><circle cx="24" cy="24" r="20" fill="none" stroke="#EFEFF1" stroke-width="5" stroke-linecap="round" stroke-dasharray="${arc.toFixed(1)} ${C.toFixed(1)}" transform="rotate(135 24 24)"/><circle cx="24" cy="24" r="20" fill="none" stroke="#1F4FD8" stroke-width="5" stroke-linecap="round" stroke-dasharray="${((arc * pc) / 100).toFixed(1)} ${C.toFixed(1)}" transform="rotate(135 24 24)"/></svg><b>${pc}%</b></div>
  <div class="phx-n"><span><b>${S.toLocaleString()}</b>ถ่ายแล้ว</span><span><b>${(N - S).toLocaleString()}</b>ยังไม่ถ่าย</span><span><b>${p.screens.length}</b>จอ</span></div></div>
  <div class="phx-t">จอของคุณ<small>ถ่ายน้อยอยู่บน</small></div><div class="phx-l">${sc.map(({ c }) => `<div><span><b>${esc(c.c)}</b><small>${esc(c.p)}</small></span><span class="phx-x">${c.n - c.s ? 'ค้าง ' + (c.n - c.s).toLocaleString() : 'ครบ'}<i><i style="width:${c.n ? Math.round((100 * c.s) / c.n) : 100}%"></i></i></span></div>`).join('')}</div></div>`,
  };
};
function plpEnd(msg) {
  if (!PLP) return;
  clearInterval(PLP.iv);
  try {
    PLP.w && !PLP.w.closed && PLP.w.close();
  } catch (_) {}
  PLP = null;
  if (msg) say(msg);
  view();
}
addEventListener('message', async e => {
  const d = e.data;
  if (
    !d ||
    !(d.psPL || d.psPLw) ||
    !PLP ||
    !/(^https:\/\/script\.google\.com$)|(\.googleusercontent\.com$)/.test(e.origin || '')
  )
    return;
  if (d.psPLw) {
    const was = PLP.late;
    PLP.t = Date.now();
    PLP.late = false;
    PLP.st = d.stage;
    if (d.stage === 'ask') {
      plpLab('รอเลือกวันในหน้า PLAYLIST INBOX');
      say(
        'หน้า PLAYLIST INBOX ถามว่าจะส่ง Playlist วันที่ยังไม่ได้ดึงมาด้วยไหม — เลือกวันแล้วกด “ส่ง” ในหน้านั้น',
      );
      try {
        PLP.w.focus();
      } catch (_) {}
    } else if (d.stage === 'zip') plpLab(`กำลังรวมไฟล์ ${d.done || 0}/${d.total || '?'} …`);
    else plpLab('กำลังเปิดรายการ Playlist …');
    if (was) view();
    return;
  }
  if (!d.ok) {
    plpEnd('ดึง Playlist ไม่ได้: ' + (d.err || 'ไม่ทราบสาเหตุ'));
    return;
  }
  const f = new File([d.blob], d.name || 'Playlist.zip', { type: 'application/zip' });
  plpEnd('');
  if (tab !== 'dat' && tab !== 'home') {
    tab = 'dat';
    cs = null;
  }
  await addAny('pl', [f]);
  const dd = (d.days || []).filter(x => x && x.day),
    dD = x =>
      new Date(
        x.day + 'T00:00:00Z',
      ); /* 5.5.55: วันจันทร์ / หลังวันหยุด หน้า PLAYLIST INBOX ส่งหลายวันมาใน .zip เดียว (แยกโฟลเดอร์ตามวัน) */
  /* 5.5.56: PLAYLIST INBOX นับเฉพาะแบบที่ต้องมาทุกวัน (total) • extra = แบบที่ไม่ได้ส่งทุกวัน • rev = แบบที่มีฉบับแก้ไขส่งมาใหม่ (INBOX ใช้ฉบับใหม่แทนแล้ว) — INBOX เวอร์ชันก่อนหน้าไม่ส่ง rev */
  const rv = x => (x && x.rev && x.rev.length ? x.rev.join(', ') : '');
  note =
    dd.length > 1
      ? `ดึง Playlist ${dd.length} วัน (${thdS(dD(dd[0]))} – ${thdS(dD(dd[dd.length - 1]))}) แล้ว ${d.n} ไฟล์ — ${dd.map(x => `${thdS(dD(x))} ${x.have}/${x.total}${x.miss && x.miss.length ? ' ขาด ' + x.miss.join(', ') : ' ครบ'}${rv(x) ? ' (ฉบับแก้ไข ' + rv(x) + ')' : ''}`).join(' • ')} • ระบบเรียงวันให้แล้ว กดเติมครั้งเดียวได้ทุกวัน`
      : `ดึง Playlist วันที่ ${thd(new Date(d.day + 'T00:00:00Z'))} แล้ว ${d.n} ไฟล์ (ต้องมาทุกวัน ${d.have}/${d.total}${d.miss && d.miss.length ? ' — ยังขาด ' + d.miss.join(', ') : ' ครบ'}${d.extra ? ' • ไม่ได้ส่งทุกวัน ' + d.extra + ' ไฟล์' : ''}${rv(d) ? ' • ฉบับแก้ไข ' + rv(d) + ' (ได้ฉบับใหม่แล้ว)' : ''})`;
  MQN = 'done';
  view();
});
/* 5.5.37: เวอร์ชันก่อนหน้า — หน้านี้เปิดจาก versions/ (สำเนาเวอร์ชันเก่าที่เก็บไว้ใช้ตอนเวอร์ชันล่าสุดมีปัญหา) → แถบบอก + ลิงก์กลับเวอร์ชันล่าสุด */
const SITE = 'https://playlist-system.github.io/playlist_system/',
  OLDVER = /\/versions\/[^\/]*$/.test(location.pathname);
if (OLDVER) {
  const a = document.getElementById('prevv');
  if (a) {
    a.href = SITE + 'playlist_system.html';
    a.textContent = 'กลับไปเวอร์ชันล่าสุด';
  }
  const b = document.createElement('div'),
    t = document.createElement('b'),
    v = (VERTXT.match(/เวอร์ชัน\s*([0-9.]+)/) || [])[1] || '';
  b.className = 'oldv';
  b.setAttribute('role', 'status');
  t.textContent = 'กำลังใช้เวอร์ชันก่อนหน้า' + (v ? ' (' + v + ')' : '');
  b.append(t, ' — ใช้ชั่วคราวระหว่างรอแก้เวอร์ชันล่าสุด ');
  for (const [h, l] of [
    [SITE + 'playlist_system.html', 'กลับไปเวอร์ชันล่าสุด'],
    [SITE + 'versions/', 'เลือกเวอร์ชันอื่น'],
  ]) {
    const x = document.createElement('a');
    x.href = h;
    x.textContent = l;
    b.append(x);
  }
  document.body.prepend(b);
}
IC.chat =
  '<svg viewBox="0 0 24 24"><path d="M21 15a2 2 0 01-2 2H7l-4 4V5a2 2 0 012-2h14a2 2 0 012 2z"/><path d="M8 9h8M8 13h5"/></svg>';
let FBK = false,
  FBI = [],
  FBS = '',
  FBB = false;
const fbUrl = () => {
  try {
    return store.get('ps_fburl') || FB_URL;
  } catch (_) {
    return FB_URL;
  }
};
const FBT = [
  'ไม่เติม / เติมไม่ครบ',
  'เติมผิด',
  'ชื่อหนังแปลก ๆ',
  'ไฟล์เปิดไม่ได้',
  'อยากให้เพิ่ม / ปรับ',
  'อื่น ๆ',
];
const fbFiles = () => {
  const m = new Map();
  for (const f of C) m.set(f.name, () => f.buf);
  if (last) for (const r of last.res) if (r.blob) m.set(r.name, () => r.blob);
  for (const f of TC) if (!m.has(f.name)) m.set(f.name, () => f.buf);
  return m;
};
function vFb() {
  const nm = store.get('ps_fbname') || '',
    fs = [...fbFiles().keys()],
    u = fbUrl();
  return `<div class="ov"><div class="dlg fbd" role="dialog" aria-modal="true" aria-labelledby="fbt"><div class="dlgh"><h2 id="fbt">แจ้งปัญหา / เสนอแนะ</h2><button class="ib" data-a="fb" aria-label="ปิด">${IC.x}</button></div>
 <p class="hint">เขียนได้ยาวเท่าที่ต้องการ แนบรูปได้หลายรูป ส่งตรงถึงคนดูแลระบบ — เก็บใน Google Drive ของบริษัทเท่านั้น</p>
 ${u ? '' : alertHTML('wr', 'ยังไม่ได้ตั้งที่รับฟีดแบ็ก', '<p>คนดูแลระบบยังไม่ได้ตั้ง Google Apps Script ตอนนี้ส่งจากหน้านี้ไม่ได้ — กด “คัดลอกข้อความ” แล้วส่งให้คนดูแลระบบทาง LINE แทนได้</p>')}
 <div class="fbg">
 <div class="fbr"><label><span>ชื่อผู้แจ้ง</span><input type="text" id="fb_nm" value="${esc(nm)}" autocomplete="name" data-focus><small class="hint">ระบบจำไว้ในเครื่องนี้</small></label>
 <label><span>เกี่ยวกับใบไหน <small class="hint">(ไม่ใส่ก็ได้)</small></span><input type="text" id="fb_wh" placeholder="เช่น คุณตูน.xlsm · ชีต PBTV 80 BLUE · จอ DGT127" list="fb_wl"><datalist id="fb_wl">${fs.map(n => `<option value="${esc(n)}">`).join('')}</datalist></label></div>
 <fieldset><legend>เรื่อง</legend><div class="fbtp">${FBT.map((t, i) => `<label><input type="radio" name="fb_tp" value="${esc(t)}" ${i === 0 ? 'checked' : ''}><span>${t}</span></label>`).join('')}</div></fieldset>
 <label><span style="display:flex;justify-content:space-between;gap:10px;flex-wrap:wrap">รายละเอียด<small class="hint" id="fb_cn">ยาวได้ไม่จำกัด</small></span><textarea id="fb_tx" placeholder="เกิดอะไรขึ้น ตอนไหน จอไหน — เขียนยาวได้ไม่จำกัด"></textarea></label>
 <div style="display:grid;gap:10px"><span style="font-weight:600">แนบรูป</span>
  <div class="fbdrop" id="fb_drop" role="button" tabindex="0" data-a="fbpick" aria-label="เลือกรูปที่จะแนบ"><span class="dic" aria-hidden="true" style="width:48px;height:48px">${IC.cam}</span><span><b>ลากรูปมาวาง หรือกด Ctrl+V วางภาพหน้าจอได้เลย</b><br><small class="hint">หรือคลิกเพื่อเลือกรูป • แนบได้หลายรูป รูปใหญ่ระบบย่อให้ก่อนส่ง</small></span></div>
  <input type="file" id="fb_file" accept="image/*" multiple hidden><div class="fbth" id="fb_th"></div></div>
 <label class="fbck"><input type="checkbox" id="fb_sys" checked><span>แนบข้อมูลระบบ<small class="hint" style="display:block">เวอร์ชัน • เบราว์เซอร์ • รายงานการเติมล่าสุด — ช่วยให้รู้ว่าเกิดตอนไหน</small></span></label>
 ${fs.length ? `<label class="fbck"><input type="checkbox" id="fb_ckon"><span>แนบไฟล์ใบเช็ค<small class="hint" style="display:block">แก้ได้เร็วที่สุด เพราะได้ไฟล์จริงไปดู</small></span></label><select id="fb_ck" aria-label="ไฟล์ใบเช็คที่จะแนบ">${fs.map(n => `<option>${esc(n)}</option>`).join('')}</select>` : ''}
 <p class="fbst" id="fb_st" role="status" aria-live="polite">${FBS}</p>
 </div>
 <div class="dlgf">${u ? `<button class="btn primary" data-a="fbsend" ${FBB ? 'disabled' : ''}>${IC.chat}ส่งให้คนดูแลระบบ</button>` : ''}<button class="btn ${u ? 'ghost' : 'secondary'}" data-a="fbcopy">คัดลอกข้อความ</button><button class="btn ghost" data-a="fb">ปิด</button></div></div></div>`;
}
function fbThumbs() {
  const t = $('#fb_th');
  if (!t) return;
  t.innerHTML = FBI.map(
    (x, i) =>
      `<figure><img src="${x.url}" alt="${esc(x.name)}"><figcaption>${esc(x.name)} · ${Math.max(1, Math.round(x.size / 1024))} KB</figcaption><button class="ib del" data-a="fbdel" data-k="${i}" aria-label="เอา ${esc(x.name)} ออก">${IC.x}</button></figure>`,
  ).join('');
}
const fbSay = t => {
  FBS = t;
  const e = $('#fb_st');
  if (e) e.innerHTML = t;
};
/* 5.5.35: แท็บผลการส่งบอกกลับมา (ถ้าเบราว์เซอร์ยอม) → ล้างฟอร์ม แสดงเลขที่ */
let FBW = '';
addEventListener('message', e => {
  const d = e.data;
  if (
    !d ||
    !d.psfb ||
    !FBW ||
    !/(^https:\/\/script\.google\.com$)|(\.googleusercontent\.com$)/.test(e.origin || '')
  )
    return;
  FBW = '';
  if (d.ok) {
    FBI = [];
    fbThumbs();
    {
      const t = $('#fb_tx');
      if (t) t.value = '';
    }
    fbSay(
      `<b>ส่งแล้ว · เลขที่ ${esc(d.no || '')}</b> — ขอบคุณครับ คนดูแลระบบจะเห็นในตารางรวมคำแจ้ง ปิดแท็บผลการส่งได้เลย`,
    );
    MQN = 'done';
    note = 'ส่งฟีดแบ็กแล้ว' + (d.no ? ' เลขที่ ' + d.no : '');
    view();
  } else
    fbSay(`<b>ส่งไม่ได้</b> (${esc(d.err || '')}) — กดส่งอีกครั้ง หรือกด “คัดลอกข้อความ” ส่งทาง LINE แทน`);
});
async function fbAdd(files) {
  for (const f of files) {
    if (!f || !/^image\//.test(f.type || '')) continue;
    let url = await new Promise(r => {
      const rd = new FileReader();
      rd.onload = () => r(rd.result);
      rd.onerror = () => r('');
      rd.readAsDataURL(f);
    });
    if (!url) continue;
    let type = f.type,
      size = f.size;
    if (size > 1.5e6) {
      try {
        const im = await new Promise((ok, no) => {
            const i = new Image();
            i.onload = () => ok(i);
            i.onerror = no;
            i.src = url;
          }),
          k = Math.min(1, 1920 / Math.max(im.width, im.height)),
          cv = document.createElement('canvas');
        cv.width = Math.round(im.width * k);
        cv.height = Math.round(im.height * k);
        cv.getContext('2d').drawImage(im, 0, 0, cv.width, cv.height);
        const u2 = cv.toDataURL('image/jpeg', 0.85);
        url = u2;
        type = 'image/jpeg';
        size = Math.round(u2.length * 0.75);
      } catch (_) {}
    }
    const nm = (f.name && f.name !== 'image.png' ? f.name : 'ภาพหน้าจอ ' + (FBI.length + 1) + '.png').replace(
      /\.(png|gif|webp|bmp)$/i,
      type === 'image/jpeg' ? '.jpg' : '.$1',
    );
    FBI.push({ name: nm, type, url, size });
  }
  fbThumbs();
}
const fbText = () => {
  const g = id => {
      const e = $('#' + id);
      return e ? e.value : '';
    },
    tp = (document.querySelector('input[name=fb_tp]:checked') || {}).value || '';
  return { name: g('fb_nm').trim(), topic: tp, where: g('fb_wh').trim(), text: g('fb_tx') };
};
const b64of = async b => {
  const u =
    b instanceof Uint8Array
      ? b
      : new Uint8Array(b instanceof ArrayBuffer ? b : await new Blob([b]).arrayBuffer());
  let s = '';
  for (let i = 0; i < u.length; i += 32768) s += String.fromCharCode.apply(null, u.subarray(i, i + 32768));
  return btoa(s);
};
document.addEventListener('input', e => {
  if (e.target && e.target.id === 'fb_tx') {
    const c = $('#fb_cn');
    if (c) c.textContent = 'ยาวได้ไม่จำกัด · ' + e.target.value.length.toLocaleString() + ' ตัวอักษร';
  }
});
document.addEventListener('change', e => {
  if (e.target && e.target.id === 'fb_file') {
    fbAdd([...e.target.files]);
    e.target.value = '';
  }
});
document.addEventListener('paste', e => {
  if (!FBK) return;
  const fs = [...((e.clipboardData && e.clipboardData.items) || [])]
    .filter(x => x.kind === 'file' && /^image\//.test(x.type))
    .map(x => x.getAsFile())
    .filter(Boolean);
  if (fs.length) {
    e.preventDefault();
    fbAdd(fs);
  }
});
for (const ev of ['dragover', 'dragenter', 'dragleave', 'drop'])
  document.addEventListener(
    ev,
    e => {
      if (!FBK) return;
      const d = $('#fb_drop');
      e.preventDefault();
      e.stopPropagation();
      if (d) d.classList.toggle('over', ev === 'dragover' || ev === 'dragenter');
      if (ev === 'drop') fbAdd([...((e.dataTransfer && e.dataTransfer.files) || [])]);
    },
    true,
  ); /* หน้าต่างแจ้งปัญหาเปิดอยู่ → วางรูปที่ไหนก็ได้ = แนบรูป */
let FIND = false;
const fnorm = x =>
  String(x == null ? '' : x)
    .toUpperCase()
    .replace(/[\s_\-]+/g, '');
function findRes(q) {
  q = String(q || '').trim();
  const Q = q.toLowerCase(),
    K = fnorm(q),
    out = [],
    m = t => !Q || String(t).toLowerCase().includes(Q);
  const it = (k, ic, t, sub) =>
    out.push(
      `<button class="fr" role="listitem" data-a="fgo" data-k="${esc(k)}"><span class="fri" aria-hidden="true">${ic}</span><span><b>${t}</b>${sub ? `<small>${sub}</small>` : ''}</span></button>`,
    );
  const P = [
    ['home', 'หน้าหลัก', IC.homeI],
    ['dat', 'ใส่ Playlist', IC.up],
    ['pl', 'ตรวจ / แก้ไข Playlist (ขั้นที่ 2)', IC.editI],
    ['fl', 'เติมใบเช็ค', IC.fillI],
    ['res', 'ผลการเติม', IC.resI],
  ].filter(p => p[0] !== 'res' || last);
  const T = [
    ['pic', 'สร้างโฟลเดอร์แยกรูป'],
    ['shot', 'ใส่วันที่ถ่าย'],
    ['cmp', 'ตรวจโฟลเดอร์เทียบจอ'],
    ['blank', 'ใบเปล่าเดือนใหม่'],
    ['sdb', 'จอใหม่ / ฐานข้อมูลจอ'],
  ];
  P.filter(p => m(p[1])).forEach(([k, t, ic]) => it('t:' + k, ic, t, 'หน้า'));
  T.filter(p => m(p[1])).forEach(([k, t]) => it('x:' + k, IC.folder, t, 'งานโฟลเดอร์และรูป'));
  if (!q) return out.join('');
  C.forEach(f => {
    if (m(f.name)) it('t:fl', IC.clip, esc(f.name), 'ใบเช็ครูป · หน้าเติมใบเช็ค');
  });
  const CM = new Map();
  for (const f of C)
    if (f.nd && !f.nd.bad)
      for (const [, c] of ndCodes(f.nd)) {
        const k = fnorm(c);
        if (!CM.has(k)) CM.set(k, new Set());
        CM.get(k).add(f.name);
      }
  let n = 0;
  DB.forEach((x, i) => {
    if (n >= 10) return;
    const c = String(x.c || ''),
      nm = String(scrName(x) || '');
    if ((K.length >= 2 && fnorm(c).includes(K)) || (Q.length >= 2 && nm.toLowerCase().includes(Q))) {
      n++;
      const W = CM.get(fnorm(c));
      it(
        's:' + i,
        IC.mon,
        esc(c) + (nm && nm !== c ? ' · ' + esc(nm) : ''),
        `จอใน Playlist · ${esc(x.m)} · ${x.rows.length} รายการ${W ? ' · อยู่ในใบ ' + esc([...W].join(', ')) : C.length ? ' · ไม่พบในใบเช็คที่ใส่' : ''}`,
      );
    }
  });
  if (!n && K.length >= 3)
    for (const [k, W] of CM) {
      if (n >= 6) break;
      if (k.includes(K)) {
        n++;
        it(
          't:fl',
          IC.clip,
          esc(k),
          `จอในใบเช็ค ${esc([...W].join(', '))}${DB.length ? ' · ไม่มีใน Playlist ที่ใส่' : ''}`,
        );
      }
    }
  return out.length
    ? out.slice(0, 16).join('')
    : `<p class="empty">ไม่พบ “${esc(q)}” • ลองพิมพ์รหัสจอ เช่น DGT118 ชื่อจอ หรือชื่อไฟล์ใบเช็ค</p>`;
}
const vFind = () =>
  `<div class="ov"><div class="dlg fdlg" role="dialog" aria-modal="true" aria-labelledby="fdt"><div class="dlgh"><h2 id="fdt">ค้นหา</h2><button class="ib" data-a="find" aria-label="ปิด">${IC.x}</button></div><label class="fbox">${IC.search}<span class="sr">ค้นหา</span><input id="fq" type="search" autocomplete="off" spellcheck="false" placeholder="รหัสจอ (เช่น DGT118) ชื่อจอ ชื่อไฟล์ใบเช็ค หรือชื่อเครื่องมือ" data-focus></label><div id="fres" class="fres" role="list" aria-live="polite">${findRes('')}</div><p class="hint fhint">Enter = เปิดรายการแรก • Esc = ปิด • เปิดได้ทุกหน้าด้วย Ctrl K</p></div></div>`;
const closeOv = () => {
  if (WELCOME) {
    store.set('ps_welcomed', '1');
    WELCOME = false;
  }
  HELP = HOW = PASTE = FIND = FBK = false;
};
document.addEventListener('keydown', e => {
  if (
    (e.ctrlKey || e.metaKey) &&
    !e.altKey &&
    !e.shiftKey &&
    (e.code === 'KeyK' || e.key === 'k' || e.key === 'K')
  ) {
    e.preventDefault();
    if (!BUSY && !FILLING && !TOUR && !WELCOME && !PASTE) {
      FIND = !FIND;
      HELP = HOW = false;
      view();
    }
    return;
  } /* 5.1 */
  if (e.key === 'Enter' && e.target && e.target.id === 'fq') {
    e.preventDefault();
    const b = document.querySelector('#fres .fr');
    if (b) b.click();
    return;
  }
  if (e.key === 'Escape' && B5SET && !TOUR) {
    B5SET = false;
    view();
    return;
  }
  if (e.key === 'Escape' && B5PV && !TOUR) {
    B5PV = false;
    view();
    return;
  }
  if (e.key === 'Escape') {
    if (TOUR) {
      TOUR = null;
      view();
    } else if (WELCOME || HELP || HOW || PASTE || FIND || FBK) {
      closeOv();
      view();
    }
    return;
  }
  if (
    TOUR &&
    (e.key === 'ArrowRight' || e.key === 'ArrowLeft') &&
    !/^(INPUT|TEXTAREA|SELECT)$/.test(e.target.tagName)
  ) {
    e.key === 'ArrowRight' ? ACT.tnext() : ACT.tprev();
    view();
    return;
  }
  if (
    (e.key === 'Enter' || e.key === ' ') &&
    e.target.matches &&
    e.target.matches('div[role=button][data-a=pick]')
  ) {
    e.preventDefault();
    if (!BUSY && !FILLING) openPicker(e.target.dataset.k);
    return;
  }
  if (e.key === 'Tab') {
    const box = TOUR
      ? $('#tour .tbub')
      : WELCOME || HELP || HOW || PASTE || FIND
        ? $('#ovl [role=dialog]')
        : null;
    if (!box) return;
    const F = [...box.querySelectorAll('button:not([disabled]),textarea,input,[tabindex="0"]')];
    if (!F.length) return;
    const i = F.indexOf(document.activeElement);
    if (e.shiftKey && i <= 0) {
      e.preventDefault();
      F[F.length - 1].focus();
    } else if (!e.shiftKey && (i === -1 || i === F.length - 1)) {
      e.preventDefault();
      F[0].focus();
    }
  }
});
document.addEventListener('input', e => {
  if (e.target && e.target.id === 'flq') {
    FLQ = e.target.value;
    flApply();
  }
});
document.addEventListener('input', e => {
  const t = e.target;
  if (t && t.classList && t.classList.contains('pc-in')) {
    const sw = t.closest('.pc-sw');
    if (sw) sw.style.background = t.value;
    const cd = sw && sw.parentNode.querySelector('code');
    if (cd) cd.textContent = t.value.toUpperCase();
  }
}); /* 5.5.84 */ /* 5.5.59 */
document.addEventListener('input', e => {
  if (e.target && e.target.id === 'fq') {
    const r = $('#fres');
    if (r) r.innerHTML = findRes(e.target.value);
  }
}); /* 5.1 */
document.addEventListener(
  'mousedown',
  e => {
    MDOWN = e.target;
  },
  true,
);
document.addEventListener(
  'pointerdown',
  () => {
    PTR = true;
  },
  true,
);
document.addEventListener(
  'pointerup',
  () => {
    PTR = false;
    if (DEFER) {
      DEFER = false;
      setTimeout(view, 0);
    }
  },
  true,
);
document.addEventListener(
  'pointercancel',
  () => {
    PTR = false;
    if (DEFER) {
      DEFER = false;
      setTimeout(view, 0);
    }
  },
  true,
);
document.addEventListener('click', e => {
  if (e.target.classList && e.target.classList.contains('ov') && MDOWN === e.target && !PASTE) {
    closeOv();
    view();
  }
});
document.addEventListener(
  'toggle',
  e => {
    if (e.target.matches && e.target.matches('details.files')) FLOPEN = e.target.open;
    if (e.target.matches && e.target.matches('details.tv-faq')) TVFAQ = e.target.open;
    if (e.target.matches && e.target.matches('details.tv-howd')) TVHOW = e.target.open;
    if (e.target.matches && e.target.matches('details.b5opt')) PICOPT = e.target.open;
  },
  true,
);
document.addEventListener('keydown', e => {
  const t = e.target;
  if (e.key === 'Enter' && t && (t.id === 'nwcode' || t.id === 'nwun')) {
    e.preventDefault();
    const b = t.parentNode.querySelector('button[data-a]');
    if (b) b.click();
  }
}); /* 5.5.90 */
document.addEventListener('dragenter', e => {
  const z = e.target.closest && e.target.closest('[data-dz]');
  if (z) z.classList.add('over');
});
document.addEventListener('dragleave', e => {
  const z = e.target.closest && e.target.closest('[data-dz]');
  if (z && !z.contains(e.relatedTarget)) z.classList.remove('over');
});
document.addEventListener(
  'drop',
  () => document.querySelectorAll('.drop.over').forEach(z => z.classList.remove('over')),
  true,
);

/* ----- รับไฟล์: แยกไฟล์ให้ถูกที่ ป้องกันการกดซ้ำระหว่างทำงาน และตรวจไฟล์โปรเจกต์ก่อนเปิด ----- */
const okScreen = s =>
  s &&
  typeof s === 'object' &&
  typeof s.m === 'string' &&
  typeof s.c === 'string' &&
  Array.isArray(s.rows) &&
  s.rows.every(r => r && typeof r === 'object' && typeof r.ad === 'string');
async function loadProject(f) {
  let o;
  try {
    o = JSON.parse(new TextDecoder().decode(await f.arrayBuffer()));
  } catch (e) {
    note = 'เปิดโปรเจกต์ไม่ได้: ไฟล์นี้ไม่ใช่ไฟล์โปรเจกต์ (.json) ของระบบ';
    return view();
  }
  const L = Array.isArray(o) ? o : o && Array.isArray(o.DB) ? o.DB : null;
  if (!L || !L.length || !L.every(okScreen)) {
    note = 'ไฟล์นี้ไม่ใช่ไฟล์โปรเจกต์ของระบบ ใช้ไฟล์ที่ได้จากปุ่ม “บันทึกโปรเจกต์”';
    return view();
  }
  for (const s of L)
    for (const r of s.rows) {
      r.off = !!r.off;
      for (const k of ['ty', 'st', 's', 'e', 'note'])
        if (r[k] != null && typeof r[k] !== 'string') r[k] = String(r[k]);
      for (const k of ['len', 'cnt']) if (r[k] != null && typeof r[k] !== 'number') r[k] = +r[k] || 0;
    }
  PFS = [];
  if (Array.isArray(o)) {
    DB = L;
    PLD = null;
    PLM = {};
  } else {
    DB = L;
    PLD = plDate() || (o.PLD ? new Date(o.PLD) : null);
  } /* เหมือน addFiles('pj') ของเดิม แต่ใช้ข้อมูลที่ตรวจแล้ว */
  dirty = 0;
  BASEERR = '';
  OP.base = '';
  cs = null;
  LIT = new Set(L.map(s => kindOfS(s)));
  note = 'เปิดโปรเจกต์แล้ว';
  view();
}
/* 4.1.1: ไฟล์ .zip (ดาวน์โหลดจากหน้าเว็บ Playlist รายวัน หรือดาวน์โหลดทั้งโฟลเดอร์จาก Google Drive) → ใช้ไฟล์ Excel ข้างในได้เลย ไม่ต้องแตกไฟล์ก่อน */
const isZip = f => /\.zip$/i.test(f.name);
const zipName = b => {
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(b);
  } catch (_) {
    try {
      return new TextDecoder('windows-874').decode(b);
    } catch (_2) {
      return String.fromCharCode(...b);
    }
  }
};
async function unzipFiles(files) {
  const out = [],
    bad = [];
  for (const f of files) {
    if (!isZip(f)) {
      out.push(f);
      continue;
    }
    try {
      const z = await JSZip.loadAsync(await f.arrayBuffer(), { decodeFileName: zipName });
      const es = Object.values(z.files).filter(
        e => !e.dir && !/(^|\/)(__MACOSX\/|\._|~\$)/.test(e.name) && /\.(xlsx|xlsm|xls)$/i.test(e.name),
      );
      if (!es.length) {
        bad.push(f.name);
        continue;
      }
      for (const e of es)
        out.push(
          new File([await e.async('uint8array')], e.name.split('/').pop().normalize('NFC'), {
            lastModified: e.date ? +e.date : Date.now(),
          }),
        );
    } catch (e) {
      bad.push(f.name);
    }
  }
  return { files: out, bad };
}
async function addAny(kind, files) {
  files = [...files];
  if (!files.length) return;
  {
    const dir = files.filter(f => !/\.[A-Za-z0-9]{2,5}$/.test(f.name) && !f.size);
    if (dir.length) {
      files = files.filter(f => !dir.includes(f));
      say(
        `ข้าม ${dir.length} รายการที่ไม่ใช่ไฟล์ (${dir.map(f => f.name).join(', ')}) — ถ้าเป็นโฟลเดอร์ ใช้ปุ่ม “เลือกทั้งโฟลเดอร์” ในขั้นที่ 1 หรือเปิดโฟลเดอร์แล้วเลือกไฟล์ข้างใน`,
      );
      if (!files.length) return;
    }
  } /* 5.3.1 */
  if (BUSY || FILLING) {
    say('กำลังทำงานอยู่ รอให้เสร็จก่อน');
    return;
  }
  if (TOUR) TOUR = null;
  if (kind === 'sdb') {
    await sdbLoad(files);
    return;
  } /* 4.8 */
  if (kind === 'nwck') {
    await nsDrop(files);
    return;
  } /* 5.5.90: ใบเช็คของคนที่ดูแลจอใหม่ */
  if (kind !== 'tc' && kind !== 'pj' && files.some(isZip)) {
    const U = await unzipFiles(files);
    files = U.files;
    if (U.bad.length) say(`เปิดไฟล์ .zip ไม่ได้ หรือในไฟล์ไม่มีไฟล์ Excel: ${U.bad.join(', ')}`);
    if (!files.length) return;
  }
  if (kind === 'tc') {
    await tcAdd(files);
    return;
  }
  /* 5.5.46: ไฟล์ที่ไม่ใช่ Excel (เช่น PDF ที่อยู่ในโฟลเดอร์ Playlist เดียวกัน) ข้ามทันที ไม่ต้องอ่าน — เดิมอ่านทุกไฟล์แล้วลองเปิดเป็น Excel 2 รอบ ช้ามากเมื่อลากทั้งโฟลเดอร์จากไดรฟ์เครือข่าย */
  {
    const ok = f => /\.(xlsx|xlsm|xls|xlsb|json)$/i.test(f.name),
      non = files.filter(f => !ok(f));
    if (non.length) {
      files = files.filter(ok);
      const ex = [
        ...new Set(
          non.map(f => ((f.name.match(/\.([A-Za-z0-9]{1,5})$/) || [])[1] || 'ไม่มีนามสกุล').toUpperCase()),
        ),
      ];
      say(`ข้าม ${non.length} ไฟล์ที่ไม่ใช่ Excel (${ex.join(', ')}) — ระบบใช้แค่ไฟล์ Excel`);
      if (!files.length) return;
    }
  }
  const js = files.filter(f => /\.json$/i.test(f.name)),
    rest = files.filter(f => !/\.json$/i.test(f.name));
  if (kind === 'pj' || (js.length && !rest.length)) {
    if (js[0] || files[0]) await loadProject(js[0] || files[0]);
    return;
  }
  const ck = kind === 'ck' ? rest : rest.filter(f => /\.xlsm$/i.test(f.name)),
    pl = kind === 'ck' ? [] : rest.filter(f => !/\.xlsm$/i.test(f.name));
  if (pl.length) {
    BUSY = { t: 'กำลังอ่าน Playlist', i: 0, n: pl.length, f: '' };
    view();
    try {
      await addFiles('pl', pl);
    } finally {
      BUSY = null;
      BASEERR = '';
      $('.wrap').inert = false;
    }
    /* ไฟล์ที่อ่านเป็น Playlist ไม่ได้ แต่เป็นใบเช็ครูป (.xlsx) → ย้ายไปขั้นที่ 3 ให้ */
    const mv2 = [];
    for (const f of pl) {
      if (!PLX.some(x => x.f === f.name)) continue;
      try {
        const nd = sheetNeeds(await f.arrayBuffer(), f.name);
        if (!nd.bad && (nd.S.length || nd.named.length)) mv2.push(f);
      } catch (_) {}
    }
    if (mv2.length) {
      const nm = new Set(mv2.map(f => f.name));
      PLX = PLX.filter(x => !nm.has(x.f));
      await addChecks(mv2, `${mv2.length} ไฟล์เป็นใบเช็ครูป ใส่ไว้ในหน้าเติมใบเช็คให้แล้ว`);
    }
    FOCUSSEL = '[data-dz="pl"]';
    view();
  }
  if (ck.length)
    await addChecks(
      ck,
      kind !== 'ck' ? `ไฟล์ .xlsm ${ck.length} ไฟล์เป็นใบเช็ครูป ใส่ไว้ในหน้าเติมใบเช็คให้แล้ว` : '',
    );
}
async function addChecks(ck, msg) {
  const M = new Map();
  for (const f of ck) M.set(f.name, f);
  const inDrop = ck.length - M.size,
    uniq = [...M.values()],
    names = new Set(M.keys()),
    dup = C.filter(x => names.has(x.name)).length;
  C = C.filter(x => !names.has(x.name));
  await addFiles('ck', uniq);
  const extra = [
    dup ? `แทนที่ไฟล์ชื่อซ้ำ ${dup} ไฟล์` : '',
    inDrop ? `มีไฟล์ชื่อซ้ำกัน ${inDrop} ไฟล์ ใช้ไฟล์ที่เลือกท้ายสุด` : '',
  ]
    .filter(Boolean)
    .join(' ');
  if (msg || extra) {
    MQN = 'catchck';
    note = (msg || `เพิ่มใบเช็ครูป ${uniq.length} ไฟล์`) + (extra ? ` (${extra})` : '');
    view();
  }
}

/* ----- ปุ่มต่าง ๆ ----- */
const mv = (a, i, j) => {
  if (j < 0 || j >= a.length) return;
  [a[i], a[j]] = [a[j], a[i]];
};
const touch = s => {
  s.ed = 1;
  dirty = 1;
};
const curS = () => (cs != null && DB[cs] ? DB[cs] : null);
/* เติมใบเช็คทุกไฟล์ด้วย Playlist ใน DB ตอนนี้ (แยกจาก ACT.fill ใน 4.3 — ขั้นตอนเหมือนเดิมทุกอย่าง) */
async function fillRun(list, o, L, out, bt) {
  const on = buildOn(o),
    ms = DB.find(s => s.m === 'MetroLED'),
    metro = ms ? listOf(ms, o) : [],
    res = [];
  let i = 0;
  for (const f of list) {
    i++;
    await busyStep(bt, i, list.length, f.name);
    let r;
    const T1 = performance.now();
    const rd = f.nd ? readyOf(f) : null;
    if (rd && (rd.bad || rd.empty))
      r = {
        rep: [
          [
            'ทั้งไฟล์',
            'ไม่ได้เติม',
            'ตรวจ: ' + (rd.bad || 'ไม่พบชีตของใบเช็ครูปในไฟล์นี้') + ' จึงไม่ได้เติม',
            0,
          ],
        ],
        blob: null,
      };
    else {
      const fo = {
        ...o,
        col1: effCol(1, f),
        col2: effCol(2, f),
        k16: !!fcol(f.name).k16,
        padc: effPad(f),
        padh: padHist(),
      };
      let A = null,
        g = f;
      if (arrOn(o))
        try {
          A = await arrangeWb(f.buf, on, { mk: o.arrMk, sort: o.arrSort, r10: true, blank: true });
          if (A.buf !== f.buf) g = { ...f, buf: A.buf };
        } catch (e) {
          A = { err: 1, moves: [], notes: [], relabeled: [], sorted: [], ana: 0 };
        } /* จอย้ายแพค ย้ายชีตให้ (4.1) ก่อนเติม • 5.5.50: r10 = ชีตที่รหัสจออยู่แถว 10 ก็จัดด้วย (เดิมข้ามเงียบ ๆ จอ Spare ที่ Playlist ย้ายไป CITY / 40 Red จึงค้างชีต Spare) */
      try {
        r = await fillWb(g, on, metro, fo);
      } catch (e) {
        r = null;
      }
      if (
        r &&
        g !== f &&
        A.moves.length &&
        ![...new Set(A.moves.map(m => m.to))].every(sn =>
          r.rep.some(x => x[0] === sn && x[1] === 'รูปแบบ' && !/^ตรวจ/.test(x[2])),
        )
      )
        r = null; /* ชีตที่รับจอต้องจัดแถวได้ตอนเติม ไม่อย่างนั้นไม่ย้าย */
      if (!r && g !== f) {
        A = { err: 1, moves: [], notes: [], relabeled: [], sorted: [], ana: 0 };
        try {
          r = await fillWb(f, on, metro, fo);
        } catch (e) {
          r = null;
        }
      } /* จัดจอแล้วเติมไม่ได้ → เติมไฟล์เดิมแบบไม่ย้ายจอ */
      if (!r)
        r = {
          rep: [
            [
              'ทั้งไฟล์',
              'เติมไฟล์นี้ไม่ได้',
              'ตรวจ: เติมไฟล์นี้ไม่ได้ ไฟล์เสีย หรือไม่ใช่ใบเช็ครูป (.xlsm / .xlsx)',
              0,
            ],
          ],
          blob: null,
        };
      if (r.blob) r.arr = A;
    }
    if (r.blob && out) out.file(f.name, r.blob, { createFolders: false });
    if (r.blob && sdb()) {
      let nd = f.nd;
      try {
        if (!nd) nd = sheetNeeds(f.buf, f.name);
      } catch (_) {
        nd = null;
      }
      const x = nd && (sdbCheck([{ name: f.name, codes: ndCodesX(nd) }]) || [])[0];
      if (x && x.who) {
        for (const m of x.miss)
          if (m.pl)
            r.rep.push([
              'ฐานข้อมูลจอ',
              m.c,
              `ตรวจ: ใบนี้ไม่มีจอนี้ แต่ฐานข้อมูลจอบอกว่าเป็นของ${x.who} (${m.pk || 'ไม่ระบุแพค'}${m.loc ? ' • ' + m.loc : ''}) และมีหนังใน Playlist วันนี้ — ใบนี้จึงไม่ได้เติมจอนี้`,
              0,
            ]);
        for (const m of x.moved)
          r.rep.push([
            'ฐานข้อมูลจอ',
            m.c,
            `ตรวจ: ฐานข้อมูลจอบอกว่าจอนี้เป็นของ${m.to} (ชีต ${m.sn}) — เติมให้ตามใบนี้แล้ว ถ้าย้ายคนแล้ว แก้ใบเช็ค`,
            0,
          ]);
      }
    } /* 4.8 */
    res.push({ name: f.name, rep: r.rep, blob: r.blob, fold: r.fold || [], arr: r.arr || null });
    L.push(
      '',
      f.name,
      ...arrTxt(r.arr),
      ...r.rep.map(x => `  ${x[0]} | ${x[1]} | ${x[2]}${x[3] ? ' (' + x[3] + ')' : ''}`),
      `  ⏱ ใช้เวลา ${((performance.now() - T1) / 1000).toFixed(1)} วินาที`,
    );
  }
  return res;
}
/* 4.3: เติมหลายวันต่อกัน — วันแรกใช้ใบเช็คที่ใส่ไว้ วันถัดไปใช้ใบเช็คที่ได้จากวันก่อน (เหมือนกด “ใช้ผลนี้เติมวันถัดไป” ทุกวัน) */
const arrMerge = A => {
  if (!A.length) return null;
  const u = k => {
    const S = new Set(),
      o = [];
    for (const a of A)
      for (const x of a[k] || []) {
        const j = JSON.stringify(x);
        if (!S.has(j)) {
          S.add(j);
          o.push(x);
        }
      }
    return o;
  };
  return {
    err: A.some(a => a.err),
    moves: A.flatMap(a => a.moves || []),
    notes: u('notes'),
    relabeled: u('relabeled'),
    sorted: u('sorted'),
    ana: A.reduce((t, a) => t + (a.ana || 0), 0),
  };
};
async function fillDays(G, list) {
  const T0 = performance.now(),
    out = new JSZip(),
    keep = DB,
    nD = G.length,
    D = [],
    fin = new Map(),
    old = new Map(list.map(f => [f.name, f]));
  let cur = list;
  const L = [
    'รายงานการเติมใบเช็ครูป',
    ...ohTxt(),
    ...amvTxt(AMV0),
    ...shutTxt(SHX0),
    ...locTxt(LOC0),
    `เติมต่อกัน ${nD} วัน: ${G.map(g => thd(new Date(g.d))).join(', ')} — ใบเช็คที่ได้ของแต่ละวันเป็นไฟล์ตั้งต้นของวันถัดไป`,
  ];
  try {
    for (let k = 0; k < nD; k++) {
      const g = G[k],
        W = new Date(g.d),
        o = { ...OP, W },
        T1 = performance.now(),
        own = new Set(g.E.map(e => e.f));
      DB = g.db;
      PLD = W;
      L.push(
        '',
        `===== วันที่ ${thd(W)} (${THW[W.getUTCDay()]}) • วันที่ ${k + 1} จาก ${nD} =====`,
        ...plRepOf(PLI.filter(x => own.has(x.f))),
        ...frzRep(),
      );
      const R = await fillRun(cur, o, L, null, `กำลังเติมวันที่ ${thdS(W)} (${k + 1}/${nD})`),
        sec = +((performance.now() - T1) / 1000).toFixed(1);
      L.push(...fillSum(R, cur.length, sec).map((x, i) => (i === 1 ? `สรุปวันที่ ${thd(W)}` : x)));
      D.push({ d: g.d, R, sec });
      for (const r of R) {
        const p = fin.get(r.name);
        if (r.blob) fin.set(r.name, { ...r, k });
        else if (p && p.blob) fin.set(r.name, { ...p, fail: k });
        else fin.set(r.name, { ...r, k });
      }
      cur = R.filter(r => r.blob).map(r => {
        const x = {
          ...(old.get(r.name) || {}),
          name: r.name,
          buf: r.blob.buffer.slice(r.blob.byteOffset, r.blob.byteOffset + r.blob.byteLength),
        };
        delete x.nd;
        return x;
      });
      if (!cur.length) break;
    }
  } finally {
    DB = keep;
    PLD = plDate();
  }
  const key = y => y[0] + '|' + y[1] + '|' + y[2];
  const res = list
    .map(f => {
      const x = fin.get(f.name);
      if (!x) return null;
      const seen = new Set(x.rep.map(key)),
        rep = [...x.rep],
        A = [];
      for (let k = x.k - 1; k >= 0; k--) {
        const r = D[k].R.find(y => y.name === f.name);
        if (!r) continue;
        if (r.arr) A.unshift(r.arr);
        const t = thdS(new Date(D[k].d));
        const lt = dayLate(G, G[k]),
          hint = lt.length
            ? ` — วันที่ ${t} ไม่มีไฟล์ ${lt.map(([q, d]) => `${q} (ที่ใส่เป็นของ ${thdS(new Date(d))})`).join(', ')} จอนี้อาจอยู่ในไฟล์นั้น ใส่ไฟล์ของวันที่ ${t} แล้วเติมใหม่`
            : ''; /* 5.5.58 */
        for (const y of r.rep) {
          if (!isWarn(y) || isFilled(y) || seen.has(key(y))) continue;
          seen.add(key(y));
          rep.push([
            `${y[0]} (${t})`,
            y[1],
            hint && /^ไม่พบจอนี้ใน Playlist/.test(y[2]) ? y[2] + hint : y[2],
            y[3],
          ]);
        }
      } /* วันก่อน ๆ: เฉพาะเรื่องที่ควรตรวจซึ่งวันหลังไม่มี */
      if (x.fail != null)
        rep.push([
          'ทั้งไฟล์',
          'ไม่ได้เติม',
          `ตรวจ: เติมได้ถึงวันที่ ${thd(new Date(D[x.k].d))} เท่านั้น วันที่ ${thd(new Date(D[x.fail].d))} เติมไม่ได้ ไฟล์นี้ยังไม่มีวันนั้นเป็นต้นไป`,
          0,
        ]);
      if (x.blob && x.arr) A.push(x.arr);
      return {
        name: f.name,
        rep,
        blob: x.blob,
        fold: x.fold || [],
        arr: x.blob ? arrMerge(A) : null,
        thru: D[x.k].d,
      };
    })
    .filter(Boolean);
  for (const r of res) if (r.blob) out.file(r.name, r.blob, { createFolders: false });
  const SEC = +((performance.now() - T0) / 1000).toFixed(1),
    A = res.flatMap(r => r.rep),
    dd = D.map(x => {
      const B = x.R.flatMap(r => r.rep);
      return {
        d: x.d,
        sec: x.sec,
        f: x.R.filter(r => r.blob).length,
        n: B.filter(isFilled).length,
        w: B.filter(isWarn).length,
        m: B.filter(isMust).length,
      };
    });
  L.push(
    '',
    `สรุปรวม ${D.length} วัน (${rngTxt(D)})`,
    `  เติมแล้ว ${res.filter(r => r.blob).length} จาก ${list.length} ไฟล์ • ควรตรวจ ${A.filter(isWarn).length} รายการ (ต้องตรวจ ${A.filter(isMust).length} • แจ้งให้ทราบ ${A.filter(isNote).length} • เรื่องเดียวกันหลายวันนับครั้งเดียว)`,
    ...dd.map(
      x =>
        `  ${thd(new Date(x.d))}: ${x.f} ไฟล์ • ${x.n.toLocaleString()} จอ • ควรตรวจ ${x.w} • ${x.sec} วินาที`,
    ),
    `  ⏱ ใช้เวลารวม ${SEC} วินาที`,
  );
  out.file('รายงาน.txt', L.join('\n'));
  last = {
    res,
    zip: await out.generateAsync({ type: 'blob' }),
    saved: false,
    W: D[D.length - 1].d,
    W0: D[0].d,
    days: dd,
    txt: L.join('\n'),
    sec: SEC,
  };
  svDst();
  {
    const _w = A.filter(isMust).length,
      _f = res.filter(r => r.blob).length;
    MQN = _w ? 'warn' : 'party';
    {
      const _b = A.filter(x => /^ตรวจ: ข้ามวันย้อนหลัง/.test(x[2])).length;
      note =
        `เติมเสร็จแล้ว ${_f} ไฟล์ ${D.length} วัน` +
        (_w ? ` • ต้องตรวจ ${_w} รายการ` : ' • ไม่มีเรื่องต้องตรวจ') +
        (_b ? ` • ข้ามชีตที่เติมไปแล้ว ${_b} ชีต` : '');
    }
  }
  last.csig = sigOf(C);
  tab = 'res';
  cs = null;
  RO.clear();
  window.scrollTo(0, 0);
  RO.clear();
} /* 5.5.98: “ต้องตรวจ” ขึ้นเป็นกลุ่มด้านบนแล้ว รายละเอียดทีละไฟล์ปิดไว้ก่อน */
const ACT = {
  fb: () => {
    FBK = !FBK;
    HELP = HOW = FIND = false;
    if (FBK) FBS = '';
  },
  fbpick: () => {
    const f = $('#fb_file');
    if (f) f.click();
  },
  fbdel: k => {
    FBI.splice(+k, 1);
    fbThumbs();
  } /* 5.5.23 */,
  fbcopy: async () => {
    const p = fbText(),
      t = [
        'แจ้งปัญหา / เสนอแนะ — PHOTO CHECK STUDIO',
        'ผู้แจ้ง: ' + p.name,
        'เรื่อง: ' + p.topic,
        'เกี่ยวกับ: ' + p.where,
        VERTXT,
        '',
        p.text,
        FBI.length ? `\n(มีรูป ${FBI.length} รูป — ส่งรูปแยก)` : '',
      ].join('\n');
    try {
      await navigator.clipboard.writeText(t);
      fbSay('คัดลอกข้อความแล้ว — วางใน LINE หรืออีเมลถึงคนดูแลระบบได้เลย');
    } catch (_) {
      fbSay('คัดลอกไม่ได้ — เลือกข้อความในช่องรายละเอียดแล้วกด Ctrl+C');
    }
  },
  fbsend: async () => {
    const u = fbUrl();
    if (!u || FBB) return;
    const p = fbText();
    if (!p.text.trim() && !FBI.length) {
      fbSay('<b>ยังไม่ได้เขียนรายละเอียด</b> — เขียนสั้น ๆ ว่าเกิดอะไรขึ้น หรือแนบรูป');
      return;
    }
    /* 5.5.35: ส่งแบบฟอร์มในแท็บใหม่ — ที่รับตั้งเป็น “ทุกคนในบริษัท” ได้ (ใช้บัญชี Google ของบริษัทที่ล็อกอินอยู่) • เปิดแท็บทันทีตอนกด ไม่ให้ถูกบล็อกป๊อปอัป */
    const wn = 'psfb' + Date.now(),
      w = window.open('', wn);
    if (!w) {
      fbSay(
        '<b>เบราว์เซอร์บล็อกแท็บใหม่</b> — กดอนุญาตป๊อปอัปของหน้านี้ (ไอคอนที่ช่องที่อยู่เว็บ) แล้วกดส่งอีกครั้ง',
      );
      return;
    }
    try {
      w.document.write(
        '<!doctype html><meta charset="utf-8"><title>กำลังส่ง …</title><p style="font:16px Tahoma,sans-serif;padding:40px;text-align:center">กำลังส่งเรื่องให้คนดูแลระบบ …</p>',
      );
    } catch (_) {}
    try {
      store.set('ps_fbname', p.name);
    } catch (_) {}
    FBB = true;
    const bt = document.querySelector('[data-a="fbsend"]');
    if (bt) bt.disabled = true;
    fbSay('กำลังส่ง …');
    try {
      const body = {
        ...p,
        ver: VERTXT,
        at: new Date().toISOString(),
        images: FBI.map(x => ({ name: x.name, type: x.type, data: x.url.split(',')[1] || '' })),
      };
      if (($('#fb_sys') || {}).checked)
        body.sys = {
          ver: VERTXT,
          ua: navigator.userAgent,
          lang: navigator.language,
          screen: innerWidth + 'x' + innerHeight,
          files: C.map(f => f.name),
          report: last && last.txt ? String(last.txt).slice(0, 30000) : '',
        };
      if (($('#fb_ckon') || {}).checked) {
        const n = ($('#fb_ck') || {}).value,
          g = n && fbFiles().get(n);
        if (g) body.file = { name: n, data: await b64of(g()) };
      }
      const f = document.createElement('form');
      f.method = 'POST';
      f.action = u;
      f.target = wn;
      f.acceptCharset = 'UTF-8';
      f.style.display = 'none';
      const ta = document.createElement('textarea');
      ta.name = 'p';
      ta.value = JSON.stringify(body);
      f.appendChild(ta);
      document.body.appendChild(f);
      f.submit();
      f.remove();
      FBW = wn;
      fbSay(
        '<b>เปิดแท็บใหม่เพื่อส่งแล้ว</b> — ถ้าแท็บนั้นขึ้น “ส่งเรื่องแล้ว · เลขที่ …” แปลว่าเรียบร้อย • ถ้าขึ้นหน้าล็อกอิน ให้ล็อกอินบัญชี Google ของบริษัท แล้วกลับมากดส่งอีกครั้ง (ข้อความยังอยู่)',
      );
    } catch (x) {
      try {
        w.close();
      } catch (_) {}
      fbSay(
        `<b>ส่งไม่ได้</b> (${esc(x.message || x)}) — ตรวจว่าต่ออินเทอร์เน็ตอยู่ แล้วกดส่งอีกครั้ง หรือกด “คัดลอกข้อความ” ส่งทาง LINE แทน`,
      );
    } finally {
      FBB = false;
      const b2 = document.querySelector('[data-a="fbsend"]');
      if (b2) b2.disabled = false;
    }
  },
  help: () => {
    HELP = !HELP;
    HOW = false;
  },
  how: () => {
    HOW = !HOW;
    HELP = false;
  },
  hhow: () => {
    HELP = false;
    HOW = true;
  },
  tour: () => {
    HELP = HOW = false;
    pendTour = tourKey();
  },
  htour: () => {
    HELP = false;
    pendTour = tourKey();
  },
  howtour: () => {
    HOW = false;
    store.set('ps_tours', 'on');
    pendTour = tourKey();
  },
  wtour: () => {
    store.set('ps_welcomed', '1');
    store.set('ps_tours', 'on');
    WELCOME = false;
    pendTour = tourKey();
  },
  whow: () => {
    store.set('ps_welcomed', '1');
    WELCOME = false;
    HOW = true;
  },
  wskip: () => {
    store.set('ps_welcomed', '1');
    store.set('ps_tours', 'off');
    WELCOME = false;
  },
  tnext: () => {
    if (!TOUR) return;
    if (TOUR.i < TOUR.L.length - 1) TOUR.i++;
    else TOUR = null;
  },
  tprev: () => {
    if (TOUR && TOUR.i > 0) TOUR.i--;
  },
  tend: () => {
    TOUR = null;
  },
  theme: () => {
    const t = THEME === 'dark' ? 'light' : 'dark';
    store.set('ps_theme', t);
    setTheme(t);
  },
  col: k => {
    const [r, c] = k.split('|');
    OP['col' + r] = c || '';
    store.set('ps_col' + r, c || '');
  },
  padc: k => {
    OP.padc = k || '';
    store.set('ps_padc', OP.padc);
  },
  padcc: () => {
    const p = $('#colpick');
    if (!p) return;
    p.dataset.k = 'p';
    p.value = swHex(OP.padc) || '#8aedfe';
    p.click();
  },
  colc: k => {
    const p = $('#colpick');
    if (!p) return;
    p.dataset.k = k;
    p.value = swHex(OP['col' + k]) || '#4472c4';
    p.click();
  },
  optreset: () => {
    Object.assign(OP, OPDEF);
    note = 'คืนค่าแนะนำแล้ว';
    FOCUSSEL = '#o_hand';
  },
  clrx: () => {
    PLX = [];
    FOCUSSEL = '[data-dz="pl"]';
  },
  wday: k => {
    WDAY = k ? +k : null;
  },
  flv: k => {
    FLV = k || 'k';
    FOCUSSEL = `.fseg [data-k="${FLV}"]`;
  } /* 5.5.59 */,
  clri: () => {
    for (const x of PLI) x.ack = 1;
    note = 'ซ่อนรายการด่านตรวจแล้ว (ยังบันทึกไว้ในรายงาน)';
    FOCUSSEL = '[data-dz="pl"]';
  },
  plpull: () => {
    if (PLP && PLP.late) {
      try {
        PLP.w.focus();
      } catch (_) {}
      say('หน้า PLAYLIST INBOX ยังเปิดอยู่ — ดูที่หน้านั้น (ถ้าไม่ต้องการแล้ว ปิดหน้านั้นได้เลย)');
      return;
    }
    if (BUSY || FILLING || PLP || !PLW_URL) return;
    const w = window.open(PLW_URL + '?send=studio', 'psplp');
    if (!w) {
      say(
        'เบราว์เซอร์บล็อกหน้าต่างใหม่ — กดอนุญาตป๊อปอัปของหน้านี้ (ไอคอนที่ช่องที่อยู่เว็บ) แล้วกดอีกครั้ง',
      );
      return;
    }
    PLP = { w, t: Date.now() };
    PLP.iv = setInterval(() => {
      if (!PLP) return;
      const s = (Date.now() - PLP.t) / 1000;
      if (PLP.w.closed)
        plpEnd(
          'หน้า PLAYLIST INBOX ปิด หรือเบราว์เซอร์ตัดการเชื่อมก่อนส่งไฟล์ — ถ้าหน้านั้นยังเปิดอยู่ กด “ดาวน์โหลด” แล้วลากไฟล์ .zip มาวางแทน',
        );
      else if (s > (PLP.st === 'zip' ? 120 : 90) && !PLP.late && PLP.st !== 'ask') {
        PLP.late = true;
        plpLab('รอหน้า PLAYLIST INBOX — กดเพื่อดูหน้านั้น');
        view();
        say(
          PLP.st
            ? 'หน้า PLAYLIST INBOX เงียบไปนาน — กดปุ่มเพื่อดูหน้านั้น ระบบยังรอรับไฟล์อยู่ (ถ้าหน้านั้นขึ้นข้อผิดพลาด กด “ดาวน์โหลด” แล้วลากไฟล์ .zip มาวาง)'
            : 'ยังไม่ได้ข่าวจากหน้า PLAYLIST INBOX — กดปุ่มเพื่อดูหน้านั้น: ถ้าขึ้นหน้าล็อกอิน ให้ล็อกอินบัญชีบริษัท • ถ้าขึ้นให้เลือกวัน ให้กด “ส่ง” • ระบบยังรอรับไฟล์อยู่',
        );
      }
    }, 1000);
    say(
      'กำลังเปิด PLAYLIST INBOX … ถ้าหน้านั้นถามเรื่อง Playlist วันที่ยังไม่ได้ดึง ให้เลือกวันแล้วกด “ส่ง” ในหน้านั้น',
    );
  },
  mrtsend: () => {
    if (MRTW || FILLING || BUSY) return;
    const u = mrtUrl();
    if (!u) {
      MRTSET = true;
      return;
    }
    const fs = mrtFiles();
    if (!fs.length) return;
    const w = window.open(
      u + (u.includes('?') ? '&' : '?') + 'recv=studio',
      'psmrt',
      'popup,width=480,height=760',
    );
    if (!w) {
      say(
        'เบราว์เซอร์บล็อกหน้าต่างใหม่ — กดอนุญาตป๊อปอัปของหน้านี้ (ไอคอนที่ช่องที่อยู่เว็บ) แล้วกดอีกครั้ง',
      );
      return;
    }
    MRTW = { w, t: Date.now(), stage: 'open' };
    if (last) last.mrt = null;
    MRTW.iv = setInterval(() => {
      if (!MRTW) return;
      const s = (Date.now() - MRTW.t) / 1000;
      if (MRTW.w.closed)
        mrtEnd(
          MRTW.stage === 'open'
            ? 'หน้าใบเช็ค MRT ปิดก่อนรับไฟล์ — กดส่งอีกครั้ง'
            : 'หน้าใบเช็ค MRT ปิดก่อนเสร็จ — เปิดชีตดูว่านำเข้าแล้วหรือยัง ถ้ายัง กดส่งอีกครั้ง',
        );
      else if (MRTW.stage === 'open' && s > 180)
        mrtEnd(
          'รอนานเกิน 3 นาที — ถ้าหน้าใบเช็ค MRT ขึ้นหน้าล็อกอิน ให้ล็อกอินบัญชีบริษัทแล้วกดส่งอีกครั้ง หรือลิงก์อาจผิด (กด “เปลี่ยนลิงก์”)',
        );
      else if (MRTW.stage === 'send' && s > 480) mrtEnd('รอนานเกิน 8 นาที — เปิดชีตดูว่านำเข้าแล้วหรือยัง');
    }, 1000);
    say(`กำลังส่งใบเช็ค MRT ${fs.length} ไฟล์เข้า Google Sheets … หน้าต่างใหม่จะเปิดแล้วปิดเอง`);
  },
  mrtset: () => {
    MRTSET = !MRTSET;
    if (MRTSET) FOCUSSEL = '#mrturl';
  },
  mrtsave: () => {
    const v = (($('#mrturl') || {}).value || '').trim();
    if (!/^https:\/\/script\.google\.com\/\S+\/exec$/.test(v)) {
      MQN = 'warn';
      note =
        'ลิงก์ไม่ถูกต้อง — ใช้ลิงก์หน้ามือถือ MRT ที่ขึ้นต้นด้วย https://script.google.com และลงท้ายด้วย /exec';
      FOCUSSEL = '#mrturl';
      return;
    }
    store.set('ps_mrturl', v);
    MRTSET = false;
    MQN = 'done';
    note = 'จำลิงก์ใบเช็ค MRT แล้ว — กด “ส่งเข้าใบเช็ค MRT” ได้เลย';
  },
  phsend: () => {
    if (PHW || FILLING || BUSY) return;
    const u = phUrl();
    if (!u) {
      PHSET = true;
      return;
    }
    const fs = phFiles();
    if (!fs.length) return;
    const w = window.open(
      u + (u.includes('?') ? '&' : '?') + 'recv=studio',
      'psph',
      'popup,width=480,height=720',
    );
    if (!w) {
      say(
        'เบราว์เซอร์บล็อกหน้าต่างใหม่ — กดอนุญาตป๊อปอัปของหน้านี้ (ไอคอนที่ช่องที่อยู่เว็บ) แล้วกดอีกครั้ง',
      );
      return;
    }
    PHW = { w, t: Date.now(), stage: 'open', sig: ckSig(), snap: phSnap(fs) };
    PHW.snap.catch(() => {});
    PHD = null;
    PHW.iv = setInterval(() => {
      if (!PHW) return;
      const s = (Date.now() - PHW.t) / 1000;
      if (PHW.w.closed)
        phEnd(
          PHW.stage === 'open'
            ? 'หน้าต่างหน้ามือถือปิดก่อนรับข้อมูล — กดส่งอีกครั้ง'
            : 'หน้าต่างหน้ามือถือปิดก่อนเสร็จ — กดส่งอีกครั้ง',
        );
      else if (PHW.stage === 'open' && s > 180)
        phEnd(
          'รอนานเกิน 3 นาที — ถ้าหน้าต่างขึ้นหน้าล็อกอิน ให้ล็อกอินบัญชีบริษัทแล้วกดส่งอีกครั้ง หรือลิงก์อาจผิด (กด “เปลี่ยนลิงก์หน้ามือถือ”)',
        );
      else if (PHW.stage === 'send' && s > 300) phEnd('รอนานเกิน 5 นาที — กดส่งอีกครั้ง');
    }, 1000);
    say(`กำลังส่งสรุปใบเช็ค ${fs.length} ไฟล์เข้าหน้ามือถือ … หน้าต่างใหม่จะเปิดแล้วปิดเอง`);
  },
  phset: () => {
    PHSET = !PHSET;
    if (PHSET) FOCUSSEL = '#phurl';
  },
  phnext: () => {
    if (PHS && PHS.snap) PHS.k = (PHS.k || 0) + 1;
  },
  phsave: () => {
    const v = (($('#phurl') || {}).value || '').trim();
    if (!/^https:\/\/script\.google\.com\/\S+\/exec$/.test(v)) {
      MQN = 'warn';
      note =
        'ลิงก์ไม่ถูกต้อง — ใช้ลิงก์หน้ามือถือที่ขึ้นต้นด้วย https://script.google.com และลงท้ายด้วย /exec';
      FOCUSSEL = '#phurl';
      return;
    }
    store.set('ps_phurl', v);
    PHSET = false;
    MQN = 'done';
    note = 'จำลิงก์หน้ามือถือแล้ว — กด “ส่งเข้าหน้ามือถือ” ได้เลย';
  },
  pick: k => {
    if (BUSY || FILLING) return;
    const m = pkStuck();
    if (m) {
      MQN = 'warn';
      note = m;
      return;
    }
    openPicker(k);
  },
  pickdir: k => {
    if (BUSY || FILLING) return;
    const p = $('#pickdir');
    if (!p) return;
    p.dataset.k = k || 'pl';
    p.value = '';
    p.click();
  },
  adv: () => {
    adv = !adv;
  },
  rx: k => {
    RO.has(+k) ? RO.delete(+k) : RO.add(+k);
  },
  tab: k => {
    if (BUSY || FILLING) return;
    if (k === 'res' && !last) return;
    tab = k;
    cs = null;
    B5PV = false;
    window.scrollTo(0, 0);
  },
  media: k => {
    fm = k;
  },
  open: k => {
    if (DB[+k]) {
      cs = +k;
      if (innerWidth < 860)
        setTimeout(() => {
          const d = $('.b5dt');
          if (d) d.scrollIntoView({ behavior: 'smooth', block: 'start' });
        }, 60);
    }
  },
  back: () => {
    cs = null;
  },
  plday: k => {
    const d = +k;
    if (BUSY || FILLING || !d) return;
    const n = PFS.filter(e => e.d === d).length;
    PFS = PFS.filter(e => e.d !== d);
    plSync();
    LIT = new Set();
    note = `เอา Playlist วันที่ ${thd(new Date(d))} ออกแล้ว (${n} ไฟล์)`;
  } /* 4.3 */,
  reset: () => {
    if (confirm('ล้าง Playlist ใบเช็ครูป และผลการเติมที่ใส่ไว้ทั้งหมด เพื่อเริ่มวันใหม่?')) {
      DB = [];
      PFS = [];
      PLD = null;
      PLM = {};
      PLX = [];
      PLI = [];
      OP.base = '';
      OP.media = 'ทั้งหมด';
      BASEERR = '';
      C = [];
      last = null;
      TC = [];
      TCS = '';
      TCK = TCL = null;
      PICX = null;
      SHOT = null;
      RO.clear();
      fm = 'ทั้งหมด';
      q = '';
      TQ = '';
      cs = null;
      dirty = 0;
      LIT = new Set();
      note = 'ล้างแล้ว เริ่มใส่ Playlist ของวันใหม่ได้เลย';
    }
  },
  add: () => {
    const s = curS();
    if (!s) return;
    const i = s.rows.findIndex(r => r.off),
      at = i < 0 ? s.rows.length : i;
    s.rows.splice(at, 0, {
      ad: '',
      ty: '',
      len: 15,
      cnt: 1,
      st: 'ขึ้นใหม่',
      s: '',
      e: '',
      note: '',
      off: false,
    });
    touch(s);
    FOCUSNEW = at;
  },
  paste: () => {
    if (curS()) PASTE = true;
  },
  pastecancel: () => {
    PASTE = false;
  },
  pasteok: () => {
    const s = curS(),
      t = ($('#pastebox') || {}).value || '';
    PASTE = false;
    if (!s) return;
    const L = t
      .split(/\r?\n/)
      .map(x => x.trim())
      .filter(Boolean);
    if (!L.length) return;
    const i = s.rows.findIndex(r => r.off);
    s.rows.splice(
      i < 0 ? s.rows.length : i,
      0,
      ...L.map(ad => ({ ad, ty: '', len: 15, cnt: 1, st: '', s: '', e: '', note: '', off: false })),
    );
    touch(s);
    note = `เพิ่มแล้ว ${L.length} เรื่อง`;
  },
  up: k => {
    const s = curS();
    if (s) {
      mv(s.rows, +k, +k - 1);
      touch(s);
      FOCUSSEL = `[data-a="up"][data-k="${Math.max(0, +k - 1)}"]`;
    }
  },
  dn: k => {
    const s = curS();
    if (s) {
      mv(s.rows, +k, +k + 1);
      touch(s);
      FOCUSSEL = `[data-a="dn"][data-k="${Math.min(s.rows.length - 1, +k + 1)}"]`;
    }
  },
  del: k => {
    const s = curS();
    if (s) {
      const r = s.rows.splice(+k, 1)[0];
      touch(s);
      FOCUSSEL = '[data-a="add"]';
      note = `ลบ “${r ? r.ad : ''}” แล้ว`;
    }
  },
  rm: k => {
    if (!FILLING) C.splice(+k, 1);
  },
  gOff: () =>
    g(r => {
      r.off = true;
    }),
  gOn: () =>
    g(r => {
      r.off = false;
    }),
  gDel: () => {
    const H = tlHits();
    if (H.n && confirm(`ลบหนังที่มีคำว่า “${TQ}” ออก ${H.n} แถว ใน ${H.sc} จอ? ลบแล้วย้อนกลับไม่ได้`))
      g(null);
  },
  gRn: () => {
    const v = $('#rn').value.trim();
    if (v) {
      g(r => {
        r.ad = v;
      });
      TQ = v;
    }
  },
  gAdd: () => {
    const m = $('#am').value,
      n = $('#an').value.trim();
    if (!n) {
      note = 'ใส่ชื่อหนังก่อน';
      return;
    }
    let c = 0;
    for (const s of DB)
      if (s.m === m) {
        const i = s.rows.findIndex(r => r.off);
        s.rows.splice(i < 0 ? s.rows.length : i, 0, {
          ad: n,
          ty: $('#at').value,
          len: 15,
          cnt: 1,
          st: $('#as').value,
          s: '',
          e: '',
          note: '',
          off: false,
        });
        touch(s);
        c++;
      }
    note = `เพิ่มแล้ว ${c} จอ`;
  },
  savepj: () => {
    saveBlob('playlist_project.json', JSON.stringify({ v: 2, DB, PLD: PLD ? +PLD : null, PLM }));
    dirty = 0;
    note = 'บันทึกโปรเจกต์แล้ว';
  },
  ckdir: async () => {
    if (!FSA) return;
    let d;
    const t0 = Date.now();
    try {
      d = await showDirectoryPicker({ id: 'ck', mode: 'readwrite' });
    } catch (e) {
      if (e && e.name === 'AbortError') {
        note = `ยังไม่ได้เปิดโฟลเดอร์ — ยังไม่ได้เลือกโฟลเดอร์ หรือ Chrome ไม่ได้ให้แก้ไฟล์ (รายละเอียด: ${pkInfo(e, t0)})`;
        return;
      }
      note = `เปิดโฟลเดอร์ไม่ได้ (${errN(e)})`;
      return;
    }
    const fs = [];
    for await (const [n, x] of d.entries())
      if (x.kind === 'file' && /\.xls[xm]$/i.test(n) && !n.startsWith('~$')) fs.push(await x.getFile());
    if (!fs.length) {
      note = `ไม่พบไฟล์ใบเช็ค (.xlsm / .xlsx) ในโฟลเดอร์ “${d.name}”`;
      return;
    }
    CKDIR = d;
    HDB.set('ck', d).catch(() => {});
    fs.sort((a, b) => a.name.localeCompare(b.name, 'th'));
    await addChecks(fs, `เปิดใบเช็ค ${fs.length} ไฟล์จากโฟลเดอร์ “${d.name}”`);
  },
  cmpscan: async k => {
    const L = PICX;
    if (!L || !FSA) return;
    let d = k === 'again' && L.cmp ? L.cmp.d : null;
    try {
      if (!d && k !== 'pick') {
        const x = await HDB.get('cmp').catch(() => null);
        if (x) d = x;
      }
      let st = null;
      if (d && !(await fsHas(d, 'read'))) {
        st = d;
        d = null;
      }
      if (!d) d = await showDirectoryPicker({ id: 'cmp', mode: 'read', ...fsAt(st) });
    } catch (e) {
      if (e && e.name === 'AbortError') return;
      note = 'เลือกโฟลเดอร์ไม่ได้';
      return;
    }
    HDB.set('cmp', d).catch(() => {});
    note = 'กำลังตรวจโฟลเดอร์เทียบจอ …';
    view();
    const R = await cmpCheck(d, L.W, L.res);
    L.cmp = { d, R };
    MQN = R.err ? 'err' : R.n ? 'warn' : 'find';
    note = R.err
      ? `ไม่พบโฟลเดอร์รอบในโฟลเดอร์ “${d.name}”`
      : R.n
        ? `ตรวจแล้ว ต้องแก้ ${R.n.toLocaleString()} เรื่อง`
        : 'ตรวจแล้ว ถูกต้องทั้งหมด';
  },
  cmpcopy: async () => {
    const R = PICX && PICX.cmp && PICX.cmp.R;
    if (!R || !R.txt) return;
    try {
      await navigator.clipboard.writeText(R.txt);
      note = 'คัดลอกผลตรวจแล้ว วางในแชตหรืออีเมลได้เลย';
    } catch (_) {
      note = 'คัดลอกไม่ได้ ลองอีกครั้ง';
    }
  },
  picscan: async k => {
    const L = picS();
    if (!L || !FSA) return;
    let d = k === 'again' && L.pic ? L.pic.d : null;
    try {
      if (!d && k !== 'pick') {
        const x = await HDB.get('pic').catch(() => null);
        if (x) d = x;
      }
      let st = null;
      if (d && !(await fsHas(d, 'readwrite'))) {
        st = d;
        d = null;
      }
      if (!d) d = await showDirectoryPicker({ id: 'pic', mode: 'readwrite', ...fsAt(st) });
    } catch (e) {
      if (e && e.name === 'AbortError') return;
      note = 'เลือกโฟลเดอร์ไม่ได้';
      return;
    }
    HDB.set('pic', d).catch(() => {});
    PICD = d;
    note = 'กำลังตรวจโฟลเดอร์แยกรูป …';
    view();
    const P = await picPlan(d, L.W, L.res, PICR, picUp());
    L.pic = { d, P, made: k === 'again' && L.pic ? L.pic.made : null };
    note = P.plan.length
      ? P.n
        ? `ตรวจแล้ว จะสร้าง ${P.n.toLocaleString()} โฟลเดอร์`
        : 'โฟลเดอร์แยกรูปครบแล้ว'
      : `ไม่พบโฟลเดอร์จอในโฟลเดอร์ “${d.name}” — เลือกโฟลเดอร์แยกรูปที่มีโฟลเดอร์ Pic @ …`;
  },
  shotscan: async k => {
    if (!TC.length || !FSA) return;
    {
      const m = pkStuck();
      if (m) {
        MQN = 'warn';
        note = m;
        return;
      }
    }
    let d = k === 'again' && SHOT ? SHOT.d : null;
    try {
      if (!d && k !== 'pick') {
        const x = await HDB.get('pic').catch(() => null);
        if (x) d = x;
      }
      let st = null;
      if (d && !(await fsHas(d, 'read'))) {
        st = d;
        d = null;
      }
      if (!d) {
        d = await shotPick(st);
        HDB.set('pic', d).catch(() => {});
      }
    } catch (e) {
      /* 5.5.74: งานนี้อ่านรูปอย่างเดียว — ขอสิทธิ์ดูไฟล์ ไม่ขอสิทธิ์แก้ */
      MQN = 'warn';
      note =
        e && e.name === 'AbortError'
          ? 'ยังไม่ได้เลือกโฟลเดอร์ — ถ้าเลือกแล้ว Chrome ถามว่าให้ดูไฟล์ได้ไหม ต้องกดอนุญาต (ถ้าไม่ขึ้นหน้าต่างเลือกโฟลเดอร์ กดปุ่มอีกครั้ง)'
          : 'เลือกโฟลเดอร์ไม่ได้ (' +
            errN(e) +
            ') — ลองเลือกโฟลเดอร์ข้างใน เช่น Pic @ … แทนตัวไดรฟ์ หรือใช้ “เลือกแบบอัปโหลดโฟลเดอร์”';
      return;
    }
    await shotRun(d);
  },
  /* 5.5.75: ไดรฟ์เครือข่ายบางแห่ง (เช่น \\172.24.100.82) เลือกแล้ว Chrome ไม่ส่งโฟลเดอร์มา → เลือกแบบอัปโหลดโฟลเดอร์ (input webkitdirectory) อ่านในเบราว์เซอร์ ไม่ได้ส่งไปไหน */
  shotup: () => {
    if (!TC.length || BUSY || FILLING) return;
    {
      const m = pkStuck();
      if (m) {
        MQN = 'warn';
        note = m;
        return;
      }
    }
    const inp = document.createElement('input');
    inp.type = 'file';
    inp.multiple = true;
    inp.webkitdirectory = true;
    SHOTUP = true;
    inp.addEventListener(
      'cancel',
      () => {
        SHOTUP = false;
      },
      { once: true },
    ); /* หน้าต่างปิดแล้ว Chrome ยังนับไฟล์อยู่ → บอกให้รอ */
    const onF = () => {
      setTimeout(() => {
        if (SHOTUP) {
          MQN = 'find';
          note =
            'Chrome กำลังนับไฟล์ในโฟลเดอร์ที่เลือก … โฟลเดอร์ใหญ่บนไดรฟ์เครือข่ายอาจหลายนาที แล้ว Chrome จะถามให้กด “อัปโหลด” • ถ้าค้างนาน กด F5 แล้วเลือกโฟลเดอร์ที่เล็กลง (เช่น โฟลเดอร์รอบ)';
          view();
        }
      }, 1200);
    };
    addEventListener('focus', onF, { once: true });
    inp.addEventListener(
      'change',
      async () => {
        SHOTUP = false;
        const fs = [...(inp.files || [])];
        if (!fs.length) {
          MQN = 'warn';
          note = 'ยังไม่ได้เลือกโฟลเดอร์';
          view();
          return;
        }
        const d = vDir(fs);
        if (!d) {
          MQN = 'warn';
          note = 'โฟลเดอร์ที่เลือกไม่มีไฟล์รูป';
          view();
          return;
        }
        await shotRun(d);
        view();
      },
      { once: true },
    );
    inp.click();
    say(
      'เลือกโฟลเดอร์ แล้วกด “อัปโหลด” ตอน Chrome ถาม — ระบบอ่านรูปในเครื่องนี้ ไม่ได้ส่งไฟล์ไปไหน • โฟลเดอร์ใหญ่ Chrome จะนับไฟล์สักพัก',
    );
  },
  shotapply: async () => {
    const FL = shotFill();
    if (!FL.length && !(SHOT && SHOT.R && SHOT.R.sty && SHOT.R.sty.length)) return;
    note = 'กำลังใส่วันที่ถ่าย …';
    view();
    const RR = { ...SHOT.R, fill: FL };
    const out = await shotApply(RR, TC),
      by = new Map(out.map(x => [x.name, x]));
    const orig = new Map(TC.filter(f => by.has(f.name)).map(f => [f.name, f.buf])),
      upd = A =>
        A.map(f => {
          const x = by.get(f.name);
          return x
            ? { ...f, buf: x.blob.buffer.slice(x.blob.byteOffset, x.blob.byteOffset + x.blob.byteLength) }
            : f;
        });
    TC =
      upd(
        TC,
      ); /* 3.13: ชุดที่มาจากขั้นที่ 3 → ใบในขั้นที่ 3 เป็นฉบับที่ใส่แล้วด้วย (เหมือนเดิม) • ชุดที่เพิ่งเติม → ผลในขั้นที่ 4 (ไฟล์และ zip) เป็นฉบับที่ใส่แล้วด้วย */
    if (TCS === 'c') {
      C = upd(C);
      TCK = sigOf(C);
    } else if (TCS === 'last' && last && TCK === last) {
      for (const r of last.res) {
        const x = by.get(r.name);
        if (x && r.blob) r.blob = x.blob;
      }
      const z = new JSZip();
      for (const r of last.res) if (r.blob) z.file(r.name, r.blob, { createFolders: false });
      z.file('รายงาน.txt', last.txt || '');
      last.zip = await z.generateAsync({ type: 'blob' });
    }
    SHOT.done = {
      files: out,
      n: out.reduce((t, x) => t + x.n, 0),
      ns: out.reduce((t, x) => t + (x.ns || 0), 0),
      saved: false,
      txt: shotTxt(RR),
      orig,
      sv: null,
    };
    SHOT.sig = ckSig();
    if (PICX)
      PICX.sig =
        ckSig(); /* วันที่ถ่ายไม่เปลี่ยนรายชื่อหนังในใบเช็ค → ใช้ผลที่อ่านไว้ต่อ (แผนสร้างโฟลเดอร์ / ผลตรวจเทียบจอยังอยู่) */
    MQN = 'photo';
    note =
      SHOT.done.n || !SHOT.done.ns
        ? `ใส่วันที่ถ่ายแล้ว ${SHOT.done.n.toLocaleString()} ช่อง`
        : `แก้สีช่องวันที่ถ่ายแล้ว ${SHOT.done.ns.toLocaleString()} ช่อง`;
  },
  clrset: k => {
    if (!CLRS[k]) return;
    CLR.P = { ...CLRS[k] };
    delete CLR.P.t;
    CLR.k = k;
  },
  clrapply: async () => {
    const P = CLR.P;
    if (!TC.length || !P || clrBad(P).length) return;
    note = 'กำลังเปลี่ยนสีใบเช็ค …';
    view();
    const out = [];
    for (const f of TC) {
      try {
        const r = await clrWb(f.buf, P);
        out.push({ name: f.name, blob: r.buf, n: r.n, from: r.from });
      } catch (e) {
        MQN = 'err';
        note = `เปลี่ยนสีไฟล์ ${f.name} ไม่ได้ (${errN(e)}) — ยังไม่ได้เปลี่ยนไฟล์ใด`;
        return;
      }
    }
    const by = new Map(out.map(x => [x.name, x])),
      orig = new Map(TC.map(f => [f.name, f.buf])),
      upd = A =>
        A.map(f => {
          const x = by.get(f.name);
          return x
            ? { ...f, buf: x.blob.buffer.slice(x.blob.byteOffset, x.blob.byteOffset + x.blob.byteLength) }
            : f;
        });
    TC = upd(TC);
    if (TCS === 'c') {
      C = upd(C);
      TCK = sigOf(C);
    } else if (TCS === 'last' && last && TCK === last) {
      for (const r of last.res) {
        const x = by.get(r.name);
        if (x && r.blob) r.blob = x.blob;
      }
      const z = new JSZip();
      for (const r of last.res) if (r.blob) z.file(r.name, r.blob, { createFolders: false });
      z.file('รายงาน.txt', last.txt || '');
      last.zip = await z.generateAsync({ type: 'blob' });
    }
    if (PICX) PICX.sig = ckSig(); /* สีไม่เปลี่ยนรายชื่อหนัง → ผลที่อ่านไว้ใช้ต่อได้ */
    CLR.done = { files: out, P: { ...P }, saved: false, orig, sv: null };
    CLR.sig = ckSig();
    CLR.cur = null;
    await clrScan();
    MQN = 'done';
    note = `เปลี่ยนสีแล้ว ${out.length} ไฟล์ — ยังไม่ได้บันทึก`;
  },
  clrdl: async () => {
    const D = CLR.done;
    if (!D) return;
    const z = new JSZip();
    for (const x of D.files) z.file(x.name, x.blob, { createFolders: false });
    z.file('รายงานเปลี่ยนสี.txt', clrTxt(D));
    saveBlob(
      'ใบเช็ครูป_เปลี่ยนสี.zip',
      await z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }),
    );
  },
  clrsave: async k => {
    const D = CLR.done;
    if (!D) return;
    if (!FSA) {
      MQN = 'warn';
      note = NOFSA;
      return;
    }
    let d = k === 'pick' ? null : CKDIR;
    const t0 = Date.now();
    let st = null;
    try {
      if (d && !(await fsHas(d, 'readwrite'))) {
        st = d;
        d = null;
      }
      if (svX()) return;
      if (!d) {
        svSt('pick');
        d = await showDirectoryPicker({ id: 'ck', mode: 'readwrite', startIn: 'desktop', ...fsAt(st) });
      }
    } catch (e) {
      if (svX()) return;
      if (e && e.name === 'AbortError') {
        MQN = 'warn';
        note =
          'ยังไม่ได้บันทึก — ยังไม่ได้เลือกโฟลเดอร์ หรือ Chrome ไม่ได้ให้แก้ไฟล์ • ใช้ปุ่มดาวน์โหลด .zip แทนได้';
        return;
      }
      MQN = 'err';
      note = svPick(e);
      return;
    }
    if (svX()) return;
    svSt('xl');
    if (
      !(await xlAsk(
        d,
        D.files.map(x => x.name),
      ))
    ) {
      note = 'ยังไม่ได้บันทึก — ปิดไฟล์ใน Excel ก่อน แล้วกดบันทึกอีกครั้ง';
      return;
    }
    const has = async (dir, n) => {
        try {
          return await (await dir.getFileHandle(n)).getFile();
        } catch (_) {
          return null;
        }
      },
      same = async (f, b) => {
        if (!f || !b || f.size !== b.byteLength) return false;
        const u = new Uint8Array(await f.arrayBuffer()),
          v = new Uint8Array(b);
        for (let i = 0; i < u.length; i++) if (u[i] !== v[i]) return false;
        return true;
      };
    const dif = [];
    for (const x of D.files) {
      try {
        const old = await has(d, x.name);
        if (
          old &&
          !(await same(old, D.orig && D.orig.get(x.name))) &&
          !(await same(old, x.blob.buffer.slice(x.blob.byteOffset, x.blob.byteOffset + x.blob.byteLength)))
        )
          dif.push(x.name);
      } catch (e) {
        MQN = 'err';
        note = `อ่านไฟล์ ${x.name} ในโฟลเดอร์ “${d.name}” ไม่ได้ (${errN(e)}) — ถ้าไฟล์เปิดอยู่ใน Excel ให้ปิดก่อน แล้วกดบันทึกอีกครั้ง (ยังไม่ได้บันทึก)`;
        return;
      }
    }
    if (
      dif.length &&
      !confirm(
        `ไฟล์ในโฟลเดอร์ “${d.name}” ไม่ใช่ฉบับเดียวกับที่เปลี่ยนสี (อาจถูกแก้ทีหลัง หรือเป็นคนละไฟล์):\n${dif.join('\n')}\n\nบันทึกทับไหม? ไฟล์เดิมจะเก็บไว้ในโฟลเดอร์ สำรองก่อนเปลี่ยนสี`,
      )
    ) {
      note =
        'ยังไม่ได้บันทึก — ถ้าจะเปลี่ยนสีไฟล์ในโฟลเดอร์นั้น กด “เปิดใบเช็คทั้งโฟลเดอร์” เลือกโฟลเดอร์นั้น แล้วเปลี่ยนสีอีกครั้ง';
      return;
    }
    CKDIR = d;
    HDB.set('ck', d).catch(() => {});
    const day = isoD(new Date(Date.now() + 7 * 36e5));
    let bk;
    try {
      bk = await (
        await d.getDirectoryHandle('สำรองก่อนเปลี่ยนสี', { create: true })
      ).getDirectoryHandle(day, { create: true });
    } catch (e) {
      MQN = 'err';
      note = `สร้างโฟลเดอร์สำรองในโฟลเดอร์ “${d.name}” ไม่ได้ (${errN(e)}) — ยังไม่ได้บันทึก${SVWHY[e && e.name] ? ' • ' + SVWHY[e.name] : ''}`;
      return;
    }
    const bad = [],
      W = [];
    let neu = 0,
      si = 0;
    for (const x of D.files) {
      if (svX()) break;
      svSt('write', ++si, D.files.length, x.name);
      try {
        const old = await has(d, x.name);
        if (!old) neu++;
        if (old && !(await has(bk, x.name))) {
          const w = await (await bk.getFileHandle(x.name, { create: true })).createWritable();
          await w.write(await old.arrayBuffer());
          await w.close();
        }
        const w = await (await d.getFileHandle(x.name, { create: true })).createWritable();
        await w.write(x.blob);
        await w.close();
      } catch (e) {
        bad.push(x.name);
        W.push([x.name, errN(e)]);
      }
    }
    try {
      const w = await (await bk.getFileHandle('รายงานเปลี่ยนสี.txt', { create: true })).createWritable();
      await w.write(clrTxt(D));
      await w.close();
    } catch (_) {}
    if (bad.length) {
      MQN = 'err';
      note = `บันทึกไม่ได้ ${bad.length} ไฟล์${xlWhy(W)} — ${svWhy(W)}`;
      return;
    }
    D.saved = true;
    D.sv = { dir: d.name, ok: D.files.length, neu, day };
    MQN = 'done';
    note = `บันทึกลงโฟลเดอร์ “${d.name}” แล้ว ${D.files.length} ไฟล์`;
  },
  shotdl: async () => {
    const D = SHOT && SHOT.done;
    if (!D) return;
    const z = new JSZip();
    for (const x of D.files) z.file(x.name, x.blob, { createFolders: false });
    z.file('รายงานวันที่ถ่าย.txt', D.txt);
    saveBlob(
      'ใบเช็ครูป_ใส่วันที่ถ่าย.zip',
      await z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }),
    );
  },
  shotsave: async k => {
    const D = SHOT && SHOT.done;
    if (!D) return;
    if (!FSA) {
      MQN = 'warn';
      note = NOFSA;
      return;
    }
    let d = k === 'two' ? D.pk && D.pk.d : k === 'pick' ? null : CKDIR;
    const t0 = Date.now();
    let st = null;
    try {
      if (d && !(await fsHas(d, 'readwrite'))) {
        st = d;
        d = null;
      }
      if (svX()) return;
      if (!d) {
        svSt('pick');
        d = await showDirectoryPicker({ id: 'ck', mode: 'readwrite', startIn: 'desktop', ...fsAt(st) });
      }
    } catch (e) {
      if (svX()) return;
      if (e && e.name === 'AbortError') {
        D.pkf = pkInfo(e, t0);
        MQN = 'warn';
        note =
          'ยังไม่ได้บันทึก — ยังไม่ได้เลือกโฟลเดอร์ หรือ Chrome ไม่ได้ให้แก้ไฟล์ • ลองวิธี 2 ขั้นในกล่องด้านบน หรือดาวน์โหลด .zip';
        return;
      }
      MQN = 'err';
      note = svPick(e);
      return;
    }
    if (svX()) return;
    svSt('xl');
    if (
      !(await xlAsk(
        d,
        D.files.map(x => x.name),
      ))
    ) {
      note = 'ยังไม่ได้บันทึก — ปิดไฟล์ใน Excel ก่อน แล้วกดบันทึกอีกครั้ง';
      return;
    } /* 5.5.53 */
    const has0 = async (dir, n) => {
        try {
          return await (await dir.getFileHandle(n)).getFile();
        } catch (_) {
          return null;
        }
      },
      same = async (f, b) => {
        if (!f || !b || f.size !== b.byteLength) return false;
        const u = new Uint8Array(await f.arrayBuffer()),
          v = new Uint8Array(b);
        for (let i = 0; i < u.length; i++) if (u[i] !== v[i]) return false;
        return true;
      };
    const dif = [];
    for (const x of D.files) {
      try {
        const old = await has0(d, x.name);
        if (
          old &&
          !(await same(old, D.orig && D.orig.get(x.name))) &&
          !(await same(old, x.blob.buffer.slice(x.blob.byteOffset, x.blob.byteOffset + x.blob.byteLength)))
        )
          dif.push(x.name);
      } catch (e) {
        MQN = 'err';
        note = `อ่านไฟล์ ${x.name} ในโฟลเดอร์ “${d.name}” ไม่ได้ (${errN(e)}) — ถ้าไฟล์เปิดอยู่ใน Excel ให้ปิดก่อน แล้วกดบันทึกอีกครั้ง (ยังไม่ได้บันทึก)`;
        return;
      }
    }
    if (
      dif.length &&
      !confirm(
        `ไฟล์ในโฟลเดอร์ “${d.name}” ไม่ใช่ฉบับเดียวกับที่ใส่วันที่ถ่าย (อาจถูกแก้ทีหลัง หรือเป็นคนละไฟล์):\n${dif.join('\n')}\n\nบันทึกทับไหม? ไฟล์เดิมจะเก็บไว้ในโฟลเดอร์ สำรองก่อนใส่วันที่ถ่าย`,
      )
    ) {
      note =
        'ยังไม่ได้บันทึก — ถ้าจะใส่วันที่ลงไฟล์ในโฟลเดอร์นั้น กด “เปิดใบเช็คทั้งโฟลเดอร์” เลือกโฟลเดอร์นั้น แล้วตรวจและใส่อีกครั้ง';
      return;
    }
    CKDIR = d;
    HDB.set('ck', d).catch(() => {});
    const day = isoD(new Date(Date.now() + 7 * 36e5));
    let bk;
    try {
      bk = await (
        await d.getDirectoryHandle('สำรองก่อนใส่วันที่ถ่าย', { create: true })
      ).getDirectoryHandle(day, { create: true });
    } catch (e) {
      MQN = 'err';
      note = `สร้างโฟลเดอร์สำรองในโฟลเดอร์ “${d.name}” ไม่ได้ (${errN(e)}) — ยังไม่ได้บันทึก${SVWHY[e && e.name] ? ' • ' + SVWHY[e.name] : ''}`;
      return;
    }
    const has = has0;
    const bad = [],
      W = [];
    let neu = 0,
      si = 0;
    for (const x of D.files) {
      if (svX()) break;
      svSt('write', ++si, D.files.length, x.name);
      try {
        const old = await has(d, x.name);
        if (!old) neu++;
        if (old && !(await has(bk, x.name))) {
          const w = await (await bk.getFileHandle(x.name, { create: true })).createWritable();
          await w.write(await old.arrayBuffer());
          await w.close();
        }
        const w = await (await d.getFileHandle(x.name, { create: true })).createWritable();
        await w.write(x.blob);
        await w.close();
      } catch (e) {
        bad.push(x.name);
        W.push([x.name, errN(e)]);
      }
    }
    try {
      const w = await (await bk.getFileHandle('รายงานวันที่ถ่าย.txt', { create: true })).createWritable();
      await w.write(D.txt);
      await w.close();
    } catch (_) {}
    if (bad.length) {
      MQN = 'err';
      note = `บันทึกไม่ได้ ${bad.length} ไฟล์${xlWhy(W)} — ${svWhy(W)}`;
      return;
    }
    D.saved = true;
    D.pkf = D.pk = null;
    D.sv = { dir: d.name, ok: D.files.length, neu, day };
    MQN = 'done';
    note = `บันทึกลงโฟลเดอร์ “${d.name}” แล้ว ${D.files.length} ไฟล์`;
  },
  /* 5.5.62: บันทึกแบบ 2 ขั้น — 1 เลือกโฟลเดอร์ (อ่าน) 2 กดอีกครั้งเพื่อขอสิทธิ์แก้ไฟล์ แยกให้เห็นว่าติดขั้นไหน */
  shotpk1: async () => {
    const D = SHOT && SHOT.done;
    if (!D || D.saved || !FSA) return;
    const t0 = Date.now();
    let d;
    try {
      d = await showDirectoryPicker({ id: 'ck', mode: 'read', startIn: 'desktop' });
    } catch (e) {
      D.pk = null;
      D.pkf = 'ขั้น 1: ' + pkInfo(e, t0);
      MQN = 'warn';
      note =
        e && e.name === 'AbortError'
          ? 'ขั้น 1 ยังไม่สำเร็จ — ยังไม่ได้เลือกโฟลเดอร์ หรือ Chrome ไม่ได้ให้ดูไฟล์'
          : `ขั้น 1 เลือกโฟลเดอร์ไม่ได้ (${errN(e)})`;
      return;
    }
    D.pk = { d };
    D.pkf = D.pkf && D.pkf.startsWith('ขั้น') ? null : D.pkf;
    MQN = 'find';
    note = `ขั้น 1 เสร็จ — ได้โฟลเดอร์ “${d.name}” แล้ว กดปุ่ม 2 อนุญาตให้บันทึก`;
  },
  shotpk2: async () => {
    const D = SHOT && SHOT.done,
      d = D && D.pk && D.pk.d;
    if (!d || D.saved) return;
    const t0 = Date.now();
    let r;
    try {
      r = await d.requestPermission({ mode: 'readwrite' });
    } catch (e) {
      D.pkf = 'ขั้น 2: ' + pkInfo(e, t0);
      MQN = 'warn';
      note = `ขั้น 2 ขอสิทธิ์แก้ไฟล์ไม่ได้ (${errN(e)}) — ยังไม่ได้บันทึก`;
      return;
    }
    if (r !== 'granted') {
      D.pkf = 'ขั้น 2: ' + pkInfo('ผลการขอสิทธิ์ = ' + r, t0);
      MQN = 'warn';
      note = `ขั้น 2 Chrome ไม่อนุญาตให้แก้ไฟล์ในโฟลเดอร์ “${d.name}” — ยังไม่ได้บันทึก ใช้ปุ่มดาวน์โหลด .zip แทนได้`;
      return;
    }
    await ACT.shotsave('two');
  },
  picck: async () => {
    if (!TC.length) return;
    await tcRead();
  },
  blkmake: async () => {
    if (!TC.length || BUSY || FILLING) return;
    const res = [],
      SC = [];
    let i = 0;
    for (const f0 of TC) {
      i++;
      note = `กำลังทำใบเปล่า ${i} / ${TC.length} — ${f0.name}`;
      view();
      await new Promise(r => setTimeout(r, 30));
      let sc = null;
      try {
        sc = await shutCut(f0);
      } catch (_) {
        sc = null;
      }
      const f = sc ? sc.f : f0;
      SC.push(sc); /* 5.5.71: จอปิดถาวร ไม่ใส่ในใบเดือนใหม่ */
      let x;
      try {
        x = await blankWb(f);
      } catch (e) {
        x = { rep: [['ทั้งไฟล์', 'ทำไม่ได้ (ไฟล์เสีย หรือไม่ใช่ใบเช็ครูป)']], n: 0, mx: 0, blob: null };
      }
      if (sc) {
        for (const d of sc.go)
          (x.rep = x.rep || []).push([
            d.sn,
            `${d.code} — จอปิดถาวร (จดไว้ในเครื่องนี้) เอาออกแล้ว ไม่ใส่ในใบเดือนใหม่`,
          ]);
        for (const d of sc.no)
          (x.rep = x.rep || []).push([
            d.sn,
            `${d.code} — จอปิดถาวร แต่เอาออกไม่ได้ (${d.why}) เอาออกเองในใบเช็ค`,
          ]);
      }
      res.push({ name: f.name, ...x });
    }
    const mx = Math.max(0, ...res.map(r => r.mx || 0)),
      D = mx ? s2d(mx) : null,
      tg = D
        ? D.getUTCDate() <= 5
          ? D
          : new Date(Date.UTC(D.getUTCFullYear(), D.getUTCMonth() + 1, 1))
        : null;
    const d1g = tg
      ? Math.round(Date.UTC(tg.getUTCFullYear(), tg.getUTCMonth(), 1) / 864e5) + 25569
      : 0; /* 5.5.2 */
    for (let j = 0; j < res.length; j++)
      if (res[j].blob && d1g && res[j].d1 !== d1g) {
        try {
          const x = await blankWb(SC[j] ? SC[j].f : TC[j], d1g);
          if (x.blob)
            res[j] = {
              name: TC[j].name,
              ...x,
              rep: [...(x.rep || []), ...(res[j].rep || []).filter(z => /จอปิดถาวร/.test(z[1]))],
            };
        } catch (_) {}
      }
    for (const r of res)
      if (r.blob) {
        try {
          const P3 = await wbPost(r.blob, {});
          if (P3.fix) {
            r.blob = new Uint8Array(P3.buf);
            r.rep.push([
              'ชีต Analysis',
              `แก้สูตรคะแนน (Score) ที่เป็น #REF! / ชี้ผิดช่อง ${P3.fix} แถว: ${(P3.fixes || []).map(z => z.code).join(', ')}`,
            ]);
          }
        } catch (_) {}
      } /* 5.5.11 */
    BLK = {
      sig: ckSig(),
      res,
      ok: res.filter(r => r.blob).length,
      mx,
      d1: d1g,
      mon: tg ? TH[tg.getUTCMonth()] + ' ' + (tg.getUTCFullYear() + 543) : '',
      sv: null,
    };
    TOOLV = 'blank';
    MQN = BLK.ok ? 'done' : 'warn';
    note = BLK.ok
      ? `ทำใบเปล่าแล้ว ${BLK.ok} ไฟล์ — ดาวน์โหลด หรือบันทึกลงโฟลเดอร์ใหม่`
      : 'ทำใบเปล่าไม่ได้ — ดูรายละเอียดด้านล่าง';
  },
  shutmk: k => {
    if (!k || !shutOk(k)) return;
    if (shutHas(k)) {
      shutSet(k, false);
      MQN = 'done';
      note = `ยกเลิกจอปิดถาวร ${k} แล้ว — เติมครั้งต่อไประบบไม่เอาจอนี้ออก (ถ้าบันทึกใบที่เอาจอออกไปแล้ว ไฟล์เดิมอยู่ในโฟลเดอร์สำรองก่อนเติม)`;
      return;
    }
    if (
      !confirm(
        `จอ ${k} ปิดถาวรแล้วใช่ไหม?\n\nเติมใบเช็คครั้งต่อไป ระบบจะเอาจอนี้ออกจากใบเช็คทั้งช่อง (รวมหนังที่ถ่ายแล้ว) และไม่ใส่ในใบเปล่าเดือนใหม่\nระบบจำไว้ในเครื่องนี้ — ยกเลิกได้ที่ปุ่มเดิม`,
      )
    )
      return;
    shutSet(k, true);
    MQN = 'done';
    note = `จด ${k} เป็นจอปิดถาวรแล้ว — กด “กลับไปเติมใหม่” แล้วเติมอีกครั้ง ระบบจะเอาจอนี้ออกจากใบเช็ค`;
  },
  ckx: k => {
    CKX.has(k) ? CKX.delete(k) : CKX.add(k);
  },
  hlp: () => {
    HLP = !HLP;
    store.set('ps_hlp', HLP ? '1' : '0');
  },
  blkadd: async () => {
    const B = BLK;
    if (!B || !B.plan || BUSY || FILLING) return;
    const fs = blkFiles(B),
      done = await sdbApply(fs, B.plan);
    for (const d of done) {
      const r = B.res.find(z => z.name === d.name),
        f = fs.find(z => z.name === d.name);
      if (r && d.ok.length) {
        r.blob = new Uint8Array(f.buf);
        r.nd = f.nd;
        r.rep.push(['เพิ่มจอ', d.ok.map(a => a.code + ' (ชีต ' + a.sheet + ')').join(', ')]);
      }
      if (r) for (const z of d.bad) r.rep.push(['เพิ่มจอ', z[1]]);
    }
    B.added = [...(B.added || []), ...done];
    B.plan = null;
    B.mplan = null;
    B.sv = null;
    const n = done.reduce((t, d) => t + d.ok.length, 0);
    MQN = n ? 'done' : 'warn';
    note = n
      ? `เพิ่มจอในใบเปล่าแล้ว ${n} จอ — กดบันทึกลงโฟลเดอร์ใหม่`
      : 'เพิ่มจอไม่ได้ — ดูรายละเอียดในกล่อง';
  },
  blkmove: async () => {
    const B = BLK;
    if (!B || !B.ok || BUSY || FILLING || !sdb()) return;
    const fs = blkFiles(B),
      P = sdbMovePlan(fs, (B.moved && B.moved.no) || []);
    if (!P.mv.length) return; /* 5.4 */
    note = 'กำลังย้ายจอ …';
    view();
    await new Promise(r => setTimeout(r, 30));
    const R = await sdbMoveApply(fs, P.mv);
    if (R.err) {
      MQN = 'err';
      note = `ย้ายจอไม่ได้ (${R.err}) — ใบเปล่ายังเหมือนเดิม`;
      return;
    }
    for (const n of R.names) {
      const r = B.res.find(z => z.name === n),
        f = fs.find(z => z.name === n);
      if (r && f) {
        r.blob = new Uint8Array(f.buf);
        r.nd = f.nd;
      }
    }
    for (const m of R.go) {
      const a = B.res.find(z => z.name === m.from),
        b = !m.out && B.res.find(z => z.name === m.to);
      if (a)
        a.rep.push([
          'ย้ายจอ',
          m.out ? `${m.code} เอาออก (ฐานข้อมูลบอกว่าเป็นของ${m.who})` : `${m.code} ย้ายไปใบ ${m.to}`,
        ]);
      if (b) b.rep.push(['ย้ายจอ', `${m.code} รับมาจากใบ ${m.from} (ต่อท้ายชีต ${m.tsn})`]);
    }
    for (const m of R.no) {
      const a = B.res.find(z => z.name === m.from);
      if (a) a.rep.push(['ย้ายจอ', `${m.code} ย้ายไม่ได้: ${m.why}`]);
    }
    for (const p of R.post || [])
      for (const e of p.ex || []) {
        const a = B.res.find(z => z.name === p.name);
        if (a)
          a.rep.push(['เพิ่มจอ', `${e.code} เพิ่มต่อท้ายชีต ${e.sheet} (ฐานข้อมูลบอกว่าเป็นจอของคนนี้)`]);
      } /* 5.5.4 */
    B.moved = R;
    B.mplan = null;
    B.plan = null;
    B.sv = null;
    MQN = R.go.length ? 'done' : 'warn';
    note = R.go.length
      ? `ย้ายจอในใบเปล่าแล้ว ${R.go.length} จอ — กดบันทึกลงโฟลเดอร์ใหม่`
      : 'ย้ายจอไม่ได้ — ดูรายละเอียดในกล่อง';
  },
  blkdl: async () => {
    const B = BLK;
    if (!B || !B.ok) return;
    const z = new JSZip();
    for (const r of B.res) if (r.blob) z.file(r.name, r.blob, { createFolders: false });
    z.file('รายงานใบเปล่า.txt', blkTxt(B));
    saveBlob(
      `ใบเปล่า_${(B.mon || 'เดือนใหม่').replace(/\s+/g, '_')}.zip`,
      await z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }),
    );
  },
  blksave: async () => {
    const B = BLK;
    if (!B || !B.ok) return;
    if (!FSA) {
      MQN = 'warn';
      note = NOFSA;
      return;
    }
    let d;
    try {
      svSt('pick');
      d = await showDirectoryPicker({ id: 'blank', mode: 'readwrite', startIn: 'desktop' });
    } catch (e) {
      if (svX()) return;
      if (e && e.name === 'AbortError') {
        MQN = 'warn';
        note =
          'ยังไม่ได้บันทึก — ยังไม่ได้เลือกโฟลเดอร์ หรือ Chrome ไม่ได้ให้แก้ไฟล์ • ใช้ปุ่มดาวน์โหลดแทนได้';
      } else {
        MQN = 'err';
        note = svPick(e);
      }
      return;
    }
    if (svX()) return;
    let same = false;
    try {
      same = !!(CKDIR && d.isSameEntry && (await d.isSameEntry(CKDIR)));
    } catch (_) {}
    if (same) {
      MQN = 'warn';
      note = `โฟลเดอร์ “${d.name}” คือโฟลเดอร์ใบเช็คเดิม — สร้างโฟลเดอร์ใหม่ของเดือนใหม่ (เช่น 11 NOV 26) แล้วเลือกโฟลเดอร์นั้น`;
      return;
    }
    const ex = [];
    for (const r of B.res)
      if (r.blob) {
        try {
          await d.getFileHandle(r.name);
          ex.push(r.name);
        } catch (_) {}
      }
    if (
      ex.length &&
      !confirm(
        `โฟลเดอร์ “${d.name}” มีไฟล์ชื่อเดียวกันอยู่แล้ว ${ex.length} ไฟล์:\n${ex.join('\n')}\n\nเขียนทับด้วยใบเปล่าไหม? ไฟล์เดิมจะเก็บไว้ในโฟลเดอร์ สำรองก่อนทำใบเปล่า`,
      )
    ) {
      note = 'ยังไม่ได้บันทึก — เลือกโฟลเดอร์ว่างของเดือนใหม่';
      return;
    }
    let bk = null;
    const bad = [];
    try {
      if (ex.length)
        bk = await (
          await d.getDirectoryHandle('สำรองก่อนทำใบเปล่า', { create: true })
        ).getDirectoryHandle(isoD(new Date(Date.now() + 7 * 36e5)), { create: true });
    } catch (_) {
      MQN = 'err';
      note = 'สร้างโฟลเดอร์สำรองไม่ได้ ยังไม่ได้บันทึก';
      return;
    }
    let si = 0;
    const sn = B.res.filter(r => r.blob).length;
    for (const r of B.res) {
      if (!r.blob) continue;
      if (svX()) break;
      svSt('write', ++si, sn, r.name);
      try {
        if (bk && ex.includes(r.name)) {
          const old = await (await d.getFileHandle(r.name)).getFile(),
            w0 = await (await bk.getFileHandle(r.name, { create: true })).createWritable();
          await w0.write(await old.arrayBuffer());
          await w0.close();
        }
        const w = await (await d.getFileHandle(r.name, { create: true })).createWritable();
        await w.write(r.blob);
        await w.close();
      } catch (e) {
        bad.push([r.name, errN(e)]);
      }
    }
    if (bad.length) {
      MQN = 'err';
      note = `บันทึกไม่ได้ ${bad.length} ไฟล์${xlWhy(bad)} — ${svWhy(bad)}`;
      return;
    }
    B.sv = { dir: d.name, ok: B.ok, ow: ex.length };
    MQN = 'party';
    note = `บันทึกใบเปล่า ${B.ok} ไฟล์ลงโฟลเดอร์ “${d.name}” แล้ว`;
  },
  sdbrun: async () => {
    SDQ = null;
    await sdbRun();
  },
  sdbx: k => {
    const p = String(k).split('|'),
      v = p[0] === '1',
      kind = p[1],
      key = p.slice(2).join('|');
    if (kind === 'u') {
      if (v) SDX.rm.add(key);
      else SDX.rm.delete(key);
    } else {
      if (v) SDX.no.delete(key);
      else SDX.no.add(key);
    }
  } /* 5.5.8: เลือกเพิ่ม / ย้าย / เอาออก ทีละจอ */,
  sdbadd: async () => {
    if (!sdb() || !TC.length || BUSY || FILLING) return;
    const P0 = sdaPrev(),
      O = sdbOps(),
      fs = O.fs,
      P = O.P2;
    if (!P.some(x => x.adds.length)) return;
    const done = await sdbApply(fs, P),
      names = [];
    for (const d of done) {
      const f = TC.find(z => z.name === d.name),
        g = fs.find(z => z.name === d.name);
      if (f && d.ok.length) {
        f.buf = g.buf;
        f.nd = g.nd;
        names.push(f.name);
      }
    }
    const pv = PICX;
    if (pv) pv.sig = ckSig();
    SDA = { done, names, ...sdaJoin(P0, 'add', names), sv: null, sig: ckSig() };
    SDQ = null;
    await sdbRun();
    const n = done.reduce((t, d) => t + d.ok.length, 0);
    MQN = n ? 'done' : 'warn';
    note = n ? `เพิ่มจอแล้ว ${n} จอ — บันทึก หรือดาวน์โหลด` : 'เพิ่มจอไม่ได้ — ดูรายละเอียดในกล่อง';
  },
  sdbnew: async k => {
    if (!sdb() || !TC.length || BUSY || FILLING || !k) return;
    const P0 = sdaPrev(),
      PX = PICX && PICX.sig === ckSig() ? PICX : null,
      bl = TC.filter(f => !PX || !PX.res.some(r => r.name === f.name && !r.blank)).map(
        f => f.name,
      ); /* 5.5.28 */
    note = 'กำลังสร้างใบเปล่าให้' + k + ' …';
    view();
    await new Promise(r => setTimeout(r, 30));
    for (const f of TC)
      if (!f.nd) {
        try {
          f.nd = sheetNeeds(f.buf, f.name);
        } catch (_) {
          f.nd = { S: [] };
        }
      }
    let R = null;
    try {
      R = await sdbNewFile(
        k,
        TC.map(f => ({ name: f.name, buf: f.buf, nd: f.nd })),
        bl,
      );
    } catch (e) {
      R = { err: String((e && e.message) || e) };
    }
    if (!R || R.err) {
      MQN = 'err';
      note = 'สร้างใบเปล่าไม่ได้ — ' + ((R && R.err) || '');
      return;
    }
    for (const n of R.names) {
      const g = R.fs.find(z => z.name === n),
        f = TC.find(z => z.name === n);
      if (!g) continue;
      if (f) {
        f.buf = g.buf;
        f.nd = g.nd;
      } else TC.push({ name: g.name, buf: g.buf, nd: g.nd });
    }
    const pv = PICX;
    if (pv) pv.sig = ckSig();
    SDA = {
      kind: 'move',
      newf: { name: R.nf.name, from: R.from, n: R.n, want: R.want, bad: R.bad },
      go: R.go,
      no: R.no,
      names: R.names,
      post: R.post,
      ...sdaJoin(P0, 'move', R.names),
      sv: null,
      sig: ckSig(),
    };
    SDQ = null;
    await sdbRun();
    MQN = 'done';
    note = `สร้าง ${R.nf.name} แล้ว (${R.n} จอ) — บันทึก หรือดาวน์โหลด`;
  },
  sdbmove: async () => {
    if (!sdb() || !TC.length || BUSY || FILLING) return;
    const P0 = sdaPrev(),
      O = sdbOps(),
      fs = O.fs;
    if (!O.mv.length) return; /* 5.4 • 5.5.8: ตามที่เลือก */
    note = 'กำลังย้ายจอ …';
    view();
    await new Promise(r => setTimeout(r, 30));
    const R = await sdbMoveApply(fs, O.mv, k => !SDX.no.has(k));
    if (R.err) {
      MQN = 'err';
      note = `ย้ายจอไม่ได้ (${R.err}) — ยังไม่ได้แก้ใบเช็คใบไหนเลย`;
      return;
    }
    for (const n of R.names) {
      const f = TC.find(z => z.name === n),
        g = fs.find(z => z.name === n);
      if (f && g) {
        f.buf = g.buf;
        f.nd = g.nd;
      }
    }
    const pv = PICX;
    if (pv) pv.sig = ckSig();
    SDA = {
      kind: 'move',
      go: R.go,
      no: R.no,
      names: R.names,
      post: R.post,
      ...sdaJoin(P0, 'move', R.names),
      sv: null,
      sig: ckSig(),
    };
    SDQ = null;
    await sdbRun();
    MQN = R.go.length ? 'done' : 'warn';
    note = R.go.length
      ? `ย้ายจอแล้ว ${R.go.length} จอ (${R.names.length} ไฟล์) — บันทึก หรือดาวน์โหลด`
      : 'ย้ายจอไม่ได้ — ดูรายละเอียดในกล่อง';
  },
  anafix: async () => {
    if (!TC.length || BUSY || FILLING) return;
    const P0 = sdaPrev(),
      Q = ANQ && ANQ.sig === ckSig() ? ANQ.r : null;
    if (!Q) return;
    const fx = [],
      names = [];
    let n = 0; /* 5.5.11 */
    for (const x of Q) {
      if (!x.fixes.length) continue;
      const f = TC.find(z => z.name === x.name);
      if (!f) continue;
      note = `กำลังแก้สูตรในใบ ${f.name} …`;
      view();
      await new Promise(r => setTimeout(r, 30));
      let P = null;
      try {
        P = await wbPost(f.buf, { sm: f.nd && f.nd.SM });
      } catch (_) {
        P = null;
      }
      if (!P || !P.fix) continue;
      f.buf = P.buf;
      f.nd = null;
      try {
        f.nd = sheetNeeds(f.buf, f.name);
      } catch (_) {
        f.nd = { S: [] };
      }
      names.push(f.name);
      fx.push({ name: f.name, fixes: P.fixes || [] });
      n += P.fix;
    }
    const pv = PICX;
    if (pv) pv.sig = ckSig();
    SDA = { kind: 'fix', names, fx, n, ...sdaJoin(P0, 'fix', names), sv: null, sig: ckSig() };
    SDQ = null;
    await sdbRun();
    MQN = n ? 'done' : 'warn';
    note = n
      ? `แก้สูตรคะแนนแล้ว ${n} แถว (${names.length} ไฟล์) — บันทึก หรือดาวน์โหลด`
      : 'แก้สูตรไม่ได้ — ดูรายละเอียดในกล่อง';
  },
  sdbdl: async () => {
    const A = SDA;
    if (!A || !sdaL(A).length) return;
    const z = new JSZip();
    for (const n of sdaL(A)) {
      const f = TC.find(x => x.name === n);
      if (f) z.file(n, f.buf, { createFolders: false });
    }
    saveBlob(
      'ใบเช็ค_' +
        sdaKs(A)
          .map(k => SDAK[k])
          .join('_') +
        '.zip',
      await z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }),
    );
  },
  sdbsave: async k => {
    const A = SDA;
    if (!A || !sdaL(A).length) return;
    if (!FSA) {
      MQN = 'warn';
      note = NOFSA;
      return;
    }
    let d =
      k === 'pick' || A.pick
        ? null
        : CKDIR; /* 5.5.90: A.pick = ใบที่โยนมาเอง ไม่ได้อยู่ในชุดใบเช็ค → ให้เลือกโฟลเดอร์ของใบนั้น */
    let st = null;
    try {
      if (d && !(await fsHas(d, 'readwrite'))) {
        st = d;
        d = null;
      }
      if (svX()) return;
      if (!d) {
        svSt('pick');
        d = await showDirectoryPicker({ id: 'ck', mode: 'readwrite', startIn: 'desktop', ...fsAt(st) });
      }
    } catch (e) {
      if (svX()) return;
      if (e && e.name === 'AbortError') {
        MQN = 'warn';
        note =
          'ยังไม่ได้บันทึก — ยังไม่ได้เลือกโฟลเดอร์ หรือ Chrome ไม่ได้ให้แก้ไฟล์ • ใช้ปุ่มดาวน์โหลดแทนได้';
      } else {
        MQN = 'err';
        note = svPick(e);
      }
      return;
    }
    if (svX()) return;
    svSt('xl');
    if (!(await xlAsk(d, sdaL(A)))) {
      note = 'ยังไม่ได้บันทึก — ปิดไฟล์ใน Excel ก่อน แล้วกดบันทึกอีกครั้ง';
      return;
    } /* 5.5.53 */
    const day = isoD(new Date(Date.now() + 7 * 36e5));
    let bk;
    try {
      bk = await (
        await d.getDirectoryHandle(sdaBk(A), { create: true })
      ).getDirectoryHandle(day, { create: true });
    } catch (_) {
      MQN = 'err';
      note = 'สร้างโฟลเดอร์สำรองไม่ได้ ยังไม่ได้บันทึก';
      return;
    }
    const bad = [],
      sl = sdaL(A);
    let si = 0;
    for (const n of sl) {
      const f = TC.find(x => x.name === n);
      if (!f) continue;
      if (svX()) break;
      svSt('write', ++si, sl.length, n);
      try {
        let old = null;
        try {
          old = await (await d.getFileHandle(n)).getFile();
        } catch (_) {}
        if (old) {
          let has = false;
          try {
            await bk.getFileHandle(n);
            has = true;
          } catch (_) {}
          if (!has) {
            const w0 = await (await bk.getFileHandle(n, { create: true })).createWritable();
            await w0.write(await old.arrayBuffer());
            await w0.close();
          }
        }
        const w = await (await d.getFileHandle(n, { create: true })).createWritable();
        await w.write(f.buf);
        await w.close();
      } catch (e) {
        bad.push([n, errN(e)]);
      }
    }
    if (bad.length) {
      MQN = 'err';
      note = `บันทึกไม่ได้ ${bad.length} ไฟล์${xlWhy(bad)} — ${svWhy(bad)}`;
      return;
    }
    A.sv = { dir: d.name, day, bk: sdaBk(A) };
    MQN = 'party';
    note = `บันทึกใบเช็คที่${sdaWhat(A)}แล้ว ${sdaL(A).length} ไฟล์ลงโฟลเดอร์ “${d.name}”`;
  },
  nwfd: async k => {
    await nsFold(k === 'pick');
    NWS.diff = null;
  },
  nwfix: async () => {
    if (BUSY || FILLING) return;
    const L = nsDiffAll().filter(nwDsel);
    if (!L.length) {
      MQN = 'warn';
      note = 'ยังไม่ได้ติ๊กจอที่จะแก้';
      return;
    }
    const P0 = sdaPrev(),
      by = new Map();
    for (const x of L) {
      const cf = nsFmt(x.curFmt),
        it = {
          sn: x.sn,
          col: x.col,
          r: x.r,
          code: x.code,
          k: x.k,
          loc: x.newLoc || x.curLoc,
          wLoc: !!x.newLoc,
          fmt: x.newFmt || cf,
          wFmt: x.newFmt ? (!x.curFmt || /^\(/.test(x.curFmt) ? '(' + x.newFmt + ')' : x.newFmt) : undefined,
        };
      if (!by.has(x.name)) by.set(x.name, []);
      by.get(x.name).push(it);
    }
    const names = [],
      done = [];
    let ana = 0;
    for (const [nm, I] of by) {
      const f = TC.find(z => z.name === nm);
      if (!f) continue;
      let W = null;
      try {
        W = await nsLocWrite(f.buf, I);
      } catch (_) {
        W = null;
      }
      if (!W || !W.n) continue;
      f.buf = W.buf;
      f.nd = null;
      nsNd(f);
      names.push(nm);
      ana += W.ana;
      done.push(...I);
    }
    if (!names.length) {
      MQN = 'warn';
      note = 'แก้ชื่อจอไม่ได้ — ไฟล์อาจเสีย หรือรูปแบบไม่รองรับ';
      return;
    }
    {
      const pv = PICX;
      if (pv) pv.sig = ckSig();
    }
    {
      const D = sdb();
      if (D) {
        let ch = false;
        for (const x of done) {
          const r = D.rows.find(z => z.k === x.k);
          if (!r) continue;
          if (x.wLoc && r.loc !== x.loc) {
            r.loc = x.loc;
            ch = true;
          }
          if (x.wFmt && r.fmt !== x.fmt) {
            r.fmt = x.fmt;
            ch = true;
          }
        }
        if (ch) {
          D.at = Date.now();
          store.set('ps_sdb', JSON.stringify(D));
        }
      }
    }
    SDA = {
      done: [],
      names,
      ...sdaJoin(P0, 'loc', names),
      kind: 'loc',
      sv: null,
      sig: ckSig(),
      pick: !!(P0 && P0.pick),
    };
    NWS.locres = {
      L: done.map(x => ({ code: x.code, loc: x.wLoc ? x.loc : '', fmt: x.wFmt ? x.fmt : '' })),
      ana,
    };
    NWS.blank = null;
    NWS.diff = null;
    SDQ = null;
    await sdbRun();
    MQN = 'done';
    note = `แก้ชื่อจอให้ตรงโฟลเดอร์แล้ว ${done.length} จอ — บันทึก หรือดาวน์โหลด`;
  },

  nwlocgo: async () => {
    if (BUSY || FILLING) return;
    const B = nsBlankAll(),
      P = new Map(nsPl().map(x => [x.k, x])),
      it = B.map(b => ({ ...b, loc: nsLocOf({ k: b.k, loc: (P.get(b.k) || {}).loc || '' }).loc })).filter(
        x => x.loc,
      );
    if (!it.length) {
      MQN = 'warn';
      note = 'ยังไม่มีชื่อสถานที่ — พิมพ์ชื่อ หรือกด “หาชื่อจากโฟลเดอร์” ก่อน';
      return;
    }
    const P0 = sdaPrev(),
      by = new Map();
    for (const x of it) {
      if (!by.has(x.name)) by.set(x.name, []);
      by.get(x.name).push(x);
    }
    const names = [],
      done = [];
    let ana = 0;
    for (const [nm, L] of by) {
      const f = TC.find(z => z.name === nm);
      if (!f) continue;
      let W = null;
      try {
        W = await nsLocWrite(f.buf, L);
      } catch (_) {
        W = null;
      }
      if (!W || !W.n) continue;
      f.buf = W.buf;
      f.nd = null;
      nsNd(f);
      names.push(nm);
      ana += W.ana;
      done.push(...L);
    }
    if (!names.length) {
      MQN = 'warn';
      note = 'ใส่ชื่อสถานที่ไม่ได้ — ไฟล์อาจเสีย หรือรูปแบบไม่รองรับ';
      return;
    }
    {
      const pv = PICX;
      if (pv) pv.sig = ckSig();
    }
    {
      const D = sdb();
      if (D) {
        let ch = false;
        for (const x of done) {
          const r = D.rows.find(z => z.k === x.k);
          if (r && r.loc !== x.loc) {
            r.loc = x.loc;
            ch = true;
          }
        }
        if (ch) {
          D.at = Date.now();
          store.set('ps_sdb', JSON.stringify(D));
        }
      }
    }
    SDA = {
      done: [],
      names,
      ...sdaJoin(P0, 'loc', names),
      kind: 'loc',
      sv: null,
      sig: ckSig(),
      pick: !!(P0 && P0.pick),
    };
    NWS.locres = { L: done.map(x => ({ code: x.code, loc: x.loc, fmt: '' })), ana };
    NWS.blank = null;
    NWS.diff = null;
    SDQ = null;
    await sdbRun();
    MQN = 'done';
    note = `ใส่ชื่อสถานที่แล้ว ${done.length} จอ — บันทึก หรือดาวน์โหลด`;
  },
  nwcur: k => {
    NWS.cur = k || '';
  },
  nwtools: async () => {
    await ACT.tools('last');
    TOOLV = 'sdb';
    await sdbRun();
  },
  nwnot: k => {
    if (!k) return;
    NWS.not.add(k);
    delete NWS.pick[k];
    const L = nsFind(),
      nx = L.find(z => z.k !== k && !NWS.pick[z.k] && !NWS.not.has(z.k));
    if (nx) NWS.cur = nx.k;
  },
  nwundo: k => {
    if (!k) return;
    NWS.not.delete(k);
    delete NWS.pick[k];
    NWS.cur = k;
  },
  nwgo: async () => {
    await nsGo();
  },
  nwok: () => {
    NWS.res = null;
  },
  nwxl: () => {
    nsXlsx();
    note = 'ดาวน์โหลดฐานข้อมูลจอแล้ว (ชีต Data Base) — ใส่กลับได้ที่ “ใส่ไฟล์ฐานข้อมูล” ในเครื่องอื่น';
  },
  nwsel: k => {
    if (!k) return;
    if (NWS.sel.has(k)) NWS.sel.delete(k);
    else NWS.sel.add(k);
  },
  nwtype: () => {
    const el = $('#nwcode'),
      t = el ? el.value : '';
    const P = nsPl(),
      H = nsHave(),
      bad = [];
    let n = 0;
    for (const w of String(t)
      .split(/[\s,]+/)
      .filter(Boolean)) {
      const k = nsK(w),
        x = k && P.find(z => z.k === k);
      if (!x || H.has(k)) {
        bad.push(w);
        continue;
      }
      NWS.sel.add(k);
      n++;
    }
    if (bad.length) {
      MQN = 'warn';
      note = `ไม่พบ ${bad.join(', ')} ใน Playlist วันนี้ หรือมีในใบเช็คแล้ว`;
    } else if (n) note = `เลือกจอใหม่แล้ว ${n} จอ`;
  },
  nwmk: async () => {
    if (!TC.length || !DB.length) return;
    const D = nsMkDb(NWS.sel);
    SDB = D;
    store.set('ps_sdb', JSON.stringify(D));
    SDQ = null;
    if (BLK) {
      BLK.plan = null;
      BLK.mplan = null;
    }
    const s = [...NWS.sel];
    NWS.sel = new Set();
    NWS.cur = s[0] || '';
    await sdbRun();
    MQN = 'catch';
    note = `บันทึกฐานข้อมูลจอของเราแล้ว ${D.rows.length.toLocaleString()} จอ (${new Set(D.rows.map(r => r.p)).size} คน)${s.length ? ` • จอใหม่ ${s.length} จอ: โยนใบเช็คของคนที่ดูแล` : ''}`;
  },
  nwupd: async () => {
    const D0 = sdb();
    if (!D0 || !TC.length) return;
    const D = nsMkDb(new Set(), D0),
      a = D.rows.length - D0.rows.length;
    SDB = D;
    store.set('ps_sdb', JSON.stringify(D));
    SDQ = null;
    await sdbRun();
    note = `อัปเดตฐานข้อมูลจอจากใบเช็คที่ใส่ไว้แล้ว • ${D.rows.length.toLocaleString()} จอ${a > 0 ? ` (เพิ่ม ${a})` : ''}`;
  },
  nwunig: () => {
    const D = sdb(),
      el = $('#nwun');
    if (!D || !el) return;
    const ks = new Set(
        String(el.value)
          .split(/[\s,]+/)
          .map(w => sdbK(w))
          .filter(Boolean),
      ),
      n0 = (D.ign || []).length;
    D.ign = (D.ign || []).filter(z => !ks.has(z.k));
    const n = n0 - D.ign.length;
    if (!n) {
      MQN = 'warn';
      note = 'ไม่พบรหัสนี้ในรายการ “ไม่ใช่จอของทีมเรา”';
      return;
    }
    D.at = Date.now();
    store.set('ps_sdb', JSON.stringify(D));
    SDQ = null;
    note = `เอาออกแล้ว ${n} จอ — ถ้ายังมีใน Playlist จะกลับมาเป็นจอใหม่`;
  },
  sdbclear: () => {
    if (!confirm('ลบฐานข้อมูลจอออกจากเครื่องนี้? (ใส่ใหม่ได้ตลอด)')) return;
    SDB = null;
    SDQ = null;
    NWS = {
      pick: {},
      not: new Set(),
      cur: '',
      res: null,
      sel: new Set(),
      loc: {},
      fold: null,
      fdirs: null,
      blank: null,
      locres: null,
      diff: null,
      dsel: new Map(),
      fv: 0,
    };
    if (BLK) {
      BLK.plan = null;
      BLK.mplan = null;
    }
    store.set('ps_sdb', '');
    note = 'ลบฐานข้อมูลจอแล้ว';
  },
  svstop: () => {
    const w = SVW;
    if (!w) return;
    w.stop = true;
    w.cnote =
      w.k === 'write' && w.i > 1
        ? `หยุดบันทึกแล้ว — บันทึกไปแล้ว ${w.i - 1} จาก ${w.n} ไฟล์ (ไฟล์เดิมเก็บไว้ในโฟลเดอร์สำรองแล้ว) ที่เหลือยังไม่ได้บันทึก`
        : 'ยกเลิกแล้ว — ยังไม่ได้บันทึก ไม่มีไฟล์ไหนถูกแก้ • ถ้ามีหน้าต่างของ Chrome ค้างอยู่ ปิดได้เลย • ใช้ปุ่มดาวน์โหลดแทนได้';
    clearInterval(w.iv);
    if (BUSY && BUSY.sv) {
      BUSY = null;
      $('.wrap').inert = false;
      busyPaint();
    }
    MQN = 'warn';
    note = w.cnote;
  },
  plstop: () => {
    PLSTOP = true;
    if (BUSY) {
      BUSY.f = 'กำลังยกเลิก …';
      busyPaint();
    }
  },
  toolv: k => {
    if (!TVK.includes(k)) return;
    TOOLV = k;
    if (k === 'clr' && TC.length)
      clrScan().then(
        () => view(),
        () => view(),
      );
    if (k === 'sdb')
      (sdb() ? sdbRun() : anaRun()).then(
        () => view(),
        () => view(),
      );
    if (k === 'sdb' && FSA && sdb() && !NWS.fold && !NWS.fq) {
      NWS.fq = 1;
      nsFold(false, true).then(
        () => {
          NWS.diff = null;
          view();
        },
        () => {},
      );
    }
    /* 5.5.92 */ setTimeout(() => {
      const d = $('#tdetail');
      if (d) {
        const r = d.getBoundingClientRect().top;
        if (r < 0 || r > innerHeight * 0.7) d.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }
    }, 60);
  },
  mqx: () => {
    clearTimeout(MQT);
    MQS = null;
    const d = $('#mqslot');
    if (d) d.innerHTML = '';
  },
  mqtoggle: () => {
    const on = !mqOn();
    store.set('ps_mascot', on ? 'on' : 'off');
    clearTimeout(MQT);
    MQS = null;
    if (on) {
      MQN = 'idle';
      note = 'สวัสดีครับ! น้องโฟกัสจะโผล่มาบอกตอนรับไฟล์ ตอนทำงานเสร็จ และตอนมีเรื่องต้องดู';
    } else note = 'ปิดผู้ช่วยแล้ว กดปุ่มหน้ายิ้มมุมขวาบนเพื่อเปิดอีกครั้ง';
  },
  tools: async k => {
    if (BUSY || FILLING) return;
    HELP = HOW = false;
    if (tab !== 'tools') {
      FTAB = tab;
      tab = 'tools';
      cs = null;
      window.scrollTo(0, 0);
    }
    const want = k === 'last' || k === 'c' ? k : tcWant();
    if (
      want &&
      (want === 'last' ? last : C.length) &&
      !(TCS === want && TCK === tcKey(want)) &&
      (!k || tcOk())
    ) {
      tcSet(want);
      await tcRead();
    }
    if (sdb()) await sdbRun();
  },
  fillsec: () => {
    if (BUSY || FILLING) return;
    if (tab !== 'tools') {
      tab = 'home';
    } else tab = FTAB === 'res' && !last ? 'fl' : FTAB || 'home';
    cs = null;
    window.scrollTo(0, 0);
  },
  b5set: () => {
    B5SET = !B5SET;
    if (B5SET)
      setTimeout(() => {
        const e = $('.b5dwp .ib');
        if (e) e.focus({ preventScroll: true });
      }, 40);
  },
  b5dt: () => {
    B5DT = !B5DT;
  },
  b5col: () => {
    B5COL = !B5COL;
  } /* 5.5.98 */,
  b5fold: async () => {
    await ACT.tools();
    if (B5TK.includes(TOOLV)) TOOLV = 'pic';
  },
  b5tool: async () => {
    await ACT.tools();
    if (!B5TK.includes(TOOLV)) ACT.toolv('blank');
  },
  b5pv: () => {
    B5PV = !B5PV;
    if (B5PV)
      setTimeout(() => {
        const e = $('#q');
        if (e) e.focus({ preventScroll: true });
      }, 40);
  },
  b5files: () => {
    FLOPEN = true;
    setTimeout(() => {
      const e = document.querySelector('.files');
      if (e) e.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }, 40);
  } /* 5.6.0 */,
  tooltop: () => {
    window.scrollTo({ top: 0, behavior: 'smooth' });
  },
  htab: k => {
    HTAB = k;
  },
  htool: async k => {
    if (BUSY || FILLING) return;
    FIND = false;
    await ACT.tools();
    ACT.toolv(k);
  },
  find: () => {
    if (BUSY || FILLING) return;
    FIND = !FIND;
    HELP = HOW = false;
  },
  rx5: k => {
    RO.add(+k);
    setTimeout(() => {
      const e = document.querySelectorAll('.rfile')[+k];
      if (e) e.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }, 60);
  } /* 5.2 */,
  fgo: k => {
    FIND = false;
    if (BUSY || FILLING) return;
    const [a, b] = String(k).split(':');
    if (a === 'x') return ACT.htool(b);
    if (a === 't') {
      if (b === 'res' && !last) return;
      tab = b;
      cs = null;
      window.scrollTo(0, 0);
    } else if (a === 's' && DB[+b]) {
      tab = 'pl';
      cs = +b;
      window.scrollTo(0, 0);
    }
  } /* 5.1 */,
  tcuse: async k => {
    if (!(k === 'last' ? last : C.length) || !tcOk()) return;
    tcSet(k);
    await tcRead();
  },
  tcdir: async () => {
    if (!FSA) return;
    let d;
    const t0 = Date.now();
    try {
      d = await showDirectoryPicker({ id: 'ck', mode: 'readwrite' });
    } catch (e) {
      if (e && e.name === 'AbortError') {
        note = `ยังไม่ได้เปิดโฟลเดอร์ — ยังไม่ได้เลือกโฟลเดอร์ หรือ Chrome ไม่ได้ให้แก้ไฟล์ (รายละเอียด: ${pkInfo(e, t0)})`;
        return;
      }
      note = `เปิดโฟลเดอร์ไม่ได้ (${errN(e)})`;
      return;
    }
    const fs = [];
    for await (const [n, x] of d.entries())
      if (x.kind === 'file' && /\.xls[xm]$/i.test(n) && !n.startsWith('~$')) fs.push(await x.getFile());
    if (!fs.length) {
      note = `ไม่พบไฟล์ใบเช็ค (.xlsm / .xlsx) ในโฟลเดอร์ “${d.name}”`;
      return;
    }
    if (!tcOk()) return;
    CKDIR = d;
    HDB.set('ck', d).catch(() => {});
    fs.sort((a, b) => a.name.localeCompare(b.name, 'th'));
    const L = [];
    for (const f of fs) L.push({ name: f.name, buf: await f.arrayBuffer() });
    TC = L;
    tcMark('dir', d.name);
    SHOT = null;
    await tcRead();
    MQN = PICX && PICX.res.length ? 'catch' : 'warn';
  },
  tvnext: () => {
    TVI++;
  } /* 5.5.83: ภาพโครงโฟลเดอร์ — ดูจอถัดไป */,
  tcclear: () => {
    if (!tcOk()) return;
    TC = [];
    TCS = '';
    TCK = TCL = null;
    TCN = '';
    PICX = null;
    SHOT = null;
    note = 'ล้างรายการใบเช็คของหน้านี้แล้ว';
  },
  piczip: async () => {
    const L = picS();
    if (!L || !L.res.length) return;
    let X = null; /* 5.5 */
    if (PZM === 'fd' && FSA) {
      let d = PZN; /* 5.5.1: อ่านชื่อจอจากโฟลเดอร์ที่มีอยู่ (อ่านอย่างเดียว) */
      try {
        if (!d) {
          const x = await HDB.get('pzn').catch(() => null);
          if (x) d = x;
        }
        let st = null;
        if (d && !(await fsHas(d, 'read'))) {
          st = d;
          d = null;
        }
        if (!d) d = await showDirectoryPicker({ id: 'pzn', mode: 'read', ...fsAt(st) });
      } catch (e) {
        if (e && e.name === 'AbortError') return;
        note = 'เลือกโฟลเดอร์ไม่ได้';
        return;
      }
      PZN = d;
      HDB.set('pzn', d).catch(() => {});
      store.set('ps_pznm', d.name);
      note = `กำลังอ่านชื่อจอจากโฟลเดอร์ “${d.name}” …`;
      view();
      try {
        X = await picScreens(d);
        X.dir = d.name;
        X.fx = await fxIdx(X.RF, L.W);
      } catch (_) {
        MQN = 'warn';
        note = `อ่านโฟลเดอร์ “${d.name}” ไม่ได้`;
        return;
      }
      if (!X.S.length) {
        L.zip = null;
        MQN = 'warn';
        note = `ไม่พบโฟลเดอร์จอในโฟลเดอร์ “${d.name}” — เลือกโฟลเดอร์แยกรูป / Gallary ที่มีโฟลเดอร์ Pic @ … (กด “เปลี่ยนโฟลเดอร์”)`;
        return;
      }
    }
    note = 'กำลังทำไฟล์ .zip …';
    view();
    await new Promise(r => setTimeout(r, 20));
    const P = pzPlan(L.W, L.res, PICR, picUp(), X);
    if (!P.list.length) {
      L.zip = { ...P, name: '' };
      MQN = 'warn';
      note = 'ไม่มีจอที่ทำโฟลเดอร์ได้';
      return;
    }
    const name = 'แยกรูป ' + P.rounds.join(' + ') + '.zip';
    saveBlob(name, await pzZip(P));
    L.zip = { ...P, name };
    MQN = 'photo';
    note = `ดาวน์โหลด ${name} แล้ว • ${P.scr} จอ ${P.n.toLocaleString()} โฟลเดอร์`;
  },
  pzmode: k => {
    if (!['ck', 'fd'].includes(k) || (k === 'fd' && !FSA)) return;
    PZM = k;
    store.set('ps_pzm', k);
    if (picS()) picS().zip = null;
  },
  pzdir: async () => {
    if (!FSA) return;
    let d;
    try {
      d = await showDirectoryPicker({ id: 'pzn', mode: 'read' });
    } catch (e) {
      if (e && e.name === 'AbortError') return;
      note = 'เลือกโฟลเดอร์ไม่ได้';
      return;
    }
    PZN = d;
    HDB.set('pzn', d).catch(() => {});
    store.set('ps_pznm', d.name);
    if (picS()) picS().zip = null;
    note = `จะใช้ชื่อจอจากโฟลเดอร์ “${d.name}”`;
  },
  picround: async k => {
    if (!['cur', '1', 'both'].includes(k) || k === PICR) return;
    if (picS()) picS().zip = null;
    PICR = k;
    PICU = 0;
    await picRe();
  },
  picupto: async v => {
    if (picS()) picS().zip = null;
    PICU = Math.max(0, parseInt(v, 10) || 0);
    await picRe();
  },
  picmake: async () => {
    const L = picS();
    if (!L || !L.pic || !L.pic.P || L.pic.busy) return;
    note = 'กำลังสร้างโฟลเดอร์ …';
    view();
    const F = await picPlan(
      L.pic.d,
      L.W,
      L.res,
      PICR,
      picUp(),
    ); /* 4.1.3: ตรวจตามตัวเลือกปัจจุบันอีกครั้งก่อนสร้าง ถ้ารายการไม่ตรงกับที่แสดง ไม่สร้าง ให้ดูรายการใหม่ก่อน */
    if (picSig(F) !== picSig(L.pic.P)) {
      L.pic = { d: L.pic.d, P: F, made: null };
      MQN = 'warn';
      note = 'รายการเปลี่ยนตามตัวเลือกล่าสุด ยังไม่ได้สร้าง — ตรวจรายการแล้วกดสร้างอีกครั้ง';
      return;
    }
    const T0 = performance.now(),
      r = await picMake(F);
    r.sec = +((performance.now() - T0) / 1000).toFixed(1);
    r.miss = F.miss.length;
    L.pic.P = await picPlan(L.pic.d, L.W, L.res, PICR, picUp());
    L.pic.made = r;
    MQN = r.bad.length ? 'warn' : 'photo';
    note = r.bad.length
      ? `สร้างแล้ว ${r.n} โฟลเดอร์ สร้างไม่ได้ ${r.bad.length} โฟลเดอร์`
      : `สร้างแล้ว ${r.n} โฟลเดอร์`;
  },
  savedir: async k => {
    if (!last) {
      note = 'ยังไม่มีผลการเติม — กดเติมใบเช็คก่อน';
      return;
    }
    if (!FSA) {
      MQN = 'warn';
      note = NOFSA;
      return;
    }
    let d = k === 'pick' ? null : CKDIR;
    try {
      if (!d && k !== 'pick') {
        const x = await HDB.get('ck').catch(() => null);
        if (x) d = x;
      }
      let st = null;
      if (d && ((k !== 'pick' && last.dst && last.dst.miss) || !(await fsHas(d, 'readwrite')))) {
        st = d;
        d = null;
      } /* 5.5.96: โฟลเดอร์ที่จำไว้ไม่มีใบนี้ → ให้เลือกโฟลเดอร์ก่อน */
      if (svX()) return;
      if (!d) {
        svSt('pick');
        const t0 = Date.now();
        try {
          d = await showDirectoryPicker({ id: 'ck', mode: 'readwrite', ...fsAt(st) });
        } catch (e) {
          if (e && e.name === 'AbortError') e.pk = pkInfo(e, t0);
          throw e;
        }
      }
    } catch (e) {
      if (svX()) return;
      if (e && e.name === 'AbortError') {
        MQN = 'warn';
        note = `ยังไม่ได้บันทึก — ยังไม่ได้เลือกโฟลเดอร์ หรือ Chrome ไม่ได้ให้แก้ไฟล์ • ใช้ปุ่มดาวน์โหลดแทนได้${e.pk ? ` (รายละเอียด: ${e.pk})` : ''}`;
        return;
      }
      MQN = 'err';
      note = svPick(e);
      return;
    }
    if (svX()) return;
    svSt('xl');
    if (
      !(await xlAsk(
        d,
        last.res.filter(r => r.blob).map(r => r.name),
      ))
    ) {
      note = 'ยังไม่ได้บันทึก — ปิดไฟล์ใน Excel ก่อน แล้วกดบันทึกอีกครั้ง';
      return;
    } /* 5.5.53 */
    if (svX()) return;
    CKDIR = d;
    HDB.set('ck', d).catch(() => {});
    const day = last.W0
      ? isoD(new Date(last.W0)) + ' ถึง ' + isoD(new Date(last.W))
      : isoD(new Date(last.W)); /* 4.3: หลายวัน = ก่อนเติมวันแรก */
    let bk;
    try {
      bk = await (
        await d.getDirectoryHandle('สำรองก่อนเติม', { create: true })
      ).getDirectoryHandle(day, { create: true });
    } catch (e) {
      MQN = 'err';
      note = `สร้างโฟลเดอร์สำรองในโฟลเดอร์ “${d.name}” ไม่ได้ (${errN(e)}) — ยังไม่ได้บันทึก${SVWHY[e && e.name] ? ' • ' + SVWHY[e.name] : ''}`;
      return;
    }
    const has = async (dir, n) => {
      try {
        return await (await dir.getFileHandle(n)).getFile();
      } catch (_) {
        return null;
      }
    };
    let ok = 0,
      neu = 0,
      si = 0;
    const bad = [],
      W = [],
      sn = last.res.filter(r => r.blob).length;
    for (const r of last.res) {
      if (!r.blob) continue;
      if (svX()) break;
      svSt('write', ++si, sn, r.name);
      try {
        const old = await has(d, r.name);
        if (old) {
          if (!(await has(bk, r.name))) {
            const w = await (await bk.getFileHandle(r.name, { create: true })).createWritable();
            await w.write(await old.arrayBuffer());
            await w.close();
          }
        } else neu++;
        const w = await (await d.getFileHandle(r.name, { create: true })).createWritable();
        await w.write(r.blob);
        await w.close();
        ok++;
      } catch (e) {
        bad.push(r.name);
        W.push([r.name, errN(e)]);
      }
    }
    try {
      const w = await (await bk.getFileHandle('รายงาน.txt', { create: true })).createWritable();
      await w.write(last.txt || '');
      await w.close();
    } catch (_) {}
    last.sv = { dir: d.name, ok, neu, bad, day };
    last.dst = { name: d.name, n: ok };
    if (!bad.length) last.saved = true;
    thruSet(
      last.res.filter(r => !bad.includes(r.name)),
      last.W,
    );
    MQN = bad.length ? 'err' : 'party';
    note = bad.length
      ? `บันทึกไม่ได้ ${bad.length} ไฟล์${xlWhy(W)} — ${svWhy(W)}`
      : `บันทึกทับ ${ok} ไฟล์ในโฟลเดอร์ “${d.name}” แล้ว`;
  },
  next: () => {
    if (!last) return;
    if (
      !last.saved &&
      !confirm(
        'ผลการเติมนี้ยังไม่ได้บันทึกหรือดาวน์โหลด ใช้เป็นใบเช็คตั้งต้นของวันถัดไปเลยไหม? (ยังดาวน์โหลดผลนี้ได้จนกว่าจะเติมครั้งถัดไป)',
      )
    )
      return;
    const old = new Map(C.map(f => [f.name, f]));
    C = last.res
      .filter(r => r.blob)
      .map(r => {
        const o = old.get(r.name) || {};
        const x = {
          ...o,
          name: r.name,
          buf: r.blob.buffer.slice(r.blob.byteOffset, r.blob.byteOffset + r.blob.byteLength),
          thru: +(r.thru || last.W),
        };
        delete x.nd;
        return x;
      });
    DB = [];
    PFS = [];
    PLD = null;
    PLM = {};
    PLX = [];
    PLI = [];
    OP.base = '';
    BASEERR = '';
    LIT = new Set();
    RO.clear();
    cs = null;
    fm = 'ทั้งหมด';
    q = '';
    TQ = '';
    dirty = 0;
    tab = 'dat';
    window.scrollTo(0, 0);
    note = `ใบเช็คที่เติมแล้ว ${C.length} ไฟล์พร้อมเป็นไฟล์ตั้งต้น ใส่ Playlist ของวันถัดไปได้เลย`;
  },
  dlz: () => {
    if (!last) return;
    saveBlob('ใบเช็ครูป_เติมแล้ว.zip', last.zip);
    last.saved = true;
    thruSet(last.res, last.W);
  },
  dlf: k => {
    const r = last && last.res[+k];
    if (r && r.blob) {
      saveBlob(r.name, r.blob);
      thruSet([r], last.W);
      (last.dl = last.dl || new Set()).add(+k);
      if (last.res.every((x, i) => !x.blob || last.dl.has(i))) last.saved = true;
    }
  },
  expx: () => {
    const A = [
      [
        'สื่อ',
        'รหัสจอ',
        'ชื่อจอ',
        'รายการ',
        'ลำดับ',
        'หนังโฆษณา',
        'Type',
        'สถานะ spot',
        'ความยาว (วิ)',
        'จำนวนครั้ง',
        'วันเริ่ม',
        'วันสิ้นสุด',
        'ข้อมูลการออน / หมายเหตุ',
      ],
    ];
    for (const s of DB) {
      let a = 0,
        b = 0;
      for (const r of s.rows)
        A.push([
          s.m,
          s.c,
          s.n,
          r.off ? 'ปลด' : 'ออนแอร์',
          r.off ? ++b : ++a,
          r.ad,
          r.ty,
          r.st,
          r.len,
          r.cnt,
          r.s,
          r.e,
          r.note,
        ]);
    }
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(A), 'Playlist');
    saveBlob('Playlist_ส่งออก.xlsx', XLSX.write(wb, { type: 'array', bookType: 'xlsx', compression: true }));
  },
  /* เติมใบเช็ค: เหมือนเวอร์ชัน 1.0 แต่ล็อกหน้าจอระหว่างเติม และไฟล์ที่เปิดไม่ได้ไม่ทำให้ไฟล์อื่นล้ม */
  fill: async () => {
    if (FILLING || BUSY) return;
    if (!DB.length) {
      note = 'ยังไม่ได้ใส่ Playlist ของวันนี้ — ใส่ไฟล์ที่ขั้นที่ 1 ก่อน';
      return;
    }
    const MD = plDays();
    if (BASEERR && !MD) {
      note = 'แก้วันที่ทำงานให้ถูกต้องก่อน';
      return;
    }
    const o = { ...OP, W: workDate() };
    if (!MD && o.hand && !o.W) {
      note = 'ไม่พบวันที่ Playlist — ใส่วันที่ทำงานเอง เช่น 2-Oct-26';
      return;
    }
    const list = [...C];
    if (!list.length) return;
    {
      const ps = PLI.filter(x => x.lv === 'stop' && !x.ack);
      if (
        ps.length &&
        !confirm(
          `ด่านตรวจ Playlist พบ ${ps.length} เรื่องที่ระบบอาจอ่านผิด:\n\n${ps
            .slice(0, 6)
            .map(x => '• ' + x.f + ': ' + x.t)
            .join('\n')}${ps.length > 6 ? '\n…' : ''}\n\nเติมต่อเลยไหม? (กด Cancel เพื่อกลับไปตรวจ)`,
        )
      )
        return;
    }
    if (
      last &&
      !last.saved &&
      !confirm(
        'ผลการเติมครั้งก่อนยังไม่ได้บันทึกหรือดาวน์โหลด ถ้าเติมใหม่ ผลเดิมจะหายไป ต้องการเติมใหม่เลยไหม?',
      )
    )
      return;
    FILLING = true;
    try {
      AMV0 = null;
      SHX0 = null;
      OHX = [];
      for (let i = 0; i < list.length; i++) {
        const f = list[i];
        let z = null;
        try {
          z = await oldHdrFix(f.buf);
        } catch (_) {
          z = null;
        }
        if (z && z.fixed.length) {
          list[i] = { ...f, buf: z.buf, nd: null, oh: z.fixed };
          OHX.push([f.name, z.fixed]);
        }
      } /* 5.5.28: ใบแบบเก่า */
      {
        const AM = await autoMv(list);
        if (AM.names.length) list.splice(0, list.length, ...AM.list);
        AMV0 = AM;
      } /* 5.5.21 */
      SHX0 = await shutRun(list); /* 5.5.71 */
      LOC0 = null;
      try {
        LOC0 = await autoLoc(list);
      } catch (_) {
        LOC0 = null;
      } /* 5.5.91: ชื่อสถานที่ช่องที่ยังว่าง */
      if (MD) {
        await fillDays(MD, list);
        if (last) {
          last.amv = AMV0;
          last.shx = SHX0;
          last.loc = LOC0;
        }
        return;
      } /* 4.3: Playlist หลายวัน → เติมต่อกันทีละวัน */
      const out = new JSZip(),
        L = [
          'รายงานการเติมใบเช็ครูป',
          ...plRep(),
          ...frzRep(),
          ...ohTxt(),
          ...amvTxt(AMV0),
          ...shutTxt(SHX0),
          ...locTxt(LOC0),
        ],
        T0 = performance.now();
      const res = await fillRun(list, o, L, out, 'กำลังเติมใบเช็ครูป');

      const SEC = +((performance.now() - T0) / 1000).toFixed(1);
      L.push(...fillSum(res, list.length, SEC)); /* 4.2.1: สรุปตัวเลขท้ายรายงาน */
      out.file('รายงาน.txt', L.join('\n'));
      last = {
        res,
        zip: await out.generateAsync({ type: 'blob' }),
        saved: false,
        W: o.W ? +o.W : Date.now(),
        txt: L.join('\n'),
        sec: SEC,
        amv: AMV0,
        shx: SHX0,
        loc: LOC0,
      };
      svDst();
      {
        const _w = res.reduce((t, r) => t + r.rep.filter(isMust).length, 0),
          _f = res.filter(r => r.blob).length;
        MQN = _w ? 'warn' : 'party';
        {
          const _b = res.reduce(
            (t, r) => t + r.rep.filter(x => /^ตรวจ: ข้ามวันย้อนหลัง/.test(x[2])).length,
            0,
          );
          note =
            `เติมเสร็จแล้ว ${_f} ไฟล์` +
            (_w ? ` • ต้องตรวจ ${_w} รายการ` : ' • ไม่มีเรื่องต้องตรวจ') +
            (_b ? ` • ข้ามชีตที่เติมไปแล้ว ${_b} ชีต` : '');
        }
      }
      last.csig = sigOf(C);
      tab = 'res';
      cs = null;
      RO.clear();
      window.scrollTo(0, 0);
      RO.clear();
    } finally {
      /* 5.5.98: “ต้องตรวจ” ขึ้นเป็นกลุ่มด้านบนแล้ว รายละเอียดทีละไฟล์ปิดไว้ก่อน */
      FILLING = false;
      BUSY = null;
      $('.wrap').inert = false;
    }
  },
};
function g(fn) {
  const t = TQ.toLowerCase();
  if (!t) return;
  let c = 0;
  for (const s of DB) {
    let h = 0;
    s.rows = s.rows.filter(r => {
      if (!String(r.ad).toLowerCase().includes(t)) return true;
      c++;
      h++;
      if (fn) fn(r);
      return !!fn;
    });
    if (h) {
      s.rows = stable(s.rows);
      touch(s);
    }
  }
  note = `แก้ไข ${c} แถว`;
}
document.addEventListener('click', async e => {
  const a = e.target.closest('[data-a]');
  if (!a || a.tagName === 'INPUT') return;
  if (a.dataset.a === 'file') return;
  if (a.disabled) return;
  const sv = SVA.has(a.dataset.a);
  if (sv && SVW) {
    MQN = 'warn';
    note =
      'การบันทึกครั้งก่อนยังค้างอยู่ใน Chrome — ปิดหน้าต่างเลือกโฟลเดอร์หรือกล่องถามสิทธิ์ที่ค้างอยู่ก่อน หรือกด F5 แล้วเริ่มใหม่';
    view();
    return;
  }
  if (sv) svBegin();
  let w = SVW;
  try {
    await ACT[a.dataset.a](a.dataset.k);
  } catch (x) {
    note = 'ผิดพลาด: ' + (x.message || x);
  }
  if (sv) {
    const st = w && w.stop;
    if (SVW === w) svEnd();
    if (st) {
      note = w.cnote;
      MQN = 'warn';
    }
  }
  view();
});
document.addEventListener('change', e => {
  const t = e.target;
  if (t.classList && t.classList.contains('nw-loc')) {
    NWS.loc[t.dataset.k] = t.value.trim();
    return;
  } /* 5.5.91 */
  if (t.classList && t.classList.contains('nw-dsel')) {
    NWS.dsel.set(t.dataset.k, !!t.checked);
    return;
  } /* 5.5.92 */
  if (t.classList && t.classList.contains('pc-in')) {
    const v = t.value.slice(1).toUpperCase();
    if (/^[0-9A-F]{6}$/.test(v) && CLR.P) {
      CLR.P[t.dataset.k] = v;
      CLR.k = Object.keys(CLRS).find(k => palEq(CLRS[k], CLR.P)) || 'custom';
    }
    view();
    return;
  } /* 5.5.84 */
  if (t.id === 'o_base') {
    const raw = t.value.trim();
    if (!raw) {
      OP.base = '';
      BASEERR = '';
    } else {
      const d = parseUserDate(raw);
      if (d) {
        OP.base = end(d);
        BASEERR = '';
      } else {
        BASEERR = raw;
        OP.base = '';
      }
    }
    softView();
    return;
  }
  if (t.dataset.frz != null) {
    const k = t.dataset.frz;
    if (t.checked) FRZOUT.delete(k);
    else FRZOUT.add(k);
    frzSave();
    softView();
    return;
  }
  if (t.id && t.id.startsWith('o_')) {
    OP.media = $('#o_media').value;
    OP.sort = $('#o_sort').value;
    OP.newOnly = $('#o_new').checked;
    OP.dedupe = $('#o_dd').checked;
    OP.off = $('#o_off').checked;
    OP.hand = $('#o_hand').checked;
    OP.r2 = $('#o_r2').value;
    OP.arr = $('#o_arr').checked;
    OP.arrMk = $('#o_arrmk').checked;
    OP.arrSort = $('#o_arrsort').checked;
    {
      const e = $('#o_nost');
      if (e && !!OP.nostAdd !== e.checked) {
        OP.nostAdd = e.checked;
        store.set('ps_nost', OP.nostAdd ? '1' : '0');
      }
    }
    {
      const e = $('#o_amv');
      if (e && !!OP.amv !== e.checked) {
        OP.amv = e.checked;
        store.set('ps_amv', OP.amv ? '1' : '0');
      }
    }
    softView();
    return;
  }
  if (t.id === 'colpick' && t.dataset.k === 'p') {
    OP.padc = 'FF' + t.value.slice(1).toUpperCase();
    store.set('ps_padc', OP.padc);
    padAdd(OP.padc);
    view();
    return;
  }
  if (t.dataset.fpad != null) {
    const m = fcol(t.dataset.fpad);
    m.p = t.value;
    store.set(fkey(t.dataset.fpad), JSON.stringify(m));
    softView();
    return;
  }
  if (t.id === 'colpick') {
    OP['col' + t.dataset.k] = 'FF' + t.value.slice(1).toUpperCase();
    store.set('ps_col' + t.dataset.k, OP['col' + t.dataset.k]);
    view();
    return;
  }
  if (t.dataset.f16 != null) {
    const m = fcol(t.dataset.f16);
    m.k16 = (t.type === 'checkbox' ? t.checked : t.value === '1') ? 1 : 0;
    store.set(fkey(t.dataset.f16), JSON.stringify(m));
    softView();
    return;
  }
  if (t.dataset.fcol != null) {
    const m = fcol(t.dataset.fcol);
    m[t.dataset.r] = t.value;
    store.set(fkey(t.dataset.fcol), JSON.stringify(m));
    softView();
    return;
  }
  if (t.id === 'picker') {
    const fs = [...t.files];
    t.value = '';
    addAny(t.dataset.k, fs);
    return;
  }
  if (t.id === 'pickdir') {
    const fs = [...t.files].filter(f => okExt(f.name));
    t.value = '';
    if (!fs.length) {
      say('ไม่พบไฟล์ Excel (.xlsx / .xlsm / .xls) หรือ .zip ในโฟลเดอร์ที่เลือก');
      return;
    }
    addAny(t.dataset.k || 'pl', fs);
    return;
  } /* 5.3.1 */
  if (t.dataset.shotman != null) {
    if (SHOT && SHOT.R && !SHOT.done) {
      SHOT.man = SHOT.man || {};
      const v = t.value === 'f' ? 'f' : parseInt(t.value, 10) || 0;
      if (v) SHOT.man[t.dataset.shotman] = v;
      else delete SHOT.man[t.dataset.shotman];
    }
    view();
    return;
  }
  if (t.id === 'picupto') {
    (async () => {
      try {
        await ACT.picupto(t.value);
      } catch (x) {
        note = 'ผิดพลาด: ' + (x.message || x);
      }
      view();
    })();
    return;
  }
  const s = curS();
  if (!s) return;
  if (t.dataset.f === 'on') {
    const r = s.rows[+t.dataset.i];
    r.off = !t.checked;
    s.rows = stable(s.rows);
    touch(s);
    FOCUSSEL = `[data-f="on"][data-i="${s.rows.indexOf(r)}"]`;
    view();
    return;
  }
  if (t.dataset.f === 'st' && /^ถอด/.test(t.value.trim())) {
    const r = s.rows[+t.dataset.i];
    if (r && !r.off) {
      r.off = true;
      s.rows = stable(s.rows);
      touch(s);
      FOCUSSEL = `[data-f="st"][data-i="${s.rows.indexOf(r)}"]`;
      note = `ปลด “${r.ad}” แล้ว (สถานะถอด)`;
      view();
    }
  }
});
document.addEventListener('input', e => {
  const t = e.target;
  if (t.dataset.f && t.dataset.f !== 'on') {
    const s = curS();
    if (!s) return;
    const r = s.rows[+t.dataset.i],
      f = t.dataset.f;
    if (!r) return;
    r[f] = f === 'len' || f === 'cnt' ? +t.value || 0 : t.value;
    touch(s);
    $('#steps').innerHTML = vSteps();
  } else if (t.id === 'q') {
    q = t.value;
    view();
  } else if (t.id === 'tq') {
    TQ = t.value;
    view();
  }
});
document.addEventListener('dragover', e => {
  e.preventDefault();
});
/* 5.3.1: ลากโฟลเดอร์มาวาง — เปิดโฟลเดอร์ (และโฟลเดอร์ย่อย ลึกไม่เกิน 4 ชั้น) เอาเฉพาะไฟล์ Excel / .zip / .json • เดิมลากโฟลเดอร์แล้วไม่มีอะไรเกิดขึ้น */
const okExt = n => /\.(xlsx|xlsm|xls|zip|json)$/i.test(n) && !/^~\$/.test(n);
async function walkEntries(ents) {
  const out = [],
    rd = d =>
      new Promise(r => {
        const R = d.createReader(),
          A = [];
        const nx = () =>
          R.readEntries(
            es => {
              if (!es.length) return r(A);
              A.push(...es);
              nx();
            },
            () => r(A),
          );
        nx();
      }),
    fileOf = f => new Promise(r => f.file(r, () => r(null)));
  const go = async (x, dep) => {
    if (!x || dep > 4) return;
    if (x.isFile) {
      if (okExt(x.name)) {
        const f = await fileOf(x);
        if (f) out.push(f);
      }
    } else if (x.isDirectory) for (const y of await rd(x)) await go(y, dep + 1);
  };
  for (const x of ents) await go(x, 0);
  return out;
}
document.addEventListener('drop', e => {
  e.preventDefault();
  const fs = [...((e.dataTransfer && e.dataTransfer.files) || [])];
  if (!fs.length) return;
  let ents = [];
  try {
    ents = [...((e.dataTransfer && e.dataTransfer.items) || [])]
      .filter(it => it.kind === 'file')
      .map(it => it.webkitGetAsEntry && it.webkitGetAsEntry())
      .filter(Boolean);
  } catch (_) {
    ents = [];
  }
  const z = e.target.closest && e.target.closest('[data-dz]');
  let k = z
    ? z.dataset.dz
    : tab === 'fl'
      ? 'any'
      : tab === 'dat'
        ? 'pl'
        : tab === 'tools'
          ? 'tc'
          : tab === 'home'
            ? 'any'
            : null;
  if (!k) {
    if (fs.every(f => /\.json$/i.test(f.name))) k = 'pj';
    else {
      say('ลากไฟล์ไปวางที่หน้าเติมใบเช็ค หรือหน้าโฟลเดอร์และรูป');
      return;
    }
  }
  if (TOUR) {
    TOUR = null;
    view();
  }
  if (ents.some(x => x.isDirectory)) {
    if (BUSY || FILLING) {
      say('กำลังทำงานอยู่ รอให้เสร็จก่อน');
      return;
    }
    (async () => {
      let all = [];
      try {
        all = await walkEntries(ents);
      } catch (_) {
        all = [];
      }
      if (!all.length) {
        say('ไม่พบไฟล์ Excel (.xlsx / .xlsm / .xls) หรือ .zip ในโฟลเดอร์ที่ลากมา');
        return;
      }
      addAny(k, all);
    })();
    return;
  }
  addAny(k, fs);
});
window.addEventListener('beforeunload', e => {
  if (dirty || (last && !last.saved)) {
    e.preventDefault();
    e.returnValue = '';
  }
});
view();
