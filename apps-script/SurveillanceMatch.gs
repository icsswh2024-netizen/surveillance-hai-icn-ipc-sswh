/**
 * จับคู่ "ประสิทธิภาพการเฝ้าระวัง" (Yes/No) ลงทะเบียน-1
 * ──────────────────────────────────────────────────────────────
 * หลักการ (sensitivity ของระบบเฝ้าระวัง) — ผลลัพธ์ 3 สถานะ:
 *   มีแท็บอ้างอิง = ฟอร์มรายงานสงสัยติดเชื้อ (ICWN) อยู่ "คนละไฟล์"
 *   จับด้วย HN หรือ ชื่อ+สกุล และ "หน่วย/หอ" ต้องตรงกันด้วย (Unit ↔ หน่วย)
 *     - เจอในฟอร์ม + หน่วยตรง   → "รายงานแล้วตรง"
 *     - เจอในฟอร์ม + หน่วยไม่ตรง → "รายงานแล้วไม่ตรง"
 *     - ไม่เจอในฟอร์ม            → "ไม่รายงาน"
 *   (ปิดเงื่อนไขหน่วยได้ด้วย SM.MATCH_UNIT = false → เจอก็ถือว่า "รายงานแล้วตรง")
 *
 * ติดตั้ง (ครั้งเดียว):
 *   1) เปิดไฟล์ชีตข้อมูลหลัก (ทะเบียน-1, 1KEK2bv...) → Extensions → Apps Script
 *   2) เพิ่มไฟล์นี้ (วางโค้ด) → บันทึก
 *   3) ครั้งแรกจะขอสิทธิ์เข้าถึง Spreadsheet (เพราะเปิดไฟล์ฟอร์มข้ามไฟล์) → อนุญาต
 *      ** บัญชีที่รันต้องมีสิทธิ์เปิดไฟล์ฟอร์ม ICWN ด้วย **
 *   4) รีเฟรชหน้าชีต → มีเมนู "IC Tools"
 *   5) IC Tools → "จับคู่ประสิทธิภาพเฝ้าระวัง (Yes/No)"
 *
 * จับคู่แบบ: ตัดคำนำหน้า (นาย/นาง/น.ส./ด.ช./ด.ญ./พระ) + ช่องว่าง/จุด,
 *   HN ตัดศูนย์นำหน้า (0414052 = 414052). เข้าเงื่อนไขถ้า HN ตรง หรือ ชื่อ+สกุล ตรง.
 */

// ========================= CONFIG =========================
var SM = {
  REC_PREFIX: 'ทะเบียน-1-',   // แท็บเคสตั้งชื่อ 'ทะเบียน-1-<ปปปป>' — ระบบวนทุกปีที่มีอัตโนมัติ
  REC_EARLIEST: 2569,          // ปีงบเก่าสุดที่ต้องการแมพรวม (แมพ 2569 ด้วย)
  REC_NAME: 'ชื่อ', REC_SURNAME: 'สกุล', REC_HN: 'HN', REC_OUT: 'ประสิทธิภาพ',
  REC_UNIT: 'Unit',                   // รหัสหอในทะเบียน-1 (mmw, icu, su, ...)
  // แท็บอ้างอิง = ฟอร์มรายงานสงสัยติดเชื้อ ICWN (คนละไฟล์)
  REF_FILE_ID: '1HU80TyjUXsvyiiBP8gI41qmTfqaLV2k72NbWJ6lh8FA',
  REF_SHEET: 'การตอบแบบฟอร์ม 1',
  REF_FULLNAME: 'ชื่อ-สกุลผู้ป่วย',   // ชื่อ+สกุล รวมช่องเดียว
  REF_HN: 'HN',
  REF_UNIT: 'หน่วย',                  // คอลัมน์หน่วยในฟอร์ม (MMW, ICU, ...) — ใช้คอลัมน์แรก
  // ตัวเลือก
  MATCH_UNIT: true,      // true = ต้องให้ "หน่วย/หอ" ตรงกันด้วยจึงนับว่า "รายงานแล้วตรง"
  REF_ONLY_HAI: false,   // true = นับเฉพาะแถวที่ "ผลการวินิจฉัย" = HAI (คอลัมน์ M)
  REF_DX: 'ผลการวินิจฉัย',
  WRITE_NO: true,        // true = เขียน "ไม่รายงาน" ให้เคสที่ไม่ตรงด้วย
  // ป้ายผลลัพธ์ 3 สถานะ (ตรงกับคอลัมน์ "ประสิทธิภาพ" ในเว็บ)
  OUT_RIGHT: 'รายงานแล้วตรง', OUT_WRONG: 'รายงานแล้วไม่ตรง', OUT_NONE: 'ไม่รายงาน',
  // ===== จับคู่ "ผลการวินิจฉัย" (ฟอร์ม) ให้ตรงกับคอลัมน์ HAI (ทะเบียน) =====
  REC_HAI: 'HAI',            // คอลัมน์ HAI ในทะเบียน-1 (ค่า 'hai' = ยืนยันติดเชื้อ)
  REC_HAI_VAL: 'hai',        // ค่าที่ถือว่าเป็นเคส HAI
  RES_HAI: 'HAI',            // เขียนลงฟอร์มเมื่อเจอในทะเบียน
  RES_NO: 'No HAI'           // เขียนลงฟอร์มเมื่อไม่เจอ
};
// =========================================================

function onOpen() {
  SpreadsheetApp.getUi().createMenu('IC Tools')
    .addItem('จับคู่ประสิทธิภาพเฝ้าระวัง (ตรง/ไม่ตรง/ไม่รายงาน)', 'smMatchSurveillance')
    .addItem('จับคู่ผลการวินิจฉัย ↔ HAI (ฟอร์มสงสัย)', 'smMatchResult')
    .addSeparator()
    .addItem('🔄 รวมตัวหารปีงบ → ตัวหาร-ปีงบ (อุปกรณ์+วันนอน+op)', 'smBuildDenominator')
    .addItem('🩸 สร้างเคส CAPD ติดเชื้อจาก HDU → ทะเบียน', 'smBuildCapdCases')
    .addToUi();
}

// ===================================================================
// รวมตัวหารรายเดือน → ตัวหาร-<ปีงบ>
//   โครงแถว = เดือนที่ "วันนอนพร้อมแล้ว" (ดูจาก วันนอนจริง-<ปีงบ>) × ทุกหอ
//   → ไม่ต้องรอตึกส่งฟอร์มหัตถการครบ ข้อมูลที่พร้อมโผล่ทันที
//   • วันนอน (H) = สูตรดึง 'วันนอนจริง-<ปีงบ>' (ลิงก์สด)
//   • op + แผล 1-4 (Z,AA-AD) = สูตรดึง 'OPR-1-<ปีงบ>' (ลิงก์สด)
//   • อุปกรณ์ (CAUTI/VAP/CLABSI/BSI/HAP) = ค่าจากแท็บหอ ถ้าตึกยังไม่ส่ง = 0
//   กดเมื่อไหร่ก็รีเฟรชล่าสุด (เขียนทับทั้งหมด)
// ===================================================================
var SMB = {
  WARD_TABS: {FMW:'fmw', MMW:'mmw', ICU:'icu', SU:'su', Cohort:'cohort', FSW:'fsw', PED:'pew',
              MSW:'msw', OBW:'obw', NICU:'nicu', PW61:'pw1', PW62:'pw2', PW63:'pw3', PW64:'pw4',
              PW5:'pw5', psy:'psy', SICU:'sicu'},
  MON: {'ตุลาคม':10,'พฤศจิกายน':11,'ธันวาคม':12,'มกราคม':1,'กุมภาพันธ์':2,'มีนาคม':3,
        'เมษายน':4,'พฤษภาคม':5,'มิถุนายน':6,'กรกฎาคม':7,'สิงหาคม':8,'กันยายน':9}
};
function smbNum_(v) { var m = String(v == null ? '' : v).match(/-?\d+/); return m ? parseInt(m[0], 10) : 0; }
function smbQuarter_(m) { return [10,11,12].indexOf(m) >= 0 ? 1 : [1,2,3].indexOf(m) >= 0 ? 2 : [4,5,6].indexOf(m) >= 0 ? 3 : 4; }
// ปีงบของรายงาน: เดือน(ไทย) + Timestamp → ปีงบ พ.ศ.
function smbFyOf_(m, ts) {
  if (!(ts instanceof Date) || isNaN(ts)) return 0;
  var ty = ts.getFullYear(), tm = ts.getMonth() + 1;
  var cy = (m <= tm) ? ty : ty - 1;        // ปีปฏิทินของเดือนรายงาน (ส่งหลังเดือนนั้น)
  var be = cy + 543;
  return (m >= 10) ? be + 1 : be;          // ต.ค.-ธ.ค. = ปีงบถัดไป
}
function smBuildDenominator() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var fy = smCurrentFyBE_();                // ปีงบปัจจุบัน
  var out = ss.getSheetByName('ตัวหาร-' + fy);
  if (!out) { ui.alert('ไม่พบแท็บ "ตัวหาร-' + fy + '"'); return; }

  // --- 1) อ่าน วันนอนจริง-<ปีงบ> เพื่อหาหอทั้งหมด + เดือนที่ "วันนอนพร้อมแล้ว" ---
  //     (C=รหัสหอ, D=เตียง, E..P=วันนอน เดือน1..12)  → ไม่ต้องรอฟอร์มตึกครบ
  var vn = ss.getSheetByName('วันนอนจริง-' + fy);
  if (!vn) { ui.alert('ไม่พบแท็บ "วันนอนจริง-' + fy + '"'); return; }
  var vnLast = vn.getLastRow();
  var wards = [], vnByCode = {}, monthsWithData = {};
  if (vnLast >= 6) {
    var vnRng = vn.getRange(6, 3, vnLast - 5, 14).getValues(); // C..P
    vnRng.forEach(function (r) {
      var code = String(r[0]).trim();
      if (!code) return;
      if (wards.indexOf(code) < 0) wards.push(code);
      var arr = [];
      for (var m = 1; m <= 12; m++) {
        var v = smbNum_(r[1 + m]);           // r[2]=E(เดือน1) ... r[13]=P(เดือน12)
        arr[m] = v;
        if (v > 0) monthsWithData[m] = true;
      }
      vnByCode[code] = arr;
    });
  }
  var months = Object.keys(monthsWithData).map(Number);
  if (!months.length) {
    ui.alert('ยังไม่มีข้อมูลวันนอนในปีงบ ' + fy + '\n' +
             'กรุณาวางข้อมูลใน "วันนอนรวมจากระบบ-2-' + fy + '" ก่อน');
    return;
  }
  var fmo = [10,11,12,1,2,3,4,5,6,7,8,9];
  months.sort(function (a, b) { return fmo.indexOf(a) - fmo.indexOf(b); });

  // --- 2) อ่านอุปกรณ์จากแท็บหอ (ถ้าตึกส่งแล้ว) เก็บค่าล่าสุดต่อ (หอ, เดือน) ---
  var data = {}, warn = [];
  Object.keys(SMB.WARD_TABS).forEach(function (tab) {
    var sh = ss.getSheetByName(tab);
    if (!sh || sh.getLastRow() < 2) return;
    var code = SMB.WARD_TABS[tab];
    var rng = sh.getRange(2, 1, sh.getLastRow() - 1, 18).getValues(); // +คอลัมน์ R (เด็กมีชีพ, obw)
    rng.forEach(function (r) {
      var ts = r[0], m = SMB.MON[String(r[2]).trim()];
      if (!m) return;
      if (smbFyOf_(m, ts) !== fy) return;             // เฉพาะปีงบนี้
      var key = code + '|' + m;
      var cur = data[key];
      var tsNum = (ts instanceof Date) ? ts.getTime() : 0;
      if (cur && cur._ts > tsNum) return;             // เก็บแถวล่าสุด (Timestamp มากสุด)
      data[key] = {
        _ts: tsNum,
        CAUTI1: smbNum_(r[5]), CAUTI2: smbNum_(r[6]),
        VAP1: smbNum_(r[7]), VAP2: smbNum_(r[8]),
        HAP1: smbNum_(r[9]), HAP2: smbNum_(r[10]),       // ET/TT ไม่ใส่เครื่อง → HAP
        CLABSI1: smbNum_(r[11]), CLABSI2: smbNum_(r[12]), // CVC → CLABSI
        BSI1: smbNum_(r[13]), BSI2: smbNum_(r[14]),       // สารน้ำ
        BSI3: smbNum_(r[15]), BSI4: smbNum_(r[16]),       // NSS Lock
        LB: smbNum_(r[17])                                // เด็กเกิดมีชีพ (เฉพาะ obw คอลัมน์ R)
      };
    });
  });

  // --- 2b) อ่านแท็บ HDU (หน่วยไตเทียม) เก็บค่าล่าสุดต่อเดือน แยกไต1/ไต2 ---
  //   D=HD ไต1, E=CAPD, G=AVF ไต1, H=Perm ไต1, I=DLC ไต1
  //   J=DLC ไต2, K=HD ไต2, L=AVF ไต2, M=Perm ไต2
  var hdu = {};
  (function () {
    var sh = ss.getSheetByName('HDU');
    if (!sh || sh.getLastRow() < 2) return;
    var rng = sh.getRange(2, 1, sh.getLastRow() - 1, 22).getValues(); // A..V
    rng.forEach(function (r) {
      var ts = r[0], m = SMB.MON[String(r[2]).trim()];
      if (!m) return;
      if (smbFyOf_(m, ts) !== fy) return;
      var cur = hdu[m];
      var tsNum = (ts instanceof Date) ? ts.getTime() : 0;
      if (cur && cur._ts > tsNum) return;
      hdu[m] = {
        _ts: tsNum,
        HD1: smbNum_(r[3]), CAPD: smbNum_(r[4]),           // ไต1: HD(D), CAPD(E)
        AVF1: smbNum_(r[6]), PERM1: smbNum_(r[7]), DLC1: smbNum_(r[8]),  // ไต1 หัตถการ: G,H,I
        HD2: smbNum_(r[10]), AVF2: smbNum_(r[11]), PERM2: smbNum_(r[12]), DLC2: smbNum_(r[9]), // ไต2 หัตถการ: K,L,M,J
        // (N,O = ติดเชื้อ peritonitis/exit → ทะเบียนเคส ไม่เอา)
        TENCK: smbNum_(r[15]),                             // P: ทำ Tenckhoff
        WPERM: smbNum_(r[16]), WDLC: smbNum_(r[17]),       // Q,R: ทำสาย Perm/DLC (ไต1)
        DPERM1: smbNum_(r[18]), DDLC1: smbNum_(r[19]),     // S,T: วันคาสาย Perm/DLC (ไต1)
        DDLC2: smbNum_(r[20]), DPERM2: smbNum_(r[21])      // U,V: วันคาสาย DLC/Perm (ไต2)
      };
    });
  })();

  // --- 2c) อ่าน OPR-2-PostDC-<ปีงบ> หาเดือนที่มีข้อมูล SSI (eye/hip/knee/gyn) ---
  //   โครง: F6:F9=ชนิด(eye/hip/knee/gyn), G..R = เดือน 1..12
  var ssiMonths = {};
  (function () {
    var sh = ss.getSheetByName('OPR-2-PostDC-' + fy);
    if (!sh || sh.getLastRow() < 9) return;
    var rng = sh.getRange(6, 7, 4, 12).getValues();   // G6:R9
    rng.forEach(function (r) {
      for (var m = 1; m <= 12; m++) { if (smbNum_(r[m - 1]) > 0) ssiMonths[m] = true; }
    });
  })();

  // --- 3) สร้างแถว (กว้าง 38 คอลัมน์ A..AL) ---
  //   idx: 1=Unit 4=Year 5=Quater 6=Month | 8..19=CAUTI1..BSI4
  //        21=เด็กมีชีพ 22=HD1 23=HD2 24=CAPD | 35=AVF,AVG 36=Perm 37=DLC
  //        39=Tenckhoff 40=ทำสาย Perm 41=ทำสาย DLC 42=วันคาสาย Perm 43=วันคาสาย DLC
  var ROWW = 44;
  function emptyRow() { var a = []; for (var k = 0; k < ROWW; k++) a.push(''); return a; }

  var rows = [], nDev = 0, nHdu = 0;
  // 3a) ทุกเดือนที่มีวันนอน × ทุกหอ (ข้ามหอ-เดือนที่ยังว่างทั้งคู่)
  months.forEach(function (m) {
    wards.forEach(function (code) {
      var vnV = (vnByCode[code] || [])[m] || 0;
      var d = data[code + '|' + m];
      if (vnV <= 0 && !d) return;            // หอนี้เดือนนี้ยังไม่มีวันนอนและยังไม่มีอุปกรณ์ → ข้าม
      if (d) nDev++;
      d = d || {};
      var row = emptyRow();
      row[1] = code; row[4] = fy; row[5] = smbQuarter_(m); row[6] = m;
      row[8] = d.CAUTI1||0; row[9] = d.CAUTI2||0; row[10] = d.VAP1||0; row[11] = d.VAP2||0;
      row[12] = d.HAP1||0; row[13] = d.HAP2||0; row[14] = d.CLABSI1||0; row[15] = d.CLABSI2||0;
      row[16] = d.BSI1||0; row[17] = d.BSI2||0; row[18] = d.BSI3||0; row[19] = d.BSI4||0;
      if (code === 'obw') row[21] = d.LB || 0;   // เด็กมีชีพ → คอลัมน์ V
      rows.push(row);
    });
  });
  // 3b) ต่อท้ายแถว HDU (หน่วยไตเทียม) แยกไต1/ไต2 ต่อเดือนที่มีข้อมูล
  months.forEach(function (m) {
    var h = hdu[m]; if (!h) return;
    nHdu++;
    var r1 = emptyRow();                       // ไต 1
    r1[1] = 'hdu1'; r1[4] = fy; r1[5] = smbQuarter_(m); r1[6] = m;
    r1[22] = h.HD1; r1[24] = h.CAPD; r1[35] = h.AVF1; r1[36] = h.PERM1; r1[37] = h.DLC1;
    r1[39] = h.TENCK; r1[40] = h.WPERM; r1[41] = h.WDLC; r1[42] = h.DPERM1; r1[43] = h.DDLC1;
    rows.push(r1);
    var r2 = emptyRow();                       // ไต 2
    r2[1] = 'hdu2'; r2[4] = fy; r2[5] = smbQuarter_(m); r2[6] = m;
    r2[22] = h.HD2; r2[35] = h.AVF2; r2[36] = h.PERM2; r2[37] = h.DLC2;
    r2[42] = h.DPERM2; r2[43] = h.DDLC2;       // ไต2: วันคาสาย Perm(V)/DLC(U)
    rows.push(r2);
  });
  // 3c) ต่อท้ายแถว SSI (eye/hip/knee/gyn) ต่อเดือนที่ OPR-2 มีข้อมูล — สูตรลิงก์สด
  //     ชนิด→คอลัมน์: eye=AE(idx30) hip=AF(31) knee=AG(32) gyn=AH(33)
  var SSI_TYPES = [['eye', 30], ['hip', 31], ['knee', 32], ['gyn', 33]];
  var ssiMonthList = Object.keys(ssiMonths).map(Number);
  ssiMonthList.sort(function (a, b) { return fmo.indexOf(a) - fmo.indexOf(b); });
  var nSsi = 0;
  ssiMonthList.forEach(function (m) {
    SSI_TYPES.forEach(function (t) {
      var row = emptyRow();
      var rN = rows.length + 2;               // แถวจริงในชีต
      row[1] = t[0]; row[4] = fy; row[5] = smbQuarter_(m); row[6] = m;
      row[t[1]] = "=IFERROR(INDEX('OPR-2-PostDC-" + fy + "'!$G:$R,MATCH($B" + rN +
                  ",'OPR-2-PostDC-" + fy + "'!$F:$F,0),$G" + rN + "),\"\")";
      rows.push(row);
      nSsi++;
    });
  });
  if (!rows.length) { ui.alert('ไม่มีแถวให้เขียน (ตรวจสอบวันนอน/แท็บหอ)'); return; }

  // ล้างข้อมูลเดิม (เก็บหัว) แล้วเขียนใหม่
  var lastCol = out.getLastColumn();
  if (out.getLastRow() > 1) out.getRange(2, 1, out.getLastRow() - 1, Math.max(lastCol, ROWW)).clearContent();

  out.getRange(2, 1, rows.length, ROWW).setValues(rows);

  // ใส่สูตร วันนอน (H) + op/แผล (Z,AA-AD) ให้ทุกแถว
  var fH = [], fOp = [];
  for (var i = 0; i < rows.length; i++) {
    var rN = i + 2;
    fH.push(["=IFERROR(INDEX('วันนอนจริง-" + fy + "'!$E:$P,MATCH($B" + rN + ",'วันนอนจริง-" + fy + "'!$C:$C,0),$G" + rN + "),\"\")"]);
    fOp.push([
      "=IFERROR(INDEX('OPR-1-" + fy + "'!$C:$N,MATCH($B" + rN + ",'OPR-1-" + fy + "'!$B:$B,0),$G" + rN + "),\"\")",
      "=IFERROR(SUMIFS(INDEX('OPR-1-" + fy + "'!$C:$N,0,$G" + rN + "),'OPR-1-" + fy + "'!$A:$A,$B" + rN + ",'OPR-1-" + fy + "'!$B:$B,1),\"\")",
      "=IFERROR(SUMIFS(INDEX('OPR-1-" + fy + "'!$C:$N,0,$G" + rN + "),'OPR-1-" + fy + "'!$A:$A,$B" + rN + ",'OPR-1-" + fy + "'!$B:$B,2),\"\")",
      "=IFERROR(SUMIFS(INDEX('OPR-1-" + fy + "'!$C:$N,0,$G" + rN + "),'OPR-1-" + fy + "'!$A:$A,$B" + rN + ",'OPR-1-" + fy + "'!$B:$B,3),\"\")",
      "=IFERROR(SUMIFS(INDEX('OPR-1-" + fy + "'!$C:$N,0,$G" + rN + "),'OPR-1-" + fy + "'!$A:$A,$B" + rN + ",'OPR-1-" + fy + "'!$B:$B,4),\"\")"
    ]);
  }
  out.getRange(2, 8, fH.length, 1).setFormulas(fH);     // H
  out.getRange(2, 26, fOp.length, 5).setFormulas(fOp);  // Z..AD (op + แผล1-4)

  // sum BSI (U, col 21) = สารน้ำวัน(R) + NSSวัน(T) ของแถวเดียวกัน
  var fBSI = [];
  for (var j = 0; j < rows.length; j++) { var r2 = j + 2; fBSI.push(["=R" + r2 + "+T" + r2]); }
  out.getRange(2, 21, fBSI.length, 1).setFormulas(fBSI);

  var mNames = {10:'ต.ค.',11:'พ.ย.',12:'ธ.ค.',1:'ม.ค.',2:'ก.พ.',3:'มี.ค.',
                4:'เม.ย.',5:'พ.ค.',6:'มิ.ย.',7:'ก.ค.',8:'ส.ค.',9:'ก.ย.'};
  ui.alert('รวมตัวหารปีงบ ' + fy + ' เสร็จแล้ว ✅\n' +
    'เขียน ' + rows.length + ' แถว · ' + months.length + ' เดือน (' +
    months.map(function (m) { return mNames[m] || m; }).join(', ') + ')\n' +
    'วันนอน/op = สูตรลิงก์สด (โผล่ทันทีจาก วันนอนจริง-' + fy + ' / OPR-1-' + fy + ')\n' +
    'อุปกรณ์ = ค่าจากแท็บหอ (' + nDev + ' แถวมีข้อมูลหัตถการ, ที่เหลือ = 0 รอตึกส่ง)\n' +
    'sum BSI = สารน้ำวัน+NSSวัน · เด็กมีชีพ ← obw · HDU ' + (nHdu * 2) + ' แถว (ไต1/ไต2 ← HDU)\n' +
    'SSI ' + nSsi + ' แถว (eye/hip/knee/gyn ← OPR-2-PostDC-' + fy + ', สูตรลิงก์สด)' +
    (warn.length ? '\n⚠️ ' + warn.join(' · ') : ''));
}

// ===================================================================
// สร้างเคส CAPD ติดเชื้อ (peritonitis/exit site) จาก HDU → ทะเบียน-1-<ปีงบ>
//   HDU: N=peritonitis, O=exit site (ยอดรวมรายเดือน) → กางเป็นแถวเคส
//   เคสที่สร้าง: HAI='ci' SITE='Infect CAPD'(peritonitis)/'Exsit site'(exit) Unit='capd'
//   (ค่า SITE ตรงกับ dropdown · แอป: Infect CAPD→กลุ่ม CAPD, Exsit site→กลุ่ม HD)
//   ติดป้าย HN='AUTO-HDU' เพื่อกดซ้ำแล้วลบของเดิมสร้างใหม่ (ไม่แตะเคสจริง)
//   ⚠️ เป็น "เคสนับยอด" ไม่มี HN/ชื่อจริง — ใช้ให้อัตรา CAPD ครบ
// ===================================================================
function smBuildCapdCases() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var fy = smCurrentFyBE_();
  var reg = ss.getSheetByName('ทะเบียน-1-' + fy);
  if (!reg) { ui.alert('ไม่พบแท็บ "ทะเบียน-1-' + fy + '"'); return; }

  // 1) อ่าน HDU N(peritonitis)/O(exit) ต่อเดือน เก็บล่าสุด
  var sh = ss.getSheetByName('HDU');
  if (!sh || sh.getLastRow() < 2) { ui.alert('ไม่พบข้อมูลแท็บ HDU'); return; }
  var rng = sh.getRange(2, 1, sh.getLastRow() - 1, 15).getValues(); // A..O
  var inf = {};
  rng.forEach(function (r) {
    var ts = r[0], m = SMB.MON[String(r[2]).trim()];
    if (!m || smbFyOf_(m, ts) !== fy) return;
    var cur = inf[m], tsNum = (ts instanceof Date) ? ts.getTime() : 0;
    if (cur && cur._ts > tsNum) return;
    inf[m] = { _ts: tsNum, peri: smbNum_(r[13]), exit: smbNum_(r[14]) }; // N=13, O=14
  });

  // 2) ลบแถว auto เดิม (HN='AUTO-HDU') จากล่างขึ้นบน (ไม่แตะเคสจริง)
  var last = reg.getLastRow(), nDel = 0;
  if (last >= 2) {
    var hns = reg.getRange(2, 8, last - 1, 1).getValues(); // คอลัมน์ H (HN)
    for (var i = hns.length - 1; i >= 0; i--) {
      if (String(hns[i][0]).trim() === 'AUTO-HDU') { reg.deleteRow(i + 2); nDel++; }
    }
  }

  // 3) กางเป็นแถวเคส (A..V = 22 คอลัมน์)
  var fmo = [10,11,12,1,2,3,4,5,6,7,8,9];
  var mlist = Object.keys(inf).map(Number).sort(function (a, b) { return fmo.indexOf(a) - fmo.indexOf(b); });
  function mkCase(m, site) {
    var a = []; for (var k = 0; k < 22; k++) a.push('');
    a[1] = 'capd';            // B Unit
    a[4] = fy;                // E Year
    a[5] = smbQuarter_(m);    // F Quater
    a[6] = m;                 // G Month
    a[7] = 'AUTO-HDU';        // H HN (ป้ายกำกับ)
    a[11] = '(auto HDU)';     // L ชื่อ
    a[20] = 'ci';             // U HAI
    a[21] = site;             // V SITE
    return a;
  }
  var outRows = [], nP = 0, nE = 0;
  mlist.forEach(function (m) {
    var d = inf[m];
    for (var i = 0; i < d.peri; i++) { outRows.push(mkCase(m, 'Infect CAPD')); nP++; }
    for (var j = 0; j < d.exit; j++) { outRows.push(mkCase(m, 'Exsit site')); nE++; }
  });
  if (!outRows.length) {
    ui.alert('ไม่พบเคส CAPD ติดเชื้อใน HDU ปีงบ ' + fy + (nDel ? '\n(ลบแถว auto เดิม ' + nDel + ' แถว)' : ''));
    return;
  }
  reg.getRange(reg.getLastRow() + 1, 1, outRows.length, 22).setValues(outRows);
  ui.alert('สร้างเคส CAPD ติดเชื้อจาก HDU ปีงบ ' + fy + ' ✅\n' +
    'peritonitis ' + nP + ' เคส · exit site ' + nE + ' เคส (รวม ' + outRows.length + ')\n' +
    (nDel ? 'ลบแถว auto เดิม ' + nDel + ' แถวก่อนสร้างใหม่\n' : '') +
    'ติดป้าย HN=AUTO-HDU · HAI=ci · SITE=Infect CAPD/Exsit site (กดซ้ำได้ ไม่แตะเคสจริง)');
}

var SM_TITLES = /^(นาย|นางสาว|น\.?ส\.?|นาง|ด\.?ช\.?|ด\.?ญ\.?|เด็กชาย|เด็กหญิง|พระ|สามเณร|ว่าที่ร\.?ต\.?)/;
function smName_(s) {
  var t = String(s == null ? '' : s).trim();
  // ตัดคำนำหน้าออก (วนเผื่อซ้อน เช่น "พระ ...") แล้วลบช่องว่าง/จุด
  for (var i = 0; i < 2; i++) t = t.replace(SM_TITLES, '').trim();
  return t.toLowerCase().replace(/[\s.\-]/g, '');
}
function smHn_(s) { return String(s == null ? '' : s).replace(/\D/g, '').replace(/^0+/, ''); }
// normalize หน่วย/หอ: ตัดช่องว่าง/จุด/ขีด แล้ว lowercase (mmw = MMW)
function smUnit_(s) { return String(s == null ? '' : s).trim().toLowerCase().replace(/[\s.\-]/g, ''); }
// หาดัชนีคอลัมน์ "แรก" ที่ชื่อตรง (เผื่อหัวคอลัมน์ซ้ำ เช่น "หน่วย" มี 2 ช่อง)
function smColFirst_(sheet, header) {
  var hs = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var target = String(header).toLowerCase().replace(/[\s.]/g, '');
  for (var i = 0; i < hs.length; i++) { if (String(hs[i]).trim().toLowerCase().replace(/[\s.]/g, '') === target) return i; }
  return -1;
}

function smHeaderMap_(sheet) {
  var hs = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var map = {};
  hs.forEach(function (h, i) { var k = String(h).trim(); if (k) { map[k] = i; map[k.toLowerCase().replace(/[\s.]/g, '')] = i; } });
  return map;
}
function smCol_(map, header) {
  if (!header) return -1;
  if (map[header] !== undefined) return map[header];
  var n = header.toLowerCase().replace(/[\s.]/g, '');
  return map[n] !== undefined ? map[n] : -1;
}

// ปีงบปัจจุบัน (ไทย เริ่ม ต.ค.)
function smCurrentFyBE_() { var d = new Date(); var be = d.getFullYear() + 543; return (d.getMonth() + 1) >= 10 ? be + 1 : be; }
// รายชื่อแท็บทะเบียนที่ "มีจริง" ตั้งแต่ปีถัดไปลงถึงปีเก่าสุด (+ เผื่อแท็บชื่อเดิมไม่มีปี)
function smRegisterSheets_(ss) {
  var out = [], seen = {}, cur = smCurrentFyBE_();
  for (var y = cur + 1; y >= SM.REC_EARLIEST; y--) {
    var nm = SM.REC_PREFIX + y, sh = ss.getSheetByName(nm);
    if (sh && !seen[nm]) { out.push({ name: nm, sheet: sh }); seen[nm] = true; }
  }
  var base = ss.getSheetByName('ทะเบียน-1');
  if (base && !seen['ทะเบียน-1']) out.push({ name: 'ทะเบียน-1', sheet: base });
  return out;
}

function smMatchSurveillance() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var regs = smRegisterSheets_(ss);
  if (!regs.length) { ui.alert('ไม่พบแท็บทะเบียน (ทะเบียน-1-<ปี>)\nแท็บที่มีในไฟล์นี้:\n' + ss.getSheets().map(function (s) { return '• ' + s.getName(); }).join('\n')); return; }

  // ---- เปิดไฟล์ฟอร์มอ้างอิง (ข้ามไฟล์) ----
  var refSS;
  try { refSS = SpreadsheetApp.openById(SM.REF_FILE_ID); }
  catch (e) { ui.alert('เปิดไฟล์ฟอร์มอ้างอิงไม่ได้ — ตรวจสอบว่าบัญชีนี้มีสิทธิ์เข้าถึงไฟล์\n' + e); return; }
  var ref = refSS.getSheetByName(SM.REF_SHEET);
  if (!ref) { ui.alert('ไม่พบแท็บ "' + SM.REF_SHEET + '" ในไฟล์ฟอร์ม'); return; }

  // ---- สร้างชุดกุญแจจากฟอร์ม (HN + ชื่อ + หน่วย) ครั้งเดียว ----
  var rMap = smHeaderMap_(ref);
  var ciName = smCol_(rMap, SM.REF_FULLNAME), ciHn = smCol_(rMap, SM.REF_HN), ciDx = smCol_(rMap, SM.REF_DX);
  var ciUnit = smColFirst_(ref, SM.REF_UNIT);   // คอลัมน์ "หน่วย" แรกในฟอร์ม
  if (ciName < 0 && ciHn < 0) { ui.alert('ฟอร์มไม่พบคอลัมน์ ชื่อ-สกุล/HN'); return; }
  if (SM.MATCH_UNIT && ciUnit < 0) { ui.alert('เปิดเงื่อนไขหน่วยไว้ แต่ฟอร์มไม่พบคอลัมน์ "' + SM.REF_UNIT + '"'); return; }
  var rLast = ref.getLastRow(), keysAny = {}, keysUnit = {}, refCnt = 0;
  if (rLast > 1) {
    var rData = ref.getRange(2, 1, rLast - 1, ref.getLastColumn()).getValues();
    rData.forEach(function (row) {
      if (SM.REF_ONLY_HAI && ciDx >= 0 && String(row[ciDx]).trim().toLowerCase().replace(/\s/g, '') !== 'hai') return;
      var nm = ciName >= 0 ? smName_(row[ciName]) : '', hn = ciHn >= 0 ? smHn_(row[ciHn]) : '';
      if (!nm && !hn) return;
      var u = ciUnit >= 0 ? smUnit_(row[ciUnit]) : '';
      if (hn) { keysAny['hn:' + hn] = true; if (u) keysUnit['hn:' + hn + '|' + u] = true; }
      if (nm) { keysAny['nm:' + nm] = true; if (u) keysUnit['nm:' + nm + '|' + u] = true; }
      refCnt++;
    });
  }

  // ---- วนทุกแท็บทะเบียน เขียนผล 3 สถานะ ----
  var tR = 0, tW = 0, tN = 0, tS = 0, lines = [], warn = [];
  regs.forEach(function (R) {
    var rec = R.sheet, mMap = smHeaderMap_(rec);
    var cN = smCol_(mMap, SM.REC_NAME), cS = smCol_(mMap, SM.REC_SURNAME), cH = smCol_(mMap, SM.REC_HN), cOut = smCol_(mMap, SM.REC_OUT);
    var cU = smCol_(mMap, SM.REC_UNIT);
    if (cOut < 0) { warn.push(R.name + ': ไม่พบคอลัมน์ "' + SM.REC_OUT + '"'); return; }
    if (SM.MATCH_UNIT && cU < 0) { warn.push(R.name + ': ไม่พบคอลัมน์ "' + SM.REC_UNIT + '"'); return; }
    var mLast = rec.getLastRow();
    if (mLast < 2) { lines.push(R.name + ': (ว่าง)'); return; }
    var mData = rec.getRange(2, 1, mLast - 1, rec.getLastColumn()).getValues();
    var out = [], right = 0, wrong = 0, none = 0, skip = 0;
    mData.forEach(function (row) {
      var nm = smName_((cN >= 0 ? row[cN] : '') + (cS >= 0 ? row[cS] : '')), hn = cH >= 0 ? smHn_(row[cH]) : '';
      if (!nm && !hn) { out.push([row[cOut]]); skip++; return; }  // ข้ามบรรทัดต่อ (ไม่มีชื่อ/HN)
      var reportedAny = (hn && keysAny['hn:' + hn]) || (nm && keysAny['nm:' + nm]);
      if (!reportedAny) { if (SM.WRITE_NO) { out.push([SM.OUT_NONE]); none++; } else { out.push([row[cOut]]); } return; }
      if (!SM.MATCH_UNIT) { out.push([SM.OUT_RIGHT]); right++; return; }
      var ru = cU >= 0 ? smUnit_(row[cU]) : '';
      var unitOk = ru && ((hn && keysUnit['hn:' + hn + '|' + ru]) || (nm && keysUnit['nm:' + nm + '|' + ru]));
      if (unitOk) { out.push([SM.OUT_RIGHT]); right++; } else { out.push([SM.OUT_WRONG]); wrong++; }
    });
    rec.getRange(2, cOut + 1, out.length, 1).setValues(out);
    tR += right; tW += wrong; tN += none; tS += skip;
    lines.push(R.name + ': ตรง ' + right + ' · ไม่ตรง ' + wrong + ' · ไม่รายงาน ' + none);
  });

  ui.alert('จับคู่เสร็จแล้ว ✅  (แท็บที่แมพ: ' + regs.length + ')\nรายการในฟอร์ม: ' + refCnt +
    '\n' + lines.join('\n') +
    '\n────────\nรวม: รายงานแล้วตรง ' + tR + ' · ไม่ตรง ' + tW + ' · ไม่รายงาน ' + tN + ' · ข้าม ' + tS +
    '\nกุญแจ: HN หรือ ชื่อ+สกุล' + (SM.MATCH_UNIT ? ' + หน่วยต้องตรง (Unit ↔ ' + SM.REF_UNIT + ')' : '') +
    (SM.REF_ONLY_HAI ? '\n(นับเฉพาะ ผลการวินิจฉัย = HAI)' : '') +
    (warn.length ? '\n⚠️ ข้าม: ' + warn.join(' · ') : ''));
}

// ========================================================================
// จับคู่ "ผลการวินิจฉัย" (ฟอร์มสงสัย ICWN) ให้ตรงกับคอลัมน์ "HAI" ในทะเบียน-1
//   - สร้างชุดกุญแจ (HN / ชื่อ+สกุล) จากเคสในทะเบียนที่ HAI = 'hai'
//   - วนทุกแถวในฟอร์ม: เจอ → 'HAI', ไม่เจอ → 'No HAI' (เขียนลงคอลัมน์ ผลการวินิจฉัย)
// ========================================================================
function smMatchResult() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var regs = smRegisterSheets_(ss);
  if (!regs.length) { ui.alert('ไม่พบแท็บทะเบียน (ทะเบียน-1-<ปี>)\nแท็บที่มีในไฟล์นี้:\n' + ss.getSheets().map(function (s) { return '• ' + s.getName(); }).join('\n')); return; }

  // ---- สร้างชุดกุญแจ HAI จากทุกแท็บทะเบียน (เคสที่ HAI = 'hai') ----
  var haiKeys = {}, haiCnt = 0, warn = [];
  regs.forEach(function (R) {
    var rec = R.sheet, mMap = smHeaderMap_(rec);
    var cN = smCol_(mMap, SM.REC_NAME), cS = smCol_(mMap, SM.REC_SURNAME), cH = smCol_(mMap, SM.REC_HN), cHai = smCol_(mMap, SM.REC_HAI);
    if (cHai < 0) { warn.push(R.name + ': ไม่พบคอลัมน์ "' + SM.REC_HAI + '"'); return; }
    var mLast = rec.getLastRow();
    if (mLast < 2) return;
    var mData = rec.getRange(2, 1, mLast - 1, rec.getLastColumn()).getValues();
    mData.forEach(function (row) {
      if (String(row[cHai]).trim().toLowerCase() !== String(SM.REC_HAI_VAL).toLowerCase()) return;  // เฉพาะเคส HAI
      var nm = smName_((cN >= 0 ? row[cN] : '') + (cS >= 0 ? row[cS] : '')), hn = cH >= 0 ? smHn_(row[cH]) : '';
      if (hn) haiKeys['hn:' + hn] = true;
      if (nm) haiKeys['nm:' + nm] = true;
      haiCnt++;
    });
  });

  // ---- เปิดฟอร์มสงสัย (ข้ามไฟล์) แล้ววนเขียน ผลการวินิจฉัย ----
  var refSS;
  try { refSS = SpreadsheetApp.openById(SM.REF_FILE_ID); }
  catch (e) { ui.alert('เปิดไฟล์ฟอร์มอ้างอิงไม่ได้ — ตรวจสอบสิทธิ์เข้าถึง\n' + e); return; }
  var ref = refSS.getSheetByName(SM.REF_SHEET);
  if (!ref) { ui.alert('ไม่พบแท็บ "' + SM.REF_SHEET + '" ในไฟล์ฟอร์ม'); return; }
  var rMap = smHeaderMap_(ref);
  var ciName = smCol_(rMap, SM.REF_FULLNAME), ciHn = smCol_(rMap, SM.REF_HN), ciOut = smColFirst_(ref, SM.REF_DX);
  if (ciOut < 0) { ui.alert('ฟอร์มไม่พบคอลัมน์ "' + SM.REF_DX + '"'); return; }
  if (ciName < 0 && ciHn < 0) { ui.alert('ฟอร์มไม่พบคอลัมน์ ชื่อ-สกุล/HN'); return; }
  var rLast = ref.getLastRow();
  if (rLast < 2) { ui.alert('ฟอร์มไม่มีข้อมูล'); return; }

  var rData = ref.getRange(2, 1, rLast - 1, ref.getLastColumn()).getValues();
  var out = [], hai = 0, no = 0, skip = 0;
  rData.forEach(function (row) {
    var nm = ciName >= 0 ? smName_(row[ciName]) : '', hn = ciHn >= 0 ? smHn_(row[ciHn]) : '';
    if (!nm && !hn) { out.push([row[ciOut]]); skip++; return; }   // ไม่มีชื่อ/HN → คงค่าเดิม
    var hit = (hn && haiKeys['hn:' + hn]) || (nm && haiKeys['nm:' + nm]);
    if (hit) { out.push([SM.RES_HAI]); hai++; } else { out.push([SM.RES_NO]); no++; }
  });
  ref.getRange(2, ciOut + 1, out.length, 1).setValues(out);

  ui.alert('จับคู่ผลการวินิจฉัยเสร็จแล้ว ✅  (แท็บทะเบียนที่รวม: ' + regs.length + ')' +
    '\nเคส HAI ในทะเบียน (รวมทุกปี): ' + haiCnt +
    '\nเขียน "' + SM.RES_HAI + '": ' + hai + '  ·  "' + SM.RES_NO + '": ' + no + '  ·  ข้าม: ' + skip +
    '\nกุญแจ: HN หรือ ชื่อ+สกุล (ตัดคำนำหน้า/ช่องว่าง)' +
    (warn.length ? '\n⚠️ ข้าม: ' + warn.join(' · ') : ''));
}
