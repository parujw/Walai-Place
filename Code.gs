// ============================================================
// Wilai Place — Google Apps Script v2
// วิไลเพลส — ระบบจัดการอสังหาริมทรัพย์
// ============================================================

const TZ = 'Asia/Bangkok';
const PHONE = '625055446';
const ADDRESS = 'กรุงเทพมหานคร';

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('วิไลเพลส')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ─── Sheet helpers ──────────────────────────────────────────

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function getSheet(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh) throw new Error('ไม่พบ sheet: ' + name);
  return sh;
}

function sheetToObjects(sheetName) {
  const sh = getSheet(sheetName);
  const data = sh.getDataRange().getValues();
  if (data.length < 2) return [];
  const headers = data[0];
  return data.slice(1).filter(r => r[0] !== '' && r[0] !== null).map(r => {
    const obj = {};
    headers.forEach((h, i) => {
      obj[h] = r[i] instanceof Date
        ? Utilities.formatDate(r[i], TZ, 'dd/MM/yyyy')
        : (r[i] === null || r[i] === undefined ? '' : r[i]);
    });
    return obj;
  });
}

function appendRow(sheetName, rowObj) {
  const sh = getSheet(sheetName);
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  sh.appendRow(headers.map(h => rowObj[h] !== undefined ? rowObj[h] : ''));
}

function updateRow(sheetName, idCol, idVal, updateObj) {
  const sh = getSheet(sheetName);
  const data = sh.getDataRange().getValues();
  const headers = data[0];
  const idIdx = headers.indexOf(idCol);
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idIdx]) === String(idVal)) {
      Object.entries(updateObj).forEach(([k, v]) => {
        const ci = headers.indexOf(k);
        if (ci >= 0) sh.getRange(i + 1, ci + 1).setValue(v);
      });
      return;
    }
  }
}

// ─── Date utils ────────────────────────────────────────────

function nowBKK() { return new Date(new Date().toLocaleString('en-US', { timeZone: TZ })); }
function todayBKK() { return Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy'); }
function yearMonthBKK() { return Utilities.formatDate(new Date(), TZ, 'yyyyMM'); }
function monthLabelBKK() {
  const months = ['มกราคม','กุมภาพันธ์','มีนาคม','เมษายน','พฤษภาคม','มิถุนายน','กรกฎาคม','สิงหาคม','กันยายน','ตุลาคม','พฤศจิกายน','ธันวาคม'];
  const d = new Date();
  return months[d.getMonth()] + ' ' + (d.getFullYear() + 543);
}

// ─── Sequence ──────────────────────────────────────────────

function nextSeq(seqName) {
  const sh = getSheet('ตั้งค่า');
  const data = sh.getDataRange().getValues();
  for (let i = 0; i < data.length; i++) {
    if (data[i][0] === seqName) {
      const next = (Number(data[i][1]) || 0) + 1;
      sh.getRange(i + 1, 2).setValue(next);
      return String(next).padStart(4, '0');
    }
  }
  return '0001';
}

function makeReceiptNo()  { return 'WLP-'     + yearMonthBKK() + '-' + nextSeq('seq_receipt'); }
function makeBillNo()     { return 'BILL-'    + yearMonthBKK() + '-' + nextSeq('seq_bill'); }
function makeInvNo()      { return 'INV-WLP-' + yearMonthBKK() + '-' + nextSeq('seq_invoice'); }
function makeMaintNo()    { return 'MNT-'     + yearMonthBKK() + '-' + nextSeq('seq_maintenance'); }

// ─── Init (single call on app load) ───────────────────────

function getInitData() {
  try {
    return {
      ok: true,
      dashboard: getDashboard(),
      rooms: getRooms(),
    };
  } catch(e) { return { ok: false, error: e.message }; }
}

// ─── Dashboard ─────────────────────────────────────────────

function getDashboard() {
  try {
    const rooms    = sheetToObjects('ห้อง');
    const bills    = sheetToObjects('บิล');
    const expenses = sheetToObjects('ค่าใช้จ่าย');
    const maint    = sheetToObjects('ซ่อมบำรุง');

    const roomStats = { total: rooms.length, occupied: 0, vacant: 0, cleaning: 0, maintenance: 0, reserved: 0 };
    rooms.forEach(r => {
      const s = r['สถานะ'];
      if (s === 'มีผู้เช่า') roomStats.occupied++;
      else if (s === 'ว่าง') roomStats.vacant++;
      else if (s === 'ทำความสะอาด') roomStats.cleaning++;
      else if (s === 'ซ่อมบำรุง') roomStats.maintenance++;
      else if (s === 'จอง') roomStats.reserved++;
    });

    let received = 0, outstanding = 0, overdueCount = 0;
    bills.forEach(b => {
      received   += Number(b['ยอดชำระ']) || 0;
      outstanding += Number(b['ยอดค้าง']) || 0;
      if (b['สถานะ'] === 'เกินกำหนด') overdueCount++;
    });

    const ym = yearMonthBKK();
    const thaiYear = String(Number(ym.slice(0,4)) + 543);
    const thaiMonth = ym.slice(4,6);
    const expTotal = expenses.filter(e => {
      const parts = String(e['วันที่']).split('/');
      return parts.length === 3 && parts[1].padStart(2,'0') === thaiMonth && parts[2] === thaiYear;
    }).reduce((s, e) => s + (Number(e['จำนวนเงิน']) || 0), 0);

    const pendingMaint = maint.filter(m => !['เสร็จสิ้น','ยกเลิก','Completed','Cancelled'].includes(m['สถานะ'])).length;

    return {
      ok: true,
      today: todayBKK(),
      monthLabel: monthLabelBKK(),
      rooms: roomStats,
      finance: { received, outstanding, expenses: expTotal, net: received - expTotal },
      alerts: { overdueCount, pendingMaint },
    };
  } catch(e) { return { ok: false, error: e.message }; }
}

// ─── Rooms ─────────────────────────────────────────────────

function getRooms() {
  try { return { ok: true, data: sheetToObjects('ห้อง') }; }
  catch(e) { return { ok: false, error: e.message }; }
}

function updateRoomStatus(roomNo, status) {
  try {
    updateRow('ห้อง', 'ห้อง', roomNo, { 'สถานะ': status });
    return { ok: true };
  } catch(e) { return { ok: false, error: e.message }; }
}

// ─── Tenants ───────────────────────────────────────────────

function getTenants() {
  try { return { ok: true, data: sheetToObjects('ผู้เช่า') }; }
  catch(e) { return { ok: false, error: e.message }; }
}

function getActiveTenants() {
  try {
    const all = sheetToObjects('ผู้เช่า');
    return { ok: true, data: all.filter(t => t['สถานะ'] === 'Active') };
  } catch(e) { return { ok: false, error: e.message }; }
}

// Look up tenant data for a room (for auto-fill billing)
function getTenantByRoom(roomNo) {
  try {
    const tenants = sheetToObjects('ผู้เช่า');
    const t = tenants.find(t => String(t['ห้อง']) === String(roomNo) && t['สถานะ'] === 'Active');
    if (!t) return { ok: false, error: 'ไม่พบผู้เช่า' };
    return { ok: true, data: t };
  } catch(e) { return { ok: false, error: e.message }; }
}

function addTenant(data) {
  try {
    const tenants = sheetToObjects('ผู้เช่า');
    const nextId = 'T' + String(tenants.length + 1).padStart(4, '0');
    appendRow('ผู้เช่า', {
      'รหัส': nextId,
      'ชื่อ-นามสกุล': data.name, 'ชื่อเล่น': data.nickname || '',
      'โทรศัพท์': data.phone || '', 'LINE': data.line || '',
      'ห้อง': data.room, 'เลขบัตร': data.idCard || '',
      'เริ่มสัญญา': data.startDate, 'สิ้นสุดสัญญา': data.endDate,
      'ค่าเช่า': data.rent, 'ค่าประกัน': data.deposit || 0,
      'ค่าล่วงหน้า': data.advance || 0,
      'ค่าไฟ/หน่วย': data.elecRate || 8, 'ค่าน้ำ/หน่วย': data.waterRate || 20,
      'ค่าอินเทอร์เน็ต': data.internet || 0, 'ค่าเช่าแอร์': data.acFee || 500,
      'ค่าที่จอดรถ': data.parking || 0, 'วันครบกำหนด': data.dueDay || 5,
      'สถานะ': 'Active', 'ผู้ติดต่อฉุกเฉิน': data.emergency || '', 'หมายเหตุ': data.notes || '',
    });
    updateRow('ห้อง', 'ห้อง', data.room, {
      'ผู้เช่าปัจจุบัน': data.name, 'โทรศัพท์ผู้เช่า': data.phone || '',
      'สัญญาหมด': data.endDate, 'สถานะ': 'มีผู้เช่า',
    });
    return { ok: true, id: nextId };
  } catch(e) { return { ok: false, error: e.message }; }
}

// ─── Bills ─────────────────────────────────────────────────

function getBills() {
  try { return { ok: true, data: sheetToObjects('บิล') }; }
  catch(e) { return { ok: false, error: e.message }; }
}

function addBill(data) {
  try {
    const billNo = makeBillNo();
    const invNo  = makeInvNo();

    const elecPrev  = Number(data.elecPrev)  || 0;
    const elecCurr  = Number(data.elecCurr)  || 0;
    const elecRate  = Number(data.elecRate)  || 8;
    const elecUsage = Math.max(0, elecCurr - elecPrev);
    const elecCharge = elecUsage * elecRate;

    const waterPrev   = Number(data.waterPrev)  || 0;
    const waterCurr   = Number(data.waterCurr)  || 0;
    const waterRate   = Number(data.waterRate)  || 20;
    const waterUsage  = Math.max(0, waterCurr - waterPrev);
    const waterCharge = waterUsage * waterRate;

    const rent        = Number(data.rent)        || 0;
    const internet    = Number(data.internet)    || 0;
    const acFee       = Number(data.acFee)       || 0;
    const parking     = Number(data.parking)     || 0;
    const other       = Number(data.other)       || 0;
    const prevBalance = Number(data.prevBalance) || 0;
    const discount    = Number(data.discount)    || 0;

    const total = rent + elecCharge + waterCharge + internet + acFee + parking + other + prevBalance - discount;

    // Due date
    const settings = sheetToObjects('ตั้งค่า');
    const dueDaySetting = settings.find(s => s['key'] === 'payment_due_day');
    const dueDay = dueDaySetting ? (Number(dueDaySetting['value']) || 5) : 5;
    const now = nowBKK();
    const due = new Date(now.getFullYear(), now.getMonth(), dueDay);
    if (due < now) due.setMonth(due.getMonth() + 1);
    const dueDateStr = Utilities.formatDate(due, TZ, 'dd/MM/yyyy');

    appendRow('บิล', {
      'เลขที่บิล': billNo, 'เลขที่ใบแจ้งหนี้': invNo,
      'รอบบิล': yearMonthBKK(), 'วันที่ออก': todayBKK(),
      'ห้อง': data.room, 'ผู้เช่า': data.tenant || '',
      'ค่าเช่า': rent,
      'มิเตอร์ไฟก่อน': elecPrev, 'มิเตอร์ไฟหลัง': elecCurr,
      'หน่วยไฟ': elecUsage, 'อัตราค่าไฟ': elecRate, 'ค่าไฟ': elecCharge,
      'มิเตอร์น้ำก่อน': waterPrev, 'มิเตอร์น้ำหลัง': waterCurr,
      'หน่วยน้ำ': waterUsage, 'อัตราค่าน้ำ': waterRate, 'ค่าน้ำ': waterCharge,
      'ค่าอินเทอร์เน็ต': internet, 'ค่าเช่าแอร์': acFee,
      'ค่าที่จอดรถ': parking, 'ค่าอื่นๆ': other,
      'ยอดค้างเดิม': prevBalance, 'ส่วนลด': discount,
      'ยอดรวม': total, 'ยอดชำระ': 0, 'ยอดค้าง': total,
      'วันครบกำหนด': dueDateStr, 'วันชำระ': '', 'วิธีชำระ': '',
      'สถานะ': 'ยังไม่ชำระ',
      'ผู้จัดทำ': data.preparedBy || 'ผู้จัดการ', 'หมายเหตุ': data.notes || '',
    });

    return { ok: true, billNo, invNo, total };
  } catch(e) { return { ok: false, error: e.message }; }
}

function payBill(billNo, amount, method, bankRef) {
  try {
    const sh = getSheet('บิล');
    const data = sh.getDataRange().getValues();
    const h = data[0];
    const col = k => h.indexOf(k);

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][col('เลขที่บิล')]) === String(billNo)) {
        const total    = Number(data[i][col('ยอดรวม')]) || 0;
        const prevPaid = Number(data[i][col('ยอดชำระ')]) || 0;
        const newPaid  = prevPaid + Number(amount);
        const balance  = Math.max(0, total - newPaid);
        const status   = balance <= 0 ? 'ชำระแล้ว' : 'ชำระบางส่วน';

        sh.getRange(i+1, col('ยอดชำระ')+1).setValue(newPaid);
        sh.getRange(i+1, col('ยอดค้าง')+1).setValue(balance);
        sh.getRange(i+1, col('สถานะ')+1).setValue(status);
        sh.getRange(i+1, col('วิธีชำระ')+1).setValue(method || '');
        sh.getRange(i+1, col('วันชำระ')+1).setValue(todayBKK());

        const receiptNo = makeReceiptNo();
        appendRow('การชำระ', {
          'เลขที่ใบเสร็จ': receiptNo, 'วันที่': todayBKK(),
          'ห้อง': data[i][col('ห้อง')],
          'ผู้เช่า': data[i][col('ผู้เช่า')],
          'จำนวนเงิน': amount, 'วิธีชำระ': method || '',
          'อ้างอิงธนาคาร': bankRef || '',
          'เลขที่บิล': billNo, 'หมายเหตุ': '',
        });
        return { ok: true, receiptNo, balance };
      }
    }
    return { ok: false, error: 'ไม่พบบิล: ' + billNo };
  } catch(e) { return { ok: false, error: e.message }; }
}

// Quick payment without bill
function recordPayment(data) {
  try {
    const receiptNo = makeReceiptNo();
    appendRow('การชำระ', {
      'เลขที่ใบเสร็จ': receiptNo, 'วันที่': todayBKK(),
      'ห้อง': data.room, 'ผู้เช่า': data.tenant || '',
      'จำนวนเงิน': data.amount, 'วิธีชำระ': data.method || '',
      'อ้างอิงธนาคาร': data.bankRef || '',
      'เลขที่บิล': '', 'หมายเหตุ': data.notes || '',
    });
    return { ok: true, receiptNo };
  } catch(e) { return { ok: false, error: e.message }; }
}

function getPayments() {
  try { return { ok: true, data: sheetToObjects('การชำระ') }; }
  catch(e) { return { ok: false, error: e.message }; }
}

// ─── Invoice HTML (view) ───────────────────────────────────────

const QR_PROMPTPAY = "data:image/jpeg;base64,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";

function getInvoice(billNo) {
  try {
    const bills = sheetToObjects('บิล');
    const bill = bills.find(b => b['เลขที่บิล'] === billNo || b['เลขที่ใบแจ้งหนี้'] === billNo);
    if (!bill) return { ok: false, error: 'ไม่พบบิล: ' + billNo };

    const thb = n => Number(n || 0).toLocaleString('th-TH');
    const showIf = (val, label) => Number(val || 0) !== 0
      ? `<tr><td>${label}</td><td style="text-align:right">${thb(val)}</td></tr>` : '';

    const statusColor = bill['สถานะ'] === 'ชำระแล้ว' ? '#15803d' : '#b91c1c';
    const statusBg    = bill['สถานะ'] === 'ชำระแล้ว' ? '#dcfce7' : '#fee2e2';

    const html = `<!DOCTYPE html>
<html lang="th">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<link href="https://fonts.googleapis.com/css2?family=Sarabun:wght@400;500;600;700;800&display=swap" rel="stylesheet">
<title>${bill['เลขที่ใบแจ้งหนี้']}</title>
<style>
*{box-sizing:border-box;margin:0;padding:0}
body{font-family:'Sarabun',Tahoma,sans-serif;font-size:14px;background:#f3f4f6;color:#1f2937}
.page{max-width:680px;margin:24px auto;background:#fff;padding:32px;border-radius:12px;box-shadow:0 4px 24px rgba(0,0,0,.12)}
.header{display:flex;justify-content:space-between;align-items:flex-start;padding-bottom:16px;border-bottom:3px solid #dc8f2a;margin-bottom:20px}
.brand h1{font-size:20px;font-weight:800;color:#dc8f2a}
.brand p{font-size:12px;color:#6b7280;margin-top:2px}
.inv-meta{text-align:right}.inv-no{font-size:16px;font-weight:700}
.inv-meta p{font-size:12px;color:#6b7280;margin-top:3px}
.status{display:inline-block;padding:4px 12px;border-radius:999px;font-size:12px;font-weight:700;background:${statusBg};color:${statusColor};margin-top:6px}
.two{display:grid;grid-template-columns:1fr 1fr;gap:12px;margin:16px 0}
.box{background:#f9fafb;border-radius:8px;padding:12px}
.box h3{font-size:10px;font-weight:700;color:#9ca3af;text-transform:uppercase;letter-spacing:.05em;margin-bottom:8px}
.box-row{display:flex;justify-content:space-between;font-size:13px;padding:2px 0}
.box-row .l{color:#6b7280}.box-row .v{font-weight:600}
table{width:100%;border-collapse:collapse;font-size:13px;margin:12px 0}
thead th{background:#dc8f2a;color:#fff;padding:8px 6px;font-weight:600;font-size:12px}
tbody td{padding:7px 8px;border-bottom:1px solid #f3f4f6}
tbody tr:last-child td{border-bottom:none}
.total-section{border-top:2px solid #dc8f2a;padding-top:10px;text-align:right}
.total-label{font-size:15px;font-weight:700;color:#dc8f2a}
.total-amount{font-size:24px;font-weight:800;color:#dc8f2a}
.qr-section{display:flex;align-items:center;gap:16px;margin-top:16px;padding:14px;background:#f0fdf4;border-radius:10px;border:1px solid #bbf7d0}
.qr-section img{width:120px;border-radius:6px;flex-shrink:0}
.qr-text h4{font-size:13px;font-weight:700;color:#15803d;margin-bottom:6px}
.qr-text p{font-size:12px;color:#374151;line-height:1.6}
.note{margin-top:14px;padding:12px;background:#fdf8f0;border-left:4px solid #dc8f2a;border-radius:4px;font-size:12px;color:#4b5563;line-height:1.6}
.sigs{display:grid;grid-template-columns:1fr 1fr;gap:60px;margin-top:28px}
.sig{text-align:center}
.sig .line{border-top:1px solid #9ca3af;padding-top:6px;font-size:12px;color:#6b7280;margin-top:48px}
.print-btn{position:fixed;bottom:20px;right:20px;background:#dc8f2a;color:#fff;border:none;padding:12px 20px;border-radius:12px;font-size:14px;font-family:'Sarabun',Tahoma,sans-serif;font-weight:700;cursor:pointer;box-shadow:0 4px 12px rgba(220,143,42,.4)}
@media print{.print-btn{display:none}body{background:#fff}.page{box-shadow:none;margin:0;border-radius:0;padding:20px}}
</style>
</head>
<body>
<button class="print-btn" onclick="window.print()">🖨️ พิมพ์</button>
<div class="page">
  <div class="header">
    <div class="brand">
      <h1>WILAI PLACE / วิไลเพลส</h1>
      <p>${ADDRESS} · โทร ${PHONE}</p>
      <p style="margin-top:4px;font-weight:600">ใบแจ้งหนี้ / INVOICE</p>
    </div>
    <div class="inv-meta">
      <div class="inv-no">${bill['เลขที่ใบแจ้งหนี้'] || ''}</div>
      <p>วันที่ออก: ${bill['วันที่ออก'] || ''}</p>
      <p>รอบบิล: ${bill['รอบบิล'] || ''}</p>
      <p>ครบกำหนด: ${bill['วันครบกำหนด'] || ''}</p>
      <span class="status">${bill['สถานะ'] || ''}</span>
    </div>
  </div>
  <div class="two">
    <div class="box">
      <h3>ข้อมูลผู้เช่า</h3>
      <div class="box-row"><span class="l">ชื่อ-นามสกุล</span><span class="v">${bill['ผู้เช่า'] || '-'}</span></div>
      <div class="box-row"><span class="l">เลขที่ห้อง</span><span class="v">ห้อง ${bill['ห้อง'] || ''}</span></div>
    </div>
    <div class="box">
      <h3>สรุปการชำระ</h3>
      <div class="box-row"><span class="l">ยอดรวม</span><span class="v">฿${thb(bill['ยอดรวม'])}</span></div>
      <div class="box-row"><span class="l">ชำระแล้ว</span><span class="v" style="color:#15803d">฿${thb(bill['ยอดชำระ'])}</span></div>
      <div class="box-row"><span class="l">คงค้าง</span><span class="v" style="color:${statusColor}">฿${thb(bill['ยอดค้าง'])}</span></div>
      ${bill['วันชำระ'] ? `<div class="box-row"><span class="l">วันชำระ</span><span class="v">${bill['วันชำระ']}</span></div>` : ''}
    </div>
  </div>
  <table>
    <thead><tr><th>รายการ</th><th style="text-align:right;width:110px">จำนวน (฿)</th></tr></thead>
    <tbody>
      <tr><td>ค่าเช่าห้อง</td><td style="text-align:right">${thb(bill['ค่าเช่า'])}</td></tr>
      ${Number(bill['ค่าไฟ']||0)>0?`<tr><td>ค่าไฟฟ้า (${bill['มิเตอร์ไฟก่อน']}→${bill['มิเตอร์ไฟหลัง']} = ${bill['หน่วยไฟ']} หน่วย × ${bill['อัตราค่าไฟ']} บาท)</td><td style="text-align:right">${thb(bill['ค่าไฟ'])}</td></tr>`:''}
      ${Number(bill['ค่าน้ำ']||0)>0?`<tr><td>ค่าน้ำ (${bill['มิเตอร์น้ำก่อน']}→${bill['มิเตอร์น้ำหลัง']} = ${bill['หน่วยน้ำ']} หน่วย × ${bill['อัตราค่าน้ำ']} บาท)</td><td style="text-align:right">${thb(bill['ค่าน้ำ'])}</td></tr>`:''}
      ${showIf(bill['ค่าเช่าแอร์'],'ค่าเช่าเครื่องปรับอากาศ')}
      ${showIf(bill['ค่าอินเทอร์เน็ต'],'ค่าอินเทอร์เน็ต')}
      ${showIf(bill['ค่าที่จอดรถ'],'ค่าที่จอดรถ')}
      ${showIf(bill['ค่าอื่นๆ'],'ค่าอื่นๆ')}
      ${showIf(bill['ยอดค้างเดิม'],'ยอดค้างเดิม')}
      ${Number(bill['ส่วนลด']||0)>0?`<tr><td>ส่วนลด</td><td style="text-align:right;color:#15803d">-${thb(bill['ส่วนลด'])}</td></tr>`:''}
    </tbody>
  </table>
  <div class="total-section">
    <span class="total-label">ยอดรวมทั้งสิ้น&nbsp;&nbsp;</span>
    <span class="total-amount">฿${thb(bill['ยอดรวม'])}</span>
  </div>
  <div class="qr-section">
    <img src="${QR_PROMPTPAY}" alt="PromptPay QR">
    <div class="qr-text">
      <h4>💳 ชำระผ่าน PromptPay / KBank</h4>
      <p>ชื่อบัญชี: <strong>น.ส. วิไล กรแก้ว</strong></p>
      <p>เลขบัญชี: xxx-x-x1085-x</p>
      <p>เลขที่อ้างอิง: 0049992452866571</p>
      <p style="margin-top:4px;color:#6b7280">กรุณาส่งสลิปหลังโอนผ่าน LINE</p>
    </div>
  </div>
  <div class="note">
    กรุณาชำระเงินภายในวันที่ <strong>${bill['วันครบกำหนด'] || '-'}</strong> และส่งหลักฐานการชำระเงินผ่าน LINE<br>
    หากมีข้อสงสัย กรุณาติดต่อผู้จัดการวิไลเพลสก่อนวันครบกำหนดชำระ · โทร ${PHONE}
  </div>
  <div class="sigs">
    <div class="sig"><div class="line">ผู้จัดทำ / Prepared by<br><strong>${bill['ผู้จัดทำ'] || 'ผู้จัดการ'}</strong></div></div>
    <div class="sig"><div class="line">ผู้เช่ารับทราบ / Tenant<br><strong>${bill['ผู้เช่า'] || ''}</strong></div></div>
  </div>
</div>
</body></html>`;

    return { ok: true, html };
  } catch(e) { return { ok: false, error: e.message }; }
}

// ─── Server-side PDF via Google Drive ─────────────────────────

function getInvoicePDF(billNo) {
  try {
    const bills = sheetToObjects('บิล');
    const bill = bills.find(b => b['เลขที่บิล'] === billNo || b['เลขที่ใบแจ้งหนี้'] === billNo);
    if (!bill) return { ok: false, error: 'ไม่พบบิล: ' + billNo };

    const thb = n => Number(n || 0).toLocaleString('th-TH');
    const row = (label, val) => Number(val || 0) !== 0
      ? `<tr><td style="padding:6px 8px;border-bottom:1px solid #f3f4f6">${label}</td><td style="padding:6px 8px;text-align:right;font-weight:600;border-bottom:1px solid #f3f4f6">${thb(val)}</td></tr>` : '';

    const statusColor = bill['สถานะ'] === 'ชำระแล้ว' ? '#15803d' : '#b91c1c';
    const statusBg    = bill['สถานะ'] === 'ชำระแล้ว' ? '#dcfce7' : '#fee2e2';

    // Clean HTML — Tahoma supports Thai, no external font CDN needed
    const html = `<!DOCTYPE html>
<html><head><meta charset="UTF-8">
<style>
body{font-family:Tahoma,Arial,sans-serif;font-size:13px;color:#1f2937;margin:0;padding:24px}
h1{color:#dc8f2a;font-size:17px;margin:0 0 2px}
.header{display:flex;justify-content:space-between;border-bottom:3px solid #dc8f2a;padding-bottom:12px;margin-bottom:16px}
.two{display:flex;gap:14px;margin:14px 0}
.box{flex:1;background:#f9fafb;border-radius:6px;padding:10px}
.box h3{font-size:10px;color:#9ca3af;text-transform:uppercase;margin:0 0 6px;letter-spacing:.05em}
.brow{display:flex;justify-content:space-between;font-size:12px;padding:2px 0}
table{width:100%;border-collapse:collapse;margin:12px 0}
thead th{background:#dc8f2a;color:#fff;padding:8px;text-align:left;font-size:12px}
thead th:last-child{text-align:right}
.total{text-align:right;border-top:2px solid #dc8f2a;padding-top:10px;margin-top:4px}
.qr{display:flex;align-items:center;gap:14px;margin-top:14px;padding:12px;background:#f0fdf4;border-radius:8px}
.qr img{width:100px}
.note{margin-top:12px;padding:10px 12px;background:#fdf8f0;border-left:4px solid #dc8f2a;font-size:12px;line-height:1.6}
.sigs{display:flex;gap:80px;margin-top:40px}
.sigs div{flex:1;text-align:center;border-top:1px solid #9ca3af;padding-top:6px;font-size:11px;color:#6b7280}
</style>
</head><body>
<div class="header">
  <div>
    <h1>WILAI PLACE / วิไลเพลส</h1>
    <div style="font-size:11px;color:#6b7280">${ADDRESS} · โทร ${PHONE}</div>
    <div style="font-weight:bold;margin-top:4px">ใบแจ้งหนี้ / INVOICE</div>
  </div>
  <div style="text-align:right">
    <div style="font-size:15px;font-weight:bold">${bill['เลขที่ใบแจ้งหนี้'] || ''}</div>
    <div style="font-size:11px;color:#6b7280;margin-top:4px">วันที่ออก: ${bill['วันที่ออก'] || ''}</div>
    <div style="font-size:11px;color:#6b7280">รอบบิล: ${bill['รอบบิล'] || ''}</div>
    <div style="font-size:11px;color:#6b7280">ครบกำหนด: ${bill['วันครบกำหนด'] || ''}</div>
    <div style="display:inline-block;margin-top:4px;padding:3px 10px;border-radius:999px;background:${statusBg};color:${statusColor};font-size:11px;font-weight:bold">${bill['สถานะ'] || ''}</div>
  </div>
</div>

<div class="two">
  <div class="box">
    <h3>ข้อมูลผู้เช่า</h3>
    <div class="brow"><span style="color:#6b7280">ชื่อ-นามสกุล</span><span style="font-weight:600">${bill['ผู้เช่า'] || '-'}</span></div>
    <div class="brow"><span style="color:#6b7280">เลขที่ห้อง</span><span style="font-weight:600">ห้อง ${bill['ห้อง'] || ''}</span></div>
  </div>
  <div class="box">
    <h3>สรุปการชำระ</h3>
    <div class="brow"><span style="color:#6b7280">ยอดรวม</span><span style="font-weight:600">฿${thb(bill['ยอดรวม'])}</span></div>
    <div class="brow"><span style="color:#6b7280">ชำระแล้ว</span><span style="font-weight:600;color:#15803d">฿${thb(bill['ยอดชำระ'])}</span></div>
    <div class="brow"><span style="color:#6b7280">คงค้าง</span><span style="font-weight:600;color:${statusColor}">฿${thb(bill['ยอดค้าง'])}</span></div>
    ${bill['วันชำระ'] ? `<div class="brow"><span style="color:#6b7280">วันชำระ</span><span style="font-weight:600">${bill['วันชำระ']}</span></div>` : ''}
  </div>
</div>

<table>
  <thead><tr><th>รายการ</th><th style="text-align:right;width:100px">จำนวน (฿)</th></tr></thead>
  <tbody>
    <tr><td style="padding:6px 8px;border-bottom:1px solid #f3f4f6">ค่าเช่าห้อง</td><td style="padding:6px 8px;text-align:right;font-weight:600;border-bottom:1px solid #f3f4f6">${thb(bill['ค่าเช่า'])}</td></tr>
    ${Number(bill['ค่าไฟ']||0)>0?`<tr><td style="padding:6px 8px;border-bottom:1px solid #f3f4f6">ค่าไฟฟ้า (${bill['มิเตอร์ไฟก่อน']}→${bill['มิเตอร์ไฟหลัง']} = ${bill['หน่วยไฟ']} หน่วย × ${bill['อัตราค่าไฟ']} บาท)</td><td style="padding:6px 8px;text-align:right;font-weight:600;border-bottom:1px solid #f3f4f6">${thb(bill['ค่าไฟ'])}</td></tr>`:''}
    ${Number(bill['ค่าน้ำ']||0)>0?`<tr><td style="padding:6px 8px;border-bottom:1px solid #f3f4f6">ค่าน้ำ (${bill['มิเตอร์น้ำก่อน']}→${bill['มิเตอร์น้ำหลัง']} = ${bill['หน่วยน้ำ']} หน่วย × ${bill['อัตราค่าน้ำ']} บาท)</td><td style="padding:6px 8px;text-align:right;font-weight:600;border-bottom:1px solid #f3f4f6">${thb(bill['ค่าน้ำ'])}</td></tr>`:''}
    ${row('ค่าเช่าเครื่องปรับอากาศ', bill['ค่าเช่าแอร์'])}
    ${row('ค่าอินเทอร์เน็ต', bill['ค่าอินเทอร์เน็ต'])}
    ${row('ค่าที่จอดรถ', bill['ค่าที่จอดรถ'])}
    ${row('ค่าอื่นๆ', bill['ค่าอื่นๆ'])}
    ${row('ยอดค้างเดิม', bill['ยอดค้างเดิม'])}
    ${Number(bill['ส่วนลด']||0)>0?`<tr><td style="padding:6px 8px">ส่วนลด</td><td style="padding:6px 8px;text-align:right;font-weight:600;color:#15803d">-${thb(bill['ส่วนลด'])}</td></tr>`:''}
  </tbody>
</table>

<div class="total">
  <span style="font-size:14px;font-weight:700;color:#dc8f2a">ยอดรวมทั้งสิ้น&nbsp;&nbsp;</span>
  <span style="font-size:22px;font-weight:800;color:#dc8f2a">฿${thb(bill['ยอดรวม'])}</span>
</div>

<div class="qr">
  <img src="${QR_PROMPTPAY}" alt="PromptPay QR">
  <div>
    <div style="font-weight:bold;color:#15803d;margin-bottom:6px">ชำระผ่าน PromptPay / KBank</div>
    <div style="font-size:12px">ชื่อบัญชี: <b>น.ส. วิไล กรแก้ว</b></div>
    <div style="font-size:12px">เลขบัญชี: xxx-x-x1085-x</div>
    <div style="font-size:12px">เลขที่อ้างอิง: 0049992452866571</div>
    <div style="font-size:11px;color:#6b7280;margin-top:4px">กรุณาส่งสลิปหลังโอนผ่าน LINE</div>
  </div>
</div>

<div class="note">
  กรุณาชำระเงินภายในวันที่ <b>${bill['วันครบกำหนด'] || '-'}</b> และส่งหลักฐานการชำระเงินผ่าน LINE<br>
  หากมีข้อสงสัย กรุณาติดต่อผู้จัดการวิไลเพลสก่อนวันครบกำหนดชำระ · โทร ${PHONE}
</div>

<div class="sigs">
  <div>ผู้จัดทำ / Prepared by<br><b>${bill['ผู้จัดทำ'] || 'ผู้จัดการ'}</b><br><br><br><br></div>
  <div>ผู้เช่ารับทราบ / Tenant<br><b>${bill['ผู้เช่า'] || ''}</b><br><br><br><br></div>
</div>
</body></html>`;

    const htmlBlob = Utilities.newBlob(html, MimeType.HTML, 'inv.html');
    const file = DriveApp.createFile(htmlBlob);
    const pdfBlob = file.getAs(MimeType.PDF);
    file.setTrashed(true);
    const filename = (bill['เลขที่ใบแจ้งหนี้'] || bill['เลขที่บิล']) + '.pdf';
    return { ok: true, data: Utilities.base64Encode(pdfBlob.getBytes()), filename };
  } catch(e) { return { ok: false, error: e.message }; }
}


// ─── Expenses ──────────────────────────────────────────────

function recordExpense(data) {
  try {
    appendRow('ค่าใช้จ่าย', {
      'วันที่': data.date || todayBKK(),
      'หมวดหมู่': data.category,
      'รายละเอียด': data.description,
      'จำนวนเงิน': data.amount,
      'วิธีชำระ': data.method || '',
      'ผู้รับ': data.supplier || '',
      'หมายเหตุ': data.notes || '',
    });
    return { ok: true };
  } catch(e) { return { ok: false, error: e.message }; }
}

// ─── Maintenance ───────────────────────────────────────────

function getMaintenance() {
  try { return { ok: true, data: sheetToObjects('ซ่อมบำรุง') }; }
  catch(e) { return { ok: false, error: e.message }; }
}

function addMaintenance(data) {
  try {
    const no = makeMaintNo();
    appendRow('ซ่อมบำรุง', {
      'เลขที่': no, 'วันที่แจ้ง': todayBKK(), 'ห้อง': data.room,
      'หมวดหมู่': data.category, 'ปัญหา': data.title,
      'ความเร่งด่วน': data.priority || 'ปกติ', 'สถานะ': 'เปิด',
      'แจ้งโดย': data.reportedBy || '',
      'มอบหมายให้': '', 'ค่าใช้จ่าย': 0, 'หมายเหตุ': '',
    });
    return { ok: true, no };
  } catch(e) { return { ok: false, error: e.message }; }
}

// ─── Settings ──────────────────────────────────────────────

function getSettings() {
  try { return { ok: true, data: sheetToObjects('ตั้งค่า') }; }
  catch(e) { return { ok: false, error: e.message }; }
}

// ─── SETUP (run once) ───────────────────────────────────────

function setupWilaiPlace() {
  const s = SpreadsheetApp.getActiveSpreadsheet();
  s.setName('วิไลเพลส — ระบบจัดการอสังหาริมทรัพย์');

  const SHEETS = [
    { name:'ห้อง',       h:['ห้อง','ชั้น','ประเภท','สถานะ','ค่าเช่า/เดือน','ค่าประกัน','ผู้เช่าปัจจุบัน','โทรศัพท์ผู้เช่า','สัญญาหมด','หมายเหตุ'] },
    { name:'ผู้เช่า',    h:['รหัส','ชื่อ-นามสกุล','ชื่อเล่น','โทรศัพท์','LINE','ห้อง','เลขบัตร','เริ่มสัญญา','สิ้นสุดสัญญา','ค่าเช่า','ค่าประกัน','ค่าล่วงหน้า','ค่าไฟ/หน่วย','ค่าน้ำ/หน่วย','ค่าอินเทอร์เน็ต','ค่าเช่าแอร์','ค่าที่จอดรถ','วันครบกำหนด','สถานะ','ผู้ติดต่อฉุกเฉิน','หมายเหตุ'] },
    { name:'บิล',        h:['เลขที่บิล','เลขที่ใบแจ้งหนี้','รอบบิล','วันที่ออก','ห้อง','ผู้เช่า','ค่าเช่า','มิเตอร์ไฟก่อน','มิเตอร์ไฟหลัง','หน่วยไฟ','อัตราค่าไฟ','ค่าไฟ','มิเตอร์น้ำก่อน','มิเตอร์น้ำหลัง','หน่วยน้ำ','อัตราค่าน้ำ','ค่าน้ำ','ค่าอินเทอร์เน็ต','ค่าเช่าแอร์','ค่าที่จอดรถ','ค่าอื่นๆ','ยอดค้างเดิม','ส่วนลด','ยอดรวม','ยอดชำระ','ยอดค้าง','วันครบกำหนด','วันชำระ','วิธีชำระ','สถานะ','ผู้จัดทำ','หมายเหตุ'] },
    { name:'การชำระ',    h:['เลขที่ใบเสร็จ','วันที่','ห้อง','ผู้เช่า','จำนวนเงิน','วิธีชำระ','อ้างอิงธนาคาร','เลขที่บิล','หมายเหตุ'] },
    { name:'ค่าใช้จ่าย', h:['วันที่','หมวดหมู่','รายละเอียด','จำนวนเงิน','วิธีชำระ','ผู้รับ','หมายเหตุ'] },
    { name:'ซ่อมบำรุง',  h:['เลขที่','วันที่แจ้ง','ห้อง','หมวดหมู่','ปัญหา','ความเร่งด่วน','สถานะ','แจ้งโดย','มอบหมายให้','ค่าใช้จ่าย','หมายเหตุ'] },
    { name:'ตั้งค่า',     h:['key','value','หมายเหตุ'] },
  ];

  SHEETS.forEach(({ name, h }) => {
    let sh = s.getSheetByName(name) || s.insertSheet(name);
    sh.clearContents();
    sh.getRange(1,1,1,h.length).setValues([h])
      .setBackground('#dc8f2a').setFontColor('#fff').setFontWeight('bold');
    sh.setFrozenRows(1);
  });

  // ── ห้อง (17 rooms, real data) ──
  const rs = s.getSheetByName('ห้อง');
  // ห้อง, ชั้น, ประเภท, สถานะ, ค่าเช่า/เดือน, ค่าประกัน, ผู้เช่าปัจจุบัน, โทร, สัญญาหมด, หมายเหตุ
  const rooms = [
    ['101','1','พาณิชย์',  'ว่าง',    6000, 6000, '',              '','',''],
    ['102','1','รายเดือน','มีผู้เช่า',3700, 2000, 'คุณ ณภัทรา',   '',  '09/07/2027',''],
    ['103','1','รายเดือน','มีผู้เช่า',3700, 2000, '',              '','09/07/2027',''],
    ['201','2','รายเดือน','ว่าง',    4000,    0, '',              '','',''],
    ['202','2','รายเดือน','มีผู้เช่า',5000, 7000, '',              '','30/06/2027',''],
    ['301','3','รายเดือน','มีผู้เช่า',2300, 2300, '',              '','11/08/2027',''],
    ['302','3','รายเดือน','ว่าง',    3500, 3600, '',              '','',''],
    ['303','3','รายเดือน','มีผู้เช่า',4000, 2000, 'คุณ วิภาวดี',  '','16/07/2027',''],
    ['304','3','รายเดือน','มีผู้เช่า',4000, 4000, 'คุณ บุษกร',    '','21/07/2027',''],
    ['401','4','รายเดือน','ว่าง',    2600, 2600, '',              '','',''],
    ['402','4','รายเดือน','มีผู้เช่า',3500, 3500, '',              '','',''],
    ['403','4','รายเดือน','ว่าง',    4000, 4500, '',              '','',''],
    ['404','4','รายเดือน','มีผู้เช่า',4500, 4500, 'คุณ นาตาชา',   '','',''],
    ['501','5','รายเดือน','ว่าง',    2600, 2600, '',              '','',''],
    ['502','5','รายเดือน','ว่าง',    4500, 4500, '',              '','',''],
    ['503','5','รายเดือน','มีผู้เช่า',4700, 2000, 'คุณ ยุวดี',     '','30/07/2027',''],
    ['504','5','รายเดือน','มีผู้เช่า',4000, 2000, '',              '','30/06/2027',''],
  ];
  rs.getRange(2,1,rooms.length,rooms[0].length).setValues(rooms);

  // ── ผู้เช่า (real tenant data) ──
  const ts = s.getSheetByName('ผู้เช่า');
  // รหัส, ชื่อ, ชื่อเล่น, โทร, LINE, ห้อง, บัตร, เริ่ม, สิ้นสุด, ค่าเช่า, ประกัน, ล่วงหน้า, ค่าไฟ/หน่วย, ค่าน้ำ/หน่วย, อินเทอร์เน็ต, แอร์, จอดรถ, วันครบ, สถานะ, ฉุกเฉิน, หมายเหตุ
  const tenants = [
    ['T0002','คุณ ณภัทรา','','-','-','102','','09/07/2026','09/07/2027',3200,2000,   0,  8,20,0,500,0,5,'Active','',''],
    ['T0003','',           '','', '','103','','09/07/2026','09/07/2027',3500,   0,   0,  8,20,0,500,0,5,'Active','',''],
    ['T0005','',           '','', '','202','','01/07/2026','30/06/2027',5000,7500,   0,  8,20,0,500,0,5,'Active','',''],
    ['T0006','',           '','', '','301','','12/08/2026','11/08/2027',2300,2300,   0, 10,20,0,  0,0,5,'Active','',''],
    ['T0008','คุณ วิภาวดี','','', '','303','','17/07/2026','16/07/2027',4000,2000,   0,  8,20,0,500,0,5,'Active','',''],
    ['T0009','คุณ บุษกร',  '','', '','304','','22/07/2026','21/07/2027',4000,1000,   0,  8,20,0,500,0,5,'Active','',''],
    ['T0013','คุณ นาตาชา', '','', '','404','','',           '',         4500,4500,   0,  8,20,0,  0,0,5,'Expired','',''],
    ['T0016','คุณ ยุวดี',  '','', '','503','','31/07/2026','30/07/2027',3800,2000,5800,  8,20,0,500,0,5,'Active','',''],
    ['T0017','',           '','', '','504','','01/07/2026','30/06/2027',3500,   0,   0,  8,20,0,500,0,5,'Active','',''],
  ];
  ts.getRange(2,1,tenants.length,tenants[0].length).setValues(tenants);

  // ── ตั้งค่า ──
  const cs = s.getSheetByName('ตั้งค่า');
  cs.getRange(2,1,12,3).setValues([
    ['seq_receipt',    0, 'เลขรันใบเสร็จ WLP-'],
    ['seq_bill',       0, 'เลขรันบิล BILL-'],
    ['seq_invoice',    0, 'เลขรันใบแจ้งหนี้ INV-WLP-'],
    ['seq_maintenance',0, 'เลขรันซ่อมบำรุง MNT-'],
    ['electricity_rate',8,'ค่าไฟ default (บาท/หน่วย)'],
    ['water_rate',    20, 'ค่าน้ำ (บาท/หน่วย)'],
    ['ac_fee',       500, 'ค่าเช่าแอร์ (บาท/เดือน)'],
    ['internet_fee',   0, 'ค่าอินเทอร์เน็ต (บาท)'],
    ['parking_fee',    0, 'ค่าที่จอดรถ (บาท)'],
    ['payment_due_day',5, 'วันครบกำหนดชำระ'],
    ['property_phone','625055446','โทรศัพท์'],
    ['prepared_by','ผู้จัดการ','ผู้จัดทำเริ่มต้น'],
  ]);

  SpreadsheetApp.getUi().alert('✅ Setup สำเร็จ!\n17 ห้อง · 9 ผู้เช่า · พร้อมใช้งาน\n\nถัดไป: Deploy > New deployment > Web app');
}
