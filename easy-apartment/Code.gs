// ============================================================
// Easy Apartment — Google Apps Script (prototype)
// แอปบริหารห้องเช่า โรงแรม และ Airbnb
// ============================================================

const TZ = 'Asia/Bangkok';
const APP_NAME = 'Easy Apartment';

// ─── Branding (อ่านจากชีต ตั้งค่า แทนการ hard-code) ───────────

function cfg_() {
  const o = {};
  sheetToObjects('ตั้งค่า').forEach(r => { o[r['key']] = r['value']; });
  return o;
}

function brand_() {
  const c = cfg_();
  return {
    name: c.property_name || APP_NAME,
    phone: c.property_phone || '',
    address: c.property_address || '',
    promptpay: String(c.promptpay_id || '').replace(/[^0-9]/g, ''),
    accountName: c.account_name || '',
    prefix: c.doc_prefix || 'EA',
  };
}

// QR PromptPay ฝังยอดเงิน (ดึงจาก promptpay.io แล้วแปลงเป็น data URI ให้ใช้ใน PDF ได้)
function qrDataUri_(promptpayId, amount) {
  if (!promptpayId) return '';
  try {
    const url = 'https://promptpay.io/' + promptpayId + '/' + Number(amount || 0).toFixed(2) + '.png';
    const blob = UrlFetchApp.fetch(url).getBlob();
    return 'data:image/png;base64,' + Utilities.base64Encode(blob.getBytes());
  } catch (e) { return ''; }
}

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle(APP_NAME)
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

function makeReceiptNo()  { return brand_().prefix + '-' + yearMonthBKK() + '-' + nextSeq('seq_receipt'); }
function makeBillNo()     { return 'BILL-'    + yearMonthBKK() + '-' + nextSeq('seq_bill'); }
function makeInvNo()      { return 'INV-' + brand_().prefix + '-' + yearMonthBKK() + '-' + nextSeq('seq_invoice'); }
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

function getInvoice(billNo) {
  try {
    const bills = sheetToObjects('บิล');
    const bill = bills.find(b => b['เลขที่บิล'] === billNo || b['เลขที่ใบแจ้งหนี้'] === billNo);
    if (!bill) return { ok: false, error: 'ไม่พบบิล: ' + billNo };
    const B = brand_();
    const QR = qrDataUri_(B.promptpay, Number(bill['ยอดค้าง']) || Number(bill['ยอดรวม']) || 0);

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
      <h1>${B.name}</h1>
      <p>${B.address} · โทร ${B.phone}</p>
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
    ${QR ? `<img src="${QR}" alt="PromptPay QR">` : ''}
    <div class="qr-text">
      <h4>💳 ชำระผ่าน PromptPay</h4>
      <p>ชื่อบัญชี: <strong>${B.accountName}</strong></p>
      <p style="margin-top:4px;color:#6b7280">กรุณาส่งสลิปหลังโอนผ่าน LINE</p>
    </div>
  </div>
  <div class="note">
    กรุณาชำระเงินภายในวันที่ <strong>${bill['วันครบกำหนด'] || '-'}</strong> และส่งหลักฐานการชำระเงินผ่าน LINE<br>
    หากมีข้อสงสัย กรุณาติดต่อผู้จัดการ ${B.name}ก่อนวันครบกำหนดชำระ · โทร ${B.phone}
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
    const B = brand_();
    const QR = qrDataUri_(B.promptpay, Number(bill['ยอดค้าง']) || Number(bill['ยอดรวม']) || 0);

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
    <h1>${B.name}</h1>
    <div style="font-size:11px;color:#6b7280">${B.address} · โทร ${B.phone}</div>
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
  ${QR ? `<img src="${QR}" alt="PromptPay QR">` : ''}
  <div>
    <div style="font-weight:bold;color:#15803d;margin-bottom:6px">ชำระผ่าน PromptPay</div>
    <div style="font-size:12px">ชื่อบัญชี: <b>${B.accountName}</b></div>
    <div style="font-size:11px;color:#6b7280;margin-top:4px">กรุณาส่งสลิปหลังโอนผ่าน LINE</div>
  </div>
</div>

<div class="note">
  กรุณาชำระเงินภายในวันที่ <b>${bill['วันครบกำหนด'] || '-'}</b> และส่งหลักฐานการชำระเงินผ่าน LINE<br>
  หากมีข้อสงสัย กรุณาติดต่อผู้จัดการ ${B.name}ก่อนวันครบกำหนดชำระ · โทร ${B.phone}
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

function setupEasyApartment() {
  const s = SpreadsheetApp.getActiveSpreadsheet();
  s.setName('Easy Apartment — บริหารห้องเช่า โรงแรม และ Airbnb');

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

  // ── ห้อง (ข้อมูลตัวอย่าง — แก้/ลบได้ในชีต ห้อง) ──
  const rs = s.getSheetByName('ห้อง');
  // ห้อง, ชั้น, ประเภท, สถานะ, ค่าเช่า/เดือน, ค่าประกัน, ผู้เช่าปัจจุบัน, โทร, สัญญาหมด, หมายเหตุ
  const rooms = [
    ['101','1','รายเดือน','ว่าง', 3500, 3500, '','','',''],
    ['102','1','รายเดือน','ว่าง', 3500, 3500, '','','',''],
    ['103','1','รายเดือน','ว่าง', 4000, 4000, '','','',''],
    ['201','2','รายวัน',  'ว่าง',  600,    0, '','','','ห้องรายวัน/โรงแรม'],
    ['202','2','รายวัน',  'ว่าง',  600,    0, '','','','ห้องรายวัน/โรงแรม'],
    ['203','2','Airbnb', 'ว่าง',  900,    0, '','','','ลงประกาศ Airbnb'],
  ];
  rs.getRange(2,1,rooms.length,rooms[0].length).setValues(rooms);

  // ── ตั้งค่า ──
  const cs = s.getSheetByName('ตั้งค่า');
  const settings = [
    ['property_name',   'Easy Apartment', 'ชื่อที่พัก (แสดงบนใบแจ้งหนี้)'],
    ['property_address','',               'ที่อยู่'],
    ['property_phone',  '',               'โทรศัพท์'],
    ['promptpay_id',    '',               'เบอร์มือถือ/เลขบัตร ปชช. สำหรับ QR PromptPay'],
    ['account_name',    '',               'ชื่อบัญชีผู้รับเงิน'],
    ['doc_prefix',      'EA',             'อักษรนำหน้าเลขเอกสาร'],
    ['seq_receipt',    0, 'เลขรันใบเสร็จ'],
    ['seq_bill',       0, 'เลขรันบิล BILL-'],
    ['seq_invoice',    0, 'เลขรันใบแจ้งหนี้'],
    ['seq_maintenance',0, 'เลขรันซ่อมบำรุง MNT-'],
    ['electricity_rate',8,'ค่าไฟ default (บาท/หน่วย)'],
    ['water_rate',    20, 'ค่าน้ำ (บาท/หน่วย)'],
    ['ac_fee',         0, 'ค่าเช่าแอร์ (บาท/เดือน)'],
    ['internet_fee',   0, 'ค่าอินเทอร์เน็ต (บาท)'],
    ['parking_fee',    0, 'ค่าที่จอดรถ (บาท)'],
    ['payment_due_day',5, 'วันครบกำหนดชำระ'],
    ['prepared_by','ผู้จัดการ','ผู้จัดทำเริ่มต้น'],
  ];
  cs.getRange(2,1,settings.length,3).setValues(settings);

  SpreadsheetApp.getUi().alert('✅ Setup สำเร็จ!\nห้องตัวอย่าง 6 ห้อง\n\nถัดไป: กรอกชื่อที่พัก/PromptPay ในชีต ตั้งค่า แล้ว Deploy > New deployment > Web app');
}
