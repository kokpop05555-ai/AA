/**
 * Google Apps Script Backend สำหรับระบบยืม-คืนหนังสือ (ห้องสมุดแผนก IT)
 * Spreadsheet ID: 1YZHmtYCW2W1-o0coeD70gstXvFgq8k-ZgOf7A7FG2AE
 *
 * วิธีใช้งาน:
 * 1. เปิด Google Sheets -> ส่วนขยาย (Extensions) -> Apps Script
 * 2. วางโค้ดนี้ลงในไฟล์ Code.gs แล้วกดบันทึก
 * 3. เลือกฟังก์ชัน setupSheets ด้านบน แล้วกด Run (อนุญาตสิทธิ์ครั้งแรก)
 *    -> ระบบจะสร้างแท็บ members, books, borrow_records พร้อมหัวตารางและข้อมูลตัวอย่างให้อัตโนมัติ
 * 4. กด Deploy -> New deployment -> เลือก Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 5. คัดลอก URL ที่ได้ (ลงท้ายด้วย /exec) ไปวางในหน้าเว็บแอปปุ่ม "เชื่อม Sheets"
 */

const SPREADSHEET_ID = '1YZHmtYCW2W1-o0coeD70gstXvFgq8k-ZgOf7A7FG2AE';

const SHEET_HEADERS = {
  members: ['member_id', 'full_name', 'email', 'password', 'phone', 'role', 'created_at'],
  books: ['book_id', 'isbn', 'title', 'author', 'publisher', 'pages', 'year', 'shelf', 'category', 'status', 'added_at'],
  borrow_records: ['record_id', 'member_id', 'book_id', 'borrow_date', 'due_date', 'return_date', 'status']
};

function getSpreadsheet() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

/**
 * ฟังก์ชันสร้างแท็บทั้ง 3 หน้า พร้อมหัวตาราง สี และข้อมูลตัวอย่าง (รันซ้ำได้ไม่ลบข้อมูลเดิม)
 */
function setupSheets() {
  const ss = getSpreadsheet();

  Object.keys(SHEET_HEADERS).forEach((name) => {
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
    }

    const headers = SHEET_HEADERS[name];
    const firstRow = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
    const hasHeader = firstRow.some((cell) => String(cell).trim() !== '');

    if (!hasHeader) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      const headerRange = sheet.getRange(1, 1, 1, headers.length);
      headerRange.setBackground('#d1fae5').setFontColor('#065f46').setFontWeight('bold');
      sheet.setFrozenRows(1);
    }

    // ใส่ข้อมูลตัวอย่างเฉพาะกรณีที่ยังไม่มีแถวข้อมูล
    if (sheet.getLastRow() === 1) {
      if (name === 'members') {
        sheet.getRange(2, 1, 4, headers.length).setValues([
          ['ADM-001', 'ผู้ดูแลระบบห้องสมุด', 'admin@library.local', 'admin123', '02-000-0001', 'admin', '2026-01-10'],
          ['MEM-001', 'นายนพดล สุขดิษฐ์', 'noppadol@student.ac.th', '123456', '081-234-5678', 'member', '2026-02-01'],
          ['MEM-002', 'นายวีรภัทร ดิสโต', 'weerapat@student.ac.th', '123456', '082-345-6789', 'member', '2026-02-05'],
          ['MEM-003', 'นายภาณุพงศ์ ซานตัน', 'panupong@student.ac.th', '123456', '083-456-7890', 'member', '2026-02-12']
        ]);
      } else if (name === 'books') {
        sheet.getRange(2, 1, 8, headers.length).setValues([
          ['BK-001', '978-616-08-2235-5', 'ระบบฐานข้อมูล (Database Systems) ฉบับปรับปรุงเพิ่มเติม', 'โอภาส เอี่ยมสิริวงศ์', 'ซีเอ็ดยูเคชั่น', 472, '2015', 'ชั้น A1-01', 'ฐานข้อมูล', 'available', '2026-01-15'],
          ['BK-002', '978-616-08-3276-7', 'วิทยาการคอมพิวเตอร์และเทคโนโลยีสารสนเทศ', 'โอภาส เอี่ยมสิริวงศ์', 'ซีเอ็ดยูเคชั่น', 468, '2018', 'ชั้น A1-02', 'เทคโนโลยีสารสนเทศ', 'borrowed', '2026-01-18'],
          ['BK-003', '978-616-08-3397-9', 'การเขียนโปรแกรมด้วย Python สำหรับผู้เริ่มต้น', 'บัญชา ปะสีละเตสัง', 'ซีเอ็ดยูเคชั่น', 380, '2019', 'ชั้น B2-01', 'การเขียนโปรแกรม', 'available', '2026-01-22'],
          ['BK-004', '978-616-08-2707-7', 'เครือข่ายคอมพิวเตอร์และการสื่อสาร (ฉบับปรับปรุงเพิ่มเติม)', 'โอภาส เอี่ยมสิริวงศ์', 'ซีเอ็ดยูเคชั่น', 540, '2016', 'ชั้น C1-01', 'เครือข่าย', 'borrowed', '2026-02-02'],
          ['BK-005', '978-616-26-2641-8', 'บริหารและจัดการฐานข้อมูลด้วย SQL Server 2019', 'ปิยะ นากสงค์ และคณะ', 'ซิมพลิฟาย', 480, '2021', 'ชั้น A1-03', 'ฐานข้อมูล', 'available', '2026-02-08'],
          ['BK-006', '978-616-82-8241-0', 'Fundamentals of Data Engineering (ฉบับแปลไทย)', 'Joe Reis, Matt Housley (แปล: วราภรณรณ์ พรหมวิอินทร์)', 'คอร์ฟังก์ชั่น', 392, '2024', 'ชั้น D1-01', 'วิทยาการข้อมูล', 'available', '2026-02-14'],
          ['BK-007', '978-616-26-2602-9', 'คอมพิวเตอร์และเทคโนโลยีสารสนเทศ', 'ดร.ภัควริศ เกื้อกูล', 'ซิมพลิฟาย', 312, '2020', 'ชั้น A2-01', 'เทคโนโลยีสารสนเทศ', 'available', '2026-02-18'],
          ['BK-008', '978-616-26-2773-6', 'พัฒนาเว็บไซต์สมัยใหม่ด้วย HTML5 CSS+JavaScript+Bootstrap', 'กองบรรณาธิการ สนพ.ซิมพลิฟาย', 'ซิมพลิฟาย', '', '-', 'ชั้น B1-02', 'พัฒนาเว็บ', 'available', '2026-02-20']
        ]);
      } else if (name === 'borrow_records') {
        const today = new Date();
        const fmt = (offset) => {
          const d = new Date(today.getTime());
          d.setDate(d.getDate() + offset);
          return Utilities.formatDate(d, 'Asia/Bangkok', 'yyyy-MM-dd');
        };
        sheet.getRange(2, 1, 3, headers.length).setValues([
          ['BR-001', 'MEM-001', 'BK-002', fmt(-3), fmt(4), '', 'borrowed'],
          ['BR-002', 'MEM-002', 'BK-004', fmt(-1), fmt(6), '', 'borrowed'],
          ['BR-003', 'MEM-001', 'BK-001', fmt(-12), fmt(-5), fmt(-6), 'returned']
        ]);
      }
    }

    sheet.autoResizeColumns(1, headers.length);
  });

  return { ok: true, message: 'สร้างหน้าตาราง members, books และ borrow_records เรียบร้อยแล้ว' };
}

function sheetToObjects(sheet) {
  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return [];
  const headers = values[0].map((h) => String(h).trim());
  return values.slice(1)
    .filter((row) => row.some((cell) => String(cell).trim() !== ''))
    .map((row) => {
      const obj = {};
      headers.forEach((h, idx) => {
        const val = row[idx];
        if (val instanceof Date) {
          obj[h] = Utilities.formatDate(val, 'Asia/Bangkok', 'yyyy-MM-dd');
        } else {
          obj[h] = val === '' ? null : val;
        }
      });
      return obj;
    });
}

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * อ่านข้อมูลทั้งหมดจาก Google Sheets
 * GET ?action=getAll  (หรือ ?action=setup เพื่อสั่งสร้างหน้าอัตโนมัติ)
 */
function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'getAll';

    if (action === 'setup') {
      return jsonResponse(setupSheets());
    }

    const ss = getSpreadsheet();
    // สร้างแท็บอัตโนมัติถ้ายังไม่มี
    if (!ss.getSheetByName('members') || !ss.getSheetByName('books') || !ss.getSheetByName('borrow_records')) {
      setupSheets();
    }

    return jsonResponse({
      ok: true,
      spreadsheet_id: SPREADSHEET_ID,
      members: sheetToObjects(ss.getSheetByName('members')),
      books: sheetToObjects(ss.getSheetByName('books')),
      borrow_records: sheetToObjects(ss.getSheetByName('borrow_records'))
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message || String(err) });
  }
}

/**
 * เขียน/อัปเดตข้อมูลลง Google Sheets
 * รองรับ action: syncAll | setup | addMember | updateMember | deleteMember | addBook | updateBook | deleteBook | borrowBook | returnBook
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = body.action || '';
    const ss = getSpreadsheet();

    if (action === 'setup') {
      return jsonResponse(setupSheets());
    }

    if (!ss.getSheetByName('members') || !ss.getSheetByName('books') || !ss.getSheetByName('borrow_records')) {
      setupSheets();
    }

    if (action === 'addMember') {
      const sheet = ss.getSheetByName('members');
      const m = body.data;
      sheet.appendRow([m.member_id, m.full_name, m.email, m.password, m.phone, m.role || 'member', m.created_at]);
      return jsonResponse({ ok: true, action });
    }

    if (action === 'addBook') {
      const sheet = ss.getSheetByName('books');
      const b = body.data;
      sheet.appendRow([
        b.book_id, b.isbn, b.title, b.author,
        b.publisher || 'ไม่ระบุ', b.pages || '', b.year || '-',
        b.shelf || 'ไม่ระบุชั้นวาง', b.category, b.status || 'available', b.added_at
      ]);
      return jsonResponse({ ok: true, action });
    }

    if (action === 'borrowBook') {
      const recSheet = ss.getSheetByName('borrow_records');
      const bookSheet = ss.getSheetByName('books');
      const r = body.record;
      recSheet.appendRow([r.record_id, r.member_id, r.book_id, r.borrow_date, r.due_date, '', 'borrowed']);
      updateRowCell(bookSheet, 'book_id', r.book_id, 'status', 'borrowed');
      return jsonResponse({ ok: true, action });
    }

    if (action === 'returnBook') {
      const recSheet = ss.getSheetByName('borrow_records');
      const bookSheet = ss.getSheetByName('books');
      updateRowCell(recSheet, 'record_id', body.record_id, 'status', 'returned');
      updateRowCell(recSheet, 'record_id', body.record_id, 'return_date', body.return_date);
      updateRowCell(bookSheet, 'book_id', body.book_id, 'status', 'available');
      return jsonResponse({ ok: true, action });
    }

    if (action === 'updateMember') {
      const sheet = ss.getSheetByName('members');
      const m = body.data || {};
      const updates = {
        full_name: m.full_name,
        email: m.email,
        phone: m.phone,
        role: m.role || 'member'
      };
      if (m.password !== undefined && String(m.password).trim() !== '') {
        updates.password = String(m.password).trim();
      }
      const ok = updateRowById(sheet, 'member_id', m.member_id, updates);
      return jsonResponse({ ok, action, error: ok ? undefined : 'ไม่พบสมาชิก ' + m.member_id });
    }

    if (action === 'deleteMember') {
      const sheet = ss.getSheetByName('members');
      const ok = deleteRowById(sheet, 'member_id', body.member_id);
      return jsonResponse({ ok, action, error: ok ? undefined : 'ไม่พบสมาชิก ' + body.member_id });
    }

    if (action === 'updateBook') {
      const sheet = ss.getSheetByName('books');
      const b = body.data || {};
      const ok = updateRowById(sheet, 'book_id', b.book_id, {
        isbn: b.isbn,
        title: b.title,
        author: b.author,
        publisher: b.publisher || 'ไม่ระบุ',
        pages: b.pages === null || b.pages === undefined ? '' : b.pages,
        year: b.year || '-',
        shelf: b.shelf || 'ไม่ระบุชั้นวาง',
        category: b.category,
        status: b.status || 'available'
      });
      return jsonResponse({ ok, action, error: ok ? undefined : 'ไม่พบหนังสือ ' + b.book_id });
    }

    if (action === 'deleteBook') {
      const sheet = ss.getSheetByName('books');
      const ok = deleteRowById(sheet, 'book_id', body.book_id);
      return jsonResponse({ ok, action, error: ok ? undefined : 'ไม่พบหนังสือ ' + body.book_id });
    }

    if (action === 'syncAll') {
      writeTable(ss.getSheetByName('members'), SHEET_HEADERS.members, body.members || []);
      writeTable(ss.getSheetByName('books'), SHEET_HEADERS.books, body.books || []);
      writeTable(ss.getSheetByName('borrow_records'), SHEET_HEADERS.borrow_records, body.borrow_records || []);
      return jsonResponse({ ok: true, action, message: 'ซิงค์ข้อมูลทั้งหมดลง Google Sheets สำเร็จ' });
    }

    return jsonResponse({ ok: false, error: 'ไม่รู้จักคำสั่ง action: ' + action });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message || String(err) });
  } finally {
    lock.releaseLock();
  }
}

function updateRowCell(sheet, idColumn, idValue, targetColumn, newValue) {
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return false;
  const headers = data[0].map((h) => String(h).trim());
  const idIdx = headers.indexOf(idColumn);
  const targetIdx = headers.indexOf(targetColumn);
  if (idIdx === -1 || targetIdx === -1) return false;

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idIdx]) === String(idValue)) {
      sheet.getRange(i + 1, targetIdx + 1).setValue(newValue);
      return true;
    }
  }
  return false;
}

function writeTable(sheet, headers, rows) {
  sheet.clearContents();
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length)
    .setBackground('#d1fae5')
    .setFontColor('#065f46')
    .setFontWeight('bold');
  sheet.setFrozenRows(1);

  if (rows.length > 0) {
    const matrix = rows.map((obj) => headers.map((h) => (obj[h] === null || obj[h] === undefined ? '' : obj[h])));
    sheet.getRange(2, 1, matrix.length, headers.length).setValues(matrix);
  }
}


function updateRowById(sheet, idColumn, idValue, updates) {
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return false;
  const headers = data[0].map((h) => String(h).trim());
  const idIdx = headers.indexOf(idColumn);
  if (idIdx === -1) return false;

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idIdx]).trim() === String(idValue).trim()) {
      Object.keys(updates).forEach((col) => {
        const colIdx = headers.indexOf(col);
        if (colIdx !== -1 && updates[col] !== undefined) {
          sheet.getRange(i + 1, colIdx + 1).setValue(updates[col]);
        }
      });
      return true;
    }
  }
  return false;
}

function deleteRowById(sheet, idColumn, idValue) {
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return false;
  const headers = data[0].map((h) => String(h).trim());
  const idIdx = headers.indexOf(idColumn);
  if (idIdx === -1) return false;

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idIdx]).trim() === String(idValue).trim()) {
      sheet.deleteRow(i + 1);
      return true;
    }
  }
  return false;
}
