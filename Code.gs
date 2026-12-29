// EMAIL CỦA CHỦ TRANG WEB (nơi nhận yêu cầu báo giá)
const OWNER_EMAIL = 'lnmnhut1990@gmail.com';

const HEADERS = ['Thời gian','Doanh nghiệp','Mã số thuế','Địa chỉ','Điện thoại','Email','Gói khám','Nam','Nữ','Tổng nhân sự','Ngân sách','Địa điểm','Phí tổ chức (VNĐ)','Yêu cầu bổ sung','Tệp danh mục'];

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.website) return reply({ ok: true }); // bẫy chống spam
    if (!d.company || !d.address || !d.phone || !d.email || !d.packages || !d.packages.length)
      throw new Error('Thiếu thông tin bắt buộc');
    const male = Number(d.male) || 0, female = Number(d.female) || 0;
    if (male + female <= 0) throw new Error('Chưa có số lượng nhân sự');

    let upload = null;
    if (d.file) {
      if (!/\.(xlsx|xls|csv|pdf|doc|docx)$/i.test(d.file.name)) throw new Error('Định dạng tệp không hỗ trợ');
      const bytes = Utilities.base64Decode(d.file.data);
      if (bytes.length > 10 * 1024 * 1024) throw new Error('Tệp quá 10 MB');
      upload = Utilities.newBlob(bytes, MimeType.PDF, d.file.name);
      upload.setContentTypeFromExtension();
    }

    const time = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm');
    const row = [time, d.company, d.tax, d.address, d.phone, d.email, d.packages.join('; '),
      male, female, male + female, d.budget, d.location,
      d.location === 'Tại doanh nghiệp' ? 5000000 : 0, d.notes, d.file ? d.file.name : 'Không có'].map(safe);

    const attachments = [makeExcel(row)];
    if (upload) attachments.push(upload);

    MailApp.sendEmail({
      to: OWNER_EMAIL,
      replyTo: String(d.email),
      subject: 'Yêu cầu báo giá khám sức khỏe - ' + String(d.company).slice(0, 100),
      body: HEADERS.map((h, i) => h + ': ' + String(row[i]).replace(/^'/, '')).join('\n'),
      attachments: attachments
    });

    // Lưu thêm một dòng vào Google Sheet để theo dõi tất cả yêu cầu
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    if (sheet.getLastRow() === 0) sheet.appendRow(HEADERS);
    const r = sheet.getLastRow() + 1;
    sheet.getRange(r, 1, 1, row.length).setNumberFormat('@').setValues([row]);

    return reply({ ok: true });
  } catch (err) {
    console.error(err);
    return reply({ ok: false, error: err.message });
  }
}

// Tạo file .xlsx tạm, lấy nội dung rồi xóa
function makeExcel(row) {
  const ss = SpreadsheetApp.create('tam-bao-gia');
  try {
    const sh = ss.getSheets()[0];
    const values = HEADERS.map((h, i) => [h, row[i]]);
    sh.getRange(1, 1, values.length, 2).setNumberFormat('@').setValues(values).setWrap(true).setVerticalAlignment('top');
    sh.getRange(1, 1, values.length, 1).setFontWeight('bold');
    sh.setColumnWidth(1, 180).setColumnWidth(2, 420);
    SpreadsheetApp.flush();
    const url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx';
    return UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } })
      .getBlob().setName('yeu-cau-bao-gia.xlsx');
  } finally {
    DriveApp.getFileById(ss.getId()).setTrashed(true);
  }
}

// Chặn nội dung bị hiểu nhầm thành công thức trong bảng tính
function safe(v) {
  if (typeof v === 'number') return v;
  const s = String(v || '').slice(0, 2000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
