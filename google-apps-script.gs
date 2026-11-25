// Dán vào Google Apps Script của một Google Sheets thuộc tài khoản giáo viên.
const KEY = 'DOI-MA-NAY'; // mã giáo viên dùng để xem kết quả trên trang. HÃY ĐỔI
const q = v => /^[=+\-@]/.test(String(v)) ? "'" + v : v;
function doPost(e) {
  const r = JSON.parse(e.postData.contents);
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  if (sh.getLastRow() == 0) sh.appendRow(['Thời gian','Họ tên','Lớp','Điểm','Tổng câu','Xếp loại','Ngày','Tài khoản','Vai trò']);
  sh.appendRow([new Date(), q(r.n), q(r.c), r.s, r.t, q(r.r), q(r.d), q(r.u), q(r.o)]);
  return ContentService.createTextOutput('ok');
}
function doGet(e) {
  const out = ContentService.createTextOutput().setMimeType(ContentService.MimeType.JSON);
  if (e.parameter.key !== KEY) return out.setContent(JSON.stringify({error: 'key'}));
  const v = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0].getDataRange().getValues().slice(1);
  return out.setContent(JSON.stringify(v.map(x => ({n:x[1],c:x[2],s:x[3],t:x[4],r:x[5],d:x[6],u:x[7],o:x[8]}))));
}
