/**
 * Tự kẻ khung cho sheet "KH thanh toán ngày" (Google Sheets)
 * ------------------------------------------------------------
 * Google Sheets không kẻ khung theo điều kiện được, nên script này kẻ lại
 * khung đúng bằng số dòng lệnh mỗi khi bạn sửa file hoặc mở file.
 * Khối Người lập / Người duyệt bên dưới không bị kẻ khung.
 *
 * CÀI ĐẶT (làm 1 lần):
 *   1. Mở file Google Sheets "Theo doi Mail - Bao cao chi ngay"
 *   2. Tiện ích mở rộng → Apps Script
 *   3. Xoá hết nội dung có sẵn, dán toàn bộ file này vào, bấm Lưu (biểu tượng đĩa)
 *   4. Quay lại file, tải lại trang (F5). Trên thanh menu sẽ có mục "KH thanh toán".
 *   5. Lần đầu bấm "KH thanh toán → Kẻ khung & chọn vùng in", Google sẽ hỏi cấp quyền → Cho phép.
 */

const TEN_SHEET = 'KH thanh toán ngày';
const SO_COT = 7;          // A:G
const DONG_DAU = 3;        // dòng dữ liệu đầu tiên
const SO_DONG_KY_TEN = 8;  // 1 dòng trống + 7 dòng khối ký tên

function capNhatKhung_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TEN_SHEET);
  if (!sh) return 0;
  const soDong = sh.getMaxRows() - DONG_DAU + 1;
  // Đếm số dòng lệnh: cột A (STT) là số liên tục từ dòng 3
  const stt = sh.getRange(DONG_DAU, 1, soDong, 1).getValues();
  let n = 0;
  while (n < stt.length && typeof stt[n][0] === 'number') n++;
  // Xoá khung cũ ở vùng dữ liệu, kẻ khung mới cho tiêu đề + n dòng
  sh.getRange(DONG_DAU, 1, soDong, SO_COT).setBorder(false, false, false, false, false, false);
  sh.getRange(1, 1, DONG_DAU - 1 + n, SO_COT)
    .setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  return n;
}

/** Chạy tự động mỗi khi sửa bất kỳ ô nào trong file */
function onEdit(e) {
  capNhatKhung_();
}

/** Chạy khi mở file: thêm menu + kẻ khung cho ngày hôm nay */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('KH thanh toán')
    .addItem('Kẻ khung & chọn vùng in', 'keKhungVaChonVungIn')
    .addToUi();
  capNhatKhung_();
}

/** Kẻ khung rồi bôi đen sẵn vùng cần in (bảng + khối ký tên) → chỉ việc Ctrl+P, chọn "Ô đã chọn" */
function keKhungVaChonVungIn() {
  const n = capNhatKhung_();
  const sh = SpreadsheetApp.getActive().getSheetByName(TEN_SHEET);
  sh.activate();
  sh.getRange(1, 1, DONG_DAU - 1 + Math.max(n, 1) + SO_DONG_KY_TEN, SO_COT).activate();
}
