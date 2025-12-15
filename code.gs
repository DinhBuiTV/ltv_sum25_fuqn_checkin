// --- Cấu hình chung ---
const DATA_SHEET_NAME = 'DANH SÁCH SINH VIÊN XÁC NHẬN THAM DỰ'; 
const CHECKIN_SHEET_NAME = 'Checkin_Log'; 
const MSSV_COLUMN_INDEX = 2; // Cột C (Index 2) - KHÔNG ĐỔI

// Cấu hình Index: KHỚP VỚI CẤU TRÚC SHEET HIỆN TẠI CỦA BẠN (Cột M = 12)
const INDICES = {
  STT: 0,        // Cột A
  HO_TEN: 1,     // Cột B
  SO_GHE_SV: 3,  // Cột D
  SO_GHE_PH: 4,  // Cột E
  CANH: 5,       // Cột F
  EMAIL: 6,      // Cột G
  SDT: 7,        // Cột H
  DANH_HIEU: 8,  // Cột I
  LOI_CHAO: 12   // Cột M (Index 12)
};
// ----------------------

function doGet() {
  return HtmlService.createTemplateFromFile('index')
      .evaluate()
      .setTitle('Check-in Lễ Tôn Vinh FPT University'); 
}

/**
 * Hàm tìm kiếm và tổng hợp dữ liệu sinh viên (Tối ưu tốc độ)
 */
function searchByMSSV(mssv) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(DATA_SHEET_NAME.trim()); 
    
    if (!sheet) {
      return { found: false, message: 'Lỗi: KHÔNG TÌM THẤY SHEET DỮ LIỆU. Vui lòng kiểm tra lại tên Sheet.' };
    }
    
    const lastRow = sheet.getLastRow();
    const startRow = 3; // Bắt đầu từ Hàng 3 (bỏ qua 2 hàng tiêu đề)
    const numRows = lastRow - startRow + 1;
    const numCols = 13; // Tối ưu: Chỉ lấy dữ liệu đến hết cột M (Index 12) - Cột Lời Chúc

    if (numRows <= 0) {
      return { found: false, message: 'Lỗi: Sheet dữ liệu không có nội dung.' };
    }
    
    // Tối ưu hóa: Chỉ lấy dữ liệu từ vùng cụ thể
    const data = sheet.getRange(startRow, 1, numRows, numCols).getValues();

    const searchKey = String(mssv).trim().toUpperCase();
    
    let result = {
      found: false,
      stt: '', ho_ten: '', mssv: searchKey, email: '', sdt: '',
      danh_hieu_list: [], so_ghe_sv_list: [], so_ghe_ph_list: [], canh_list: [], chao_mung_list: []
    };
    
    // Vòng lặp bắt đầu từ 0 (tương ứng với Hàng 3 của Sheet)
    for (let i = 0; i < data.length; i++) { 
      const row = data[i];
      
      const mssvInSheet = row[MSSV_COLUMN_INDEX] ? String(row[MSSV_COLUMN_INDEX]).trim().toUpperCase() : '';
      const hoTenInSheet = row[INDICES.HO_TEN] ? String(row[INDICES.HO_TEN]).trim() : '';

      if (mssvInSheet === searchKey && hoTenInSheet !== '') {
        result.found = true;
        
        if (result.ho_ten === '') {
          result.ho_ten = hoTenInSheet;
          result.email = String(row[INDICES.EMAIL] || '');
          result.sdt = String(row[INDICES.SDT] || '');
          result.stt = String(row[INDICES.STT] || ''); 
        }

        if (row[INDICES.DANH_HIEU]) result.danh_hieu_list.push(String(row[INDICES.DANH_HIEU]));
        if (row[INDICES.SO_GHE_SV]) result.so_ghe_sv_list.push(String(row[INDICES.SO_GHE_SV]));
        if (row[INDICES.SO_GHE_PH]) result.so_ghe_ph_list.push(String(row[INDICES.SO_GHE_PH]));
        if (row[INDICES.CANH]) result.canh_list.push(String(row[INDICES.CANH]));
        if (row[INDICES.LOI_CHAO]) result.chao_mung_list.push(String(row[INDICES.LOI_CHAO]));
      }
    }
    
    // LỜI CHÚC MẶC ĐỊNH
    const defaultGreeting = "CHÀO MỪNG BẠN ĐẾN VỚI LỄ TÔN VINH KỲ SUMMER2025. CHÚC MỪNG BẠN ĐÃ ĐẠT ĐƯỢC THÀNH TỰU ĐÁNG NHỚ CỦA KỲ SUMMER2025. BTC CHÚC BẠN SẼ LUÔN MẠNH KHỎE, THÀNH CÔNG TRONG CON ĐƯỜNG HỌC TẬP VÀ SỰ NGHIỆP TƯƠNG LAI SAU NÀY.";

    if (result.found) {
      result.danh_hieu = [...new Set(result.danh_hieu_list)].join('; ');
      result.so_ghe_sv = [...new Set(result.so_ghe_sv_list)].join(', ');
      result.so_ghe_ph = [...new Set(result.so_ghe_ph_list)].join(', ');
      result.canh = [...new Set(result.canh_list)].join(', '); 
      result.chao_mung = result.chao_mung_list[0] || defaultGreeting;
      
      return result;
    }
    
    return { found: false, message: 'Không tìm thấy thông tin sinh viên có mã "' + mssv + '". Vui lòng kiểm tra lại.' };
    
  } catch (e) {
    return { found: false, message: 'Đã xảy ra lỗi hệ thống: ' + e.toString() };
  }
}

/**
 * Hàm ghi nhận Check-in
 */
function recordCheckin(data) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(CHECKIN_SHEET_NAME);

    if (!sheet) {
      sheet = ss.insertSheet(CHECKIN_SHEET_NAME);
      // Header: Họ và tên đứng trước MSSV (giống Sheet nguồn)
      sheet.appendRow(['Timestamp', 'Họ và tên', 'MSSV', 'Trạng thái', 
                          'Danh hiệu', 'Số ghế SV', 'Số ghế PH', 'Cánh']); 
    }
        
    const checkinTime = new Date();
    // Ghi dữ liệu vào cột tương ứng
    sheet.appendRow([
      checkinTime,
      data.ho_ten,    // Ghi Họ và tên vào Cột B
      data.mssv,      // Ghi MSSV vào Cột C
      'CHECKED IN',
      data.danh_hieu, 
      data.so_ghe_sv, 
      data.so_ghe_ph, 
      data.canh       
    ]); 
    
    return { success: true };
    
  } catch (e) {
    Logger.log("Lỗi ghi nhận check-in: " + e.toString());
    return { success: false, message: 'Lỗi ghi nhận: ' + e.toString() };
  }
}