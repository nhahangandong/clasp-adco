/**
 * PHẦN I. GIAO DIỆN MENU
 */

/**
 * 1. Tạo Menu phân loại nghiệp vụ rõ ràng
 */
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('NHÀ HÀNG AN ĐÔNG')
      .addItem('🔄 TÍNH TOÁN HỆ THỐNG (TỔNG)', 'tinhToanHeThong')
      .addSeparator()
      .addSubMenu(ui.createMenu('📝 ĐỊNH MỨC (DinhMuc)')
          .addItem('🧹 Lọc trùng cặp (Món + NL)', 'xuLyTrungDinhMuc')
          .addItem('🏷️ Cập nhật Tên Món & NL', 'dienTenThuCongDinhMuc')
          .addItem('⚡ Khôi phục XLOOKUP (Tên Món & NL)', 'khoiPhucCongThucDinhMuc'))
      .addSeparator()      
      .addSubMenu(ui.createMenu('📦 NGHIỆP VỤ NHẬP (MuaHang)')
          .addItem('🤖 1. Tự điền Mã NL (Dò Mapping)', 'tuDongDienMaMuaHang')
          .addItem('🔍 2. Kiểm tra mã chưa có ở Danh mục', 'kiemTraVaToMauMapping')
          .addItem('📥 3. Copy mã mới sang NguyenLieu', 'copyMaThieuSangNguyenLieu')
          .addSeparator()
          .addItem('🧹 Lọc trùng Mapping Mua Hàng', 'xuLyTrungMappingMuaHang')
          .addItem('🆔 Tạo mã & Xóa trùng ở Mapping NL', 'taoMaTuMapping')) // Tích hợp tạo + xóa trùng          
      .addSeparator()      
      .addSubMenu(ui.createMenu('💰 NGHIỆP VỤ BÁN (BanHang)')
          .addItem('🤖 1. Tự điền Mã Món (Dò Mapping)', 'tuDongDienMaBanHang')
          .addItem('🔍 2. Kiểm tra món chưa có ở Thực đơn', 'kiemTraVaToMauMappingBanHang')
          .addItem('📥 3. Copy món mới sang ThucDon', 'copyMonThieuSangThucDon')
          .addSeparator()
          .addItem('🧹 Lọc trùng Mapping Bán Hàng', 'xuLyTrungMappingBanHang')
          .addItem('🆔 Tạo mã & Xóa trùng ở Mapping Bán', 'taoMaTuMappingBanHang'))
      .addSeparator()
      .addItem('📝 Hướng dẫn sử dụng', 'huongDanScript')
      .addToUi();
}

/**
 * 2. HÀM HƯỚNG DẪN SỬ DỤNG (Bạn đã xóa nhầm)
 */
function huongDanScript() {
  var msg = "📘 HƯỚNG DẪN QUY TRÌNH QUẢN LÝ:\n\n" +
            "Bước 1: Nhập Tên hàng ở NguyenLieu/ThucDon -> Bôi đen -> Chọn 'Tạo Mã Hàng'.\n" +
            "Bước 2: Khai báo định mức nguyên liệu cho từng món ở sheet 'DinhMuc'.\n" +
            "Bước 3: Nhập hóa đơn mua ở 'MuaHang' (Nhớ nhập Số lượng, Hệ số, Đơn giá).\n" +
            "Bước 4: Nhập số lượng món bán được ở 'BanHang'.\n" +
            "Bước 5: Bấm 'Tính toán hệ thống' để cập nhật Tồn kho và Giá vốn (Food Cost).\n\n" +
            "⚠️ Lưu ý: Luôn chọn Mã từ danh sách xổ xuống (Dropdown) để tránh lỗi lệch dữ liệu.";
  SpreadsheetApp.getUi().alert(msg);
}

/**
 * Chủ động lọc trùng cho sheet DinhMuc
 * Khóa chính: Sự kết hợp giữa Mã Món (Cột A) và Mã NL (Cột C)
 */
function xuLyTrungDinhMuc() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("DinhMuc");
  if (!sheet) {
    SpreadsheetApp.getUi().alert("Không tìm thấy sheet DinhMuc!");
    return;
  }

  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return;

  const header = data[0];
  const rows = data.slice(1);
  const uniqueData = [];
  const seen = new Set();
  let countDeleted = 0;

  for (let i = 0; i < rows.length; i++) {
    let maMon = String(rows[i][0]).trim().toLowerCase(); // Cột A
    let maNL = String(rows[i][2]).trim().toLowerCase();  // Cột C (theo cấu trúc 6 cột)
    
    // Tạo cặp khóa duy nhất
    let key = maMon + "|" + maNL;

    if (maMon === "" || maNL === "") continue; 

    if (!seen.has(key)) {
      seen.add(key);
      uniqueData.push(rows[i]);
    } else {
      countDeleted++;
    }
  }

  if (countDeleted > 0) {
    sheet.clearContents();
    const finalData = [header].concat(uniqueData);
    sheet.getRange(1, 1, finalData.length, finalData[0].length).setValues(finalData);
    SpreadsheetApp.getUi().alert("✅ Đã xóa " + countDeleted + " định mức trùng (Cùng Món & cùng Nguyên liệu)!");
  } else {
    SpreadsheetApp.getUi().alert("🙌 Bảng định mức đã chuẩn xác, không có cặp trùng lặp.");
  }
}

/**
 * Khôi phục công thức XLOOKUP cho cột B và D của sheet DinhMuc
 */
function khoiPhucCongThucDinhMuc() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sDM = ss.getSheetByName("DinhMuc");
  const lastRow = sDM.getLastRow();
  
  if (lastRow < 2) return;

  // Cột B (index 2): Tra tên Món từ ThucDon dựa trên Mã Món (Cột A)
  // Công thức: =XLOOKUP(A2, ThucDon!$B$2:$B, ThucDon!$C$2:$C, "")
  sDM.getRange(2, 2, lastRow - 1, 1).setFormula("=XLOOKUP(A2, ThucDon!$B$2:$B, ThucDon!$C$2:$C, \"\")");
  
  // Cột D (index 4): Tra tên NL từ NguyenLieu dựa trên Mã NL (Cột C)
  // Công thức: =XLOOKUP(C2, NguyenLieu!$B$2:$B, NguyenLieu!$C$2:$C, "")
  sDM.getRange(2, 4, lastRow - 1, 1).setFormula("=XLOOKUP(C2, NguyenLieu!$B$2:$B, NguyenLieu!$C$2:$C, \"\")");
  sDM.getRange(2, 4, lastRow - 1, 1).setFormula("=XLOOKUP(C2, NguyenLieu!$B$2:$B, NguyenLieu!$E$2:$E, \"\")");
  
  SpreadsheetApp.getUi().alert("✅ Đã khôi phục công thức XLOOKUP cho sheet Định Mức!");
}

/**
 * Hàm điền Tên Món và Tên Nguyên Liệu vào sheet DinhMuc dựa trên Mã
 * Cột A: Mã Món -> Điền vào Cột B: Tên Món
 * Cột C: Mã NL -> Điền vào Cột D: Tên NL
 */
function dienTenThuCongDinhMuc() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sDM = ss.getSheetByName("DinhMuc");
  const sTD = ss.getSheetByName("ThucDon");
  const sNL = ss.getSheetByName("NguyenLieu");

  if (!sDM || !sTD || !sNL) {
    SpreadsheetApp.getUi().alert("Thiếu một trong các sheet: DinhMuc, ThucDon, NguyenLieu");
    return;
  }

  // 1. Tạo từ điển Tên Món (Mã ở cột B, Tên ở cột C của sheet ThucDon)
  const dataTD = sTD.getDataRange().getValues();
  let dictMon = {};
  for (let i = 1; i < dataTD.length; i++) {
    let maM = String(dataTD[i][1]).trim();
    if (maM) dictMon[maM] = dataTD[i][2]; // Tên món
  }

  // 2. Tạo từ điển Tên NL (Mã ở cột B, Tên ở cột C của sheet NguyenLieu)
  const dataNL = sNL.getDataRange().getValues();
  let dictNL = {};
  for (let i = 1; i < dataNL.length; i++) {
    let maNL = String(dataNL[i][1]).trim();
    if (maNL) dictNL[maNL] = dataNL[i][2]; // Tên nguyên liệu
  }

  // 3. Duyệt sheet DinhMuc và điền tên
  const lastRow = sDM.getLastRow();
  if (lastRow < 2) return;
  
  const rangeDM = sDM.getRange(2, 1, lastRow - 1, 5); // Lấy từ cột A đến E
  const dataDM = rangeDM.getValues();
  
  for (let i = 0; i < dataDM.length; i++) {
    let maM = String(dataDM[i][0]).trim(); // Cột A
    let maNL = String(dataDM[i][2]).trim(); // Cột C
    
    // Nếu tìm thấy mã món, điền vào cột B (index 1)
    if (dictMon[maM]) dataDM[i][1] = dictMon[maM];
    
    // Nếu tìm thấy mã NL, điền vào cột D (index 3)
    if (dictNL[maNL]) dataDM[i][3] = dictNL[maNL];
  }

  // 4. Ghi ngược lại dữ liệu vào sheet
  rangeDM.setValues(dataDM);
  SpreadsheetApp.getUi().alert("✅ Đã cập nhật xong Tên Món và Tên Nguyên Liệu tại sheet Định Mức!");
}

/**
 * 3. HÀM TÍNH TOÁN TỔNG HỢP (NHẬP - XUẤT - TỒN - FOOD COST)
 * Cấu trúc sheet NguyenLieu:
 * B (2): Mã SKU | G (7): Tồn đầu (Tay) | H (8): Nhập | I (9): Xuất | J (10): Tồn cuối | K (11): Giá vốn
 */
function tinhToanHeThong() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sNL = ss.getSheetByName("NguyenLieu"); 
  const sDM = ss.getSheetByName("DinhMuc");    
  const sMH = ss.getSheetByName("MuaHang");   
  const sBH = ss.getSheetByName("BanHang");   
  const sTD = ss.getSheetByName("ThucDon");
  const sMapNL = ss.getSheetByName("Mapping_MuaHang");
  const sMapBH = ss.getSheetByName("Mapping_BanHang");

  if (!sNL || !sDM || !sMH || !sBH || !sTD) {
    SpreadsheetApp.getUi().alert("Lỗi: Kiểm tra lại tên các sheet nghiệp vụ!");
    return;
  }

  // --- 1. LẤY TỪ ĐIỂN MAPPING (Dự phòng nếu cột mã trống) ---
  let tuDienNL = {};
  if (sMapNL) {
    let d = sMapNL.getDataRange().getValues();
    for (let i = 1; i < d.length; i++) tuDienNL[String(d[i][0]).trim().toLowerCase()] = String(d[i][2]).trim();
  }
  
  let tuDienMon = {};
  if (sMapBH) {
    let d = sMapBH.getDataRange().getValues();
    for (let i = 1; i < d.length; i++) tuDienMon[String(d[i][0]).trim().toLowerCase()] = String(d[i][2]).trim();
  }

  // --- 2. XỬ LÝ NHẬP KHO (MuaHang) ---
  const dataMH = sMH.getDataRange().getValues();
  let nhapKho = {}, thanhTienMH = {};
  for (let i = 1; i < dataMH.length; i++) {
    let tenHD = String(dataMH[i][2]).trim().toLowerCase(); 
    let ma = String(dataMH[i][3]).trim() || tuDienNL[tenHD]; 
    if (ma) {
      // Giả định MuaHang cũng có cấu trúc tương tự (SL Kho ở cột 7/H hoặc 8/I)
      // Bạn hãy điều chỉnh số 7 nếu SL Kho của MuaHang ở cột khác
      nhapKho[ma] = (nhapKho[ma] || 0) + (parseFloat(dataMH[i][7]) || 0); 
      thanhTienMH[ma] = (thanhTienMH[ma] || 0) + (parseFloat(dataMH[i][9]) || 0); 
    }
  }
  let giaVienNL = {};
  for (let ma in nhapKho) giaVienNL[ma] = nhapKho[ma] > 0 ? thanhTienMH[ma] / nhapKho[ma] : 0;

  // --- 3. XỬ LÝ ĐỊNH MỨC ---
  const dataDM = sDM.getDataRange().getValues();
  let mapDM = {};
  for (let i = 1; i < dataDM.length; i++) {
    let maM = String(dataDM[i][0]).trim(); // Mã món chuẩn ở cột A sheet DinhMuc
    if (!mapDM[maM]) mapDM[maM] = [];
    mapDM[maM].push({maNL: String(dataDM[i][2]).trim(), dm: parseFloat(dataDM[i][4]) || 0});
  }

  // --- 4. XỬ LÝ XUẤT KHO (BanHang) ---
  const dataBH = sBH.getDataRange().getValues();
  let xuatKho = {};
  for (let i = 1; i < dataBH.length; i++) {
    let tenMonBH = String(dataBH[i][2]).trim().toLowerCase(); // Cột C (2)
    let maM = String(dataBH[i][3]).trim() || tuDienMon[tenMonBH]; // Cột D (3)
    let slKhoXuat = parseFloat(dataBH[i][8]) || 0; // Cột I (8) - Số lượng kho

    if (maM && mapDM[maM]) {
      mapDM[maM].forEach(item => {
        // Xuất = Số lượng món bán * Định mức nguyên liệu
        xuatKho[item.maNL] = (xuatKho[item.maNL] || 0) + (slKhoXuat * item.dm);
      });
    }
  }

  // --- 5. GHI KẾT QUẢ VÀO NGUYENLIEU (H, I, J, K) ---
  const dataNL = sNL.getDataRange().getValues();
  let ketQuaTinhToan = []; 

  for (let i = 1; i < dataNL.length; i++) {
    let ma = String(dataNL[i][1]).trim(); // Cột B (1): Mã SKU
    if (!ma) { 
      ketQuaTinhToan.push(["", "", "", ""]); 
      continue; 
    }

    let tonDau = parseFloat(dataNL[i][6]) || 0; // Cột G (6): Tồn đầu nhập tay
    let n = nhapKho[ma] || 0;
    let x = xuatKho[ma] || 0;
    let tonCuoi = tonDau + n - x;
    let giaVon = giaVienNL[ma] || 0;

    ketQuaTinhToan.push([n, x, tonCuoi, giaVon]);
  }

  // Ghi dữ liệu từ cột H (8)
  if (ketQuaTinhToan.length > 0) {
    sNL.getRange(2, 8, ketQuaTinhToan.length, 4).setValues(ketQuaTinhToan);
  }

  // --- 6. CẬP NHẬT THUCDON ---
  const dataTD = sTD.getDataRange().getValues();
  let ketQuaTD = [];
  for (let i = 1; i < dataTD.length; i++) {
    let maM = String(dataTD[i][1]).trim(); 
    let giaBan = parseFloat(dataTD[i][4]) || 0; 
    let cost = 0;
    if (mapDM[maM]) {
      mapDM[maM].forEach(item => {
        cost += item.dm * (giaVienNL[item.maNL] || 0);
      });
    }
    ketQuaTD.push([cost, giaBan - cost]);
  }
  sTD.getRange(2, 6, ketQuaTD.length, 2).setValues(ketQuaTD);

  SpreadsheetApp.getUi().alert("✅ Đã cập nhật xong dữ liệu Thuế!\n- Số lượng xuất tính theo cột I (Số lượng kho) của sheet BanHang.");
}



/**
 * 4. CÁC HÀM TẠO MÃ HÀNG TỰ ĐỘNG
 */
function thucThiTaoMaHang() {
  const sheet = SpreadsheetApp.getActiveSheet();
  const range = sheet.getActiveRange();
  const values = range.getValues();
  
  if (!values || values.length === 0) return;

  // Xử lý tạo mã
  const result = values.map(row => {
    return row.map(cell => {
      return convertToCode(cell); 
    });
  });
  
  // XÁC ĐỊNH VỊ TRÍ GHI MÃ:
  // Nếu Mã nằm bên TRÁI cột Tên (Ví dụ chọn B, ghi vào A): dùng .offset(0, -1)
  // Nếu Mã nằm bên PHẢI cột Tên (Ví dụ chọn A, ghi vào B): dùng .offset(0, 1)
  
  try {
    range.offset(0, -1).setValues(result); 
    SpreadsheetApp.getUi().alert("🆔 Đã tạo mã hàng vào cột bên trái vùng chọn!");
  } catch (e) {
    // Nếu bên trái không có cột (đang chọn cột A), thì ghi đè lên chính nó
    range.setValues(result);
    SpreadsheetApp.getUi().alert("🆔 Đã tạo mã hàng (ghi đè do không có cột bên trái)!");
  }
}

function convertToCode(str) {
  if (typeof str !== 'string' || str === "") return str;
  str = str.toUpperCase().trim();
  str = str.replace(/À|Á|Ạ|Ả|Ã|Â|Ầ|Ấ|Ậ|Ẩ|Ẫ|Ă|Ằ|Ắ|Ặ|Ẳ|Ẵ/g, "A")
           .replace(/È|É|Ẹ|Ẻ|Ẽ|Ê|Ề|Ế|Ệ|Ể|Ễ/g, "E")
           .replace(/Ì|Í|Ị|Ỉ|Ĩ/g, "I")
           .replace(/Ò|Ó|Ọ|Ỏ|Õ|Ô|Ồ|Ố|Ộ|Ổ|Ỗ|Ơ|Ờ|Ớ|Ợ|Ở|Ỡ/g, "O")
           .replace(/Ù|Ú|Ụ|Ủ|Ũ|Ư|Ừ|Ứ|Ự|Ử|Ữ/g, "U")
           .replace(/Ỳ|Ý|Ỵ|Ỷ|Ỹ/g, "Y")
           .replace(/Đ/g, "D");
  str = str.normalize("NFD").replace(/[\u0300-\u036f]/g, "");
  str = str.replace(/\s+/g, "").replace(/[^A-Z0-9]/g, ""); 
  return str;
}

/**
 * Hàm mới: Xử lý và xóa bỏ các dòng trùng lặp trong sheet Mapping
 * Ưu tiên giữ lại dòng đầu tiên tìm thấy.
 */
function xuLyTrungMapping() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Mapping_MuaHang");
  if (!sheet) return;

  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return;

  const header = data[0];
  const rows = data.slice(1);
  const uniqueData = [];
  const seen = new Set();
  let countDeleted = 0;

  for (let i = 0; i < rows.length; i++) {
    // Dùng Tên Hóa Đơn (Cột A) làm khóa để kiểm tra trùng
    let key = String(rows[i][0]).trim().toLowerCase();
    if (key === "") continue; 

    if (!seen.has(key)) {
      seen.add(key);
      uniqueData.push(rows[i]);
    } else {
      countDeleted++;
    }
  }

  // Ghi lại dữ liệu sạch vào sheet
  if (countDeleted > 0) {
    sheet.clearContents();
    const finalData = [header].concat(uniqueData);
    sheet.getRange(1, 1, finalData.length, finalData[0].length).setValues(finalData);
    SpreadsheetApp.getUi().alert("✅ Đã xóa " + countDeleted + " dòng trùng lặp trong sheet Mapping.");
  } else {
    SpreadsheetApp.getUi().alert("👍 Chúc mừng! Sheet Mapping không có dữ liệu trùng.");
  }
}

/**
 * Nâng cấp hàm tạo mã: Kiểm tra trùng tên kho chuẩn trước khi tạo
 */
function taoMaTuMapping() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Mapping_MuaHang");
  const range = sheet.getActiveRange();
  const values = range.getValues();
  
  if (range.getColumn() !== 2) {
    SpreadsheetApp.getUi().alert("Lỗi: Hãy bôi đen các ô ở cột B (Tên Kho Chuẩn)!");
    return;
  }

  // 1. Xử lý tạo mã hàng
  const result = values.map(row => {
    let name = String(row[0]).trim();
    return [convertToCode(name)];
  });
  
  // 2. Ghi mã vào cột C
  range.offset(0, 1).setValues(result);

  // 3. Tự động gọi hàm xóa trùng sau khi tạo mã
  xuLyTrungMapping();
}

/**
 * 1. HÀM KIỂM TRA VÀ TÔ MÀU CÁC MÃ THIẾU Ở SHEET MAPPING
 */
function kiemTraVaToMauMapping() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sNL = ss.getSheetByName("NguyenLieu");
  const sMap = ss.getSheetByName("Mapping_MuaHang");

  if (!sNL || !sMap) return;

  // Lấy danh sách mã chuẩn bên NguyenLieu (Cột B)
  const dataNL = sNL.getDataRange().getValues();
  let setMaChuan = new Set();
  for (let i = 1; i < dataNL.length; i++) {
    if (dataNL[i][1]) setMaChuan.add(String(dataNL[i][1]).trim());
  }

  // Lấy vùng dữ liệu cột C bên Mapping (Cột thứ 3)
  const lastRowMap = sMap.getLastRow();
  if (lastRowMap < 2) return;
  const rangeMaMap = sMap.getRange(2, 3, lastRowMap - 1, 1);
  const dataMaMap = rangeMaMap.getValues();
  const backgrounds = [];

  let countMissing = 0;

  for (let i = 0; i < dataMaMap.length; i++) {
    let ma = String(dataMaMap[i][0]).trim();
    if (ma !== "" && !setMaChuan.has(ma)) {
      backgrounds.push(["#f4cccc"]); // Tô màu đỏ nhạt cho mã thiếu
      countMissing++;
    } else {
      backgrounds.push([null]); // Để trống (màu mặc định) nếu đã có
    }
  }

  // Cập nhật màu sắc lên sheet Mapping
  rangeMaMap.setBackgrounds(backgrounds);

  if (countMissing > 0) {
    SpreadsheetApp.getUi().alert("Tìm thấy " + countMissing + " mã hàng ở Mapping chưa có bên NguyenLieu (Đã tô màu đỏ).");
  } else {
    SpreadsheetApp.getUi().alert("✅ Tất cả mã hàng ở Mapping đã có đầy đủ bên NguyenLieu.");
  }
}

/**
 * 2. HÀM COPY CÁC MÃ THIẾU SANG SHEET NGUYEN LIEU
 */
function copyMaThieuSangNguyenLieu() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sNL = ss.getSheetByName("NguyenLieu");
  const sMap = ss.getSheetByName("Mapping_MuaHang");

  const dataNL = sNL.getDataRange().getValues();
  let setMaChuan = new Set();
  for (let i = 1; i < dataNL.length; i++) {
    if (dataNL[i][1]) setMaChuan.add(String(dataNL[i][1]).trim());
  }

  const dataMap = sMap.getDataRange().getValues();
  let newRows = [];
  let setDaThemTrongDotNay = new Set(); // Tránh trùng lặp ngay trong chính Mapping

  for (let i = 1; i < dataMap.length; i++) {
    let tenKhoChuan = dataMap[i][1]; // Cột B Mapping
    let maChuan = dataMap[i][2];    // Cột C Mapping

    if (maChuan && !setMaChuan.has(maChuan) && !setDaThemTrongDotNay.has(maChuan)) {
      // Cấu trúc hàng mới cho NguyenLieu: [Seq, Mã NL, Tên NL, ...]
      // Để trống Seq để hàm tính toán hệ thống tự điền hoặc bạn điền sau
      newRows.push(["", maChuan, tenKhoChuan]); 
      setDaThemTrongDotNay.add(maChuan);
    }
  }

  if (newRows.length > 0) {
    sNL.getRange(sNL.getLastRow() + 1, 1, newRows.length, 3).setValues(newRows);
    
    // Sau khi copy xong thì xóa màu đỏ ở Mapping
    const rangeMaMap = sMap.getRange(2, 3, sMap.getLastRow() - 1, 1);
    rangeMaMap.setBackground(null);
    
    SpreadsheetApp.getUi().alert("✅ Đã copy " + newRows.length + " mã mới sang NguyenLieu. Hãy chạy 'Tính toán hệ thống' để cập nhật số Seq.");
  } else {
    SpreadsheetApp.getUi().alert("Không có mã mới nào cần copy.");
  }
}

/**
 * Hàm tự động điền Mã NL vào sheet MuaHang dựa trên Tên HD và bảng Mapping
 */
function tuDongDienMaMuaHang() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sMH = ss.getSheetByName("MuaHang");
  const sMap = ss.getSheetByName("Mapping_MuaHang");
  
  if (!sMH || !sMap) return;

  // 1. Lấy dữ liệu Mapping
  const dataMap = sMap.getDataRange().getValues();
  let tuDienMap = {};
  for (let i = 1; i < dataMap.length; i++) {
    let tenHD = String(dataMap[i][0]).trim().toLowerCase();
    let maKho = String(dataMap[i][2]).trim();
    if (tenHD) tuDienMap[tenHD] = maKho;
  }

  // 2. Duyệt sheet MuaHang để điền mã
  const dataMH = sMH.getDataRange().getValues();
  let ketQuaMa = [];

  for (let i = 1; i < dataMH.length; i++) {
    let tenHangTrenHD = String(dataMH[i][2]).trim().toLowerCase(); // Cột C
    let maHienTai = String(dataMH[i][3]).trim(); // Cột D
    
    // Nếu chưa có mã thì mới điền
    if (maHienTai === "" && tenHangTrenHD !== "") {
      ketQuaMa.push([tuDienMap[tenHangTrenHD] || "CHƯA CÓ MAPPING"]);
    } else {
      ketQuaMa.push([maHienTai]);
    }
  }

  // Ghi kết quả lại vào cột D sheet MuaHang
  if (ketQuaMa.length > 0) {
    sMH.getRange(2, 4, ketQuaMa.length, 1).setValues(ketQuaMa);
    SpreadsheetApp.getUi().alert("✅ Đã xử lý xong cột Mã NL dựa trên Mapping!");
  }
}

/**
 * Chủ động lọc trùng cho Mapping_MuaHang
 * Khóa chính: Tên hàng hóa trên hóa đơn (Cột A)
 */
function xuLyTrungMappingMuaHang() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Mapping_MuaHang");
  if (!sheet) {
    SpreadsheetApp.getUi().alert("Không tìm thấy sheet Mapping_MuaHang!");
    return;
  }

  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return;

  const header = data[0];
  const rows = data.slice(1);
  const uniqueData = [];
  const seen = new Set();
  let countDeleted = 0;

  for (let i = 0; i < rows.length; i++) {
    // Cột A (index 0): Tên hàng hóa trên hóa đơn
    let key = String(rows[i][0]).trim().toLowerCase();
    if (key === "") continue; 

    if (!seen.has(key)) {
      seen.add(key);
      uniqueData.push(rows[i]);
    } else {
      countDeleted++;
    }
  }

  if (countDeleted > 0) {
    sheet.clearContents();
    const finalData = [header].concat(uniqueData);
    sheet.getRange(1, 1, finalData.length, finalData[0].length).setValues(finalData);
    SpreadsheetApp.getUi().alert("✅ Đã xóa " + countDeleted + " dòng trùng lặp tại Mapping Mua Hàng!");
  } else {
    SpreadsheetApp.getUi().alert("🙌 Chúc mừng! Dữ liệu Mapping Mua Hàng đã sạch sẽ, không có dòng trùng.");
  }
}

/**
 * PHẦN III. BÁN HÀNG
 */
 
/**
 * 2.1 Hàm tự động điền Mã Món vào sheet BanHang dựa trên Tên App và bảng Mapping_BanHang
 */
/**
 * Hàm tự động điền Mã Món vào sheet BanHang dựa trên Tên Món (Cột C) và bảng Mapping_BanHang
 */
function tuDongDienMaBanHang() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sBH = ss.getSheetByName("BanHang");
  const sMapBH = ss.getSheetByName("Mapping_BanHang");
  
  if (!sBH || !sMapBH) {
    SpreadsheetApp.getUi().alert("Thiếu sheet BanHang hoặc Mapping_BanHang!");
    return;
  }

  // 1. Lấy dữ liệu Mapping Bán Hàng (Tên App ở cột A -> Mã Món ở cột C)
  const dataMap = sMapBH.getDataRange().getValues();
  let tuDienMapBH = {};
  for (let i = 1; i < dataMap.length; i++) {
    let tenApp = String(dataMap[i][0]).trim().toLowerCase();
    let maMon = String(dataMap[i][2]).trim(); // Cột C của sheet Mapping_BanHang
    if (tenApp) tuDienMapBH[tenApp] = maMon;
  }

  // 2. Duyệt sheet BanHang để điền mã vào cột D (Index 3)
  const dataBH = sBH.getDataRange().getValues();
  let ketQuaMa = [];

  for (let i = 1; i < dataBH.length; i++) {
    let tenMonTrenApp = String(dataBH[i][2]).trim().toLowerCase(); // Cột C: Tên Món
    let maHienTai = String(dataBH[i][3]).trim(); // Cột D: Mã Món
    
    // Nếu chưa có mã thì mới điền từ Mapping
    if (maHienTai === "" && tenMonTrenApp !== "") {
      let maTuMap = tuDienMapBH[tenMonTrenApp];
      ketQuaMa.push([maTuMap || "CHƯA CÓ MAPPING"]);
    } else {
      ketQuaMa.push([maHienTai]);
    }
  }

  // 3. Ghi kết quả vào cột D (Cột số 4) từ dòng thứ 2
  if (ketQuaMa.length > 0) {
    sBH.getRange(2, 4, ketQuaMa.length, 1).setValues(ketQuaMa);
    SpreadsheetApp.getUi().alert("✅ Đã xử lý xong cột Mã Món dựa trên Mapping!");
  }

  // (Tùy chọn) Cập nhật Data Validation cho cột D tại BanHang
  const sTD = ss.getSheetByName("ThucDon");
  const rangeMaBH = sBH.getRange("D2:D" + sBH.getMaxRows());
  const rule = SpreadsheetApp.newDataValidation()
                .requireValueInRange(sTD.getRange("B2:B" + sTD.getMaxRows()), true)
                .build();
  rangeMaBH.setDataValidation(rule);
}

/**
 * Kiểm tra món thiếu ở Mapping_BanHang so với ThucDon
 */
function kiemTraVaToMauMappingBanHang() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sTD = ss.getSheetByName("ThucDon");
  const sMap = ss.getSheetByName("Mapping_BanHang");
  if (!sTD || !sMap) return;

  const dataTD = sTD.getDataRange().getValues();
  let setMaChuan = new Set();
  for (let i = 1; i < dataTD.length; i++) if (dataTD[i][1]) setMaChuan.add(String(dataTD[i][1]).trim());

  const lastRow = sMap.getLastRow();
  if (lastRow < 2) return;
  const rangeMa = sMap.getRange(2, 3, lastRow - 1, 1);
  const dataMa = rangeMa.getValues();
  const bg = dataMa.map(row => (row[0] !== "" && !setMaChuan.has(String(row[0]).trim())) ? ["#f4cccc"] : [null]);
  
  rangeMa.setBackgrounds(bg);
  SpreadsheetApp.getUi().alert("Đã kiểm tra xong các món bán!");
}

/**
 * Copy món mới từ Mapping sang ThucDon
 */
function copyMonThieuSangThucDon() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sTD = ss.getSheetByName("ThucDon");
  const sMap = ss.getSheetByName("Mapping_BanHang");
  
  const setMaChuan = new Set(sTD.getDataRange().getValues().map(r => String(r[1]).trim()));
  const dataMap = sMap.getDataRange().getValues();
  let newRows = [];
  let daThem = new Set();

  for (let i = 1; i < dataMap.length; i++) {
    let ma = String(dataMap[i][2]).trim();
    if (ma && !setMaChuan.has(ma) && !daThem.has(ma)) {
      newRows.push(["", ma, dataMap[i][1]]); // Seq, Mã, Tên chuẩn
      daThem.add(ma);
    }
  }

  if (newRows.length > 0) {
    sTD.getRange(sTD.getLastRow() + 1, 1, newRows.length, 3).setValues(newRows);
    SpreadsheetApp.getUi().alert("Đã copy " + newRows.length + " món mới sang Thực Đơn!");
  }
}

/**
 * Hàm tạo mã hàng từ cột Tên Món Chuẩn (B) sang cột Mã Món (C) tại sheet Mapping_BanHang
 * Sau đó tự động chạy lọc trùng cho sheet này.
 */
function taoMaTuMappingBanHang() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Mapping_BanHang");
  
  if (!sheet) {
    SpreadsheetApp.getUi().alert("Không tìm thấy sheet Mapping_BanHang!");
    return;
  }
  
  const range = sheet.getActiveRange();
  const col = range.getColumn();
  
  // Kiểm tra nếu người dùng không bôi đen cột B (Tên Món Chuẩn)
  if (col !== 2) {
    SpreadsheetApp.getUi().alert("Hãy bôi đen các ô ở cột B (Tên Món Chuẩn) để tạo mã.");
    return;
  }

  const values = range.getValues();
  // Sử dụng hàm convertToCode đã có sẵn trong Script của bạn
  const result = values.map(row => [convertToCode(row[0])]);
  
  // Ghi mã vào cột C (offset từ cột B sang phải 1 cột)
  range.offset(0, 1).setValues(result);
  
  // Tự động gọi hàm xóa trùng cho mảng Bán hàng
  xuLyTrungMappingBanHang();
  
  SpreadsheetApp.getUi().alert("✅ Đã tạo mã món và làm sạch dữ liệu trùng tại Mapping Bán Hàng!");
}

/**
 * Xử lý và xóa bỏ các dòng trùng lặp trong sheet Mapping_BanHang
 * Dựa trên Tên Món trên App (Cột A)
 */
function xuLyTrungMappingBanHang() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Mapping_BanHang");
  if (!sheet) return;

  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return;

  const header = data[0];
  const rows = data.slice(1);
  const uniqueData = [];
  const seen = new Set();
  let countDeleted = 0;

  for (let i = 0; i < rows.length; i++) {
    // Khóa kiểm tra trùng là Tên trên App (Cột A)
    let key = String(rows[i][0]).trim().toLowerCase();
    if (key === "") continue; 

    if (!seen.has(key)) {
      seen.add(key);
      uniqueData.push(rows[i]);
    } else {
      countDeleted++;
    }
  }

  if (countDeleted > 0) {
    sheet.clearContents();
    const finalData = [header].concat(uniqueData);
    sheet.getRange(1, 1, finalData.length, finalData[0].length).setValues(finalData);
  }
}

/**
 * Chủ động lọc trùng cho Mapping_BanHang
 * Khóa chính: Tên món trên App/Phần mềm (Cột A)
 */
function xuLyTrungMappingBanHang() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Mapping_BanHang");
  if (!sheet) {
    SpreadsheetApp.getUi().alert("Không tìm thấy sheet Mapping_BanHang!");
    return;
  }

  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return;

  const header = data[0];
  const rows = data.slice(1);
  const uniqueData = [];
  const seen = new Set();
  let countDeleted = 0;

  for (let i = 0; i < rows.length; i++) {
    // Cột A (index 0): Tên món trên App
    let key = String(rows[i][0]).trim().toLowerCase();
    if (key === "") continue; 

    if (!seen.has(key)) {
      seen.add(key);
      uniqueData.push(rows[i]);
    } else {
      countDeleted++;
    }
  }

  if (countDeleted > 0) {
    sheet.clearContents();
    const finalData = [header].concat(uniqueData);
    sheet.getRange(1, 1, finalData.length, finalData[0].length).setValues(finalData);
    SpreadsheetApp.getUi().alert("✅ Đã xóa " + countDeleted + " dòng trùng lặp tại Mapping Bán Hàng!");
  } else {
    SpreadsheetApp.getUi().alert("🙌 Dữ liệu Mapping Bán Hàng đã chuẩn xác, không có dòng trùng.");
  }
}

