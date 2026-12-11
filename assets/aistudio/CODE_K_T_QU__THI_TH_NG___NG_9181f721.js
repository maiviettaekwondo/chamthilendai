/**
 * =========================================================================
 * GOOGLE APPS SCRIPT: ĐỌC GHI & ĐỒNG BỘ KẾT QUẢ THI THĂNG ĐẲNG
 * Bảng tính: KẾT QUẢ THI THĂNG ĐẲNG (Tab chính: CHAM_DIEM | Tab phụ: LOGIN)
 * Căn cứ: Chuẩn VTF 2026 - Võ Đường Mai Việt
 * ĐỌC GHI CHUẨN XÁC 100% THEO ĐÚNG 11 CỘT (A -> K / INDEX 0 -> 10)
 * =========================================================================
 */

// Định nghĩa vị trí 11 Cột chuẩn xác theo ảnh tab CHAM_DIEM (Cột A -> K):
var RES_COL_IDX = {
  STT: 0,        // Cột A: STT (đã có sẵn số 1, 2, 3...)
  SBD: 1,        // Cột B: Mã thí sinh
  HO_TEN: 2,     // Cột C: Họ và tên
  DANG: 3,       // Cột D: Đẳng đăng ký
  KY_THUAT: 4,   // Cột E: Kỹ thuật (Điểm Môn 1)
  QUYEN_1: 5,    // Cột F: Quyền Bài I (Bài Quyền 1 Quy Định)
  QUYEN_2: 6,    // Cột G: Quyền Bài II (Bài Quyền 2 Bốc Thăm/Tự Chọn)
  DOI_LUYEN: 7,  // Cột H: Đối luyện (Điểm Môn 3)
  DOI_KHANG: 8,  // Cột I: Đối kháng (Điểm Môn 4)
  THE_LUC: 9,    // Cột J: Thể lực (Điểm Môn 5)
  TONG_DIEM: 10  // Cột K: Tổng Điểm (Trung bình cộng các môn thi thực hành)
};

// Vị trí 10 Cột cho tab phụ DANH_SACH_THI (nếu có):
var CAND_COL_IDX = {
  STT: 0, SBD: 1, HO_TEN: 2, NGAY_SINH: 3, GIOI_TINH: 4,
  DON_VI: 5, TINH_THANH: 6, HLV: 7, DANG_HIEN_TAI: 8, DANG_DANG_KY: 9
};

/**
 * 1. HÀM XỬ LÝ GET REQUEST (ĐỌC DỮ LIỆU TỪ SHEET CHAM_DIEM & LOGIN)
 */
function doGet(e) {
  try {
    var params = (e && e.parameter) ? e.parameter : {};
    var action = params.action || 'getScores';
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    // 1.1 Kiểm tra kết nối (Ping)
    if (action === 'ping' || action === 'test') {
      return jsonResponse({
        success: true,
        message: 'Kết nối thành công với KẾT QUẢ THI THĂNG ĐẲNG!',
        spreadsheetName: ss.getName(),
        sheets: ss.getSheets().map(function(s) { return s.getName(); }),
        format: 'CHAM_DIEM (11 Cột Index 0-10: STT, Mã thí sinh, Họ tên, Đẳng, Kỹ thuật, Quyền 1, Quyền 2, Đối luyện, Đối kháng, Thể lực, Tổng Điểm)',
        time: new Date().toISOString()
      });
    }

    // 1.2 Đọc danh sách tài khoản từ tab LOGIN
    if (action === 'getLoginUsers') {
      var loginSheet = ss.getSheetByName('LOGIN') || ss.getSheetByName('login');
      if (!loginSheet) return jsonResponse({ success: false, message: 'Chưa có sheet LOGIN', data: [] });
      var loginRows = loginSheet.getDataRange().getValues();
      var users = [];
      for (var u = 1; u < loginRows.length; u++) {
        var r = loginRows[u];
        if (r[1] === undefined || r[1] === '') continue;
        users.push({
          userId: r[0] || u,
          username: String(r[1]).trim(),
          password: String(r[2] !== undefined ? r[2] : '').trim(),
          displayName: r[3] || '',
          role: r[4] || 'user'
        });
      }
      return jsonResponse({ success: true, count: users.length, data: users });
    }

    // 1.3 Đọc danh sách thí sinh từ tab DANH_SACH_THI (nếu có)
    if (action === 'getCandidates') {
      var candSheet = ss.getSheetByName('DANH_SACH_THI') || ss.getSheetByName('DS THI THĂNG ĐẲNG');
      if (!candSheet) {
        candSheet = findScoreSheet(ss);
      }
      if (!candSheet) return jsonResponse({ success: false, message: 'Chưa có danh sách', data: [] });
      var cRows = candSheet.getDataRange().getValues();
      var candList = [];
      for (var ci = 1; ci < cRows.length; ci++) {
        var cr = cRows[ci];
        var sbd = String(cr[RES_COL_IDX.SBD] || '').trim();
        var hoTen = String(cr[RES_COL_IDX.HO_TEN] || '').trim();
        if (!sbd && !hoTen) continue;
        candList.push({
          stt: cr[0] || ci,
          id: sbd,
          fullName: hoTen,
          birthYear: (cr.length > 3 && cr[3]) ? cr[3] : 2004,
          gender: (cr.length > 4 && cr[4]) ? cr[4] : 'Nam',
          club: (cr.length > 5 && cr[5]) ? cr[5] : 'Võ Đường Mai Việt',
          targetBelt: String(cr[RES_COL_IDX.DANG] || 'Huyền Đai Đệ Nhất Đẳng').trim(),
          arenaId: 'san-1'
        });
      }
      return jsonResponse({ success: true, count: candList.length, data: candList });
    }

    // 1.4 Đọc dữ liệu bảng điểm / thí sinh từ tab CHAM_DIEM (11 Cột A-K)
    var sheet = findScoreSheet(ss);
    if (!sheet) {
      return jsonResponse({
        success: false,
        message: 'Không tìm thấy sheet CHAM_DIEM trong bảng tính!',
        data: []
      });
    }

    var rows = sheet.getDataRange().getValues();
    var scoresList = [];

    for (var i = 1; i < rows.length; i++) {
      var row = rows[i];
      var sbd = String(row[RES_COL_IDX.SBD] || '').trim();
      var hoTen = String(row[RES_COL_IDX.HO_TEN] || '').trim();

      // Bỏ qua dòng nếu chưa có thí sinh
      if (!sbd && !hoTen) continue;

      var totalVal = row[RES_COL_IDX.TONG_DIEM];
      var numTotal = (totalVal !== '' && totalVal !== null && !isNaN(Number(totalVal))) ? Number(totalVal) : null;

      scoresList.push({
        stt: row[RES_COL_IDX.STT] || i,
        candidateId: sbd,
        id: sbd,
        fullName: hoTen,
        targetBelt: String(row[RES_COL_IDX.DANG] || '').trim(),
        kyThuat: parseScore(row[RES_COL_IDX.KY_THUAT]),
        quyen1: parseScore(row[RES_COL_IDX.QUYEN_1]),
        quyen2: parseScore(row[RES_COL_IDX.QUYEN_2]),
        doiLuyen: parseScore(row[RES_COL_IDX.DOI_LUYEN]),
        doiKhang: parseScore(row[RES_COL_IDX.DOI_KHANG]),
        theLuc: parseScore(row[RES_COL_IDX.THE_LUC]),
        totalScore: numTotal,
        result: numTotal !== null ? (numTotal >= 5.0 ? 'ĐẠT' : 'CHƯA ĐẠT') : ''
      });
    }

    return jsonResponse({
      success: true,
      message: 'Đã tải ' + scoresList.length + ' bản ghi điểm từ tab ' + sheet.getName(),
      count: scoresList.length,
      data: scoresList
    });

  } catch (err) {
    return jsonResponse({
      success: false,
      message: 'Lỗi đọc dữ liệu: ' + err.toString(),
      error: err.toString()
    });
  }
}

/**
 * 2. HÀM XỬ LÝ POST REQUEST (LƯU ĐIỂM & ĐỒNG BỘ THÍ SINH VÀO TAB CHAM_DIEM)
 */
function doPost(e) {
  try {
    var raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    var payload = {};
    try {
      payload = JSON.parse(raw);
    } catch (parseErr) {
      payload = (e && e.parameter) ? e.parameter : {};
    }

    var action = payload.action || (e && e.parameter ? e.parameter.action : '');
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = findScoreSheet(ss) || ss.insertSheet('CHAM_DIEM');

    var existingRows = sheet.getDataRange().getValues();

    // 2.1 ĐỒNG BỘ THÍ SINH TỪ BẢNG DS THI SANG BẢNG CHAM_DIEM (ĐIỀN VÀO CỘT A, B, C, D)
    if (action === 'syncCandidatesToResults' || action === 'syncCandidates') {
      var candidates = payload.candidates || [];
      var filledCount = 0;

      for (var c = 0; c < candidates.length; c++) {
        var cand = candidates[c];
        var sbd = String(cand.id || '').trim();
        var hoTen = String(cand.fullName || '').trim();
        var dangDK = String(cand.targetBelt || 'Huyền Đai Đệ Nhất Đẳng').trim();
        var stt = cand.stt || (c + 1);

        if (!sbd && !hoTen) continue;

        // Tìm xem thí sinh đã có dòng trên sheet chưa (khớp Mã thí sinh ở Cột B)
        var targetRow = -1;
        for (var r = 1; r < existingRows.length; r++) {
          if (String(existingRows[r][RES_COL_IDX.SBD] || '').trim().toUpperCase() === sbd.toUpperCase()) {
            targetRow = r + 1;
            break;
          }
        }

        // Tận dụng dòng có sẵn nếu STT (Cột A) trùng nhưng Cột B trống (như bảng có sẵn STT 1..200)
        if (targetRow === -1) {
          for (var r2 = 1; r2 < existingRows.length; r2++) {
            var existSbd = String(existingRows[r2][RES_COL_IDX.SBD] || '').trim();
            var existStt = Number(existingRows[r2][RES_COL_IDX.STT]);
            if (!existSbd && existStt === Number(stt)) {
              targetRow = r2 + 1;
              break;
            }
          }
        }

        // Nếu vẫn chưa có, tìm dòng đầu tiên trống Cột B
        if (targetRow === -1) {
          for (var r3 = 1; r3 < existingRows.length; r3++) {
            if (!String(existingRows[r3][RES_COL_IDX.SBD] || '').trim()) {
              targetRow = r3 + 1;
              break;
            }
          }
        }

        if (targetRow > 0) {
          sheet.getRange(targetRow, 1, 1, 4).setValues([[stt, sbd, hoTen, dangDK]]);
          existingRows[targetRow - 1][RES_COL_IDX.STT] = stt;
          existingRows[targetRow - 1][RES_COL_IDX.SBD] = sbd;
          existingRows[targetRow - 1][RES_COL_IDX.HO_TEN] = hoTen;
          existingRows[targetRow - 1][RES_COL_IDX.DANG] = dangDK;
          filledCount++;
        } else {
          sheet.appendRow([stt, sbd, hoTen, dangDK, '', '', '', '', '', '', '']);
          filledCount++;
        }
      }

      return jsonResponse({
        success: true,
        message: 'Đã đồng bộ ' + filledCount + ' thí sinh vào bảng CHAM_DIEM thành công!',
        count: filledCount
      });
    }

    // 2.2 GHI ĐIỂM THI VÀ TÍNH TỔNG ĐIỂM (11 CỘT A -> K THEO INDEX)
    if (action === 'syncAllFromApp' || action === 'saveScores' || action === 'saveRound') {
      var candList = payload.candidates || [];
      var resultsMap = payload.results || {};
      var scoredCount = 0;

      for (var idx = 0; idx < candList.length; idx++) {
        var cand = candList[idx];
        var sbd = String(cand.id || '').trim();
        if (!sbd) continue;

        var res = resultsMap[cand.id] || resultsMap[sbd.toUpperCase()];
        var details = res ? (res.diem_chi_tiet || {}) : {};

        // Tìm dòng ghi điểm:
        // 1. Khớp SBD ở Cột B
        var targetRow = -1;
        for (var r = 1; r < existingRows.length; r++) {
          if (String(existingRows[r][RES_COL_IDX.SBD] || '').trim().toUpperCase() === sbd.toUpperCase()) {
            targetRow = r + 1;
            break;
          }
        }

        // 2. Tận dụng dòng có STT khớp nhưng Cột B trống (như ảnh chụp mẫu đã đánh sẵn STT 1..200)
        if (targetRow === -1) {
          var candStt = Number(cand.stt || (idx + 1));
          for (var r2 = 1; r2 < existingRows.length; r2++) {
            var existSbd = String(existingRows[r2][RES_COL_IDX.SBD] || '').trim();
            var existStt = Number(existingRows[r2][RES_COL_IDX.STT]);
            if (!existSbd && existStt === candStt) {
              targetRow = r2 + 1;
              break;
            }
          }
        }

        // 3. Tìm dòng trống đầu tiên
        if (targetRow === -1) {
          for (var r3 = 1; r3 < existingRows.length; r3++) {
            if (!String(existingRows[r3][RES_COL_IDX.SBD] || '').trim()) {
              targetRow = r3 + 1;
              break;
            }
          }
        }

        var oldRow = (targetRow > 0 && existingRows[targetRow - 1]) ? existingRows[targetRow - 1] : null;

        // Trích xuất điểm: ưu tiên điểm mới gửi > 0, nếu đợt gửi này chưa có môn đó thì giữ nguyên điểm đã có trên sheet
        var kt = extractScoreValue(details.ky_thuat, oldRow ? oldRow[RES_COL_IDX.KY_THUAT] : '');
        var q1 = extractScoreValue(details.quyen_1, oldRow ? oldRow[RES_COL_IDX.QUYEN_1] : '');
        var q2 = extractScoreValue(details.quyen_2, oldRow ? oldRow[RES_COL_IDX.QUYEN_2] : '');
        var dl = extractScoreValue(details.doi_luyen, oldRow ? oldRow[RES_COL_IDX.DOI_LUYEN] : '');
        var dk = extractScoreValue(details.doi_khang, oldRow ? oldRow[RES_COL_IDX.DOI_KHANG] : '');
        var tl = extractScoreValue(details.the_luc, oldRow ? oldRow[RES_COL_IDX.THE_LUC] : '');

        // Tính điểm trung bình (Tổng Điểm - Cột K): chỉ tính các môn đã chấm (> 0)
        var validScores = [kt, q1, q2, dl, dk, tl].filter(function(v) {
          return v !== '' && v !== null && !isNaN(Number(v)) && Number(v) > 0;
        });

        var dtb = '';
        if (res && res.diem_so !== undefined && res.diem_so !== null && !isNaN(Number(res.diem_so)) && Number(res.diem_so) > 0) {
          dtb = Number(res.diem_so);
        } else if (validScores.length > 0) {
          var sum = 0;
          for (var s = 0; s < validScores.length; s++) sum += Number(validScores[s]);
          dtb = Math.round((sum / validScores.length) * 10) / 10;
        } else if (oldRow && oldRow[RES_COL_IDX.TONG_DIEM] !== '') {
          dtb = oldRow[RES_COL_IDX.TONG_DIEM];
        }

        // Mảng đúng 11 cột A-K (Index 0..10)
        var rowValues = [
          cand.stt || (idx + 1),
          sbd,
          cand.fullName || (oldRow ? oldRow[RES_COL_IDX.HO_TEN] : ''),
          cand.targetBelt || (oldRow ? oldRow[RES_COL_IDX.DANG] : 'Huyền Đai Đệ Nhất Đẳng'),
          kt,
          q1,
          q2,
          dl,
          dk,
          tl,
          dtb
        ];

        if (targetRow > 0) {
          sheet.getRange(targetRow, 1, 1, 11).setValues([rowValues]);
          existingRows[targetRow - 1] = rowValues;
          scoredCount++;
        } else {
          sheet.appendRow(rowValues);
          scoredCount++;
        }
      }

      return jsonResponse({
        success: true,
        message: 'Đã lưu điểm cho ' + scoredCount + ' thí sinh lên bảng CHAM_DIEM (11 Cột Index A-K)!',
        count: scoredCount
      });
    }

    return jsonResponse({ success: false, message: 'Lệnh không hợp lệ: ' + action });

  } catch (err) {
    return jsonResponse({ success: false, message: 'Lỗi: ' + err.toString() });
  }
}

/**
 * 3. HÀM TÌM SHEET CHAM_DIEM THÔNG MINH
 */
function findScoreSheet(ss) {
  var names = ['CHAM_DIEM', 'CHẤM ĐIỂM', 'CHAM DIEM', 'KET_QUA_THI_THANG_DANG', 'KET QUA', 'Sheet1'];
  for (var i = 0; i < names.length; i++) {
    var s = ss.getSheetByName(names[i]);
    if (s) return s;
  }
  return ss.getSheets()[0];
}

/**
 * 4. TỰ ĐỘNG TÍNH LẠI CỘT TỔNG ĐIỂM (CỘT K - INDEX 10)
 */
function recalculateTotalScores() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = findScoreSheet(ss);
  if (!sheet) return 0;
  var rows = sheet.getDataRange().getValues();
  var updated = 0;

  for (var r = 1; r < rows.length; r++) {
    var row = rows[r];
    if (!row[RES_COL_IDX.SBD]) continue;

    var scores = [];
    for (var c = RES_COL_IDX.KY_THUAT; c <= RES_COL_IDX.THE_LUC; c++) {
      var val = row[c];
      if (val !== '' && val !== null && !isNaN(Number(val)) && Number(val) > 0) {
        scores.push(Number(val));
      }
    }

    if (scores.length > 0) {
      var sum = 0;
      for (var s = 0; s < scores.length; s++) sum += scores[s];
      var avg = Math.round((sum / scores.length) * 10) / 10;
      sheet.getRange(r + 1, RES_COL_IDX.TONG_DIEM + 1).setValue(avg);
      updated++;
    }
  }
  return updated;
}

/**
 * 5. CÁC HÀM TIỆN ÍCH HỖ TRỢ
 */
function extractScoreValue(val, existingVal) {
  if (val !== undefined && val !== null && val !== '' && !isNaN(Number(val)) && Number(val) > 0) {
    return Number(val);
  }
  if (existingVal !== undefined && existingVal !== null && existingVal !== '' && !isNaN(Number(existingVal)) && Number(existingVal) > 0) {
    return Number(existingVal);
  }
  return '';
}

function parseScore(val) {
  if (val === '' || val === null || val === undefined) return null;
  var n = Number(val);
  return isNaN(n) ? null : n;
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * 6. TẠO MENU TIỆN ÍCH TRÊN GOOGLE SHEETS
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🥋 KẾT QUẢ THI THĂNG ĐẲNG')
    .addItem('1. Tính lại Tổng Điểm (Cột K) tự động', 'menuRecalculateScores')
    .addItem('2. Định dạng lại bảng 11 cột A-K', 'menuFormatChamDiem')
    .addToUi();
}

function menuRecalculateScores() {
  var count = recalculateTotalScores();
  SpreadsheetApp.getUi().alert('Đã tính toán và cập nhật Tổng Điểm (Cột K) cho ' + count + ' thí sinh!');
}

function menuFormatChamDiem() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = findScoreSheet(ss);
  if (sheet.getLastRow() >= 1) {
    sheet.getRange(1, 1, 1, 11).setFontWeight('bold').setBackground('#1a365d').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  }
  SpreadsheetApp.getUi().alert('Đã định dạng tiêu đề 11 cột cho tab ' + sheet.getName());
}