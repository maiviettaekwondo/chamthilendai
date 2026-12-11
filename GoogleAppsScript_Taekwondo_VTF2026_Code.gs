/**
 * =========================================================================
 * GOOGLE APPS SCRIPT (Code.gs) - BẢNG CHẤM ĐIỂM THI LÊN ĐAI TAEKWONDO
 * Cấu trúc chuẩn theo mẫu DANH_SACH_THI (Hàng 7 là tiêu đề 9 cột A -> I):
 *   A: STT (001, 002...)
 *   B: Họ tên thí sinh
 *   C: CĐ (Cấp Đai)
 *   D: Căn bản kỹ thuật tay, chân
 *   E: Quyền
 *   F: Đối luyện
 *   G: Đối kháng
 *   H: Thể lực
 *   I: Kết quả
 *
 * Quy tắc đọc & ghi:
 *   1. Đọc danh sách thí sinh từ Hàng 8 trở đi (A8:C...), tự bỏ qua dòng tiêu đề Hàng 7.
 *   2. Sau mỗi lượt thi:
 *      - Mặc định tự tạo sheet KET_QUA (sao chép nguyên mẫu DANH_SACH_THI) nếu chưa có.
 *      - Nếu tắt tạo KET_QUA (targetSheetMode = 'danh_sach_thi') sẽ ghi trực tiếp lên DANH_SACH_THI.
 *      - CHỈ GHI ĐIỂM vào vùng D8:H8, D9:H9, D10:H10... (5 cột D -> H), giữ nguyên A-C và cột I.
 * =========================================================================
 */

var HEADER_COLS = {
  STT: 0,       // Cột A: STT
  HO_TEN: 1,    // Cột B: Họ tên thí sinh
  CD: 2,        // Cột C: CĐ
  KY_THUAT: 3,  // Cột D: Căn bản kỹ thuật tay, chân
  QUYEN: 4,     // Cột E: Quyền
  DOI_LUYEN: 5, // Cột F: Đối luyện
  DOI_KHANG: 6, // Cột G: Đối kháng
  THE_LUC: 7,   // Cột H: Thể lực
  KET_QUA: 8    // Cột I: Kết quả
};

var DEFAULT_HEADERS = [
  'STT',
  'Họ tên thí sinh',
  'CĐ',
  'Căn bản kỹ thuật tay, chân',
  'Quyền',
  'Đối luyện',
  'Đối kháng',
  'Thể lực',
  'Kết quả'
];

/**
 * 1. XỬ LÝ GET REQUEST (KIỂM TRA KẾT NỐI, ĐỌC THÍ SINH, ĐỌC ĐIỂM, ĐỌC LOGIN)
 */
function doGet(e) {
  try {
    var params = (e && e.parameter) ? e.parameter : {};
    var action = params.action || 'getScores';
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    // 1.1 Kiểm tra kết nối (Ping) & trả về tiêu đề cột từ Hàng 7
    if (action === 'ping' || action === 'test') {
      var dsSheet = findDanhSachSheet(ss);
      var kqSheet = findKetQuaSheet(ss);
      var struct = dsSheet ? detectSheetStructure(dsSheet) : null;
      return jsonResponse({
        success: true,
        message: 'Kết nối thành công với "' + ss.getName() + '"!',
        spreadsheetName: ss.getName(),
        sheets: ss.getSheets().map(function(s) { return s.getName(); }),
        hasKetQuaSheet: !!kqSheet,
        hasDanhSachSheet: !!dsSheet,
        examTitle: struct ? struct.examTitle : '',
        headers: struct ? struct.headers : DEFAULT_HEADERS,
        headerRow: struct ? (struct.headerRowIdx + 1) : 7,
        dataStartRow: struct ? (struct.dataStartIdx + 1) : 8,
        time: new Date().toISOString()
      });
    }

    // 1.2 Đọc danh sách tài khoản từ sheet LOGIN (nếu có)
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
          role: r[4] || 'user',
          arenaId: r.length > 5 && r[5] ? String(r[5]).trim() : '',
          judgeId: r.length > 6 && r[6] ? String(r[6]).trim() : ''
        });
      }
      return jsonResponse({ success: true, count: users.length, data: users });
    }

    // 1.3 Đọc thông tin thí sinh từ DANH_SACH_THI (Hàng 7 là tiêu đề, dữ liệu từ Hàng 8)
    if (action === 'getCandidates') {
      var candSheet = findDanhSachSheet(ss) || findScoreSheet(ss, true);
      if (!candSheet) return jsonResponse({ success: false, message: 'Không tìm thấy sheet DANH_SACH_THI!', data: [] });

      var structCand = detectSheetStructure(candSheet);
      var dispRows = structCand.displayRows;
      var valRows = structCand.valueRows;
      var candList = [];

      for (var ci = structCand.dataStartIdx; ci < dispRows.length; ci++) {
        var disp = dispRows[ci];
        var val = valRows[ci];
        var sttText = cleanText(disp[structCand.sttCol]);
        var hoTen = cleanText(disp[structCand.nameCol]);
        var cdText = cleanText(disp[structCand.beltCol]);

        if (!hoTen || isHeaderRowCell(sttText, hoTen)) continue;

        var candId = sttText || formatStt3Digits(candList.length + 1);
        candList.push({
          stt: candId,
          id: candId,
          fullName: hoTen,
          cd: cdText,
          birthYear: '',
          gender: 'Nam',
          club: '',
          currentBelt: '',
          targetBelt: formatBeltFromCD(cdText),
          kyThuat: parseScore(val[structCand.ktCol]),
          quyen: parseScore(val[structCand.quyenCol]),
          doiLuyen: parseScore(val[structCand.dlCol]),
          doiKhang: parseScore(val[structCand.dkCol]),
          theLuc: parseScore(val[structCand.tlCol]),
          result: cleanText(disp[structCand.resultCol]),
          arenaId: 'san-1'
        });
      }

      return jsonResponse({
        success: true,
        sheetName: candSheet.getName(),
        examTitle: structCand.examTitle,
        headers: structCand.headers,
        count: candList.length,
        data: candList
      });
    }

    // 1.4 Tạo / đồng bộ sheet KET_QUA từ DANH_SACH_THI
    if (action === 'createKetQuaSheet' || action === 'syncCandidatesToResults') {
      var forceNew = (params.forceNewSheet === 'true');
      var createdKq = getOrCreateKetQuaSheet(ss, null, forceNew, []);
      var kqStruct = detectSheetStructure(createdKq);
      var countCands = 0;
      for (var k = kqStruct.dataStartIdx; k < kqStruct.displayRows.length; k++) {
        var nm = cleanText(kqStruct.displayRows[k][kqStruct.nameCol]);
        var st = cleanText(kqStruct.displayRows[k][kqStruct.sttCol]);
        if (nm && !isHeaderRowCell(st, nm)) countCands++;
      }
      return jsonResponse({
        success: true,
        sheetName: createdKq.getName(),
        count: countCands,
        message: 'Đã tạo/đồng bộ sheet "' + createdKq.getName() + '" từ DANH_SACH_THI (' + countCands + ' thí sinh)!'
      });
    }

    // 1.5 Tính lại cột Kết quả (Cột I) khi người dùng yêu cầu
    if (action === 'recalculateScores') {
      var preferDs = (params.targetSheetMode === 'danh_sach_thi' || params.createKetQuaSheet === 'false');
      var updated = recalculateResultColumn(preferDs);
      return jsonResponse({
        success: true,
        count: updated,
        message: 'Đã tính toán lại Kết quả (Cột I) cho ' + updated + ' thí sinh!'
      });
    }

    // 1.6 Đọc bảng điểm (mặc định action = 'getScores')
    var preferDirect = (params.targetSheetMode === 'danh_sach_thi' || params.createKetQuaSheet === 'false');
    var scoreSheet = findScoreSheet(ss, preferDirect);
    if (!scoreSheet) {
      return jsonResponse({ success: false, message: 'Không tìm thấy sheet bảng điểm!', data: [] });
    }

    var sStruct = detectSheetStructure(scoreSheet);
    var scoresList = [];

    for (var i = sStruct.dataStartIdx; i < sStruct.displayRows.length; i++) {
      var dRow = sStruct.displayRows[i];
      var vRow = sStruct.valueRows[i];
      var sttVal = cleanText(dRow[sStruct.sttCol]);
      var hoTenVal = cleanText(dRow[sStruct.nameCol]);

      if (!hoTenVal || isHeaderRowCell(sttVal, hoTenVal)) continue;

      var ktVal = parseScore(vRow[sStruct.ktCol]);
      var qVal = parseScore(vRow[sStruct.quyenCol]);
      var dlVal = parseScore(vRow[sStruct.dlCol]);
      var dkVal = parseScore(vRow[sStruct.dkCol]);
      var tlVal = parseScore(vRow[sStruct.tlCol]);
      var resText = cleanText(dRow[sStruct.resultCol]);

      var validScores = [ktVal, qVal, dlVal, dkVal, tlVal].filter(function(v) {
        return v !== null && !isNaN(v) && v > 0;
      });
      var avgScore = null;
      if (validScores.length > 0) {
        var total = 0;
        for (var vi = 0; vi < validScores.length; vi++) total += validScores[vi];
        avgScore = Math.round((total / validScores.length) * 100) / 100;
      }

      var candKey = sttVal || formatStt3Digits(scoresList.length + 1);
      scoresList.push({
        stt: candKey,
        candidateId: candKey,
        id: candKey,
        fullName: hoTenVal,
        targetBelt: formatBeltFromCD(cleanText(dRow[sStruct.beltCol])),
        kyThuat: ktVal,
        quyen1: qVal,
        quyen2: qVal,
        quyen: qVal,
        doiLuyen: dlVal,
        doiKhang: dkVal,
        theLuc: tlVal,
        totalScore: avgScore,
        result: resText || (avgScore !== null ? (avgScore >= 5.0 ? 'ĐẠT' : 'CHƯA ĐẠT') : '')
      });
    }

    return jsonResponse({
      success: true,
      sheetName: scoreSheet.getName(),
      headers: sStruct.headers,
      count: scoresList.length,
      message: 'Đã tải ' + scoresList.length + ' bản ghi từ sheet ' + scoreSheet.getName(),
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
 * 2. XỬ LÝ POST REQUEST (TẠO SHEET KET_QUA, CHỈ GHI ĐIỂM VÙNG D8:H8..., LƯU DANH SÁCH)
 */
function doPost(e) {
  try {
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var payload = {};
    try {
      payload = JSON.parse(raw);
    } catch (parseErr) {
      payload = (e && e.parameter) ? e.parameter : {};
    }

    var action = payload.action || (e && e.parameter ? e.parameter.action : '');
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var createKetQua = shouldCreateKetQuaSheet(payload);

    // 2.1 Tạo sheet KET_QUA mới từ DANH_SACH_THI (tùy chọn ghi điểm D8:H8...)
    if (action === 'createKetQuaSheet') {
      var forceNewSheet = payload.forceNewSheet !== false;
      var newKqSheet = getOrCreateKetQuaSheet(ss, payload.settings, forceNewSheet, payload.candidates || []);
      var wrote = 0;
      if (payload.results && payload.candidates && payload.candidates.length > 0) {
        wrote = writeScoresToD8HRange(newKqSheet, payload.candidates, payload.results);
      }
      return jsonResponse({
        success: true,
        sheetName: newKqSheet.getName(),
        count: wrote,
        message: 'Đã tạo sheet mới "' + newKqSheet.getName() + '" từ mẫu DANH_SACH_THI' + (wrote > 0 ? ' và ghi điểm cho ' + wrote + ' thí sinh (vùng D8:H8...)!' : '!')
      });
    }

    // 2.2 Ghi điểm sau mỗi lượt thi / đồng bộ điểm lên KET_QUA hoặc DANH_SACH_THI
    if (
      action === 'syncAllFromApp' ||
      action === 'saveScores' ||
      action === 'saveRound' ||
      action === 'syncCandidatesToResults' ||
      action === 'syncCandidates'
    ) {
      var candList = payload.candidates || [];
      var resultsMap = payload.results || {};
      var targetSheet = resolveTargetScoreSheet(ss, createKetQua, payload.settings, candList);

      if ((action === 'syncCandidatesToResults' || action === 'syncCandidates') && Object.keys(resultsMap).length === 0) {
        var syncedCount = syncCandidatesToABC(targetSheet, candList);
        return jsonResponse({
          success: true,
          sheetName: targetSheet.getName(),
          count: syncedCount,
          message: 'Đã đồng bộ ' + syncedCount + ' thí sinh vào sheet ' + targetSheet.getName() + '!'
        });
      }

      var scoredCount = writeScoresToD8HRange(targetSheet, candList, resultsMap);
      return jsonResponse({
        success: true,
        sheetName: targetSheet.getName(),
        count: scoredCount,
        message: 'Đã ghi điểm cho ' + scoredCount + ' thí sinh vào vùng D8:H8... trên sheet ' + targetSheet.getName() + '!'
      });
    }

    // 2.3 Lưu danh sách thí sinh từ App vào A8:C... của DANH_SACH_THI (giữ nguyên tiêu đề Hàng 1-7)
    if (action === 'saveCandidates') {
      var saveList = payload.candidates || [];
      var dsSheet = findDanhSachSheet(ss) || ss.insertSheet('DANH_SACH_THI');
      var dsStruct = detectSheetStructure(dsSheet);

      if (!dsStruct.foundHeader) {
        ensureBangChamDiemTemplate(dsSheet, payload.settings);
        dsStruct = detectSheetStructure(dsSheet);
      }

      var startRow1 = dsStruct.dataStartIdx + 1; // Row 8
      var lastRow = dsSheet.getLastRow();
      if (lastRow >= startRow1) {
        dsSheet.getRange(startRow1, 1, lastRow - startRow1 + 1, 3).clearContent();
      }

      var abcRows = [];
      for (var k = 0; k < saveList.length; k++) {
        var item = saveList[k];
        var nm = cleanText(item.fullName);
        if (!nm || isHeaderRowCell(item.id, nm)) continue;
        var sttOut = cleanText(item.id) || formatStt3Digits(abcRows.length + 1);
        abcRows.push([sttOut, nm, extractCDValue(item.targetBelt)]);
      }

      if (abcRows.length > 0) {
        dsSheet.getRange(startRow1, 1, abcRows.length, 1).setNumberFormat('@');
        dsSheet.getRange(startRow1, 1, abcRows.length, 3).setValues(abcRows);
      }

      return jsonResponse({
        success: true,
        sheetName: dsSheet.getName(),
        count: abcRows.length,
        message: 'Đã lưu ' + abcRows.length + ' thí sinh vào sheet ' + dsSheet.getName() + ' (từ hàng ' + startRow1 + ')!'
      });
    }

    // 2.4 Đồng bộ tài khoản đăng nhập vào sheet LOGIN
    if (action === 'syncLoginUsers') {
      var userItems = payload.users || [];
      var loginSheet = ss.getSheetByName('LOGIN') || ss.getSheetByName('login') || ss.insertSheet('LOGIN');
      loginSheet.clearContents();
      loginSheet.appendRow(['ID', 'Username', 'Password', 'Họ và Tên', 'Vai trò', 'Sân', 'Mã GK']);
      var uRows = [];
      for (var ui = 0; ui < userItems.length; ui++) {
        var uItem = userItems[ui];
        uRows.push([
          ui + 1,
          cleanText(uItem.username),
          String(uItem.password || ''),
          cleanText(uItem.fullName || uItem.displayName),
          cleanText(uItem.role || 'judge'),
          cleanText(uItem.arenaId),
          cleanText(uItem.judgeId)
        ]);
      }
      if (uRows.length > 0) {
        loginSheet.getRange(2, 1, uRows.length, 7).setValues(uRows);
      }
      return jsonResponse({
        success: true,
        count: uRows.length,
        message: 'Đã đồng bộ ' + uRows.length + ' tài khoản lên sheet LOGIN!'
      });
    }

    return jsonResponse({ success: false, message: 'Lệnh không hợp lệ: ' + action });

  } catch (err) {
    return jsonResponse({ success: false, message: 'Lỗi: ' + err.toString() });
  }
}

/**
 * 3. NHẬN DIỆN HÀNG TIÊU ĐỀ (HÀNG 7: A7:I7) VÀ CÁC CỘT
 */
function detectSheetStructure(sheet) {
  var range = sheet.getDataRange();
  var displayRows = range.getDisplayValues();
  var valueRows = range.getValues();

  var result = {
    foundHeader: false,
    headerRowIdx: 6, // Hàng 7 (0-based = 6)
    dataStartIdx: 7, // Hàng 8 (0-based = 7)
    sttCol: HEADER_COLS.STT,
    nameCol: HEADER_COLS.HO_TEN,
    beltCol: HEADER_COLS.CD,
    ktCol: HEADER_COLS.KY_THUAT,
    quyenCol: HEADER_COLS.QUYEN,
    dlCol: HEADER_COLS.DOI_LUYEN,
    dkCol: HEADER_COLS.DOI_KHANG,
    tlCol: HEADER_COLS.THE_LUC,
    resultCol: HEADER_COLS.KET_QUA,
    headers: DEFAULT_HEADERS.slice(),
    examTitle: '',
    displayRows: displayRows,
    valueRows: valueRows
  };

  if (!displayRows || displayRows.length === 0) return result;

  var scanLimit = Math.min(20, displayRows.length);
  for (var r = 0; r < scanLimit; r++) {
    var row = displayRows[r];
    var rowLow = row.join(' ').replace(/\s+/g, ' ').trim().toLowerCase();
    if (!rowLow) continue;

    var hasNameHeader = (rowLow.indexOf('họ tên') !== -1 || rowLow.indexOf('họ và tên') !== -1);
    var hasScoreHeader = (
      rowLow.indexOf('cđ') !== -1 ||
      rowLow.indexOf('quyền') !== -1 ||
      rowLow.indexOf('đối luyện') !== -1 ||
      rowLow.indexOf('đối kháng') !== -1 ||
      rowLow.indexOf('thể lực') !== -1 ||
      rowLow.indexOf('kết quả') !== -1
    );

    if (hasNameHeader && hasScoreHeader) {
      result.foundHeader = true;
      result.headerRowIdx = r;
      result.dataStartIdx = r + 1;

      var parsedHeaders = [];
      for (var c = 0; c < row.length; c++) {
        var cellText = cleanText(row[c]);
        if (cellText) parsedHeaders.push(cellText);
        var h = cellText.toLowerCase();
        if (!h) continue;

        if (h === 'stt' || h.indexOf('sbd') !== -1 || h.indexOf('mã thí sinh') !== -1) result.sttCol = c;
        else if (h.indexOf('họ tên') !== -1 || h.indexOf('họ và tên') !== -1) result.nameCol = c;
        else if (h === 'cđ' || h.indexOf('cấp đai') !== -1 || h === 'đai') result.beltCol = c;
        else if (h.indexOf('kỹ thuật') !== -1 || h.indexOf('căn bản') !== -1) result.ktCol = c;
        else if (h.indexOf('quyền') !== -1) result.quyenCol = c;
        else if (h.indexOf('đối luyện') !== -1) result.dlCol = c;
        else if (h.indexOf('đối kháng') !== -1) result.dkCol = c;
        else if (h.indexOf('thể lực') !== -1) result.tlCol = c;
        else if (h.indexOf('kết quả') !== -1) result.resultCol = c;
      }
      if (parsedHeaders.length > 0) result.headers = parsedHeaders;

      // Tìm tên kỳ thi ở các dòng phía trên hàng tiêu đề (ví dụ Hàng 5)
      for (var t = 0; t < r; t++) {
        var lineText = cleanText(displayRows[t].join(' '));
        if (lineText.toUpperCase().indexOf('KỲ THI') !== -1) {
          result.examTitle = lineText;
          break;
        }
      }
      return result;
    }
  }

  return result;
}

/**
 * 4. TÌM & TẠO SHEET KET_QUA / DANH_SACH_THI
 */
function shouldCreateKetQuaSheet(payload) {
  if (!payload) return true;
  if (payload.createKetQuaSheet === false || payload.createKetQuaSheet === 'false') return false;
  if (payload.targetSheetMode === 'danh_sach_thi') return false;
  return true;
}

function findDanhSachSheet(ss) {
  var names = ['DANH_SACH_THI', 'DANH SACH THI', 'DS THI LÊN ĐAI', 'DS THI THĂNG ĐẲNG'];
  for (var i = 0; i < names.length; i++) {
    var s = ss.getSheetByName(names[i]);
    if (s) return s;
  }
  var all = ss.getSheets();
  for (var j = 0; j < all.length; j++) {
    var nm = all[j].getName().toUpperCase();
    if (nm !== 'LOGIN' && nm.indexOf('KET_QUA') === -1 && nm.indexOf('KET QUA') === -1) {
      return all[j];
    }
  }
  return null;
}

function findKetQuaSheet(ss) {
  var names = ['KET_QUA', 'KET QUA', 'KẾT QUẢ'];
  for (var i = 0; i < names.length; i++) {
    var s = ss.getSheetByName(names[i]);
    if (s) return s;
  }
  return null;
}

function findScoreSheet(ss, preferDirectDanhSach) {
  if (preferDirectDanhSach) {
    var ds = findDanhSachSheet(ss);
    if (ds) return ds;
  }
  var kq = findKetQuaSheet(ss);
  if (kq) return kq;
  return findDanhSachSheet(ss) || ss.getSheets()[0];
}

function resolveTargetScoreSheet(ss, createKetQua, settings, candidates) {
  if (createKetQua) {
    return getOrCreateKetQuaSheet(ss, settings, false, candidates);
  }
  var ds = findDanhSachSheet(ss);
  if (ds) {
    if (ds.getLastRow() === 0) ensureBangChamDiemTemplate(ds, settings);
    return ds;
  }
  var createdDs = ss.insertSheet('DANH_SACH_THI');
  ensureBangChamDiemTemplate(createdDs, settings);
  return createdDs;
}

function getOrCreateKetQuaSheet(ss, settings, forceNewSheet, candidates) {
  var existingKq = findKetQuaSheet(ss);
  if (existingKq && !forceNewSheet) {
    if (existingKq.getLastRow() === 0) ensureBangChamDiemTemplate(existingKq, settings);
    return existingKq;
  }

  var newSheetName = 'KET_QUA';
  if (existingKq || ss.getSheetByName('KET_QUA')) {
    var suffix = 2;
    while (ss.getSheetByName('KET_QUA_' + suffix)) suffix++;
    newSheetName = 'KET_QUA_' + suffix;
  }

  var srcSheet = findDanhSachSheet(ss);
  if (srcSheet && srcSheet.getLastRow() > 0) {
    var srcStruct = detectSheetStructure(srcSheet);
    var cloned = srcSheet.copyTo(ss);
    cloned.setName(newSheetName);
    // Chỉ xóa điểm cũ trong vùng D8:H... (5 cột D -> H), giữ nguyên A-C và công thức cột I
    var lastRow = cloned.getLastRow();
    var startRow1 = srcStruct.dataStartIdx + 1;
    if (lastRow >= startRow1) {
      cloned.getRange(startRow1, srcStruct.ktCol + 1, lastRow - srcStruct.dataStartIdx, 5).clearContent();
    }
    return cloned;
  }

  var newSheet = ss.insertSheet(newSheetName);
  ensureBangChamDiemTemplate(newSheet, settings);
  if (candidates && candidates.length > 0) {
    syncCandidatesToABC(newSheet, candidates);
  }
  return newSheet;
}

/**
 * 5. KHỞI TẠO MẪU TIÊU ĐỀ CHUẨN (HÀNG 4-7, DỮ LIỆU TỪ HÀNG 8) NẾU SHEET CÒN TRỐNG
 */
function ensureBangChamDiemTemplate(sheet, settings) {
  var titleExam = (settings && settings.examTitle) ? String(settings.examTitle).toUpperCase() : 'KỲ THI LÊN ĐAI MÔN TAEKWONDO';
  var now = new Date();
  var dateLabel = 'Ngày ' + now.getDate() + ' tháng ' + (now.getMonth() + 1) + ' năm ' + now.getFullYear();

  sheet.getRange('A4:I4').merge().setValue('BẢNG CHẤM ĐIỂM')
    .setFontWeight('bold').setFontSize(13).setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.getRange('A5:I5').merge().setValue(titleExam)
    .setFontWeight('bold').setFontSize(12).setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.getRange('D6:I6').merge().setValue(dateLabel)
    .setFontStyle('italic').setFontSize(10).setHorizontalAlignment('center').setVerticalAlignment('middle');

  sheet.getRange(7, 1, 1, 9).setValues([DEFAULT_HEADERS])
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrap(true)
    .setBorder(true, true, true, true, true, true);
  sheet.setRowHeight(7, 42);
}

/**
 * 6. CHỈ GHI ĐIỂM VÀO VÙNG D8:H8, D9:H9, D10:H10... (5 CỘT D -> H)
 */
function findMatchingRow(displayRows, struct, cand) {
  var sbdKey = normalizeKey(cand.id);
  var nameKey = normalizeKey(cand.fullName);

  // 1. Khớp cả STT lẫn Họ tên
  if (sbdKey && nameKey) {
    for (var r1 = struct.dataStartIdx; r1 < displayRows.length; r1++) {
      if (normalizeKey(displayRows[r1][struct.sttCol]) === sbdKey &&
          normalizeKey(displayRows[r1][struct.nameCol]) === nameKey) {
        return r1 + 1;
      }
    }
  }

  // 2. Khớp Họ tên thí sinh (Cột B)
  if (nameKey) {
    for (var r2 = struct.dataStartIdx; r2 < displayRows.length; r2++) {
      var rowName2 = normalizeKey(displayRows[r2][struct.nameCol]);
      if (rowName2 && rowName2 === nameKey) return r2 + 1;
    }
  }

  // 3. Khớp STT / Mã thí sinh (Cột A)
  if (sbdKey) {
    for (var r3 = struct.dataStartIdx; r3 < displayRows.length; r3++) {
      var rowStt3 = normalizeKey(displayRows[r3][struct.sttCol]);
      if (rowStt3 && rowStt3 === sbdKey) return r3 + 1;
    }
  }

  // 4. Dòng trống hoàn toàn từ Hàng 8 trở đi
  for (var r4 = struct.dataStartIdx; r4 < displayRows.length; r4++) {
    if (!cleanText(displayRows[r4][struct.sttCol]) && !cleanText(displayRows[r4][struct.nameCol])) {
      return r4 + 1;
    }
  }

  return -1;
}

function syncCandidatesToABC(sheet, candidates) {
  var struct = detectSheetStructure(sheet);
  var displayRows = struct.displayRows;
  var filled = 0;
  var nextRow1 = Math.max(struct.dataStartIdx + 1, displayRows.length + 1);

  for (var i = 0; i < candidates.length; i++) {
    var cand = candidates[i];
    var hoTen = cleanText(cand.fullName);
    var sbd = cleanText(cand.id) || formatStt3Digits(i + 1);
    if (!hoTen || isHeaderRowCell(sbd, hoTen)) continue;

    var cdVal = extractCDValue(cand.targetBelt);
    var targetRow = findMatchingRow(displayRows, struct, cand);
    if (targetRow > 0) {
      var existingName = cleanText(displayRows[targetRow - 1][struct.nameCol]);
      if (!existingName) {
        sheet.getRange(targetRow, struct.sttCol + 1).setNumberFormat('@').setValue(sbd);
        sheet.getRange(targetRow, struct.nameCol + 1).setValue(hoTen);
        sheet.getRange(targetRow, struct.beltCol + 1).setValue(cdVal);
        displayRows[targetRow - 1][struct.sttCol] = sbd;
        displayRows[targetRow - 1][struct.nameCol] = hoTen;
      }
      filled++;
    } else {
      targetRow = nextRow1++;
      sheet.getRange(targetRow, 1).setNumberFormat('@');
      sheet.getRange(targetRow, 1, 1, 3).setValues([[sbd, hoTen, cdVal]]);
      sheet.getRange(targetRow, 1, 1, 9).setBorder(true, true, true, true, true, true);
      filled++;
    }
  }
  return filled;
}

function writeScoresToD8HRange(sheet, candList, resultsMap) {
  var struct = detectSheetStructure(sheet);
  var displayRows = struct.displayRows;
  var valRows = struct.valueRows;
  var scoredCount = 0;
  var nextAppendRow1 = Math.max(struct.dataStartIdx + 1, valRows.length + 1);

  for (var idx = 0; idx < candList.length; idx++) {
    var cand = candList[idx];
    var sbd = cleanText(cand.id);
    var hoTen = cleanText(cand.fullName);
    if (!hoTen || isHeaderRowCell(sbd, hoTen)) continue;

    var res = (resultsMap && (resultsMap[cand.id] || resultsMap[sbd.toUpperCase()])) || null;
    var details = res ? (res.diem_chi_tiet || {}) : {};
    var targetRow = findMatchingRow(displayRows, struct, cand);
    var oldRow = (targetRow > 0 && valRows[targetRow - 1]) ? valRows[targetRow - 1] : null;
    var oldDisp = (targetRow > 0 && displayRows[targetRow - 1]) ? displayRows[targetRow - 1] : null;

    var kt = extractScoreValue(details.ky_thuat, oldRow ? oldRow[struct.ktCol] : '');
    var incomingQuyen = '';
    if (details.quyen !== undefined && details.quyen !== null && Number(details.quyen) > 0) {
      incomingQuyen = Number(details.quyen);
    } else {
      var iq1 = parseScore(details.quyen_1);
      var iq2 = parseScore(details.quyen_2);
      if (iq1 && iq1 > 0 && iq2 && iq2 > 0) incomingQuyen = Math.round(((iq1 + iq2) / 2) * 10) / 10;
      else if (iq1 && iq1 > 0) incomingQuyen = iq1;
      else if (iq2 && iq2 > 0) incomingQuyen = iq2;
    }
    var quyenVal = extractScoreValue(incomingQuyen, oldRow ? oldRow[struct.quyenCol] : '');
    var dl = extractScoreValue(details.doi_luyen, oldRow ? oldRow[struct.dlCol] : '');
    var dk = extractScoreValue(details.doi_khang, oldRow ? oldRow[struct.dkCol] : '');
    var tl = extractScoreValue(details.the_luc, oldRow ? oldRow[struct.tlCol] : '');

    var scoreSlice = [kt, quyenVal, dl, dk, tl];
    var hasAnyScore = scoreSlice.some(function(v) {
      return v !== '' && v !== null && !isNaN(Number(v)) && Number(v) > 0;
    });

    if (targetRow > 0) {
      // Nếu là dòng trống chưa có tên thí sinh -> điền bổ sung A..C
      var existingName = oldDisp ? cleanText(oldDisp[struct.nameCol]) : '';
      if (!existingName) {
        var sttWrite = sbd || formatStt3Digits(targetRow - struct.dataStartIdx);
        sheet.getRange(targetRow, struct.sttCol + 1).setNumberFormat('@').setValue(sttWrite);
        sheet.getRange(targetRow, struct.nameCol + 1).setValue(hoTen);
        sheet.getRange(targetRow, struct.beltCol + 1).setValue(extractCDValue(cand.targetBelt));
        if (displayRows[targetRow - 1]) displayRows[targetRow - 1][struct.nameCol] = hoTen;
      }

      if (hasAnyScore) {
        // CHỈ GHI 5 CỘT D -> H (D8:H8, D9:H9, D10:H10...) - không đè A..C và không đè cột I
        if (
          struct.quyenCol === struct.ktCol + 1 &&
          struct.dlCol === struct.ktCol + 2 &&
          struct.dkCol === struct.ktCol + 3 &&
          struct.tlCol === struct.ktCol + 4
        ) {
          sheet.getRange(targetRow, struct.ktCol + 1, 1, 5).setValues([scoreSlice]);
        } else {
          sheet.getRange(targetRow, struct.ktCol + 1).setValue(kt);
          sheet.getRange(targetRow, struct.quyenCol + 1).setValue(quyenVal);
          sheet.getRange(targetRow, struct.dlCol + 1).setValue(dl);
          sheet.getRange(targetRow, struct.dkCol + 1).setValue(dk);
          sheet.getRange(targetRow, struct.tlCol + 1).setValue(tl);
        }
        scoredCount++;
      }
    } else if (hasAnyScore) {
      targetRow = nextAppendRow1++;
      var appendStt = sbd || formatStt3Digits(targetRow - struct.dataStartIdx);
      var rowAH = [appendStt, hoTen, extractCDValue(cand.targetBelt), kt, quyenVal, dl, dk, tl];
      sheet.getRange(targetRow, 1).setNumberFormat('@');
      sheet.getRange(targetRow, 1, 1, 8).setValues([rowAH]);
      sheet.getRange(targetRow, 1, 1, 9).setBorder(true, true, true, true, true, true);
      scoredCount++;
    }
  }

  return scoredCount;
}

/**
 * 7. TÍNH LẠI KẾT QUẢ (CỘT I) KHI ĐƯỢC YÊU CẦU THỦ CÔNG
 */
function recalculateResultColumn(preferDirectDanhSach) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = findScoreSheet(ss, preferDirectDanhSach);
  if (!sheet) return 0;

  var struct = detectSheetStructure(sheet);
  var updated = 0;
  for (var r = struct.dataStartIdx; r < struct.valueRows.length; r++) {
    var vRow = struct.valueRows[r];
    var dRow = struct.displayRows[r];
    var hoTen = cleanText(dRow[struct.nameCol]);
    var stt = cleanText(dRow[struct.sttCol]);
    if (!hoTen || isHeaderRowCell(stt, hoTen)) continue;

    var scores = [
      parseScore(vRow[struct.ktCol]),
      parseScore(vRow[struct.quyenCol]),
      parseScore(vRow[struct.dlCol]),
      parseScore(vRow[struct.dkCol]),
      parseScore(vRow[struct.tlCol])
    ].filter(function(v) { return v !== null && !isNaN(v) && v > 0; });

    if (scores.length > 0) {
      var sum = 0;
      for (var i = 0; i < scores.length; i++) sum += scores[i];
      var avg = Math.round((sum / scores.length) * 100) / 100;
      sheet.getRange(r + 1, struct.resultCol + 1).setValue(avg >= 5.0 ? 'ĐẠT' : 'CHƯA ĐẠT');
      updated++;
    }
  }
  return updated;
}

/**
 * 8. CÁC HÀM TIỆN ÍCH
 */
function cleanText(val) {
  return String(val === undefined || val === null ? '' : val).replace(/\s+/g, ' ').trim();
}

function normalizeKey(val) {
  return cleanText(val).toUpperCase();
}

function isHeaderRowCell(sttVal, nameVal) {
  var s = cleanText(sttVal).toLowerCase();
  var n = cleanText(nameVal).toLowerCase();
  return (
    s === 'stt' ||
    s === 'sbd' ||
    n === 'cđ' ||
    n.indexOf('họ tên thí sinh') !== -1 ||
    n.indexOf('họ và tên') !== -1 ||
    n.indexOf('họ tên') !== -1 ||
    n.indexOf('bảng chấm điểm') !== -1
  );
}

function formatStt3Digits(num) {
  var s = String(num);
  while (s.length < 3) s = '0' + s;
  return s;
}

function formatBeltFromCD(cdStr) {
  if (!cdStr) return 'Cấp 8';
  if (/^\d+$/.test(cdStr)) return 'Cấp ' + cdStr;
  return cdStr;
}

function extractCDValue(targetBelt) {
  var s = cleanText(targetBelt);
  if (!s) return '';
  var m = s.match(/^cấp\s*(\d+)$/i);
  return m ? m[1] : s;
}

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
  var n = Number(String(val).replace(',', '.'));
  return isNaN(n) ? null : n;
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * 9. MENU TIỆN ÍCH TRÊN GOOGLE SHEETS
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🥋 BẢNG CHẤM ĐIỂM LÊN ĐAI')
    .addItem('1. Tạo mới sheet KET_QUA từ DANH_SACH_THI', 'menuCreateKetQuaSheet')
    .addItem('2. Tính lại Kết quả (Cột I)', 'menuRecalculateScores')
    .addToUi();
}

function menuCreateKetQuaSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = getOrCreateKetQuaSheet(ss, null, true, []);
  SpreadsheetApp.getUi().alert('Đã tạo sheet mới "' + sheet.getName() + '" từ DANH_SACH_THI!');
}

function menuRecalculateScores() {
  var count = recalculateResultColumn(false);
  SpreadsheetApp.getUi().alert('Đã cập nhật Kết quả (Cột I) cho ' + count + ' thí sinh!');
}
