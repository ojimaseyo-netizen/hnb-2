// [선택사항] 특정 스프레드시트 ID를 고정하려면 아래 따옴표 안에 시트 ID를 입력하세요. 비워두면 현재 연결된 시트를 자동 사용합니다.
const SPREADSHEET_ID = '';

function getSS() {
  if (SPREADSHEET_ID) {
    return SpreadsheetApp.openById(SPREADSHEET_ID);
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('연결된 스프레드시트를 찾을 수 없습니다. 시트 상단 [확장 프로그램 > Apps Script]에서 실행하거나 SPREADSHEET_ID를 입력해 주세요.');
  }
  return ss;
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('응급안전안심 대상자 및 방문결과 관리')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

function getMainSheet() {
  const ss = getSS();
  let sheet = ss.getSheetByName('대상자명단');
  if (!sheet) {
    const sheets = ss.getSheets();
    for (let i = 0; i < sheets.length; i++) {
      if (sheets[i].getName() !== '방문기록' && sheets[i].getLastRow() > 0) {
        return sheets[i];
      }
    }
    sheet = ss.insertSheet('대상자명단');
    const headers = ['대상자명', '연락처', '주소', '민원', '방문필요', '최근방문일', '점검결과', '조치내용'];
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#f1f5f9');
    sheet.appendRow(['홍길동', '010-1234-5678', '홍성읍 충서로 101', '화재감지기 경보음 민원', 'O', '2026-12-01', '장비 전체 정상', '정기점검 완료']);
    sheet.appendRow(['김영희', '010-2345-6789', '홍북읍 내포로 55', '', 'O', '', '', '']);
    sheet.appendRow(['이철수', '010-3456-7890', '광천읍 광천로 22', '', '', '2026-12-18', '장비 전체 정상', '특이사항 없음']);
  }
  return sheet;
}

function getLogSheet() {
  const ss = getSS();
  let sheet = ss.getSheetByName('방문기록');
  if (!sheet) {
    sheet = ss.insertSheet('방문기록');
    const headers = ['방문일자', '대상자명', '연락처/주소', '방문유형', '대상자상태', '점검결과', '조치내용'];
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#f1f5f9');
  }
  return sheet;
}

function mapColumns(firstRow) {
  const map = { name: -1, phone: -1, address: -1, complaint: -1, visitNeeded: -1, lastVisit: -1, result: -1, note: -1, hasHeader: false };
  firstRow.forEach((val, idx) => {
    const s = String(val || '').replace(/\s+/g, '');
    if (!s) return;
    if (map.name === -1 && (s.includes('대상자') || s.includes('성명') || s.includes('이름'))) { map.name = idx; map.hasHeader = true; }
    else if (map.phone === -1 && (s.includes('연락처') || s.includes('전화') || s.includes('휴대폰') || s.includes('번호'))) { map.phone = idx; map.hasHeader = true; }
    else if (map.address === -1 && (s.includes('주소') || s.includes('거주지') || s.includes('읍면') || s.includes('동리'))) { map.address = idx; map.hasHeader = true; }
    else if (map.complaint === -1 && (s.includes('민원') || s.includes('불편') || s.includes('요청') || s.includes('특이'))) { map.complaint = idx; map.hasHeader = true; }
    else if (map.visitNeeded === -1 && (s.includes('방문필요') || s.includes('방문예정') || s.includes('방문여부'))) { map.visitNeeded = idx; map.hasHeader = true; }
    else if (map.lastVisit === -1 && (s.includes('방문일') || s.includes('점검일') || s.includes('일자'))) { map.lastVisit = idx; map.hasHeader = true; }
    else if (map.result === -1 && (s.includes('결과') || s.includes('장비') || s.includes('상태'))) { map.result = idx; map.hasHeader = true; }
    else if (map.note === -1 && (s.includes('조치') || s.includes('비고') || s.includes('메모') || s.includes('내용'))) { map.note = idx; map.hasHeader = true; }
  });

  if (map.name === -1) map.name = 0;
  if (map.phone === -1 && firstRow.length > 1) map.phone = 1;
  if (map.address === -1 && firstRow.length > 2) map.address = 2;
  if (map.complaint === -1 && firstRow.length > 3) map.complaint = 3;
  return map;
}

// 초기 데이터 로드 (문자열 직렬화로 반환하여 Google Apps Script 직렬화 오류 원천 차단)
function fetchAppData() {
  try {
    const sheet = getMainSheet();
    const sheetName = sheet.getName();
    const data = sheet.getDataRange().getDisplayValues();
    if (!data || data.length === 0) {
      return JSON.stringify({ ok: true, sheetName: sheetName, targets: [] });
    }

    const col = mapColumns(data[0]);
    const startRow = col.hasHeader ? 1 : 0;
    const targets = [];

    for (let i = startRow; i < data.length; i++) {
      const row = data[i];
      const name = String(row[col.name] || '').trim();
      if (!name) continue;

      const phone = col.phone > -1 ? String(row[col.phone] || '').trim() : '';
      const addr = col.address > -1 ? String(row[col.address] || '').trim() : '';
      const complaint = col.complaint > -1 ? String(row[col.complaint] || '').trim() : '';
      const vRaw = col.visitNeeded > -1 ? String(row[col.visitNeeded] || '').trim().toUpperCase() : '';
      const lastVisit = col.lastVisit > -1 ? String(row[col.lastVisit] || '').trim() : '';
      const result = col.result > -1 ? String(row[col.result] || '').trim() : '';
      const note = col.note > -1 ? String(row[col.note] || '').trim() : '';

      targets.push({
        rowIndex: i + 1,
        name: name,
        info: [phone, addr].filter(Boolean).join(' / '),
        complaint: complaint,
        visitNeeded: (vRaw === 'O' || vRaw === 'Y' || vRaw === 'TRUE' || vRaw === '예' || vRaw === '필요'),
        lastVisit: lastVisit,
        result: result,
        note: note
      });
    }

    return JSON.stringify({ ok: true, sheetName: sheetName, targets: targets });
  } catch (err) {
    return JSON.stringify({ ok: false, error: err.message });
  }
}

// 방문 점검 결과 저장
function saveAppRecord(payloadJson) {
  try {
    const payload = JSON.parse(payloadJson);
    const sheet = getMainSheet();
    const data = sheet.getDataRange().getDisplayValues();
    const firstRow = data.length > 0 ? data[0] : ['대상자명', '연락처', '주소', '민원'];
    let col = mapColumns(firstRow);

    if (!col.hasHeader && data.length > 0) {
      sheet.insertRowBefore(1);
      const headers = ['대상자명', '연락처', '주소', '민원', '방문필요', '최근방문일', '점검결과', '조치내용'];
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#f1f5f9');
      if (payload.rowIndex) payload.rowIndex += 1;
      col = mapColumns(headers);
    }

    let nextCol = sheet.getLastColumn();
    if (col.visitNeeded === -1) {
      col.visitNeeded = nextCol++;
      sheet.getRange(1, col.visitNeeded + 1).setValue('방문필요').setFontWeight('bold').setBackground('#f1f5f9');
    }
    if (col.lastVisit === -1) {
      col.lastVisit = nextCol++;
      sheet.getRange(1, col.lastVisit + 1).setValue('최근방문일').setFontWeight('bold').setBackground('#f1f5f9');
    }
    if (col.result === -1) {
      col.result = nextCol++;
      sheet.getRange(1, col.result + 1).setValue('점검결과').setFontWeight('bold').setBackground('#f1f5f9');
    }
    if (col.note === -1) {
      col.note = nextCol++;
      sheet.getRange(1, col.note + 1).setValue('조치내용').setFontWeight('bold').setBackground('#f1f5f9');
    }

    let targetRow = payload.rowIndex;
    if (!targetRow) {
      const updated = sheet.getDataRange().getDisplayValues();
      for (let i = 1; i < updated.length; i++) {
        if (String(updated[i][col.name]).trim() === payload.name.trim()) {
          targetRow = i + 1;
          break;
        }
      }
    }

    if (targetRow) {
      if (col.complaint > -1 && payload.clearComplaint) {
        sheet.getRange(targetRow, col.complaint + 1).setValue('');
      }
      sheet.getRange(targetRow, col.visitNeeded + 1).setValue(payload.visitNeeded ? 'O' : '');
      sheet.getRange(targetRow, col.lastVisit + 1).setValue(payload.visitDate);
      sheet.getRange(targetRow, col.result + 1).setValue(payload.result);
      sheet.getRange(targetRow, col.note + 1).setValue(payload.note);
    } else {
      const newRow = new Array(Math.max(sheet.getLastColumn(), nextCol)).fill('');
      newRow[col.name] = payload.name;
      if (col.phone > -1) newRow[col.phone] = payload.info;
      newRow[col.visitNeeded] = payload.visitNeeded ? 'O' : '';
      newRow[col.lastVisit] = payload.visitDate;
      newRow[col.result] = payload.result;
      newRow[col.note] = payload.note;
      sheet.appendRow(newRow);
    }

    const logSheet = getLogSheet();
    logSheet.appendRow([
      payload.visitDate,
      payload.name,
      payload.info,
      payload.visitType,
      payload.healthStatus,
      payload.result,
      payload.note
    ]);

    return fetchAppData();
  } catch (err) {
    return JSON.stringify({ ok: false, error: err.message });
  }
}
