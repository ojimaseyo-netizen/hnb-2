// [선택사항] Vercel 등 외부 도메인에서 연동할 때 시트를 찾을 수 있도록 스프레드시트 ID를 입력하세요.
// 구글 시트 주소창의 /d/ 와 /edit 사이의 문자열을 복사해서 넣으세요.
const SPREADSHEET_ID = '';

// 고정된 시트 열 순서 (0부터 시작)
// A:대상자ID(0), B:대상자명(1), C:연락처(2), D:주소(3), E:민원(4),
// F:최근방문일(5), G:최근방문유형(6), H:최근장비결과(7), I:최근조치내용(8), J:방문필요(9)
const COL = {
  ID: 0,
  NAME: 1,
  PHONE: 2,
  ADDRESS: 3,
  COMPLAINT: 4,
  LAST_VISIT: 5,
  VISIT_TYPE: 6,
  RESULT: 7,
  NOTE: 8,
  VISIT_NEEDED: 9
};

const SHEET_HEADERS = [
  '대상자ID', '대상자명', '연락처', '주소', '민원',
  '최근방문일', '최근방문유형', '최근장비결과', '최근조치내용', '방문필요'
];

function getSS() {
  if (SPREADSHEET_ID) {
    return SpreadsheetApp.openById(SPREADSHEET_ID);
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('연결된 스프레드시트를 찾을 수 없습니다. Code.gs 상단의 SPREADSHEET_ID 변수에 시트 ID를 입력해 주세요.');
  }
  return ss;
}

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('응급안전안심 대상자 및 방문결과 관리')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    let resultStr = '';
    if (body.action === 'fetch') {
      resultStr = fetchAppData();
    } else if (body.action === 'save') {
      resultStr = saveAppRecord(JSON.stringify(body.payload));
    } else {
      resultStr = JSON.stringify({ ok: false, error: '알 수 없는 요청입니다.' });
    }
    return ContentService.createTextOutput(resultStr)
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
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
    sheet.appendRow(SHEET_HEADERS);
    sheet.getRange(1, 1, 1, SHEET_HEADERS.length).setFontWeight('bold').setBackground('#f1f5f9');
    sheet.appendRow(['T001', '홍길동', '010-1234-5678', '홍성읍 충서로 101', '화재감지기 경보음 민원', '2026-12-01', '정기점검', '장비 전체 정상', '정기점검 완료', 'O']);
    sheet.appendRow(['T002', '김영희', '010-2345-6789', '홍북읍 내포로 55', '', '', '', '', '', 'O']);
    sheet.appendRow(['T003', '이철수', '010-3456-7890', '광천읍 광천로 22', '', '2026-12-18', '정기점검', '장비 전체 정상', '특이사항 없음', '']);
  }
  return sheet;
}

function getLogSheet() {
  const ss = getSS();
  let sheet = ss.getSheetByName('방문기록');
  if (!sheet) {
    sheet = ss.insertSheet('방문기록');
    const headers = ['방문일자', '대상자ID', '대상자명', '연락처/주소', '방문유형', '대상자상태', '점검결과', '조치내용'];
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#f1f5f9');
  }
  return sheet;
}

function fetchAppData() {
  try {
    const sheet = getMainSheet();
    const sheetName = sheet.getName();
    const data = sheet.getDataRange().getDisplayValues();
    if (!data || data.length <= 1) {
      return JSON.stringify({ ok: true, sheetName: sheetName, targets: [] });
    }

    const targets = [];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const targetId = String(row[COL.ID] || '').trim();
      const name = String(row[COL.NAME] || '').trim();
      if (!name && !targetId) continue;

      const phone = String(row[COL.PHONE] || '').trim();
      const addr = String(row[COL.ADDRESS] || '').trim();
      const complaint = String(row[COL.COMPLAINT] || '').trim();
      const lastVisit = String(row[COL.LAST_VISIT] || '').trim();
      const visitType = String(row[COL.VISIT_TYPE] || '').trim();
      const result = String(row[COL.RESULT] || '').trim();
      const note = String(row[COL.NOTE] || '').trim();
      const vRaw = String(row[COL.VISIT_NEEDED] || '').trim().toUpperCase();

      targets.push({
        rowIndex: i + 1,
        targetId: targetId,
        name: name || targetId,
        phone: phone,
        address: addr,
        info: [phone, addr].filter(Boolean).join(' / '),
        complaint: complaint,
        visitNeeded: (vRaw === 'O' || vRaw === 'Y' || vRaw === 'TRUE' || vRaw === '예' || vRaw === '필요'),
        lastVisit: lastVisit,
        visitType: visitType,
        result: result,
        note: note
      });
    }

    // 주소 기준 가나다순 정렬 (주소가 비어있으면 뒤로 배치, 주소가 같으면 대상자명 가나다순)
    targets.sort(function(a, b) {
      const addrA = (a.address || '').trim();
      const addrB = (b.address || '').trim();
      if (!addrA && !addrB) return a.name.localeCompare(b.name, 'ko-KR');
      if (!addrA) return 1;
      if (!addrB) return -1;
      const cmp = addrA.localeCompare(addrB, 'ko-KR');
      return cmp !== 0 ? cmp : a.name.localeCompare(b.name, 'ko-KR');
    });

    return JSON.stringify({ ok: true, sheetName: sheetName, targets: targets });
  } catch (err) {
    return JSON.stringify({ ok: false, error: err.message });
  }
}

function saveAppRecord(payloadJson) {
  try {
    const payload = JSON.parse(payloadJson);
    const sheet = getMainSheet();
    const data = sheet.getDataRange().getDisplayValues();

    // 헤더가 없으면 1행에 생성
    if (data.length === 0) {
      sheet.appendRow(SHEET_HEADERS);
      sheet.getRange(1, 1, 1, SHEET_HEADERS.length).setFontWeight('bold').setBackground('#f1f5f9');
    }

    let targetRow = payload.rowIndex;
    if (!targetRow) {
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][COL.NAME]).trim() === payload.name.trim()) {
          targetRow = i + 1;
          break;
        }
      }
    }

    let targetId = payload.targetId || '';
    if (targetRow && targetRow <= data.length) {
      if (!targetId) {
        targetId = String(data[targetRow - 1][COL.ID] || '').trim();
      }
      if (payload.clearComplaint) {
        sheet.getRange(targetRow, COL.COMPLAINT + 1).setValue('');
      }
      sheet.getRange(targetRow, COL.LAST_VISIT + 1).setValue(payload.visitDate);
      sheet.getRange(targetRow, COL.VISIT_TYPE + 1).setValue(payload.visitType);
      sheet.getRange(targetRow, COL.RESULT + 1).setValue(payload.result);
      sheet.getRange(targetRow, COL.NOTE + 1).setValue(payload.note);
      sheet.getRange(targetRow, COL.VISIT_NEEDED + 1).setValue(payload.visitNeeded ? 'O' : '');
    } else {
      // 신규 대상자 추가 시
      const parts = String(payload.info || '').split('/');
      const phone = (parts[0] || '').trim();
      const addr = (parts.slice(1).join('/') || '').trim();
      const newRow = [
        targetId,
        payload.name,
        phone,
        addr,
        '',
        payload.visitDate,
        payload.visitType,
        payload.result,
        payload.note,
        payload.visitNeeded ? 'O' : ''
      ];
      sheet.appendRow(newRow);
    }

    const logSheet = getLogSheet();
    logSheet.appendRow([
      payload.visitDate,
      targetId,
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