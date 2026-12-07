/**
 * 스파클 스마트 물류비 계산기 — Apps Script 백엔드 (Code.gs)
 *
 * 바뀐 점 (2026-12-07)
 *  - '실측운임' 시트 추가: 처음 실행 때 자동으로 만들고 출고담당자 실측 14건을 넣어 둠.
 *    시트에 직접 행을 추가해도 되고, 계산기 화면에서 [실측 추가]로 넣어도 됨.
 *  - 계산이력·즐겨찾기 저장을 "열 순서"가 아니라 "머리글 이름" 기준으로 씀.
 *    (기존 한글 컬럼명은 그대로 두고, 시트에 있는 열에만 값을 채움)
 *  - 계산이력 삭제: ID 열이 없으면 '기록일시' 값으로 찾아 지움.
 *
 * 그대로 유지: 접근코드(EXPECTED_TOKEN), 응답의 ok / authenticated, action 이름들.
 * 붙여넣은 뒤에는 [배포 > 배포 관리 > 연필(수정) > 버전: 새 버전 > 배포]로
 * 같은 웹 앱 URL(.../exec)을 유지한 채 새 버전을 배포하세요.
 */
const EXPECTED_TOKEN = 'ss5078';

const FAV_HEADERS = ['ID', '구분', '명칭', '주소', '위도', '경도', '메모', '등록일시'];
const HIST_HEADERS = ['기록일시', '출발지', '도착지', '주행거리(km)', '품목', '운행방식', '파레트',
  '단위적재수량', '총적재수량', '기준물류비(원)', '단위당물류비(원)', '비고'];
const REF_SHEET_NAME = '실측운임';
const REF_HEADERS = ['ID', '등록일시', '출발지', '도착지', '품목', '파레트', '금액(별도)', '금액(포함)', '거리(km)', '기준시점', '비고'];
// 처음 '실측운임' 시트를 만들 때 넣는 값 (2~3년 전 출고담당자 문의값, 거리는 실도로 경로 기준)
const REF_SEED = [
  ['하이엠(고성)', '창원', 'PC', 18, 240000, 40.2],
  ['하이엠(고성)', '부산', 'PC', 18, 297000, 81.3],
  ['하이엠(고성)', '함안', 'PC', 18, 191000, 35.9],
  ['하이엠(고성)', '거제', 'PC', 18, 240000, 51.8],
  ['하이엠(고성)', '진주', 'PC', 14, 260000, 36.1],
  ['하이엠(고성)', '진주', 'PC', 18, 300000, 36.1],
  ['알프스(울산)', '광양', 'PET', 12, 360000, 179.7],
  ['알프스(울산)', '광양', 'PET', 18, 400000, 179.7],
  ['알프스(울산)', '부산', 'PET', 12, 180000, 58.7],
  ['알프스(울산)', '부산', 'PET', 18, 210000, 58.7],
  ['알프스(울산)', '속초', 'PET', 12, 630000, 369.3],
  ['알프스(울산)', '속초', 'PET', 18, 680000, 369.3],
  ['삼정(울산)', '진주', 'PET', 14, 280000, 140.8],
  ['삼정(울산)', '진주', 'PET', 18, 320000, 140.8]
];

function doGet(e) {
  return handleRequest(e);
}

function doPost(e) {
  return handleRequest(e);
}

function handleRequest(e) {
  const lock = LockService.getScriptLock();
  lock.tryLock(10000);

  try {
    let params = {};
    if (e && e.parameter) {
      params = Object.assign({}, e.parameter);
    }
    if (e && e.postData && e.postData.contents) {
      try {
        const body = JSON.parse(e.postData.contents);
        params = Object.assign(params, body);
      } catch (err) {}
    }

    const token = String(params.token || params.passcode || params.password || params.code || '').trim();
    if (token !== EXPECTED_TOKEN) {
      return jsonResponse({
        ok: false,
        error: 'UNAUTHORIZED',
        message: '접근 코드가 올바르지 않습니다.'
      });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const favSheet = ensureSheet(ss, '즐겨찾기', FAV_HEADERS);
    const histSheet = ensureSheet(ss, '계산이력', HIST_HEADERS);
    const refSheet = ensureRefSheet(ss);
    const now = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');

    const action = String(params.action || 'sync').trim();

    const all = function () {
      return {
        ok: true,
        authenticated: true,
        favorites: readRows(favSheet),
        history: readRows(histSheet),
        referenceRates: readRows(refSheet)
      };
    };

    if (action === 'ping' || action === 'auth' || action === 'login' || action === 'verify') {
      return jsonResponse({ ok: true, authenticated: true, message: '인증 성공' });
    }

    if (action === 'saveFavorite') {
      const item = params.item || params;
      appendByHeaders(favSheet, {
        'ID': String(item.id || new Date().getTime()),
        '구분': item.type || item.category || '거래처',
        '명칭': item.name || '',
        '거점명': item.name || '',
        '주소': item.address || '',
        '위도': item.lat || '',
        '경도': item.lng || '',
        '메모': item.memo || '',
        '등록일시': item.createdAt || now
      });
    } else if (action === 'deleteFavorite') {
      deleteRows(favSheet, String(params.id || '').trim(), '');
    } else if (action === 'saveHistory') {
      const item = params.item || params;
      const pick = function (ko, en, dflt) {
        if (item[ko] !== undefined && item[ko] !== '') return item[ko];
        if (en && item[en] !== undefined && item[en] !== '') return item[en];
        return dflt;
      };
      appendByHeaders(histSheet, {
        'ID': String(item.id || new Date().getTime()),
        '기록일시': now,
        '계산일시': now,
        '출발지': pick('출발지', 'origin', ''),
        '도착지': pick('도착지', 'destination', ''),
        '주행거리(km)': pick('주행거리(km)', 'distance', ''),
        '거리(km)': pick('주행거리(km)', 'distance', ''),
        '품목': pick('품목', 'product', ''),
        '운행방식': pick('운행방식', 'tripType', ''),
        '파레트': pick('파레트', 'pallet', ''),
        '단위적재수량': pick('단위적재수량', 'unitPerPlt', ''),
        '총적재수량': pick('총적재수량', 'totalUnits', ''),
        '기준물류비(원)': pick('기준물류비(원)', 'baseCost', 0),
        '단위당물류비(원)': pick('단위당물류비(원)', 'unitCost', 0),
        '차량톤수': pick('차량톤수', 'vehicle', ''),
        '기본운임': pick('기준물류비(원)', 'baseCost', 0),
        '추가비용': item.extraCost || 0,
        '총물류비': pick('기준물류비(원)', 'totalCost', 0),
        '비고': pick('비고', 'note', '')
      });
    } else if (action === 'deleteHistory') {
      const n = deleteRows(histSheet, String(params.id || '').trim(), String(params.createdAt || '').trim());
      const res = all();
      res.deleted = n;
      res.debug = { id: String(params.id || ''), createdAt: String(params.createdAt || ''), headers: getHeaders(histSheet) };
      return jsonResponse(res);
    } else if (action === 'saveReference') {
      const item = params.item || params;
      const fee = Number(item.fee) || 0;
      appendByHeaders(refSheet, {
        'ID': String(item.id || 'REF_' + new Date().getTime()),
        '등록일시': now,
        '출발지': item.from || '',
        '도착지': item.to || '',
        '품목': item.product || '',
        '파레트': Number(item.plt) || '',
        '금액(별도)': fee,
        '금액(포함)': Math.round(fee * 1.1),
        '거리(km)': Number(item.km) || '',
        '기준시점': item.basis || now.slice(0, 7),
        '비고': item.note || ''
      });
    } else if (action === 'deleteReference') {
      deleteRows(refSheet, String(params.id || '').trim(), '');
    }

    return jsonResponse(all());
  } catch (err) {
    return jsonResponse({
      ok: false,
      error: 'SERVER_ERROR',
      message: err && err.message ? err.message : String(err)
    });
  } finally {
    lock.releaseLock();
  }
}

function ensureSheet(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#f1f5f9');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function ensureRefSheet(ss) {
  const isNew = !ss.getSheetByName(REF_SHEET_NAME);
  const sheet = ensureSheet(ss, REF_SHEET_NAME, REF_HEADERS);
  if (isNew && sheet.getLastRow() === 1) {
    const stamp = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
    const rows = REF_SEED.map(function (r, i) {
      return ['REF_SEED_' + (i + 1), stamp, r[0], r[1], r[2], r[3], r[4], Math.round(r[4] * 1.1), r[5], '2~3년 전', '출고담당자 문의값(대략)'];
    });
    sheet.getRange(2, 1, rows.length, REF_HEADERS.length).setValues(rows);
  }
  return sheet;
}

function getHeaders(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol === 0) return [];
  return sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return String(h).trim(); });
}

// 시트 머리글 이름에 맞춰 한 행 추가 (시트에 없는 항목은 버림)
function appendByHeaders(sheet, valuesByHeader) {
  const headers = getHeaders(sheet);
  const row = headers.map(function (h) {
    return Object.prototype.hasOwnProperty.call(valuesByHeader, h) ? valuesByHeader[h] : '';
  });
  sheet.appendRow(row);
}

function readRows(sheet) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow <= 1 || lastCol === 0) return [];
  const headers = getHeaders(sheet);
  const values = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  return values.map(function (row) {
    const obj = {};
    headers.forEach(function (h, idx) {
      obj[h] = row[idx];
    });
    return obj;
  });
}

// 'ID' 열이 있으면 ID로, 없으면 '기록일시'(또는 '계산일시') 값으로 행 삭제. 지운 행 수를 돌려줌
function deleteRows(sheet, targetId, createdAt) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return 0;
  const headers = getHeaders(sheet);
  let col = headers.indexOf('ID');
  let target = targetId;
  let byTime = false;
  if (col === -1) {
    col = headers.indexOf('기록일시');
    if (col === -1) col = headers.indexOf('계산일시');
    target = createdAt || targetId;
    byTime = true;
  }
  if (col === -1 || !target) return 0;
  const targetMs = byTime ? new Date(target).getTime() : NaN;
  const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || 'Asia/Seoul';
  const cells = sheet.getRange(2, col + 1, lastRow - 1, 1).getValues();
  let deleted = 0;
  for (let i = cells.length - 1; i >= 0; i--) {
    const v = cells[i][0];
    const isDate = v && typeof v.getTime === 'function';
    let same = String(v).trim() === target;
    if (!same && byTime && isDate) {
      same = (!isNaN(targetMs) && Math.abs(v.getTime() - targetMs) < 1000) ||
        Utilities.formatDate(v, tz, 'yyyy-MM-dd HH:mm:ss') === target ||
        v.toISOString() === target;
    }
    if (same) {
      sheet.deleteRow(i + 2);
      deleted++;
      if (byTime) break; // 같은 시각 중복 삭제 방지
    }
  }
  return deleted;
}

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}
