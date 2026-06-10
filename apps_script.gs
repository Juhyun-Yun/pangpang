/**
 * 영양 팡팡! 스프레드시트 연동용 Google Apps Script
 *
 * [배포 방법]
 * 1. https://script.google.com 접속 → 새 프로젝트
 * 2. 이 파일 내용 전체를 복사해 붙여넣고 저장
 * 3. 우측 상단 [배포] → [새 배포]
 *    - 유형: 웹 앱
 *    - 다음 사용자로 실행: 나
 *    - 액세스 권한: 모든 사용자
 *    - [배포] 클릭, 권한 허용
 * 4. 표시되는 "웹 앱 URL"을 복사
 * 5. 영양 팡팡.html 파일 상단의 APPS_SCRIPT_URL 에 붙여넣기
 */

const SHEET_ID = '1Mw9uQrVkOUEMAFLg2-lwKeFwPVxU7a7N4xfi8FL4Zno';
const NAME_SHEET = '학생명단';

const RECORD_SHEETS = {
  pangpang1: {
    name: '기록_영양팡팡1',
    headers: ['시간', '이름', '생각', '탄수화물 기능', '단백질 기능', '지방 기능',
              '비타민 기능', '무기질 기능', '물 기능', '골고루', '건강하게']
  },
  pangpang2: {
    name: '기록_영양팡팡2',
    headers: ['시간', '이름', '생각', '신호등 결과', '식판 구성', '식단 이유',
              '곡류 영양소', '에너지', '고기류 영양소', '몸', '채소 영양소', '조절',
              '유지류 영양소', '체온', '우유 영양소', '뼈', '물 기능', '골고루', '건강하게']
  }
};

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) || '';

    if (action === 'getNames') {
      const ss = SpreadsheetApp.openById(SHEET_ID);
      const sheet = ss.getSheetByName(NAME_SHEET);
      if (!sheet) return jsonOutput({ error: '시트를 찾을 수 없습니다: ' + NAME_SHEET });

      const lastRow = sheet.getLastRow();
      let names = [];
      if (lastRow >= 1) {
        const values = sheet.getRange(1, 1, lastRow, 1).getValues();
        names = values.flat()
          .map(function (v) { return String(v == null ? '' : v).trim(); })
          .filter(function (s) { return s !== ''; });
      }
      return jsonOutput({ names: names });
    }

    return jsonOutput({ error: 'unknown action' });
  } catch (err) {
    return jsonOutput({ error: err.toString() });
  }
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonOutput({ error: 'no postData' });
    }
    const data = JSON.parse(e.postData.contents);
    const config = RECORD_SHEETS[data.activity];
    if (!config) return jsonOutput({ error: 'unknown activity: ' + data.activity });

    const ss = SpreadsheetApp.openById(SHEET_ID);
    let sheet = ss.getSheetByName(config.name);
    if (!sheet) {
      sheet = ss.insertSheet(config.name);
      sheet.appendRow(config.headers);
      sheet.getRange(1, 1, 1, config.headers.length).setFontWeight('bold');
    }

    const fields = Array.isArray(data.fields) ? data.fields : [];
    const row = [new Date(), String(data.name || '')].concat(fields);
    sheet.appendRow(row);

    return jsonOutput({ success: true });
  } catch (err) {
    return jsonOutput({ error: err.toString() });
  }
}

function jsonOutput(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
