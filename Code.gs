/**
 * ============================================================
 * © 2026 GEG 화성(깊이 e끌림). All rights reserved.
 *
 * 본 코드는 「저작권법」의 보호를 받는 저작물입니다.
 * - 복제권(제16조)·공중송신권(제18조)·배포권(제20조)은
 *   저작권자에게 있습니다.
 * - 정상 경로로 받은 이용자라도 코드의 무단 복제·재배포·
 *   재판매·리브랜딩은 허용되지 않습니다.
 * - 무단 이용 시 「저작권법」 제136조(5년 이하 징역 또는
 *   5천만 원 이하 벌금) 및 제125조(손해배상) 적용 대상이
 *   될 수 있습니다.
 * - 이용 문의: bacusiki777@gmail.com, for2102@jimj.kr
 * ============================================================
 */

// 빌드 서명
const _BUILD_SIG = 'GEGHS-DEEPE-2026';

// 출처 확인용 함수
function getBuildInfo() {
  return {
    sig: _BUILD_SIG,
    owner: 'GEG 화성(깊이 e끌림)',
    year: 2026
  };
}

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

// 관리 메뉴 / 안내·기록 탭 이름
const APP_NAME = '영양 팡팡! 건강 쑥쑥!';
const APP_MENU = '🍎 영양 팡팡! 건강 쑥쑥!';
const GUIDE_SHEET = '사용 설명';
const ALL_RECORDS_SHEET = '전체 활동 기록';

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
      return jsonOutput({ names: readStudentNames() });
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
    const now = new Date();
    const row = [now, String(data.name || '')].concat(fields);
    sheet.appendRow(row);

    // 학생 명단 옆칸에 최근 활동 기록 + 전체 활동 기록 탭에 누적
    try { updateStudentRecentActivity(ss, data.name, data.activity, fields, now); } catch (e) {}
    try { appendToAllRecords(ss, data.name, data.activity, fields, now); } catch (e) {}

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

/* ============================================================
 * 시트 관리 (상단 메뉴 / 사용 설명 / 학생 명단 / 활동 기록)
 * ============================================================ */

// 시트 상단에 관리 메뉴를 추가한다. (스크립트가 시트에 연결된 경우 표시)
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu(APP_MENU)
      .addItem('사용 설명 탭 만들기', 'setupGuideSheet')
      .addItem('학생 명단 탭 설정', 'setupNameSheet')
      .addSeparator()
      .addItem('전체 활동 기록 열기', 'openAllRecords')
      .addItem('학생 명단 열기', 'openNameSheet')
      .addToUi();
  } catch (e) {}
}

// 메뉴에서 다루는 시트(현재 열려 있는 시트)를 얻는다.
function getManagedSpreadsheet() {
  return SpreadsheetApp.getActive() || SpreadsheetApp.openById(SHEET_ID);
}

// 활동 코드 → 사람이 읽는 이름
function activityLabel(activity) {
  if (activity === 'pangpang1') return '영양 팡팡 1 (영양소 알기)';
  if (activity === 'pangpang2') return '영양 팡팡 2 (균형 식생활)';
  return activity ? String(activity) : '(알 수 없음)';
}

// 활동별 한 줄 요약
function summaryFromFields(activity, fields) {
  fields = fields || [];
  if (activity === 'pangpang1') return '생각: ' + String(fields[0] || '');
  if (activity === 'pangpang2') return '신호등: ' + String(fields[1] || '');
  return '';
}

// 학생이 구성한 식단(식판). 팡팡2에서만 존재.
function mealFromFields(activity, fields) {
  fields = fields || [];
  if (activity === 'pangpang2') return String(fields[2] || '');
  return '';
}

// 학생 명단에서 실제 이름만 읽는다. (신 형식: 번호/이름 헤더, 구 형식: A열)
function readStudentNames() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(NAME_SHEET);
  if (!sheet) return [];

  const lastRow = sheet.getLastRow();
  if (lastRow < 1) return [];

  const header = String(sheet.getRange(1, 2).getValue() || '').trim();
  let raw;
  if (header === '이름') {
    raw = lastRow >= 2 ? sheet.getRange(2, 2, lastRow - 1, 1).getValues() : [];
  } else {
    raw = sheet.getRange(1, 1, lastRow, 1).getValues();
  }
  return raw.flat()
    .map(function (v) { return String(v == null ? '' : v).trim(); })
    .filter(function (s) { return s !== '' && !/^학생\s*\d+$/.test(s); });
}

// 학생 명단 이름 오른쪽 칸에 그 학생의 최근 활동을 기록한다.
function updateStudentRecentActivity(ss, name, activity, fields, when) {
  name = String(name || '').trim();
  if (!name) return;
  const sheet = ss.getSheetByName(NAME_SHEET);
  if (!sheet) return;

  // 신 형식(번호/이름 헤더)일 때만 옆칸 기록
  const header = String(sheet.getRange(1, 2).getValue() || '').trim();
  if (header !== '이름') return;

  const lastRow = sheet.getLastRow();
  let targetRow = -1;
  if (lastRow >= 2) {
    const namesCol = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
    for (let i = 0; i < namesCol.length; i++) {
      if (String(namesCol[i][0]).trim() === name) { targetRow = i + 2; break; }
    }
  }
  if (targetRow === -1) {
    targetRow = Math.max(lastRow, 1) + 1;
    sheet.getRange(targetRow, 1, 1, 2).setValues([[targetRow - 1, name]]);
  }

  const summary = activityLabel(activity) + ' · ' + summaryFromFields(activity, fields);
  sheet.getRange(targetRow, 3, 1, 2).setValues([[when, summary]]);
}

// 전체 활동 기록 탭(없으면 생성). 식단 열 포함.
function ensureAllRecordsSheet(ss) {
  let sheet = ss.getSheetByName(ALL_RECORDS_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(ALL_RECORDS_SHEET);
    const headers = ['시간', '이름', '활동', '요약', '식단(식판 구성)'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers])
      .setFontWeight('bold').setBackground('#e8f0fe').setVerticalAlignment('middle');
    sheet.setColumnWidth(1, 150);
    sheet.setColumnWidth(2, 100);
    sheet.setColumnWidth(3, 190);
    sheet.setColumnWidth(4, 260);
    sheet.setColumnWidth(5, 380);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// 전체 활동 기록 탭에 한 줄 누적한다.
function appendToAllRecords(ss, name, activity, fields, when) {
  const sheet = ensureAllRecordsSheet(ss);
  sheet.appendRow([
    when,
    String(name || ''),
    activityLabel(activity),
    summaryFromFields(activity, fields),
    mealFromFields(activity, fields)
  ]);
}

// 학생 명단 탭: 번호 / 이름 / 최근 활동 시간 / 최근 활동
function setupNameSheet() {
  const ss = getManagedSpreadsheet();
  let sheet = ss.getSheetByName(NAME_SHEET);
  if (!sheet) sheet = ss.insertSheet(NAME_SHEET);

  const headers = ['번호', '이름', '최근 활동 시간', '최근 활동'];
  const header = String(sheet.getRange(1, 2).getValue() || '').trim();
  const lastRow = sheet.getLastRow();

  if (header !== '이름' && lastRow >= 1) {
    // 구 형식(A열에 이름, 헤더 없음): 이름을 잃지 않도록 B열로 옮겨 재구성한다.
    const colA = sheet.getRange(1, 1, lastRow, 1).getValues()
      .map(function (r) { return String(r[0] == null ? '' : r[0]).trim(); })
      .filter(function (s) { return s !== ''; });
    sheet.clearContents();
    sheet.getRange(1, 1, 1, 4).setValues([headers]);
    if (colA.length) {
      const rows = colA.map(function (nm, i) { return [i + 1, nm, '', '']; });
      sheet.getRange(2, 1, rows.length, 4).setValues(rows);
    }
  } else {
    sheet.getRange(1, 1, 1, 4).setValues([headers]);
    if (sheet.getLastRow() < 2) {
      // 비어 있으면 학생1~학생30 예시로 채운다.
      const rows = [];
      for (let i = 1; i <= 30; i++) rows.push([i, '학생' + i, '', '']);
      sheet.getRange(2, 1, rows.length, 4).setValues(rows);
    } else {
      // 기존 이름은 그대로 두고 번호만 보정한다.
      const n = sheet.getLastRow() - 1;
      const nums = [];
      for (let i = 1; i <= n; i++) nums.push([i]);
      sheet.getRange(2, 1, n, 1).setValues(nums);
    }
  }

  sheet.getRange(1, 1, 1, 4)
    .setFontWeight('bold').setBackground('#e8f0fe')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');

  sheet.setColumnWidth(1, 60);
  sheet.setColumnWidth(2, 140);
  sheet.setColumnWidth(3, 170);
  sheet.setColumnWidth(4, 340);
  sheet.getRange(1, 3, sheet.getMaxRows(), 2).setWrap(true).setVerticalAlignment('top');
  sheet.setFrozenRows(1);

  SpreadsheetApp.getUi().alert(
    '학생 명단 탭을 설정했어요.\n' +
    '이름 칸에 실제 학생 이름을 입력하세요. (예시 학생1~학생30은 지우거나 바꿔도 됩니다.)'
  );
}

// 사용 설명 탭(웹 앱 배포·연결 방법 + 저작권 포함). 첫 번째 탭 위치에 새로 만든다.
function setupGuideSheet() {
  const ss = getManagedSpreadsheet();

  // 기존 안내 탭이 있으면 모두 지우고 새로 만든다.
  ['📘 사용법', '사용법', '사용 안내', GUIDE_SHEET].forEach(function (nm) {
    const s = ss.getSheetByName(nm);
    if (s) ss.deleteSheet(s);
  });

  const sheet = ss.insertSheet(GUIDE_SHEET, 0);

  // 섹션 정의. kind: 'step'이면 번호가 자동으로 매겨지고, 'note'면 설명만 들어간다.
  const sections = [
    { title: '이 앱 소개', kind: 'note', lines: [
      '어린이 영양 교육용 웹 앱입니다. 학생은 배포된 앱 주소로 접속해 이름을 고른 뒤 영양 팡팡 1(영양소 알기), 영양 팡팡 2(균형 식생활) 활동을 합니다.',
      '앱을 이 시트에 연결하면 실제 학생 명단과 활동 저장이 켜지고, 연결하지 않으면 체험 모드(학생1~학생30, 기기에 임시 저장)로 동작합니다.'
    ] },
    { title: '웹 앱으로 배포하기 (처음 한 번만)', kind: 'step', lines: [
      '이 구글 시트를 선생님 계정으로 하나 준비합니다. (사본이어도 됩니다.)',
      '상단 메뉴에서 확장 프로그램, Apps Script를 엽니다.',
      '코드가 비어 있으면 배포용 Code.gs 내용을 붙여넣고 저장합니다.',
      'Apps Script 오른쪽 위에서 배포, 새 배포를 누릅니다.',
      '유형은 웹 앱, 실행 사용자는 나, 액세스 권한은 모든 사용자로 설정하고 배포합니다.',
      '권한을 허용하면 나오는 웹 앱 주소(끝이 exec)를 복사합니다.'
    ] },
    { title: '앱에 내 시트 연결하기', kind: 'step', lines: [
      '앱을 열고 시작 화면에서 선생님 설정을 누릅니다.',
      '복사한 웹 앱 주소를 붙여넣고 연결하기를 누릅니다. 새로고침 없이 바로 이 시트의 학생 명단이 앱에 나타납니다.',
      '그 아래에 만들어지는 학생용 주소를 복사해 학생에게 나눠 줍니다. 학생은 그 주소로 들어오면 설정 없이 바로 사용합니다.'
    ] },
    { title: '학생 명단 준비하기', kind: 'step', lines: [
      "시트 상단 '" + APP_NAME + "' 메뉴에서 학생 명단 탭 설정을 누르면 번호, 이름 칸이 만들어집니다.",
      '이름 칸에 실제 학생 이름을 입력합니다. 예시로 채워진 학생1~학생30은 실제 이름으로 바꾸면 되고, 예시 이름은 앱 목록에 나타나지 않습니다.'
    ] },
    { title: '학생 활동 확인하기', kind: 'note', lines: [
      "학생이 활동을 저장하면 '학생명단' 탭의 이름 오른쪽 칸에 그 학생의 최근 활동 시간과 내용이 자동으로 기록됩니다.",
      "모든 학생의 활동은 시간순으로 '전체 활동 기록' 탭에 쌓이며, 학생이 만든 식단(식판)도 이 탭의 식단 칸에서 볼 수 있습니다.",
      "활동별 상세 답안은 '기록_영양팡팡1', '기록_영양팡팡2' 탭에 각각 저장됩니다."
    ] },
    { title: '주의 사항', kind: 'note', lines: [
      '데이터나 설정을 변경할 때는 앱 화면이 아니라 해당 시트 탭에서 직접 수정하세요. 탭 이름은 코드에 연결되어 있으므로 삭제하거나 변경하지 마세요.'
    ] },
    { title: '저작권', kind: 'note', lines: [
      '© 2026 GEG 화성(깊이 e끌림). All rights reserved. 본 코드와 콘텐츠는 저작권법의 보호를 받는 저작물입니다. 복제권·공중송신권·배포권은 저작권자에게 있으며, 정상 경로로 받은 이용자라도 무단 복제·재배포·재판매·리브랜딩은 허용되지 않습니다. 무단 이용 시 저작권법 제136조 및 제125조가 적용될 수 있습니다.',
      '이용 문의: bacusiki777@gmail.com, for2102@jimj.kr'
    ] }
  ];

  // 표 데이터 만들기 (제목, 표 헤더, 섹션별 행)
  const values = [[APP_NAME + '  사용 설명', ''], ['구분', '내용']];
  const sectionHeaderRows = [];
  let stepNo = 0;
  sections.forEach(function (sec) {
    values.push([sec.title, '']);
    sectionHeaderRows.push(values.length); // 이 행은 섹션 제목 (1-based)
    sec.lines.forEach(function (line) {
      if (sec.kind === 'step') {
        stepNo++;
        values.push([String(stepNo), line]);
      } else {
        values.push(['', line]);
      }
    });
  });

  const nRows = values.length;
  sheet.getRange(1, 1, nRows, 2).setValues(values);

  // 제목 줄
  sheet.getRange(1, 1, 1, 2).merge();
  sheet.getRange(1, 1)
    .setFontSize(14).setFontWeight('bold').setBackground('#fde68a')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');

  // 표 헤더
  sheet.getRange(2, 1, 1, 2).setFontWeight('bold').setBackground('#e8f0fe');

  // 섹션 제목 행: 병합 + 배경 + 굵게
  sectionHeaderRows.forEach(function (r) {
    sheet.getRange(r, 1, 1, 2).merge();
    sheet.getRange(r, 1).setFontWeight('bold').setBackground('#d1fae5');
  });

  // 전체 서식: 줄바꿈·세로 위쪽 정렬·테두리·번호 열 가운데
  const all = sheet.getRange(1, 1, nRows, 2);
  all.setWrap(true).setVerticalAlignment('top');
  all.setBorder(true, true, true, true, true, true);
  sheet.getRange(2, 1, nRows - 1, 1).setHorizontalAlignment('center');

  sheet.setColumnWidth(1, 70);
  sheet.setColumnWidth(2, 780);
  sheet.setFrozenRows(2);

  SpreadsheetApp.getUi().alert("'사용 설명' 탭을 만들었어요. (탭 목록 맨 앞, 웹 앱 배포 방법 포함)");
}

function openAllRecords() {
  const ss = getManagedSpreadsheet();
  const sheet = ensureAllRecordsSheet(ss);
  ss.setActiveSheet(sheet);
}

function openNameSheet() {
  const ss = getManagedSpreadsheet();
  let sheet = ss.getSheetByName(NAME_SHEET);
  if (!sheet) { setupNameSheet(); sheet = ss.getSheetByName(NAME_SHEET); }
  if (sheet) ss.setActiveSheet(sheet);
}
