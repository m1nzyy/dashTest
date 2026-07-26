/**
 * =========================================================
 *  실시간 교사용 대시보드 - Code.gs
 * =========================================================
 *  컨테이너 바인딩 스프레드시트의 [성적], [과제제출], [관찰기록] 탭 데이터를
 *  가공하여 HtmlService 웹앱(Index.html)에 제공하고,
 *  '빠른 기록창'에서 들어오는 관찰기록 입력을 시트에 반영합니다.
 *
 *  ※ 역할 분리 원칙
 *    - Code.gs   : 시트 읽기/쓰기, 데이터 가공(집계/통계) 전담
 *    - Index.html: google.script.run으로 받은 JSON을 그리기(차트/DOM)만 전담
 * =========================================================
 */

// ---------------------------------------------------------
// 0. 설정값 (업로드하신 샘플 파일 기준으로 맞춤)
// ---------------------------------------------------------
// ※ 참고: [성적]/[과제제출]/[관찰기록] 시트의 A1 헤더 셀은 '이름'이라고 적혀 있지만
//   실제 A열 값은 1101, 1102 ... 같은 학번입니다. 별도의 이름 매핑 시트(명렬표)는
//   샘플에 없으므로, 아래 ROSTER 탭이 없으면 학번을 이름 대신 그대로 표시합니다.
//   (선생님 반에 학번-이름 명렬표가 있으시면 SHEET_NAMES.ROSTER 이름의 탭을 만들어
//    A열=학번, B열=이름으로 채워 넣으시면 자동으로 이름이 표시됩니다.)
const SHEET_NAMES = {
  SCORES: '성적',
  SUBMISSION: '과제제출',
  OBSERVATION: '관찰기록',
  ROSTER: '명렬표'
};

const CONSECUTIVE_MISS_THRESHOLD = 2; // 이 횟수 이상 연속 미제출 시 '집중 케어' 알림 대상

// 4분면 분류 기준값 (샘플 파일 Calc_Data 탭의 기존 수식 로직과 동일하게 고정 기준 사용)
//  - 성적 기준: 평균 점수 50점
//  - 제출률 기준: 50%
// 두 기준을 모두 넘으면 1사분면(주도적 학습군), 둘 다 못 미치면 3사분면(집중 케어군)입니다.
const QUADRANT_THRESHOLDS = {
  score: 50,
  submissionRate: 50 // %
};

// 체크 표시로 인정할 값들 (샘플 파일은 '✅' 이모지를 사용)
const SUBMISSION_CHECK_VALUES = ['✅', 'TRUE', 'V', '✓', 'O', '1'];

// ---------------------------------------------------------
// 1. 웹앱 진입점
// ---------------------------------------------------------
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('실시간 교사용 대시보드')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ---------------------------------------------------------
// 2. 공통 유틸 (시트 읽기 & 가공)
// ---------------------------------------------------------

function getSheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(name);
  if (!sheet) throw new Error('시트를 찾을 수 없습니다: ' + name);
  return sheet;
}

/**
 * [명렬표] 탭(A:학번, B:이름)을 읽어 {학번: 이름} 매핑을 반환.
 * 탭이 없으면 빈 매핑을 반환하고, 호출부에서 학번을 이름 대신 사용하게 됩니다.
 */
function getRosterMap_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.ROSTER);
  const map = {};
  if (!sheet) return map;
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) { // 1행은 헤더로 가정
    const id = String(data[i][0]).trim();
    if (!id) continue;
    map[id] = data[i][1] || id;
  }
  return map;
}

/** [성적] 탭 A열 기준 전체 학번 목록 */
function getStudentIds_() {
  const sheet = getSheet_(SHEET_NAMES.SCORES);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return sheet.getRange(2, 1, lastRow - 1, 1).getValues()
    .map(r => String(r[0]).trim())
    .filter(id => id !== '');
}

/**
 * [성적] 탭 -> { header:[평가명...], rows:{ 학번: [점수 or null, ...] } }
 */
function readScoreSheet_() {
  const sheet = getSheet_(SHEET_NAMES.SCORES);
  const data = sheet.getDataRange().getValues();
  const header = data[0].slice(1);
  const rows = {};
  for (let i = 1; i < data.length; i++) {
    const id = String(data[i][0]).trim();
    if (!id) continue;
    rows[id] = data[i].slice(1).map(v => (v === '' || v === null ? null : Number(v)));
  }
  return { header, rows };
}

/**
 * [과제제출] 탭 -> { header:[과제명...], rows:{ 학번: [true/false, ...] } }
 * 체크 표시(기본: ✅) -> true / 공란 -> false. SUBMISSION_CHECK_VALUES에 인정 값을 추가/삭제할 수 있습니다.
 */
function readSubmissionSheet_() {
  const sheet = getSheet_(SHEET_NAMES.SUBMISSION);
  const data = sheet.getDataRange().getValues();
  const header = data[0].slice(1);
  const rows = {};
  for (let i = 1; i < data.length; i++) {
    const id = String(data[i][0]).trim();
    if (!id) continue;
    rows[id] = data[i].slice(1).map(v => {
      if (v === '' || v === null) return false;
      if (typeof v === 'boolean') return v;
      const s = String(v).trim().toUpperCase();
      return SUBMISSION_CHECK_VALUES.some(check => check.toUpperCase() === s);
    });
  }
  return { header, rows };
}

/**
 * [관찰기록] 탭 -> { 학번: [기록1, 기록2, ...] } (공란 제외, 시간순 그대로)
 */
function readObservationSheet_() {
  const sheet = getSheet_(SHEET_NAMES.OBSERVATION);
  const data = sheet.getDataRange().getValues();
  const rows = {};
  for (let i = 1; i < data.length; i++) {
    const id = String(data[i][0]).trim();
    if (!id) continue;
    rows[id] = data[i].slice(1).filter(v => v !== '' && v !== null);
  }
  return rows;
}

function average_(arr) {
  const values = arr.filter(v => v !== null && v !== undefined);
  if (!values.length) return null;
  const sum = values.reduce((a, b) => a + b, 0);
  return Math.round((sum / values.length) * 10) / 10;
}

// ---------------------------------------------------------
// 3. [학급 전체] 화면용 데이터
// ---------------------------------------------------------

/**
 * 성적/제출률 값으로 4분면 그룹을 판정합니다. (기준: QUADRANT_THRESHOLDS)
 * 1사분면: 성적↑ 제출률↑ - 주도적 학습군
 * 2사분면: 성적↑ 제출률↓ - 방심주의군 (성취는 좋으나 성실도가 낮음)
 * 3사분면: 성적↓ 제출률↓ - 집중 케어군
 * 4사분면: 성적↓ 제출률↑ - 성실노력군 (제출은 잘 하지만 성취가 낮음)
 */
function getQuadrantGroup_(avgScore, submissionRate) {
  const highScore = avgScore >= QUADRANT_THRESHOLDS.score;
  const highSubmission = submissionRate >= QUADRANT_THRESHOLDS.submissionRate;
  if (highScore && highSubmission) return { no: 1, label: '주도적 학습군' };
  if (highScore && !highSubmission) return { no: 2, label: '방심주의군' };
  if (!highScore && !highSubmission) return { no: 3, label: '집중 케어군' };
  return { no: 4, label: '성실노력군' };
}

/**
 * 메인 화면(4분면 산점도 + 알림 목록)을 한 번에 로딩하기 위한 함수.
 * X축: 과제 제출률(%), Y축: 학업 성취도(평균 점수)
 */
function getClassOverviewData() {
  const roster = getRosterMap_();
  const scoreData = readScoreSheet_();
  const subData = readSubmissionSheet_();
  const ids = getStudentIds_();

  const scatter = [];
  const alerts = [];

  ids.forEach(id => {
    const avgScore = average_(scoreData.rows[id] || []);
    const submissions = subData.rows[id] || [];
    const total = submissions.length;
    const submitted = submissions.filter(Boolean).length;
    const submissionRate = total ? Math.round((submitted / total) * 1000) / 10 : null;

    if (avgScore !== null && submissionRate !== null) {
      const group = getQuadrantGroup_(avgScore, submissionRate);
      scatter.push({
        id: id,
        name: roster[id] || id,
        x: submissionRate,
        y: avgScore,
        quadrant: group.no,
        group: group.label
      });
    }

    // 연속 미제출 횟수 (배열 뒤에서부터, 가장 최근 과제 기준)
    let consecutiveMiss = 0;
    for (let i = submissions.length - 1; i >= 0; i--) {
      if (submissions[i] === false) consecutiveMiss++;
      else break;
    }
    if (consecutiveMiss >= CONSECUTIVE_MISS_THRESHOLD) {
      alerts.push({
        id: id,
        name: roster[id] || id,
        reason: '과제 연속 ' + consecutiveMiss + '회 미제출'
      });
    }
  });

  return {
    scatter: scatter,
    alerts: alerts,
    // 4분면 기준선은 학급 평균이 아니라 고정 기준(성적 50점 / 제출률 50%)입니다.
    quadrantLines: { x: QUADRANT_THRESHOLDS.submissionRate, y: QUADRANT_THRESHOLDS.score }
  };
}

/** 성적 추이: 평가(회차)별 학급 평균 */
function getScoreTrend() {
  const scoreData = readScoreSheet_();
  const header = scoreData.header;
  const rowsArr = Object.values(scoreData.rows);
  const averages = header.map((label, colIdx) => average_(rowsArr.map(arr => arr[colIdx])));
  return { labels: header, averages: averages };
}

/** 과제제출률 추이: 과제별 제출률(%) */
function getSubmissionTrend() {
  const subData = readSubmissionSheet_();
  const header = subData.header;
  const rowsArr = Object.values(subData.rows);
  const rates = header.map((label, colIdx) => {
    const values = rowsArr.map(arr => arr[colIdx]);
    const total = values.length;
    const submitted = values.filter(Boolean).length;
    return total ? Math.round((submitted / total) * 1000) / 10 : 0;
  });
  return { labels: header, rates: rates };
}

// ---------------------------------------------------------
// 4. [학생 개별] 화면용 데이터
// ---------------------------------------------------------

/** 드롭다운(학급 전체 빠른기록창 + 학생 개별 검색 공용)용 학생 목록 */
function getStudentList() {
  const roster = getRosterMap_();
  return getStudentIds_().map(id => ({ id: id, name: roster[id] || id }));
}

/** 특정 학생의 상세 데이터: 성적 추이(학급평균 비교), 과제 달성도, 관찰기록 */
function getStudentDetail(studentId) {
  const id = String(studentId).trim();
  const roster = getRosterMap_();
  const scoreData = readScoreSheet_();
  const subData = readSubmissionSheet_();
  const obsData = readObservationSheet_();

  const studentScores = scoreData.rows[id] || [];
  const rowsArr = Object.values(scoreData.rows);
  const classAverages = scoreData.header.map((label, colIdx) => average_(rowsArr.map(arr => arr[colIdx])));

  const submissions = subData.rows[id] || [];
  const submittedCount = submissions.filter(Boolean).length;
  const totalAssignments = submissions.length;

  return {
    id: id,
    name: roster[id] || id,
    scoreLabels: scoreData.header,
    studentScores: studentScores,
    classAverages: classAverages,
    submissionLabels: subData.header,
    submissions: submissions,
    submissionRate: totalAssignments ? Math.round((submittedCount / totalAssignments) * 1000) / 10 : 0,
    submittedCount: submittedCount,
    totalAssignments: totalAssignments,
    observations: obsData[id] || []
  };
}

// ---------------------------------------------------------
// 5. 빠른 기록창 (관찰기록 입력 처리)
// ---------------------------------------------------------

/**
 * [관찰기록] 탭에서 해당 학번 행을 찾아 B열부터 가장 처음 비어있는 열에 기록을 추가.
 * 학번 행이 없으면 맨 아래에 새로 추가.
 */
function submitObservation(studentId, text) {
  const id = String(studentId).trim();
  const content = String(text).trim();
  if (!id || !content) {
    return { success: false, message: '학번과 기록 내용을 모두 입력해주세요.' };
  }

  const sheet = getSheet_(SHEET_NAMES.OBSERVATION);
  const lastRow = Math.max(sheet.getLastRow(), 1);
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const data = sheet.getRange(1, 1, lastRow, lastCol).getValues();

  let targetRow = -1;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === id) {
      targetRow = i + 1; // 실제 시트 행 번호(1-indexed)
      break;
    }
  }

  if (targetRow === -1) {
    targetRow = sheet.getLastRow() + 1;
    sheet.getRange(targetRow, 1).setValue(id);
  }

  // 해당 행의 B열부터 값을 읽어 처음 비어있는 칸 탐색
  const rowLastCol = Math.max(sheet.getLastColumn(), 2);
  const rowValues = sheet.getRange(targetRow, 2, 1, rowLastCol - 1).getValues()[0] || [];
  const emptyIdx = rowValues.findIndex(v => v === '' || v === null);
  const targetCol = emptyIdx === -1 ? rowLastCol + 1 : emptyIdx + 2; // B열=2

  sheet.getRange(targetRow, targetCol).setValue(content);

  return { success: true, message: (roster_name_(id)) + ' 학생의 관찰 기록이 저장되었습니다.' };
}

function roster_name_(id) {
  const roster = getRosterMap_();
  return roster[id] || id;
}
