const SHEET_RECORDS  = '기록';
const SHEET_USERS    = '회원명단';
const SHEET_TEACHERS = '교사명단';
const SHEET_STUDENTS = '학생명단';
const SHEET_SUBJECTS = '과목목록';
const SHEET_CONFIG   = '설정';
const SHEET_REPORTS  = '생기부';
const SHEET_CLUBS = '동아리목록';
const SHEET_SUBJECT_STUDENTS = '과목학생';

function doGet(e) {
    if (e && e.parameter && e.parameter.action === 'ping') return ping_();
  if (e && e.parameter && e.parameter.action) {
    const result = handleRequest(e.parameter);
    return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
  }
    var redirect = '<!DOCTYPE html><html><head><meta charset="utf-8">'
    + '<meta http-equiv="refresh" content="0;url=https://jeondemo.github.io/chante-diary/">'
    + '<script>location.replace("https://jeondemo.github.io/chante-diary/");</script>'
    + '</head><body style="font-family:sans-serif;padding:24px;text-align:center">'
    + '창체 다이어리로 이동 중입니다…<br><a href="https://jeondemo.github.io/chante-diary/">바로 가기</a>'
    + '</body></html>';
  return HtmlService.createHtmlOutput(redirect).setTitle('과천여고 창체 다이어리');
}

function getGeminiApiKey() {
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) throw new Error('GEMINI_API_KEY가 속성 서비스에 설정되지 않았습니다.');
  return key;
}

function setGeminiApiKey() {
  PropertiesService.getScriptProperties().setProperty('GEMINI_API_KEY', 'YOUR_API_KEY_HERE');
  return 'OK';
}

function doPost(e) {
  try {
    var payload = JSON.parse(e.postData.contents);
    Logger.log('doPost 받은 payload: ' + JSON.stringify({
      action: payload.action,
      hasAuthToken: !!payload.authToken,
      authToken: payload.authToken ? payload.authToken.substring(0, 20) + '...' : 'NONE',
      requesterId: payload.requesterId || 'NONE'
    }));
    var result = handleRequest(payload);
    Logger.log('handleRequest 결과: ' + JSON.stringify({
      success: result.success,
      message: result.message || '',
      authExpired: result.authExpired || false
    }));
    return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    Logger.log('doPost 에러: ' + err.toString());
    return ContentService.createTextOutput(JSON.stringify({ success: false, message: err.toString() })).setMimeType(ContentService.MimeType.JSON);
  }
}

function findSheet(ss, name) {
  var s = ss.getSheetByName(name);
  if (s) return s;
  var all = ss.getSheets();
  for (var i = 0; i < all.length; i++) { if (all[i].getName().indexOf(name) !== -1) return all[i]; }
  return null;
}

function handleRequest(payload) {
  if (typeof payload === 'string') { try { payload = JSON.parse(payload); } catch (e) { return { success: false, message: '파싱 오류' }; } }
  var action = payload.action;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // ── 인증 검증 ──
  var publicActions = ['login', 'register', 'registerTeacher', 'lookupTeacher', 'lookupStudent', 'checkTeacherCode', 'getSubjectList', 'getClubList', 'getSubjectsByClass', 'getStudentsByClass', 'generateAI', 'getAppConfig'];
  // updateStudentClub, getClubApplicants, getAllStudentsForClub, addStudentsToClub, removeStudentFromClub는 인증 필요
  if (publicActions.indexOf(action) === -1) {
    if (!verifyAuthToken(payload.authToken, payload.requesterId)) {
      return { success: false, message: '인증이 만료되었습니다. 다시 로그인해주세요.', authExpired: true };
    }
  }
  
  try {
        if (action === 'generateAI') {
  try {
    var result = generateAIResponse(payload.text, { userId: payload.requesterId || '', studentId: payload.studentId || '', subject: payload.subject || '' });
    return { success: true, content: result.text, model: 'gemini-2.5-flash', similarity: result.similarity || null, byteRange: result.byteRange || null, trace: result.trace || null };
  } catch(e) {
    if (e && e.code === 'BYTE_LIMIT') return { success: false, errorType: 'byteLimit', message: e.message };
    return { success: false, errorType: 'overloaded', message: e.message || '생성 실패' };
  }
}
    if (action === 'login') return loginUser(ss, payload);
    if (action === 'register') return registerStudent(ss, payload);
    if (action === 'registerTeacher') return registerTeacher(ss, payload);
    if (action === 'lookupTeacher') return lookupTeacher(ss, payload.name);
    if (action === 'lookupStudent') return lookupStudent(ss, payload.studentId, payload.name, payload.phone);
    if (action === 'saveRecord') return saveRecord(ss, payload.record);
    if (action === 'getRecords') return getRecords(ss, payload.studentId);
    if (action === 'getAllRecords') return getAllRecords(ss, payload.payload || payload);
    if (action === 'deleteRecord') return deleteRecord(ss, payload.recordId, payload.studentId);
    if (action === 'updateRecord') return updateRecord(ss, payload.record);
    if (action === 'getSubjectsByClass') return getSubjectsByClass(ss, payload.classCode, payload.semester, payload.studentId);
    if (action === 'getSubjectList') return getSubjectList(ss, payload.semester);
    if (action === 'checkTeacherCode') return checkTeacherCode(ss, payload.code);
    if (action === 'saveReport') return saveReport(ss, payload);
    if (action === 'getReports') return getReports(ss, payload.homeroomClass);
    if (action === 'getMyReports') return getMyReports(ss, payload.teacherId);
    if (action === 'updateReport') return updateReport(ss, payload);
    if (action === 'deleteReport') return deleteReport(ss, payload);
    if (action === 'getStudentsByClass') return getStudentsByClass(ss, payload.classCode);
    if (action === 'getClubList') return getClubList(ss);
    if (action === 'updateStudentClub') return updateStudentClub(ss, payload);
    if (action === 'getClubApplicants') return getClubApplicants(ss, payload);
    if (action === 'getUnregisteredStudents') return getUnregisteredStudents(ss);
    if (action === 'getUnregisteredTeachers') return getUnregisteredTeachers(ss);
    if (action === 'getTeachersWithoutStudents') return getTeachersWithoutStudents(ss, payload);
    if (action === 'getTeacherSubjectEnrollment') return getTeacherSubjectEnrollment(ss, payload);
    if (action === 'getSubjectEnrollmentOverview') return getSubjectEnrollmentOverview(ss, payload);
    if (action === 'getTeacherAccessStats') return getTeacherAccessStats(ss);
    if (action === 'getClassRecordStats') return getClassRecordStats(ss);
        if (action === 'getClassList') return getClassList(ss);
    if (action === 'saveTeacherEdit') return saveTeacherEdit(ss, payload);
    if (action === 'logAIRequest') return logAIRequest(ss, payload);
if (action === 'getAIStats') return getAIStats(ss, payload);
if (action === 'sendUnregisteredAlimtalk') return sendUnregisteredAlimtalk(ss, payload);
    if (action === 'getEnrolledStudentsForAlimtalk') return getEnrolledStudentsForAlimtalk(ss);
    if (action === 'sendEncourageAlimtalk') return sendEncourageAlimtalk(ss, payload);
    if (action === 'getAllStudentsForClub') return getAllStudentsForClub(ss, payload);
    if (action === 'addStudentsToClub') return addStudentsToClub(ss, payload);
    if (action === 'removeStudentFromClub') return removeStudentFromClub(ss, payload);
    if (action === 'removeStudentFromClub') return removeStudentFromClub(ss, payload);
    if (action === 'updateTeacherAssignments') return updateTeacherAssignments(ss, payload);
    if (action === 'getApiLogSummary') return getApiLogSummary(parseInt(payload.days || 30, 10));
    if (action === 'getApiLogList') return getApiLogList(payload);
    if (action === 'deleteOldApiLogs') return deleteOldApiLogs(parseInt(payload.daysToKeep || 90, 10));
    if (action === 'getSubjectStudents') return getSubjectStudents(ss, payload);
    if (action === 'getTeacherSubjectSummary') return getTeacherSubjectSummary(ss, payload);
    if (action === 'getSubjectRoster') return getSubjectRoster(ss, payload);
if (action === 'getAllStudentsForSubject') return getAllStudentsForSubject(ss, payload);
if (action === 'addStudentsToSubject') return addStudentsToSubject(ss, payload);
if (action === 'removeStudentFromSubject') return removeStudentFromSubject(ss, payload);
if (action === 'getAppConfig') return getAppConfig(ss);
    return { success: false, message: '알 수 없는 요청: ' + action };
  } catch (err) { return { success: false, message: '서버 오류: ' + err.toString() }; }
}

/* ── 학년별 반 목록 (학생명단 기준) ── */
function getClassList(ss) {
  var sh = findSheet(ss, SHEET_STUDENTS), out = { '1': [], '2': [], '3': [] };
  if (!sh) return { success: true, classes: out };
  var d = sh.getDataRange().getValues(), seen = {};
  for (var i = 1; i < d.length; i++) {
    var g = String(d[i][0] || '').trim(), c = String(d[i][1] || '').trim();
    if (!g || !c || !out[g]) continue;
    var code = g + c;
    if (!seen[code]) { seen[code] = true; out[g].push(code); }
  }
  Object.keys(out).forEach(function(g) { out[g].sort(function(a, b) { return parseInt(a) - parseInt(b); }); });
  return { success: true, classes: out };
}

/* ── 과목명 정규화: 띄어쓰기·가운뎃점 제거, 로마자→아라비아 ── */
function normSubject_(s) {
  return String(s || '').trim().replace(/[\s·ㆍ]/g, '')
    .replace(/Ⅰ/g, '1').replace(/Ⅱ/g, '2').replace(/Ⅲ/g, '3')
    .replace(/I{3}$/, '3').replace(/II$/, '2').replace(/I$/, '1');
}

/* ── 중복 방지 헬퍼 ── */
function ngramSet_(s, n) {
  var t = String(s || '').replace(/\s+/g, ''), set = {};
  for (var i = 0; i + n <= t.length; i++) set[t.substr(i, n)] = 1;
  return set;
}
function jaccard_(a, b) {
  var A = ngramSet_(a, 3), B = ngramSet_(b, 3), inter = 0, ka = Object.keys(A);
  for (var i = 0; i < ka.length; i++) if (B[ka[i]]) inter++;
  var uni = ka.length + Object.keys(B).length - inter;
  return uni ? inter / uni : 0;
}
function splitSentences_(s) {
  return String(s || '').split(/(?<=[.。])\s+|\n+/).map(function(x) { return x.trim(); }).filter(function(x) { return x.length >= 12; });
}
function getRefReports_(ss, teacherId, subject, excludeSid) {
  var sheet = findSheet(ss, SHEET_REPORTS);
  if (!sheet || sheet.getLastRow() < 2 || !teacherId || !subject) return [];
  var d = sheet.getDataRange().getValues(), out = [];
  for (var i = 1; i < d.length; i++) {
    if (!d[i][0]) continue;
    if (String(d[i][4] || '').trim() !== String(teacherId).trim()) continue;
    if (String(d[i][6] || '').trim() !== String(subject).trim()) continue;
    if (String(d[i][0]).trim() === String(excludeSid || '').trim()) continue;
    var c = String(d[i][2] || '').trim();
    if (c) out.push({ studentId: String(d[i][0]).trim(), name: String(d[i][1] || '').trim(), content: c });
  }
  return out;
}
function checkSimilarity_(text, refs) {
  var best = { max: 0, with: '', withId: '', overlaps: [] };
  var mySents = splitSentences_(text);
  refs.forEach(function(r) {
    var j = jaccard_(text, r.content);
    if (j > best.max) { best.max = j; best.with = r.name; best.withId = r.studentId; }
  });
  if (best.max >= 0.2) {
    var refSents = [];
    refs.forEach(function(r) { refSents = refSents.concat(splitSentences_(r.content)); });
    mySents.forEach(function(s) {
      for (var i = 0; i < refSents.length; i++) {
        if (jaccard_(s, refSents[i]) >= 0.45) { best.overlaps.push(s); break; }
      }
    });
    best.overlaps = best.overlaps.slice(0, 8);
  }
  best.max = Math.round(best.max * 100) / 100;
  return best;
}
function styleSeed_(studentId, category) {
  // v3.1: 학생마다 서술 방식을 달리하되, 기록에 없는 사실을 만들게 하지 않음
  var s = String(studentId || '') + '|' + String(category || ''), h = 0;
  for (var i = 0; i < s.length; i++) h = (h * 31 + s.charCodeAt(i)) % 100003;
  var pick = function(arr, k) { return arr[(h >> k) % arr.length]; };
  var isBeh = category === 'behavior';
  var intro = pick(isBeh
    ? ['맡은 역할이나 일을 대하는 태도로 시작', '또래 관계에서 보인 구체적 행동으로 시작', '학급 생활 속 한 장면으로 시작', '기록에 있는 변화의 장면으로 시작 (기록에 변화가 없으면 학급 생활 속 한 장면으로 시작)']
    : ['기록 속 구체적인 활동 장면이나 행동으로 시작', '기록에 있는 학생의 질문이나 의문으로 시작 (기록에 질문이 없으면 활동 장면으로 시작)', '기록에 있는 결과물로 시작 (기록에 결과물이 없으면 활동 장면으로 시작)', '활동에서 다룬 개념이나 주제로 시작', '맡은 역할로 시작 (기록에 역할이 없으면 활동 장면으로 시작)'], 0);
  var focus = pick(isBeh
    ? ['맡은 일을 대하는 책임감', '또래 관계에서의 배려와 협력', '학급 공동체 참여', '배우는 과정에서의 태도']
    : ['탐구 과정(질문 → 조사 → 확인)', '협업과 소통 장면', '스스로 계획하고 실행한 과정', '배운 것을 다른 상황에 적용한 장면', '개념 이해가 깊어지는 사고 과정'], 3);
  var arc = pick(['기록의 시간 순서대로 전개', '문제 상황 → 시도 → 해결 순으로 전개 (기록에 문제 상황이 있을 때)', '개념·주제 → 적용 → 확장 순으로 전개', '핵심 장면 하나를 깊게 파고드는 방식으로 전개'], 6);
  var ending = pick(['~함 / ~드러냄 / ~나타냄 / ~제시함 을 주로 사용', '~지님 / ~형성함 / ~심화함 / ~이룸 을 주로 사용', '~됨 / ~확장함 / ~정리함 / ~실천함 을 주로 사용'], 9);
  var closing = pick(['기록에 있는 마지막 장면이나 결과로 마무리', '활동에서 드러난 태도·습관으로 마무리', '기록에 근거가 있으면 관심 분야와의 연결로, 없으면 활동에서 드러난 특성으로 마무리', '기록에 근거가 있으면 공동체에 미친 영향으로, 없으면 활동에서 드러난 특성으로 마무리'], 12);
  return '\n\n[이 학생 전용 서술 방향 — 다른 학생과 도입·전개·마무리가 겹치지 않게 하기 위한 것]\n'
    + '- 도입: ' + intro + '\n- 중심 장면: ' + focus + '\n- 전개: ' + arc + '\n- 종결어: ' + ending + '\n- 마무리: ' + closing + '\n'
    + '- 이 방향은 문장 구성의 선택지일 뿐임. 기록과 맞지 않는 항목은 기록에 맞는 다른 방식으로 바꿈. [0. 작성 원칙]과 분량 지시가 이 방향보다 우선함.\n';
}
function buildAvoidBlock_(refs) {
  if (!refs.length) return '';
  var b = '\n\n[🚫 중복 금지 — 같은 과목에서 이미 작성된 다른 학생의 기록 ' + refs.length + '건]\n'
    + '아래 기록들과 도입 문장·문장 구조·어휘 선택·역량 표현·마무리 방식이 겹치지 않도록 작성할 것. 같은 활동을 했더라도 관점과 서술 순서를 반드시 달리할 것. 아래 기록의 문장을 그대로 또는 살짝 바꿔 쓰는 것은 금지.\n';
  refs.forEach(function(r, i) { b += '\n<기록' + (i + 1) + '>\n' + r.content.substring(0, 1500) + '\n</기록' + (i + 1) + '>\n'; });
  return b;
}

/* ── 과목 type 맵: grade|subject|semester -> 전체/선택 ── */
function getSubjectTypeMap_(ss) {
  var sh = findSheet(ss, SHEET_SUBJECTS), map = {};
  if (!sh) return map;
  var d = sh.getDataRange().getValues();
  for (var i = 1; i < d.length; i++) {
    var g = String(d[i][0]).trim(), s = normSubject_(d[i][1]);
    if (!s) continue;
    map[g + '|' + s + '|' + Number(d[i][2] || 1)] = String(d[i][3] || '').trim() || (g === '1' ? '전체' : '선택');
  }
  return map;
}

/* ── 교사 과목 카드용 요약: 과목별 type + 반별 인원 ── */
function getTeacherSubjectSummary(ss, payload) {
  try {
    var sem = Number(payload.semester) || getCurrentSemester_(ss);
    var items = payload.items || []; // [{subject, classes:[...]}]
    var typeMap = getSubjectTypeMap_(ss);
    var ssSheet = findSheet(ss, SHEET_SUBJECT_STUDENTS);
    var counts = {}; // subject -> { classCode -> n }
    if (ssSheet) {
      var d = ssSheet.getDataRange().getValues();
      for (var i = 1; i < d.length; i++) {
        if (Number(d[i][5] || 1) !== sem) continue;
        var s = normSubject_(d[i][0]), c = String(d[i][1] || '').trim();
        if (!s || !c) continue;
        if (!counts[s]) counts[s] = {};
        counts[s][c] = (counts[s][c] || 0) + 1;
      }
    }
    var out = items.map(function(it) {
      var subj = normSubject_(it.subject);
      var cls = (it.classes || []).map(String);
      var grade = cls.length ? cls[0].charAt(0) : '';
      var type = typeMap[grade + '|' + subj + '|' + sem] || (grade === '1' ? '전체' : '선택');
      var byClass = counts[subj] || {};
      var allCls = {}; cls.forEach(function(c) { allCls[c] = true; }); Object.keys(byClass).forEach(function(c) { allCls[c] = true; });
      var arr = Object.keys(allCls).sort().map(function(c) { return { classCode: c, count: byClass[c] || 0 }; });
      var total = arr.reduce(function(a, x) { return a + x.count; }, 0);
      return { subject: subj, type: type, total: total, byClass: arr };
    });
    return { success: true, semester: sem, items: out };
  } catch (e) { return { success: false, message: e.message }; }
}

/* ── 이동수업 과목 전체 수강생(반 무관) ── */
function getSubjectRoster(ss, payload) {
  try {
    var subject = normSubject_(payload.subject);
    if (!subject) return { success: true, students: [] };
    var sem = Number(payload.semester) || getCurrentSemester_(ss);
    var myTid = String(payload.requesterId || '').trim().toLowerCase();
    var map = {};
    var ssSheet = findSheet(ss, SHEET_SUBJECT_STUDENTS);
    if (ssSheet) {
      var d = ssSheet.getDataRange().getValues();
      for (var i = 1; i < d.length; i++) {
        if (normSubject_(d[i][0]) !== subject || Number(d[i][5] || 1) !== sem) continue;
        var sid = String(d[i][2] || '').trim(), nm = String(d[i][3] || '').trim();
        if (sid && nm) map[sid] = { studentId: sid, name: nm, classCode: String(d[i][1] || '').trim() || sid.substring(0, 2), source: 'added' };
      }
    }
    var rec = findSheet(ss, SHEET_RECORDS);
    if (rec) {
      var r = rec.getDataRange().getValues();
      for (var i = 1; i < r.length; i++) {
        if (String(r[i][3] || '').trim() !== 'subject' || String(r[i][5] || '').trim() !== subject) continue;
        if (Number(r[i][13] || 1) !== sem) continue;
        var atid = String(r[i][12] || '').trim().toLowerCase();
        if (atid && myTid && atid !== myTid) continue;
        var sid = String(r[i][1] || '').trim(), nm = String(r[i][2] || '').trim();
        if (sid && nm && !map[sid]) map[sid] = { studentId: sid, name: nm, classCode: sid.substring(0, 2), source: 'record' };
      }
    }
    var students = Object.keys(map).map(function(k) { return map[k]; });
    students.sort(function(a, b) { return parseInt(a.studentId) - parseInt(b.studentId); });
    return { success: true, students: students };
  } catch (e) { return { success: false, message: e.message }; }
}

function getOpenAIApiKey() {
  const key = PropertiesService.getScriptProperties().getProperty('OPENAI_API_KEY');
  if (!key) throw new Error('OPENAI_API_KEY가 설정되지 않았습니다.');
  return key;
}

// UTF-8 바이트 수 계산
function getByteLength(str) {
  return Utilities.newBlob(str).getBytes().length;
}

// 생성 결과 바이트 검증 (1250~1450 바이트가 적정)
function validateByteRange(content) {
  var byteLen = getByteLength(content);
  if (byteLen < 1300) return { valid: false, reason: 'too_short', bytes: byteLen };
  if (byteLen > 1500) return { valid: false, reason: 'too_long', bytes: byteLen };
  return { valid: true, bytes: byteLen };
}

// ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
// 프롬프트 조립 함수 (카테고리별 프롬프트 생성)
// v3 (2026.12) — 2026학년도 학교생활기록부 기재요령 반영
//  · 분량: 교과/진로/자율·자치/동아리 1300~1500B, 행특 800~900B(300자),
//          공통과목은 generateAIResponse가 [BYTES:min-max]로 지정
//  · 기재 금지사항, 세특·창체·행특 기재 원칙, 학종 공통 평가요소 반영
//  · 사실 근거 원칙(지어내기 금지), 역량명 나열 금지, 예시는 기록→결과 쌍
// ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
function defaultByteRange_(category) {
  if (category === 'behavior') return { min: 800, max: 900 };
  return { min: 1300, max: 1500 };
}

function L_(lines) { return lines.join('\n') + '\n'; }

function buildPromptForCategory(text, category) {
  text = String(text || '');
  var rng = defaultByteRange_(category);
  var bm = text.match(/\n?\[BYTES:(\d+)-(\d+)\]\s*$/);
  if (bm) { rng = { min: Number(bm[1]), max: Number(bm[2]) }; text = text.replace(bm[0], '').trim(); }
  var MN = rng.min, MX = rng.max;
  var CMN = Math.round(MN / 2.8), CMX = Math.round(MX / 2.8);
  var SENT = Math.max(3, Math.round((MN + MX) / 2 / 220));
  var isShort = MX <= 1000;
  var cat = (category === 'default') ? 'subject' : category;

  // ── 0. 근거 원칙 ───────────────────────────────────────
  var basis = L_([
    '[0. 작성 원칙 — 모든 규칙보다 우선]',
    '- 교사가 입력한 기록은 짧은 핵심어나 메모일 수 있음. 이 핵심어를 바탕으로 학생의 학습·활동 과정을 생기부 문장으로 풍부하게 풀어 쓰는 것이 이 작업의 목적임. 결과물은 교사가 검토한 뒤 NEIS에 입력함.',
    '- 풀어 써도 되는 것: 기록된 활동이 자연스럽게 거쳤을 과정(준비 → 수행 → 정리), 그 활동에서 드러나는 사고·태도·역량에 대한 해석, 관련 교과 개념과 단원의 의미, 활동이 학생의 이해나 태도에 준 변화, 기록된 관심사가 이어질 수 있는 방향. 기록의 핵심어마다 1~2문장으로 과정과 의미를 덧붙여 분량을 채움.',
    '- 만들면 안 되는 것(교사가 사실 여부를 일일이 확인해야 하는 구체 정보): 기록에 없는 도서명·작품명·실험명·프로그램명 같은 고유명사, 수치·횟수·날짜·점수, 직책·수상·대회, 다른 사람의 실명, 기록 내용과 어긋나는 사건.',
    '- 성과는 단정하지 않고 과정으로 씀. (× "학급 전체의 문제를 해결함", "성공적으로 발간함" → ○ "해결 방안을 제안하며 논의에 참여함", "발간 과정의 일정을 관리함")',
    '- 확장 예시: 기록 "나머지정리로 나머지 구하는 법 모둠원에게 설명, 치환 풀이 칠판 제시" → "다항식 단원에서 나머지정리를 이용하면 직접 나눗셈을 하지 않고도 나머지를 구할 수 있다는 원리를 정리하여 모둠원에게 설명함. 설명 과정에서 나머지정리가 다항식의 값과 나머지의 관계에서 비롯된다는 점을 짚으며 개념의 근거를 함께 전달함. 인수분해 문제에서는 반복되는 식을 하나의 문자로 치환해 식을 단순하게 만든 뒤 인수분해하는 풀이를 칠판에 제시하며, 복잡한 식의 구조를 먼저 파악하는 접근 방식을 보여 줌."',
    ''
  ]);

  // ── 1. 분량 ────────────────────────────────────────────
  var lengthRule = L_([
    '[1. 분량 — 반드시 지킬 것]',
    '- 결과물은 ' + MN + '~' + MX + '바이트(NEIS 기준: 한글 1자 3바이트, 띄어쓰기·숫자·영문 1바이트)로 작성함. 공백 포함 약 ' + CMN + '~' + CMX + '자, 약 ' + SENT + '문장 분량임.',
    '- ' + MN + '바이트 미만이나 ' + MX + '바이트 초과는 불합격임. ' + MX + '바이트를 넘기면 NEIS에 입력되지 않음.',
    isShort
      ? '- 분량이 짧으므로 핵심 장면 1개와 그 장면이 보여 주는 특성 1개에 집중하고, 활동을 나열하지 않음.'
      : '- 활동을 여러 개 나열하지 말고 핵심 장면 1~2개를 깊이 있게 서술함.',
    '- 아래 예시의 길이를 따라 하지 말고 이 분량을 따름.',
    ''
  ]);

  // ── 2. 기재 금지 (2026 기재요령 · 작성 시 유의사항) ──────────
  var banned = L_([
    '[2. 기재 금지 사항 — 2026 기재요령 「학교생활기록부 작성 시 유의사항」]',
    '기록에 아래 내용이 있더라도 결과물에 쓰지 않음. 활동 자체가 의미 있으면 금지 요소만 빼고 활동 내용으로 서술함.',
    '- 교내·외 대회 참여 사실과 수상 실적, 대회명',
    '- 공인어학시험 성적, 자격증 명칭과 취득 사실, 점수·등급·석차 같은 성적 수치',
    '- 논문(소논문)·학회 발표·학회지 투고, 도서 출간, 특허 등 지식재산권 출원·등록',
    '- 어학연수, 해외 봉사 등 해외 활동',
    '- 부모·친인척의 직업, 직장, 직위 등 사회·경제적 지위를 암시하는 내용',
    '- 장학생·장학금 관련 내용',
    '- 구체적인 특정 대학명, 기관명(단체·조직 포함), 상호명(기업·브랜드·온라인 플랫폼), 강사명. 단, 도서명·저자명에 들어 있는 이름과 교육부·교육청 등 교육관련기관명은 쓸 수 있음',
    '- 학원 등 사교육, 학교 교육계획에 없는 교외 활동, 온라인 공개강좌 이수, 방과후학교 활동',
    '- 학생 이름, 다른 학생의 실명',
    ''
  ]);

  // ── 3. 문체 ────────────────────────────────────────────
  var style = L_([
    '[3. 문체]',
    '- 교사 관찰자 시점의 명사형 개조식 종결(~함, ~임, ~음 계열). 한 문단으로 이어 쓰고 줄바꿈·제목·따옴표·설명 없이 본문만 출력함.',
    '- "학생은", "해당 학생은", "이 학생은"으로 시작하지 않음.',
    '- 한 문장에는 한 가지 사실이나 판단만 담음. 문장이 3줄 이상 길어지지 않게 함.',
    '- 서술어를 다양하게 씀(설명함, 제시함, 분석함, 비교함, 수정함, 정리함, 제안함, 조율함, 적용함, 연결함 등). 같은 종결어를 3번 연속 쓰지 않음.',
    '- 순수 한글 위주로 쓰되, 교과 용어로 꼭 필요한 영문 약어는 쓸 수 있음.',
    '- 다른 학생과 비교하지 않음. 미래를 예측하지 않음("~할 것으로 기대됨" 금지). 추측하지 않음("~로 보임", "~것으로 생각됨", "~듯함", "~것이라 할 수 있음" 금지). 과장하지 않음("최고", "압도적", "완벽한" 금지).',
    '- 상투어 금지: "돋보임", "인상적임", "판단됨", "엿볼 수 있음", "귀감이 됨", "매사에", "언제나", "항상", "어떠한", "무한한 잠재력", "뜨거운 열정", "훌륭한 인재", "크게 성장할", "어떤 분야에서든". "꾸준" 계열은 전체에서 1회까지만 쓰고, 필요하면 "지속적으로", "일관되게", "변함없이", "한결같이"로 바꿔 씀.',
    '- 역량 이름을 문장에 직접 나열하지 않음. "지식정보처리역량이 발현됨", "공동체역량이 돋보임"처럼 역량 이름으로 칭찬하는 문장은 근거 없는 자기평가로 읽힘. 행동을 보여 주면 평가자가 역량을 읽어 냄. 역량 이름은 전체에서 최대 1회, 바로 앞에 근거 행동이 있을 때만 씀.',
    '- "적극적", "성실한", "탁월한", "우수한", "뛰어난", "깊은", "긍정적" 같은 추상 형용사는 단독으로 쓰지 않고, 같은 문장 안에 근거 행동을 함께 씀. (× "성실한 태도를 지님" → ○ "매주 분리수거장을 스스로 정리하는 성실한 태도를 지님")',
    '- 같은 형용사·부사는 전체에서 2회까지만 씀.',
    '- "매우", "정말", "크게", "훌륭하게", "진지하게", "독창적인", "심도 있게" 같은 강조·과장 표현을 쓰지 않음. 문장을 "또한,"이나 "이처럼"으로 시작하지 않음.',
    ''
  ]);

  // ── 4. 개별화 ──────────────────────────────────────────
  var individual = L_([
    '[4. 개별화 — 같은 학년 수백 명 중 이 학생임이 드러나야 함]',
    '- 기록 속 고유 정보(단원, 주제, 작품, 개념, 역할, 질문, 결과물, 시기 등)를 2개 이상 기록의 단어 그대로 살려 씀. "학습 활동", "다양한 활동" 같은 일반어로 바꾸지 않음. (× "학습 활동에 참여함" → ○ "주번 활동 중 분리수거장 정리를 맡음")',
    '- 학생이 실제로 한 선택·질문·수정·판단 가운데 하나를 중심 장면으로 삼음.',
    '- 같은 수업이나 같은 행사에 참여한 다른 학생에게 붙여도 말이 되는 문장(예: "수업에 성실히 참여함")은 쓰지 않음.',
    '- 성장·변화는 기록에 처음과 이후의 차이, 실수와 수정, 재도전이 있을 때만 1회 서술함. 기록에 없으면 억지로 만들지 않음. "1학기 초에는 ~했으나" 같은 정형 문구를 습관처럼 쓰지 않음.',
    ''
  ]);

  // ── 5. 평가 관점 (학생부종합전형 공통 평가요소) ──────────────
  var evalCommon = '[5. 대입 평가 관점 — 학생부종합전형 공통 평가요소(학업역량·진로역량·공동체역량)]\n'
    + '평가자는 역량 이름이 아니라 아래 근거가 문장에 있는지를 봄. 기록에 있는 근거만 살려 씀.\n';
  var evalAcademic = '- 학업역량: 학업성취도(성취기준에 비추어 무엇을 이해하고 할 수 있게 되었는지), 학업태도(스스로 묻고 찾고 고치는 학습 행동), 탐구력(질문 → 근거 탐색 → 결론으로 이어지는 과정), 주도성(스스로 계획하고 실행한 경험), 실천(배운 것을 행동으로 옮긴 사례)\n';
  var evalCareer = '- 진로역량: 계열 관련 교과 이수 노력과 성취, 진로 탐색 활동과 경험(관심이 구체적인 탐색 행동과 계획으로 이어진 과정)\n';
  var evalCommunity = '- 공동체역량: 협업과 소통능력, 나눔과 배려, 성실성과 규칙준수, 리더십(직책이 아니라 회의·조율·실행에서 보인 행동)\n';

  // ── 6. 잘못된 예시 ──────────────────────────────────────
  var badExamples = L_([
    '[잘못된 예시 — 이렇게 쓰지 말 것]',
    '× "학생은 수업에 열심히 참여함" → 주어 사용, 누구에게나 해당되는 문장',
    '× "지식정보처리역량과 창의적사고역량이 돋보임" → 역량 이름 나열, 상투어',
    '× "관련 도서를 찾아 읽으며 탐구를 심화함"(기록에 독서 없음) → 지어내기',
    '× "교내 토론대회에서 우수상을 받을 만큼 논리력이 뛰어남" → 대회·수상 기재 금지',
    '× "○○대학교 교수님의 특강을 듣고" → 특정 대학명·강사 기재 금지',
    '× "다른 학생들보다 발표력이 뛰어남" → 비교 금지',
    '× "평소 의학에 관심이 많아 보이며" → 근거 없는 추측',
    '× "매사에 꾸준하고 긍정적인 태도로 임함" → 금지어, 근거 없는 추상 형용사',
    '× "앞으로 훌륭한 인재로 성장할 것으로 기대됨" → 미래 예측, 상투어',
    ''
  ]);

  // ── 7. 최종 점검 ────────────────────────────────────────
  var finalCheck = L_([
    '',
    '[출력 전 최종 점검]',
    '[ ] 기록에 없는 고유명사·수치·수상, 기록과 어긋나는 사건, 단정적인 성과 표현이 없는가?',
    '[ ] 기재 금지 사항(대회·수상, 특정 대학·기관·상호·강사명, 부모 직업, 사교육 등)이 없는가?',
    '[ ] 기록의 고유 단어가 2개 이상 그대로 들어갔는가?',
    '[ ] 역량 이름 나열, "돋보임"류 상투어, 비교·추측·미래 예측이 없는가?',
    '[ ] 같은 종결어 3연속, 같은 형용사 3회 이상 반복이 없는가?',
    '[ ] 분량이 ' + MN + '~' + MX + '바이트(공백 포함 약 ' + CMN + '~' + CMX + '자)인가?',
    '',
    '[📏 최종 분량 지시 — 위의 모든 지시보다 우선]',
    '결과물은 반드시 ' + MN + '~' + MX + '바이트(공백 포함 한글 약 ' + CMN + '~' + CMX + '자, 약 ' + SENT + '문장)로 작성할 것. 예시의 길이는 따라 하지 말 것.'
  ]);

  var head, principles, evalBlock, example, inputLabel;

  if (cat === 'behavior') {
    text = text.replace('[행동특성]', '').trim();
    head = L_([
      '당신은 대한민국 고등학교에서 20년 이상 근무한 담임교사이며, 학교생활기록부 「행동특성 및 종합의견」 작성 전문가임.',
      '아래 담임교사의 관찰 기록을 바탕으로 행동특성 및 종합의견을 작성함.',
      ''
    ]);
    principles = L_([
      '[행동특성 및 종합의견 기재 원칙 — 2026 기재요령]',
      '- 학생의 행동특성과 학교생활 전반을 담임교사가 관찰한 내용으로, 학생을 총체적으로 이해할 수 있는 종합의견을 문장으로 씀. 학생의 성장을 지원하는 관점에서 씀.',
      '- 2026학년도부터 최대 300자(900바이트)임. 따라서 핵심 특성 1~2개를 고르고, 특성마다 이를 보여 주는 구체적 장면을 하나씩 붙임. 장점을 나열하지 않음.',
      '- 구성: 핵심 특성 1과 근거 장면 → 핵심 특성 2와 근거 장면 → 학교생활 전반에서 드러나는 태도를 종합하는 한 문장.',
      '- 이 항목은 담임교사가 쓰는 일종의 추천서임. 핵심 특성은 기록에 근거가 있는 것 가운데 고르며, 배려, 나눔, 협력, 타인 존중, 갈등 관리, 규칙 준수, 책임감, 학업 태도 같은 측면을 참고함. 기록이 허락하면 학업 태도와 인성·공동체 측면이 한쪽으로 치우치지 않게 함.',
      '- 교과 세특이나 창체에 이미 적힐 활동을 그대로 반복하지 말고, 담임만 볼 수 있는 일상의 모습(학급 생활, 또래 관계, 맡은 일을 대하는 태도, 변화)을 중심으로 씀.',
      '- 부정적인 내용은 기록에 사실로 적혀 있을 때만 쓰고, 단정적 낙인 없이 구체적 행동으로 서술하며 변화 노력이나 변화 가능성을 함께 씀. 기록에 없는 단점은 만들지 않음.',
      '- 성적이나 진로 희망을 나열하는 항목이 아님.',
      ''
    ]);
    evalBlock = evalCommon + evalCommunity + '- 학업태도: 배우는 과정에서 보이는 자기주도성과 끈기\n\n';
    example = L_([
      '[예시 — 기록과 결과의 관계를 참고할 것. 문장을 베끼지 말 것]',
      '(예시 기록) 학급 환경부. 매주 금요일 분리수거 상태를 스스로 점검하고 정리함. 1학기에는 발표를 피했으나 2학기 학급회의에서 급식 잔반이 많은 이유를 조사해 개선안을 제안함. 수학을 어려워하는 짝에게 점심시간에 풀이 과정을 설명해 줌. 모둠 활동에서 말수가 적은 친구에게 먼저 맡고 싶은 역할을 물어봄. 청소 당번이 결석한 날 그 구역 청소를 대신 맡겠다고 나섬.',
      '(예시 결과) 학급 환경부로서 매주 금요일 분리수거 상태를 스스로 점검하고 정리하며 맡은 일을 끝까지 책임지는 태도를 지님. 1학기에는 발표 기회를 피하는 편이었으나, 2학기 학급회의에서 급식 잔반이 많은 이유를 직접 조사해 개선안을 제안하며 공동체의 문제에 자기 목소리를 내는 모습으로 변화함. 수학을 어려워하는 짝에게 점심시간을 내어 풀이 과정을 설명해 주는 등 주변의 어려움을 살피고 도움을 행동으로 옮김. 모둠 활동에서는 말수가 적은 친구에게 먼저 맡고 싶은 역할을 물어 모두가 참여할 수 있게 하였고, 청소 당번이 결석한 날에는 그 구역 청소를 대신 맡겠다고 나섬. 조용한 성실함을 바탕으로 학급 일에 참여하는 폭을 넓혀 가는 학생임.',
      ''
    ]);
    inputLabel = '[담임교사 관찰 기록]';

  } else if (cat === 'career') {
    head = L_([
      '당신은 대한민국 고등학교에서 15년 이상 근무한 담임교사이며, 입학사정관의 평가 시각을 갖춘 진로활동 특기사항 작성 전문가임.',
      '아래 학생의 진로활동 기록을 바탕으로 창의적 체험활동 진로활동 특기사항을 작성함.',
      ''
    ]);
    principles = L_([
      '[진로활동 기재 원칙 — 2026 기재요령]',
      '- 진로희망분야, 진로검사·진로상담 결과, 관심 분야 및 진로희망과 관련된 활동 등 학생의 진로 특성이 드러나는 사항을 실제적인 활동과 역할 위주로 씀. 이 중 기록에 있는 것만 씀.',
      '- 활동 참여도, 활동 의욕, 태도의 변화가 드러나게 함. 2026학년도부터 최대 500자이므로 활동 나열 대신 핵심 활동 1~2개를 밀도 있게 씀.',
      '- 관심이 구체적인 탐색 행동(조사, 독서, 상담, 체험, 발표)으로 이어지고, 그 과정에서 학생이 무엇을 발견했는지(분야에 대한 이해, 필요한 교과·역량에 대한 인식, 계획의 구체화)를 보여 줌.',
      '- 기록에 있으면 그 분야의 사회적 가치, 윤리의식, 필요한 전문성에 대해 학생이 성찰한 내용을 살림. 기록에 없는 성찰을 만들지 않음.',
      '- 특정 직업명 나열보다 "○○ 분야" 같은 영역 표현을 우선함. 특정 대학명은 금지이며 학과명도 꼭 필요할 때만 씀.',
      '- 진로가 바뀐 기록이 있으면 탐색 과정의 자연스러운 변화로 서술함.',
      ''
    ]);
    evalBlock = evalCommon + evalCareer + evalAcademic + '\n';
    example = L_([
      '[예시 — 기록과 결과의 관계를 참고할 것. 문장을 베끼지 말 것]',
      '(예시 기록) 희망분야 환경공학. 진로검사에서 탐구형이 높게 나옴. 진로 독서로 『침묵의 봄』을 읽고 농약이 생태계에 미친 영향과 이후 농약 사용 규제가 만들어진 과정을 조사해 학급에서 발표함. 발표에서 과학적 근거가 제도로 이어지는 과정을 연도순으로 정리함. 진로 상담에서 화학과 생명과학 중 어느 과목을 더 깊이 공부해야 할지 고민을 나눔. 2학기에 학교 주변 하천 수질을 주제로 진로 탐색 보고서를 씀. 보고서에서 하천 상류와 하류의 물빛과 냄새를 관찰해 비교하고, 직접 측정하지 못한 부분은 한계로 적음. 상담 뒤 3학년 선택과목으로 화학 관련 과목을 신청함.',
      '(예시 결과) 환경공학 분야에 관심을 두고, 진로검사에서 확인한 탐구형 성향을 바탕으로 환경 문제를 과학적으로 분석하는 진로 방향을 탐색함. 진로 독서 활동에서 『침묵의 봄』을 읽은 뒤 농약이 생태계에 미친 영향에 주목하고, 이후 농약 사용 규제가 만들어진 과정을 스스로 조사하여 학급 발표로 공유함. 발표에서는 과학적 근거가 사회적 제도로 이어지기까지의 과정을 연도순으로 정리하여, 과학적 발견이 사회적 규제로 이어지는 흐름을 한눈에 보여 줌. 진로 상담에서 희망 분야를 위해 화학과 생명과학 중 어느 교과를 더 깊이 공부해야 할지 고민을 구체적으로 나누며 자신의 이수 계획을 점검함. 2학기에는 학교 주변 하천 수질을 주제로 진로 탐색 보고서를 작성하며 관심을 생활 주변의 환경 문제로 구체화함. 보고서에서 하천 상류와 하류의 물빛과 냄새를 관찰해 비교하고, 직접 측정하지 못한 부분은 탐구의 한계로 밝혀 둠. 상담 이후 3학년 선택과목으로 화학 관련 과목을 신청하며 고민을 실제 이수 계획으로 옮김. 책에서 출발한 관심을 조사, 발표, 이수 계획, 탐색 보고서로 차례로 연결해 가는 탐색 과정이 뚜렷함.',
      ''
    ]);
    inputLabel = '[학생 활동 기록]';

  } else if (cat === 'autonomous') {
    head = L_([
      '당신은 대한민국 고등학교에서 15년 이상 근무한 담임교사이며, 입학사정관의 평가 시각을 갖춘 자율·자치활동 특기사항 작성 전문가임.',
      '아래 학생의 자율·자치활동 기록을 바탕으로 창의적 체험활동 자율·자치활동 특기사항을 작성함.',
      ''
    ]);
    principles = L_([
      '[자율·자치활동 기재 원칙 — 2026 기재요령]',
      '- 자율·자치활동은 자율활동(주제 탐구, 적응·창의 활동 등)과 자치활동(학급·학생회 등 공동체 자치, 관계 형성·소통 활동)으로 구성됨(3학년은 자율활동).',
      '- 활동실적, 진보의 정도, 행동의 변화 등을 종합하여 학생의 개별적 특성이 드러나게 씀. 활동 결과의 평가보다 활동 과정에서 드러난 개별 행동, 참여도, 협력도를 중심으로 씀.',
      '- 학교·학급 단체 행사는 "참여함"으로 끝내지 말고 그 안에서 이 학생이 맡은 역할과 구체적 행동을 씀. 기록에 개별 행동이 없는 행사는 쓰지 않는 편이 나음.',
      '- 자치활동은 직책 이름보다 회의, 의견 수렴, 규칙 만들기, 갈등 조정 과정에서 보인 행동으로 서술함.',
      '- 공동체 안에서 이 학생만의 기여(의견 조율, 분위기 형성, 소외된 친구 배려 등)가 기록에 있으면 그것을 중심 장면으로 삼음.',
      '- 특강·계기교육은 들은 내용이 아니라, 기록에 있는 이후의 생각·행동 변화와 연결함.',
      ''
    ]);
    evalBlock = evalCommon + evalCommunity + evalAcademic + '\n';
    example = L_([
      '[예시 — 기록과 결과의 관계를 참고할 것. 문장을 베끼지 말 것]',
      '(예시 기록) 2학기 학급 부반장. 학급회의 때 안건을 미리 정리해 칠판에 적고 진행을 도움. 휴대폰 사용 규칙 개정 회의에서 찬성·반대 의견을 근거별로 나눠 정리했고, 수거 시간을 조정하는 수정안으로 합의됨. 체육대회 반 티셔츠 투표 때 후보 디자인을 하루 전에 단체방에 올려 의견을 받음. 체육대회 당일 반 응원 도구를 나눠 주고 거두는 일을 맡음. 학교폭력 예방교육 후 모둠에서 학급 캠페인 문구를 만들고 게시판에 붙임. 회의가 끝나면 결정 사항을 회의록으로 정리해 단체방에 공유함. 캠페인 문구 회의에서 "보고도 못 본 척하지 않기"라는 문구를 제안해 채택됨.',
      '(예시 결과) 2학기 학급 부반장으로서 학급회의 안건을 미리 정리해 칠판에 적어 두고 회의 진행을 도우며 논의가 결론까지 이어지도록 함. 휴대폰 사용 규칙 개정 회의에서 찬성과 반대 의견을 근거별로 나누어 정리하여 쟁점을 학급 전체가 함께 확인하게 하였고, 수거 시간을 조정하는 수정안으로 합의가 이루어지는 데 기여함. 체육대회 반 티셔츠를 정하는 투표에서는 후보 디자인을 하루 전에 미리 공유하고 의견을 받아, 결정 과정을 구성원 모두가 알 수 있도록 운영하였고, 체육대회 당일에는 반 응원 도구를 나눠 주고 거두는 일을 맡아 행사가 끝날 때까지 책임짐. 학교폭력 예방교육 이후 모둠원과 함께 학급 캠페인 문구를 만들어 게시판에 붙이며 교육 내용을 학급 생활 속 실천으로 옮김. 문구를 정하는 회의에서는 "보고도 못 본 척하지 않기"라는 문구를 제안해 학급 캠페인 문구로 채택됨. 회의가 끝난 뒤에는 결정 사항을 회의록으로 정리해 단체방에 공유하여 학급 구성원 누구나 결정 내용을 다시 확인할 수 있게 함. 학급의 결정이 투명한 절차를 거쳐 이루어지도록 회의 전후 과정을 세심하게 챙기는 모습이 학급 운영 전반에서 일관되게 나타남.',
      ''
    ]);
    inputLabel = '[학생 활동 기록]';

  } else if (cat === 'club') {
    head = L_([
      '당신은 대한민국 고등학교에서 15년 이상 근무한 동아리 지도교사이며, 입학사정관의 평가 시각을 갖춘 동아리활동 특기사항 작성 전문가임.',
      '아래 학생의 동아리활동 기록을 바탕으로 창의적 체험활동 동아리활동 특기사항을 작성함.',
      ''
    ]);
    principles = L_([
      '[동아리활동 기재 원칙 — 2026 기재요령]',
      '- 동아리활동은 학술·문화 및 여가 활동과 봉사활동으로 구성됨. 활동실적, 진보의 정도, 행동의 변화 등을 종합하여 학생의 개별적 특성이 드러나게 씀.',
      '- 동아리 안에서 이 학생이 맡은 역할과 핵심 활동 1~2개(탐구, 실험, 토론, 창작, 봉사 등)의 구체적 과정을 깊이 있게 씀. 활동 목록을 나열하지 않음.',
      '- 결과물(발표, 작품, 실험 결과, 정리 자료 등)이 기록에 있으면 주제·방법·결론을 구체적으로 씀. 기록에 없는 결과물은 만들지 않음.',
      '- 협업 과정의 역할 분담, 의견 조율, 문제 해결이 기록에 있으면 구체적 행동으로 씀.',
      '- 선후배 관계나 동아리 운영에서 맡은 역할이 기록에 있으면 함께 씀.',
      '- 교과나 진로와의 연결은 기록에 근거가 있을 때만 씀. 억지로 진로와 연결하지 않음.',
      ''
    ]);
    evalBlock = evalCommon + evalAcademic + evalCommunity + '\n';
    example = L_([
      '[예시 — 기록과 결과의 관계를 참고할 것. 문장을 베끼지 말 것]',
      '(예시 기록) 과학탐구 동아리. 페트병 조각을 물에 담가 두고 미세플라스틱이 생기는지 6주간 관찰하는 실험을 모둠으로 함. 변인 통제 방법을 정할 때 물 온도를 같게 하자고 제안함. 주 1회 현미경 관찰 기록 담당. 관찰 기록표에 날짜, 수온, 관찰된 입자 수를 같은 형식으로 적음. 4주 차에 예상과 다르게 입자가 거의 안 보여서 거름종이 방식으로 바꿔 다시 관찰함. 결과를 그래프로 정리해 동아리 발표회에서 발표함. 발표 전 그래프의 축 이름과 단위를 모둠원과 함께 점검함. 모둠원 3명이 관찰 날짜를 놓치지 않도록 관찰 일정표를 만들어 공유함. 발표회 질의응답에서 실제 하천에서도 같은 결과가 나올지 묻는 질문에 물의 흐름과 햇빛 조건이 달라 그대로 적용하기 어렵다고 답함.',
      '(예시 결과) 과학탐구 동아리에서 페트병 조각을 물에 담가 두고 미세플라스틱이 생기는지 6주간 관찰하는 모둠 실험을 수행함. 변인 통제 방법을 정하는 과정에서 물의 온도를 같게 맞추자고 제안하여 실험 조건을 구체화하였고, 주 1회 현미경 관찰과 기록을 맡아 날짜, 수온, 관찰된 입자 수를 같은 형식의 기록표에 빠짐없이 정리하며 비교 가능한 자료를 모음. 4주 차에 예상과 달리 입자가 거의 관찰되지 않자 원인을 관찰 방법에서 찾고 거름종이로 걸러 관찰하는 방식으로 바꾸어 다시 확인함. 실험 결과를 그래프로 정리하고 발표 전 축 이름과 단위를 모둠원과 함께 점검한 뒤 동아리 발표회에서 발표함. 질의응답에서 실제 하천에서도 같은 결과가 나올지 묻는 질문을 받고, 물의 흐름과 햇빛 조건이 실험과 달라 결과를 그대로 적용하기 어렵다고 답하며 실험의 한계를 스스로 짚음. 모둠원 3명이 관찰 날짜를 놓치지 않도록 관찰 일정표를 만들어 공유하는 등 공동 실험이 끊기지 않게 챙김. 예상과 다른 결과를 실패로 넘기지 않고 방법을 점검해 다시 시도하는 탐구 태도를 실험 과정 전반에서 보여 줌.',
      ''
    ]);
    inputLabel = '[학생 활동 기록]';

  } else {
    // 교과 세특 (subject / default)
    head = L_([
      '당신은 대한민국 고등학교에서 15년 이상 근무한 교과 담당 교사이며, 학교생활기록부 교과학습발달상황 「세부능력 및 특기사항」 작성 전문가임.',
      '아래 학생의 교과 활동 기록을 바탕으로 과목별 세부능력 및 특기사항을 작성함.',
      ''
    ]);
    principles = L_([
      '[교과 세부능력 및 특기사항 기재 원칙 — 2026 기재요령]',
      '- 교사가 수업 및 평가 과정에서 관찰한 내용을 중심으로, 학생참여형 수업과 수업과 연계된 수행평가에서 드러난 모습을 씀.',
      '- 과목별 성취기준에 따른 성취수준의 특성, 학습활동 참여도, 자기주도적 학습에 의한 변화와 성장 정도를 중심으로 구체적이고 종합적으로 씀.',
      '- 구성: 수업 장면(단원·개념·활동) → 학생의 수행 특징(어떤 방법과 근거로 무엇을 했는지) → 성취수준의 특성(그 결과 무엇을 이해하고 할 수 있게 되었는지) → 기록에 있으면 스스로 확장하거나 고친 과정.',
      '- 수업 중 제기한 질문·의문, 개념 연결, 비판적 질문, 실생활 적용, 발표·토론, 수행평가 결과물 가운데 기록에 있는 것을 최소 1개 구체적으로 씀.',
      '- 해당 교과의 개념·단원명·용어를 정확히 씀.',
      '- 수업 외 개인 활동, 수업과 무관한 독서·탐구, 소논문은 쓰지 않음. 기록에 있어도 수업 중 활동과 연결되지 않으면 뺌.',
      '- 진로와의 연결은 기록에 근거가 있을 때만 한 문장 이내로 씀. 억지로 진로와 연결하지 않음.',
      isShort
        ? '- 공통과목은 1·2학기 세특을 합쳐 500자 이내이므로 이 학기분은 짧음. 핵심 수업 장면 1개와 성취수준의 특성 1개를 중심으로 씀.'
        : '- 같은 과목의 여러 학생을 작성할 때 단원·주제·접근 방식이 겹치지 않게 학생별 기록의 차이를 살림.',
      ''
    ]);
    evalBlock = evalCommon + evalAcademic + '- (기록에 근거가 있을 때만) 진로역량: 교과 학습을 관심 분야로 넓혀 간 과정\n\n';
    example = isShort ? L_([
      '[예시 — 기록과 결과의 관계를 참고할 것. 문장을 베끼지 말 것]',
      '(예시 기록) [교과]공통국어1 단원:문학-소설 배움:주인공의 선택을 작품의 시대 상황과 연결해 해석함. 모둠 토의에서 서술자 시점이 바뀌면 독자가 인물에게 느끼는 공감이 어떻게 달라지는지 질문함. 인물의 대사 한 줄을 근거로 들어 인물이 겪는 내적 갈등을 설명함.',
      '(예시 결과) 소설 단원에서 주인공의 선택을 작품의 시대 상황과 연결하여 해석하고, 인물의 행동이 개인의 성격만이 아니라 사회적 조건과 맞물려 있음을 설명함. 모둠 토의에서 서술자의 시점이 바뀌면 독자가 인물에게 느끼는 공감이 어떻게 달라지는지 질문하여 논의의 초점을 서술 방식으로 옮김. 인물의 대사 한 줄을 근거로 들어 인물이 겪는 내적 갈등을 설명하는 등 해석의 근거를 작품 속에서 찾음. 작품을 줄거리가 아닌 서술 방식과 인물의 내면이라는 관점에서 해석하며, 해석마다 작품 속 근거를 제시하는 읽기 능력을 갖춤.',
      ''
    ]) : L_([
      '[예시 — 기록과 결과의 관계를 참고할 것. 문장을 베끼지 말 것]',
      '(예시 기록) [교과]확률과 통계 단원:조건부확률 배움:의료 검사 양성 판정 문제에서 직관으로 생각한 확률과 계산 결과가 다른 이유를 모둠에서 질문함. 표와 나무그림으로 다시 계산해 실제 환자보다 위양성 판정자가 더 많을 수 있음을 설명함. 처음에 분모를 전체 인원으로 잡았다가 모둠원 질문을 받고 조건에 해당하는 인원으로 고침. 수행평가 발표에서 사전확률을 빼고 해석한 뉴스 기사 속 확률 오류 사례에 베이즈 정리를 적용함. 발표 뒤 질의응답에서 정확도가 높은 검사도 양성 판정을 믿기 어려운 경우가 있는지 질문받고, 유병률이 낮은 집단에서 그렇다고 답하며 앞의 계산을 다시 근거로 듦.',
      '(예시 결과) 조건부확률 단원에서 의료 검사의 양성 판정 문제를 다루며 직관으로 예상한 확률과 계산 결과가 다른 이유를 모둠 토의의 질문으로 제기함. 표와 나무그림을 각각 활용해 같은 상황을 두 방식으로 다시 계산하고, 실제 환자보다 위양성 판정을 받은 사람이 더 많을 수 있음을 수치의 흐름으로 설명함. 처음에는 분모를 전체 인원으로 설정하였으나 모둠원의 질문을 계기로 조건에 해당하는 인원으로 바로잡으며, 조건이 주어지면 따져야 할 전체 경우가 달라진다는 조건부확률의 핵심을 짚음. 수행평가 발표에서는 사전확률을 빼고 해석한 뉴스 기사 속 확률 오류 사례에 베이즈 정리를 적용하여, 같은 자료라도 해석 방식에 따라 결론이 달라짐을 근거와 함께 제시함. 발표 뒤 질의응답에서 정확도가 높은 검사도 양성 판정을 믿기 어려운 경우가 있는지 묻는 질문에, 유병률이 낮은 집단일수록 그렇다고 답하며 앞서 계산한 결과를 다시 근거로 들어 설명함. 계산 절차를 따르는 데 그치지 않고 조건이 무엇을 바꾸는지 먼저 따지는 방식으로 문제에 접근하며, 조건부확률의 의미를 정확한 용어로 설명할 수 있는 수준에 도달함.',
      ''
    ]);
    inputLabel = '[학생 활동 기록]';
  }

  return head + basis + lengthRule + principles + banned + style + individual + evalBlock
    + example + badExamples
    + inputLabel + '\n' + text + '\n'
    + finalCheck;
}

/* ── 🆕 v3.2 금지어 검사 (hard: 기재 금지, soft: 과장·상투어) ── */
var HARD_BANS_ = [
  /(?:(?!체육)[가-힣A-Za-z]){0,8}(?<!체육)대회/g, /경시/g, /올림피아드/g, /장려상|최우수상|우수상|금상|은상|입상|수상(함|하여|하고|했|한|을|실적|경력)/g,
  /토익|토플|텝스|TOEIC|TOEFL|TEPS|IELTS|HSK|JLPT/gi,
  /[가-힣]{2,}대학교|[○●◯□△]+\s*대학|서울대|연세대|고려대|카이스트|KAIST|포스텍|POSTECH/g,
  /학원|과외|인터넷\s*강의|인강|K-?MOOC|케이무크|방과후/gi,
  /소논문|논문|학회|특허|출간/g, /어학연수|해외\s*봉사/g, /장학/g
];
var SOFT_BANS_ = [
  /돋보/g, /인상적/g, /매우/g, /훌륭/g, /뛰어나|뛰어난|뛰어남/g, /탁월/g, /독창적/g, /무한한/g, /뜨거운 열정/g, /매사에/g, /언제나/g, /항상/g,
  /어떠한/g, /귀감/g, /엿볼/g, /기대됨|기대된다/g, /것으로 보임/g, /압도적/g, /완벽/g, /진지하게/g, /진솔하게/g, /맹목적/g, /심도 있게/g, /고난도/g
];
function banScan_(t) {
  t = String(t || '');
  var hard = [], soft = [];
  HARD_BANS_.forEach(function(re) { (t.match(re) || []).forEach(function(m) { if (m && hard.indexOf(m) === -1) hard.push(m); }); });
  SOFT_BANS_.forEach(function(re) { (t.match(re) || []).forEach(function(m) { if (m && soft.indexOf(m) === -1) soft.push(m); }); });
  if (/(^|[.!?]\s+)또한,/.test(t)) soft.push('문장 첫머리의 "또한,"');
  if (/(^|[.!?]\s+)이처럼/.test(t)) soft.push('문장 첫머리의 "이처럼"');
  if (/^(이\s*|해당\s*)?학생은/.test(t)) soft.push('"학생은"으로 시작');
  if ((t.match(/적극적/g) || []).length > 1) soft.push('"적극적" 반복');
  return { hard: hard, soft: soft };
}
/* ── 🆕 v3.8 문장 나누기: 종결 부호 뒤에 공백이나 끝이 올 때만 나눔 (따옴표 안 "~요?" 보호) ── */
function splitKeep_(t) {
  t = String(t || '');
  var out = [], buf = '';
  for (var i = 0; i < t.length; i++) {
    buf += t[i];
    if (/[.!?]/.test(t[i]) && (i + 1 >= t.length || /\s/.test(t[i + 1]))) {
      while (i + 1 < t.length && /\s/.test(t[i + 1])) { buf += t[i + 1]; i++; }
      out.push(buf); buf = '';
    }
  }
  if (buf) out.push(buf);
  return out.length ? out : [t];
}

/* ── 🆕 v3.7 거의 같은 문장이 반복되면 뒤의 것을 코드로 삭제 ── */
function dedupeSentences_(t) {
  var parts = splitKeep_(String(t || ''));
  var kept = [];
  parts.forEach(function(p) {
    var dup = kept.some(function(k) { return jaccard_(k, p) >= 0.25; });
    if (!dup) kept.push(p);
  });
  return kept.join('').trim();
}

/* ── 🆕 v3.6 기록 정리: 대학명은 일반화하고 활동은 살림, 대회·수상 등은 문장째 제외 ── */
function sanitizeRecord_(t) {
  t = String(t || '')
    .replace(/[○●◯□△]+\s*대학교?/g, '대학')
    .replace(/[가-힣]{2,}대학교/g, '대학')
    .replace(/서울대|연세대|고려대|카이스트|KAIST|포스텍|POSTECH/g, '대학');
  return removeHardBanned_(t);
}

/* ── 🆕 v3.3 문장 첫머리 접속어·강조 부사를 코드로 정리 ── */
function cleanStarts_(t) {
  return String(t || '')
    .replace(/(^|[.!?]\s+)(또한|이처럼|이와 같이|특히|더불어|아울러)\s*,?\s*/g, '$1')
    .replace(/(매우|심도 있게|눈에 띄게|아낌없이)\s+/g, '')
    .replace(/(주고받|나누|하|진행하|참여하)는 임\./g, '$1는 과정을 거침.')
    .replace(/\s{2,}/g, ' ')
    .trim();
}

/* ── 🆕 v3.2 기재 금지 표현이 남은 문장은 코드로 삭제 (마지막 안전장치) ── */
function removeHardBanned_(t) {
  t = String(t || '').trim();
  if (!banScan_(t).hard.length) return t;
  var parts = splitKeep_(t);
  var kept = parts.filter(function(p) { return !banScan_(p).hard.length; });
  var out = kept.join('').trim();
  return out || t;
}

/* ── 🆕 NEIS 바이트 (한글 3, 영문·숫자·공백 1, 줄바꿈 2) ── */
function neisBytes_(t) {
  t = String(t || '');
  var n = (t.match(/\r?\n/g) || []).length;
  return getByteLength(t.replace(/\r?\n/g, '')) + n * 2;
}

/* ── 🆕 같은 학생의 1학기 공통과목 세특 (생기부 시트에서 가장 최근 저장본) ── */
function getPrevSemesterReport_(studentId, subject1) {
  var sid = String(studentId || '').trim();
  if (!sid || !subject1) return '';
  var sheet = findSheet(SpreadsheetApp.getActiveSpreadsheet(), SHEET_REPORTS);
  if (!sheet || sheet.getLastRow() < 2) return '';
  var d = sheet.getDataRange().getValues(), found = '';
  for (var i = 1; i < d.length; i++) {
    if (String(d[i][0]).trim() !== sid && normalizeId(d[i][0]) !== normalizeId(sid)) continue;
    if (String(d[i][6] || '').replace(/\s+/g, '') !== subject1) continue;
    var c = String(d[i][2] || '').trim();
    if (c) found = c;
  }
  return found;
}

/* ── 🆕 상한 바이트에 맞춰 문장 단위로 자르기 (마지막 안전장치) ── */
function trimToBytes_(t, max) {
  t = String(t || '').trim();
  if (getByteLength(t) <= max) return t;
  var parts = splitKeep_(t);
  var out = '';
  for (var i = 0; i < parts.length; i++) {
    var next = out + parts[i];
    if (getByteLength(next.trim()) > max) break;
    out = next;
  }
  out = out.trim();
  if (!out) { out = t; while (out.length && getByteLength(out) > max) out = out.slice(0, -1); }
  return out;
}

/* ── 프롬프트 내 바이트 기준 일괄 치환 ── */
function applyByteRange_(p, mn, mx) {
  var cMin = Math.round(mn / 3), cMax = Math.round(mx / 3);
  return p
    .replace(/1400~1500바이트/g, mn + '~' + mx + '바이트')
    .replace(/1300~1500바이트/g, mn + '~' + mx + '바이트')
    .replace(/1,300~1,500Byte/g, mn + '~' + mx + 'Byte')
    .replace(/1400바이트/g, mn + '바이트')
    .replace(/1300바이트/g, mn + '바이트')
    .replace(/1500바이트/g, mx + '바이트')
    .replace(/약 470자~500자/g, '약 ' + cMin + '자~' + cMax + '자')
    .replace(/약 430~500자/g, '약 ' + cMin + '~' + cMax + '자')
    .replace(/430~500자/g, cMin + '~' + cMax + '자')
    .replace(/470자~500자/g, cMin + '자~' + cMax + '자')
    .replace(/풍부하고 깊이 있는 서술이 요구됩니다\./g, '분량 상한을 넘기지 말고 핵심 사례 중심으로 압축해 서술하세요.');
}


// ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
// AI 응답 생성 (Flash → OpenAI → Pro 3단계 fallback + 로깅)
// ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
/**
 * ═══════════════════════════════════════════════════════════════
 * ⭐ 사용법
 * ═══════════════════════════════════════════════════════════════
 *
 * Code.gs에 있는 기존 generateAIResponse 함수 전체를 찾아서
 * 이 함수로 통째로 교체하세요.
 *
 * 변경점:
 * 1. 세 번째 파라미터 thinkingBudget 추가 (undefined면 ON, 0이면 OFF)
 * 2. 3개 API 호출 지점에서 조건부로 generationConfig 추가
 * 3. thinkingBudget=0인 경우 로그 purpose에 [NOTHINK] 표시
 * ═══════════════════════════════════════════════════════════════
 */

// ═══════════════════════════════════════════════════════════════
// generateAIResponse v3 - 6방향 A/B 테스트 지원
// 2026.04 업데이트: Flash ON/OFF/조금 + Pro 최소/중간/최고
// ═══════════════════════════════════════════════════════════════
// 기존 generateAIResponse 함수를 이것으로 통째로 교체하세요
// ═══════════════════════════════════════════════════════════════

function generateAIResponse(text, userInfo, options) {
  userInfo = userInfo || {};
 
  // ─────────────────────────────────────────────
  // options 파라미터 처리 (하위 호환성 유지)
  // ─────────────────────────────────────────────
  // A/B 테스트 모드 (options가 주어진 경우) - 제거 예정이나 하위 호환 유지
  var forceModel = null;
  var forceBudget = null;
  if (typeof options === 'number') {
    forceBudget = options;
  } else if (typeof options === 'object' && options !== null) {
    if (options.model) forceModel = options.model;
    if (typeof options.thinkingBudget === 'number') forceBudget = options.thinkingBudget;
  }

// ─────────────────────────────────────────────
  // 카테고리 판별
  // ─────────────────────────────────────────────
  var category = 'default';
  if (text.indexOf('[행동특성]') === 0) category = 'behavior';
  else if (text.indexOf('[진로]') !== -1) category = 'career';
  else if (text.indexOf('[자율]') !== -1) category = 'autonomous';
  else if (text.indexOf('[동아리]') !== -1 || text.indexOf('[창체]') !== -1) category = 'club';
  else if (text.indexOf('[교과]') !== -1 || text.indexOf('[세특]') !== -1) category = 'subject';

  // ─────────────────────────────────────────────
  // 🆕 분량 목표 결정 (v3, 2026 기재요령)
  //  · 공통과목(공통국어·공통영어·공통수학·한국사·통합사회·통합과학·과학탐구실험)
  //    1·2학기 합산 500자(1500B) → 1학기 650~750B,
  //    2학기는 저장된 1학기 세특 바이트를 뺀 남은 분량
  //  · 행동특성 800~900B(300자), 그 외 1300~1500B
  // ─────────────────────────────────────────────
  var rangeNote_ = '';
  var inMarker_ = String(text).match(/\n?\[BYTES:(\d+)-(\d+)\]\s*$/);
  text = String(text).replace(/\n?\[BYTES:\d+-\d+\]\s*$/, '').trim();
  var rng_ = null;
  var subjNorm_ = String(userInfo.subject || '').replace(/\s+/g, '');
  var COMMON_PFX_ = ['공통국어','공통영어','공통수학','한국사','통합사회','통합과학','과학탐구실험'];
  var commonBase_ = '';
  for (var ci_ = 0; ci_ < COMMON_PFX_.length; ci_++) {
    if (subjNorm_.indexOf(COMMON_PFX_[ci_]) === 0) { commonBase_ = COMMON_PFX_[ci_]; break; }
  }
  if (commonBase_ && (category === 'subject' || category === 'default')) {
    if (/2$/.test(subjNorm_)) {
      var prevText_ = getPrevSemesterReport_(userInfo.studentId, subjNorm_.replace(/2$/, '1'));
      if (prevText_) {
        var used_ = neisBytes_(prevText_);
        var room_ = 1500 - used_ - 15;
        if (room_ < 300) {
          var be_ = new Error('1학기 세특(' + subjNorm_.replace(/2$/, '1') + ')이 ' + used_ + '바이트라 2학기에 쓸 수 있는 분량이 '
            + Math.max(0, 1500 - used_) + '바이트뿐입니다. 공통과목은 1·2학기 합산 1500바이트(500자) 이내이므로 1학기 세특을 먼저 줄여 주세요.');
          be_.code = 'BYTE_LIMIT';
          throw be_;
        }
        rng_ = { min: Math.max(200, room_ - 100), max: room_ };
        rangeNote_ = '1학기 ' + used_ + '바이트 사용 → 2학기 ' + rng_.min + '~' + rng_.max + '바이트';
      } else {
        rng_ = { min: 650, max: 750 };
        rangeNote_ = '1학기 세특을 찾지 못해 650~750바이트로 작성 (1학기 분량 확인 필요)';
      }
    } else {
      rng_ = { min: 650, max: 750 };
      rangeNote_ = '공통과목 1학기 650~750바이트';
    }
  } else if (inMarker_) {
    rng_ = { min: Number(inMarker_[1]), max: Number(inMarker_[2]) };
  } else {
    rng_ = defaultByteRange_(category === 'default' ? 'subject' : category);
  }
  var rawRecord_ = text;
  text = sanitizeRecord_(text);
  if (text !== rawRecord_) rangeNote_ += (rangeNote_ ? ' / ' : '') + '기록 중 기재 금지 내용(대회·수상 등)은 제외하고 작성';
  text = text + '\n[BYTES:' + rng_.min + '-' + rng_.max + ']';

  // 🆕 구조화 입력 여부 감지
  var isStructured = (text.indexOf('|f1:') !== -1) || (text.indexOf('|f2:') !== -1);

  // ─────────────────────────────────────────────
  // 프롬프트 생성 (한 번만)
  // ─────────────────────────────────────────────
    var prompt = isStructured
    ? buildStructuredPrompt(text, category)
    : buildPromptForCategory(text, category);

  // ── 중복 방지: 기존 생기부 참조 + 학생별 설계도 ──
  userInfo = userInfo || {};
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var refSubject = category === 'career' ? '진로활동' : category === 'autonomous' ? '자율활동' : category === 'behavior' ? '종합의견' : String(userInfo.subject || '');
  var refsAll = getRefReports_(ss, userInfo.userId, refSubject, userInfo.studentId);
  var refsRecent = refsAll.slice(-10);
  prompt += styleSeed_(userInfo.studentId, category) + buildAvoidBlock_(refsRecent);
  prompt += '\n\n[마지막 확인] 위의 모든 내용을 반영하되, 결과물은 반드시 ' + rng_.min + '~' + rng_.max + '바이트로, [학생 활동 기록]의 핵심어를 바탕으로 과정과 의미를 풀어 쓰되 기록에 없는 고유명사·수치·수상은 만들지 말 것.\n';

  // ─────────────────────────────────────────────
  // 🆕 목표 분량 고정 장치 (v3, 2026.12)
  // [BYTES:min-max] 마커가 있으면 최종 분량 지시를 덧붙이고,
  // 생성 후 실제 바이트를 재서 범위를 벗어나면 고쳐 쓰게 함
  // ─────────────────────────────────────────────
  var tgtMin_ = 0, tgtMax_ = 0;
  var tgtM_ = String(text || '').match(/\[BYTES:(\d+)-(\d+)\]\s*$/);
  if (tgtM_) { tgtMin_ = Number(tgtM_[1]); tgtMax_ = Number(tgtM_[2]); }
  var srcInput_ = String(text || '').replace(/\n?\[BYTES:\d+-\d+\]\s*$/, '').trim();
 
  // ─────────────────────────────────────────────
  // API 키 확인
  // ─────────────────────────────────────────────
  var apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    throw new Error('GEMINI_API_KEY가 설정되지 않았습니다.');
  }
 
  // ─────────────────────────────────────────────
  // 시도할 모델 단계 정의
  // A/B 테스트 모드면 단일 모델만 사용
  // 실전 모드면 3단계 fallback
  // ─────────────────────────────────────────────
  var stages;
  if (forceModel !== null) {
    // A/B 테스트 호환 (단일 모델만)
    stages = [{
      model: forceModel,
      budget: forceBudget,
      label: 'ABTest'
    }];
  } else {
    // ⭐ 실전 fallback 체인
    stages = [
      { model: 'gemini-2.5-flash', budget: 0,   label: '1-Flash25Off' },
      { model: 'gemini-2.5-pro',   budget: 128, label: '2-ProMin' }
    ];
  }
 
  // ─────────────────────────────────────────────
  // 로그 기록 헬퍼
  // ─────────────────────────────────────────────
  function writeLog(stage, inputTokens, outputTokens, thinkingTokens, totalTokens, durationMs, httpCode, success, note) {
    try {
      if (typeof logApiCall === 'function') {
        logApiCall({
          time: new Date(),
          userId: (userInfo && userInfo.userId) || '',
          userName: (userInfo && userInfo.userName) || '',
          role: (userInfo && userInfo.role) || '',
          purpose: category,
          stage: stage.label,
          model: stage.model,
          inputTokens: inputTokens || 0,
          outputTokens: outputTokens || 0,
          thinkingTokens: thinkingTokens || 0,
          totalTokens: totalTokens || 0,
          durationMs: durationMs || 0,
          httpCode: httpCode || 0,
          success: success,
          note: note || ''
        });
      }
    } catch(e) {}
  }
 
  // ─────────────────────────────────────────────
  // 단일 모델 호출 함수
  // ─────────────────────────────────────────────
  function callGemini(stage, customPrompt) {
    var url = 'https://generativelanguage.googleapis.com/v1beta/models/' + stage.model + ':generateContent?key=' + apiKey;
 
    var generationConfig = {
      temperature: 0.8,
      topP: 0.95,
      topK: 40,
      maxOutputTokens: 8192
    };
 
    if (stage.budget !== null && stage.budget !== undefined) {
      generationConfig.thinkingConfig = { thinkingBudget: stage.budget };
    }
 
    var payload = {
      contents: [{ role: 'user', parts: [{ text: customPrompt || prompt }] }],
      generationConfig: generationConfig
    };
 
    var fetchOpts = {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    };
 
    var startTime = Date.now();
    var response, responseCode, responseText;
 
    try {
      response = UrlFetchApp.fetch(url, fetchOpts);
      responseCode = response.getResponseCode();
      responseText = response.getContentText();
    } catch (e) {
      var elapsed = Date.now() - startTime;
      writeLog(stage, 0, 0, 0, 0, elapsed, 0, false, 'FETCH_ERROR: ' + e.message);
      return { ok: false, error: e.message };
    }
 
    var elapsedMs = Date.now() - startTime;
 
    if (responseCode !== 200) {
      writeLog(stage, 0, 0, 0, 0, elapsedMs, responseCode, false, 'HTTP_' + responseCode);
      return { ok: false, error: 'HTTP ' + responseCode };
    }
 
    var data;
    try {
      data = JSON.parse(responseText);
    } catch (e) {
      writeLog(stage, 0, 0, 0, 0, elapsedMs, responseCode, false, 'PARSE_ERROR');
      return { ok: false, error: 'JSON 파싱 실패' };
    }
 
    if (!data.candidates || !data.candidates[0]) {
      var reason = data.promptFeedback ? JSON.stringify(data.promptFeedback) : 'EMPTY';
      writeLog(stage, 0, 0, 0, 0, elapsedMs, responseCode, false, 'NO_CANDIDATES: ' + reason);
      return { ok: false, error: 'NO_CANDIDATES' };
    }
 
    var candidate = data.candidates[0];
    var wasTruncated = candidate.finishReason === 'MAX_TOKENS';
 
    if (candidate.finishReason === 'SAFETY') {
      writeLog(stage, 0, 0, 0, 0, elapsedMs, responseCode, false, 'SAFETY');
      return { ok: false, error: 'SAFETY 필터' };
    }
 
    if (!candidate.content || !candidate.content.parts || !candidate.content.parts[0]) {
      writeLog(stage, 0, 0, 0, 0, elapsedMs, responseCode, false, 'NO_CONTENT');
      return { ok: false, error: 'NO_CONTENT' };
    }
 
    var resultText = candidate.content.parts[0].text;
 
    var usage = data.usageMetadata || {};
    var inputTokens = usage.promptTokenCount || 0;
    var outputTokens = usage.candidatesTokenCount || 0;
    var thinkingTokens = usage.thoughtsTokenCount || 0;
    var totalTokens = usage.totalTokenCount || (inputTokens + outputTokens + thinkingTokens);
 
    var bytes = 0;
    try { bytes = Utilities.newBlob(resultText).getBytes().length; } catch(e) {}
 
    // 결과 최소 검증 (너무 짧으면 실패 간주, fallback 유도)
    if (bytes < 300) {
      writeLog(stage, inputTokens, outputTokens, thinkingTokens, totalTokens, elapsedMs, responseCode, false, 'TOO_SHORT ' + bytes + 'B');
      return { ok: false, error: 'TOO_SHORT' };
    }
 
    var note = (wasTruncated ? 'TRUNCATED ' : 'OK ') + bytes + 'B';
    writeLog(stage, inputTokens, outputTokens, thinkingTokens, totalTokens, elapsedMs, responseCode, true, note);
 
    return { ok: true, text: resultText };
  }
 
  // ─────────────────────────────────────────────
  // 🆕 분량 맞추기: 범위를 벗어나면 최대 2회 고쳐 쓰기 → 그래도 넘치면 문장 단위로 자르기
  // ─────────────────────────────────────────────
  function fitLength_(txt, cycleNo) {
    if (!tgtMax_) return txt;
    txt = String(txt).replace(/\s*\r?\n+\s*/g, ' ').trim();
    var best = txt, bestB = getByteLength(txt);
    var mid = Math.round((tgtMin_ + tgtMax_) / 2);
    function dist(b) { return b < tgtMin_ ? tgtMin_ - b : (b > tgtMax_ ? b - tgtMax_ : 0); }
    for (var a = 1; a <= 3 && dist(bestB) > 0; a++) {
      var over = bestB > tgtMax_;
      var curChars = best.length;
      var goalChars = Math.round(curChars * mid / bestB);
      var fixPrompt = '[분량 조정 작업]\n'
        + '아래 [초안]은 학교생활기록부 ' + ({ behavior: '행동특성 및 종합의견', career: '진로활동 특기사항', autonomous: '자율·자치활동 특기사항', club: '동아리활동 특기사항' }[category] || '교과 세부능력 및 특기사항') + ' 문장임. 현재 ' + bestB + '바이트(공백 포함 약 ' + curChars + '자)로 목표 범위를 '
        + (over ? '초과' : '미달') + '함.\n'
        + '목표: ' + tgtMin_ + '~' + tgtMax_ + '바이트 → 공백 포함 약 ' + goalChars + '자로 맞출 것 (약 '
        + Math.abs(curChars - goalChars) + '자 ' + (over ? '줄이기' : '늘리기') + ').\n'
        + (over ? '' : '부족한 분량만큼 약 ' + Math.max(1, Math.round(Math.abs(curChars - goalChars) / 60)) + '개의 문장을 새로 추가하거나 기존 문장을 길게 풀어 씀. 출력 전에 글자 수가 목표에 도달했는지 직접 세어 확인할 것.\n')
        + (over
          ? '방법: 핵심 활동과 구체적 근거는 살리고, 덜 중요한 문장·중복 수식어·일반적 평가 문장을 덜어낼 것.\n'
          : '방법: 기록의 핵심어마다 그 활동이 자연스럽게 거쳤을 과정, 드러난 사고·태도, 관련 교과 개념과 교육적 의미를 1~2문장씩 덧붙여 늘릴 것. 기록에 없는 고유명사(도서명·작품명 등), 수치·횟수·날짜, 수상·대회, 다른 사람의 실명, 기록과 어긋나는 사건은 만들지 말고, 성과는 단정하지 말고 과정으로 쓸 것.\n')
        + '대회·수상, 특정 대학·기관·상호·강사명, 사교육 같은 기재 금지 내용과 "매우", "뛰어난", "훌륭하게", "돋보임" 같은 과장·상투 표현은 쓰지 말고, 문장을 "또한,"으로 시작하지 말 것.\n'
        + '문체(~함, ~보임 등 개조식 종결)와 기존 작성 규칙을 그대로 유지하고, 제목·설명·따옴표 없이 본문만 한 문단으로 출력할 것.\n\n'
        + '[학생 활동 기록]\n' + srcInput_ + '\n\n[초안]\n' + best;
      var r = callRetry_({ model: 'gemini-2.5-flash', budget: 512, label: 'C' + cycleNo + '-Fit' + a }, fixPrompt);
      if (r.ok) {
        var t2 = String(r.text).trim(), b2 = getByteLength(t2);
        trace_.push('분량맞춤' + a + ': ' + bestB + '→' + b2 + 'B');
        if (b2 > tgtMax_) { t2 = trimToBytes_(t2, tgtMax_); b2 = getByteLength(t2); trace_.push('  → 넘친 분량을 문장 단위로 잘라 ' + b2 + 'B'); }
        if (dist(b2) < dist(bestB)) { best = t2; bestB = b2; }
      } else { trace_.push('분량맞춤' + a + ' 실패(' + r.error + ')'); }
    }
    if (bestB > tgtMax_) best = trimToBytes_(best, tgtMax_);
    return best;
  }

  // ─────────────────────────────────────────────
  // 🆕 v3.4 다듬기 단계 호출: 동시 사용으로 한도에 걸리면 기다렸다가 재시도
  // ─────────────────────────────────────────────
  var trace_ = [];
  var removed_ = [];
  var floor_ = Math.round(rng_.min * 0.8);
  function callRetry_(stage, p) {
    var waits = [3000, 7000, 12000];
    for (var w = 0; w <= waits.length; w++) {
      var r = callGemini(stage, p);
      if (r.ok || !/HTTP (429|500|503)/.test(String(r.error || ''))) return r;
      if (w < waits.length) Utilities.sleep(waits[w]);
    }
    return r;
  }

  // ─────────────────────────────────────────────
  // 🆕 v3.2 사실 검증: 기록에 없는 사실·과장·금지사항을 지우거나 고침
  // ─────────────────────────────────────────────
  var catLabel_ = { behavior: '행동특성 및 종합의견', career: '진로활동 특기사항', autonomous: '자율·자치활동 특기사항', club: '동아리활동 특기사항' }[category] || '교과 세부능력 및 특기사항';
  function factCheck_(draft, cycleNo, light) {
    var fp = '[사실 검증 편집]\n'
      + '당신은 학교생활기록부 점검을 맡은 교사임. 아래 [학생 활동 기록]과 [초안](' + catLabel_ + ')을 문장 단위로 대조하여 고친 최종본만 출력함.\n\n'
      + '[가장 중요한 원칙] 문제 표현을 지우지 말고, 같은 자리에서 기록의 사실이나 절제된 해석으로 바꿔 씀. 문장 수와 분량(현재 ' + getByteLength(draft) + '바이트)을 거의 그대로 유지함. 예: "갈등을 원만하게 조율하며 협력적인 분위기를 이끌어냄" → "각자 맡을 부분을 다시 나누자는 의견을 내며 과제 수행 방식을 정리함". 문장 전체를 지우는 것은 그 문장이 처음부터 끝까지 기록에 없는 사건일 때만 허용함.\n\n'
      + '이 초안은 교사의 짧은 기록을 풍부하게 풀어 쓴 것이므로, 과정·태도·역량에 대한 해석과 교과 개념 설명은 그대로 둠. 아래 항목만 바꿔 씀.\n\n'
      + '바꿔 써야 할 표현:\n'
      + '- 기록에 없는 고유명사 (도서명, 작품명, 실험명, 프로그램명, 기관명, 다른 사람의 실명)\n'
      + '- 기록에 없는 수치·횟수·날짜·점수·등급\n'
      + '- 기록 내용과 어긋나는 사건 (예: 기록에는 "제안함"인데 "주도하여 결정함")\n'
      + '- 검증할 수 없는 성과 단정 (예: "성공적인 발간에 기여함", "학급 전체의 문제를 해결함", "갈등을 원만하게 해결함") → 과정 서술로 바꿈\n'
      + '- 과장 표현 (매우, 훌륭하게, 뛰어난, 탁월한, 독창적인, 심도 있게, 진지하게, 고난도 등)\n'
      + '- 학교생활기록부 기재 금지 사항: 대회 참여·수상, 공인어학 성적, 특정 대학·기관·상호·강사명, 사교육, 논문·특허, 해외 활동, 장학금, 부모의 직업\n\n'
      + '결과물은 ' + rng_.min + '~' + rng_.max + '바이트 사이여야 함.\n'
      + '명사형 개조식 종결(~함, ~임, ~음)을 유지하고, 문장을 "또한,"이나 "이처럼"으로 시작하지 않음.\n\n'
      + '[출력 형식 — 반드시 지킬 것]\n'
      + '[근거 없음] 다음 줄부터 바꾼 표현을 "원래 표현 → 바꾼 표현" 형식으로 한 줄에 하나씩 적음 (없으면 "없음")\n'
      + '[최종본] 다음 줄에 고친 최종 본문만 한 문단으로 적음\n\n'
      + '[학생 활동 기록]\n' + srcInput_ + '\n\n[초안]\n' + draft;
    var r = callRetry_({ model: 'gemini-2.5-flash', budget: 2048, label: 'C' + cycleNo + (light ? '-FactCheck2' : '-FactCheck') }, fp);
    if (!r.ok) { trace_.push('사실검증 실패(' + r.error + ')'); return draft; }
    var raw = String(r.text);
    var k = raw.lastIndexOf('[최종본]');
    if (k === -1) { trace_.push('사실검증 형식오류'); return draft; }
    var lst = raw.slice(0, k).replace(/\[근거 없음\]/, '').trim();
    trace_.push('사실검증 OK: ' + (lst ? lst.replace(/\s*\r?\n+\s*/g, ' / ').slice(0, 300) : '없음'));
    if (lst && lst !== '없음') lst.split(/\r?\n/).forEach(function(x) { x = x.replace(/^[-•*\s]+/, '').trim(); if (x && x !== '없음' && removed_.length < 12) removed_.push(x.slice(0, 80)); });
    var t = raw.slice(k + 5).replace(/\s*\r?\n+\s*/g, ' ').trim();
    return getByteLength(t) >= 200 ? t : draft;
  }

  // ─────────────────────────────────────────────
  // 🆕 v3.2 금지어 교정: 코드로 찾아낸 표현을 AI에게 고치게 함 (최대 2회)
  // ─────────────────────────────────────────────
  function banFix_(draft, cycleNo) {
    var cur = draft;
    for (var a = 1; a <= 2; a++) {
      var f = banScan_(cur);
      if (!f.hard.length && !f.soft.length) return cur;
      var bp = '[표현 교정]\n아래 [초안](' + catLabel_ + ')에서 다음 문제만 고치고 나머지 내용과 문체는 그대로 둔 최종본만 출력함.\n';
      if (f.hard.length) bp += '- 학교생활기록부 기재 금지 사항이므로 해당 내용이 들어간 표현이나 문장을 완전히 삭제할 것: ' + f.hard.join(', ') + '\n';
      if (f.soft.length) bp += '- 과장·상투 표현이므로 기록에 근거한 구체적 표현으로 바꾸거나 삭제할 것: ' + f.soft.join(', ') + '\n';
      bp += '- 분량은 ' + rng_.min + '~' + rng_.max + '바이트를 유지하되, 기록에 없는 사실을 새로 만들지 말 것.\n'
        + '- 제목·설명·따옴표 없이 본문만 한 문단으로 출력.\n\n'
        + '[학생 활동 기록]\n' + srcInput_ + '\n\n[초안]\n' + cur;
      var r = callRetry_({ model: 'gemini-2.5-flash', budget: 0, label: 'C' + cycleNo + '-BanFix' + a }, bp);
      trace_.push('금지어교정' + a + (r.ok ? ' OK' : ' 실패(' + r.error + ')') + ': ' + f.hard.concat(f.soft).join(','));
      if (!r.ok) break;
      var t = String(r.text).replace(/\s*\r?\n+\s*/g, ' ').trim();
      if (getByteLength(t) < 200) break;
      cur = t;
    }
    return cur;
  }

  // 사실 검증 → 금지어 교정 → 분량 맞추기 → 코드 최종 안전장치
  function polish_(txt, cycleNo) {
    var t = String(txt).replace(/\s*\r?\n+\s*/g, ' ').trim();
    trace_.push('초안 ' + getByteLength(t) + 'B');
    t = banFix_(t, cycleNo);
    t = fitLength_(t, cycleNo);
    t = factCheck_(t, cycleNo, false);
    t = dedupeSentences_(t);
    if (getByteLength(t) < rng_.min) t = dedupeSentences_(fitLength_(t, cycleNo));
    if (getByteLength(t) < rng_.min) {
      rangeNote_ += (rangeNote_ ? ' / ' : '') + '기록 분량에 맞춰 ' + getByteLength(t) + '바이트로 작성 (목표 ' + rng_.min + '~' + rng_.max + '바이트, 핵심어를 더 넣으면 더 길게 작성됨)';
    }
    t = cleanStarts_(t);
    t = removeHardBanned_(t);
    if (getByteLength(t) > rng_.max) t = trimToBytes_(t, rng_.max);
    var left_ = banScan_(t);
    trace_.push('최종 ' + getByteLength(t) + 'B' + (left_.soft.length ? ' / 남은 표현: ' + left_.soft.join(',') : ''));
    return t;
  }

  // ─────────────────────────────────────────────
// ─────────────────────────────────────────────
  // Fallback 체인 실행
  // 1사이클: Flash → 5초 → Flash → 7초 → Flash → 5초 → Pro Min
  // 실패 시 2사이클 동일하게 반복
  // ─────────────────────────────────────────────
  var lastError = null;
  var MAX_CYCLES = 2;
  
  // 한 사이클 내부 시도 정의: [stage, 다음 시도까지 대기시간(ms)]
  var cyclePattern = [
    { stage: { model: 'gemini-2.5-flash', budget: 1024, label: 'Flash-1' }, delayAfter: 5000 },
    { stage: { model: 'gemini-2.5-flash', budget: 1024, label: 'Flash-2' }, delayAfter: 7000 },
    { stage: { model: 'gemini-2.5-flash', budget: 1024, label: 'Flash-3' }, delayAfter: 5000 },
    { stage: { model: 'gemini-2.5-pro',   budget: 128, label: 'ProMin'  }, delayAfter: 0    }
  ];
  
  for (var cycle = 1; cycle <= MAX_CYCLES; cycle++) {
    for (var p = 0; p < cyclePattern.length; p++) {
      var step = cyclePattern[p];
      // 라벨에 사이클 번호 표시
      var stageWithCycle = {
        model: step.stage.model,
        budget: step.stage.budget,
        label: 'C' + cycle + '-' + step.stage.label
      };
      
            var result = callGemini(stageWithCycle);
      
      if (result.ok) {
        var sim = checkSimilarity_(result.text, refsAll), retried = false;
        if (sim.max >= 0.35 && refsAll.length) {
          prompt += '\n\n[⚠️ 재작성 지시] 방금 작성한 초안이 다른 학생 기록과 ' + Math.round(sim.max * 100) + '% 유사함. '
            + '특히 아래 문장들은 기존 기록과 거의 같으므로 내용은 유지하되 구조·어휘·순서를 완전히 바꿔서 다시 작성할 것:\n'
            + sim.overlaps.map(function(s, i) { return (i + 1) + ') ' + s; }).join('\n') + '\n';
          var again = callGemini({ model: 'gemini-2.5-flash', budget: 0, label: 'C' + cycle + '-Rewrite' });
          if (again.ok) {
            var sim2 = checkSimilarity_(again.text, refsAll);
            if (sim2.max < sim.max) { result = again; sim = sim2; }
          }
          retried = true;
        }
        var fitted = polish_(String(result.text).trim(), cycle);
        return { text: fitted, similarity: { max: sim.max, with: sim.with, retried: retried, refCount: refsAll.length }, byteRange: { min: rng_.min, max: rng_.max, note: rangeNote_ }, trace: trace_ };
      }
      
      lastError = result.error;
      
      // SAFETY나 PARSE_ERROR면 재시도 무의미 → 즉시 다음 단계로
      if (result.error === 'SAFETY 필터' || result.error === 'PARSE_ERROR') {
        // 그래도 다음 시도는 진행
      }
      
      // 마지막 시도가 아니면 지정된 시간만큼 대기
      var isLastStepOfCycle = (p === cyclePattern.length - 1);
      var isLastCycle = (cycle === MAX_CYCLES);
      
      if (!(isLastStepOfCycle && isLastCycle) && step.delayAfter > 0) {
        Utilities.sleep(step.delayAfter);
      }
    }
    // 한 사이클 완전 실패 → 다음 사이클로 (대기 없이 바로)
  }
  
  // 모든 사이클 실패
  throw new Error('모든 AI 모델 호출 실패. 마지막 오류: ' + (lastError || '알 수 없음'));
}
function normalizeId(id) { if (!id) return ''; return String(id).replace(/\D/g, '').trim(); }

function isStudentInClass(studentId, targetGrade, targetClass) {
  var s = normalizeId(studentId), tg = normalizeId(targetGrade), tc = normalizeId(targetClass);
  if (!s || !tg || !tc) return false;
  return s.startsWith(tg + tc);
}

function loginUser(ss, payload) {
  var isTeacherRole = (payload.role === 'teacher' || payload.role === 'career' || payload.role === 'admin' || payload.role === 'captain');
  var sheet = findSheet(ss, isTeacherRole ? SHEET_TEACHERS : SHEET_USERS);
  if (!sheet) return { success: false, message: '시트를 찾을 수 없습니다.' };
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === String(payload.studentId).trim() && String(data[i][3]).trim() === String(payload.role).trim()) {
      if (String(data[i][2]) === String(payload.password)) {
        var authToken = generateAuthToken(payload.studentId);
        logTeacherAccess(ss, payload.studentId);
        return { success: true, authToken: authToken, name: data[i][1], role: data[i][3], grade: data[i][4] || '', classNum: data[i][5] || '',
          homeroomClass: (data[i][4] && data[i][5]) ? String(data[i][4]) + String(data[i][5]) : '', assignments: data[i][6] || '', club: data[i][7] || '' };
      } else return { success: false, message: '비밀번호가 일치하지 않습니다.' };
    }
  }
  return { success: false, message: '등록되지 않은 사용자입니다.' };
}

function registerStudent(ss, payload) {
  var sheet = findSheet(ss, SHEET_USERS);
  if (!sheet) return { success: false, message: '회원명단 시트 없음' };
  var data = sheet.getDataRange().getValues(), sid = String(payload.studentId).trim();
  
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === sid) {
      var existingPw = String(data[i][2] || '').trim();
      
      // 이미 비밀번호가 있으면 진짜 가입된 계정 → 거부
      if (existingPw) {
        return { success: false, message: '이미 등록된 학번입니다.' };
      }
      
      // 비밀번호가 비어있으면 선생님이 미리 추가한 행 → 업데이트
      var existingClub = String(data[i][7] || '').trim();
      sheet.getRange(i + 1, 1, 1, 8).setValues([[
        sid,
        payload.name,
        payload.password,
        payload.role || 'student',
        sid.length >= 1 ? sid.substring(0, 1) : '',
        sid.length >= 2 ? String(parseInt(sid.substring(1, 2))) : '',
        '',
        existingClub  // 동아리 정보는 보존
      ]]);
      return { success: true };
    }
  }
  
  // 행이 아예 없으면 신규 추가
  var grade = sid.length >= 1 ? sid.substring(0, 1) : '';
  var classNum = sid.length >= 2 ? String(parseInt(sid.substring(1, 2))) : '';
  sheet.appendRow([sid, payload.name, payload.password, payload.role || 'student', grade, classNum]);
  return { success: true };
}

function registerTeacher(ss, payload) {
  var sheet = findSheet(ss, SHEET_TEACHERS);
  if (!sheet) return { success: false, message: '교사명단 시트 없음' };
  var data = sheet.getDataRange().getValues();
  var newId = String(payload.teacherId).trim();
  
  // 아이디 중복 체크 (역할 무관, 어떤 사람이든 같은 아이디 사용 차단)
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === newId) {
      return { success: false, message: '이미 등록된 아이디입니다. 다른 아이디를 사용해주세요.' };
    }
  }
  
  // 이름이 같은 미리 등록된 행이 있으면 업데이트
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][1]).trim() === String(payload.name).trim() && !String(data[i][0]).trim()) {
      // 시트에 미리 넣어둔 배정 + 가입 시 고른 과목 합치기 (같은 과목·학기는 하나로)
      var existing = [], incoming = [];
      try { existing = data[i][6] ? JSON.parse(data[i][6]) : []; } catch (e) { existing = []; }
      try { incoming = payload.assignments ? JSON.parse(payload.assignments) : []; } catch (e) { incoming = []; }
      var merged = existing.slice();
      incoming.forEach(function(n) {
        var idx = merged.findIndex(function(e) { return e.subject === n.subject && Number(e.semester || 1) === Number(n.semester || 1); });
        if (idx >= 0) {
          var cls = {};
          (merged[idx].classes || []).concat(n.classes || []).forEach(function(c) { cls[String(c)] = true; });
          merged[idx].classes = Object.keys(cls).sort();
        } else merged.push(n);
      });
      var mergedStr = merged.length ? JSON.stringify(merged) : '';
      sheet.getRange(i+1,1,1,8).setValues([[payload.teacherId, payload.name, payload.password, payload.role, data[i][4]||payload.grade||'', data[i][5]||payload.classNum||'', mergedStr, data[i][7]||'']]);
      var g = String(data[i][4]||''), cn = String(data[i][5]||'');
      return { success: true, grade: g, classNum: cn, homeroomClass: (g&&cn)?g+cn:'', assignments: mergedStr, club: data[i][7]||'' };
    }
  }
  
  // 없으면 새 행 추가
  sheet.appendRow([payload.teacherId, payload.name, payload.password, payload.role, payload.grade||'', payload.classNum||'', payload.assignments||'']);
  return { success: true };
}

function lookupTeacher(ss, name) {
  var sheet = findSheet(ss, SHEET_TEACHERS);
  if (!sheet) return { success: false, message: '교사명단 시트 없음' };
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][1]).trim() === name) {
      var role = String(data[i][3]).trim();
      if (role === 'homeroom' && data[i][4] && data[i][5]) return { success: true, homeroomClass: String(data[i][4]) + String(data[i][5]), grade: data[i][4], classNum: data[i][5], club: data[i][7] || '' };
return { success: true, homeroomClass: '', grade: '', classNum: '', club: data[i][7] || '' };
    }
  }
  return { success: false, message: '교사 명단에 없는 이름입니다.' };
}

function lookupStudent(ss, studentId, name, phone) {
  var sheet = findSheet(ss, SHEET_STUDENTS);
  if (!sheet) return { success: false, message: '학생명단 시트 없음' };
  var data = sheet.getDataRange().getValues(), sid = String(studentId).trim();
  if (sid.length < 4) return { success: false, message: '학번은 4자리여야 합니다.' };
  var grade = sid.substring(0, 1), classNum = String(parseInt(sid.substring(1, 2))), num = String(parseInt(sid.substring(2, 4)));
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === grade && String(data[i][1]) === classNum && String(data[i][2]) === num && String(data[i][3]).trim() === String(name).trim()) {
      if (phone !== undefined && phone !== null && phone !== '') {
        if (String(data[i][4] || '').replace(/\D/g, '').trim() !== String(phone).replace(/\D/g, '').trim()) return { success: false, message: '전화번호가 일치하지 않습니다.' };
      }
      return { success: true };
    }
  }
  return { success: false, message: '학번과 이름이 일치하지 않습니다.' };
}

function saveRecord(ss, record) {
  var sheet = findSheet(ss, SHEET_RECORDS);
  if (!sheet) return { success: false, message: '기록 시트 없음' };
  var id = new Date().getTime().toString();
  var author = record.author || 'student';
  
  // ── 구조화 입력 처리 ──
  var fieldsJson = '';
  var subject = record.subject || record.title || '';
  var learnedText = record.learned || record.content || '';
  
  if (record.fields && typeof record.fields === 'object') {
    try {
      fieldsJson = JSON.stringify(record.fields);
      var integrated = buildStructuredText(record.fields);
      if (integrated) learnedText = integrated;
    } catch (e) {
      fieldsJson = '';
    }
  }
  
  // 🆕 학기(semester): 교과는 현재 학기, 그 외(자율/진로/동아리/관찰)는 0(연간)
  // 1단계: 화면 토글 전이므로 교과는 우선 1로 저장. (2단계에서 현재 학기값으로 대체 예정)
  var semester = 0;
  if (record.categoryId === 'subject') {
    semester = record.semester ? Number(record.semester) : 1;
  }

  // 🆕 14컬럼: 기존 13 + semester(N)
  sheet.appendRow([
    id,
    record.studentId,
    record.name,
    record.categoryId,
    record.date,
    subject,
    record.unit || record.content || '',
    record.inquiry || '',
    learnedText,
    record.reflection || '',
    author,
    fieldsJson,
    record.assignedTeacherId || '',  // M열
    semester                          // 🆕 N열
  ]);
  return { success: true, id: id };
}
 
function getRecords(ss, studentId) {
  var sheet = findSheet(ss, SHEET_RECORDS);
  if (!sheet) return { success: true, records: [] };
  var data = sheet.getDataRange().getValues(), records = [], sid = normalizeId(studentId);
  for (var i = 1; i < data.length; i++) {
    if (normalizeId(data[i][1]) === sid) {
      var fieldsObj = null;
      var fieldsRaw = data[i][11] || '';
      if (fieldsRaw) {
        try { fieldsObj = JSON.parse(fieldsRaw); } catch (e) { fieldsObj = null; }
      }
      records.push({
        id: String(data[i][0]),
        studentId: data[i][1],
        name: data[i][2],
        categoryId: data[i][3],
        date: data[i][4],
        subject: data[i][5],
        unit: data[i][6],
        inquiry: data[i][7],
        learned: data[i][8],
        reflection: data[i][9],
        title: data[i][5],
        content: data[i][6],
        author: data[i][10] || 'student',
        fields: fieldsObj,
        assignedTeacherId: data[i][12] || '',  // M열
        semester: Number(data[i][13] || (data[i][3] === 'subject' ? 1 : 0))  // N열
      });
    }
  }
  return { success: true, records: records };
}

function getAllRecords(ss, payload) {
  var sheet = findSheet(ss, SHEET_RECORDS);
  if (!sheet) return { success: true, records: [] };
  var data = sheet.getDataRange().getValues(), records = [];
  var role = payload.role, grade = payload.grade, classNum = payload.classNum;
  var subjectClasses = payload.subjectClasses, homeroomClass = payload.homeroomClass;
  var studentId = payload.studentId;
 
  if (role === 'club') { /* club은 별도 처리 */ }
  else if (!role || (!grade && !homeroomClass && (!subjectClasses || subjectClasses.length === 0))) {
    var tSheet = findSheet(ss, SHEET_TEACHERS);
    if (tSheet) {
      var tData = tSheet.getDataRange().getValues();
      for (var ti = 1; ti < tData.length; ti++) {
        if (normalizeId(tData[ti][0]) === normalizeId(studentId)) {
          role = tData[ti][3]; grade = tData[ti][4]; classNum = tData[ti][5];
          var raw = tData[ti][6] || '';
          try {
            subjectClasses = raw.startsWith('[') ? JSON.parse(raw).flatMap(function(a){return a.classes;}) : raw.split(',').map(function(c){return c.trim();});
          } catch(e) { subjectClasses = []; }
          break;
        }
      }
    }
  }
 
  var cRole = role || (homeroomClass ? 'homeroom' : 'subject');
  var cGrade = normalizeId(grade || (homeroomClass ? String(homeroomClass).substring(0, 1) : ''));
  var cClass = normalizeId(classNum || (homeroomClass ? String(homeroomClass).substring(1) : ''));
  var cSubCls = (subjectClasses || []).map(function(c) { return normalizeId(c); });
 
  for (var i = 1; i < data.length; i++) {
    if (!data[i][1]) continue;
    var sId = normalizeId(data[i][1]), catId = String(data[i][3] || ''), match = false;
 
    if (cRole === 'club') {
      var clubNames = (payload.club || '').split(',').map(function(c){return c.trim();});
      if (catId === 'club' && clubNames.indexOf(String(data[i][5] || '').trim()) >= 0) match = true;
    } else if (cRole === 'homeroom' || cRole === 'teacher') {
      if (cGrade && cClass && isStudentInClass(sId, cGrade, cClass) && catId !== 'subject') match = true;
    } else if (cRole === 'career') {
      match = (catId === 'career');
    } else if (cRole === 'subject') {
      if (catId !== 'subject') continue;
      match = cSubCls.length > 0 && cSubCls.some(function(c) { return sId.startsWith(c); });
      // 🆕 학생이 특정 교사를 지정한 기록은 그 교사에게만 보이게
      if (match) {
        var assignedTid = String(data[i][12] || '').trim().toLowerCase();
        var myTid = String(payload.requesterId || payload.teacherId || studentId || '').trim().toLowerCase();
        if (assignedTid && myTid && assignedTid !== myTid) {
          match = false; // 다른 교사가 지정된 기록 → 제외
        }
        // assignedTid가 비어있으면(옛날 기록) 종전대로 통과
      }
    }
 
    if (match) {
      var fieldsObj = null;
      var fieldsRaw = data[i][11] || '';
      if (fieldsRaw) {
        try { fieldsObj = JSON.parse(fieldsRaw); } catch (e) { fieldsObj = null; }
      }
      records.push({
  id: String(data[i][0]),
  studentId: data[i][1],
  name: data[i][2],
  categoryId: data[i][3],
  date: data[i][4],
  subject: data[i][5],
  unit: data[i][6],
  inquiry: data[i][7],
  learned: data[i][8],
  reflection: data[i][9],
  title: data[i][5],
  content: data[i][6],
  author: data[i][10] || 'student',
  fields: fieldsObj,
    assignedTeacherId: data[i][12] || '',  // M열
    semester: Number(data[i][13] || (data[i][3] === 'subject' ? 1 : 0)),  // N열
  teacherEdit: (function(v){ if (!v) return null; try { return JSON.parse(v); } catch (e) { return null; } })(data[i][14])  // O열
});
    }
  }
  return { success: true, records: records };
}

function deleteRecord(ss, recordId, studentId) {
  var sheet = findSheet(ss, SHEET_RECORDS); if (!sheet) return { success: false, message: '기록 시트 없음' };
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) { if (String(data[i][0]) === String(recordId) && normalizeId(data[i][1]) === normalizeId(studentId)) { sheet.deleteRow(i+1); return { success: true }; } }
  return { success: false, message: '기록을 찾을 수 없습니다.' };
}

function updateRecord(ss, record) {
  var sheet = findSheet(ss, SHEET_RECORDS);
  if (!sheet) return { success: false, message: '기록 시트 없음' };
  var data = sheet.getDataRange().getValues();
  
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(record.id) &&
        normalizeId(data[i][1]) === normalizeId(record.studentId)) {
      
      var existingAuthor = data[i][10] || 'student';
      var author = record.author || existingAuthor;
      
      var fieldsJson = '';
      var subject = record.subject || record.title || '';
      var learnedText = record.learned || record.content || '';
      
      if (record.fields && typeof record.fields === 'object') {
        try {
          fieldsJson = JSON.stringify(record.fields);
          var integrated = buildStructuredText(record.fields);
          if (integrated) learnedText = integrated;
        } catch (e) {
          fieldsJson = '';
        }
      } else {
        fieldsJson = data[i][11] || '';
      }
      
      // 🆕 기존 M열 값 유지 (수정 시 명시적 변경이 없으면 그대로)
      var existingTeacherId = data[i][12] || '';
      var assignedTeacherId = (record.assignedTeacherId !== undefined) 
        ? record.assignedTeacherId 
        : existingTeacherId;
      
      // 🆕 13컬럼으로 업데이트
      sheet.getRange(i + 1, 1, 1, 13).setValues([[
        record.id,
        record.studentId,
        record.name,
        record.categoryId,
        record.date,
        subject,
        record.unit || record.content || '',
        record.inquiry || '',
        learnedText,
        record.reflection || '',
        author,
        fieldsJson,
        assignedTeacherId  // 🆕 M열
      ]]);
      return { success: true };
    }
  }
  return { success: false, message: '기록을 찾을 수 없습니다.' };
}

function getSubjectsByClass(ss, classCode, semester, studentId) {
  var subSheet = findSheet(ss, SHEET_SUBJECTS);
  if (!subSheet) return { success: true, subjects: [] };
  var sem = Number(semester) || getCurrentSemester_(ss);
  var subData = subSheet.getDataRange().getValues();
  var grade = String(classCode).substring(0, 1);
  var sid = String(studentId || '').trim();
  var tSheet = findSheet(ss, SHEET_TEACHERS);
  var tData = tSheet ? tSheet.getDataRange().getValues() : [];

  // 과목학생: 이 학기·이 학년 과목별 명단 유무 + 이 학생의 수강 과목
  var hasRoster = {}, mySubjects = {};
  var ssSheet = findSheet(ss, SHEET_SUBJECT_STUDENTS);
  if (ssSheet) {
    var ed = ssSheet.getDataRange().getValues();
    for (var i = 1; i < ed.length; i++) {
      if (Number(ed[i][5] || 1) !== sem) continue;
      var s = String(ed[i][0] || '').trim(), c = String(ed[i][1] || '').trim(), st = String(ed[i][2] || '').trim();
      if (!s || c.substring(0, 1) !== grade) continue;
      hasRoster[s] = true;
      if (sid && st === sid) mySubjects[s] = true;
    }
  }

  var subjects = [], seen = {};
  for (var i = 1; i < subData.length; i++) {
    if (String(subData[i][0]) !== grade) continue;
    if (Number(subData[i][2] || 1) !== sem) continue;
    var subj = String(subData[i][1] || '').trim();
    if (!subj || seen[subj]) continue;
    seen[subj] = true;

    // 명단이 있는 과목은 명단에 있는 학생에게만
    if (hasRoster[subj] && sid && !mySubjects[subj]) continue;

    var teachers = [];
    for (var j = 1; j < tData.length; j++) {
      if ((tData[j][3] === 'subject' || tData[j][3] === 'teacher') && tData[j][6]) {
        try {
          var as = JSON.parse(tData[j][6]);
          var hit = as.some(function(a) {
            if (Number(a.semester || 1) !== sem) return false;
            if (a.subject !== subj) return false;
            if (hasRoster[subj] && mySubjects[subj]) return true; // 명단 과목: 담당 교사면 반 무관
            return (a.classes || []).some(function(c) { return String(c) === String(classCode); });
          });
          if (hit) teachers.push({ teacherId: String(tData[j][0] || '').trim(), teacherName: String(tData[j][1] || '').trim() });
        } catch (e) {}
      }
    }
    teachers.sort(function(a, b) { return a.teacherName.localeCompare(b.teacherName, 'ko'); });
    subjects.push({ subject: subj, teachers: teachers, teacher: teachers.length > 0 ? teachers[0].teacherName : '미상', semester: sem });
  }
  return { success: true, subjects: subjects };
}

function getSubjectList(ss, semester) {
  var sheet = findSheet(ss, SHEET_SUBJECTS); if (!sheet) return { success: true, subjects: {} };
  var sem = Number(semester) || getCurrentSemester_(ss);
  var data = sheet.getDataRange().getValues(), subjects = {'1':[],'2':[],'3':[]};
  for (var i = 1; i < data.length; i++) {
    if (Number(data[i][2] || 1) !== sem) continue;
    var g = String(data[i][0]); if (subjects[g] && data[i][1]) subjects[g].push(data[i][1]);
  }
  return { success: true, subjects: subjects };
}

function checkTeacherCode(ss, code) {
  var sheet = findSheet(ss, SHEET_CONFIG); if (!sheet) return { success: false, message: '설정 시트 없음' };
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if ((data[i][0]==='teacher_code'||data[i][0]==='homeroom_code'||data[i][0]==='career_code') && String(data[i][1])===String(code)) return { success: true, codeType: data[i][0] };
  }
  return { success: false, message: '잘못된 코드입니다.' };
}

/* ── 생기부 저장본: 학번 + 교사 + 과목 + 학기 기준 ──
   열: A학번 B이름 C내용 D저장시각 E교사ID F교사명 G과목 H학기
   H가 빈 칸인 예전 저장본은 과목만 같으면 같은 저장본으로 봄 */
function rptNorm_(v) { return String(v == null ? '' : v).replace(/\s+/g, '').trim(); }
function rptSem_(v) { var m = String(v == null ? '' : v).match(/[12]/); return m ? m[0] : ''; }
function rptSameStudent_(a, b) { if (String(a).trim() === String(b).trim()) return true; var x = normalizeId(a); return x !== '' && x === normalizeId(b); }
function rptEnsureHeader_(sheet) {
  try { if (sheet.getLastColumn() < 8 || !String(sheet.getRange(1, 8).getValue() || '').trim()) sheet.getRange(1, 8).setValue('학기'); } catch (e) {}
}
function rptFindRow_(data, studentId, teacherId, subject, semester, subjectGiven) {
  var subj = rptNorm_(subject), sem = rptSem_(semester), tid = String(teacherId || '').trim();
  for (var i = 1; i < data.length; i++) {
    if (!data[i][0] || !rptSameStudent_(data[i][0], studentId)) continue;
    if (String(data[i][4] || '').trim() !== tid) continue;
    if (subjectGiven && rptNorm_(data[i][6]) !== subj) continue;
    var rowSem = rptSem_(data[i][7]);
    if (sem && rowSem && rowSem !== sem) continue;
    return i;
  }
  return -1;
}
function rptRow_(d) {
  var sa = d[3];
  if (sa instanceof Date) sa = Utilities.formatDate(sa, 'Asia/Seoul', 'yyyy. M. d. a h:mm:ss').replace('AM', '오전').replace('PM', '오후');
  return { studentId: d[0], name: d[1], content: d[2], savedAt: sa, teacherId: d[4] || '', teacherName: d[5] || '', subject: d[6] || '', semester: rptSem_(d[7]) };
}
function rptLock_() { var l = LockService.getScriptLock(); l.waitLock(20000); return l; }

function saveReport(ss, payload) {
  var sheet = findSheet(ss, SHEET_REPORTS); if (!sheet) return { success: false, message: '생기부 시트를 찾지 못했어요. 관리자에게 알려 주세요.' };
  if (!payload.studentId || !String(payload.content || '').trim()) return { success: false, message: '저장할 내용이 비어 있어요.' };
  var lock; try { lock = rptLock_(); } catch (e) { return { success: false, message: '다른 선생님이 저장 중이에요. 잠시 뒤 다시 눌러 주세요.' }; }
  try {
    rptEnsureHeader_(sheet);
    var sem = rptSem_(payload.semester), subjectGiven = payload.subject !== undefined && payload.subject !== null;
    var data = sheet.getDataRange().getValues();
    var idx = rptFindRow_(data, payload.studentId, payload.teacherId, payload.subject, sem, subjectGiven);
    var row = [payload.studentId, payload.name, payload.content, payload.savedAt || new Date().toLocaleString(), payload.teacherId || '', payload.teacherName || '', payload.subject || '', sem];
    if (idx > 0) {
      if (payload.confirmFlow && !payload.overwrite) {
        var old = rptRow_(data[idx]);
        return { success: false, needConfirm: true, existingSavedAt: String(old.savedAt || ''), existingSemester: old.semester };
      }
      sheet.getRange(idx + 1, 1, 1, 8).setValues([row]);
      return { success: true, replaced: true, message: '업데이트 완료' };
    }
    sheet.appendRow(row);
    return { success: true, replaced: false, message: '저장 완료' };
  } catch (e) {
    return { success: false, message: '시트에 쓰는 중 오류가 났어요: ' + e.message };
  } finally { try { lock.releaseLock(); } catch (e2) {} }
}

function getReports(ss, homeroomClass) {
  var sheet = findSheet(ss, SHEET_REPORTS); if (!sheet || sheet.getLastRow()<2) return { success: true, reports: [] };
  var data = sheet.getDataRange().getValues(), reports = [];
  for (var i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    if (homeroomClass && !String(data[i][0]).startsWith(homeroomClass)) continue;
    reports.push(rptRow_(data[i]));
  }
  return { success: true, reports: reports };
}

function getMyReports(ss, teacherId) {
  var sheet = findSheet(ss, SHEET_REPORTS); if (!sheet || sheet.getLastRow()<2) return { success: true, reports: [] };
  var data = sheet.getDataRange().getValues(), reports = [];
  for (var i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    if (String(data[i][4]||'').trim()===String(teacherId).trim()) reports.push(rptRow_(data[i]));
  }
  return { success: true, reports: reports };
}

function updateReport(ss, payload) {
  var sheet = findSheet(ss, SHEET_REPORTS); if (!sheet) return { success: false, message: '생기부 시트 없음' };
  if (!String(payload.content || '').trim()) return { success: false, message: '내용이 비어 있어요.' };
  var lock; try { lock = rptLock_(); } catch (e) { return { success: false, message: '다른 선생님이 저장 중이에요. 잠시 뒤 다시 눌러 주세요.' }; }
  try {
    var data = sheet.getDataRange().getValues();
    var subjectGiven = payload.subject !== undefined && payload.subject !== null;
    var idx = rptFindRow_(data, payload.studentId, payload.teacherId, payload.subject, payload.semester, subjectGiven);
    if (idx < 0) return { success: false, message: '생기부를 찾을 수 없습니다.' };
    sheet.getRange(idx + 1, 3).setValue(payload.content); sheet.getRange(idx + 1, 4).setValue(new Date().toLocaleString());
    return { success: true };
  } finally { try { lock.releaseLock(); } catch (e2) {} }
}

function deleteReport(ss, payload) {
  var sheet = findSheet(ss, SHEET_REPORTS); if (!sheet) return { success: false, message: '생기부 시트 없음' };
  var lock; try { lock = rptLock_(); } catch (e) { return { success: false, message: '다른 선생님이 저장 중이에요. 잠시 뒤 다시 눌러 주세요.' }; }
  try {
    var data = sheet.getDataRange().getValues();
    var subjectGiven = payload.subject !== undefined && payload.subject !== null;
    var idx = rptFindRow_(data, payload.studentId, payload.teacherId, payload.subject, payload.semester, subjectGiven);
    if (idx < 0) return { success: false, message: '생기부를 찾을 수 없습니다.' };
    sheet.deleteRow(idx + 1);
    return { success: true };
  } finally { try { lock.releaseLock(); } catch (e2) {} }
}

function getStudentsByClass(ss, classCode) {
  var sheet = findSheet(ss, SHEET_STUDENTS); if (!sheet) return { success: false, message: '학생명단 시트 없음' };
  var data = sheet.getDataRange().getValues(), grade = classCode.substring(0,1), cn = String(parseInt(classCode.substring(1))), students = [];
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0])===grade && String(data[i][1])===cn) students.push({ grade:data[i][0], classNum:data[i][1], number:data[i][2], name:data[i][3], studentId: grade+cn+String(data[i][2]).padStart(2,'0') });
  }
  students.sort(function(a,b){return parseInt(a.number)-parseInt(b.number);}); return { success: true, students: students };
}

function updateTeacherAssignments(ss, payload) {
  var sheet = findSheet(ss, SHEET_TEACHERS); if (!sheet) return { success: false, message: '교사 시트 없음' };
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) { if (String(data[i][0]).trim()===String(payload.teacherId).trim()) { sheet.getRange(i+1,7).setValue(payload.assignments); return { success: true }; } }
  return { success: false, message: '교사를 찾을 수 없습니다.' };
}

function handleRequestWrapper(payloadStr) {
  try { return JSON.stringify(handleRequest(typeof payloadStr==='string'?JSON.parse(payloadStr):payloadStr)); } catch(e) { return JSON.stringify({success:false,error:e.toString()}); }
}
function testGemini() {
  var result = generateAIResponse('[진로]직업탐구 활동: 다양한 직업을 조사하고 발표함');
  Logger.log(JSON.stringify(result.similarity) + '\n' + result.text);
}
function checkTierStatus() {
  var apiKey = getGeminiApiKey();
  var url = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=' + apiKey;
  var options = {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({
      contents: [{ parts: [{ text: '안녕' }] }]
    }),
    muteHttpExceptions: true
  };
  var response = UrlFetchApp.fetch(url, options);
  var headers = response.getAllHeaders();
  Logger.log('HTTP 상태: ' + response.getResponseCode());
  Logger.log('응답 헤더: ' + JSON.stringify(headers));
  Logger.log('응답 내용: ' + response.getContentText().substring(0, 500));
}
function getClubList(ss) {
  var sheet = findSheet(ss, SHEET_CLUBS);
  if (!sheet) return { success: true, clubs: [] };
  var data = sheet.getDataRange().getValues(), clubs = [];
  for (var i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    clubs.push({ clubName: String(data[i][0]).trim(), teacher: String(data[i][1] || '').trim() });
  }
  return { success: true, clubs: clubs };
}

// 학생이 동아리를 선택하면 회원명단 시트의 club 컬럼(H)에 저장
function updateStudentClub(ss, payload) {
  var sheet = findSheet(ss, SHEET_USERS);
  if (!sheet) return { success: false, message: '회원명단 시트 없음' };
  var data = sheet.getDataRange().getValues();
  var sid = String(payload.studentId).trim();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === sid) {
      sheet.getRange(i + 1, 8).setValue(payload.clubName || '');
      return { success: true };
    }
  }
  return { success: false, message: '학생을 찾을 수 없습니다.' };
}

// 특정 동아리 가입 학생 목록 조회 (회원명단.club 컬럼 기준)
function getClubApplicants(ss, payload) {
  var sheet = findSheet(ss, SHEET_USERS);
  if (!sheet) return { success: true, applicants: [] };
  var data = sheet.getDataRange().getValues();
  var clubNames = (payload.clubNames || '').split(',').map(function(c) { return String(c).trim(); }).filter(Boolean);
  if (clubNames.length === 0) return { success: true, applicants: [] };
  var applicants = [];
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][3] || '').trim() !== 'student') continue;
    var studentClub = String(data[i][7] || '').trim();
    if (!studentClub) continue;
    if (clubNames.indexOf(studentClub) === -1) continue;
    applicants.push({
      studentId: String(data[i][0]).trim(),
      name: String(data[i][1]).trim(),
      club: studentClub
    });
  }
  // 학생명단 시트에서 앱 미가입 학생의 가입 정보도 가져오기 (추후 addStudentsToClub으로 저장된 정보)
  applicants.sort(function(a, b) { return parseInt(a.studentId) - parseInt(b.studentId); });
  return { success: true, applicants: applicants };
}

// 가입 안 한 학생 목록 조회 (학생명단 있지만 회원명단에 없는 학생)
function getUnregisteredStudents(ss) {
  var studentSheet = findSheet(ss, SHEET_STUDENTS);
  var usersSheet = findSheet(ss, SHEET_USERS);
  if (!studentSheet) return { success: false, message: '학생명단 시트 없음' };
  if (!usersSheet) return { success: false, message: '회원명단 시트 없음' };

  // 회원명단에서 가입한 학생 학번 추출 (role='student'인 것만)
  var usersData = usersSheet.getDataRange().getValues();
  var registeredIds = {};
  for (var i = 1; i < usersData.length; i++) {
    if (String(usersData[i][3] || '').trim() === 'student') {
      registeredIds[String(usersData[i][0]).trim()] = true;
    }
  }

  // 학생명단 전체 순회 (A:grade, B:classNum, C:number, D:name, E:phone)
  var studentData = studentSheet.getDataRange().getValues();
  var unregistered = [];
  var classStats = {};
  var totalCount = 0;

  for (var i = 1; i < studentData.length; i++) {
    var grade = String(studentData[i][0] || '').trim();
    var cls = String(studentData[i][1] || '').trim();
    var num = String(studentData[i][2] || '').trim();
    var name = String(studentData[i][3] || '').trim();
    if (!grade || !cls || !num || !name) continue;

    // 학번 생성: grade + classNum(2자리 아닌 경우 그대로) + number(2자리 패딩)
    var padNum = num.length < 2 ? ('0' + num) : num;
    var sid = grade + cls + padNum;
    var classKey = grade + cls;
    totalCount++;

    if (!classStats[classKey]) {
      classStats[classKey] = { total: 0, registered: 0, unregistered: 0 };
    }
    classStats[classKey].total++;

    if (registeredIds[sid]) {
      classStats[classKey].registered++;
    } else {
      classStats[classKey].unregistered++;
      var phone = String(studentData[i][4] || '').replace(/\D/g, '');
      unregistered.push({
        studentId: sid,
        name: name,
        grade: grade,
        classNum: cls,
        phone: phone
      });
    }
  }

  unregistered.sort(function(a, b) { return parseInt(a.studentId) - parseInt(b.studentId); });

  return {
    success: true,
    unregistered: unregistered,
    classStats: classStats,
    totalStudents: totalCount,
    registeredCount: Object.keys(registeredIds).length
  };
}

// 반별 학생 입력 현황 조회
function getClassRecordStats(ss) {
  var studentSheet = findSheet(ss, SHEET_STUDENTS);
  var recordsSheet = findSheet(ss, SHEET_RECORDS);
  if (!studentSheet) return { success: false, message: '학생명단 시트 없음' };
  if (!recordsSheet) return { success: false, message: '기록 시트 없음' };

  // 기록 시트에서 학생별, 카테고리별 집계
  var recData = recordsSheet.getDataRange().getValues();
  var studentRecords = {};

  for (var i = 1; i < recData.length; i++) {
    var sid = String(recData[i][1] || '').trim();
    var cat = String(recData[i][3] || '').trim();
    if (!sid || !cat) continue;

    // 저장된 categoryId(creative)를 집계 키(autonomy)로 변환
    if (cat === 'creative') cat = 'autonomy';

    if (!studentRecords[sid]) {
      studentRecords[sid] = { career: 0, autonomy: 0, club: 0, subject: 0, total: 0 };
    }
    if (studentRecords[sid][cat] !== undefined) {
      studentRecords[sid][cat]++;
      studentRecords[sid].total++;
    }
  }

  // 학생명단: A:grade, B:classNum, C:number, D:name, E:phone
  var studentData = studentSheet.getDataRange().getValues();
  var classData = {};

  for (var i = 1; i < studentData.length; i++) {
    var grade = String(studentData[i][0] || '').trim();
    var cls = String(studentData[i][1] || '').trim();
    var num = String(studentData[i][2] || '').trim();
    var name = String(studentData[i][3] || '').trim();
    if (!grade || !cls || !num || !name) continue;

    var padNum = num.length < 2 ? ('0' + num) : num;
    var sid = grade + cls + padNum;
    var classKey = grade + cls;

    if (!classData[classKey]) {
      classData[classKey] = {
        classKey: classKey,
        grade: grade,
        classNum: cls,
        students: [],
        totalRecords: 0,
        writtenCount: 0,
        notWrittenCount: 0,
        byCategory: { career: 0, autonomy: 0, club: 0, subject: 0 }
      };
    }

    var recs = studentRecords[sid] || { career: 0, autonomy: 0, club: 0, subject: 0, total: 0 };
    classData[classKey].students.push({
      studentId: sid,
      name: name,
      number: num,
      career: recs.career,
      autonomy: recs.autonomy,
      club: recs.club,
      subject: recs.subject,
      total: recs.total
    });
    classData[classKey].totalRecords += recs.total;
    if (recs.total > 0) {
      classData[classKey].writtenCount++;
    } else {
      classData[classKey].notWrittenCount++;
    }
    classData[classKey].byCategory.career += recs.career;
    classData[classKey].byCategory.autonomy += recs.autonomy;
    classData[classKey].byCategory.club += recs.club;
    classData[classKey].byCategory.subject += recs.subject;
  }

  var classes = Object.keys(classData).sort().map(function(k) {
    classData[k].students.sort(function(a, b) { return parseInt(a.studentId) - parseInt(b.studentId); });
    return classData[k];
  });

  return { success: true, classes: classes };
}

// 학생 선택 화면용: 전체 학생 목록 + 각 학생의 현재 동아리 정보
function getAllStudentsForClub(ss, payload) {
  var stuSheet = findSheet(ss, SHEET_STUDENTS);
  var userSheet = findSheet(ss, SHEET_USERS);
  if (!stuSheet) return { success: false, message: '학생명단 시트 없음' };
  var stuData = stuSheet.getDataRange().getValues();
  var userData = userSheet ? userSheet.getDataRange().getValues() : [];

  // 회원명단에서 club 정보 맵 생성
  var clubMap = {};
  for (var i = 1; i < userData.length; i++) {
    if (String(userData[i][3] || '').trim() !== 'student') continue;
    var sid = String(userData[i][0] || '').trim();
    var club = String(userData[i][7] || '').trim();
    if (sid && club) clubMap[sid] = club;
  }

  var targetGrade = payload.grade ? String(payload.grade).trim() : '';
  var targetClass = payload.classNum ? String(payload.classNum).trim() : '';

  var students = [];
  for (var i = 1; i < stuData.length; i++) {
    var g = String(stuData[i][0] || '').trim();
    var c = String(stuData[i][1] || '').trim();
    var n = String(stuData[i][2] || '').trim();
    var name = String(stuData[i][3] || '').trim();
    if (!g || !c || !n || !name) continue;
    if (targetGrade && g !== targetGrade) continue;
    if (targetClass && c !== targetClass) continue;
    var sid = g + c + (n.length < 2 ? '0' + n : n);
    students.push({
      studentId: sid,
      grade: g,
      classNum: c,
      number: n,
      name: name,
      currentClub: clubMap[sid] || ''
    });
  }
  students.sort(function(a, b) { return parseInt(a.studentId) - parseInt(b.studentId); });
  return { success: true, students: students };
}

// 선생님이 학생들을 동아리에 일괄 추가 (덮어쓰기)
function addStudentsToClub(ss, payload) {
  var sheet = findSheet(ss, SHEET_USERS);
  if (!sheet) return { success: false, message: '회원명단 시트 없음' };
  var data = sheet.getDataRange().getValues();
  var clubName = String(payload.clubName || '').trim();
  var studentIds = payload.studentIds || [];
  if (!clubName || studentIds.length === 0) return { success: false, message: '동아리명과 학생 목록이 필요합니다.' };

  var stuSheet = findSheet(ss, SHEET_STUDENTS);
  var stuData = stuSheet ? stuSheet.getDataRange().getValues() : [];

  // 학생명단에서 학번→이름 맵
  var nameMap = {};
  for (var i = 1; i < stuData.length; i++) {
    var g = String(stuData[i][0] || '').trim();
    var c = String(stuData[i][1] || '').trim();
    var n = String(stuData[i][2] || '').trim();
    if (!g || !c || !n) continue;
    var sid = g + c + (n.length < 2 ? '0' + n : n);
    nameMap[sid] = String(stuData[i][3] || '').trim();
  }

  var updated = 0, appended = 0;
  // 기존 회원명단에 있는 학생은 업데이트
  var existingMap = {};
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][3] || '').trim() !== 'student') continue;
    existingMap[String(data[i][0]).trim()] = i;
  }

  for (var s = 0; s < studentIds.length; s++) {
    var sid = String(studentIds[s]).trim();
    if (existingMap[sid] !== undefined) {
      sheet.getRange(existingMap[sid] + 1, 8).setValue(clubName);
      updated++;
    } else {
      // 앱 미가입 학생: 회원명단에 새 행 추가 (비밀번호 빈칸)
      var name = nameMap[sid] || '';
      var g = sid.length >= 1 ? sid.substring(0, 1) : '';
      var cn = sid.length >= 2 ? String(parseInt(sid.substring(1, 2))) : '';
      sheet.appendRow([sid, name, '', 'student', g, cn, '', clubName]);
      appended++;
    }
  }

  return { success: true, updated: updated, appended: appended };
}

/* ── 동아리에서 학생 제거 (잘못 가져온 학생) ── */
function removeStudentFromClub(ss, payload) {
  try {
    var clubName = String(payload.clubName || '').trim();
    var studentId = String(payload.studentId || '').trim();
    if (!clubName || !studentId) return { success: false, message: '동아리명과 학번이 필요합니다.' };

    var sheet = findSheet(ss, SHEET_USERS);
    if (!sheet) return { success: false, message: '회원명단 시트 없음' };

    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][3] || '').trim() !== 'student') continue;
      if (String(data[i][0] || '').trim() !== studentId) continue;
      // 이 학생의 동아리(H열)가 지우려는 동아리와 일치할 때만 처리
      if (String(data[i][7] || '').trim() !== clubName) {
        return { success: false, message: '해당 동아리에 속한 학생이 아닙니다.' };
      }

      var pw = String(data[i][2] || '').trim();      // 비밀번호 (가입 여부 판단)
      var assignments = String(data[i][6] || '').trim(); // G열 (과목 등 다른 정보)

      if (pw || assignments) {
        // 가입한 학생이거나 다른 정보가 있으면 → H열(동아리)만 비움
        sheet.getRange(i + 1, 8).setValue('');
        return { success: true, mode: 'cleared', message: '동아리 배정만 제거됨' };
      } else {
        // 동아리 때문에만 생긴 미가입 행 → 행 전체 삭제
        sheet.deleteRow(i + 1);
        return { success: true, mode: 'deleted', message: '미가입 임시 행 삭제됨' };
      }
    }
    return { success: false, message: '해당 학생을 찾을 수 없습니다.' };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

// ── 토큰 인증 시스템 ──
function generateAuthToken(studentId) {
  var token = Utilities.getUuid();
  var expiresAt = new Date().getTime() + (7 * 24 * 60 * 60 * 1000); // 7일 유효
  var props = PropertiesService.getScriptProperties();
  props.setProperty('token_' + token, JSON.stringify({
    studentId: String(studentId),
    expiresAt: expiresAt
  }));
  return token;
}

function verifyAuthToken(token, studentId) {
  if (!token) return false;
  var props = PropertiesService.getScriptProperties();
  var data = props.getProperty('token_' + token);
  if (!data) return false;
  try {
    var info = JSON.parse(data);
    if (info.studentId !== String(studentId)) return false;
    if (new Date().getTime() > info.expiresAt) {
      props.deleteProperty('token_' + token);
      return false;
    }
    return true;
  } catch (e) {
    return false;
  }
}

function revokeAuthToken(token) {
  if (!token) return;
  var props = PropertiesService.getScriptProperties();
  props.deleteProperty('token_' + token);
}
/* ── AI 요청 로그 기록 ── */
function logAIRequest(ss, payload) {
  try {
    const sheet = ss.getSheetByName('AI로그');
    if (!sheet) return { success: false, message: 'AI로그 시트 없음' };
    
    const now = new Date();
    const dateStr = Utilities.formatDate(now, 'Asia/Seoul', 'yyyy-MM-dd');
    const timestamp = Utilities.formatDate(now, 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
    
    sheet.appendRow([
      timestamp,
      dateStr,
      payload.teacherId || '',
      payload.teacherName || '',
      payload.category || '',
      payload.model || '',
      payload.success ? 'TRUE' : 'FALSE',
      payload.failReason || '',
      payload.elapsed || 0,
      payload.logType || 'final',
      payload.requestId || ''
    ]);
    
    return { success: true };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

/* ── AI 통계 조회 ── */
function getAIStats(ss, payload) {
  try {
    const sheet = ss.getSheetByName('AI로그');
    if (!sheet) return { success: false, message: 'AI로그 시트 없음' };
    
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return {
        success: true,
        total: { success: 0, fail: 0, rate: 0 },
        today: { success: 0, fail: 0, rate: 0 },
        week: { success: 0, fail: 0, rate: 0 },
        month: { success: 0, fail: 0, rate: 0 },
        daily: [],
        byModel: {},
        byCategory: {},
        byTeacher: [],
        byReason: {},
        attemptTotal: 0,
        finalTotal: 0
      };
    }
    
    const data = sheet.getRange(2, 1, lastRow - 1, 11).getValues();
    const today = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
    const now = new Date();
    const weekAgo = new Date(now.getTime() - 7 * 24 * 60 * 60 * 1000);
    const monthAgo = new Date(now.getTime() - 30 * 24 * 60 * 60 * 1000);
    
    // ⭐ 셀 값을 'yyyy-MM-dd' 문자열로 안전하게 변환
    function toDateStr(v) {
      if (!v) return '';
      if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd');
      var s = String(v).trim();
      if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.substring(0, 10);
      var d = new Date(s);
      if (!isNaN(d.getTime())) return Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd');
      return s;
    }
    
    // ⭐ 셀 값을 Date 객체로 안전하게 변환
    function toDateObj(v) {
      if (!v) return null;
      if (v instanceof Date) return v;
      var d = new Date(v);
      return isNaN(d.getTime()) ? null : d;
    }
    
    let totalS = 0, totalF = 0;
    let todayS = 0, todayF = 0;
    let weekS = 0, weekF = 0;
    let monthS = 0, monthF = 0;
    
    const dailyMap = {};
    const byModel = {};
    const byCategory = {};
    const byTeacher = {};
    const byReason = {};
    
    let attemptTotal = 0;
    let finalTotal = 0;
    
    data.forEach(row => {
      const ts = row[0];
      const rawDateStr = row[1];
      const teacherId = row[2];
      const teacherName = row[3];
      const category = row[4];
      const model = row[5];
      const successStr = row[6];
      const failReason = row[7];
      const elapsed = row[8];
      const logTypeRaw = row[9];
      const requestId = row[10];
      
      const dateStr = toDateStr(rawDateStr);
      const isSuccess = successStr === true || String(successStr).toUpperCase() === 'TRUE';
      const rowDate = toDateObj(ts) || toDateObj(rawDateStr) || new Date();
      const logType = logTypeRaw ? String(logTypeRaw).toLowerCase() : 'final';
      
      if (logType === 'attempt') {
        attemptTotal++;
        // flash-latest, gpt-4o-mini는 deprecated이므로 통계 제외
        if (model && model !== 'gemini-flash-latest' && model !== 'gpt-4o-mini') {
          if (!byModel[model]) byModel[model] = { success: 0, fail: 0 };
          if (isSuccess) byModel[model].success++; else byModel[model].fail++;
        }
        if (!isSuccess && failReason) {
          byReason[failReason] = (byReason[failReason] || 0) + 1;
        }
      } else {
        // final 로그 — 유저 관점 통계
        finalTotal++;
        
        if (isSuccess) totalS++; else totalF++;
        
        if (dateStr === today) {
          if (isSuccess) todayS++; else todayF++;
        }
        
        if (rowDate >= weekAgo) {
          if (isSuccess) weekS++; else weekF++;
        }
        
        if (rowDate >= monthAgo) {
          if (isSuccess) monthS++; else monthF++;
        }
        
        // 일별 (최근 7일)
        if (rowDate >= weekAgo && dateStr) {
          if (!dailyMap[dateStr]) dailyMap[dateStr] = { success: 0, fail: 0 };
          if (isSuccess) dailyMap[dateStr].success++; else dailyMap[dateStr].fail++;
        }
        
        if (category) {
          if (!byCategory[category]) byCategory[category] = { success: 0, fail: 0 };
          if (isSuccess) byCategory[category].success++; else byCategory[category].fail++;
        }
        
        if (teacherId) {
          const key = teacherId + '|' + (teacherName || '');
          if (!byTeacher[key]) byTeacher[key] = { teacherId, teacherName, success: 0, fail: 0 };
          if (isSuccess) byTeacher[key].success++; else byTeacher[key].fail++;
        }
      }
    });
    
    // 일별 배열 (최근 7일)
    const daily = [];
    for (let i = 6; i >= 0; i--) {
      const d = new Date(now.getTime() - i * 24 * 60 * 60 * 1000);
      const key = Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd');
      const stat = dailyMap[key] || { success: 0, fail: 0 };
      daily.push({ date: key, success: stat.success, fail: stat.fail });
    }
    
    // 전체 교사 목록 + AI 사용량 매칭
    const teacherSheet = ss.getSheetByName('교사명단');
    const allTeachers = [];
    if (teacherSheet && teacherSheet.getLastRow() > 1) {
      const tData = teacherSheet.getRange(2, 1, teacherSheet.getLastRow() - 1, 8).getValues();
      tData.forEach(row => {
        const tId = String(row[0] || '');
        const tName = String(row[1] || '');
        const role = String(row[3] || '');
        if (tId && role !== 'admin') {
          allTeachers.push({ teacherId: tId, teacherName: tName, role });
        }
      });
    }
    
    const teacherList = allTeachers.map(t => {
      const key = t.teacherId + '|' + t.teacherName;
      const stat = byTeacher[key] || { success: 0, fail: 0 };
      return {
        teacherId: t.teacherId,
        teacherName: t.teacherName,
        success: stat.success,
        fail: stat.fail
      };
    }).sort((a, b) => (b.success + b.fail) - (a.success + a.fail));
    
    const rate = (s, f) => (s + f > 0) ? Math.round(s / (s + f) * 100) : 0;
    
    return {
      success: true,
      total: { success: totalS, fail: totalF, rate: rate(totalS, totalF) },
      today: { success: todayS, fail: todayF, rate: rate(todayS, todayF) },
      week: { success: weekS, fail: weekF, rate: rate(weekS, weekF) },
      month: { success: monthS, fail: monthF, rate: rate(monthS, monthF) },
      daily,
      byModel,
      byCategory,
      byTeacher: teacherList,
      byReason,
      attemptTotal,
      finalTotal
    };
  } catch (e) {
    return { success: false, message: e.message };
  }
}
/* ── 미가입 학생 카카오 알림톡 발송 ── */
function sendUnregisteredAlimtalk(ss, payload) {
  try {
    const API_KEY = 'NCSSSRF2NP5JNZJU';
    const API_SECRET = PropertiesService.getScriptProperties().getProperty('SOLAPI_SECRET');
    if (!API_SECRET) return { success: false, message: 'SOLAPI_SECRET이 ScriptProperties에 없음' };
    
    const SENDER = '0250233313';
    const PF_ID = 'KA01PF260331054314743JJx2FSVsERN';
    const TEMPLATE_ID = 'KA01TP260421045204047xSwEnTQyGkb';
    
    const students = payload.students || []; // [{studentId, name, phone}, ...]
    if (!students.length) return { success: false, message: '학생 정보 없음' };
    
    const senderId = payload.senderId || '';
    const senderName = payload.senderName || '';
    
    // 로그 시트 준비
    const logSheet = ss.getSheetByName('알림톡로그');
    
    // 결과 누적
    const results = [];
    let successCount = 0, failCount = 0;
    
    students.forEach(s => {
      const phone = String(s.phone || '').replace(/\D/g, '');
      const studentId = String(s.studentId || '');
      const name = String(s.name || '');
      
      if (!phone || phone.length < 10) {
        results.push({ studentId, name, success: false, reason: '전화번호 없음' });
        failCount++;
        logAlimtalk(logSheet, studentId, name, phone, false, '전화번호 없음', senderId, senderName);
        return;
      }
      
      try {
        const message = {
          to: phone,
          from: SENDER,
          kakaoOptions: {
            pfId: PF_ID,
            templateId: TEMPLATE_ID,
            variables: {
              '#{학생이름}': name
            }
          }
        };
        
        const result = sendSolapiRequest(API_KEY, API_SECRET, message);
        
        if (result.success) {
          results.push({ studentId, name, success: true });
          successCount++;
          logAlimtalk(logSheet, studentId, name, phone, true, '', senderId, senderName);
        } else {
          results.push({ studentId, name, success: false, reason: result.message });
          failCount++;
          logAlimtalk(logSheet, studentId, name, phone, false, result.message, senderId, senderName);
        }
      } catch (e) {
        results.push({ studentId, name, success: false, reason: e.message });
        failCount++;
        logAlimtalk(logSheet, studentId, name, phone, false, e.message, senderId, senderName);
      }
    });
    
    return {
      success: true,
      total: students.length,
      successCount,
      failCount,
      results
    };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

/* ── 전체 가입 학생 + 전화번호 조회 (독려 알림톡 대상) ── */
function getEnrolledStudentsForAlimtalk(ss) {
  var userSheet = findSheet(ss, SHEET_USERS);
  var stuSheet = findSheet(ss, SHEET_STUDENTS);
  if (!userSheet) return { success: false, message: '회원명단 시트 없음' };
  if (!stuSheet) return { success: false, message: '학생명단 시트 없음' };

  // 학생명단에서 학번 -> 전화번호 맵
  var stuData = stuSheet.getDataRange().getValues();
  var phoneMap = {};
  for (var i = 1; i < stuData.length; i++) {
    var g = String(stuData[i][0] || '').trim();
    var c = String(stuData[i][1] || '').trim();
    var n = String(stuData[i][2] || '').trim();
    if (!g || !c || !n) continue;
    var sid = g + c + (n.length < 2 ? '0' + n : n);
    phoneMap[sid] = String(stuData[i][4] || '').replace(/\D/g, '');
  }

  // 회원명단에서 가입한 학생(비밀번호 있는 진짜 가입자)만 추출
  var userData = userSheet.getDataRange().getValues();
  var students = [];
  for (var i = 1; i < userData.length; i++) {
    if (String(userData[i][3] || '').trim() !== 'student') continue;
    var pw = String(userData[i][2] || '').trim();
    if (!pw) continue; // 비밀번호 없으면 선생님이 미리 넣은 행 → 미가입
    var sid = String(userData[i][0] || '').trim();
    var name = String(userData[i][1] || '').trim();
    if (!sid || !name) continue;
    var grade = sid.substring(0, 1);
    var classNum = sid.length >= 2 ? String(parseInt(sid.substring(1, 2))) : '';
    students.push({
      studentId: sid,
      name: name,
      grade: grade,
      classNum: classNum,
      phone: phoneMap[sid] || ''
    });
  }
  students.sort(function(a, b) { return parseInt(a.studentId) - parseInt(b.studentId); });
  return { success: true, students: students };
}

/* ── 입력 독려 알림톡 발송 ── */
function sendEncourageAlimtalk(ss, payload) {
  try {
    var API_KEY = 'NCSSSRF2NP5JNZJU';
    var API_SECRET = PropertiesService.getScriptProperties().getProperty('SOLAPI_SECRET');
    if (!API_SECRET) return { success: false, message: 'SOLAPI_SECRET이 ScriptProperties에 없음' };

    var SENDER = '0250233313';
    var PF_ID = 'KA01PF260331054314743JJx2FSVsERN';
    var TEMPLATE_ID = 'KA01TP260610015129306Dvb58QZkTwY'; // 입력 독려 템플릿

    var students = payload.students || []; // [{studentId, name, phone}, ...]
    if (!students.length) return { success: false, message: '학생 정보 없음' };

    var senderId = payload.senderId || '';
    var senderName = payload.senderName || '';
    var logSheet = ss.getSheetByName('알림톡로그');

    var results = [];
    var successCount = 0, failCount = 0;

    students.forEach(function(s) {
      var phone = String(s.phone || '').replace(/\D/g, '');
      var studentId = String(s.studentId || '');
      var name = String(s.name || '');

      if (!phone || phone.length < 10) {
        results.push({ studentId: studentId, name: name, success: false, reason: '전화번호 없음' });
        failCount++;
        logAlimtalk(logSheet, studentId, name, phone, false, '전화번호 없음', senderId, senderName);
        return;
      }

      try {
        var message = {
          to: phone,
          from: SENDER,
          kakaoOptions: {
            pfId: PF_ID,
            templateId: TEMPLATE_ID,
            variables: { '#{이름}': name }
          }
        };
        var result = sendSolapiRequest(API_KEY, API_SECRET, message);
        if (result.success) {
          results.push({ studentId: studentId, name: name, success: true });
          successCount++;
          logAlimtalk(logSheet, studentId, name, phone, true, '', senderId, senderName);
        } else {
          results.push({ studentId: studentId, name: name, success: false, reason: result.message });
          failCount++;
          logAlimtalk(logSheet, studentId, name, phone, false, result.message, senderId, senderName);
        }
      } catch (e) {
        results.push({ studentId: studentId, name: name, success: false, reason: e.message });
        failCount++;
        logAlimtalk(logSheet, studentId, name, phone, false, e.message, senderId, senderName);
      }
    });

    return { success: true, total: students.length, successCount: successCount, failCount: failCount, results: results };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

/* ── 알림톡 로그 기록 ── */
function logAlimtalk(sheet, studentId, name, phone, success, reason, senderId, senderName) {
  if (!sheet) return;
  try {
    const now = new Date();
    const timestamp = Utilities.formatDate(now, 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
    const dateStr = Utilities.formatDate(now, 'Asia/Seoul', 'yyyy-MM-dd');
    sheet.appendRow([
      timestamp,
      dateStr,
      studentId,
      name,
      phone,
      'KA01TP260421045204047xSwEnTQyGkb',
      success ? 'TRUE' : 'FALSE',
      reason || '',
      senderId || '',
      senderName || ''
    ]);
  } catch (e) {}
}

/* ── Solapi API 요청 (HMAC-SHA256) ── */
function sendSolapiRequest(apiKey, apiSecret, message) {
  try {
    const url = 'https://api.solapi.com/messages/v4/send';
    const salt = Utilities.getUuid().replace(/-/g, '').substring(0, 16);
    const date = new Date().toISOString();
    const rawSignature = date + salt;
    const signature = computeHmacSha256(rawSignature, apiSecret);
    
    const authorization = 'HMAC-SHA256 ApiKey=' + apiKey + 
                          ', Date=' + date + 
                          ', salt=' + salt + 
                          ', signature=' + signature;
    
    const response = UrlFetchApp.fetch(url, {
      method: 'POST',
      headers: {
        'Authorization': authorization,
        'Content-Type': 'application/json'
      },
      payload: JSON.stringify({ message }),
      muteHttpExceptions: true
    });
    
    const code = response.getResponseCode();
    const body = response.getContentText();
    
    if (code === 200) {
      return { success: true, response: JSON.parse(body) };
    } else {
      let errMsg = 'HTTP ' + code;
      try {
        const err = JSON.parse(body);
        errMsg = err.errorMessage || err.message || errMsg;
      } catch (e) {}
      return { success: false, message: errMsg };
    }
  } catch (e) {
    return { success: false, message: e.message };
  }
}

/* ── HMAC-SHA256 계산 ── */
function computeHmacSha256(data, key) {
  const raw = Utilities.computeHmacSha256Signature(data, key);
  return raw.map(b => {
    const v = (b < 0) ? b + 256 : b;
    return ('0' + v.toString(16)).slice(-2);
  }).join('');
}
function buildStructuredText(fields) {
  if (!fields || typeof fields !== 'object') return '';
  var parts = [];
  for (var i = 1; i <= 5; i++) {
    var v = fields['f' + i];
    if (v && String(v).trim()) parts.push(String(v).trim());
  }
  return parts.join(' ');
}
function buildStructuredPrompt(text, category) {
  // 구조화 입력 포맷 예시:
  // [자율]활동명|f1:내용|f2:나의역할|f3:배운점|f4:협업|f5:성장
  // [자율]활동명2|f1:...|f2:...|f3:...
  //
  // 각 라인은 활동 하나에 해당. 학생이 채운 필드만 포함됨.
 
  var commonBase = buildPromptForCategory(text, category);
 
  // 기존 프롬프트 뒤에 구조화 전용 안내 추가
  var structuredGuide = '\n\n═══════════════════════════════════\n'
    + '🆕 [구조화 입력 데이터 해석 가이드]\n'
    + '═══════════════════════════════════\n'
    + '※ 위 [학생 활동 기록]은 학생이 5개 필드로 구조화된 형태로 입력한 자료입니다.\n'
    + '※ 각 활동은 "활동명|f1:...|f2:...|f3:...|f4:...|f5:..." 형태로 구분됩니다.\n'
    + '※ 각 필드의 의미는 카테고리에 따라 다릅니다:\n\n';
 
  if (category === 'career') {
    structuredGuide += '[진로활동 필드 구조]\n'
      + '  f1 = 활동 주제 (탐색한 분야)\n'
      + '  f2 = 탐구 방법 (조사·독서·인터뷰·발표 등 구체적 방법)\n'
      + '  f3 = 깨달음·느낀 점 (가치관 변화, 진로 이해 심화)\n'
      + '  f4 = 어려움·해결 (시행착오와 극복 과정) — 선택 필드, 비어있을 수 있음\n'
      + '  f5 = 앞으로의 계획 (심화 탐구 방향) — 선택 필드, 비어있을 수 있음\n';
  } else if (category === 'autonomous') {
    structuredGuide += '[자율활동 필드 구조]\n'
      + '  f1 = 활동 내용 (단체 활동의 성격)\n'
      + '  f2 = 나의 역할 (구체적 기여·담당 업무)\n'
      + '  f3 = 배운 점 (깨달음·가치관 변화)\n'
      + '  f4 = 협업 경험 (갈등 조율·소통 사례) — 선택 필드\n'
      + '  f5 = 나의 성장 (활동 전후 변화) — 선택 필드\n';
  } else if (category === 'club') {
    structuredGuide += '[동아리활동 필드 구조]\n'
      + '  f1 = 활동 주제 (탐구 주제·창작 테마)\n'
      + '  f2 = 탐구 방법 (실험·조사·창작 과정)\n'
      + '  f3 = 깨달음 (전문성 심화 경험)\n'
      + '  f4 = 협업·역할 (모둠 내 기여) — 선택 필드\n'
      + '  f5 = 심화·연결 (교과·진로 확장) — 선택 필드\n';
  } else if (category === 'subject') {
    structuredGuide += '[교과세특 필드 구조]\n'
      + '  f1 = 단원·주제 (교과 단원명·핵심 개념)\n'
      + '  f2 = 학습 방법 (수업 참여·자기주도 학습)\n'
      + '  f3 = 이해·배움 (개념 내재화 과정)\n'
      + '  f4 = 의문·심화 (비판적 질문·추가 탐구) — 선택 필드\n'
      + '  f5 = 진로 연결 (관심 분야와의 연결) — 선택 필드\n';
  }
 
  structuredGuide += '\n[작성 지침]\n'
    + '- f1~f5의 각 필드를 활동의 "재료"로 활용하되, 위에서 정한 분량 범위 안에서 핵심 필드 위주로 서술할 것. 필드에 없는 사실은 추가하지 말 것\n'
    + '- 필드 값이 비어있으면 해당 요소는 서술에서 제외하고, 있는 내용만으로 자연스럽게 구성\n'
    + '- 여러 활동(여러 라인)이 주어지면 각 활동을 구분하되 전체적으로 하나의 통합된 흐름으로 서술\n'
    + '- 필드를 단순히 나열하지 말고 교사 관찰 시점에서 자연스럽게 연결\n'
    + '- 학생이 작성한 원문 표현을 일부 살리되 생기부 문체(~함, ~보임)로 다듬어 작성\n'
    + '- 필드 이름(f1, 활동 주제 등)을 결과물에 노출하지 말 것\n';
 
  return commonBase + structuredGuide;
}
function debugCaptainLogin() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var result = loginUser(ss, {
    studentId: 'captain',
    password: '1234',
    role: 'captain'
  });
  Logger.log('captain+1234+captain 결과: ' + JSON.stringify(result));
  
  var result2 = loginUser(ss, {
    studentId: 'captain',
    password: '1234',
    role: 'admin'
  });
  Logger.log('captain+1234+admin 결과: ' + JSON.stringify(result2));
}
/**
 * 동아리목록 시트의 교사명을 기준으로 교사명단 H열에 동아리명을 자동 채움
 * 한 교사가 여러 동아리 담당이면 콤마로 합침
 * 실행: Apps Script 편집기 → 이 함수 선택 → 실행 버튼
 */
function syncTeacherClubs() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var clubSheet = ss.getSheetByName('동아리목록');
  var teacherSheet = ss.getSheetByName('교사명단');
  
  if (!clubSheet || !teacherSheet) {
    Logger.log('시트를 찾을 수 없습니다.');
    return;
  }
  
  // 동아리목록에서 교사별 동아리 모음
  var clubData = clubSheet.getDataRange().getValues();
  var teacherToClubs = {};
  
  for (var i = 1; i < clubData.length; i++) {
    var clubName = String(clubData[i][0] || '').trim();
    var teacherName = String(clubData[i][1] || '').trim();
    if (!clubName || !teacherName) continue;
    
    if (!teacherToClubs[teacherName]) teacherToClubs[teacherName] = [];
    teacherToClubs[teacherName].push(clubName);
  }
  
  // 교사명단 순회하며 H열 업데이트
  var teacherData = teacherSheet.getDataRange().getValues();
  var updateCount = 0;
  var notFound = [];
  
  for (var i = 1; i < teacherData.length; i++) {
    var name = String(teacherData[i][1] || '').trim();
    if (!name) continue;
    
    var clubs = teacherToClubs[name];
    if (clubs && clubs.length > 0) {
      var clubStr = clubs.join(', ');
      var currentH = String(teacherData[i][7] || '').trim();
      if (currentH !== clubStr) {
        teacherSheet.getRange(i + 1, 8).setValue(clubStr);
        updateCount++;
        Logger.log('✅ ' + name + ' → ' + clubStr);
      }
    }
  }
  
  // 동아리목록에는 있지만 교사명단에 없는 교사 체크
  var teacherNames = teacherData.slice(1).map(function(row) { return String(row[1] || '').trim(); });
  for (var teacherName in teacherToClubs) {
    if (teacherNames.indexOf(teacherName) === -1) {
      notFound.push(teacherName);
    }
  }
  
  var msg = updateCount + '명의 동아리 정보가 업데이트되었습니다.';
  if (notFound.length > 0) {
    msg += '\n\n⚠️ 동아리목록에는 있지만 교사명단에 없는 교사:\n' + notFound.join(', ');
    Logger.log('⚠️ 미매칭: ' + notFound.join(', '));
  }
  
  Logger.log('=== 완료: ' + updateCount + '명 업데이트 ===');
  SpreadsheetApp.getUi().alert(msg);
}
/* ── 가입 안 한 교사 조회 ── */
function getUnregisteredTeachers(ss) {
  var sheet = findSheet(ss, SHEET_TEACHERS);
  if (!sheet) return { success: false, message: '교사명단 시트 없음' };
  
  var data = sheet.getDataRange().getValues();
  var unregistered = [];
  var registered = [];
  
  for (var i = 1; i < data.length; i++) {
    var tId = String(data[i][0] || '').trim();
    var tName = String(data[i][1] || '').trim();
    var role = String(data[i][3] || '').trim();
    var grade = String(data[i][4] || '').trim();
    var classNum = String(data[i][5] || '').trim();
    var assignments = String(data[i][6] || '').trim();
    var club = String(data[i][7] || '').trim();
    
    if (!tName) continue;
    if (role === 'admin' || role === 'captain') continue;
    
    var info = {
      name: tName,
      homeroomClass: (grade && classNum) ? grade + '학년 ' + classNum + '반' : '',
      hasHomeroom: !!(grade && classNum),
      hasSubject: !!assignments,
      hasClub: !!club,
      subjectInfo: '',
      clubInfo: club
    };
    
    if (assignments) {
      try {
        var subs = JSON.parse(assignments);
        info.subjectInfo = subs.map(function(s) { return s.subject; }).join(', ');
      } catch(e) {
        info.subjectInfo = assignments;
      }
    }
    
    if (tId) registered.push(info);
    else unregistered.push(info);
  }
  
  return {
    success: true,
    unregistered: unregistered,
    registered: registered,
    totalTeachers: unregistered.length + registered.length
  };
}

/* ── 과목 등록은 했지만 학생을 안 불러온 교사 조회 ── */
function getTeachersWithoutStudents(ss, payload) {
  var tSheet = findSheet(ss, SHEET_TEACHERS);
  var ssSheet = findSheet(ss, SHEET_SUBJECT_STUDENTS);
  if (!tSheet) return { success: false, message: '교사명단 시트 없음' };
  var sem = Number(payload && payload.semester) || getCurrentSemester_(ss);

  // 과목학생 시트에서 "과목|반"별로 학생이 등록됐는지 집합 생성
  var hasStudents = {}; // key: subject + '|' + classCode
  if (ssSheet) {
    var ssData = ssSheet.getDataRange().getValues();
    for (var i = 1; i < ssData.length; i++) {
      var subj = String(ssData[i][0] || '').trim();
      var cls = String(ssData[i][1] || '').trim();
            var sid = String(ssData[i][2] || '').trim();
      if (subj && cls && sid && Number(ssData[i][5] || 1) === sem) {
        hasStudents[subj + '|' + cls] = true;
      }
    }
  }

  // 교사명단 순회하며 assignments의 과목·반 중 학생 미등록인 것 추출
  var tData = tSheet.getDataRange().getValues();
  var result = [];
  for (var i = 1; i < tData.length; i++) {
    var tId = String(tData[i][0] || '').trim();
    var tName = String(tData[i][1] || '').trim();
    var role = String(tData[i][3] || '').trim();
    var assignRaw = String(tData[i][6] || '').trim();
    if (!tId || !tName) continue;          // 미가입(아이디 없음)은 제외
    if (role === 'admin' || role === 'captain') continue;
    if (!assignRaw) continue;              // 과목 미설정은 별도 섹션이라 제외

    var assigns;
    try { assigns = JSON.parse(assignRaw); } catch (e) { continue; }
    if (!assigns || !assigns.length) continue;

    var emptySlots = []; // [{subject, classCode}, ...]
    var subjectSet = {};
    assigns.forEach(function(a) {
      var subj = String(a.subject || '').trim();
      if (!subj) return;
      if (Number(a.semester || 1) !== sem) return;
      (a.classes || []).forEach(function(c) {
        var cls = String(c).trim();
        if (!cls) return;
        if (!hasStudents[subj + '|' + cls]) {
          emptySlots.push({ subject: subj, classCode: cls });
          subjectSet[subj] = true;
        }
      });
    });

    if (emptySlots.length > 0) {
      result.push({
        teacherId: tId,
        name: tName,
        subjects: Object.keys(subjectSet),   // 비어있는 과목명 목록 (헤더용)
        emptySlots: emptySlots,              // [{subject, classCode}]
        emptyCount: emptySlots.length
      });
    }
  }

  result.sort(function(a, b) { return b.emptyCount - a.emptyCount; });
  return { success: true, teachers: result, totalEmpty: result.length };
}

/* ── 특정 교사의 모든 과목 × 반별 등록 학생 현황 ── */
function getTeacherSubjectEnrollment(ss, payload) {
  try {
    var teacherId = String(payload.teacherId || '').trim();
    if (!teacherId) return { success: false, message: '교사 ID 필요' };
    var sem = Number(payload.semester) || getCurrentSemester_(ss);

    var tSheet = findSheet(ss, SHEET_TEACHERS);
    if (!tSheet) return { success: false, message: '교사명단 시트 없음' };

    // 교사 찾기
    var tData = tSheet.getDataRange().getValues();
    var teacherName = '', assignRaw = '';
    for (var i = 1; i < tData.length; i++) {
      if (String(tData[i][0] || '').trim() === teacherId) {
        teacherName = String(tData[i][1] || '').trim();
        assignRaw = String(tData[i][6] || '').trim();
        break;
      }
    }
    if (!assignRaw) return { success: true, teacherName: teacherName, subjects: [] };

    var assigns;
    try { assigns = JSON.parse(assignRaw); } catch (e) { return { success: false, message: 'assignments 파싱 오류' }; }

    // 과목학생 시트: subject|classCode -> [{studentId, name}]
    var ssSheet = findSheet(ss, SHEET_SUBJECT_STUDENTS);
    var enrollMap = {};
    if (ssSheet) {
      var ssData = ssSheet.getDataRange().getValues();
      for (var i = 1; i < ssData.length; i++) {
        var subj = String(ssData[i][0] || '').trim();
        var cls = String(ssData[i][1] || '').trim();
        var sid = String(ssData[i][2] || '').trim();
        var nm = String(ssData[i][3] || '').trim();
        if (!subj || !cls || !sid) continue;
        if (Number(ssData[i][5] || 1) !== sem) continue;
        var key = subj + '|' + cls;
        if (!enrollMap[key]) enrollMap[key] = [];
        enrollMap[key].push({ studentId: sid, name: nm });
      }
    }

    // 과목별 × 반별 구성
    var subjects = [];
    assigns.forEach(function(a) {
      var subj = String(a.subject || '').trim();
      if (!subj) return;
      if (Number(a.semester || 1) !== sem) return;
      var classes = [];
      var subjTotal = 0;
      (a.classes || []).forEach(function(c) {
        var cls = String(c).trim();
        if (!cls) return;
        var list = enrollMap[subj + '|' + cls] || [];
        // 번호순 정렬
        list.sort(function(x, y) { return parseInt(x.studentId) - parseInt(y.studentId); });
        subjTotal += list.length;
        classes.push({
          classCode: cls,
          count: list.length,
          students: list
        });
      });
      classes.sort(function(x, y) { return parseInt(x.classCode) - parseInt(y.classCode); });
      subjects.push({
        subject: subj,
        total: subjTotal,
        classes: classes
      });
    });

    return { success: true, teacherName: teacherName, subjects: subjects };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

/* ── 과목별 학생 등록 현황 (학년별, 관리자) ── */
function getSubjectEnrollmentOverview(ss, payload) {
  try {
    var grade = String(payload.grade || '').trim(); // '1','2','3'
    if (!grade) return { success: false, message: '학년 필요' };
    var sem = Number(payload.semester) || getCurrentSemester_(ss);

    // 1) 과목목록 시트에서 해당 학년 과목들
    var subSheet = findSheet(ss, SHEET_SUBJECTS);
    if (!subSheet) return { success: false, message: '과목목록 시트 없음' };
    var subData = subSheet.getDataRange().getValues();
    var subjectList = [];
    for (var i = 1; i < subData.length; i++) {
      var g = String(subData[i][0] || '').trim();
      var nm = String(subData[i][1] || '').trim();
      if (g === grade && nm && Number(subData[i][2] || 1) === sem) subjectList.push(nm);
    }

    // 2) 교사명단에서 과목명 -> 담당교사 이름 목록
    var tSheet = findSheet(ss, SHEET_TEACHERS);
    var teacherMap = {}; // subject -> [names]
    if (tSheet) {
      var tData = tSheet.getDataRange().getValues();
      for (var i = 1; i < tData.length; i++) {
        var tName = String(tData[i][1] || '').trim();
        var assignRaw = String(tData[i][6] || '').trim();
        if (!tName || !assignRaw) continue;
        var assigns;
        try { assigns = JSON.parse(assignRaw); } catch (e) { continue; }
        assigns.forEach(function(a) {
          var subj = String(a.subject || '').trim();
          if (!subj) return;
          if (Number(a.semester || 1) !== sem) return;
          if (!teacherMap[subj]) teacherMap[subj] = [];
          if (teacherMap[subj].indexOf(tName) === -1) teacherMap[subj].push(tName);
        });
      }
    }

    // 3) 과목학생 시트에서 과목 -> 반별 학생 명단
    var ssSheet = findSheet(ss, SHEET_SUBJECT_STUDENTS);
    var enrollMap = {}; // subject -> { classCode -> [{studentId,name}] }
    if (ssSheet) {
      var eData = ssSheet.getDataRange().getValues();
      for (var i = 1; i < eData.length; i++) {
        var subj = String(eData[i][0] || '').trim();
        var cls = String(eData[i][1] || '').trim();
        var sid = String(eData[i][2] || '').trim();
        var nm = String(eData[i][3] || '').trim();
        if (!subj || !cls || !sid) continue;
        if (Number(eData[i][5] || 1) !== sem) continue;
        if (!enrollMap[subj]) enrollMap[subj] = {};
        if (!enrollMap[subj][cls]) enrollMap[subj][cls] = [];
        enrollMap[subj][cls].push({ studentId: sid, name: nm });
      }
    }

    // 4) 과목별 조합
    var subjects = subjectList.map(function(subj) {
      var classesObj = enrollMap[subj] || {};
      var classes = [];
      var total = 0;
      Object.keys(classesObj).forEach(function(cls) {
        var list = classesObj[cls];
        list.sort(function(x, y) { return parseInt(x.studentId) - parseInt(y.studentId); });
        total += list.length;
        classes.push({ classCode: cls, count: list.length, students: list });
      });
      classes.sort(function(x, y) { return parseInt(x.classCode) - parseInt(y.classCode); });
      return {
        subject: subj,
        teachers: teacherMap[subj] || [],
        total: total,
        classes: classes
      };
    });

    return { success: true, grade: grade, subjects: subjects };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

function debugNoStudents() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1) 과목학생 시트 확인
  var ssSheet = findSheet(ss, SHEET_SUBJECT_STUDENTS);
  Logger.log('=== 과목학생 시트 ===');
  Logger.log('시트 찾음? ' + (ssSheet ? 'YES (' + ssSheet.getName() + ')' : 'NO'));
  if (ssSheet) {
    Logger.log('마지막 행: ' + ssSheet.getLastRow());
    var d = ssSheet.getDataRange().getValues();
    Logger.log('헤더: ' + JSON.stringify(d[0]));
    for (var i = 1; i < Math.min(d.length, 6); i++) {
      Logger.log('행' + i + ': ' + JSON.stringify(d[i]));
    }
  }

  // 2) hasStudents 집합 만들어보기
  var hasStudents = {};
  if (ssSheet) {
    var ssData = ssSheet.getDataRange().getValues();
    for (var i = 1; i < ssData.length; i++) {
      var subj = String(ssData[i][0] || '').trim();
      var cls = String(ssData[i][1] || '').trim();
      var sid = String(ssData[i][2] || '').trim();
      if (subj && cls && sid) hasStudents[subj + '|' + cls] = true;
    }
  }
  Logger.log('=== hasStudents 키 개수: ' + Object.keys(hasStudents).length + ' ===');
  Logger.log('키 샘플(최대10개): ' + JSON.stringify(Object.keys(hasStudents).slice(0, 10)));

  // 3) 조영환 선생님 assignments 확인
  var tSheet = findSheet(ss, SHEET_TEACHERS);
  var tData = tSheet.getDataRange().getValues();
  for (var i = 1; i < tData.length; i++) {
    if (String(tData[i][1]).trim() === '조영환') {
      Logger.log('=== 조영환 행 ===');
      Logger.log('아이디:' + tData[i][0] + ' / role:' + tData[i][3]);
      Logger.log('assignments(G열): ' + tData[i][6]);
      // 음악감상과비평 21,22가 hasStudents에 있는지
      Logger.log('음악감상과비평|21 있음? ' + !!hasStudents['음악감상과비평|21']);
      Logger.log('음악감상과비평|22 있음? ' + !!hasStudents['음악감상과비평|22']);
    }
  }
  // 실제 함수 호출 결과
  var r = getTeachersWithoutStudents(ss);
  Logger.log('=== 실제 함수 결과 ===');
  Logger.log('success: ' + r.success);
  Logger.log('teachers 수: ' + (r.teachers ? r.teachers.length : 'N/A'));
  if (r.message) Logger.log('message: ' + r.message);
  if (r.teachers && r.teachers.length > 0) {
    Logger.log('첫번째: ' + JSON.stringify(r.teachers[0]));
  }
}
/* ── 과목별 등록된 학생 목록 (명시적 추가 + 기록 작성 합집합) ── */
function getSubjectStudents(ss, payload) {
    var subject = String(payload.subject || '').trim();
  var classCode = String(payload.classCode || '').trim();
  if (!subject || !classCode) return { success: true, students: [] };
  var sem = Number(payload.semester) || getCurrentSemester_(ss);
  
  var studentMap = {}; // studentId -> {studentId, name, source}
  
  // 1) 명시적 추가 학생 (과목학생 시트)
  var subSheet = findSheet(ss, SHEET_SUBJECT_STUDENTS);
  if (subSheet) {
    var subData = subSheet.getDataRange().getValues();
    for (var i = 1; i < subData.length; i++) {
            if (String(subData[i][0] || '').trim() === subject &&
          String(subData[i][1] || '').trim() === classCode &&
          Number(subData[i][5] || 1) === sem) {
        var sid = String(subData[i][2] || '').trim();
        var nm = String(subData[i][3] || '').trim();
        if (sid && nm) {
          studentMap[sid] = { studentId: sid, name: nm, source: 'added' };
        }
      }
    }
  }
  
  // 2) 기록 작성 학생 (기록 시트)
  var myTid = String(payload.requesterId || payload.teacherId || '').trim().toLowerCase();
  var recSheet = findSheet(ss, SHEET_RECORDS);
  if (recSheet) {
    var recData = recSheet.getDataRange().getValues();
    for (var i = 1; i < recData.length; i++) {
            if (String(recData[i][3] || '').trim() === 'subject' &&
          String(recData[i][5] || '').trim() === subject &&
          Number(recData[i][13] || 1) === sem) {
        var sid = String(recData[i][1] || '').trim();
        var nm = String(recData[i][2] || '').trim();
        if (sid && sid.indexOf(classCode) === 0 && nm) {
          // 🆕 지정 교사 필터: 다른 교사가 지정된 기록만 있는 학생은 제외
          var assignedTid = String(recData[i][12] || '').trim().toLowerCase();
          if (assignedTid && myTid && assignedTid !== myTid) continue;
          if (!studentMap[sid]) {
            studentMap[sid] = { studentId: sid, name: nm, source: 'record' };
          }
        }
      }
    }
  }
  
  var students = Object.keys(studentMap).map(function(k) { return studentMap[k]; });
  students.sort(function(a, b) { return parseInt(a.studentId) - parseInt(b.studentId); });
  return { success: true, students: students };
}

/* ── 과목 학생 추가 화면용: 해당 반 전체 학생 + 등록 여부 ── */
function getAllStudentsForSubject(ss, payload) {
  var stuSheet = findSheet(ss, SHEET_STUDENTS);
  if (!stuSheet) return { success: false, message: '학생명단 시트 없음' };
  
    var subject = String(payload.subject || '').trim();
  var classCode = String(payload.classCode || '').trim();
  var sem = Number(payload.semester) || getCurrentSemester_(ss);
  
  // 기존 등록된 학생 ID 맵 (명시적 추가 + 기록 작성)
  var registered = {};
  var subSheet = findSheet(ss, SHEET_SUBJECT_STUDENTS);
  if (subSheet) {
    var subData = subSheet.getDataRange().getValues();
    for (var i = 1; i < subData.length; i++) {
            if (String(subData[i][0] || '').trim() === subject &&
          String(subData[i][1] || '').trim() === classCode &&
          Number(subData[i][5] || 1) === sem) {
        registered[String(subData[i][2] || '').trim()] = 'added';
      }
    }
  }
  var recSheet = findSheet(ss, SHEET_RECORDS);
  if (recSheet) {
    var recData = recSheet.getDataRange().getValues();
    for (var i = 1; i < recData.length; i++) {
            if (String(recData[i][3] || '').trim() === 'subject' &&
          String(recData[i][5] || '').trim() === subject &&
          Number(recData[i][13] || 1) === sem) {
        var sid = String(recData[i][1] || '').trim();
        if (sid && sid.indexOf(classCode) === 0) {
          if (!registered[sid]) registered[sid] = 'record';
        }
      }
    }
  }
  
  // 해당 반 전체 학생
  var stuData = stuSheet.getDataRange().getValues();
  var targetGrade = classCode.substring(0, 1);
  var targetClass = String(parseInt(classCode.substring(1) || '0'));
  var students = [];
  for (var i = 1; i < stuData.length; i++) {
    var g = String(stuData[i][0] || '').trim();
    var c = String(stuData[i][1] || '').trim();
    var n = String(stuData[i][2] || '').trim();
    var name = String(stuData[i][3] || '').trim();
    if (!g || !c || !n || !name) continue;
    if (g !== targetGrade || c !== targetClass) continue;
    var sid = g + c + (n.length < 2 ? '0' + n : n);
    students.push({
      studentId: sid,
      grade: g,
      classNum: c,
      number: n,
      name: name,
      registeredSource: registered[sid] || ''
    });
  }
  students.sort(function(a, b) { return parseInt(a.studentId) - parseInt(b.studentId); });
  return { success: true, students: students };
}

/* ── 학생들을 과목에 일괄 추가 ── */
function addStudentsToSubject(ss, payload) {
  var sheet = findSheet(ss, SHEET_SUBJECT_STUDENTS);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_SUBJECT_STUDENTS);
        sheet.appendRow(['subject', 'classCode', 'studentId', 'name', 'addedAt', 'semester']);
  }
  
  var subject = String(payload.subject || '').trim();
  var classCode = String(payload.classCode || '').trim();
  var sem = Number(payload.semester) || getCurrentSemester_(ss);
  var studentIds = payload.studentIds || [];
  if (!subject || !classCode || studentIds.length === 0) {
    return { success: false, message: '과목명·반코드·학생 목록이 필요합니다.' };
  }
  
  // 학생명단에서 학번→이름 맵
  var stuSheet = findSheet(ss, SHEET_STUDENTS);
  var nameMap = {};
  if (stuSheet) {
    var stuData = stuSheet.getDataRange().getValues();
    for (var i = 1; i < stuData.length; i++) {
      var g = String(stuData[i][0] || '').trim();
      var c = String(stuData[i][1] || '').trim();
      var n = String(stuData[i][2] || '').trim();
      if (!g || !c || !n) continue;
      var sid = g + c + (n.length < 2 ? '0' + n : n);
      nameMap[sid] = String(stuData[i][3] || '').trim();
    }
  }
  
  // 이미 등록된 학생은 스킵
  var data = sheet.getDataRange().getValues();
  var existing = {};
  for (var i = 1; i < data.length; i++) {
        if (String(data[i][0] || '').trim() === subject &&
        String(data[i][1] || '').trim() === classCode &&
        Number(data[i][5] || 1) === sem) {
      existing[String(data[i][2] || '').trim()] = true;
    }
  }
  
  var addedCount = 0;
  var now = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
  for (var s = 0; s < studentIds.length; s++) {
    var sid = String(studentIds[s]).trim();
    if (existing[sid]) continue;
    var name = nameMap[sid] || '';
    sheet.appendRow([subject, classCode, sid, name, now, sem]);
    addedCount++;
  }
  
    // 🆕 가져온 반이 이 교사의 해당 학기 배정에 없으면 자동 추가
  try {
    var tid = String(payload.requesterId || '').trim();
    var tSheet = findSheet(ss, SHEET_TEACHERS);
    if (tid && tSheet) {
      var td = tSheet.getDataRange().getValues();
      for (var r = 1; r < td.length; r++) {
        if (String(td[r][0] || '').trim() !== tid) continue;
        var arr = []; try { arr = td[r][6] ? JSON.parse(td[r][6]) : []; } catch (e) { arr = []; }
        var hit = false, changed = false;
        arr.forEach(function(a) {
          if (a.subject === subject && Number(a.semester || 1) === sem) {
            hit = true;
            a.classes = a.classes || [];
            if (a.classes.map(String).indexOf(classCode) === -1) { a.classes.push(classCode); a.classes.sort(); changed = true; }
          }
        });
        if (!hit) { arr.push({ subject: subject, classes: [classCode], semester: sem }); changed = true; }
        if (changed) tSheet.getRange(r + 1, 7).setValue(JSON.stringify(arr));
        break;
      }
    }
  } catch (e) {}
  return { success: true, added: addedCount };
}

/* ── 과목학생에서 학생 제거 (교사가 잘못 가져온 학생만) ── */
function removeStudentFromSubject(ss, payload) {
  try {
    var subject = String(payload.subject || '').trim();
    var classCode = String(payload.classCode || '').trim();
    var studentId = String(payload.studentId || '').trim();
    if (!subject || !classCode || !studentId) {
      return { success: false, message: '필수 정보 누락' };
    }

    var sheet = findSheet(ss, SHEET_SUBJECT_STUDENTS);
    if (!sheet) return { success: false, message: '과목학생 시트 없음' };

    var data = sheet.getDataRange().getValues();
    // 뒤에서부터 삭제(행 인덱스 밀림 방지)
    for (var i = data.length - 1; i >= 1; i--) {
      var subj = String(data[i][0] || '').trim();
      var cls = String(data[i][1] || '').trim();
      var sid = String(data[i][2] || '').trim();
            var rowSem = Number(data[i][5] || 1), wantSem = Number(payload.semester) || getCurrentSemester_(ss);
      if (subj === subject && cls === classCode && sid === studentId && rowSem === wantSem) {
        sheet.deleteRow(i + 1);
        return { success: true, message: '제거 완료' };
      }
    }
    return { success: false, message: '해당 학생을 찾을 수 없습니다' };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

/* ── [1회성] 기존 기록에 semester 채우기 ── */
function migrateSemesterColumn() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = findSheet(ss, SHEET_RECORDS);
  if (!sheet) { Logger.log('기록 시트 없음'); return; }

  var lastRow = sheet.getLastRow();
  if (lastRow < 1) { Logger.log('데이터 없음'); return; }

  // N1 헤더
  sheet.getRange(1, 14).setValue('semester');

  if (lastRow < 2) { Logger.log('헤더만 있음, 데이터 없음'); return; }

  // D열(categoryId) 전체 읽기
  var cats = sheet.getRange(2, 4, lastRow - 1, 1).getValues();
  var out = [];
  var cntSubject = 0, cntOther = 0;
  for (var i = 0; i < cats.length; i++) {
    var cat = String(cats[i][0] || '').trim();
    if (cat === 'subject') { out.push([1]); cntSubject++; }
    else { out.push([0]); cntOther++; }
  }

  // N2:N(끝) 한 번에 기록
  sheet.getRange(2, 14, out.length, 1).setValues(out);

  Logger.log('마이그레이션 완료 — 교과(semester=1): ' + cntSubject + '건 / 기타(semester=0): ' + cntOther + '건 / 총 ' + out.length + '행');
}

function testRecordFilter2() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = findSheet(ss, SHEET_RECORDS);
  var data = sheet.getDataRange().getValues();

  // M열(지정교사)이 채워진 교과 기록을 최대 15개 찾아 표시
  Logger.log('■ 지정교사(M열)가 있는 교과 기록 샘플');
  Logger.log('────────────────────────');
  var cnt = 0;
  for (var i = 1; i < data.length && cnt < 15; i++) {
    if (String(data[i][3]||'').trim()==='subject') {
      var mval = String(data[i][12]||'').trim();
      if (mval) {
        cnt++;
        Logger.log(data[i][5] + ' | 학번 ' + data[i][1] + ' ' + data[i][2] + ' | 지정교사: ' + mval);
      }
    }
  }
  if (cnt===0) Logger.log('지정교사가 채워진 교과 기록이 없습니다.');
  Logger.log('────────────────────────');
  Logger.log('위 목록에서 [같은 과목·같은 반을 여러 교사가 담당하면서, M열 지정교사가 다른] 케이스를 찾으면 그걸로 테스트합니다.');
}

function testRecordFilter3() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var targetSid = '1210';      // 박하은
  var targetSubject = '통합과학';

  // 통합과학 12반 담당 4명 (id → 이름)
  var teachers = [
    {id:'es0821', name:'김윤식'},
    {id:'nkysya', name:'남궁광석'},
    {id:'aroha1', name:'강병모'},
    {id:'swl9999', name:'이산우'}
  ];

  teachers.forEach(function(t){
    // 각 교사로 getAllRecords 호출 (subject 역할, 통합과학 담당 반 전체)
    var r = getAllRecords(ss, {
      studentId: t.id,
      requesterId: t.id,
      role: 'subject',
      subjectClasses: ['11','12','13','14','15']  // 통합과학 담당 반
    });
    var recs = (r.records||[]).filter(function(x){
      return String(x.studentId).trim()===targetSid &&
             String(x.subject||'').trim()===targetSubject;
    });
    Logger.log('▶ ' + t.id + '(' + t.name + ') 조회 → 박하은 통합과학 기록: ' + recs.length + '건');
    recs.forEach(function(x){
      Logger.log('    · "' + (x.title||x.subject) + '" | 지정교사(M): ' + (x.assignedTeacherId||'(없음)'));
    });
  });
}

function testNormalize() {
  Logger.log('normalizeId("es0821") = "' + normalizeId('es0821') + '"');
  Logger.log('normalizeId("nkysya") = "' + normalizeId('nkysya') + '"');
  Logger.log('normalizeId("aroha1") = "' + normalizeId('aroha1') + '"');
}

/* ── 교사 접속 로그 기록 ── */
function logTeacherAccess(ss, userId) {
  try {
    var uid = String(userId || '').trim();
    if (!uid) return;
    var tSheet = findSheet(ss, SHEET_TEACHERS);
    if (!tSheet) return;
    var tData = tSheet.getDataRange().getValues();
    var name = '', role = '';
    for (var i = 1; i < tData.length; i++) {
      if (String(tData[i][0] || '').trim() === uid) {
        name = String(tData[i][1] || '').trim();
        role = String(tData[i][3] || '').trim();
        break;
      }
    }
    if (role !== 'teacher' && role !== 'career') return; // 교사만 기록

    var logSheet = ss.getSheetByName('접속로그');
    if (!logSheet) {
      logSheet = ss.insertSheet('접속로그');
      logSheet.appendRow(['timestamp', 'userId', 'name', 'role']);
    }
    logSheet.appendRow([new Date(), uid, name, role]);
  } catch (e) { /* 로그 실패는 무시 (로그인 자체를 막으면 안 됨) */ }
}

/* ── 교사별 접속 현황 (관리자) ── */
function getTeacherAccessStats(ss) {
  try {
    // 1) 접속로그 집계: userId -> {count, last}
    var logMap = {};
    var logSheet = ss.getSheetByName('접속로그');
    if (logSheet) {
      var lData = logSheet.getDataRange().getValues();
      for (var i = 1; i < lData.length; i++) {
        var uid = String(lData[i][1] || '').trim();
        if (!uid) continue;
        var ts = lData[i][0];
        if (!logMap[uid]) logMap[uid] = { count: 0, last: null };
        logMap[uid].count++;
        if (!logMap[uid].last || ts > logMap[uid].last) logMap[uid].last = ts;
      }
    }

    // 2) 가입 교사 전체와 병합
    var tSheet = findSheet(ss, SHEET_TEACHERS);
    if (!tSheet) return { success: false, message: '교사명단 시트 없음' };
    var tData = tSheet.getDataRange().getValues();
    var teachers = [];
    for (var i = 1; i < tData.length; i++) {
      var tId = String(tData[i][0] || '').trim();
      var tName = String(tData[i][1] || '').trim();
      var role = String(tData[i][3] || '').trim();
      if (!tId || !tName) continue;
      if (role !== 'teacher' && role !== 'career') continue;
      var st = logMap[tId] || { count: 0, last: null };
      teachers.push({
        teacherId: tId,
        name: tName,
        count: st.count,
        last: st.last ? Utilities.formatDate(new Date(st.last), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') : ''
      });
    }
    // 접속 없음 먼저, 그다음 최근 접속순
    teachers.sort(function(a, b) {
      if (a.count === 0 && b.count > 0) return -1;
      if (a.count > 0 && b.count === 0) return 1;
      return (b.last || '').localeCompare(a.last || '');
    });
    var neverCount = teachers.filter(function(t) { return t.count === 0; }).length;
    return { success: true, teachers: teachers, neverCount: neverCount };
  } catch (e) {
    return { success: false, message: e.message };
  }
}
/* ── [2학기 세팅] 스테이징 시트 → 실제 시트 반영 (재실행 안전) ── */
function migrateSemester2() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var log = [];
  var stSubj = ss.getSheetByName('과목목록_2학기');
  var stAssign = ss.getSheetByName('교사배정_2학기');
  var stRoster = ss.getSheetByName('수강명단_2학기');
  var stTeach = ss.getSheetByName('교사추가');
  if (!stSubj || !stAssign || !stRoster) { Logger.log('스테이징 시트(과목목록_2학기/교사배정_2학기/수강명단_2학기)를 먼저 가져오세요.'); return; }

  // ── 1) 과목목록: semester 열(C) + 2학기 과목 추가 ──
  var subSheet = findSheet(ss, SHEET_SUBJECTS);
  if (String(subSheet.getRange(1, 3).getValue() || '').trim() !== 'semester') subSheet.getRange(1, 3).setValue('semester');
  var sd = subSheet.getDataRange().getValues();
  var filled = 0;
  for (var i = 1; i < sd.length; i++) {
    if (sd[i][1] && (sd[i][2] === '' || sd[i][2] === null)) { subSheet.getRange(i + 1, 3).setValue(1); filled++; }
  }
  sd = subSheet.getDataRange().getValues();
  var subjKey = {};
  for (var i = 1; i < sd.length; i++) subjKey[String(sd[i][0]) + '|' + String(sd[i][1]).trim() + '|' + String(sd[i][2] || 1)] = true;
  var stS = stSubj.getDataRange().getValues(), addS = [], fullSubjects = {};
  for (var i = 1; i < stS.length; i++) {
    var g = String(stS[i][0]).trim(), s = String(stS[i][1]).trim(), typ = String(stS[i][3]).trim();
    if (!g || !s) continue;
    if (typ === '전체') fullSubjects[g + '|' + s] = true;
    if (!subjKey[g + '|' + s + '|2']) { addS.push([Number(g), s, 2]); subjKey[g + '|' + s + '|2'] = true; }
  }
  if (addS.length) subSheet.getRange(subSheet.getLastRow() + 1, 1, addS.length, 3).setValues(addS);
  log.push('과목목록: 기존 ' + filled + '행 semester=1 채움, 2학기 과목 ' + addS.length + '개 추가');

  // ── 2) 교사추가: 교사명단에 없는 선생님 행 추가 ──
  var tSheet = findSheet(ss, SHEET_TEACHERS);
  var td = tSheet.getDataRange().getValues();
  var nameRow = {};
  for (var i = 1; i < td.length; i++) { var nm = String(td[i][1] || '').trim(); if (nm && nameRow[nm] === undefined) nameRow[nm] = i; }
  var addedT = [];
  if (stTeach) {
    var tt = stTeach.getDataRange().getValues();
    for (var i = 1; i < tt.length; i++) {
      var nm = String(tt[i][0] || '').trim(); if (!nm || nameRow[nm] !== undefined) continue;
      tSheet.appendRow(['', nm, '', '', tt[i][1] || '', tt[i][2] || '', '', tt[i][3] || '']);
      addedT.push(nm);
    }
    if (addedT.length) { td = tSheet.getDataRange().getValues(); nameRow = {}; for (var i = 1; i < td.length; i++) { var nm2 = String(td[i][1] || '').trim(); if (nm2 && nameRow[nm2] === undefined) nameRow[nm2] = i; } }
  }
  log.push('교사추가: ' + (addedT.length ? addedT.join(', ') : '없음'));

  // ── 3) 교사명단 G열: 2학기 배정(semester:2) 반영 ──
  var sa = stAssign.getDataRange().getValues();
  var byTeacher = {}, classesOfSubj = {};
  for (var i = 1; i < sa.length; i++) {
    var nm = String(sa[i][0] || '').trim(), g = String(sa[i][1]).trim(), s = String(sa[i][2] || '').trim();
    var cls = String(sa[i][3] || '').split(',').map(function(c) { return c.trim(); }).filter(Boolean);
    if (!nm || !s || !cls.length) continue;
    if (!byTeacher[nm]) byTeacher[nm] = [];
    byTeacher[nm].push({ subject: s, classes: cls, semester: 2 });
    var k = g + '|' + s; if (!classesOfSubj[k]) classesOfSubj[k] = {};
    cls.forEach(function(c) { classesOfSubj[k][c] = true; });
  }
  var okT = 0, missT = [];
  Object.keys(byTeacher).forEach(function(nm) {
    var r = nameRow[nm];
    if (r === undefined) { missT.push(nm); return; }
    var raw = String(td[r][6] || '').trim(), arr = [];
    if (raw) { try { arr = JSON.parse(raw); } catch (e) { arr = []; } }
    arr = arr.filter(function(a) { return Number(a.semester || 1) !== 2; }); // 기존 2학기분 제거(재실행 안전)
    arr = arr.concat(byTeacher[nm]);
    tSheet.getRange(r + 1, 7).setValue(JSON.stringify(arr));
    okT++;
  });
  log.push('교사배정: ' + okT + '명 반영' + (missT.length ? ' / 교사명단에 없음: ' + missT.join(', ') : ''));

  // ── 4) 과목학생: semester 열(F) + 2학기 수강생 ──
  var ssSheet = findSheet(ss, SHEET_SUBJECT_STUDENTS);
  if (!ssSheet) { ssSheet = ss.insertSheet(SHEET_SUBJECT_STUDENTS); ssSheet.appendRow(['subject', 'classCode', 'studentId', 'name', 'addedAt', 'semester']); }
  if (String(ssSheet.getRange(1, 6).getValue() || '').trim() !== 'semester') ssSheet.getRange(1, 6).setValue('semester');
  var ed = ssSheet.getDataRange().getValues(), filled2 = 0;
  for (var i = 1; i < ed.length; i++) {
    if (ed[i][0] && (ed[i][5] === '' || ed[i][5] === null || ed[i][5] === undefined)) { ssSheet.getRange(i + 1, 6).setValue(1); filled2++; }
  }
  ed = ssSheet.getDataRange().getValues();
  var exist = {};
  for (var i = 1; i < ed.length; i++) exist[String(ed[i][0]).trim() + '|' + String(ed[i][1]).trim() + '|' + String(ed[i][2]).trim() + '|' + String(ed[i][5] || 1)] = true;
  var now = new Date(), addR = [];
  function push(s, c, sid, nm) { var k = s + '|' + c + '|' + sid + '|2'; if (exist[k]) return; exist[k] = true; addR.push([s, c, sid, nm, now, 2]); }
  // 4-a) 명단 과목
  var rd = stRoster.getDataRange().getValues(), nRoster = 0;
  for (var i = 1; i < rd.length; i++) {
    var s = String(rd[i][0] || '').trim(), c = String(rd[i][1] || '').trim(), sid = String(rd[i][2] || '').trim(), nm = String(rd[i][3] || '').trim();
    if (!s || !c || !sid) continue;
    push(s, c, sid, nm); nRoster++;
  }
  // 4-b) 전체 과목: 교사 배정 반의 학생명단 전원
  var stuSheet = findSheet(ss, SHEET_STUDENTS), stuByClass = {};
  var sdt = stuSheet.getDataRange().getValues();
  for (var i = 1; i < sdt.length; i++) {
    var g = String(sdt[i][0] || '').trim(), c = String(sdt[i][1] || '').trim(), n = String(sdt[i][2] || '').trim(), nm = String(sdt[i][3] || '').trim();
    if (!g || !c || !n) continue;
    var cc = g + c, sid = cc + (n.length < 2 ? '0' + n : n);
    if (!stuByClass[cc]) stuByClass[cc] = [];
    stuByClass[cc].push({ sid: sid, name: nm });
  }
  var nFull = 0;
  Object.keys(fullSubjects).forEach(function(k) {
    var s = k.split('|')[1], clsMap = classesOfSubj[k] || {};
    Object.keys(clsMap).forEach(function(c) {
      (stuByClass[c] || []).forEach(function(st) { push(s, c, st.sid, st.name); nFull++; });
    });
  });
  if (addR.length) ssSheet.getRange(ssSheet.getLastRow() + 1, 1, addR.length, 6).setValues(addR);
  log.push('과목학생: 기존 ' + filled2 + '행 semester=1 채움, 2학기 ' + addR.length + '행 추가 (명단 ' + nRoster + ' / 전체과목 ' + nFull + ' 중 신규)');

  // ── 5) 설정: current_semester (없으면 1로 생성) ──
  var setSheet = findSheet(ss, '설정');
  if (setSheet) {
    var sv = setSheet.getDataRange().getValues(), found = false;
    for (var i = 0; i < sv.length; i++) if (String(sv[i][0]).trim() === 'current_semester') { found = true; break; }
    if (!found) setSheet.appendRow(['current_semester', 1]);
    log.push('설정: current_semester ' + (found ? '이미 있음' : '=1 생성'));
  } else log.push('설정 시트 없음 — current_semester 수동 추가 필요');

  Logger.log(log.join('\n'));
}
/* ── 설정값 읽기 (A열=키, B열=값) ── */
function readSetting_(ss, key) {
  var sh = findSheet(ss, '설정');
  if (!sh) return '';
  var d = sh.getDataRange().getValues();
  for (var i = 0; i < d.length; i++) if (String(d[i][0]).trim() === key) return String(d[i][1] || '').trim();
  return '';
}

/* ── 현재 학기: override 있으면 그 값, 없으면 전환일 기준 자동 ── */
function getCurrentSemester_(ss) {
  var ov = readSetting_(ss, 'current_semester_override');
  if (ov === '1' || ov === '2') return Number(ov);
  var sw = readSetting_(ss, 'semester_switch_date') || '2026-08-30';
  if (!/^\d{4}-\d{2}-\d{2}$/.test(sw)) {
    var d = new Date(sw);
    sw = isNaN(d.getTime()) ? '2026-08-30' : Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd');
  }
  var today = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
  return today >= sw ? 2 : 1;
}

/* ── 앱 설정 (공개 API) ── */
function getAppConfig(ss) {
  return { success: true, currentSemester: getCurrentSemester_(ss), switchDate: readSetting_(ss, 'semester_switch_date') || '2026-08-30' };
}
function testSemester() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Logger.log('현재 학기: ' + getCurrentSemester_(ss));
  Logger.log('override: "' + readSetting_(ss, 'current_semester_override') + '" / switch: "' + readSetting_(ss, 'semester_switch_date') + '"');
  var r = getSubjectsByClass(ss, '11', null, '1101');
  Logger.log('1학년1반(1101) 과목 ' + r.subjects.length + '개: ' + r.subjects.map(function(s){ return s.subject; }).join(', '));
}
function checkStaging() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var names = ['과목목록_2학기', '교사배정_2학기', '수강명단_2학기', '교사추가'];
  names.forEach(function(n) {
    var sh = ss.getSheetByName(n);
    Logger.log(n + ': ' + (sh ? (sh.getLastRow() - 1) + '행' : '❌ 없음'));
  });
  var dup = ss.getSheets().map(function(s) { return s.getName(); }).filter(function(n) { return n.indexOf('_2학기') !== -1 || n.indexOf('교사추가') !== -1; });
  Logger.log('관련 시트 전체: ' + dup.join(' | '));
}
/* ── [1회성] 과목목록 D열 type(전체/선택) 세팅 ── */
function setSubjectTypes() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = findSheet(ss, SHEET_SUBJECTS);
  var FULL2 = ['문학','대수','영어1','스포츠생활1','독서와작문','미적분1','영어2','스포츠생활2'];
  var FULL3 = ['스포츠생활','환경'];
  sh.getRange(1, 4).setValue('type');
  var d = sh.getDataRange().getValues(), out = [], cntF = 0, cntS = 0;
  for (var i = 1; i < d.length; i++) {
    var g = String(d[i][0]).trim(), s = String(d[i][1] || '').trim();
    var full = (g === '1') || (g === '2' && FULL2.indexOf(s) !== -1) || (g === '3' && FULL3.indexOf(s) !== -1);
    out.push([s ? (full ? '전체' : '선택') : '']);
    if (s) full ? cntF++ : cntS++;
  }
  if (out.length) sh.getRange(2, 4, out.length, 1).setValues(out);
  Logger.log('과목목록 type 세팅: 전체 ' + cntF + ' / 선택 ' + cntS);
}
var PING_APP_NAME = 'chante-diary';
var PING_VERSION = '1';
var PING_SHEET_ID = '';

function ping_() {
  var out = { ok: true, app: PING_APP_NAME, version: PING_VERSION, ts: new Date().toISOString() };
  try {
    var ss = pingFindSpreadsheet_();
    if (!ss) throw new Error('스프레드시트를 찾지 못함 — PING_SHEET_ID를 지정하세요');
    var sheets = ss.getSheets();
    var best = sheets[0], total = 0;
    for (var s = 0; s < sheets.length; s++) {
      var n = sheets[s].getLastRow();
      total += n;
      if (n > best.getLastRow()) best = sheets[s];
    }
    if (total === 0) throw new Error('모든 시트가 비어 있음 (' + sheets.length + '개)');
    out.data = { sheet: best.getName(), rows: best.getLastRow(), sheets: sheets.length };
  } catch (err) {
    out.ok = false;
    out.error = String(err && err.message ? err.message : err);
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function pingFindSpreadsheet_() {
  if (PING_SHEET_ID) return SpreadsheetApp.openById(PING_SHEET_ID);
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  var names = ['SPREADSHEET_ID', 'SHEET_ID', 'SS_ID', 'SPREADSHEET_KEY', 'SHEET_KEY'];
  for (var i = 0; i < names.length; i++) {
    var v = this[names[i]];
    if (typeof v === 'string' && v.length > 20) return SpreadsheetApp.openById(v);
  }
  var props = PropertiesService.getScriptProperties();
  for (var j = 0; j < names.length; j++) {
    var p = props.getProperty(names[j]);
    if (p && p.length > 20) return SpreadsheetApp.openById(p);
  }
  return null;
}
/* ── 교사 기록 정리 저장 (학생 원본 보존, O열에 정리본 JSON) ── */
function saveTeacherEdit(ss, payload) {
  try {
    var recordId = String(payload.recordId || '').trim();
    var me = String(payload.requesterId || '').trim();
    if (!recordId || !me) return { success: false, message: '필수 정보 누락' };
    var sheet = findSheet(ss, SHEET_RECORDS);
    if (!sheet) return { success: false, message: '기록 시트 없음' };
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() !== recordId) continue;
      if (String(data[i][3] || '').trim() !== 'subject') return { success: false, message: '교과 기록만 정리할 수 있습니다.' };
      var assigned = String(data[i][12] || '').trim().toLowerCase();
      if (assigned && assigned !== me.toLowerCase()) return { success: false, message: '이 기록은 다른 선생님이 지정된 기록입니다.' };
      if (String(sheet.getRange(1, 15).getValue() || '').trim() !== 'teacherEdit') sheet.getRange(1, 15).setValue('teacherEdit');
      if (payload.reset) {
        sheet.getRange(i + 1, 15).setValue('');
        return { success: true, teacherEdit: null };
      }
      var te = {
        unit: String(payload.unit || '').trim(),
        learned: String(payload.learned || '').trim(),
        by: me,
        byName: String(payload.teacherName || '').trim(),
        at: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm')
      };
      if (!te.learned) return { success: false, message: '내용이 비어 있습니다.' };
      sheet.getRange(i + 1, 15).setValue(JSON.stringify(te));
      return { success: true, teacherEdit: te };
    }
    return { success: false, message: '기록을 찾을 수 없습니다.' };
  } catch (e) {
    return { success: false, message: e.message };
  }
}
function testJeonRecords() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tid = 'jjj6270', subject = '통합사회2', cls = '12';

  // 1) 시트에 실제로 있는 기록
  var d = findSheet(ss, SHEET_RECORDS).getDataRange().getValues(), raw = [];
  for (var i = 1; i < d.length; i++) {
    if (String(d[i][3]).trim() === 'subject' && String(d[i][5] || '').trim() === subject && String(d[i][1]).trim().indexOf(cls) === 0)
      raw.push(d[i][1] + ' ' + d[i][2] + ' | 학기 ' + d[i][13] + ' | 지정 ' + (d[i][12] || '없음'));
  }
  Logger.log('① 시트의 1-2반 ' + subject + ' 기록: ' + raw.length + '건');
  raw.slice(0, 5).forEach(function(x) { Logger.log('   ' + x); });

  // 2) 선생님 배정
  var td = findSheet(ss, SHEET_TEACHERS).getDataRange().getValues(), assign = '';
  for (var i = 1; i < td.length; i++) if (String(td[i][0]).trim() === tid) { assign = String(td[i][6] || ''); break; }
  Logger.log('② 배정: ' + assign);
  var sc = []; try { JSON.parse(assign).forEach(function(a) { sc = sc.concat(a.classes || []); }); } catch (e) {}

  // 3) 앱과 똑같은 방식으로 조회
  var r = getAllRecords(ss, { role: 'subject', grade: '', classNum: '', homeroomClass: '', subjectClasses: sc, studentId: tid, requesterId: tid });
  var hit = (r.records || []).filter(function(x) { return String(x.subject) === subject && String(x.studentId).indexOf(cls) === 0; });
  Logger.log('③ 앱 조회 결과 전체 ' + (r.records || []).length + '건 / 그중 1-2반 ' + subject + ': ' + hit.length + '건');
  hit.slice(0, 5).forEach(function(x) { Logger.log('   ' + x.studentId + ' ' + x.name + ' | 학기 ' + x.semester); });
}