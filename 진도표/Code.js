const SHEET_ID = _resolveSheetId_();
// SHEET_ID 자동 연결: 스크립트 속성 → 대시보드가 드라이브에 남긴 연결 파일 → 없으면 setup 화면
function _resolveSheetId_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SHEET_ID');
  if (id) return id;
  try {
    var it = DriveApp.getFilesByName('홍쌤교실시스템_SHEET_ID');
    if (it.hasNext()) {
      id = String(it.next().getBlob().getDataAsString() || '').trim();
      if (/^[a-zA-Z0-9_-]{20,}$/.test(id)) { props.setProperty('SHEET_ID', id); return id; }
    }
  } catch (e) {}
  return '';
}

// 이 앱의 배포 URL을 시스템설정 '바로가기_*' 키에 자동 기록 → 대시보드 메뉴가 읽어 자동 연결
function _registerAppUrl_(key) {
  try {
    var cache = CacheService.getScriptCache();
    var ck = 'appUrlReg_' + key;
    if (cache && cache.get(ck)) return;
    var url = '';
    try { url = ScriptApp.getService().getUrl() || ''; } catch (e) { return; }
    if (!url || url.indexOf('/dev') >= 0) return;  // 게시된 /exec 주소만 기록
    var sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName('시스템설정');
    if (!sh) return;
    var last = Math.max(sh.getLastRow(), 1);
    var data = sh.getRange(1, 1, last, 2).getValues();
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]).trim() === key) {
        if (String(data[i][1]).trim() !== url) sh.getRange(i + 1, 2).setValue(url);
        if (cache) cache.put(ck, '1', 21600);
        return;
      }
    }
    sh.appendRow([key, url]);
    if (cache) cache.put(ck, '1', 21600);
  } catch (e) {}
}

function doGet() {
  if (!SHEET_ID) return _setupPage_();
  _registerAppUrl_('바로가기_진도표');
  try { StudentAuth.registerAppUrl('진도표', ScriptApp.getService().getUrl()); } catch(_) {}
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('진도표 관리')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// PWA(Pages) 프론트에서 google.script.run 어댑터로 호출 — text/plain {fn,args} → {ok,result|error}
var RPC_WHITELIST = ['bulkChangeLessons','bulkCompleteDay','bulkFillPlanned','createGroup','createPlan','deleteGroup','deleteMovedInLesson','deletePlan','deleteSemester','deleteSyllabusCheck','generateAndApplySchedule','getClassList','getGroups','getPlanList','getSemesterList','getSyllabusData','getSyllabusPlanById','getTimetableList','renamePlan','saveMovedInLesson','saveSylClassList','saveSyllabusCheck','saveSyllabusPlan','saveSyllabusPlanById','setPrimaryPlan','updateGroup','verifyTeacher','getDayOverrides','saveDayOverride','deleteDayOverride'];
function doPost(e) {
  var out;
  try {
    var req = JSON.parse(e.postData.contents);
    if (RPC_WHITELIST.indexOf(req.fn) < 0) throw new Error('허용되지 않은 함수: ' + req.fn);
    // verifyTeacher(로그인) 외 모든 호출은 토큰 필요 — 공개 웹앱이라 비번 게이트 서버 강제
    if (req.fn !== 'verifyTeacher' && !_pgTokOk_(req.token)) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: '로그인이 필요해요', needAuth: true })).setMimeType(ContentService.MimeType.JSON);
    }
    var fn = globalThis[req.fn];
    if (typeof fn !== 'function') throw new Error('함수를 찾을 수 없음: ' + req.fn);
    out = { ok: true, result: fn.apply(null, req.args || []) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function _getSysSetting(key) {
  try {
    var sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName('시스템설정');
    if (!sh || sh.getLastRow() < 2) return '';
    var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][0]).trim() === key) return String(rows[i][1] || '').trim();
    }
    return '';
  } catch(e) { return ''; }
}

function verifyTeacher(password) {
  try {
    // 시스템설정 '교사비밀번호' 키 우선, 없으면 학생명부 F2 폴백
    var pw = _getSysSetting('교사비밀번호');
    if (!pw) return { success: false, message: '비밀번호가 설정되어 있지 않습니다. 시스템설정 시트를 확인하세요.' };
    if (String(password).trim() === pw) return { success: true, token: _pgIssueToken_() };
    return { success: false, message: '비밀번호가 틀렸습니다.' };
  } catch(e) { return { success: false, message: e.toString() }; }
}
// PWA 인증 토큰 (ScriptProperties, 6h) — 공개 웹앱(anyone)에서 doPost 게이트용
function _pgIssueToken_() {
  var t = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperty('pgtok_' + t, String(Date.now() + 6 * 3600 * 1000));
  return t;
}
function _pgTokOk_(t) {
  if (!t) return false;
  try {
    var v = PropertiesService.getScriptProperties().getProperty('pgtok_' + String(t));
    if (!v) return false;
    if (Date.now() > parseInt(v)) { PropertiesService.getScriptProperties().deleteProperty('pgtok_' + String(t)); return false; }
    return true;
  } catch(_) { return false; }
}

function getClassList() {
  try {
    const rosterSheet = _authRoster_();
    if (!rosterSheet || rosterSheet.getLastRow() < 2) return { success: true, classes: [] };
    const data = rosterSheet.getRange(2, 1, rosterSheet.getLastRow() - 1, 3).getValues();
    const clsSet = {};
    data.forEach(function(r) {
      const id = String(r[1] || '').trim();
      if (id.length >= 2) clsSet[id.substring(0,1) + '학년 ' + id.substring(1,2) + '반'] = true;
    });
    return { success: true, classes: Object.keys(clsSet).sort() };
  } catch(e) { return { success: false, classes: [], message: e.toString() }; }
}

// =====================================================
// 헬퍼
// =====================================================

// 취소 사유 화이트리스트 (프론트 cr-btn 과 동일 집합)
var CANCEL_MEMOS = ['공휴일','학교행사','체험학습','시험','수행평가','자습','휴교','취소'];

// ── 이동받은 수업 상태 파싱/조립 ──────────────────────────────
// 상태 포맷: '받음:sourceDate' 또는 '받음:sourceDate|서브상태'
//   서브상태 = '취소[:사유]' | '이동:targetDate'  (없으면 정상)
// 파이프가 없으면 서브상태 없음 → 기존 데이터 그대로 동작(하위 호환).
function _parseMovedStatus_(status) {
  var s = String(status || '');
  if (s.indexOf('받음:') !== 0) return { src: '', sub: '' };
  var body = s.substring(3);
  var p = body.indexOf('|');
  if (p < 0) return { src: body.trim(), sub: '' };
  return { src: body.substring(0, p).trim(), sub: body.substring(p + 1).trim() };
}
function _buildMovedStatus_(sourceDate, subStatus) {
  var base = '받음:' + String(sourceDate || '');
  var sub = String(subStatus || '').trim();
  return sub ? (base + '|' + sub) : base;
}

// 그룹ID에 따라 시트명 반환. 기본 그룹은 원래 이름 그대로.
function _sn(base, groupId) {
  return (!groupId || groupId === '기본') ? base : base + '_' + groupId;
}

// 시트 없으면 생성 후 반환
function _ensureSh(ss, name, headers, bg) {
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (headers) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers])
        .setFontWeight('bold').setBackground(bg || '#1e3a8a').setFontColor('white');
    }
  }
  return sh;
}

// =====================================================
// 커리큘럼 그룹 관리
// 시트: 커리큘럼그룹 — A=그룹ID, B=그룹명, C=반목록(쉼표), D=생성일
// =====================================================

function getGroups() {
  try {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = _ensureSh(ss, '커리큘럼그룹', ['그룹ID','그룹명','반목록','생성일','계획ID','계획명'], '#7c3aed');
    var primary = getPrimaryPlanId();
    var groups = [{ id: '기본', name: '기본', classes: _getDefaultClasses_(ss), isDefault: true, planId: '기본', planName: '기본 계획', isPrimary: primary === '기본' }];
    if (sh.getLastRow() >= 2) {
      var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues();
      rows.forEach(function(r) {
        if (!r[0]) return;
        if (String(r[0]).indexOf('_plan_') === 0) return; // 계획 전용 행 건너뜀
        var cls = r[2] ? String(r[2]).split(',').map(function(c){return c.trim();}).filter(Boolean) : [];
        var pid = String(r[4]||'').trim() || String(r[0]).trim();
        var pname = String(r[5]||'').trim() || pid;
        groups.push({ id: String(r[0]).trim(), name: String(r[1]||r[0]).trim(), classes: cls, planId: pid, planName: pname, isPrimary: primary === pid });
      });
    }
    return { success: true, groups: groups, primaryPlanId: primary };
  } catch(e) { return { success: false, groups: [], message: e.toString() }; }
}

function _getDefaultClasses_(ss) {
  var rosterSheet = _authRoster_();
  if (!rosterSheet || rosterSheet.getLastRow() < 2) return [];
  var data = rosterSheet.getRange(2, 1, rosterSheet.getLastRow() - 1, 3).getValues();
  var clsSet = {};
  data.forEach(function(r) {
    var id = String(r[1] || '').trim();
    if (id.length >= 2) clsSet[id.substring(0,1) + '학년 ' + id.substring(1,2) + '반'] = true;
  });
  return Object.keys(clsSet).sort();
}

// 그룹이 사용하는 계획ID 반환 (E열이 비어있으면 그룹ID 자체를 fallback으로 사용)
function _getGroupPlanId_(gid, ss) {
  if (gid === '기본') return '기본';
  var sh = ss.getSheetByName('커리큘럼그룹');
  if (!sh || sh.getLastRow() < 2) return gid;
  var rows = sh.getRange(2, 1, sh.getLastRow()-1, 5).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === gid) {
      return String(rows[i][4]||'').trim() || gid;
    }
  }
  return gid;
}

// =====================================================
// 진도 계획 관리 — 커리큘럼그룹 시트에 통합
// 계획 전용 행: A='_plan_'+planId, B=계획명, C='', D=생성일, E=planId, F=계획명
// =====================================================

function getPrimaryPlanId() {
  try { return PropertiesService.getScriptProperties().getProperty('primaryPlanId') || ''; }
  catch(_) { return ''; }
}
function setPrimaryPlan(planId) {
  try {
    var pid = String(planId||'').trim();
    if (!pid) { PropertiesService.getScriptProperties().deleteProperty('primaryPlanId'); return { success: true, planId: '' }; }
    PropertiesService.getScriptProperties().setProperty('primaryPlanId', pid);
    return { success: true, planId: pid };
  } catch(e) { return { success: false, message: e.toString() }; }
}

function getPlanList() {
  try {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = ss.getSheetByName('커리큘럼그룹');
    var primary = getPrimaryPlanId();
    var planMap = {};
    if (sh && sh.getLastRow() >= 2) {
      var rows = sh.getRange(2, 1, sh.getLastRow()-1, 6).getValues();
      rows.forEach(function(r) {
        var pid = String(r[4]||'').trim();
        if (!pid || pid === '기본') return;
        if (!planMap[pid]) planMap[pid] = String(r[5]||r[1]||'').trim() || pid;
      });
    }
    var plans = [{ id: '기본', name: '기본 계획', isDefault: true, isPrimary: primary === '기본' }];
    Object.keys(planMap).forEach(function(pid) { plans.push({ id: pid, name: planMap[pid], isPrimary: primary === pid }); });
    return { success: true, plans: plans, primaryPlanId: primary };
  } catch(e) { return { success: false, plans: [], message: e.toString() }; }
}

function createPlan(data) {
  try {
    if (!data.name) return { success: false, message: '계획 이름을 입력하세요.' };
    var id = (data.id || data.name).replace(/[\s\/\\]/g,'').substring(0, 20);
    if (!id || id === '기본') return { success: false, message: '유효하지 않은 이름입니다.' };
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = _ensureSh(ss, '커리큘럼그룹', ['그룹ID','그룹명','반목록','생성일','계획ID','계획명'], '#7c3aed');
    if (sh.getLastRow() >= 2) {
      var rows = sh.getRange(2, 1, sh.getLastRow()-1, 5).getValues();
      for (var i = 0; i < rows.length; i++) {
        if (String(rows[i][4]||'').trim() === id) return { success: false, message: '이미 존재하는 계획입니다.' };
      }
    }
    var today = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
    sh.appendRow(['_plan_' + id, data.name, '', today, id, data.name]);
    _ensureSh(ss, '진도계획_' + id, ['차시','계획내용','제목','메모'], '#1e3a8a');
    return { success: true, id: id };
  } catch(e) { return { success: false, message: e.toString() }; }
}

function renamePlan(planId, newName) {
  try {
    if (!planId || planId === '기본') return { success: false, message: '기본 계획은 이름을 변경할 수 없습니다.' };
    if (!newName) return { success: false, message: '이름을 입력하세요.' };
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = ss.getSheetByName('커리큘럼그룹');
    if (!sh || sh.getLastRow() < 2) return { success: false, message: '계획을 찾을 수 없습니다.' };
    var rows = sh.getRange(2, 1, sh.getLastRow()-1, 5).getValues();
    var found = false;
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][4]||'').trim() === planId) {
        sh.getRange(i+2, 6).setValue(newName);
        if (String(rows[i][0]).trim() === '_plan_' + planId) sh.getRange(i+2, 2).setValue(newName);
        found = true;
      }
    }
    return found ? { success: true } : { success: false, message: '계획을 찾을 수 없습니다.' };
  } catch(e) { return { success: false, message: e.toString() }; }
}

function deletePlan(planId) {
  try {
    if (!planId || planId === '기본') return { success: false, message: '기본 계획은 삭제할 수 없습니다.' };
    // 기본 지정 해제
    if (getPrimaryPlanId() === planId) { try { PropertiesService.getScriptProperties().deleteProperty('primaryPlanId'); } catch(_) {} }
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var grpSh = ss.getSheetByName('커리큘럼그룹');
    if (grpSh && grpSh.getLastRow() >= 2) {
      var grpRows = grpSh.getRange(2, 1, grpSh.getLastRow()-1, 5).getValues();
      for (var i = 0; i < grpRows.length; i++) {
        if (String(grpRows[i][0]).indexOf('_plan_') === 0) continue;
        if (String(grpRows[i][4]||'').trim() === planId) {
          return { success: false, message: '"' + planId + '" 계획을 사용하는 그룹이 있습니다.\n먼저 그룹에서 다른 계획을 선택하세요.' };
        }
      }
      for (var j = grpRows.length-1; j >= 0; j--) {
        if (String(grpRows[j][0]).trim() === '_plan_' + planId) grpSh.deleteRow(j+2);
      }
    }
    var planSh = ss.getSheetByName('진도계획_' + planId);
    if (planSh) ss.deleteSheet(planSh);
    return { success: true };
  } catch(e) { return { success: false, message: e.toString() }; }
}

function getSyllabusPlanById(planId) {
  try {
    var pid = planId || '기본';
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = _ensureSh(ss, _sn('진도계획', pid), ['차시','계획내용','제목','메모'], '#1e3a8a');
    var plans = [];
    if (sh.getLastRow() >= 2) {
      var pd = sh.getRange(2, 1, sh.getLastRow()-1, 4).getValues();
      pd.forEach(function(r) {
        if (!r[0]) return;
        plans.push({ lessonNo: parseInt(r[0])||0, content: String(r[1]||'').trim(), title: String(r[2]||'').trim(), memo: String(r[3]||'').trim() });
      });
      plans.sort(function(a,b){ return a.lessonNo-b.lessonNo; });
    }
    return { success: true, plans: plans };
  } catch(e) { return { success: false, message: e.toString() }; }
}

function saveSyllabusPlanById(plans, planId) {
  try {
    var pid = planId || '기본';
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = _ensureSh(ss, _sn('진도계획', pid), ['차시','계획내용','제목','메모'], '#1e3a8a');
    if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow()-1);
    var rows = plans.map(function(p){ return [p.lessonNo, p.content||'', p.title||'', p.memo||'']; });
    if (rows.length > 0) sh.getRange(2, 1, rows.length, 4).setValues(rows);
    return { success: true };
  } catch(e) { return { success: false, message: e.toString() }; }
}

function createGroup(data) {
  try {
    if (!data.name) return { success: false, message: '그룹명을 입력하세요.' };
    // ID: 이름에서 공백 제거한 값 (최대 20자)
    var id = (data.id || data.name).replace(/\s/g, '').substring(0, 20);
    if (!id) return { success: false, message: '유효하지 않은 그룹명입니다.' };

    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = _ensureSh(ss, '커리큘럼그룹', ['그룹ID','그룹명','반목록','생성일','계획ID','계획명'], '#7c3aed');

    // 중복 확인
    if (sh.getLastRow() >= 2) {
      var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
      for (var i = 0; i < rows.length; i++) {
        if (String(rows[i][0]).trim() === id) return { success: false, message: '이미 존재하는 그룹입니다.' };
      }
    }

    var today = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
    var planId = String(data.planId || '기본').trim();
    var planName = String(data.planName || '').trim();
    sh.appendRow([id, data.name, (data.classes || []).join(','), today, planId, planName]);

    _ensureSh(ss, '진도체크_' + id, ['날짜','반','실제차시','메모','상태','예상차시'], '#10b981');

    return { success: true, id: id };
  } catch(e) { return { success: false, message: e.toString() }; }
}

function updateGroup(data) {
  try {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = ss.getSheetByName('커리큘럼그룹');
    if (!sh || sh.getLastRow() < 2) return { success: false, message: '그룹을 찾을 수 없습니다.' };
    var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues();
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][0]).trim() === String(data.id).trim()) {
        sh.getRange(i + 2, 2, 1, 2).setValues([[data.name, (data.classes || []).join(',')]]);
        if (data.planId !== undefined) sh.getRange(i + 2, 5).setValue(data.planId || '기본');
        return { success: true };
      }
    }
    return { success: false, message: '그룹을 찾을 수 없습니다.' };
  } catch(e) { return { success: false, message: e.toString() }; }
}

function deleteGroup(id) {
  try {
    if (!id || id === '기본') return { success: false, message: '기본 그룹은 삭제할 수 없습니다.' };
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var planId = _getGroupPlanId_(id, ss);
    var sh = ss.getSheetByName('커리큘럼그룹');
    if (sh && sh.getLastRow() >= 2) {
      var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
      for (var i = rows.length - 1; i >= 0; i--) {
        if (String(rows[i][0]).trim() === String(id).trim()) sh.deleteRow(i + 2);
      }
    }
    var ckSh = ss.getSheetByName('진도체크_' + id);
    if (ckSh) ss.deleteSheet(ckSh);
    // 진도계획 시트는 그룹 자체 계획인 경우만 삭제 (공유 계획은 유지)
    if (planId === id) {
      var ps = ss.getSheetByName('진도계획_' + id);
      if (ps) ss.deleteSheet(ps);
    }
    // 시간표·학기 설정 행 삭제
    _deleteRowsByGroupId_(ss, '시간표설정', id);
    _deleteRowsByGroupId_(ss, '학기설정', id);
    return { success: true };
  } catch(e) { return { success: false, message: e.toString() }; }
}

function _deleteRowsByGroupId_(ss, sheetName, id) {
  var sh = ss.getSheetByName(sheetName);
  if (!sh || sh.getLastRow() < 2) return;
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (var i = rows.length - 1; i >= 0; i--) {
    if (String(rows[i][0]).trim() === String(id).trim()) sh.deleteRow(i + 2);
  }
}

// =====================================================
// 학기 설정
// 시트: 학기설정 — A=그룹ID, B=학기명, C=시작일, D=종료일, E=공휴일(쉼표)
// =====================================================

// 시험일정 직렬화: "1차:2026-10-20~2026-10-22,2차:2026-12-15~2026-12-17"
function _parseExams_(str) {
  if (!str) return [];
  return String(str).split(',').map(function(s){ return s.trim(); }).filter(Boolean).map(function(tok){
    var ci = tok.indexOf(':');
    var name = ci >= 0 ? tok.substring(0, ci).trim() : '시험';
    var range = ci >= 0 ? tok.substring(ci + 1).trim() : tok.trim();
    var rp = range.split('~');
    var start = (rp[0] || '').trim();
    var end = (rp[1] || rp[0] || '').trim();
    return (start) ? { name: name, start: start, end: end } : null;
  }).filter(Boolean);
}
function _serializeExams_(exams) {
  return (exams || []).map(function(e){ return String(e.name||'시험').trim() + ':' + String(e.start||'').trim() + '~' + String(e.end||e.start||'').trim(); }).join(',');
}
// 시험 기간 날짜 전체를 {yyyy-MM-dd:true} 집합으로 (수업일 제외용)
function _examDaysSet_(exams) {
  var set = {};
  (exams || []).forEach(function(e){
    if (!e.start) return;
    var cur = new Date(e.start + 'T09:00:00');
    var end = new Date((e.end || e.start) + 'T09:00:00');
    var guard = 0;
    while (cur <= end && guard < 60) { set[Utilities.formatDate(cur, 'Asia/Seoul', 'yyyy-MM-dd')] = true; cur.setDate(cur.getDate()+1); guard++; }
  });
  return set;
}
// 그룹의 모든 학기에 걸친 시험 목록 (시작일 오름차순)
function _getExamsForGroup_(gid, ss) {
  var sh = ss.getSheetByName('학기설정');
  var out = [];
  if (sh && sh.getLastRow() >= 2) {
    var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues();
    rows.forEach(function(r){ if (String(r[0]).trim() === gid && r[5]) out = out.concat(_parseExams_(r[5])); });
  }
  out.sort(function(a,b){ return (a.start||'') < (b.start||'') ? -1 : 1; });
  return out;
}

function getSemesterList(groupId) {
  try {
    var gid = groupId || '기본';
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = _ensureSh(ss, '학기설정', ['그룹ID','학기명','시작일','종료일','공휴일(쉼표구분)','시험일정'], '#0284c7');
    var semesters = [];
    if (sh.getLastRow() >= 2) {
      var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues();
      rows.forEach(function(r) {
        if (String(r[0]).trim() !== gid) return;
        semesters.push({
          name:     String(r[1] || '').trim(),
          start:    r[2] ? Utilities.formatDate(new Date(r[2]), 'Asia/Seoul', 'yyyy-MM-dd') : '',
          end:      r[3] ? Utilities.formatDate(new Date(r[3]), 'Asia/Seoul', 'yyyy-MM-dd') : '',
          holidays: r[4] ? String(r[4]).split(',').map(function(d){return d.trim();}).filter(Boolean) : [],
          exams:    _parseExams_(r[5])
        });
      });
    }
    return { success: true, semesters: semesters };
  } catch(e) { return { success: false, semesters: [], message: e.toString() }; }
}

function saveSemester(groupId, data) {
  try {
    var gid = groupId || '기본';
    if (!data.name) return { success: false, message: '학기명을 입력하세요.' };
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = _ensureSh(ss, '학기설정', ['그룹ID','학기명','시작일','종료일','공휴일(쉼표구분)','시험일정'], '#0284c7');
    var examStr = _serializeExams_(data.exams);
    var found = false;
    if (sh.getLastRow() >= 2) {
      var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues();
      for (var i = 0; i < rows.length; i++) {
        if (String(rows[i][0]).trim() === gid && String(rows[i][1]).trim() === data.name) {
          sh.getRange(i + 2, 1, 1, 6).setValues([[gid, data.name, data.start, data.end, (data.holidays||[]).join(','), examStr]]);
          found = true; break;
        }
      }
    }
    if (!found) sh.appendRow([gid, data.name, data.start, data.end, (data.holidays||[]).join(','), examStr]);
    return { success: true };
  } catch(e) { return { success: false, message: e.toString() }; }
}

function deleteSemester(groupId, semesterName) {
  try {
    var gid = groupId || '기본';
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = ss.getSheetByName('학기설정');
    if (!sh || sh.getLastRow() < 2) return { success: true };
    var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
    for (var i = rows.length - 1; i >= 0; i--) {
      if (String(rows[i][0]).trim() === gid && String(rows[i][1]).trim() === semesterName) sh.deleteRow(i + 2);
    }
    return { success: true };
  } catch(e) { return { success: false, message: e.toString() }; }
}

// =====================================================
// 시간표 설정
// 시트: 시간표설정 — A=그룹ID, B=반, C=학기명, D=월, E=화, F=수, G=목, H=금
// (교시번호, 0=없음)
// =====================================================

function getTimetableList(groupId) {
  try {
    var gid = groupId || '기본';
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = _ensureSh(ss, '시간표설정', ['그룹ID','반','학기명','월','화','수','목','금'], '#0f172a');
    var entries = [];
    if (sh.getLastRow() >= 2) {
      var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues();
      rows.forEach(function(r) {
        if (String(r[0]).trim() !== gid) return;
        entries.push({
          cls:      String(r[1] || '').trim(),
          semester: String(r[2] || '').trim(),
          mon: parseInt(r[3]) || 0,
          tue: parseInt(r[4]) || 0,
          wed: parseInt(r[5]) || 0,
          thu: parseInt(r[6]) || 0,
          fri: parseInt(r[7]) || 0
        });
      });
    }
    return { success: true, entries: entries };
  } catch(e) { return { success: false, entries: [], message: e.toString() }; }
}

function saveTimetable(groupId, data) {
  // data: { cls, semester, mon, tue, wed, thu, fri }
  try {
    var gid = groupId || '기본';
    if (!data.cls || !data.semester) return { success: false, message: '반과 학기를 선택하세요.' };
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = _ensureSh(ss, '시간표설정', ['그룹ID','반','학기명','월','화','수','목','금'], '#0f172a');
    var found = false;
    if (sh.getLastRow() >= 2) {
      var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
      for (var i = 0; i < rows.length; i++) {
        if (String(rows[i][0]).trim() === gid && String(rows[i][1]).trim() === data.cls && String(rows[i][2]).trim() === data.semester) {
          sh.getRange(i + 2, 1, 1, 8).setValues([[gid, data.cls, data.semester, data.mon||0, data.tue||0, data.wed||0, data.thu||0, data.fri||0]]);
          found = true; break;
        }
      }
    }
    if (!found) sh.appendRow([gid, data.cls, data.semester, data.mon||0, data.tue||0, data.wed||0, data.thu||0, data.fri||0]);
    return { success: true };
  } catch(e) { return { success: false, message: e.toString() }; }
}

function deleteTimetable(groupId, cls, semester) {
  try {
    var gid = groupId || '기본';
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = ss.getSheetByName('시간표설정');
    if (!sh || sh.getLastRow() < 2) return { success: true };
    var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
    for (var i = rows.length - 1; i >= 0; i--) {
      if (String(rows[i][0]).trim() === gid && String(rows[i][1]).trim() === cls && String(rows[i][2]).trim() === semester) sh.deleteRow(i + 2);
    }
    return { success: true };
  } catch(e) { return { success: false, message: e.toString() }; }
}

// =====================================================
// 자동 일정 생성
// =====================================================

// 내부 헬퍼: 시트에 쓰지 않고 { cls: ['yyyy-MM-dd', ...] } 반환
// ── 📌 특일(그날만) 시간표 ── 시트 '특일시간표': A=그룹ID, B=날짜, C=반, D=교시
// 한 날짜에 행이 하나라도 있으면 '그날은 특일'로 간주 → 주간 시간표 무시, 이 행들로 대체.
// 교시>0 = 그 반 수업(해당 교시), 교시=0 = 그 반 수업 없음(날짜 표시용 마커).
function _dayOverrideSheet_(ss) {
  return _ensureSh(ss, '특일시간표', ['그룹ID','날짜','반','교시'], '#9333ea');
}
// → { dates: {날짜:true}, lessons: {날짜: {반: 교시(>0)}} }
function _getDayOverrides_(gid, ss) {
  var out = { dates: {}, lessons: {} };
  var sh = ss.getSheetByName('특일시간표');
  if (!sh || sh.getLastRow() < 2) return out;
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues();
  rows.forEach(function(r) {
    if (String(r[0]).trim() !== gid) return;
    var date = r[1] instanceof Date ? Utilities.formatDate(r[1], 'Asia/Seoul', 'yyyy-MM-dd') : String(r[1] || '').trim();
    if (!date) return;
    out.dates[date] = true;
    var cls = String(r[2] || '').trim();
    var period = parseInt(r[3]) || 0;
    if (cls && period > 0) { if (!out.lessons[date]) out.lessons[date] = {}; out.lessons[date][cls] = period; }
  });
  return out;
}
function getDayOverrides(groupId) {
  try {
    var gid = groupId || '기본';
    var ss = SpreadsheetApp.openById(SHEET_ID);
    return { success: true, overrides: _getDayOverrides_(gid, ss) };
  } catch(e) { return { success: false, message: e.toString() }; }
}
// perClass = [{ cls, period }] (period 0/빈값 = 수업 없음) — 해당 날짜 기존 특일행 전부 교체
function saveDayOverride(groupId, date, perClass) {
  try {
    var gid = groupId || '기본';
    if (!date) return { success: false, message: '날짜를 선택하세요.' };
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = _dayOverrideSheet_(ss);
    // 기존 같은 날짜 행 삭제
    if (sh.getLastRow() >= 2) {
      var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
      for (var i = rows.length - 1; i >= 0; i--) {
        var dStr = rows[i][1] instanceof Date ? Utilities.formatDate(rows[i][1], 'Asia/Seoul', 'yyyy-MM-dd') : String(rows[i][1] || '').trim();
        if (String(rows[i][0]).trim() === gid && dStr === date) sh.deleteRow(i + 2);
      }
    }
    // 새로 기록 (모든 반 행 기록 → 날짜가 '특일'로 마킹됨)
    (perClass || []).forEach(function(pc) {
      var cls = String(pc.cls || '').trim(); if (!cls) return;
      sh.appendRow([gid, date, cls, parseInt(pc.period) || 0]);
    });
    return { success: true };
  } catch(e) { return { success: false, message: e.toString() }; }
}
function deleteDayOverride(groupId, date) {
  try {
    var gid = groupId || '기본';
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = ss.getSheetByName('특일시간표');
    if (!sh || sh.getLastRow() < 2) return { success: true };
    var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
    for (var i = rows.length - 1; i >= 0; i--) {
      var dStr = rows[i][1] instanceof Date ? Utilities.formatDate(rows[i][1], 'Asia/Seoul', 'yyyy-MM-dd') : String(rows[i][1] || '').trim();
      if (String(rows[i][0]).trim() === gid && dStr === date) sh.deleteRow(i + 2);
    }
    return { success: true };
  } catch(e) { return { success: false, message: e.toString() }; }
}

function _computeSchedule_(gid, ss) {
  var semSh = ss.getSheetByName('학기설정');
  var ttSh  = ss.getSheetByName('시간표설정');
  var sems  = [];
  if (semSh && semSh.getLastRow() >= 2) {
    var sr = semSh.getRange(2, 1, semSh.getLastRow()-1, 6).getValues();
    sr.forEach(function(r) {
      if (String(r[0]).trim() !== gid) return;
      if (!r[2] || !r[3]) return;
      var hols = {};
      if (r[4]) String(r[4]).split(',').forEach(function(d){ if (d.trim()) hols[d.trim()] = true; });
      // 시험 기간도 수업일에서 제외 (공휴일과 동일 처리)
      var exDays = _examDaysSet_(_parseExams_(r[5]));
      Object.keys(exDays).forEach(function(d){ hols[d] = true; });
      sems.push({
        name:     String(r[1]||'').trim(),
        start:    Utilities.formatDate(new Date(r[2]), 'Asia/Seoul', 'yyyy-MM-dd'),
        end:      Utilities.formatDate(new Date(r[3]), 'Asia/Seoul', 'yyyy-MM-dd'),
        holidays: hols
      });
    });
  }
  var ttMap = {};
  if (ttSh && ttSh.getLastRow() >= 2) {
    var tr = ttSh.getRange(2, 1, ttSh.getLastRow()-1, 8).getValues();
    tr.forEach(function(r) {
      if (String(r[0]).trim() !== gid) return;
      var k = String(r[1]||'').trim() + '|' + String(r[2]||'').trim();
      ttMap[k] = { cls: String(r[1]||'').trim(), semester: String(r[2]||'').trim(),
        mon: parseInt(r[3])||0, tue: parseInt(r[4])||0, wed: parseInt(r[5])||0,
        thu: parseInt(r[6])||0, fri: parseInt(r[7])||0 };
    });
  }
  var DAY_MAP = { mon:1, tue:2, wed:3, thu:4, fri:5 };
  var schedule = {};
  sems.forEach(function(sem) {
    Object.keys(ttMap).forEach(function(k) {
      var entry = ttMap[k];
      if (entry.semester !== sem.name) return;
      var dow = [];
      Object.keys(DAY_MAP).forEach(function(d){ if (entry[d]>0) dow.push(DAY_MAP[d]); });
      if (dow.length === 0) return;
      var cur = new Date(sem.start + 'T09:00:00');
      var end = new Date(sem.end   + 'T09:00:00');
      while (cur <= end) {
        var ds = Utilities.formatDate(cur, 'Asia/Seoul', 'yyyy-MM-dd');
        if (dow.indexOf(cur.getDay()) >= 0 && !sem.holidays[ds]) {
          if (!schedule[entry.cls]) schedule[entry.cls] = {};
          schedule[entry.cls][ds] = true;
        }
        cur.setDate(cur.getDate()+1);
      }
    });
  });
  var result = {};
  Object.keys(schedule).forEach(function(cls){
    result[cls] = Object.keys(schedule[cls]).sort();
  });

  // ── 📌 특일 시간표 적용 ── 특일 날짜는 주간 시간표 무시, 특일 수업으로 대체
  var ov = _getDayOverrides_(gid, ss);
  var ovDates = Object.keys(ov.dates);
  if (ovDates.length) {
    // 1) 특일 날짜를 모든 반의 주간 일정에서 제거
    Object.keys(result).forEach(function(cls){
      result[cls] = result[cls].filter(function(d){ return !ov.dates[d]; });
    });
    // 2) 특일 수업(교시>0) 주입
    ovDates.forEach(function(date){
      var byCls = ov.lessons[date] || {};
      Object.keys(byCls).forEach(function(cls){
        if (!result[cls]) result[cls] = [];
        if (result[cls].indexOf(date) < 0) result[cls].push(date);
      });
    });
    Object.keys(result).forEach(function(cls){ result[cls].sort(); });
  }
  return result;
}

function generateSchedule(groupId, semesterName) {
  try {
    var gid = groupId || '기본';

    // 학기 설정 조회
    var semList = getSemesterList(gid);
    if (!semList.success) return { success: false, message: '학기 설정 조회 실패' };
    var sem = null;
    semList.semesters.forEach(function(s) { if (s.name === semesterName) sem = s; });
    if (!sem) return { success: false, message: '"' + semesterName + '" 학기 설정이 없습니다.' };
    if (!sem.start || !sem.end) return { success: false, message: '학기 시작일/종료일을 입력하세요.' };

    // 시간표 조회
    var ttList = getTimetableList(gid);
    if (!ttList.success) return { success: false, message: '시간표 조회 실패' };
    var ttEntries = ttList.entries.filter(function(e) { return e.semester === semesterName; });
    if (ttEntries.length === 0) return { success: false, message: '"' + semesterName + '" 학기 시간표가 없습니다.\n시간표 탭에서 먼저 등록해주세요.' };

    // 공휴일 Set
    var holidaySet = {};
    (sem.holidays || []).forEach(function(d) { holidaySet[d] = true; });

    // 요일 → getDay() 매핑 (1=월, 2=화, 3=수, 4=목, 5=금)
    var DAY_MAP = { mon: 1, tue: 2, wed: 3, thu: 4, fri: 5 };
    var DAY_KR  = { mon: '월', tue: '화', wed: '수', thu: '목', fri: '금' };

    var startDt = new Date(sem.start + 'T09:00:00');
    var endDt   = new Date(sem.end   + 'T09:00:00');

    var allItems  = []; // { lessonNo, cls, plannedDate }
    var preview   = {}; // { cls: [{ lessonNo, date, day }] }
    var warnings  = [];

    ttEntries.forEach(function(entry) {
      var cls = entry.cls;
      // 이 반의 수업 요일 목록 (getDay 값)
      var scheduledDow = [];
      Object.keys(DAY_MAP).forEach(function(k) {
        if (entry[k] > 0) scheduledDow.push(DAY_MAP[k]);
      });
      if (scheduledDow.length === 0) {
        warnings.push(cls + ': 시간표에 수업 요일이 없습니다.');
        return;
      }

      var lessonDates = [];
      var cur = new Date(startDt);
      while (cur <= endDt) {
        var dow = cur.getDay();
        var dateStr = Utilities.formatDate(cur, 'Asia/Seoul', 'yyyy-MM-dd');
        if (scheduledDow.indexOf(dow) >= 0 && !holidaySet[dateStr]) {
          lessonDates.push(dateStr);
        }
        cur.setDate(cur.getDate() + 1);
      }

      if (lessonDates.length === 0) {
        warnings.push(cls + ': 학기 기간 내 수업일이 없습니다.');
        return;
      }

      preview[cls] = [];
      lessonDates.forEach(function(dt, idx) {
        var ln = idx + 1;
        var d = new Date(dt + 'T09:00:00');
        var dowK = ['일','월','화','수','목','금','토'][d.getDay()];
        allItems.push({ lessonNo: ln, cls: cls, plannedDate: dt });
        preview[cls].push({ lessonNo: ln, date: dt, day: dowK });
      });
    });

    if (allItems.length === 0) return { success: false, message: '생성된 일정이 없습니다.\n' + warnings.join('\n') };

    return { success: true, items: allItems, preview: preview, total: allItems.length, warnings: warnings };
  } catch(e) { return { success: false, message: e.toString() }; }
}


function generateAndApplySchedule(groupId, semData, ttEntries) {
  try {
    var gid = groupId || '기본';
    if (!semData || !semData.name) return { success: false, message: '학기명을 입력하세요.' };
    if (!semData.start || !semData.end) return { success: false, message: '시작일과 종료일을 입력하세요.' };
    var entries = (ttEntries || []).filter(function(e) {
      return e.cls && (e.mon||e.tue||e.wed||e.thu||e.fri);
    });
    if (entries.length === 0) return { success: false, message: '수업 요일이 있는 반을 최소 1개 입력하세요.' };

    // 학기 저장
    var r1 = saveSemester(gid, semData);
    if (!r1.success) return r1;

    // 시간표 저장
    for (var i = 0; i < entries.length; i++) {
      var r2 = saveTimetable(gid, {
        cls: entries[i].cls, semester: semData.name,
        mon: entries[i].mon||0, tue: entries[i].tue||0,
        wed: entries[i].wed||0, thu: entries[i].thu||0, fri: entries[i].fri||0
      });
      if (!r2.success) return r2;
    }

    // 일정 미리보기 계산 (진도체크 시트에 쓰지 않음 — 일정은 매번 자동 계산됨)
    var gen = generateSchedule(gid, semData.name);
    if (!gen.success) return gen;

    var summary = {};
    Object.keys(gen.preview).forEach(function(cls) { summary[cls] = gen.preview[cls].length; });
    return { success: true, count: gen.items.length, summary: summary, warnings: gen.warnings || [] };
  } catch(e) { return { success: false, message: e.toString() }; }
}

// =====================================================
// 진도표 데이터 (그룹 지원)
// =====================================================

// 과제 마감일 기준 반별 제출률 계산
// 반환: { 'yyyy-MM-dd': { className: { taskName, submitted, total, rate } } }
function _getTaskRatesForGroup_(ss, classes) {
  var byDate = {};
  var classCounts = {};
  var rosterSh = _authRoster_();
  if (rosterSh && rosterSh.getLastRow() >= 2) {
    var rData = rosterSh.getRange(2, 1, rosterSh.getLastRow()-1, 3).getValues();
    rData.forEach(function(r) {
      var sid = String(r[1]||'').trim();
      if (sid.length < 2) return;
      var cls = sid.substring(0,1) + '학년 ' + sid.substring(1,2) + '반';
      classCounts[cls] = (classCounts[cls]||0) + 1;
    });
  }
  var taskSh = ss.getSheetByName('과제설정');
  if (!taskSh || taskSh.getLastRow() < 2) return byDate;
  var taskData = taskSh.getRange(2, 1, taskSh.getLastRow()-1, 4).getValues();
  var taskDeadlineByClass = {}; // { taskName: { cls: 'yyyy-MM-dd' } }
  taskData.forEach(function(r) {
    var tName = String(r[1]||'').trim();
    if (!tName) return;
    var dStr = String(r[3]||'').trim();
    if (!dStr || !dStr.startsWith('{')) return;
    var deadlines; try { deadlines = JSON.parse(dStr); } catch(e) { return; }
    var assigned = deadlines['_classes'];
    var targetClasses = (Array.isArray(assigned) && assigned.length > 0) ? assigned : classes;
    taskDeadlineByClass[tName] = {};
    targetClasses.forEach(function(cls) {
      var dl = deadlines[cls] || deadlines['all'];
      if (!dl) return;
      try {
        var dlDate = Utilities.formatDate(new Date(dl), 'Asia/Seoul', 'yyyy-MM-dd');
        taskDeadlineByClass[tName][cls] = dlDate;
        if (!byDate[dlDate]) byDate[dlDate] = {};
        if (!byDate[dlDate][cls]) {
          byDate[dlDate][cls] = { taskName: tName, submitted: 0, total: classCounts[cls]||0, rate: 0 };
        }
      } catch(e) {}
    });
  });
  var subSh = ss.getSheetByName('제출현황');
  if (!subSh || subSh.getLastRow() < 2) return byDate;
  var subData = subSh.getRange(2, 1, subSh.getLastRow()-1, 11).getValues();
  var submittedSet = {};
  subData.forEach(function(r) {
    var sid = String(r[1]||'').trim();
    if (!sid) return;
    var tName = String(r[3]||'').trim().split(' (')[0];
    var status = String(r[10]||'').trim();
    if (status === '재제출요청' || status === '이전기록채점완료') return;
    var cls = sid.length >= 2 ? sid.substring(0,1) + '학년 ' + sid.substring(1,2) + '반' : '';
    if (!cls || !taskDeadlineByClass[tName]) return;
    if (!submittedSet[tName]) submittedSet[tName] = {};
    if (!submittedSet[tName][cls]) submittedSet[tName][cls] = {};
    submittedSet[tName][cls][sid] = true;
  });
  Object.keys(taskDeadlineByClass).forEach(function(tName) {
    Object.keys(taskDeadlineByClass[tName]).forEach(function(cls) {
      var dlDate = taskDeadlineByClass[tName][cls];
      if (!byDate[dlDate] || !byDate[dlDate][cls]) return;
      var submitted = (submittedSet[tName] && submittedSet[tName][cls]) ? Object.keys(submittedSet[tName][cls]).length : 0;
      var total = classCounts[cls] || 0;
      byDate[dlDate][cls].submitted = submitted;
      byDate[dlDate][cls].total = total;
      byDate[dlDate][cls].rate = total > 0 ? Math.round(submitted / total * 100) : 0;
    });
  });
  return byDate;
}

function getSyllabusData(groupId) {
  try {
    var gid = groupId || '기본';
    var ss = SpreadsheetApp.openById(SHEET_ID);

    // 진도계획 (그룹이 참조하는 계획 시트 사용)
    var planId = _getGroupPlanId_(gid, ss);
    var planSh = _ensureSh(ss, _sn('진도계획', planId), ['차시','계획내용','제목','메모'], '#1e3a8a');
    var plans = [];
    if (planSh.getLastRow() >= 2) {
      var pd = planSh.getRange(2, 1, planSh.getLastRow() - 1, 4).getValues();
      pd.forEach(function(r) {
        if (!r[0]) return;
        plans.push({ lessonNo: parseInt(r[0])||0, content: String(r[1]||'').trim(), title: String(r[2]||'').trim(), material: '', memo: String(r[3]||'').trim() });
      });
      plans.sort(function(a,b){ return a.lessonNo - b.lessonNo; });
    }

    // 진도체크 (스키마: 날짜, 반, 실제차시, 메모, 상태, 예상차시)
    // key = 'yyyy-MM-dd_반이름'
    // status = '' | '취소[:사유]' | '이동:targetDate' | '받음:sourceDate[|서브상태]'(이동받은 수업)
    //   서브상태 = '취소[:사유]' | '이동:targetDate'  — 이동받은 수업도 일반 수업과 동일 기능 지원
    var checkSh = _ensureSh(ss, _sn('진도체크', gid), ['날짜','반','실제차시','메모','상태','예상차시'], '#10b981');
    var checks = {};
    var movedIn = {}; // key → [{ lessonNo, sourceDate, memo, subStatus }]
    if (checkSh.getLastRow() >= 2) {
      var cd = checkSh.getRange(2, 1, checkSh.getLastRow() - 1, 7).getValues(); // 7열=이동교시(G) 포함
      cd.forEach(function(r) {
        if (!r[0] || !r[1]) return;
        var dateStr = r[0] instanceof Date
          ? Utilities.formatDate(r[0], 'Asia/Seoul', 'yyyy-MM-dd')
          : String(r[0]).trim();
        if (!dateStr) return;
        var status = String(r[4]||'').trim();
        var ln  = parseInt(r[2]) || 0;
        var pln = parseInt(r[5]) || 0;
        var key = dateStr + '_' + String(r[1]).trim();
        // 이동받은 수업 (다른 날에서 이 날로 이동됨)
        if (status.indexOf('받음:') === 0) {
          var mi = _parseMovedStatus_(status);
          var memoStr = String(r[3]||'').trim();
          var sub = mi.sub;
          // 구버전 호환: 서브상태가 없고 메모가 취소사유 화이트리스트면 '취소:사유'로 승격
          if (!sub && memoStr && CANCEL_MEMOS.indexOf(memoStr) >= 0) sub = '취소:' + memoStr;
          if (!movedIn[key]) movedIn[key] = [];
          movedIn[key].push({
            lessonNo: ln, plannedLessonNo: pln || ln, sourceDate: mi.src,
            memo: memoStr, period: parseInt(r[6]) || 0, subStatus: sub
          });
          return;
        }
        if (!ln && !pln && status.indexOf('취소') !== 0 && status.indexOf('이동:') !== 0) return;
        checks[key] = { lessonNo: ln, plannedLessonNo: pln, memo: String(r[3]||'').trim(), status: status };
      });
    }

    // 반 목록
    var classes = [];
    if (gid === '기본') {
      classes = _getDefaultClasses_(ss);
    } else {
      var grpSh = ss.getSheetByName('커리큘럼그룹');
      if (grpSh && grpSh.getLastRow() >= 2) {
        var grpRows = grpSh.getRange(2, 1, grpSh.getLastRow() - 1, 3).getValues();
        for (var gi = 0; gi < grpRows.length; gi++) {
          if (String(grpRows[gi][0]).trim() === gid) {
            var cv = String(grpRows[gi][2] || '');
            if (cv) classes = cv.split(',').map(function(c){return c.trim();}).filter(Boolean);
            break;
          }
        }
      }
    }

    // 수업 일정 계산 (시트 기록 없이 시간표+학기 설정으로 매번 계산)
    var schedule = _computeSchedule_(gid, ss);

    // 공휴일 날짜 수집 (학기설정 E열)
    var holidayDates = {};
    var holSemSh = ss.getSheetByName('학기설정');
    if (holSemSh && holSemSh.getLastRow() >= 2) {
      var holRows = holSemSh.getRange(2, 1, holSemSh.getLastRow() - 1, 5).getValues();
      holRows.forEach(function(r) {
        if (String(r[0]).trim() !== gid || !r[4]) return;
        String(r[4]).split(',').forEach(function(d) {
          var dt = d.trim();
          if (dt) holidayDates[dt] = true;
        });
      });
    }

    var taskRates = _getTaskRatesForGroup_(ss, classes);

    // 시험 기간 날짜 → {yyyy-MM-dd: 시험명} (진도표 표에 시험 행으로 표시)
    var examDays = {};
    try {
      _getExamsForGroup_(gid, ss).forEach(function(e){
        var dset = _examDaysSet_([e]);
        Object.keys(dset).forEach(function(d){ examDays[d] = e.name; });
      });
    } catch(_) {}

    // ── 🎯 시험까지 남은 차시 (반별) — 미래 시험 전부(1차·2차…) 한 번에 ──
    var examInfo = null;
    try {
      var allExams = _getExamsForGroup_(gid, ss);
      var today = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
      var futureExams = allExams.filter(function(e){ return e.start >= today; });
      if (futureExams.length) {
        var totalPlans = plans.length;   // 계획된 총 차시 수
        // 반별 현재 실제차시(최대 기록) → 진도계획 대비 경고용
        var needed = {};
        classes.forEach(function(cls) {
          var curActual = 0;
          Object.keys(checks).forEach(function(k) {
            if (k.substring(k.indexOf('_') + 1) !== cls) return;
            var c = checks[k]; if (c && String(c.status||'').indexOf('취소') !== 0 && c.lessonNo > curActual) curActual = c.lessonNo;
          });
          needed[cls] = Math.max(0, totalPlans - curActual);
        });
        var examsOut = futureExams.map(function(exam) {
          var remaining = {};
          classes.forEach(function(cls) {
            var days = schedule[cls] || [];
            var cnt = 0;
            days.forEach(function(d) {
              if (d < today || d >= exam.start) return;                    // 오늘 ~ 시험 시작 전날
              var ck = checks[d + '_' + cls];
              if (ck && String(ck.status||'').indexOf('취소') === 0) return; // 취소된 날 제외
              if (d === today && ck && ck.lessonNo > 0) return;             // 오늘 이미 수업 기록했으면 제외
              cnt++;
            });
            remaining[cls] = cnt;
          });
          return { name: exam.name, start: exam.start, end: exam.end, remaining: remaining };
        });
        examInfo = { exams: examsOut, needed: needed };
      }
    } catch(_) {}

    var dayOverrides = _getDayOverrides_(gid, ss);
    return { success: true, plans: plans, checks: checks, movedIn: movedIn, classes: classes, schedule: schedule, holidays: holidayDates, taskRates: taskRates, examInfo: examInfo, examDays: examDays, dayOverrides: dayOverrides };
  } catch(e) { return { success: false, message: e.toString() }; }
}

function saveSyllabusPlan(plans, groupId) {
  try {
    var gid = groupId || '기본';
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var planId = _getGroupPlanId_(gid, ss);
    var sh = _ensureSh(ss, _sn('진도계획', planId), ['차시','계획내용','제목','메모'], '#1e3a8a');
    if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
    var rows = plans.map(function(p){ return [p.lessonNo, p.content||'', p.title||'', p.memo||'']; });
    if (rows.length > 0) sh.getRange(2, 1, rows.length, 4).setValues(rows);
    return { success: true };
  } catch(e) { return { success: false, message: e.toString() }; }
}

// data = { date: 'yyyy-MM-dd', cls, lessonNo, plannedLessonNo, memo, status }
// status: '' = 정상, '취소' = 수업 없음, '이동:yyyy-MM-dd' = 날짜 이동
function saveSyllabusCheck(data, groupId) {
  try {
    var gid = groupId || '기본';
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = _ensureSh(ss, _sn('진도체크', gid), ['날짜','반','실제차시','메모','상태','예상차시'], '#10b981');
    var status = String(data.status||'').trim();
    var ln  = data.lessonNo || 0;
    var pln = data.plannedLessonNo || 0;
    var found = false;
    if (sh.getLastRow() >= 2) {
      // 5열(상태)까지 읽어 '받음:' 행(이동받은 수업)은 건너뜀 — 날짜+반만 비교하면
      // 같은 날 공존하는 이동 수업 행을 일반 기록으로 덮어써 수업이 사라진다
      var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues();
      for (var i = 0; i < rows.length; i++) {
        if (String(rows[i][4] || '').trim().indexOf('받음:') === 0) continue;
        var rowDate = rows[i][0] instanceof Date
          ? Utilities.formatDate(rows[i][0], 'Asia/Seoul', 'yyyy-MM-dd')
          : String(rows[i][0]).trim();
        if (rowDate === String(data.date).trim() && String(rows[i][1]).trim() === String(data.cls).trim()) {
          sh.getRange(i + 2, 1, 1, 6).setValues([[data.date, data.cls, ln, data.memo||'', status, pln]]);
          found = true; break;
        }
      }
    }
    if (!found) sh.appendRow([data.date, data.cls, ln, data.memo||'', status, pln]);
    return { success: true };
  } catch(e) { return { success: false, message: e.toString() }; }
}

// 주간 예상 차시 일괄 입력 — items=[{date,cls,plannedLessonNo}].
// overwrite=false: 기록 있으면 건너뜀(최초 채움). overwrite=true: 예상차시만 덮어씀(실제수업·취소·이동은 보존).
function bulkFillPlanned(items, groupId, overwrite) {
  try {
    if (!items || !items.length) return { success: true, count: 0 };
    var gid = groupId || '기본';
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = _ensureSh(ss, _sn('진도체크', gid), ['날짜','반','실제차시','메모','상태','예상차시'], '#10b981');
    var info = {}; // key → { row, protected }
    if (sh.getLastRow() >= 2) {
      var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues();
      for (var i = 0; i < rows.length; i++) {
        var st = String(rows[i][4] || '').trim();
        if (st.indexOf('받음:') === 0) continue; // 이동받은 수업 행 제외
        var rd = rows[i][0] instanceof Date ? Utilities.formatDate(rows[i][0], 'Asia/Seoul', 'yyyy-MM-dd') : String(rows[i][0]).trim();
        var actual = Number(rows[i][2]) || 0;
        // 보존 대상: 실제 수업 기록됨(실제>0) 또는 취소/이동 등 상태 있음
        info[rd + '_' + String(rows[i][1]).trim()] = { row: i + 2, prot: (actual > 0 || st !== '') };
      }
    }
    var toAppend = [], updated = 0;
    items.forEach(function(it) {
      var key = String(it.date).trim() + '_' + String(it.cls).trim();
      var ex = info[key];
      var pln = Number(it.plannedLessonNo) || 0;
      if (ex) {
        if (ex.prot) return;                 // 실제수업·취소·이동 → 보존
        if (overwrite) { sh.getRange(ex.row, 3, 1, 4).setValues([[0, '', '', pln]]); updated++; } // 예상차시만 갱신
      } else {
        toAppend.push([String(it.date), String(it.cls), 0, '', '', pln]);
      }
    });
    if (toAppend.length) sh.getRange(sh.getLastRow() + 1, 1, toAppend.length, 6).setValues(toAppend);
    return { success: true, count: toAppend.length + updated };
  } catch(e) { return { success: false, message: e.toString() }; }
}

function deleteSyllabusCheck(date, cls, groupId) {
  try {
    var gid = groupId || '기본';
    var sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(_sn('진도체크', gid));
    if (!sh || sh.getLastRow() < 2) return { success: true };
    // '받음:' 행은 deleteMovedInLesson 전용 — 여기서 같이 지우면 이동받은 수업이 사라진다
    var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues();
    for (var i = rows.length - 1; i >= 0; i--) {
      if (String(rows[i][4] || '').trim().indexOf('받음:') === 0) continue;
      var rowDate = rows[i][0] instanceof Date
        ? Utilities.formatDate(rows[i][0], 'Asia/Seoul', 'yyyy-MM-dd')
        : String(rows[i][0]).trim();
      if (rowDate === String(date).trim() && String(rows[i][1]).trim() === String(cls).trim()) sh.deleteRow(i + 2);
    }
    return { success: true };
  } catch(e) { return { success: false, message: e.toString() }; }
}

function saveSylClassList(classes, groupId) {
  try {
    var gid = groupId || '기본';
    // 기본 그룹은 학생명부에서 자동 감지 — 저장 불필요
    if (gid !== '기본') {
      var ss = SpreadsheetApp.openById(SHEET_ID);
      updateGroup({ id: gid, name: gid, classes: classes });
    }
    return { success: true };
  } catch(e) { return { success: false, message: e.toString() }; }
}

// 이동받은 수업 저장 — status='받음:sourceDate[|서브상태]' 행 추가/갱신
// data: { date, cls, lessonNo, plannedLessonNo, sourceDate, memo, period, subStatus }
//   서브상태로 일반 수업과 동일하게 취소·재이동 표현 가능.
//   행 매칭은 sourceDate 기준(서브상태 무시) — 상태만 바뀌어도 같은 행을 갱신해야 하므로.
function saveMovedInLesson(data, groupId) {
  try {
    var gid = groupId || '기본';
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = _ensureSh(ss, _sn('진도체크', gid), ['날짜','반','실제차시','메모','상태','예상차시'], '#10b981');
    var srcDate = String(data.sourceDate || '');
    var status = _buildMovedStatus_(srcDate, data.subStatus);
    var ln  = data.lessonNo || 0;
    var pln = data.plannedLessonNo || ln; // 미지정 시 실제와 동일
    var period = parseInt(data.period) || 0; // G열(7) 이동 교시
    var found = false;
    if (sh.getLastRow() >= 2) {
      var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues();
      for (var i = 0; i < rows.length; i++) {
        var rowDate = rows[i][0] instanceof Date
          ? Utilities.formatDate(rows[i][0], 'Asia/Seoul', 'yyyy-MM-dd')
          : String(rows[i][0]).trim();
        if (rowDate !== String(data.date).trim()) continue;
        if (String(rows[i][1]).trim() !== String(data.cls).trim()) continue;
        if (_parseMovedStatus_(rows[i][4]).src !== srcDate) continue; // 서브상태 무관 매칭
        sh.getRange(i + 2, 1, 1, 7).setValues([[data.date, data.cls, ln, data.memo||'', status, pln, period]]);
        found = true; break;
      }
    }
    if (!found) sh.appendRow([data.date, data.cls, ln, data.memo||'', status, pln, period]);
    return { success: true };
  } catch(e) { return { success: false, message: e.toString() }; }
}

// 이동받은 수업 삭제 — 해당 sourceDate 의 '받음:' 행 제거 (서브상태 무관)
function deleteMovedInLesson(date, cls, sourceDate, groupId) {
  try {
    var gid = groupId || '기본';
    var sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(_sn('진도체크', gid));
    if (!sh || sh.getLastRow() < 2) return { success: true };
    var src = String(sourceDate);
    var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues();
    for (var i = rows.length - 1; i >= 0; i--) {
      var rowDate = rows[i][0] instanceof Date
        ? Utilities.formatDate(rows[i][0], 'Asia/Seoul', 'yyyy-MM-dd')
        : String(rows[i][0]).trim();
      if (rowDate === String(date).trim() && String(rows[i][1]).trim() === String(cls).trim()
          && _parseMovedStatus_(rows[i][4]).src === src) {
        sh.deleteRow(i + 2);
      }
    }
    return { success: true };
  } catch(e) { return { success: false, message: e.toString() }; }
}


// =====================================================
// 일괄 처리 (기간 취소/해제, 하루 완료)
// =====================================================

// 진도체크 시트의 기존 행 목록 ('받음:' 행 제외 — 이동받은 수업은 별도 관리)
function _checkRowList_(sh) {
  var list = [];
  if (sh.getLastRow() < 2) return list;
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues();
  for (var i = 0; i < rows.length; i++) {
    var st = String(rows[i][4] || '').trim();
    if (st.indexOf('받음:') === 0) continue;
    var ds = rows[i][0] instanceof Date
      ? Utilities.formatDate(rows[i][0], 'Asia/Seoul', 'yyyy-MM-dd')
      : String(rows[i][0]).trim();
    list.push({ row: i + 2, date: ds, cls: String(rows[i][1] || '').trim(), ln: parseInt(rows[i][2]) || 0, status: st });
  }
  return list;
}

// 기간 일괄 변동 — mode: 'cancel'(기간 내 예정 수업 일괄 취소) | 'restore'(기간 내 취소 행 일괄 삭제)
// 이미 차시가 기록됐거나 이동 처리된 날은 보호(건너뜀)
function bulkChangeLessons(groupId, mode, start, end, classes, reason) {
  try {
    var gid = groupId || '기본';
    if (!start || !end) return { success: false, message: '기간을 입력하세요.' };
    if (start > end) return { success: false, message: '시작일이 종료일보다 늦습니다.' };
    var targets = (classes || []).filter(Boolean);
    if (targets.length === 0) return { success: false, message: '대상 반을 선택하세요.' };
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = _ensureSh(ss, _sn('진도체크', gid), ['날짜','반','실제차시','메모','상태','예상차시'], '#10b981');
    var existing = _checkRowList_(sh);
    var applied = 0, skipped = 0;

    // 이동받은 수업(받음: 행)도 '그 날의 수업'이므로 일괄 변동 대상에 포함한다.
    // 서브상태('받음:원래날짜|취소:사유')로 일반 수업과 동일하게 취소를 표현한다.
    function _movedInRowsInRange_() {
      var out = [];
      if (sh.getLastRow() < 2) return out;
      var raw = sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues();
      for (var i = 0; i < raw.length; i++) {
        var st = String(raw[i][4] || '').trim();
        if (st.indexOf('받음:') !== 0) continue;
        var ds = raw[i][0] instanceof Date
          ? Utilities.formatDate(raw[i][0], 'Asia/Seoul', 'yyyy-MM-dd')
          : String(raw[i][0]).trim();
        if (ds < start || ds > end) continue;
        if (targets.indexOf(String(raw[i][1] || '').trim()) < 0) continue;
        var mi = _parseMovedStatus_(st);
        out.push({ row: i + 2, memo: String(raw[i][3] || '').trim(), src: mi.src, sub: mi.sub, ln: parseInt(raw[i][2]) || 0 });
      }
      return out;
    }

    if (mode === 'restore') {
      var delRows = [];
      existing.forEach(function(e) {
        if (e.date >= start && e.date <= end && targets.indexOf(e.cls) >= 0 && e.status.indexOf('취소') === 0) delRows.push(e.row);
      });
      delRows.sort(function(a, b) { return b - a; }).forEach(function(r) { sh.deleteRow(r); applied++; });
      // 이동받은 수업의 취소 서브상태 해제 (행은 유지 — 수업 자체는 그 날에 그대로 있음)
      _movedInRowsInRange_().forEach(function(m) {
        var hadSubCancel = m.sub.indexOf('취소') === 0;
        var hadMemoCancel = !m.sub && CANCEL_MEMOS.indexOf(m.memo) >= 0; // 구버전 메모 꼼수
        if (!hadSubCancel && !hadMemoCancel) return;
        sh.getRange(m.row, 5).setValue(_buildMovedStatus_(m.src, ''));
        if (hadMemoCancel) sh.getRange(m.row, 4).setValue('');
        applied++;
      });
      return { success: true, applied: applied, skipped: 0 };
    }

    var status = '취소' + (reason ? ':' + reason : '');
    var map = {};
    existing.forEach(function(e) { map[e.date + '||' + e.cls] = e; });
    var schedule = _computeSchedule_(gid, ss);
    var appendRows = [];
    targets.forEach(function(cls) {
      (schedule[cls] || []).forEach(function(ds) {
        if (ds < start || ds > end) return;
        var e = map[ds + '||' + cls];
        if (e) {
          if (e.ln > 0 || e.status.indexOf('이동:') === 0) { skipped++; return; }
          sh.getRange(e.row, 1, 1, 6).setValues([[ds, cls, 0, '', status, 0]]);
          applied++;
        } else {
          appendRows.push([ds, cls, 0, '', status, 0]);
          applied++;
        }
      });
    });
    if (appendRows.length > 0) sh.getRange(sh.getLastRow() + 1, 1, appendRows.length, 6).setValues(appendRows);
    // 이동받은 수업도 동일하게 취소 — 서브상태에 '취소[:사유]' 기록 (일반 수업과 같은 규칙)
    _movedInRowsInRange_().forEach(function(m) {
      if (m.sub.indexOf('이동:') === 0) { skipped++; return; }   // 이미 다른 날로 보낸 건 건너뜀
      sh.getRange(m.row, 3).setValue(0);
      sh.getRange(m.row, 5).setValue(_buildMovedStatus_(m.src, status));
      if (CANCEL_MEMOS.indexOf(m.memo) >= 0) sh.getRange(m.row, 4).setValue(''); // 구버전 메모 꼼수 정리
      applied++;
    });
    return { success: true, applied: applied, skipped: skipped };
  } catch(e) { return { success: false, message: e.toString() }; }
}

// 하루 일괄 완료 — entries: [{cls, lessonNo, plannedLessonNo}] (이미 기록된 반은 보호)
function bulkCompleteDay(date, entries, groupId) {
  try {
    var gid = groupId || '기본';
    if (!date || !entries || entries.length === 0) return { success: false, message: '완료 처리할 수업이 없습니다.' };
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = _ensureSh(ss, _sn('진도체크', gid), ['날짜','반','실제차시','메모','상태','예상차시'], '#10b981');
    var map = {};
    _checkRowList_(sh).forEach(function(e) { if (e.date === date) map[e.cls] = e; });
    var applied = 0, appendRows = [];
    entries.forEach(function(en) {
      var cls = String(en.cls || '').trim();
      var ln = parseInt(en.lessonNo) || 0;
      if (!cls || !ln) return;
      var pln = parseInt(en.plannedLessonNo) || ln;
      var e = map[cls];
      if (e) {
        if (e.ln > 0 || e.status) return; // 기록·취소·이동된 반은 건너뜀
        sh.getRange(e.row, 1, 1, 6).setValues([[date, cls, ln, '', '', pln]]);
      } else {
        appendRows.push([date, cls, ln, '', '', pln]);
      }
      applied++;
    });
    if (appendRows.length > 0) sh.getRange(sh.getLastRow() + 1, 1, appendRows.length, 6).setValues(appendRows);
    return { success: true, applied: applied };
  } catch(e) { return { success: false, message: e.toString() }; }
}

// ── 초기 설정 (SHEET_ID 미설정 시 setup 화면) ──────────
function _setupPage_() {
  return HtmlService.createHtmlOutputFromFile('setup')
    .setTitle('초기 설정')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function saveSheetId(input) {
  try {
    var props = PropertiesService.getScriptProperties();
    if (props.getProperty('SHEET_ID')) return { success: false, message: '이미 설정되어 있어요. 변경하려면 GAS 편집기 > 프로젝트 설정 > 스크립트 속성에서 SHEET_ID를 삭제한 뒤 다시 열어주세요.' };
    var id = String(input || '').trim();
    var m = id.match(/\/d\/([a-zA-Z0-9_-]{20,})/);
    if (m) id = m[1];
    if (!/^[a-zA-Z0-9_-]{20,}$/.test(id)) return { success: false, message: '스프레드시트 ID 형식이 아니에요. 주소창의 URL 전체를 붙여넣어 보세요.' };
    var ss = SpreadsheetApp.openById(id);
    var name = ss.getName();
    var warn = ss.getSheetByName('시스템설정') ? '' : '\n⚠️ 시스템설정 시트가 없는 스프레드시트예요. 교사용 대시보드에서 만든 스프레드시트가 맞는지 확인해주세요.';
    props.setProperty('SHEET_ID', id);
    return { success: true, message: '"' + name + '" 연결 완료!' + warn };
  } catch (e) {
    return { success: false, message: '스프레드시트를 열 수 없어요. ID와 접근 권한을 확인해주세요.' };
  }
}

// 학생명부는 인증 시트(StudentAuth)가 단일 출처. 명부 시트 객체 직접 접근용 헬퍼.
var _authRosterSs_ = null;
function _authRoster_() {
  if (!_authRosterSs_) _authRosterSs_ = SpreadsheetApp.openById(StudentAuth.getAuthSheetId());
  return _authRosterSs_.getSheetByName('학생명부');
}
