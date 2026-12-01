// =====================================================
// 우리 반 설문 — 교사용 (제작 + 통계 분석)
// 데이터: 전용 '설문 시트'(설문목록·설문응답)
// 공통(명부·설정·앱URL)은 ClassCore 라이브러리(식별자 StudentAuth)에 위임
// =====================================================

// ── 설문 시트 (전용) ───────────────────────────────────────
var _cachedSurveySs = null;
function _surveySs() {
  if (_cachedSurveySs) return _cachedSurveySs;
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SURVEY_SHEET_ID');
  var ss;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch(_) {} }
  if (!ss) { ss = SpreadsheetApp.create('설문 데이터'); props.setProperty('SURVEY_SHEET_ID', ss.getId()); }
  _ensureSurveySheets(ss);
  // 설문 시트 ID를 ClassCore에 공유 (다른 앱·포털 참조용)
  try { if (StudentAuth.getConfig('설문시트ID', '') !== ss.getId()) StudentAuth.setConfig('설문시트ID', ss.getId()); } catch(_) {}
  _cachedSurveySs = ss;
  return ss;
}

function _ensureSurveySheets(ss) {
  function mk(name, headers) {
    if (ss.getSheetByName(name)) return;
    var sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers])
      .setFontWeight('bold').setBackground('#0d9488').setFontColor('white');
    sh.setFrozenRows(1);
  }
  mk('설문목록', ['ID', '날짜', '제목', '상태', '질문JSON', '안내문']);
  mk('설문응답', ['날짜', '설문ID', '학번', '이름', '답변']);
  var def = ss.getSheetByName('시트1') || ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1) { try { ss.deleteSheet(def); } catch(_) {} }
}

// 이 앱의 배포 URL을 ClassCore 앱 URL 레지스트리에 기록 (포털 카드용)
function _registerAppUrl_(key) {
  try {
    var cache = CacheService.getScriptCache();
    var ck = 'appUrlReg_' + key;
    if (cache && cache.get(ck)) return;
    var url = ScriptApp.getService().getUrl() || '';
    if (!url || url.indexOf('/dev') >= 0) return;
    StudentAuth.registerAppUrl(key.replace('바로가기_', ''), url);
    if (cache) cache.put(ck, '1', 21600);
  } catch (e) {}
}

function doGet() {
  _registerAppUrl_('바로가기_설문');
  try { StudentAuth.registerAppUrl('설문관리', ScriptApp.getService().getUrl()); } catch(_) {}
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('우리 반 설문')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// 초기 데이터: 담임반 + 명부 + 설문 목록/응답
function getInitData() {
  try {
    var hrStr = StudentAuth.getConfig('담임반', '');
    var roster = [];
    var rd = StudentAuth.getRosterValues();
    for (var i = 1; i < rd.length; i++) {
      var sid = String(rd[i][1] || '').trim();
      if (!sid) continue;
      var cls = sid.length >= 2 ? (sid.substring(0, 1) + '학년 ' + sid.substring(1, 2) + '반') : '기타';
      roster.push({ id: sid, name: String(rd[i][2] || '').trim(), cls: cls });
    }
    var sv = getSurveyData();
    return { success: true, homeroom: hrStr, roster: roster, surveys: sv.surveys || [], surveyRes: sv.surveyRes || [] };
  } catch(e) { return { success: false, message: e.toString() }; }
}

function getSurveyData() {
  try {
    var ss = _surveySs();
    var surveys = [], surveyRes = [];
    var svSheet = ss.getSheetByName("설문목록");
    if (svSheet && svSheet.getLastRow() >= 2) {
      var svData = svSheet.getDataRange().getValues();
      for (var i = 1; i < svData.length; i++) {
        if (svData[i][0]) surveys.push({
          id: svData[i][0],
          date: svData[i][1] ? Utilities.formatDate(new Date(svData[i][1]), "Asia/Seoul", "yyyy-MM-dd") : "",
          title: svData[i][2], status: svData[i][3], questions: svData[i][4],
          guide: String(svData[i][5] || '').trim()
        });
      }
    }
    var srSheet = ss.getSheetByName("설문응답");
    if (srSheet && srSheet.getLastRow() >= 2) {
      var srData = srSheet.getDataRange().getValues();
      for (var i = 1; i < srData.length; i++) {
        if (srData[i][1]) surveyRes.push({
          date: srData[i][0] ? Utilities.formatDate(new Date(srData[i][0]), "Asia/Seoul", "MM/dd HH:mm") : "",
          svId: srData[i][1], stuId: srData[i][2], stuName: srData[i][3], answers: srData[i][4]
        });
      }
    }
    return { success: true, surveys: surveys.reverse(), surveyRes: surveyRes };
  } catch(e) { return { success: false, message: e.toString() }; }
}

function saveNewSurvey(payload) {
  try {
    _surveySs().getSheetByName("설문목록").appendRow(["SV_" + new Date().getTime(), new Date(), payload.title, "대기중", payload.questions, payload.guide || ""]);
    return { success: true };
  } catch(e) { return { success: false, message: e.toString() }; }
}

function updateSurvey(payload) {
  try {
    var sheet = _surveySs().getSheetByName('설문목록');
    if (!sheet) return { success: false, message: '설문목록 시트 없음' };
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === String(payload.svId).trim()) {
        sheet.getRange(i + 1, 3).setValue(payload.title);
        sheet.getRange(i + 1, 5).setValue(payload.questions);
        if (payload.guide !== undefined) sheet.getRange(i + 1, 6).setValue(payload.guide || '');
        return { success: true };
      }
    }
    return { success: false, message: '해당 설문을 찾을 수 없습니다.' };
  } catch(e) { return { success: false, message: e.toString() }; }
}

function updateSurveyStatus(svId, newStatus) {
  try {
    var sheet = _surveySs().getSheetByName("설문목록");
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === svId) {
        if (newStatus === "진행중") {
          for (var j = 1; j < data.length; j++) {
            if (data[j][3] === "진행중") sheet.getRange(j + 1, 4).setValue("마감됨");
          }
        }
        sheet.getRange(i + 1, 4).setValue(newStatus); return { success: true };
      }
    }
    return { success: false, message: "설문 찾기 실패" };
  } catch(e) { return { success: false, message: e.toString() }; }
}

function deleteSurvey(svId) {
  try {
    var sheet = _surveySs().getSheetByName('설문목록');
    if (!sheet) return { success: false, message: '설문목록 시트 없음' };
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === String(svId).trim()) {
        sheet.deleteRow(i + 1);
        return { success: true };
      }
    }
    return { success: false, message: '해당 설문을 찾을 수 없습니다.' };
  } catch(e) { return { success: false, message: e.toString() }; }
}

// ══════════════════════════════════════════════════════════════
//  추천 랭킹 집계 — 모든 설문의 dynamic 질문 중 '추천/칭찬' 성격만 모아 Top N
// ══════════════════════════════════════════════════════════════
// opts = { top:10, svIds:[...], includeNegative:false }
// 반환: { success, totalResponses, scanned, positive:[{sid,name,count,fromSurveys,sampleReasons:[]}], negative:[...] }
function getPraiseRanking(opts) {
  try {
    opts = opts || {};
    var N = Math.max(1, Math.min(50, parseInt(opts.top) || 10));
    var includeNeg = !!opts.includeNegative;
    var svFilter = Array.isArray(opts.svIds) && opts.svIds.length ? opts.svIds : null;

    var sv = getSurveyData();
    var surveys = sv.surveys || [];
    var surveyRes = sv.surveyRes || [];

    // 설문별 질문 배열 파싱 + dynamic 인덱스 분류 (positive / negative)
    var POS = /(칭찬|좋은|잘|열심|밝|친절|배려|도움|긍정|적극|고마|성실|노력|예의|훌륭)/;
    var NEG = /(흐트|소란|방해|부정|나쁜|문제|흐리|욕|괴롭|따돌|힘들게|불편)/;
    var svInfo = {}; // svId → { title, posIdx:[], negIdx:[] }
    surveys.forEach(function(sv){
      var info = { title: sv.title || '', posIdx: [], negIdx: [] };
      var qs = [];
      try { qs = JSON.parse(sv.questions || '[]'); } catch(_) { qs = []; }
      qs.forEach(function(q, i){
        if (!q || q.type !== 'dynamic') return;
        var t = String(q.text || '');
        if (NEG.test(t) && !POS.test(t)) info.negIdx.push(i);
        else info.posIdx.push(i); // 기본: positive 로 간주 (모호한 dynamic도 긍정 쪽)
      });
      svInfo[sv.id] = info;
    });

    // 집계
    var posAgg = {}, negAgg = {};  // key: '학번 이름' → { sid, name, count, fromSurveys:Set, reasons:[] }
    function bump(agg, key, svTitle, reason) {
      if (!agg[key]) {
        var m = key.match(/^(\d{3,6})\s+(.+)$/);
        agg[key] = { sid: m ? m[1] : '', name: m ? m[2] : key, count: 0, fromSurveys: {}, reasons: [] };
      }
      agg[key].count++;
      agg[key].fromSurveys[svTitle] = (agg[key].fromSurveys[svTitle] || 0) + 1;
      if (reason && agg[key].reasons.length < 3) agg[key].reasons.push(reason);
    }

    var scanned = 0;
    surveyRes.forEach(function(r){
      if (svFilter && svFilter.indexOf(r.svId) < 0) return;
      var info = svInfo[r.svId]; if (!info) return;
      var ans; try { ans = JSON.parse(r.answers); } catch(_) { return; }
      if (!Array.isArray(ans)) return;
      scanned++;
      info.posIdx.forEach(function(i){
        var obj = ans[i];
        if (obj && typeof obj === 'object' && !Array.isArray(obj)) {
          Object.keys(obj).forEach(function(k){ bump(posAgg, k, info.title, obj[k]); });
        } else if (Array.isArray(obj)) {
          obj.forEach(function(k){ if (typeof k === 'string') bump(posAgg, k, info.title, ''); });
        }
      });
      if (includeNeg) info.negIdx.forEach(function(i){
        var obj = ans[i];
        if (obj && typeof obj === 'object' && !Array.isArray(obj)) {
          Object.keys(obj).forEach(function(k){ bump(negAgg, k, info.title, obj[k]); });
        }
      });
    });

    function toList(agg) {
      return Object.keys(agg).map(function(k){
        var v = agg[k];
        return {
          sid: v.sid, name: v.name, count: v.count,
          fromSurveys: v.fromSurveys,
          sampleReasons: v.reasons
        };
      }).sort(function(a,b){ return b.count - a.count; }).slice(0, N);
    }

    return {
      success: true,
      totalResponses: surveyRes.length,
      scanned: scanned,
      surveysScanned: surveys.length,
      positive: toList(posAgg),
      negative: includeNeg ? toList(negAgg) : []
    };
  } catch(e) { return { success: false, message: e.toString() }; }
}

// Apps Script Editor 에서 ▶ 실행용 (로그에 Top 10 출력)
function logPraiseRanking() {
  var r = getPraiseRanking({ top: 10 });
  if (!r.success) { Logger.log('ERROR: ' + r.message); return; }
  Logger.log('설문 ' + r.surveysScanned + '개 · 응답 ' + r.scanned + '/' + r.totalResponses + ' 집계');
  Logger.log('── 추천 Top 10 ──');
  r.positive.forEach(function(p, i){
    Logger.log((i+1) + '. ' + p.name + ' (' + p.sid + ') — ' + p.count + '표  / 설문: ' + Object.keys(p.fromSurveys).join(', '));
    if (p.sampleReasons && p.sampleReasons.length) {
      p.sampleReasons.forEach(function(rs){ Logger.log('    · ' + rs); });
    }
  });
}

// ══════════════════════════════════════════════════════════════
//  PWA 전환 — doPost RPC + 교사 로그인 게이트 (StudentAuth=코어 공용)
//  프론트(fcm-sw/survey/)가 google.script.run 어댑터로 호출.
// ══════════════════════════════════════════════════════════════
function teacherLogin(pw)             { return StudentAuth.teacherLogin(pw); }
function teacherLogout(token)         { try { return StudentAuth.teacherLogout(token); } catch(_) { return { success: true }; } }
function validateTeacherSession(token){ return StudentAuth.verifyTeacher(token); }

var RPC_WHITELIST = [
  'getInitData', 'getSurveyData', 'saveNewSurvey', 'updateSurvey', 'updateSurveyStatus', 'deleteSurvey',
  'getPraiseRanking',
  'teacherLogin', 'teacherLogout', 'validateTeacherSession'
];
var RPC_NOAUTH = ['teacherLogin', 'teacherLogout', 'validateTeacherSession'];
function _atOk_(token) { try { var v = StudentAuth.verifyTeacher(token); return (v === true) || !!(v && (v.success || v.valid || v.ok)); } catch(_) { return false; } }
function doPost(e) {
  var out;
  try {
    var req = JSON.parse(e.postData.contents);
    if (RPC_WHITELIST.indexOf(req.fn) < 0) throw new Error('허용되지 않은 함수: ' + req.fn);
    if (RPC_NOAUTH.indexOf(req.fn) < 0 && !_atOk_(req.token)) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: '로그인이 필요해요', needAuth: true })).setMimeType(ContentService.MimeType.JSON);
    }
    var fn = globalThis[req.fn];
    if (typeof fn !== 'function') throw new Error('함수를 찾을 수 없음: ' + req.fn);
    out = { ok: true, result: fn.apply(null, req.args || []) };
  } catch (err) { out = { ok: false, error: String(err && err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
