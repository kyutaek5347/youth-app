// =========================================================================
// 구미제일감리교회 라이트 청년부 Google Apps Script (v10.206 · 캘린더 직접 연동 통합본)
// 지원 기능:
//  1) 구글 캘린더(.ics) 직접 조회 (fetch_calendar_ics · 외부 프록시 없이 즉시 응답)
//  2) 10개 탭 고속 배치 동기화 · 스키마 자동 대조 · 현황/운영 탭 재정비 · 구버전 정리
//  3) 날짜별 셀 주간 출석부 생성(가로 A4 양식 · 합계 수식) & 출석부 전용 시트 분리
//  4) 매시간 무인 주간 시트 자동 생성 (checkAndAutoCreateWeeklySheetHourly · 추가 권한 불필요)
//  5) 4개 보안 감사 로그(중복 차단) · 연도/행수 자동 분리 · 백업 시트 1클릭 이관
//  6) 유튜브 영상 · 채널 서버 정밀 검사 (youtube_inspect / youtube_channel_inspect)
// =========================================================================

var SCRIPT_VERSION = 'v10.206-calendar-direct';

var TAB_MEMBERS      = '회원 명단';
var TAB_ADMINS       = '관리자 명단';
var TAB_INQUIRIES    = '문의 내역';
var TAB_VIDEOS       = '설교·CCM 영상';
var TAB_NOTICES      = '공지·광고 목록';
var TAB_LOG_ENTRY    = '관리자 입퇴장 로그';
var TAB_LOG_RENAME   = '이름 변경 로그';
var TAB_LOG_ADMIN    = '관리자 활동 로그';
var TAB_LOG_MEMBER   = '이용자 활동 로그';

var LOG_TABS = [TAB_LOG_ENTRY, TAB_LOG_RENAME, TAB_LOG_ADMIN, TAB_LOG_MEMBER];
var DEPRECATED_TABS = ['출석부', '생일 변경 로그'];

var PROP_WEEKLY_AUTO      = 'RIGHT_YOUTH_WEEKLY_AUTO_V2';
var PROP_WEEKLY_TEMPLATE  = 'RIGHT_YOUTH_WEEKLY_TEMPLATE_V2';
var PROP_ATT_SHEET_URL    = 'RIGHT_YOUTH_ATT_SHEET_URL_V2';
var PROP_LOG_ARCHIVE_URL  = 'RIGHT_YOUTH_LOG_ARCHIVE_URL_V2';
var PROP_LOG_RETENTION    = 'RIGHT_YOUTH_LOG_RETENTION_V2';
var PROP_LAST_HOURLY_TS   = 'RIGHT_YOUTH_LAST_HOURLY_TS';
var PROP_LAST_HOURLY_AT   = 'RIGHT_YOUTH_LAST_HOURLY_AT';

var HEADERS_MEMBERS   = ['성명', '역할', '가입일', '상태', '이전 이름', '최근 갱신'];
var HEADERS_ADMINS    = ['성명', '상태', '최초 등록일', '최근 접속일', '재입장 횟수', '이름변경 횟수', '이전 이름', '비고'];
var HEADERS_INQUIRIES = ['ID', '분류', '상태', '작성자', '역할', '제목', '내용', '작성일', '수정일', '관리자 답변', '답변자', '답변일'];
var HEADERS_VIDEOS    = ['ID', '구분', '분류·콘티', '제목', '채널명', '공식인증', '상태', '등록자', '등록일', '승인·반려정보', '메모', 'URL'];
var HEADERS_NOTICES   = ['ID', '구분', '게시상태', '공개대상', '상단고정', '제목', '내용', '등록일', '갱신일'];
var HEADERS_LOG       = ['기록ID', '날짜', '시각', '구분', '행위자', '분류', '작업', '대상', '변경 전', '변경 후', '상세·비고'];

// ==================== 1. 웹 앱 진입점 (GET / POST) ====================
function doGet(e) {
  return jsonOut({
    ok: true,
    version: SCRIPT_VERSION,
    message: '라이트 청년부 Apps Script 정상 작동 중 (캘린더 직접 연동 · 10탭 통합)',
    time: formatKstDateTime_(new Date())
  });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  var locked = false;
  try {
    var raw = (e && e.postData && e.postData.contents) ? String(e.postData.contents) : '{}';
    var data = {};
    try { data = JSON.parse(raw); } catch (parseErr) { data = {}; }
    var action = String(data.action || '').trim();

    // 1) 읽기 전용·외부 통신 요청은 시트 락 없이 즉시 병렬 처리
    if (action === 'fetch_calendar_ics') {
      return jsonOut(handleFetchCalendarIcs_(data));
    }
    if (action === 'youtube_inspect') {
      return jsonOut(handleYoutubeInspect_(data));
    }
    if (action === 'youtube_channel_inspect') {
      return jsonOut(handleYoutubeChannelInspect_(data));
    }

    // 2) 시트 쓰기/조회 요청은 최대 25초 락 획득
    locked = lock.tryLock(25000);
    if (!locked) {
      return jsonOut({ ok: false, version: SCRIPT_VERSION, error: 'busy_lock_timeout' });
    }

    var props = PropertiesService.getScriptProperties();
    if (data.attendanceSheetUrl !== undefined) {
      var attUrlClean = String(data.attendanceSheetUrl || '').trim();
      if (attUrlClean) props.setProperty(PROP_ATT_SHEET_URL, attUrlClean);
      else props.deleteProperty(PROP_ATT_SHEET_URL);
    }
    if (data.logArchiveSheetUrl !== undefined) {
      var archUrlClean = String(data.logArchiveSheetUrl || '').trim();
      if (archUrlClean) props.setProperty(PROP_LOG_ARCHIVE_URL, archUrlClean);
      else props.deleteProperty(PROP_LOG_ARCHIVE_URL);
    }

    var mainSS = SpreadsheetApp.getActiveSpreadsheet();

    if (action === 'inspect_schema') {
      return jsonOut(buildSchemaInspectResponse_(mainSS, data));
    }

    if (action === 'member_upsert') {
      upsertMembersBatch_(mainSS, [data]);
      return jsonOut(buildActionOk_(mainSS, { updated: 1 }));
    }

    if (action === 'admin_upsert') {
      upsertAdminsBatch_(mainSS, [data]);
      return jsonOut(buildActionOk_(mainSS, { updated: 1 }));
    }

    if (action === 'admin_entry_log') {
      if (data.adminRow && typeof data.adminRow === 'object') {
        upsertAdminsBatch_(mainSS, [data.adminRow]);
      }
      appendLogsBatch_(mainSS, [{
        sheetTab: TAB_LOG_ENTRY,
        logId: String(data.logId || ('adm_' + Date.now())),
        actorType: 'admin',
        actorName: String(data.name || '관리자'),
        category: '보안·설정',
        actionLabel: String(data.status || '관리자 입장'),
        target: String(data.name || ''),
        beforeVal: '',
        afterVal: String(data.status || ''),
        detail: String(data.note || ''),
        time: String(data.time || formatKstDateTime_(new Date()))
      }]);
      return jsonOut(buildActionOk_(mainSS, { logged: 1 }));
    }

    if (action === 'inquiry_upsert') {
      upsertInquiriesBatch_(mainSS, [data]);
      return jsonOut(buildActionOk_(mainSS, { updated: 1 }));
    }

    if (action === 'inquiry_delete') {
      deleteById_(mainSS, TAB_INQUIRIES, String(data.id || ''));
      return jsonOut(buildActionOk_(mainSS, { deleted: 1 }));
    }

    if (action === 'video_upsert') {
      upsertVideosBatch_(mainSS, [data]);
      return jsonOut(buildActionOk_(mainSS, { updated: 1 }));
    }

    if (action === 'video_delete') {
      deleteById_(mainSS, TAB_VIDEOS, String(data.id || ''));
      return jsonOut(buildActionOk_(mainSS, { deleted: 1 }));
    }

    if (action === 'notice_upsert') {
      upsertNoticesBatch_(mainSS, [data]);
      return jsonOut(buildActionOk_(mainSS, { updated: 1 }));
    }

    if (action === 'notice_delete') {
      deleteById_(mainSS, TAB_NOTICES, String(data.id || ''));
      return jsonOut(buildActionOk_(mainSS, { deleted: 1 }));
    }

    if (action === 'audit_log') {
      appendLogsBatch_(mainSS, [data]);
      return jsonOut(buildActionOk_(mainSS, { logged: 1 }));
    }

    if (action === 'weekly_attendance_sync') {
      if (data.weeklyTemplate) {
        props.setProperty(PROP_WEEKLY_TEMPLATE, JSON.stringify(data.weeklyTemplate));
      }
      var attSS = getAttendanceSpreadsheet_(mainSS, data.attendanceSheetUrl);
      var syncedName = '';
      if (data.weekly && typeof data.weekly === 'object') {
        syncedName = renderWeeklyAttendanceSheet_(attSS, data.weekly);
      }
      return jsonOut(buildActionOk_(mainSS, { tabName: syncedName }));
    }

    if (action === 'weekly_schedule_set') {
      if (data.weeklyAuto && typeof data.weeklyAuto === 'object') {
        props.setProperty(PROP_WEEKLY_AUTO, JSON.stringify(data.weeklyAuto));
      }
      if (data.weeklyTemplate && typeof data.weeklyTemplate === 'object') {
        props.setProperty(PROP_WEEKLY_TEMPLATE, JSON.stringify(data.weeklyTemplate));
      }
      var resTrig = buildSchemaInspectResponse_(mainSS, data);
      resTrig.message = '주간 시트 무인 자동 생성 예약이 구글 서버에 저장되었습니다.';
      return jsonOut(resTrig);
    }

    if (action === 'log_retention_set') {
      var ret = data.logRetention && typeof data.logRetention === 'object' ? data.logRetention : {};
      var savedRet = {
        maxRows: Math.max(0, Number(ret.maxRows || 0)),
        yearlyRotate: ret.yearlyRotate !== undefined ? !!ret.yearlyRotate : true
      };
      props.setProperty(PROP_LOG_RETENTION, JSON.stringify(savedRet));
      var inspRet = buildSchemaInspectResponse_(mainSS, data);
      inspRet.message = '로그 보관 정책이 저장되었습니다.';
      return jsonOut(inspRet);
    }

    if (action === 'rotate_logs_now') {
      var rotatedTabs = rotateAllLogs_(mainSS, true);
      var inspRot = buildSchemaInspectResponse_(mainSS, data);
      inspRot.rotatedTabs = rotatedTabs;
      return jsonOut(inspRot);
    }

    if (action === 'export_archived_logs_to_backup') {
      var expRes = exportArchivedLogsToBackup_(mainSS, data.logArchiveSheetUrl);
      if (!expRes.ok) {
        return jsonOut({ ok: false, version: SCRIPT_VERSION, error: expRes.error });
      }
      var inspExp = buildSchemaInspectResponse_(mainSS, data);
      inspExp.movedTabs = expRes.movedTabs;
      inspExp.archiveSheetName = expRes.archiveSheetName;
      return jsonOut(inspExp);
    }

    if (action === 'cleanup_deprecated_tabs') {
      var cleanRes = cleanupDeprecatedTabs_(mainSS, data.attendanceSheetUrl);
      var inspClean = buildSchemaInspectResponse_(mainSS, data);
      inspClean.result = cleanRes;
      return jsonOut(inspClean);
    }

    if (action === 'rebuild_tabs') {
      var rbRes = handleRebuildTabs_(mainSS, data);
      var inspRb = buildSchemaInspectResponse_(mainSS, data);
      inspRb.result = rbRes;
      return jsonOut(inspRb);
    }

    if (action === 'sync_all') {
      var syncCounts = handleSyncAll_(mainSS, data);
      var inspAll = buildSchemaInspectResponse_(mainSS, data);
      inspAll.result = { counts: syncCounts };
      return jsonOut(inspAll);
    }

    return jsonOut({ ok: false, version: SCRIPT_VERSION, error: 'unknown_action: ' + action });
  } catch (err) {
    return jsonOut({
      ok: false,
      version: SCRIPT_VERSION,
      error: String(err && err.message ? err.message : err)
    });
  } finally {
    if (locked) {
      try { lock.releaseLock(); } catch (e2) {}
    }
  }
}

// ==================== 2. 구글 캘린더(.ics) 직접 조회 (CORS 완전 해결) ====================
function handleFetchCalendarIcs_(data) {
  var icsUrl = String(data.icsUrl || '').trim();
  if (!/^https:\/\/calendar\.google\.com\/calendar\/ical\//i.test(icsUrl)) {
    return { ok: false, version: SCRIPT_VERSION, httpCode: 400, error: 'invalid_ics_url' };
  }
  try {
    var resp = UrlFetchApp.fetch(icsUrl, {
      muteHttpExceptions: true,
      followRedirects: true
    });
    var code = resp.getResponseCode();
    var body = resp.getContentText('UTF-8');
    if (code === 200 && body && body.indexOf('BEGIN:VCALENDAR') !== -1) {
      return {
        ok: true,
        version: SCRIPT_VERSION,
        httpCode: 200,
        ics: body,
        source: 'apps_script'
      };
    }
    return {
      ok: false,
      version: SCRIPT_VERSION,
      httpCode: code,
      error: 'http_' + code
    };
  } catch (err) {
    return {
      ok: false,
      version: SCRIPT_VERSION,
      httpCode: 0,
      error: String(err && err.message ? err.message : err)
    };
  }
}

// ==================== 3. 유튜브 영상 · 채널 서버 정밀 조회 ====================
function handleYoutubeInspect_(data) {
  var vid = String(data.videoId || '').trim();
  var rawUrl = String(data.url || '').trim();
  if (!vid && rawUrl) {
    var m = rawUrl.match(/(?:v=|youtu\.be\/|shorts\/|embed\/|live\/)([A-Za-z0-9_-]{11})/);
    if (m) vid = m[1];
  }
  if (!/^[A-Za-z0-9_-]{11}$/.test(vid)) {
    return { ok: false, version: SCRIPT_VERSION, error: 'invalid_video_id' };
  }
  var watchUrl = 'https://www.youtube.com/watch?v=' + vid;
  var title = '';
  var channelName = '';
  var channelUrl = '';
  var channelId = '';
  var handleUrl = '';

  try {
    var oeResp = UrlFetchApp.fetch('https://www.youtube.com/oembed?url=' + encodeURIComponent(watchUrl) + '&format=json', {
      muteHttpExceptions: true
    });
    if (oeResp.getResponseCode() === 200) {
      var oe = JSON.parse(oeResp.getContentText('UTF-8'));
      title = String(oe.title || '').trim();
      channelName = String(oe.author_name || '').trim();
      channelUrl = String(oe.author_url || '').trim();
      var hm = channelUrl.match(/youtube\.com\/(@[^\/?#&]+)/i);
      if (hm) handleUrl = 'https://www.youtube.com/' + decodeURIComponent(hm[1]);
      var cm = channelUrl.match(/\/channel\/(UC[A-Za-z0-9_-]{22})/);
      if (cm) channelId = cm[1];
    }
  } catch (e1) {}

  if (!channelId || !title) {
    try {
      var pResp = UrlFetchApp.fetch(watchUrl, {
        muteHttpExceptions: true,
        headers: { 'Accept-Language': 'ko-KR,ko;q=0.9,en;q=0.8' }
      });
      if (pResp.getResponseCode() === 200) {
        var html = pResp.getContentText('UTF-8');
        if (!channelId) {
          var cidM = html.match(/"channelId"\s*:\s*"(UC[A-Za-z0-9_-]{22})"/);
          if (cidM) channelId = cidM[1];
        }
        if (!channelName) {
          var autM = html.match(/"author"\s*:\s*"([^"]+)"/);
          if (autM) channelName = unescapeJsonStr_(autM[1]);
        }
        if (!title) {
          var titM = html.match(/"title"\s*:\s*"([^"]+)"/);
          if (titM) title = unescapeJsonStr_(titM[1]);
        }
        if (!handleUrl) {
          var hdlM = html.match(/"canonicalBaseUrl"\s*:\s*"\/(@[^"\\]+)"/);
          if (hdlM) handleUrl = 'https://www.youtube.com/' + decodeURIComponent(hdlM[1]);
        }
      }
    } catch (e2) {}
  }

  if (!title && !channelName && !channelId) {
    return { ok: false, version: SCRIPT_VERSION, error: 'video_not_found' };
  }
  return {
    ok: true,
    version: SCRIPT_VERSION,
    source: 'Apps Script 서버 정밀 조회',
    video: {
      videoId: vid,
      title: title,
      name: channelName,
      channelName: channelName,
      channelId: channelId,
      channelUrl: handleUrl || channelUrl || (channelId ? 'https://www.youtube.com/channel/' + channelId : ''),
      handleUrl: handleUrl,
      embeddable: true,
      privacyStatus: 'public'
    }
  };
}

function handleYoutubeChannelInspect_(data) {
  var url = String(data.url || '').trim();
  var channelId = String(data.channelId || '').trim();
  if (!url && channelId) url = 'https://www.youtube.com/channel/' + channelId;
  if (!/^https?:\/\/(?:www\.|m\.)?youtube\.com\//i.test(url)) {
    return { ok: false, version: SCRIPT_VERSION, error: 'invalid_channel_url' };
  }
  var name = '';
  var handleUrl = '';
  var hm0 = url.match(/youtube\.com\/(@[^\/?#&]+)/i);
  if (hm0) handleUrl = 'https://www.youtube.com/' + decodeURIComponent(hm0[1]);
  var cm0 = url.match(/\/channel\/(UC[A-Za-z0-9_-]{22})/);
  if (cm0) channelId = cm0[1];

  try {
    var resp = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true,
      headers: { 'Accept-Language': 'ko-KR,ko;q=0.9,en;q=0.8' }
    });
    if (resp.getResponseCode() === 200) {
      var html = resp.getContentText('UTF-8');
      if (!channelId) {
        var mCid = html.match(/"externalId"\s*:\s*"(UC[A-Za-z0-9_-]{22})"/) ||
                   html.match(/<meta\s+itemprop="channelId"\s+content="(UC[A-Za-z0-9_-]{22})"/i) ||
                   html.match(/"channelId"\s*:\s*"(UC[A-Za-z0-9_-]{22})"/);
        if (mCid) channelId = mCid[1];
      }
      var mTitle = html.match(/<meta\s+property="og:title"\s+content="([^"]+)"/i) ||
                   html.match(/"channelMetadataRenderer"\s*:\s*\{\s*"title"\s*:\s*"([^"]+)"/);
      if (mTitle) name = unescapeJsonStr_(mTitle[1]);
      if (!handleUrl) {
        var mHdl = html.match(/"vanityChannelUrl"\s*:\s*"https?:\/\/www\.youtube\.com\/(@[^"]+)"/i) ||
                   html.match(/"canonicalBaseUrl"\s*:\s*"\/(@[^"\\]+)"/);
        if (mHdl) handleUrl = 'https://www.youtube.com/' + decodeURIComponent(mHdl[1]);
      }
    }
  } catch (e) {}

  if (!name && !channelId && !handleUrl) {
    return { ok: false, version: SCRIPT_VERSION, error: 'channel_not_found' };
  }
  return {
    ok: true,
    version: SCRIPT_VERSION,
    source: 'Apps Script 서버 조회',
    channel: {
      name: name,
      channelName: name,
      channelId: channelId,
      handleUrl: handleUrl,
      channelUrl: handleUrl || (channelId ? 'https://www.youtube.com/channel/' + channelId : url)
    }
  };
}

// ==================== 4. 스키마 검사 & 상태 응답 ====================
function buildSchemaInspectResponse_(mainSS, data) {
  var props = PropertiesService.getScriptProperties();
  var attSS = getAttendanceSpreadsheet_(mainSS, data && data.attendanceSheetUrl);
  var mainSheets = mainSS.getSheets();
  var existingTabs = [];
  var tabRowCounts = {};
  var legacyDetected = [];
  var deprecatedPresent = [];
  var birthdayRemnants = [];
  var archivedLogTabs = [];
  var activeLogCounts = {};
  LOG_TABS.forEach(function(n) { activeLogCounts[n] = 0; });

  for (var i = 0; i < mainSheets.length; i++) {
    var sh = mainSheets[i];
    var nm = sh.getName();
    existingTabs.push(nm);
    var rows = Math.max(0, sh.getLastRow() - 1);
    tabRowCounts[nm] = rows;

    if (DEPRECATED_TABS.indexOf(nm) !== -1) {
      deprecatedPresent.push(nm);
    }
    if (nm === TAB_MEMBERS && sh.getLastRow() >= 1) {
      var hdr = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0];
      var joined = hdr.join(',');
      if (joined.indexOf('생일') !== -1 || joined.indexOf('생년월일') !== -1) {
        birthdayRemnants.push('회원 명단(생년월일 열)');
        legacyDetected.push(nm);
      }
    }
    if (LOG_TABS.indexOf(nm) !== -1) {
      activeLogCounts[nm] = rows;
    } else if (isArchivedLogTabName_(nm)) {
      archivedLogTabs.push({ name: nm, rows: rows });
    }
  }

  var weeklyTabs = [];
  var attSheets = attSS.getSheets();
  for (var j = 0; j < attSheets.length; j++) {
    var anm = attSheets[j].getName();
    if (isWeeklyTabName_(anm)) weeklyTabs.push(anm);
    if (attSS.getId() !== mainSS.getId() && anm === '출석부' && deprecatedPresent.indexOf('출석부') === -1) {
      deprecatedPresent.push('출석부');
    }
  }
  weeklyTabs.sort().reverse();

  var lastHourlyTs = Number(props.getProperty(PROP_LAST_HOURLY_TS) || 0);
  var lastHourlyAt = String(props.getProperty(PROP_LAST_HOURLY_AT) || '');
  var hourlyActiveRecently = lastHourlyTs > 0 && (Date.now() - lastHourlyTs) < (2 * 60 * 60 * 1000);

  return {
    ok: true,
    version: SCRIPT_VERSION,
    multiTab: true,
    tabCount: 10,
    weeklyOnly: true,
    supportsSchemaInspect: true,
    supportsBatchSync: true,
    supportsRebuild: true,
    supportsAttendanceSplit: true,
    supportsWeeklyAttendance: true,
    supportsWeeklyAutoTrigger: true,
    supportsLogRetention: true,
    supportsCalendarFetch: true,
    supportsBirthdayPurge: true,
    existingTabs: existingTabs,
    weeklyTabs: weeklyTabs,
    tabRowCounts: tabRowCounts,
    legacyDetected: legacyDetected,
    deprecatedPresent: deprecatedPresent,
    birthdayRemnants: birthdayRemnants,
    activeLogCounts: activeLogCounts,
    archivedLogTabs: archivedLogTabs,
    weeklyTrigger: {
      hourlyActiveRecently: hourlyActiveRecently,
      lastHourlyCheckTs: lastHourlyTs,
      lastHourlyCheckAt: lastHourlyAt
    }
  };
}

function buildActionOk_(mainSS, extra) {
  var base = {
    ok: true,
    version: SCRIPT_VERSION,
    multiTab: true,
    tabCount: 10,
    weeklyOnly: true,
    supportsSchemaInspect: true,
    supportsBatchSync: true,
    supportsRebuild: true,
    supportsAttendanceSplit: true,
    supportsWeeklyAttendance: true,
    supportsWeeklyAutoTrigger: true,
    supportsLogRetention: true,
    supportsCalendarFetch: true
  };
  if (extra) {
    for (var k in extra) {
      if (Object.prototype.hasOwnProperty.call(extra, k)) base[k] = extra[k];
    }
  }
  return base;
}

// ==================== 5. 현황·운영 5개 탭 고속 Upsert & Delete ====================
function getOrCreateTableSheet_(ss, name, headers) {
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    styleHeaderRow_(sh, headers.length);
    sh.setFrozenRows(1);
    return sh;
  }
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    styleHeaderRow_(sh, headers.length);
    sh.setFrozenRows(1);
  }
  return sh;
}

function styleHeaderRow_(sh, colCount) {
  var r = sh.getRange(1, 1, 1, colCount);
  r.setBackground('#111827').setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center');
}

function upsertByKeyBatch_(ss, tabName, headers, keyColIdx, items, rowMapper) {
  if (!items || !items.length) return 0;
  var sh = getOrCreateTableSheet_(ss, tabName, headers);
  var lastRow = sh.getLastRow();
  var existingMap = {};
  var values = [];
  if (lastRow >= 2) {
    values = sh.getRange(2, 1, lastRow - 1, headers.length).getValues();
    for (var i = 0; i < values.length; i++) {
      var k = String(values[i][keyColIdx] || '').trim();
      if (k) existingMap[k] = i;
    }
  }
  var toAppend = [];
  var dirty = false;
  for (var j = 0; j < items.length; j++) {
    var row = rowMapper(items[j]);
    if (!row) continue;
    var key = String(row[keyColIdx] || '').trim();
    if (!key) continue;
    if (existingMap[key] !== undefined) {
      values[existingMap[key]] = row;
      dirty = true;
    } else {
      existingMap[key] = values.length + toAppend.length;
      toAppend.push(row);
    }
  }
  if (dirty && values.length > 0) {
    sh.getRange(2, 1, values.length, headers.length).setValues(values);
  }
  if (toAppend.length > 0) {
    sh.getRange(lastRow + 1, 1, toAppend.length, headers.length).setValues(toAppend);
  }
  return items.length;
}

function deleteById_(ss, tabName, id) {
  if (!id) return false;
  var sh = ss.getSheetByName(tabName);
  if (!sh || sh.getLastRow() < 2) return false;
  var ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (var i = ids.length - 1; i >= 0; i--) {
    if (String(ids[i][0] || '').trim() === id) {
      sh.deleteRow(i + 2);
      return true;
    }
  }
  return false;
}

function upsertMembersBatch_(ss, list) {
  return upsertByKeyBatch_(ss, TAB_MEMBERS, HEADERS_MEMBERS, 0, list, function(m) {
    if (!m || !m.name) return null;
    return [
      String(m.name || '').trim(),
      String(m.role || ''),
      String(m.joinedAt || ''),
      String(m.status || ''),
      String(m.prevName || ''),
      String(m.updatedAt || formatKstDateTime_(new Date()))
    ];
  });
}

function upsertAdminsBatch_(ss, list) {
  return upsertByKeyBatch_(ss, TAB_ADMINS, HEADERS_ADMINS, 0, list, function(a) {
    if (!a || !a.name) return null;
    return [
      String(a.name || '').trim(),
      String(a.status || ''),
      String(a.registeredAt || '-'),
      String(a.lastLoginAt || a.time || '-'),
      Number(a.reentryCount || 0),
      Number(a.renameCount || 0),
      String(a.prevName || ''),
      String(a.note || '')
    ];
  });
}

function upsertInquiriesBatch_(ss, list) {
  return upsertByKeyBatch_(ss, TAB_INQUIRIES, HEADERS_INQUIRIES, 0, list, function(q) {
    if (!q || !q.id) return null;
    return [
      String(q.id || ''),
      String(q.category || ''),
      String(q.statusLabel || q.status || ''),
      String(q.authorName || ''),
      String(q.roleName || ''),
      String(q.title || ''),
      String(q.body || ''),
      String(q.createdAt || ''),
      String(q.updatedAt || ''),
      String(q.reply || ''),
      String(q.replyBy || ''),
      String(q.replyAt || '')
    ];
  });
}

function upsertVideosBatch_(ss, list) {
  return upsertByKeyBatch_(ss, TAB_VIDEOS, HEADERS_VIDEOS, 0, list, function(v) {
    if (!v || !v.id) return null;
    return [
      String(v.id || ''),
      String(v.category || ''),
      String(v.groupLabel || ''),
      String(v.title || ''),
      String(v.channelName || ''),
      v.officialVerified ? '공식' : '일반',
      String(v.statusLabel || v.status || ''),
      String(v.authorName || ''),
      String(v.createdAt || ''),
      String(v.approvedInfo || ''),
      String(v.note || ''),
      String(v.url || '')
    ];
  });
}

function upsertNoticesBatch_(ss, list) {
  return upsertByKeyBatch_(ss, TAB_NOTICES, HEADERS_NOTICES, 0, list, function(n) {
    if (!n || !n.id) return null;
    return [
      String(n.id || ''),
      String(n.category || ''),
      String(n.publishState || ''),
      String(n.audienceLabel || ''),
      n.pinned ? '고정' : '-',
      String(n.title || ''),
      String(n.body || ''),
      String(n.date || ''),
      String(n.updatedAt || formatKstDateTime_(new Date()))
    ];
  });
}

// ==================== 6. 보안 감사 로그 4개 탭 (중복 차단 · 자동 분리 · 백업 이관) ====================
function getLogRetentionConfig_() {
  var props = PropertiesService.getScriptProperties();
  var raw = props.getProperty(PROP_LOG_RETENTION);
  var def = { maxRows: 5000, yearlyRotate: true };
  if (!raw) return def;
  try {
    var p = JSON.parse(raw);
    return {
      maxRows: Math.max(0, Number(p.maxRows !== undefined ? p.maxRows : 5000)),
      yearlyRotate: p.yearlyRotate !== undefined ? !!p.yearlyRotate : true
    };
  } catch (e) {
    return def;
  }
}

function isArchivedLogTabName_(name) {
  for (var i = 0; i < LOG_TABS.length; i++) {
    if (name.indexOf(LOG_TABS[i] + '_') === 0) return true;
  }
  return false;
}

function collectKnownLogIds_(ss, baseTabName) {
  var idSet = {};
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    var nm = sheets[i].getName();
    if (nm === baseTabName || nm.indexOf(baseTabName + '_') === 0) {
      var lr = sheets[i].getLastRow();
      if (lr >= 2) {
        var vals = sheets[i].getRange(2, 1, lr - 1, 1).getValues();
        for (var r = 0; r < vals.length; r++) {
          var id = String(vals[r][0] || '').trim();
          if (id) idSet[id] = true;
        }
      }
    }
  }
  return idSet;
}

function appendLogsBatch_(ss, entries) {
  if (!entries || !entries.length) return 0;
  var grouped = {};
  for (var i = 0; i < entries.length; i++) {
    var item = entries[i];
    if (!item) continue;
    var tab = String(item.sheetTab || TAB_LOG_ADMIN).trim();
    if (LOG_TABS.indexOf(tab) === -1) {
      tab = item.actorType === 'member' ? TAB_LOG_MEMBER : TAB_LOG_ADMIN;
    }
    if (!grouped[tab]) grouped[tab] = [];
    grouped[tab].push(item);
  }

  var retCfg = getLogRetentionConfig_();
  var totalAdded = 0;

  for (var tabName in grouped) {
    if (!Object.prototype.hasOwnProperty.call(grouped, tabName)) continue;
    var list = grouped[tabName];
    var sh = getOrCreateTableSheet_(ss, tabName, HEADERS_LOG);
    var knownIds = collectKnownLogIds_(ss, tabName);
    var rowsToAdd = [];

    for (var j = 0; j < list.length; j++) {
      var e = list[j];
      var lid = String(e.logId || '').trim();
      if (lid && knownIds[lid]) continue;
      if (lid) knownIds[lid] = true;

      var fullTime = String(e.time || formatKstDateTime_(new Date()));
      var datePart = String(e.date || fullTime.split(' ')[0] || '');
      var timePart = String(e.timeOnly || (fullTime.indexOf(' ') !== -1 ? fullTime.split(' ').slice(1).join(' ') : ''));
      rowsToAdd.push([
        lid || ('log_' + Date.now() + '_' + j),
        datePart,
        timePart,
        e.actorType === 'member' ? '이용자' : '관리자',
        String(e.actorName || e.name || ''),
        String(e.category || ''),
        String(e.actionLabel || e.status || ''),
        String(e.target || ''),
        String(e.beforeVal || ''),
        String(e.afterVal || ''),
        String(e.detail || e.note || '')
      ]);
    }

    if (rowsToAdd.length > 0) {
      maybeRotateLogSheet_(ss, sh, tabName, retCfg, false);
      sh = getOrCreateTableSheet_(ss, tabName, HEADERS_LOG);
      sh.getRange(sh.getLastRow() + 1, 1, rowsToAdd.length, HEADERS_LOG.length).setValues(rowsToAdd);
      totalAdded += rowsToAdd.length;
    }
  }
  return totalAdded;
}

function maybeRotateLogSheet_(ss, sh, tabName, retCfg, force) {
  var rows = Math.max(0, sh.getLastRow() - 1);
  if (rows <= 0) return null;

  var needRotate = !!force;
  var curYear = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy');

  if (!needRotate && retCfg.maxRows > 0 && rows >= retCfg.maxRows) {
    needRotate = true;
  }
  if (!needRotate && retCfg.yearlyRotate && rows > 0) {
    var firstDate = String(sh.getRange(2, 2).getValue() || '');
    var ym = firstDate.match(/(20\d{2})/);
    if (ym && ym[1] !== curYear) needRotate = true;
  }
  if (!needRotate) return null;

  var stamp = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMdd');
  var baseArch = tabName + '_' + stamp;
  var archName = baseArch;
  var seq = 2;
  while (ss.getSheetByName(archName)) {
    archName = baseArch + '_' + seq;
    seq++;
  }
  sh.setName(archName);
  getOrCreateTableSheet_(ss, tabName, HEADERS_LOG);
  return { tabName: tabName, archiveName: archName, rows: rows };
}

function rotateAllLogs_(ss, force) {
  var retCfg = getLogRetentionConfig_();
  var rotated = [];
  for (var i = 0; i < LOG_TABS.length; i++) {
    var sh = ss.getSheetByName(LOG_TABS[i]);
    if (!sh) continue;
    var r = maybeRotateLogSheet_(ss, sh, LOG_TABS[i], retCfg, force);
    if (r) rotated.push(r);
  }
  return rotated;
}

function exportArchivedLogsToBackup_(mainSS, overrideArchiveUrl) {
  var props = PropertiesService.getScriptProperties();
  var archUrl = String(overrideArchiveUrl || props.getProperty(PROP_LOG_ARCHIVE_URL) || '').trim();
  if (!archUrl) return { ok: false, error: '로그 백업 구글 시트 주소가 설정되지 않았습니다.' };

  var destSS = openSpreadsheetByUrl_(archUrl);
  if (!destSS) return { ok: false, error: '로그 백업 구글 시트를 열 수 없습니다. 주소와 편집 권한을 확인해 주세요.' };
  if (destSS.getId() === mainSS.getId()) {
    return { ok: false, error: '통합 시트와 다른 별도의 로그 백업 시트 주소를 입력해 주세요.' };
  }

  var sheets = mainSS.getSheets();
  var moved = [];
  for (var i = 0; i < sheets.length; i++) {
    var sh = sheets[i];
    var nm = sh.getName();
    if (!isArchivedLogTabName_(nm)) continue;
    var rows = Math.max(0, sh.getLastRow() - 1);
    var destName = nm;
    var seq = 2;
    while (destSS.getSheetByName(destName)) {
      destName = nm + '_' + seq;
      seq++;
    }
    var copied = sh.copyTo(destSS);
    copied.setName(destName);
    mainSS.deleteSheet(sh);
    moved.push({ sourceName: nm, destName: destName, rows: rows });
  }
  cleanupBlankDefaultSheet_(destSS);
  return { ok: true, movedTabs: moved, archiveSheetName: destSS.getName() };
}

// ==================== 7. 날짜별 셀 주간 출석부 (가로 A4 양식 · 합계 수식) ====================
function isWeeklyTabName_(name) {
  return /^\d{2}\.\d{2}\.\d{2}/.test(String(name || '').trim());
}

function getAttendanceSpreadsheet_(mainSS, overrideAttUrl) {
  var props = PropertiesService.getScriptProperties();
  var url = String(overrideAttUrl || props.getProperty(PROP_ATT_SHEET_URL) || '').trim();
  if (url) {
    var opened = openSpreadsheetByUrl_(url);
    if (opened) return opened;
  }
  return mainSS;
}

function renderWeeklyAttendanceSheet_(ss, weekly) {
  var tabName = String(weekly.tabName || '').trim();
  if (!tabName) {
    tabName = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yy.MM.dd');
  }
  var sh = ss.getSheetByName(tabName);
  if (!sh) {
    sh = ss.insertSheet(tabName, 0);
  } else {
    sh.clear();
  }

  var dateLine = String(weekly.dateLine || weekly.date || tabName);
  var venue = String(weekly.venue || '다니엘 성전');
  var ncTitle = String(weekly.newcomerCellName || '새가족 셀');
  var newcomers = Array.isArray(weekly.newcomers) ? weekly.newcomers : [];
  var cells = Array.isArray(weekly.cells) ? weekly.cells : [];
  var longVis = Array.isArray(weekly.longTimeVisitors) ? weekly.longTimeVisitors : [];
  var firstVis = Array.isArray(weekly.firstTimeVisitors) ? weekly.firstTimeVisitors : [];
  var staffTitle = String(weekly.staffTitle || '교역자 및 교사');
  var staff = Array.isArray(weekly.staff) ? weekly.staff : [];
  var unassigned = Array.isArray(weekly.unassignedPresent) ? weekly.unassignedPresent : [];

  var totalCols = 12;
  sh.getRange(1, 1, 1, totalCols).merge()
    .setValue('구미제일감리교회 라이트 청년부 주간 출석부')
    .setFontSize(14).setFontWeight('bold').setHorizontalAlignment('center')
    .setBackground('#111827').setFontColor('#FFFFFF');
  sh.getRange(2, 1, 1, 6).merge()
    .setValue('일시: ' + dateLine)
    .setFontWeight('bold').setBackground('#F1F5F9').setHorizontalAlignment('left');
  sh.getRange(2, 7, 1, 6).merge()
    .setValue('장소: ' + venue)
    .setFontWeight('bold').setBackground('#F1F5F9').setHorizontalAlignment('right');

  var topCells = cells.slice(0, 5);
  var bottomCells = cells.slice(5);

  var ncStartRow = 4;
  var ncSlots = Math.max(20, newcomers.length);
  sh.getRange(3, 1, 1, 2).merge().setValue(ncTitle)
    .setBackground('#FCE4D6').setFontWeight('bold').setHorizontalAlignment('center');
  var ncRows = [];
  for (var i = 0; i < ncSlots; i++) {
    var nc = newcomers[i];
    ncRows.push([nc ? String(nc.name || '') : '', (nc && nc.present) ? '○' : '']);
  }
  sh.getRange(ncStartRow, 1, ncSlots, 2).setValues(ncRows);
  var ncSumRow = ncStartRow + ncSlots;
  sh.getRange(ncSumRow, 1).setValue('소계').setFontWeight('bold').setBackground('#FFF7ED');
  sh.getRange(ncSumRow, 2).setFormula('=COUNTIF(B' + ncStartRow + ':B' + (ncSumRow - 1) + ',"○")')
    .setFontWeight('bold').setHorizontalAlignment('center').setBackground('#FFF7ED');

  var topSlots = 11;
  for (var t = 0; t < topCells.length; t++) {
    var mLen = (topCells[t].members || []).length;
    if (mLen > topSlots) topSlots = mLen;
  }
  var youthCountFormulas = [];
  for (var c = 0; c < 5; c++) {
    var col = 3 + c * 2;
    var cellObj = topCells[c] || { name: (c + 1) + '셀', members: [] };
    sh.getRange(3, col, 1, 2).merge().setValue(String(cellObj.name || ''))
      .setBackground('#FCE4D6').setFontWeight('bold').setHorizontalAlignment('center');
    var cRows = [];
    for (var r = 0; r < topSlots; r++) {
      var mem = (cellObj.members || [])[r];
      cRows.push([mem ? String(mem.name || '') : '', (mem && mem.present) ? '○' : '']);
    }
    sh.getRange(4, col, topSlots, 2).setValues(cRows);
    var sumR = 4 + topSlots;
    var colLtr = colToLetter_(col + 1);
    sh.getRange(sumR, col).setValue('소계').setFontWeight('bold').setBackground('#F8FAFC');
    sh.getRange(sumR, col + 1).setFormula('=COUNTIF(' + colLtr + '4:' + colLtr + (sumR - 1) + ',"○")')
      .setFontWeight('bold').setHorizontalAlignment('center').setBackground('#F8FAFC');
    youthCountFormulas.push(colLtr + sumR);
  }

  var botHeadRow = 4 + topSlots + 2;
  var botSlots = 8;
  for (var b = 0; b < bottomCells.length; b++) {
    var bmLen = (bottomCells[b].members || []).length;
    if (bmLen > botSlots) botSlots = bmLen;
  }
  if (staff.length > botSlots) botSlots = staff.length;

  var botBlocks = [];
  for (var bi = 0; bi < Math.min(3, bottomCells.length); bi++) {
    botBlocks.push({ kind: 'youth', title: bottomCells[bi].name, bg: '#FCE4D6', items: bottomCells[bi].members || [] });
  }
  while (botBlocks.length < 3) {
    botBlocks.push({ kind: 'youth', title: (botBlocks.length + 6) + '셀', bg: '#FCE4D6', items: [] });
  }
  var visMerged = [];
  longVis.forEach(function(x) { visMerged.push({ name: '[오랜만] ' + x.name, present: true }); });
  firstVis.forEach(function(x) { visMerged.push({ name: '[방문] ' + x.name, present: true }); });
  unassigned.forEach(function(x) { visMerged.push({ name: '[미배정] ' + x.name, present: true }); });
  if (visMerged.length > botSlots) botSlots = visMerged.length;

  botBlocks.push({ kind: 'visitor', title: '방문 · 미배정', bg: '#E2EFDA', items: visMerged });
  botBlocks.push({ kind: 'staff', title: staffTitle, bg: '#D9E1F2', items: staff });

  var visitorCellRef = '';
  var staffCellRef = '';
  for (var k = 0; k < 5; k++) {
    var bCol = 3 + k * 2;
    var blk = botBlocks[k];
    sh.getRange(botHeadRow, bCol, 1, 2).merge().setValue(String(blk.title || ''))
      .setBackground(blk.bg).setFontWeight('bold').setHorizontalAlignment('center');
    var bRows = [];
    for (var br = 0; br < botSlots; br++) {
      var it = blk.items[br];
      bRows.push([it ? String(it.name || '') : '', (it && it.present) ? '○' : '']);
    }
    sh.getRange(botHeadRow + 1, bCol, botSlots, 2).setValues(bRows);
    var bSumR = botHeadRow + 1 + botSlots;
    var bLtr = colToLetter_(bCol + 1);
    sh.getRange(bSumR, bCol).setValue('소계').setFontWeight('bold').setBackground('#F8FAFC');
    sh.getRange(bSumR, bCol + 1).setFormula('=COUNTIF(' + bLtr + (botHeadRow + 1) + ':' + bLtr + (bSumR - 1) + ',"○")')
      .setFontWeight('bold').setHorizontalAlignment('center').setBackground('#F8FAFC');
    if (blk.kind === 'youth') youthCountFormulas.push(bLtr + bSumR);
    else if (blk.kind === 'visitor') visitorCellRef = bLtr + bSumR;
    else if (blk.kind === 'staff') staffCellRef = bLtr + bSumR;
  }

  var totalRow = Math.max(ncSumRow, botHeadRow + 1 + botSlots) + 2;
  var youthExpr = '=' + youthCountFormulas.join('+') + (visitorCellRef ? '+' + visitorCellRef : '');
  sh.getRange(totalRow, 1, 1, 2).merge().setValue('청년 출석').setBackground('#FEF9C3').setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange(totalRow, 3).setFormula(youthExpr).setBackground('#FEF9C3').setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange(totalRow, 4, 1, 2).merge().setValue('새가족 출석').setBackground('#FEF9C3').setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange(totalRow, 6).setFormula('=B' + ncSumRow).setBackground('#FEF9C3').setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange(totalRow, 7, 1, 2).merge().setValue('교역자·교사').setBackground('#FEF9C3').setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange(totalRow, 9).setFormula('=' + (staffCellRef || '0')).setBackground('#FEF9C3').setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange(totalRow, 10, 1, 2).merge().setValue('총원 합계').setBackground('#111827').setFontColor('#FDE68A').setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange(totalRow, 12).setFormula('=C' + totalRow + '+F' + totalRow + '+I' + totalRow)
    .setBackground('#111827').setFontColor('#FDE68A').setFontWeight('bold').setHorizontalAlignment('center');

  for (var w = 1; w <= totalCols; w++) {
    sh.setColumnWidth(w, (w % 2 === 1) ? 95 : 42);
  }
  sh.getRange(3, 1, totalRow - 2, totalCols).setBorder(true, true, true, true, true, true, '#CBD5E1', SpreadsheetApp.BorderStyle.SOLID);
  cleanupBlankDefaultSheet_(ss);
  return tabName;
}

// ==================== 8. 매시간 무인 주간 시트 자동 생성 트리거 (추가 권한 불필요) ====================
function checkAndAutoCreateWeeklySheetHourly() {
  var props = PropertiesService.getScriptProperties();
  var now = new Date();
  props.setProperty(PROP_LAST_HOURLY_TS, String(now.getTime()));
  props.setProperty(PROP_LAST_HOURLY_AT, formatKstDateTime_(now));

  var rawAuto = props.getProperty(PROP_WEEKLY_AUTO);
  var rawTpl = props.getProperty(PROP_WEEKLY_TEMPLATE);
  if (!rawAuto || !rawTpl) return;

  var autoCfg = {};
  var tpl = {};
  try { autoCfg = JSON.parse(rawAuto); } catch (e1) { return; }
  try { tpl = JSON.parse(rawTpl); } catch (e2) { return; }

  var kstY = Number(Utilities.formatDate(now, 'Asia/Seoul', 'yyyy'));
  var kstM = Number(Utilities.formatDate(now, 'Asia/Seoul', 'MM'));
  var kstD = Number(Utilities.formatDate(now, 'Asia/Seoul', 'dd'));
  var kstHour = Number(Utilities.formatDate(now, 'Asia/Seoul', 'HH'));
  var kstDow = Number(Utilities.formatDate(now, 'Asia/Seoul', 'u')) % 7;
  var dotDate = kstY + '.' + pad2_(kstM) + '.' + pad2_(kstD);
  var isoDate = kstY + '-' + pad2_(kstM) + '-' + pad2_(kstD);
  var tabName = String(kstY).slice(-2) + '.' + pad2_(kstM) + '.' + pad2_(kstD);

  var skipped = Array.isArray(tpl.skippedSundays) ? tpl.skippedSundays : [];
  var shouldCreate = false;
  var labelSuffix = '';

  if (autoCfg.enabled && kstDow === 0 && kstHour === Number(autoCfg.hour || 9)) {
    if (skipped.indexOf(dotDate) === -1) {
      shouldCreate = true;
    }
  }

  var extras = Array.isArray(autoCfg.extraSchedules) ? autoCfg.extraSchedules : [];
  for (var i = 0; i < extras.length; i++) {
    var ex = extras[i];
    if (!ex) continue;
    var exHour = (ex.hour !== undefined && ex.hour !== null && ex.hour !== '') ? Number(ex.hour) : Number(autoCfg.hour || 9);
    if (kstHour !== exHour) continue;
    if (ex.date && (String(ex.date) === isoDate || String(ex.date) === dotDate)) {
      shouldCreate = true;
      labelSuffix = ex.label ? String(ex.label) : '';
      break;
    }
    if (ex.weekday !== undefined && ex.weekday !== null && Number(ex.weekday) === kstDow) {
      shouldCreate = true;
      labelSuffix = ex.label ? String(ex.label) : '';
      break;
    }
  }

  if (!shouldCreate) return;

  var mainSS = SpreadsheetApp.getActiveSpreadsheet();
  var attSS = getAttendanceSpreadsheet_(mainSS, '');
  if (attSS.getSheetByName(tabName)) return;

  var timeStr = tpl.displayTime || tpl.regularStart || '오후 2시';
  var dayKo = ['일', '월', '화', '수', '목', '금', '토'][kstDow];
  var dateLine = dotDate + ' (' + dayKo + ') ' + timeStr + (labelSuffix ? ' · ' + labelSuffix : '');
  renderWeeklyAttendanceSheet_(attSS, {
    tabName: tabName,
    date: dotDate,
    dateLine: dateLine,
    venue: tpl.venue || '다니엘 성전',
    newcomerCellName: tpl.newcomerCellName || '새가족 셀',
    newcomers: tpl.newcomers || [],
    cells: tpl.cells || [],
    longTimeVisitors: [],
    firstTimeVisitors: [],
    staffTitle: tpl.staffTitle || '교역자 및 교사',
    staff: tpl.staff || [],
    unassignedPresent: []
  });
}

// ==================== 9. 전체 동기화 · 재정비 · 구버전 정리 ====================
function handleSyncAll_(mainSS, data) {
  var counts = { attendance: 0, members: 0, admins: 0, inquiries: 0, videos: 0, notices: 0, logs: 0 };
  if (Array.isArray(data.weeklySheets) && data.weeklySheets.length > 0) {
    var attSS = getAttendanceSpreadsheet_(mainSS, data.attendanceSheetUrl);
    for (var i = 0; i < data.weeklySheets.length; i++) {
      renderWeeklyAttendanceSheet_(attSS, data.weeklySheets[i]);
      counts.attendance++;
    }
  }
  if (Array.isArray(data.members) && data.members.length > 0) counts.members = upsertMembersBatch_(mainSS, data.members);
  if (Array.isArray(data.admins) && data.admins.length > 0) counts.admins = upsertAdminsBatch_(mainSS, data.admins);
  if (Array.isArray(data.inquiries) && data.inquiries.length > 0) counts.inquiries = upsertInquiriesBatch_(mainSS, data.inquiries);
  if (Array.isArray(data.videos) && data.videos.length > 0) counts.videos = upsertVideosBatch_(mainSS, data.videos);
  if (Array.isArray(data.notices) && data.notices.length > 0) counts.notices = upsertNoticesBatch_(mainSS, data.notices);
  if (Array.isArray(data.auditLogs) && data.auditLogs.length > 0) counts.logs = appendLogsBatch_(mainSS, data.auditLogs);
  return counts;
}

function handleRebuildTabs_(mainSS, data) {
  var targets = Array.isArray(data.targets) ? data.targets : [];
  var counts = { attendance: 0, members: 0, admins: 0, inquiries: 0, videos: 0, notices: 0 };

  if (targets.indexOf('attendance') !== -1 && Array.isArray(data.weeklySheets)) {
    var attSS = getAttendanceSpreadsheet_(mainSS, data.attendanceSheetUrl);
    for (var i = 0; i < data.weeklySheets.length; i++) {
      renderWeeklyAttendanceSheet_(attSS, data.weeklySheets[i]);
      counts.attendance++;
    }
  }
  if (targets.indexOf('members') !== -1) {
    resetTableSheet_(mainSS, TAB_MEMBERS, HEADERS_MEMBERS);
    counts.members = upsertMembersBatch_(mainSS, data.members || []);
  }
  if (targets.indexOf('admins') !== -1) {
    resetTableSheet_(mainSS, TAB_ADMINS, HEADERS_ADMINS);
    counts.admins = upsertAdminsBatch_(mainSS, data.admins || []);
  }
  if (targets.indexOf('inquiries') !== -1) {
    resetTableSheet_(mainSS, TAB_INQUIRIES, HEADERS_INQUIRIES);
    counts.inquiries = upsertInquiriesBatch_(mainSS, data.inquiries || []);
  }
  if (targets.indexOf('videos') !== -1) {
    resetTableSheet_(mainSS, TAB_VIDEOS, HEADERS_VIDEOS);
    counts.videos = upsertVideosBatch_(mainSS, data.videos || []);
  }
  if (targets.indexOf('notices') !== -1) {
    resetTableSheet_(mainSS, TAB_NOTICES, HEADERS_NOTICES);
    counts.notices = upsertNoticesBatch_(mainSS, data.notices || []);
  }
  return { counts: counts };
}

function resetTableSheet_(ss, name, headers) {
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  else sh.clear();
  sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  styleHeaderRow_(sh, headers.length);
  sh.setFrozenRows(1);
}

function cleanupDeprecatedTabs_(mainSS, overrideAttUrl) {
  var deletedTabs = [];
  var deletedCols = [];
  for (var i = 0; i < DEPRECATED_TABS.length; i++) {
    var sh = mainSS.getSheetByName(DEPRECATED_TABS[i]);
    if (sh && mainSS.getSheets().length > 1) {
      mainSS.deleteSheet(sh);
      deletedTabs.push(DEPRECATED_TABS[i]);
    }
  }
  var attSS = getAttendanceSpreadsheet_(mainSS, overrideAttUrl);
  if (attSS.getId() !== mainSS.getId()) {
    var oldAtt = attSS.getSheetByName('출석부');
    if (oldAtt && attSS.getSheets().length > 1) {
      attSS.deleteSheet(oldAtt);
      deletedTabs.push('출석부(전용시트)');
    }
  }
  var memSh = mainSS.getSheetByName(TAB_MEMBERS);
  if (memSh && memSh.getLastRow() >= 1) {
    var hdr = memSh.getRange(1, 1, 1, Math.max(1, memSh.getLastColumn())).getValues()[0];
    for (var c = hdr.length - 1; c >= 0; c--) {
      var h = String(hdr[c] || '');
      if (h.indexOf('생일') !== -1 || h.indexOf('생년월일') !== -1) {
        memSh.deleteColumn(c + 1);
        deletedCols.push('회원 명단:' + h);
      }
    }
  }
  return { deletedTabs: deletedTabs, deletedCols: deletedCols };
}

// ==================== 10. 공통 유틸리티 ====================
function openSpreadsheetByUrl_(url) {
  try {
    var m = String(url || '').match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
    if (m && m[1]) return SpreadsheetApp.openById(m[1]);
    return SpreadsheetApp.openByUrl(url);
  } catch (e) {
    return null;
  }
}

function cleanupBlankDefaultSheet_(ss) {
  try {
    if (ss.getSheets().length <= 1) return;
    var names = ['시트1', 'Sheet1'];
    for (var i = 0; i < names.length; i++) {
      var def = ss.getSheetByName(names[i]);
      if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) {
        ss.deleteSheet(def);
      }
    }
  } catch (e) {}
}

function colToLetter_(col) {
  var s = '';
  var n = col;
  while (n > 0) {
    var rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function pad2_(n) {
  return (n < 10 ? '0' : '') + n;
}

function formatKstDateTime_(dt) {
  return Utilities.formatDate(dt || new Date(), 'Asia/Seoul', 'yyyy.MM.dd HH:mm');
}

function unescapeJsonStr_(str) {
  try {
    return JSON.parse('"' + String(str || '').replace(/"/g, '\\"') + '"');
  } catch (e) {
    return String(str || '');
  }
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
