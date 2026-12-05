const APP_DATA_SECTIONS = { 
  members: { sheet: '앱데이터_회원', fields: ['members'] },
  attendance: { sheet: '앱데이터_출석', fields: ['attendedIds', 'virtualGuests'] },
  courtSettings: { sheet: '앱데이터_코트설정', fields: ['courtCount', 'roundCount', 'courts'] },
  bracket: { sheet: '앱데이터_대진표', fields: ['generatedBracket'] },
  scores: { sheet: '앱데이터_점수', fields: ['maxScore', 'matchScores'] },
  settings: { sheet: '앱데이터_연동설정', fields: ['cloudConfig'] }
};
const APP_DATA_SECTION_NAMES = Object.keys(APP_DATA_SECTIONS);
const ADMIN_AUTH_SHEET_NAME = '앱데이터_인증';
const INITIAL_ADMIN_PIN_PREFIX = '';
const ADMIN_AUTH_TOKEN_TTL_SECONDS = 21600;
const MEMBER_APP_ACCESS_PASSWORD_PROPERTY = 'MEMBER_APP_ACCESS_PASSWORD';
const MEMBER_APP_VIEW_TOKEN_TTL_SECONDS = 21600;

function doGet(e) {
  return handleRequest(e);
}

function doPost(e) {
  return handleRequest(e);
}

function handleRequest(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const queryAction = (e && e.parameter && e.parameter.action) || '';
  let body = {};
  if (e && e.postData && e.postData.contents) {
    try {
      body = JSON.parse(e.postData.contents);
    } catch (error) {
      return jsonResponse({ ok: false, message: '요청 데이터가 올바른 JSON 형식이 아닙니다.' });
    }
  }
  const action = body.action || queryAction;

  if (action === 'authenticateViewer') {
    return authenticateMemberAppViewer(body.password);
  }

  if (action === 'authenticate') {
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      return jsonResponse(authenticateAdmin(ss, body.pin));
    } finally {
      lock.releaseLock();
    }
  }

  if (action === 'load') {
    if (!isValidAppReadToken(body.authToken)) {
      return jsonResponse({
        ok: false,
        code: 'AUTH_REQUIRED',
        message: '처음 데이터를 불러오기 전에 조회 비밀번호를 입력해주세요.'
      });
    }
    const legacySheet = getOrCreateSheet(ss, '앱데이터');
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const payload = loadFullPayload(ss, legacySheet);
      return jsonResponse({ ok: true, payload: Object.keys(payload).length ? payload : null });
    } finally {
      lock.releaseLock();
    }
  }

  if (action !== 'save' && action !== 'patch') {
    return jsonResponse({ ok: false, message: '알 수 없는 요청입니다.' });
  }
  if (!isValidAdminToken(body.authToken)) {
    return jsonResponse({
      ok: false,
      code: 'AUTH_REQUIRED',
      message: '관리자 인증이 만료되었습니다. 다시 로그인해주세요.'
    });
  }
  if (!body.payload || typeof body.payload !== 'object' || Array.isArray(body.payload)) {
    throw new Error('저장 데이터 형식이 올바르지 않습니다.');
  }

  const legacySheet = getOrCreateSheet(ss, '앱데이터');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const isSplit = legacySheet.getRange('D1').getValue() === 'split-v1';
    const previousPayload = loadFullPayload(ss, legacySheet);
    const sections = body.action === 'save'
      ? findChangedSections(previousPayload, body.payload)
      : normalizeSections(body.sections);
    const nextPayload = body.action === 'save'
      ? body.payload
      : mergeSectionPatch(previousPayload, body.payload, sections);

    const sectionsToWrite = isSplit ? sections : APP_DATA_SECTION_NAMES;
    sectionsToWrite.forEach(section => {
      writeSectionPayload(ss, section, nextPayload);
    });
    if (!isSplit) writeStoredPayload(legacySheet, '');
    legacySheet.getRange('A2').setValue('마지막 저장: ' + new Date().toLocaleString('ko-KR'));
    legacySheet.getRange('D1').setValue('split-v1');

    const sectionsToSync = isSplit ? sections : APP_DATA_SECTION_NAMES;
    syncHumanReadableSheets(ss, nextPayload, sectionsToSync, previousPayload);
    return jsonResponse({ ok: true, savedAt: new Date().toISOString(), sections: sectionsToSync });
  } finally {
    lock.releaseLock();
  }
}

function authenticateAdmin(ss, pin) {
  const sheet = getOrCreateAdminAuthSheet(ss);
  const prefix = String(sheet.getRange('B2').getValue() || '').trim();
  if (!prefix) {
    return { ok: false, message: '앱데이터_인증 시트의 B2에 관리자 비밀번호 앞글자를 설정해주세요.' };
  }
  const today = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMdd');
  if (String(pin || '') !== prefix + today) {
    return { ok: false, message: '비밀번호가 일치하지 않습니다.' };
  }

  const token = Utilities.getUuid() + Utilities.getUuid();
  CacheService.getScriptCache().put('admin-auth-' + token, 'valid', ADMIN_AUTH_TOKEN_TTL_SECONDS);
  return {
    ok: true,
    token: token,
    expiresAt: Date.now() + ADMIN_AUTH_TOKEN_TTL_SECONDS * 1000
  };
}

function authenticateMemberAppViewer(password) {
  const configuredPassword = PropertiesService.getScriptProperties()
    .getProperty(MEMBER_APP_ACCESS_PASSWORD_PROPERTY);
  if (!configuredPassword || configuredPassword.length < 16) {
    return jsonResponse({
      ok: false,
      code: 'AUTH_NOT_CONFIGURED',
      message: '관리자가 Apps Script 스크립트 속성에 16자 이상의 조회 비밀번호를 설정해야 합니다.'
    });
  }
  if (String(password || '') !== configuredPassword) {
    return jsonResponse({ ok: false, code: 'AUTH_FAILED', message: '비밀번호가 올바르지 않습니다.' });
  }

  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  CacheService.getScriptCache().put(
    'member-app-view-' + token,
    'valid',
    MEMBER_APP_VIEW_TOKEN_TTL_SECONDS
  );
  return jsonResponse({
    ok: true,
    token: token,
    expiresAt: Date.now() + MEMBER_APP_VIEW_TOKEN_TTL_SECONDS * 1000
  });
}

function isValidAppReadToken(token) {
  if (!token || typeof token !== 'string') return false;
  return isValidAdminToken(token) ||
    CacheService.getScriptCache().get('member-app-view-' + token) === 'valid';
}

function getOrCreateAdminAuthSheet(ss) {
  let sheet = ss.getSheetByName(ADMIN_AUTH_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(ADMIN_AUTH_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.getRange('A1:B3').setValues([
      ['설정', '값'],
      ['관리자 비밀번호 앞글자', INITIAL_ADMIN_PIN_PREFIX],
      ['사용 안내', '앞글자 뒤에 오늘 날짜(YYYYMMDD)를 붙여 로그인합니다.']
    ]);
  } else if (sheet.getRange('A2').getValue() !== '관리자 비밀번호 앞글자') {
    throw new Error('앱데이터_인증 시트 형식이 올바르지 않습니다.');
  }
  return sheet;
}

function isValidAdminToken(token) {
  if (!token || typeof token !== 'string') return false;
  return CacheService.getScriptCache().get('admin-auth-' + token) === 'valid';
}

function normalizeSections(sections) {
  if (!Array.isArray(sections) || sections.length === 0) {
    throw new Error('부분 저장 영역이 지정되지 않았습니다.');
  }
  const result = [...new Set(sections)];
  result.forEach(section => {
    if (!APP_DATA_SECTIONS[section]) {
      throw new Error('알 수 없는 부분 저장 영역입니다: ' + section);
    }
  });
  return result;
}

function mergeSectionPatch(current, patch, sections) {
  const merged = Object.assign({}, current);
  sections.forEach(section => {
    APP_DATA_SECTIONS[section].fields.forEach(field => {
      if (Object.prototype.hasOwnProperty.call(patch, field)) {
        merged[field] = patch[field];
      }
    });
  });
  return merged;
}

function findChangedSections(previousPayload, nextPayload) {
  return APP_DATA_SECTION_NAMES.filter(section =>
    stableJson(sectionPayload(previousPayload, section)) !== stableJson(sectionPayload(nextPayload, section))
  );
}

function sectionPayload(payload, section) {
  const result = APP_DATA_SECTIONS[section].fields.reduce((output, field) => {
    if (Object.prototype.hasOwnProperty.call(payload, field)) output[field] = payload[field];
    return output;
  }, {});
  return section === 'settings' ? sanitizeAppPayload(result) : result;
}

function stableJson(value) {
  if (Array.isArray(value)) return '[' + value.map(stableJson).join(',') + ']';
  if (value && typeof value === 'object') {
    return '{' + Object.keys(value).sort()
      .map(key => JSON.stringify(key) + ':' + stableJson(value[key]))
      .join(',') + '}';
  }
  return JSON.stringify(value);
}

function loadFullPayload(ss, legacySheet) {
  let payload;
  if (legacySheet.getRange('D1').getValue() === 'split-v1') {
    payload = APP_DATA_SECTION_NAMES.reduce((result, section) => {
      const sectionData = readSectionPayload(ss, section);
      return Object.assign(result, sectionData);
    }, {});
  } else {
    const raw = readStoredPayload(legacySheet);
    if (!raw) return {};
    payload = JSON.parse(raw);
    if (!payload || typeof payload !== 'object' || Array.isArray(payload)) {
      throw new Error('앱데이터 저장 형식이 올바르지 않습니다.');
    }
  }
  return sanitizeAppPayload(payload);
}

function sanitizeAppPayload(payload) {
  const sanitized = Object.assign({}, payload);
  if (sanitized.cloudConfig && typeof sanitized.cloudConfig === 'object') {
    sanitized.cloudConfig = Object.assign({}, sanitized.cloudConfig);
    delete sanitized.cloudConfig.adminPin;
    delete sanitized.cloudConfig.adminPinPrefix;
  }
  return sanitized;
}

function readSectionPayload(ss, section) {
  const sheet = ss.getSheetByName(APP_DATA_SECTIONS[section].sheet);
  if (!sheet) return {};
  const raw = readStoredPayload(sheet);
  if (!raw) return {};
  const payload = JSON.parse(raw);
  if (!payload || typeof payload !== 'object' || Array.isArray(payload)) {
    throw new Error(APP_DATA_SECTIONS[section].sheet + ' 데이터 형식이 올바르지 않습니다.');
  }
  return payload;
}

function writeSectionPayload(ss, section, fullPayload) {
  const config = APP_DATA_SECTIONS[section];
  const sheet = getOrCreateSheet(ss, config.sheet);
  writeStoredPayload(sheet, JSON.stringify(sectionPayload(fullPayload, section)));
}

function readStoredPayload(sheet) {
  const metadata = sheet.getRange('B1:C1').getValues()[0];
  if (metadata[0] !== 'chunked-v1') return sheet.getRange('A1').getValue();
  const count = Number(metadata[1]);
  if (!Number.isInteger(count) || count < 1) {
    throw new Error('앱데이터 분할 저장 정보가 올바르지 않습니다.');
  }
  return sheet.getRange(4, 1, count, 1).getValues()
    .map(row => String(row[0] || ''))
    .join('');
}

function writeStoredPayload(sheet, raw) {
  const metadata = sheet.getRange('B1:C1').getValues()[0];
  const oldCount = metadata[0] === 'chunked-v1' ? Number(metadata[1]) || 0 : 0;
  const chunkSize = 40000;
  if (raw.length <= chunkSize) {
    sheet.getRange('A1').setValue(raw);
    sheet.getRange('B1:C1').clearContent();
    if (oldCount > 0) sheet.getRange(4, 1, oldCount, 1).clearContent();
    return;
  }

  const chunks = [];
  for (let start = 0; start < raw.length;) {
    let end = Math.min(start + chunkSize, raw.length);
    const lastCode = raw.charCodeAt(end - 1);
    if (end < raw.length && lastCode >= 0xD800 && lastCode <= 0xDBFF) end -= 1;
    chunks.push(raw.slice(start, end));
    start = end;
  }

  sheet.getRange(4, 1, chunks.length, 1).setValues(chunks.map(chunk => [chunk]));
  sheet.getRange('B1:C1').setValues([['chunked-v1', chunks.length]]);
  sheet.getRange('A1').clearContent();
  if (oldCount > chunks.length) {
    sheet.getRange(4 + chunks.length, 1, oldCount - chunks.length, 1).clearContent();
  }
}

function getOrCreateSheet(ss, name) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  return sheet;
}

function syncHumanReadableSheets(ss, payload, sections, previousPayload) {
  if (sections.includes('members')) syncMemberSheet(ss, payload);
  if (sections.includes('bracket')) {
    syncBracketSheet(ss, payload);
    replaceScoreRowsForBracket(ss, payload);
  } else if (sections.includes('scores')) {
    updateChangedScoreRows(ss, previousPayload, payload);
  }
}

function syncMemberSheet(ss, payload) {
  const sheet = getOrCreateSheet(ss, '회원명단');
  const headers = [
    '이름', '성별', '출생연도', '연령대', '급수', '비고',
    '가입일자', '가입기간(자동)', '연합회원 등록 여부',
    '시급수', '충남급수', '전국급수', '연락처', '주소',
    '생년월일', '가입현황', '관리자 비고', '차량번호'
  ];
  const members = Array.isArray(payload.members) ? payload.members : [];
  const rows = members.map(member => [
    member.name || '',
    member.gender || '',
    member.birthYear || '',
    member.age || '',
    member.grade || '',
    member.note || '',
    member.joinDate || '',
    calculateMembershipDuration(member.joinDate),
    member.federationRegistered ? '예' : '아니오',
    member.cityGrade || '',
    member.chungnamGrade || '',
    member.nationalGrade || '',
    member.phone || '',
    member.address || '',
    member.birthDate || '',
    member.membershipStatus || '',
    member.adminNote || '',
    member.vehicleNumber || ''
  ]);
  sheet.clearContents();
  const values = [headers, ...rows];
  sheet.getRange(1, 1, values.length, headers.length).setValues(values);
}

function syncBracketSheet(ss, payload) {
  const bracket = payload.generatedBracket;
  if (!bracket) return;
  const createdAt = bracket.createdAt || '';
  const dateKey = toDateKey(bracket.date || createdAt);
  if (!dateKey) return;
  const headers = ['생성시각', '코트', '경기유형', '레벨', '게임', '팀A', '팀B', '휴식팀'];
  const rows = [];
  const courts = Array.isArray(bracket.courts) ? bracket.courts : [];
  courts.forEach(courtItem => {
    const court = courtItem.court || {};
    const rounds = Array.isArray(courtItem.rounds) ? courtItem.rounds : [];
    rounds.forEach(round => {
      const teamA = round.teamA
        ? round.teamA.teamNo + '팀 (' + round.teamA.p1.name + '·' + round.teamA.p2.name + ')'
        : '';
      const teamB = round.teamB
        ? round.teamB.teamNo + '팀 (' + round.teamB.p1.name + '·' + round.teamB.p2.name + ')'
        : '';
      const resting = Array.isArray(round.resting)
        ? round.resting.map(team => team.teamNo + '팀(' + team.p1.name + '·' + team.p2.name + ')').join(', ')
        : '';
      rows.push([createdAt, (court.id || '') + '코트', court.type || '', court.level || '', (round.round || '') + '게임', teamA, teamB, resting]);
    });
  });
  replaceRowsByDate(getOrCreateSheet(ss, '대진표'), headers, dateKey, rows);
}

function replaceScoreRowsForBracket(ss, payload) {
  const bracket = payload.generatedBracket;
  if (!bracket) return;
  const dateKey = toDateKey(bracket.date || bracket.createdAt);
  if (!dateKey) return;
  const headers = ['생성시각', '코트', '경기유형', '레벨', '게임', '팀A', '점수A', '점수B', '팀B', '승패'];
  const scores = payload.matchScores || {};
  const rows = [];
  (Array.isArray(bracket.courts) ? bracket.courts : []).forEach(courtItem => {
    const court = courtItem.court || {};
    (Array.isArray(courtItem.rounds) ? courtItem.rounds : []).forEach(round => {
      rows.push(buildScoreRow(bracket, court, round, scores));
    });
  });
  replaceRowsByDate(getOrCreateSheet(ss, '게임결과'), headers, dateKey, rows);
}

function updateChangedScoreRows(ss, previousPayload, payload) {
  const oldScores = previousPayload.matchScores || {};
  const newScores = payload.matchScores || {};
  const changedKeys = [...new Set([...Object.keys(oldScores), ...Object.keys(newScores)])]
    .filter(key => JSON.stringify(oldScores[key]) !== JSON.stringify(newScores[key]));
  if (!changedKeys.length || !payload.generatedBracket) return;

  const bracket = payload.generatedBracket;
  const dateKey = toDateKey(bracket.date || bracket.createdAt);
  if (!dateKey) return;
  const sheet = getOrCreateSheet(ss, '게임결과');
  const headers = ['생성시각', '코트', '경기유형', '레벨', '게임', '팀A', '점수A', '점수B', '팀B', '승패'];
  ensureHeader(sheet, headers);
  const lastRow = sheet.getLastRow();
  const data = lastRow >= 2 ? sheet.getRange(2, 1, lastRow - 1, 5).getValues() : [];
  const rowsToAppend = [];

  changedKeys.forEach(key => {
    const match = key.match(/^c(.+)_r(\d+)$/);
    if (!match) return;
    const courtId = String(match[1]);
    const roundNo = Number(match[2]);
    const courtItem = (bracket.courts || []).find(item => String(item.court && item.court.id) === courtId);
    const round = courtItem && (courtItem.rounds || []).find(item => Number(item.round) === roundNo);
    if (!courtItem || !round) return;
    const row = buildScoreRow(bracket, courtItem.court || {}, round, newScores);
    const matchingRows = [];
    data.forEach((existing, index) => {
      if (
        toDateKey(existing[0]) === dateKey &&
        String(existing[1] || '') === row[1] &&
        String(existing[4] || '') === row[4]
      ) {
        matchingRows.push(index + 2);
      }
    });
    if (!matchingRows.length) {
      rowsToAppend.push(row);
      return;
    }
    matchingRows.forEach(rowIndex => {
      sheet.getRange(rowIndex, 7, 1, 4).setValues([[row[6], row[7], row[8], row[9]]]);
    });
  });

  if (rowsToAppend.length) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rowsToAppend.length, headers.length).setValues(rowsToAppend);
  }
}

function buildScoreRow(bracket, court, round, scores) {
  const key = 'c' + court.id + '_r' + round.round;
  const score = scores[key] || { a: '', b: '' };
  const teamA = round.teamA
    ? round.teamA.teamNo + '팀 (' + round.teamA.p1.name + '·' + round.teamA.p2.name + ')'
    : '';
  const teamB = round.teamB
    ? round.teamB.teamNo + '팀 (' + round.teamB.p1.name + '·' + round.teamB.p2.name + ')'
    : '';
  let result = '미입력';
  if (score.a !== '' && score.b !== '') {
    const scoreA = Number(score.a);
    const scoreB = Number(score.b);
    if (scoreA > scoreB) result = (round.teamA ? round.teamA.teamNo + '팀 승' : 'A승');
    else if (scoreB > scoreA) result = (round.teamB ? round.teamB.teamNo + '팀 승' : 'B승');
    else result = '무승부';
  }
  return [
    bracket.createdAt || '',
    (court.id || '') + '코트',
    court.type || '',
    court.level || '',
    (round.round || '') + '게임',
    teamA,
    score.a === '' ? '' : Number(score.a),
    score.b === '' ? '' : Number(score.b),
    teamB,
    result
  ];
}

function replaceRowsByDate(sheet, headers, dateKey, newRows) {
  const lastRow = sheet.getLastRow();
  const lastColumn = Math.max(sheet.getLastColumn(), headers.length);
  const preserved = [];
  if (lastRow > 0) {
    const existing = sheet.getRange(1, 1, lastRow, lastColumn).getValues();
    const firstCell = String(existing[0][0] || '').trim();
    const hasHeader = firstCell === '생성시각' || firstCell === '날짜';
    const hasLegacyBracketDateColumn = firstCell === '날짜' && headers.length === 8;
    const startIndex = hasHeader ? 1 : 0;
    for (let i = startIndex; i < existing.length; i++) {
      const row = existing[i];
      const rowDate = toDateKey(row[0]);
      const hasValues = row.some(value => value !== '' && value !== null && value !== undefined);
      if (hasValues && rowDate !== dateKey) {
        preserved.push(hasLegacyBracketDateColumn
          ? row.slice(1, headers.length + 1)
          : row.slice(0, headers.length));
      }
    }
  }
  sheet.clearContents();
  const values = [headers, ...preserved, ...newRows];
  sheet.getRange(1, 1, values.length, headers.length).setValues(values);
}

function ensureHeader(sheet, headers) {
  if (sheet.getLastRow() === 0) sheet.appendRow(headers);
}

function calculateMembershipDuration(joinDate) {
  const match = String(joinDate || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!match) return '';

  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const now = new Date();
  let months = (now.getFullYear() - year) * 12 + now.getMonth() + 1 - month;
  const anniversaryDay = Math.min(day, new Date(now.getFullYear(), now.getMonth() + 1, 0).getDate());
  if (now.getDate() < anniversaryDay) months -= 1;
  if (months < 0) return '가입 예정';

  const years = Math.floor(months / 12);
  const remainingMonths = months % 12;
  return years > 0 ? years + '년 ' + remainingMonths + '개월' : remainingMonths + '개월';
}

function toDateKey(value) {
  if (!value) return '';
  if (value instanceof Date) return Utilities.formatDate(value, 'Asia/Seoul', 'yyyy-MM-dd');
  const date = new Date(value);
  if (!isNaN(date.getTime())) return Utilities.formatDate(date, 'Asia/Seoul', 'yyyy-MM-dd');
  const match = String(value).match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
  if (match) return match[1] + '-' + ('0' + match[2]).slice(-2) + '-' + ('0' + match[3]).slice(-2);
  return '';
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
