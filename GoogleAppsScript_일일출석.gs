const DAILY_ATTENDANCE_SHEET_NAME = '일일출석_기록';
const DAILY_ATTENDANCE_HEADERS = ['날짜', '회원ID', '이름', '출석', '최종변경시각'];
const DAILY_ATTENDANCE_EVENT_SHEET_NAME = '일일출석_이벤트';
const DAILY_ATTENDANCE_EVENT_HEADERS = ['날짜', '회원ID', '이름', '변경', '변경시각'];
const DAILY_ATTENDANCE_GUEST_SHEET_NAME = '일일출석_게스트';
const DAILY_ATTENDANCE_GUEST_HEADERS = ['날짜', '회원ID', '이름', '성별', '연령대', '급수', '등록시각'];
const DAILY_GAMES_SHEET_NAME = '일일대진_게임';
const DAILY_GAMES_HEADERS = ['날짜', '게임번호', '상태', '대진JSON', '생성시각', '시작시각', '완료시각', '요청ID기록', '코트번호', '승리팀'];
const DAILY_GAME_SETTINGS_SHEET_NAME = '일일대진_설정';
const DAILY_GAME_SETTINGS_HEADERS = ['날짜', '운영코트목록'];
const DAILY_GAME_LEGACY_SETTINGS_HEADERS = ['날짜', '운영코트수'];
const DAILY_GAME_MANUAL_SETTINGS_SHEET_NAME = '일일대진_수동편성';
const DAILY_GAME_MANUAL_SETTINGS_HEADERS = ['날짜', '다음게임선수ID목록', '파트너ID목록', '파트너적용범위', '변경시각'];
const DAILY_GAME_ALLOCATION_PAUSE_SHEET_NAME = '일일대진_배정대기';
const DAILY_GAME_ALLOCATION_PAUSE_HEADERS = ['날짜', '회원ID', '변경시각'];
const DAILY_GAME_COURT_NUMBERS = [1, 2, 3, 4];
const DAILY_ATTENDANCE_PASSWORD_PROPERTY = 'DAILY_ATTENDANCE_ACCESS_PASSWORD';
const DAILY_ATTENDANCE_AUTH_TOKEN_TTL_SECONDS = 21600;
// Leave blank only when this project is bound to the target spreadsheet.
const DAILY_ATTENDANCE_SPREADSHEET_ID = '14Cy3hYW6msND1i0-AN--IpqnY5cpfRzIJwdB09vtmps';

function doGet(e) {
  return attendanceAuthRequiredResponse();
}

function getDailyAttendanceReadResponse(request) {
  try {
    const action = request.action;
    const spreadsheet = getAttendanceSpreadsheet();
    if (action === 'load') {
      const date = normalizeAttendanceDate(request.date);
      const regularMembers = getAttendanceMembers(spreadsheet);
      const guests = getDailyVirtualGuests(spreadsheet, date);
      const members = regularMembers.concat(guests);
      const checkedInIds = getCheckedInMemberIds(spreadsheet, date);
      const attendanceEvents = getAttendanceEvents(spreadsheet, date);
      const gameSnapshot = getDailyGamesSnapshot(spreadsheet, date, regularMembers);
      return attendanceJsonResponse({
        ok: true,
        date: date,
        members: members,
        checkedInIds: checkedInIds,
        allocationPausedIds: gameSnapshot.allocationPausedIds,
        attendanceEvents: attendanceEvents,
        games: gameSnapshot.games,
        manualGameSettings: gameSnapshot.manualGameSettings,
        courts: gameSnapshot.courts,
        courtCount: gameSnapshot.courts.length
      });
    }
    if (action === 'month') {
      const month = normalizeAttendanceMonth(request.month);
      return attendanceJsonResponse(Object.assign(
        { ok: true, month: month },
        getMonthlyAttendance(spreadsheet, month, getAttendanceMembers(spreadsheet))
      ));
    }
    if (action === 'partnerWinRates') {
      const memberId = String(request.memberId || '').trim();
      return attendanceJsonResponse(Object.assign(
        { ok: true },
        getDailyPartnerWinRates(spreadsheet, memberId)
      ));
    }
    return attendanceJsonResponse({ ok: false, message: '알 수 없는 요청입니다.' });
  } catch (error) {
    return attendanceJsonResponse({
      ok: false,
      message: error && error.message ? error.message : String(error)
    });
  }
}

function doPost(e) {
  let request;
  try {
    const raw = e && e.postData ? e.postData.contents : '';
    request = JSON.parse(raw || '{}');
  } catch (error) {
    return attendanceJsonResponse({ ok: false, message: '요청 데이터가 올바른 JSON 형식이 아닙니다.' });
  }

  if (request.action === 'authenticate') {
    return authenticateDailyAttendance(request.password);
  }
  if (!isValidDailyAttendanceToken(request.authToken)) {
    return attendanceAuthRequiredResponse();
  }
  if (['load', 'month', 'partnerWinRates'].includes(request.action)) {
    return getDailyAttendanceReadResponse(request);
  }

  if (request.action === 'addVirtualGuest') {
    return addDailyVirtualGuest(request);
  }
  if (request.action === 'removeVirtualGuest') {
    return removeDailyVirtualGuest(request);
  }
  if (request.action === 'advanceGame') {
    return advanceDailyGame(request);
  }
  if (request.action === 'challengeWaitingGame') {
    return challengeWaitingDailyGame(request);
  }
  if (request.action === 'undoGameAdvance') {
    return undoDailyGameAdvance(request);
  }
  if (request.action === 'deleteMatchupRecords') {
    return deleteDailyMatchupRecords(request);
  }
  if (request.action === 'setGameCourts' || request.action === 'setGameCourtCount') {
    return setDailyGameCourts(request);
  }
  if (request.action === 'setManualGameSelection') {
    return setManualDailyGameSelection(request);
  }
  if (request.action === 'setGameAllocationPause') {
    return setDailyGameAllocationPause(request);
  }
  if (request.action !== 'setAttendance') {
    return attendanceJsonResponse({ ok: false, message: '알 수 없는 요청입니다.' });
  }
  if (typeof request.checkedIn !== 'boolean') {
    return attendanceJsonResponse({ ok: false, message: '출석 상태가 올바르지 않습니다.' });
  }

  try {
    const date = normalizeAttendanceDate(request.date);
    if (date !== getSeoulDateString()) {
      throw new Error('오늘 날짜의 출석만 수정할 수 있습니다.');
    }
    const memberId = String(request.memberId || '').trim();
    if (!memberId) throw new Error('회원 식별 정보가 없습니다.');

    const spreadsheet = getAttendanceSpreadsheet();
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const members = getAttendanceMembers(spreadsheet).concat(getDailyVirtualGuests(spreadsheet, date));
      const member = members.find(item => item.id === memberId);
      if (!member) throw new Error('회원명단에서 회원을 찾을 수 없습니다. 새로고침 후 다시 시도해주세요.');

      const sheet = getOrCreateAttendanceSheet(spreadsheet);
      const attendanceRows = readAttendanceRowsForDate(sheet, date, DAILY_ATTENDANCE_HEADERS.length);
      const rows = attendanceRows.rows;
      let targetRow = 0;
      let wasCheckedIn = false;
      let previousUpdatedAt = '';
      for (let index = 0; index < rows.length; index++) {
        if (
          normalizeAttendanceDate(rows[index][0]) === date &&
          String(rows[index][1] || '') === memberId
        ) {
          targetRow = attendanceRows.startRow + index;
          wasCheckedIn = rows[index][3] === true || String(rows[index][3]).toLowerCase() === 'true';
          previousUpdatedAt = rows[index][4] || '';
          break;
        }
      }

      if (wasCheckedIn === request.checkedIn) {
        return attendanceJsonResponse({
          ok: true,
          date: date,
          memberId: memberId,
          checkedIn: request.checkedIn,
          updatedAt: previousUpdatedAt,
          unchanged: true
        });
      }

      const eventSheet = getOrCreateAttendanceEventSheet(spreadsheet);
      const now = new Date();
      const updatedAt = new Date().toISOString();
      const values = [[date, memberId, member.name, request.checkedIn, updatedAt]];

      let cancelShortAttendance = false;
      if (!request.checkedIn && wasCheckedIn) {
        const lastEvent = getLatestAttendanceEvent(eventSheet, date, memberId);
        const checkInTime = lastEvent && lastEvent.action === '출석'
          ? parseAttendanceTimestamp(lastEvent.changedAt)
          : (!lastEvent ? parseAttendanceTimestamp(previousUpdatedAt) : null);
        if (checkInTime !== null && now.getTime() >= checkInTime && now.getTime() - checkInTime <= 60000) {
          cancelShortAttendance = true;
          if (lastEvent) eventSheet.deleteRow(lastEvent.rowNumber);
        }
      }

      if (targetRow) {
        sheet.getRange(targetRow, 1, 1, DAILY_ATTENDANCE_HEADERS.length).setValues(values);
      } else {
        sheet.getRange(sheet.getLastRow() + 1, 1, 1, DAILY_ATTENDANCE_HEADERS.length).setValues(values);
      }
      if (!cancelShortAttendance) {
        eventSheet.appendRow([
          date,
          memberId,
          member.name,
          request.checkedIn ? '출석' : '해제',
          updatedAt
        ]);
      }
      const games = ensureDailyGameQueueLocked(
        spreadsheet,
        date,
        members,
        getCheckedInMemberIds(spreadsheet, date),
        true
      );
      SpreadsheetApp.flush();
      return attendanceJsonResponse({
        ok: true,
        date: date,
        memberId: memberId,
        checkedIn: request.checkedIn,
        updatedAt: updatedAt,
        excludedShortAttendance: cancelShortAttendance,
        games: games
      });
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return attendanceJsonResponse({
      ok: false,
      message: error && error.message ? error.message : String(error)
    });
  }
}

function getAttendanceSpreadsheet() {
  const activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (activeSpreadsheet) return activeSpreadsheet;
  if (!DAILY_ATTENDANCE_SPREADSHEET_ID) {
    throw new Error('Apps Script 상단의 DAILY_ATTENDANCE_SPREADSHEET_ID에 기존 회원 스프레드시트 ID를 설정해주세요.');
  }
  return SpreadsheetApp.openById(DAILY_ATTENDANCE_SPREADSHEET_ID);
}

function getAttendanceMembers(spreadsheet) {
  const sectionSheet = spreadsheet.getSheetByName('앱데이터_회원');
  if (sectionSheet) {
    const sectionPayload = readAttendancePayload(sectionSheet);
    if (sectionPayload && Array.isArray(sectionPayload.members)) {
      return toPublicAttendanceMembers(sectionPayload.members);
    }
  }

  const legacySheet = spreadsheet.getSheetByName('앱데이터');
  if (legacySheet && legacySheet.getRange('D1').getValue() !== 'split-v1') {
    const legacyPayload = readAttendancePayload(legacySheet);
    if (legacyPayload && Array.isArray(legacyPayload.members)) {
      return toPublicAttendanceMembers(legacyPayload.members);
    }
  }

  const rosterSheet = spreadsheet.getSheetByName('회원명단');
  if (rosterSheet) return readAttendanceMembersFromDirectory(rosterSheet);
  throw new Error('회원 목록을 찾을 수 없습니다. 기존 스프레드시트의 회원 데이터를 확인해주세요.');
}

function getDailyVirtualGuests(spreadsheet, date) {
  const sheet = spreadsheet.getSheetByName(DAILY_ATTENDANCE_GUEST_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const rows = readAttendanceRowsForDate(sheet, date, DAILY_ATTENDANCE_GUEST_HEADERS.length).rows;
  return rows
    .filter(row => row[0] && normalizeAttendanceDate(row[0]) === date)
    .map(row => ({
      id: String(row[1] || ''),
      name: String(row[2] || ''),
      gender: String(row[3] || ''),
      age: String(row[4] || ''),
      grade: String(row[5] || ''),
      isGuest: true
    }))
    .filter(guest => guest.id && guest.name);
}

function addDailyVirtualGuest(request) {
  try {
    const date = normalizeAttendanceDate(request.date);
    if (date !== getSeoulDateString()) throw new Error('오늘 날짜에만 가상 게스트를 추가할 수 있습니다.');

    const memberId = String(request.memberId || '').trim();
    if (!/^guest_[a-zA-Z0-9_-]{8,100}$/.test(memberId)) {
      throw new Error('가상 게스트 식별 정보가 올바르지 않습니다.');
    }
    const gender = String(request.gender || '');
    const age = String(request.age || '');
    const grade = String(request.grade || '');
    if (!['남', '여'].includes(gender)) throw new Error('성별을 선택해주세요.');
    if (!['10대', '20대', '30대', '40대', '50대'].includes(age)) throw new Error('연령대를 선택해주세요.');
    if (!['A', 'B', 'C', 'D', 'E'].includes(grade)) throw new Error('급수 수준을 선택해주세요.');

    const spreadsheet = getAttendanceSpreadsheet();
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const guestSheet = getOrCreateAttendanceGuestSheet(spreadsheet);
      const guestRows = guestSheet.getLastRow() > 1
        ? guestSheet.getRange(2, 1, guestSheet.getLastRow() - 1, DAILY_ATTENDANCE_GUEST_HEADERS.length).getValues()
        : [];
      const existing = guestRows.find(row => String(row[1] || '') === memberId);
      if (existing) {
        if (normalizeAttendanceDate(existing[0]) !== date) {
          throw new Error('이미 사용 중인 가상 게스트 식별 정보입니다. 다시 시도해주세요.');
        }
        return attendanceJsonResponse({
          ok: true,
          guest: {
            id: memberId,
            name: String(existing[2] || ''),
            gender: String(existing[3] || ''),
            age: String(existing[4] || ''),
            grade: String(existing[5] || ''),
            isGuest: true
          },
          unchanged: true
        });
      }

      const currentGuests = getDailyVirtualGuests(spreadsheet, date);
      const currentGuestNames = new Set(currentGuests.map(guest => guest.name));
      let guestNumber = 1;
      while (currentGuestNames.has(`가상게스트${guestNumber}`)) guestNumber++;
      const name = `가상게스트${guestNumber}`;
      const registeredAt = new Date().toISOString();
      guestSheet.appendRow([date, memberId, name, gender, age, grade, registeredAt]);
      getOrCreateAttendanceSheet(spreadsheet).appendRow([
        date,
        memberId,
        name,
        true,
        registeredAt
      ]);
      getOrCreateAttendanceEventSheet(spreadsheet).appendRow([
        date,
        memberId,
        name,
        '출석',
        registeredAt
      ]);
      const games = ensureDailyGameQueueLocked(spreadsheet, date, null, null, true);
      SpreadsheetApp.flush();
      return attendanceJsonResponse({
        ok: true,
        guest: { id: memberId, name: name, gender: gender, age: age, grade: grade, isGuest: true },
        games: games
      });
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return attendanceJsonResponse({
      ok: false,
      message: error && error.message ? error.message : String(error)
    });
  }
}

function removeDailyVirtualGuest(request) {
  try {
    const date = normalizeAttendanceDate(request.date);
    if (date !== getSeoulDateString()) throw new Error('오늘 날짜의 가상 게스트만 삭제할 수 있습니다.');
    const memberId = String(request.memberId || '').trim();
    if (!/^guest_[a-zA-Z0-9_-]{8,100}$/.test(memberId)) {
      throw new Error('가상 게스트 식별 정보가 올바르지 않습니다.');
    }

    const spreadsheet = getAttendanceSpreadsheet();
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const guestSheet = spreadsheet.getSheetByName(DAILY_ATTENDANCE_GUEST_SHEET_NAME);
      if (!guestSheet || guestSheet.getLastRow() < 2) {
        return attendanceJsonResponse({ ok: true, unchanged: true });
      }
      const guestRows = readAttendanceRowsForDate(
        guestSheet,
        date,
        DAILY_ATTENDANCE_GUEST_HEADERS.length
      );
      const rows = guestRows.rows;
      const guestIndex = rows.findIndex(row =>
        row[0] &&
        normalizeAttendanceDate(row[0]) === date &&
        String(row[1] || '') === memberId
      );
      if (guestIndex < 0) return attendanceJsonResponse({ ok: true, unchanged: true });

      deleteAttendanceMemberRows(spreadsheet.getSheetByName(DAILY_ATTENDANCE_SHEET_NAME), date, memberId);
      deleteAttendanceMemberRows(spreadsheet.getSheetByName(DAILY_ATTENDANCE_EVENT_SHEET_NAME), date, memberId);
      guestSheet.deleteRow(guestRows.startRow + guestIndex);
      const games = ensureDailyGameQueueLocked(spreadsheet, date, null, null, true);
      SpreadsheetApp.flush();
      return attendanceJsonResponse({ ok: true, memberId: memberId, games: games });
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return attendanceJsonResponse({
      ok: false,
      message: error && error.message ? error.message : String(error)
    });
  }
}

function deleteAttendanceMemberRows(sheet, date, memberId) {
  if (!sheet || sheet.getLastRow() < 2) return;
  const dateRows = readAttendanceRowsForDate(sheet, date, sheet.getLastColumn());
  const rows = dateRows.rows;
  for (let index = rows.length - 1; index >= 0; index--) {
    if (
      rows[index][0] &&
      normalizeAttendanceDate(rows[index][0]) === date &&
      String(rows[index][1] || '') === memberId
    ) {
      sheet.deleteRow(dateRows.startRow + index);
    }
  }
}

function normalizeDailyGameCourtNumbers(courts) {
  if (!Array.isArray(courts) || !courts.length) {
    throw new Error('운영 코트는 최소 1개 선택해주세요.');
  }
  const normalizedCourts = courts.map(court => {
    if (typeof court === 'number') return court;
    if (typeof court === 'string' && court.trim()) return Number(court);
    return NaN;
  });
  if (
    normalizedCourts.some(court => !Number.isInteger(court) || !DAILY_GAME_COURT_NUMBERS.includes(court)) ||
    new Set(normalizedCourts).size !== normalizedCourts.length
  ) {
    throw new Error('운영 코트는 1~4번 중에서 중복 없이 선택해주세요.');
  }
  return normalizedCourts.sort((a, b) => a - b);
}

function getAvailableDailyGameCourts(courts, games) {
  const occupiedCourts = new Set(games
    .filter(game => game.status === 'current' && Number.isInteger(game.courtNo))
    .map(game => game.courtNo));
  return courts.filter(court => !occupiedCourts.has(court));
}

function getDailyGameCourts(spreadsheet, date) {
  const sheet = spreadsheet.getSheetByName(DAILY_GAME_SETTINGS_SHEET_NAME);
  if (!sheet || sheet.getLastRow() === 0) return [1];
  const headers = sheet.getRange(1, 1, 1, DAILY_GAME_SETTINGS_HEADERS.length).getValues()[0];
  const isLegacyHeader = headers.join('|') === DAILY_GAME_LEGACY_SETTINGS_HEADERS.join('|');
  if (!isLegacyHeader && headers.join('|') !== DAILY_GAME_SETTINGS_HEADERS.join('|')) {
    throw new Error(DAILY_GAME_SETTINGS_SHEET_NAME + ' 시트의 헤더 형식이 올바르지 않습니다.');
  }
  if (sheet.getLastRow() < 2) return [1];
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, DAILY_GAME_SETTINGS_HEADERS.length).getValues();
  const row = rows.find(item => item[0] && normalizeAttendanceDate(item[0]) === date);
  if (!row) return [1];
  const settingValue = row[1];
  const legacyCourtCount = Number(settingValue);
  if (settingValue !== '' && Number.isInteger(legacyCourtCount)) {
    if (legacyCourtCount < 1 || legacyCourtCount > 8) {
      throw new Error(DAILY_GAME_SETTINGS_SHEET_NAME + ' 시트의 기존 운영 코트 수가 올바르지 않습니다.');
    }
    return DAILY_GAME_COURT_NUMBERS.slice(0, Math.min(legacyCourtCount, DAILY_GAME_COURT_NUMBERS.length));
  }

  let courts;
  try {
    courts = JSON.parse(String(settingValue || ''));
  } catch (error) {
    throw new Error(DAILY_GAME_SETTINGS_SHEET_NAME + ' 시트의 코트 목록이 올바른 JSON 형식이 아닙니다.');
  }
  return normalizeDailyGameCourtNumbers(courts);
}

function getOrCreateDailyGameSettingsSheet(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(DAILY_GAME_SETTINGS_SHEET_NAME);
  if (!sheet) sheet = spreadsheet.insertSheet(DAILY_GAME_SETTINGS_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, DAILY_GAME_SETTINGS_HEADERS.length).setValues([DAILY_GAME_SETTINGS_HEADERS]);
  } else {
    const headers = sheet.getRange(1, 1, 1, DAILY_GAME_SETTINGS_HEADERS.length).getValues()[0];
    if (headers.join('|') === DAILY_GAME_LEGACY_SETTINGS_HEADERS.join('|')) {
      sheet.getRange(1, 1, 1, DAILY_GAME_SETTINGS_HEADERS.length).setValues([DAILY_GAME_SETTINGS_HEADERS]);
    } else if (headers.join('|') !== DAILY_GAME_SETTINGS_HEADERS.join('|')) {
      throw new Error(DAILY_GAME_SETTINGS_SHEET_NAME + ' 시트의 헤더 형식이 올바르지 않습니다.');
    }
  }
  return sheet;
}

function setDailyGameCourts(request) {
  try {
    const date = normalizeAttendanceDate(request.date);
    if (date !== getSeoulDateString()) throw new Error('오늘 날짜의 운영 코트만 변경할 수 있습니다.');
    let courts;
    if (Array.isArray(request.courts)) {
      courts = normalizeDailyGameCourtNumbers(request.courts);
    } else {
      const legacyCourtCount = Number(request.courtCount);
      if (!Number.isInteger(legacyCourtCount) || legacyCourtCount < 1 || legacyCourtCount > 4) {
        throw new Error('운영 코트는 1~4번 중에서 선택해주세요.');
      }
      courts = DAILY_GAME_COURT_NUMBERS.slice(0, legacyCourtCount);
    }

    const spreadsheet = getAttendanceSpreadsheet();
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const sheet = getOrCreateDailyGameSettingsSheet(spreadsheet);
      const rows = sheet.getLastRow() > 1
        ? sheet.getRange(2, 1, sheet.getLastRow() - 1, DAILY_GAME_SETTINGS_HEADERS.length).getValues()
        : [];
      const rowIndex = rows.findIndex(row => row[0] && normalizeAttendanceDate(row[0]) === date);
      const values = [[date, JSON.stringify(courts)]];
      if (rowIndex >= 0) {
        sheet.getRange(rowIndex + 2, 1, 1, DAILY_GAME_SETTINGS_HEADERS.length).setValues(values);
      } else {
        sheet.appendRow(values[0]);
      }
      const games = ensureDailyGameQueueLocked(spreadsheet, date, null, null, true, courts);
      SpreadsheetApp.flush();
      return attendanceJsonResponse({ ok: true, games: games, courts: courts, courtCount: courts.length });
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return attendanceJsonResponse({
      ok: false,
      message: error && error.message ? error.message : String(error)
    });
  }
}

function setManualDailyGameSelection(request) {
  try {
    const date = normalizeAttendanceDate(request.date);
    if (date !== getSeoulDateString()) throw new Error('오늘 날짜의 다음 대진만 지정할 수 있습니다.');

    const playerIds = normalizeManualDailyGameIds(request.playerIds, null, '선수');
    if (![2, 4].includes(playerIds.length)) throw new Error('선수는 2명 또는 4명을 선택해주세요.');
    const partnerIds = request.partnerIds == null || request.partnerIds.length === 0
      ? []
      : normalizeManualDailyGameIds(request.partnerIds, 2, '파트너');
    const partnerScope = partnerIds.length ? String(request.partnerScope || '') : '';
    if (partnerIds.length && !['once', 'today'].includes(partnerScope)) {
      throw new Error('파트너 적용 범위를 1회성 또는 금일로 선택해주세요.');
    }
    if (partnerIds.some(id => !playerIds.includes(id))) {
      throw new Error('파트너는 선택한 선수 중에서 지정해주세요.');
    }
    if (playerIds.length === 2 && partnerIds.length &&
        !playerIds.every(id => partnerIds.includes(id))) {
      throw new Error('두 명 우선 편성에서는 선택한 두 명이 파트너가 됩니다.');
    }

    const spreadsheet = getAttendanceSpreadsheet();
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const members = getAttendanceMembers(spreadsheet).concat(getDailyVirtualGuests(spreadsheet, date));
      const checkedInIds = new Set(getCheckedInMemberIds(spreadsheet, date));
      const allocationPausedIds = new Set(getDailyGameAllocationPausedIds(spreadsheet, date));
      const membersById = new Map(members.map(member => [member.id, member]));
      const selectedPlayers = playerIds.map(id => {
        const member = membersById.get(id);
        if (!member || !checkedInIds.has(id) || allocationPausedIds.has(id)) {
          throw new Error('선택한 선수는 오늘 출석 중이며 배정 대기 상태가 아니어야 합니다.');
        }
        return toDailyGamePlayer(member);
      });

      const gamesSheet = spreadsheet.getSheetByName(DAILY_GAMES_SHEET_NAME);
      const existingGames = readDailyGameRecords(gamesSheet, date);
      const currentSettings = getDailyGameManualSettings(spreadsheet, date);
      const effectivePartnerIds = partnerIds.length
        ? partnerIds
        : playerIds.length === 2
          ? playerIds
        : currentSettings.partnerScope === 'today'
          ? currentSettings.partnerIds
          : [];
      if (playerIds.length === 4) {
        const pairing = chooseDailyGamePairing(
          selectedPlayers,
          existingGames,
          buildDailyGamePairHistory(existingGames),
          effectivePartnerIds
        );
        if (!pairing) {
          throw new Error('선택한 네 명은 현재 성별 구성 기준으로 한 게임을 만들 수 없습니다. 구성을 바꿔주세요.');
        }
      }

      const courts = getDailyGameCourts(spreadsheet, date);
      const settings = {
        date: date,
        priorityPlayerIds: playerIds,
        partnerIds: effectivePartnerIds,
        partnerScope: playerIds.length === 2
          ? 'once'
          : partnerIds.length
            ? partnerScope
            : currentSettings.partnerScope === 'today' ? 'today' : '',
        changedAt: new Date().toISOString()
      };
      saveDailyGameManualSettings(spreadsheet, settings);
      const games = ensureDailyGameQueueLocked(
        spreadsheet,
        date,
        members,
        [...checkedInIds],
        false,
        courts,
        null,
        settings
      );

      const selectedGame = games.find(game => {
        if (game.status !== 'current' && game.status !== 'waiting') return false;
        const gameIds = game.teams.flat().map(player => player.id);
        if (!playerIds.every(id => gameIds.includes(id))) return false;
        if (playerIds.length === 4 && gameIds.length !== 4) return false;
        return playerIds.length === 2
          ? game.teams.some(team => playerIds.every(id => team.some(player => player.id === id)))
          : true;
      });
      if (!selectedGame && !settings.priorityPlayerIds.length) {
        throw new Error('선택한 회원을 다음 대진에 넣지 못했습니다. 대진을 새로고침하고 다시 시도해주세요.');
      }
      if (selectedGame && effectivePartnerIds.length === 2 &&
          !selectedGame.teams.some(team => effectivePartnerIds.every(id => team.some(player => player.id === id)))) {
        throw new Error('선택한 파트너를 같은 팀으로 배정하지 못했습니다.');
      }

      SpreadsheetApp.flush();
      return attendanceJsonResponse({
        ok: true,
        games: games,
        manualGameSettings: toPublicDailyGameManualSettings(settings),
        appliedGameNo: selectedGame ? selectedGame.gameNo : null
      });
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return attendanceJsonResponse({
      ok: false,
      message: error && error.message ? error.message : String(error)
    });
  }
}

function setDailyGameAllocationPause(request) {
  try {
    const date = normalizeAttendanceDate(request.date);
    if (date !== getSeoulDateString()) throw new Error('오늘 날짜의 배정 대기만 변경할 수 있습니다.');
    if (typeof request.paused !== 'boolean') throw new Error('배정 대기 상태가 올바르지 않습니다.');
    const memberId = String(request.memberId || '').trim();
    if (!memberId) throw new Error('회원 식별 정보가 없습니다.');

    const spreadsheet = getAttendanceSpreadsheet();
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const members = getAttendanceMembers(spreadsheet).concat(getDailyVirtualGuests(spreadsheet, date));
      const member = members.find(item => item.id === memberId);
      if (!member) throw new Error('회원명단에서 회원을 찾을 수 없습니다. 새로고침 후 다시 시도해주세요.');
      const checkedInIds = new Set(getCheckedInMemberIds(spreadsheet, date));
      if (!checkedInIds.has(memberId)) throw new Error('출석한 회원만 대진 배정을 보류할 수 있습니다.');

      writeDailyGameAllocationPause(spreadsheet, date, memberId, request.paused);
      const games = ensureDailyGameQueueLocked(
        spreadsheet,
        date,
        members,
        [...checkedInIds],
        true
      );
      const isInCurrentGame = games.some(game => game.status === 'current' &&
        game.teams.flat().some(player => player.id === memberId)
      );
      SpreadsheetApp.flush();
      return attendanceJsonResponse({
        ok: true,
        memberId: memberId,
        paused: request.paused,
        allocationPausedIds: getDailyGameAllocationPausedIds(spreadsheet, date),
        games: games,
        isInCurrentGame: isInCurrentGame
      });
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return attendanceJsonResponse({
      ok: false,
      message: error && error.message ? error.message : String(error)
    });
  }
}

function getDailyGameAllocationPauseSheet(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(DAILY_GAME_ALLOCATION_PAUSE_SHEET_NAME);
  if (!sheet) sheet = spreadsheet.insertSheet(DAILY_GAME_ALLOCATION_PAUSE_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, DAILY_GAME_ALLOCATION_PAUSE_HEADERS.length)
      .setValues([DAILY_GAME_ALLOCATION_PAUSE_HEADERS]);
  } else {
    const headers = sheet.getRange(1, 1, 1, DAILY_GAME_ALLOCATION_PAUSE_HEADERS.length).getValues()[0];
    if (headers.join('|') !== DAILY_GAME_ALLOCATION_PAUSE_HEADERS.join('|')) {
      throw new Error(DAILY_GAME_ALLOCATION_PAUSE_SHEET_NAME + ' 시트의 헤더 형식이 올바르지 않습니다.');
    }
  }
  return sheet;
}

function getDailyGameAllocationPausedIds(spreadsheet, date) {
  const sheet = spreadsheet.getSheetByName(DAILY_GAME_ALLOCATION_PAUSE_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, DAILY_GAME_ALLOCATION_PAUSE_HEADERS.length).getValues();
  return [...new Set(rows
    .filter(row => row[0] && normalizeAttendanceDate(row[0]) === date)
    .map(row => String(row[1] || '').trim())
    .filter(Boolean))];
}

function writeDailyGameAllocationPause(spreadsheet, date, memberId, paused) {
  const sheet = getDailyGameAllocationPauseSheet(spreadsheet);
  const rows = sheet.getLastRow() > 1
    ? sheet.getRange(2, 1, sheet.getLastRow() - 1, DAILY_GAME_ALLOCATION_PAUSE_HEADERS.length).getValues()
    : [];
  const matchingRows = [];
  rows.forEach((row, index) => {
    if (row[0] && normalizeAttendanceDate(row[0]) === date && String(row[1] || '') === memberId) {
      matchingRows.push(index + 2);
    }
  });
  if (paused) {
    if (!matchingRows.length) sheet.appendRow([date, memberId, new Date().toISOString()]);
  } else {
    matchingRows.sort((a, b) => b - a).forEach(rowNumber => sheet.deleteRow(rowNumber));
  }
}

function normalizeManualDailyGameIds(value, expectedCount, label) {
  if (!Array.isArray(value) || (expectedCount && value.length !== expectedCount)) {
    throw new Error(`${label}을(를) ${expectedCount}명 선택해주세요.`);
  }
  const ids = value.map(id => String(id || '').trim());
  if (ids.some(id => !id) || (expectedCount && new Set(ids).size !== expectedCount)) {
    throw new Error(`${label} 선택이 중복되었거나 올바르지 않습니다.`);
  }
  return ids;
}

function getDailyGameManualSettingsSheet(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(DAILY_GAME_MANUAL_SETTINGS_SHEET_NAME);
  if (!sheet) sheet = spreadsheet.insertSheet(DAILY_GAME_MANUAL_SETTINGS_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, DAILY_GAME_MANUAL_SETTINGS_HEADERS.length)
      .setValues([DAILY_GAME_MANUAL_SETTINGS_HEADERS]);
  } else {
    const headers = sheet.getRange(1, 1, 1, DAILY_GAME_MANUAL_SETTINGS_HEADERS.length).getValues()[0];
    if (headers.join('|') !== DAILY_GAME_MANUAL_SETTINGS_HEADERS.join('|')) {
      throw new Error(DAILY_GAME_MANUAL_SETTINGS_SHEET_NAME + ' 시트의 헤더 형식이 올바르지 않습니다.');
    }
  }
  return sheet;
}

function getDailyGameManualSettings(spreadsheet, date) {
  const empty = { date: date, priorityPlayerIds: [], partnerIds: [], partnerScope: '', changedAt: '' };
  const sheet = spreadsheet.getSheetByName(DAILY_GAME_MANUAL_SETTINGS_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return empty;
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, DAILY_GAME_MANUAL_SETTINGS_HEADERS.length).getValues();
  const row = rows.find(item => item[0] && normalizeAttendanceDate(item[0]) === date);
  if (!row) return empty;
  const parseIds = (value, label) => {
    if (!value) return [];
    let ids;
    try {
      ids = JSON.parse(String(value));
    } catch (error) {
      throw new Error(DAILY_GAME_MANUAL_SETTINGS_SHEET_NAME + ' 시트의 ' + label + ' 형식이 올바르지 않습니다.');
    }
    if (!Array.isArray(ids)) throw new Error(DAILY_GAME_MANUAL_SETTINGS_SHEET_NAME + ' 시트의 ' + label + ' 형식이 올바르지 않습니다.');
    return ids.map(String);
  };
  const partnerScope = String(row[3] || '');
  if (partnerScope && !['once', 'today'].includes(partnerScope)) {
    throw new Error(DAILY_GAME_MANUAL_SETTINGS_SHEET_NAME + ' 시트의 파트너 적용 범위가 올바르지 않습니다.');
  }
  return {
    date: date,
    priorityPlayerIds: parseIds(row[1], '우선 선수'),
    partnerIds: parseIds(row[2], '파트너'),
    partnerScope: partnerScope,
    changedAt: serializeAttendanceTimestamp(row[4])
  };
}

function saveDailyGameManualSettings(spreadsheet, settings) {
  const sheet = getDailyGameManualSettingsSheet(spreadsheet);
  const rows = sheet.getLastRow() > 1
    ? sheet.getRange(2, 1, sheet.getLastRow() - 1, DAILY_GAME_MANUAL_SETTINGS_HEADERS.length).getValues()
    : [];
  const rowIndex = rows.findIndex(row => row[0] && normalizeAttendanceDate(row[0]) === settings.date);
  const values = [[
    settings.date,
    JSON.stringify(settings.priorityPlayerIds || []),
    JSON.stringify(settings.partnerIds || []),
    settings.partnerScope || '',
    settings.changedAt || new Date().toISOString()
  ]];
  if (rowIndex >= 0) {
    sheet.getRange(rowIndex + 2, 1, 1, DAILY_GAME_MANUAL_SETTINGS_HEADERS.length).setValues(values);
  } else {
    sheet.appendRow(values[0]);
  }
}

function toPublicDailyGameManualSettings(settings) {
  return {
    priorityPlayerIds: settings.priorityPlayerIds || [],
    partnerIds: settings.partnerIds || [],
    partnerScope: settings.partnerScope || ''
  };
}

function getDailyGamesSnapshot(spreadsheet, date, regularMembers) {
  if (date === getSeoulDateString()) {
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const members = (regularMembers || getAttendanceMembers(spreadsheet))
        .concat(getDailyVirtualGuests(spreadsheet, date));
      const checkedInIds = getCheckedInMemberIds(spreadsheet, date);
      const courts = getDailyGameCourts(spreadsheet, date);
      const games = ensureDailyGameQueueLocked(
        spreadsheet,
        date,
        members,
        checkedInIds,
        false,
        courts
      );
      return {
        games: games,
        courts: courts,
        allocationPausedIds: getDailyGameAllocationPausedIds(spreadsheet, date),
        manualGameSettings: toPublicDailyGameManualSettings(getDailyGameManualSettings(spreadsheet, date))
      };
    } finally {
      lock.releaseLock();
    }
  }
  return {
    games: readDailyGameRecords(spreadsheet.getSheetByName(DAILY_GAMES_SHEET_NAME), date)
      .map(toPublicDailyGame),
    courts: getDailyGameCourts(spreadsheet, date),
    allocationPausedIds: getDailyGameAllocationPausedIds(spreadsheet, date),
    manualGameSettings: toPublicDailyGameManualSettings(getDailyGameManualSettings(spreadsheet, date))
  };
}

function getDailyPartnerWinRates(spreadsheet, selectedMemberId) {
  const participantsById = new Map(
    getAttendanceMembers(spreadsheet).map(member => [member.id, { id: member.id, name: member.name }])
  );
  const statsByPartnerId = new Map();
  let recordedGames = 0;
  let selectedGames = 0;
  const sheet = spreadsheet.getSheetByName(DAILY_GAMES_SHEET_NAME)
    ? getOrCreateDailyGamesSheet(spreadsheet)
    : null;
  if (sheet && sheet.getLastRow() > 1) {
    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, DAILY_GAMES_HEADERS.length).getValues();
    rows.forEach(row => {
      let teams;
      try {
        teams = JSON.parse(String(row[3] || '[]'));
      } catch (error) {
        return;
      }
      if (!Array.isArray(teams) || teams.length !== 2) return;
      teams.forEach(team => {
        if (!Array.isArray(team)) return;
        team.forEach(player => {
          if (player && player.id && player.name && !participantsById.has(String(player.id))) {
            participantsById.set(String(player.id), { id: String(player.id), name: String(player.name) });
          }
        });
      });

      if (String(row[2] || '') !== 'completed') return;
      const winnerTeam = row[9] === '' || row[9] === null || row[9] === undefined
        ? null
        : Number(row[9]);
      if (![0, 1].includes(winnerTeam)) return;
      recordedGames++;
      teams.forEach((team, teamIndex) => {
        if (!Array.isArray(team) || team.length !== 2) return;
        const memberIndex = team.findIndex(player => String(player.id) === selectedMemberId);
        if (memberIndex < 0) return;
        selectedGames++;
        const partner = team[1 - memberIndex];
        const partnerId = String(partner.id);
        if (!statsByPartnerId.has(partnerId)) {
          statsByPartnerId.set(partnerId, {
            id: partnerId,
            name: String(partner.name || participantsById.get(partnerId)?.name || partnerId),
            games: 0,
            wins: 0
          });
        }
        const stats = statsByPartnerId.get(partnerId);
        stats.games++;
        if (winnerTeam === teamIndex) stats.wins++;
      });
    });
  }

  const partners = [...statsByPartnerId.values()]
    .map(stats => Object.assign({}, stats, {
      losses: stats.games - stats.wins,
      winRate: stats.games ? stats.wins / stats.games : 0
    }))
    .sort((a, b) => b.winRate - a.winRate || b.games - a.games || a.name.localeCompare(b.name, 'ko'));
  return {
    participants: [...participantsById.values()].sort((a, b) => a.name.localeCompare(b.name, 'ko')),
    selectedMemberId: selectedMemberId,
    partners: partners,
    recordedGames: recordedGames,
    selectedGames: selectedGames
  };
}

function ensureDailyGameQueueLocked(
  spreadsheet,
  date,
  knownMembers,
  knownCheckedInIds,
  rebuildWaitingGames,
  requestedCourts,
  preserveWaitingGameNo,
  manualSettingsOverride
) {
  const courtNumbers = normalizeDailyGameCourtNumbers(
    requestedCourts || getDailyGameCourts(spreadsheet, date)
  );
  const recentGameCount = courtNumbers.length;
  const checkedInIds = new Set(knownCheckedInIds || getCheckedInMemberIds(spreadsheet, date));
  const members = knownMembers || getAttendanceMembers(spreadsheet)
    .concat(getDailyVirtualGuests(spreadsheet, date));
  const manualSettings = manualSettingsOverride || getDailyGameManualSettings(spreadsheet, date);
  let requiredPartnerIds = manualSettings.partnerIds || [];
  const allocationPausedIds = new Set(getDailyGameAllocationPausedIds(spreadsheet, date));
  const attendees = members
    .filter(member => checkedInIds.has(member.id) && !allocationPausedIds.has(member.id))
    .map(toDailyGamePlayer);
  const allocatableIds = new Set(attendees.map(player => player.id));
  if ((manualSettings.priorityPlayerIds || []).some(id => !allocatableIds.has(id))) {
    manualSettings.priorityPlayerIds = [];
    if (manualSettings.partnerScope !== 'today') {
      manualSettings.partnerIds = [];
      manualSettings.partnerScope = '';
    }
    manualSettings.changedAt = new Date().toISOString();
    saveDailyGameManualSettings(spreadsheet, manualSettings);
    requiredPartnerIds = manualSettings.partnerIds || [];
  }
  let sheet = spreadsheet.getSheetByName(DAILY_GAMES_SHEET_NAME);
  if (!sheet && !attendees.length) return [];
  sheet = getOrCreateDailyGamesSheet(spreadsheet);

  let games = readDailyGameRecords(sheet, date);
  if (consumeManualGamePriorityIfAssigned(spreadsheet, manualSettings, games)) {
    requiredPartnerIds = manualSettings.partnerIds || [];
  }
  const currentGames = games
    .filter(game => game.status === 'current')
    .sort((a, b) => a.gameNo - b.gameNo);
  const assignedCourtNumbers = new Set(currentGames
    .map(game => game.courtNo)
    .filter(Number.isInteger));
  currentGames.forEach(game => {
    if (!game.courtNo) {
      game.courtNo = DAILY_GAME_COURT_NUMBERS.find(court => !assignedCourtNumbers.has(court)) || null;
      if (game.courtNo) assignedCourtNumbers.add(game.courtNo);
      if (game.courtNo) writeDailyGameRecord(sheet, game);
    }
  });
  let activeGames = games
    .filter(game => game.status === 'current' || game.status === 'waiting')
    .sort((a, b) => a.gameNo - b.gameNo);
  let gamesToRemove = [];
  if (rebuildWaitingGames) {
    gamesToRemove = activeGames.filter(game =>
      (game.status === 'waiting' && game.gameNo !== preserveWaitingGameNo) ||
      dailyGamePlayerCount(game) < 4
    );
  } else {
    const attendeeIds = new Set(attendees.map(player => player.id));
    const futureGames = activeGames.filter(game => game.status === 'waiting');
    const firstInvalidIndex = futureGames.findIndex(game =>
      game.teams.some(team => team.some(player => !attendeeIds.has(player.id)))
    );
    if (firstInvalidIndex >= 0) gamesToRemove = futureGames.slice(firstInvalidIndex);
  }
  const removedRows = new Set();
  if (gamesToRemove.length) {
    gamesToRemove
      .sort((a, b) => b.rowNumber - a.rowNumber)
      .forEach(game => {
        sheet.deleteRow(game.rowNumber);
        removedRows.add(game.rowNumber);
      });
    games = games.filter(game => !removedRows.has(game.rowNumber));
  }
  activeGames = games
    .filter(game => game.status === 'current' || game.status === 'waiting')
    .sort((a, b) => a.gameNo - b.gameNo);
  if (!rebuildWaitingGames) {
    const scheduledIds = new Set(activeGames
      .filter(game => game.status === 'current')
      .flatMap(game => game.teams.flat().map(player => player.id)));
    const waitingGames = activeGames.filter(game => game.status === 'waiting');
    let firstConflictIndex = -1;
    for (let index = 0; index < waitingGames.length; index++) {
      const gameIds = waitingGames[index].teams.flat().map(player => player.id);
      if (gameIds.some(id => scheduledIds.has(id))) {
        firstConflictIndex = index;
        break;
      }
      gameIds.forEach(id => scheduledIds.add(id));
    }
    if (firstConflictIndex >= 0) {
      const conflictingGames = waitingGames.slice(firstConflictIndex);
      conflictingGames
        .sort((a, b) => b.rowNumber - a.rowNumber)
        .forEach(game => sheet.deleteRow(game.rowNumber));
      const conflictRows = new Set(conflictingGames.map(game => game.rowNumber));
      games = games.filter(game => !conflictRows.has(game.rowNumber));
      activeGames = games
        .filter(game => game.status === 'current' || game.status === 'waiting')
        .sort((a, b) => a.gameNo - b.gameNo);
    }
  }

  if (attendees.length < 4) {
    activeGames
      .filter(game => game.status === 'current' && dailyGamePlayerCount(game) < 4)
      .forEach(game => {
        game.status = 'waiting';
        game.courtNo = null;
        game.startedAt = '';
        writeDailyGameRecord(sheet, game);
      });
    const scheduledIds = new Set(activeGames.flatMap(game =>
      game.teams.flat().map(player => player.id)
    ));
    const priorityPlayerIds = manualSettings.priorityPlayerIds || [];
    const priorityHasActiveAssignment = priorityPlayerIds.some(id => activeGames.some(game =>
      (game.status === 'current' || game.status === 'waiting') &&
      game.teams.flat().some(player => player.id === id)
    ));
    const heldPriorityIds = new Set(priorityHasActiveAssignment ? priorityPlayerIds : []);
    const unmatchedPlayers = attendees.filter(player =>
      !scheduledIds.has(player.id) && !heldPriorityIds.has(player.id)
    );
    if (unmatchedPlayers.length) {
      const partialPlayers = priorityPlayerIds.length === 2
        ? unmatchedPlayers.filter(player => !priorityPlayerIds.includes(player.id))
        : unmatchedPlayers;
      const firstGameNo = games.reduce((highest, game) => Math.max(highest, game.gameNo), 0) + 1;
      const partialGames = createPartialDailyGameRecords(date, firstGameNo, partialPlayers);
      if (partialGames.length) {
        sheet.getRange(sheet.getLastRow() + 1, 1, partialGames.length, DAILY_GAMES_HEADERS.length)
          .setValues(partialGames.map(toDailyGameRow));
        games.push(...partialGames);
      }
    }
    return games.sort((a, b) => a.gameNo - b.gameNo).map(toPublicDailyGame);
  }

  activeGames
    .filter(game => dailyGamePlayerCount(game) < 4)
    .sort((a, b) => a.gameNo - b.gameNo)
    .forEach(partialGame => {
      const excludedPlayerIds = new Set(activeGames
        .filter(game => game !== partialGame)
        .flatMap(game => game.teams.flat().map(player => player.id)));
      const partialPlayerIds = new Set(partialGame.teams.flat().map(player => player.id));
      (manualSettings.priorityPlayerIds || []).forEach(id => {
        if (!partialPlayerIds.has(id)) excludedPlayerIds.add(id);
      });
      const wasCurrent = partialGame.status === 'current';
      const completed = completePartialDailyGame(
        partialGame,
        attendees,
        games,
        sheet,
        excludedPlayerIds,
        recentGameCount,
        requiredPartnerIds
      );
      if (!completed && wasCurrent) {
        partialGame.status = 'waiting';
        partialGame.courtNo = null;
        partialGame.startedAt = '';
        writeDailyGameRecord(sheet, partialGame);
      }
    });

  activeGames = games
    .filter(game => game.status === 'current' || game.status === 'waiting')
    .sort((a, b) => a.gameNo - b.gameNo);
  const readyWaitingGames = activeGames
    .filter(game => game.status === 'waiting' && dailyGamePlayerCount(game) === 4)
    .sort((a, b) => a.gameNo - b.gameNo);
  let availableCourts = getAvailableDailyGameCourts(courtNumbers, activeGames);
  while (availableCourts.length && readyWaitingGames.length) {
    const nextGame = readyWaitingGames.shift();
    nextGame.status = 'current';
    nextGame.courtNo = availableCourts.shift();
    nextGame.startedAt = new Date().toISOString();
    writeDailyGameRecord(sheet, nextGame);
  }
  if (consumeManualGamePriorityIfAssigned(spreadsheet, manualSettings, games)) {
    requiredPartnerIds = manualSettings.partnerIds || [];
  }

  let attendanceEvents = null;
  const newGames = [];
  while (true) {
    activeGames = games
      .filter(game => game.status === 'current' || game.status === 'waiting')
      .sort((a, b) => a.gameNo - b.gameNo);
    const scheduledIds = new Set(activeGames.flatMap(game =>
      game.teams.flat().map(player => player.id)
    ));
    const priorityPlayerIds = manualSettings.priorityPlayerIds || [];
    const priorityHasActiveAssignment = priorityPlayerIds.some(id => activeGames.some(game =>
      (game.status === 'current' || game.status === 'waiting') &&
      game.teams.flat().some(player => player.id === id)
    ));
    const heldPriorityIds = new Set(priorityHasActiveAssignment ? priorityPlayerIds : []);
    let unmatchedPlayers = attendees.filter(player =>
      !scheduledIds.has(player.id) && !heldPriorityIds.has(player.id)
    );
    if (!priorityHasActiveAssignment && priorityPlayerIds.length === 2 &&
        priorityPlayerIds.every(id => unmatchedPlayers.some(player => player.id === id))) {
      const prioritySet = new Set(priorityPlayerIds);
      unmatchedPlayers = unmatchedPlayers.slice().sort((a, b) =>
        Number(prioritySet.has(b.id)) - Number(prioritySet.has(a.id))
      );
    }
    if (!unmatchedPlayers.length) break;

    const now = new Date().toISOString();
    const gameNo = games.reduce((highest, game) => Math.max(highest, game.gameNo), 0) + 1;
    let teams;
    if (unmatchedPlayers.length < 4) {
      const partialPlayers = priorityPlayerIds.length === 2
        ? unmatchedPlayers.filter(player => !priorityPlayerIds.includes(player.id))
        : unmatchedPlayers;
      if (!partialPlayers.length) break;
      teams = createPartialDailyGameTeams(partialPlayers);
    } else {
      if (!attendanceEvents) attendanceEvents = getAttendanceEvents(spreadsheet, date);
      const priorityPlayers = priorityPlayerIds.length === 4 &&
        priorityPlayerIds.every(id => unmatchedPlayers.some(player => player.id === id))
        ? priorityPlayerIds.map(id => unmatchedPlayers.find(player => player.id === id))
        : null;
      if (priorityPlayers) {
        const forcedPairing = chooseDailyGamePairing(
          priorityPlayers,
          games,
          buildDailyGamePairHistory(games),
          requiredPartnerIds
        );
        teams = forcedPairing ? forcedPairing.teams : null;
      } else {
        teams = selectFairDailyGameTeams(
          unmatchedPlayers,
          games,
          attendanceEvents,
          recentGameCount,
          requiredPartnerIds
        );
      }
      if (!teams) {
        const partialPlayers = priorityPlayerIds.length === 2
          ? unmatchedPlayers.filter(player => !priorityPlayerIds.includes(player.id))
          : unmatchedPlayers;
        const partialGames = createPartialDailyGameRecords(date, gameNo, partialPlayers);
        newGames.push(...partialGames);
        games.push(...partialGames);
        break;
      }
    }
    const currentCourtNumbers = getAvailableDailyGameCourts(courtNumbers, activeGames);
    const status = teams.flat().length === 4 && currentCourtNumbers.length
      ? 'current'
      : 'waiting';
    const record = {
      date: date,
      gameNo: gameNo,
      status: status,
      teams: teams,
      courtNo: status === 'current' ? currentCourtNumbers[0] : null,
      createdAt: now,
      startedAt: status === 'current' ? now : '',
      completedAt: '',
      requestIds: []
    };
    games.push(record);
    newGames.push(record);
  }

  if (newGames.length) {
    const firstNewRow = sheet.getLastRow() + 1;
    sheet.getRange(firstNewRow, 1, newGames.length, DAILY_GAMES_HEADERS.length)
      .setValues(newGames.map(toDailyGameRow));
  }
  consumeManualGamePriorityIfAssigned(spreadsheet, manualSettings, games);
  return games.sort((a, b) => a.gameNo - b.gameNo).map(toPublicDailyGame);
}

function consumeManualGamePriorityIfAssigned(spreadsheet, settings, games) {
  const playerIds = settings.priorityPlayerIds || [];
  if (![2, 4].includes(playerIds.length)) return false;
  const requestedAt = parseAttendanceTimestamp(settings.changedAt) || 0;
  const isAssigned = games.some(game => {
    if (!['current', 'completed', 'waiting'].includes(game.status)) return false;
    const createdAt = parseAttendanceTimestamp(game.createdAt) || 0;
    if (game.status !== 'waiting' && createdAt < requestedAt) return false;
    const gameIds = game.teams.flat().map(player => player.id);
    return gameIds.length === 4 && playerIds.every(id => gameIds.includes(id)) &&
      (playerIds.length === 4 || game.teams.some(team =>
        playerIds.every(id => team.some(player => player.id === id))
      ));
  });
  if (!isAssigned) return false;

  settings.priorityPlayerIds = [];
  if (settings.partnerScope !== 'today') {
    settings.partnerIds = [];
    settings.partnerScope = '';
  }
  settings.changedAt = new Date().toISOString();
  saveDailyGameManualSettings(spreadsheet, settings);
  return true;
}

function dailyGamePlayerCount(game) {
  return game.teams.reduce((total, team) => total + team.length, 0);
}

function createPartialDailyGameTeams(players) {
  return [players.slice(0, 2), players.slice(2, 4)];
}

function createPartialDailyGameRecords(date, firstGameNo, players) {
  const playersByGender = new Map();
  players.forEach(player => {
    const gender = getDailyGameGender(player.gender);
    if (!playersByGender.has(gender)) playersByGender.set(gender, []);
    playersByGender.get(gender).push(player);
  });

  const now = new Date().toISOString();
  const partialGames = [];
  playersByGender.forEach(genderPlayers => {
    for (let index = 0; index < genderPlayers.length; index += 4) {
      partialGames.push({
        date: date,
        gameNo: firstGameNo + partialGames.length,
        status: 'waiting',
        teams: createPartialDailyGameTeams(genderPlayers.slice(index, index + 4)),
        courtNo: null,
        createdAt: now,
        startedAt: '',
        completedAt: '',
        requestIds: []
      });
    }
  });
  return partialGames;
}

function getPartialDailyGameGender(players) {
  const genders = [...new Set(players.map(player => getDailyGameGender(player.gender)))];
  return genders.length === 1 ? genders[0] : null;
}

function completePartialDailyGame(
  game,
  attendees,
  games,
  sheet,
  excludedPlayerIds = new Set(),
  courtCount = 1,
  requiredPartnerIds = []
) {
  const pairHistory = buildDailyGamePairHistory(games);
  const currentPlayers = game.teams.flat();
  const currentIds = new Set(currentPlayers.map(player => player.id));
  const missingCount = 4 - currentPlayers.length;
  if (missingCount <= 0) return true;

  const targetGender = getPartialDailyGameGender(currentPlayers);
  const allAvailablePlayers = attendees.filter(player =>
    !currentIds.has(player.id) &&
    (!targetGender || getDailyGameGender(player.gender) === targetGender)
  );
  const rankedPlayers = allAvailablePlayers.map(player => {
    let completedCount = 0;
    let activeCount = 0;
    let lastCompletedAt = 0;
    games.forEach(historyGame => {
      if (!historyGame.teams.flat().some(candidate => candidate.id === player.id)) return;
      if (historyGame.status === 'completed') {
        completedCount++;
        const completedAt = parseAttendanceTimestamp(historyGame.completedAt);
        if (completedAt && completedAt > lastCompletedAt) lastCompletedAt = completedAt;
      } else {
        activeCount++;
      }
    });
    return {
      player: player,
      completedCount: completedCount,
      activeCount: activeCount,
      lastCompletedAt: lastCompletedAt
    };
  });
  const availablePlayers = rankedPlayers.filter(entry =>
    !excludedPlayerIds.has(entry.player.id)
  );
  availablePlayers.sort((a, b) =>
    (a.completedCount + a.activeCount) - (b.completedCount + b.activeCount) ||
    a.lastCompletedAt - b.lastCompletedAt ||
    a.player.name.localeCompare(b.player.name, 'ko')
  );
  const recentGames = games
    .filter(historyGame => historyGame.status === 'completed')
    .sort((a, b) =>
      (parseAttendanceTimestamp(b.completedAt) || 0) -
        (parseAttendanceTimestamp(a.completedAt) || 0) ||
      b.gameNo - a.gameNo
    )
    .slice(0, courtCount);
  const recentPlayerIds = new Set(recentGames.flatMap(historyGame =>
    historyGame.teams.flat().map(player => player.id)
  ));
  const restedPlayers = availablePlayers.filter(entry =>
    !recentPlayerIds.has(entry.player.id)
  );
  const requiredPairCanBeScheduled = requiredPartnerIds.length === 2 &&
    requiredPartnerIds.every(id => currentPlayers.some(player => player.id === id) ||
      availablePlayers.some(entry => entry.player.id === id));
  const requiredPairIsRested = requiredPartnerIds.every(id =>
    currentPlayers.some(player => player.id === id) ||
    restedPlayers.some(entry => entry.player.id === id)
  );
  const bestRested = findBestPartialDailyGamePairing(
    currentPlayers,
    requiredPairCanBeScheduled && !requiredPairIsRested
      ? []
      : getDailyGameCandidatePool(restedPlayers, requiredPartnerIds),
    games,
    recentPlayerIds,
    missingCount,
    pairHistory,
    requiredPartnerIds
  );
  const bestAvailable = findBestPartialDailyGamePairing(
    currentPlayers,
    getDailyGameCandidatePool(availablePlayers, requiredPartnerIds),
    games,
    recentPlayerIds,
    missingCount,
    pairHistory,
    requiredPartnerIds
  );
  const balancedPairings = [bestRested, bestAvailable].filter(pairing =>
    pairing && pairing.teamScoreDifference <= 2
  );
  const best = balancedPairings.length
    ? balancedPairings[0]
    : [bestRested, bestAvailable].filter(Boolean).sort((left, right) =>
      left.teamScoreDifference - right.teamScoreDifference
    )[0];
  if (!best) return false;
  game.teams = best.teams;
  writeDailyGameRecord(sheet, game);
  return true;
}

function findBestPartialDailyGamePairing(
  currentPlayers,
  candidatePool,
  games,
  recentPlayerIds,
  missingCount,
  pairHistory,
  requiredPartnerIds = []
) {
  let best = null;
  const selected = [];
  const waitRankById = new Map(candidatePool.map((entry, index) => [entry.player.id, index]));
  const requiredPairAvailable = requiredPartnerIds.length === 2 && requiredPartnerIds.every(id =>
    currentPlayers.some(player => player.id === id) || candidatePool.some(entry => entry.player.id === id)
  );

  const evaluate = () => {
    const group = currentPlayers.concat(selected.map(entry => entry.player));
    if (requiredPairAvailable && !requiredPartnerIds.every(id => group.some(player => player.id === id))) return;
    const pairing = chooseDailyGamePairing(group, games, pairHistory, requiredPartnerIds);
    if (!pairing) return;
    const counts = selected.map(entry => entry.completedCount + entry.activeCount);
    const score = [
      pairing.teamScoreDifference > 2 ? 1 : 0,
      pairing.teamScoreDifference > 2 ? pairing.teamScoreDifference : 0,
      selected.filter(entry => recentPlayerIds.has(entry.player.id)).length,
      counts.length ? Math.max(...counts) : 0,
      counts.reduce((sum, count) => sum + count, 0),
      selected.reduce((sum, entry) => sum + waitRankById.get(entry.player.id), 0),
      pairing.teamScoreDifference > 1 ? 1 : 0,
      pairing.teamScoreDifference,
      pairing.partnerRepetitions,
      pairing.opponentRepetitions
    ];
    if (!best || compareDailyGameScores(score, best.score) < 0) {
      best = { score: score, teams: pairing.teams };
    }
  };

  const selectCandidates = startIndex => {
    if (selected.length === missingCount) {
      evaluate();
      return;
    }
    const remaining = missingCount - selected.length;
    for (let index = startIndex; index <= candidatePool.length - remaining; index++) {
      selected.push(candidatePool[index]);
      selectCandidates(index + 1);
      selected.pop();
    }
  };

  if (candidatePool.length >= missingCount) selectCandidates(0);
  return best;
}

function getOrCreateDailyGamesSheet(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(DAILY_GAMES_SHEET_NAME);
  if (!sheet) sheet = spreadsheet.insertSheet(DAILY_GAMES_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, DAILY_GAMES_HEADERS.length).setValues([DAILY_GAMES_HEADERS]);
  } else {
    const currentHeaders = sheet.getRange(1, 1, 1, DAILY_GAMES_HEADERS.length).getValues()[0];
    if (currentHeaders.join('|') === DAILY_GAMES_HEADERS.join('|')) {
      return sheet;
    }
    if (
      currentHeaders.slice(0, -1).join('|') === DAILY_GAMES_HEADERS.slice(0, -1).join('|') &&
      !currentHeaders[DAILY_GAMES_HEADERS.length - 1]
    ) {
      sheet.getRange(1, 1, 1, DAILY_GAMES_HEADERS.length).setValues([DAILY_GAMES_HEADERS]);
    } else {
      throw new Error(DAILY_GAMES_SHEET_NAME + ' 시트의 헤더 형식이 올바르지 않습니다.');
    }
  }
  return sheet;
}

function readDailyGameRecords(sheet, date) {
  if (!sheet || sheet.getLastRow() < 2) return [];
  const dateRows = readAttendanceRowsForDate(sheet, date, DAILY_GAMES_HEADERS.length);
  const rows = dateRows.rows;
  return rows.reduce((records, row, index) => {
    if (!row[0] || normalizeAttendanceDate(row[0]) !== date) return records;
    const status = String(row[2] || '');
    if (!['current', 'waiting', 'completed'].includes(status)) return records;
    const gameNo = Number(row[1]);
    if (!Number.isInteger(gameNo) || gameNo < 1) {
      throw new Error(DAILY_GAMES_SHEET_NAME + ' 시트의 게임 번호가 올바르지 않습니다.');
    }
    let teams;
    try {
      teams = JSON.parse(String(row[3] || '[]'));
    } catch (error) {
      throw new Error(DAILY_GAMES_SHEET_NAME + ' 시트의 대진 데이터가 올바른 JSON 형식이 아닙니다.');
    }
    if (!Array.isArray(teams) || teams.length !== 2 ||
        teams.some(team => !Array.isArray(team) || team.length > 2)) {
      throw new Error(DAILY_GAMES_SHEET_NAME + ' 시트의 대진 데이터 형식이 올바르지 않습니다.');
    }
    const players = teams.flat();
    const playerIds = players.map(player => String(player && player.id || ''));
    if (
      playerIds.length < 1 ||
      playerIds.length > 4 ||
      (status === 'completed' && playerIds.length !== 4) ||
      playerIds.some(id => !id) ||
      new Set(playerIds).size !== playerIds.length ||
      players.some(player => !player || !String(player.name || '') ||
        !Number.isFinite(Number(player.skillScore)))
    ) {
      throw new Error(DAILY_GAMES_SHEET_NAME + ' 시트의 선수 정보 형식이 올바르지 않습니다.');
    }
    const courtNo = row[8] === '' || row[8] === null ? null : Number(row[8]);
    if (courtNo !== null && (!Number.isInteger(courtNo) || courtNo < 1 || courtNo > 4)) {
      throw new Error(DAILY_GAMES_SHEET_NAME + ' 시트의 코트 번호가 올바르지 않습니다.');
    }
    const winnerTeam = row[9] === '' || row[9] === null || row[9] === undefined
      ? null
      : Number(row[9]);
    if (winnerTeam !== null && (![0, 1].includes(winnerTeam) || status !== 'completed')) {
      throw new Error(DAILY_GAMES_SHEET_NAME + ' 시트의 승리 팀 정보가 올바르지 않습니다.');
    }
    let requestIds = [];
    const requestIdCell = String(row[7] || '');
    if (requestIdCell) {
      try {
        const parsedRequestIds = JSON.parse(requestIdCell);
        requestIds = Array.isArray(parsedRequestIds) ? parsedRequestIds.map(String) : [requestIdCell];
      } catch (error) {
        requestIds = [requestIdCell];
      }
    }
    records.push({
      rowNumber: dateRows.startRow + index,
      date: date,
      gameNo: gameNo,
      status: status,
      teams: teams,
      courtNo: courtNo,
      createdAt: serializeAttendanceTimestamp(row[4]),
      startedAt: serializeAttendanceTimestamp(row[5]),
      completedAt: serializeAttendanceTimestamp(row[6]),
      requestIds: requestIds,
      winnerTeam: winnerTeam
    });
    return records;
  }, []).sort((a, b) => a.gameNo - b.gameNo);
}

function toDailyGameRow(game) {
  return [
    game.date,
    game.gameNo,
    game.status,
    JSON.stringify(game.teams),
    game.createdAt || '',
    game.startedAt || '',
    game.completedAt || '',
    JSON.stringify(game.requestIds || []),
    game.courtNo || '',
    game.winnerTeam === 0 || game.winnerTeam === 1 ? game.winnerTeam : ''
  ];
}

function writeDailyGameRecord(sheet, game) {
  sheet.getRange(game.rowNumber, 1, 1, DAILY_GAMES_HEADERS.length)
    .setValues([toDailyGameRow(game)]);
}

function toPublicDailyGame(game) {
  return {
    gameNo: game.gameNo,
    status: game.status,
    teams: game.teams,
    courtNo: game.courtNo || null,
    playerCount: dailyGamePlayerCount(game),
    createdAt: game.createdAt,
    startedAt: game.startedAt,
    completedAt: game.completedAt,
    winnerTeam: game.winnerTeam === 0 || game.winnerTeam === 1 ? game.winnerTeam : null
  };
}

function toDailyGamePlayer(member) {
  return {
    id: String(member.id || ''),
    name: String(member.name || ''),
    gender: String(member.gender || ''),
    age: String(member.age || ''),
    grade: String(member.grade || ''),
    isGuest: member.isGuest === true,
    skillScore: getDailyGameSkillScore(member)
  };
}

function getDailyGameSkillScore(member) {
  const grade = String(member.grade || 'C').toUpperCase();
  const gradeScores = { A: 5, B: 4, C: 3, D: 2, E: 1 };
  let score = gradeScores[grade] || 3;
  const ageGroup = Number.parseInt(String(member.age || '40대'), 10) || 40;
  if (ageGroup < 30) {
    if (grade === 'B') score += 1;
    else if (grade !== 'A') score -= 1;
  }
  if (member.gender === '여') score += 1;
  return Math.max(1, Math.min(5, score));
}

function selectFairDailyGameTeams(attendees, games, attendanceEvents, courtCount, requiredPartnerIds = []) {
  const pairHistory = buildDailyGamePairHistory(games);
  const statsById = new Map();
  attendees.forEach(player => {
    const events = attendanceEvents[player.id] || [];
    const checkIns = events.filter(event => event.action === '출석');
    const lastCheckIn = checkIns.length
      ? parseAttendanceTimestamp(checkIns[checkIns.length - 1].changedAt)
      : null;
    statsById.set(player.id, {
      player: player,
      completedCount: 0,
      projectedCount: 0,
      lastPlayedAt: lastCheckIn || 0
    });
  });

  games.forEach(game => {
    const isCompleted = game.status === 'completed';
    const gameTime = parseAttendanceTimestamp(game.completedAt);
    game.teams.flat().forEach(player => {
      const stats = statsById.get(player.id);
      if (!stats) return;
      if (isCompleted) {
        stats.completedCount++;
        if (gameTime && gameTime > stats.lastPlayedAt) stats.lastPlayedAt = gameTime;
      } else {
        stats.projectedCount++;
      }
    });
  });

  const rankedPlayers = [...statsById.values()].sort((a, b) =>
    (a.completedCount + a.projectedCount) - (b.completedCount + b.projectedCount) ||
    a.lastPlayedAt - b.lastPlayedAt ||
    a.player.name.localeCompare(b.player.name, 'ko')
  );
  const recentGames = games
    .filter(game => game.status === 'completed')
    .sort((a, b) =>
      (parseAttendanceTimestamp(b.completedAt) || 0) -
        (parseAttendanceTimestamp(a.completedAt) || 0) ||
      b.gameNo - a.gameNo
    )
    .slice(0, courtCount);
  const recentPlayerIds = new Set(recentGames.flatMap(game =>
    game.teams.flat().map(player => player.id)
  ));
  const restedPlayers = rankedPlayers.filter(entry => !recentPlayerIds.has(entry.player.id));
  const mixedGameIsDue = isMixedDailyGameQuotaDue(games);
  const requiredPairIsAvailable = requiredPartnerIds.length === 2 &&
    requiredPartnerIds.every(id => rankedPlayers.some(entry => entry.player.id === id));
  const requiredPairIsRested = requiredPartnerIds.every(id =>
    restedPlayers.some(entry => entry.player.id === id)
  );
  const restedCandidatePool = requiredPairIsAvailable && !requiredPairIsRested
    ? []
    : getDailyGameCandidatePool(restedPlayers, requiredPartnerIds);
  const candidatePool = getDailyGameCandidatePool(rankedPlayers, requiredPartnerIds);
  let restedMixedGame = null;
  if (mixedGameIsDue) {
    restedMixedGame = findBestDailyGameGroup(
      restedCandidatePool,
      games,
      recentPlayerIds,
      'mixed',
      pairHistory,
      requiredPartnerIds
    );
    if (restedMixedGame && getDailyGameTeamScoreDifference(restedMixedGame.teams) <= 2) {
      return restedMixedGame.teams;
    }
  }

  const restedGenderedGame = findBestDailyGameGroup(
    restedCandidatePool,
    games,
    recentPlayerIds,
    'gendered',
    pairHistory,
    requiredPartnerIds
  );
  if (restedGenderedGame && getDailyGameTeamScoreDifference(restedGenderedGame.teams) <= 2) {
    return restedGenderedGame.teams;
  }
  let mixedGame = null;
  if (mixedGameIsDue) {
    mixedGame = findBestDailyGameGroup(
      candidatePool,
      games,
      recentPlayerIds,
      'mixed',
      pairHistory,
      requiredPartnerIds
    );
    if (mixedGame && getDailyGameTeamScoreDifference(mixedGame.teams) <= 2) {
      return mixedGame.teams;
    }
  }
  const genderedGame = findBestDailyGameGroup(
    candidatePool,
    games,
    recentPlayerIds,
    'gendered',
    pairHistory,
    requiredPartnerIds
  );
  if (genderedGame && getDailyGameTeamScoreDifference(genderedGame.teams) <= 2) {
    return genderedGame.teams;
  }

  const fallbackGames = [restedMixedGame, restedGenderedGame, mixedGame, genderedGame]
    .filter(Boolean)
    .sort((left, right) =>
      getDailyGameTeamScoreDifference(left.teams) - getDailyGameTeamScoreDifference(right.teams)
    );
  return fallbackGames.length ? fallbackGames[0].teams : null;
}

function getDailyGameTeamScoreDifference(teams) {
  if (!Array.isArray(teams) || teams.length !== 2) return Number.POSITIVE_INFINITY;
  const teamScores = teams.map(team => team.reduce((sum, player) => sum + player.skillScore, 0));
  return Math.abs(teamScores[0] - teamScores[1]);
}

function isMixedDailyGameQuotaDue(games) {
  const completeGames = games.filter(game => dailyGamePlayerCount(game) === 4);
  const mixedGames = completeGames.filter(game =>
    getDailyGameTeamComposition(game.teams[0]) === 'female+male'
  ).length;
  return (mixedGames + 1) / (completeGames.length + 1) <= 0.4;
}

function getDailyGameCandidatePool(rankedPlayers, requiredPartnerIds = []) {
  const rankById = new Map(rankedPlayers.map((entry, index) => [entry.player.id, index]));
  const selected = new Map();
  const addEntries = entries => entries.forEach(entry => selected.set(entry.player.id, entry));
  addEntries(rankedPlayers.slice(0, 10));
  ['male', 'female', 'unknown'].forEach(gender => {
    addEntries(rankedPlayers
      .filter(entry => getDailyGameGender(entry.player.gender) === gender)
      .slice(0, 4));
  });
  addEntries(rankedPlayers.filter(entry => requiredPartnerIds.includes(entry.player.id)));
  return [...selected.values()].sort((a, b) =>
    rankById.get(a.player.id) - rankById.get(b.player.id)
  );
}

function findBestDailyGameGroup(candidatePool, games, recentPlayerIds, requiredKind, pairHistory, requiredPartnerIds = []) {
  let best = null;
  const waitRankById = new Map(candidatePool.map((entry, index) => [entry.player.id, index]));
  const requiredPairAvailable = requiredPartnerIds.length === 2 &&
    requiredPartnerIds.every(id => waitRankById.has(id));
  for (let a = 0; a < candidatePool.length - 3; a++) {
    for (let b = a + 1; b < candidatePool.length - 2; b++) {
      for (let c = b + 1; c < candidatePool.length - 1; c++) {
        for (let d = c + 1; d < candidatePool.length; d++) {
          const group = [candidatePool[a], candidatePool[b], candidatePool[c], candidatePool[d]];
          if (requiredPairAvailable && !requiredPartnerIds.every(id =>
            group.some(entry => entry.player.id === id)
          )) continue;
          const pairing = chooseDailyGamePairing(
            group.map(entry => entry.player),
            games,
            pairHistory,
            requiredPartnerIds
          );
          if (!pairing) continue;
          if (getDailyGamePairingKind(pairing) !== requiredKind) continue;
          const counts = group.map(entry => entry.completedCount + entry.projectedCount);
          const score = [
            pairing.teamScoreDifference > 2 ? 1 : 0,
            pairing.teamScoreDifference > 2 ? pairing.teamScoreDifference : 0,
            group.filter(entry => recentPlayerIds.has(entry.player.id)).length,
            Math.max(...counts),
            counts.reduce((sum, count) => sum + count, 0),
            group.reduce((sum, entry) => sum + waitRankById.get(entry.player.id), 0),
            pairing.teamScoreDifference > 1 ? 1 : 0,
            pairing.teamScoreDifference,
            pairing.partnerRepetitions,
            pairing.opponentRepetitions
          ];
          if (!best || compareDailyGameScores(score, best.score) < 0) {
            best = { score: score, teams: pairing.teams };
          }
        }
      }
    }
  }
  return best;
}

function buildDailyGamePairHistory(games) {
  const partnerCounts = new Map();
  const opponentCounts = new Map();
  games.forEach(game => {
    if (dailyGamePlayerCount(game) !== 4) return;
    const teams = game.teams;
    teams.forEach(team => {
      const key = dailyGamePairKey(team[0], team[1]);
      partnerCounts.set(key, (partnerCounts.get(key) || 0) + 1);
    });
    teams[0].forEach(first => teams[1].forEach(second => {
      const key = dailyGamePairKey(first, second);
      opponentCounts.set(key, (opponentCounts.get(key) || 0) + 1);
    }));
  });
  return { partnerCounts: partnerCounts, opponentCounts: opponentCounts };
}

function chooseDailyGamePairing(players, games, pairHistory, requiredPartnerIds = []) {
  const history = pairHistory || buildDailyGamePairHistory(games);
  const [a, b, c, d] = players;
  const options = [
    [[a, b], [c, d]],
    [[a, c], [b, d]],
    [[a, d], [b, c]]
  ].map(teams => {
    const teamScores = teams.map(team =>
      team.reduce((sum, player) => sum + player.skillScore, 0)
    );
    let partnerRepetitions = 0;
    let opponentRepetitions = 0;
    const partnerPairs = teams.map(team => dailyGamePairKey(team[0], team[1]));
    const opponentPairs = [];
    teams[0].forEach(first => teams[1].forEach(second => {
      opponentPairs.push(dailyGamePairKey(first, second));
    }));

    partnerPairs.forEach(pair => { partnerRepetitions += history.partnerCounts.get(pair) || 0; });
    opponentPairs.forEach(pair => { opponentRepetitions += history.opponentCounts.get(pair) || 0; });

    return {
      teams: teams,
      teamScoreDifference: Math.abs(teamScores[0] - teamScores[1]),
      partnerRepetitions: partnerRepetitions,
      opponentRepetitions: opponentRepetitions
    };
  });
  const partnerPairIsPresent = requiredPartnerIds.length === 2 &&
    requiredPartnerIds.every(id => players.some(player => player.id === id));
  const partnerOptions = partnerPairIsPresent
    ? options.filter(option => option.teams.some(team =>
      team.some(player => player.id === requiredPartnerIds[0]) &&
      team.some(player => player.id === requiredPartnerIds[1])
    ))
    : options;
  const sameCompositionOptions = partnerOptions.filter(option =>
    getDailyGameTeamComposition(option.teams[0]) ===
    getDailyGameTeamComposition(option.teams[1])
  );
  if (!sameCompositionOptions.length) return null;
  const balancedOptions = sameCompositionOptions
    .filter(option => option.teamScoreDifference <= 2);
  const eligibleOptions = balancedOptions.length ? balancedOptions : sameCompositionOptions;
  eligibleOptions.sort((left, right) => {
    if (!balancedOptions.length && left.teamScoreDifference !== right.teamScoreDifference) {
      return left.teamScoreDifference - right.teamScoreDifference;
    }
    return left.partnerRepetitions - right.partnerRepetitions ||
      left.opponentRepetitions - right.opponentRepetitions ||
      left.teamScoreDifference - right.teamScoreDifference;
  });
  return eligibleOptions[0];
}

function getDailyGameTeamComposition(team) {
  return team.map(player => getDailyGameGender(player.gender)).sort().join('+');
}

function getDailyGamePairingKind(pairing) {
  return getDailyGameTeamComposition(pairing.teams[0]) === 'female+male'
    ? 'mixed'
    : 'gendered';
}

function getDailyGameGender(value) {
  const gender = String(value || '').trim().toLowerCase();
  if (['남', '남자', '남성', 'm', 'male'].includes(gender)) return 'male';
  if (['여', '여자', '여성', 'f', 'female'].includes(gender)) return 'female';
  return 'unknown';
}

function dailyGamePairKey(first, second) {
  return [String(first.id), String(second.id)].sort().join('|');
}

function compareDailyGameScores(left, right) {
  for (let index = 0; index < left.length; index++) {
    if (left[index] !== right[index]) return left[index] - right[index];
  }
  return 0;
}

function advanceDailyGame(request) {
  try {
    const date = normalizeAttendanceDate(request.date);
    if (date !== getSeoulDateString()) throw new Error('오늘 날짜의 대진만 진행할 수 있습니다.');
    const requestId = String(request.requestId || '').trim();
    if (!requestId || requestId.length > 160) throw new Error('게임 변경 요청 정보가 올바르지 않습니다.');

    const spreadsheet = getAttendanceSpreadsheet();
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const sheet = getOrCreateDailyGamesSheet(spreadsheet);
      const games = readDailyGameRecords(sheet, date);
      if (games.some(game => game.requestIds.includes(requestId))) {
        return attendanceJsonResponse({ ok: true, games: games.map(toPublicDailyGame), unchanged: true });
      }
      const expectedGameNo = Number(request.expectedCurrentGameNo);
      const currentGame = games.find(game =>
        game.status === 'current' && game.gameNo === expectedGameNo
      );
      if (!currentGame) throw new Error('해당 코트의 진행 중인 게임이 없습니다. 새로고침 후 다시 시도해주세요.');
      if (dailyGamePlayerCount(currentGame) !== 4) {
        throw new Error('게임에 출석자가 4명 모여야 다음으로 진행할 수 있습니다.');
      }
      const winnerTeam = Number(request.winnerTeam);
      if (![0, 1].includes(winnerTeam)) throw new Error('승리한 팀을 선택해주세요.');

      const now = new Date().toISOString();
      currentGame.status = 'completed';
      currentGame.completedAt = now;
      currentGame.winnerTeam = winnerTeam;
      currentGame.requestIds.push(requestId);
      writeDailyGameRecord(sheet, currentGame);

      const updatedGames = ensureDailyGameQueueLocked(spreadsheet, date);
      SpreadsheetApp.flush();
      return attendanceJsonResponse({ ok: true, games: updatedGames });
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return attendanceJsonResponse({
      ok: false,
      message: error && error.message ? error.message : String(error)
    });
  }
}

function challengeWaitingDailyGame(request) {
  try {
    const date = normalizeAttendanceDate(request.date);
    if (date !== getSeoulDateString()) throw new Error('오늘 날짜의 대기 게임만 도전 편성할 수 있습니다.');
    const requestId = String(request.requestId || '').trim();
    if (!requestId || requestId.length > 160) throw new Error('게임 변경 요청 정보가 올바르지 않습니다.');
    const expectedGameNo = Number(request.expectedGameNo);
    if (!Number.isInteger(expectedGameNo) || expectedGameNo < 1) {
      throw new Error('대기 게임 정보가 올바르지 않습니다.');
    }
    const expectedPlayerIds = normalizeManualDailyGameIds(request.expectedPlayerIds, 4, '선수');

    const spreadsheet = getAttendanceSpreadsheet();
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const sheet = getOrCreateDailyGamesSheet(spreadsheet);
      const games = readDailyGameRecords(sheet, date);
      if (games.some(game => game.requestIds.includes(requestId))) {
        return attendanceJsonResponse({ ok: true, games: games.map(toPublicDailyGame), unchanged: true });
      }
      const game = games.find(item => item.gameNo === expectedGameNo);
      if (!game || game.status !== 'waiting') {
        throw new Error('해당 대기 게임이 없습니다. 새로고침 후 다시 시도해주세요.');
      }
      if (dailyGamePlayerCount(game) !== 4) {
        throw new Error('선수 네 명이 모두 배정된 대기 게임만 도전할 수 있습니다.');
      }
      const players = game.teams.flat();
      const playerIds = players.map(player => player.id);
      if (expectedPlayerIds.some(id => !playerIds.includes(id)) ||
          playerIds.some(id => !expectedPlayerIds.includes(id))) {
        throw new Error('대기 게임 선수가 변경되었습니다. 새로고침 후 다시 시도해주세요.');
      }

      const rankedPlayers = players.slice().sort((a, b) =>
        Number(b.skillScore) - Number(a.skillScore) ||
        String(a.name || '').localeCompare(String(b.name || ''), 'ko')
      );
      const topPlayerIds = new Set(rankedPlayers.slice(0, 2).map(player => player.id));
      game.teams = [
        rankedPlayers.slice(0, 2),
        rankedPlayers.slice(2)
      ];
      game.requestIds.push(requestId);
      writeDailyGameRecord(sheet, game);
      SpreadsheetApp.flush();
      return attendanceJsonResponse({
        ok: true,
        games: games.map(toPublicDailyGame),
        challengedGameNo: game.gameNo,
        challengedPlayerIds: [...topPlayerIds]
      });
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return attendanceJsonResponse({
      ok: false,
      message: error && error.message ? error.message : String(error)
    });
  }
}

function undoDailyGameAdvance(request) {
  try {
    const date = normalizeAttendanceDate(request.date);
    if (date !== getSeoulDateString()) throw new Error('오늘 날짜의 게임 진행만 되돌릴 수 있습니다.');
    const requestId = String(request.requestId || '').trim();
    if (!requestId || requestId.length > 160) throw new Error('게임 변경 요청 정보가 올바르지 않습니다.');

    const spreadsheet = getAttendanceSpreadsheet();
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const sheet = getOrCreateDailyGamesSheet(spreadsheet);
      const games = readDailyGameRecords(sheet, date);
      if (games.some(game => game.requestIds.includes(requestId))) {
        return attendanceJsonResponse({ ok: true, games: games.map(toPublicDailyGame), unchanged: true });
      }
      const previousGame = games
        .filter(game => game.status === 'completed')
        .sort((a, b) =>
          (parseAttendanceTimestamp(b.completedAt) || 0) -
            (parseAttendanceTimestamp(a.completedAt) || 0) ||
          b.gameNo - a.gameNo
        )[0];
      if (!previousGame) throw new Error('되돌릴 완료 게임이 없습니다.');
      if (Number(request.expectedCompletedGameNo) !== previousGame.gameNo) {
        throw new Error('다른 기기에서 완료 게임이 변경되었습니다. 새로고침 후 다시 시도해주세요.');
      }

      const checkedInIds = new Set(getCheckedInMemberIds(spreadsheet, date));
      if (previousGame.teams.some(team => team.some(player => !checkedInIds.has(player.id)))) {
        throw new Error('이전 게임의 출전자가 모두 출석 중일 때만 되돌릴 수 있습니다.');
      }

      const previousPlayerIds = new Set(previousGame.teams.flat().map(player => player.id));
      games
        .filter(game => game !== previousGame && game.status === 'current')
        .filter(game => game.teams.flat().some(player => previousPlayerIds.has(player.id)))
        .forEach(game => {
          game.status = 'waiting';
          game.courtNo = null;
          game.startedAt = '';
          writeDailyGameRecord(sheet, game);
        });
      const courts = getDailyGameCourts(spreadsheet, date);
      const availableCourts = getAvailableDailyGameCourts(courts, games);
      const reopenCourtNo = availableCourts.includes(previousGame.courtNo)
        ? previousGame.courtNo
        : availableCourts[0];
      const canReopenOnCourt = Boolean(reopenCourtNo);
      previousGame.status = canReopenOnCourt ? 'current' : 'waiting';
      previousGame.courtNo = reopenCourtNo || null;
      previousGame.startedAt = canReopenOnCourt ? new Date().toISOString() : '';
      previousGame.completedAt = '';
      previousGame.winnerTeam = null;
      previousGame.requestIds.push(requestId);
      writeDailyGameRecord(sheet, previousGame);

      const updatedGames = ensureDailyGameQueueLocked(
        spreadsheet,
        date,
        null,
        null,
        true,
        courts,
        canReopenOnCourt ? null : previousGame.gameNo
      );
      SpreadsheetApp.flush();
      return attendanceJsonResponse({ ok: true, games: updatedGames });
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return attendanceJsonResponse({
      ok: false,
      message: error && error.message ? error.message : String(error)
    });
  }
}

function deleteDailyMatchupRecords(request) {
  try {
    const date = normalizeAttendanceDate(request.date);
    const memberId = String(request.memberId || '').trim();
    const spreadsheet = getAttendanceSpreadsheet();
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const sheet = spreadsheet.getSheetByName(DAILY_GAMES_SHEET_NAME);
      if (!sheet || sheet.getLastRow() < 2) {
        return attendanceJsonResponse({ ok: true, date: date, memberId: memberId, deletedGames: 0 });
      }
      const gamesToDelete = readDailyGameRecords(sheet, date).filter(game =>
        game.status === 'completed' && (!memberId || game.teams.some(team =>
          team.some(player => String(player.id) === memberId)
        ))
      );
      gamesToDelete
        .map(game => game.rowNumber)
        .sort((a, b) => b - a)
        .forEach(rowNumber => sheet.deleteRow(rowNumber));
      SpreadsheetApp.flush();
      return attendanceJsonResponse({
        ok: true,
        date: date,
        memberId: memberId,
        deletedGames: gamesToDelete.length
      });
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return attendanceJsonResponse({
      ok: false,
      message: error && error.message ? error.message : String(error)
    });
  }
}

function getOrCreateAttendanceGuestSheet(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(DAILY_ATTENDANCE_GUEST_SHEET_NAME);
  if (!sheet) sheet = spreadsheet.insertSheet(DAILY_ATTENDANCE_GUEST_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, DAILY_ATTENDANCE_GUEST_HEADERS.length).setValues([DAILY_ATTENDANCE_GUEST_HEADERS]);
  } else {
    const currentHeaders = sheet.getRange(1, 1, 1, DAILY_ATTENDANCE_GUEST_HEADERS.length).getValues()[0];
    if (currentHeaders.join('|') !== DAILY_ATTENDANCE_GUEST_HEADERS.join('|')) {
      throw new Error(DAILY_ATTENDANCE_GUEST_SHEET_NAME + ' 시트의 헤더 형식이 올바르지 않습니다.');
    }
  }
  return sheet;
}

function readAttendancePayload(sheet) {
  const metadata = sheet.getRange('B1:C1').getValues()[0];
  let raw;
  if (metadata[0] === 'chunked-v1') {
    const count = Number(metadata[1]);
    if (!Number.isInteger(count) || count < 1) {
      throw new Error(sheet.getName() + ' 데이터 분할 정보가 올바르지 않습니다.');
    }
    raw = sheet.getRange(4, 1, count, 1).getValues()
      .map(row => String(row[0] || ''))
      .join('');
  } else {
    raw = String(sheet.getRange('A1').getValue() || '');
  }
  if (!raw) return null;

  const payload = JSON.parse(raw);
  if (!payload || typeof payload !== 'object' || Array.isArray(payload)) {
    throw new Error(sheet.getName() + ' 회원 데이터 형식이 올바르지 않습니다.');
  }
  return payload;
}

function toPublicAttendanceMembers(members) {
  const result = [];
  const seenIds = new Set();
  members.forEach(member => {
    if (!member || typeof member !== 'object') return;
    const name = String(member.name || '').trim();
    const membershipStatus = normalizeAttendanceMembershipStatus(member.membershipStatus);
    if (!name || !['정회원', '준회원'].includes(membershipStatus)) return;

    const id = String(member.id || createAttendanceMemberId(member));
    if (seenIds.has(id)) return;
    seenIds.add(id);
    result.push({
      id: id,
      name: name,
      gender: String(member.gender || ''),
      age: getAttendanceAgeGroup(member),
      grade: String(member.grade || '')
    });
  });
  return result.sort((a, b) => a.name.localeCompare(b.name, 'ko'));
}

function readAttendanceMembersFromDirectory(sheet) {
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0].map(value => String(value || '').trim());
  const nameIndex = headers.indexOf('이름');
  if (nameIndex < 0) throw new Error('회원명단 시트에 이름 열이 없습니다.');

  const members = values.slice(1).map((row, index) => {
    const member = {
      name: String(row[nameIndex] || '').trim(),
      gender: readAttendanceCell(row, headers, '성별'),
      grade: readAttendanceCell(row, headers, '급수'),
      membershipStatus: readAttendanceCell(row, headers, '가입현황'),
      birthDate: readAttendanceCell(row, headers, '생년월일'),
      birthYear: readAttendanceCell(row, headers, '출생연도'),
      rowNumber: index + 2
    };
    member.id = createAttendanceMemberId(member);
    return member;
  });
  return toPublicAttendanceMembers(members);
}

function readAttendanceCell(row, headers, header) {
  const index = headers.indexOf(header);
  return index < 0 ? '' : row[index];
}

function createAttendanceMemberId(member) {
  const identity = [
    String(member.name || '').trim().toLowerCase(),
    String(member.gender || '').trim(),
    String(member.birthDate || member.birthYear || '').trim(),
    String(member.phone || '').replace(/\D/g, '')
  ].join('|');
  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    identity,
    Utilities.Charset.UTF_8
  );
  return 'member_' + Utilities.base64EncodeWebSafe(digest).replace(/=+$/, '');
}

function normalizeAttendanceMembershipStatus(value) {
  const status = String(value || '').trim();
  return status || '정회원';
}

function getAttendanceAgeGroup(member) {
  const birthYear = normalizeAttendanceBirthYear(member.birthYear) ||
    normalizeAttendanceBirthYear(member.birthDate);
  if (birthYear) {
    const age = new Date().getFullYear() - birthYear;
    return age < 20 ? '10대' : Math.floor(age / 10) * 10 + '대';
  }

  const age = String(member.age || '').trim();
  if (/^\d{1,3}대$/.test(age)) return age;
  const exactAge = Number.parseInt(age, 10);
  if (Number.isFinite(exactAge) && exactAge > 0) {
    return exactAge < 20 ? '10대' : Math.floor(exactAge / 10) * 10 + '대';
  }
  return '40대';
}

function normalizeAttendanceBirthYear(value) {
  if (value instanceof Date) {
    return Number(Utilities.formatDate(value, 'Asia/Seoul', 'yyyy'));
  }
  const digits = String(value || '').replace(/\D/g, '');
  let year = 0;
  if (digits.length >= 4) {
    year = Number(digits.slice(0, 4));
  } else if (digits.length === 2) {
    const twoDigitYear = Number(digits);
    const currentTwoDigitYear = new Date().getFullYear() % 100;
    year = twoDigitYear <= currentTwoDigitYear ? 2000 + twoDigitYear : 1900 + twoDigitYear;
  }
  return year >= 1920 && year <= new Date().getFullYear() ? year : 0;
}

function getOrCreateAttendanceSheet(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(DAILY_ATTENDANCE_SHEET_NAME);
  if (!sheet) sheet = spreadsheet.insertSheet(DAILY_ATTENDANCE_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, DAILY_ATTENDANCE_HEADERS.length).setValues([DAILY_ATTENDANCE_HEADERS]);
  } else {
    const currentHeaders = sheet.getRange(1, 1, 1, DAILY_ATTENDANCE_HEADERS.length).getValues()[0];
    if (currentHeaders.join('|') !== DAILY_ATTENDANCE_HEADERS.join('|')) {
      throw new Error(DAILY_ATTENDANCE_SHEET_NAME + ' 시트의 헤더 형식이 올바르지 않습니다.');
    }
  }
  return sheet;
}

function getCheckedInMemberIds(spreadsheet, date) {
  const sheet = spreadsheet.getSheetByName(DAILY_ATTENDANCE_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const rows = readAttendanceRowsForDate(sheet, date, DAILY_ATTENDANCE_HEADERS.length).rows;
  const states = new Map();
  rows.forEach(row => {
    if (normalizeAttendanceDate(row[0]) !== date) return;
    const memberId = String(row[1] || '');
    if (memberId) states.set(memberId, row[3] === true || String(row[3]).toLowerCase() === 'true');
  });
  return [...states.entries()].filter(([, checkedIn]) => checkedIn).map(([memberId]) => memberId);
}

/**
 * Reads only rows whose date is requested. New attendance data is stored as ISO date
 * text, so TextFinder can locate today's rows without transferring the full history.
 * For a date with no current-day matches, an empty result is correct because writes
 * are restricted to today. Older dates fall back to a full read for legacy sheets.
 */
function readAttendanceRowsForDate(sheet, date, columnCount) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { startRow: 2, rows: [] };

  const matches = sheet.getRange(2, 1, lastRow - 1, 1)
    .createTextFinder(date)
    .matchCase(true)
    .matchEntireCell(true)
    .findAll();

  if (matches.length) {
    let firstRow = lastRow;
    let finalRow = 2;
    matches.forEach(cell => {
      const rowNumber = cell.getRow();
      firstRow = Math.min(firstRow, rowNumber);
      finalRow = Math.max(finalRow, rowNumber);
    });
    return {
      startRow: firstRow,
      rows: sheet.getRange(firstRow, 1, finalRow - firstRow + 1, columnCount).getValues()
    };
  }

  if (date === getSeoulDateString()) return { startRow: 2, rows: [] };
  return {
    startRow: 2,
    rows: sheet.getRange(2, 1, lastRow - 1, columnCount).getValues()
  };
}

function readAttendanceRowsForMonth(sheet, month, columnCount) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { startRow: 2, rows: [] };
  const matches = sheet.getRange(2, 1, lastRow - 1, 1)
    .createTextFinder('^' + month + '-\\d{2}$')
    .matchCase(true)
    .useRegularExpression(true)
    .findAll();
  if (!matches.length) {
    return {
      startRow: 2,
      rows: sheet.getRange(2, 1, lastRow - 1, columnCount).getValues()
    };
  }
  let firstRow = lastRow;
  let finalRow = 2;
  matches.forEach(cell => {
    const rowNumber = cell.getRow();
    firstRow = Math.min(firstRow, rowNumber);
    finalRow = Math.max(finalRow, rowNumber);
  });
  return {
    startRow: firstRow,
    rows: sheet.getRange(firstRow, 1, finalRow - firstRow + 1, columnCount).getValues()
  };
}

function getAttendanceEvents(spreadsheet, date) {
  const sheet = spreadsheet.getSheetByName(DAILY_ATTENDANCE_EVENT_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return {};

  const rows = readAttendanceRowsForDate(sheet, date, DAILY_ATTENDANCE_EVENT_HEADERS.length).rows;
  return rows.reduce((eventsByMember, row) => {
    if (!row[0] || normalizeAttendanceDate(row[0]) !== date) return eventsByMember;
    const memberId = String(row[1] || '');
    const action = String(row[3] || '');
    if (!memberId || (action !== '출석' && action !== '해제')) return eventsByMember;
    const changedAt = row[4] instanceof Date ? row[4].toISOString() : String(row[4] || '');
    if (!eventsByMember[memberId]) eventsByMember[memberId] = [];
    eventsByMember[memberId].push({ action: action, changedAt: changedAt });
    return eventsByMember;
  }, {});
}

function getMonthlyAttendance(spreadsheet, month, currentMembers) {
  const membersById = new Map(currentMembers.map(member => [member.id, member]));
  const attendanceByMember = {};
  const guestSheet = spreadsheet.getSheetByName(DAILY_ATTENDANCE_GUEST_SHEET_NAME);
  if (guestSheet && guestSheet.getLastRow() > 1) {
    const guestRows = readAttendanceRowsForMonth(
      guestSheet,
      month,
      DAILY_ATTENDANCE_GUEST_HEADERS.length
    ).rows;
    guestRows.forEach(row => {
      if (!row[0] || !normalizeAttendanceDate(row[0]).startsWith(month)) return;
      const id = String(row[1] || '');
      if (!id) return;
      membersById.set(id, {
        id: id,
        name: String(row[2] || id),
        gender: String(row[3] || ''),
        age: String(row[4] || ''),
        grade: String(row[5] || ''),
        isGuest: true
      });
    });
  }

  const ensureDailyRecord = (memberId, date, name) => {
    if (!membersById.has(memberId)) {
      membersById.set(memberId, { id: memberId, name: name || memberId, gender: '', grade: '' });
    }
    if (!attendanceByMember[memberId]) attendanceByMember[memberId] = {};
    if (!attendanceByMember[memberId][date]) {
      attendanceByMember[memberId][date] = {
        attended: false,
        checkInTimes: [],
        releaseTimes: []
      };
    }
    return attendanceByMember[memberId][date];
  };

  const attendanceSheet = spreadsheet.getSheetByName(DAILY_ATTENDANCE_SHEET_NAME);
  if (attendanceSheet && attendanceSheet.getLastRow() > 1) {
    const rows = readAttendanceRowsForMonth(
      attendanceSheet,
      month,
      DAILY_ATTENDANCE_HEADERS.length
    ).rows;
    rows.forEach(row => {
      if (!row[0]) return;
      const date = normalizeAttendanceDate(row[0]);
      if (!date.startsWith(month)) return;
      const memberId = String(row[1] || '');
      if (!memberId) return;
      const record = ensureDailyRecord(memberId, date, String(row[2] || ''));
      if (row[3] === true || String(row[3]).toLowerCase() === 'true') record.attended = true;
    });
  }

  const eventSheet = spreadsheet.getSheetByName(DAILY_ATTENDANCE_EVENT_SHEET_NAME);
  if (eventSheet && eventSheet.getLastRow() > 1) {
    const rows = readAttendanceRowsForMonth(
      eventSheet,
      month,
      DAILY_ATTENDANCE_EVENT_HEADERS.length
    ).rows;
    rows.forEach(row => {
      if (!row[0]) return;
      const date = normalizeAttendanceDate(row[0]);
      if (!date.startsWith(month)) return;
      const memberId = String(row[1] || '');
      const action = String(row[3] || '');
      if (!memberId || (action !== '출석' && action !== '해제')) return;
      const record = ensureDailyRecord(memberId, date, String(row[2] || ''));
      if (action === '출석') {
        record.attended = true;
        record.checkInTimes.push(serializeAttendanceTimestamp(row[4]));
      } else {
        record.releaseTimes.push(serializeAttendanceTimestamp(row[4]));
      }
    });
  }

  return {
    members: [...membersById.values()].sort((a, b) => a.name.localeCompare(b.name, 'ko')),
    attendanceByMember: attendanceByMember
  };
}

function normalizeAttendanceMonth(value) {
  const text = String(value || '').trim();
  const match = text.match(/^(\d{4})-(\d{2})$/);
  if (!match || Number(match[2]) < 1 || Number(match[2]) > 12) {
    throw new Error('월 형식은 YYYY-MM이어야 합니다.');
  }
  return text;
}

function getLatestAttendanceEvent(sheet, date, memberId) {
  if (sheet.getLastRow() < 2) return null;
  const dateRows = readAttendanceRowsForDate(sheet, date, DAILY_ATTENDANCE_EVENT_HEADERS.length);
  const rows = dateRows.rows;
  for (let index = rows.length - 1; index >= 0; index--) {
    const row = rows[index];
    if (
      row[0] &&
      normalizeAttendanceDate(row[0]) === date &&
      String(row[1] || '') === memberId
    ) {
      return {
        rowNumber: dateRows.startRow + index,
        action: String(row[3] || ''),
        changedAt: row[4]
      };
    }
  }
  return null;
}

function parseAttendanceTimestamp(value) {
  if (value instanceof Date) return value.getTime();
  const parsed = Date.parse(String(value || ''));
  return Number.isFinite(parsed) ? parsed : null;
}

function serializeAttendanceTimestamp(value) {
  if (value instanceof Date) return value.toISOString();
  const text = String(value || '');
  const parsed = Date.parse(text);
  return Number.isFinite(parsed) ? new Date(parsed).toISOString() : text;
}

function getOrCreateAttendanceEventSheet(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(DAILY_ATTENDANCE_EVENT_SHEET_NAME);
  if (!sheet) sheet = spreadsheet.insertSheet(DAILY_ATTENDANCE_EVENT_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, DAILY_ATTENDANCE_EVENT_HEADERS.length).setValues([DAILY_ATTENDANCE_EVENT_HEADERS]);
  } else {
    const currentHeaders = sheet.getRange(1, 1, 1, DAILY_ATTENDANCE_EVENT_HEADERS.length).getValues()[0];
    if (currentHeaders.join('|') !== DAILY_ATTENDANCE_EVENT_HEADERS.join('|')) {
      throw new Error(DAILY_ATTENDANCE_EVENT_SHEET_NAME + ' 시트의 헤더 형식이 올바르지 않습니다.');
    }
  }
  return sheet;
}

function getSeoulDateString() {
  return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
}

function normalizeAttendanceDate(value) {
  const text = value instanceof Date
    ? Utilities.formatDate(value, 'Asia/Seoul', 'yyyy-MM-dd')
    : String(value || '').trim();
  const match = text.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) throw new Error('날짜 형식은 YYYY-MM-DD여야 합니다.');

  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const date = new Date(Date.UTC(year, month - 1, day));
  if (
    date.getUTCFullYear() !== year ||
    date.getUTCMonth() + 1 !== month ||
    date.getUTCDate() !== day
  ) {
    throw new Error('유효하지 않은 날짜입니다.');
  }
  return text;
}

function authenticateDailyAttendance(password) {
  const configuredPassword = PropertiesService.getScriptProperties()
    .getProperty(DAILY_ATTENDANCE_PASSWORD_PROPERTY);
  if (!configuredPassword || configuredPassword.length < 16) {
    return attendanceJsonResponse({
      ok: false,
      code: 'AUTH_NOT_CONFIGURED',
      message: '관리자가 Apps Script 스크립트 속성에 16자 이상의 접근 비밀번호를 설정해야 합니다.'
    });
  }
  if (String(password || '') !== configuredPassword) {
    return attendanceJsonResponse({ ok: false, code: 'AUTH_FAILED', message: '비밀번호가 올바르지 않습니다.' });
  }

  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  CacheService.getScriptCache().put(
    'daily-attendance-auth-' + token,
    'valid',
    DAILY_ATTENDANCE_AUTH_TOKEN_TTL_SECONDS
  );
  return attendanceJsonResponse({
    ok: true,
    token: token,
    expiresAt: Date.now() + DAILY_ATTENDANCE_AUTH_TOKEN_TTL_SECONDS * 1000
  });
}

function isValidDailyAttendanceToken(token) {
  if (!token || typeof token !== 'string') return false;
  return CacheService.getScriptCache().get('daily-attendance-auth-' + token) === 'valid';
}

function attendanceAuthRequiredResponse() {
  return attendanceJsonResponse({
    ok: false,
    code: 'AUTH_REQUIRED',
    message: '처음 갱신하기 전에 접근 비밀번호를 입력해주세요.'
  });
}

function attendanceJsonResponse(value) {
  return ContentService.createTextOutput(JSON.stringify(value))
    .setMimeType(ContentService.MimeType.JSON);
}
