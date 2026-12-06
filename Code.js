const SHEET_ID = SpreadsheetApp.getActiveSpreadsheet().getId();
const INTAKE_SHEET = 'Beérkező';
const DASHBOARD_SHEET = 'Foglalások';
const BOARDS = ['1-es tábla', '2-es tábla', '3-as tábla'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('London Stone Pub & Kitchen — Ingyenes Darts Foglalás')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

/**
 * Returns valid Tue/Wed/Thu dates in Dec 2026 (from today up to Dec 31, 2026)
 * plus current live bookings from the 'Foglalások' tab.
 */
function getBookingState() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const dash = ss.getSheetByName(DASHBOARD_SHEET);
  const data = dash.getRange('B9:H58').getValues();

  // Map of "date|time" -> array of booked boards / flexible bookings
  const bookedMap = {};

  data.forEach(row => {
    const rawDate = String(row[0] || '').trim();
    const rawTime = String(row[1] || '').trim();
    const guestName = String(row[2] || '').trim();
    const board = String(row[5] || '').trim();
    const status = String(row[6] || '').trim();

    if (!rawDate || !rawTime || !guestName) return;
    if (status === 'Lemondva') return; // Cancelled bookings free up the board

    const normDate = normalizeDateLabel(rawDate);
    const normTime = normalizeTimeLabel(rawTime);
    const key = normDate + '|' + normTime;

    if (!bookedMap[key]) bookedMap[key] = [];
    bookedMap[key].push(board || 'Mindegy');
  });

  return {
    dates: getValidDecemberDates(),
    times: ['16:00', '17:00', '18:00', '19:00', '20:00', '21:00', '22:00'],
    bookedMap: bookedMap
  };
}

/**
 * Saves a booking atomically with LockService to guarantee zero double bookings.
 */
function submitBooking(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000); // Wait up to 10s if two guests submit simultaneously
  } catch (e) {
    return { ok: false, error: 'A rendszer éppen foglalt, kérjük próbáld újra pár másodperc múlva!' };
  }

  try {
    const name = String(payload.name || '').trim();
    const phone = String(payload.phone || '').trim();
    const dateLabel = String(payload.date || '').trim();
    const timeLabel = String(payload.time || '').trim();
    const players = parseInt(payload.players, 10) || 2;
    let chosenBoard = String(payload.board || 'Mindegy').trim();

    if (!name || !phone || !dateLabel || !timeLabel) {
      return { ok: false, error: 'Kérjük tölts ki minden kötelező mezőt!' };
    }

    // Re-check live availability under lock
    const state = getBookingState();
    const key = dateLabel + '|' + timeLabel;
    const existing = state.bookedMap[key] || [];

    if (existing.length >= 3) {
      return {
        ok: false,
        error: 'Sajnos erre az idősávra éppen most foglalták le az utolsó szabad táblát! Válassz másik időpontot.'
      };
    }

    // Determine which physical boards are free
    const takenSpecific = existing.filter(b => BOARDS.includes(b));
    const flexCount = existing.filter(b => !BOARDS.includes(b)).length;
    const freeBoards = BOARDS.filter(b => !takenSpecific.includes(b));

    if (chosenBoard !== 'Mindegy') {
      if (!freeBoards.includes(chosenBoard)) {
        return {
          ok: false,
          error: `A választott tábla (${chosenBoard}) erre az időpontra már foglalt. Válassz másik táblát!`
        };
      }
      if (freeBoards.length - 1 < flexCount) {
        return {
          ok: false,
          error: 'Erre az idősávra már nincs szabad kapacitás. Válassz másik időpontot!'
        };
      }
    } else {
      // Auto-assign the first genuinely free board so staff see an exact board number
      let availableCount = 0;
      for (const b of BOARDS) {
        if (!takenSpecific.includes(b)) {
          availableCount++;
          if (availableCount > flexCount) {
            chosenBoard = b;
            break;
          }
        }
      }
      if (!BOARDS.includes(chosenBoard)) {
        return { ok: false, error: 'Nincs szabad tábla ebben az idősávban.' };
      }
    }

    // Write into 'Beérkező' matching Tally's exact 11-column layout (A:K)
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const intake = ss.getSheetByName(INTAKE_SHEET);
    const nowStr = Utilities.formatDate(new Date(), 'Europe/Budapest', 'yyyy-MM-dd HH:mm:ss');
    const subId = 'APP-' + Math.random().toString(36).substring(2, 8).toUpperCase();

    intake.appendRow([
      subId,        // A: Submission ID
      'WEB-APP',    // B: Respondent ID
      nowStr,       // C: Submitted at
      name,         // D: Név / becenév
      phone,        // E: Telefonszám
      dateLabel,    // F: Dátum (new column)
      timeLabel,    // G: Idősáv (new column)
      '',           // H: Legacy Dátum
      '',           // I: Legacy Idősáv
      players,      // J: Játékosok
      chosenBoard   // K: Tábla preferencia
    ]);

    SpreadsheetApp.flush();

    return {
      ok: true,
      booking: {
        name: name,
        date: dateLabel,
        time: timeLabel,
        players: players,
        board: chosenBoard
      }
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Generates Tue (2), Wed (3), Thu (4) dates from today through Dec 31, 2026.
 */
function getValidDecemberDates() {
  const tz = 'Europe/Budapest';
  const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const [y, m, d] = todayStr.split('-').map(Number);
  const start = new Date(y, m - 1, d);
  const end = new Date(2026, 11, 31); // Dec 31, 2026

  const dayNames = ['Vasárnap', 'Hétfő', 'Kedd', 'Szerda', 'Csütörtök', 'Péntek', 'Szombat'];
  const result = [];

  for (let dt = new Date(start); dt <= end; dt.setDate(dt.getDate() + 1)) {
    const dow = dt.getDay();
    if (dow === 2 || dow === 3 || dow === 4) {
      const dd = dt.getDate();
      result.push({
        label: `2026. dec. ${dd}. (${dayNames[dow]})`,
        shortDay: dayNames[dow],
        dayNum: dd
      });
    }
  }
  return result;
}

function normalizeDateLabel(val) {
  // Converts legacy "2026.12.09." or "2026-12-09" to "2026. dec. 9. (Szerda)" if matched
  const m = val.match(/2026[.\-]12[.\-]0?(\d{1,2})/);
  if (m) {
    const dayNum = parseInt(m[1], 10);
    const dt = new Date(2026, 11, dayNum);
    const dayNames = ['Vasárnap', 'Hétfő', 'Kedd', 'Szerda', 'Csütörtök', 'Péntek', 'Szombat'];
    return `2026. dec. ${dayNum}. (${dayNames[dt.getDay()]})`;
  }
  return val;
}

function normalizeTimeLabel(val) {
  const m = val.match(/(\d{1,2}:\d{2})/);
  return m ? m[1].padStart(5, '0') : val;
}