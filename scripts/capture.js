// Browser automation: open the OneCognizant portal, dismiss any popups,
// and capture screenshots. Run with:  npm run capture
//
// Uses a PERSISTENT browser profile (stored in .pw-profile/) so that an SSO
// login performed once is reused on subsequent runs.

const path = require('path');
const fs = require('fs');
const { chromium } = require('@playwright/test');
const ExcelJS = require('exceljs');

const START_URL = 'https://onecognizant.cognizant.com/Welcome';
const PROFILE_DIR = path.resolve(__dirname, '..', '.pw-profile');
const SHOTS_DIR = path.resolve(__dirname, '..', 'screenshots');
const OUTPUT_DIR = path.resolve(__dirname, '..', 'output');

fs.mkdirSync(SHOTS_DIR, { recursive: true });
fs.mkdirSync(OUTPUT_DIR, { recursive: true });

// --- Speed tuning ---------------------------------------------------------
// The TruTime portal (an iframe SPA) often never reaches a true "network idle",
// so a long networkidle timeout just burns wall-clock before we give up and
// continue anyway. Keep it short: we already `.catch()` and press on. Bump any
// of these via env vars if a run comes back with missing data.
const IDLE_TIMEOUT = parseInt(process.env.IDLE_TIMEOUT || '6000', 10); // ms
// Pause after an action that re-renders the view (month nav / week click) to let
// the new day-cards render before we read them.
const SETTLE_MS = parseInt(process.env.SETTLE_MS || '800', 10); // ms
// How long to leave the browser open at the end so you can eyeball the result.
const KEEP_OPEN_MS = parseInt(process.env.KEEP_OPEN_MS || '3000', 10); // ms

const MONTH_ABBR = {
  Jan: 0, Feb: 1, Mar: 2, Apr: 3, May: 4, Jun: 5,
  Jul: 6, Aug: 7, Sep: 8, Oct: 9, Nov: 10, Dec: 11,
};

/**
 * Parse a TruTime day-card header like "Mon, 04 May" into structured fields,
 * using the displayed year for context.
 * Returns { dayName, iso, display } or null if it can't be parsed.
 */
function parseDayHeader(header, year) {
  const m = header.match(/^(Sun|Mon|Tue|Wed|Thu|Fri|Sat),\s+(\d{1,2})\s+([A-Za-z]{3})$/);
  if (!m) return null;
  const [, dayName, dayStr, monAbbr] = m;
  const monthIdx = MONTH_ABBR[monAbbr];
  if (monthIdx === undefined) return null;
  const day = parseInt(dayStr, 10);
  const iso = `${year}-${String(monthIdx + 1).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
  return { dayName, iso, monthIdx, display: `${dayName}, ${dayStr} ${monAbbr} ${year}` };
}

const DAY_NAMES = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
const MONTH_NAMES_ABBR = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

/**
 * Parse a TruTime .itemdate hidden-input value ("MM/DD/YYYY") into structured
 * fields. This is the authoritative date for a day-card.
 */
function parseItemDate(value) {
  const m = (value || '').match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (!m) return null;
  const monthIdx = parseInt(m[1], 10) - 1;
  const day = parseInt(m[2], 10);
  const year = parseInt(m[3], 10);
  if (monthIdx < 0 || monthIdx > 11) return null;
  const d = new Date(year, monthIdx, day);
  const dayName = DAY_NAMES[d.getDay()];
  const iso = `${year}-${String(monthIdx + 1).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
  return {
    dayName,
    iso,
    monthIdx,
    display: `${dayName}, ${String(day).padStart(2, '0')} ${MONTH_NAMES_ABBR[monthIdx]} ${year}`,
  };
}

// TruTime data-log codes → readable comment. Topup-approval markers
// (tApproved/tRejected/tPending) and the hours marker (10.00) are intentionally
// excluded — they are not leave/holiday comments.
const DATALOG_COMMENTS = {
  leave: 'Leave',
  l: 'Leave',
  hl: 'Half Day Leave',
  halfdayleave: 'Half Day Leave',
  holiday: 'Holiday',
  h: 'Holiday',
  ch: 'Client Holiday',
  clientholiday: 'Client Holiday',
  travel: 'Travel',
  tr: 'Travel',
  clt: 'Client Location',
};

/** Given the list of data-log values for a day, return the leave/holiday comment. */
function deriveCommentFromLogs(logs) {
  if (!logs || !logs.length) return '';
  for (const raw of logs) {
    const label = DATALOG_COMMENTS[String(raw).toLowerCase()];
    if (label) return label;
  }
  return '';
}

/**
 * Build a { 'YYYY-MM-DD': [dataLogValues] } map from the TruTime month graph.
 * The graph is a column-aligned table: a date-number row plus marker rows whose
 * cells carry data-log attributes. We anchor on the active month's "01" column
 * and use date arithmetic so month-boundary columns get the right date.
 */
async function getMonthStatusMap(frame, year, monthIdx) {
  return frame.evaluate(
    ({ year, monthIdx }) => {
      const anchor = document.querySelector('.notFadedDays');
      const table = anchor ? anchor.closest('table') : null;
      if (!table) return {};
      const rows = [...table.querySelectorAll('tr')];

      // Date row: the row that is mostly 1–2 digit day numbers.
      const dateRow = rows.find((tr) => {
        const cells = [...tr.children];
        if (cells.length < 20) return false;
        return cells.filter((td) => /^\d{1,2}$/.test((td.innerText || '').trim())).length > 20;
      });
      if (!dateRow) return {};

      // Date cells with their horizontal centre. The marker rows do NOT always
      // share the date row's column count, so we align by pixel position.
      const cx = (el) => {
        const r = el.getBoundingClientRect();
        return r.left + r.width / 2;
      };
      const dateCells = [...dateRow.children]
        .filter((td) => /^\d{1,2}$/.test((td.innerText || '').trim()))
        .map((td) => ({ text: (td.innerText || '').trim(), cx: cx(td) }));

      const anchorIdx = dateCells.findIndex((d) => d.text === '01');
      if (anchorIdx < 0) return {};

      // Assign each date cell its full ISO date via arithmetic from the "01" anchor.
      const base = new Date(year, monthIdx, 1);
      const map = {};
      const dateInfos = dateCells.map((d, j) => {
        const dt = new Date(base);
        dt.setDate(base.getDate() + (j - anchorIdx));
        const iso = `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, '0')}-${String(
          dt.getDate()
        ).padStart(2, '0')}`;
        map[iso] = [];
        return { iso, cx: d.cx };
      });

      // Column spacing → threshold for matching a marker to a date column.
      const spacings = [];
      for (let j = 1; j < dateInfos.length; j++) spacings.push(dateInfos[j].cx - dateInfos[j - 1].cx);
      spacings.sort((a, b) => a - b);
      const medianSpacing = spacings[Math.floor(spacings.length / 2)] || 30;
      const threshold = medianSpacing * 0.75;

      // Match every status marker to the nearest date column by x-centre.
      for (const el of table.querySelectorAll('[data-log]')) {
        const v = el.getAttribute('data-log');
        if (!v || /^\d+(\.\d+)?$/.test(v)) continue; // numeric = the hours bar, not a status
        const mx = cx(el);
        let best = null;
        let bestDist = Infinity;
        for (const di of dateInfos) {
          const dist = Math.abs(di.cx - mx);
          if (dist < bestDist) {
            bestDist = dist;
            best = di;
          }
        }
        if (best && bestDist <= threshold && !map[best.iso].includes(v)) map[best.iso].push(v);
      }
      return map;
    },
    { year: Number(year), monthIdx }
  );
}

/**
 * Extract the day-cards (.dayDetail) currently shown in TruTime. For each card:
 *  - dateVal : the hidden .itemdate input (MM/DD/YYYY) — authoritative date
 *  - scanIn  : .swipeLoctn.in time+location (falls back to the .swipeIn "-- : --" placeholder)
 *  - scanOut : .swipeLoctn.out time+location (falls back to the .swipeout placeholder)
 *  - total   : .totalTpUphrsDiv
 *
 * Days with real badge scans render `.swipeLoctn.in/.out` (time + location);
 * empty days only have the `.swipeIn/.swipeout` "-- : --" placeholder.
 */
async function extractWeekCards(frame) {
  return frame.evaluate(() => {
    const clean = (s) => {
      s = (s || '').replace(/\s+/g, ' ').trim();
      if (!s || /--\s*:\s*--/.test(s) || s === '--') return '';
      return s;
    };
    const text = (el) => (el ? (el.innerText || '').replace(/\s+/g, ' ').trim() : '');

    const cards = [];
    for (const card of document.querySelectorAll('.dayDetail')) {
      const itemdate = card.querySelector('input.itemdate');
      const inEl = card.querySelector('.swipeLoctn.in') || card.querySelector('.swipeIn');
      const outEl = card.querySelector('.swipeLoctn.out') || card.querySelector('.swipeout');
      cards.push({
        dateVal: itemdate ? itemdate.value : '',
        header: text(card.querySelector('.dayHeadr')),
        scanIn: clean(text(inEl)),
        scanOut: clean(text(outEl)),
        totalTopup: text(card.querySelector('.totalTpUphrsDiv')),
        datalog: text(card.querySelector('.datalog')),
      });
    }
    return cards;
  });
}

/**
 * Try to close common popup/cookie/announcement dialogs.
 * Iterates a list of likely "close/dismiss" controls and clicks any that are
 * currently visible. Safe to call repeatedly.
 */
async function closePopups(page) {
  const closeSelectors = [
    'button:has-text("Accept All")',
    'button:has-text("Accept")',
    'button:has-text("Got it")',
    'button:has-text("Got It")',
    'button:has-text("OK")',
    'button:has-text("Okay")',
    'button:has-text("Dismiss")',
    'button:has-text("No thanks")',
    'button:has-text("Skip")',
    'button:has-text("Close")',
    'button:has-text("Maybe later")',
    '[aria-label="Close"]',
    '[aria-label="close"]',
    '[title="Close"]',
    'button.close',
    '.modal button.close',
    '[role="dialog"] button[aria-label*="lose"]',
  ];

  let closedAny = false;
  // Run a couple of passes in case closing one popup reveals another.
  for (let pass = 0; pass < 3; pass++) {
    let closedThisPass = false;
    for (const selector of closeSelectors) {
      const elements = page.locator(selector);
      const count = await elements.count().catch(() => 0);
      for (let i = 0; i < count; i++) {
        const el = elements.nth(i);
        if (await el.isVisible().catch(() => false)) {
          await el.click({ timeout: 2000 }).catch(() => {});
          console.log(`  • Closed popup via: ${selector}`);
          closedAny = true;
          closedThisPass = true;
          await page.waitForTimeout(500);
        }
      }
    }
    if (!closedThisPass) break;
  }
  if (!closedAny) console.log('  • No popups detected.');
  return closedAny;
}

const MONTHS = [
  'January', 'February', 'March', 'April', 'May', 'June',
  'July', 'August', 'September', 'October', 'November', 'December',
];
const MONTH_RE = new RegExp(`\\b(${MONTHS.join('|')})\\s+20\\d{2}\\b`);

/**
 * TruTime renders inside an iframe within the portal. Find the frame that
 * actually contains the TruTime UI (identified by its "Month YYYY" header or a
 * trutime URL). Falls back to the main frame.
 */
async function findTruTimeFrame(page) {
  for (const f of page.frames()) {
    if (/trutime/i.test(f.url())) return f;
  }
  for (const f of page.frames()) {
    const count = await f.getByText(MONTH_RE).count().catch(() => 0);
    if (count > 0) return f;
  }
  return page.mainFrame();
}

/** Read the month/year currently shown in the TruTime header (e.g. "June 2026"). */
async function readDisplayedMonth(frame) {
  const loc = frame.getByText(MONTH_RE).first();
  await loc.waitFor({ state: 'visible', timeout: 15000 }).catch(() => {});
  const txt = await loc.innerText().catch(() => null);
  const m = txt && txt.match(MONTH_RE);
  return m ? m[0] : null;
}

/**
 * After clicking a month arrow, poll the header until it differs from
 * `prevLabel` (or the timeout elapses) and return the new label. This is much
 * faster than a fixed networkidle+settle wait: it returns the instant the month
 * updates instead of always waiting the full timeout.
 */
async function waitForMonthChange(frame, page, prevLabel, timeout = 8000) {
  const deadline = Date.now() + timeout;
  let latest = prevLabel;
  while (Date.now() < deadline) {
    const txt = await frame.getByText(MONTH_RE).first().innerText().catch(() => null);
    const m = txt && txt.match(MONTH_RE);
    if (m) latest = m[0];
    if (latest && latest !== prevLabel) return latest;
    await page.waitForTimeout(100).catch(() => {});
  }
  return latest;
}

/** Parse a "June 2026" header label into { year, monthIdx }, or null. */
function parseMonthLabel(label) {
  const m = (label || '').match(MONTH_RE);
  if (!m) return null;
  const [name, yr] = m[0].split(/\s+/);
  const monthIdx = MONTHS.indexOf(name);
  if (monthIdx < 0) return null;
  return { year: parseInt(yr, 10), monthIdx };
}

/**
 * Parse a user-requested target month from the TARGET_MONTH input. Accepts
 * "YYYY-MM" (e.g. "2026-05"), "Month YYYY" (e.g. "May 2026"), or a bare month
 * name (resolved to its most recent current/past occurrence).
 *
 * Returns { year, monthIdx, label }, or null if no value was supplied.
 * THROWS if the value is unparseable, or if the requested month is in the
 * future relative to `now` — the user may only ask for the current month or
 * an earlier one.
 */
function parseTargetMonth(raw, now = new Date()) {
  if (raw === undefined || raw === null || !String(raw).trim()) return null;
  const s = String(raw).trim();
  let year;
  let monthIdx;

  let m = s.match(/^(\d{4})-(\d{1,2})$/); // YYYY-MM
  if (m) {
    year = parseInt(m[1], 10);
    monthIdx = parseInt(m[2], 10) - 1;
  } else {
    m = s.match(/^([A-Za-z]+)(?:[\s,]+(\d{4}))?$/); // "Month YYYY" or "Month"
    if (!m) {
      throw new Error(`Could not understand TARGET_MONTH="${s}". Use e.g. "May 2026" or "2026-05".`);
    }
    const name = m[1].toLowerCase();
    monthIdx = MONTHS.findIndex((mn) => mn.toLowerCase() === name);
    if (monthIdx < 0) {
      const abbr = name.slice(0, 3);
      monthIdx = MONTH_NAMES_ABBR.findIndex((mn) => mn.toLowerCase() === abbr);
    }
    if (monthIdx < 0) throw new Error(`Unknown month name in TARGET_MONTH="${s}".`);
    if (m[2]) {
      year = parseInt(m[2], 10);
    } else {
      // Bare month name → most recent occurrence that is not in the future.
      year = now.getFullYear();
      if (monthIdx > now.getMonth()) year -= 1;
    }
  }

  if (monthIdx < 0 || monthIdx > 11) throw new Error(`TARGET_MONTH month out of range: "${s}".`);

  const targetKey = year * 12 + monthIdx;
  const nowKey = now.getFullYear() * 12 + now.getMonth();
  if (targetKey > nowKey) {
    throw new Error(
      `TARGET_MONTH="${MONTHS[monthIdx]} ${year}" is in the future. ` +
        `You can only capture the current month (${MONTHS[now.getMonth()]} ${now.getFullYear()}) or an earlier one.`
    );
  }
  return { year, monthIdx, label: `${MONTHS[monthIdx]} ${year}` };
}

/**
 * Navigate the TruTime month view from whatever is currently displayed to the
 * requested `target` month by clicking the back/forward arrow the right number
 * of times. Throws if the month stops changing before we reach the target
 * (typically means the target is outside TruTime's backdating window).
 */
async function navigateToMonth(frame, page, target) {
  const current = parseMonthLabel(await readDisplayedMonth(frame));
  const tgtKey = target.year * 12 + target.monthIdx;
  // delta > 0 → target is in the past → click the left (previous) arrow.
  const delta = current ? current.year * 12 + current.monthIdx - tgtKey : 1;

  if (delta === 0) {
    console.log(`  Already on ${target.label}.`);
    return;
  }
  const goingBack = delta > 0;
  const arrowSelector = goingBack ? 'button.left-arrow-button' : 'button.right-arrow-button';
  const steps = Math.abs(delta);
  console.log(`  Navigating ${goingBack ? 'back' : 'forward'} ${steps} month(s) to ${target.label}...`);

  for (let s = 0; s < steps; s++) {
    const before = await readDisplayedMonth(frame);
    const arrow = frame.locator(arrowSelector).first();
    await arrow.waitFor({ state: 'visible', timeout: 15000 });
    await arrow.click();
    // Move on the instant the header updates instead of a fixed networkidle wait.
    const after = await waitForMonthChange(frame, page, before, IDLE_TIMEOUT);
    console.log(`    ${before || '?'} → ${after || '?'}`);
    if (before && after && before === after) {
      throw new Error(
        `Month stopped changing at "${after}" while navigating toward ${target.label}. ` +
          `${target.label} is likely outside TruTime's backdating window.`
      );
    }
  }

  const reached = parseMonthLabel(await readDisplayedMonth(frame));
  if (reached && reached.year * 12 + reached.monthIdx !== tgtKey) {
    console.log(`  ⚠  Expected ${target.label} but landed on ${MONTHS[reached.monthIdx]} ${reached.year}.`);
  }
  // We skipped the per-step settle for speed, so let the target month's graph +
  // day-cards finish rendering once here before extraction reads them.
  await page.waitForTimeout(SETTLE_MS);
  await closePopups(page);
  const shot = path.join(SHOTS_DIR, `target-${target.label.replace(/\s+/g, '_')}.png`);
  await page.screenshot({ path: shot, fullPage: true });
  console.log(`  Screenshot saved: ${shot}`);
}

async function run() {
  // Resolve & validate the requested month BEFORE launching the browser, so a
  // future / malformed month fails fast without opening Chromium or logging in.
  let target;
  try {
    target = parseTargetMonth(process.env.TARGET_MONTH);
  } catch (err) {
    console.error(`\n  ✗ ${err.message}\n`);
    process.exit(1);
  }
  if (target) {
    console.log(`Target month requested: ${target.label}`);
  } else {
    console.log('No TARGET_MONTH set → using the default (previous month) behaviour.');
  }

  console.log('Launching browser (headed, persistent profile)...');
  const context = await chromium.launchPersistentContext(PROFILE_DIR, {
    headless: false,
    // Runs at full speed by default. Set SLOW_MO (ms) to slow each Playwright
    // action so you can watch it happen, e.g.  $env:SLOW_MO=500; npm run capture
    slowMo: parseInt(process.env.SLOW_MO || '0', 10),
    viewport: { width: 1366, height: 768 },
    args: ['--start-maximized'],
  });

  const page = context.pages()[0] || (await context.newPage());

  console.log(`Navigating to ${START_URL} ...`);
  await page.goto(START_URL, { waitUntil: 'domcontentloaded', timeout: 60000 });

  // If SSO redirected us to a Microsoft login page, wait (up to 5 minutes) for
  // the user to authenticate manually. We detect success by the URL returning
  // to the cognizant.com domain. The persistent profile then keeps the session
  // so future runs skip login entirely.
  if (/login\.microsoftonline\.com|login\.microsoft\.com|sts\./i.test(page.url())) {
    console.log('\n  ⚠  Microsoft SSO login required.');
    console.log('     Please sign in (and complete MFA) in the browser window.');
    console.log('     Waiting up to 5 minutes for you to finish...\n');

    // Concurrently accept the "Stay signed in?" (KMSI) prompt if it appears,
    // so a persistent cookie is stored and future runs skip login.
    (async () => {
      try {
        await page.waitForSelector('text=Stay signed in?', { timeout: 290000 });
        await page
          .getByRole('button', { name: 'Yes', exact: true })
          .click({ timeout: 5000 });
        console.log('  ✓ Accepted "Stay signed in?" — session will persist.');
      } catch {
        /* prompt didn't appear or user handled it manually */
      }
    })();

    await page.waitForURL('**onecognizant.cognizant.com**', { timeout: 300000 });
    console.log('  ✓ Login detected — back on the OneCognizant portal.');
  } else {
    console.log('  ✓ Already authenticated (existing session reused).');
  }

  console.log('Waiting for the page to settle...');
  await page.waitForLoadState('networkidle', { timeout: IDLE_TIMEOUT }).catch(() => {
    console.log('  • networkidle not reached within timeout — continuing.');
  });

  console.log('Checking for popups to close...');
  await closePopups(page);

  // Give the UI a moment after dismissing popups, then screenshot.
  await page.waitForTimeout(1000);
  const shotPath = path.join(SHOTS_DIR, 'welcome.png');
  await page.screenshot({ path: shotPath, fullPage: true });
  console.log(`Screenshot saved: ${shotPath}`);

  // ---- Step 2: search for "trutime" and open it ----
  console.log('\nSearching for "trutime"...');
  // Two inputs share this placeholder (top-nav + landing page). Prefer the
  // landing-page search box; fall back to whichever is visible.
  let searchBox = page.locator('#oneC_searchLanding');
  if (!(await searchBox.isVisible().catch(() => false))) {
    searchBox = page
      .getByPlaceholder('Type and press Enter to search')
      .filter({ visible: true })
      .first();
  }
  await searchBox.waitFor({ state: 'visible', timeout: 30000 });
  await searchBox.click();
  await searchBox.fill('trutime');

  // Pressing Enter may open TruTime in a NEW TAB or navigate the current one.
  // Race the new-page event against in-place navigation so we handle both.
  const newPagePromise = context
    .waitForEvent('page', { timeout: 30000 })
    .catch(() => null);
  await searchBox.press('Enter');

  const newPage = await newPagePromise;
  const truPage = newPage || page;
  if (newPage) {
    console.log('  • TruTime opened in a new tab.');
  } else {
    console.log('  • No new tab detected — continuing on the same page.');
  }

  console.log('Waiting for TruTime to load...');
  await truPage.bringToFront();
  await truPage.waitForLoadState('domcontentloaded', { timeout: 60000 }).catch(() => {});
  await truPage.waitForLoadState('networkidle', { timeout: IDLE_TIMEOUT }).catch(() => {
    console.log('  • networkidle not reached — continuing.');
  });

  console.log('Checking for popups on TruTime...');
  await closePopups(truPage);

  await truPage.waitForTimeout(1500);
  const truShot = path.join(SHOTS_DIR, 'trutime.png');
  await truPage.screenshot({ path: truShot, fullPage: true });
  console.log(`Screenshot saved: ${truShot}`);
  console.log(`  TruTime URL: ${truPage.url()}`);

  // ---- Step 3: go to the previous month ----
  // TruTime lives in an iframe; locate that frame and work inside it.
  const truFrame = await findTruTimeFrame(truPage);
  console.log(`\nUsing frame: ${truFrame.url() || '(main frame)'}`);

  const currentMonth = await readDisplayedMonth(truFrame);
  console.log(`Currently displayed month: ${currentMonth || 'unknown'}`);

  if (target) {
    // User asked for a specific month → navigate straight to it.
    await navigateToMonth(truFrame, truPage, target);
  } else {
    // Default: always capture the PREVIOUS month → click the left arrow once.
    console.log('No TARGET_MONTH → capturing the previous month; clicking the left arrow...');
    // The TruTime month back-navigation control.
    const leftArrow = truFrame.locator('button.left-arrow-button').first();

    await leftArrow.waitFor({ state: 'visible', timeout: 15000 });
    await leftArrow.click();
    await truPage.waitForLoadState('networkidle', { timeout: IDLE_TIMEOUT }).catch(() => {});
    await truPage.waitForTimeout(SETTLE_MS);

    const newMonth = await readDisplayedMonth(truFrame);
    console.log(`Month after clicking left arrow: ${newMonth || 'unknown'}`);
    if (newMonth && currentMonth && newMonth === currentMonth) {
      console.log('  ⚠  Month did not change — the left-arrow selector may need adjustment.');
    }

    await closePopups(truPage);
    const prevShot = path.join(SHOTS_DIR, 'previous-month.png');
    await truPage.screenshot({ path: prevShot, fullPage: true });
    console.log(`Screenshot saved: ${prevShot}`);
  }

  // ---- Step 4: click each "M" (Monday) and extract that week's weekday data ----
  const activeMonthLabel = await readDisplayedMonth(truFrame);
  const year = (activeMonthLabel && activeMonthLabel.match(/(\d{4})/))
    ? activeMonthLabel.match(/(\d{4})/)[1]
    : String(new Date().getFullYear());
  const activeMonthIdx = MONTHS.indexOf((activeMonthLabel || '').split(' ')[0]);
  console.log(`\nCollecting data for: ${activeMonthLabel || 'unknown month'}`);

  // Build the date → status map from the month graph (data-log per day).
  const statusMap = await getMonthStatusMap(truFrame, year, activeMonthIdx);
  const flagged = Object.entries(statusMap)
    .filter(([, v]) => deriveCommentFromLogs(v))
    .map(([k, v]) => `${k}=${deriveCommentFromLogs(v)}`);
  console.log(`Status markers found: ${flagged.length ? flagged.join(', ') : 'none'}`);

  // Monday cells live in the .weekDay row. Skip .disabled (outside the TopUp
  // backdating window) and .fadedDays (belong to the adjacent month).
  const mondaySelector = '.weekDay td.notFadedDays:not(.disabled)';
  const mondayCells = truFrame.locator(mondaySelector).filter({ hasText: /^M$/ });
  const mCount = await mondayCells.count();
  console.log(`Found ${mCount} clickable Monday (M) cell(s) for this month.`);

  // Collect weekday rows keyed by ISO date (dedupes across overlapping weeks).
  const weekdayData = new Map();

  for (let i = 0; i < mCount; i++) {
    // Re-query each time in case clicking updates the DOM.
    const cell = truFrame.locator(mondaySelector).filter({ hasText: /^M$/ }).nth(i);
    await cell.scrollIntoViewIfNeeded().catch(() => {});
    try {
      await cell.click({ timeout: 10000 });
      console.log(`  • Clicked Monday #${i + 1}`);
    } catch (err) {
      console.log(`  • Monday #${i + 1} click failed: ${err.message.split('\n')[0]}`);
    }
    await truPage.waitForTimeout(SETTLE_MS);

    // Extract this week's day-cards.
    const cards = await extractWeekCards(truFrame);

    // Take a screenshot of this week, named by the week's Monday date.
    const mondayCard = cards
      .map((c) => parseItemDate(c.dateVal))
      .find((p) => p && p.dayName === 'Mon');
    const weekLabel = mondayCard ? mondayCard.iso : `week-${i + 1}`;
    const monthSafe = (activeMonthLabel || 'TruTime').replace(/\s+/g, '_');
    const mShot = path.join(SHOTS_DIR, `${monthSafe}_Week-${i + 1}_Mon-${weekLabel}.png`);
    // Element screenshot of the day-cards container captures the FULL card
    // height (incl. the TopUp hours) even though the iframe scrolls internally.
    const cardsContainer = truFrame.locator('.weekContainer').first();
    try {
      await cardsContainer.scrollIntoViewIfNeeded({ timeout: 5000 });
      await cardsContainer.screenshot({ path: mShot });
    } catch {
      await truPage.screenshot({ path: mShot, fullPage: true }); // fallback
    }
    console.log(`    week screenshot: ${path.basename(mShot)}`);

    for (const c of cards) {
      // Prefer the authoritative .itemdate; fall back to parsing the header.
      const parsed = parseItemDate(c.dateVal) || parseDayHeader(c.header, year);
      if (!parsed) continue;
      if (parsed.dayName === 'Sat' || parsed.dayName === 'Sun') continue; // skip weekends
      if (activeMonthIdx >= 0 && parsed.monthIdx !== activeMonthIdx) continue; // this month only
      // Total TopUp div includes a "Total TopUp Hrs" label — keep just the time.
      const topupMatch = (c.totalTopup || '').match(/(\d+\s*h\s*\d+\s*m)/i);
      weekdayData.set(parsed.iso, {
        iso: parsed.iso,
        display: parsed.display,
        scanIn: c.scanIn,
        scanOut: c.scanOut,
        totalTopup: topupMatch ? topupMatch[1].replace(/\s+/g, '') : '',
        comment: deriveCommentFromLogs(statusMap[parsed.iso]),
      });
    }
  }

  // ---- Step 5: write the collected data to an Excel workbook ----
  const rows = [...weekdayData.values()].sort((a, b) => a.iso.localeCompare(b.iso));
  console.log(`\nExtracted ${rows.length} weekday rows:`);
  for (const r of rows) {
    console.log(
      `  ${r.display.padEnd(20)} | in:${(r.scanIn || '—').padEnd(16)} | out:${(r.scanOut || '—').padEnd(16)} | topup:${(r.totalTopup || '—').padEnd(8)} | comment:${r.comment || '—'}`
    );
  }

  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet(activeMonthLabel || 'TruTime');
  sheet.columns = [
    { header: 'Date', key: 'date', width: 24 },
    { header: 'Scan In', key: 'scanIn', width: 22 },
    { header: 'Scan Out', key: 'scanOut', width: 22 },
    { header: 'Total Topup', key: 'total', width: 14 },
    { header: 'Comment', key: 'comment', width: 18 },
  ];
  sheet.getRow(1).font = { bold: true };
  for (const r of rows) {
    sheet.addRow({
      date: r.display,
      scanIn: r.scanIn,
      scanOut: r.scanOut,
      total: r.totalTopup,
      comment: r.comment,
    });
  }
  const fileName = `TruTime_${(activeMonthLabel || 'data').replace(/\s+/g, '_')}.xlsx`;
  const outPath = path.join(OUTPUT_DIR, fileName);
  await workbook.xlsx.writeFile(outPath);
  console.log(`\nExcel written: ${outPath} (${rows.length} rows)`);

  // Also drop the Excel straight onto the Desktop so a single `npm run capture`
  // delivers the sheet. The project lives on the Desktop, so its parent IS the
  // Desktop. (`npm run report:doc` still builds the Word report + its own copy.)
  const desktopDir = path.dirname(path.resolve(__dirname, '..'));
  const desktopXlsx = path.join(desktopDir, fileName);
  try {
    fs.copyFileSync(outPath, desktopXlsx);
    console.log(`Excel copied to Desktop: ${desktopXlsx}`);
  } catch (err) {
    console.log(`  ⚠  Could not copy Excel to Desktop: ${err.message}`);
  }

  // Build the Word report (weekly screenshots) and copy the Word + Excel to the
  // Desktop, so a single `npm run capture` delivers all files. This reads the
  // screenshots + workbook we just wrote from disk — no browser needed.
  console.log('\nBuilding Word report and saving deliverables to Desktop...');
  try {
    await require('./build-report').main();
  } catch (err) {
    console.log(`  ⚠  Report build failed: ${err.message}`);
  }

  console.log(`\nDone. Browser will stay open for ${Math.round(KEEP_OPEN_MS / 1000)}s so you can inspect it.`);
  await page.waitForTimeout(KEEP_OPEN_MS);
  await context.close();
}

if (require.main === module) {
  run().catch((err) => {
    console.error('Capture failed:', err);
    process.exit(1);
  });
}

// Exported for unit testing the pure helpers (no browser needed).
module.exports = { parseTargetMonth, parseMonthLabel };
