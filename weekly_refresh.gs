/**
 * Q2 2026 Weekly Variance Report — Refresh Apps Script
 *
 * Reads all 16 site DVL Google Sheets, computes Q2 2026 actuals per protocol,
 * and rewrites the Summary + Behind by COM tabs of the variance Sheet that owns this script.
 *
 * Pair with weekly_digest.gs (sendWeeklyDigest) which reads the refreshed tabs and emails.
 *
 * SETUP:
 *   1. Paste this code into the SAME Apps Script project as weekly_digest.gs
 *      (Extensions → Apps Script → + (Add file) → name it weekly_refresh.gs)
 *   2. Save (Ctrl+S)
 *   3. Run refreshSiteData() once manually to test. Authorize external Sheets access when prompted.
 *   4. Add a Time-driven trigger on refreshSiteData → Week timer → Sunday → 6pm–7pm
 *      (so data is fresh by the Monday 7am email trigger).
 *
 * UPDATING GOALS:
 *   Each quarter the SITE_PROTO_GOALS constant near the bottom needs new numbers.
 *   Search for "==== GOALS ====" in this file.
 */

// ===== CONFIG =====
const Q2_START_2026 = new Date(2026, 3, 1);   // Apr 1, 2026 (month is 0-indexed in JS!)
const Q2_END_2026   = new Date(2026, 5, 30);  // Jun 30, 2026
const DAYS_IN_Q2    = 91;

// Visit Type buckets — case-insensitive match on DVL "Visit Type" column
const SCREENING_TYPES      = ['screening', 're-screening', 'rescreening'];
const PRE_SCREENING_TYPES  = ['pre-screening', 'prescreening', 'pre screening'];
const RANDOMIZATION_TYPES  = ['randomization', 'randomisation'];

// Each DVL has the same column layout: Tally(A) | OnlyVisits(B) | Date(C) | Protocol(D) | PI(E) | Source(F) | Initials(G) | Subject#(H) | VisitName(I) | VisitType(J)
const COL_DATE = 3;       // C
const COL_PROTO = 4;      // D
const COL_SUBJ = 8;       // H (Subject # — used for dedup)
const COL_VTYPE = 10;     // J

// ===== ENTRY POINT =====
function refreshSiteData() {
  const startedAt = new Date();
  Logger.log('Refresh started at ' + startedAt.toISOString());

  const pctElapsed = computePctElapsed_(startedAt);
  Logger.log('Q2 elapsed: ' + (pctElapsed * 100).toFixed(1) + '%');

  // Step 1: parse each site's DVL
  const siteCounts = {};
  for (const site of SITE_FILES) {
    try {
      Logger.log('Parsing ' + site.name + '...');
      siteCounts[site.name] = parseSiteDvl_(site);
      Logger.log('  ' + site.name + ': '
        + siteCounts[site.name].screenings_total + ' scr, '
        + siteCounts[site.name].randomizations_total + ' rand, '
        + siteCounts[site.name].pre_screenings_total + ' pre-scr');
    } catch (e) {
      Logger.log('  ERROR parsing ' + site.name + ': ' + e.toString());
      siteCounts[site.name] = { error: e.toString(), total_visits: 0,
        screenings_total: 0, randomizations_total: 0, pre_screenings_total: 0,
        screenings_by_protocol: {}, randomizations_by_protocol: {}, pre_screenings_by_protocol: {} };
    }
  }

  // Step 2: write Summary tab
  writeSummaryTab_(siteCounts, pctElapsed, startedAt);
  Logger.log('Summary tab updated.');

  // Step 3: write Behind by COM tab
  writeBehindByComTab_(siteCounts, pctElapsed);
  Logger.log('Behind by COM tab updated.');

  // Step 3b: write per-site detail tabs
  for (const site of SITE_ORDER) {
    if (!SITE_PROTO_GOALS[site]) continue;
    try {
      writeSiteDetailTab_(site, siteCounts[site] || emptyCounts_(), pctElapsed);
    } catch (e) {
      Logger.log('  ERROR writing ' + site + ' detail tab: ' + e.toString());
    }
  }
  Logger.log('All per-site detail tabs updated.');

  // Step 4: update header date stamp
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const summary = ss.getSheetByName('Summary');
  if (summary) {
    summary.getRange('A2').setValue('Report date: ' + formatDate_(startedAt)
      + '    |    Q2 elapsed: ' + (pctElapsed * 100).toFixed(0) + '%'
      + '    |    Last refresh: ' + startedAt.toISOString());
  }

  const dur = (new Date() - startedAt) / 1000;
  Logger.log('Refresh complete in ' + dur.toFixed(1) + 's.');
}

// ===== SITE PARSING =====
function parseSiteDvl_(site) {
  const dvl = SpreadsheetApp.openById(site.fileId);
  const ws = dvl.getSheetByName(site.tab);
  if (!ws) {
    throw new Error('Tab "' + site.tab + '" not found in ' + site.name);
  }

  const lastRow = ws.getLastRow();
  const lastCol = Math.max(ws.getLastColumn(), 10);
  if (lastRow < 3) {
    return emptyCounts_();
  }

  // Bulk-read date, protocol, visit type columns
  const range = ws.getRange(1, 1, lastRow, lastCol).getValues();

  // Find header row (look for "Date" in column C within first 6 rows)
  let headerRow = -1;
  for (let r = 0; r < Math.min(6, range.length); r++) {
    const v = range[r][COL_DATE - 1];
    if (v && v.toString().trim().toLowerCase().startsWith('date')) {
      headerRow = r;
      break;
    }
  }
  if (headerRow === -1) headerRow = 1; // fallback

  // Dedupe by (subject, date) so multi-row events (Fibroscan, Procedure, Echo)
  // for the same subject on the same day count as ONE screening event.
  const allVisitKeys = {};            // {subj|date: true}
  const screenKeys = {};              // {proto|subj|date: true}
  const randKeys = {};
  const preKeys = {};

  for (let r = headerRow + 1; r < range.length; r++) {
    const row = range[r];
    const d = row[COL_DATE - 1];
    if (!(d instanceof Date)) continue;
    if (d < Q2_START_2026 || d > Q2_END_2026) continue;

    const proto = (row[COL_PROTO - 1] || '').toString().trim();
    const vt = (row[COL_VTYPE - 1] || '').toString().trim().toLowerCase();
    const subj = (row[COL_SUBJ - 1] || '').toString().trim();
    if (!proto || !vt) continue;

    const dateStr = Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    allVisitKeys[subj + '|' + dateStr] = true;

    let bucketKeys = null;
    if (SCREENING_TYPES.indexOf(vt) !== -1) bucketKeys = screenKeys;
    else if (RANDOMIZATION_TYPES.indexOf(vt) !== -1) bucketKeys = randKeys;
    else if (PRE_SCREENING_TYPES.indexOf(vt) !== -1) bucketKeys = preKeys;
    if (!bucketKeys) continue;

    const key = proto + '|' + subj + '|' + dateStr;
    bucketKeys[key] = proto;  // store proto value for later aggregation
  }

  // Build counts from deduped keys
  const counts = emptyCounts_();
  counts.total_visits = Object.keys(allVisitKeys).length;
  function aggregate(keys, totalKey, byProtoKey) {
    counts[totalKey] = Object.keys(keys).length;
    const byProto = counts[byProtoKey];
    for (const k in keys) {
      const proto = keys[k];
      byProto[proto] = (byProto[proto] || 0) + 1;
    }
  }
  aggregate(screenKeys, 'screenings_total', 'screenings_by_protocol');
  aggregate(randKeys, 'randomizations_total', 'randomizations_by_protocol');
  aggregate(preKeys, 'pre_screenings_total', 'pre_screenings_by_protocol');
  return counts;
}

function emptyCounts_() {
  return {
    total_visits: 0,
    screenings_total: 0, screenings_by_protocol: {},
    randomizations_total: 0, randomizations_by_protocol: {},
    pre_screenings_total: 0, pre_screenings_by_protocol: {},
  };
}

// ===== MATCHING =====
function matchDvl_(dvlBucket, protoDef) {
  const keys = (protoDef.dvl_keys || []).map(function(k){ return k.toLowerCase(); });
  let total = 0;
  for (const name in dvlBucket) {
    const ln = name.toLowerCase();
    for (let i = 0; i < keys.length; i++) {
      if (ln.indexOf(keys[i]) !== -1) {
        total += dvlBucket[name];
        break;
      }
    }
  }
  return total;
}

// ===== WRITE SUMMARY =====
function writeSummaryTab_(siteCounts, pctElapsed, reportDate) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let ws = ss.getSheetByName('Summary');
  if (!ws) ws = ss.insertSheet('Summary', 0);

  const rows = [];
  let totalPreGoal = 0, totalPreActual = 0;
  let totalScrGoal = 0, totalScrActual = 0;
  let totalRandGoal = 0, totalRandActual = 0;
  let totalVisits = 0;

  for (const site of SITE_ORDER) {
    const meta = SITE_META[site] || {};
    const counts = siteCounts[site] || emptyCounts_();
    const goals = computeSiteGoals_(site);

    const preActual = counts.pre_screenings_total;
    const scrRaw = counts.screenings_total;
    const randRaw = counts.randomizations_total;
    const isSingle = !!meta.single_visit;
    const scrActual = isSingle ? (scrRaw + randRaw) : scrRaw;

    rows.push({
      site: site,
      com: COM_ASSIGN[site] || '',
      preGoal: goals.pre,
      preActual: preActual,
      scrGoal: goals.scr,
      scrActual: scrActual,
      randGoal: goals.rand,
      randActual: isSingle ? '(see scr)' : randRaw,
      totalVisits: counts.total_visits,
      isSingle: isSingle,
      isInactive: (meta.total === 0),
    });

    totalPreGoal += goals.pre;
    totalPreActual += preActual;
    totalScrGoal += goals.scr;
    totalScrActual += scrActual;
    totalRandGoal += goals.rand;
    if (!isSingle) totalRandActual += randRaw;
    totalVisits += counts.total_visits;
  }

  // Title + subtitle in rows 1-2 (preserve formatting if existing)
  ws.getRange('A1').setValue('Q2 2026 Site Performance — Weekly Variance Report');
  ws.getRange('A2').setValue('Report date: ' + formatDate_(reportDate) + '    |    Q2 elapsed: ' + (pctElapsed * 100).toFixed(0) + '%');

  // Row 4: header
  const headers = ['Site','COM','Pre-Scr Goal','Pre-Scr Actual','Pre-Scr Pace',
                   'Screening Goal','Screening Actual','Screening Variance','Screening % to Goal','Screening Pace',
                   'Randomization Goal','Randomization Actual','Randomization Variance','Randomization % to Goal','Randomization Pace',
                   'Total Q2 Visits'];
  ws.getRange(4, 1, 1, headers.length).setValues([headers]);

  // Site rows starting row 5
  const startRow = 5;
  const data = [];
  for (const r of rows) {
    data.push([
      r.site, r.com,
      r.preGoal, r.preActual,
      r.preGoal > 0 ? r.preActual / (r.preGoal * pctElapsed) : '',
      r.scrGoal, r.scrActual,
      r.scrActual - r.scrGoal,
      r.scrGoal > 0 ? r.scrActual / r.scrGoal : '',
      r.scrGoal > 0 ? r.scrActual / (r.scrGoal * pctElapsed) : '',
      r.randGoal, r.randActual,
      r.isSingle ? '' : (r.randActual - r.randGoal),
      (r.isSingle || r.randGoal === 0) ? '' : r.randActual / r.randGoal,
      (r.isSingle || r.randGoal === 0) ? '' : r.randActual / (r.randGoal * pctElapsed),
      r.totalVisits,
    ]);
  }
  // TOTAL row
  data.push([
    'TOTAL', '',
    totalPreGoal, totalPreActual,
    totalPreGoal > 0 ? totalPreActual / (totalPreGoal * pctElapsed) : '',
    totalScrGoal, totalScrActual,
    totalScrActual - totalScrGoal,
    totalScrGoal > 0 ? totalScrActual / totalScrGoal : '',
    totalScrGoal > 0 ? totalScrActual / (totalScrGoal * pctElapsed) : '',
    totalRandGoal, totalRandActual,
    totalRandActual - totalRandGoal,
    totalRandGoal > 0 ? totalRandActual / totalRandGoal : '',
    totalRandGoal > 0 ? totalRandActual / (totalRandGoal * pctElapsed) : '',
    totalVisits,
  ]);

  // Clear old data rows then write
  const lastRow = Math.max(ws.getLastRow(), startRow + data.length);
  ws.getRange(startRow, 1, Math.max(1, lastRow - startRow + 1), headers.length).clearContent();
  ws.getRange(startRow, 1, data.length, headers.length).setValues(data);

  // Number formats: % cols and number cols
  const lastDataRow = startRow + data.length - 1;
  ws.getRange(startRow, 3, data.length, 1).setNumberFormat('#,##0;(#,##0);-');     // pre goal
  ws.getRange(startRow, 4, data.length, 1).setNumberFormat('#,##0;(#,##0);-');
  ws.getRange(startRow, 5, data.length, 1).setNumberFormat('0.0%;(0.0%);-');
  ws.getRange(startRow, 6, data.length, 3).setNumberFormat('#,##0;(#,##0);-');     // scr goal/actual/var
  ws.getRange(startRow, 9, data.length, 2).setNumberFormat('0.0%;(0.0%);-');       // scr % + pace
  ws.getRange(startRow, 11, data.length, 3).setNumberFormat('#,##0;(#,##0);-');    // rand goal/actual/var
  ws.getRange(startRow, 14, data.length, 2).setNumberFormat('0.0%;(0.0%);-');      // rand % + pace
  ws.getRange(startRow, 16, data.length, 1).setNumberFormat('#,##0;(#,##0);-');    // total visits
}

// ===== WRITE BEHIND BY COM =====
function writeBehindByComTab_(siteCounts, pctElapsed) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let ws = ss.getSheetByName('Behind by COM');
  if (!ws) ws = ss.insertSheet('Behind by COM');

  // Group behind-pace items by COM
  const byCom = { 'Cindy Ortega': [], 'Adriana Lagos': [], 'Arman Hossain': [], 'Abid Ahsan': [] };

  for (const site of SITE_ORDER) {
    if (!SITE_PROTO_GOALS[site]) continue;
    const com = COM_ASSIGN[site] || 'Unassigned';
    if (!byCom[com]) byCom[com] = [];
    const counts = siteCounts[site] || emptyCounts_();

    for (const pdef of SITE_PROTO_GOALS[site]) {
      const ptype = pdef.type || 'screening';

      // Screening or Pre-Screening metric
      let actual, metricLabel;
      if (ptype === 'pre-screening') {
        actual = matchDvl_(counts.pre_screenings_by_protocol, pdef);
        metricLabel = 'Pre-Screening';
      } else {
        actual = matchDvl_(counts.screenings_by_protocol, pdef);
        metricLabel = 'Screening';
      }
      if (pdef.scr_goal > 0) {
        const expected = pdef.scr_goal * pctElapsed;
        const pace = actual / expected;
        if (pace < 0.80) {
          byCom[com].push({
            site: site, proto: pdef.proto, pi: pdef.pi || '',
            metric: metricLabel, status: pdef.status || '',
            goal: pdef.scr_goal, actual: actual, expected: expected, pace: pace,
          });
        }
      }

      // Randomization (only for screening-type rows)
      if (ptype === 'screening' && pdef.rand_goal > 0) {
        const ra = matchDvl_(counts.randomizations_by_protocol, pdef);
        const expected = pdef.rand_goal * pctElapsed;
        const pace = ra / expected;
        if (pace < 0.80) {
          byCom[com].push({
            site: site, proto: pdef.proto, pi: pdef.pi || '',
            metric: 'Randomization', status: pdef.status || '',
            goal: pdef.rand_goal, actual: ra, expected: expected, pace: pace,
          });
        }
      }
    }
  }

  // Build rows
  ws.getRange('A1').setValue('Studies Behind Q2 Pace — Grouped by COM');
  ws.getRange('A2').setValue('Pace = Actual / (Goal × ' + (pctElapsed * 100).toFixed(0) + '%). Threshold: <80%.');

  const headers = ['Site','Protocol','PI','Metric','Status','Goal','Actual','Expected by today','Pace'];
  ws.getRange(4, 1, 1, headers.length).setValues([headers]);

  // Clear old content from row 5 down
  const lastRow = Math.max(ws.getLastRow(), 5);
  if (lastRow >= 5) {
    ws.getRange(5, 1, lastRow - 4, headers.length).clearContent();
    // also clear backgrounds
    ws.getRange(5, 1, lastRow - 4, headers.length).setBackground(null);
  }

  const comOrder = ['Cindy Ortega', 'Adriana Lagos', 'Arman Hossain', 'Abid Ahsan'];
  let r = 5;
  for (const com of comOrder) {
    const items = byCom[com] || [];
    if (items.length === 0) continue;
    items.sort(function(a,b){ return a.pace - b.pace; });

    // COM header row (single cell, merged across all columns)
    ws.getRange(r, 1).setValue(com + '  (' + items.length + ' studies behind)');
    ws.getRange(r, 1, 1, headers.length).merge();
    ws.getRange(r, 1).setBackground('#305496').setFontColor('white').setFontWeight('bold');
    r++;

    for (const it of items) {
      ws.getRange(r, 1, 1, headers.length).setValues([[
        it.site, it.proto, it.pi, it.metric, it.status,
        it.goal, it.actual, Math.round(it.expected * 10) / 10, it.pace,
      ]]);
      // Pace cell color
      const paceFill = it.pace < 0.5 ? '#F8CBAD' : '#FFEB9C';
      ws.getRange(r, 9).setBackground(paceFill);
      r++;
    }
    r++; // spacer
  }
  if (r === 5) {
    ws.getRange(5, 1).setValue('No studies below 80% pace this week.');
  }

  // Number formats
  const totalDataRows = r - 5;
  if (totalDataRows > 0) {
    ws.getRange(5, 6, totalDataRows, 3).setNumberFormat('#,##0.0;(#,##0.0);-');
    ws.getRange(5, 9, totalDataRows, 1).setNumberFormat('0.0%;(0.0%);-');
  }
}

// ===== WRITE PER-SITE DETAIL TAB =====
function writeSiteDetailTab_(site, counts, pctElapsed) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  // Tab name in Sheet is the site name truncated to 31 chars (Excel limit, carried over from initial upload)
  const tabName = site.substring(0, 31);
  let ws = ss.getSheetByName(tabName);
  if (!ws) {
    Logger.log('  Site tab not found: ' + tabName + ' — skipping');
    return;
  }

  const goalsDefs = SITE_PROTO_GOALS[site] || [];
  const scrByP = counts.screenings_by_protocol || {};
  const randByP = counts.randomizations_by_protocol || {};
  const preByP = counts.pre_screenings_by_protocol || {};

  // Title + subtitle (preserve formatting)
  ws.getRange('A1').setValue(site + ' — Per-Protocol Q2 2026 Pace (PS / Screening separated)');
  ws.getRange('A2').setValue('COM: ' + (COM_ASSIGN[site] || '') + '    |    Report date: ' + formatDate_(new Date())
    + '    |    Q2 elapsed: ' + (pctElapsed * 100).toFixed(0) + '%');

  // Build data rows
  const rows = [];
  for (const pdef of goalsDefs) {
    const ptype = pdef.type || 'screening';
    const typeLabel = (ptype === 'pre-screening') ? 'PS' : 'SCR';
    const actual = (ptype === 'pre-screening')
      ? matchDvl_(preByP, pdef)
      : matchDvl_(scrByP, pdef);
    const randActual = (ptype === 'screening') ? matchDvl_(randByP, pdef) : null;

    const variance = actual - pdef.scr_goal;
    const pace = (pdef.scr_goal > 0) ? actual / (pdef.scr_goal * pctElapsed) : '';
    const randVar = (ptype === 'screening') ? (randActual - pdef.rand_goal) : '—';
    const randPace = (ptype === 'screening' && pdef.rand_goal > 0)
      ? randActual / (pdef.rand_goal * pctElapsed) : ((ptype === 'screening') ? '' : '—');

    rows.push({
      pdef: pdef, typeLabel: typeLabel, actual: actual, variance: variance, pace: pace,
      randActual: (ptype === 'screening') ? randActual : '—',
      randVar: randVar, randPace: randPace, ptype: ptype,
    });
  }

  // Sort: behind-pace first (lowest numeric pace), then by goal size desc
  rows.sort(function(a, b) {
    const ap = (typeof a.pace === 'number') ? a.pace : 99;
    const bp = (typeof b.pace === 'number') ? b.pace : 99;
    if (ap !== bp) return ap - bp;
    return (b.pdef.scr_goal || 0) - (a.pdef.scr_goal || 0);
  });

  // Header row (row 4)
  const headers = ['Protocol', 'PI', 'Type', 'Status', 'Scr/PS Goal', 'DVL Actual', 'Variance', 'Pace',
                   'Rand Goal', 'Rand Actual (DVL)', 'Rand Variance', 'Rand Pace'];
  ws.getRange(4, 1, 1, headers.length).setValues([headers]);

  // Clear existing data rows
  const lastRow = Math.max(ws.getLastRow(), 5);
  if (lastRow >= 5) {
    ws.getRange(5, 1, lastRow - 4, headers.length).clearContent();
    ws.getRange(5, 1, lastRow - 4, headers.length).setBackground(null);
  }

  // Write rows starting row 5
  const startRow = 5;
  const data = [];
  for (const r of rows) {
    data.push([
      r.pdef.proto, r.pdef.pi || '', r.typeLabel, r.pdef.status || '',
      r.pdef.scr_goal, r.actual, r.variance, r.pace,
      (r.ptype === 'screening') ? r.pdef.rand_goal : '—',
      r.randActual, r.randVar, r.randPace,
    ]);
  }
  if (data.length > 0) {
    ws.getRange(startRow, 1, data.length, headers.length).setValues(data);

    // Number formats
    ws.getRange(startRow, 5, data.length, 3).setNumberFormat('#,##0;(#,##0);-');     // Scr goal/actual/variance
    ws.getRange(startRow, 8, data.length, 1).setNumberFormat('0.0%;(0.0%);-');       // Pace
    ws.getRange(startRow, 11, data.length, 1).setNumberFormat('#,##0;(#,##0);-');    // Rand variance
    ws.getRange(startRow, 12, data.length, 1).setNumberFormat('0.0%;(0.0%);-');      // Rand pace

    // Light-blue background for PS rows
    for (let i = 0; i < rows.length; i++) {
      if (rows[i].ptype === 'pre-screening') {
        ws.getRange(startRow + i, 1, 1, headers.length).setBackground('#EAEEF6');
      }
    }
  }

  // TOTAL row
  const totalRow = startRow + data.length;
  const totalsScrGoal = rows.reduce(function(s,r){ return s + (r.pdef.scr_goal||0); }, 0);
  const totalsActual = rows.reduce(function(s,r){ return s + (r.actual||0); }, 0);
  const totalsRandGoal = rows.reduce(function(s,r){ return s + (r.ptype==='screening' ? (r.pdef.rand_goal||0) : 0); }, 0);
  const totalsRandActual = rows.reduce(function(s,r){ return s + (typeof r.randActual === 'number' ? r.randActual : 0); }, 0);
  ws.getRange(totalRow, 1).setValue('TOTAL');
  ws.getRange(totalRow, 5).setValue(totalsScrGoal);
  ws.getRange(totalRow, 6).setValue(totalsActual);
  ws.getRange(totalRow, 7).setValue(totalsActual - totalsScrGoal);
  ws.getRange(totalRow, 8).setValue(totalsScrGoal > 0 ? totalsActual / (totalsScrGoal * pctElapsed) : '');
  ws.getRange(totalRow, 9).setValue(totalsRandGoal);
  ws.getRange(totalRow, 10).setValue(totalsRandActual);
  ws.getRange(totalRow, 11).setValue(totalsRandActual - totalsRandGoal);
  ws.getRange(totalRow, 12).setValue(totalsRandGoal > 0 ? totalsRandActual / (totalsRandGoal * pctElapsed) : '');
  // Format the total row
  ws.getRange(totalRow, 1, 1, headers.length).setBackground('#D9E1F2').setFontWeight('bold');
  ws.getRange(totalRow, 5, 1, 3).setNumberFormat('#,##0;(#,##0);-');
  ws.getRange(totalRow, 8, 1, 1).setNumberFormat('0.0%;(0.0%);-');
  ws.getRange(totalRow, 9, 1, 3).setNumberFormat('#,##0;(#,##0);-');
  ws.getRange(totalRow, 12, 1, 1).setNumberFormat('0.0%;(0.0%);-');
}

// ===== HELPERS =====
function computePctElapsed_(today) {
  if (today < Q2_START_2026) return 0;
  if (today > Q2_END_2026) return 1;
  const daysElapsed = Math.floor((today - Q2_START_2026) / (1000 * 60 * 60 * 24)) + 1;
  return daysElapsed / DAYS_IN_Q2;
}

function computeSiteGoals_(site) {
  const pdefs = SITE_PROTO_GOALS[site] || [];
  let pre = 0, scr = 0, rand = 0;
  for (const p of pdefs) {
    if (p.type === 'pre-screening') {
      pre += p.scr_goal || 0;
    } else {
      scr += p.scr_goal || 0;
    }
    rand += p.rand_goal || 0;
  }
  return { pre: pre, scr: scr, rand: rand };
}

function formatDate_(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'MMMM d, yyyy');
}

// ===== SITE FILES =====
const SITE_FILES = [
  { name: 'BIRC',                    fileId: '1A_jO2uLl9CYwixJkMl6uIDPTsWdrIwFrhXPMP9sqQjE', tab: '2026 - DVL' },
  { name: 'HRAS',                    fileId: '17bQZDleDGuWb3GGj3f3OoV9mYf7jvfWpeWnzoYi-2FE', tab: '2026 - DVL' },
  { name: 'TARA',                    fileId: '1ZRHdrfYEE7b4d_nx0OZM0wwehuAGEDiSLxDSqRLTJa0', tab: '2026 - DVL' },
  { name: 'Kingsland Pediatrics',    fileId: '1po8yJ0fF0zJlRS6x4LUtb7568tgZYlTFtbdi1hUbxlw', tab: '2026 - DVL' },
  { name: 'RC',                      fileId: '1b9Qh7IzXjPmskPXQFslspu1Q2ZyYYg-s8qqdShhaDMU', tab: '2026 - WVL' },
  { name: 'McAllen',                 fileId: '1ShvkILdU2IXpajChr7Ecq0Bz5emujhxw1hVRSjcSPXU', tab: '2026 - DVL' },
  { name: 'Angiocardiac Care of TX', fileId: '13qWYXJUVjHcyuYdeSLp4fqK6tgJTdjM4A6DmDwN3l-Q', tab: '2026 - DVL' },
  { name: 'Nova Oncology',           fileId: '1qkN_PSBaHbe1Pt4AJn3ateNkhpj5jZ3nw8lvlPg4kok', tab: '2026 - DVL' },
  { name: 'San Antonio',             fileId: '1GGBz4k4GVWbtscPGimCuQou3bD0NctSXOFPS_4XB608', tab: '2026 - DVL' },
  { name: 'Alabama',                 fileId: '1Kq_dEhT1WEiqhjzlYWWrN000tXUfREWY1V6ajts0Ti8', tab: '2026 - DVL' },
  { name: 'Louisiana',               fileId: '1gmWcwoRfLTblpxfm0UFRcCe-7HSFquUg8NJKRR5ckjw', tab: '2026 - DVL' },
  { name: 'Dallas Heart & Vascular', fileId: '1rUyoOskx5cNebzBz_Nell8-mKgeN5E8W_NtSY3v2AY4', tab: '2026 - DVL' },
  { name: 'Mercy Family Clinic',     fileId: '1Yo9DO8Lp6bdfwGD3aoUGN2MpID3B9rFRPXEmf-XSm90', tab: '2026 - DVL' },
  { name: 'Los Angeles',             fileId: '1PWe40UwhgneSCLu6jwmcihAmJ4fzhl9y45rm0jD5sc0', tab: '2026 - DVL' },
  { name: 'RPN',                     fileId: '1AKb7xsjuCaZyEoatoHJc0f2hBvUVXV-VB1RV-5E6uHg', tab: '2026 - DVL' },
  { name: 'Redding',                 fileId: '1QVCeEZjtTSuv2hmGtjH-XYeGnlsZ7axm9uPBhJO2w8w', tab: '2026 - DVL' },
];

const SITE_ORDER = [
  'BIRC', 'HRAS', 'TARA', 'Kingsland Pediatrics', 'RC', 'McAllen',
  'Angiocardiac Care of TX', 'Nova Oncology', 'Alabama', 'Louisiana',
  'Dallas Heart & Vascular', 'Mercy Family Clinic', 'Los Angeles',
  'RPN', 'Redding', 'San Antonio',
];

const SITE_META = {
  'BIRC':                    { single_visit: false, total: 257 },
  'HRAS':                    { single_visit: false, total: 23 },
  'TARA':                    { single_visit: false, total: 27 },
  'Kingsland Pediatrics':    { single_visit: true,  total: 50 },
  'RC':                      { single_visit: false, total: 459 },
  'McAllen':                 { single_visit: false, total: 275 },
  'Angiocardiac Care of TX': { single_visit: false, total: 93 },
  'Nova Oncology':           { single_visit: false, total: 8 },
  'San Antonio':             { single_visit: true,  total: 9 },
  'Alabama':                 { single_visit: true,  total: 12 },
  'Louisiana':               { single_visit: false, total: 0 },
  'Dallas Heart & Vascular': { single_visit: false, total: 132 },
  'Mercy Family Clinic':     { single_visit: false, total: 70 },
  'Los Angeles':             { single_visit: false, total: 27 },
  'RPN':                     { single_visit: false, total: 526 },
  'Redding':                 { single_visit: false, total: 153 },
};

const COM_ASSIGN = {
  'BIRC': 'Cindy Ortega', 'HRAS': 'Cindy Ortega', 'TARA': 'Cindy Ortega',
  'Kingsland Pediatrics': 'Cindy Ortega', 'RC': 'Cindy Ortega',
  'McAllen': 'Adriana Lagos', 'Angiocardiac Care of TX': 'Adriana Lagos',
  'Nova Oncology': 'Adriana Lagos', 'Alabama': 'Adriana Lagos',
  'Louisiana': 'Adriana Lagos', 'San Antonio': 'Adriana Lagos',
  'Mercy Family Clinic': 'Arman Hossain', 'Dallas Heart & Vascular': 'Arman Hossain',
  'Los Angeles': 'Arman Hossain', 'Redding': 'Arman Hossain',
  'RPN': 'Abid Ahsan',
};

// ==== GOALS ====
// Per-site, per-protocol Q2 2026 goals. UPDATE each quarter when goals change.
const SITE_PROTO_GOALS = {
  'BIRC': [
    { proto: 'ABX464-107', pi: 'Maher', status: 'Follow-Up Visits Only', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['ABX464','ABIVAX'] },
    { proto: '1404-0044 - PS', pi: 'Maher', status: 'Active and Enrollable', type: 'pre-screening', scr_goal: 8, rand_goal: 0, dvl_keys: ['1404-0044'] },
    { proto: '1404-0044', pi: 'Maher', status: 'Active and Enrollable', type: 'screening', scr_goal: 6, rand_goal: 4, dvl_keys: ['1404-0044'] },
    { proto: '1404-0064', pi: 'Maher', status: 'Active and Enrollable', type: 'screening', scr_goal: 2, rand_goal: 1, dvl_keys: ['1404-0064'] },
    { proto: 'N1T-MC-MALO - PS', pi: 'Maher', status: 'Active and Enrollable', type: 'pre-screening', scr_goal: 50, rand_goal: 0, dvl_keys: ['MALO','N1T-MC-MALO'] },
    { proto: 'N1T-MC-MALO', pi: 'Maher', status: 'Active and Enrollable', type: 'screening', scr_goal: 30, rand_goal: 4, dvl_keys: ['MALO','N1T-MC-MALO'] },
    { proto: 'NN9931-4553', pi: 'Maher', status: 'Follow-Up Visits Only', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['NN9931-4553'] },
    { proto: 'C5041047', pi: 'Maher', status: 'Active and Enrollable', type: 'screening', scr_goal: 1, rand_goal: 1, dvl_keys: ['C5041047','Pfizer'] },
    { proto: '20230227', pi: 'Azeem', status: 'Active and Enrollable', type: 'screening', scr_goal: 2, rand_goal: 1, dvl_keys: ['20230227','Amgen'] },
    { proto: '20230227 - PS', pi: 'Azeem', status: 'Pending site activation', type: 'pre-screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['20230227','Amgen'] },
    { proto: 'ANT-010', pi: 'Azeem', status: 'Active and Enrollable', type: 'screening', scr_goal: 1, rand_goal: 1, dvl_keys: ['ANT-010'] },
    { proto: 'I8F-MC-GPIJ', pi: 'Azeem', status: 'Follow-Up Visits Only', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['GPIJ'] },
    { proto: 'EX6018-4758', pi: 'Azeem', status: 'Follow-Up Visits Only', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['EX6018-4758'] },
    { proto: 'D6973C00001', pi: 'Dar', status: 'Active and Enrollable', type: 'screening', scr_goal: 6, rand_goal: 3, dvl_keys: ['D6973C00001'] },
    { proto: 'J2A-MC-GZPR', pi: 'Dar', status: 'Active and Enrollable', type: 'screening', scr_goal: 5, rand_goal: 1, dvl_keys: ['GZPR'] },
    { proto: 'D5241C00006', pi: 'Jain', status: 'Active and Enrollable', type: 'screening', scr_goal: 2, rand_goal: 1, dvl_keys: ['D5241C00006','D5989C00001'] },
    { proto: '222714', pi: 'Jain', status: 'Active and Enrollable', type: 'screening', scr_goal: 2, rand_goal: 1, dvl_keys: ['222714'] },
    { proto: 'GB-0895-301', pi: 'Jain', status: 'Active and Enrollable', type: 'screening', scr_goal: 3, rand_goal: 2, dvl_keys: ['GB-0895-301'] },
    { proto: 'D6972C00003', pi: 'Hussain', status: 'Follow-Up Visits Only', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['D6972C00003'] },
    { proto: 'J1I-MC-GZBO', pi: 'Hussain', status: 'Follow-Up Visits Only', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['GZBO'] },
    { proto: 'J2T-MC-KGCE', pi: 'Mui', status: 'Follow-Up Visits Only', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['KGCE'] },
    { proto: 'J2A-MC-GZPT - PS', pi: 'Farheen', status: 'Active and Enrollable', type: 'pre-screening', scr_goal: 20, rand_goal: 0, dvl_keys: ['GZPT'] },
    { proto: 'J2A-MC-GZPT', pi: 'Farheen', status: 'Active and Enrollable', type: 'screening', scr_goal: 13, rand_goal: 6, dvl_keys: ['GZPT'] },
    { proto: 'CPI-818-006', pi: 'Mui', status: 'Active and Enrollable', type: 'screening', scr_goal: 3, rand_goal: 1, dvl_keys: ['CPI-818-006','Corvus'] },
    { proto: '300622', pi: 'Maher', status: 'pending SIV', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['300622'] },
    { proto: '1404-0115', pi: 'Varughese', status: 'pending SIV', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['1404-0115'] },
  ],
  'HRAS': [
    { proto: 'M23-699', pi: 'Farheen', status: 'Follow-Up Visits Only', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['M23-699'] },
    { proto: 'IMO11-247', pi: 'Farheen', status: 'Follow-Up Visits Only', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['IMO11-247','BMS'] },
    { proto: 'I1F-MC-RHDB', pi: 'Farheen', status: 'pending COV', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['RHDB'] },
    { proto: 'I1F-MC-RHDE', pi: 'Farheen', status: 'Active and Enrollable', type: 'screening', scr_goal: 2, rand_goal: 1, dvl_keys: ['RHDE'] },
    { proto: '219240', pi: 'Farheen', status: 'Active and Enrollable', type: 'screening', scr_goal: 1, rand_goal: 0, dvl_keys: ['219240','GSK'] },
    { proto: 'IMVT-1402-2601', pi: 'Farheen', status: 'Follow-Up Visits Only', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['IMVT-1402-2601','IMVT-2601'] },
    { proto: '20230219', pi: 'Farheen', status: 'pending SIV', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['20230219'] },
    { proto: 'C0251006', pi: 'Farheen', status: 'pending SIV', type: 'screening', scr_goal: 1, rand_goal: 0, dvl_keys: ['C0251006'] },
    { proto: 'M25-056', pi: 'Farheen', status: 'pending SIV', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['M25-056'] },
    { proto: 'CDDY391B12201', pi: 'Farheen', status: 'pending SIV', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['CDDY391'] },
  ],
  'TARA': [
    { proto: '20230050 (HZNP-304)', pi: 'Rizvi', status: 'Active and Enrollable', type: 'screening', scr_goal: 0, rand_goal: 3, dvl_keys: ['20230050','HZNP-304'] },
    { proto: 'AB-101-05', pi: 'Rizvi', status: 'Active and Enrollable', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['AB-101-05'] },
    { proto: 'HZNP-DAZ-303', pi: 'Rizvi', status: 'Follow-Up Visits Only', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['HZNP-DAZ-303','DAZ-303'] },
    { proto: 'IMVT-1402-2801', pi: 'Rizvi', status: 'Active and Enrollable', type: 'screening', scr_goal: 4, rand_goal: 2, dvl_keys: ['IMVT-1402-2801','Immunovant'] },
    { proto: 'CVAY736A2301', pi: 'Rizvi', status: 'Follow-Up Visits Only', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['CVAY736A2301'] },
    { proto: 'CVAY736A2301E1', pi: 'Rizvi', status: 'Follow-Up Visits Only', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['CVAY736A2301E1'] },
    { proto: 'CVAY736A22301', pi: 'Rizvi', status: 'pending SIV', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['CVAY736A22301'] },
    { proto: '20220159', pi: 'Rizvi', status: 'pending SIV', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['20220159'] },
    { proto: '20230219 (Gout)', pi: 'Rizvi', status: 'pending SIV', type: 'screening', scr_goal: 2, rand_goal: 2, dvl_keys: ['20230219'] },
    { proto: 'AUR-VCS-2025-01', pi: 'Rizvi', status: 'pending SIV', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['AUR-VCS-2025','Aurinia'] },
    { proto: 'MS504908_0002 LTE', pi: 'Rizvi', status: 'pending SIV', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['MS504908_0002'] },
    { proto: 'MS504908_0008', pi: 'Rizvi', status: 'pending SIV', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['MS504908_0008'] },
  ],
  'Kingsland Pediatrics': [
    { proto: 'CS-1607-01', pi: 'Haider', status: 'Active and Enrollable', type: 'screening', scr_goal: 50, rand_goal: 0, dvl_keys: ['CS-1607-01'] },
  ],
  'RC': [
    { proto: 'ALN-AGT01-008', pi: 'Naqvi', status: 'Active and Enrollable', type: 'screening', scr_goal: 9, rand_goal: 3, dvl_keys: ['ALN-AGT01-008','ALN-AGT'] },
    { proto: 'ALN-AGT01-008 - PS', pi: 'Naqvi', status: 'Active and Enrollable', type: 'pre-screening', scr_goal: 20, rand_goal: 0, dvl_keys: ['ALN-AGT01-008','ALN-AGT'] },
    { proto: '20220196', pi: 'Naqvi', status: 'Active and Enrollable', type: 'screening', scr_goal: 5, rand_goal: 2, dvl_keys: ['20220196'] },
    { proto: '20230227', pi: 'Naqvi', status: 'Active and Enrollable', type: 'screening', scr_goal: 3, rand_goal: 1, dvl_keys: ['20230227'] },
    { proto: '20230227 - PS', pi: 'Naqvi', status: 'Active and Enrollable', type: 'pre-screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['20230227'] },
    { proto: 'D7960C00015 - PS', pi: 'Naqvi', status: 'Active and Enrollable', type: 'pre-screening', scr_goal: 5, rand_goal: 0, dvl_keys: ['D7960C00015'] },
    { proto: 'D7960C00015', pi: 'Naqvi', status: 'Active and Enrollable', type: 'screening', scr_goal: 6, rand_goal: 2, dvl_keys: ['D7960C00015'] },
    { proto: 'CKJX839D12302', pi: 'Naqvi', status: 'Follow-Up Visits Only', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['CKJX839D12302'] },
    { proto: 'J2A-MC-GZPO - P1', pi: 'Gardner', status: 'Follow-Up Visits Only', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['GZPO'] },
    { proto: 'J2A-MC-GZPO - P2', pi: 'Gardner', status: 'Follow-Up Visits Only', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['GZPO'] },
    { proto: '20250036', pi: 'Gardner', status: 'Active and Enrollable', type: 'screening', scr_goal: 20, rand_goal: 7, dvl_keys: ['20250036','AMG 133'] },
    { proto: 'I8F-MC-GPIJ', pi: 'Kuliev', status: 'Follow-Up Visits Only', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['GPIJ'] },
    { proto: 'EX6018-4758', pi: 'Kuliev', status: 'Follow-Up Visits Only', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['EX6018-4758'] },
    { proto: 'J2S-MC-GZMG', pi: 'Lai', status: 'Active and Enrollable', type: 'screening', scr_goal: 9, rand_goal: 1, dvl_keys: ['GZMG'] },
    { proto: '22923', pi: 'Pellicena', status: 'Active and Enrollable', type: 'screening', scr_goal: 2, rand_goal: 1, dvl_keys: ['22923'] },
    { proto: 'J2S-MS-GZMP', pi: 'Kuliev', status: 'Active and Enrollable', type: 'screening', scr_goal: 25, rand_goal: 4, dvl_keys: ['GZMP'] },
    { proto: 'J3L-MC-EZEF (SCR)', pi: 'Naqvi', status: 'Follow-Up Visits Only', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['EZEF'] },
  ],
  'McAllen': [
    { proto: 'NN1436-8182', pi: 'Ortiz', status: 'Active and Enrollable', type: 'screening', scr_goal: 1, rand_goal: 1, dvl_keys: ['NN1436-8182'] },
    { proto: 'NN9838-7910', pi: 'Ortiz', status: 'Selected', type: 'screening', scr_goal: 8, rand_goal: 4, dvl_keys: ['NN9838-7910'] },
    { proto: 'ALN-AGT01-008 (PSCR)', pi: 'Assad-Kottner', status: 'Active and Enrollable', type: 'pre-screening', scr_goal: 20, rand_goal: 0, dvl_keys: ['ALN-AGT01-008','ALN-AGT'] },
    { proto: 'ALN-AGT01-008 (SCR)', pi: 'Assad-Kottner', status: 'Active and Enrollable', type: 'screening', scr_goal: 5, rand_goal: 2, dvl_keys: ['ALN-AGT01-008','ALN-AGT'] },
    { proto: '20220196', pi: 'Assad-Kottner', status: 'Active and Enrollable', type: 'screening', scr_goal: 4, rand_goal: 2, dvl_keys: ['20220196'] },
    { proto: 'D6973C00001', pi: 'Assad-Kottner', status: 'Active and Enrollable', type: 'screening', scr_goal: 5, rand_goal: 2, dvl_keys: ['D6973C00001'] },
    { proto: 'NN9490-8266', pi: 'Assad-Kottner', status: 'Selected', type: 'screening', scr_goal: 3, rand_goal: 1, dvl_keys: ['NN9490-8266'] },
    { proto: 'J20-MC-EKBG', pi: 'Assad-Kottner', status: 'Selected', type: 'screening', scr_goal: 4, rand_goal: 2, dvl_keys: ['EKBG'] },
    { proto: 'J20-MC-EKBG (pscrn)', pi: 'Assad-Kottner', status: 'Selected', type: 'pre-screening', scr_goal: 15, rand_goal: 0, dvl_keys: ['EKBG'] },
    { proto: '20230050 (HZNP-304)', pi: 'Garcia', status: 'Active and Enrollable', type: 'screening', scr_goal: 3, rand_goal: 3, dvl_keys: ['20230050','HZNP-304'] },
    { proto: '1404-0044/64 PSCR', pi: 'Alhalel', status: 'Active and Enrollable', type: 'pre-screening', scr_goal: 5, rand_goal: 0, dvl_keys: ['1404-0044','1404-0064'] },
    { proto: '1404-0044', pi: 'Alhalel', status: 'Active and Enrollable', type: 'screening', scr_goal: 6, rand_goal: 2, dvl_keys: ['1404-0044'] },
    { proto: '1404-0064', pi: 'Alhalel', status: 'Active and Enrollable', type: 'screening', scr_goal: 2, rand_goal: 1, dvl_keys: ['1404-0064'] },
    { proto: '300622', pi: 'Alhalel', status: 'Backup site', type: 'screening', scr_goal: 1, rand_goal: 0, dvl_keys: ['300622'] },
    { proto: 'EoE-201', pi: 'Alhalel', status: 'Active and Enrollable', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['EoE-201'] },
    { proto: 'N1T-MC-MALO (PSCR)', pi: 'Alhalel', status: 'Active and Enrollable', type: 'pre-screening', scr_goal: 8, rand_goal: 0, dvl_keys: ['MALO'] },
    { proto: 'N1T-MC-MALO (SCR)', pi: 'Alhalel', status: 'Active and Enrollable', type: 'screening', scr_goal: 1, rand_goal: 1, dvl_keys: ['MALO'] },
    { proto: 'ANT-010', pi: 'Kanneganti', status: 'Active and Enrollable', type: 'screening', scr_goal: 15, rand_goal: 0, dvl_keys: ['ANT-010'] },
    { proto: 'D7960C00015 PSCR', pi: 'Kanneganti', status: 'Active and Enrollable', type: 'pre-screening', scr_goal: 15, rand_goal: 0, dvl_keys: ['D7960C00015'] },
    { proto: 'D7960C00015', pi: 'Kanneganti', status: 'Active and Enrollable', type: 'screening', scr_goal: 10, rand_goal: 3, dvl_keys: ['D7960C00015'] },
  ],
  'Angiocardiac Care of TX': [
    { proto: 'EX6018-4915', pi: 'Karim', status: 'Active and Enrollable', type: 'screening', scr_goal: 1, rand_goal: 1, dvl_keys: ['EX6018-4915'] },
    { proto: 'CV029-1001', pi: 'Karim', status: 'Active and Enrollable', type: 'screening', scr_goal: 4, rand_goal: 2, dvl_keys: ['CV029-1001'] },
    { proto: '20230227', pi: 'Karim', status: 'Active and Enrollable', type: 'screening', scr_goal: 4, rand_goal: 1, dvl_keys: ['20230227'] },
    { proto: 'D7960C00015', pi: 'Karim', status: 'Active and Enrollable', type: 'screening', scr_goal: 5, rand_goal: 2, dvl_keys: ['D7960C00015'] },
    { proto: 'ALN-AGT01-008 (SCR)', pi: 'Karim', status: 'Active and Enrollable', type: 'screening', scr_goal: 4, rand_goal: 2, dvl_keys: ['ALN-AGT01-008','ALN-AGT'] },
    { proto: 'ALN-AGT01-008 (PSCR)', pi: 'Karim', status: 'Active and Enrollable', type: 'pre-screening', scr_goal: 20, rand_goal: 0, dvl_keys: ['ALN-AGT01-008','ALN-AGT'] },
    { proto: 'NN9490-8266', pi: 'Karim', status: 'Selected', type: 'screening', scr_goal: 3, rand_goal: 1, dvl_keys: ['NN9490-8266'] },
  ],
  'Nova Oncology': [
    { proto: 'J4G-MC-JZVD', pi: 'Abdul-Karim', status: 'Active and Enrollable', type: 'screening', scr_goal: 1, rand_goal: 1, dvl_keys: ['JZVD'] },
    { proto: 'J6M-MC-JSGD', pi: 'Abdul-Karim', status: 'Active and Enrollable', type: 'screening', scr_goal: 1, rand_goal: 1, dvl_keys: ['JSGD'] },
  ],
  'Alabama': [
    { proto: 'VAD0004', pi: 'Malek', status: 'Pending SIV/on hold', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['VAD0004'] },
    { proto: 'PSK05', pi: 'Malek', status: 'Follow ups only', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['PSK05'] },
    { proto: 'CS-1607-01', pi: 'Malek', status: 'Active-PAUSED', type: 'screening', scr_goal: 10, rand_goal: 0, dvl_keys: ['CS-1607-01'] },
  ],
  'Louisiana': [
    { proto: 'J2T-MC-KGBU', pi: 'Connolly', status: 'Active and Enrollable', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['KGBU'] },
    { proto: '218955', pi: 'Connolly', status: 'Follow-Up Visits Only', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['218955'] },
    { proto: 'INS1007-221', pi: 'Connolly', status: 'Follow-Up Visits Only', type: 'screening', scr_goal: 0, rand_goal: 0, dvl_keys: ['INS1007-221'] },
  ],
  'San Antonio': [
    { proto: '20230219 (Gout)', pi: 'Ayala', status: 'Selected', type: 'screening', scr_goal: 2, rand_goal: 1, dvl_keys: ['20230219'] },
    { proto: 'EFC18055', pi: 'Ayala', status: 'Selected', type: 'screening', scr_goal: 4, rand_goal: 1, dvl_keys: ['EFC18055'] },
  ],
  'Mercy Family Clinic': [
    { proto: 'J2V-MC-GZLF (SCR)', pi: 'Azubuike', status: 'Active and Enrollable', type: 'screening', scr_goal: 1, rand_goal: 1, dvl_keys: ['GZLF'] },
    { proto: 'J2V-MC-GZLF (PSCR)', pi: 'Azubuike', status: 'Active and Enrollable', type: 'pre-screening', scr_goal: 9, rand_goal: 0, dvl_keys: ['GZLF'] },
    { proto: 'NN9490-8294', pi: 'Azubuike', status: 'Selected', type: 'screening', scr_goal: 6, rand_goal: 1, dvl_keys: ['NN9490-8294'] },
    { proto: '20230227', pi: 'Afridi', status: 'Active and Enrollable', type: 'screening', scr_goal: 3, rand_goal: 0, dvl_keys: ['20230227'] },
  ],
  'Dallas Heart & Vascular': [
    { proto: 'ALN-AGT01-008 (SCR)', pi: 'Afridi', status: 'Active and Enrollable', type: 'screening', scr_goal: 10, rand_goal: 5, dvl_keys: ['ALN-AGT01-008','ALN-AGT'] },
    { proto: '20230227', pi: 'Afridi', status: 'Active and Enrollable', type: 'screening', scr_goal: 25, rand_goal: 0, dvl_keys: ['20230227'] },
    { proto: 'D6973C00001', pi: 'Afridi', status: 'Active and Enrollable', type: 'screening', scr_goal: 1, rand_goal: 1, dvl_keys: ['D6973C00001'] },
    { proto: 'J2A-MC-GZPL', pi: 'Afridi', status: 'Active and Enrollable', type: 'screening', scr_goal: 5, rand_goal: 1, dvl_keys: ['GZPL'] },
    { proto: 'NN9490-8266', pi: 'Afridi', status: 'Selected', type: 'screening', scr_goal: 2, rand_goal: 0, dvl_keys: ['NN9490-8266'] },
  ],
  'Los Angeles': [
    { proto: 'D6973C00001', pi: 'Ford', status: 'Active and Enrollable', type: 'screening', scr_goal: 2, rand_goal: 1, dvl_keys: ['D6973C00001'] },
    { proto: 'D7960C00015 SCR', pi: 'Ford', status: 'Active and Enrollable', type: 'screening', scr_goal: 6, rand_goal: 2, dvl_keys: ['D7960C00015'] },
    { proto: 'J6E-MC-KWAN', pi: 'Silver', status: 'Active and Enrollable', type: 'screening', scr_goal: 1, rand_goal: 1, dvl_keys: ['KWAN'] },
    { proto: 'J6Z-MC-IIBD', pi: 'Silver', status: 'Selected', type: 'screening', scr_goal: 1, rand_goal: 0, dvl_keys: ['IIBD'] },
  ],
  'RPN': [
    { proto: '20220196', pi: 'A. Hassan', status: 'Active and Enrollable', type: 'screening', scr_goal: 5, rand_goal: 2, dvl_keys: ['20220196'] },
    { proto: '1404-0044', pi: 'A. Hassan', status: 'Active and Enrollable', type: 'screening', scr_goal: 3, rand_goal: 1, dvl_keys: ['1404-0044'] },
    { proto: '1404-0064', pi: 'A. Hassan', status: 'Active and Enrollable', type: 'screening', scr_goal: 1, rand_goal: 0, dvl_keys: ['1404-0064'] },
    { proto: 'NN1436-8182', pi: 'A. Hassan', status: 'Active and Enrollable', type: 'screening', scr_goal: 3, rand_goal: 3, dvl_keys: ['NN1436-8182'] },
    { proto: 'N1T-MC-MALO - PS', pi: 'A. Hassan', status: 'Active and Enrollable', type: 'pre-screening', scr_goal: 50, rand_goal: 0, dvl_keys: ['MALO'] },
    { proto: 'N1T-MC-MALO', pi: 'A. Hassan', status: 'Active and Enrollable', type: 'screening', scr_goal: 20, rand_goal: 3, dvl_keys: ['MALO'] },
    { proto: 'AMG 133 (20250036)', pi: 'A. Hassan', status: 'Selected', type: 'screening', scr_goal: 10, rand_goal: 0, dvl_keys: ['20250036','AMG 133'] },
    { proto: 'J2O-MC-EKBG - PS', pi: 'A. Hassan', status: 'Selected', type: 'pre-screening', scr_goal: 60, rand_goal: 0, dvl_keys: ['EKBG'] },
    { proto: 'J2O-MC-EKBG', pi: 'A. Hassan', status: 'Selected', type: 'screening', scr_goal: 20, rand_goal: 0, dvl_keys: ['EKBG'] },
    { proto: 'IMVT-1402-2502', pi: 'A. Hassan', status: 'Active and Enrollable', type: 'screening', scr_goal: 3, rand_goal: 1, dvl_keys: ['IMVT-1402-2502'] },
    { proto: 'M25-056', pi: 'L. Hassan', status: 'Active and Enrollable', type: 'screening', scr_goal: 2, rand_goal: 1, dvl_keys: ['M25-056'] },
    { proto: 'I1F-MC-RHDE', pi: 'L. Hassan', status: 'Active and Enrollable', type: 'screening', scr_goal: 2, rand_goal: 1, dvl_keys: ['RHDE'] },
    { proto: '20230219', pi: 'L. Hassan', status: 'Selected', type: 'screening', scr_goal: 5, rand_goal: 2, dvl_keys: ['20230219'] },
    { proto: 'D9640C00003', pi: 'L. Hassan', status: 'Active and Enrollable', type: 'screening', scr_goal: 3, rand_goal: 1, dvl_keys: ['D9640C00003'] },
    { proto: 'CIN-102-124 - PS', pi: 'Tajuddin', status: 'Active and Enrollable', type: 'pre-screening', scr_goal: 2, rand_goal: 0, dvl_keys: ['CIN-102-124'] },
    { proto: 'CIN-102-124', pi: 'Tajuddin', status: 'Active and Enrollable', type: 'screening', scr_goal: 3, rand_goal: 1, dvl_keys: ['CIN-102-124'] },
    { proto: 'PRO-00100', pi: 'S. Ali', status: 'Selected', type: 'screening', scr_goal: 5, rand_goal: 2, dvl_keys: ['PRO-00100'] },
    { proto: 'D6973C00001', pi: 'Garg', status: 'Active and Enrollable', type: 'screening', scr_goal: 10, rand_goal: 3, dvl_keys: ['D6973C00001'] },
    { proto: 'J2A-MC-GZPR', pi: 'Garg', status: 'Active and Enrollable', type: 'screening', scr_goal: 6, rand_goal: 1, dvl_keys: ['GZPR'] },
    { proto: 'EoE-201', pi: 'Sarwar/Jiang', status: 'Active and Enrollable', type: 'screening', scr_goal: 4, rand_goal: 1, dvl_keys: ['EoE-201'] },
    { proto: '22923', pi: 'Mohsin', status: 'Active and Enrollable', type: 'screening', scr_goal: 5, rand_goal: 2, dvl_keys: ['22923'] },
    { proto: 'RPL554-CO-212', pi: 'Gupta', status: 'Active and Enrollable', type: 'screening', scr_goal: 5, rand_goal: 1, dvl_keys: ['RPL554'] },
    { proto: 'GB44374', pi: 'Gupta', status: 'Active and Enrollable', type: 'screening', scr_goal: 1, rand_goal: 0, dvl_keys: ['GB44374'] },
    { proto: 'NN9490-8025', pi: 'Gupta', status: 'Selected', type: 'screening', scr_goal: 20, rand_goal: 4, dvl_keys: ['NN9490-8025'] },
    { proto: 'NN9490-8293', pi: 'Gupta', status: 'Selected', type: 'screening', scr_goal: 20, rand_goal: 4, dvl_keys: ['NN9490-8293'] },
  ],
  'Redding': [
    { proto: '20220196', pi: 'M. Khan', status: 'Active and Enrollable', type: 'screening', scr_goal: 12, rand_goal: 7, dvl_keys: ['20220196'] },
    { proto: 'D6402C00012', pi: 'M. Khan', status: 'Active and Enrollable', type: 'screening', scr_goal: 1, rand_goal: 1, dvl_keys: ['D6402C00012'] },
    { proto: 'J2O-MC-EKBG', pi: 'M. Khan', status: 'Active and Enrollable', type: 'screening', scr_goal: 5, rand_goal: 3, dvl_keys: ['EKBG'] },
    { proto: 'J2O-MC-EKBG Prescreening', pi: 'M. Khan', status: 'Active and Enrollable', type: 'pre-screening', scr_goal: 15, rand_goal: 0, dvl_keys: ['EKBG'] },
    { proto: 'J2A-MC-GZPR', pi: 'M. Khan', status: 'Active and Enrollable', type: 'screening', scr_goal: 8, rand_goal: 2, dvl_keys: ['GZPR'] },
    { proto: 'ANT-010', pi: 'A. Khan', status: 'Active and Enrollable', type: 'screening', scr_goal: 3, rand_goal: 1, dvl_keys: ['ANT-010'] },
  ],
};
