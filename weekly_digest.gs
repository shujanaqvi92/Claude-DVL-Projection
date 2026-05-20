/**
 * Q2 2026 Weekly Variance Digest — Google Apps Script
 *
 * Reads the Summary and Behind by COM tabs of this sheet and emails a digest
 * to the recipients configured on the 'Config' tab.
 *
 * SETUP (one-time, in this Apps Script editor):
 *   1. Paste this code into the Apps Script editor (Extensions → Apps Script)
 *   2. Save (Ctrl+S). Name the project "Weekly Digest".
 *   3. Click "Run" on sendWeeklyDigest the first time — Google will ask you to authorize Gmail access. Approve.
 *   4. To set the Monday-morning trigger:
 *        - Click the clock icon in the left sidebar (Triggers)
 *        - + Add Trigger
 *        - Function: sendWeeklyDigest
 *        - Deployment: Head
 *        - Event source: Time-driven
 *        - Type: Week timer
 *        - Day: Monday
 *        - Hour: 7am – 8am
 *        - Save (Google may ask you to authorize again)
 *
 * RECIPIENTS:
 *   Edit the 'Config' tab in the spreadsheet. The script reads:
 *     - B1: comma-separated 'To' recipients
 *     - B2: comma-separated 'Cc' recipients (optional)
 *   If 'Config' tab doesn't exist, the script creates it on first run with
 *   only your email in the To field.
 */

const SUMMARY_TAB = 'Summary';
const BEHIND_TAB = 'Behind by COM';
const CONFIG_TAB = 'Config';

const PACE_RED_THRESHOLD = 0.80;
const PACE_YELLOW_THRESHOLD = 1.00;

// Only protocols with this status are included in the per-COM behind-pace emails
const ACTIVE_STATUS = 'active and enrollable';   // case-insensitive match

// COMs and their assigned sites — must match SITE_PROTO_GOALS in weekly_refresh.gs
const COM_SITES = {
  'Cindy Ortega':   ['BIRC', 'HRAS', 'TARA', 'Kingsland Pediatrics', 'RC'],
  'Adriana Lagos':  ['McAllen', 'Angiocardiac Care of TX', 'Nova Oncology', 'Alabama', 'Louisiana', 'San Antonio'],
  'Arman Hossain':  ['Mercy Family Clinic', 'Dallas Heart & Vascular', 'Los Angeles', 'Redding'],
  'Abid Ahsan':     ['RPN'],
};

function sendWeeklyDigest() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const config = readConfig_(ss);
  if (!config.to || config.to.length === 0) {
    Logger.log('No recipients configured. Edit the Config tab to set recipients.');
    return;
  }

  const summary = readSummary_(ss);
  const behind = readBehindByCom_(ss);

  const html = buildHtmlBody_(ss, summary, behind);
  const subject = `Q2 2026 Site Performance — Week ending ${formatDate_(new Date())}`;

  MailApp.sendEmail({
    to: config.to.join(','),
    cc: config.cc.length ? config.cc.join(',') : undefined,
    subject: subject,
    htmlBody: html,
    body: 'Your email client doesn\'t support HTML. Open the linked Google Sheet for the full report.',
  });
  Logger.log('Sent to ' + config.to.join(', '));
}

function readConfig_(ss) {
  let sheet = ss.getSheetByName(CONFIG_TAB);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG_TAB);
    // Network digest (sendWeeklyDigest) recipients
    sheet.getRange('A1').setValue('Network digest — To:');
    sheet.getRange('B1').setValue('shuja@biopharmainfo.net');
    sheet.getRange('A2').setValue('Network digest — Cc:');
    sheet.getRange('B2').setValue('');
    // Per-COM digest (sendComDigests) recipients
    sheet.getRange('A4').setValue('Per-COM digest routing — leave blank to skip a COM');
    sheet.getRange('A4').setFontWeight('bold');
    sheet.getRange('A5').setValue('Cindy Ortega email:');
    sheet.getRange('B5').setValue('');
    sheet.getRange('A6').setValue('Adriana Lagos email:');
    sheet.getRange('B6').setValue('');
    sheet.getRange('A7').setValue('Arman Hossain email:');
    sheet.getRange('B7').setValue('');
    sheet.getRange('A8').setValue('Abid Ahsan email:');
    sheet.getRange('B8').setValue('');
    sheet.getRange('A9').setValue('Jaime (CC on COM emails, TO on leadership digest):');
    sheet.getRange('B9').setValue('');
    sheet.getRange('A10').setValue('Shuja (Bcc on all COM emails):');
    sheet.getRange('B10').setValue('shuja@biopharmainfo.net');
    sheet.getRange('A11').setValue('Aryn (TO on leadership digest):');
    sheet.getRange('B11').setValue('');
    sheet.getRange('A13').setValue('Notes:');
    sheet.getRange('B13').setValue('Per-COM emails only send when a COM has at least one behind-pace Active+Enrollable protocol. Leadership digest goes to Jaime+Aryn.');
    sheet.setColumnWidth(1, 280);
    sheet.setColumnWidth(2, 400);
  }
  const toStr = sheet.getRange('B1').getValue().toString();
  const ccStr = sheet.getRange('B2').getValue().toString();
  return {
    to: toStr.split(/[,;]+/).map(s => s.trim()).filter(s => s.length > 0),
    cc: ccStr.split(/[,;]+/).map(s => s.trim()).filter(s => s.length > 0),
    coms: {
      'Cindy Ortega':  sheet.getRange('B5').getValue().toString().trim(),
      'Adriana Lagos': sheet.getRange('B6').getValue().toString().trim(),
      'Arman Hossain': sheet.getRange('B7').getValue().toString().trim(),
      'Abid Ahsan':    sheet.getRange('B8').getValue().toString().trim(),
    },
    jaime: sheet.getRange('B9').getValue().toString().trim(),
    shuja_bcc: sheet.getRange('B10').getValue().toString().trim(),
    aryn: sheet.getRange('B11').getValue().toString().trim(),
  };
}

function readSummary_(ss) {
  const sheet = ss.getSheetByName(SUMMARY_TAB);
  if (!sheet) return { rows: [], totals: null };
  const lastRow = sheet.getLastRow();
  const data = sheet.getRange(4, 1, lastRow - 3, 16).getValues();
  const headers = data[0];
  const sites = [];
  let totals = null;
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const siteName = row[0];
    if (!siteName) continue;
    const rec = {
      site: siteName,
      com: row[1],
      preGoal: numOrZero_(row[2]),
      preActual: numOrZero_(row[3]),
      prePace: numOrNull_(row[4]),
      scrGoal: numOrZero_(row[5]),
      scrActual: numOrZero_(row[6]),
      scrPace: numOrNull_(row[9]),
      randGoal: numOrZero_(row[10]),
      randActual: row[11],   // can be '(see scr)' for single-visit
      randPace: numOrNull_(row[14]),
      totalVisits: numOrZero_(row[15]),
    };
    if (siteName === 'TOTAL') {
      totals = rec;
    } else {
      sites.push(rec);
    }
  }
  return { rows: sites, totals: totals };
}

function readBehindByCom_(ss) {
  const sheet = ss.getSheetByName(BEHIND_TAB);
  if (!sheet) return {};
  const lastRow = sheet.getLastRow();
  if (lastRow < 5) return {};
  const data = sheet.getRange(4, 1, lastRow - 3, 9).getValues();
  const sections = {};
  let currentCom = null;
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const col1 = (row[0] || '').toString();
    if (!col1) continue;
    // COM section headers look like "Cindy Ortega  (5 studies behind)"
    const comMatch = col1.match(/^(.+?)\s+\(\d+ studies behind\)/);
    if (comMatch) {
      currentCom = comMatch[1].trim();
      sections[currentCom] = [];
      continue;
    }
    if (!currentCom) continue;
    // Data row: Site | Protocol | PI | Metric | Status | Goal | Actual | Expected | Pace
    if (row[3]) {  // Has a Metric value
      sections[currentCom].push({
        site: row[0], proto: row[1], pi: row[2],
        metric: row[3], status: row[4],
        goal: row[5], actual: row[6], expected: row[7], pace: row[8],
      });
    }
  }
  return sections;
}

function buildHtmlBody_(ss, summary, behind) {
  const reportDate = formatDate_(new Date());
  const sheetUrl = ss.getUrl();

  const css = `
    body { font-family: Arial, sans-serif; color: #222; }
    h2 { color: #1F4E78; border-bottom: 2px solid #1F4E78; padding-bottom: 4px; }
    h3 { color: #305496; margin-top: 24px; }
    table { border-collapse: collapse; width: 100%; font-size: 13px; }
    th, td { border: 1px solid #BFBFBF; padding: 6px 8px; text-align: right; }
    th { background: #1F4E78; color: white; text-align: center; }
    td.site { text-align: left; }
    td.com { text-align: left; font-style: italic; color: #666; }
    .red { background: #F8CBAD; }
    .yellow { background: #FFEB9C; }
    .green { background: #C6EFCE; }
    .single { background: #FFF2CC; }
    .behind-table { font-size: 12px; }
    .com-header { background: #305496; color: white; padding: 8px 12px; font-weight: bold; margin-top: 16px; }
    p.note { color: #666; font-size: 12px; }
    .footer { margin-top: 24px; padding-top: 12px; border-top: 1px solid #ccc; font-size: 12px; color: #666; }
  `;

  let html = `<html><head><style>${css}</style></head><body>`;
  html += `<h2>Q2 2026 Site Performance — Week ending ${reportDate}</h2>`;
  html += `<p>Full report: <a href="${sheetUrl}">${ss.getName()}</a></p>`;

  // Network summary table
  html += `<h3>Network Summary</h3>`;
  html += `<table><thead><tr>
    <th>Site</th><th>COM</th>
    <th>Scr Goal</th><th>Scr Actual</th><th>Scr Pace</th>
    <th>Rand Goal</th><th>Rand Actual</th><th>Rand Pace</th>
    <th>Total Q2</th>
  </tr></thead><tbody>`;

  for (const r of summary.rows) {
    const isSingle = (r.randActual === '(see scr)' || r.randActual === 'see scr');
    html += `<tr${isSingle ? ' class="single"' : ''}>`;
    html += `<td class="site">${escapeHtml_(r.site)}</td>`;
    html += `<td class="com">${escapeHtml_(r.com)}</td>`;
    html += `<td>${fmtNum_(r.scrGoal)}</td>`;
    html += `<td>${fmtNum_(r.scrActual)}${isSingle ? ' <span style="font-size:10px;color:#999;">(S+R)</span>' : ''}</td>`;
    html += paceCell_(r.scrPace);
    html += `<td>${fmtNum_(r.randGoal)}</td>`;
    html += `<td>${isSingle ? '—' : fmtNum_(r.randActual)}</td>`;
    html += `<td>${isSingle ? '—' : paceCellInner_(r.randPace)}</td>`;
    html += `<td>${fmtNum_(r.totalVisits)}</td>`;
    html += `</tr>`;
  }

  if (summary.totals) {
    const t = summary.totals;
    html += `<tr style="background:#D9E1F2;font-weight:bold;">
      <td class="site">TOTAL</td><td></td>
      <td>${fmtNum_(t.scrGoal)}</td>
      <td>${fmtNum_(t.scrActual)}</td>
      ${paceCell_(t.scrPace)}
      <td>${fmtNum_(t.randGoal)}</td>
      <td>${fmtNum_(t.randActual)}</td>
      ${paceCell_(t.randPace)}
      <td>${fmtNum_(t.totalVisits)}</td>
    </tr>`;
  }
  html += `</tbody></table>`;

  // Behind by COM
  html += `<h3>Studies Behind Pace (<80%) — by COM</h3>`;
  const comOrder = ['Cindy Ortega', 'Adriana Lagos', 'Arman Hossain', 'Abid Ahsan'];
  let anyBehind = false;
  for (const com of comOrder) {
    const items = behind[com];
    if (!items || items.length === 0) continue;
    anyBehind = true;
    html += `<div class="com-header">${escapeHtml_(com)} — ${items.length} studies behind</div>`;
    html += `<table class="behind-table"><thead><tr>
      <th>Site</th><th>Protocol</th><th>PI</th><th>Metric</th><th>Status</th>
      <th>Goal</th><th>Actual</th><th>Expected by today</th><th>Pace</th>
    </tr></thead><tbody>`;
    items.sort((a, b) => (a.pace || 0) - (b.pace || 0));
    for (const it of items) {
      html += `<tr>
        <td class="site">${escapeHtml_(it.site)}</td>
        <td class="site">${escapeHtml_(it.proto)}</td>
        <td class="com">${escapeHtml_(it.pi)}</td>
        <td class="site">${escapeHtml_(it.metric)}</td>
        <td class="com">${escapeHtml_(it.status)}</td>
        <td>${fmtNum_(it.goal)}</td>
        <td>${fmtNum_(it.actual)}</td>
        <td>${fmtNum1_(it.expected)}</td>
        ${paceCell_(it.pace)}
      </tr>`;
    }
    html += `</tbody></table>`;
  }
  if (!anyBehind) {
    html += `<p>No studies below 80% pace this week. 🎉</p>`;
  }

  html += `<div class="footer">
    <p>This digest is generated weekly from the live variance report.
    To change recipients, edit cells B1 (To) and B2 (Cc) on the <strong>Config</strong> tab of the
    <a href="${sheetUrl}">Sheet</a>.</p>
    <p>Pace = Actual ÷ (Goal × % of Q2 elapsed). Red &lt;80%, Yellow 80–99%, Green ≥100%.</p>
  </div>`;
  html += `</body></html>`;
  return html;
}

// ===== helpers =====

function numOrZero_(v) {
  if (v === null || v === undefined || v === '') return 0;
  const n = Number(v);
  return isNaN(n) ? 0 : n;
}
function numOrNull_(v) {
  if (v === null || v === undefined || v === '') return null;
  const n = Number(v);
  return isNaN(n) ? null : n;
}
function fmtNum_(v) {
  if (v === null || v === undefined || v === '') return '—';
  if (typeof v === 'string') return v;
  const n = Number(v);
  if (isNaN(n)) return v;
  return Math.round(n).toLocaleString();
}
function fmtNum1_(v) {
  if (v === null || v === undefined || v === '') return '—';
  const n = Number(v);
  if (isNaN(n)) return v;
  return n.toFixed(1);
}
function fmtPct_(v) {
  if (v === null || v === undefined) return '—';
  return (v * 100).toFixed(0) + '%';
}
function paceCell_(p) {
  if (p === null || p === undefined) return `<td>—</td>`;
  const cls = p < PACE_RED_THRESHOLD ? 'red' : (p < PACE_YELLOW_THRESHOLD ? 'yellow' : 'green');
  return `<td class="${cls}">${fmtPct_(p)}</td>`;
}
function paceCellInner_(p) {
  if (p === null || p === undefined) return '—';
  const cls = p < PACE_RED_THRESHOLD ? 'red' : (p < PACE_YELLOW_THRESHOLD ? 'yellow' : 'green');
  return `<span style="display:inline-block;padding:2px 6px;border-radius:3px;background:${cls === 'red' ? '#F8CBAD' : cls === 'yellow' ? '#FFEB9C' : '#C6EFCE'};">${fmtPct_(p)}</span>`;
}
function formatDate_(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}
function escapeHtml_(s) {
  if (s === null || s === undefined) return '';
  return s.toString()
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}


// =============================================================================
// PER-COM DIGEST — sends 4 personalized emails focused on behind-pace
// Active and Enrollable protocols. Jaime (recruitment manager) is CC'd on all.
// =============================================================================
function sendComDigests() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const config = readConfig_(ss);

  // SITE_PROTO_GOALS lives in weekly_refresh.gs — accessible in the same project
  if (typeof SITE_PROTO_GOALS === 'undefined') {
    Logger.log('ERROR: SITE_PROTO_GOALS not found. Ensure weekly_refresh.gs is in the same project.');
    return;
  }

  const pctElapsed = computePctElapsed_for_digest_(new Date());

  // For each protocol on each site under each COM:
  //   - Filter to status = "Active and Enrollable"
  //   - Compute pace using values pulled from the refreshed Summary/per-site tabs
  //     OR (preferred) recompute from goals + DVL counts using the latest refresh data
  //
  // Simplest and most reliable: re-read the Behind by COM tab which already has
  // the deduped, per-protocol behind-pace items. Then filter to Active+Enrollable.
  const behindBySection = readBehindByCom_(ss);

  let sentCount = 0;
  for (const com in COM_SITES) {
    const toEmail = config.coms[com];
    if (!toEmail) {
      Logger.log('  Skipping ' + com + ': no email configured.');
      continue;
    }
    const sites = COM_SITES[com];

    // Pull items for this COM from Behind by COM tab, then filter to Active and Enrollable
    const allComItems = behindBySection[com] || [];
    const activeItems = allComItems.filter(function(item) {
      return (item.status || '').toString().trim().toLowerCase() === ACTIVE_STATUS;
    });

    // Also build a per-site rollup of how each of their sites is doing
    const siteRollup = buildSiteRollupForCom_(ss, sites);

    const html = buildComDigestHtml_(com, sites, activeItems, siteRollup, pctElapsed, ss);

    const subject = 'Site Variance Report — ' + com + ' (Week ending ' + formatDate_(new Date()) + ')';

    const opts = { htmlBody: html, body: 'Your email client does not support HTML. Open the linked Google Sheet for the full report.' };
    if (config.jaime) opts.cc = config.jaime;
    if (config.shuja_bcc) opts.bcc = config.shuja_bcc;

    MailApp.sendEmail(toEmail, subject, opts.body, opts);
    Logger.log('Sent to ' + com + ' (' + toEmail + ')' +
      (config.jaime ? ' Cc: ' + config.jaime : '') +
      ' — ' + activeItems.length + ' behind items');
    sentCount++;
  }
  Logger.log('sendComDigests complete: ' + sentCount + ' emails sent.');
}

function buildSiteRollupForCom_(ss, sites) {
  // Read Summary tab and pick out just these sites' rollups
  const sheet = ss.getSheetByName(SUMMARY_TAB);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  const data = sheet.getRange(5, 1, Math.max(1, lastRow - 4), 16).getValues();
  const result = [];
  const wanted = {};
  for (const s of sites) wanted[s] = true;
  for (const row of data) {
    if (wanted[row[0]]) {
      result.push({
        site: row[0],
        preGoal: row[2], preActual: row[3], prePace: row[4],
        scrGoal: row[5], scrActual: row[6], scrPace: row[9],
        randGoal: row[10], randActual: row[11], randPace: row[14],
        totalVisits: row[15],
      });
    }
  }
  return result;
}

function buildComDigestHtml_(com, sites, activeItems, siteRollup, pctElapsed, ss) {
  const reportDate = formatDate_(new Date());
  const sheetUrl = ss.getUrl();

  const css = ''
    + 'body { font-family: Arial, sans-serif; color: #222; }'
    + 'h2 { color: #1F4E78; border-bottom: 2px solid #1F4E78; padding-bottom: 4px; }'
    + 'h3 { color: #305496; margin-top: 24px; }'
    + 'table { border-collapse: collapse; width: 100%; font-size: 13px; }'
    + 'th, td { border: 1px solid #BFBFBF; padding: 6px 8px; text-align: right; }'
    + 'th { background: #1F4E78; color: white; text-align: center; }'
    + 'td.left { text-align: left; }'
    + '.red { background: #F8CBAD; }'
    + '.yellow { background: #FFEB9C; }'
    + '.green { background: #C6EFCE; }'
    + 'p.note { color: #666; font-size: 12px; }'
    + '.footer { margin-top: 24px; padding-top: 12px; border-top: 1px solid #ccc; font-size: 12px; color: #666; }';

  let html = '<html><head><style>' + css + '</style></head><body>';
  html += '<h2>Site Variance — ' + escapeHtml_(com) + ' (Week ending ' + reportDate + ')</h2>';
  html += '<p>Sites under your management: <strong>' + sites.join(', ') + '</strong></p>';
  html += '<p>Full live report: <a href="' + sheetUrl + '">' + escapeHtml_(ss.getName()) + '</a></p>';

  // Section 1: Per-site rollup (Active + Enrollable only — for context)
  html += '<h3>Your sites at a glance</h3>';
  html += '<table><thead><tr>'
    + '<th>Site</th>'
    + '<th>Pre-Scr Goal</th><th>Pre-Scr Actual</th><th>Pre-Scr Pace</th>'
    + '<th>Scr Goal</th><th>Scr Actual</th><th>Scr Pace</th>'
    + '<th>Rand Goal</th><th>Rand Actual</th><th>Rand Pace</th>'
    + '<th>Total Q2</th>'
    + '</tr></thead><tbody>';
  for (const r of siteRollup) {
    html += '<tr>'
      + '<td class="left">' + escapeHtml_(r.site) + '</td>'
      + '<td>' + fmtNum_(r.preGoal) + '</td><td>' + fmtNum_(r.preActual) + '</td>'
      + paceCell_(r.prePace)
      + '<td>' + fmtNum_(r.scrGoal) + '</td><td>' + fmtNum_(r.scrActual) + '</td>'
      + paceCell_(r.scrPace)
      + '<td>' + fmtNum_(r.randGoal) + '</td><td>' + fmtNum_(r.randActual) + '</td>'
      + paceCell_(r.randPace)
      + '<td>' + fmtNum_(r.totalVisits) + '</td>'
      + '</tr>';
  }
  html += '</tbody></table>';

  // Section 2: Behind-pace Active + Enrollable protocols
  html += '<h3>Active &amp; Enrollable Studies Behind Pace (&lt; 80%)</h3>';
  if (activeItems.length === 0) {
    html += '<p style="background:#C6EFCE; padding:10px; border-radius:4px;">'
      + 'All your active &amp; enrollable studies are on pace this week. 🎉</p>';
  } else {
    // Group by site
    const bySite = {};
    for (const it of activeItems) {
      if (!bySite[it.site]) bySite[it.site] = [];
      bySite[it.site].push(it);
    }
    for (const site of sites) {
      const items = bySite[site];
      if (!items || items.length === 0) continue;
      html += '<h4 style="margin-top:18px; color:#1F4E78;">' + escapeHtml_(site) + ' — ' + items.length + ' behind</h4>';
      html += '<table><thead><tr>'
        + '<th>Protocol</th><th>PI</th><th>Metric</th><th>Goal</th><th>Actual</th>'
        + '<th>Expected by today</th><th>Pace</th>'
        + '</tr></thead><tbody>';
      items.sort(function(a,b){ return (a.pace||0) - (b.pace||0); });
      for (const it of items) {
        html += '<tr>'
          + '<td class="left">' + escapeHtml_(it.proto) + '</td>'
          + '<td class="left">' + escapeHtml_(it.pi) + '</td>'
          + '<td class="left">' + escapeHtml_(it.metric) + '</td>'
          + '<td>' + fmtNum_(it.goal) + '</td>'
          + '<td>' + fmtNum_(it.actual) + '</td>'
          + '<td>' + fmtNum1_(it.expected) + '</td>'
          + paceCell_(it.pace)
          + '</tr>';
      }
      html += '</tbody></table>';
    }
  }

  html += '<div class="footer">'
    + '<p>This digest covers only protocols with status = "Active and Enrollable". '
    + 'Follow-Up Visits Only, pending SIV/COV, Selected, Paused, and other non-active studies are excluded from the behind-pace section.</p>'
    + '<p>Pace = Actual ÷ (Goal × ' + (pctElapsed * 100).toFixed(0) + '% of Q2 elapsed). Red &lt;50%, Yellow 50–79%, Green ≥100%.</p>'
    + '<p>Generated automatically from the live variance report. Questions or adjustments — message Shuja.</p>'
    + '</div></body></html>';
  return html;
}

function computePctElapsed_for_digest_(today) {
  const start = new Date(2026, 3, 1);
  const end = new Date(2026, 5, 30);
  if (today < start) return 0;
  if (today > end) return 1;
  const days = Math.floor((today - start) / (1000 * 60 * 60 * 24)) + 1;
  return days / 91;
}


// =============================================================================
// LEADERSHIP DIGEST — concise network-wide behind-pace summary for Jaime + Aryn.
// Active and Enrollable studies only, grouped by COM, sorted by pace.
// =============================================================================
function sendLeadershipDigest() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const config = readConfig_(ss);

  const recipients = [];
  if (config.jaime) recipients.push(config.jaime);
  if (config.aryn)  recipients.push(config.aryn);
  if (recipients.length === 0) {
    Logger.log('No leadership recipients configured. Set Jaime (B9) and/or Aryn (B11) on Config tab.');
    return;
  }

  const summary = readSummary_(ss);
  const behind = readBehindByCom_(ss);

  // Filter to Active and Enrollable only, and count per COM
  const byCom = {};
  let totalBehind = 0;
  for (const com in COM_SITES) {
    const items = (behind[com] || []).filter(function(it) {
      return (it.status || '').toString().trim().toLowerCase() === ACTIVE_STATUS;
    });
    items.sort(function(a, b) { return (a.pace || 0) - (b.pace || 0); });
    byCom[com] = items;
    totalBehind += items.length;
  }

  const html = buildLeadershipHtml_(ss, summary, byCom, totalBehind);
  const subject = 'Q2 2026 Network Behind-Pace Summary — Week ending ' + formatDate_(new Date())
    + ' (' + totalBehind + ' studies behind)';

  const opts = {
    htmlBody: html,
    body: 'Your email client does not support HTML. Open the linked Google Sheet for the full report.',
  };
  if (config.shuja_bcc) opts.bcc = config.shuja_bcc;

  MailApp.sendEmail(recipients.join(','), subject, opts.body, opts);
  Logger.log('Leadership digest sent to ' + recipients.join(', ')
    + (config.shuja_bcc ? ' Bcc: ' + config.shuja_bcc : '')
    + ' — ' + totalBehind + ' behind items network-wide');
}

function buildLeadershipHtml_(ss, summary, byCom, totalBehind) {
  const reportDate = formatDate_(new Date());
  const sheetUrl = ss.getUrl();
  const t = summary.totals || {};

  const css = ''
    + 'body { font-family: Arial, sans-serif; color: #222; max-width: 900px; }'
    + 'h2 { color: #1F4E78; border-bottom: 2px solid #1F4E78; padding-bottom: 4px; margin-bottom: 6px; }'
    + 'h3 { color: #305496; margin-top: 22px; margin-bottom: 6px; }'
    + 'table { border-collapse: collapse; width: 100%; font-size: 13px; margin-top: 4px; }'
    + 'th, td { border: 1px solid #BFBFBF; padding: 5px 8px; text-align: right; }'
    + 'th { background: #1F4E78; color: white; text-align: center; }'
    + 'td.left { text-align: left; }'
    + '.red { background: #F8CBAD; }'
    + '.yellow { background: #FFEB9C; }'
    + '.green { background: #C6EFCE; }'
    + '.summary-table th { background: #305496; }'
    + '.summary-table td.metric { background: #D9E1F2; font-weight: bold; text-align: left; }'
    + '.com-header { background: #305496; color: white; padding: 6px 10px; font-weight: bold; margin-top: 16px; border-radius: 3px; }'
    + '.footer { margin-top: 24px; padding-top: 12px; border-top: 1px solid #ccc; font-size: 12px; color: #666; }';

  let html = '<html><head><style>' + css + '</style></head><body>';
  html += '<h2>Network Behind-Pace Summary — Week ending ' + reportDate + '</h2>';
  html += '<p style="margin-top:0;color:#666;font-size:13px;">'
    + '<strong>' + totalBehind + '</strong> Active &amp; Enrollable studies behind 80% pace across the network. '
    + 'Full live report: <a href="' + sheetUrl + '">' + escapeHtml_(ss.getName()) + '</a></p>';

  // Network totals (compact)
  html += '<h3>Network at a glance</h3>';
  html += '<table class="summary-table"><thead><tr>'
    + '<th>Metric</th><th>Goal</th><th>Actual</th><th>Pace</th>'
    + '</tr></thead><tbody>';
  html += '<tr><td class="metric">Pre-Screenings</td>'
    + '<td>' + fmtNum_(t.preGoal) + '</td><td>' + fmtNum_(t.preActual) + '</td>'
    + paceCell_(t.prePace) + '</tr>';
  html += '<tr><td class="metric">Screenings</td>'
    + '<td>' + fmtNum_(t.scrGoal) + '</td><td>' + fmtNum_(t.scrActual) + '</td>'
    + paceCell_(t.scrPace) + '</tr>';
  html += '<tr><td class="metric">Randomizations</td>'
    + '<td>' + fmtNum_(t.randGoal) + '</td><td>' + fmtNum_(t.randActual) + '</td>'
    + paceCell_(t.randPace) + '</tr>';
  html += '</tbody></table>';

  // Behind by COM
  html += '<h3>Studies Behind Pace (&lt;80%) — by COM</h3>';
  if (totalBehind === 0) {
    html += '<p style="background:#C6EFCE; padding:12px; border-radius:4px;">'
      + 'No Active &amp; Enrollable studies are behind pace this week across the network. 🎉</p>';
  } else {
    const comOrder = ['Cindy Ortega', 'Adriana Lagos', 'Arman Hossain', 'Abid Ahsan'];
    for (const com of comOrder) {
      const items = byCom[com] || [];
      if (items.length === 0) continue;
      html += '<div class="com-header">' + escapeHtml_(com) + ' — ' + items.length + ' behind</div>';
      html += '<table><thead><tr>'
        + '<th>Site</th><th>Protocol</th><th>PI</th><th>Metric</th>'
        + '<th>Goal</th><th>Actual</th><th>Expected</th><th>Pace</th>'
        + '</tr></thead><tbody>';
      for (const it of items) {
        html += '<tr>'
          + '<td class="left">' + escapeHtml_(it.site) + '</td>'
          + '<td class="left">' + escapeHtml_(it.proto) + '</td>'
          + '<td class="left">' + escapeHtml_(it.pi) + '</td>'
          + '<td class="left">' + escapeHtml_(it.metric) + '</td>'
          + '<td>' + fmtNum_(it.goal) + '</td>'
          + '<td>' + fmtNum_(it.actual) + '</td>'
          + '<td>' + fmtNum1_(it.expected) + '</td>'
          + paceCell_(it.pace)
          + '</tr>';
      }
      html += '</tbody></table>';
    }
  }

  html += '<div class="footer">'
    + '<p>Only "Active and Enrollable" protocols are included. Follow-Up Only, Selected, Paused, '
    + 'pending SIV/COV, and other non-active studies are excluded.</p>'
    + '<p>Pace = Actual ÷ (Goal × % of Q2 elapsed). Red &lt;50%, Yellow 50–79%, Green ≥100%.</p>'
    + '<p>Generated automatically each Monday from the live variance report.</p>'
    + '</div></body></html>';
  return html;
}
