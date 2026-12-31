/**
 * Koda CrossFit Native: 2026 Member Survey backend.
 * Receives answers from the survey page and writes them into the
 * "Koda Native Member Survey 2026" Google Sheet.
 *
 * Setup (one time, see SETUP.md):
 *   1. Paste this file into Extensions > Apps Script in the sheet.
 *   2. Run "setup" once and allow access.
 *   3. Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone.
 *   4. Send the Web app URL to Claude (or paste it into index.html where it says __NATIVE_API_URL__).
 */

var SHEET_ID = '13bRD_KfVcUq3DuS7VBgP_iiLFdoAIDgwhK0RmeSSz9U';

var COACHES = ['Andi', 'Dyllan', 'Jordan', 'Molly', 'Natalie', 'Shyla', 'Stevie', 'Teddy'];

var AREAS = [
  ['programming', 'Programming'], ['coaching', 'Coaching'], ['community', 'Community'],
  ['classTimes', 'Class times'], ['equipment', 'Equipment'], ['cleanliness', 'Cleanliness'],
  ['communication', 'Communication'], ['value', 'Value for the price']
];

var RESPONSE_HEADERS = ['Submitted', 'Response ID', 'Source', 'Test', 'Anonymous', 'Name', 'Email',
  'Overall satisfaction (1 to 5)', 'Recommend (0 to 10)']
  .concat(AREAS.map(function (a) { return a[1] + ' (1 to 5)'; }))
  .concat(['Favorite part', 'Koda does well', 'Change one thing', 'Equipment wish', 'Facility wish',
    'Coaching aspects that matter', 'Top coaches', 'Coaches needing improvement', 'Programs and times requested',
    'Schedule notes', 'Member for', 'Usually takes', 'Anything else',
    'Interested in kids classes', 'Kids ages', 'Koda Resolutions', 'Biggest goal achieved', 'Wants a coach to reach out']);

var TABS = {
  'Responses': RESPONSE_HEADERS,
  'Coach Feedback': ['Submitted', 'Response ID', 'Test', 'Coach', 'Type', 'Comment', 'From'],
  'Class Requests': ['Submitted', 'Response ID', 'Test', 'Program', 'Day', 'Time']
};

/* ---------- web app ---------- */

function doGet() {
  return json_({ ok: true, survey: 'Koda Native Member Survey 2026' });
}

function doPost(e) {
  var body;
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    return json_({ saved: false, error: 'bad json' });
  }
  if (!body || body.action !== 'memberSurvey' || typeof body.rid !== 'string' || !body.rid) {
    return json_({ saved: false, error: 'not a survey' });
  }
  var sat = Number(body.satisfaction);
  if (!(sat >= 1 && sat <= 5)) return json_({ saved: false, error: 'satisfaction is required' });

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    ensureTabs_(ss);
    var rid = clip_(body.rid, 80);
    var responses = ss.getSheetByName('Responses');
    if (alreadySaved_(responses, rid)) return json_({ saved: true, duplicate: true });

    var now = new Date();
    var test = rid.indexOf('TEST-') === 0 ? 'yes' : '';
    var anon = body.anonymous === true;
    var areas = body.areas && typeof body.areas === 'object' ? body.areas : {};
    var list = function (v) { return Array.isArray(v) ? v.map(function (x) { return clip_(x, 200); }).join(', ') : ''; };
    var top = Array.isArray(body.topCoaches) ? body.topCoaches.filter(isCoach_) : [];
    var topNotes = Array.isArray(body.topCoachNotes) ? body.topCoachNotes : [];
    var improve = Array.isArray(body.improve) ? body.improve.filter(function (x) { return x && isCoach_(x.coach); }) : [];
    var programs = Array.isArray(body.programs) ? body.programs : [];

    var row = [now, rid, clip_(body.src, 40), test, anon ? 'yes' : 'no',
      anon ? '' : clip_(body.name, 120), anon ? '' : clip_(body.email, 200), sat, numOrBlank_(body.recommend, 0, 10)]
      .concat(AREAS.map(function (a) { return numOrBlank_(areas[a[0]], 1, 5); }))
      .concat([clip_(body.favorite), clip_(body.doesWell), clip_(body.changeOne), clip_(body.equipment), clip_(body.facility),
        list(body.aspects), top.join(', '), improve.map(function (x) { return x.coach; }).join(', '),
        programs.map(function (p) {
          return clip_(p && p.program, 120) + (p && Array.isArray(p.slots) && p.slots.length ? ': ' + p.slots.map(function (s) { return clip_(s, 20); }).join(', ') : '');
        }).join(' | '),
        clip_(body.scheduleNotes), clip_(body.tenure, 40), list(body.attends), clip_(body.anythingElse),
        clip_(body.kidsInterest, 40), list(body.kidAges), clip_(body.resolutions, 60), clip_(body.biggestGoal), clip_(body.coachReachOut, 40)]);
    responses.appendRow(row.map(safe_));

    var from = anon ? 'Anonymous' : clip_(body.name, 120);
    var coachRows = top.map(function (c) {
      var n = topNotes.filter(function (x) { return x && x.coach === c; })[0];
      return [now, rid, test, c, 'Top coach', n ? clip_(n.note) : '', from];
    }).concat(improve.map(function (x) {
      return [now, rid, test, x.coach, 'Needs improvement', clip_(x.note), from];
    }));
    appendRows_(ss.getSheetByName('Coach Feedback'), coachRows);

    var classRows = [];
    programs.forEach(function (p) {
      if (!p) return;
      var name = clip_(p.program, 120);
      var slots = Array.isArray(p.slots) ? p.slots : [];
      if (!slots.length) classRows.push([now, rid, test, name, '', '']);
      slots.forEach(function (s) {
        s = clip_(s, 20);
        var i = s.indexOf(' ');
        classRows.push([now, rid, test, name, i > 0 ? s.slice(0, i) : s, i > 0 ? s.slice(i + 1) : '']);
      });
    });
    appendRows_(ss.getSheetByName('Class Requests'), classRows);

    return json_({ saved: true });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- one time setup (run from the editor) ---------- */

function setup() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  ensureTabs_(ss);
  buildSummary_(ss);
  var first = ss.getSheetByName('Sheet1');
  if (first && ss.getSheets().length > 1 && first.getLastRow() === 0) ss.deleteSheet(first);
  Logger.log('Ready: ' + ss.getUrl());
}

/** Removes rows whose Response ID starts with TEST- (answers sent with ?test=1). */
function clearTests() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  Object.keys(TABS).forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return;
    var ids = sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues();
    for (var i = ids.length - 1; i >= 0; i--) {
      if (String(ids[i][0]).indexOf('TEST-') === 0) sh.deleteRow(i + 2);
    }
  });
}

/* ---------- helpers ---------- */

function ensureTabs_(ss) {
  Object.keys(TABS).forEach(function (name) {
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    var have = sh.getLastRow() === 0 ? 0 : sh.getLastColumn();
    if (have < TABS[name].length) {
      // New questions are always added as new columns at the end, so older rows stay lined up.
      sh.getRange(1, 1, 1, TABS[name].length).setValues([TABS[name]])
        .setFontWeight('bold').setBackground('#34465E').setFontColor('#FFFFFF');
      sh.setFrozenRows(1);
    }
  });
}

function buildSummary_(ss) {
  var sh = ss.getSheetByName('Summary') || ss.insertSheet('Summary', 0);
  sh.clear();
  var satCol = 'H', npsCol = 'I';
  var real = 'Responses!D2:D,"<>yes"';
  var rows = [
    ['Koda Native Member Survey 2026', ''],
    ['Live totals. Test answers are left out.', ''],
    ['', ''],
    ['Responses', '=COUNTIFS(Responses!B2:B,"<>",' + real + ')'],
    ['Average satisfaction (out of 5)', '=IFERROR(ROUND(AVERAGEIFS(Responses!' + satCol + '2:' + satCol + ',' + real + '),2),"")'],
    ['Recommend score (NPS)', '=IFERROR(ROUND(100*(COUNTIFS(Responses!' + npsCol + '2:' + npsCol + ',">=9",' + real + ')-COUNTIFS(Responses!' + npsCol + '2:' + npsCol + ',"<=6",' + real + '))/COUNTIFS(Responses!' + npsCol + '2:' + npsCol + ',"<>",' + real + '),0),"")'],
    ['', ''],
    ['Area', 'Average (out of 5)']
  ];
  AREAS.forEach(function (a, i) {
    var col = columnLetter_(10 + i);
    rows.push([a[1], '=IFERROR(ROUND(AVERAGEIFS(Responses!' + col + '2:' + col + ',' + real + '),2),"")']);
  });
  rows.push(['', '']);
  rows.push(['Interest and follow up', 'Count']);
  var col = function (h) { return columnLetter_(RESPONSE_HEADERS.indexOf(h) + 1); };
  var countIf = function (h, v) { var c = col(h); return '=COUNTIFS(Responses!' + c + '2:' + c + ',"' + v + '",' + real + ')'; };
  rows.push(['Kids classes: yes', countIf('Interested in kids classes', 'Yes')]);
  rows.push(['Kids classes: maybe', countIf('Interested in kids classes', 'Maybe')]);
  rows.push(['Koda Resolutions: signing up', countIf('Koda Resolutions', "Yes, I'm in!")]);
  rows.push(['Koda Resolutions: thinking about it', countIf('Koda Resolutions', 'Thinking about it')]);
  rows.push(['Want a coach to reach out', countIf('Wants a coach to reach out', 'Yes, please')]);
  rows.push(['', '']);
  rows.push(['Coach', 'Top coach votes']);
  COACHES.forEach(function (c) {
    rows.push([c, '=COUNTIFS(\'Coach Feedback\'!D2:D,"' + c + '",\'Coach Feedback\'!E2:E,"Top coach",\'Coach Feedback\'!C2:C,"<>yes")']);
  });
  rows.push(['', '']);
  rows.push(['Coach', 'Needs improvement mentions']);
  COACHES.forEach(function (c) {
    rows.push([c, '=COUNTIFS(\'Coach Feedback\'!D2:D,"' + c + '",\'Coach Feedback\'!E2:E,"Needs improvement",\'Coach Feedback\'!C2:C,"<>yes")']);
  });
  sh.getRange(1, 1, rows.length, 2).setValues(rows);
  sh.getRange('A1').setFontSize(16).setFontWeight('bold').setFontColor('#34465E');
  sh.getRange('A2').setFontColor('#5E725C');
  var heads = [];
  rows.forEach(function (r, i) { if (r[1] === 'Average (out of 5)' || r[1] === 'Count' || r[1] === 'Top coach votes' || r[1] === 'Needs improvement mentions') heads.push(i + 1); });
  heads.forEach(function (r) {
    sh.getRange(r, 1, 1, 2).setFontWeight('bold').setBackground('#E8BCBC');
  });
  sh.setColumnWidth(1, 300);
  sh.setColumnWidth(2, 200);
}

function alreadySaved_(sh, rid) {
  if (sh.getLastRow() < 2) return false;
  return !!sh.getRange(2, 2, sh.getLastRow() - 1, 1).createTextFinder(rid).matchEntireCell(true).findNext();
}

function appendRows_(sh, rows) {
  if (!rows.length) return;
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows.map(function (r) { return r.map(safe_); }));
}

function isCoach_(c) { return COACHES.indexOf(c) >= 0; }

function numOrBlank_(v, lo, hi) {
  var n = Number(v);
  return v !== null && v !== '' && isFinite(n) && n >= lo && n <= hi ? n : '';
}

function clip_(v, max) {
  return String(v == null ? '' : v).trim().slice(0, max || 5000);
}

// Stops a typed answer that starts with = + - @ from running as a formula in the sheet.
function safe_(v) {
  return typeof v === 'string' && /^[=+\-@]/.test(v) ? "'" + v : v;
}

function columnLetter_(n) {
  var s = '';
  while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
