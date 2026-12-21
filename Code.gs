/**
 * Hi, this Sheets Wrapped was created by BetterSheets.co
 * If you run into any troubles, errors, or questions: email me andrew@bettersheets.co I'm happy to hear what you have to say.
 *
 * READ ONLY. It never edits, moves, sends, deletes or archives anything in your Drive, Gmail or Calendar.
 *
 * WHAT THIS CAN AND CAN'T DO (check appsscript.json, the scopes are spelled out there):
 *  - drive.metadata.readonly   -> it can see file NAMES, DATES, TYPES and WHO they're shared with.
 *                                 It can NOT open, read, edit or delete what's inside any file.
 *  - gmail.readonly            -> Gmail Wrapped. Google only offers "read" for searching by date, so the consent screen
 *                                 says "view your email". This script only ever asks for From, To, Cc and the date
 *                                 (search the code: every Gmail call uses format 'metadata'). It never reads message bodies.
 *  - calendar.readonly         -> Calendar Wrapped. Event titles, times and guest lists. It can't add, change or delete events.
 *  - spreadsheets.currentonly  -> it can only write into THIS spreadsheet (the one you copied).
 *  - script.container.ui       -> the menu and the little pop-up toasts.
 *  - script.scriptapp          -> only if you schedule your Wrapped: one timer that runs it on the day you pick.
 *  - script.send_mail          -> only to email YOUR Wrapped to YOU. It never emails anyone else.
 * There is no UrlFetchApp anywhere in here. Nothing is sent outside your own Google account.
 * If you want to share your Wrapped, screenshot it. That part is up to you.
 */

const WRAP_YEAR = 2026;
const CARD_TAB = 'Sheets Wrapped';
const SHEET_MIME = 'application/vnd.google-apps.spreadsheet';
// What each Drive-based Wrapped looks at. Gmail and Calendar have their own functions further down.
const KINDS = {
  sheets: { mime: SHEET_MIME, label: 'Sheets', noun: 'sheets', emoji: '📊' },
  docs: { mime: 'application/vnd.google-apps.document', label: 'Docs', noun: 'docs', emoji: '📄' },
  slides: { mime: 'application/vnd.google-apps.presentation', label: 'Slides', noun: 'decks', emoji: '📽️' },
  workspace: { mime: null, label: 'Drive', noun: 'files', emoji: '🗂️' },
};
const TIME_BUDGET_MS = 4.5 * 60 * 1000; // Apps Script stops at 6 minutes. I stop looking well before that.
const TIMING_BUDGET_MS = 90 * 1000;     // at most 90 seconds reading save history, then I scale up from what I saw
const SESSION_GAP_MIN = 30;             // two edits more than 30 minutes apart = two separate sittings
const SESSION_PAD_MIN = 5;              // the time before your first save in a sitting

function onOpen() {
  SpreadsheetApp.getUi().createMenu('🎁 Sheets Wrapped')
    .addItem(`📊 Wrap my ${WRAP_YEAR} Sheets`, 'wrapSheetsThisYear')
    .addSeparator()
    .addItem(`📄 Docs Wrapped ${WRAP_YEAR}`, 'wrapDocsThisYear')
    .addItem(`📽️ Slides Wrapped ${WRAP_YEAR}`, 'wrapSlidesThisYear')
    .addItem(`✉️ Gmail Wrapped ${WRAP_YEAR}`, 'wrapGmailThisYear')
    .addItem(`🗓️ Calendar Wrapped ${WRAP_YEAR}`, 'wrapCalendarThisYear')
    .addItem(`🗂️ My whole ${WRAP_YEAR} Google Drive`, 'wrapWorkspaceThisYear')
    .addSeparator()
    .addItem(`⏪ Catch up: wrap my ${WRAP_YEAR - 1} Sheets`, 'wrapSheetsLastYear')
    .addItem('⏪ Rewind: wrap any year…', 'rewindYear')
    .addSeparator()
    .addSubMenu(SpreadsheetApp.getUi().createMenu('📅 Schedule my Wrapped (emails you)')
      .addItem(`December 1`, 'scheduleDec1')
      .addItem(`December 15`, 'scheduleDec15')
      .addItem(`December 31`, 'scheduleDec31')
      .addItem(`January 1`, 'scheduleJan1')
      .addItem('Pick my own date…', 'scheduleCustom')
      .addSeparator()
      .addItem('What is scheduled?', 'showSchedule')
      .addItem('Cancel my scheduled Wrapped', 'cancelSchedule'))
    .addItem('📬 Email me my Sheets Wrapped now', 'wrapAndEmailNow')
    .addSeparator()
    .addItem('🔒 What does this read?', 'showPrivacy')
    .addItem('🧹 Reset: clear all my results', 'clearResults')
    .addToUi();
}

// Menu items can't pass arguments, so each one gets its own tiny function.
// (The 2024 version passed YEAR through the menu and got undefined. That's why it showed all zeros.)
function wrapSheetsThisYear() { wrap_(WRAP_YEAR, 'sheets'); }
function wrapSheetsLastYear() { wrap_(WRAP_YEAR - 1, 'sheets'); }

// Any year back to 2006, when Google Sheets launched. Sheets you made that year are counted exactly.
// Edits are dated by your last edit, so a sheet you still edit today shows up in this year, not the old one.
function rewindYear() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('⏪ Rewind', `Which year should I wrap? For example ${WRAP_YEAR - 1}, ${WRAP_YEAR - 2} or ${WRAP_YEAR - 3}.`, ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const year = Number(res.getResponseText().trim());
  if (!Number.isInteger(year) || year < 2006 || year > WRAP_YEAR) {
    ui.alert(`Type a year between 2006 and ${WRAP_YEAR}, like ${WRAP_YEAR - 1}.`);
    return;
  }
  wrap_(year, 'sheets');
}
function wrapWorkspaceThisYear() { wrap_(WRAP_YEAR, 'workspace'); }
function wrapDocsThisYear() { wrap_(WRAP_YEAR, 'docs'); }
function wrapSlidesThisYear() { wrap_(WRAP_YEAR, 'slides'); }
function wrapGmailThisYear() { wrapGmail_(WRAP_YEAR); }
function wrapCalendarThisYear() { wrapCalendar_(WRAP_YEAR); }
function wrapAndEmailNow() { emailWrapped_(wrap_(WRAP_YEAR, 'sheets')); }

function showPrivacy() {
  SpreadsheetApp.getUi().alert('🔒 What Sheets Wrapped reads',
    'Everything here is READ ONLY. It never edits, moves, sends, deletes or archives anything.\n\n' +
    'Sheets, Docs, Slides, Drive: file names, dates, type, size and who each file is shared with. It can NOT open what is inside your files.\n\n' +
    'Gmail: only who emailed who and when (From, To, Cc, date). It never opens the body of an email.\n\n' +
    'Calendar: event titles, times and guests. It can NOT add, change or delete events.\n\n' +
    'Results are written only into this spreadsheet. Nothing is sent anywhere (the only email is the one you ask it to send to yourself). ' +
    'Open Extensions > Apps Script to read every line yourself.',
    SpreadsheetApp.getUi().ButtonSet.OK);
}

function wrap_(year, scope) {
  const started = Date.now();
  const ss = SpreadsheetApp.getActive();
  const tz = tz_();
  const kind = KINDS[scope];
  ss.toast(`🎄 Unwrapping your ${year} ${kind.label}. This only reads file names, dates and sharing.`, 'Sheets Wrapped', 10);

  const about = Drive.About.get({ fields: 'user(emailAddress,displayName),storageQuota' });
  const myEmail = String(about.user.emailAddress || '').toLowerCase();
  const range = yearRange_(year);

  const files = listFiles_(range, kind.mime, started);
  const trashed = countTrashed_(range, kind.mime);
  const stats = crunch_(files.items, range, tz, myEmail);
  stats.trashed = trashed;
  stats.partial = files.partial;
  // Drive only keeps your LAST edit date, so a sheet you made in 2020 and touched again since doesn't count as
  // "edited" in 2020. Sheets you made that year were surely worked on that year, so their history gets timed too.
  const timed = [...new Map(stats.editedByMe.concat(stats.created).map(f => [f.id, f])).values()];
  stats.time = estimateTime_(timed, range, tz, started);
  stats.persona = persona_(stats);
  stats.storageGb = Number(about.storageQuota.usage || 0) / 1024 / 1024 / 1024;

  const tabName = `My ${year} ${kind.label}`;
  writeNumbers_(ss, tabName, year, scope, stats);
  if (scope === 'sheets') writeCard_(ss, year, stats);

  const secs = Math.round((Date.now() - started) / 1000);
  ss.toast(`Done in ${secs}s. You're "${stats.persona.name}". See the "${tabName}" tab.`, '🎁 Wrapped!', 15);
  return { year, scope, stats, tabName, myEmail, rows: stats.rows };
}

function yearRange_(year) {
  return {
    year,
    start: new Date(`${year}-01-01T00:00:00Z`),
    end: new Date(`${year + 1}-01-01T00:00:00Z`),
    startIso: `${year}-01-01T00:00:00`,
    endIso: `${year + 1}-01-01T00:00:00`,
  };
}

// One pass over Drive, 1,000 files a page. The 2024 version asked Drive about every file one by one
// (owner, viewers, editors), which is why it was slow. This asks for everything in the same call.
function listFiles_(range, mimeType, started) {
  const mime = mimeType ? ` and mimeType = '${mimeType}'` : ` and mimeType != 'application/vnd.google-apps.folder'`;
  // Only files made, last saved or last opened inside the year. An open-ended "since Jan 1" query fetched
  // years of newer files first and ran out of time before it reached an old year (Rewind came back all zeros).
  const inYear = field => `(${field} >= '${range.startIso}' and ${field} < '${range.endIso}')`;
  const q = `trashed = false${mime} and (${inYear('createdTime')} or ${inYear('modifiedTime')} or ${inYear('viewedByMeTime')})`;
  const fields = 'nextPageToken, files(id,name,mimeType,createdTime,modifiedTime,modifiedByMeTime,viewedByMeTime,' +
    'ownedByMe,starred,shared,quotaBytesUsed,webViewLink,owners(emailAddress,displayName),' +
    'lastModifyingUser(emailAddress,displayName,me),permissions(type,role,emailAddress,displayName,domain))';
  const items = [];
  let pageToken;
  let page = 0;
  do {
    const res = Drive.Files.list({ q, fields, pageSize: 1000, pageToken, orderBy: 'modifiedTime desc' });
    (res.files || []).forEach(f => items.push(f));
    pageToken = res.nextPageToken;
    page++;
    SpreadsheetApp.getActive().toast(`Unwrapped ${items.length} files. ${festiveFact_(page)}`, 'Sheets Wrapped', 8);
    if (Date.now() - started > TIME_BUDGET_MS / 2) return { items, partial: Boolean(pageToken) };
  } while (pageToken);
  return { items, partial: false };
}

// Drive empties the trash after 30 days, so this is "sitting in your trash right now", not every deletion of the year.
function countTrashed_(range, mimeType) {
  const mime = mimeType ? ` and mimeType = '${mimeType}'` : '';
  const q = `trashed = true${mime} and modifiedTime >= '${range.startIso}' and modifiedTime < '${range.endIso}'`;
  let count = 0;
  let pageToken;
  do {
    const res = Drive.Files.list({ q, fields: 'nextPageToken, files(id)', pageSize: 1000, pageToken });
    count += (res.files || []).length;
    pageToken = res.nextPageToken;
  } while (pageToken);
  return count;
}

function crunch_(files, range, tz, myEmail) {
  const inYear = iso => {
    if (!iso) return false;
    const d = new Date(iso);
    return d >= range.start && d < range.end;
  };
  const s = {
    touched: [], created: [], editedByMe: [], lookedOnly: [], othersEdited: [],
    owners: new Set(), collaborators: new Map(), domains: new Set(),
    anyoneWithLink: [], neverShared: 0, untitled: 0, copyOf: 0, starred: 0,
    months: Array(12).fill(0), weekdays: Array(7).fill(0), hours: Array(24).fill(0),
    types: new Map(), words: new Map(),
  };

  files.forEach(f => {
    const created = f.ownedByMe && inYear(f.createdTime);
    const edited = inYear(f.modifiedByMeTime);
    const viewed = inYear(f.viewedByMeTime);
    if (!created && !edited && !viewed) return;

    s.touched.push(f);
    s.types.set(typeLabel_(f.mimeType), (s.types.get(typeLabel_(f.mimeType)) || 0) + 1);
    if (f.starred) s.starred++;
    if (created) {
      s.created.push(f);
      if (/^Untitled/i.test(f.name)) s.untitled++;
      if (/^Copy of /i.test(f.name)) s.copyOf++;
      if (!f.shared) s.neverShared++;
      bump_(s, f.createdTime, tz);
    }
    if (edited) {
      s.editedByMe.push(f);
      if (!f.ownedByMe) s.othersEdited.push(f);
      bump_(s, f.modifiedByMeTime, tz);
    }
    if (viewed && !edited && !created) s.lookedOnly.push(f);

    if (!f.ownedByMe) (f.owners || []).forEach(o => o.emailAddress && s.owners.add(o.emailAddress.toLowerCase()));
    if (f.ownedByMe && (f.permissions || []).some(p => p.type === 'anyone')) s.anyoneWithLink.push(f);

    // Everyone on the sharing list of a file you touched, plus whoever edited it last.
    const people = (f.permissions || []).filter(p => p.type === 'user' && p.emailAddress)
      .map(p => ({ email: p.emailAddress.toLowerCase(), name: p.displayName }));
    (f.owners || []).forEach(o => o.emailAddress && people.push({ email: o.emailAddress.toLowerCase(), name: o.displayName }));
    const lm = f.lastModifyingUser;
    if (lm && !lm.me && lm.emailAddress) people.push({ email: lm.emailAddress.toLowerCase(), name: lm.displayName });
    const seen = new Set();
    people.forEach(p => {
      if (p.email === myEmail || seen.has(p.email)) return;
      seen.add(p.email);
      const c = s.collaborators.get(p.email) || { name: p.name || p.email, count: 0 };
      c.count++;
      s.collaborators.set(p.email, c);
      s.domains.add(p.email.split('@')[1]);
    });

    titleWords_(f.name).forEach(w => s.words.set(w, (s.words.get(w) || 0) + 1));
  });

  const byCreated = s.created.slice().sort((a, b) => new Date(a.createdTime) - new Date(b.createdTime));
  s.first = byCreated[0];
  s.last = byCreated[byCreated.length - 1];
  s.biggest = s.created.slice().sort((a, b) => Number(b.quotaBytesUsed || 0) - Number(a.quotaBytesUsed || 0))[0];
  s.oldestStillEdited = s.editedByMe.slice().sort((a, b) => new Date(a.createdTime) - new Date(b.createdTime))[0];
  s.longestTitle = s.created.slice().sort((a, b) => b.name.length - a.name.length)[0];
  s.topCollaborators = [...s.collaborators.values()].sort((a, b) => b.count - a.count).slice(0, 5);
  s.topWords = [...s.words.entries()].filter(([, n]) => n > 1).sort((a, b) => b[1] - a[1]).slice(0, 5);
  return s;
}

function bump_(s, iso, tz) {
  const d = new Date(iso);
  s.months[Number(Utilities.formatDate(d, tz, 'M')) - 1]++;
  s.weekdays[Number(Utilities.formatDate(d, tz, 'u')) - 1]++; // 1 = Monday
  s.hours[Number(Utilities.formatDate(d, tz, 'H'))]++;
}

const STOP_WORDS = new Set(['the', 'and', 'for', 'copy', 'untitled', 'spreadsheet', 'sheet', 'sheets', 'with', 'from', 'new', 'final', 'v2', 'xlsx', 'csv']);
function titleWords_(name) {
  return [...new Set(String(name).toLowerCase().split(/[^a-z0-9]+/)
    .filter(w => w.length > 2 && !STOP_WORDS.has(w) && !/^\d+$/.test(w)))];
}

function typeLabel_(mime) {
  const map = {
    'application/vnd.google-apps.spreadsheet': 'Sheets',
    'application/vnd.google-apps.document': 'Docs',
    'application/vnd.google-apps.presentation': 'Slides',
    'application/vnd.google-apps.form': 'Forms',
    'application/vnd.google-apps.drawing': 'Drawings',
    'application/vnd.google-apps.script': 'Apps Script',
    'application/vnd.google-apps.site': 'Sites',
    'application/pdf': 'PDFs',
  };
  if (map[mime]) return map[mime];
  if (/^image\//.test(mime)) return 'Images';
  if (/^video\//.test(mime)) return 'Videos';
  if (/^audio\//.test(mime)) return 'Audio';
  if (/spreadsheetml|ms-excel|csv/.test(mime)) return 'Excel + CSV';
  return 'Other files';
}

// How many hours did you spend in Sheets? Drive keeps a revision history for each sheet, with a timestamp and
// who saved it. I group your saves into sittings (a 30-minute gap starts a new one), add a few minutes to each,
// and add them up. Google merges old revisions together, so the real number is higher. Treat it as a fun estimate.
function estimateTime_(editedFiles, range, tz, started) {
  const sample = editedFiles.slice().sort((a, b) => new Date(b.modifiedByMeTime) - new Date(a.modifiedByMeTime));
  let minutes = 0;
  let sampled = 0;
  let sittings = 0;
  let longest = { minutes: 0, file: null, day: '' };
  const days = new Set();
  const timingStarted = Date.now();

  for (const f of sample) {
    if (Date.now() - timingStarted > TIMING_BUDGET_MS || Date.now() - started > TIME_BUDGET_MS) break;
    let revs;
    try {
      revs = listRevisions_(f.id);
    } catch (e) {
      continue; // you can't see the history of some files (view-only, other people's shared drives). Skip them.
    }
    sampled++;
    const mine = revs.filter(r => r.lastModifyingUser && r.lastModifyingUser.me && r.modifiedTime)
      .map(r => new Date(r.modifiedTime)).filter(d => d >= range.start && d < range.end).sort((a, b) => a - b);
    let sitStart = null;
    let prev = null;
    const close = () => {
      if (!sitStart) return;
      const m = (prev - sitStart) / 60000 + SESSION_PAD_MIN;
      minutes += m;
      sittings++;
      if (m > longest.minutes) longest = { minutes: m, file: f, day: Utilities.formatDate(sitStart, tz, 'MMM d') };
    };
    mine.forEach(d => {
      days.add(Utilities.formatDate(d, tz, 'yyyy-MM-dd'));
      if (prev && (d - prev) / 60000 > SESSION_GAP_MIN) { close(); sitStart = d; }
      if (!sitStart) sitStart = d;
      prev = d;
    });
    close();
    if (sampled % 25 === 0) SpreadsheetApp.getActive().toast(`Timing your sittings… ${sampled} sheets checked.`, 'Sheets Wrapped', 5);
  }

  // If time ran out before every sheet was checked, scale up from the ones I did check.
  const scale = sampled > 0 ? editedFiles.length / sampled : 0;
  const hours = (minutes / 60) * scale;
  return {
    hours, sittings: Math.round(sittings * scale), activeDays: days.size,
    sampled, total: editedFiles.length, longest,
    cells: Math.round(hours * 60 * 6), // one cell every 10 seconds while you're in there. Completely made up. Very fun.
  };
}

function listRevisions_(fileId) {
  const out = [];
  let pageToken;
  do {
    const res = Drive.Revisions.list(fileId, {
      fields: 'nextPageToken, revisions(modifiedTime,lastModifyingUser(me))', pageSize: 1000, pageToken,
    });
    (res.revisions || []).forEach(r => out.push(r));
    pageToken = res.nextPageToken;
  } while (pageToken);
  return out;
}

function persona_(s) {
  const total = s.hours.reduce((a, b) => a + b, 0) || 1;
  const night = [21, 22, 23, 0, 1, 2, 3, 4].reduce((a, h) => a + s.hours[h], 0) / total;
  const morning = [5, 6, 7, 8].reduce((a, h) => a + s.hours[h], 0) / total;
  const weekend = (s.weekdays[5] + s.weekdays[6]) / total;
  const created = s.created.length;
  const rules = [
    [s.copyOf >= 5 && s.copyOf / Math.max(created, 1) >= 0.2, 'The Template Collector', `${s.copyOf} of your sheets start with "Copy of". You know a good template when you see one.`],
    [night >= 0.35, 'The Night Owl', `${Math.round(night * 100)}% of your activity happened after 9pm.`],
    [morning >= 0.3, 'The Early Bird', `${Math.round(morning * 100)}% of your activity happened before 9am.`],
    [weekend >= 0.3, 'The Weekend Warrior', `${Math.round(weekend * 100)}% of your activity happened on weekends.`],
    [s.othersEdited.length > created && s.othersEdited.length >= 10, 'The Helper', `You edited ${s.othersEdited.length} sheets that belong to other people.`],
    [s.collaborators.size >= 25, 'The Connector', `You shared sheets with ${s.collaborators.size} different people.`],
    [created >= 5 && s.neverShared / created >= 0.8, 'The Lone Wolf', `${s.neverShared} of your ${created} new sheets were never shared with anyone.`],
    [created >= 50, 'The Builder', `You made ${created} brand new sheets this year.`],
  ];
  const hit = rules.find(r => r[0]);
  return hit ? { name: hit[1], why: hit[2] } : { name: 'The Steady Hand', why: 'Not too much, not too little. Your sheets are in good hands.' };
}

function writeNumbers_(ss, tabName, year, scope, s) {
  const sh = freshTab_(ss, tabName);
  const t = s.time;
  const days = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'];
  const months = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  const peak = arr => arr.indexOf(Math.max(...arr));
  const hour = h => `${h % 12 || 12}${h < 12 ? 'am' : 'pm'}`;
  const kind = KINDS[scope];
  const noun = kind.noun;

  const rows = [
    [`${kind.emoji} ${year} ${kind.label} Wrapped`, '', ''],
    ['Stat', 'Number', 'What it means'],
    ['YOU', '', ''],
    ['Your persona', s.persona.name, s.persona.why],
    [`Hours in ${scope === 'workspace' ? 'your files' : kind.label} (estimated)`, Math.round(t.hours), `≈ ${Math.round(t.hours / 2)} movies or ${Math.round(t.hours * 60 / 22)} sitcom episodes. From the save history of ${t.sampled} of your ${t.total} ${noun}.`],
    ['Cells touched (estimated)', t.cells, 'One cell every 10 seconds you were in there.'],
    ['Days you edited something', t.activeDays, `Out of ${year === new Date().getFullYear() ? 'the days so far this year' : '365'}.`],
    [`YOUR ${noun.toUpperCase()}`, '', ''],
    ['Untitled', s.untitled, `Still called "Untitled". We see you.`],
    ['"Copy of …"', s.copyOf, 'Copies you made and never renamed.'],
    [`${cap_(noun)} touched`, s.touched.length, 'Created, edited or opened this year.'],
    [`${cap_(noun)} per day you worked`, t.activeDays ? (s.touched.length / t.activeDays).toFixed(1) : '–', `On an average day you edited something, you dealt with this many ${noun}.`],
    [`${cap_(noun)} created`, s.created.length, 'Brand new, owned by you.'],
    [`${cap_(noun)} you edited`, s.editedByMe.length, 'Your last edit was this year.'],
    [`${cap_(noun)} you only looked at`, s.lookedOnly.length, 'Opened, never changed.'],
    ['Starred', s.starred, ''],
    ['In your trash right now', s.trashed, 'Drive empties the trash after 30 days, so this is just the recent ones.'],
    ['First of the year', link_(s.first), s.first ? fmt_(s.first.createdTime, ss) : ''],
    ['Latest of the year', link_(s.last), s.last ? fmt_(s.last.createdTime, ss) : ''],
    ['Biggest', link_(s.biggest), s.biggest ? `${(Number(s.biggest.quotaBytesUsed || 0) / 1024 / 1024).toFixed(2)} MB` : ''],
    ['Longest name', link_(s.longestTitle), s.longestTitle ? `${s.longestTitle.name.length} characters` : ''],
    ['Oldest one you still edit', link_(s.oldestStillEdited), s.oldestStillEdited ? `Made ${fmt_(s.oldestStillEdited.createdTime, ss)}. A long relationship.` : ''],
    ['Words in your titles', s.topWords.map(([w, n]) => `${w} (${n})`).join(', '), 'What your year was about.'],
    ['PEOPLE', '', ''],
    ['Collaborators', s.collaborators.size, `People on the sharing list of ${noun} you touched.`],
    ['Companies / domains', s.domains.size, 'Different email domains among them.'],
    ['Owners you worked for', s.owners.size, `People whose ${noun} you opened or edited.`],
    [`Other people's ${noun} you edited`, s.othersEdited.length, 'Guest editor.'],
    ['Never shared', s.neverShared, `New ${noun} only you can see.`],
    ['Open to anyone with the link', s.anyoneWithLink.length, `Worth a look: these ${noun} of yours are viewable by anyone with the URL.`],
    ...s.topCollaborators.map((c, i) => [`${scope === 'workspace' ? 'Drive' : kind.label} buddy #${i + 1}`, c.name, `${c.count} shared ${noun}`]),
    ['WHEN', '', ''],
    ['Busiest month', months[peak(s.months)], s.months.map((n, i) => `${months[i].slice(0, 3)} ${n}`).join(' · ')],
    ['Busiest day', days[peak(s.weekdays)], s.weekdays.map((n, i) => `${days[i].slice(0, 3)} ${n}`).join(' · ')],
    ['Busiest hour', `'${hour(peak(s.hours))}`, `In your time zone (${tz_()}).`],
  ];
  if (scope === 'workspace') {
    rows.push(['YOUR DRIVE', '', '']);
    rows.push(['Drive storage used', `${s.storageGb.toFixed(1)} GB`, 'All of Drive, Gmail and Photos together.']);
    [...s.types.entries()].sort((a, b) => b[1] - a[1])
      .forEach(([label, n]) => rows.push([label, n, `${Math.round(n / s.touched.length * 100)}% of what you touched`]));
  }
  if (s.partial) rows.push(['Note', '', 'You have so many files I ran out of time. These numbers cover the most recent ones.']);

  s.rows = rows;
  writeRows_(sh, rows);
}

// Same look for every Wrapped tab: title, red header, pink section rows.
// Christmas look for every results tab: dark blue title with snow, red header, green and red section bars,
// Comfortaa/Quicksand for words and a monospace font for numbers.
const THEME = {
  navy: '#0b2545', red: '#cc0000', green: '#188038', snow: '#eef5ff', white: '#ffffff', ink: '#14213d', muted: '#4a6280',
  title: 'Comfortaa', text: 'Quicksand', number: 'Roboto Mono',
};

function writeRows_(sh, rows) {
  const persona = rows.find(r => r[0] === 'Your persona');
  rows = rows.filter(r => r !== persona);
  const n = rows.length;
  const title = String(rows[0][0]);
  rows = rows.map((r, i) => i === 0 ? [`❄️ ${title} ❄️`, '', ''] : r);
  sh.getRange(1, 1, n + 2, 3).breakApart();
  sh.getRange(1, 1, n, 3).setValues(rows);
  sh.setHiddenGridlines(true);

  // Everything starts as snow-white rows of Quicksand.
  const all = sh.getRange(1, 1, n, 3);
  all.setFontFamily(THEME.text).setFontSize(11).setFontColor(THEME.ink).setVerticalAlignment('middle').setHorizontalAlignment('left').setWrap(true);
  sh.getRange(1, 2, n, 1).setFontFamily(THEME.number).setFontSize(13).setFontWeight('bold').setFontColor(THEME.red);
  sh.getRange(1, 3, n, 1).setFontColor(THEME.muted).setFontStyle('italic');

  // Title: dark blue night sky.
  sh.getRange(1, 1, 1, 3).merge().setBackground(THEME.navy).setFontFamily(THEME.title).setFontSize(20).setFontWeight('bold')
    .setFontColor(THEME.white).setFontStyle('normal').setHorizontalAlignment('center');

  // Header: Christmas red.
  sh.getRange(2, 1, 1, 3).setBackground(THEME.red).setFontFamily(THEME.title).setFontSize(11).setFontWeight('bold')
    .setFontColor(THEME.white).setFontStyle('normal');

  // Sections take turns, green then red. Rows in between alternate snow and white.
  let section = 0;
  let band = 0;
  rows.forEach((r, i) => {
    if (i < 2) return;
    const row = sh.getRange(i + 1, 1, 1, 3);
    if (r[1] === '' && r[0] === String(r[0]).toUpperCase() && r[0] !== '') {
      row.setBackground(section++ % 2 ? THEME.red : THEME.green).setFontFamily(THEME.title).setFontWeight('bold')
        .setFontColor(THEME.white).setFontStyle('normal').setFontSize(12);
      row.getCell(1, 1).setValue(`🎄 ${r[0]}`);
      band = 0;
    } else {
      row.setBackground(band++ % 2 ? THEME.snow : THEME.white);
    }
  });

  // The persona is a silly extra, so it sits off to the right of the numbers like a gift tag.
  if (persona) {
    const tag = sh.getRange(3, 5, 3, 1);
    tag.breakApart();
    tag.setValues([['🎁 Your persona'], [persona[1]], [persona[2]]])
      .setBackground(THEME.white).setWrap(true).setVerticalAlignment('middle').setHorizontalAlignment('center')
      .setBorder(true, true, true, true, false, false, THEME.green, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
    sh.getRange(3, 5).setBackground(THEME.green).setFontFamily(THEME.title).setFontSize(11).setFontWeight('bold').setFontColor(THEME.white);
    sh.getRange(4, 5).setFontFamily(THEME.title).setFontSize(15).setFontWeight('bold').setFontColor(THEME.green);
    sh.getRange(5, 5).setFontFamily(THEME.text).setFontSize(10).setFontStyle('italic').setFontColor(THEME.muted);
    sh.setColumnWidth(4, 24).setColumnWidth(5, 300);
  }

  // Sign-off under the last row.
  sh.getRange(n + 2, 1, 1, 3).merge().setValue('🎁 Made with Sheets Wrapped by BetterSheets.co. Read-only: nothing in your account was changed.')
    .setFontFamily(THEME.text).setFontSize(10).setFontColor(THEME.muted).setHorizontalAlignment('center');

  // Bigger stat names, smaller notes, and every row the same height. Nothing frozen.
  sh.getRange(2, 1, n - 1, 1).setFontSize(13);
  sh.getRange(3, 3, n - 2, 1).setFontSize(10);
  sh.setRowHeights(1, n + 2, 45);
  sh.setColumnWidth(1, 260).setColumnWidth(2, 280).setColumnWidth(3, 540);
  sh.setFrozenRows(0);
  sh.setTabColor(THEME.red);
  sh.activate();
}

// The red card on the "Sheets Wrapped" tab. Same cells as 2024, so the design keeps working.
function writeCard_(ss, year, s) {
  const card = ss.getSheetByName(CARD_TAB);
  if (!card) return;
  card.getRange('N6').setValue(link_(s.biggest) || 'No files available');
  card.getRange('O10').setValue(s.created.length);
  card.getRange('U10').setValue(s.editedByMe.length);
  card.getRange('AA10').setValue(s.collaborators.size);
  card.getRange('Q14').setValue(link_(s.first) || 'No Sheets Created');
  card.getRange('R18').setValue(s.owners.size);
  card.getRange('X18').setValue(s.untitled);
}

// Right after a tab is deleted (Reset, or by hand), Sheets can still list it for a moment and
// getSheetByName throws "Sheet 123 not found". Wait a beat and look again.
function freshTab_(ss, name) {
  for (let attempt = 1; ; attempt++) {
    try {
      const sh = ss.getSheetByName(name) || ss.insertSheet(name);
      sh.clear();
      return sh;
    } catch (e) {
      if (!/not found/i.test(e.message) || attempt === 4) {
        throw new Error(`${e.message}. Reload the page and run it again.`);
      }
      SpreadsheetApp.flush();
      Utilities.sleep(1500 * attempt);
    }
  }
}

// Back to a fresh copy: removes the result tabs this script made, empties the card and cancels any scheduled run.
// Only touches this spreadsheet. Your Drive, Gmail and Calendar were never changed, so there is nothing to undo there.
function clearResults() {
  const ui = SpreadsheetApp.getUi();
  const ok = ui.alert('🧹 Reset Sheets Wrapped?',
    'This deletes the "My 2026 …" and "My 2025 …" result tabs in this spreadsheet, empties the card and cancels any scheduled Wrapped.\n\n' +
    'Nothing outside this spreadsheet is touched. You can run any Wrapped again afterwards.', ui.ButtonSet.OK_CANCEL);
  if (ok !== ui.Button.OK) return;
  const ss = SpreadsheetApp.getActive();
  removeScheduledTriggers_();
  ss.getSheets().filter(sh => /^My \d{4} (Sheets|Docs|Slides|Drive|Gmail|Calendar)$/.test(sh.getName())).forEach(sh => ss.deleteSheet(sh));
  const card = ss.getSheetByName(CARD_TAB);
  if (card) ['N6', 'O10', 'U10', 'AA10', 'Q14', 'R18', 'X18'].forEach(a => card.getRange(a).clearContent());
  (ss.getSheetByName('COVER') || ss.getSheets()[0]).activate();
  ss.toast('All clear. Fresh as a new copy.', '🧹 Reset', 8);
}

function link_(f) {
  if (!f) return '';
  return `=HYPERLINK("${f.webViewLink}", "${String(f.name).replace(/"/g, '""')}")`;
}

function fmt_(iso, ss) {
  return Utilities.formatDate(new Date(iso), tz_(), 'MMM d, yyyy');
}

function cap_(w) { return w.charAt(0).toUpperCase() + w.slice(1); }

// ---------- ✉️ Gmail Wrapped: who and when, never what ----------
// Counting is cheap: Gmail search returns message IDs only, 500 at a time. For "who do you email most" I look at
// a sample of recent messages, and for each one I ask Gmail for just the From/To/Cc lines and the date.
const GMAIL_SAMPLE = 400;          // messages per direction (sent / received) to learn your top people
const GMAIL_SAMPLE_MS = 75 * 1000; // stop sampling after 75 seconds
const GMAIL_COUNT_PAGES = 6;        // count up to 3,000 per stat exactly, then use Gmail's own estimate

// Gmail limits how many searches one person can run per minute. Wait and retry instead of failing.
function gmailCall_(fn) {
  for (let attempt = 0; ; attempt++) {
    try {
      return fn();
    } catch (e) {
      if (attempt >= 3 || !/quota|rate limit|429/i.test(String(e.message))) throw e;
      SpreadsheetApp.getActive().toast('Gmail asked us to slow down. Waiting a few seconds…', 'Sheets Wrapped', 10);
      Utilities.sleep(15000 * (attempt + 1));
    }
  }
}

function wrapGmail_(year) {
  const started = Date.now();
  const ss = SpreadsheetApp.getActive();
  const tz = tz_();
  ss.toast(`🎄 Unwrapping your ${year} Gmail. Only From, To and dates. Never the emails themselves.`, 'Sheets Wrapped', 10);
  const range = yearRange_(year);
  const when = `after:${Math.floor(range.start / 1000)} before:${Math.floor(range.end / 1000)}`;
  let capped = false;
  const count = q => {
    let n = 0;
    let pages = 0;
    let estimate = 0;
    let pageToken;
    do {
      const res = gmailCall_(() => Gmail.Users.Messages.list('me', { q: `${q} ${when}`, maxResults: 500, pageToken, fields: 'nextPageToken,resultSizeEstimate,messages(id)' }));
      n += (res.messages || []).length;
      estimate = Math.max(estimate, res.resultSizeEstimate || 0);
      pageToken = res.nextPageToken;
      pages++;
      if (pageToken && (pages >= GMAIL_COUNT_PAGES || Date.now() - started > TIME_BUDGET_MS / 2)) {
        capped = true;
        return Math.max(n, estimate);
      }
    } while (pageToken);
    return n;
  };
  const myEmail = String(Gmail.Users.getProfile('me').emailAddress || '').toLowerCase();

  const g = {
    sent: count('in:sent'),
    received: count('-in:sent -in:chats -in:drafts'),
    unread: count('is:unread -in:sent'),
    starred: count('is:starred'),
    attachments: count('has:attachment'),
    sheets: count('has:spreadsheet'),
    promotions: count('category:promotions'),
  };
  ss.toast(`${g.received.toLocaleString()} emails in, ${g.sent.toLocaleString()} out. Now finding your people…`, 'Sheets Wrapped', 8);

  const sentTo = new Map();
  const heardFrom = new Map();
  const hours = Array(24).fill(0);
  const weekdays = Array(7).fill(0);
  const months = Array(12).fill(0);
  const sample = (q, headers, onMessage) => {
    const ids = (gmailCall_(() => Gmail.Users.Messages.list('me', { q: `${q} ${when}`, maxResults: GMAIL_SAMPLE, fields: 'messages(id)' })).messages || []);
    for (const m of ids) {
      if (Date.now() - started > TIME_BUDGET_MS || Date.now() - sampleStarted > GMAIL_SAMPLE_MS) break;
      try {
        const msg = gmailCall_(() => Gmail.Users.Messages.get('me', m.id, { format: 'metadata', metadataHeaders: headers, fields: 'internalDate,payload/headers' }));
        onMessage(msg);
      } catch (e) { /* skip one bad message */ }
    }
  };
  const header = (msg, name) => ((msg.payload && msg.payload.headers) || []).filter(h => h.name.toLowerCase() === name.toLowerCase()).map(h => h.value).join(', ');
  const tally = (map, list) => parseAddresses_(list).forEach(a => {
    if (a.email === myEmail) return;
    const c = map.get(a.email) || { name: a.name || a.email, count: 0 };
    c.count++;
    map.set(a.email, c);
  });
  const sampleStarted = Date.now();
  sample('in:sent', ['To', 'Cc'], msg => {
    tally(sentTo, `${header(msg, 'To')}, ${header(msg, 'Cc')}`);
    const d = new Date(Number(msg.internalDate));
    hours[Number(Utilities.formatDate(d, tz, 'H'))]++;
    weekdays[Number(Utilities.formatDate(d, tz, 'u')) - 1]++;
    months[Number(Utilities.formatDate(d, tz, 'M')) - 1]++;
  });
  sample('-in:sent -category:promotions -category:social', ['From'], msg => tally(heardFrom, header(msg, 'From')));

  const top = map => [...map.values()].sort((a, b) => b.count - a.count).slice(0, 5);
  const totalSent = hours.reduce((a, b) => a + b, 0) || 1;
  const night = [21, 22, 23, 0, 1, 2, 3, 4].reduce((a, h) => a + hours[h], 0) / totalSent;
  const readMinutes = g.received * 0.25 + g.sent * 2; // 15 seconds per email in, 2 minutes per email out. A guess, a fun one.
  const persona =
    g.unread < 20 && g.received > 100 ? ['Inbox Zero Hero', `Only ${g.unread} unread emails left from this year. Respect.`] :
    g.sent > g.received * 0.5 ? ['The Replier', `You sent ${g.sent.toLocaleString()} emails. People hear back from you.`] :
    g.promotions > g.received * 0.5 ? ['The Newsletter Magnet', `${Math.round(g.promotions / Math.max(g.received, 1) * 100)}% of what lands in your inbox is promotions.`] :
    night >= 0.3 ? ['The Midnight Mailer', `${Math.round(night * 100)}% of your emails go out after 9pm.`] :
    g.unread > 1000 ? ['The Unread Collector', `${g.unread.toLocaleString()} unread emails. They can wait.`] :
    ['The Steady Sender', 'Calm, consistent, in control of your inbox.'];

  const rows = [
    [`✉️ ${year} Gmail Wrapped`, '', ''],
    ['Stat', 'Number', 'What it means'],
    ['YOU', '', ''],
    ['Your persona', persona[0], persona[1]],
    ['Hours in Gmail (estimated)', Math.round(readMinutes / 60), '15 seconds per email in, 2 minutes per email out.'],
    ['EMAILS', '', ''],
    ['Emails received', g.received, ''],
    ['Emails sent', g.sent, `That's ${(g.sent / dayOfYear_(year, tz)).toFixed(1)} a day.`],
    ['Still unread', g.unread, 'From this year, still waiting for you.'],
    ['Starred', g.starred, ''],
    ['With attachments', g.attachments, ''],
    ['With a Google Sheet in them', g.sheets, 'A spreadsheet attached or linked. Our kind of email.'],
    ['Promotions', g.promotions, 'Newsletters, deals and other marketing.'],
    ['PEOPLE', '', ''],
    ...top(sentTo).map((c, i) => [`You email most #${i + 1}`, c.name, `${c.count} of your last ${GMAIL_SAMPLE} sent emails`]),
    ...top(heardFrom).map((c, i) => [`You hear from most #${i + 1}`, c.name, `${c.count} of your last ${GMAIL_SAMPLE} emails in (not counting promotions)`]),
    ['WHEN YOU SEND', '', ''],
    ['Busiest month', MONTHS[peak_(months)], 'From your recent sent emails.'],
    ['Busiest day', DAYS[peak_(weekdays)], ''],
    ['Busiest hour', `'${hour_(peak_(hours))}`, `In your time zone (${tz}).`],
  ];
  if (capped) rows.push(['Note', '', 'You have so much email that the big numbers are Gmail\'s own estimate, not an exact count.']);
  writeRows_(freshTab_(ss, `My ${year} Gmail`), rows);
  ss.toast(`Done in ${Math.round((Date.now() - started) / 1000)}s. You're "${persona[0]}".`, '✉️ Gmail Wrapped!', 15);
}

// "Ana Smith" <ana@x.com>, bob@y.com  ->  [{name: 'Ana Smith', email: 'ana@x.com'}, {name: '', email: 'bob@y.com'}]
function parseAddresses_(list) {
  return String(list || '').split(/,(?=(?:[^"]*"[^"]*")*[^"]*$)/).map(part => {
    const m = part.match(/^\s*"?([^"<]*?)"?\s*<([^>]+)>/);
    const email = (m ? m[2] : part).trim().toLowerCase();
    return { name: m ? m[1].trim() : '', email };
  }).filter(a => /@/.test(a.email));
}

// ---------- 🗓️ Calendar Wrapped: your year in meetings ----------
function wrapCalendar_(year) {
  const started = Date.now();
  const ss = SpreadsheetApp.getActive();
  // Clock stats use the calendar's own time zone, so a 9am meeting reads 9am wherever the sheet is set.
  const tz = tz_();
  ss.toast(`🎄 Unwrapping your ${year} Calendar. Read only, nothing gets moved.`, 'Sheets Wrapped', 10);
  const range = yearRange_(year);
  const until = new Date(Math.min(range.end, Date.now())); // so far this year, not what's still booked
  const events = [];
  let pageToken;
  do {
    const res = Calendar.Events.list('primary', {
      timeMin: range.start.toISOString(), timeMax: until.toISOString(), singleEvents: true, maxResults: 2500, pageToken,
      fields: 'nextPageToken,items(summary,status,eventType,recurringEventId,start,end,organizer(self),' +
        'attendees(email,displayName,self,responseStatus,resource),hangoutLink,conferenceData(conferenceSolution(name)),attachments(mimeType))',
    });
    (res.items || []).forEach(e => events.push(e));
    pageToken = res.nextPageToken;
  } while (pageToken && Date.now() - started < TIME_BUDGET_MS);

  const c = {
    events: 0, meetings: 0, meetingMin: 0, soloMin: 0, allDay: 0, recurring: 0, video: 0, organized: 0, hosted: 0, declined: 0,
    focusMin: 0, withSheet: 0, weekend: 0, people: new Map(), hours: Array(24).fill(0), weekdays: Array(7).fill(0),
    months: Array(12).fill(0), longest: null, biggest: null, earliest: null, latest: null, days: new Set(),
  };
  events.forEach(e => {
    if (e.status === 'cancelled' || e.eventType === 'workingLocation' || e.eventType === 'outOfOffice') return;
    const me = (e.attendees || []).find(a => a.self);
    if (me && me.responseStatus === 'declined') { c.declined++; return; }
    c.events++;
    if (e.recurringEventId) c.recurring++;
    if (e.organizer && e.organizer.self) c.organized++;
    if ((e.attachments || []).some(a => a.mimeType === SHEET_MIME)) c.withSheet++;
    if (!e.start.dateTime) { c.allDay++; return; }

    const start = new Date(e.start.dateTime);
    const mins = (new Date(e.end.dateTime) - start) / 60000;
    if (mins <= 0 || mins > 24 * 60) return;
    if (e.eventType === 'focusTime') { c.focusMin += mins; return; }
    const others = (e.attendees || []).filter(a => !a.self && !a.resource);
    if (others.length) {
      c.meetings++;
      c.meetingMin += mins;
      if (e.organizer && e.organizer.self) c.hosted++;
      if (e.hangoutLink || e.conferenceData) c.video++;
      others.forEach(a => {
        const key = String(a.email || '').toLowerCase();
        const p = c.people.get(key) || { name: a.displayName || a.email, count: 0 };
        p.count++;
        c.people.set(key, p);
      });
      if (!c.longest || mins > c.longest.mins) c.longest = { mins, title: e.summary || '(no title)', day: Utilities.formatDate(start, tz, 'MMM d') };
      if (!c.biggest || others.length + 1 > c.biggest.n) c.biggest = { n: others.length + 1, title: e.summary || '(no title)' };
    } else {
      c.soloMin += mins;
    }
    const h = Number(Utilities.formatDate(start, tz, 'H'));
    const wd = Number(Utilities.formatDate(start, tz, 'u')) - 1;
    c.hours[h]++;
    c.weekdays[wd]++;
    c.months[Number(Utilities.formatDate(start, tz, 'M')) - 1]++;
    if (wd >= 5) c.weekend++;
    c.days.add(Utilities.formatDate(start, tz, 'yyyy-MM-dd'));
    const clock = Utilities.formatDate(start, tz, 'HH:mm');
    const endClock = Utilities.formatDate(new Date(e.end.dateTime), tz, 'HH:mm');
    if (!c.earliest || clock < c.earliest.clock) c.earliest = { clock, title: e.summary || '(no title)' };
    if (!c.latest || endClock > c.latest.clock) c.latest = { clock: endClock, title: e.summary || '(no title)' };
  });

  const meetingHours = c.meetingMin / 60;
  const weeks = Math.max(dayOfYear_(year, tz) / 7, 1);
  const persona =
    meetingHours / weeks >= 15 ? ['The Meeting Marathoner', `${(meetingHours / weeks).toFixed(1)} hours of meetings a week.`] :
    c.focusMin > c.meetingMin ? ['The Focus Guardian', 'You blocked more focus time than meeting time.'] :
    c.recurring > c.events * 0.6 ? ['The Creature of Habit', `${Math.round(c.recurring / Math.max(c.events, 1) * 100)}% of your events repeat.`] :
    c.hosted > c.meetings * 0.6 && c.meetings >= 20 ? ['The Host', `You sent the invite for ${c.hosted} of your ${c.meetings} meetings.`] :
    meetingHours / weeks < 2 ? ['The Calendar Minimalist', 'Barely any meetings. Living the dream.'] :
    ['The Balanced Booker', 'Meetings when they matter, space when they don\'t.'];
  const top = [...c.people.values()].sort((a, b) => b.count - a.count).slice(0, 5);

  const rows = [
    [`🗓️ ${year} Calendar Wrapped`, '', ''],
    ['Stat', 'Number', 'What it means'],
    ['YOU', '', ''],
    ['Your persona', persona[0], persona[1]],
    ['Hours in meetings', Math.round(meetingHours), `≈ ${(meetingHours / 40).toFixed(1)} full work weeks.`],
    ['Hours blocked just for you', Math.round(c.soloMin / 60), 'Events with no other guests.'],
    ['Focus time hours', Math.round(c.focusMin / 60), ''],
    ['Days with something booked', c.days.size, ''],
    ['EVENTS', '', ''],
    ['Events', c.events, 'So far this year. Declined and cancelled ones not counted.'],
    ['Meetings with other people', c.meetings, ''],
    ['Video calls', c.video, ''],
    ['Repeating events', c.recurring, ''],
    ['All-day events', c.allDay, ''],
    ['Events you organized', c.organized, ''],
    ['Meetings you hosted', c.hosted, 'You sent the invite.'],
    ['Invites you declined', c.declined, ''],
    ['Weekend events', c.weekend, ''],
    ['With a Google Sheet attached', c.withSheet, 'Our favorite kind of meeting.'],
    ['Longest meeting', c.longest ? `${Math.round(c.longest.mins)} min` : '', c.longest ? `${c.longest.title} on ${c.longest.day}` : ''],
    ['Biggest meeting', c.biggest ? `${c.biggest.n} people` : '', c.biggest ? c.biggest.title : ''],
    ['Earliest start', c.earliest ? `'${c.earliest.clock}` : '', c.earliest ? c.earliest.title : ''],
    ['Latest finish', c.latest ? `'${c.latest.clock}` : '', c.latest ? c.latest.title : ''],
    ['PEOPLE', '', ''],
    ['People you met with', c.people.size, ''],
    ...top.map((p, i) => [`Meeting buddy #${i + 1}`, p.name, `${p.count} meetings together`]),
    ['WHEN', '', ''],
    ['Busiest month', MONTHS[peak_(c.months)], ''],
    ['Busiest day', DAYS[peak_(c.weekdays)], ''],
    ['Busiest hour', `'${hour_(peak_(c.hours))}`, `In your calendar's time zone (${tz}).`],
  ];
  writeRows_(freshTab_(ss, `My ${year} Calendar`), rows);
  ss.toast(`Done in ${Math.round((Date.now() - started) / 1000)}s. You're "${persona[0]}".`, '🗓️ Calendar Wrapped!', 15);
}

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const DAYS = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'];
function peak_(arr) { return arr.indexOf(Math.max(...arr)); }
function hour_(h) { return `${h % 12 || 12}${h < 12 ? 'am' : 'pm'}`; }

// Days of the year so far (or 365 for a year that's over).
function dayOfYear_(year, tz) {
  const now = new Date();
  if (Number(Utilities.formatDate(now, tz, 'yyyy')) !== year) return 365;
  return Number(Utilities.formatDate(now, tz, 'D'));
}

// ---------- Scheduling: pick a day, it runs by itself and emails you ----------
// One timer, one run. It's a normal Apps Script trigger on YOUR account. Delete it any time from the menu
// (or Extensions > Apps Script > Triggers).
function scheduleDec1() { schedule_(nextDate_(12, 1)); }
function scheduleDec15() { schedule_(nextDate_(12, 15)); }
function scheduleDec31() { schedule_(nextDate_(12, 31)); }
function scheduleJan1() { schedule_(nextDate_(1, 1)); }

function scheduleCustom() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('📅 Pick your Wrapped day', 'Type a date and time, like 2026-12-24 18:00 (your spreadsheet time zone).', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const text = res.getResponseText().trim();
  let when;
  try {
    when = Utilities.parseDate(/\d{1,2}:\d{2}$/.test(text) ? text : `${text} 09:00`, tz_(), 'yyyy-MM-dd HH:mm');
  } catch (e) {
    ui.alert('I could not read that date. Try it like 2026-12-24 18:00');
    return;
  }
  schedule_(when);
}

// 9am on that month/day, this year if it's still ahead of us, otherwise next year.
function nextDate_(month, day) {
  const now = new Date();
  let year = Number(Utilities.formatDate(now, tz_(), 'yyyy'));
  const at = y => Utilities.parseDate(`${y}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')} 09:00`, tz_(), 'yyyy-MM-dd HH:mm');
  return at(year) > now ? at(year) : at(year + 1);
}

function schedule_(when) {
  const ui = SpreadsheetApp.getUi();
  if (when <= new Date()) {
    ui.alert('That time has already passed. Pick a day in the future.');
    return;
  }
  removeScheduledTriggers_();
  ScriptApp.newTrigger('runScheduledWrap').timeBased().at(when).create();
  PropertiesService.getUserProperties().setProperty('wrappedScheduledFor', when.toISOString());
  ui.alert('📅 Scheduled!', `Your Sheets Wrapped will run on ${Utilities.formatDate(when, tz_(), "EEEE, MMMM d 'at' h:mm a")} and land in your inbox.\n\nOnly you get the email. You can cancel it from the Sheets Wrapped menu.`, ui.ButtonSet.OK);
}

function showSchedule() {
  const iso = PropertiesService.getUserProperties().getProperty('wrappedScheduledFor');
  const has = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'runScheduledWrap');
  SpreadsheetApp.getUi().alert(has && iso
    ? `Your Wrapped is scheduled for ${Utilities.formatDate(new Date(iso), tz_(), "EEEE, MMMM d 'at' h:mm a")}.`
    : 'Nothing is scheduled yet. Pick a day from the 📅 menu.');
}

function cancelSchedule() {
  removeScheduledTriggers_();
  SpreadsheetApp.getUi().alert('Cancelled. Nothing will run on its own.');
}

function removeScheduledTriggers_() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'runScheduledWrap').forEach(t => ScriptApp.deleteTrigger(t));
  PropertiesService.getUserProperties().deleteProperty('wrappedScheduledFor');
}

// What the timer calls. In January it wraps the year that just ended.
function runScheduledWrap() {
  removeScheduledTriggers_();
  const now = new Date();
  const year = Number(Utilities.formatDate(now, tz_(), 'yyyy')) - (Utilities.formatDate(now, tz_(), 'M') === '1' ? 1 : 0);
  emailWrapped_(wrap_(year, 'sheets'));
}

function emailWrapped_(result) {
  if (!result || !result.myEmail) return;
  const ss = SpreadsheetApp.getActive();
  const s = result.stats;
  const t = s.time;
  const big = (label, value) => `<td style="padding:12px;text-align:center;background:#e06666;border-radius:8px;color:#fff">
      <div style="font-size:28px;font-weight:bold">${value}</div><div style="font-size:13px">${label}</div></td>`;
  const rows = result.rows.slice(2).filter(r => r[1] !== '').map(r => {
    const value = String(r[1]).replace(/^=HYPERLINK\("[^"]*", "(.*)"\)$/, '$1').replace(/""/g, '"');
    return `<tr><td style="padding:4px 8px;color:#666">${esc_(r[0])}</td><td style="padding:4px 8px;font-weight:bold">${esc_(value)}</td></tr>`;
  }).join('');
  const html = `<div style="font-family:Arial,sans-serif;max-width:560px;margin:auto">
    <div style="background:#cc0000;color:#fff;padding:24px;border-radius:12px;text-align:center">
      <div style="font-size:32px;font-weight:bold">🎁 Your ${result.year} Sheets Wrapped</div>
      <div style="font-size:20px;margin-top:8px">You're <b>${esc_(s.persona.name)}</b></div>
      <div style="font-size:14px;margin-top:4px">${esc_(s.persona.why)}</div>
    </div>
    <table style="width:100%;border-spacing:8px;margin-top:8px"><tr>
      ${big('hours in Sheets (est.)', Math.round(t.hours).toLocaleString())}
      ${big('sheets created', s.created.length)}
      ${big('collaborators', s.collaborators.size)}
    </tr></table>
    <table style="width:100%;font-size:14px;margin-top:8px">${rows}</table>
    <p style="text-align:center;margin-top:20px"><a href="${ss.getUrl()}" style="background:#cc0000;color:#fff;padding:12px 20px;border-radius:8px;text-decoration:none">Open my Sheets Wrapped</a></p>
    <p style="font-size:12px;color:#888;text-align:center">Your own script made this from your own Drive and sent it only to you. Screenshot it and share if you like.<br>
    Made with Sheets Wrapped by <a href="https://bettersheets.co">BetterSheets.co</a></p></div>`;
  MailApp.sendEmail({ to: result.myEmail, subject: `🎁 Your ${result.year} Sheets Wrapped: you're ${s.persona.name}`, htmlBody: html, name: 'Sheets Wrapped' });
  ss.toast(`Emailed to ${result.myEmail}`, '✉️ Sent', 8);
}

function esc_(v) {
  return String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

// Your own time zone, from your Google Calendar settings. The template ships set to New York, so without this
// someone in Bali saw their busiest hour as midnight. Falls back to the spreadsheet's zone.
let userTz;
function tz_() {
  if (userTz) return userTz;
  try { userTz = Calendar.Calendars.get('primary').timeZone; } catch (e) { /* no calendar access */ }
  return (userTz = userTz || SpreadsheetApp.getActive().getSpreadsheetTimeZone());
}

// A little something to read while Drive pages load. 100 years ago this year...
function festiveFact_(page) {
  const facts = [
    '100 years ago, in 1926, Route 66 was born.',
    'Winnie-the-Pooh was first published in October 1926.',
    'In 1926, Robert Goddard launched the first liquid-fueled rocket.',
    'The first commercial Christmas card was created in 1843 by Sir Henry Cole.',
    'Rudolph the Red-Nosed Reindeer was created in 1939 for Montgomery Ward stores.',
    'The Rockefeller Center Christmas tree lit up for the first time in 1931.',
  ];
  return facts[(page - 1) % facts.length];
}

/**
 * Thanks for reading through all the script. I hope you learned something new or found it interesting in some way.
 *
 * If you're new to apps script I recommend this course:
 * Spreadsheet Automation 101
 * https://bettersheets.co/courses/spreadsheet-automation-101
 *
 * Become a full fledged member at https://bettersheets.co/
 * ⚙️ Automate your sheets.
 * 📊 Design cool dashboards
 * 💰 Make sheets you can sell yourself.
 */
