/************************************************************
 * VRA Match Calendars – MASTER → Calendar sync (PROD/TEST)
 * Requires: Advanced Google Service "Calendar API" enabled.
 * Default TZ: Europe/Amsterdam
 *
 * PROD spreadsheet (MASTER & CHANGES already exist):
 *   ID = 1hxws6jTapKq_iRXCRROLKr0MEQkzv2Vx4_mxjl54RtA
 *
 * New tabs per WORKBOOK (prod or test workbook):
 *   EVENTS, CALENDAR_CHANGES (created if missing)
 * Central CONFIG stays in PROD workbook.
 ************************************************************/

const GLOBAL_DEFAULTS = {
  // --- CORE
  PROD_SPREADSHEET_ID: '1hxws6jTapKq_iRXCRROLKr0MEQkzv2Vx4_mxjl54RtA',
  TIMEZONE: 'Europe/Amsterdam',

  // --- CALENDAR NAMES (PROD)
  CAL_1_NAME: 'All matches at VRA',
  CAL_2_NAME: 'All matches of VRA teams',
  CAL_3_NAME: 'All THE matches',

  // --- ACL / ACCESS
  VRA_DOMAIN: 'vra.nl',
  SECRETARY_GROUP: 'wedstrijdsecretaris@vra.nl',
  GROUNDSMAN_GROUP: 'groundsman@vra.nl',

  // --- FILTERS
  VENUE_INCLUDE_REGEX: '\\bVRA\\b', // matches op VRA-venue
  TEAM_INCLUDE_REGEX: '^VRA\\b',    // teams die met "VRA" beginnen
  THE_GRADE_IDS: '',                // CSV, bv "73942,71374"

  // --- MATCHCENTRE
  BASE_URL: 'https://matchcentre.kncb.nl/match/',

  // --- TEST MODE
  TEST_MODE: 'FALSE',                 // 'TRUE' of 'FALSE'
  TEST_SPREADSHEET_ID: '',            // wordt gevuld bij aanzetten testmode
  TEST_CAL_SUFFIX: ' (TEST)',
  TEST_SAMPLE_SIZE: '100',            // aantal rows dat gekopieerd wordt naar test
  TEST_ONLY_GRADE_IDS: '',            // optioneel CSV filter (leeg = alle)

  // --- RUNTIME STORES (calendar IDs worden hier bewaard)
  CAL_1_ID: '',
  CAL_2_ID: '',
  CAL_3_ID: '',
  CAL_1_TEST_ID: '',
  CAL_2_TEST_ID: '',
  CAL_3_TEST_ID: ''
};

// Sheet names (per WORKBOOK)
const SHEET_EVENTS = 'EVENTS';
const SHEET_CALCHG = 'CALENDAR_CHANGES';

// CONFIG lives in PROD
const SHEET_CONFIG = 'CONFIG';

// Safety: known MASTER headers (we’ll auto-map best-effort)
const MASTER_HEADER_MAP = {
  match_id: ['match_id','id'],
  association_id: ['association_id','assoc_id'],
  home_team: ['home_team','home','team_home'],
  away_team: ['away_team','away','team_away'],
  grade_id: ['grade_id'],
  grade_name: ['grade_name','grade'],
  round: ['round'],
  start_iso: ['start_iso','start_datetime','start','start_time'],
  end_iso: ['end_iso','end_datetime','end','end_time'],
  venue_name: ['venue_name','venue','ground','location_name'],
  venue_address: ['venue_address','address','location_address'],
  status: ['status','result_status'],
  score_text: ['score_text','score','result_text','title_if_played']
};

/** ================= UI MENU ================= */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('VRA Match Calendars')
    .addItem('Setup calendars', 'setupCalendars')
    .addItem('Sync calendars', 'syncAllCalendars')
    .addItem('Purge calendars (choose)', 'purgeCalendars')
    .addSeparator()
    .addItem('Toggle TEST MODE (enter/exit)', 'toggleTestMode')
    .addItem('Refresh TEST data (sample from PROD)', 'refreshTestData')
    .addSeparator()
    .addItem('Rebuild events index', 'rebuildEventsIndex')
    .addToUi();
}

/** ================= BOOTSTRAP HELPERS (breken recursie) ================= **/
// Gebruik deze alleen binnen readConfig_() om de PROD-sheet te openen
function getProdSpreadsheetRaw_() {
  // LET OP: gebruikt uitsluitend GLOBAL_DEFAULTS, dus geen readConfig_() hier!
  var id = GLOBAL_DEFAULTS.PROD_SPREADSHEET_ID;
  if (!id) throw new Error('GLOBAL_DEFAULTS.PROD_SPREADSHEET_ID is leeg.');
  return SpreadsheetApp.openById(id);
}

// Gebruik deze alleen binnen readConfig_() zodat we CONFIG kunnen lezen/schrijven
function getConfigSheetRaw_() {
  var prod = getProdSpreadsheetRaw_();
  var sh = prod.getSheetByName(SHEET_CONFIG);
  if (!sh) sh = prod.insertSheet(SHEET_CONFIG);
  return sh;
}

/** ================= CONFIG ================= **/
// Normaal gebruik elders in de code (NA het laden van CONFIG)
function getProdSpreadsheet_() {
  var cfg = readConfig_(); // veilig: readConfig_() gebruikt RAW openers
  return SpreadsheetApp.openById(cfg.PROD_SPREADSHEET_ID);
}

function getWorkSpreadsheet_() {
  var cfg = readConfig_();
  var useTest = (String(cfg.TEST_MODE).toUpperCase() === 'TRUE');
  var id = (useTest && cfg.TEST_SPREADSHEET_ID) ? cfg.TEST_SPREADSHEET_ID : cfg.PROD_SPREADSHEET_ID;
  return SpreadsheetApp.openById(id);
}

function getConfigSheet_() {
  // CONFIG leeft altijd in PROD
  // Veilig, want readConfig_() gebruikt RAW varianten en veroorzaakt geen recursie
  var prod = getProdSpreadsheet_();
  var sh = prod.getSheetByName(SHEET_CONFIG);
  if (!sh) sh = prod.insertSheet(SHEET_CONFIG);
  return sh;
}

function readConfig_() {
  // BELANGRIJK: lees CONFIG via RAW openers, zodat we hier geen recursie triggeren
  var sh = getConfigSheetRaw_();
  var rng = sh.getDataRange();
  var vals = rng.getValues();
  var cfg = Object.assign({}, GLOBAL_DEFAULTS);

  for (var i = 0; i < vals.length; i++) {
    var k = String(vals[i][0] || '').trim();
    var v = String(vals[i][1] || '').trim();
    if (k && (k in cfg)) cfg[k] = v;
  }

  // Schrijf ontbrekende defaults terug (ook via RAW sheet)
  writeBackMissingDefaults_(cfg, sh);

  return cfg;
}

function writeBackMissingDefaults_(cfg, configSheet /* RAW sheet! */) {
  var vals = configSheet.getDataRange().getValues();
  var existing = {};
  for (var i = 0; i < vals.length; i++) {
    existing[String(vals[i][0] || '').trim()] = true;
  }
  var append = [];
  Object.keys(GLOBAL_DEFAULTS).forEach(function(k) {
    if (!existing[k]) append.push([k, cfg[k]]);
  });
  if (append.length) configSheet.getRange(configSheet.getLastRow() + 1, 1, append.length, 2).setValues(append);
}

/** ================= SHEET HELPERS (workbook-scoped) ================= */
function ensureSheetIn_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (headers && headers.length) sh.getRange(1,1,1,headers.length).setValues([headers]);
  } else if (headers && headers.length) {
    // ensure header row if empty
    const first = sh.getRange(1,1,1,headers.length).getValues()[0];
    const hasAny = first.some(v=>String(v||'').trim()!=='');
    if (!hasAny) sh.getRange(1,1,1,headers.length).setValues([headers]);
  }
  return sh;
}

function getMasterRows_(cfg) {
  const prod = getProdSpreadsheet_(); // MASTER staat in PROD
  const sh = prod.getSheetByName('MASTER');
  if (!sh) throw new Error('MASTER tab niet gevonden in PROD.');
  const vals = sh.getDataRange().getValues();
  if (vals.length<2) return [];

  const header = vals[0].map(h=>String(h||'').trim());
  const idxMap = buildHeaderIndex_(header);

  const rows=[];
  for (let i=1;i<vals.length;i++){
    const rowObj = {};
    for (const key in MASTER_HEADER_MAP){
      rowObj[key] = getFieldVal_(vals[i], header, MASTER_HEADER_MAP[key], idxMap);
    }
    if (!rowObj.match_id) continue;
    rows.push(rowObj);
  }
  return rows;
}

function buildHeaderIndex_(header) {
  const map={};
  header.forEach((h, i)=> map[String(h).toLowerCase()] = i);
  return map;
}

function getFieldVal_(row, header, candidates, idxMap) {
  for (const cand of candidates){
    const i = idxMap[String(cand).toLowerCase()];
    if (i!=null) return row[i];
  }
  return ''; // not found
}

/** ================= CALENDAR SETUP / ACL ================= */
function setupCalendars() {
  const cfg = readConfig_();
  const useTest = String(cfg.TEST_MODE).toUpperCase()==='TRUE';

  // Per-WORKBOOK tabs
  const work = getWorkSpreadsheet_();
  ensureSheetIn_(work, SHEET_EVENTS, ['calendar_key','calendar_id','match_id','event_id','etag','hash','last_synced','title','start_iso','end_iso']);
  ensureSheetIn_(work, SHEET_CALCHG, [
    'calendar_key (optional: CAL_1|CAL_2|CAL_3)',
    'match_id',
    'override_summary',
    'override_location',
    'override_start_iso',
    'override_end_iso',
    'override_visibility',
    'override_transparency',
    'override_description_append',
    'override_cancelled (TRUE/FALSE)',
    'ground_name',
    'pitch',
    'last_editor',
    'last_edit_at'
  ]);

  // Kies namen (TEST krijgt suffix)
  const name1 = cfg.CAL_1_NAME + (useTest ? cfg.TEST_CAL_SUFFIX : '');
  const name2 = cfg.CAL_2_NAME + (useTest ? cfg.TEST_CAL_SUFFIX : '');
  const name3 = cfg.CAL_3_NAME + (useTest ? cfg.TEST_CAL_SUFFIX : '');

  const cal1 = ensureCalendarByName_(name1, cfg.TIMEZONE);
  const cal2 = ensureCalendarByName_(name2, cfg.TIMEZONE);
  const cal3 = ensureCalendarByName_(name3, cfg.TIMEZONE);

  // ACLs volgens requirements
  applyAcls_(cal1.id, [
    {type:'group', value: cfg.SECRETARY_GROUP, role:'owner'},
    {type:'group', value: cfg.GROUNDSMAN_GROUP, role:'writer'},
    {type:'domain', value: cfg.VRA_DOMAIN, role:'reader'}
  ]);
  applyAcls_(cal2.id, [
    {type:'group', value: cfg.SECRETARY_GROUP, role:'owner'},
    {type:'default', role:'reader'}
  ]);
  applyAcls_(cal3.id, [
    {type:'group', value: cfg.SECRETARY_GROUP, role:'owner'},
    {type:'default', role:'reader'}
  ]);

  // Bewaar ID’s per modus
  if (useTest) {
    setConfig_('CAL_1_TEST_ID', cal1.id);
    setConfig_('CAL_2_TEST_ID', cal2.id);
    setConfig_('CAL_3_TEST_ID', cal3.id);
  } else {
    setConfig_('CAL_1_ID', cal1.id);
    setConfig_('CAL_2_ID', cal2.id);
    setConfig_('CAL_3_ID', cal3.id);
  }

  SpreadsheetApp.getActive().toast('Calendars klaar (modus: '+(useTest?'TEST':'PROD')+')', 'Setup', 6);
}

function ensureCalendarByName_(name, timeZone) {
  // search in CalendarList
  const list = Calendar.CalendarList.list();
  const hit = (list.items||[]).find(i => i.summary === name);
  if (hit) return Calendar.Calendars.get(hit.id);
  // create
  return Calendar.Calendars.insert({ summary: name, timeZone });
}

function applyAcls_(calendarId, rules) {
  rules.forEach(rule=>{
    const body = { role: rule.role };
    body.scope = rule.type==='default' ? {type:'default'} : {type:rule.type, value:rule.value};
    try {
      Calendar.Acl.insert(body, calendarId);
    } catch(e) {
      // fallback owner -> writer
      if (rule.role==='owner'){
        try {
          body.role='writer';
          Calendar.Acl.insert(body, calendarId);
        } catch(e2){ Logger.log('ACL insert fail (fallback): '+e2); }
      } else {
        Logger.log('ACL insert fail: '+e);
      }
    }
  });
}

/** ================= SYNC ================= */
function syncAllCalendars() {
  const cfg = readConfig_();
  const useTest = String(cfg.TEST_MODE).toUpperCase()==='TRUE';

  const rows = getMasterRows_(cfg);
  if (!rows.length) { SpreadsheetApp.getActive().toast('MASTER bevat geen rijen.', 'Sync', 6); return; }

  const venueRe = new RegExp(cfg.VENUE_INCLUDE_REGEX,'i');
  const teamRe  = new RegExp(cfg.TEAM_INCLUDE_REGEX,'i');
  const gradeSet = toIdSet_(cfg.THE_GRADE_IDS);

  const nowRun = formatRunId_(new Date(), cfg.TIMEZONE);

  // Kies kalender IDs per modus
  const calIds = {
    CAL_1: useTest ? cfg.CAL_1_TEST_ID : cfg.CAL_1_ID,
    CAL_2: useTest ? cfg.CAL_2_TEST_ID : cfg.CAL_2_ID,
    CAL_3: useTest ? cfg.CAL_3_TEST_ID : cfg.CAL_3_ID
  };

  // Index & overrides uit WORKBOOK (prod of test)
  const work = getWorkSpreadsheet_();
  const eventsIndex = loadEventsIndex_(work);
  const overridesIdx = loadOverridesIndex_(work);

  let created=0, updated=0, unchanged=0;

  rows.forEach(r=>{
    const matchId = String(r.match_id||'').trim();
    if (!matchId) return;

    // Doel-agenda’s bepalen
    const onVRAvenue = venueRe.test(String(r.venue_name||''));
    const isHomeVRA  = teamRe.test(String(r.home_team||''));
    const isAwayVRA  = teamRe.test(String(r.away_team||''));
    const inGrades   = gradeSet.has(String(r.grade_id||''));

    const targets = [];
    if (onVRAvenue || isHomeVRA) targets.push('CAL_1');
    if (isHomeVRA || isAwayVRA)  targets.push('CAL_2');
    if (inGrades)                targets.push('CAL_3');

    targets.forEach(calKey=>{
      const calendarId = calIds[calKey];
      if (!calendarId) return;
      const payloadBase = buildEventPayloadFromMaster_(r, cfg, nowRun);

      // Merge overrides (per-calKey of globaal)
      const merged = applyOverrides_(payloadBase, overridesIdx, calKey, matchId, cfg);

      const res = upsertEvent_(work, calKey, calendarId, matchId, merged, eventsIndex);
      if (res.action==='created') created++;
      else if (res.action==='updated') updated++;
      else unchanged++;
    });
  });

  SpreadsheetApp.getActive().toast(`Sync klaar. Created: ${created}, Updated: ${updated}, Unchanged: ${unchanged}`, 'Sync', 8);
}

function toIdSet_(csv) {
  const s=new Set();
  String(csv||'').split(',').map(x=>x.trim()).filter(Boolean).forEach(x=>s.add(x));
  return s;
}

function buildEventPayloadFromMaster_(r, cfg, runId) {
  const tz = cfg.TIMEZONE;
  const status = String(r.status||'').toUpperCase();
  const played = (status==='COMPLETED' || status==='FINISHED' || status==='PLAYED');

  const title = played && r.score_text ? String(r.score_text) : `${r.home_team} vs ${r.away_team}`;

  const startIso = normalizeIso_(r.start_iso, tz);
  const endIso   = r.end_iso ? normalizeIso_(r.end_iso, tz) : addHoursIso_(startIso, tz, 6);

  const locParts = [String(r.venue_name||'').trim(), String(r.venue_address||'').trim()].filter(Boolean);
  const location = locParts.join(', ');

  const associationId = String(r.association_id||'').trim();
  const matchId = String(r.match_id||'').trim();
  const liveUrl = `${cfg.BASE_URL}${associationId}-${matchId}/scorecard/`;

  const desc = [
    `Match number: ${matchId}`,
    `Grade: ${r.grade_name} (${r.grade_id})`,
    `Round: ${r.round || ''}`,
    '',
    `Live score link: ${liveUrl}`,
    '',
    `Last updated: ${runId}`
  ].join('\n');

  const e = {
    summary: title,
    location: location,
    description: desc,
    visibility: 'public',            // {Visibility}: Public
    transparency: 'transparent',     // {Availability}: Free
    guestsCanInviteOthers: false,    // {RSVP}: No (geen gasten)
    guestsCanModify: false,
    guestsCanSeeOtherGuests: false,
    start: { dateTime: startIso, timeZone: tz },
    end:   { dateTime: endIso,   timeZone: tz },
    source: { title: 'KNCB Matchcentre', url: liveUrl },
    extendedProperties: {
      private: {
        match_id: matchId,
        association_id: associationId,
        grade_id: String(r.grade_id||'')
      }
    }
  };
  e.__hash = computeEventHash_(e);
  return e;
}

/** ========= Overrides (CALENDAR_CHANGES) =========
 * Schema (in WORKBOOK):
 *  calendar_key (optional: CAL_1|CAL_2|CAL_3 or empty for all)
 *  match_id
 *  override_summary, override_location, override_start_iso, override_end_iso
 *  override_visibility, override_transparency
 *  override_description_append
 *  override_cancelled (TRUE/FALSE)
 *  ground_name, pitch
 *  last_editor, last_edit_at
 */
function loadOverridesIndex_(work) {
  const sh = ensureSheetIn_(work, SHEET_CALCHG, []);
  const vals = sh.getDataRange().getValues();
  const idx = {}; // {match_id -> [rows] }
  for (let i=1;i<vals.length;i++){
    const row = vals[i];
    const obj = {
      calendar_key: String(row[0]||'').trim(),
      match_id: String(row[1]||'').trim(),
      o_summary: row[2], o_loc: row[3],
      o_start: row[4], o_end: row[5],
      o_vis: row[6], o_trans: row[7],
      o_desc_app: row[8],
      o_cancel: String(row[9]||'').toUpperCase()==='TRUE',
      ground_name: row[10], pitch: row[11]
      // last_editor/last_edit_at read-only
    };
    if (!obj.match_id) continue;
    if (!idx[obj.match_id]) idx[obj.match_id]=[];
    idx[obj.match_id].push(obj);
  }
  return idx;
}

function applyOverrides_(payload, overridesIdx, calKey, matchId, cfg) {
  const list = overridesIdx[matchId] || [];
  // pick rows for this calKey or generic (empty calendar_key)
  const rows = list.filter(o => !o.calendar_key || String(o.calendar_key).toUpperCase()===calKey);

  if (!rows.length) return payload;

  // merge last one wins (bottom-most)
  const e = JSON.parse(JSON.stringify(payload));
  rows.forEach(o=>{
    if (o.o_summary) e.summary = String(o.o_summary);
    if (o.o_loc)     e.location = String(o.o_loc);
    if (o.o_start)   e.start.dateTime = normalizeIso_(o.o_start, cfg.TIMEZONE);
    if (o.o_end)     e.end.dateTime   = normalizeIso_(o.o_end, cfg.TIMEZONE);
    if (o.o_vis)     e.visibility = String(o.o_vis);
    if (o.o_trans)   e.transparency = String(o.o_trans);

    // ground/pitch → voeg toe onderaan description
    const extra = [];
    if (o.ground_name) extra.push(`Ground: ${o.ground_name}`);
    if (o.pitch)       extra.push(`Pitch: ${o.pitch}`);
    if (o.o_desc_app)  extra.push(String(o.o_desc_app));
    if (extra.length){
      e.description = [e.description, '', ...extra].join('\n');
    }

    if (o.o_cancel){
      // Markeer duidelijk in title (we verwijderen event niet)
      if (!String(e.summary).toUpperCase().includes('[CANCELLED]')) {
        e.summary = `[CANCELLED] ${e.summary}`;
      }
    }
  });

  e.__hash = computeEventHash_(e); // recompute effective hash after overrides
  return e;
}

/** ================= EVENTS INDEX (per WORKBOOK) ================= */
function loadEventsIndex_(work) {
  const sh = ensureSheetIn_(work, SHEET_EVENTS, ['calendar_key','calendar_id','match_id','event_id','etag','hash','last_synced','title','start_iso','end_iso']);
  const vals = sh.getDataRange().getValues();
  const idx = {};
  for (let i=1;i<vals.length;i++){
    const [calKey, calId, matchId, eventId, etag, hash, lastSynced, title, startIso, endIso] = vals[i];
    if (!calKey || !matchId) continue;
    if (!idx[calKey]) idx[calKey]={};
    idx[calKey][String(matchId)] = { row:i+1, calKey, calId, matchId:String(matchId), eventId:String(eventId||''), etag, hash:String(hash||''), lastSynced, title, startIso, endIso };
  }
  return idx;
}

function upsertEvent_(work, calKey, calendarId, matchId, payload, index) {
  const sh = ensureSheetIn_(work, SHEET_EVENTS, ['calendar_key','calendar_id','match_id','event_id','etag','hash','last_synced','title','start_iso','end_iso']);
  const found = index[calKey] && index[calKey][matchId];
  const now = new Date();

  if (!found || !found.eventId) {
    const ins = Calendar.Events.insert(stripHash_(payload), calendarId);
    sh.appendRow([calKey, calendarId, matchId, ins.id, ins.etag, payload.__hash, now, payload.summary, payload.start.dateTime, payload.end.dateTime]);
    return {action:'created', id:ins.id};
  }

  if (String(found.hash||'') === String(payload.__hash||'')) {
    return {action:'unchanged'};
  }

  const upd = Calendar.Events.patch(stripHash_(payload), calendarId, found.eventId);

  // schrijf terug
  sh.getRange(found.row, 4, 1, 7).setValues([[
    upd.id, upd.etag, payload.__hash, now, payload.summary, payload.start.dateTime, payload.end.dateTime
  ]]);

  // CHANGES van beheer loggen we in CALENDAR_CHANGES (bron); hier niet dubbel loggen
  return {action:'updated', id:upd.id};
}

function stripHash_(payload){
  const c = JSON.parse(JSON.stringify(payload));
  delete c.__hash;
  return c;
}

/** ================= PURGE / UTIL ================= */
function purgeCalendars() {
  const cfg = readConfig_();
  const useTest = String(cfg.TEST_MODE).toUpperCase()==='TRUE';
  const ui = SpreadsheetApp.getUi();

  const names = [
    (useTest? cfg.CAL_1_NAME+cfg.TEST_CAL_SUFFIX : cfg.CAL_1_NAME),
    (useTest? cfg.CAL_2_NAME+cfg.TEST_CAL_SUFFIX : cfg.CAL_2_NAME),
    (useTest? cfg.CAL_3_NAME+cfg.TEST_CAL_SUFFIX : cfg.CAL_3_NAME)
  ];

  const msg = [
    'Welke agenda(’s) wil je leegmaken? Geef nummers, komma-gescheiden:',
    `1) ${names[0]}`,
    `2) ${names[1]}`,
    `3) ${names[2]}`,
    '',
    'LET OP: dit verwijdert ALLE events in de geselecteerde agenda’s in de huidige modus ('+(useTest?'TEST':'PROD')+').'
  ].join('\n');

  const res = ui.prompt('Purge calendars', msg, ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const choice = res.getResponseText().trim();
  if (!choice) return;

  const idMap = {
    '1': useTest ? cfg.CAL_1_TEST_ID : cfg.CAL_1_ID,
    '2': useTest ? cfg.CAL_2_TEST_ID : cfg.CAL_2_ID,
    '3': useTest ? cfg.CAL_3_TEST_ID : cfg.CAL_3_ID
  };

  const keyMap = { '1':'CAL_1', '2':'CAL_2', '3':'CAL_3' };

  const work = getWorkSpreadsheet_();
  choice.split(',').map(s=>s.trim()).filter(Boolean).forEach(n=>{
    const calId = idMap[n];
    const calKey = keyMap[n];
    if (!calId) return;
    deleteAllEvents_(calId);
    pruneEventsIndex_(work, calKey);
  });

  ui.alert('Purge voltooid.');
}

function deleteAllEvents_(calendarId) {
  let pageToken;
  do {
    const list = Calendar.Events.list(calendarId, {maxResults:2500, pageToken, singleEvents:false, showDeleted:false});
    (list.items||[]).forEach(ev=> { Calendar.Events.delete(calendarId, ev.id); });
    pageToken = list.nextPageToken;
  } while (pageToken);
}

function pruneEventsIndex_(work, calKey) {
  const sh = ensureSheetIn_(work, SHEET_EVENTS, ['calendar_key','calendar_id','match_id','event_id','etag','hash','last_synced','title','start_iso','end_iso']);
  const vals = sh.getDataRange().getValues();
  const keep = [vals[0]];
  for (let i=1;i<vals.length;i++){
    if (String(vals[i][0])!==calKey) keep.push(vals[i]);
  }
  sh.clearContents();
  sh.getRange(1,1,keep.length,keep[0].length).setValues(keep);
}

function rebuildEventsIndex() {
  const work = getWorkSpreadsheet_();
  ensureSheetIn_(work, SHEET_EVENTS, ['calendar_key','calendar_id','match_id','event_id','etag','hash','last_synced','title','start_iso','end_iso']);
  SpreadsheetApp.getActive().toast('Rebuild complete (no-op).', 'Index', 3);
}

/** ================= TEST MODE ================= */
function toggleTestMode() {
  const cfg = readConfig_();
  const isOn = String(cfg.TEST_MODE).toUpperCase()==='TRUE';
  if (isOn) {
    setConfig_('TEST_MODE','FALSE');
    SpreadsheetApp.getActive().toast('TEST MODE uitgeschakeld. Nu in PROD.', 'Test mode', 5);
  } else {
    // ensure test sheet
    let testId = cfg.TEST_SPREADSHEET_ID;
    if (!testId) {
      testId = createTestSpreadsheetFromProd_();
      setConfig_('TEST_SPREADSHEET_ID', testId);
    }
    setConfig_('TEST_MODE','TRUE');
    SpreadsheetApp.getActive().toast('TEST MODE ingeschakeld. Werkend tegen testsheet en testagenda’s.', 'Test mode', 7);
  }
}

function refreshTestData() {
  const cfg = readConfig_();
  if (String(cfg.TEST_MODE).toUpperCase()!=='TRUE' && !cfg.TEST_SPREADSHEET_ID) {
    SpreadsheetApp.getActive().toast('Zet eerst TEST MODE aan (maakt testsheet aan).', 'Test data', 6);
    return;
  }
  createTestSpreadsheetFromProd_(true); // refresh = true
  SpreadsheetApp.getActive().toast('TEST data ververst.', 'Test data', 6);
}

function createTestSpreadsheetFromProd_(refresh=false) {
  const cfg = readConfig_();
  const prod = getProdSpreadsheet_();
  const sampleSize = Math.max(1, parseInt(cfg.TEST_SAMPLE_SIZE||'100',10));
  const testFilterGrades = toIdSet_(cfg.TEST_ONLY_GRADE_IDS);

  let test;
  if (refresh && cfg.TEST_SPREADSHEET_ID) {
    test = SpreadsheetApp.openById(cfg.TEST_SPREADSHEET_ID);
    // wis/refresh tabs we beheren
    clearOrCreate_(test, 'MASTER');
    clearOrCreate_(test, SHEET_EVENTS, ['calendar_key','calendar_id','match_id','event_id','etag','hash','last_synced','title','start_iso','end_iso']);
    clearOrCreate_(test, SHEET_CALCHG, [
      'calendar_key (optional: CAL_1|CAL_2|CAL_3)',
      'match_id','override_summary','override_location','override_start_iso','override_end_iso',
      'override_visibility','override_transparency','override_description_append','override_cancelled (TRUE/FALSE)',
      'ground_name','pitch','last_editor','last_edit_at'
    ]);
  } else {
    test = SpreadsheetApp.create('VRA Match Calendars – TEST');
    // init tabs
    ensureSheetIn_(test, 'MASTER', []);
    ensureSheetIn_(test, SHEET_EVENTS, ['calendar_key','calendar_id','match_id','event_id','etag','hash','last_synced','title','start_iso','end_iso']);
    ensureSheetIn_(test, SHEET_CALCHG, [
      'calendar_key (optional: CAL_1|CAL_2|CAL_3)',
      'match_id','override_summary','override_location','override_start_iso','override_end_iso',
      'override_visibility','override_transparency','override_description_append','override_cancelled (TRUE/FALSE)',
      'ground_name','pitch','last_editor','last_edit_at'
    ]);
  }

  // Kopie van PROD.MASTER → TEST.MASTER (sample/filter)
  const prodMaster = prod.getSheetByName('MASTER');
  if (!prodMaster) throw new Error('PROD MASTER ontbreekt.');
  const vals = prodMaster.getDataRange().getValues();
  if (vals.length<2) return test.getId();

  // filter op grades indien gevraagd
  const header = vals[0].map(x=>String(x||'').trim());
  const gcol = header.findIndex(h => h.toLowerCase()==='grade_id');
  const rows = [];
  for (let i=1;i<vals.length;i++){
    if (gcol>=0 && testFilterGrades.size>0) {
      const gid = String(vals[i][gcol]||'').trim();
      if (!testFilterGrades.has(gid)) continue;
    }
    rows.push(vals[i]);
    if (rows.length>=sampleSize) break;
  }
  const testMaster = test.getSheetByName('MASTER');
  testMaster.clearContents();
  testMaster.getRange(1,1,1,header.length).setValues([header]);
  if (rows.length) testMaster.getRange(2,1,rows.length,header.length).setValues(rows);

  return test.getId();
}

function clearOrCreate_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (headers && headers.length) sh.getRange(1,1,1,headers.length).setValues([headers]);
  } else {
    sh.clearContents();
    if (headers && headers.length) sh.getRange(1,1,1,headers.length).setValues([headers]);
  }
}

/** ================= DATE/HASH HELPERS ================= */
function normalizeIso_(val, tz) {
  const s = String(val||'').trim();
  if (s.match(/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}/)) return s;
  const dt = (val instanceof Date) ? val : new Date(val);
  return toIso_(dt, tz);
}

function toIso_(date, tz) {
  const y = Utilities.formatDate(date, tz, 'yyyy-MM-dd');
  const t = Utilities.formatDate(date, tz, 'HH:mm:ss');
  return `${y}T${t}`; // timeZone meegegeven in event → offset door server
}

function addHoursIso_(startIso, tz, h) {
  const d = new Date(startIso);
  d.setHours(d.getHours()+h);
  return toIso_(d, tz);
}

function computeEventHash_(e) {
  const pick = {
    summary: e.summary,
    location: e.location,
    description: e.description,
    visibility: e.visibility,
    transparency: e.transparency,
    start: e.start.dateTime,
    end: e.end.dateTime
  };
  const str = JSON.stringify(pick);
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, str, Utilities.Charset.UTF_8);
  return bytes.map(b => (b+256)%256).map(b => b.toString(16).padStart(2,'0')).join('');
}

function formatRunId_(date, tz) {
  return Utilities.formatDate(date, tz, 'dd-MM-yyyy HH:mm:ss');
}
