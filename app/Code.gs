/**
 * Christmas Card List
 * A Google Apps Script web app that reads a Google Contacts label, lets you
 * check people off each year, and shows progress stats.
 *
 * Card status lives in a Google Sheet that setup() creates in your Drive.
 * Removing someone from the list only removes the label. The contact itself
 * is never deleted.
 */

// ===== Settings =====
const LABEL_NAME = 'Christmas Card List'; // Exact name of your Google Contacts label (case doesn't matter)

// ===== Internals =====
const SHEET_NAME = 'Status';
const HEADERS = ['Year', 'ContactId', 'Name', 'Address', 'Sent', 'Received', 'Skipped', 'Updated'];
const COL = { year: 1, id: 2, name: 3, address: 4, sent: 5, received: 6, skipped: 7, updated: 8 };
const PERSON_FIELDS = 'names,addresses,organizations'; // addresses only: no emails or phone numbers
const CACHE_KEY = 'contacts_v4';

// ---------------------------------------------------------------------------
// One-time setup: run this from the Apps Script editor (Run > setup).
// ---------------------------------------------------------------------------
function setup() {
  const group = findGroup_();
  if (!group) {
    throw new Error('No Google Contacts label named "' + LABEL_NAME +
      '" was found. Fix LABEL_NAME at the top of Code.gs and run setup again.');
  }
  const props = PropertiesService.getScriptProperties();

  let ssId = props.getProperty('SHEET_ID');
  if (!ssId || !openSheet_(ssId)) {
    const ss = SpreadsheetApp.create('Christmas Card List (data)');
    const sh = ss.getSheets()[0];
    sh.setName(SHEET_NAME);
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
    ssId = ss.getId();
    props.setProperty('SHEET_ID', ssId);
  }

  let key = props.getProperty('KEY');
  if (!key) {
    key = Utilities.getUuid().replace(/-/g, '');
    props.setProperty('KEY', key);
  }

  Logger.log('Found label "%s" with %s contacts.', group.formattedName || group.name, group.memberCount || 0);
  Logger.log('Data sheet: https://docs.google.com/spreadsheets/d/%s', ssId);
  Logger.log('After you deploy, open:  <your web app URL>?k=%s', key);
}

/** Run this if the link ever leaks. Old links stop working. */
function newKey() {
  const key = Utilities.getUuid().replace(/-/g, '');
  PropertiesService.getScriptProperties().setProperty('KEY', key);
  Logger.log('New link ending:  ?k=%s', key);
}

// ---------------------------------------------------------------------------
// Web app entry point
// ---------------------------------------------------------------------------
function doGet(e) {
  const key = (e && e.parameter && e.parameter.k) || '';
  if (!validKey_(key)) {
    return HtmlService.createHtmlOutput(
      '<div style="font-family:-apple-system,sans-serif;padding:40px;text-align:center">' +
      '<h2>🎄 Christmas Cards</h2><p>This link is missing its key. Ask for the full link.</p></div>')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  const t = HtmlService.createTemplateFromFile('Index');
  t.key = key;
  return t.evaluate()
    .setTitle('Christmas Cards')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    // Lets the tree-icon front door page (GitHub Pages) show the app inside it.
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ---------------------------------------------------------------------------
// API called from the page with google.script.run
// ---------------------------------------------------------------------------

/** Everything the page needs for one year. */
function apiGetData(key, year, refresh) {
  check_(key);
  const nowYear = thisYear_();
  year = Number(year) || nowYear;
  const sh = sheet_();
  let list;

  if (year === nowYear) {
    const contacts = getContacts_(!!refresh);
    const rows = withLock_(function () { return syncYearRows_(sh, year, contacts); });
    const byId = {};
    rows.forEach(function (r) { if (r.year === year) byId[r.id] = r; });
    list = contacts.map(function (c) {
      const r = byId[c.id] || {};
      return Object.assign({}, c, { sent: !!r.sent, received: !!r.received, skipped: !!r.skipped });
    });
    return result_(year, nowYear, list, rows, true);
  }

  const rows = readRows_(sh);
  list = rows.filter(function (r) { return r.year === year; }).map(function (r) {
    return { id: r.id, name: r.name, address: r.address, sort: sortKeyFromName_(r.name),
      sent: !!r.sent, received: !!r.received, skipped: !!r.skipped };
  });
  return result_(year, nowYear, list, rows, false);
}

/** Set sent / received / skipped for one person in one year. */
function apiSetStatus(key, year, id, field, value, name, address) {
  check_(key);
  if (['sent', 'received', 'skipped'].indexOf(field) < 0) throw new Error('Unknown field');
  year = Number(year);
  const sh = sheet_();
  withLock_(function () {
    const rows = readRows_(sh);
    const r = rows.find(function (x) { return x.year === year && x.id === id; });
    if (r) {
      sh.getRange(r.row, COL[field]).setValue(!!value);
      sh.getRange(r.row, COL.updated).setValue(new Date());
    } else {
      const v = [year, id, name || '', address || '', false, false, false, new Date()];
      v[COL[field] - 1] = !!value;
      sh.appendRow(v);
    }
  });
  return true;
}

/** Search all Google Contacts for people not yet on the list. */
function apiSearch(key, query) {
  check_(key);
  query = String(query || '').trim();
  if (!query) return [];
  // Google asks for a warm-up call before searching.
  People.People.searchContacts({ query: '', readMask: 'names' });
  const res = People.People.searchContacts({ query: query, readMask: PERSON_FIELDS, pageSize: 25 });
  const onList = {};
  getContacts_(false).forEach(function (c) { onList[c.id] = true; });
  return (res.results || [])
    .map(function (x) { return toContact_(x.person); })
    .filter(function (c) { return c.name && !onList[c.id]; });
}

/** Add an existing contact to the label. */
function apiAddExisting(key, id) {
  check_(key);
  People.ContactGroups.Members.modify({ resourceNamesToAdd: [id] }, groupName_());
  clearCache_();
  return true;
}

/** Create a brand-new Google contact and put it on the label. */
function apiCreateContact(key, d) {
  check_(key);
  d = d || {};
  const first = String(d.first || '').trim();
  const last = String(d.last || '').trim();
  if (!first && !last) throw new Error('Enter a name');
  const person = { names: [{ givenName: first, familyName: last }] };
  if (d.street || d.city || d.region || d.postal) {
    person.addresses = [{
      type: 'home',
      streetAddress: String(d.street || '').trim(),
      city: String(d.city || '').trim(),
      region: String(d.region || '').trim(),
      postalCode: String(d.postal || '').trim(),
      country: String(d.country || '').trim()
    }];
  }
  const created = People.People.createContact(person, { personFields: 'names' });
  People.ContactGroups.Members.modify({ resourceNamesToAdd: [created.resourceName] }, groupName_());
  clearCache_();
  return true;
}

/**
 * Change a person's name and/or mailing address in Google Contacts.
 * Name: updates their main name (first/last), keeping any middle name or title.
 * Address: replaces their home address (or their first address if none is
 * marked home); other addresses are left alone.
 */
function apiUpdateContact(key, id, d) {
  check_(key);
  d = d || {};
  const clean = function (v) { return String(v || '').trim(); };
  const p = People.People.get(id, { personFields: 'names,addresses' });
  const body = { resourceName: id, etag: p.etag };
  const fields = [];

  // Name
  const first = clean(d.first), last = clean(d.last);
  const names = p.names || [];
  const old = names[0] || {};
  if ((first || last) && (first !== (old.givenName || '') || last !== (old.familyName || ''))) {
    const n = { givenName: first, familyName: last };
    ['middleName', 'honorificPrefix', 'honorificSuffix'].forEach(function (k) { if (old[k]) n[k] = old[k]; });
    if (names.length) names[0] = n; else names.push(n);
    body.names = names;
    fields.push('names');
  }

  // Address
  if (d.addressChanged !== false) {
    const next = {
      streetAddress: clean(d.street), city: clean(d.city), region: clean(d.region),
      postalCode: clean(d.postal), country: clean(d.country)
    };
    const empty = !Object.keys(next).some(function (k) { return next[k]; });
    const addrs = p.addresses || [];
    let i = addrs.findIndex(function (x) { return x.type === 'home'; });
    if (i < 0) i = addrs.length ? 0 : -1;
    if (empty) {
      if (i >= 0) addrs.splice(i, 1);
    } else {
      next.type = i >= 0 && addrs[i].type ? addrs[i].type : 'home';
      if (i >= 0) addrs[i] = next; else addrs.push(next);
    }
    body.addresses = addrs;
    fields.push('addresses');
  }

  const updated = fields.length
    ? People.People.updateContact(body, id, { updatePersonFields: fields.join(','), personFields: PERSON_FIELDS })
    : People.People.get(id, { personFields: PERSON_FIELDS });
  clearCache_();
  const c = toContact_(updated);
  const sh = sheet_();
  const year = thisYear_();
  withLock_(function () {
    readRows_(sh).filter(function (r) { return r.year === year && r.id === id; })
      .forEach(function (r) { sh.getRange(r.row, COL.name, 1, 2).setValues([[c.name, c.address]]); });
  });
  return c;
}

/** Older name for the same thing, kept so an open page keeps working. */
function apiUpdateAddress(key, id, d) { return apiUpdateContact(key, id, d); }

/** Take someone off the list (removes the label only; the contact is kept). */
function apiRemove(key, id) {
  check_(key);
  People.ContactGroups.Members.modify({ resourceNamesToRemove: [id] }, groupName_());
  clearCache_();
  const sh = sheet_();
  const year = thisYear_();
  withLock_(function () {
    const rows = readRows_(sh).filter(function (r) { return r.year === year && r.id === id; });
    rows.reverse().forEach(function (r) { sh.deleteRow(r.row); });
  });
  return true;
}

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------
function result_(year, nowYear, list, rows, isCurrent) {
  list.sort(function (a, b) { return a.sort < b.sort ? -1 : a.sort > b.sort ? 1 : 0; });
  const years = {};
  years[nowYear] = true;
  rows.forEach(function (r) { if (r.year) years[r.year] = true; });
  return {
    year: year,
    currentYear: nowYear,
    isCurrent: isCurrent,
    label: LABEL_NAME,
    sheetUrl: 'https://docs.google.com/spreadsheets/d/' + PropertiesService.getScriptProperties().getProperty('SHEET_ID'),
    years: Object.keys(years).map(Number).sort(function (a, b) { return b - a; }),
    contacts: list,
    history: history_(rows)
  };
}

function history_(rows) {
  const by = {};
  rows.forEach(function (r) {
    if (!r.year) return;
    const h = by[r.year] || (by[r.year] = { year: r.year, onList: 0, sent: 0, received: 0, skipped: 0 });
    if (r.skipped) h.skipped++; else h.onList++;
    if (r.sent) h.sent++;
    if (r.received) h.received++;
  });
  return Object.keys(by).map(function (y) { return by[y]; }).sort(function (a, b) { return b.year - a.year; });
}

/**
 * Make sure this year's sheet has one row per person on the label, refresh
 * names/addresses, and drop rows for people no longer on the label (unless a
 * card was already sent or received). Returns the up-to-date rows.
 */
function syncYearRows_(sh, year, contacts) {
  let rows = readRows_(sh);
  const byId = {};
  contacts.forEach(function (c) { byId[c.id] = c; });
  const seen = {};
  const stale = [];
  rows.forEach(function (r) {
    if (r.year !== year) return;
    const c = byId[r.id];
    if (!c || seen[r.id]) {
      if (!c && (r.sent || r.received)) return; // keep history of cards already sent
      stale.push(r.row);
      return;
    }
    seen[r.id] = true;
    if (r.name !== c.name || r.address !== c.address) {
      sh.getRange(r.row, COL.name, 1, 2).setValues([[c.name, c.address]]);
    }
  });
  stale.sort(function (a, b) { return b - a; }).forEach(function (row) { sh.deleteRow(row); });

  const add = contacts.filter(function (c) { return !seen[c.id]; }).map(function (c) {
    return [year, c.id, c.name, c.address, false, false, false, new Date()];
  });
  if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, HEADERS.length).setValues(add);
  if (stale.length || add.length) rows = readRows_(sh);
  return rows;
}

function readRows_(sh) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, HEADERS.length).getValues().map(function (v, i) {
    return {
      row: i + 2, year: Number(v[0]), id: String(v[1]), name: String(v[2]), address: String(v[3]),
      sent: v[4] === true || v[4] === 'TRUE', received: v[5] === true || v[5] === 'TRUE',
      skipped: v[6] === true || v[6] === 'TRUE'
    };
  });
}

function getContacts_(refresh) {
  const cache = CacheService.getScriptCache();
  if (!refresh) {
    const hit = cache.get(CACHE_KEY);
    if (hit) return JSON.parse(hit);
  }
  const group = People.ContactGroups.get(groupName_(), { maxMembers: 5000 });
  const ids = group.memberResourceNames || [];
  const out = [];
  for (let i = 0; i < ids.length; i += 200) {
    const res = People.People.getBatchGet({ resourceNames: ids.slice(i, i + 200), personFields: PERSON_FIELDS });
    (res.responses || []).forEach(function (r) { if (r.person) out.push(toContact_(r.person)); });
  }
  try { cache.put(CACHE_KEY, JSON.stringify(out), 600); } catch (err) { /* too big to cache; fine */ }
  return out;
}

function toContact_(p) {
  const n = (p.names || [])[0] || {};
  const org = (p.organizations || [])[0] || {};
  const name = n.displayName || org.name || '';
  const addrs = p.addresses || [];
  const a = addrs.find(function (x) { return x.type === 'home'; }) || addrs[0];
  const address = a ? (a.formattedValue ||
    [a.streetAddress, a.city, a.region, a.postalCode, a.country].filter(Boolean).join(', ')) : '';
  return {
    id: p.resourceName,
    name: name,
    first: n.givenName || '',
    last: n.familyName || '',
    addr: a ? addrParts_(a) : null,
    sort: (n.familyName ? n.familyName + ' ' + (n.givenName || '') : sortKeyFromName_(name)).toLowerCase(),
    address: address
  };
}

function addrParts_(a) {
  const parts = {
    street: [a.streetAddress, a.extendedAddress].filter(Boolean).join('\n'),
    city: a.city || '', region: a.region || '', postal: a.postalCode || '', country: a.country || ''
  };
  // Some imported contacts only have the address as one block of text.
  if (!parts.street && !parts.city && !parts.region && !parts.postal && a.formattedValue) parts.street = a.formattedValue;
  return parts;
}

function sortKeyFromName_(name) {
  const parts = String(name || '').trim().split(/\s+/);
  return (parts.length > 1 ? parts[parts.length - 1] + ' ' + parts.slice(0, -1).join(' ') : parts[0] || '').toLowerCase();
}

function findGroup_() {
  const want = LABEL_NAME.trim().toLowerCase();
  let pageToken = null;
  do {
    const opts = { pageSize: 1000, groupFields: 'name,groupType,memberCount' };
    if (pageToken) opts.pageToken = pageToken;
    const res = People.ContactGroups.list(opts);
    const g = (res.contactGroups || []).find(function (x) {
      return x.groupType === 'USER_CONTACT_GROUP' && String(x.name || x.formattedName || '').trim().toLowerCase() === want;
    });
    if (g) return g;
    pageToken = res.nextPageToken;
  } while (pageToken);
  return null;
}

function groupName_() {
  const props = PropertiesService.getScriptProperties();
  const saved = props.getProperty('GROUP');
  if (saved && props.getProperty('GROUP_LABEL') === LABEL_NAME) return saved;
  const g = findGroup_();
  if (!g) throw new Error('Google Contacts label "' + LABEL_NAME + '" not found');
  props.setProperties({ GROUP: g.resourceName, GROUP_LABEL: LABEL_NAME });
  return g.resourceName;
}

function sheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  const sh = id && openSheet_(id);
  if (!sh) throw new Error('Run setup() in the Apps Script editor first');
  return sh;
}

function openSheet_(id) {
  try {
    const ss = SpreadsheetApp.openById(id);
    return ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  } catch (err) {
    return null;
  }
}

function validKey_(key) {
  const real = PropertiesService.getScriptProperties().getProperty('KEY');
  return !!real && key === real;
}

function check_(key) {
  if (!validKey_(key)) throw new Error('This link has expired. Ask for the new one.');
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function clearCache_() { CacheService.getScriptCache().remove(CACHE_KEY); }

function thisYear_() {
  return Number(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy'));
}
