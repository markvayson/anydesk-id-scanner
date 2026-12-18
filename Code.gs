const SHEET_NAME = 'Sheet1';
const FACILITY_HEADER = 'Facility';
const ID_HEADER = 'Column 3'; // AnyDesk ID column in your sheet
const LAST_CHECKED_HEADER = 'LastChecked';

function doGet(e) {
  const p = (e && e.parameter) || {};
  const action = p.action || '';
  try {
    if (action === 'facilities') {
      return json_({ ok: true, facilities: getFacilities() });
    }
    if (action === 'similar') {
      const facility = String(p.facility || '').trim();
      return json_({ ok: true, facility: facility, ...findSimilarFacilities(facility) });
    }
    if (action === 'save') {
      const facility = String(p.facility || '').trim();
      const targetFacility = String(p.targetFacility || '').trim();
      const anydeskId = String(p.anydeskId || '').replace(/\D/g, '').trim();
      const mode = String(p.mode || 'update').trim().toLowerCase();
      const result = saveAnyDeskId({ facility, targetFacility, anydeskId, mode });
      return json_({ ok: true, ...result });
    }
    // Default: serve the original scanner page (fallback)
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('AnyDesk ID Scanner')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function doPost(e) {
  try {
    const body = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    let data = {};
    try { data = JSON.parse(body); } catch (err) { data = (e && e.parameter) || {}; }
    const facility = String(data.facility || '').trim();
    const targetFacility = String(data.targetFacility || facility).trim();
    const anydeskId = String(data.anydeskId || '').replace(/\D/g, '').trim();
    const mode = String(data.mode || 'update').trim().toLowerCase();
    const result = saveAnyDeskId({ facility, targetFacility, anydeskId, mode });
    return json_({ ok: true, ...result });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function getFacilities() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  const facCol = data[0].indexOf(FACILITY_HEADER);
  return data.slice(1).map(function(r) { return String(r[facCol]).trim(); }).filter(Boolean);
}

function normalizeName_(s) {
  return String(s || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
}

function isSimilar_(a, b) {
  const na = normalizeName_(a);
  const nb = normalizeName_(b);
  if (!na || !nb) return false;
  if (na === nb) return true;
  if (na.includes(nb) || nb.includes(na)) return true;
  const ta = na.split(' ').filter(Boolean);
  const tb = nb.split(' ').filter(Boolean);
  if (!ta.length || !tb.length) return false;
  const setB = {};
  tb.forEach(function(t){ setB[t]=true; });
  let common = 0;
  ta.forEach(function(t){ if (setB[t]) common++; });
  return common >= Math.min(2, ta.length, tb.length) && (common / Math.max(ta.length, tb.length)) >= 0.5;
}

function findSimilarFacilities(facility) {
  const names = getFacilities();
  const exact = names.find(function(n){ return normalizeName_(n) === normalizeName_(facility); }) || '';
  const similar = names.filter(function(n){ return normalizeName_(n) !== normalizeName_(facility) && isSimilar_(facility, n); });
  return { exact: exact, similar: similar.slice(0, 8) };
}

function saveAnyDeskId(input) {
  const facility = String(input.facility || '').trim();
  const targetFacility = String(input.targetFacility || facility).trim();
  const cleanId = String(input.anydeskId || '').replace(/\D/g, '').trim();
  const mode = String(input.mode || 'update').trim().toLowerCase();

  if (!facility) throw new Error('Facility is required.');
  if (!cleanId) throw new Error('AnyDesk ID is empty.');

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const facCol = headers.indexOf(FACILITY_HEADER) + 1;
  const idCol = headers.indexOf(ID_HEADER) + 1;
  const lastCol = headers.indexOf(LAST_CHECKED_HEADER) + 1;
  const rowIdCol = headers.indexOf('ID') + 1;

  if (mode === 'create') {
    return createFacilityRow_(sheet, headers, { facility, cleanId, facCol, idCol, lastCol, rowIdCol });
  }

  // update existing (by targetFacility or facility)
  const nameToFind = normalizeName_(targetFacility || facility);
  for (let i = 1; i < data.length; i++) {
    if (normalizeName_(data[i][facCol - 1]) === nameToFind) {
      sheet.getRange(i + 1, idCol).setValue(cleanId);
      if (lastCol > 0) sheet.getRange(i + 1, lastCol).setValue(new Date());
      return { message: 'Updated: ' + data[i][facCol - 1] + ' -> ' + cleanId, facility: String(data[i][facCol - 1]), anydeskId: cleanId, mode: 'update' };
    }
  }

  // If not found, tell client (it should decide create/overwrite)
  const similar = findSimilarFacilities(facility);
  if (similar.similar.length || (similar.exact && normalizeName_(similar.exact) !== nameToFind)) {
    const err = new Error('Facility not found. Similar facilities exist.');
    err.similar = similar.similar;
    err.exact = similar.exact;
    throw err;
  }
  // No match at all -> create
  return createFacilityRow_(sheet, headers, { facility, cleanId, facCol, idCol, lastCol, rowIdCol });
}

function createFacilityRow_(sheet, headers, opts) {
  const data = sheet.getDataRange().getValues();
  // avoid duplicate exact name
  for (let i = 1; i < data.length; i++) {
    if (normalizeName_(data[i][opts.facCol - 1]) === normalizeName_(opts.facility)) {
      sheet.getRange(i + 1, opts.idCol).setValue(opts.cleanId);
      if (opts.lastCol > 0) sheet.getRange(i + 1, opts.lastCol).setValue(new Date());
      return { message: 'Updated existing: ' + data[i][opts.facCol - 1] + ' -> ' + opts.cleanId, facility: String(data[i][opts.facCol - 1]), anydeskId: opts.cleanId, mode: 'update' };
    }
  }
  const newRow = headers.map(function(h) { return ''; });
  if (opts.rowIdCol > 0) {
    let maxId = 0;
    for (let i = 1; i < data.length; i++) {
      const n = Number(data[i][opts.rowIdCol - 1]);
      if (!isNaN(n) && n > maxId) maxId = n;
    }
    newRow[opts.rowIdCol - 1] = maxId + 1;
  }
  if (opts.facCol > 0) newRow[opts.facCol - 1] = opts.facility;
  if (opts.idCol > 0) newRow[opts.idCol - 1] = opts.cleanId;
  if (opts.lastCol > 0) newRow[opts.lastCol - 1] = new Date();
  const statusCol = headers.indexOf('Status') + 1;
  if (statusCol > 0) newRow[statusCol - 1] = '';
  sheet.appendRow(newRow);
  return { message: 'Created: ' + opts.facility + ' -> ' + opts.cleanId, facility: opts.facility, anydeskId: opts.cleanId, mode: 'create' };
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
