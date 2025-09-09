
/***** ENTRY *****/
function FetchPDLData() {
  /***** CONFIG *****/

  // Contact columns (1-based indexes)
  const PDLCOLS = {
    first: getActiveSheetColumnIndexByName('first-name'),
    last: getActiveSheetColumnIndexByName('last-name'),
    email: getActiveSheetColumnIndexByName('email'),
    title: getActiveSheetColumnIndexByName('title'),
    company: getActiveSheetColumnIndexByName('business-name'),
    phone: getActiveSheetColumnIndexByName('mobile'),
    phone2: getActiveSheetColumnIndexByName('direct'),
    profile: getActiveSheetColumnIndexByName('linkedin')
  };
  const COL_PDL_JSON = getActiveSheetColumnIndexByName('pdl-data');


  const SLEEP_MS = 500;      // throttle a bit
  const sh = SpreadsheetApp.getActiveSheet();

  // Support multi-select ranges; fallback to whole sheet (rows 2..last)
  const rangeList = sh.getActiveRangeList();
  const ranges = rangeList ? rangeList.getRanges() : [];
  const rowsToProcess = new Set();

  if (ranges.length) {
    ranges.forEach(r => {
      const start = Math.max(2, r.getRow());
      const end = Math.max(start, r.getLastRow());
      for (let row = start; row <= end; row++) rowsToProcess.add(row);
    });
  } else {
    const last = sh.getLastRow();
    for (let row = 2; row <= last; row++) rowsToProcess.add(row);
  }

  const rows = Array.from(rowsToProcess).sort((a, b) => a - b);
  if (!rows.length) return;

  rows.forEach(row => {
    const email = get(sh, row, PDLCOLS.email);
    const first = get(sh, row, PDLCOLS.first);
    const last = get(sh, row, PDLCOLS.last);
    const title = get(sh, row, PDLCOLS.title);
    const company = get(sh, row, PDLCOLS.company);
    const phone = get(sh, row, PDLCOLS.phone);
    const phone2 = get(sh, row, PDLCOLS.phone2);
    const profile = get(sh, row, PDLCOLS.profile);

    // Skip rows with no identifiers
    if (!(email && first && last)) {
      sh.getRange(row, COL_PDL_JSON).setValue('[405]');
      return;
    }

    try {
      var data = '';
      const existingPDLJSON = sh.getRange(row, COL_PDL_JSON).getValue().toString();

      if (existingPDLJSON.startsWith("[40")) {
        //Skip if failed to find PDL data
      } else {
        if (!existingPDLJSON.startsWith('{"status":200,')) {
          data = pdlEnrich({ email, first, last, title, company, phone, phone2, profile });
          if (data) {            
            const slimData = stringifyWithoutNulls(data, { dropEmptyObjects: true, dropEmptyArrays: true });
            sh.getRange(row, COL_PDL_JSON).setValue(slimData ? slimData : '');
          } else {
            sh.getRange(row, COL_PDL_JSON).setValue('[404]');
          }
          Utilities.sleep(SLEEP_MS);
        } else {
          data = sh.getRange(row, COL_PDL_JSON).getValue().toString();
        }

      }

    } catch (e) {
      sh.getRange(row, COL_PDL_JSON).setValue(`ERROR: ${String(e).slice(0, 500)}`);
    }
  });
}

/***** PDL CALL *****/
function pdlEnrich({ email, first, last, title, company, phone, phone2, profile }) {
  const PDL_API_KEY = PropertiesService.getScriptProperties().getProperty("PDL_API_KEY");
  if (!PDL_API_KEY) throw new Error('Set PDL_API_KEY');
  const base = 'https://api.peopledatalabs.com/v5/person/enrich';

  const params = {};
  if (email) params.email = email;
  if (phone) {
    params.phone = phone;
  } else if (phone2) {
    params.phone = phone2;
  }

  //if (phone)   params.phone = phone;
  if (first) params.first_name = first;
  if (last) params.last_name = last;
  if (title) params.job_title = title;
  if (company) params.company = company;
  if (profile) params.profile;

  params.location = 'USA';
  params.min_likelihood = '5';
  params.titlecase = 'true';
  params.pretty = true;

  const query = Object.keys(params)
    .map(k => `${encodeURIComponent(k)}=${encodeURIComponent(params[k])}`)
    .join('&');

  const resp = UrlFetchApp.fetch(`${base}?${query}`, {
    method: 'get',
    headers: { 'X-Api-Key': PDL_API_KEY },
    muteHttpExceptions: true
  });

  const code = resp.getResponseCode();
  if (code === 200) return JSON.parse(resp.getContentText());
  if (code === 404) return null; // no match
  throw new Error(`PDL ${code}: ${resp.getContentText()}`);
}

/***** UTILS *****/
function get(sh, r, c) { return c ? sh.getRange(r, c).getValue() : ''; }
