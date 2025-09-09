

function getColumnIndexByName(sheet, columnName) {
  const headers = sheet.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const i = headers.indexOf(columnName);
  return i === -1 ? -1 : i + 1;
}

function getActiveSheetColumnIndexByName(headerName) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

  for (let i = 0; i < headers.length; i++) {
    if (headers[i] === headerName) {
      return i + 1; // Return 1-based index
    }
  }

  SpreadsheetApp.getUi().alert(`Header "${headerName}" not found in the active sheet.`);
  throw new Error(`Header "${headerName}" not found in the active sheet.`);

}

function capitalizeWordsInSelectedCells() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const range = sheet.getActiveRange();
  const data = range.getValues();
  
  for (let i = 0; i < data.length; i++) {
    for (let j = 0; j < data[i].length; j++) {
      if (data[i][j]) {
        data[i][j] = data[i][j]
          .toString()
          .toLowerCase()
          .replace(/\b\w/g, char => char.toUpperCase());
      }
    }
  }
  
  range.setValues(data);
}

function lowercaseSelectedCells() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const range = sheet.getActiveRange();
  const data = range.getValues();
  
  for (let i = 0; i < data.length; i++) {
    for (let j = 0; j < data[i].length; j++) {
      if (data[i][j]) {
        data[i][j] = data[i][j].toString().toLowerCase();
      }
    }
  }
  
  range.setValues(data);
}
function unmergeAllCells() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const mergedRanges = sheet.getDataRange().getMergedRanges(); // Safe way to get merged areas

  mergedRanges.forEach(range => range.breakApart());

  SpreadsheetApp.getUi().alert("🔓 All merged cells on this sheet have been peacefully separated.");
}

/**
 * Recursively remove all properties with value === null (and drop nulls from arrays).
 * Keeps empty arrays/objects by default; tweak options if you want to drop them.
 */
function pruneNullsDeep(value, { dropEmptyObjects = false, dropEmptyArrays = false } = {}) {
  if (Array.isArray(value)) {
    const arr = value.map(v => pruneNullsDeep(v, { dropEmptyObjects, dropEmptyArrays }))
                     .filter(v => v !== null && v !== undefined);
    return (dropEmptyArrays && arr.length === 0) ? undefined : arr;
  }
  if (value && typeof value === 'object') {
    const out = {};
    for (const [k, v] of Object.entries(value)) {
      const pruned = pruneNullsDeep(v, { dropEmptyObjects, dropEmptyArrays });
      if (pruned !== null && pruned !== undefined) out[k] = pruned;
    }
    if (dropEmptyObjects && Object.keys(out).length === 0) return undefined;
    return out;
  }
  return value === null ? undefined : value;
}

/** Parse JSON string, prune nulls, and return a compact string */
function stringifyWithoutNulls(jsonStr, opts) {
  //const obj = JSON.parse(jsonStr);
  const pruned = pruneNullsDeep(jsonStr, opts);
  return JSON.stringify(pruned);
}

// Example:
// const slim = stringifyWithoutNulls(chunk, { dropEmptyObjects: true, dropEmptyArrays: true });

