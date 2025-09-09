function onEdit(e) {
  const sheet = e.source.getActiveSheet();
  if (sheet.name !== "PROPERTY_LOOKUP") return
  
  // Check A1 and B1 values
  var lastmodifiedcolumn = getColumnIndexByName(sheet,"last-modified");
  // Check header
  const headerB1 = sheet.getRange(1, lastmodifiedcolumn).getValue();
  if (headerB1 !== "last-modified") return; 

  // Don't update if row = 1
  const editedRow = e.range.getRow();
  if (editedRow === 1) return; // Never update the first row
  
  // Don't update is col 1 or 2
  const editedCol = e.range.getColumn();
  if (editedCol === 1 || editedCol === 2) return;
  
  // Update last modified
  const dateCell = sheet.getRange(editedRow, lastmodifiedcolumn);
   // Always update the date column on edit
  dateCell.setValue(new Date());
}
function B64(text) {
  if (text == null) return "";
  return Utilities.base64Encode(Utilities.newBlob(String(text)).getBytes());
}

function LINKURL(a1) {
  const sh = SpreadsheetApp.getActiveSheet();
  const r = sh.getRange(a1);
  const vals = r.getRichTextValues();
  const out = vals.map(row =>
    row.map(rt => (rt && rt.getLinkUrl()) || "")
  );
  return out.length === 1 && out[0].length === 1 ? out[0][0] : out;
}

/**
 * CREXI_LISTING_TYPE(url_or_range)
 * Returns "LEASE" if URL contains crexi.com/lease/, "SALE" if it contains crexi.com/properties/.
 * Works on a single cell or a range.
 *
 * @param {string|Range} input
 * @return {string|Array}
 * @customfunction
 */
function CREXI_LISTING_TYPE(input) {
  const PATTERNS = [
    { re: /crexi\.com\/lease\//i, out: 'LEASE' },
    { re: /crexi\.com\/properties\//i, out: 'SALE' }
  ];

  const classify = v => {
    if (v == null) return '';
    const s = String(v);
    for (const { re, out } of PATTERNS) {
      if (re.test(s)) return out;
    }
    return ''; // or "UNKNOWN"
  };

  // Handle ranges (2D arrays) or single cell
  if (Array.isArray(input)) {
    return input.map(row => row.map(classify));
  }
  return classify(input);
}
