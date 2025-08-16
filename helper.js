function getCashAccountFromControl() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const control = ss.getSheetByName("Control");
  if (!control) throw new Error("Control sheet not found");

  const owner = control.getRange("B3").getValue().trim();
  const account = control.getRange("B4").getValue().trim();

  if (!owner || !account)
    throw new Error("Please select Owner and Account in Control sheet");

  return `${account} ${owner}`;
}

function runImportFromControl() {
  console.log(getCashAccountFromControl());
  const cashAccountName = getCashAccountFromControl();
  console.log("Run Import: ", cashAccountName);
  if (/^T212/i.test(cashAccountName)) {
    convertT212ForPP_GBP_Clean(cashAccountName);
  } else if (/Coinbase/i.test(cashAccountName)) {
    convertCoinbaseForPP_GBP_Clean(cashAccountName);
  } else if (/HL/i.test(cashAccountName)) {
    convertHLForPP_GBP_Clean(cashAccountName);
  } else {
    throw new Error(`Unknown account: ${cashAccountName}`);
  }

  SpreadsheetApp.getUi().alert(
    `Import for completed using cash account "${cashAccountName}".`
  );
}

function writeSheet_(ss, name, rows) {
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clearContents();
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
}
