function convertT212ForPP_GBP_Clean(cashAccountName) {
  if (!cashAccountName)
    cashAccountName = getCashAccountFromControl().cashAccountName;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rawSheet = ss.getSheetByName("T212_Raw");
  if (!rawSheet) throw new Error('Sheet "T212_Raw" not found');

  const data = rawSheet.getDataRange().getValues();
  const headers = data.shift();

  const col = {};
  headers.forEach((h, i) => (col[String(h).trim()] = i));

  const portRows = [];
  const accRowsDiv = [];
  const accRowsDep = [];

  data.forEach((row) => {
    const action = String(row[col["Action"]] || "").trim();
    if (!action) return;

    const dateObj = new Date(row[col["Time"]]);
    const dateStr = Utilities.formatDate(dateObj, "GMT", "yyyy-MM-dd");
    const timeStr = Utilities.formatDate(dateObj, "GMT", "HH:mm:ss");

    const shares = parseFloat(row[col["No. of shares"]]) || "";
    const priceCurrency = String(
      row[col["Currency (Price / share)"]] || ""
    ).trim();
    const totalGBP =
      parseFloat(String(row[col["Total"]]).replace(/[^0-9\.-]/g, "")) || 0;
    const convFeeGBP =
      parseFloat(
        String(row[col["Currency conversion fee"]]).replace(/[^0-9\.-]/g, "")
      ) || 0;
    const feesGBP =
      parseFloat(String(row[col["Fees"]]).replace(/[^0-9\.-]/g, "")) || 0;
    const pricePerShare = parseFloat(row[col["Price / share"]]) || 0;

    const allFees = (feesGBP || 0) + (convFeeGBP || 0);

    // BUY
    if (/buy/i.test(action) && !/sell/i.test(action)) {
      portRows.push([
        "Buy",
        dateStr,
        timeStr,
        row[col["ISIN"]] || "",
        row[col["Ticker"]] || "",
        shares,
        totalGBP,
        "GBP",
        "1",
        allFees,
        "",
        "",
      ]);
    }
    // SELL
    else if (/sell/i.test(action) && !/buy/i.test(action)) {
      portRows.push([
        "Sell",
        dateStr,
        timeStr,
        row[col["ISIN"]] || "",
        row[col["Ticker"]] || "",
        Math.abs(shares),
        totalGBP,
        "GBP",
        "1",
        allFees,
        "",
        "",
      ]);
    }
    // DIVIDEND
    else if (/Dividend/i.test(action)) {
      // Gross in security currency
      let grossSec = 0;
      if (pricePerShare && shares) {
        grossSec = pricePerShare * shares;
      } else {
        grossSec = totalGBP; // fallback
      }

      // FX simple (GBP value / Gross in sec currency)
      const fxRate = grossSec ? totalGBP / grossSec : 1;

      accRowsDiv.push([
        dateStr,
        "Dividend",
        ,
        row[col["ISIN"]] || "",
        row[col["Ticker"]] || "",
        shares,
        grossSec,
        priceCurrency || "USD",
        fxRate,
        totalGBP,
        "GBP",
      ]);
    }
    // INTEREST ON CASH
    else if (/Interest on cash/i.test(action)) {
      accRowsDiv.push([
        dateStr,
        "Dividend",
        cashAccountName,
        "",
        "CASH",
        "",
        "",
        "GBP",
        1,
        totalGBP,
        "GBP",
      ]);
    }
    // DEPOSIT
    else if (/Deposit/i.test(action)) {
      accRowsDep.push([dateStr, "Deposit", cashAccountName, totalGBP]);
    }
    // WITHDRAWAL
    else if (/Withdrawal/i.test(action)) {
      accRowsDep.push([dateStr, "Removal", cashAccountName, totalGBP]);
    }
  });

  // Portfolio Transactions sheet
  writeSheet_(ss, "T212_PortfolioTransactions", [
    [
      "Transaction Type",
      "Date",
      "Time",
      "ISIN",
      "Ticker Symbol",
      "Shares",
      "Value",
      "Transaction Currency",
      "Exchange Rate",
      "Fees",
      "Taxes",
      "Note",
    ],
    ...portRows,
  ]);

  // Account Transactions - Dividends sheet
  writeSheet_(ss, "T212_AccountTransactions_Dividends", [
    [
      "Date",
      "Type",
      "Cash Account",
      "ISIN",
      "Ticker Symbol",
      "Shares",
      "Gross Amount",
      "Currency Gross Amount",
      "Exchange Rate",
      "Value",
      "Transaction Currency",
    ],
    ...accRowsDiv,
  ]);

  // Account Transactions - Deposits/Withdrawals sheet
  writeSheet_(ss, "T212_AccountTransactions_DepositsWithdrawals", [
    ["Date", "Type", "Cash Account", "Value"],
    ...accRowsDep,
  ]);
}

function convertCoinbaseForPP_GBP_Clean(cashAccountName) {
  if (!cashAccountName)
    cashAccountName = getCashAccountFromControl().cashAccountName;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const raw = ss.getSheetByName("Coinbase_Raw");
  if (!raw) throw new Error('Sheet "Coinbase_Raw" not found');

  const values = raw.getDataRange().getValues();
  const headers = values.shift().map((h) => String(h).trim());

  const col = {};
  headers.forEach((h, i) => (col[h] = i));

  // Output tables
  const port = [
    [
      "Transaction Type",
      "Date",
      "Time",
      "ISIN",
      "Ticker Symbol",
      "Shares",
      "Value",
      "Transaction Currency",
      "Exchange Rate",
      "Fees",
      "Taxes",
      "Note",
    ],
  ];
  const acc = [["Date", "Type", "Cash Account", "Value"]];

  // helpers
  const num = (v) => {
    if (v === null || v === undefined || v === "") return 0;
    return Number(String(v).replace(/[^0-9.\-]/g, "")) || 0;
  };
  const s = (v) => String(v ?? "").trim();

  values.forEach((r) => {
    const t = s(r[col["Transaction Type"]]);
    if (!t || /Convert/i.test(t)) return; // ignore conversions

    // Timestamp like "2025-08-06 17:46:49 UTC"
    const ts = s(r[col["Timestamp"]]).replace(" UTC", "");
    const d = new Date(ts);
    const dateStr = Utilities.formatDate(d, "GMT", "yyyy-MM-dd");
    const timeStr = Utilities.formatDate(d, "GMT", "HH:mm:ss");

    const asset = s(r[col["Asset"]]) || "";
    const qty = num(r[col["Quantity Transacted"]]);
    const subtotal = num(r[col["Subtotal"]]); // before fees
    const total = num(r[col["Total (inclusive of fees and/or spread)"]]); // after fees
    const fees = Math.abs(subtotal - total); // positive fee/spread amount

    // Buys (including Receive & Staking Income)
    if (/Buy|Receive|Staking Income/i.test(t)) {
      port.push([
        "Buy",
        dateStr,
        timeStr,
        "",
        asset,
        qty,
        subtotal,
        "GBP",
        "",
        fees || "",
        "",
        "",
      ]);
      return;
    }

    // Sells (including Send)
    if (/Sell|Send/i.test(t)) {
      port.push([
        "Sell",
        dateStr,
        timeStr,
        "",
        asset,
        Math.abs(qty),
        subtotal,
        "GBP",
        "",
        fees || "",
        "",
        "",
      ]);
      return;
    }

    // Fiat deposits / withdrawals
    if (/Deposit/i.test(t)) {
      acc.push([dateStr, "Deposit", cashAccountName, total]);
      return;
    }
    if (/Withdrawal/i.test(t)) {
      acc.push([dateStr, "Removal", cashAccountName, total]);
      return;
    }
  });

  // Write result sheets
  writeSheet_(ss, "Coinbase_PortfolioTransactions", port);
  writeSheet_(ss, "Coinbase_AccountTransactions", acc);

  SpreadsheetApp.getUi().alert(
    "Coinbase → PP (GBP) done.\n" +
      `• Coinbase_PortfolioTransactions: ${port.length - 1} rows\n` +
      `• Coinbase_AccountTransactions: ${acc.length - 1} rows`
  );
}

function convertHLForPP_GBP_Clean(cashAccountName) {
  // If no parameter passed, get from control sheet
  if (!cashAccountName) cashAccountName = getCashAccountFromControl();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const raw = ss.getSheetByName("HL_Raw");
  if (!raw) throw new Error('Sheet "HL_Raw" not found');

  const data = raw.getDataRange().getValues();
  const headers = data.shift().map((h) => String(h).trim());
  const col = {};
  headers.forEach((h, i) => (col[h] = i));

  const accRows = [
    [
      "Date",
      "Type",
      "Cash Account",
      "ISIN",
      "Ticker Symbol",
      "Shares",
      "Currency Gross Amount",
      "Gross Currency",
      "Exchange Rate",
      "Value",
      "Transaction Currency",
    ],
  ];

  const num = (v) => Number(String(v).replace(/[^0-9.\-]/g, "")) || 0;
  const s = (v) => String(v || "").trim();

  data.forEach((r) => {
    const ref = s(r[col["Reference"]]);
    if (/^Product/i.test(ref) || /Maturity payment/i.test(ref)) return;

    const dateStr = Utilities.formatDate(
      new Date(r[col["Date"]]),
      "GMT",
      "yyyy-MM-dd"
    );
    const amount = num(r[col["Amount (£)"]]);

    if (/Interest payment/i.test(ref)) {
      accRows.push([
        dateStr,
        "Dividend",
        cashAccountName,
        "",
        "CASH",
        "",
        amount,
        "GBP",
        1,
        amount,
        "GBP",
      ]);
      return;
    }
    if (/Top-up/i.test(ref)) {
      accRows.push([
        dateStr,
        "Deposit",
        cashAccountName,
        "",
        "",
        "",
        "",
        "",
        "",
        amount,
        "GBP",
      ]);
      return;
    }
    if (/Withdrawal/i.test(ref)) {
      accRows.push([
        dateStr,
        "Removal",
        cashAccountName,
        "",
        "",
        "",
        "",
        "",
        "",
        Math.abs(amount),
        "GBP",
      ]);
      return;
    }
  });

  writeSheet_(ss, "HL_AccountTransactions", accRows);
}
