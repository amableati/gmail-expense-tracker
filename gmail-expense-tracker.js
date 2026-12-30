const ALLOWED_CATEGORIES = "Travel, Shopping, Entertainment, Utility, Groceries, Investment, Food, Self Transfer, Health, Misc";

// SCHEDULER
function runAutomatedExpenseWorkflow() {
  // 1. Fetch and process emails
  fetchAllEmailsRaw();

  // 2. Clean duplicates automatically (ensure UI-safe before enabling)
  // clearSheetDuplicates();

  // 3. Ensure everything is sorted
  sortExpensesByDate();

  console.log("Automated workflow completed successfully.");
}

function getUiSafe() {
  try {
    return SpreadsheetApp.getUi();
  } catch (e) {
    return null; // Return null if running in background
  }
}

function getLastExtractedDateObj() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Expenses");
  if (!sheet) {
    throw new Error("Sheet named 'Expenses' not found.");
  }

  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) {
    return new Date("2026/04/01 00:00:00");
  }

  let maxDate = new Date(0);
  for (let r = 1; r < data.length; r++) {
    const cellDate = new Date(data[r][0]);
    if (!isNaN(cellDate.getTime()) && cellDate > maxDate) {
      maxDate = cellDate;
    }
  }
  return maxDate;
}

function fetchAllMatchingThreads(query) {
  const batchSize = 500; // GmailApp.search max is 500
  let start = 0;
  let allThreads = [];

  while (true) {
    const batch = GmailApp.search(query, start, batchSize);
    if (!batch || batch.length === 0) break;

    allThreads = allThreads.concat(batch);
    if (batch.length < batchSize) break;

    start += batchSize;
  }

  return allThreads;
}

function fetchAllEmailsRaw() {
  const ui = getUiSafe();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Expenses");
  if (!sheet) {
    ui && ui.alert("Error: 'Expenses' sheet not found.");
    return;
  }

  // 1. Check the latest logged date first
  const lastDateObj = getLastExtractedDateObj();
  const startDateStr = Utilities.formatDate(lastDateObj, Session.getScriptTimeZone(), "yyyy/MM/dd");

  const tomorrow = new Date();
  tomorrow.setDate(tomorrow.getDate() + 1);
  const endDateStr = Utilities.formatDate(tomorrow, Session.getScriptTimeZone(), "yyyy/MM/dd");

  // 2. Search from that date onward (excludes reminders, due notices, declined, and failed transactions)
  const gmailSearchQuery = `("debited" OR "credited" OR "Transaction alert" OR "SIP Auto Payment" OR "Buy order placed" OR "SmartPay" OR "Amazon Pay" OR "ATM withdrawal" OR "Prepaid Card" OR "UMRN") -("reminder" OR "upcoming sip" OR "bill payment is due" OR "due tomorrow" OR "declined" OR "failed" OR "unsuccessful") after:${startDateStr.replace(/\//g, '-')} before:${endDateStr.replace(/\//g, '-')}`;
  const threads = fetchAllMatchingThreads(gmailSearchQuery);

  if (!threads || threads.length === 0) {
    formatExpensesDateColumn(sheet);
    ui && ui.alert("No new transactions found.");
    return;
  }

  // 3. Reverse so we process oldest-to-newest (chronological after last date)
  const chronologicalThreads = threads.slice().reverse();

  let rowsAddedCount = 0;
  for (const thread of chronologicalThreads) {
    const messages = thread.getMessages().slice().reverse();
    for (const msg of messages) {
      // Skip messages on or before the last logged timestamp
      if (msg.getDate().getTime() <= lastDateObj.getTime()) {
        continue;
      }

      const data = parseEmailMessage(msg);
      if (data && data.amount !== "0.00") {
        if (processAndLogExpense(sheet, msg, data)) rowsAddedCount++;
      }
    }
  }

  sortExpensesByDate();
  const msgText = "Done! Fetched " + rowsAddedCount + " records.";
  ui ? ui.alert(msgText) : console.log(msgText);
}

function parseEmailMessage(msg) {
  let fullBody = getReadableText(msg.getPlainBody() || msg.getBody() || "");
  let lowerBody = fullBody.toLowerCase();
  let subject = msg.getSubject() || "";
  let lowerSub = subject.toLowerCase();

  const sender = (msg.getFrom && msg.getFrom()) || "";
  if (shouldIgnoreEmail(subject, fullBody, sender)) {
    return null;
  }

  const config = getConfigData();

  let result = {
    amount: "0.00",
    merchant: "Unknown",
    txnDate: "",
    paymentMode: "Bank Account",
    columnType: "Expense",
    sourceBank: "Unknown Bank"
  };

  let parsedSuccessfully = false;

  // HDFC Debit Card - ATM Withdrawal
  if (lowerBody.includes("atm withdrawal")) {
    let amtM = fullBody.match(/ATM\s+withdrawal\s+for\s+Rs\.?\s*([\d,]+(?:\.\d{1,2})?)/i);
    let merM = fullBody.match(/\bin\s+(.+?)\s+at\s+(.+?)\s+on\s+/i);
    let datM = fullBody.match(/\bon\s+(\d{2}-\d{2}-\d{4})\s+(\d{2}:\d{2}:\d{2})/i);

    result.amount = amtM ? amtM[1] : "0.00";
    result.merchant = merM ? merM[2].trim() : "ATM Withdrawal";
    result.txnDate = datM ? datM[1] + " " + datM[2] : "";
    result.paymentMode = "ATM";
    result.columnType = "Expense";
    result.sourceBank = "HDFC Bank";
    parsedSuccessfully = true;
  }
  // SmartPay bill payments
  else if (lowerBody.includes("smartpay") || lowerSub.includes("smartpay") || /biller\s*name\s*:/i.test(fullBody)) {
    let amtM =
      fullBody.match(/Bill\s*Amount\s*\(Rs\.?\)\s*:?\s*([\d,]+(?:\.\d{1,2})?)/i) ||
      fullBody.match(/\bbill\s+of\s+(?:Rs\.?|INR|₹)?\s*([\d,]+(?:\.\d{1,2})?)/i) ||
      fullBody.match(/(?:Rs\.?|INR|₹)\s*([\d,]+(?:\.\d{1,2})?)/i);

    let merM =
      fullBody.match(/Biller\s*Name\s*:\s*(.+?)(?=\s+(?:Bill\s*Amount|Payment\s*Date|Unique|Customer|Transaction|Status|Mode|Account|Card)\b|\s*$)/i);

    let datM =
      fullBody.match(/Payment\s*Date\s*:\s*(\d{1,2}-[A-Za-z]{3}-\d{2,4}(?:\s+\d{2}:\d{2}:\d{2})?)/i) ||
      fullBody.match(/Payment\s*Date\s*:\s*(\d{1,2}[\/-]\d{1,2}[\/-]\d{2,4}(?:\s+\d{2}:\d{2}:\d{2})?)/i) ||
      fullBody.match(/Payment\s*Date\s*:\s*(\d{1,2}\s+[A-Za-z]+\s*,?\s*\d{4})/i);

    const alias = resolveAccountAlias("HDFC_CC_MAIN", config);
    result.amount = amtM ? amtM[1] : "0.00";
    result.merchant = merM ? merM[1].trim() : "SmartPay Bill";
    result.txnDate = datM ? datM[1].trim() : "";
    result.paymentMode = "Credit Card";
    result.columnType = "Expense";
    result.sourceBank = formatSourceBank("HDFC Bank", alias, config);
    parsedSuccessfully = true;
  }
  // ICICI Credit Card
  else if (lowerBody.includes("icici bank credit card") && lowerBody.includes("has been used for a transaction")) {
    let amtM = fullBody.match(/transaction\s+of\s+(?:INR|Rs\.?|₹)\s*([\d,]+(?:\.\d{1,2})?)/i);
    let datM = fullBody.match(/\bon\s+([A-Za-z]{3}\s+\d{1,2},\s*\d{4})\s+at\s+(\d{2}:\d{2}:\d{2})/i);
    let infoM = fullBody.match(/\bInfo\s*:\s*(.+?)(?=\.\s*(?:The|Available|Please|Note)\b|\.$|$)/i);
    let cardM = fullBody.match(/Credit\s+Card\s+([X\d]{3,6})/i);
    const alias = cardM ? resolveAccountAlias(cardM[1], config) : "";

    result.amount = amtM ? amtM[1] : "0.00";
    result.merchant = infoM ? infoM[1].trim() : "ICICI Credit Card Txn";
    result.txnDate = datM ? datM[1] + " " + datM[2] : "";
    result.paymentMode = "Credit Card";
    result.columnType = "Expense";
    result.sourceBank = formatSourceBank("ICICI Bank", alias, config);
    parsedSuccessfully = true;
  }
  // ICICI Prepaid Card
  else if (lowerBody.includes("icici bank") && lowerBody.includes("prepaid card") && lowerBody.includes("has been done")) {
    let amtM = fullBody.match(/transaction\s+of\s+(?:INR|Rs\.?|₹)\s*([\d,]+(?:\.\d{1,2})?)/i);
    let merM =
      fullBody.match(/\bat\s+(.+?)\s+on\s+\d{1,2}-[A-Za-z]{3}-\d{2,4}/i) ||
      fullBody.match(/\bat\s+(.+?)\s+on\s+\d{1,2}[\/-]\d{1,2}[\/-]\d{2,4}/i);
    let datM =
      fullBody.match(/\bon\s+(\d{1,2}-[A-Za-z]{3}-\d{2,4}(?:\s+\d{2}:\d{2}:\d{2})?)/i) ||
      fullBody.match(/\bon\s+(\d{1,2}[\/-]\d{1,2}[\/-]\d{2,4}(?:\s+\d{2}:\d{2}:\d{2})?)/i);
    let cardM = fullBody.match(/Prepaid\s+Card\s+([X\d]{3,6})/i);
    const alias =
      (cardM && resolveAccountAlias(cardM[1], config)) ||
      resolveAccountAlias("ICICI_PREPAID", config);

    result.amount = amtM ? amtM[1] : "0.00";
    result.merchant = merM ? merM[1].trim() : "ICICI Prepaid Card Txn";
    result.txnDate = datM ? datM[1].trim() : "";
    result.paymentMode = "Prepaid Card";
    result.columnType = "Expense";
    result.sourceBank = formatSourceBank("ICICI Bank", alias, config);
    parsedSuccessfully = true;
  }
  // HDFC NACH / UMRN auto-debits
  else if (lowerBody.includes("has been debited") && (lowerBody.includes("umrn") || lowerBody.includes("nach") || lowerBody.includes("indian clearing"))) {
    let amtM =
      fullBody.match(/^(?:Rs\.?|INR|₹)\s*([\d,]+(?:\.\d{1,2})?)\s+has\s+been\s+debited/i) ||
      fullBody.match(/has\s+been\s+debited[^0-9₹]*(?:Rs\.?|INR|₹)\s*([\d,]+(?:\.\d{1,2})?)/i);
    let merM =
      fullBody.match(/\btowards\s+([^\/\s]+(?:\s+[^\/\s]+)*?)(?=\/|\s+with\s+UMRN|\s+\(UMRN|\s+on\s+|$)/i) ||
      fullBody.match(/\bfor\s+([^\/\s]+(?:\s+[^\/\s]+)*?)(?=\/|\s+with\s+UMRN|\s+\(UMRN|\s+on\s+|$)/i);
    let datM =
      fullBody.match(/\bon\s+(\d{1,2}-[A-Za-z]{3}-\d{2,4}(?:\s+\d{2}:\d{2}:\d{2})?)/i) ||
      fullBody.match(/\bon\s+(\d{1,2}[\/-]\d{1,2}[\/-]\d{2,4})/i);
    let acctM = fullBody.match(/Account\s+(?:Number|ending)\s+([Xx\*]*\d{3,6})/i);
    const alias = acctM ? resolveAccountAlias(acctM[1], config) : "";

    result.amount = amtM ? amtM[1] : "0.00";
    result.merchant = merM ? merM[1].trim() : (lowerBody.includes("indian clearing") ? "INDIAN CLEARING CORP" : "NACH Auto Debit");
    result.txnDate = datM ? datM[1].trim() : "";
    result.paymentMode = "Auto-Debit";
    result.columnType = "Expense";
    result.sourceBank = formatSourceBank("HDFC Bank", alias, config);
    parsedSuccessfully = true;
  }
  // Kotak UPI debits
  else if (
    (lowerBody.includes("kotak bank account") && lowerBody.includes("successfully debited")) ||
    (sender.toLowerCase().includes("kotak.bank.in") && /debit/i.test(subject + " " + fullBody))
  ) {
    let amtM =
      fullBody.match(/(?:Rs\.?|INR|₹)\s*([\d,]+(?:\.\d{1,2})?)\s+has\s+been\s+successfully\s+debited/i) ||
      fullBody.match(/successfully\s+debited[^0-9₹]*(?:Rs\.?|INR|₹)\s*([\d,]+(?:\.\d{1,2})?)/i) ||
      fullBody.match(/(?:Rs\.?|INR|₹)\s*([\d,]+(?:\.\d{1,2})?)/i);
    let merM =
      fullBody.match(/\bto\s+(.+?)\s+under\s+UPI\s+Reference/i) ||
      fullBody.match(/\bto\s+(.+?)\s+under\s+UPI/i);
    let datM = fullBody.match(/\bon\s+(\d{1,2}-\d{1,2}-\d{2,4}(?:\s+\d{2}:\d{2}:\d{2})?)/i);
    let acctM = fullBody.match(/Account\s+(?:Number|ending)\s+([Xx\*]*\d{3,6})/i);

    let rawDate = datM ? datM[1].trim() : "";
    rawDate = rawDate.replace(/^(\d{1,2}-\d{1,2}-)(\d{2})(\b|$)/, (_, prefix, yy, tail) => `${prefix}20${yy}${tail}`);

    const alias =
      (acctM && resolveAccountAlias(acctM[1], config)) ||
      resolveAccountAlias("KOTAK_SAVINGS", config);

    result.amount = amtM ? amtM[1] : "0.00";
    result.merchant = merM ? merM[1].trim() : "Kotak UPI Debit";
    result.txnDate = rawDate;
    result.paymentMode = "UPI";
    result.columnType = "Expense";
    result.sourceBank = formatSourceBank("Kotak Bank", alias, config);
    parsedSuccessfully = true;
  }
  else if (fullBody.includes("towards VPA")) {
    let amtM = fullBody.match(/Rs\.\s*([\d,]+\.\d{2})/i);
    let datM = fullBody.match(/on\s+(\d{2}-\d{2}-\d{2,4})/);
    let bracketM = fullBody.match(/towards VPA\s+[^\s]+\s+\((.*?)\)/i);
    let rawVpaM = fullBody.match(/towards VPA\s+([^\s]+)/i);
    result.amount = amtM ? amtM[1] : "0.00";
    result.merchant = bracketM ? bracketM[1].trim() : (rawVpaM ? rawVpaM[1].trim() : "UPI Payment");
    result.txnDate = datM ? datM[1] : "";
    result.paymentMode = "UPI";
    parsedSuccessfully = true;
  }
  else if (fullBody.includes("ICICI Bank Account") && fullBody.includes("credited")) {
    let amtM = fullBody.match(/credited with INR\s*([\d,]+)/i);
    let datM = fullBody.match(/on\s+(\d{2}-[A-Za-z]{3}-\d{2,4})/i);
    result.amount = amtM ? amtM[1] : "0.00";
    result.txnDate = datM ? datM[1] : "";
    result.merchant = "ICICI Interest Payment";
    result.paymentMode = "Bank Credit";
    result.columnType = "Income";
    parsedSuccessfully = true;
  }
  else if (fullBody.includes("successfully debited") && fullBody.includes("towards")) {
    let amtM = fullBody.match(/Rs\.\s*([\d,]+)/i);
    let merM = fullBody.match(/towards\s+(.*?)\./i);
    let datM = fullBody.match(/on\s+(\d{4}\/\d{2}\/\d{2})/);
    result.amount = amtM ? amtM[1] : "0.00";
    result.merchant = merM ? merM[1].replace(/[*]/g, "").trim() : "Kotak Debit";
    result.txnDate = datM ? datM[1] : "";
    result.paymentMode = "Bank Account";
    parsedSuccessfully = true;
  }
  else if (fullBody.includes("credited to your Kotak Bank")) {
    let amtM = fullBody.match(/Rs\.\s*([\d,]+)/i);
    let datM = fullBody.match(/on\s+(\d{2}-[A-Za-z]{3}-\d{2,4})/i);
    let merM = fullBody.match(/transaction from\s+(.*?)\./i);
    result.amount = amtM ? amtM[1] : "0.00";
    result.merchant = merM ? merM[1].trim() : "NEFT Credit";
    result.txnDate = datM ? datM[1] : "";
    result.paymentMode = "NEFT Inward";
    result.columnType = "Income";
    parsedSuccessfully = true;
  }
  else if (fullBody.includes("State Bank of India") && fullBody.includes("Amount:")) {
    let amtM = fullBody.match(/Amount:\s*INR\s*([\d,]+\.\d{2})/i);
    let datM = fullBody.match(/Date:\s*([\d\/]+)/i);
    let merM = fullBody.match(/Sent by:\s*(.*?)\s*Sender/i);
    result.amount = amtM ? amtM[1] : "0.00";
    result.merchant = merM ? merM[1].trim() : "SBI Credit";
    result.txnDate = datM ? datM[1] : "";
    result.paymentMode = "NEFT Inward";
    result.columnType = "Income";
    parsedSuccessfully = true;
  }
  else if (lowerSub.includes("sip auto payment") || lowerSub.includes("buy order placed") || lowerSub.includes("sip")) {
    let amtM =
      subject.match(/(?:₹|Rs\.?|INR)\s*([\d,]+(?:\.\d{1,2})?)/i) ||
      fullBody.match(/(?:₹|Rs\.?|INR)\s*([\d,]+(?:\.\d{1,2})?)/i);
    let merM =
      fullBody.match(/\bin\s+(.+?)\s+has\s+been/i) ||
      fullBody.match(/order\s+of.*?\s+in\s+(.+?)\s+has/i) ||
      fullBody.match(/\bfor\s+(.+?)(?=\s+(?:on|of\s+Rs|of\s+INR|of\s+₹|has\s+been|is\s+processed|completed)\b|\s*$)/i);
    result.amount = amtM ? amtM[1] : "0.00";
    result.merchant = merM ? merM[1].trim() : "Mutual Fund SIP";
    result.paymentMode = "Auto-Debit";
    parsedSuccessfully = true;
  }
  else if (lowerBody.includes("hdfc bank credit card") && lowerBody.includes("debited")) {
    const cleanCardBody = fullBody
      .replace(/[*•|·]/g, " ")
      .replace(/\s+/g, " ")
      .trim();

    let amtM = cleanCardBody.match(/(?:Rs\.?|INR|₹)\s*([\d,]+(?:\.\d{1,2})?)/i);
    let merM = cleanCardBody.match(
      /\btowards\s+(?:M\s*\/\s*)?(.+?)(?=\s+on\s+\d{1,2}[\s\-][A-Za-z]{3,9},?\s*\d{2,4}|\.\s*(?:To|If|For|Please|Note|Smart)\b|$)/i
    );
    let datM = cleanCardBody.match(
      /\bon\s+(\d{1,2}\s+[A-Za-z]{3,9},?\s*\d{2,4}(?:\s+(?:at\s+)?\d{2}:\d{2}:\d{2})?)/i
    );
    let cardM = cleanCardBody.match(/Credit\s+Card\s+ending\s+(\d{3,4})/i);
    const alias = cardM ? resolveAccountAlias(cardM[1], config) : "";

    result.amount = amtM ? amtM[1] : "0.00";
    result.merchant = merM
      ? merM[1].replace(/\s+/g, " ").replace(/[.,;]+$/, "").trim()
      : "HDFC Credit Card Txn";
    result.txnDate = datM
      ? datM[1].replace(/\s+at\s+/i, " ").replace(/\s+/g, " ").trim()
      : "";
    result.paymentMode = "Credit Card";
    result.columnType = "Expense";
    result.sourceBank = formatSourceBank("HDFC Bank", alias, config);
    parsedSuccessfully = true;
  }
  else if (lowerBody.includes("dividend")) {
    let companyM =
      fullBody.match(/\b([A-Z][A-Za-z0-9&\.\-\s]{2,60}?\s+(?:LIMITED|LTD\.?|CORPORATION|CORP\.?|BANK))\b/) ||
      fullBody.match(/\b([A-Za-z0-9&\.\-\s]{2,50}?\s+(?:Limited|Ltd\.?|Corporation|Corp\.?|Bank))\b/i);

    let amtM =
      fullBody.match(/(?:credited|amount|dividend\s+of)[^0-9₹]*(?:Rs\.?|INR|₹)\s*([\d,]+(?:\.\d{1,2})?)/i) ||
      fullBody.match(/(?:Rs\.?|INR|₹)\s*([\d,]+(?:\.\d{1,2})?)/i);

    let datM =
      fullBody.match(/\bDate\s*:\s*(\d{1,2}[\/-]\d{1,2}[\/-]\d{2,4}(?:\s+\d{2}:\d{2}:\d{2})?)/i) ||
      fullBody.match(/\bon\s+(\d{1,2}[\/-]\d{1,2}[\/-]\d{2,4})/i);

    let cleanCompany = companyM
      ? companyM[1].replace(/\*/g, "").replace(/\s+/g, " ").trim()
      : "";

    let rawDate = datM ? datM[1].trim().replace(/\//g, "-") : "";
    rawDate = rawDate.replace(/^(\d{1,2}-\d{1,2}-)(\d{2})(\b|$)/, (_, prefix, yy, tail) => `${prefix}20${yy}${tail}`);

    result.amount = amtM ? amtM[1] : "0.00";
    result.merchant = cleanCompany ? `Dividend by ${cleanCompany}` : "Stock Dividend";
    result.txnDate = rawDate;
    result.paymentMode = "Bank Credit";
    result.columnType = "Income";
    result.sourceBank = "Investment Account";
    parsedSuccessfully = true;
  }
  else if (
    !(/\bcredited\b/i.test(fullBody) && /\bSender\s*:/i.test(fullBody)) &&
    (/\bPRAN\b/.test(fullBody) || /\bNPS\b/.test(fullBody))
  ) {
    let amtM = fullBody.match(/(?:Rs\.?|INR|₹)\s*([\d,]+(?:\.\d{1,2})?)/i);
    result.amount = amtM ? amtM[1] : "0.00";
    result.merchant = "NPS Contribution";
    result.txnDate = fullBody.match(/(\d{2}\/\d{2}\/\d{4})/)?.[1] || "";
    result.paymentMode = "Auto-Debit";
    result.columnType = "Expense";
    result.sourceBank = "NPS";
    parsedSuccessfully = true;
  }
  // Amazon Pay approved payments
  else if (
    /your\s+payment\s+to\s+.+?\s+was\s+approved/i.test(fullBody) ||
    /your\s+payment\s+to\s+.+?\s+was\s+approved/i.test(subject) ||
    (/\bseller\b/i.test(fullBody) && /\btransaction\s+id\b/i.test(fullBody))
  ) {
    const sellerM =
      fullBody.match(/\bseller\s*(?:•|\||\n|:|\t)+\s*([^\n•|]+?)(?=\s+(?:[A-Za-z0-9\s]+?\s+id|transaction\s+id|payment\s+date)\b|\n|$)/i) ||
      fullBody.match(/paid\s+to\s+amount\s+([^\n•|]+?)\s+(?:₹|rs\.?|inr)\s*[\d,]+/i) ||
      subject.match(/your\s+payment\s+to\s+(.+?)\s+was\s+approved/i);

    const amtM =
      fullBody.match(/(?:₹|rs\.?|inr)\s*([\d,]+(?:\.\d{1,2})?)/i) ||
      subject.match(/(?:₹|rs\.?|inr)\s*([\d,]+(?:\.\d{1,2})?)/i);

    const datM = fullBody.match(
      /payment\s+date\s*(?:•|\||\n|:|\t)+\s*(?:[A-Za-z]+,\s*)?(\d{1,2}\s+[A-Za-z]+,?\s*\d{4}(?:\s+\d{1,2}:\d{2}:\d{2}(?:\s*(?:AM|PM))?)?)/i
    );

    result.amount = amtM ? amtM[1] : "0.00";
    result.merchant = sellerM ? sellerM[1].replace(/\s+/g, " ").trim() : "Amazon Pay Merchant";
    result.txnDate = datM ? datM[1].replace(/,/g, "").replace(/\s+(?:AM|PM)\s*IST/i, "").trim() : "";
    parsedSuccessfully = true;
  }
  // HDFC UPI credits
  else if (/\bhdfc\b/i.test(fullBody) && /\bcredited\b/i.test(fullBody) && /\bvpa\b/i.test(fullBody)) {
    let amtM = fullBody.match(/(?:Rs\.?|INR|₹)\s*([\d,]+(?:\.\d{1,2})?)/i);
    let senderM = fullBody.match(/\bSender\s*:\s*([^(•|\n]+?)(?=\s*\(|\s*•|\n|$)/i);
    let dateFieldM = fullBody.match(/\bDate\s*:\s*(\d{1,2}-\d{1,2}-\d{2,4}(?:\s+\d{2}:\d{2}:\d{2})?)/i);
    let merM = fullBody.match(
      /\bby\s+VPA\s+\S+\s+(.+?)\s+on\s+(\d{2}-\d{2}-\d{2,4})/i
    );
    let acctM = fullBody.match(/account\s+(?:ending\s+in\s+)?\*{0,2}([Xx\*]*\d{3,6})/i);
    const alias = acctM ? resolveAccountAlias(acctM[1], config) : "";

    let rawDate = dateFieldM
      ? dateFieldM[1].trim()
      : (merM ? merM[2] : (fullBody.match(/\bon\s+(\d{1,2}-\d{1,2}-\d{2,4})/i)?.[1] || ""));
    rawDate = rawDate.replace(/^(\d{1,2}-\d{1,2}-)(\d{2})(\b|$)/, (_, prefix, yy, tail) => `${prefix}20${yy}${tail}`);

    let merchantName = senderM
      ? senderM[1].trim()
      : (merM ? merM[1].replace(/[*•|]/g, " ").replace(/\s+/g, " ").trim() : "UPI Credit");

    result.amount = amtM ? amtM[1] : "0.00";
    result.merchant = merchantName;
    result.txnDate = rawDate;
    result.paymentMode = "UPI";
    result.columnType = "Income";
    result.sourceBank = formatSourceBank("HDFC Bank", alias, config);
    parsedSuccessfully = true;
  }
  // HDFC UPI VPA debits
  else if (/\bhdfc\b/i.test(fullBody) && /\bdebited\b/i.test(fullBody) && /\bvpa\b/i.test(fullBody)) {
    let amtM = fullBody.match(/(?:Rs\.?|INR|₹)\s*([\d,]+(?:\.\d{1,2})?)/i);
    let vpaM = fullBody.match(/\bto\s+VPA\s+(\S+)/i);
    let merM = fullBody.match(
      /\bto\s+VPA\s+\S+\s+(.+?)\s+on\s+\d{2}-\d{2}-\d{2,4}/i
    );
    let acctM = fullBody.match(/account\s+\*{0,2}([Xx\*]*\d{3,6})/i);
    const alias = acctM ? resolveAccountAlias(acctM[1], config) : "";

    let cleanMerchant = merM
      ? merM[1].replace(/[*•|]/g, " ").replace(/\s+/g, " ").replace(/\s+on$/i, "").trim()
      : "UPI Debit";

    result.merchant = vpaM ? `${cleanMerchant} (${vpaM[1].toLowerCase()})` : cleanMerchant;
    result.amount = amtM ? amtM[1] : "0.00";
    result.txnDate = fullBody.match(/\bon\s+(\d{2}-\d{2}-\d{2,4})/i)?.[1] || "";
    result.paymentMode = "UPI";
    result.columnType = "Expense";
    result.sourceBank = formatSourceBank("HDFC Bank", alias, config);
    parsedSuccessfully = true;
  }

  // Fallback Engine
  if (!parsedSuccessfully) {
    result.merchant = extractMerchant(fullBody, subject);
    let amtM =
      fullBody.match(/(?:credited|debited|amount)[^0-9₹]*(?:Rs\.?|INR|₹)\s*([\d,]+(?:\.\d{1,2})?)/i) ||
      fullBody.match(/(?:Rs\.?|INR|₹)\s*([\d,]+(?:\.\d{1,2})?)/i) ||
      subject.match(/(?:₹|Rs\.?|INR)\s*([\d,]+(?:\.\d{1,2})?)/i);
    if (amtM) result.amount = amtM[1];

    let dateM = fullBody.match(/on\s+\*?(\d{1,2}\s+[A-Za-z]{3},\s*\d{4})/i) || fullBody.match(/on\s+(\d{2}-\d{2}-\d{2,4})/);
    if (dateM) result.txnDate = dateM[1];

    if (lowerBody.includes("credited") || lowerBody.includes("received")) {
      result.columnType = "Income";
      result.paymentMode = "Inward Transfer";
    } else if (lowerBody.includes("debited") || lowerBody.includes("spent") || lowerSub.includes("payment")) {
      result.columnType = "Expense";
      result.paymentMode = (lowerBody.includes("credit card") || lowerSub.includes("credit card")) ? "Credit Card" : (lowerBody.includes("vpa") ? "UPI" : "Bank Account");
    }
  }

  return result;
}

function extractMerchant(body, subject) {
  let text = getReadableText(body || "");
  let lowerText = text.toLowerCase();
  let sub = (subject || "").trim();

  if (text.includes("Upcoming SIP installment")) return "SIP Reminder";
  if (text.includes("payment confirmation") && text.includes("credit card payment was successful")) return "Credit Card Payment";

  let paidOnMatch = text.match(/Paid on\s+Amount\s+([A-Za-z0-9\.\&\-]+)\s+(?:₹|Rs\.?)\s*[\d,]+/i);
  if (paidOnMatch) return paidOnMatch[1].trim();

  let paidToMatch = text.match(/Paid to\s+Amount\s+([A-Za-z0-9\.\&\-]+)\s+(?:₹|Rs\.?)\s*[\d,]+/i);
  if (paidToMatch) return paidToMatch[1].trim();

  let toUpiMatch = text.match(/\bto\s+(.+?)\s+under\s+UPI\s+Reference/i);
  if (toUpiMatch) return toUpiMatch[1].trim();

  let atMatch = text.match(/at\s+([A-Z0-9\s]+?)\s+(?:on|the|is)/i);
  if (atMatch) return atMatch[1].trim();

  // Investment / SIP / NACH / AMC patterns
  if (lowerText.includes("indian clearing")) return "INDIAN CLEARING CORP";
  let towardsMatch = text.match(/\btowards\s+([^\/\s]+(?:\s+[^\/\s]+)*?)(?=\/|\s+with\s+UMRN|\s+\(UMRN|\s+on\s+|\.|$)/i);
  if (towardsMatch) return towardsMatch[1].trim();

  let fundMatch = text.match(/([A-Za-z0-9\s&\.\-]+?\s+(?:Mutual\s+Fund|AMC|Fund|Securities|Broking|Capital))/i);
  if (fundMatch) return fundMatch[1].trim();

  let vpaMatch = text.match(/VPA\s+[^\s]+\s+([A-Z\s\.]+)(?:\s+on|\s+\d{2})/i);
  if (vpaMatch) return vpaMatch[1].trim();

  if (text.includes("credited to your HDFC Bank")) return "HDFC Bank Credit";
  if (text.includes("cashback")) return "Cashback Received";
  if (sub) return sub.slice(0, 60);

  return "Unknown Merchant";
}

function shouldIgnoreEmail(subject, body, sender = "") {
  const s = (subject || "").toLowerCase().replace(/\s+/g, " ").trim();
  const b = getReadableText(body || "").toLowerCase();
  const from = String(sender || "").toLowerCase();

  // 0. Ignore declined / failed / unsuccessful transactions
  if (
    s.startsWith("declined") ||
    s.includes("declined:") ||
    /\bdeclined\b/.test(s) ||
    /\bdeclined\b/.test(b) ||
    /\bfailed\b/.test(s) ||
    /\bfailed\b/.test(b) ||
    b.includes("transaction declined") ||
    b.includes("transaction failed") ||
    b.includes("payment failed") ||
    b.includes("could not be processed") ||
    b.includes("unsuccessful")
  ) {
    return true;
  }

  // 1. Ignore OTP messages
  if (s.includes("otp for") || s.includes("one time password") || b.includes("is the otp for") || b.includes("otp is")) {
    return true;
  }

  // 2. Ignore adding money to Amazon Pay Wallet / Balance
  if (
    s.includes("added to your amazon pay wallet") ||
    s.includes("added to your amazon pay balance") ||
    (b.includes("added") && b.includes("to your amazon pay wallet")) ||
    (b.includes("added") && b.includes("to your amazon pay balance")) ||
    b.includes("updated amazon pay balance")
  ) {
    return true;
  }

  // 2b. Ignore "order received" / acknowledgment emails
  if (
    b.includes("we've received your order") ||
    b.includes("we have received your order") ||
    b.includes("received your order") ||
    s.includes("order received")
  ) {
    return true;
  }

  // 2c. Ignore SmartBuy flight/travel booking confirmations
  if (
    from.includes("donotreply@smartbuyoffers.com") ||
    from.includes("smartbuyoffers.com") ||
    (b.includes("thank you for choosing smartbuy") && b.includes("booking confirmed"))
  ) {
    return true;
  }

  // 2e. Ignore INDmoney app notifications
  const bNorm = b.replace(/[’']/g, "'").replace(/\s+/g, " ");
  if (
    from.includes("indmoney") ||
    from.includes("finzoom") ||
    bNorm.includes("finzoom investment advisors") ||
    bNorm.includes("refund reference number") ||
    (bNorm.includes("processed the refund") && bNorm.includes("bbps")) ||
    (s.includes("refund processed") && (bNorm.includes("indmoney") || bNorm.includes("finzoom")))
  ) {
    return true;
  }

  // 3. Ignore "added a payee" / beneficiary alerts
  if (b.includes("successfully added a payee") || b.includes("added a payee") || b.includes("beneficiary has been added")) {
    return true;
  }

  // 4. Ignore Amazon Voucher payments
  if (
    s.includes("amazon vouchers") ||
    s.includes("amazon voucher") ||
    b.includes("thanks for using amazon vouchers") ||
    (b.includes("paid using") && b.includes("voucher")) ||
    b.includes("amazon fresh voucher") ||
    b.includes("amazon pay voucher") ||
    b.includes("gift card")
  ) {
    return true;
  }

  // 5. Ignore Amazon Pay Wallet payments
  if (
    s.includes("amazon pay wallet") ||
    b.includes("paid using amazon pay wallet") ||
    b.includes("using amazon pay wallet")
  ) {
    return true;
  }

  // 6. Ignore Standing Instruction / Mandate / Auto-Debit SETUP confirmations
  const isMandateOrSi =
    b.includes("standing instruction") ||
    s.includes("standing instruction") ||
    /\bsi\b/.test(s) ||
    /\bsi\b/.test(b) ||
    b.includes("e-mandate") ||
    b.includes("emandate") ||
    b.includes("mandate");

  const isSetupConfirmation =
    b.includes("successfully set") ||
    b.includes("set up") ||
    b.includes("setup") ||
    b.includes("has been set") ||
    b.includes("created") ||
    b.includes("registered") ||
    b.includes("registration") ||
    b.includes("approved") ||
    b.includes("activated") ||
    b.includes("initiated") ||
    b.includes("frequency of payment") ||
    b.includes("account to be debited") ||
    b.includes("maximum amount") ||
    b.includes("valid from") ||
    b.includes("valid till");

  if (
    (isMandateOrSi && isSetupConfirmation) ||
    b.includes("successfully set a standing instruction") ||
    (b.includes("auto-debit") && (b.includes("set up") || b.includes("setup") || b.includes("registered") || b.includes("activated")))
  ) {
    return true;
  }

  // 7. Ignore Advertisements / Promos / Newsletters / Market & Tech Promos
  if (
    s.includes("advertisement") ||
    s.includes("promotion") ||
    s.includes("promotional") ||
    s.includes("offer") ||
    s.includes("offers") ||
    s.includes("deal") ||
    s.includes("deals") ||
    s.includes("discount") ||
    s.includes("sale") ||
    s.includes("newsletter") ||
    s.includes("unsubscribe") ||
    s.includes("disney") ||
    s.includes("anthropic") ||
    s.includes("ipo") ||
    s.includes("nvidia") ||
    b.includes("advertisement") ||
    b.includes("unsubscribe") ||
    b.includes("view in browser") ||
    b.includes("click here to shop") ||
    b.includes("shop now") ||
    b.includes("limited time offer") ||
    b.includes("% off") ||
    b.includes("special offer") ||
    b.includes("deal of the day") ||
    b.includes("promo code")
  ) {
    return true;
  }

  // 8. Ignore non-transaction / editorial / news emails
  const hasTxnKeyword =
    b.includes("debited") || b.includes("credited") ||
    b.includes("transaction") || b.includes("payment") ||
    b.includes("paid") || b.includes("spent") ||
    b.includes("withdrawn") || b.includes("refund");
  const hasCurrency =
    b.includes("rs.") || b.includes("rs ") || b.includes("inr") ||
    b.includes("₹") || b.includes("amount");

  const isKotakAlert = from.includes("kotak.bank.in") || s.includes("upi debit transaction");
  if (!hasTxnKeyword && !hasCurrency && !isKotakAlert) {
    return true;
  }

  return false;
}

function parseMyDate(dateStr) {
  if (!dateStr) return new Date();

  let cleaned = String(dateStr)
    .replace(/\*/g, "")
    .replace(/\bIST\b/gi, "")
    .replace(/\s+at\s+/i, " ")
    .replace(/\s+/g, " ")
    .trim();

  const months = [
    "jan", "feb", "mar", "apr", "may", "jun",
    "jul", "aug", "sep", "oct", "nov", "dec"
  ];

  // DD-MM-YYYY or DD-MM-YY HH:mm:ss
  let dateTimeMatch = cleaned.match(
    /^(\d{1,2})-(\d{1,2})-(\d{2,4})(?:\s+(\d{2}):(\d{2}):(\d{2}))?$/
  );
  if (dateTimeMatch) {
    let yearNum = Number(dateTimeMatch[3]);
    if (yearNum < 100) yearNum += 2000;
    return new Date(
      yearNum,
      Number(dateTimeMatch[2]) - 1,
      Number(dateTimeMatch[1]),
      dateTimeMatch[4] ? Number(dateTimeMatch[4]) : 0,
      dateTimeMatch[5] ? Number(dateTimeMatch[5]) : 0,
      dateTimeMatch[6] ? Number(dateTimeMatch[6]) : 0
    );
  }

  // DD Mon, YYYY [HH:mm:ss]
  let dayMonYearMatch = cleaned.match(
    /^(\d{1,2})\s+([A-Za-z]{3,}),?\s+(\d{4})(?:\s+(\d{1,2}):(\d{2}):(\d{2}))?$/
  );
  if (dayMonYearMatch) {
    const monIdx = months.indexOf(dayMonYearMatch[2].toLowerCase().substring(0, 3));
    if (monIdx !== -1) {
      return new Date(
        Number(dayMonYearMatch[3]),
        monIdx,
        Number(dayMonYearMatch[1]),
        dayMonYearMatch[4] ? Number(dayMonYearMatch[4]) : 0,
        dayMonYearMatch[5] ? Number(dayMonYearMatch[5]) : 0,
        dayMonYearMatch[6] ? Number(dayMonYearMatch[6]) : 0
      );
    }
  }

  // Mon DD, YYYY [HH:mm:ss]
  let monDayYearMatch = cleaned.match(
    /^([A-Za-z]{3,})\s+(\d{1,2}),?\s+(\d{4})(?:\s+(\d{1,2}):(\d{2}):(\d{2}))?$/
  );
  if (monDayYearMatch) {
    const monIdx = months.indexOf(monDayYearMatch[1].toLowerCase().substring(0, 3));
    if (monIdx !== -1) {
      return new Date(
        Number(monDayYearMatch[3]),
        monIdx,
        Number(monDayYearMatch[2]),
        monDayYearMatch[4] ? Number(monDayYearMatch[4]) : 0,
        monDayYearMatch[5] ? Number(monDayYearMatch[5]) : 0,
        monDayYearMatch[6] ? Number(monDayYearMatch[6]) : 0
      );
    }
  }

  // Fallback: extract a 4-digit year if present before splitting
  const yearMatch = cleaned.match(/\b(20\d{2}|19\d{2})\b/);
  const withoutTime = cleaned.replace(/\b\d{1,2}:\d{2}(?::\d{2})?\b/g, "").trim();

  let cleanStr = withoutTime
    .replace(/[\/\-\.\,]/g, " ")
    .replace(/\s+/g, " ")
    .trim();

  let parts = cleanStr.split(" ");
  let day = parseInt(parts[0], 10);
  let month = parts[1];
  let year = yearMatch ? Number(yearMatch[1]) : parseInt(parts[parts.length - 1], 10);

  if (year < 100) year += 2000;

  if (isNaN(month)) {
    month = months.indexOf(String(month || "").toLowerCase().substring(0, 3));
  } else {
    month = parseInt(month, 10) - 1;
  }

  return new Date(year, month, day);
}

function getReadableText(htmlOrText) {
  let text = String(htmlOrText || "");

  // 1. Remove non-visible blocks that cause CSS/JS leakage
  text = text
    .replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, " ")
    .replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, " ")
    .replace(/<head\b[^>]*>[\s\S]*?<\/head>/gi, " ")
    .replace(/<!--[\s\S]*?-->/g, " ");

  // 2. Preserve line breaks for block elements before stripping tags
  text = text.replace(/<\/(p|div|tr|li|h[1-6]|br)\b[^>]*>|<br\s*\/?>/gi, "\n");

  // 3. Strip remaining HTML tags
  text = text.replace(/<[^>]+>/g, " ");

  // 4. Decode common HTML entities (and numeric entities)
  const entities = {
    "&nbsp;": " ",
    "&amp;": "&",
    "&lt;": "<",
    "&gt;": ">",
    "&quot;": '"',
    "&#39;": "'",
    "&apos;": "'",
    "&rupee;": "₹",
    "&#8377;": "₹"
  };
  text = text.replace(/&[a-z]+;|&#\d+;|&#x[0-9a-f]+;/gi, (entity) => {
    const lower = entity.toLowerCase();
    if (entities[lower]) return entities[lower];
    if (lower.startsWith("&#x")) {
      const code = parseInt(lower.slice(3, -1), 16);
      return Number.isFinite(code) ? String.fromCharCode(code) : " ";
    }
    if (lower.startsWith("&#")) {
      const code = parseInt(lower.slice(2, -1), 10);
      return Number.isFinite(code) ? String.fromCharCode(code) : " ";
    }
    return " ";
  });

  // 5. Remove stray CSS rule blocks if an email embedded raw stylesheet text
  text = text
    .replace(/@media[^{]+\{[\s\S]*?\}\s*\}/gi, " ")
    .replace(/[#\.][a-zA-Z0-9_-]+\s*\{[^}]*\}/g, " ");

  // 6. Normalize whitespace while keeping readable lines
  return text
    .replace(/[ \t\f\v]+/g, " ")
    .replace(/\s*\n\s*/g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

function buildRawEmailColumn(msg, maxLen = 800) {
  const plain = (msg.getPlainBody && msg.getPlainBody()) || "";
  const bodyText = getReadableText(plain.trim().length > 40 ? plain : msg.getBody());
  const singleLine = bodyText.replace(/\s*\n+\s*/g, " • ").trim();
  return singleLine.length > maxLen ? singleLine.slice(0, maxLen).trim() + "…" : singleLine;
}

function extractBankDetails(text) {
  let match = text.match(
    /(?:account|a\/c|card|ending)\s*(?:no\.?\s*)?(?:number\s*)?(?:ending\s*)?\*{0,2}\s*[Xx\*]*\s*(\d{3,6})/i
  );
  return match ? match[1] : "";
}

function cleanText(text) {
  if (!text) return "";
  return text.replace(/[*]/g, '').replace(/\s+/g, ' ').trim();
}

// BUTTON 2: INTERACTIVE DUPLICATE & MERGE WIZARD
function clearSheetDuplicates() {
  const ui = getUiSafe();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Expenses");
  let data = sheet.getDataRange().getValues();

  if (data.length <= 1) return;

  let trackedKeys = {};
  let rowsToDelete = [];

  for (let r = 1; r < data.length; r++) {
    let rowDate = data[r][0];
    let formattedDate;

    if (rowDate instanceof Date && !isNaN(rowDate.getTime())) {
      formattedDate = Utilities.formatDate(
        rowDate,
        Session.getScriptTimeZone(),
        "yyyy-MM-dd HH:mm:ss"
      );
    } else {
      formattedDate = rowDate.toString().trim();
    }

    let rowAmount = Number(data[r][1]).toFixed(2);
    let currentMerchant = data[r][2].toString().trim();
    let currentCategory = data[r][4].toString().trim();
    let coreKey = formattedDate + "_" + rowAmount;

    if (trackedKeys[coreKey] !== undefined) {
      let baselineRowIndex = trackedKeys[coreKey];
      let baselineMerchant = sheet.getRange(baselineRowIndex, 3).getValue().toString().trim();
      let baselineCategory = sheet.getRange(baselineRowIndex, 5).getValue().toString().trim();

      if (baselineMerchant.toLowerCase() === currentMerchant.toLowerCase() && baselineCategory.toLowerCase() === currentCategory.toLowerCase()) {
        rowsToDelete.push(r + 1);
        continue;
      }

      if (baselineMerchant !== currentMerchant || baselineCategory !== currentCategory) {
        let mergeChoice = ui.alert(
          "Merge Matching Rows?",
          "Identical Date & Amount (Rs. " + rowAmount + " on " + formattedDate + ") found.\n\n" +
          "Row A: " + baselineMerchant + " [" + baselineCategory + "]\n" +
          "Row B: " + currentMerchant + " [" + currentCategory + "]\n\n" +
          "Would you like to MERGE these into a single row?",
          ui.ButtonSet.YES_NO
        );

        if (mergeChoice === ui.Button.YES) {
          let catChoice = ui.alert(
            "Select Category for Merged Row",
            "Which category should be preserved?\n\n" +
            "• Click YES for Row A: \"" + baselineCategory + "\"\n" +
            "• Click NO for Row B: \"" + currentCategory + "\"",
            ui.ButtonSet.YES_NO
          );

          let finalCategory = (catChoice === ui.Button.YES) ? baselineCategory : currentCategory;
          let combinedMerchant = baselineMerchant + " / " + currentMerchant;

          sheet.getRange(baselineRowIndex, 3).setValue(combinedMerchant);
          sheet.getRange(baselineRowIndex, 5).setValue(finalCategory);

          rowsToDelete.push(r + 1);
          continue;
        }
      }

      let deleteChoice = ui.alert(
        "Choose Row Version to REMOVE",
        "Amount: Rs. " + rowAmount + " | Date: " + formattedDate + "\n\n" +
        "Which row version would you like to delete from the sheet?\n\n" +
        "• Click YES to remove: \"" + baselineMerchant + "\"\n" +
        "• Click NO to remove: \"" + currentMerchant + "\"\n" +
        "• Click CANCEL to keep both separate rows.",
        ui.ButtonSet.YES_NO_CANCEL
      );

      if (deleteChoice === ui.Button.YES) {
        rowsToDelete.push(baselineRowIndex);
        trackedKeys[coreKey] = r + 1;
      } else if (deleteChoice === ui.Button.NO) {
        rowsToDelete.push(r + 1);
      }
    } else {
      trackedKeys[coreKey] = r + 1;
    }
  }

  if (rowsToDelete.length > 0) {
    rowsToDelete = rowsToDelete.filter((item, index) => rowsToDelete.indexOf(item) === index);
    rowsToDelete.sort(function (a, b) { return b - a; });

    for (let d = 0; d < rowsToDelete.length; d++) {
      sheet.deleteRow(rowsToDelete[d]);
    }
    ui.alert("Wizard finished! Modified, merged, or removed " + rowsToDelete.length + " conflict rows.");
  } else {
    ui.alert("No duplicate conflicts found!");
  }
}

function getMappings() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Mappings");
  if (!sheet) return {};

  const data = sheet.getDataRange().getValues();
  let mappings = {};

  for (let i = 1; i < data.length; i++) {
    if (data[i][0]) {
      mappings[data[i][0].toString().toLowerCase()] = data[i][1];
    }
  }
  return mappings;
}

function autoCategorize(merchant, subject, columnType, sourceBank, paymentMode) {
  const mappings = getMappings();
  const config = getConfigData();
  const m = (merchant || "").toLowerCase().trim();
  const s = (subject || "").toLowerCase().trim();
  const bank = (sourceBank || "").toLowerCase().trim();
  const pm = (paymentMode || "").toLowerCase().trim();
  const alias = resolveAccountAlias(bank, config).toLowerCase();

  // 1. Explicit Self Transfer rules (personal names live in Mappings)
  if (
    m.includes("indmoney credit card repayment") ||
    m.includes("indmoney3.payu") ||
    m.includes("payu@axisbank") ||
    m.includes("amazon pay credit card bill payments") ||
    m.includes("cred club") ||
    m.includes("pz hdfc cc billpay") ||
    m.includes("amazon pay wallet load") ||
    m.includes("wallet load") ||
    s.includes("self transfer")
  ) {
    return "Self Transfer";
  }

  // 2. Explicit Groceries rules (store/location variants live in Mappings)
  if (
    m.includes("amazon fresh") ||
    s.includes("amazon fresh")
  ) {
    return "Groceries";
  }

  // 3. Explicit INDIAN CLEARING CORP / NACH UMRN -> Investment
  if (m.includes("indian clearing") || m.includes("clearing corp") || m.includes("nps") || m.includes("pran")) {
    return "Investment";
  }

  // 3b. Kotak savings alias -> Entertainment
  if (alias === "secondary_savings" || s.includes("kotak")) {
    return "Entertainment";
  }

  // 4. Prepaid card -> strictly Groceries or Food only
  if (pm === "prepaid card" || m.includes("prepaid card") || bank.includes("prepaid card") || alias === "prepaid_card") {
    const foodKeywords = ["zomato", "swiggy", "restaurant", "cafe", "coffee", "bakery", "food", "dine", "pizza", "burger", "kitchen", "eat", "meal"];
    if (foodKeywords.some(kw => m.includes(kw) || s.includes(kw))) {
      return "Food";
    }
    return "Groceries";
  }

  // 5. Tier 1 Mappings Sheet override (substring first, then first-2-words match)
  const normalizeWords = (str) =>
    (str || "")
      .toLowerCase()
      .replace(/[^a-z0-9\s]/g, " ")
      .replace(/\s+/g, " ")
      .trim()
      .split(" ")
      .filter(Boolean);

  const mWords = normalizeWords(m);
  let prefixMappedCat = null;

  for (let key in mappings) {
    if (!key) continue;
    const kLower = key.toLowerCase().trim();
    const mappedCat = mappings[key];

    if (m.includes(kLower)) {
      return (pm === "prepaid card" && mappedCat !== "Groceries" && mappedCat !== "Food")
        ? "Groceries"
        : mappedCat;
    }

    if (!prefixMappedCat && mWords.length >= 2) {
      const kWords = normalizeWords(kLower);
      if (kWords.length >= 2 && mWords[0] === kWords[0] && mWords[1] === kWords[1]) {
        prefixMappedCat = mappedCat;
      }
    }
  }

  if (prefixMappedCat) {
    return (pm === "prepaid card" && prefixMappedCat !== "Groceries" && prefixMappedCat !== "Food")
      ? "Groceries"
      : prefixMappedCat;
  }

  // 6. Income logic
  if (columnType === "Income") {
    if (m.includes("dividend") || m.includes("interest") || m.includes("int.pd")) {
      return "Investment";
    }
    return "Inward Income";
  }

  // 7. Tier 2 Account-Alias Defaults (configured in Config sheet)
  if (alias === "misc_acct") return "Misc";
  if (alias === "groceries_acct") return "Groceries";
  if (alias === "secondary_savings") return "Entertainment";
  if (alias === "prepaid_prefix") return "Food";
  if (alias === "travel_acct") return "Travel";

  // 8. Tier 3 Functional Categories
  if (
    m.includes("pharmeasy") || m.includes("apollo") || m.includes("1mg") ||
    m.includes("medical") || m.includes("pharmacy") || m.includes("hospital") || m.includes("bima")
  ) {
    return "Health";
  }

  if (
    m.includes("finzoom") || m.includes("investment") || s.includes("sip") ||
    m.includes("fund") || m.includes("nippon") || m.includes("zerodha") ||
    m.includes("groww") || m.includes("mutual fund")
  ) {
    return "Investment";
  }

  if (
    m.includes("jio") || m.includes("airtel") || m.includes("vi ") ||
    m.includes("electricity") || m.includes("cesc") || m.includes("wbseb") ||
    m.includes("broadband") || m.includes("recharge") || m.includes("southern power") ||
    m.includes("smartpay")
  ) {
    return "Utility";
  }

  if (m.includes("cinema") || m.includes("pvr") || m.includes("netflix") || m.includes("bookmyshow")) {
    return "Entertainment";
  }

  if (m.includes("zomato") || m.includes("swiggy") || m.includes("restaurant") || m.includes("dine") || m.includes("pizza")) {
    return "Food";
  }

  if (m.includes("blinkit") || m.includes("instamart") || m.includes("dmart") || m.includes("zepto") || m.includes("bigbasket")) {
    return "Groceries";
  }

  if (m.includes("uber") || m.includes("ola") || m.includes("fuel") || m.includes("petrol") || m.includes("irctc") || m.includes("flight") || m.includes("gasoline")) {
    return "Travel";
  }

  if (m.includes("amazon") || m.includes("flipkart") || m.includes("myntra") || m.includes("ajio") || m.includes("meesho")) {
    return "Shopping";
  }

  // 9. Noise filter
  if (
    s.includes("no-reply") || s.includes("add to contact") || s.includes("marketing") ||
    s.includes("failed") || s.includes("sorry") || s.includes("upcoming sip") ||
    s.includes("surprise") || s.includes("wallet points") || s.includes("cashback") ||
    s.includes("reminder") || s.includes("due tomorrow") || s.includes("bill payment is due")
  ) {
    return "IGNORE";
  }

  if (m.includes("cashback")) return "Inward Income";
  if (merchant === "Reminder Auto Debit SIP") return "Investment";

  return "Misc";
}

function redactAccountNumbers(text) {
  return String(text || "").replace(
    /\b(?:a\/c|account|card|ending(?:\s+in)?|no\.?|number)\s*[:#-]?\s*[Xx\*]*\d{3,6}\b/gi,
    "[REDACTED]"
  );
}

function processAndLogExpense(sheet, msg, data) {
  let { amount, merchant, txnDate, paymentMode, columnType, sourceBank } = data;
  let fullBody = getReadableText(msg.getPlainBody() || msg.getBody() || "");
  let lowerBody = fullBody.toLowerCase();
  const config = getConfigData();

  // 1. Centralized Bank Logic (alias-backed, no raw account/card suffixes)
  if (!sourceBank || ["Unknown Bank", "Unknown", "General Bank"].includes(sourceBank)) {
    let baseBank = "General Bank";
    if (lowerBody.includes("amazon pay")) baseBank = "Amazon Pay eGift Card";
    else if (lowerBody.includes("hdfc")) baseBank = "HDFC Bank";
    else if (lowerBody.includes("icici")) baseBank = "ICICI Bank";
    else if (lowerBody.includes("kotak")) baseBank = "Kotak Bank";
    else if (lowerBody.includes("sbi")) baseBank = "SBI Bank";
    else if (lowerBody.includes("axis")) baseBank = "Axis Bank";

    const details = extractBankDetails(fullBody);
    const alias = details ? resolveAccountAlias(details, config) : "";

    if (alias && !baseBank.includes("Amazon Pay") && !baseBank.includes("(")) {
      sourceBank = formatSourceBank(baseBank, alias, config);
    } else {
      sourceBank = baseBank;
    }
  }

  // 2. Formatting Date (preserve DD/MM/YYYY HH:mm:ss)
  let dateObj = txnDate ? parseMyDate(txnDate) : msg.getDate();
  if (isNaN(dateObj.getTime())) {
    dateObj = msg.getDate();
  }

  if (txnDate) {
    const hasExplicitTime = /\d{1,2}:\d{2}(?::\d{2})?/.test(txnDate);
    if (!hasExplicitTime) {
      const messageDate = msg.getDate();
      dateObj.setHours(
        messageDate.getHours(),
        messageDate.getMinutes(),
        messageDate.getSeconds(),
        0
      );
    }
  }

  // 3. Categorization
  let category = autoCategorize(merchant, msg.getSubject(), columnType, sourceBank, paymentMode);
  if (category === "IGNORE") return false;

  // 4. Traceable Logging & Append (redact raw account/card numbers from log column)
  let combinedLog = redactAccountNumbers(buildRawEmailColumn(msg));
  const newRowIndex = sheet.getLastRow() + 1;
  sheet.appendRow([
    dateObj,
    Number(String(amount).replace(/,/g, "")) || 0,
    cleanText(merchant),
    paymentMode,
    category,
    columnType,
    sourceBank,
    combinedLog
  ]);
  sheet.getRange(newRowIndex, 1).setNumberFormat("dd/mm/yyyy hh:mm:ss");
  return true;
}

function formatExpensesDateColumn(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return;
  sheet.getRange(2, 1, lastRow - 1, 1).setNumberFormat("dd/mm/yyyy hh:mm:ss");
}

function sortExpensesByDate() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Expenses");

  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return;

  const dateRange = sheet.getRange(2, 1, lastRow - 1, 1);
  dateRange.setNumberFormat("dd/mm/yyyy hh:mm:ss");

  const range = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn());
  range.sort({ column: 1, ascending: true });
}

function normalizeMerchantWords(str) {
  return String(str || "")
    .toLowerCase()
    .replace(/[^a-z0-9\s]/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .split(" ")
    .filter(Boolean);
}

function findSimilarMappingKey(merchantLower, existingKeys) {
  if (existingKeys.includes(merchantLower)) return merchantLower;

  // Substring match fallback
  const subMatch = existingKeys.find(
    (k) => merchantLower.includes(k) || k.includes(merchantLower)
  );
  if (subMatch) return subMatch;

  // First-2-words similarity match
  const mWords = normalizeMerchantWords(merchantLower);
  if (mWords.length < 2) return null;

  for (const k of existingKeys) {
    const kWords = normalizeMerchantWords(k);
    if (kWords.length >= 2 && mWords[0] === kWords[0] && mWords[1] === kWords[1]) {
      return k;
    }
  }
  return null;
}

function syncMapping() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const expSheet = ss.getSheetByName("Expenses");
  const mapSheet = ss.getSheetByName("Mappings");

  if (!mapSheet || !expSheet) {
    const ui = getUiSafe();
    ui && ui.alert("Error: 'Expenses' or 'Mappings' sheet not found.");
    return;
  }

  const expData = expSheet.getDataRange().getValues();
  const mapLastRow = mapSheet.getLastRow();
  const existingRows = mapLastRow > 1 ? mapSheet.getRange(2, 1, mapLastRow - 1, 2).getValues() : [];

  const mappingEntries = [];
  const keyToIndex = new Map();

  for (let i = 0; i < existingRows.length; i++) {
    const rawKey = String(existingRows[i][0] || "").trim().toLowerCase();
    const rawCat = String(existingRows[i][1] || "").trim();
    if (!rawKey) continue;

    if (!keyToIndex.has(rawKey)) {
      keyToIndex.set(rawKey, mappingEntries.length);
      mappingEntries.push({ key: rawKey, category: rawCat });
    }
  }

  let updatedCount = 0;
  let addedCount = 0;

  for (let i = 1; i < expData.length; i++) {
    const merchant = String(expData[i][2] || "").trim().toLowerCase();
    const category = String(expData[i][4] || "").trim();
    if (!merchant || !category || category.toLowerCase() === "misc") continue;

    const existingKeys = mappingEntries.map((entry) => entry.key);
    const matchedKey = findSimilarMappingKey(merchant, existingKeys);

    if (matchedKey) {
      const idx = keyToIndex.get(matchedKey);
      if (mappingEntries[idx].category !== category) {
        mappingEntries[idx].category = category;
        updatedCount++;
      }
    } else {
      keyToIndex.set(merchant, mappingEntries.length);
      mappingEntries.push({ key: merchant, category });
      addedCount++;
    }
  }

  if (mappingEntries.length > 0) {
    const output = mappingEntries.map((e) => [e.key, e.category]);
    mapSheet.getRange(2, 1, output.length, 2).setValues(output);

    if (mapLastRow - 1 > output.length) {
      mapSheet
        .getRange(output.length + 2, 1, mapLastRow - 1 - output.length, 2)
        .clearContent();
    }
  }

  const ui = getUiSafe();
  const summary = `Mappings synced: ${updatedCount} updated, ${addedCount} added.`;
  ui ? ui.alert(summary) : console.log(summary);
}

function getConfigData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Config");
  const accountByKey = {};
  const accountByLastDigits = {};
  const digitsByAlias = {};

  if (!sheet) {
    return { accountByKey, accountByLastDigits, digitsByAlias };
  }

  const rows = sheet.getDataRange().getValues();
  for (let r = 1; r < rows.length; r++) {
    const key = String(rows[r][0] || "").trim();
    const alias = String(rows[r][1] || "").trim();
    const lastDigits = String(rows[r][2] || "").replace(/\D/g, "").trim();

    if (key && alias) {
      accountByKey[key.toLowerCase()] = alias;
    }
    if (lastDigits && alias) {
      accountByLastDigits[lastDigits] = alias;
      digitsByAlias[alias.toLowerCase()] = lastDigits;
    }
  }

  return { accountByKey, accountByLastDigits, digitsByAlias };
}

function resolveAccountAlias(rawOrDigits, config) {
  const cfg = config || getConfigData();
  const cleaned = String(rawOrDigits || "").trim();
  if (!cleaned) return "";

  const byKey = cfg.accountByKey[cleaned.toLowerCase()];
  if (byKey) return byKey;

  // Also resolve if rawOrDigits is already a known alias
  if (cfg.digitsByAlias && cfg.digitsByAlias[cleaned.toLowerCase()]) {
    return cleaned;
  }

  const digitsMatch = cleaned.match(/(\d{3,6})\s*$/);
  const digits = digitsMatch ? digitsMatch[1] : cleaned.replace(/\D/g, "");
  if (digits && cfg.accountByLastDigits[digits]) {
    return cfg.accountByLastDigits[digits];
  }

  // Prefix fallback for short suffixes
  for (const [k, alias] of Object.entries(cfg.accountByLastDigits)) {
    if (digits && (k.startsWith(digits) || digits.startsWith(k))) {
      return alias;
    }
  }

  return "";
}

function formatSourceBank(baseBank, alias, config) {
  const cleanBase = String(baseBank || "Bank").trim();
  const cleanAlias = String(alias || "").trim();
  if (!cleanAlias) return cleanBase;

  const cfg = config || getConfigData();
  const digits = cfg.digitsByAlias ? cfg.digitsByAlias[cleanAlias.toLowerCase()] : "";
  const displayTag = digits || cleanAlias; // Shows LastDigits from Config col C; falls back to Alias if blank

  return `${cleanBase} (${displayTag})`;
}

// 4. MENU
function onOpen() {
  SpreadsheetApp.getUi().createMenu('📊 Expense Tracker')
    .addItem('1. Fetch New Emails', 'fetchAllEmailsRaw')
    .addItem('2. Clean Duplicate Rows', 'clearSheetDuplicates')
    .addItem('3. Sync Mappings', 'syncMapping')
    .addToUi();
}
