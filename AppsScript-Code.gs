

const CONFIG = {
  SPREADSHEET_ID: '1siJOMvLo8EuZnGmEd1l6OLgTbjCHCfQk3JQxNFGB-cQ',
  SOURCE_SPREADSHEET_ID: '1QqmMmb0vk5_Z1nRF_D2KBJxTOqPVrmHNsmIK37x3bZU',
  SOURCE_SHEET_NAME: 'Transactions'
};


function testDatabaseConnection() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);

  const sheetNames = ss.getSheets().map(sheet => sheet.getName());

  Logger.log('Database connection successful.');
  Logger.log('Spreadsheet: ' + ss.getName());
  Logger.log('Available sheets: ' + sheetNames.join(', '));
}

/**
 * Returns the database spreadsheet.
 */
function getDatabase() {
  return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
}

/**
 * Returns a sheet by name.
 * Throws an error if the sheet does not exist.
 */
function getSheet(sheetName) {
  const sheet = getDatabase().getSheetByName(sheetName);

  if (!sheet) {
    throw new Error('Sheet not found: ' + sheetName);
  }

  return sheet;
}

/**
 * Reads all records from a sheet.
 * First row is treated as the header.
 */
function readSheetData(sheetName) {
  const sheet = getSheet(sheetName);
  const values = sheet.getDataRange().getValues();

  if (values.length < 2) {
    return [];
  }

  const headers = values[0];

  return values.slice(1)
    .filter(row => row.some(value => value !== ''))
    .map(row => {
      const record = {};

      headers.forEach((header, index) => {
        record[header] = row[index];
      });

      return record;
    });
}

/**
 * Tests reading data from key sheets.
 */
function testDatabaseRead() {
  const sheetNames = [
    'Asset Register',
    'Liability Register',
    'MF Holdings',
    'EPF Register',
    'Credit Cards',
    'SIP Register',
    'Goals'
  ];

  sheetNames.forEach(name => {
    const records = readSheetData(name);

    Logger.log(name + ': ' + records.length + ' records found.');
  });
}

/**
 * Parses transaction dates in the same way as the existing Expense Tracker.
 */
function parseBankTransactionDate_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return new Date(value.getFullYear(), value.getMonth(), value.getDate());
  }

  if (typeof value === 'number' && Number.isFinite(value)) {
    const d = new Date(
      Date.UTC(1899, 11, 30) + Math.floor(value) * 86400000
    );
    return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate());
  }

  const s = String(value || '').trim();
  if (!s) return null;

  const match = s.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/);

  if (match) {
    const d = new Date(
      Number(match[3]),
      Number(match[2]) - 1,
      Number(match[1])
    );

    if (
      d.getFullYear() !== Number(match[3]) ||
      d.getMonth() !== Number(match[2]) - 1 ||
      d.getDate() !== Number(match[1])
    ) {
      return null;
    }

    return d;
  }

  const parsed = new Date(s);

  if (isNaN(parsed.getTime())) return null;

  return new Date(
    parsed.getFullYear(),
    parsed.getMonth(),
    parsed.getDate()
  );
}


/**
 * Calculates the HDFC bank balance using the original Expense Tracker
 * transactions and the same rules used by the existing dashboard.
 *
 * Salary cycle: 25th to 24th.
 */
function calculateBankBalanceFromSourceTransactions() {
  const sourceSS = SpreadsheetApp.openById(
    CONFIG.SOURCE_SPREADSHEET_ID
  );

  const sourceSheet = sourceSS.getSheetByName(
    CONFIG.SOURCE_SHEET_NAME
  );

  if (!sourceSheet) {
    throw new Error('Source Transactions sheet not found.');
  }

  const data = sourceSheet.getDataRange().getValues();

  if (data.length < 2) {
    throw new Error('No source transactions available.');
  }

  const headers = data[0].map(h => String(h).trim());

  const dateIndex = headers.indexOf('Date');
  const amountIndex = headers.indexOf('Amount');
  const paymentIndex = headers.indexOf('Payment Method');
  const descriptionIndex = headers.indexOf('Description');
  const flowIndex = headers.indexOf('Flow');
  const typeIndex = headers.indexOf('Type');

  if (
    dateIndex < 0 ||
    amountIndex < 0 ||
    paymentIndex < 0 ||
    descriptionIndex < 0
  ) {
    throw new Error(
      'Required transaction columns are missing from the source sheet.'
    );
  }

  const transactions = [];

  data.slice(1).forEach(row => {
    const date = parseBankTransactionDate_(row[dateIndex]);

    const amountText = String(row[amountIndex] ?? '')
      .replace(/[₹,$,\s]/g, '');

    const amount = Number(amountText);

    if (!date || !Number.isFinite(amount)) return;

    // Match the existing dashboard's Flow fallback and normalization.
    const flowRaw =
      String(
        (flowIndex >= 0 ? row[flowIndex] : '') ||
        (typeIndex >= 0 ? row[typeIndex] : '') ||
        'Expense'
      ).trim().toLowerCase();

    const flow =
      flowRaw === 'income'
        ? 'Income'
        : (
            flowRaw === 'cc bill payment' ||
            flowRaw === 'cc payment'
          )
          ? 'CC bill payment'
          : 'Expense';

    transactions.push({
      date: date,
      amount: amount,
      payment: String(row[paymentIndex] || '').trim(),
      description: String(row[descriptionIndex] || '').trim(),
      flow: flow
    });
  });

  if (transactions.length === 0) {
    throw new Error('No valid transactions found for bank balance calculation.');
  }

  transactions.sort((a, b) => a.date - b.date);

  const firstCycleStart = new Date(2026, 8, 25);
  const openingBalanceBeforeFirstSalary = 27012;

  const latestTransactionDate =
    transactions[transactions.length - 1].date;

  function getCycleStart(date) {
    if (date.getDate() < 25) {
      return new Date(date.getFullYear(), date.getMonth() - 1, 25);
    }

    return new Date(date.getFullYear(), date.getMonth(), 25);
  }

  function isSalary(tx) {
    return (
      tx.flow === 'Income' &&
      tx.description.trim().toLowerCase() === 'salary'
    );
  }

  function isBankDebit(tx) {
    return (
      (
        tx.flow === 'Expense' &&
        tx.payment !== 'Credit Card'
      ) ||
      tx.flow === 'CC bill payment'
    );
  }

  const latestCycleStart = getCycleStart(latestTransactionDate);

  let priorClosing = openingBalanceBeforeFirstSalary;
  const cycleBreakdown = [];

  for (
    let cycle = new Date(firstCycleStart);
    cycle <= latestCycleStart;
    cycle = new Date(
      cycle.getFullYear(),
      cycle.getMonth() + 1,
      25
    )
  ) {
    const nextCycle = new Date(
      cycle.getFullYear(),
      cycle.getMonth() + 1,
      25
    );

    const cycleTransactions = transactions.filter(tx =>
      tx.date >= cycle && tx.date < nextCycle
    );

    const salary = cycleTransactions
      .filter(isSalary)
      .reduce((total, tx) => total + tx.amount, 0);

    const otherIncome = cycleTransactions
      .filter(tx => tx.flow === 'Income' && !isSalary(tx))
      .reduce((total, tx) => total + tx.amount, 0);

    const bankDebits = cycleTransactions
      .filter(isBankDebit)
      .reduce((total, tx) => total + tx.amount, 0);

    const openingBalance = priorClosing + salary;
    const closingBalance = openingBalance + otherIncome - bankDebits;

    cycleBreakdown.push({
      cycleStart: Utilities.formatDate(
        cycle,
        Session.getScriptTimeZone(),
        'dd-MMM-yyyy'
      ),
      salary: salary,
      otherIncome: otherIncome,
      bankDebits: bankDebits,
      openingBalance: openingBalance,
      closingBalance: closingBalance
    });

    priorClosing = closingBalance;
  }

  const calculatedBalance = priorClosing;

  // Update or append today's HDFC snapshot.
  const bankSheet = getSheet('Bank Balances');
  const bankData = bankSheet.getDataRange().getValues();

  const bankHeaders = bankData[0].map(h => String(h).trim());

  const requiredHeaders = [
    'Snapshot Date',
    'Account',
    'Closing Balance',
    'Source',
    'Notes'
  ];

  if (bankHeaders.join('|') !== requiredHeaders.join('|')) {
    throw new Error('Bank Balances headers do not match the expected structure.');
  }

  const timezone = Session.getScriptTimeZone();
  const today = Utilities.formatDate(
    new Date(),
    timezone,
    'yyyy-MM-dd'
  );

  let targetRow = -1;

  for (let i = 1; i < bankData.length; i++) {
    const account = String(bankData[i][1] || '').trim().toLowerCase();

    if (account !== 'hdfc') continue;

    const rawDate = bankData[i][0];
    let snapshotDate;

    if (rawDate instanceof Date) {
      snapshotDate = Utilities.formatDate(
        rawDate,
        timezone,
        'yyyy-MM-dd'
      );
    } else {
      snapshotDate = String(rawDate || '').substring(0, 10);
    }

    if (snapshotDate === today) {
      targetRow = i + 1;
      break;
    }
  }

  const notes =
    'Calculated from original Expense Tracker transactions. ' +
    'Balance through latest transaction date: ' +
    Utilities.formatDate(
      latestTransactionDate,
      timezone,
      'dd-MMM-yyyy'
    ) +
    '. Opening balance ₹27,012; salary cycle 25th–24th.';

  const outputRow = [[
    new Date(today + 'T00:00:00'),
    'HDFC',
    calculatedBalance,
    'Calculated from Expense Tracker',
    notes
  ]];

  if (targetRow > 0) {
    bankSheet.getRange(targetRow, 1, 1, 5).setValues(outputRow);
  } else {
    targetRow = bankSheet.getLastRow() + 1;
    bankSheet.getRange(targetRow, 1, 1, 5).setValues(outputRow);
  }

  bankSheet.getRange(targetRow, 1).setNumberFormat('dd-mmm-yyyy');
  bankSheet.getRange(targetRow, 3).setNumberFormat('₹#,##0.00');

  const result = {
    account: 'HDFC',
    calculatedBalance: calculatedBalance,
    latestTransactionDate: Utilities.formatDate(
      latestTransactionDate,
      timezone,
      'dd-MMM-yyyy'
    ),
    transactionsProcessed: transactions.length,
    snapshotDate: today,
    bankBalancesRow: targetRow,
    cycles: cycleBreakdown
  };

  Logger.log('BANK BALANCE CALCULATION');
  Logger.log(JSON.stringify(result, null, 2));

  return result;
}


/**
 * Test function. Calculates and updates the HDFC balance.
 */
function testBankBalanceCalculation() {
  const result = calculateBankBalanceFromSourceTransactions();

  Logger.log(
    'FINAL HDFC BALANCE: ₹' +
    result.calculatedBalance.toFixed(2)
  );

  return result;
}


function calculateNetWorth() {
    // Refresh calculated HDFC balance before calculating Net Worth.
  calculateBankBalanceFromSourceTransactions();
  const mfHoldings = readSheetData('MF Holdings');
  const epfRecords = readSheetData('EPF Register');
  const assets = readSheetData('Asset Register');
  const liabilities = readSheetData('Liability Register');
  const creditCards = readSheetData('Credit Cards');
  const bankBalances = readSheetData('Bank Balances');
  const equityHoldings = readSheetData('Equity Holdings');

  const sumColumn = (records, column) =>
    records.reduce((total, row) => {
      return total + (Number(row[column]) || 0);
    }, 0);

  // Latest snapshot per account, avoiding historical double counting.
  function latestSnapshotTotal(records, accountField, valueField) {
    const latest = {};

    records.forEach(row => {
      const account = String(row[accountField] || '').trim();
      const value = Number(row[valueField]);
      const rawDate = row['Snapshot Date'];
      let date;

      if (rawDate instanceof Date) {
        date = rawDate;
      } else if (typeof rawDate === 'number') {
        date = new Date(Date.UTC(1899, 11, 30) + rawDate * 86400000);
      } else {
        date = new Date(rawDate);
      }

      if (!account || !Number.isFinite(value) ||
          !date || isNaN(date.getTime())) return;

      if (!latest[account] || date > latest[account].date) {
        latest[account] = { date, value };
      }
    });

    return Object.values(latest).reduce(
      (total, item) => total + item.value, 0
    );
  }

  const bankAssets = latestSnapshotTotal(
    bankBalances,
    'Account',
    'Closing Balance'
  );

  const mutualFunds = sumColumn(mfHoldings, 'Current Value');

  const equity = sumColumn(equityHoldings, 'Market Value');

  // Prefer reconciled balance, then closing balance.
  const epf = epfRecords.reduce((total, row) => {
    const current = row['Current EPF Balance (Excl. EPS)'];
    const closing = row['Closing EPF Balance'];
    const opening = row['Opening EPF Balance'];

    const value =
      current !== '' && current !== null && current !== undefined
        ? Number(current)
        : closing !== '' && closing !== null && closing !== undefined
          ? Number(closing)
          : Number(opening) || 0;

    return total + (Number.isFinite(value) ? value : 0);
  }, 0);

  const vehicles = assets
    .filter(row =>
      String(row['Asset Category'] || '').toLowerCase() === 'vehicle'
    )
    .reduce((total, row) =>
      total + (Number(row['Current Value']) || 0), 0);

  const otherAssets = assets
    .filter(row =>
      String(row['Asset Category'] || '').toLowerCase() !== 'vehicle'
    )
    .reduce((total, row) =>
      total + (Number(row['Current Value']) || 0), 0);

  const loans = sumColumn(liabilities, 'Current Principal');

  const creditCardDebt = latestSnapshotTotal(
    creditCards,
    'Card / Account',
    'Total Liability'
  );

  // No separate Other Liabilities register currently exists.
  const otherLiabilities = 0;

  const totalAssets =
    bankAssets +
    mutualFunds +
    equity +
    epf +
    vehicles +
    otherAssets;

  const totalLiabilities =
    loans +
    creditCardDebt +
    otherLiabilities;

  const netWorth = totalAssets - totalLiabilities;

  const result = {
    bankAssets,
    mutualFunds,
    equity,
    epf,
    vehicles,
    otherAssets,
    totalAssets,
    loans,
    creditCardDebt,
    otherLiabilities,
    totalLiabilities,
    netWorth
  };

  Logger.log(JSON.stringify(result, null, 2));

  return result;
}



function getDashboardData() {
  const netWorth = calculateNetWorth();

  const liabilities = readSheetData('Liability Register');

  const totalEMI = liabilities.reduce(
    (total, row) => total + (Number(row['EMI']) || 0),
    0
  );

  const sipRecords = readSheetData('SIP Register');

  const activeSIP = sipRecords
    .filter(row => String(row['Status']).toLowerCase() === 'active')
    .reduce(
      (total, row) => total + (Number(row['Monthly Amount']) || 0),
      0
    );

  const dashboardData = {
    reportingDate: Utilities.formatDate(
      new Date(),
      Session.getScriptTimeZone(),
      'dd-MMM-yyyy'
    ),

    netWorth: netWorth.netWorth,
    totalAssets: netWorth.totalAssets,
    totalLiabilities: netWorth.totalLiabilities,

    bankAssets: netWorth.bankAssets,
    mutualFunds: netWorth.mutualFunds,
    equity: netWorth.equity,
    epf: netWorth.epf,
    vehicleAssets: netWorth.vehicles,
    otherAssets: netWorth.otherAssets,

    loanOutstanding: netWorth.loans,
    creditCardOutstanding: netWorth.creditCardDebt,
    otherLiabilities: netWorth.otherLiabilities,

    monthlyEMI: totalEMI,
    monthlySIP: activeSIP
  };

  Logger.log(JSON.stringify(dashboardData, null, 2));

  return dashboardData;
}


function doGet() {
  return HtmlService
    .createHtmlOutputFromFile('Index')
    .setTitle('Personal Finance Dashboard')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Normalizes classification text.
 */
function normalizeText(value) {
  return String(value || '').trim().toLowerCase();
}

/**
 * Applies manual classification rules first.
 * Falls back to the transaction's existing Financial Type.
 */
function getTransactionType(description, existingType, rules) {
  const text = normalizeText(description);

  for (const rule of rules) {
    const matchText = normalizeText(rule['Match Description']);
    const matchType = normalizeText(rule['Match Type']);

    if (!matchText) continue;

    if (
      (matchType === 'exact' && text === matchText) ||
      (matchType === 'contains' && text.includes(matchText))
    ) {
      return String(rule['Financial Classification'] || '').trim();
    }
  }

  return String(existingType || '').trim();
}

/**
 * Calculates cash flow for a selected date range.
 * Dates can be JavaScript Date objects or YYYY-MM-DD strings.
 *
 * Does not modify any spreadsheet data.
 */
function getCashFlowSummary(startDate, endDate) {

  const sheet = getSheet('Transactions');

  const data = sheet.getDataRange().getValues();

  const timezone = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSpreadsheetTimeZone();

  function dateKey(value) {

    if (!value) return '';

    let date;

    if (value instanceof Date) {
      date = value;

    } else if (typeof value === 'number') {
      // Google Sheets date serial conversion.
      date = new Date(
        Date.UTC(1899, 11, 30) + value * 86400000
      );

    } else {
      date = new Date(value);
    }

    if (isNaN(date.getTime())) return '';

    return Utilities.formatDate(
      date,
      timezone,
      'yyyy-MM-dd'
    );
  }

  function parseBoundary(value) {

    if (!value) return '';

    if (typeof value === 'string') {
      return value.substring(0, 10);
    }

    return dateKey(value);
  }

  const startKey = parseBoundary(startDate);
  const endKey = parseBoundary(endDate);

  const totals = {
    salary: 0,
    otherIncome: 0,
    expense: 0,
    loanEMI: 0,
    investmentContribution: 0,
    assetWithdrawal: 0,
    creditCardPurchase: 0,
    creditCardPayment: 0,
    advanceLending: 0,
    internalTransfer: 0,
    unclassified: 0
  };

  for (let i = 1; i < data.length; i++) {

    const row = data[i];

    // Destination columns:
    // B Date, D Amount, H Financial Type

    const transactionDate = dateKey(row[1]);
    const amount = Number(row[3]) || 0;
    const type = String(row[7] || '').trim();

    if (!transactionDate || amount === 0) continue;

    // Inclusive date range.
    if (startKey && transactionDate < startKey) continue;
    if (endKey && transactionDate > endKey) continue;

    switch (type) {

      case 'Salary':
        totals.salary += amount;
        break;

      case 'Other Income':
        totals.otherIncome += amount;
        break;

      case 'Expense':
        totals.expense += amount;
        break;

      case 'Loan EMI':
        totals.loanEMI += amount;
        break;

      case 'Investment Contribution':
        totals.investmentContribution += amount;
        break;

      case 'Asset Withdrawal':
        totals.assetWithdrawal += amount;
        break;

      case 'Credit Card Purchase':
        totals.creditCardPurchase += amount;
        break;

      case 'Credit Card Payment':
        totals.creditCardPayment += amount;
        break;

      case 'Advance/Lending':
        totals.advanceLending += amount;
        break;

      case 'Internal Transfer':
        totals.internalTransfer += amount;
        break;

      case 'Unclassified':
        totals.unclassified += amount;
        break;
    }
  }

  // Consumption includes purchases made through credit cards.
  const totalConsumption =
    totals.expense +
    totals.creditCardPurchase;

  // Actual bank outflows include card bill settlements,
  // but exclude credit card purchases to avoid double counting.
  const totalCashOutflows =
    totals.expense +
    totals.loanEMI +
    totals.investmentContribution +
    totals.creditCardPayment +
    totals.advanceLending;

  const netBankCashMovement =
    totals.salary +
    totals.otherIncome +
    totals.assetWithdrawal -
    totalCashOutflows;

  return {

    periodStart: startKey,
    periodEnd: endKey,

    salaryIncome: totals.salary,
    otherIncome: totals.otherIncome,

    expenseOutflows: totals.expense,
    loanEMIOutflows: totals.loanEMI,
    investmentContributions: totals.investmentContribution,

    assetWithdrawals: totals.assetWithdrawal,

    creditCardPurchases: totals.creditCardPurchase,
    creditCardPayments: totals.creditCardPayment,

    advancesAndLending: totals.advanceLending,

    internalTransfersExcluded: totals.internalTransfer,

    unclassifiedTransactions: totals.unclassified,

    totalConsumption: totalConsumption,
    totalCashOutflows: totalCashOutflows,

    netBankCashMovement: netBankCashMovement
  };
}
/**
 * Tests cash flow for the current calendar month.
 * Logs results without changing spreadsheet data.
 */
function testCurrentMonthCashFlow() {
  const today = new Date();

  const start = new Date(
    today.getFullYear(),
    today.getMonth(),
    1
  );

  const end = new Date(
    today.getFullYear(),
    today.getMonth() + 1,
    0
  );

  const result = getCashFlowSummary(start, end);

  Logger.log(JSON.stringify(result, null, 2));

  return result;
}

/**
 * Converts Google Sheets date serials to JavaScript dates.
 */
function convertSheetDate(value) {
  if (value instanceof Date) return value;

  if (typeof value === 'number') {
    return new Date(
      Date.UTC(1899, 11, 30) + value * 86400000
    );
  }

  return new Date(value);
}

/**
 * Converts a Google Sheets time fraction to HH:mm.
 */
function convertSheetTime(value) {
  if (typeof value === 'number') {
    const totalMinutes = Math.round(value * 1440);
    const hours = Math.floor(totalMinutes / 60) % 24;
    const minutes = totalMinutes % 60;

    return String(hours).padStart(2, '0') + ':' +
      String(minutes).padStart(2, '0');
  }

  return String(value || '');
}

/**
 * Maps source transaction details to financial classifications.
 */

function classifyImportedTransaction(row, rules) {

  // Supports both source arrays and objects created from column headers.
  function getValue(index, header) {
    if (Array.isArray(row)) {
      return row[index];
    }
    return row ? row[header] : '';
  }

  const category = String(getValue(3, 'Category') || '').trim();
  const paymentMethod = String(getValue(4, 'Payment Method') || '').trim();
  const description = String(getValue(5, 'Description') || '').trim();
  const sourceType = String(getValue(9, 'Type') || '').trim();
  const flow = String(getValue(10, 'Flow') || '').trim();

  const desc = description.toLowerCase();

  // 1. Manual classification rules take priority.
  if (rules && rules.length) {
    for (const rule of rules) {

      const matchDescription = String(
        rule['Match Description'] || ''
      ).trim();

      const matchType = String(
        rule['Match Type'] || ''
      ).trim().toLowerCase();

      const classification = String(
        rule['Financial Classification'] || ''
      ).trim();

      if (!matchDescription || !classification) continue;

      const target = matchDescription.toLowerCase();
      let matched = false;

      if (matchType === 'exact') {
        matched = desc === target;
      } else if (matchType === 'contains') {
        matched = desc.includes(target);
      } else if (matchType === 'starts with') {
        matched = desc.startsWith(target);
      }

      if (matched) return classification;
    }
  }

  // 2. Salary
  if (
    desc === 'salary' ||
    desc === 'salary in' ||
    /^salary\b/i.test(description)
  ) {
    return 'Salary';
  }

  // 3. Investment redemption
  if (desc === 'sip withdraw') {
    return 'Investment Redemption';
  }

  // 4. Internal transfers
  if (
    desc === 'cash to bank transfer' ||
    desc === 'from sbi to hdfc transfer'
  ) {
    return 'Internal Transfer';
  }

  // 5. PF withdrawals
  if (/^from pf\b/i.test(description)) {
    return 'Asset Withdrawal';
  }

  // 6. Credit card bill payments
  if (
    sourceType.toLowerCase() === 'cc bill payment' ||
    sourceType.toLowerCase() === 'cc billpayment' ||
    /cc\s*(bill|payment)/i.test(description) ||
    ['icici', 'kotak', 'hdfc'].includes(desc)
  ) {
    return 'Credit Card Payment';
  }

  // 7. Other income
  if (
    sourceType.toLowerCase() === 'income' ||
    flow.toLowerCase() === 'income'
  ) {
    return 'Other Income';
  }

  // 8. Investment contributions
  if (
    category.toLowerCase() === 'investments' ||
    desc === 'sip'
  ) {
    return 'Investment Contribution';
  }

  // 9. Loan repayments
  if (category.toLowerCase() === 'loans') {
    return 'Loan EMI';
  }

  // 10. Advances and money lent
  if (category.toLowerCase() === 'advances') {
    return 'Advance/Lending';
  }

  // 11. Credit card purchases
  if (paymentMethod.toLowerCase() === 'credit card') {
    return 'Credit Card Purchase';
  }

  // 12. Ordinary expenses
  if (flow.toLowerCase() === 'expense') {
    return 'Expense';
  }

  return 'Unclassified';
}
/**
 * Stable-ID transaction synchronization.
 * The source Transactions sheet receives a hidden column L containing immutable UUIDs.
 * Destination rows are updated by UUID, not by source row number.
 * Source deletions remove unprocessed destination rows. A deleted transaction
 * already linked to a paid loan instalment is retained and flagged for review.
 */
function syncExpenseTrackerTransactions() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    throw new Error('Another transaction sync is already running.');
  }
  try {
    return syncExpenseTrackerTransactionsCore_();
  } finally {
    lock.releaseLock();
  }
}

function syncExpenseTrackerTransactionsCore_() {
  const sourceSS = SpreadsheetApp.openById(CONFIG.SOURCE_SPREADSHEET_ID);
  const sourceSheet = sourceSS.getSheetByName(CONFIG.SOURCE_SHEET_NAME);
  if (!sourceSheet) throw new Error('Source Transactions sheet not found.');

  const destinationSheet = getSheet('Transactions');
  const rules = readSheetData('Classification Rules');
  const sourceLastRow = sourceSheet.getLastRow();
  if (sourceLastRow < 1) return { sourceRows: 0, imported: 0, updated: 0, deleted: 0, flagged: 0 };

  // Add and populate immutable source IDs in column L. Existing A:K layout is untouched.
  const idHeader = String(sourceSheet.getRange(1, 12).getValue() || '').trim();
  if (idHeader && idHeader !== 'Transaction ID') {
    throw new Error('Source column L is occupied by "' + idHeader + '". Cannot safely add stable IDs.');
  }
  sourceSheet.getRange(1, 12).setValue('Transaction ID');
  sourceSheet.getRange(1, 12).setNote('System-managed immutable ID. Do not edit. Keep this column included when sorting the Transactions sheet.');

  const sourceData = sourceSheet.getRange(1, 1, sourceLastRow, 12).getValues();
  const headers = sourceData[0].slice(0, 11).map(h => String(h).trim());
  const idWrites = [];
  const sourceRecords = [];

  for (let i = 1; i < sourceData.length; i++) {
    const values = sourceData[i];
    const row = {};
    headers.forEach((header, j) => row[header] = values[j]);
    if (!row.Date || row.Amount === '' || row.Amount === null || !row.Description) continue;

    let id = String(values[11] || '').trim();
    if (!id) {
      id = 'TXN-' + Utilities.getUuid();
      idWrites.push({ row: i + 1, id: id });
    }
    sourceRecords.push({ id, row, sourceRow: i + 1 });
  }

  idWrites.forEach(item => sourceSheet.getRange(item.row, 12).setValue(item.id));
  const uniqueSourceIds = new Set();
  sourceRecords.forEach(rec => {
    if (uniqueSourceIds.has(rec.id)) throw new Error('Duplicate source Transaction ID detected: ' + rec.id + '. Do not continue until the ID column is corrected.');
    uniqueSourceIds.add(rec.id);
  });
  try { sourceSheet.hideColumns(12); } catch (err) { /* hiding is optional */ }

  // Read destination records and index them by current ID.
  if (destinationSheet.getLastRow() === 0) {
    destinationSheet.getRange(1, 1, 1, 11).setValues([[
      'Transaction ID','Date','Description','Amount','Category','Payment Method',
      'Need/Want','Financial Type','Source','Last Synced','Sync Status'
    ]]);
  }
  if (String(destinationSheet.getRange(1, 11).getValue() || '').trim() !== 'Sync Status') {
    destinationSheet.getRange(1, 11).setValue('Sync Status');
  }

  const destLastRow = destinationSheet.getLastRow();
  const destData = destLastRow >= 2
    ? destinationSheet.getRange(2, 1, destLastRow - 1, 11).getValues()
    : [];
  const destById = new Map();
  destData.forEach((r, i) => {
    const id = String(r[0] || '').trim();
    if (id) destById.set(id, i + 2);
  });

  // One-time migration from legacy ET-row IDs to UUIDs, using current source row positions.
  const legacyMap = new Map();
  sourceRecords.forEach(rec => legacyMap.set('ET-' + rec.sourceRow, rec.id));
  const sourceIdSet = new Set(sourceRecords.map(rec => rec.id));
  const migrated = [];
  destData.forEach((r, i) => {
    const oldId = String(r[0] || '').trim();
    const newId = legacyMap.get(oldId);
    if (newId && newId !== oldId && !destById.has(newId)) {
      const destRow = i + 2;
      destinationSheet.getRange(destRow, 1).setValue(newId);
      r[0] = newId; // Keep the in-memory reconciliation snapshot aligned with the migrated ID.
      destById.delete(oldId);
      destById.set(newId, destRow);
      migrated.push({ oldId, newId });
    }
  });

  // Update loan schedule references when legacy IDs are migrated.
  if (migrated.length) {
    const loanSheet = getSheet('Loan Schedule');
    const loanValues = loanSheet.getDataRange().getValues();
    const loanHeaders = loanValues[0].map(h => String(h).trim());
    const sourceIdCol = loanHeaders.indexOf('Source Transaction ID');
    if (sourceIdCol >= 0) {
      const migrationLookup = new Map(migrated.map(x => [x.oldId, x.newId]));
      for (let i = 1; i < loanValues.length; i++) {
        const oldId = String(loanValues[i][sourceIdCol] || '').trim();
        if (migrationLookup.has(oldId)) {
          loanSheet.getRange(i + 1, sourceIdCol + 1).setValue(migrationLookup.get(oldId));
        }
      }
    }
  }

  let imported = 0, updated = 0, deleted = 0, flagged = 0;
  const now = new Date();
  const currentIds = new Set();

  sourceRecords.forEach(rec => {
    currentIds.add(rec.id);
    const r = rec.row;
    const financialType = classifyImportedTransaction(r, rules);
    const record = [
      rec.id,
      convertSheetDate(r.Date),
      String(r.Description || ''),
      Number(String(r.Amount).replace(/[^0-9.()-]/g, '').replace(/[()]/g, '')) * (String(r.Amount).includes('(') ? -1 : 1) || 0,
      String(r.Category || ''),
      String(r['Payment Method'] || ''),
      String(r['Need/Want'] || ''),
      financialType,
      'Expense Tracker',
      now,
      'Active'
    ];

    const existingRow = destById.get(rec.id);
    if (existingRow) {
      destinationSheet.getRange(existingRow, 1, 1, 11).setValues([record]);
      updated++;
    } else {
      destinationSheet.appendRow(record);
      imported++;
    }
  });

  // Reconcile destination-only records. Preserve already-processed loan payments for manual review.
  const loanSheet = getSheet('Loan Schedule');
  const loanValues = loanSheet.getDataRange().getValues();
  const loanHeaders = loanValues.length ? loanValues[0].map(h => String(h).trim()) : [];
  const loanIdCol = loanHeaders.indexOf('Source Transaction ID');
  const linkedLoanIds = new Set();
  if (loanIdCol >= 0) {
    for (let i = 1; i < loanValues.length; i++) {
      const id = String(loanValues[i][loanIdCol] || '').trim();
      if (id) linkedLoanIds.add(id);
    }
  }

  const rowsToDelete = [];
  destData.forEach((r, i) => {
    const id = String(r[0] || '').trim();
    if (!id || currentIds.has(id)) return;
    const rowNum = i + 2;
    if (linkedLoanIds.has(id)) {
      destinationSheet.getRange(rowNum, 11).setValue('Deleted in source - loan reconciliation required');
      flagged++;
    } else {
      rowsToDelete.push(rowNum);
    }
  });
  rowsToDelete.sort((a,b) => b-a).forEach(rowNum => {
    destinationSheet.deleteRow(rowNum);
    deleted++;
  });

  const result = {
    sourceRows: sourceRecords.length,
    imported,
    updated,
    deleted,
    flagged,
    migratedLegacyIDs: migrated.length,
    stableIDColumn: 'Source Transactions!L:L'
  };
  Logger.log(JSON.stringify(result, null, 2));
  return result;
}

/** Event handler: sync when a user edits the source Transactions tab. */
function onExpenseTrackerEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (sheet.getName() !== CONFIG.SOURCE_SHEET_NAME || e.range.getRow() < 2) return;
  syncExpenseTrackerTransactions();
}

/** Event handler: reconcile after row insertion/deletion or other sheet structure changes. */
function onExpenseTrackerChange(e) {
  if (!e) return;
  const relevant = ['REMOVE_ROW','INSERT_ROW','OTHER','EDIT'];
  if (e.changeType && relevant.indexOf(e.changeType) === -1) return;
  syncExpenseTrackerTransactions();
}

/** Install source edit/change triggers and a one-minute safety reconciliation. */
function createExpenseTrackerSyncTriggers() {
  const sourceSS = SpreadsheetApp.openById(CONFIG.SOURCE_SPREADSHEET_ID);
  const handlers = ['onExpenseTrackerEdit','onExpenseTrackerChange','syncExpenseTrackerTransactions'];
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (handlers.indexOf(trigger.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(trigger);
  });
  ScriptApp.newTrigger('onExpenseTrackerEdit').forSpreadsheet(sourceSS).onEdit().create();
  ScriptApp.newTrigger('onExpenseTrackerChange').forSpreadsheet(sourceSS).onChange().create();
  ScriptApp.newTrigger('syncExpenseTrackerTransactions').timeBased().everyMinutes(1).create();
  const result = { status:'Success', eventDriven:true, backupFrequency:'Every minute', sourceSpreadsheet:CONFIG.SOURCE_SPREADSHEET_ID };
  Logger.log(JSON.stringify(result));
  return result;
}

function auditImportedTransactions() {
  const records = readSheetData('Transactions');

  const summary = {};
  const unclassified = [];

  records.forEach(row => {
    const type = String(row['Financial Type'] || '').trim()
      || 'UNCLASSIFIED';

    const amount = Number(row['Amount']) || 0;

    if (!summary[type]) {
      summary[type] = {
        count: 0,
        amount: 0
      };
    }

    summary[type].count++;
    summary[type].amount += amount;

    if (type === 'UNCLASSIFIED') {
      unclassified.push({
        id: row['Transaction ID'],
        description: row['Description'],
        amount: amount
      });
    }
  });

  Logger.log('TRANSACTION CLASSIFICATION SUMMARY');
  Logger.log(JSON.stringify(summary, null, 2));

  Logger.log('UNCLASSIFIED TRANSACTIONS');
  Logger.log(JSON.stringify(unclassified, null, 2));

  return {
    totalTransactions: records.length,
    classificationSummary: summary,
    unclassifiedTransactions: unclassified
  };
}
function reclassifyImportedTransactions() {

  const sourceSS = SpreadsheetApp.openById(
    CONFIG.SOURCE_SPREADSHEET_ID
  );

  const sourceSheet = sourceSS.getSheetByName(
    CONFIG.SOURCE_SHEET_NAME
  );

  const destinationSheet = getSheet('Transactions');

  if (!sourceSheet || !destinationSheet) {
    throw new Error('Source or destination Transactions sheet not found.');
  }

  const sourceData = sourceSheet.getDataRange().getValues();
  const destinationData = destinationSheet.getDataRange().getValues();

  const rules = readSheetData('Classification Rules');

  // Map destination transaction IDs to their row positions.
  const destinationMap = {};

  for (let i = 1; i < destinationData.length; i++) {
    const transactionId = String(destinationData[i][0] || '').trim();

    if (transactionId) {
      destinationMap[transactionId] = i + 1;
    }
  }

  const updates = [];
  const counts = {};

  // Source row 2 onwards.
  for (let i = 1; i < sourceData.length; i++) {

    const sourceRow = sourceData[i];

    // Original Expense Tracker row number.
    const transactionId = 'ET-' + (i + 1);

    const destinationRow = destinationMap[transactionId];

    if (!destinationRow) continue;

    const classification = classifyImportedTransaction(
      sourceRow,
      rules
    );

    updates.push({
      row: destinationRow,
      classification: classification
    });

    counts[classification] = (counts[classification] || 0) + 1;
  }

  // Update ONLY column H (Financial Type).
  updates.forEach(item => {
    destinationSheet
      .getRange(item.row, 8)
      .setValue(item.classification);
  });

  Logger.log('Reclassification completed.');
  Logger.log(JSON.stringify(counts));

  return {
    updated: updates.length,
    classifications: counts
  };
}


function getExpenseAnalysis(startDate, endDate) {

  const sheet = getSheet('Transactions');
  const data = sheet.getDataRange().getValues();

  // Read the complete budget list from the source spreadsheet.
  const budgetSS = SpreadsheetApp.openById(
    CONFIG.SOURCE_SPREADSHEET_ID
  );

  const budgetSheet = budgetSS.getSheetByName('Budgets');

  if (!budgetSheet) {
    throw new Error('Budgets tab not found.');
  }

  const lastBudgetRow = budgetSheet.getLastRow();
  const budgetData = lastBudgetRow >= 2
    ? budgetSheet.getRange(2, 1, lastBudgetRow - 1, 2).getValues()
    : [];

  const budgets = {};

  budgetData.forEach(row => {
    const category = String(row[0] || '').trim();
    const limit = Number(row[1]);

    if (
      category &&
      row[1] !== '' &&
      Number.isFinite(limit) &&
      limit > 0
    ) {
      budgets[category] = limit;
    }
  });

  const timezone = 'Asia/Calcutta';

  function expenseDateKey(value) {
    if (!value) return '';

    if (value instanceof Date) {
      return Utilities.formatDate(value, timezone, 'yyyy-MM-dd');
    }

    const text = String(value).trim();

    if (/^\d{4}-\d{2}-\d{2}/.test(text)) {
      return text.substring(0, 10);
    }

    const parsed = new Date(value);

    if (isNaN(parsed.getTime())) return '';

    return Utilities.formatDate(parsed, timezone, 'yyyy-MM-dd');
  }

  const categoryMap = {};
  const needWantMap = {};
  const paymentMap = {};
  const topTransactions = [];

  let totalConsumption = 0;
  let transactionCount = 0;

  // Process transactions.
  for (let i = 1; i < data.length; i++) {

    const row = data[i];

    const transactionDate = expenseDateKey(row[1]);
    const description = String(row[2] || '').trim();
    const amount = Number(row[3]) || 0;
    const category = String(row[4] || '').trim() || 'Uncategorized';
    const paymentMethod = String(row[5] || '').trim() || 'Unspecified';
    const needWant = String(row[6] || '').trim() || 'Not Classified';
    const financialType = String(row[7] || '').trim();

    if (!transactionDate || amount <= 0) continue;

    if (transactionDate < startDate || transactionDate > endDate) {
      continue;
    }

    // Exclude card bill payments to prevent double counting.
    if (
      financialType !== 'Expense' &&
      financialType !== 'Credit Card Purchase'
    ) {
      continue;
    }

    totalConsumption += amount;
    transactionCount++;

    if (!categoryMap[category]) {
      categoryMap[category] = {
        category: category,
        amount: 0,
        count: 0
      };
    }

    categoryMap[category].amount += amount;
    categoryMap[category].count++;

    if (!needWantMap[needWant]) {
      needWantMap[needWant] = {
        type: needWant,
        amount: 0,
        count: 0
      };
    }

    needWantMap[needWant].amount += amount;
    needWantMap[needWant].count++;

    if (!paymentMap[paymentMethod]) {
      paymentMap[paymentMethod] = {
        paymentMethod: paymentMethod,
        amount: 0,
        count: 0
      };
    }

    paymentMap[paymentMethod].amount += amount;
    paymentMap[paymentMethod].count++;

    topTransactions.push({
      date: transactionDate,
      description: description,
      category: category,
      paymentMethod: paymentMethod,
      amount: amount
    });
  }

  // Actual expense categories.
  const categoryBreakdown = Object.values(categoryMap)
    .map(item => {

      const budget = budgets[item.category];

      return {
        category: item.category,
        amount: Math.round(item.amount * 100) / 100,
        count: item.count,
        budget: budget === undefined ? null : budget,
        utilizationPercent: budget
          ? Math.round((item.amount / budget) * 10000) / 100
          : null
      };
    })
    .sort((a, b) => b.amount - a.amount);

  // Every budget category, including zero-spending categories.
  const budgetBreakdown = Object.keys(budgets).map(category => {

    const spent = categoryMap[category]
      ? categoryMap[category].amount
      : 0;

    const budget = budgets[category];

    return {
      category: category,
      amount: Math.round(spent * 100) / 100,
      budget: budget,
      utilizationPercent: Math.round(
        (spent / budget) * 10000
      ) / 100
    };
  });

  const needWantBreakdown = Object.values(needWantMap)
    .map(item => ({
      type: item.type,
      amount: Math.round(item.amount * 100) / 100,
      count: item.count,
      percentage: totalConsumption
        ? Math.round((item.amount / totalConsumption) * 10000) / 100
        : 0
    }))
    .sort((a, b) => b.amount - a.amount);

  const paymentMethodBreakdown = Object.values(paymentMap)
    .map(item => ({
      paymentMethod: item.paymentMethod,
      amount: Math.round(item.amount * 100) / 100,
      count: item.count,
      percentage: totalConsumption
        ? Math.round((item.amount / totalConsumption) * 10000) / 100
        : 0
    }))
    .sort((a, b) => b.amount - a.amount);

  topTransactions.sort((a, b) => b.amount - a.amount);

  return {
    periodStart: startDate,
    periodEnd: endDate,
    totalConsumption: Math.round(totalConsumption * 100) / 100,
    transactionCount: transactionCount,
    categoryBreakdown: categoryBreakdown,
    budgetBreakdown: budgetBreakdown,
    needWantBreakdown: needWantBreakdown,
    paymentMethodBreakdown: paymentMethodBreakdown,
    topTransactions: topTransactions.slice(0, 10)
  };

}

// Test function. Run this separately from Apps Script.
function testExpenseAnalysis() {

  const result = getExpenseAnalysis(
    '2026-12-25',
    '2027-01-24'
  );

  Logger.log(JSON.stringify(result, null, 2));

  return result;
}

function generateLoanSchedule() {

  const liabilitySheet = getSheet('Liability Register');
  const scheduleSheet = getSheet('Loan Schedule');

  if (!liabilitySheet || !scheduleSheet) {
    throw new Error('Liability Register or Loan Schedule tab not found.');
  }

  const loanData = liabilitySheet.getDataRange().getValues();

  // Protect actual payment history. A schedule containing a Paid status
  // or a source transaction reference must not be regenerated.
  const existingSchedule = scheduleSheet.getDataRange().getValues();

  if (existingSchedule.length > 1) {
    const scheduleHeaders = existingSchedule[0].map(h => String(h).trim());
    const statusIndex = scheduleHeaders.indexOf('Payment Status');
    const sourceIndex = scheduleHeaders.indexOf('Source Transaction ID');

    const hasActualPayment = existingSchedule.slice(1).some(row => {
      const status = statusIndex >= 0
        ? String(row[statusIndex] || '').trim().toLowerCase()
        : '';
      const sourceId = sourceIndex >= 0
        ? String(row[sourceIndex] || '').trim()
        : '';

      return status === 'paid' || sourceId !== '';
    });

    if (hasActualPayment) {
      throw new Error(
        'Schedule regeneration blocked: actual EMI payment records exist. ' +
        'Do not regenerate the schedule after payments have been recorded.'
      );
    }
  }

  if (loanData.length < 2) {
    throw new Error('No loan records found in Liability Register.');
  }

  const headers = loanData[0].map(h => String(h).trim());

  function col(name) {
    const index = headers.indexOf(name);

    if (index === -1) {
      throw new Error('Missing column in Liability Register: ' + name);
    }

    return index;
  }

  const idCol = col('Liability ID');
  const typeCol = col('Liability Type');
  const principalCol = col('Current Principal');
  const rateCol = col('Interest Rate');
  const emiCol = col('EMI');
  const tenureCol = col('Remaining Tenure (Months)');
  const debitDayCol = col('EMI Debit Day');

  const timezone = Session.getScriptTimeZone();
  const todayText = Utilities.formatDate(
    new Date(),
    timezone,
    'yyyy-MM-dd'
  );

  const todayParts = todayText.split('-').map(Number);
  const today = new Date(
    todayParts[0],
    todayParts[1] - 1,
    todayParts[2]
  );

  const scheduleRows = [];
  const warnings = [];

  for (let i = 1; i < loanData.length; i++) {

    const loan = loanData[i];

    const loanId = String(loan[idCol] || '').trim();
    const loanType = String(loan[typeCol] || '').trim();

    let principal = Number(loan[principalCol]) || 0;
    const emi = Number(loan[emiCol]) || 0;
    const remainingTenure = Number(loan[tenureCol]) || 0;
    const debitDay = Number(loan[debitDayCol]) || 0;

    let annualRate = Number(loan[rateCol]) || 0;

    if (!loanId || principal <= 0 || emi <= 0) {
      continue;
    }

    if (
      !Number.isInteger(remainingTenure) ||
      remainingTenure <= 0
    ) {
      warnings.push(loanId + ': Invalid remaining tenure.');
      continue;
    }

    if (
      !Number.isInteger(debitDay) ||
      debitDay < 1 ||
      debitDay > 28
    ) {
      warnings.push(loanId + ': EMI debit day must be between 1 and 28.');
      continue;
    }

    // Accept either 9.15 or 0.0915 as 9.15%.
    if (annualRate > 1) {
      annualRate = annualRate / 100;
    }

    const monthlyRate = annualRate / 12;

    // Find the next upcoming EMI date.
    let dueDate = new Date(
      today.getFullYear(),
      today.getMonth(),
      debitDay
    );

    if (dueDate <= today) {
      dueDate = new Date(
        today.getFullYear(),
        today.getMonth() + 1,
        debitDay
      );
    }

    for (let month = 0; month < remainingTenure; month++) {

      const openingPrincipal = principal;

      const interest = Math.round(
        openingPrincipal * monthlyRate * 100
      ) / 100;

      const amountDue = Math.round(
        (openingPrincipal + interest) * 100
      ) / 100;

      if (emi <= interest && openingPrincipal > 0) {
        warnings.push(
          loanId + ': EMI does not cover monthly interest.'
        );
        break;
      }

      // Adjust the final EMI to avoid a negative closing balance.
      const actualEMI = Math.min(emi, amountDue);

      const principalComponent = Math.round(
        (actualEMI - interest) * 100
      ) / 100;

      const closingPrincipal = Math.max(
        0,
        Math.round(
          (openingPrincipal - principalComponent) * 100
        ) / 100
      );

      scheduleRows.push([
        loanId,
        new Date(dueDate),
        openingPrincipal,
        actualEMI,
        interest,
        principalComponent,
        closingPrincipal,
        'Projected',
        ''
      ]);

      principal = closingPrincipal;

      dueDate = new Date(
        dueDate.getFullYear(),
        dueDate.getMonth() + 1,
        debitDay
      );

      if (principal <= 0) {
        break;
      }
    }

    if (principal > 1) {
      warnings.push(
        loanId + ': Projected balance remaining after recorded tenure: ₹' +
        principal.toFixed(2)
      );
    }
  }

  // Remove the previous generated schedule, keeping the header.
  const lastRow = scheduleSheet.getLastRow();

  if (lastRow > 1) {
    scheduleSheet
      .getRange(2, 1, lastRow - 1, 9)
      .clearContent();
  }

  // Write the new projected schedule.
  if (scheduleRows.length > 0) {
    scheduleSheet
      .getRange(2, 1, scheduleRows.length, 9)
      .setValues(scheduleRows);

    scheduleSheet
      .getRange(2, 2, scheduleRows.length, 1)
      .setNumberFormat('dd-mmm-yyyy');

    scheduleSheet
      .getRange(2, 3, scheduleRows.length, 5)
      .setNumberFormat('₹#,##0.00');
  }

  return {
    generatedOn: todayText,
    loansProcessed: new Set(
      scheduleRows.map(row => row[0])
    ).size,
    instalmentsGenerated: scheduleRows.length,
    warnings: warnings
  };
}

function updateMutualFundNAVs() {

  const holdingsSheet = getSheet('MF Holdings');
  const historySheet = getSheet('MF NAV History');

  if (!holdingsSheet || !historySheet) {
    throw new Error('MF Holdings or MF NAV History sheet not found.');
  }

  const timezone = Session.getScriptTimeZone();

  // Read current holdings.
  const holdingsData = holdingsSheet.getDataRange().getValues();
  const headers = holdingsData[0].map(h => String(h).trim());

  function getColumn(name) {
    const index = headers.indexOf(name);
    if (index === -1) {
      throw new Error('Missing MF Holdings column: ' + name);
    }
    return index;
  }

  const codeCol = getColumn('AMFI Scheme Code');
  const nameCol = getColumn('Scheme Name');
  const unitsCol = getColumn('Units Held');
  const navCol = getColumn('Latest NAV');
  const dateCol = getColumn('NAV Date');
  const valueCol = getColumn('Current Value');
  const statusCol = getColumn('Valuation Status');

  const schemeCodes = new Set();

  for (let i = 1; i < holdingsData.length; i++) {
    const code = String(holdingsData[i][codeCol] || '').trim();
    if (code) schemeCodes.add(code);
  }

  if (schemeCodes.size === 0) {
    throw new Error('No AMFI scheme codes found in MF Holdings.');
  }

  // Fetch AMFI's complete NAV report.
  const response = UrlFetchApp.fetch(
    'https://portal.amfiindia.com/spages/NAVAll.txt',
    {
      muteHttpExceptions: true,
      followRedirects: true
    }
  );

  if (response.getResponseCode() !== 200) {
    throw new Error(
      'AMFI NAV download failed. HTTP status: ' +
      response.getResponseCode()
    );
  }

  const report = response.getContentText('UTF-8');
  const lines = report.split(/\r?\n/);

  const navMap = {};

  function parseNAVDate(value) {
    const parts = String(value || '').trim().split('-');

    if (parts.length !== 3) return null;

    const months = {
      JAN: 0, FEB: 1, MAR: 2, APR: 3,
      MAY: 4, JUN: 5, JUL: 6, AUG: 7,
      SEP: 8, OCT: 9, NOV: 10, DEC: 11
    };

    const day = Number(parts[0]);
    const month = months[parts[1].toUpperCase()];
    const year = Number(parts[2]);

    if (
      !Number.isInteger(day) ||
      month === undefined ||
      !Number.isInteger(year)
    ) {
      return null;
    }

    return new Date(year, month, day);
  }

  // Parse both common AMFI report layouts.
  for (const line of lines) {

    if (!line || line.indexOf(';') === -1) continue;

    const fields = line.split(';').map(v => v.trim());

    const code = fields[0];

    if (!schemeCodes.has(code)) continue;

    let schemeName;
    let navValue;
    let navDateText;

    if (
      fields.length >= 8 &&
      !isNaN(Number(fields[6])) &&
      fields[7]
    ) {
      // Eight-column format.
      schemeName = fields[3];
      navValue = Number(fields[6]);
      navDateText = fields[7];

    } else if (
      fields.length >= 6 &&
      !isNaN(Number(fields[4])) &&
      fields[5]
    ) {
      // Six-column format.
      schemeName = fields[3];
      navValue = Number(fields[4]);
      navDateText = fields[5];

    } else {
      continue;
    }

    const navDate = parseNAVDate(navDateText);

    if (
      !Number.isFinite(navValue) ||
      navValue <= 0 ||
      !navDate
    ) {
      continue;
    }

    navMap[code] = {
      code: code,
      schemeName: schemeName,
      nav: navValue,
      navDate: navDate
    };
  }

  // Do not update anything if even one holding is missing.
  const missingCodes = [];

  schemeCodes.forEach(code => {
    if (!navMap[code]) missingCodes.push(code);
  });

  if (missingCodes.length > 0) {
    throw new Error(
      'NAV not found for scheme code(s): ' +
      missingCodes.join(', ') +
      '. No holdings were updated.'
    );
  }

  // Read existing NAV history to prevent duplicates.
  const historyData = historySheet.getDataRange().getValues();

  const historyKeys = new Set();

  for (let i = 1; i < historyData.length; i++) {

    const existingDate = historyData[i][0];
    const existingCode = String(historyData[i][1] || '').trim();

    if (!existingDate || !existingCode) continue;

    const dateKey = existingDate instanceof Date
      ? Utilities.formatDate(existingDate, timezone, 'yyyy-MM-dd')
      : String(existingDate).substring(0, 10);

    historyKeys.add(existingCode + '|' + dateKey);
  }

  const retrievedAt = new Date();
  const historyRows = [];
  const updatedRows = [];

  let updatedCount = 0;

  // Update holdings and prepare historical records.
  for (let i = 1; i < holdingsData.length; i++) {

    const row = holdingsData[i];

    const code = String(row[codeCol] || '').trim();

    if (!code) continue;

    const navRecord = navMap[code];
    const units = Number(row[unitsCol]) || 0;

    const currentValue = Math.round(
      units * navRecord.nav * 100
    ) / 100;

    updatedRows.push({
      rowNumber: i + 1,
      values: [
        navRecord.nav,
        navRecord.navDate,
        currentValue,
        'AMFI NAV updated'
      ]
    });

    const dateKey = Utilities.formatDate(
      navRecord.navDate,
      timezone,
      'yyyy-MM-dd'
    );

    const historyKey = code + '|' + dateKey;

    if (!historyKeys.has(historyKey)) {

      historyRows.push([
        navRecord.navDate,
        code,
        navRecord.schemeName,
        navRecord.nav,
        retrievedAt,
        'AMFI NAVAll.txt'
      ]);

      historyKeys.add(historyKey);
    }

    updatedCount++;
  }

  // Write latest NAV and valuation to MF Holdings.
  updatedRows.forEach(item => {

    holdingsSheet
      .getRange(item.rowNumber, navCol + 1, 1, 4)
      .setValues([item.values]);

  });

  // Append new historical NAV records.
  if (historyRows.length > 0) {

    const startRow = historySheet.getLastRow() + 1;

    historySheet
      .getRange(startRow, 1, historyRows.length, 6)
      .setValues(historyRows);

    historySheet
      .getRange(startRow, 1, historyRows.length, 1)
      .setNumberFormat('dd-mmm-yyyy');

    historySheet
      .getRange(startRow, 4, historyRows.length, 1)
      .setNumberFormat('0.0000');

    historySheet
      .getRange(startRow, 5, historyRows.length, 1)
      .setNumberFormat('dd-mmm-yyyy hh:mm:ss');
  }

  // Format latest NAV and valuation columns.
  updatedRows.forEach(item => {
    holdingsSheet
      .getRange(item.rowNumber, navCol + 1)
      .setNumberFormat('0.0000');

    holdingsSheet
      .getRange(item.rowNumber, dateCol + 1)
      .setNumberFormat('dd-mmm-yyyy');

    holdingsSheet
      .getRange(item.rowNumber, valueCol + 1)
      .setNumberFormat('₹#,##0.00');
  });

  const result = {
    schemesUpdated: updatedCount,
    historicalRecordsAdded: historyRows.length,
    retrievedAt: Utilities.formatDate(
      retrievedAt,
      timezone,
      'yyyy-MM-dd HH:mm:ss'
    ),
    schemes: updatedRows.map(item => ({
      scheme: holdingsData[item.rowNumber - 1][nameCol],
      code: String(
        holdingsData[item.rowNumber - 1][codeCol]
      ),
      nav: navMap[
        String(holdingsData[item.rowNumber - 1][codeCol])
      ].nav,
      navDate: Utilities.formatDate(
        navMap[
          String(holdingsData[item.rowNumber - 1][codeCol])
        ].navDate,
        timezone,
        'yyyy-MM-dd'
      )
    }))
  };

  Logger.log(JSON.stringify(result, null, 2));

  return result;
}

function createDailyNAVTrigger() {
  const functionName = 'updateMutualFundNAVs';

  // Remove existing triggers for this function only.
  const triggers = ScriptApp.getProjectTriggers();

  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === functionName) {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  // Create one daily trigger at approximately 10 PM.
  ScriptApp.newTrigger(functionName)
    .timeBased()
    .everyDays(1)
    .atHour(22)
    .nearMinute(0)
    .create();

  Logger.log('Daily NAV trigger created successfully.');
  Logger.log('Function: ' + functionName);
  Logger.log('Schedule: Daily, approximately 10 PM');
}

function rebuildMFHoldingsFromTransactions() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const txSheet = ss.getSheetByName('MF Transactions');
  const holdingsSheet = ss.getSheetByName('MF Holdings');

  if (!txSheet || !holdingsSheet) {
    throw new Error('MF Transactions or MF Holdings sheet not found.');
  }

  const txData = txSheet.getDataRange().getValues();
  const holdingData = holdingsSheet.getDataRange().getValues();

  if (txData.length < 1 || holdingData.length < 2) {
    throw new Error('Required headers or mutual fund holdings are missing.');
  }

  const txHeaders = txData[0].map(h => String(h).trim());
  const holdingHeaders = holdingData[0].map(h => String(h).trim());

  const txCol = {};
  const holdingCol = {};

  txHeaders.forEach((h, i) => txCol[h] = i);
  holdingHeaders.forEach((h, i) => holdingCol[h] = i);

  const requiredTxHeaders = [
    'MF Transaction ID',
    'Transaction Date',
    'Scheme Name',
    'AMFI Scheme Code',
    'Transaction Type',
    'Amount',
    'NAV',
    'Units',
    'Allotment Date'
  ];

  requiredTxHeaders.forEach(h => {
    if (txCol[h] === undefined) {
      throw new Error('Missing MF Transactions column: ' + h);
    }
  });

  const requiredHoldingHeaders = [
    'Scheme Name',
    'AMFI Scheme Code',
    'Units Held',
    'Latest NAV',
    'Current Value',
    'Opening Units (24-Dec-2026)'
  ];

  requiredHoldingHeaders.forEach(h => {
    if (holdingCol[h] === undefined) {
      throw new Error('Missing MF Holdings column: ' + h);
    }
  });

  const holdingsByCode = {};
  const netUnitsByCode = {};
  const transactionIds = new Set();

  for (let i = 1; i < holdingData.length; i++) {
    const row = holdingData[i];
    const code = String(row[holdingCol['AMFI Scheme Code']] || '').trim();

    if (!code) continue;

    if (holdingsByCode[code]) {
      throw new Error('Duplicate AMFI Scheme Code in MF Holdings: ' + code);
    }

    const openingUnits = Number(row[holdingCol['Opening Units (24-Dec-2026)']]);

    if (!Number.isFinite(openingUnits) || openingUnits < 0) {
      throw new Error('Invalid opening units for scheme code ' + code);
    }

    holdingsByCode[code] = {
      rowNumber: i + 1,
      openingUnits: openingUnits
    };

    netUnitsByCode[code] = 0;
  }

  const positiveTypes = [
    'Purchase',
    'SIP Purchase',
    'Additional Purchase',
    'Switch In',
    'Dividend Reinvestment'
  ];

  const negativeTypes = [
    'Redemption',
    'Switch Out'
  ];

  let validTransactions = 0;

  for (let i = 1; i < txData.length; i++) {
    const row = txData[i];

    const transactionId = String(row[txCol['MF Transaction ID']] || '').trim();
    const code = String(row[txCol['AMFI Scheme Code']] || '').trim();
    const transactionType = String(row[txCol['Transaction Type']] || '').trim();

    // Ignore completely blank rows.
    if (!transactionId && !code && !transactionType) continue;

    if (!transactionId || !code || !transactionType) {
      throw new Error('Incomplete transaction at MF Transactions row ' + (i + 1));
    }

    if (transactionIds.has(transactionId)) {
      throw new Error('Duplicate transaction ID: ' + transactionId);
    }
    transactionIds.add(transactionId);

    if (!holdingsByCode[code]) {
      throw new Error('Scheme code ' + code + ' is not present in MF Holdings.');
    }

    const amount = Number(row[txCol['Amount']]);
    const nav = Number(row[txCol['NAV']]);
    const units = Number(row[txCol['Units']]);

    if (!row[txCol['Transaction Date']] || !row[txCol['Allotment Date']]) {
      throw new Error('Missing transaction/allotment date at row ' + (i + 1));
    }

    if (!Number.isFinite(amount) || amount <= 0) {
      throw new Error('Invalid transaction amount at row ' + (i + 1));
    }

    if (!Number.isFinite(nav) || nav <= 0) {
      throw new Error('Invalid NAV at row ' + (i + 1));
    }

    if (!Number.isFinite(units) || units <= 0) {
      throw new Error('Invalid units at row ' + (i + 1));
    }

    if (positiveTypes.includes(transactionType)) {
      netUnitsByCode[code] += units;
    } else if (negativeTypes.includes(transactionType)) {
      netUnitsByCode[code] -= units;
    } else {
      throw new Error(
        'Unsupported transaction type "' + transactionType +
        '" at row ' + (i + 1)
      );
    }

    validTransactions++;
  }

  let updatedSchemes = 0;

  for (const code in holdingsByCode) {
    const holding = holdingsByCode[code];
    const rowNumber = holding.rowNumber;

    const currentUnits =
      holding.openingUnits + netUnitsByCode[code];

    if (currentUnits < -0.000001) {
      throw new Error(
        'Transactions result in negative units for scheme code ' + code
      );
    }

    const safeUnits = Math.max(0, currentUnits);

    const latestNav = Number(
      holdingData[rowNumber - 1][holdingCol['Latest NAV']]
    );

    if (!Number.isFinite(latestNav) || latestNav <= 0) {
      throw new Error('Latest NAV is invalid for scheme code ' + code);
    }

    const currentValue = safeUnits * latestNav;

    holdingsSheet
      .getRange(rowNumber, holdingCol['Units Held'] + 1)
      .setValue(safeUnits);

    holdingsSheet
      .getRange(rowNumber, holdingCol['Current Value'] + 1)
      .setValue(currentValue);

    updatedSchemes++;
  }

  const result = {
    transactionsProcessed: validTransactions,
    schemesReconciled: updatedSchemes,
    status: 'Success'
  };

  Logger.log(JSON.stringify(result, null, 2));
  return result;
}

function rebuildMFPortfolioPerformance() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const txSheet = ss.getSheetByName('MF Transactions');
  const holdingsSheet = ss.getSheetByName('MF Holdings');

  const BASELINE_DATE = new Date(2026, 11, 24);
  BASELINE_DATE.setHours(0, 0, 0, 0);

  const txData = txSheet.getDataRange().getValues();
  const holdingData = holdingsSheet.getDataRange().getValues();

  const txHeaders = txData[0].map(h => String(h).trim());
  const holdingHeaders = holdingData[0].map(h => String(h).trim());

  function col(headers, name) {
    const index = headers.indexOf(name);
    if (index < 0) throw new Error('Missing column: ' + name);
    return index;
  }

  function parseDate(value) {
    if (value instanceof Date && !isNaN(value.getTime())) {
      const d = new Date(value);
      d.setHours(0, 0, 0, 0);
      return d;
    }

    const s = String(value || '').trim();
    if (!s) throw new Error('Missing date.');

    let d;

    if (/^\d{4}-\d{2}-\d{2}$/.test(s)) {
      const p = s.split('-').map(Number);
      d = new Date(p[0], p[1] - 1, p[2]);
    } else {
      d = new Date(s);
    }

    if (isNaN(d.getTime())) {
      throw new Error('Invalid date: ' + s);
    }

    d.setHours(0, 0, 0, 0);
    return d;
  }

  function xirr(cashflows) {
    if (cashflows.length < 2) return '';

    const hasPositive = cashflows.some(x => x.amount > 0);
    const hasNegative = cashflows.some(x => x.amount < 0);
    if (!hasPositive || !hasNegative) return '';

    const firstDate = Math.min(...cashflows.map(x => x.date.getTime()));

    function npv(rate) {
      return cashflows.reduce((sum, cf) => {
        const years = (cf.date.getTime() - firstDate) /
          (365 * 24 * 60 * 60 * 1000);
        return sum + cf.amount / Math.pow(1 + rate, years);
      }, 0);
    }

    function derivative(rate) {
      return cashflows.reduce((sum, cf) => {
        const years = (cf.date.getTime() - firstDate) /
          (365 * 24 * 60 * 60 * 1000);
        if (years === 0) return sum;
        return sum - years * cf.amount /
          Math.pow(1 + rate, years + 1);
      }, 0);
    }

    let rate = 0.10;

    for (let i = 0; i < 100; i++) {
      const value = npv(rate);
      const slope = derivative(rate);

      if (!Number.isFinite(value) ||
          !Number.isFinite(slope) ||
          Math.abs(slope) < 1e-12) break;

      const nextRate = rate - value / slope;

      if (!Number.isFinite(nextRate) || nextRate <= -0.9999 ||
          nextRate > 100) break;

      if (Math.abs(nextRate - rate) < 1e-8) {
        return nextRate;
      }

      rate = nextRate;
    }

    return '';
  }

  const tx = {
    id: col(txHeaders, 'MF Transaction ID'),
    date: col(txHeaders, 'Transaction Date'),
    scheme: col(txHeaders, 'Scheme Name'),
    code: col(txHeaders, 'AMFI Scheme Code'),
    type: col(txHeaders, 'Transaction Type'),
    amount: col(txHeaders, 'Amount'),
    nav: col(txHeaders, 'NAV'),
    units: col(txHeaders, 'Units'),
    allotment: col(txHeaders, 'Allotment Date')
  };

  const hc = {
    scheme: col(holdingHeaders, 'Scheme Name'),
    code: col(holdingHeaders, 'AMFI Scheme Code'),
    units: col(holdingHeaders, 'Units Held'),
    nav: col(holdingHeaders, 'Latest NAV'),
    navDate: col(holdingHeaders, 'NAV Date'),
    value: col(holdingHeaders, 'Current Value'),
    openingUnits: col(holdingHeaders, 'Opening Units (24-Dec-2026)'),
    openingCost: col(holdingHeaders, 'Opening Cost Basis (24-Dec-2026)')
  };

  const metricHeaders = [
    'Total Invested',
    'Remaining Cost Basis',
    'Realized Gain/Loss',
    'Unrealized Gain/Loss',
    'Total Gain/Loss',
    'Absolute Return',
    'XIRR',
    'Performance Basis'
  ];

  metricHeaders.forEach(h => col(holdingHeaders, h));

  const transactionsByCode = {};
  const seenIds = new Set();

  for (let i = 1; i < txData.length; i++) {
    const row = txData[i];

    const id = String(row[tx.id] || '').trim();
    const code = String(row[tx.code] || '').trim();
    const type = String(row[tx.type] || '').trim();

    if (!id && !code && !type) continue;
    if (!id || !code || !type) {
      throw new Error('Incomplete MF transaction at row ' + (i + 1));
    }

    if (seenIds.has(id)) throw new Error('Duplicate transaction ID: ' + id);
    seenIds.add(id);

    const transactionDate = parseDate(row[tx.date]);
    const allotmentDate = parseDate(row[tx.allotment]);

    if (transactionDate < BASELINE_DATE ||
        allotmentDate < BASELINE_DATE) {
      throw new Error(
        'Transaction before opening baseline at row ' + (i + 1)
      );
    }

    const amount = Number(row[tx.amount]);
    const nav = Number(row[tx.nav]);
    const units = Number(row[tx.units]);

    if (!(amount > 0) || !(nav > 0) || !(units > 0) ||
        !Number.isFinite(amount) ||
        !Number.isFinite(nav) ||
        !Number.isFinite(units)) {
      throw new Error('Invalid amount, NAV or units at row ' + (i + 1));
    }

    if (!transactionsByCode[code]) transactionsByCode[code] = [];

    transactionsByCode[code].push({
      id,
      type,
      amount,
      nav,
      units,
      transactionDate,
      allotmentDate
    });
  }

  const updates = [];
  let processed = 0;

  for (let i = 1; i < holdingData.length; i++) {
    const row = holdingData[i];
    const code = String(row[hc.code] || '').trim();
    if (!code) continue;

    const openingUnits = Number(row[hc.openingUnits]);
    const openingCost = Number(row[hc.openingCost]);
    const latestNav = Number(row[hc.nav]);
    const navDate = parseDate(row[hc.navDate]);

    if (!Number.isFinite(openingUnits) || openingUnits < 0 ||
        !Number.isFinite(openingCost) || openingCost < 0 ||
        !Number.isFinite(latestNav) || latestNav <= 0) {
      throw new Error('Invalid opening units, cost or NAV for ' + code);
    }

    const schemeTransactions = transactionsByCode[code] || [];
    schemeTransactions.sort((a, b) =>
      a.transactionDate - b.transactionDate ||
      a.allotmentDate - b.allotmentDate
    );

    // Opening position is treated as one FIFO lot.
    const lots = [];
    if (openingUnits > 0) {
      lots.push({
        units: openingUnits,
        cost: openingCost,
        date: BASELINE_DATE
      });
    }

    const cashflows = [];
    if (openingCost > 0) {
      cashflows.push({
        date: BASELINE_DATE,
        amount: -openingCost
      });
    }

    let totalInvested = openingCost;
    let realizedGain = 0;

    for (const t of schemeTransactions) {
      const isPurchase = [
        'Purchase',
        'SIP Purchase',
        'Additional Purchase',
        'Switch In',
        'Dividend Reinvestment'
      ].includes(t.type);

      const isRedemption = [
        'Redemption',
        'Switch Out'
      ].includes(t.type);

      if (!isPurchase && !isRedemption) {
        throw new Error('Unsupported transaction type: ' + t.type);
      }

      if (isPurchase) {
        lots.push({
          units: t.units,
          cost: t.amount,
          date: t.allotmentDate
        });

        totalInvested += t.amount;
        cashflows.push({
          date: t.transactionDate,
          amount: -t.amount
        });
      } else {
        let unitsToRedeem = t.units;
        let costRemoved = 0;

        while (unitsToRedeem > 0.0000001) {
          if (lots.length === 0) {
            throw new Error(
              'Redemption exceeds available FIFO units: ' + t.id
            );
          }

          const lot = lots[0];
          const usedUnits = Math.min(unitsToRedeem, lot.units);
          const unitCost = lot.cost / lot.units;
          const usedCost = usedUnits * unitCost;

          costRemoved += usedCost;
          lot.units -= usedUnits;
          lot.cost -= usedCost;
          unitsToRedeem -= usedUnits;

          if (lot.units <= 0.0000001) lots.shift();
        }

        realizedGain += t.amount - costRemoved;

        cashflows.push({
          date: t.transactionDate,
          amount: t.amount
        });
      }

      processed++;
    }

    const remainingUnits = lots.reduce((s, lot) => s + lot.units, 0);
    const remainingCost = lots.reduce((s, lot) => s + lot.cost, 0);
    const currentValue = remainingUnits * latestNav;
    const unrealizedGain = currentValue - remainingCost;
    const totalGain = realizedGain + unrealizedGain;
    const absoluteReturn = totalInvested > 0
      ? totalGain / totalInvested
      : '';

    if (currentValue > 0) {
      cashflows.push({
        date: navDate,
        amount: currentValue
      });
    }

    const annualReturn = xirr(cashflows);

    updates.push({
      rowNumber: i + 1,
      units: remainingUnits,
      value: currentValue,
      metrics: [
        totalInvested,
        remainingCost,
        realizedGain,
        unrealizedGain,
        totalGain,
        absoluteReturn,
        annualReturn,
        'Since 24-Dec-2026; FIFO'
      ]
    });
  }

  // Apply results only after all schemes and transactions pass validation.
  for (const u of updates) {
    holdingsSheet.getRange(u.rowNumber, hc.units + 1).setValue(u.units);
    holdingsSheet.getRange(u.rowNumber, hc.value + 1).setValue(u.value);

    const metricStart = col(holdingHeaders, 'Total Invested') + 1;
    holdingsSheet.getRange(u.rowNumber, metricStart, 1, 8)
      .setValues([u.metrics]);
  }

  const result = {
    transactionsProcessed: processed,
    schemesUpdated: updates.length,
    method: 'FIFO',
    performanceBasis: 'Since 24-Dec-2026',
    status: 'Success'
  };

  Logger.log(JSON.stringify(result, null, 2));
  return result;
}

/* ==========================================
   EQUITY & ETF PORTFOLIO MODULE
   Price source: Yahoo Finance chart endpoint
   Cost method: FIFO
   ========================================== */

function getEquitySheet_(name) {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sheet = ss.getSheetByName(name);
  if (!sheet) throw new Error('Missing sheet: ' + name);
  return sheet;
}

function getEquityHeaders_(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn())
    .getValues()[0].map(x => String(x).trim());

  const map = {};
  headers.forEach((h, i) => map[h] = i);
  return map;
}

function equityDate_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    const d = new Date(value);
    d.setHours(0, 0, 0, 0);
    return d;
  }

  const s = String(value || '').trim();
  if (!s) throw new Error('Missing transaction date.');

  let d;
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) {
    const p = s.split('-').map(Number);
    d = new Date(p[0], p[1] - 1, p[2]);
  } else {
    d = new Date(s);
  }

  if (isNaN(d.getTime())) throw new Error('Invalid date: ' + s);
  d.setHours(0, 0, 0, 0);
  return d;
}

function equityYahooSymbol_(exchange, symbol) {
  const ex = String(exchange).trim().toUpperCase();
  const s = String(symbol).trim().toUpperCase();

  if (!s) throw new Error('Missing equity symbol.');

  if (s.endsWith('.NS') || s.endsWith('.BO')) return s;

  if (ex === 'NSE') return s + '.NS';
  if (ex === 'BSE') return s + '.BO';

  throw new Error('Exchange must be NSE or BSE: ' + exchange);
}


/* ------------------------------------------
   1. UPDATE MARKET PRICES
   ------------------------------------------ */

function updateEquityMarketPrices() {
  const holdingsSheet = getEquitySheet_('Equity Holdings');
  const pricesSheet = getEquitySheet_('Market Prices');
  const txSheet = getEquitySheet_('Equity Transactions');

  const txData = txSheet.getDataRange().getValues();
  const txH = getEquityHeaders_(txSheet);

  const required = [
    'Exchange', 'Symbol', 'Transaction Type'
  ];
  required.forEach(h => {
    if (txH[h] === undefined) throw new Error('Missing transaction column: ' + h);
  });

  const instruments = {};

  for (let i = 1; i < txData.length; i++) {
    const row = txData[i];
    const exchange = String(row[txH['Exchange']] || '').trim().toUpperCase();
    const symbol = String(row[txH['Symbol']] || '').trim().toUpperCase();
    if (!exchange || !symbol) continue;

    instruments[exchange + '|' + symbol] = { exchange, symbol };
  }

  const priceH = getEquityHeaders_(pricesSheet);
  const priceRequired = [
    'Price Date', 'Exchange', 'Symbol',
    'Closing Price', 'Retrieved At', 'Source'
  ];
  priceRequired.forEach(h => {
    if (priceH[h] === undefined) throw new Error('Missing Market Prices column: ' + h);
  });

  const existing = pricesSheet.getDataRange().getValues();
  const existingKeys = new Set();

  for (let i = 1; i < existing.length; i++) {
    const row = existing[i];
    const date = row[priceH['Price Date']];
    const exchange = String(row[priceH['Exchange']] || '').trim().toUpperCase();
    const symbol = String(row[priceH['Symbol']] || '').trim().toUpperCase();

    if (date && exchange && symbol) {
      const d = equityDate_(date);
      existingKeys.add(
        Utilities.formatDate(d, 'Asia/Calcutta', 'yyyy-MM-dd') +
        '|' + exchange + '|' + symbol
      );
    }
  }

  const newRows = [];
  const errors = [];
  const retrievedAt = new Date();

  Object.keys(instruments).forEach(key => {
    const item = instruments[key];

    try {
      const yahooSymbol = equityYahooSymbol_(item.exchange, item.symbol);
      const url =
        'https://query1.finance.yahoo.com/v8/finance/chart/' +
        encodeURIComponent(yahooSymbol) +
        '?range=5d&interval=1d';

      const response = UrlFetchApp.fetch(url, {
        muteHttpExceptions: true,
        headers: { 'User-Agent': 'Mozilla/5.0' }
      });

      if (response.getResponseCode() !== 200) {
        throw new Error('Yahoo response: ' + response.getResponseCode());
      }

      const json = JSON.parse(response.getContentText());
      const result = json.chart && json.chart.result &&
        json.chart.result[0];

      if (!result || !result.timestamp || !result.indicators ||
          !result.indicators.quote || !result.indicators.quote[0]) {
        throw new Error('No price data returned.');
      }

      const timestamps = result.timestamp;
      const closes = result.indicators.quote[0].close;

      let latest = null;

      for (let j = timestamps.length - 1; j >= 0; j--) {
        const close = closes[j];
        if (close !== null && close !== undefined &&
            Number.isFinite(Number(close)) && Number(close) > 0) {
          latest = {
            date: new Date(timestamps[j] * 1000),
            close: Number(close)
          };
          break;
        }
      }

      if (!latest) throw new Error('No valid closing price.');

      latest.date.setHours(0, 0, 0, 0);

      const dateKey = Utilities.formatDate(
        latest.date, 'Asia/Calcutta', 'yyyy-MM-dd'
      ) + '|' + item.exchange + '|' + item.symbol;

      if (!existingKeys.has(dateKey)) {
        newRows.push([
          latest.date,
          item.exchange,
          item.symbol,
          latest.close,
          retrievedAt,
          'Yahoo Finance'
        ]);
        existingKeys.add(dateKey);
      }

    } catch (err) {
      errors.push(item.exchange + ':' + item.symbol + ' - ' + err.message);
    }
  });

  if (newRows.length) {
    pricesSheet.getRange(
      pricesSheet.getLastRow() + 1, 1, newRows.length, 6
    ).setValues(newRows);
  }

  const result = {
    instrumentsFound: Object.keys(instruments).length,
    priceRecordsAdded: newRows.length,
    errors: errors
  };

  Logger.log(JSON.stringify(result, null, 2));

  if (errors.length) {
    throw new Error('Some market prices could not be updated. See execution log.');
  }

  rebuildEquityPortfolioFromTransactions();
  return result;
}


/* ------------------------------------------
   2. REBUILD EQUITY HOLDINGS & FIFO RETURNS
   ------------------------------------------ */

function rebuildEquityPortfolioFromTransactions() {
  const txSheet = getEquitySheet_('Equity Transactions');
  const holdingsSheet = getEquitySheet_('Equity Holdings');
  const pricesSheet = getEquitySheet_('Market Prices');

  const txData = txSheet.getDataRange().getValues();
  const txH = getEquityHeaders_(txSheet);

  const holdingH = getEquityHeaders_(holdingsSheet);
  const priceH = getEquityHeaders_(pricesSheet);

  const txRequired = [
    'Equity Transaction ID', 'Transaction Date', 'Exchange',
    'Symbol', 'Instrument Name', 'Transaction Type',
    'Quantity', 'Price', 'Charges', 'Net Amount'
  ];

  txRequired.forEach(h => {
    if (txH[h] === undefined) throw new Error('Missing transaction column: ' + h);
  });

  const holdingRequired = [
    'Holding ID', 'Exchange', 'Symbol', 'Instrument Name',
    'Quantity', 'Average Cost', 'Acquisition Date',
    'Latest Close', 'Price Date', 'Market Value', 'Notes',
    'Opening Quantity', 'Opening Cost Basis', 'Total Buy Cost',
    'Remaining Cost Basis', 'Realized Gain/Loss',
    'Unrealized Gain/Loss', 'Total Gain/Loss',
    'Absolute Return', 'XIRR', 'Price Source', 'Performance Basis'
  ];

  holdingRequired.forEach(h => {
    if (holdingH[h] === undefined) throw new Error('Missing holdings column: ' + h);
  });

  const priceRequired = [
    'Price Date', 'Exchange', 'Symbol', 'Closing Price', 'Source'
  ];
  priceRequired.forEach(h => {
    if (priceH[h] === undefined) throw new Error('Missing price column: ' + h);
  });

  // Get latest available price for each instrument.
  const priceData = pricesSheet.getDataRange().getValues();
  const latestPrices = {};

  for (let i = 1; i < priceData.length; i++) {
    const row = priceData[i];
    const exchange = String(row[priceH['Exchange']] || '').trim().toUpperCase();
    const symbol = String(row[priceH['Symbol']] || '').trim().toUpperCase();
    const price = Number(row[priceH['Closing Price']]);
    if (!exchange || !symbol || !(price > 0)) continue;

    const key = exchange + '|' + symbol;
    const date = equityDate_(row[priceH['Price Date']]);

    if (!latestPrices[key] || date > latestPrices[key].date) {
      latestPrices[key] = {
        date: date,
        price: price,
        source: row[priceH['Source']] || ''
      };
    }
  }

  const groups = {};
  const seenIds = new Set();

  for (let i = 1; i < txData.length; i++) {
    const row = txData[i];
    const id = String(row[txH['Equity Transaction ID']] || '').trim();
    const symbol = String(row[txH['Symbol']] || '').trim().toUpperCase();

    if (!id && !symbol) continue;
    if (!id || !symbol) throw new Error('Incomplete transaction at row ' + (i + 1));
    if (seenIds.has(id)) throw new Error('Duplicate transaction ID: ' + id);
    seenIds.add(id);

    const exchange = String(row[txH['Exchange']] || '').trim().toUpperCase();
    const name = String(row[txH['Instrument Name']] || '').trim();
    const type = String(row[txH['Transaction Type']] || '').trim();
    const date = equityDate_(row[txH['Transaction Date']]);
    const quantity = Number(row[txH['Quantity']]);
    const price = Number(row[txH['Price']]);
    const charges = Number(row[txH['Charges']] || 0);

    if (!exchange || !name || !(quantity > 0) ||
        !(price > 0) || charges < 0 ||
        !Number.isFinite(quantity) ||
        !Number.isFinite(price) ||
        !Number.isFinite(charges)) {
      throw new Error('Invalid transaction data at row ' + (i + 1));
    }

    const key = exchange + '|' + symbol;
    if (!groups[key]) groups[key] = {
      exchange, symbol, name, transactions: []
    };

    if (groups[key].name !== name) {
      throw new Error('Instrument name mismatch for ' + key);
    }

    let netAmount = Number(row[txH['Net Amount']]);
    if (!(netAmount > 0)) {
      netAmount = quantity * price +
        (type === 'Sell' ? -charges : charges);
    }

    if (type !== 'Buy' && type !== 'Additional Buy' && type !== 'Sell') {
      throw new Error('Transaction type must be Buy, Additional Buy or Sell at row ' + (i + 1));
    }

    groups[key].transactions.push({
      id, date, type, quantity, price, charges, netAmount
    });
  }

  const output = [];

  function calculateXIRR(flows) {
    if (flows.length < 2 ||
        !flows.some(x => x.amount < 0) ||
        !flows.some(x => x.amount > 0)) return '';

    const first = Math.min(...flows.map(x => x.date.getTime()));

    function npv(rate) {
      return flows.reduce((sum, f) => {
        const years = (f.date.getTime() - first) / 31536000000;
        return sum + f.amount / Math.pow(1 + rate, years);
      }, 0);
    }

    function derivative(rate) {
      return flows.reduce((sum, f) => {
        const years = (f.date.getTime() - first) / 31536000000;
        return years === 0 ? sum :
          sum - years * f.amount / Math.pow(1 + rate, years + 1);
      }, 0);
    }

    let rate = 0.1;
    for (let i = 0; i < 100; i++) {
      const v = npv(rate);
      const d = derivative(rate);
      if (!Number.isFinite(v) || !Number.isFinite(d) || Math.abs(d) < 1e-12) break;
      const next = rate - v / d;
      if (!Number.isFinite(next) || next <= -0.9999 || next > 100) break;
      if (Math.abs(next - rate) < 1e-8) return next;
      rate = next;
    }
    return '';
  }

  Object.keys(groups).forEach(key => {
    const g = groups[key];
    g.transactions.sort((a, b) => a.date - b.date);

    const lots = [];
    const cashflows = [];
    let totalBuyCost = 0;
    let realized = 0;
    let firstBuyDate = '';

    g.transactions.forEach(t => {
      if (t.type === 'Buy' || t.type === 'Additional Buy') {
        const cost = t.netAmount;
        lots.push({ quantity: t.quantity, cost: cost });
        totalBuyCost += cost;
        cashflows.push({ date: t.date, amount: -cost });
        if (!firstBuyDate) firstBuyDate = t.date;
      } else {
        let remaining = t.quantity;
        let costRemoved = 0;

        while (remaining > 0.0000001) {
          if (!lots.length) {
            throw new Error('Sell quantity exceeds available FIFO holdings: ' + t.id);
          }

          const lot = lots[0];
          const used = Math.min(remaining, lot.quantity);
          const unitCost = lot.cost / lot.quantity;
          const usedCost = used * unitCost;

          costRemoved += usedCost;
          lot.quantity -= used;
          lot.cost -= usedCost;
          remaining -= used;

          if (lot.quantity <= 0.0000001) lots.shift();
        }

        realized += t.netAmount - costRemoved;
        cashflows.push({ date: t.date, amount: t.netAmount });
      }
    });

    const quantity = lots.reduce((s, lot) => s + lot.quantity, 0);
    const remainingCost = lots.reduce((s, lot) => s + lot.cost, 0);
    const averageCost = quantity > 0 ? remainingCost / quantity : 0;

    const price = latestPrices[key] || null;
    const latestClose = price ? price.price : '';
    const priceDate = price ? price.date : '';
    const marketValue = price && quantity > 0 ? quantity * price.price : 0;

    const unrealized = marketValue - remainingCost;
    const totalGain = realized + unrealized;
    const absoluteReturn = totalBuyCost > 0 ? totalGain / totalBuyCost : '';

    if (marketValue > 0 && priceDate) {
      cashflows.push({ date: priceDate, amount: marketValue });
    }

    const xirr = calculateXIRR(cashflows);

    output.push([
      'EQ-' + g.exchange + '-' + g.symbol,
      g.exchange,
      g.symbol,
      g.name,
      quantity,
      averageCost,
      firstBuyDate || '',
      latestClose,
      priceDate,
      marketValue,
      '',
      0,
      0,
      totalBuyCost,
      remainingCost,
      realized,
      unrealized,
      totalGain,
      absoluteReturn,
      xirr,
      price ? price.source : 'Awaiting market price',
      'FIFO; based on recorded transactions'
    ]);
  });

  // Rebuild the generated holdings table only after validation.
  const lastRow = holdingsSheet.getLastRow();
  if (lastRow > 1) {
    holdingsSheet.getRange(2, 1, lastRow - 1, holdingH['Performance Basis'] + 1)
      .clearContent();
  }

  if (output.length) {
    holdingsSheet.getRange(
      2, 1, output.length, output[0].length
    ).setValues(output);
  }

  const result = {
    instruments: output.length,
    transactionsProcessed: seenIds.size,
    costMethod: 'FIFO',
    status: 'Success'
  };

  Logger.log(JSON.stringify(result, null, 2));
  return result;
}


/* ------------------------------------------
   3. CREATE DAILY PRICE UPDATE TRIGGER
   ------------------------------------------ */

function createDailyEquityPriceTrigger() {
  const functionName = 'updateEquityMarketPrices';

  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === functionName) {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger(functionName)
    .timeBased()
    .everyDays(1)
    .atHour(17)
    .nearMinute(30)
    .create();

  Logger.log('Daily equity price trigger created.');
  Logger.log('Schedule: Approximately 5:30 PM IST.');
}

/**
 * Reconciles the EPF balance from the opening snapshot and
 * actual transactions entered in the EPF Transactions sheet.
 *
 * EPS is tracked separately and is never included in EPF assets.
 */
function rebuildEPFRegister() {
  const ss = getDatabase();
  const register = ss.getSheetByName('EPF Register');
  const ledger = ss.getSheetByName('EPF Transactions');

  if (!register || !ledger) {
    throw new Error('EPF Register or EPF Transactions sheet not found.');
  }

  const registerData = register.getDataRange().getValues();

  if (registerData.length < 2) {
    throw new Error('EPF Register must contain an opening snapshot in row 2.');
  }

  const registerHeaders = registerData[0];
  const openingRow = registerData[1];

  const openingIndex = registerHeaders.indexOf('Opening EPF Balance');
  const effectiveDateIndex = registerHeaders.indexOf('Effective Date');

  if (openingIndex === -1 || effectiveDateIndex === -1) {
    throw new Error('Required opening balance or effective date column is missing.');
  }

  const openingBalance = Number(openingRow[openingIndex]) || 0;
  const effectiveDate = new Date(openingRow[effectiveDateIndex]);

  if (!Number.isFinite(openingBalance) || isNaN(effectiveDate.getTime())) {
    throw new Error('Invalid opening EPF balance or effective date.');
  }

  const data = ledger.getDataRange().getValues();

  if (data.length < 1) {
    throw new Error('EPF Transactions headers are missing.');
  }

  const headers = data[0];
  const col = {};

  headers.forEach((header, index) => {
    col[String(header).trim()] = index;
  });

  const requiredHeaders = [
    'Transaction Date',
    'Employee Contribution',
    'Employer EPF Contribution',
    'EPS Contribution (Separate)',
    'Interest Credited',
    'Withdrawal',
    'Transfer In',
    'Transfer Out'
  ];

  requiredHeaders.forEach(header => {
    if (col[header] === undefined) {
      throw new Error('Missing EPF Transactions column: ' + header);
    }
  });

  const totals = {
    employee: 0,
    employer: 0,
    eps: 0,
    interest: 0,
    withdrawals: 0,
    transferIn: 0,
    transferOut: 0,
    rows: 0
  };

  for (let i = 1; i < data.length; i++) {
    const row = data[i];

    if (row.every(value => value === '' || value === null)) {
      continue;
    }

    const transactionDate = new Date(row[col['Transaction Date']]);

    if (isNaN(transactionDate.getTime())) {
      throw new Error('Invalid transaction date in EPF Transactions row ' + (i + 1));
    }

    if (transactionDate < effectiveDate) {
      throw new Error(
        'Transaction in row ' + (i + 1) +
        ' is earlier than the opening snapshot. Check the date.'
      );
    }

    function amount(header) {
      const value = row[col[header]];
      if (value === '' || value === null) return 0;

      const number = Number(value);

      if (!Number.isFinite(number) || number < 0) {
        throw new Error(
          'Invalid amount in column "' + header +
          '", row ' + (i + 1)
        );
      }

      return number;
    }

    totals.employee += amount('Employee Contribution');
    totals.employer += amount('Employer EPF Contribution');
    totals.eps += amount('EPS Contribution (Separate)');
    totals.interest += amount('Interest Credited');
    totals.withdrawals += amount('Withdrawal');
    totals.transferIn += amount('Transfer In');
    totals.transferOut += amount('Transfer Out');

    totals.rows++;
  }

  const netTransfers = totals.transferIn - totals.transferOut;

  const currentBalance =
    openingBalance +
    totals.employee +
    totals.employer +
    totals.interest +
    netTransfers -
    totals.withdrawals;

  if (currentBalance < -0.01) {
    throw new Error('Calculated EPF balance is negative. Check the ledger.');
  }

  // Update the existing Closing EPF Balance field.
  const closingIndex = registerHeaders.indexOf('Closing EPF Balance');

  if (closingIndex !== -1) {
    register.getRange(2, closingIndex + 1).setValue(currentBalance);
  }

  // Update the new summary fields J:Q.
  register.getRange(2, 10, 1, 8).setValues([[
    currentBalance,
    totals.employee,
    totals.employer,
    totals.interest,
    totals.withdrawals,
    netTransfers,
    totals.eps,
    new Date()
  ]]);

  return {
    openingBalance: openingBalance,
    employeeContributions: totals.employee,
    employerEPFContributions: totals.employer,
    interestCredited: totals.interest,
    withdrawals: totals.withdrawals,
    netTransfers: netTransfers,
    epsContributions: totals.eps,
    currentEPFBalance: currentBalance,
    ledgerRowsProcessed: totals.rows,
    status: 'Success'
  };
}


/**
 * Test function. Does not add or modify transactions.
 */
function testEPFReconciliation() {
  return rebuildEPFRegister();
}

/***************************************************************
 * AUTOMATIC PAYROLL AND LOAN EMI PROCESSING
 *
 * Reads imported transactions from the Personal Finance Database.
 * Does not modify the original Expense Tracker.
 *
 * EPF:
 * Employee contribution       = ₹14,001
 * Employer EPF contribution   = ₹11,918
 * EPS contribution            = ₹2,083
 *
 * Total EPF account addition  = ₹25,919
 * Total including EPS         = ₹28,002
 *
 * Loans:
 * Car Loan                    = ₹29,170
 * Personal Loan               = ₹17,315
 * Education Loan              = ₹10,059
 *
 * IMPORTANT:
 * Do not call generateLoanSchedule() after payments have been
 * marked Paid. It rebuilds the schedule.
 ***************************************************************/


const PAYROLL_CONFIG = {
  EMPLOYEE_EPF: 14001,
  EMPLOYER_EPF: 11918,
  EPS: 2083,

  AMOUNT_TOLERANCE: 1,

  EARLY_PAYMENT_DAYS: 15,
  LATE_PAYMENT_DAYS: 45,

  TRIGGER_FUNCTION: 'processPayrollAndLoanTransactions'
};


/**
 * Main function.
 * Imports new Expense Tracker transactions and processes
 * salary and loan EMI transactions.
 */
function processPayrollAndLoanTransactions() {

  const lock = LockService.getScriptLock();

  if (!lock.tryLock(30000)) {
    throw new Error(
      'Another payroll/loan sync is already running.'
    );
  }

  try {

    Logger.log('Starting payroll and loan automation.');

    // Step 1: Import new transactions from Expense Tracker.
    const importResult = syncExpenseTrackerTransactionsCore_();

    Logger.log(
      'Expense Tracker sync completed: ' +
      JSON.stringify(importResult)
    );

    const ss = getDatabase();

    const transactionSheet = ss.getSheetByName('Transactions');
    const epfSheet = ss.getSheetByName('EPF Transactions');
    const loanSheet = ss.getSheetByName('Loan Schedule');
    const liabilitySheet = ss.getSheetByName('Liability Register');

    if (
      !transactionSheet ||
      !epfSheet ||
      !loanSheet ||
      !liabilitySheet
    ) {
      throw new Error('One or more required sheets are missing.');
    }

    const transactions = transactionSheet.getDataRange().getValues();
    const epfData = epfSheet.getDataRange().getValues();
    const loanData = loanSheet.getDataRange().getValues();
    const liabilityData = liabilitySheet.getDataRange().getValues();

    if (transactions.length < 2) {
      Logger.log('No imported transactions found.');
      return {
        status: 'Success',
        message: 'No transactions available.'
      };
    }

    const txHeaders = transactions[0];
    const epfHeaders = epfData[0];
    const loanHeaders = loanData[0];
    const liabilityHeaders = liabilityData[0];

    const txCol = payrollHeaderMap_(txHeaders);
    const epfCol = payrollHeaderMap_(epfHeaders);
    const loanCol = payrollHeaderMap_(loanHeaders);
    const liabilityCol = payrollHeaderMap_(liabilityHeaders);

    payrollRequireHeaders_(txCol, [
      'Transaction ID',
      'Date',
      'Description',
      'Amount',
      'Financial Type'
    ], 'Transactions');

    payrollRequireHeaders_(epfCol, [
      'Transaction Date',
      'Employee Contribution',
      'Employer EPF Contribution',
      'EPS Contribution (Separate)',
      'Source / Reference'
    ], 'EPF Transactions');

    payrollRequireHeaders_(loanCol, [
      'Loan ID',
      'Due Date',
      'Opening Principal',
      'EMI',
      'Interest Component',
      'Principal Component',
      'Closing Principal',
      'Payment Status',
      'Source Transaction ID',
      'Actual Payment Date',
      'Actual EMI Paid',
      'Actual Interest Paid',
      'Actual Principal Paid'
    ], 'Loan Schedule');

    payrollRequireHeaders_(liabilityCol, [
      'Liability ID',
      'Liability Type',
      'Current Principal',
      'EMI',
      'Remaining Tenure (Months)'
    ], 'Liability Register');


    // Existing EPF source references.
    const existingEPFReferences = new Set();

    for (let i = 1; i < epfData.length; i++) {

      const reference = String(
        epfData[i][epfCol['Source / Reference']] || ''
      ).trim();

      if (reference) {
        existingEPFReferences.add(reference);
      }
    }


    // Existing loan source references.
    const existingLoanReferences = new Set();

    for (let i = 1; i < loanData.length; i++) {

      const reference = String(
        loanData[i][loanCol['Source Transaction ID']] || ''
      ).trim();

      if (reference) {
        existingLoanReferences.add(reference);
      }
    }


    // Opening EPF date.
    const epfRegister = ss.getSheetByName('EPF Register');

    if (!epfRegister) {
      throw new Error('EPF Register sheet not found.');
    }

    const registerData = epfRegister.getDataRange().getValues();
    const registerHeaders = registerData[0];

    const openingDateIndex =
      payrollHeaderMap_(registerHeaders)['Effective Date'];

    const openingDate = payrollDate_(
      registerData[1][openingDateIndex]
    );

    if (!openingDate) {
      throw new Error('Invalid EPF opening date.');
    }


    const results = {
      importedTransactions: Math.max(0, transactions.length - 1),
      salaryEPFRowsAdded: 0,
      loanInstalmentsMarkedPaid: 0,
      unmatchedLoanTransactions: 0,
      historicalLoanTransactionsIgnored: 0,
      duplicateSkips: 0,
      ignoredSalaryTransactions: 0,
      warnings: []
    };


    // Prepare new EPF ledger rows.
    const newEPFRows = [];


    // Process imported transactions.
    for (let i = 1; i < transactions.length; i++) {

      const row = transactions[i];

      const transactionId = String(
        row[txCol['Transaction ID']] || ''
      ).trim();

      if (!transactionId) {
        continue;
      }

      const description = String(
        row[txCol['Description']] || ''
      ).trim();

      const financialType = payrollNormalize_(
        row[txCol['Financial Type']]
      );

      const amount = Number(row[txCol['Amount']]);

      const transactionDate = payrollDate_(
        row[txCol['Date']]
      );

      if (
        !transactionDate ||
        !Number.isFinite(amount) ||
        amount <= 0
      ) {
        results.warnings.push(
          'Invalid transaction data: ' + transactionId
        );
        continue;
      }


      /*******************************************************
       * SALARY DETECTION AND EPF ENTRY
       *******************************************************/

      const isSalary =
        financialType === 'salary' &&
        ['salary', 'salary in'].includes(
          payrollNormalize_(description)
        );

      if (isSalary) {

        if (existingEPFReferences.has(transactionId)) {
          results.duplicateSkips++;
          continue;
        }

        // Do not create EPF entries for salary transactions
        // before the opening EPF balance date.
        if (transactionDate < openingDate) {
          results.ignoredSalaryTransactions++;
          continue;
        }

        const financialYear = payrollFinancialYear_(
          transactionDate
        );

        const newRow = new Array(epfHeaders.length).fill('');

        newRow[epfCol['Transaction Date']] = transactionDate;
        newRow[epfCol['Financial Year']] = financialYear;

        if (epfCol['Transaction Type'] !== undefined) {
          newRow[epfCol['Transaction Type']] =
            'Monthly Salary Contribution';
        }

        newRow[epfCol['Employee Contribution']] =
          PAYROLL_CONFIG.EMPLOYEE_EPF;

        newRow[epfCol['Employer EPF Contribution']] =
          PAYROLL_CONFIG.EMPLOYER_EPF;

        newRow[epfCol['EPS Contribution (Separate)']] =
          PAYROLL_CONFIG.EPS;

        newRow[epfCol['Interest Credited']] = 0;
        newRow[epfCol['Withdrawal']] = 0;
        newRow[epfCol['Transfer In']] = 0;
        newRow[epfCol['Transfer Out']] = 0;

        if (epfCol['EPF Transaction ID'] !== undefined) {
          newRow[epfCol['EPF Transaction ID']] =
            'EPF-' + transactionId;
        }

        newRow[epfCol['Source / Reference']] = transactionId;

        if (epfCol['Notes'] !== undefined) {
          newRow[epfCol['Notes']] =
            'Automatically generated from salary transaction ' +
            transactionId;
        }

        newEPFRows.push(newRow);

        existingEPFReferences.add(transactionId);

        results.salaryEPFRowsAdded++;

        continue;
      }


      /*******************************************************
       * LOAN EMI DETECTION
       *******************************************************/

      if (financialType !== 'loan emi') {
        continue;
      }

      if (existingLoanReferences.has(transactionId)) {
        results.duplicateSkips++;
        continue;
      }

      // Loan identity is determined by the EMI amount only.
      // Descriptions are manually entered and are not reliable identifiers.
      const matchedLiability = payrollMatchLoan_(
        amount,
        liabilityData,
        liabilityCol
      );

      if (!matchedLiability) {

        results.unmatchedLoanTransactions++;

        results.warnings.push(
          'Loan EMI amount did not uniquely match a Liability Register EMI: ' +
          transactionId +
          ' | ₹' + amount +
          '. Check for missing or duplicate EMI amounts.'
        );

        continue;
      }


      // Find the earliest projected instalment for this loan.
      let matchedScheduleRow = -1;
      let earliestDueDate = null;

      let firstProjectedDueDate = null;

      for (let j = 1; j < loanData.length; j++) {

        const scheduleRow = loanData[j];

        const scheduleLoanId = String(
          scheduleRow[loanCol['Loan ID']] || ''
        ).trim();

        const paymentStatus = payrollNormalize_(
          scheduleRow[loanCol['Payment Status']]
        );

        if (
          scheduleLoanId === matchedLiability.id &&
          paymentStatus === 'projected'
        ) {
          const dueDate = payrollDate_(
            scheduleRow[loanCol['Due Date']]
          );

          if (
            dueDate &&
            (!firstProjectedDueDate || dueDate < firstProjectedDueDate)
          ) {
            firstProjectedDueDate = dueDate;
          }
        }
      }

      // Ignore historical EMI transactions that predate the
      // payment window of the first projected instalment.
      if (firstProjectedDueDate) {

        const earliestRecognisableDate = new Date(firstProjectedDueDate);

        earliestRecognisableDate.setDate(
          earliestRecognisableDate.getDate() -
          PAYROLL_CONFIG.EARLY_PAYMENT_DAYS
        );

        if (transactionDate < earliestRecognisableDate) {
          results.historicalLoanTransactionsIgnored++;
          continue;
        }
      }

      for (let j = 1; j < loanData.length; j++) {

        const scheduleRow = loanData[j];

        const scheduleLoanId = String(
          scheduleRow[loanCol['Loan ID']] || ''
        ).trim();

        const paymentStatus = payrollNormalize_(
          scheduleRow[loanCol['Payment Status']]
        );

        if (
          scheduleLoanId !== matchedLiability.id ||
          paymentStatus !== 'projected'
        ) {
          continue;
        }

        const scheduledEMI = Number(
          scheduleRow[loanCol['EMI']]
        );

        if (
          !Number.isFinite(scheduledEMI) ||
          Math.abs(scheduledEMI - amount) >
            PAYROLL_CONFIG.AMOUNT_TOLERANCE
        ) {
          continue;
        }

        const dueDate = payrollDate_(
          scheduleRow[loanCol['Due Date']]
        );

        if (!dueDate) {
          continue;
        }

        const earliestAllowed = new Date(dueDate);
        earliestAllowed.setDate(
          earliestAllowed.getDate() -
          PAYROLL_CONFIG.EARLY_PAYMENT_DAYS
        );

        const latestAllowed = new Date(dueDate);
        latestAllowed.setDate(
          latestAllowed.getDate() +
          PAYROLL_CONFIG.LATE_PAYMENT_DAYS
        );

        if (
          transactionDate < earliestAllowed ||
          transactionDate > latestAllowed
        ) {
          continue;
        }

        if (
          !earliestDueDate ||
          dueDate < earliestDueDate
        ) {
          earliestDueDate = dueDate;
          matchedScheduleRow = j;
        }
      }


      if (matchedScheduleRow === -1) {

        results.unmatchedLoanTransactions++;

        results.warnings.push(
          'No eligible projected instalment for ' +
          transactionId +
          ' (' + matchedLiability.name + ')'
        );

        continue;
      }


      // Calculate the actual payment split using the scheduled interest
      // for the matched instalment. The actual amount is used for principal.
      const sheetRowNumber = matchedScheduleRow + 1;
      const openingPrincipal = Number(
        loanData[matchedScheduleRow][loanCol['Opening Principal']]
      );
      const scheduledInterest = Number(
        loanData[matchedScheduleRow][loanCol['Interest Component']]
      );
      const actualPrincipal = Math.round(
        (amount - scheduledInterest) * 100
      ) / 100;

      if (
        !Number.isFinite(openingPrincipal) ||
        !Number.isFinite(scheduledInterest) ||
        actualPrincipal < 0
      ) {
        throw new Error(
          'Invalid EMI split for ' + matchedLiability.name +
          ' / ' + transactionId
        );
      }

      const closingPrincipal = Math.max(
        0,
        Math.round((openingPrincipal - actualPrincipal) * 100) / 100
      );

      // Record actual payment details in the existing schedule columns.
      const actualFields = [
        [loanCol['Payment Status'] + 1, 'Paid'],
        [loanCol['Source Transaction ID'] + 1, transactionId],
        [loanCol['Actual Payment Date'] + 1, transactionDate],
        [loanCol['Actual EMI Paid'] + 1, amount],
        [loanCol['Actual Interest Paid'] + 1, scheduledInterest],
        [loanCol['Actual Principal Paid'] + 1, actualPrincipal],
        [loanCol['Closing Principal'] + 1, closingPrincipal]
      ];

      actualFields.forEach(([column, value]) => {
        loanSheet.getRange(sheetRowNumber, column).setValue(value);
      });

      // Update in-memory row so duplicate or same-run transactions cannot
      // settle this instalment again.
      loanData[matchedScheduleRow][loanCol['Payment Status']] = 'Paid';
      loanData[matchedScheduleRow][loanCol['Source Transaction ID']] = transactionId;
      loanData[matchedScheduleRow][loanCol['Actual Payment Date']] = transactionDate;
      loanData[matchedScheduleRow][loanCol['Actual EMI Paid']] = amount;
      loanData[matchedScheduleRow][loanCol['Actual Interest Paid']] = scheduledInterest;
      loanData[matchedScheduleRow][loanCol['Actual Principal Paid']] = actualPrincipal;
      loanData[matchedScheduleRow][loanCol['Closing Principal']] = closingPrincipal;

      // Recalculate later projected instalments from the updated balance.
      // This prevents future EMIs from using the old opening principal.
      const rawRate = Number(
        liabilityData[matchedLiability.rowIndex][liabilityCol['Interest Rate']]
      ) || 0;
      const annualRate = rawRate > 1 ? rawRate / 100 : rawRate;
      const monthlyRate = annualRate / 12;
      const standardEMI = Number(
        liabilityData[matchedLiability.rowIndex][liabilityCol['EMI']]
      ) || amount;

      let projectedPrincipal = closingPrincipal;
      let remainingProjectedCount = 0;

      for (let j = matchedScheduleRow + 1; j < loanData.length; j++) {
        const futureRow = loanData[j];
        if (
          String(futureRow[loanCol['Loan ID']] || '').trim() !== matchedLiability.id ||
          payrollNormalize_(futureRow[loanCol['Payment Status']]) !== 'projected'
        ) continue;

        const interest = Math.round(projectedPrincipal * monthlyRate * 100) / 100;
        const amountDue = Math.round((projectedPrincipal + interest) * 100) / 100;
        const futureEMI = Math.min(standardEMI, amountDue);
        const principalComponent = Math.round((futureEMI - interest) * 100) / 100;
        const futureClosing = Math.max(
          0,
          Math.round((projectedPrincipal - principalComponent) * 100) / 100
        );

        const values = [
          projectedPrincipal,
          futureEMI,
          interest,
          principalComponent,
          futureClosing
        ];
        loanSheet.getRange(j + 1, loanCol['Opening Principal'] + 1, 1, 5)
          .setValues([values]);

        futureRow[loanCol['Opening Principal']] = projectedPrincipal;
        futureRow[loanCol['EMI']] = futureEMI;
        futureRow[loanCol['Interest Component']] = interest;
        futureRow[loanCol['Principal Component']] = principalComponent;
        futureRow[loanCol['Closing Principal']] = futureClosing;

        projectedPrincipal = futureClosing;
        remainingProjectedCount++;
        if (projectedPrincipal <= 0) break;
      }

      // Update the liability register to the actual closing principal.
      const liabilityRowNumber = matchedLiability.rowIndex + 1;
      const updatedTenure = remainingProjectedCount;

      liabilitySheet.getRange(
        liabilityRowNumber,
        liabilityCol['Current Principal'] + 1
      ).setValue(closingPrincipal);
      liabilitySheet.getRange(
        liabilityRowNumber,
        liabilityCol['Remaining Tenure (Months)'] + 1
      ).setValue(updatedTenure);

      if (liabilityCol['As Of Date'] !== undefined) {
        liabilitySheet.getRange(
          liabilityRowNumber,
          liabilityCol['As Of Date'] + 1
        ).setValue(transactionDate);
      }

      liabilityData[matchedLiability.rowIndex][liabilityCol['Current Principal']] = closingPrincipal;
      liabilityData[matchedLiability.rowIndex][liabilityCol['Remaining Tenure (Months)']] = updatedTenure;
      if (liabilityCol['As Of Date'] !== undefined) {
        liabilityData[matchedLiability.rowIndex][liabilityCol['As Of Date']] = transactionDate;
      }

      if (liabilityCol['Notes'] !== undefined) {
        const oldNote = String(
          liabilityData[matchedLiability.rowIndex][liabilityCol['Notes']] || ''
        );
        const updatedNote = oldNote + ' | EMI payment recorded: ' + transactionId;
        liabilitySheet.getRange(
          liabilityRowNumber,
          liabilityCol['Notes'] + 1
        ).setValue(updatedNote);
        liabilityData[matchedLiability.rowIndex][liabilityCol['Notes']] = updatedNote;
      }

      existingLoanReferences.add(transactionId);
      results.loanInstalmentsMarkedPaid++;
    }


    // Append EPF transactions in one batch.
    if (newEPFRows.length > 0) {

      const startRow = epfSheet.getLastRow() + 1;

      epfSheet.getRange(
        startRow,
        1,
        newEPFRows.length,
        epfHeaders.length
      ).setValues(newEPFRows);
    }


    // Reconcile EPF balance after adding salary entries.
    if (results.salaryEPFRowsAdded > 0) {
      const epfResult = rebuildEPFRegister();
      results.epfReconciliation = epfResult;
    }

    Logger.log(
      'Payroll and loan processing completed: ' +
      JSON.stringify(results)
    );

    return results;

  } catch (error) {

    Logger.log(
      'PAYROLL/LOAN AUTOMATION ERROR: ' + error.message
    );

    throw error;

  } finally {

    lock.releaseLock();

  }
}


/**
 * Matches an EMI transaction to a liability.
 *
 * Requires both:
 * 1. EMI amount match within tolerance.
 * 2. Description match against loan name.
 */
function payrollMatchLoan_(
  amount,
  liabilityData,
  liabilityCol
) {
  const matches = [];

  for (let i = 1; i < liabilityData.length; i++) {
    const row = liabilityData[i];
    const loanName = String(
      row[liabilityCol['Liability Type']] || ''
    ).trim();
    const loanId = String(
      row[liabilityCol['Liability ID']] || ''
    ).trim();
    const emi = Number(row[liabilityCol['EMI']]);

    if (
      !loanId ||
      !loanName ||
      !Number.isFinite(emi) ||
      emi <= 0
    ) continue;

    if (
      Math.abs(Number(amount) - emi) <=
      PAYROLL_CONFIG.AMOUNT_TOLERANCE
    ) {
      matches.push({
        id: loanId,
        name: loanName,
        emi: emi,
        rowIndex: i
      });
    }
  }

  // An amount must identify exactly one loan. If two loans share the same
  // EMI amount, leave the transaction unmatched instead of guessing.
  return matches.length === 1 ? matches[0] : null;
}


/**
 * Creates a header-to-index mapping.
 */
function payrollHeaderMap_(headers) {

  const map = {};

  headers.forEach((header, index) => {

    const key = String(header || '').trim();

    if (key) {
      map[key] = index;
    }
  });

  return map;
}


/**
 * Checks required columns.
 */
function payrollRequireHeaders_(
  map,
  required,
  sheetName
) {

  const missing = required.filter(
    header => map[header] === undefined
  );

  if (missing.length > 0) {

    throw new Error(
      sheetName +
      ' is missing required columns: ' +
      missing.join(', ')
    );
  }
}


/**
 * Normalizes text for matching.
 */
function payrollNormalize_(value) {

  return String(value || '')
    .trim()
    .toLowerCase()
    .replace(/\s+/g, ' ');
}


/**
 * Converts Google Sheets date values.
 * Supports Date objects and spreadsheet serial numbers.
 */
function payrollDate_(value) {

  if (value instanceof Date) {

    if (isNaN(value.getTime())) return null;

    return new Date(
      value.getFullYear(),
      value.getMonth(),
      value.getDate()
    );
  }

  if (typeof value === 'number' && Number.isFinite(value)) {

    const date = new Date(
      Date.UTC(1899, 11, 30) +
      value * 24 * 60 * 60 * 1000
    );

    return new Date(
      date.getUTCFullYear(),
      date.getUTCMonth(),
      date.getUTCDate()
    );
  }

  if (typeof value === 'string' && value.trim()) {

    const parsed = new Date(value);

    if (isNaN(parsed.getTime())) return null;

    return new Date(
      parsed.getFullYear(),
      parsed.getMonth(),
      parsed.getDate()
    );
  }

  return null;
}


/**
 * Determines Indian financial year.
 */
function payrollFinancialYear_(date) {

  const year = date.getFullYear();

  const startYear =
    date.getMonth() >= 3 ? year : year - 1;

  return 'FY ' +
    startYear +
    '-' +
    String(startYear + 1).slice(-2);
}


/**
 * Creates or replaces the hourly automation trigger.
 */
function createPayrollLoanSyncTrigger() {

  const functionName =
    PAYROLL_CONFIG.TRIGGER_FUNCTION;

  const triggers = ScriptApp.getProjectTriggers();

  triggers.forEach(trigger => {

    if (
      trigger.getHandlerFunction() === functionName
    ) {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger(functionName)
    .timeBased()
    .everyHours(1)
    .create();

  Logger.log(
    'Hourly payroll and loan sync trigger created.'
  );

  return {
    status: 'Success',
    function: functionName,
    frequency: 'Every hour'
  };
}


/**
 * Test function.
 *
 * Runs the actual processing logic.
 * Existing transaction IDs prevent duplicate entries.
 */
function testPayrollLoanSync() {

  const result =
    processPayrollAndLoanTransactions();

  Logger.log(
    'PAYROLL AND LOAN TEST RESULT: ' +
    JSON.stringify(result)
  );

  return result;
}

function recordNetWorthSnapshot() {
  const ss = getDatabase();
  const sheet = ss.getSheetByName('Net Worth History');

  if (!sheet) {
    throw new Error('Net Worth History sheet not found.');
  }

  const netWorth = calculateNetWorth();

  const headers = sheet.getRange(1, 1, 1, 13).getValues()[0]
    .map(h => String(h).trim());

  const required = [
    'Snapshot Date',
    'Bank Assets',
    'Mutual Funds',
    'Equity / ETFs',
    'EPF',
    'Vehicles',
    'Other Assets',
    'Total Assets',
    'Loans',
    'Credit Cards',
    'Other Liabilities',
    'Total Liabilities',
    'Net Worth'
  ];

  if (headers.join('|') !== required.join('|')) {
    throw new Error(
      'Net Worth History headers do not match the expected 13 columns.'
    );
  }

  const timezone = Session.getScriptTimeZone();
  const today = Utilities.formatDate(
    new Date(), timezone, 'yyyy-MM-dd'
  );

  const data = sheet.getDataRange().getValues();
  let targetRow = -1;

  for (let i = 1; i < data.length; i++) {
    const value = data[i][0];
    if (!value) continue;

    const key = value instanceof Date
      ? Utilities.formatDate(value, timezone, 'yyyy-MM-dd')
      : String(value).substring(0, 10);

    if (key === today) {
      targetRow = i + 1;
      break;
    }
  }

  const row = [[
    new Date(today + 'T00:00:00'),
    netWorth.bankAssets,
    netWorth.mutualFunds,
    netWorth.equity,
    netWorth.epf,
    netWorth.vehicles,
    netWorth.otherAssets,
    netWorth.totalAssets,
    netWorth.loans,
    netWorth.creditCardDebt,
    netWorth.otherLiabilities,
    netWorth.totalLiabilities,
    netWorth.netWorth
  ]];

  if (targetRow > 0) {
    sheet.getRange(targetRow, 1, 1, 13).setValues(row);
  } else {
    targetRow = sheet.getLastRow() + 1;
    sheet.getRange(targetRow, 1, 1, 13).setValues(row);
  }

  sheet.getRange(targetRow, 1).setNumberFormat('dd-mmm-yyyy');
  sheet.getRange(targetRow, 2, 1, 12).setNumberFormat('₹#,##0.00');

  return {
    status: 'Success',
    snapshotDate: today,
    row: targetRow,
    netWorth: netWorth.netWorth
  };
}


function createDailyNetWorthSnapshotTrigger() {
  const functionName = 'recordNetWorthSnapshot';

  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === functionName) {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger(functionName)
    .timeBased()
    .everyDays(1)
    .atHour(23)
    .nearMinute(30)
    .create();

  Logger.log(
    'Daily Net Worth snapshot trigger created for approximately 11:30 PM.'
  );
}
/**
 * Returns historical Net Worth snapshots for dashboard charts.
 * period: '30D', '90D', '1Y', or 'ALL'.
 */
function getNetWorthHistoryData(period) {
  const sheet = getSheet('Net Worth History');
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) {
    return { period: period || 'ALL', records: [], count: 0 };
  }

  const headers = values[0].map(h => String(h).trim());
  const index = {};
  headers.forEach((h, i) => index[h] = i);

  const required = [
    'Snapshot Date', 'Bank Assets', 'Mutual Funds', 'Equity / ETFs',
    'EPF', 'Vehicles', 'Other Assets', 'Total Assets', 'Loans',
    'Credit Cards', 'Other Liabilities', 'Total Liabilities', 'Net Worth'
  ];
  const missing = required.filter(h => index[h] === undefined);
  if (missing.length) {
    throw new Error('Net Worth History is missing columns: ' + missing.join(', '));
  }

  const timezone = Session.getScriptTimeZone();
  const records = values.slice(1).map(row => {
    const rawDate = row[index['Snapshot Date']];
    let date;
    if (rawDate instanceof Date) {
      date = new Date(rawDate.getFullYear(), rawDate.getMonth(), rawDate.getDate());
    } else if (typeof rawDate === 'number') {
      const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(rawDate) * 86400000);
      date = new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate());
    } else {
      const parsed = new Date(rawDate);
      if (!isNaN(parsed.getTime())) date = new Date(parsed.getFullYear(), parsed.getMonth(), parsed.getDate());
    }
    if (!date || isNaN(date.getTime())) return null;

    const record = {
      date: Utilities.formatDate(date, timezone, 'yyyy-MM-dd'),
      bankAssets: Number(row[index['Bank Assets']]) || 0,
      mutualFunds: Number(row[index['Mutual Funds']]) || 0,
      equity: Number(row[index['Equity / ETFs']]) || 0,
      epf: Number(row[index['EPF']]) || 0,
      vehicles: Number(row[index['Vehicles']]) || 0,
      otherAssets: Number(row[index['Other Assets']]) || 0,
      totalAssets: Number(row[index['Total Assets']]) || 0,
      loans: Number(row[index['Loans']]) || 0,
      creditCards: Number(row[index['Credit Cards']]) || 0,
      otherLiabilities: Number(row[index['Other Liabilities']]) || 0,
      totalLiabilities: Number(row[index['Total Liabilities']]) || 0,
      netWorth: Number(row[index['Net Worth']]) || 0
    };
    return record;
  }).filter(Boolean).sort((a, b) => a.date.localeCompare(b.date));

  const selectedPeriod = ['30D', '90D', '1Y', 'ALL'].includes(period) ? period : 'ALL';
  let filtered = records;
  if (selectedPeriod !== 'ALL' && records.length) {
    const latestDate = new Date(records[records.length - 1].date + 'T00:00:00');
    const days = selectedPeriod === '30D' ? 30 : selectedPeriod === '90D' ? 90 : 365;
    const cutoff = new Date(latestDate);
    cutoff.setDate(cutoff.getDate() - days);
    const cutoffKey = Utilities.formatDate(cutoff, timezone, 'yyyy-MM-dd');
    filtered = records.filter(r => r.date >= cutoffKey);
  }

  const latest = records.length ? records[records.length - 1] : null;
  const previous = records.length > 1 ? records[records.length - 2] : null;

  return {
    period: selectedPeriod,
    count: filtered.length,
    totalSnapshots: records.length,
    records: filtered,
    latest: latest,
    previous: previous,
    changeSincePrevious: latest && previous ? latest.netWorth - previous.netWorth : null
  };
}

function testNetWorthHistoryData() {
  const result = getNetWorthHistoryData('ALL');
  Logger.log(JSON.stringify(result, null, 2));
  return result;
}


/* =========================================================
   PHASE 2 - MUTUAL FUND PORTFOLIO DASHBOARD
   Append this block at the END of Code.gs.
   Existing NAV, FIFO and XIRR functions are reused.
   ========================================================= */

/**
 * REPLACEMENT: MF Portfolio Dashboard data provider
 * Reads the user's archived historical transactions and formula-driven
 * MF Returns Analysis. It does NOT treat an empty live MF Transactions
 * tab as missing historical data.
 *
 * Replace the existing getMFPortfolioDashboardData() function in Code.gs
 * with this function and its two helpers below.
 */
function getMFPortfolioDashboardData() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const getRows = function(sheetName) {
    const sh = ss.getSheetByName(sheetName);
    if (!sh) throw new Error('Missing sheet: ' + sheetName);
    const values = sh.getDataRange().getValues();
    if (values.length < 2) return [];
    const headers = values[0].map(function(x){ return String(x).trim(); });
    return values.slice(1).filter(function(r) {
      return r.some(function(v){ return v !== '' && v !== null; });
    }).map(function(r) {
      const o = {};
      headers.forEach(function(h,i){ o[h] = r[i]; });
      return o;
    });
  };
  const n = function(v){ return Number(v) || 0; };
  const dateText = function(v) {
    if (!v) return '';
    const d = v instanceof Date ? v : new Date(v);
    return isNaN(d.getTime()) ? String(v) :
      Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  };

  const holdingsRows = getRows('MF Holdings');
  const historicalRows = getRows('MF Historical Transactions');
  const liveRows = getRows('MF Transactions');
  const sipRows = getRows('SIP Register');
  const analysisRows = getRows('MF Returns Analysis');
  const baselineRows = getRows('MF Performance Baseline');

  const analysisByCode = {};
  analysisRows.forEach(function(r) {
    const code = String(r['Scheme Name'] || '');
    if (code) analysisByCode[code] = r;
  });
  const baselineByName = {};
  baselineRows.forEach(function(r) {
    const name = String(r['Scheme Name'] || '');
    if (name) baselineByName[name] = r;
  });

  // Merge the archived history with new live transactions, without duplicates.
  const txById = {};
  historicalRows.concat(liveRows).forEach(function(r) {
    const id = String(r['MF Transaction ID'] || '');
    const key = id || [
      r['Scheme Name'], dateText(r['Transaction Date']),
      r['Transaction Type'], n(r['Amount']), n(r['Units'])
    ].join('|');
    txById[key] = {
      id: id,
      transactionDate: dateText(r['Transaction Date']),
      allotmentDate: dateText(r['Allotment Date']),
      schemeName: String(r['Scheme Name'] || ''),
      schemeCode: String(r['AMFI Scheme Code'] || ''),
      type: String(r['Transaction Type'] || ''),
      amount: n(r['Amount']),
      nav: n(r['NAV']),
      units: n(r['Units']),
      source: String(r['Source'] || ''),
      notes: String(r['Notes'] || '')
    };
  });
  const transactions = Object.keys(txById).map(function(k){ return txById[k]; })
    .sort(function(a,b){ return b.allotmentDate.localeCompare(a.allotmentDate); });

  // FIFO cost allocation from historical and live transactions.
  const fifoByScheme = {};
  transactions.slice().sort(function(a,b) {
    return a.allotmentDate.localeCompare(b.allotmentDate) ||
      a.transactionDate.localeCompare(b.transactionDate);
  }).forEach(function(t) {
    const code = t.schemeCode;
    if (!fifoByScheme[code]) fifoByScheme[code] = { lots: [], realized: 0 };
    const f = fifoByScheme[code];
    const type = t.type.toLowerCase();
    if (type.indexOf('purchase') >= 0 || type === 'switch in' ||
        type === 'dividend reinvestment') {
      if (t.units > 0) {
        f.lots.push({ units: t.units, unitCost: t.amount / t.units });
      }
    } else if (type.indexOf('redemption') >= 0 || type === 'switch out') {
      let unitsToSell = t.units;
      let costRemoved = 0;
      while (unitsToSell > 0.0000001 && f.lots.length) {
        const lot = f.lots[0];
        const used = Math.min(unitsToSell, lot.units);
        costRemoved += used * lot.unitCost;
        lot.units -= used;
        unitsToSell -= used;
        if (lot.units <= 0.0000001) f.lots.shift();
      }
      f.realized += t.amount - costRemoved;
    }
  });

  const holdings = holdingsRows.map(function(r) {
    const name = String(r['Scheme Name'] || '');
    const code = String(r['AMFI Scheme Code'] || '');
    const units = n(r['Units Held']);
    const nav = n(r['Latest NAV']);
    const value = n(r['Current Value']) || units * nav;
    const a = analysisRows.find(function(x){ return String(x['Scheme Name'] || '') === name; }) || {};
    const base = baselineByName[name] || {};
    const fifo = fifoByScheme[code] || { lots: [], realized: 0 };
    const remainingCost = fifo.lots.reduce(function(sum,lot) {
      return sum + lot.units * lot.unitCost;
    }, 0);
    const realizedGain = fifo.realized;
    const unrealizedGain = value - remainingCost;
    const totalGain = realizedGain + unrealizedGain;
    const netInvested = n(a['Net Cash Invested']);
    const absReturn = a['Total Return %'] !== '' && a['Total Return %'] != null
      ? n(a['Total Return %'])
      : (netInvested ? totalGain / netInvested : null);
    const xirr = a['Calculated XIRR'] !== '' && a['Calculated XIRR'] != null
      ? n(a['Calculated XIRR'])
      : (base['Platform XIRR'] !== '' && base['Platform XIRR'] != null
          ? n(base['Platform XIRR']) : null);
    let category = 'Other';
    if (/small cap/i.test(name)) category = 'Small Cap';
    else if (/mid cap/i.test(name)) category = 'Mid Cap';
    else if (/large cap|nifty|sensex|index/i.test(name)) category = 'Index / Large Cap';
    else if (/arbitrage/i.test(name)) category = 'Arbitrage';
    else if (/liquid|overnight|money market/i.test(name)) category = 'Liquid';
    else if (/contra|value/i.test(name)) category = 'Contra / Value';
    return {
      holdingId: String(r['Holding ID'] || ''),
      schemeName: name,
      schemeCode: code,
      planType: String(r['Plan Type'] || ''),
      option: String(r['Option'] || ''),
      isin: String(r['ISIN'] || ''),
      category: category,
      units: units,
      nav: nav,
      navDate: dateText(r['NAV Date']),
      value: value,
      invested: netInvested,
      remainingCost: remainingCost,
      realizedGain: realizedGain,
      unrealizedGain: unrealizedGain,
      totalGain: totalGain,
      absoluteReturn: absReturn,
      xirr: xirr,
      platformTotalReturn: n(base['Platform Total Returns']),
      platformOneDayReturn: n(base['1D Return Amount']),
      platformOneDayReturnPct: n(base['1D Return %']),
      platformXirr: base['Platform XIRR'] === '' || base['Platform XIRR'] == null
        ? null : n(base['Platform XIRR']),
      performanceBasis: 'Historical transaction archive + current NAV'
    };
  });

  const totalValue = holdings.reduce(function(s,h){ return s+h.value; },0);
  const totalInvested = analysisRows.filter(function(r) {
    return String(r['Scheme Name'] || '') !== 'TOTAL PORTFOLIO';
  }).reduce(function(s,r){ return s+n(r['Net Cash Invested']); },0);
  const totalRemainingCost = holdings.reduce(function(s,h){ return s+h.remainingCost; },0);
  const totalRealized = holdings.reduce(function(s,h){ return s+h.realizedGain; },0);
  const totalUnrealized = holdings.reduce(function(s,h){ return s+h.unrealizedGain; },0);
  const totalGain = totalRealized + totalUnrealized;

  const totalAnalysis = analysisRows.find(function(r) {
    return String(r['Scheme Name'] || '') === 'TOTAL PORTFOLIO';
  }) || {};
  const portfolioXirr = totalAnalysis['Calculated XIRR'] === '' ||
    totalAnalysis['Calculated XIRR'] == null ? null : n(totalAnalysis['Calculated XIRR']);

  const sips = sipRows.map(function(r) {
    return {
      id: String(r['SIP ID'] || ''),
      schemeName: String(r['Scheme Name'] || ''),
      schemeCode: String(r['AMFI Scheme Code'] || ''),
      monthlyAmount: n(r['Monthly Amount']),
      debitDay: n(r['SIP Debit Day']),
      status: String(r['Status'] || ''),
      nextDate: dateText(r['Next Scheduled Date']),
      notes: String(r['Notes'] || '')
    };
  });
  const activeSips = sips.filter(function(x){ return x.status.toLowerCase() === 'active'; });
  const monthlySIP = activeSips.reduce(function(s,x){ return s+x.monthlyAmount; },0);

  const categoryMap = {};
  holdings.forEach(function(h) {
    categoryMap[h.category] = (categoryMap[h.category] || 0) + h.value;
  });
  const categories = Object.keys(categoryMap).map(function(k) {
    return { category:k, value:categoryMap[k], allocation:totalValue ? categoryMap[k]/totalValue : 0 };
  }).filter(function(c){ return c.value > 0; });

  const reportingDate = Utilities.formatDate(new Date(),
    Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const hasArchivedHistory = historicalRows.length > 0;
  return {
    reportingDate: reportingDate,
    summary: {
      currentValue: totalValue,
      totalInvested: totalInvested,
      remainingCost: totalRemainingCost,
      realizedGain: totalRealized,
      unrealizedGain: totalUnrealized,
      totalGain: totalGain,
      absoluteReturn: totalInvested ? totalGain/totalInvested : null,
      xirr: portfolioXirr,
      monthlySIP: monthlySIP,
      activeSIPCount: activeSips.length,
      schemeCount: holdings.filter(function(h){ return h.units > 0; }).length,
      transactionCount: transactions.length
    },
    dataQuality: {
      transactionRecords: transactions.length,
      performanceBasis: 'Historical transaction archive + current AMFI NAV; platform baseline retained for comparison',
      fullLifetimeReturnsAvailable: hasArchivedHistory,
      note: hasArchivedHistory
        ? 'Returns use the archived platform transaction history, FIFO cost allocation and latest available NAV. Historical transaction dates are allotment/NAV dates captured from the statements; SIP debit dates were not supplied.'
        : 'No archived historical transaction records found.'
    },
    holdings: holdings,
    categories: categories,
    sips: sips,
    transactions: transactions.slice(0,50),
    navHistory: getRows('MF NAV History').map(function(r) {
      return {
        date: dateText(r['NAV Date']),
        schemeCode: String(r['AMFI Scheme Code'] || ''),
        schemeName: String(r['Scheme Name'] || ''),
        nav: n(r['NAV'])
      };
    })
  };
}

/** Read-only test of the corrected MF dashboard source. */
function testMFPortfolioDashboardData() {
  const d = getMFPortfolioDashboardData();
  Logger.log(JSON.stringify(d, null, 2));
  return {
    status: 'Success',
    currentValue: d.summary.currentValue,
    netInvested: d.summary.totalInvested,
    remainingCost: d.summary.remainingCost,
    realizedGain: d.summary.realizedGain,
    unrealizedGain: d.summary.unrealizedGain,
    totalGain: d.summary.totalGain,
    absoluteReturn: d.summary.absoluteReturn,
    portfolioXirr: d.summary.xirr,
    transactionRecords: d.summary.transactionCount,
    activeSIPs: d.summary.activeSIPCount,
    categories: d.categories
  };
}

/**
 * Adds one confirmed mutual-fund transaction/allotment.
 * Do not use for an SIP debit alone. Use only after units are allotted.
 * Required: schemeCode, type, amount, nav, units, transactionDate, allotmentDate.
 */
function addMFPortfolioTransaction(input) {
  if (!input || typeof input !== 'object') throw new Error('Transaction input is required.');
  const lock=LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss=SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const sheet=ss.getSheetByName('MF Transactions');
    const holdings=ss.getSheetByName('MF Holdings');
    if (!sheet || !holdings) throw new Error('MF Transactions or MF Holdings sheet is missing.');

    const data=sheet.getDataRange().getValues();
    const headers=data[0].map(v=>String(v).trim());
    const col={}; headers.forEach((h,i)=>col[h]=i);
    const required=['MF Transaction ID','Transaction Date','Scheme Name','AMFI Scheme Code',
      'Transaction Type','Amount','NAV','Units','Allotment Date','Source','Notes'];
    required.forEach(h=>{if(col[h]===undefined) throw new Error('Missing MF Transactions column: '+h);});

    const code=String(input.schemeCode||'').trim();
    const type=String(input.type||'').trim();
    const allowed=['Purchase','SIP Purchase','Additional Purchase','Switch In',
      'Dividend Reinvestment','Redemption','Switch Out'];
    if(!allowed.includes(type)) throw new Error('Unsupported transaction type.');
    const hdata=holdings.getDataRange().getValues();
    const hh=hdata[0].map(v=>String(v).trim());
    const codeIndex=hh.indexOf('AMFI Scheme Code');
    const nameIndex=hh.indexOf('Scheme Name');
    const match=hdata.slice(1).find(r=>String(r[codeIndex]||'').trim()===code);
    if(!match) throw new Error('Scheme code not found in MF Holdings: '+code);
    const amount=Number(input.amount), nav=Number(input.nav), units=Number(input.units);
    if(!(amount>0 && nav>0 && units>0) ||
       ![amount,nav,units].every(Number.isFinite)) {
      throw new Error('Amount, NAV and units must be positive numbers.');
    }
    const txDate=new Date(input.transactionDate);
    const allotDate=new Date(input.allotmentDate);
    if(isNaN(txDate.getTime())||isNaN(allotDate.getTime())) throw new Error('Valid transaction and allotment dates are required.');
    txDate.setHours(0,0,0,0); allotDate.setHours(0,0,0,0);
    if(allotDate<txDate) throw new Error('Allotment date cannot be before transaction date.');
    const id='MFT-'+Utilities.getUuid().slice(0,12).toUpperCase();
    const row=new Array(headers.length).fill('');
    row[col['MF Transaction ID']]=id;
    row[col['Transaction Date']]=txDate;
    row[col['Scheme Name']]=match[nameIndex];
    row[col['AMFI Scheme Code']]=code;
    row[col['Transaction Type']]=type;
    row[col['Amount']]=amount;
    row[col['NAV']]=nav;
    row[col['Units']]=units;
    row[col['Allotment Date']]=allotDate;
    row[col['Source']]=String(input.source||'Manual Entry');
    row[col['Notes']]=String(input.notes||'');
    sheet.appendRow(row);
    try {
      rebuildMFHoldingsFromTransactions();
      rebuildMFPortfolioPerformance();
    } catch(err) {
      sheet.deleteRow(sheet.getLastRow());
      throw new Error('Transaction was rolled back because portfolio reconciliation failed: '+err.message);
    }
    return {status:'Success',transactionId:id,schemeName:match[nameIndex],
      type,amount,nav,units,transactionDate:Utilities.formatDate(txDate,Session.getScriptTimeZone(),'yyyy-MM-dd'),
      allotmentDate:Utilities.formatDate(allotDate,Session.getScriptTimeZone(),'yyyy-MM-dd')};
  } finally {
    lock.releaseLock();
  }
}

/** Test only. Does not write to the spreadsheet. */
function testMFPortfolioReadOnly() {
  const d=getMFPortfolioDashboardData();
  return {
    status:'Success',
    schemes:d.holdings.length,
    transactionRecords:d.summary.transactionCount,
    activeSIPs:d.summary.activeSIPCount,
    currentValue:d.summary.currentValue,
    monthlySIP:d.summary.monthlySIP,
    fullLifetimeReturnsAvailable:d.dataQuality.fullLifetimeReturnsAvailable,
    navHistoryRows:d.navHistory.length
  };
}



/**
 * Read-only validation of amount-based loan mapping.
 * Does not import transactions or change any spreadsheet values.
 */
function testLoanEMIAmountMapping() {
  const liabilityData = getSheet('Liability Register').getDataRange().getValues();
  const liabilityCol = payrollHeaderMap_(liabilityData[0]);

  payrollRequireHeaders_(liabilityCol, [
    'Liability ID',
    'Liability Type',
    'EMI'
  ], 'Liability Register');

  const results = liabilityData.slice(1)
    .filter(row => String(row[liabilityCol['Liability ID']] || '').trim())
    .map(row => {
      const amount = Number(row[liabilityCol['EMI']]);
      const match = payrollMatchLoan_(amount, liabilityData, liabilityCol);
      return {
        testAmount: amount,
        expectedLoanId: String(row[liabilityCol['Liability ID']]),
        matchedLoanId: match ? match.id : null,
        passed: !!match && match.id === String(row[liabilityCol['Liability ID']])
      };
    });

  Logger.log(JSON.stringify(results, null, 2));

  if (results.some(item => !item.passed)) {
    throw new Error('One or more EMI amount mapping tests failed.');
  }

  return results;
}

/* =========================================================
   RENDER DASHBOARD JSON API
   Read-only, allow-listed actions for the Render server.
   Configure Script Property PF_API_SECRET before deployment.
   ========================================================= */

/**
 * POST contract:
 * {
 *   "token": "<shared secret>",
 *   "action": "dashboard|cashFlow|expenses|investments|netWorthHistory|loans",
 *   "params": { ... }
 * }
 *
 * The secret must be stored in Apps Script Project Settings > Script
 * Properties as PF_API_SECRET. Do not place it in source code or HTML.
 */
function doPost(e) {
  try {
    const bodyText = e && e.postData && e.postData.contents
      ? e.postData.contents
      : '';
    if (!bodyText) return apiJsonResponse_({ ok: false, error: 'Request body is required.' });

    let request;
    try {
      request = JSON.parse(bodyText);
    } catch (parseError) {
      return apiJsonResponse_({ ok: false, error: 'Invalid JSON request body.' });
    }

    const configuredSecret = PropertiesService.getScriptProperties()
      .getProperty('PF_API_SECRET');
    if (!configuredSecret) {
      return apiJsonResponse_({ ok: false, error: 'API is not configured.' });
    }

    const suppliedSecret = String(request.token || '');
    if (!suppliedSecret || !constantTimeSecretEquals_(suppliedSecret, configuredSecret)) {
      return apiJsonResponse_({ ok: false, error: 'Unauthorized.' });
    }

    const action = String(request.action || '').trim();
    const params = request.params && typeof request.params === 'object'
      ? request.params
      : {};
    let data;

    // Only explicitly approved read actions are exposed. Never accept a
    // function name from the request and execute it dynamically.
    switch (action) {
      case 'dashboard':
        data = getDashboardData();
        break;
      case 'cashFlow':
        data = getCashFlowSummary(
          requireApiDate_(params.startDate, 'startDate'),
          requireApiDate_(params.endDate, 'endDate')
        );
        break;
      case 'expenses':
        data = getExpenseAnalysis(
          requireApiDate_(params.startDate, 'startDate'),
          requireApiDate_(params.endDate, 'endDate')
        );
        break;
      case 'investments':
        data = getMFPortfolioDashboardData();
        break;
      case 'netWorthHistory':
        data = getNetWorthHistoryData(String(params.period || 'ALL'));
        break;
      case 'loans':
        data = {
          liabilities: readSheetData('Liability Register'),
          schedule: readSheetData('Loan Schedule')
        };
        break;
      case 'goals':
        data = readSheetData('Goals');
        break;
      default:
        return apiJsonResponse_({ ok: false, error: 'Unsupported action.' });
    }

    return apiJsonResponse_({ ok: true, action: action, data: data });
  } catch (error) {
    console.error('Render API error: ' + (error && error.stack ? error.stack : error));
    return apiJsonResponse_({
      ok: false,
      error: error && error.message ? error.message : 'Request could not be completed.'
    });
  }
}

/** JSON response helper for the Apps Script web app. */
function apiJsonResponse_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

/** Basic constant-time comparison to avoid an early-exit string comparison. */
function constantTimeSecretEquals_(provided, expected) {
  const a = String(provided);
  const b = String(expected);
  let diff = a.length ^ b.length;
  const length = Math.max(a.length, b.length);
  for (let i = 0; i < length; i++) {
    diff |= (a.charCodeAt(i % (a.length || 1)) || 0) ^
      (b.charCodeAt(i % (b.length || 1)) || 0);
  }
  return diff === 0;
}

/** Validate ISO date inputs before passing them to existing calculations. */
function requireApiDate_(value, fieldName) {
  const text = String(value || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(text)) {
    throw new Error(fieldName + ' must be provided in YYYY-MM-DD format.');
  }
  const parts = text.split('-').map(Number);
  const date = new Date(parts[0], parts[1] - 1, parts[2]);
  if (date.getFullYear() !== parts[0] || date.getMonth() !== parts[1] - 1 || date.getDate() !== parts[2]) {
    throw new Error(fieldName + ' is not a valid calendar date.');
  }
  return text;
}

/** Test only whether the API secret has been configured; never logs it. */
function testRenderApiConfiguration() {
  const configured = Boolean(PropertiesService.getScriptProperties().getProperty('PF_API_SECRET'));
  Logger.log(configured ? 'Render API secret is configured.' : 'Render API secret is NOT configured.');
  return { configured: configured };
}

