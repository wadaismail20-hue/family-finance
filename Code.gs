/**
 * Family Finance Backend — Google Apps Script (Code.gs v9.4)
 * =====================================================================
 * - Column C ("Kategori Pos Budget") always uses 1 of the 12 official Monthly Budget names
 *   so strict data validation never fails and SUMIFS formulas remain accurate.
 * - Column I ("Purpose Category") stores the PWA purpose category (Food & Dining, Admin Fee, etc.).
 * - Internal transfer guard skips pocket/savings moves, transfers to SELF_ACCOUNT_NAMES,
 *   Sinarmas <-> BCA transfers, and BCA -> Bank Jago transfers.
 * - Deduplicates paired emails (e.g., Blibli + BCA VA) within a +/-45 minute window.
 * - Full API endpoints: addExpense, updateExpense, deleteExpense, Goals, Balances, TopUps,
 *   Custom Categories, Category Rules, and Active Loans (JSON + JSONP ?callback=...).
 * - v9.3: Quota-safe Gmail trigger (30 min interval, incremental after:epoch scan,
 *   lazy label lookup, and 2-hour cooldown on Gmail quota errors).
 * - v9.4: Deducts Savings Goals allocations (col D: Saved) from spendable availableBalance
 *   without logging savings as expenses or inflating totalSpent / analytics.
 *
 * Setup:
 * - Store your PIN in Apps Script Project Settings -> Script Properties with key `API_TOKEN`.
 * - Do NOT hardcode secrets in this file.
 */

const TIMEZONE = 'Asia/Jakarta';
const PAYDAY_DAY = 22;
const TRACKING_START_DATE = '2026-12-22';

// Own / family account names (automatically skipped as internal transfers)
const SELF_ACCOUNT_NAMES = ['wada ismail', 'via nazilah'];

const MONTHLY_BUDGET_SHEET_NAME = 'Monthly Budget';
const TX_SHEET_NAME = 'Daily Expense Log';
const TX_HEADER_ROW = 7;
const TX_START_ROW = 8;
const DEBT_SHEET_NAME = 'Debt & Payoff Schedule';
const GOALS_SHEET_NAME = 'Savings Goals';
const BALANCE_CARDS_SHEET_NAME = 'Balance Cards';
const MAIN_TOPUPS_SHEET_NAME = 'Balance TopUps';
const CUSTOM_CATS_SHEET_NAME = 'Custom Categories';
const CAT_RULES_SHEET_NAME = 'Category Rules';
const ACTIVE_LOANS_SHEET_NAME = 'Active Loans';
const GMAIL_LABEL_NAME = 'FamilyFinance/Logged';

// Gmail quota-saving configuration (v9.3+)
const GMAIL_TRIGGER_MINUTES = 30;             // 48x/day (instead of 10 min = 144x/day)
const GMAIL_LOOKBACK_BUFFER_SEC = 7200;       // 2-hour overlap buffer so no email is missed
const GMAIL_COOLDOWN_MS = 2 * 60 * 60 * 1000; // 2-hour cooldown if Gmail quota is hit
const PROP_LAST_SCAN_MS = 'GMAIL_LAST_SCAN_MS';
const PROP_COOLDOWN_UNTIL = 'GMAIL_COOLDOWN_UNTIL';

const VALID_SHEET_CATS = {
  jagoLoan: 'Cicilan Bank Jago (Dana Cepat)',
  ccBca: 'Tagihan Kartu Kredit BCA',
  tokopediaCard: 'Tagihan BRI Tokopedia Card',
  hunian: 'Cadangan Hunian (6x s.d. Apr)',
  utilitas: 'Utilitas (Listrik, Air & Internet)',
  ortu: 'Kasih Ortu',
  sekolah: 'Biaya Sekolah',
  rumahTangga: 'Rumah Tangga & Keluarga',
  makanHarian: 'Makan Harian, Kopi & Antar',
  makanKantor: 'Makan di Kantor',
  transport: 'BBM, Tol & Transportasi',
  entertainment: 'Entertainment, Olahraga & Belanja'
};

const DEBT_CATEGORIES = [
  'cicilan bank jago (dana cepat)',
  'tagihan kartu kredit bca',
  'tagihan bri tokopedia card',
  'loans & bills',
  'cicilan', 'hutang', 'pinjaman', 'loan', 'debt', 'paylater', 'kredit'
];

const ID_MONTHS_SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];

function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  const callback = sanitizeCallback_(params.callback || '');
  try {
    const token = String(params.token || '').trim();
    if (!isAuthorized_(token)) {
      return outputResponse_({ ok: false, error: 'Invalid PIN or token.' }, callback);
    }
    const action = String(params.action || 'dashboard').trim();
    if (action === 'ping') {
      return outputResponse_({ ok: true, data: { status: 'ok', version: 'v9.4', time: nowIso_() } }, callback);
    }
    if (action === 'dashboard') {
      return outputResponse_({ ok: true, data: getDashboardData_(String(params.cycle || '').trim()) }, callback);
    }
    return outputResponse_({ ok: false, error: 'Unknown action: ' + action }, callback);
  } catch (err) {
    return outputResponse_({ ok: false, error: String(err && err.message ? err.message : err) }, callback);
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
  } catch (lockErr) {
    return jsonResponse_({ ok: false, error: 'Server is busy, please try again.' });
  }
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    const token = String(body.token || '').trim();
    if (!isAuthorized_(token)) {
      return jsonResponse_({ ok: false, error: 'Invalid PIN or token.' });
    }
    const action = String(body.action || '').trim();
    const cycle = String(body.cycle || '').trim();

    if (action === 'addExpense') { addExpense_(body); return jsonResponse_({ ok: true, data: getDashboardData_(cycle) }); }
    if (action === 'updateExpense') { updateExpense_(body); return jsonResponse_({ ok: true, data: getDashboardData_(cycle) }); }
    if (action === 'deleteExpense') { deleteExpense_(body); return jsonResponse_({ ok: true, data: getDashboardData_(cycle) }); }
    if (action === 'addSavingGoal' || action === 'updateSavingGoal') {
      const savingGoals = upsertSavingGoal_(body);
      const balances = computeBalanceSummaryForCycle_(SpreadsheetApp.getActiveSpreadsheet(), cycle);
      return jsonResponse_({ ok: true, data: { savingGoals: savingGoals, totalSaved: balances.totalSaved, grossBalance: balances.grossBalance, availableBalance: balances.availableBalance } });
    }
    if (action === 'deleteSavingGoal') {
      const savingGoals = deleteSavingGoal_(body.id);
      const balances = computeBalanceSummaryForCycle_(SpreadsheetApp.getActiveSpreadsheet(), cycle);
      return jsonResponse_({ ok: true, data: { savingGoals: savingGoals, totalSaved: balances.totalSaved, grossBalance: balances.grossBalance, availableBalance: balances.availableBalance } });
    }
    if (action === 'addBalanceCard' || action === 'updateBalanceCard') return jsonResponse_({ ok: true, data: { balanceCards: upsertBalanceCard_(body) } });
    if (action === 'deleteBalanceCard') return jsonResponse_({ ok: true, data: { balanceCards: deleteBalanceCard_(body.id) } });
    if (action === 'addMainTopUp') return jsonResponse_({ ok: true, data: { mainTopUps: addMainTopUp_(body) } });
    if (action === 'deleteMainTopUp') return jsonResponse_({ ok: true, data: { mainTopUps: deleteMainTopUp_(body.id) } });
    if (action === 'addCustomCategory') return jsonResponse_({ ok: true, data: { customCategories: upsertCustomCategory_(body) } });
    if (action === 'deleteCustomCategory') return jsonResponse_({ ok: true, data: { customCategories: deleteCustomCategory_(body.id) } });
    if (action === 'updateTransactionCategory') return jsonResponse_({ ok: true, data: { categoryRules: updateTransactionCategory_(body) } });
    if (action === 'deleteCategoryRule') return jsonResponse_({ ok: true, data: { categoryRules: deleteCategoryRule_(body.keyword) } });
    if (action === 'addActiveLoan' || action === 'updateActiveLoan' || action === 'deleteActiveLoan') return jsonResponse_({ ok: true, data: { activeLoans: replaceActiveLoans_(body) } });
    return jsonResponse_({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}

function getConfiguredApiToken_() {
  return String(PropertiesService.getScriptProperties().getProperty('API_TOKEN') || '').trim();
}
function isAuthorized_(token) {
  const configured = getConfiguredApiToken_();
  if (!configured) throw new Error('API_TOKEN is not configured in Script Properties.');
  return Boolean(token) && token === configured;
}
function sanitizeCallback_(cb) { const s = String(cb || '').trim(); return /^[a-zA-Z0-9_.$]+$/.test(s) ? s : ''; }
function jsonResponse_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
function outputResponse_(obj, callback) {
  if (callback) return ContentService.createTextOutput(callback + '(' + JSON.stringify(obj) + ');').setMimeType(ContentService.MimeType.JAVASCRIPT);
  return jsonResponse_(obj);
}

/**
 * Sums Column D ("Saved") from the "Savings Goals" sheet (skipping header row).
 * Safely parses numeric values and formatted currency strings (e.g., "Rp10.000.000").
 * Returns 0 if the sheet is missing or has no data rows.
 */
function getTotalSavings_(ss) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const sh = spreadsheet.getSheetByName(GOALS_SHEET_NAME);
  if (!sh) return 0;
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return 0;
  const vals = sh.getRange(2, 4, lastRow - 1, 1).getValues();
  let total = 0;
  for (let i = 0; i < vals.length; i++) {
    const amt = parseNumber_(vals[i][0]);
    if (amt > 0) total += amt;
  }
  return Math.round(total);
}

function computeBalanceSummaryForCycle_(ss, requestedCycle) {
  const txSheet = ss.getSheetByName(TX_SHEET_NAME);
  const allTxs = txSheet ? readDailyExpenseLog_(txSheet) : [];
  const currentCycle = getCycleKeyForDate_(new Date());
  const cyclesSet = {};
  cyclesSet[currentCycle] = true;
  for (let i = 0; i < allTxs.length; i++) if (allTxs[i].cycle) cyclesSet[allTxs[i].cycle] = true;
  const availableCycles = Object.keys(cyclesSet).sort().reverse();

  let activeCycle = currentCycle;
  if (requestedCycle === 'ALL') activeCycle = 'ALL';
  else if (requestedCycle && cyclesSet[requestedCycle]) activeCycle = requestedCycle;
  else if (availableCycles.length > 0 && !cyclesSet[currentCycle]) activeCycle = availableCycles[0];

  let totalSpent = 0;
  for (let i = 0; i < allTxs.length; i++) {
    if (activeCycle === 'ALL' || allTxs[i].cycle === activeCycle) {
      totalSpent += Number(allTxs[i].nominal) || 0;
    }
  }
  const income = readMonthlyBudget_(ss).saldoAwal;
  const totalSaved = getTotalSavings_(ss);
  const grossBalance = income - totalSpent;
  const availableBalance = grossBalance - totalSaved;
  return { income: income, totalSpent: totalSpent, totalSaved: totalSaved, grossBalance: grossBalance, availableBalance: availableBalance };
}

function getDashboardData_(requestedCycle) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const txSheet = ss.getSheetByName(TX_SHEET_NAME);
  if (!txSheet) throw new Error('Sheet tab "' + TX_SHEET_NAME + '" was not found.');

  const allTxs = readDailyExpenseLog_(txSheet);
  const cyclesSet = {};
  const currentCycle = getCycleKeyForDate_(new Date());
  cyclesSet[currentCycle] = true;
  for (let i = 0; i < allTxs.length; i++) if (allTxs[i].cycle) cyclesSet[allTxs[i].cycle] = true;

  const availableCycles = Object.keys(cyclesSet).sort().reverse();
  let activeCycle = currentCycle;
  if (requestedCycle === 'ALL') activeCycle = 'ALL';
  else if (requestedCycle && cyclesSet[requestedCycle]) activeCycle = requestedCycle;
  else if (availableCycles.length > 0 && !cyclesSet[currentCycle]) activeCycle = availableCycles[0];

  const filteredTxs = (activeCycle === 'ALL') ? allTxs.slice() : allTxs.filter(function(t) { return t.cycle === activeCycle; });
  filteredTxs.sort(function(a, b) {
    if (a.tanggal !== b.tanggal) return a.tanggal < b.tanggal ? 1 : -1;
    return b.rowIndex - a.rowIndex;
  });

  const catMap = {};
  let totalSpent = 0, dailySpent = 0;
  const activeDaySet = {};
  for (let i = 0; i < filteredTxs.length; i++) {
    const tx = filteredTxs[i];
    const amt = Number(tx.nominal) || 0;
    totalSpent += amt;
    if (!isDebtCategory_(tx.kategori) && !isDebtCategory_(tx.purposeCategory)) dailySpent += amt;
    if (tx.tanggal) activeDaySet[tx.tanggal] = true;
    const cname = tx.kategori || 'Uncategorized';
    if (!catMap[cname]) catMap[cname] = { name: cname, total: 0, count: 0 };
    catMap[cname].total += amt;
    catMap[cname].count += 1;
  }

  const categories = Object.keys(catMap).map(function(k) { return catMap[k]; }).sort(function(a, b) { return b.total - a.total; });
  const budgetInfo = readMonthlyBudget_(ss);
  const saldoAwal = budgetInfo.saldoAwal;
  const totalSaved = getTotalSavings_(ss);
  const grossBalance = saldoAwal - totalSpent;
  const availableBalance = grossBalance - totalSaved;

  const result = {
    siklusLabel: (activeCycle === currentCycle && budgetInfo.siklusLabel) ? budgetInfo.siklusLabel : (activeCycle === 'ALL' ? 'All Cycles' : formatCycleDisplayLabel_(activeCycle)),
    availableCycles: availableCycles,
    activeCycle: activeCycle,
    updatedAt: Utilities.formatDate(new Date(), TIMEZONE, 'dd MMM yyyy, HH:mm') + ' WIB',
    totalSaved: totalSaved,
    grossBalance: grossBalance,
    availableBalance: availableBalance,
    kpi: {
      saldoAwal: saldoAwal,
      pemasukan: saldoAwal,
      totalSpent: totalSpent,
      realisasiTerpakai: totalSpent,
      dailySpent: dailySpent,
      totalSaved: totalSaved,
      grossBalance: grossBalance,
      availableBalance: availableBalance,
      sisaCash: grossBalance,
      surplusSaldo: grossBalance,
      txCount: filteredTxs.length
    },
    metrics: computeCycleMetrics_(activeCycle, Object.keys(activeDaySet).length, totalSpent, dailySpent, availableBalance),
    categories: categories,
    transactions: filteredTxs,
    debt: readDebtSchedule_(ss),
    savingGoals: readSavingGoals_(ss),
    balanceCards: readBalanceCards_(ss),
    mainTopUps: readMainTopUps_(ss),
    customCategories: readCustomCategories_(ss),
    categoryRules: readCategoryRules_(ss)
  };
  const activeLoans = readActiveLoans_(ss);
  if (activeLoans !== null) result.activeLoans = activeLoans;
  return result;
}

function readMonthlyBudget_(ss) {
  const sh = ss.getSheetByName(MONTHLY_BUDGET_SHEET_NAME);
  if (!sh) return { saldoAwal: 0, siklusLabel: '' };
  let saldoAwal = parseNumber_(sh.getRange('B6').getValue());
  const b3Text = String(sh.getRange('B3').getValue() || '').trim();
  let siklusLabel = '';
  if (b3Text) {
    const part = b3Text.split('|')[0].trim();
    siklusLabel = part.replace(/^siklus\s+[^:]+:\s*/i, '').trim() || part;
    if (saldoAwal <= 0) {
      const m = b3Text.match(/saldo awal(?:\s+cash)?\s*:\s*(?:rp\.?\s*)?([0-9][0-9.,]*)/i);
      if (m) saldoAwal = parseNumber_(m[1]);
    }
  }
  return { saldoAwal: saldoAwal, siklusLabel: siklusLabel };
}

function computeCycleMetrics_(activeCycle, activeDaysWithTx, totalSpent, dailySpent, availableCash) {
  const nowStr = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd');
  const tp = nowStr.split('-');
  const todayUtc = Date.UTC(Number(tp[0]), Number(tp[1]) - 1, Number(tp[2]));
  let startUtc, endUtc;
  if (activeCycle && activeCycle !== 'ALL' && /^\d{4}-\d{2}$/.test(activeCycle)) {
    const p = activeCycle.split('-');
    const y = Number(p[0]), m = Number(p[1]);
    if (y === 2026 && m === 12) { startUtc = Date.UTC(2026, 11, 22); endUtc = Date.UTC(2027, 0, 23); }
    else { startUtc = Date.UTC(y, m - 1, 24); endUtc = Date.UTC(y, m, 23); }
  } else {
    startUtc = Date.UTC(Number(tp[0]), Number(tp[1]) - 1, 1);
    endUtc = Date.UTC(Number(tp[0]), Number(tp[1]), 0);
  }
  const dayMs = 86400000;
  const totalDays = Math.max(1, Math.round((endUtc - startUtc) / dayMs) + 1);
  let daysElapsed, daysLeft;
  if (todayUtc < startUtc) { daysElapsed = 1; daysLeft = totalDays; }
  else if (todayUtc > endUtc) { daysElapsed = totalDays; daysLeft = 0; }
  else { daysElapsed = Math.max(1, Math.round((todayUtc - startUtc) / dayMs) + 1); daysLeft = Math.max(0, totalDays - daysElapsed); }
  return {
    burnRateTotal: Math.round(totalSpent / Math.max(1, daysElapsed)),
    burnRateDaily: Math.round(dailySpent / Math.max(1, daysElapsed)),
    estDailyFromCash: Math.floor(Math.max(0, availableCash) / Math.max(1, daysLeft)),
    daysElapsed: daysElapsed, daysLeft: daysLeft,
    cycleProgressPct: Math.min(100, Math.max(0, Math.round((daysElapsed / totalDays) * 100))),
    activeDaysWithTx: activeDaysWithTx
  };
}

function getCycleKeyForDate_(dateObj) {
  const iso = Utilities.formatDate(dateObj, TIMEZONE, 'yyyy-MM-dd');
  const p = iso.split('-');
  let y = Number(p[0]), m = Number(p[1]);
  if (Number(p[2]) < PAYDAY_DAY) { m -= 1; if (m < 1) { m = 12; y -= 1; } }
  return y + '-' + ('0' + m).slice(-2);
}

function parseSheetCycleToKey_(label, fallbackDateIso) {
  const s = String(label || '').trim();
  const m = s.match(/^([A-Za-z]{3})\s+(\d{4})$/);
  if (m) {
    const map = { jan: '01', feb: '02', mar: '03', apr: '04', mei: '05', may: '05', jun: '06', jul: '07', agu: '08', aug: '08', sep: '09', okt: '10', oct: '10', nov: '11', des: '12', dec: '12' };
    if (map[m[1].toLowerCase()]) return m[2] + '-' + map[m[1].toLowerCase()];
  }
  if (/^\d{4}-\d{2}$/.test(s)) return s;
  const dt = parseIsoDate_(fallbackDateIso);
  return dt ? getCycleKeyForDate_(dt) : getCycleKeyForDate_(new Date());
}

function cycleKeyToSheetLabel_(cycleKey) {
  if (/^\d{4}-\d{2}$/.test(String(cycleKey || ''))) {
    const p = String(cycleKey).split('-');
    return ID_MONTHS_SHORT[Math.max(0, Math.min(11, Number(p[1]) - 1))] + ' ' + p[0];
  }
  return String(cycleKey || '');
}

function formatCycleDisplayLabel_(cycleKey) {
  if (!cycleKey || !/^\d{4}-\d{2}$/.test(cycleKey)) return String(cycleKey || '');
  const p = cycleKey.split('-');
  const y = Number(p[0]), m = Number(p[1]);
  const startDay = (y === 2026 && m === 12) ? 22 : 24;
  const nextM = m === 12 ? 1 : m + 1;
  const nextY = m === 12 ? y + 1 : y;
  return startDay + ' ' + ID_MONTHS_SHORT[m - 1] + ' ' + y + ' – 23 ' + ID_MONTHS_SHORT[nextM - 1] + ' ' + nextY;
}

function isDebtCategory_(cat) {
  const low = String(cat || '').trim().toLowerCase();
  return DEBT_CATEGORIES.indexOf(low) !== -1;
}

function mapPurposeToSheetCategory_(purposeCat, deskripsi) {
  const p = String(purposeCat || '').trim().toLowerCase();
  const d = String(deskripsi || '').trim().toLowerCase();
  const keys = Object.keys(VALID_SHEET_CATS);
  for (let i = 0; i < keys.length; i++) if (p === VALID_SHEET_CATS[keys[i]].toLowerCase()) return VALID_SHEET_CATS[keys[i]];
  if (/dana cepat|loan#|angsuran jago/.test(d)) return VALID_SHEET_CATS.jagoLoan;
  if (/tokopedia card/.test(d)) return VALID_SHEET_CATS.tokopediaCard;
  if (/kartu kredit bca|cc bca/.test(d)) return VALID_SHEET_CATS.ccBca;
  if (/telkomsel|indihome|biznet|pln|listrik|token|pdam|bpjs|pulsa|paket data|wifi/.test(d)) return VALID_SHEET_CATS.utilitas;
  if (p === 'loans & bills' || p === 'loan' || p === 'bills') return VALID_SHEET_CATS.utilitas;
  if (p === 'food & dining' || p === 'food') return VALID_SHEET_CATS.makanHarian;
  if (p === 'transport') return VALID_SHEET_CATS.transport;
  if (p === 'entertainment') return VALID_SHEET_CATS.entertainment;
  return VALID_SHEET_CATS.rumahTangga;
}

function ensurePurposeColumnHeader_(sh) {
  if (!String(sh.getRange(TX_HEADER_ROW, 9).getValue() || '').trim()) sh.getRange(TX_HEADER_ROW, 9).setValue('Purpose Category');
}

function readDailyExpenseLog_(sh) {
  const lastRow = sh.getLastRow();
  if (lastRow < TX_START_ROW) return [];
  const vals = sh.getRange(TX_START_ROW, 2, lastRow - TX_START_ROW + 1, 8).getValues();
  const out = [];
  for (let i = 0; i < vals.length; i++) {
    const r = vals[i];
    const tanggal = formatDateCell_(r[0]);
    const deskripsi = String(r[3] || '').trim();
    const nominal = parseNumber_(r[4]);
    if (!deskripsi && nominal === 0) continue;
    const siklusRaw = String(r[2] || '').trim();
    out.push({
      rowIndex: TX_START_ROW + i,
      tanggal: tanggal,
      cycle: parseSheetCycleToKey_(siklusRaw, tanggal),
      siklusLabel: siklusRaw,
      kategori: String(r[1] || '').trim() || VALID_SHEET_CATS.rumahTangga,
      purposeCategory: String(r[7] || '').trim(),
      deskripsi: deskripsi,
      nominal: nominal,
      metode: String(r[5] || '').trim() || 'Lainnya',
      catatan: String(r[6] || '').trim()
    });
  }
  return out;
}

function findTransactionRow_(txSheet, payload) {
  const lastRow = txSheet.getLastRow();
  if (lastRow < TX_START_ROW) return 0;
  const targetRow = Number(payload.rowIndex) || 0;
  const targetNominal = parseNumber_(payload.origNominal !== undefined ? payload.origNominal : payload.nominal);
  const targetDate = String(payload.origTanggal || payload.tanggal || '').trim();
  const targetDesc = String(payload.origDeskripsi || payload.deskripsi || '').trim().toLowerCase();
  const gmailIdMatch = extractGmailIdFromText_(payload.origCatatan || payload.catatan || '');
  const vals = txSheet.getRange(TX_START_ROW, 2, lastRow - TX_START_ROW + 1, 7).getValues();
  if (gmailIdMatch) {
    for (let i = 0; i < vals.length; i++) if (String(vals[i][6] || '').indexOf(gmailIdMatch) !== -1) return TX_START_ROW + i;
  }
  if (targetRow >= TX_START_ROW && targetRow <= lastRow && Math.abs(parseNumber_(vals[targetRow - TX_START_ROW][4]) - targetNominal) < 1) return targetRow;
  for (let i = 0; i < vals.length; i++) {
    const rDate = formatDateCell_(vals[i][0]), rDesc = String(vals[i][3] || '').trim().toLowerCase(), rNom = parseNumber_(vals[i][4]);
    if (rDate === targetDate && Math.abs(rNom - targetNominal) < 1 && (!targetDesc || rDesc === targetDesc)) return TX_START_ROW + i;
  }
  return 0;
}

function findNextExpenseRow_(sh) {
  const lastRow = Math.max(TX_START_ROW - 1, sh.getLastRow());
  if (lastRow < TX_START_ROW) return TX_START_ROW;
  const vals = sh.getRange(TX_START_ROW, 2, lastRow - TX_START_ROW + 1, 5).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][3] || '').trim() || parseNumber_(vals[i][4]) > 0) return TX_START_ROW + i + 1;
  }
  return TX_START_ROW;
}

function addExpense_(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(TX_SHEET_NAME);
  if (!sh) throw new Error('Sheet tab "' + TX_SHEET_NAME + '" was not found.');
  ensurePurposeColumnHeader_(sh);
  const tanggal = String(payload.tanggal || Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd')).trim();
  const sheetCycleLabel = cycleKeyToSheetLabel_(getCycleKeyForDate_(parseIsoDate_(tanggal) || new Date()));
  const deskripsi = String(payload.deskripsi || '').trim();
  const nominal = Math.max(0, Math.round(parseNumber_(payload.nominal)));
  const rawCat = String(payload.purposeCategory || payload.kategori || 'Uncategorized').trim();
  if (!deskripsi || nominal <= 0) throw new Error('Description and amount are required.');
  const nextRow = findNextExpenseRow_(sh);
  sh.getRange(nextRow, 2, 1, 8).setValues([[tanggal, mapPurposeToSheetCategory_(rawCat, deskripsi), sheetCycleLabel, deskripsi, nominal, String(payload.metode || 'Lainnya').trim(), String(payload.catatan || '').trim(), rawCat]]);
  sh.getRange(nextRow, 2).setNumberFormat('yyyy-mm-dd');
  sh.getRange(nextRow, 4).setNumberFormat('@');
  sh.getRange(nextRow, 6).setNumberFormat('"Rp"#,##0');
}

function updateExpense_(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(TX_SHEET_NAME);
  if (!sh) throw new Error('Sheet tab "' + TX_SHEET_NAME + '" was not found.');
  ensurePurposeColumnHeader_(sh);
  const matchedRow = findTransactionRow_(sh, payload);
  if (!matchedRow) throw new Error('Transaction not found in sheet.');
  const tanggal = String(payload.tanggal || Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd')).trim();
  const sheetCycleLabel = cycleKeyToSheetLabel_(getCycleKeyForDate_(parseIsoDate_(tanggal) || new Date()));
  const deskripsi = String(payload.deskripsi || '').trim();
  const nominal = Math.max(1, Math.round(parseNumber_(payload.nominal)));
  const purposeCat = String(payload.purposeCategory || payload.kategori || 'Uncategorized').trim();
  sh.getRange(matchedRow, 2, 1, 8).setValues([[tanggal, mapPurposeToSheetCategory_(purposeCat, deskripsi), sheetCycleLabel, deskripsi, nominal, String(payload.metode || 'Lainnya').trim(), String(payload.catatan || '').trim(), purposeCat]]);
  sh.getRange(matchedRow, 2).setNumberFormat('yyyy-mm-dd');
  sh.getRange(matchedRow, 4).setNumberFormat('@');
  sh.getRange(matchedRow, 6).setNumberFormat('"Rp"#,##0');
}

function deleteExpense_(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(TX_SHEET_NAME);
  if (!sh) throw new Error('Sheet tab "' + TX_SHEET_NAME + '" was not found.');
  const matchedRow = findTransactionRow_(sh, payload);
  if (!matchedRow) throw new Error('Transaction not found in sheet.');
  sh.deleteRow(matchedRow);
}

function updateTransactionCategory_(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const txSheet = ss.getSheetByName(TX_SHEET_NAME);
  if (!txSheet) throw new Error('Sheet tab "' + TX_SHEET_NAME + '" was not found.');
  ensurePurposeColumnHeader_(txSheet);
  const newPurpose = String(payload.category || '').trim();
  if (!newPurpose) throw new Error('New category is required.');
  const matchedRow = findTransactionRow_(txSheet, payload);
  if (matchedRow >= TX_START_ROW) {
    const desc = String(txSheet.getRange(matchedRow, 5).getValue() || payload.deskripsi || '');
    txSheet.getRange(matchedRow, 9).setValue(newPurpose);
    txSheet.getRange(matchedRow, 3).setValue(mapPurposeToSheetCategory_(newPurpose, desc));
  }
  const rememberKw = String(payload.rememberKeyword || '').trim().toLowerCase();
  return rememberKw ? upsertCategoryRule_(rememberKw, newPurpose) : readCategoryRules_(ss);
}

function extractGmailIdFromText_(txt) { const m = String(txt || '').match(/\[id:([a-zA-Z0-9_-]+)\]/i); return m ? m[1] : ''; }
function extractTimeMinutes_(txt) { const m = String(txt || '').match(/(\d{1,2}):(\d{2})(?::\d{2})?\s*WIB/i); return m ? Number(m[1]) * 60 + Number(m[2]) : null; }
function extractRefToken_(txt) { const m = String(txt || '').match(/Ref\s+([A-Z0-9\/\-]{8,})/i); return m ? m[1].toUpperCase() : ''; }

function ensureCategoryRulesSheet_(ss) {
  let sh = ss.getSheetByName(CAT_RULES_SHEET_NAME);
  if (!sh) { sh = ss.insertSheet(CAT_RULES_SHEET_NAME); sh.getRange(1, 1, 1, 3).setValues([['Keyword', 'Category', 'Updated At']]); sh.setFrozenRows(1); sh.getRange('A:C').setNumberFormat('@'); }
  return sh;
}
function readCategoryRules_(ss) {
  const sh = ss.getSheetByName(CAT_RULES_SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().filter(function(r) { return String(r[0] || '').trim() && String(r[1] || '').trim(); }).map(function(r) { return { keyword: String(r[0]).trim().toLowerCase(), category: String(r[1]).trim() }; });
}
function upsertCategoryRule_(keyword, category) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(); const sh = ensureCategoryRulesSheet_(ss);
  const kw = String(keyword || '').trim().toLowerCase(), cat = String(category || '').trim();
  if (!kw || !cat) return readCategoryRules_(ss);
  const lastRow = sh.getLastRow(); let found = 0;
  if (lastRow >= 2) { const vals = sh.getRange(2, 1, lastRow - 1, 1).getValues(); for (let i = 0; i < vals.length; i++) if (String(vals[i][0] || '').trim().toLowerCase() === kw) { found = i + 2; break; } }
  if (found) sh.getRange(found, 1, 1, 3).setValues([[kw, cat, nowIso_()]]); else sh.getRange(lastRow + 1, 1, 1, 3).setValues([[kw, cat, nowIso_()]]);
  return readCategoryRules_(ss);
}
function deleteCategoryRule_(keyword) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(); const sh = ss.getSheetByName(CAT_RULES_SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return [];
  const t = String(keyword || '').trim().toLowerCase(), vals = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = vals.length - 1; i >= 0; i--) if (String(vals[i][0] || '').trim().toLowerCase() === t) sh.deleteRow(i + 2);
  return readCategoryRules_(ss);
}

function ensureCustomCategoriesSheet_(ss) {
  let sh = ss.getSheetByName(CUSTOM_CATS_SHEET_NAME);
  if (!sh) { sh = ss.insertSheet(CUSTOM_CATS_SHEET_NAME); sh.getRange(1, 1, 1, 5).setValues([['ID', 'Name', 'Icon', 'Color', 'Updated At']]); sh.setFrozenRows(1); sh.getRange('A:E').setNumberFormat('@'); }
  return sh;
}
function readCustomCategories_(ss) {
  const sh = ss.getSheetByName(CUSTOM_CATS_SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().filter(function(r) { return r[0] && r[1]; }).map(function(r) { return { id: String(r[0]).trim(), name: String(r[1]).trim(), icon: String(r[2] || '🎯').trim(), color: String(r[3] || '#fb923c').trim(), builtin: false }; });
}
function upsertCustomCategory_(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(); const sh = ensureCustomCategoriesSheet_(ss);
  const id = String(payload.id || ('custom_' + new Date().getTime())).trim(), name = String(payload.name || '').trim();
  if (!name) throw new Error('Category name is required.');
  const lastRow = sh.getLastRow(); let found = 0;
  if (lastRow >= 2) { const vals = sh.getRange(2, 1, lastRow - 1, 1).getValues(); for (let i = 0; i < vals.length; i++) if (String(vals[i][0] || '').trim() === id) { found = i + 2; break; } }
  const row = [[id, name, String(payload.icon || '🎯').trim(), String(payload.color || '#fb923c').trim(), nowIso_()]];
  if (found) sh.getRange(found, 1, 1, 5).setValues(row); else sh.getRange(lastRow + 1, 1, 1, 5).setValues(row);
  return readCustomCategories_(ss);
}
function deleteCustomCategory_(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(); const sh = ss.getSheetByName(CUSTOM_CATS_SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return [];
  const t = String(id || '').trim(), vals = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = vals.length - 1; i >= 0; i--) if (String(vals[i][0] || '').trim() === t) sh.deleteRow(i + 2);
  return readCustomCategories_(ss);
}

function ensureSavingGoalsSheet_(ss) {
  let sh = ss.getSheetByName(GOALS_SHEET_NAME);
  if (!sh) { sh = ss.insertSheet(GOALS_SHEET_NAME); sh.getRange(1, 1, 1, 7).setValues([['ID', 'Name', 'Target', 'Saved', 'Target Date', 'Notes', 'Updated At']]); sh.setFrozenRows(1); sh.getRange('A:B').setNumberFormat('@'); sh.getRange('C:D').setNumberFormat('"Rp"#,##0'); sh.getRange('E:G').setNumberFormat('@'); }
  return sh;
}
function readSavingGoals_(ss) {
  const sh = ss.getSheetByName(GOALS_SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues().filter(function(r) { return r[0] && r[1]; }).map(function(r) { return { id: String(r[0]).trim(), name: String(r[1]).trim(), target: Math.max(0, parseNumber_(r[2])), saved: Math.max(0, parseNumber_(r[3])), targetDate: formatDateCell_(r[4]), notes: String(r[5] || '').trim() }; });
}
function upsertSavingGoal_(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(); const sh = ensureSavingGoalsSheet_(ss);
  const id = String(payload.id || ('goal_' + new Date().getTime())).trim(), name = String(payload.name || '').trim();
  if (!name) throw new Error('Saving goal name is required.');
  const lastRow = sh.getLastRow(); let found = 0;
  if (lastRow >= 2) { const vals = sh.getRange(2, 1, lastRow - 1, 1).getValues(); for (let i = 0; i < vals.length; i++) if (String(vals[i][0] || '').trim() === id) { found = i + 2; break; } }
  const row = [[id, name, Math.max(0, Math.round(parseNumber_(payload.target))), Math.max(0, Math.round(parseNumber_(payload.saved))), String(payload.targetDate || '').trim(), String(payload.notes || '').trim(), nowIso_()]];
  if (found) sh.getRange(found, 1, 1, 7).setValues(row); else sh.getRange(lastRow + 1, 1, 1, 7).setValues(row);
  return readSavingGoals_(ss);
}
function deleteSavingGoal_(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(); const sh = ss.getSheetByName(GOALS_SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return [];
  const t = String(id || '').trim(), vals = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = vals.length - 1; i >= 0; i--) if (String(vals[i][0] || '').trim() === t) sh.deleteRow(i + 2);
  return readSavingGoals_(ss);
}

function ensureBalanceCardsSheet_(ss) {
  let sh = ss.getSheetByName(BALANCE_CARDS_SHEET_NAME);
  if (!sh) { sh = ss.insertSheet(BALANCE_CARDS_SHEET_NAME); sh.getRange(1, 1, 1, 8).setValues([['ID', 'Name', 'Amount', 'Type', 'Code', 'Theme', 'Notes', 'Updated At']]); sh.setFrozenRows(1); sh.getRange('A:B').setNumberFormat('@'); sh.getRange('C:C').setNumberFormat('"Rp"#,##0'); sh.getRange('D:H').setNumberFormat('@'); }
  return sh;
}
function readBalanceCards_(ss) {
  const sh = ss.getSheetByName(BALANCE_CARDS_SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues().filter(function(r) { return r[0] && r[1]; }).map(function(r) { return { id: String(r[0]).trim(), name: String(r[1]).trim(), amount: parseNumber_(r[2]), type: String(r[3] || 'Bank').trim(), code: String(r[4] || '').trim(), theme: String(r[5] || 'lavender').trim(), notes: String(r[6] || '').trim() }; });
}
function upsertBalanceCard_(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(); const sh = ensureBalanceCardsSheet_(ss);
  const id = String(payload.id || ('bal_' + new Date().getTime())).trim(), name = String(payload.name || '').trim();
  if (!name) throw new Error('Balance card name is required.');
  const lastRow = sh.getLastRow(); let found = 0;
  if (lastRow >= 2) { const vals = sh.getRange(2, 1, lastRow - 1, 1).getValues(); for (let i = 0; i < vals.length; i++) if (String(vals[i][0] || '').trim() === id) { found = i + 2; break; } }
  const row = [[id, name, Math.round(parseNumber_(payload.amount)), String(payload.type || 'Bank').trim(), String(payload.code || '').trim().toUpperCase().slice(0, 6), String(payload.theme || 'lavender').trim(), String(payload.notes || '').trim(), nowIso_()]];
  if (found) sh.getRange(found, 1, 1, 8).setValues(row); else sh.getRange(lastRow + 1, 1, 1, 8).setValues(row);
  return readBalanceCards_(ss);
}
function deleteBalanceCard_(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(); const sh = ss.getSheetByName(BALANCE_CARDS_SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return [];
  const t = String(id || '').trim(), vals = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = vals.length - 1; i >= 0; i--) if (String(vals[i][0] || '').trim() === t) sh.deleteRow(i + 2);
  return readBalanceCards_(ss);
}

function ensureMainTopUpsSheet_(ss) {
  let sh = ss.getSheetByName(MAIN_TOPUPS_SHEET_NAME);
  if (!sh) { sh = ss.insertSheet(MAIN_TOPUPS_SHEET_NAME); sh.getRange(1, 1, 1, 6).setValues([['ID', 'Amount', 'Note', 'Date', 'Cycle', 'Updated At']]); sh.setFrozenRows(1); sh.getRange('A:A').setNumberFormat('@'); sh.getRange('B:B').setNumberFormat('"Rp"#,##0'); sh.getRange('C:F').setNumberFormat('@'); }
  return sh;
}
function readMainTopUps_(ss) {
  const sh = ss.getSheetByName(MAIN_TOPUPS_SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues().filter(function(r) { return r[0] && parseNumber_(r[1]) !== 0; }).map(function(r) { return { id: String(r[0]).trim(), amount: parseNumber_(r[1]), note: String(r[2] || '').trim(), date: formatDateCell_(r[3]), cycle: String(r[4] || '').trim() }; });
}
function addMainTopUp_(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(); const sh = ensureMainTopUpsSheet_(ss);
  const amount = Math.round(parseNumber_(payload.amount));
  if (amount === 0) throw new Error('Invalid top-up amount.');
  sh.getRange(sh.getLastRow() + 1, 1, 1, 6).setValues([[String(payload.id || ('mtu_' + new Date().getTime())).trim(), amount, String(payload.note || '').trim(), String(payload.date || Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd')).trim(), String(payload.cycle || '').trim(), nowIso_()]]);
  return readMainTopUps_(ss);
}
function deleteMainTopUp_(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(); const sh = ss.getSheetByName(MAIN_TOPUPS_SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return [];
  const t = String(id || '').trim(), vals = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = vals.length - 1; i >= 0; i--) if (String(vals[i][0] || '').trim() === t) sh.deleteRow(i + 2);
  return readMainTopUps_(ss);
}

function ensureActiveLoansSheet_(ss) {
  let sh = ss.getSheetByName(ACTIVE_LOANS_SHEET_NAME);
  if (!sh) { sh = ss.insertSheet(ACTIVE_LOANS_SHEET_NAME); sh.getRange(1, 1, 1, 8).setValues([['Key', 'Name', 'Installment', 'Due Date', 'Balance', 'Payments Left', 'Final Month', 'Updated At']]); sh.setFrozenRows(1); sh.getRange('A:B').setNumberFormat('@'); sh.getRange('C:C').setNumberFormat('"Rp"#,##0'); sh.getRange('D:D').setNumberFormat('@'); sh.getRange('E:E').setNumberFormat('"Rp"#,##0'); sh.getRange('G:H').setNumberFormat('@'); }
  return sh;
}
function readActiveLoans_(ss) {
  const sh = ss.getSheetByName(ACTIVE_LOANS_SHEET_NAME);
  if (!sh) return null;
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues().filter(function(r) { return String(r[1] || '').trim(); }).map(function(r, i) { return { key: String(r[0] || ('loan_' + (i + 1))).trim(), id: String(r[1]).trim(), installment: Math.max(0, parseNumber_(r[2])), dueDate: String(r[3] || '').trim(), balance: Math.max(0, parseNumber_(r[4])), paymentsLeft: Math.max(0, parseNumber_(r[5])), finalMonth: String(r[6] || '').trim() }; });
}
function replaceActiveLoans_(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(); const sh = ensureActiveLoansSheet_(ss);
  const incoming = Array.isArray(payload.loans) ? payload.loans : [];
  if (sh.getLastRow() >= 2) sh.getRange(2, 1, sh.getLastRow() - 1, 8).clearContent();
  const now = nowIso_();
  const rows = incoming.filter(function(l) { return l && String(l.id || l.name || '').trim(); }).map(function(l, i) {
    return [String(l.key || ('loan_' + new Date().getTime() + '_' + i)).trim(), String(l.id || l.name).trim(), Math.max(0, Math.round(parseNumber_(l.installment))), String(l.dueDate || '').trim(), Math.max(0, Math.round(parseNumber_(l.balance))), Math.max(0, Math.round(parseNumber_(l.paymentsLeft))), String(l.finalMonth || '').trim(), now];
  });
  if (rows.length > 0) {
    sh.getRange(2, 1, rows.length, 8).setValues(rows);
    sh.getRange(2, 1, rows.length, 2).setNumberFormat('@');
    sh.getRange(2, 3, rows.length, 1).setNumberFormat('"Rp"#,##0');
    sh.getRange(2, 4, rows.length, 1).setNumberFormat('@');
    sh.getRange(2, 5, rows.length, 1).setNumberFormat('"Rp"#,##0');
    sh.getRange(2, 7, rows.length, 2).setNumberFormat('@');
  }
  return readActiveLoans_(ss) || [];
}

function readDebtSchedule_(ss) {
  const sh = ss.getSheetByName(DEBT_SHEET_NAME);
  if (!sh) return null;
  try {
    return { jagoLoans: sh.getRange('B13:G17').getValues().filter(function(r) { return String(r[0] || '').trim(); }).map(function(r, i) { return { key: 'legacy_' + (i + 1), id: String(r[0]).trim(), installment: Math.max(0, parseNumber_(r[1])), dueDate: String(r[2] || '').trim(), balance: Math.max(0, parseNumber_(r[3])), paymentsLeft: Math.max(0, parseNumber_(r[4])), finalMonth: String(r[5] || '').trim() }; }) };
  } catch (err) { return null; }
}

function setupGmailAutoTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'scanBankEmailsToSheet') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger('scanBankEmailsToSheet').timeBased().everyMinutes(GMAIL_TRIGGER_MINUTES).create();
}

function scanBankEmailsToSheet() {
  const props = PropertiesService.getScriptProperties();
  const nowMs = Date.now();
  const cooldownUntil = Number(props.getProperty(PROP_COOLDOWN_UNTIL) || '0');
  if (cooldownUntil > nowMs) return;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(TX_SHEET_NAME);
    if (!sh) return;

    // Incremental scan using Unix epoch seconds (-2h buffer) so multi-message threads
    // (like BCA "Internet Transaction Journal") never hide new emails.
    const lastScanMs = Number(props.getProperty(PROP_LAST_SCAN_MS) || '0');
    const fallbackMs = nowMs - (3 * 24 * 60 * 60 * 1000);
    const sinceMs = lastScanMs > 0 ? Math.max(fallbackMs, lastScanMs - (GMAIL_LOOKBACK_BUFFER_SEC * 1000)) : fallbackMs;
    const afterEpochSec = Math.floor(sinceMs / 1000);

    const query = 'in:inbox after:' + afterEpochSec + ' (from:bca.co.id OR from:jago.com OR from:banksinarmas.com OR from:bri.co.id OR from:bankmandiri.co.id OR from:blibli.com OR from:tokopedia.com OR from:shopee.co.id OR from:gojek.com OR subject:"QRIS" OR subject:"Pembayaran" OR subject:"Transfer")';
    const threads = GmailApp.search(query, 0, 20);

    if (threads.length === 0) {
      props.setProperty(PROP_LAST_SCAN_MS, String(nowMs));
      return;
    }

    ensurePurposeColumnHeader_(sh);
    const rules = readCategoryRules_(ss);
    const existingIds = {}, existingRefs = {}, existingEntries = [];
    const lastRow = sh.getLastRow();
    if (lastRow >= TX_START_ROW) {
      const vals = sh.getRange(TX_START_ROW, 2, lastRow - TX_START_ROW + 1, 7).getValues();
      for (let i = 0; i < vals.length; i++) {
        const dStr = formatDateCell_(vals[i][0]), kat = String(vals[i][1] || ''), desc = String(vals[i][3] || ''), nom = Math.round(parseNumber_(vals[i][4])), met = String(vals[i][5] || ''), note = String(vals[i][6] || '');
        const eid = extractGmailIdFromText_(note), ref = extractRefToken_(note);
        if (eid) existingIds[eid] = true;
        if (ref) existingRefs[ref] = true;
        if (dStr && nom > 0) existingEntries.push({ tanggal: dStr, timeMin: extractTimeMinutes_(note), nominal: nom, metode: met, isLoan: isLoanEntry_(kat, desc) });
      }
    }

    // Lazy label lookup: only called when a thread actually needs labeling.
    let cachedLabel = null;
    const ensureLabel = function() {
      if (!cachedLabel) cachedLabel = getOrCreateLabel_(GMAIL_LABEL_NAME);
      return cachedLabel;
    };

    const candidates = [];
    const labelledThreads = {};

    for (let t = 0; t < threads.length; t++) {
      const thread = threads[t], messages = thread.getMessages();
      for (let m = 0; m < messages.length; m++) {
        const msg = messages[m];
        const dt = msg.getDate();
        if (dt.getTime() < sinceMs) continue;
        const msgId = msg.getId();
        if (existingIds[msgId]) continue;
        const tanggal = Utilities.formatDate(dt, TIMEZONE, 'yyyy-MM-dd');
        if (tanggal < TRACKING_START_DATE) continue;
        const hhmm = Utilities.formatDate(dt, TIMEZONE, 'HH:mm'), tp = hhmm.split(':'), timeMin = Number(tp[0]) * 60 + Number(tp[1]);
        const subject = String(msg.getSubject() || ''), from = String(msg.getFrom() || ''), body = String(msg.getPlainBody() || '');
        if (isIgnoredEmail_((subject + '\n' + body).toLowerCase())) continue;
        const nominal = parseEmailNominal_(body) || parseEmailNominal_(subject);
        if (!nominal || nominal < 100) continue;
        const metode = detectTransactionSource_(from, subject, body);
        const merchant = extractMerchantName_(subject, body, metode);
        if (isInternalTransfer_(from, subject, body, nominal, merchant)) {
          existingIds[msgId] = true;
          const tid = thread.getId();
          if (!labelledThreads[tid]) { thread.addLabel(ensureLabel()); labelledThreads[tid] = true; }
          continue;
        }
        candidates.push({ thread: thread, msgId: msgId, tanggal: tanggal, hhmm: hhmm, timeMin: timeMin, subject: subject, from: from, body: body, nominal: Math.round(nominal), metode: metode, merchant: merchant, ref: extractRefToken_(body), priority: (metode === 'Blibli' || metode === 'Tokopedia' || metode === 'Gojek' || metode === 'Shopee') ? 0 : 1 });
      }
    }

    candidates.sort(function(a, b) {
      if (a.priority !== b.priority) return a.priority - b.priority;
      if (a.tanggal !== b.tanggal) return a.tanggal < b.tanggal ? -1 : 1;
      return a.timeMin - b.timeMin;
    });

    for (let i = 0; i < candidates.length; i++) {
      const c = candidates[i];
      if (existingIds[c.msgId]) continue;
      if (c.ref && existingRefs[c.ref]) {
        existingIds[c.msgId] = true;
        const tid = c.thread.getId();
        if (!labelledThreads[tid]) { c.thread.addLabel(ensureLabel()); labelledThreads[tid] = true; }
        continue;
      }
      const merchant = c.merchant || extractMerchantName_(c.subject, c.body, c.metode);
      const deskripsi = ((merchant ? '[' + merchant + '] ' : '') + c.subject).replace(/\s+/g, ' ').trim().slice(0, 120);
      const purposeCat = guessEmailCategory_(deskripsi + ' ' + c.body.slice(0, 800), rules);
      const isLoan = isLoanEntry_(purposeCat, deskripsi);
      if (isDuplicateTransaction_(existingEntries, c.tanggal, c.timeMin, c.nominal, c.metode, isLoan)) {
        existingIds[c.msgId] = true;
        const tid = c.thread.getId();
        if (!labelledThreads[tid]) { c.thread.addLabel(ensureLabel()); labelledThreads[tid] = true; }
        continue;
      }

      const noteParts = [c.hhmm + ' WIB'];
      if (c.ref) noteParts.push('Ref ' + c.ref);
      noteParts.push('Auto-Gmail [id:' + c.msgId + ']');
      addExpense_({ tanggal: c.tanggal, purposeCategory: purposeCat, deskripsi: deskripsi, nominal: c.nominal, metode: c.metode, catatan: noteParts.join(' • ') });

      existingIds[c.msgId] = true;
      if (c.ref) existingRefs[c.ref] = true;
      existingEntries.push({ tanggal: c.tanggal, timeMin: c.timeMin, nominal: c.nominal, metode: c.metode, isLoan: isLoan });
      const tid = c.thread.getId();
      if (!labelledThreads[tid]) { c.thread.addLabel(ensureLabel()); labelledThreads[tid] = true; }
    }

    props.setProperty(PROP_LAST_SCAN_MS, String(nowMs));
    props.deleteProperty(PROP_COOLDOWN_UNTIL);
  } catch (err) {
    const msg = String(err && err.message ? err.message : err);
    if (/too many times/i.test(msg)) {
      props.setProperty(PROP_COOLDOWN_UNTIL, String(Date.now() + GMAIL_COOLDOWN_MS));
    }
    throw err;
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}

function isLoanEntry_(kategori, deskripsi) { const t = (String(kategori || '') + ' ' + String(deskripsi || '')).toLowerCase(); return t.indexOf('dana cepat') !== -1 || t.indexOf('loan#') !== -1 || t.indexOf('angsuran jago') !== -1; }
function isInternalTransfer_(from, subject, body, nominal, merchant) {
  const subLow = String(subject || '').toLowerCase();
  const bodyLow = String(body || '').toLowerCase();
  const merchLow = String(merchant || '').toLowerCase().replace(/\s+/g, ' ').trim();
  const combined = subLow + ' ' + bodyLow;
  const fromLow = String(from || '').toLowerCase();

  if (/\b(pindah\s+pocket|pocket|kantong|move\s+money|pindah\s+dana|pindah\s+saldo|rekening\s+sendiri|own\s+account|auto[-\s]?save|tahapan\s+berjangka|deposito)\b/i.test(combined)) {
    return true;
  }

  if (Array.isArray(SELF_ACCOUNT_NAMES)) {
    for (let i = 0; i < SELF_ACCOUNT_NAMES.length; i++) {
      const name = String(SELF_ACCOUNT_NAMES[i] || '').trim().toLowerCase();
      if (!name) continue;
      if (merchLow && merchLow.indexOf(name) !== -1) return true;
      const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      const isJournalOrTransfer = /internet transaction journal|transfer|beneficiary|penerima/.test(combined);
      if (isJournalOrTransfer && new RegExp(escaped, 'i').test(combined)) return true;
    }
  }

  if (subLow.indexOf('internet transaction journal') !== -1 && bodyLow.indexOf('bank jago') !== -1) return true;

  if ((fromLow.indexOf('sinarmas') !== -1 || bodyLow.indexOf('sinarmas') !== -1) &&
      bodyLow.indexOf('bca') !== -1 && nominal >= 1000000) return true;

  return false;
}
function isDuplicateTransaction_(existingEntries, tanggal, timeMin, nominal, metode, isLoan) {
  for (let i = 0; i < existingEntries.length; i++) {
    const e = existingEntries[i];
    if (e.tanggal !== tanggal) continue;
    const diffNom = Math.abs(e.nominal - nominal);
    if (isLoan && e.isLoan) { if (diffNom <= 10) return true; continue; }
    if (diffNom > 3500) continue;
    if (e.timeMin !== null && e.timeMin !== undefined && timeMin !== null && timeMin !== undefined) {
      if (Math.abs(e.timeMin - timeMin) <= 45) return true;
    } else if (diffNom <= 2500 && (e.metode === metode || /bca|va/i.test(e.metode) || /bca|va/i.test(metode))) {
      return true;
    }
  }
  return false;
}

function getOrCreateLabel_(name) { return GmailApp.getUserLabelByName(name) || GmailApp.createLabel(name); }
function isIgnoredEmail_(lowText) {
  const p = [/\botp\b/, /kode verifikasi/, /verification code/, /one time password/, /promo\b/, /cashback/, /voucher/, /diskon/, /uang masuk/, /dana masuk/, /transfer masuk/, /kredit sebesar/, /berhasil diterima/];
  for (let i = 0; i < p.length; i++) if (p[i].test(lowText)) return true;
  return false;
}
function parseEmailNominal_(text) {
  if (!text) return 0;
  const l = String(text).match(/(?:total(?:\s+pembayaran)?|amount|nominal|jumlah|sebesar)\s*[:\-]?\s*(?:IDR|Rp\.?)\s*([0-9][0-9.,]*)/i);
  if (l && parseNumber_(l[1]) >= 100) return parseNumber_(l[1]);
  const m = String(text).match(/(?:IDR|Rp\.?)\s*([0-9][0-9.,]*)/i);
  return m ? parseNumber_(m[1]) : 0;
}
function detectTransactionSource_(from, subject, body) {
  const full = (from + ' ' + subject + ' ' + String(body || '')).toLowerCase();
  if (full.indexOf('blibli') !== -1 || full.indexOf('global digital niaga') !== -1 || /\bbli[\-\s]/.test(full)) return 'Blibli';
  if (full.indexOf('tokopedia') !== -1 || full.indexOf('tokped') !== -1) return 'Tokopedia';
  if (full.indexOf('gojek') !== -1 || full.indexOf('gopay') !== -1 || full.indexOf('dompet anak bangsa') !== -1 || full.indexOf('gofood') !== -1 || full.indexOf('goride') !== -1 || full.indexOf('gocar') !== -1) return 'Gojek';
  if (full.indexOf('shopee') !== -1 || full.indexOf('shopeepay') !== -1 || full.indexOf('airpay') !== -1) return 'Shopee';
  const hdr = (from + ' ' + subject + ' ' + String(body || '').slice(0, 300)).toLowerCase();
  if (hdr.indexOf('jago') !== -1) return 'Bank Jago';
  if (hdr.indexOf('sinarmas') !== -1) return 'Bank Sinarmas';
  if (hdr.indexOf('bca') !== -1) return 'BCA';
  if (hdr.indexOf('bri') !== -1 || hdr.indexOf('brimo') !== -1) return 'BRI';
  if (hdr.indexOf('mandiri') !== -1 || hdr.indexOf('livin') !== -1) return 'Mandiri';
  return 'Lainnya';
}
function extractMerchantName_(subject, body, metode) {
  const patterns = [/(?:beneficiary name|nama penerima|penerima|nama perusahaan|company name|merchant)\s*[:\-]\s*([^\r\n]{3,42})/i, /pembayaran\s+(?:di|ke)\s+([^\r\n]{3,36})/i];
  const bad = /^(payment successful|t successful|bca account|bca virtual|bca virtual account|virtual account|bank jago|transfer|berhasil|loan)$/i;
  for (let i = 0; i < patterns.length; i++) {
    const m = String(body || '').match(patterns[i]) || String(subject || '').match(patterns[i]);
    if (m && m[1]) { const c = m[1].replace(/\s+/g, ' ').trim(); if (c && !bad.test(c)) return c.slice(0, 36); }
  }
  return metode && metode !== 'Lainnya' ? metode : '';
}
function guessEmailCategory_(text, rules) {
  const low = String(text || '').toLowerCase();
  if (Array.isArray(rules)) for (let i = 0; i < rules.length; i++) if (rules[i].keyword && low.indexOf(String(rules[i].keyword).toLowerCase()) !== -1) return rules[i].category;
  if (low.indexOf('#food') !== -1 || low.indexOf('#makan') !== -1) return 'Food & Dining';
  if (low.indexOf('#groceries') !== -1 || low.indexOf('#belanja') !== -1) return 'Groceries';
  if (low.indexOf('#shopping') !== -1) return 'Shopping';
  if (low.indexOf('#transport') !== -1) return 'Transport';
  if (low.indexOf('#health') !== -1) return 'Health';
  if (low.indexOf('#loan') !== -1 || low.indexOf('#bill') !== -1) return 'Loans & Bills';
  const kwMap = [
    { cat: 'Loans & Bills', words: ['telkomsel', 'indihome', 'biznet', 'pln', 'listrik', 'token', 'pdam', 'bpjs', 'xl ', 'indosat', 'smartfren', 'pulsa', 'paket data', 'cicilan', 'angsuran', 'pinjaman', 'paylater', 'kartu kredit', 'pajak', 'sewa', 'jago dana'] },
    { cat: 'Food & Dining', words: ['kopi', 'coffee', 'cafe', 'resto', 'warung', 'makan', 'gofood', 'grabfood', 'shopeefood', 'starbucks', 'fore', 'kenangan', 'mcd', 'kfc', 'hokben', 'mixue', 'bakery'] },
    { cat: 'Groceries', words: ['indomaret', 'alfamart', 'alfamidi', 'superindo', 'hypermart', 'transmart', 'farmers', 'ranch', 'hero', 'sayurbox', 'astro', 'segari', 'pasar'] },
    { cat: 'Transport', words: ['gojek', 'goride', 'gocar', 'grab', 'bluebird', 'bensin', 'pertamina', 'shell', 'spbu', 'parkir', 'tol', 'e-toll', 'flazz', 'kai', 'mrt', 'transjakarta'] },
    { cat: 'Shopping', words: ['tokopedia', 'shopee', 'blibli', 'lazada', 'uniqlo', 'zara', 'ikea', 'ace hardware', 'miniso', 'sociolla', 'mr.diy', 'mr diy'] },
    { cat: 'Entertainment', words: ['netflix', 'spotify', 'youtube', 'disney', 'xxi', 'cgv', 'cinepolis', 'steam', 'playstation', 'apple', 'google play'] },
    { cat: 'Health', words: ['apotek', 'kimia farma', 'k24', 'halodoc', 'alodokter', 'rumah sakit', 'klinik', 'dokter', 'guardian', 'watson'] }
  ];
  for (let i = 0; i < kwMap.length; i++) for (let j = 0; j < kwMap[i].words.length; j++) if (low.indexOf(kwMap[i].words[j]) !== -1) return kwMap[i].cat;
  return 'Uncategorized';
}

function nowIso_() { return Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd'T'HH:mm:ssXXX"); }
function formatDateCell_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) return Utilities.formatDate(val, TIMEZONE, 'yyyy-MM-dd');
  const s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const parsed = new Date(s);
  return !isNaN(parsed.getTime()) ? Utilities.formatDate(parsed, TIMEZONE, 'yyyy-MM-dd') : s;
}
function parseIsoDate_(str) { const m = String(str || '').trim().match(/^(\d{4})-(\d{2})-(\d{2})$/); return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12, 0, 0) : null; }
function parseNumber_(val) {
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  let s = String(val || '').trim().replace(/[^\d.,\-]/g, '');
  if (!s) return 0;
  const lc = s.lastIndexOf(','), ld = s.lastIndexOf('.');
  if (lc > -1 && ld > -1) s = lc > ld ? s.replace(/\./g, '').replace(',', '.') : s.replace(/,/g, '');
  else if (lc > -1) s = (s.length - lc - 1 === 3) ? s.replace(/,/g, '') : s.replace(',', '.');
  else if (ld > -1 && s.length - ld - 1 === 3) s = s.replace(/\./g, '');
  const n = Number(s);
  return isNaN(n) ? 0 : n;
}
