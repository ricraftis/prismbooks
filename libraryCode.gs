/**
 * Prism Ledger Core — LedgerCore Library (PRISM_VERSION)
 * Copyright Prism Business Initiatives
 * Support: support@prismbusiness.au
 *
 * ARCHITECTURE:
 *   This script is the LedgerCore LIBRARY project. It is attached to the
 *   Master Template's bound wrapper script (prism-wrapper-refactored.gs),
 *   which forwards every menu/dialog/trigger call here. This keeps the IP
 *   in one controlled project — club copies never contain this code.
 *
 *   Upgrades: clubs re-copy the Master Template via "✨ Upgrade to Latest
 *   Version"; makeCopy preserves the pinned library reference, so the new
 *   copy picks up the published library version automatically. Existing
 *   books can also take a pure-library release in place — see
 *   RELEASE-PROTOCOL.md "In-place library update".
 *
 *   Release process: see RELEASE-PROTOCOL.md. Developer changelog:
 *   CHANGELOG.md (searchable, one entry per change ID PL-<ver>-<seq>).
 *
 * CHANGES (v8.13.29 — current release only; full history in CHANGELOG.md):
 *   - Archive Reconciliation tested the columnar layout at A4, but the recon
 *     sheet marks it at A5. Archiving a current book therefore ran the legacy
 *     single-account reader, wrote a junk _ReconLog row and never rolled the
 *     period. Both layout checks now read A5.
 */

var PRISM_VERSION = '8.13.29';
var PRISM_SUPPORT_EMAIL = 'support@prismbusiness.au';
// PL-872-001: the bound script (wrapper) MUST match the library — a stale
// wrapper is the #1 deployment failure (missing forwarders => "can't find
// script"). The wrapper passes its WRAPPER_VERSION to onOpen; mismatch toasts.
var REQUIRED_WRAPPER_VERSION = '8.7.12';   // PL-B24/B29: books need the 8.7.12 wrapper

function getVersion() { return PRISM_VERSION; }

function showAbout() {
  // PL-873-015: A2 of the README prints 'Ledger Core v<X> — matches About'.
  // The About dialog says the same words so the two can be compared at a
  // glance (user: differing labels made version checking confusing).
  // PL-898-005: also answers "are my backups actually on?" — the #1 silent
  // failure in the field. Shows the nightly heartbeat when it exists.
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = readSettings(ss);
  var tz = ss.getSpreadsheetTimeZone();
  var bkLine;
  if (String(s.backupsOff) === 'yes') {
    bkLine = 'Daily backups: OFF (re-enable via Ledger Tools)';
  } else if (s.lastBackupRun) {
    try {
      var dL = (s.lastBackupRun instanceof Date) ? s.lastBackupRun : new Date(s.lastBackupRun);
      bkLine = 'Daily backups: ON — last ran ' + Utilities.formatDate(dL, tz, 'dd MMM yyyy HH:mm');
    } catch (eL) { bkLine = 'Daily backups: ON'; }
  } else {
    bkLine = 'Daily backups: ON — first run tonight ~2am';
  }
  SpreadsheetApp.getUi().alert(
    'Ledger Core v' + PRISM_VERSION + '\n' +
    bkLine + '\n' +
    'Copyright Prism Business Initiatives\n' +
    'Support: ' + PRISM_SUPPORT_EMAIL
  );
}

// License gate seam — future per-club key validation goes here.
// Called before building the menu and before any build/migration.
function checkLicense() {
  return true;
}

// ============================================================
//  ONOPEN — Dynamic Menu Engine
// ============================================================

function onOpen(e, wrapperVersion) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  // PL-8116-001: never build menus or run heals on the Master Script Holder.
  // Silent by design — the sheet itself carries the "do not edit" notice.
  if (ss.getId() === LIBRARY_HOST_ID) return;
  if (!checkLicense()) return;
  var ui = SpreadsheetApp.getUi();
  // PL-872-001: wrapper handshake — warn loudly when the bound script is
  // stale (pre-8.7.2 wrappers don't pass a version at all).
  if (wrapperVersion !== REQUIRED_WRAPPER_VERSION) {
    try {
      ss.toast('Bound script is ' + (wrapperVersion || 'out of date (pre-8.7.2)') +
        ' — this library needs ' + REQUIRED_WRAPPER_VERSION +
        '. Re-paste the bound script from MASTER-TEMPLATE.md; some menu items will fail until then.',
        '⚠️ Wrapper Out of Date', 12);
    } catch (eT) {}
  }
  var isSetup = ss.getSheetByName('_Settings') !== null;
  var menu = ui.createMenu('📋 Ledger Tools');

  // PL-872-002: TEMPLATE MODE — the Master Template is the mold, not a ledger.
  // Running Upgrade here copies the template onto itself (junk "Community
  // Club" output) — the 1-Sep inadvertent-upgrade incident. On the template
  // itself the Upgrade item does not exist; copies have different IDs and
  // get the full menu.
  var isTemplate = false;
  try { isTemplate = ss.getId() === MASTER_TEMPLATE_ID; } catch (eId) {}
  if (isTemplate) {
    ensureWelcomeSheet(ss);   // PL-873-009: replace the legacy text welcome page once
    ss.toast('This is the Master Template — the mold for new ledgers. Upgrades happen in club ledger files, never here.', '🏭 Master Template', 10);
    menu.addItem('🚀 Start Initial Setup (demo build)', 'setupAndBuildLedger')
        .addItem('🖼 Apply Welcome Logo', 'applyWelcomeLogo')
        .addSeparator()
        .addItem('ℹ️ About Prism Ledger', 'showAbout');
    menu.addToUi();
    return;
  }
  
  ss.toast('Loading Ledger Tools menu...', '⏳ System Initializing', 4);
  
  // PL-898-030: nav band landing heal — MUST run before every other heal so
  // they all see the new one-row-shifted geometry. No-ops on current books.
  if (isSetup) {
    try { ensureNavBand_(ss); } catch (eNB) { Logger.log('nav band heal: ' + eNB.message); }
  }
  // PL-8117-002: cashbook headings, B/K/N ARRAYFORMULAs and frozen labels.
  // Signature-gated on A2 reading 'Date', so a healthy book pays two reads.
  if (isSetup) {
    try { ensureCashbookShape_(ss); } catch (eCS) { Logger.log('cashbook shape heal: ' + eCS.message); }
  }
  // PL-8118-001: the import log is a helper tab like _ReconLog and belongs
  // hidden. A failed hide left it in the tab bar, where an empty log reads to
  // a treasurer as "the import did nothing".
  if (isSetup) {
    try {
      var sqLogTab = ss.getSheetByName('_SquareImportLog');
      if (sqLogTab && !sqLogTab.isSheetHidden()) sqLogTab.hideSheet();
    } catch (eLH) { Logger.log('square log hide: ' + eLH.message); }
  }
  // PL-890-001: keep the A&L Cash-at-Bank cell honest — re-stamp the formula
  // if a Temporary-Unlock tamper blanked it. No-ops when the tab doesn't
  // exist (pre-setup books, the Master Template) and never throws.
  ensureAssetsCashAtBankFormula(ss);
  // PL-890-002: if the A&L tab is missing on a configured book (a swallowed
  // Phase 10c failure), rebuild it once and say so.
  if (isSetup && ensureAssetsLiabilitiesSheet(ss, null)) {
    ss.toast('6. Assets & Liabilities was missing — rebuilt it now.', '🛠 Self-Heal', 8);
  }
  // PL-890-003: refresh a README rendered by an older build (stale/missing
  // B1 stamp) — covers re-pins and upgrades with no menu action needed.
  if (isSetup) ensureReadmeCurrent(ss);
  // PL-898-027: visual identity — tab colours, cashbook banding/gridlines.
  // Format-only, never touches values; silent when already current.
  if (isSetup) {
    try { ensureTabColours_(ss); } catch (eV1) { Logger.log('tab colour heal: ' + eV1.message); }
    try { applyCashbookVisuals_(ss.getSheetByName('1. Cashbook')); } catch (eV2) { Logger.log('cashbook visual heal: ' + eV2.message); }
    // PL-898-033: dress the remaining tabs like the I&E (format-only,
    // signature-gated: already-styled tabs return after one cheap read).
    try { if (typeof applyDashboardVisuals_ === 'function') applyDashboardVisuals_(ss.getSheetByName('4. Member Dashboard')); } catch (eV3) { if (typeof Logger !== 'undefined') Logger.log('dashboard visual heal: ' + eV3.message); }
    try { if (typeof applyFundsVisuals_ === 'function') applyFundsVisuals_(ss.getSheetByName('3. Restricted Funds')); } catch (eV4) { if (typeof Logger !== 'undefined') Logger.log('funds visual heal: ' + eV4.message); }
    try { if (typeof applyReconVisuals_ === 'function') applyReconVisuals_(ss.getSheetByName('2. Bank Reconciliation')); } catch (eV5) { if (typeof Logger !== 'undefined') Logger.log('recon visual heal: ' + eV5.message); }
    try { if (typeof applyAssetsVisuals_ === 'function') applyAssetsVisuals_(ss.getSheetByName('6. Assets & Liabilities')); } catch (eV6) { if (typeof Logger !== 'undefined') Logger.log('A&L visual heal: ' + eV6.message); }
    try { if (typeof ensureReconPolish_ === 'function') ensureReconPolish_(ss); } catch (eRP) { if (typeof Logger !== 'undefined') Logger.log('recon polish: ' + eRP.message); }
  }
  
  if (!isSetup) {
    menu.addItem('🚀 Start Initial Setup', 'setupAndBuildLedger')
        .addSeparator()
        .addItem('✨ Upgrade to Latest Version', 'startUpgradeMigration');
  } else {
    // PL-B29: one door for every entry — a split is just an entry with more
    // than one line (Ric, 2026-10-28: "can one document cover both").
    menu.addItem('➕ New Transaction', 'showSplitTxnWizard');
    if (readSettings(ss).cardTerminal === 'Square') menu.addItem('💳 Import Square Report', 'showSquareImportDialog');
    menu.addItem('🏷️ Add / Edit Categories', 'goToCategories')
        .addItem('➕ Add Category', 'addCategory')
        .addItem('↕️ Re-sort Categories', 'sortCategoriesByType')
        .addItem('🧾 Rebuild I&E from Categories', 'rebuildIncomeExpenditure')
        .addItem('🧹 Clear Suspense Account', 'openSuspenseClearing');
    // PL-B24: only where the bound script carries its forwarder (8.7.11+), so
    // an old wrapper never shows a menu item that would fail silently.
    if (wrapperAtLeast_(wrapperVersion, '8.7.11')) menu.addItem('🔎 Check This Month', 'checkThisMonth');
    menu.addItem('🔁 Rebuild Bank Reconciliation', 'rebuildBankReconciliation')
        .addItem('🌱 Seed Recon Log (first upgrade)', 'seedReconLog')
        .addItem('↕️ Sort Cashbook by Date', 'sortCashbookByDate')
        .addItem('🖨 Refresh README', 'refreshReadmeOnly')
        .addSeparator()
        .addItem('➕ Add Bank Account', 'addBankAccount')
        .addItem('➖ Remove Bank Account', 'removeBankAccount')
        .addSeparator()
        .addItem('✨ Upgrade to Latest Version', 'startUpgradeMigration')
        .addItem('⚠️ Re-run Setup (Wipes Data)', 'setupAndBuildLedger')
        .addSeparator()
        .addItem('🔒 Toggle Formula Protection', 'toggleFormulaProtection')
        .addItem('🔓 Temporary Unlock…', 'temporaryUnlock')
        .addItem('🔒 Re-lock Now', 'relockNow')
        .addSeparator()
        .addItem('📁 Archive Snapshot Now', 'archiveLedgerToDrive')
        .addItem('📋 Archive Reconciliation', 'archiveReconciliation')
        .addItem('⏰ Install Monthly Archive Trigger', 'installArchiveTrigger')
        .addItem('🔄 Backup Status / Re-enable', 'installDailyBackupTrigger')
        .addSeparator()
        .addItem('♻️ Restore Data from Backup', 'restoreFromBackup');
  }
  
  menu.addSeparator()
      .addItem('ℹ️ About Prism Ledger', 'showAbout');
  menu.addToUi();

  // PL-898-004: nudge when a completed reconciliation was never archived.
  // Guarded: template books skip (no recon), failures never block the menu.
  try {
    if (!isTemplate) promptIfReconUnarchived(ui, ss);
  } catch (ePrompt) { Logger.log('recon prompt: ' + ePrompt.message); }

  // PL-898-005: backups default-ON with self-heal — re-arms the nightly
  // trigger in any set-up book that lost it (upgrade, copy, restore).
  try {
    if (!isTemplate) ensureBackupTrigger_(ss);
  } catch (eBk2) { Logger.log('backup self-heal: ' + eBk2.message); }

  // PL-898-021: update beacon — a stale book announces itself (Ric: critical
  // UI; library-pin staleness is otherwise invisible, the 2026-10-11 RSL
  // books case). Club copies only; template, pre-setup books, and any book
  // already current stay silent. Never throws; silent offline.
  try {
    if (!isTemplate && isSetup) checkForUpdateBeacon_(ss, ui);
  } catch (eBeacon) { Logger.log('update beacon: ' + eBeacon.message); }

  // PL-B30: put the most frequent action where the work happens — a button on the
  // Cashbook, and a single prompt when the book looks untouched. Never throws, and
  // a blocked dialog just means the book opens as it always did.
  try {
    if (!isTemplate && isSetup) { ensureEntryButton_(ss); promptEntryIfDue_(ui, ss); }
  } catch (eEntry) { Logger.log('entry prominence: ' + eEntry.message); }

  // PL-898-012: rebuild pre-8.9.24 dashboards (old table/headline) on open —
  // pinning the library doesn't re-run the builder.
  try {
    if (!isTemplate) refreshDashboardIfStale_(ss);
  } catch (eDash) { Logger.log('dash heal: ' + eDash.message); }
  // PL-898-016: same self-heal for the I&E (old Custom-Range layout →
  // Current Month / Last Month / Year to Date).
  try {
    if (!isTemplate) refreshIncomeExpenditureIfStale_(ss);
  } catch (eIeH) { Logger.log('I&E heal: ' + eIeH.message); }
  // PL-898-016b (Ric: "the bank rec still has the old dates"): standing
  // books keep the yyyy-mm-dd cell formats the old builder wrote — re-apply
  // the Australian display format on open (format only; values untouched).
  try {
    if (!isTemplate) {
      var recD = ss.getSheetByName('2. Bank Reconciliation');
      if (recD) recD.getRange(5, 1, 3, 52).setNumberFormat('dd/mm/yyyy');
      var dashD = ss.getSheetByName('4. Member Dashboard');
      if (dashD) dashD.getRange('B8').setNumberFormat('dd/mm/yyyy');
      var alD = ss.getSheetByName('6. Assets & Liabilities');
      if (alD) alD.getRange('B8').setNumberFormat('dd/mm/yyyy');
    }
  } catch (eFmt) { Logger.log('date fmt heal: ' + eFmt.message); }
  // PL-898-028: dashboard Restricted refresh (opening balances included).
  try {
    if (!isTemplate) ensureDashboardRestrictedFormula_(ss);
  } catch (eDr) { Logger.log('dash restricted heal: ' + eDr.message); }
}

// ============================================================
//  VISUAL IDENTITY (PL-898-027) — Ric-approved palette from the
//  2026-10-15 mock review. Tab colours carry meaning (blue = type
//  here, amber = month-end check, the rest read-only answers), the
//  cashbook stripes rows so the eye holds a line, and the I&E is
//  built to print and to read on a phone. ALL of this is formatting:
//  it lives in the BOOK, so standing books land it through the
//  onOpen heals below after their next re-pin (builders only run on
//  fresh builds/rebuilds).
// ============================================================

var TAB_COLOURS = {
  '0. README': '#1D2A45',
  '1. Cashbook': '#4F5DFF',
  '2. Bank Reconciliation': '#F5B547',
  '3. Restricted Funds': '#7C3AED',
  '4. Member Dashboard': '#0E7490',
  '5. Income & Expenditure': '#2E7D32',
  '6. Assets & Liabilities': '#475569',
  '_Lists': '#C7D0E0',
  '_Settings': '#C7D0E0',
  '_Permissions': '#C7D0E0',
  '_ReconLog': '#C7D0E0',
  '_SquareImportLog': '#C7D0E0',
  '_ArchiveLog': '#C7D0E0'
};

// Paint every known tab; idempotent, per-sheet guarded (hidden helper
// tabs included — they stay hidden but are coloured for support views).
function ensureTabColours_(ss) {
  if (!ss) return;
  Object.keys(TAB_COLOURS).forEach(function(name) {
    try {
      var sh = ss.getSheetByName(name);
      if (!sh) return;
      if (String(sh.getTabColor() || '').toUpperCase() !== TAB_COLOURS[name].toUpperCase()) {
        sh.setTabColor(TAB_COLOURS[name]);
      }
    } catch (e) { /* per-sheet: one failure never stops the rest */ }
  });
}

// Cashbook visuals: 11pt header, gridlines off, and the two conditional
// format rules. The stripe rule MUST be conditional formatting: the
// chronological sort ends with setBackground(null) over A3:N1001 (and
// every import/split re-sort repeats it), so a painted banding would be
// wiped on the first sort. The formula stripes alternate rows inside
// each month block — month title rows carry the em-dash label in column
// D and are excluded, and the title count is constant within a block so
// the parity restarts naturally. The Check rule keeps OK quiet and
// marks anything else amber (never red — red/green colour-blind rule).
function applyCashbookVisuals_(cb) {
  if (!cb) return;
  try {
    cb.getRange('A2:N2').setFontWeight('bold').setBackground('#2F3542').setFontColor('#FFFFFF')
      .setFontSize(11).setHorizontalAlignment('left');
  } catch (eH) {}
  try { if (!cb.hasHiddenGridlines()) cb.setHiddenGridlines(true); } catch (eG) {}
  try {
    if (cb.getConditionalFormatRules().length === 0) {
      cb.setConditionalFormatRules([
        SpreadsheetApp.newConditionalFormatRule()
          .whenFormulaSatisfied('=AND(NOT(REGEXMATCH($D3,"^—.*—$")),LEN($A3&$C3&$D3&$E3&$F3&$G3&$H3&$I3&$J3&$L3&$M3)>0,ISEVEN(ROW()-COUNTIF($D$3:$D3,"—*—")))')
          .setBackground('#F1F4F9')
          .setRanges([cb.getRange('A3:N1001')])
          .build(),
        SpreadsheetApp.newConditionalFormatRule()
          .whenFormulaSatisfied('=AND($N3<>"",$N3<>"OK")')
          .setBold(true).setFontColor('#B45309')
          .setRanges([cb.getRange('N3:N1001')])
          .build()
      ]);
    }
  } catch (eC) {}
}

// ============================================================
//  TAB VISUALS (PL-898-033) — dress 2. Bank Reconciliation,
//  3. Restricted Funds, 4. Member Dashboard and 6. Assets &
//  Liabilities in the same attire as the Income & Expenditure
//  (PL-898-027): big navy titles, dark table headers, light section
//  bands, card strip for the headline figures, amber attention,
//  gridlines off. FORMAT ONLY for existing books: no row moves, no
//  value writes over data (the one exception is the A&L NET POSITION
//  bar, written only into an empty row 37). Each apply*_ is
//  idempotent, signature-gated on the 16pt title (set LAST so a
//  half-applied tab retries next open) and never throws.
// ============================================================
var VIS_TITLE_PT = 16;

function visStyled_(sheet, row, col) {
  try { return sheet.getRange(row, col).getFontSize() === VIS_TITLE_PT; } catch (e) { return false; }
}

function applyDashboardVisuals_(dash) {
  if (!dash) return;
  try {
    if (visStyled_(dash, 2, 1)) return;
    dash.getRange('A3').setFontSize(11).setFontColor('#475569');
    // Headline strip rows 5-7 become the card block (Ric's mock): light fill,
    // edges, taller rows, labels small grey, figures big bold.
    dash.getRange('A5:B7').setBackground('#F7F8FB')
      .setBorder(true, true, true, true, null, null, '#D8DEE8', SpreadsheetApp.BorderStyle.SOLID);
    dash.getRange('A5:A7').setFontSize(10).setFontColor('#475569');
    dash.getRange('B5:B7').setFontSize(14);
    dash.setRowHeight(5, 24); dash.setRowHeight(6, 28); dash.setRowHeight(7, 28);
    dash.getRange('A5:A11').setFontWeight('bold');
    dash.getRange('A8:A11').setFontSize(11);
    dash.getRange('B9:B11').setFontSize(11);
    dash.setRowHeight(15, 24);
    try { if (!dash.hasHiddenGridlines()) dash.setHiddenGridlines(true); } catch (eG) {}
    dash.setColumnWidth(1, 260); dash.setColumnWidth(2, 170);
    dash.setColumnWidth(3, 110); dash.setColumnWidth(4, 150); dash.setColumnWidth(5, 130);
    dash.getRange('A2').setFontSize(VIS_TITLE_PT).setFontWeight('bold').setFontColor('#1D2A45');
  } catch (eD) { Logger.log('applyDashboardVisuals_: ' + eD.message); }
}

function applyFundsVisuals_(funds) {
  if (!funds) return;
  try {
    if (visStyled_(funds, 2, 1)) return;
    // Locate fund blocks by their balance-row label (position-tolerant: works
    // on standing books whatever row the blocks start at).
    var last = Math.min(Math.max(funds.getLastRow(), 4), 201);
    var colA = funds.getRange(1, 1, last, 1).getValues();
    for (var i = 0; i < colA.length; i++) {
      if (String(colA[i][0]).trim() !== 'Current restricted cash balance:') continue;
      var balRow = i + 1, blockTop = balRow - 5;
      try { funds.getRange(blockTop, 1, blockTop === balRow ? 1 : balRow - blockTop + 1, 2)
        .setBorder(true, true, true, true, null, null, '#D8DEE8', SpreadsheetApp.BorderStyle.SOLID); } catch (eB1) {}
      try { funds.getRange(blockTop, 1, 1, 2).setFontSize(12); } catch (eB2) {}
      try { funds.getRange(balRow, 1, 1, 2).setBackground('#F7F8FB').setFontWeight('bold').setFontSize(12)
        .setBorder(true, null, null, null, null, null, '#7C3AED', SpreadsheetApp.BorderStyle.SOLID); } catch (eB3) {}
      try { funds.setRowHeight(blockTop, 24); funds.setRowHeight(balRow, 24); } catch (eB4) {}
    }
    funds.getRange('B4:B201').setNumberFormat('$#,##0.00;($#,##0.00);"-"');
    try { if (!funds.hasHiddenGridlines()) funds.setHiddenGridlines(true); } catch (eG) {}
    funds.setColumnWidth(1, 300); funds.setColumnWidth(2, 170);
    funds.getRange('A2').setFontSize(VIS_TITLE_PT).setFontWeight('bold').setFontColor('#1D2A45');
  } catch (eF) { Logger.log('applyFundsVisuals_: ' + eF.message); }
}

function applyReconVisuals_(rec) {
  if (!rec) return;
  try {
    if (visStyled_(rec, 2, 1)) return;
    rec.getRange('A3').setFontSize(10).setFontColor('#475569');
    var n = Math.max(rec.getLastColumn() - 1, 1);   // bank columns start at B
    [10, 16, 19].forEach(function(r) {
      try { rec.getRange(r, 1, 1, n + 1).setBackground('#EAEEF3').setFontWeight('bold').setFontSize(11).setFontColor('#1D2A45'); } catch (eB) {}
      try { rec.setRowHeight(r, 24); } catch (eH) {}
    });
    [5, 6, 7, 8].forEach(function(r) { try { rec.setRowHeight(r, 24); } catch (eH1) {} });
    try { rec.getRange('A5').setFontSize(11).setFontColor('#475569'); } catch (e5) {}
    try { rec.getRange(5, 2, 1, n).setHorizontalAlignment('right'); } catch (e5b) {}
    try { rec.setRowHeight(20, 24); rec.setRowHeight(21, 26); } catch (eH2) {}
    try { if (!rec.hasHiddenGridlines()) rec.setHiddenGridlines(true); } catch (eG) {}
    rec.getRange('A2').setFontSize(VIS_TITLE_PT).setFontWeight('bold').setFontColor('#1D2A45');
  } catch (eR) { Logger.log('applyReconVisuals_: ' + eR.message); }
}

function applyAssetsVisuals_(al) {
  if (!al) return;
  try {
    if (visStyled_(al, 2, 1)) return;
    al.getRange('A3:A5').setFontSize(10).setFontColor('#475569');
    try { al.getRange('A10:D10').setBackground('#2F3542').setFontColor('#FFFFFF').setFontWeight('bold'); } catch (e1) {}
    try { al.getRange('A24:D24').setBackground('#2F3542').setFontColor('#FFFFFF').setFontWeight('bold'); } catch (e2) {}
    try { al.getRange('A11:D11').setBackground('#2F3542').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(11); } catch (e3) {}
    try { al.getRange('A25:D25').setBackground('#2F3542').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(11); } catch (e4) {}
    try { al.getRange('A22:D22').setBackground('#F7F8FB').setFontWeight('bold')
      .setBorder(true, null, null, null, null, null, '#1D2A45', SpreadsheetApp.BorderStyle.SOLID_MEDIUM); } catch (e5) {}
    try { al.getRange('A36:D36').setBackground('#F7F8FB').setFontWeight('bold')
      .setBorder(true, null, null, null, null, null, '#1D2A45', SpreadsheetApp.BorderStyle.SOLID_MEDIUM); } catch (e6) {}
    // NET POSITION bar (row 37): written ONLY into an empty row, so it can
    // never sit on a committee member's own text.
    try {
      if (String(al.getRange(37, 1).getValue() || '') === '' && String(al.getRange(37, 3).getValue() || '') === '') {
        al.getRange(37, 1).setValue('NET POSITION');
        al.getRange(37, 3).setFormula('=C22-C36');
        al.getRange('A37:D37').setBackground('#1D2A45').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(12);
        al.getRange(37, 3).setNumberFormat('$#,##0.00;($#,##0.00);"-"');
        al.setRowHeight(37, 26);
      }
    } catch (e7) {}
    [10, 11, 22, 24, 25, 36].forEach(function(r) { try { al.setRowHeight(r, 22); } catch (eH) {} });
    try { if (!al.hasHiddenGridlines()) al.setHiddenGridlines(true); } catch (eG) {}
    al.getRange(2, 1).setFontSize(VIS_TITLE_PT).setFontWeight('bold').setFontColor('#1D2A45');
  } catch (eA) { Logger.log('applyAssetsVisuals_: ' + eA.message); }
}

// PL-898-037: recon polish that runs on EVERY open (not behind the visuals
// signature gate — that gate had already been satisfied when the alignment
// fix shipped, so standing books never got it). Idempotent and cheap: row-5
// bank names right-aligned over their number columns, and each column's
// opening formula refreshed to the current 3-tier shape.
function ensureReconPolish_(ss) {
  try {
    if (!ss) return;
    var rec = ss.getSheetByName('2. Bank Reconciliation');
    if (!rec) return;
    if (String(rec.getRange('A5').getValue() || '') !== 'Statement Period →') return;   // not the columnar layout
    var funds = ss.getSheetByName('3. Restricted Funds');
    var lastC = 30;
    try { lastC = Math.max(rec.getLastColumn(), 2); } catch (eLc) {}
    for (var c = 2; c <= lastC + 1; c++) {
      var bank = String(rec.getRange(5, c).getValue() || '').trim();
      if (!bank) break;
      try { rec.getRange(5, c).setHorizontalAlignment('right'); } catch (eAl) {}
      try {
        var want = reconOpeningFormula_(reconColLetter(c), fundOpeningCellFor_(funds, bank));
        if (String(rec.getRange(11, c).getFormula()) !== want) rec.getRange(11, c).setFormula(want);
      } catch (eFm) {}
    }
  } catch (e) { try { Logger.log('ensureReconPolish_: ' + e.message); } catch (e2) {} }
}

// I&E committee notes: label + the single notes cell below it. The
// rebuild/heal paths read this BEFORE clear() and pass it back via
// cfg.ieNotes, and the upgrade carries it to the new book. Scan by
// label so it works whatever the surrounding layout is.
var IE_NOTES_LABEL = 'Notes to the committee (optional)';

function readIeNotes_(ie) {
  try {
    if (!ie) return '';
    var last = Math.min(Math.max(ie.getLastRow(), 1), 200);
    var colA = ie.getRange(1, 1, last, 1).getValues();
    for (var i = 0; i < colA.length; i++) {
      if (String(colA[i][0]).trim() === IE_NOTES_LABEL) {
        return String(ie.getRange(i + 2, 1).getValue() || '');
      }
    }
  } catch (e) {}
  return '';
}

// ============================================================
//  NAV BAND (PL-898-030) — row 1 of every visible tab carries a
//  seven-segment navigation band, one segment per tab, in the tab
//  colours (active = solid, others = light tints). Each segment is
//  a rich-text link to its tab. Content on every visible tab starts
//  at row 2; hidden helpers are untouched. Fresh builds write it
//  (Phase 14b); upgraded books land it through ensureNavBand_ (the
//  first onOpen heal: insert one row + freeze adjustment + band).
// ============================================================
var NAV_BAND_ORDER = [
  '0. README', '1. Cashbook', '2. Bank Reconciliation', '3. Restricted Funds',
  '4. Member Dashboard', '5. Income & Expenditure', '6. Assets & Liabilities'
];
var NAV_BAND_LABELS = {
  '0. README': 'README', '1. Cashbook': 'Cashbook', '2. Bank Reconciliation': 'Bank Reconciliation',
  '3. Restricted Funds': 'Restricted Funds', '4. Member Dashboard': 'Member Dashboard',
  '5. Income & Expenditure': 'Income & Expenditure', '6. Assets & Liabilities': 'Assets & Liabilities'
};
var NAV_BAND_FIRST_LABEL = 'README';

function navBandTint_(hex) {
  try {
    var h = String(hex).replace('#', '');
    var r = parseInt(h.substring(0, 2), 16), g = parseInt(h.substring(2, 4), 16), b = parseInt(h.substring(4, 6), 16);
    var mix = 0.12;
    r = Math.round(255 - (255 - r) * mix); g = Math.round(255 - (255 - g) * mix); b = Math.round(255 - (255 - b) * mix);
    return '#' + [r, g, b].map(function(v) { return ('0' + v.toString(16)).slice(-2); }).join('');
  } catch (e) { return '#EDEFF2'; }
}

function navBandSegments_(sheet) {
  var n = NAV_BAND_ORDER.length;
  // PL-898-034: equal-pixel pills on every tab (target 195px each, about
  // 1365px of band) so the menu reads the same wherever the user goes. The
  // old proportional split made every tab's pills a different size, which is
  // exactly how the live book looked inconsistent.
  var PILL = 195;
  var widths = [], total = 0, c = 1;
  while ((total < PILL * n || widths.length < n) && c <= 60) {
    var w = 100;
    try { w = Math.max(24, sheet.getColumnWidth(c)); } catch (eW) {}
    widths.push(w); total += w; c++;
  }
  var segs = [], b0 = 0, cum = 0;
  for (var k = 1; k < n; k++) {
    var cut = -1, i = b0, ktarget = PILL * k;
    while (i < widths.length - (n - k)) {
      cum += widths[i];
      if (cum >= ktarget) { cut = i; break; }
      i++;
    }
    if (cut < 0) cut = Math.max(b0, widths.length - (n - k) - 1);
    segs.push([b0, cut]);
    b0 = cut + 1;
  }
  segs.push([b0, widths.length - 1]);
  return segs;
}

function writeNavBandOn_(ss, sh, activeIdx) {
  // PL-B28 (Ric, 2026-10-28): the top menu band is retired. The tab bar already
  // navigates; the band cost a whole row on every sheet and read as clutter.
  // The function is kept as a no-op so its seven call sites stay harmless.
  return false;
  if (!ss || !sh) return false;
  try {
    // PL-898-035 (Ric): row 1 is a PLAIN NORMAL ROW holding the menu. No
    // merges, no per-tab geometry: every sheet gets the same seven label
    // cells at columns 1,3,5,...,13, and the column after each label is left
    // blank so a longer label simply spills into it and can NEVER be
    // truncated. Cell widths still differ between tabs (they belong to the
    // grid), but the menu itself is structurally identical everywhere.
    var n = NAV_BAND_ORDER.length;
    var lastC = n * 2;
    var wide = lastC;
    try { wide = Math.max(lastC, Math.min(sh.getMaxColumns(), 60)); } catch (eW2) {}
    // Remove every earlier-generation trace (old band writers merged and
    // tinted further right; leftover merges swallowed labels).
    try { sh.getRange(1, 1, 1, wide).breakApart(); } catch (eB) {}
    try { sh.getRange(1, 1, 1, wide).clearContent(); } catch (eC) {}
    try {
      sh.getRange(1, 1, 1, wide)
        .setBackground('#F7F8FB').setFontColor('#475569').setFontWeight('normal')
        .setFontLine('none').setFontSize(11).setFontUnderline(false)
        .setHorizontalAlignment('left').setVerticalAlignment('middle');
    } catch (eR2) {}
    for (var i = 0; i < n; i++) {
      try {
        var name = NAV_BAND_ORDER[i];
        var label = NAV_BAND_LABELS[name] || name;
        var target = ss.getSheetByName(name);
        var url = target ? ('https://docs.google.com/spreadsheets/d/' + ss.getId() + '/edit#gid=' + target.getSheetId()) : '';
        var c0 = i * 2 + 1;
        var cell = sh.getRange(1, c0);
        var active = (i === activeIdx);
        var col = TAB_COLOURS[name] || '#475569';
        // Format FIRST, rich text LAST: cell-level format setters can strip
        // the link runs off a rich-text cell, which is why the links stopped
        // working on the live book (PL-898-035).
        // PL-898-036/037: every item wears its own tab colour; the active tab
        // is a light wash of that colour with a 2px rule under it (the solid
        // pill read too dark on screen).
        var fg = col;
        cell.setValue(label);
        cell.setBackground(active ? navBandTint_(col) : '#F7F8FB')
            .setFontSize(11).setFontWeight('bold')
            .setFontColor(fg)
            .setHorizontalAlignment('left').setVerticalAlignment('middle');
        if (active) {
          try { cell.setBorder(null, null, true, null, null, null, col, SpreadsheetApp.BorderStyle.SOLID_MEDIUM); } catch (eAc) {}
        }
        try {
          var style = SpreadsheetApp.newTextStyle().setUnderline(false).setBold(true)
            .setForegroundColor(fg).setFontSize(11).build();
          var rtv = SpreadsheetApp.newRichTextValue().setText(label).setTextStyle(style).setLinkUrl(url).build();
          cell.setRichTextValue(rtv);
        } catch (eR) {}
      } catch (eSeg) { Logger.log('nav band label ' + i + ' on ' + sh.getName() + ': ' + eSeg.message); }
    }
    try { sh.setRowHeight(1, 30); } catch (eH) {}
    try { sh.getRange(1, 1, 1, lastC).setBorder(null, null, true, null, null, null, '#E0E0E0', SpreadsheetApp.BorderStyle.SOLID); } catch (eBd) {}
    // Labels must never be absent: if the first label somehow did not land,
    // write plain labels into the same odd cells (blanks between).
    if (String(sh.getRange(1, 1).getValue()) === '') {
      var plain = [];
      for (var q = 0; q < NAV_BAND_ORDER.length; q++) {
        plain.push(NAV_BAND_LABELS[NAV_BAND_ORDER[q]] || NAV_BAND_ORDER[q]);
        plain.push('');
      }
      try { sh.getRange(1, 1, 1, plain.length).setValues([plain]); } catch (eP) {}
    }
    try { if (sh.getFrozenRows() < 1) sh.setFrozenRows(1); } catch (eF) {}
    return true;
  } catch (eTop) {
    Logger.log('writeNavBandOn_ ' + (sh.getName ? sh.getName() : '') + ': ' + eTop.message);
    return false;
  }
}

function applyNavBand_(ss) {
  if (!ss) return;
  for (var i = 0; i < NAV_BAND_ORDER.length; i++) {
    var name = NAV_BAND_ORDER[i];
    try {
      var sh = ss.getSheetByName(name);
      if (!sh) continue;
      if (name === '0. README') continue;   // README band is written by styleReadme on rebuild
      writeNavBandOn_(ss, sh, i);
    } catch (eS) { Logger.log('nav band ' + name + ': ' + eS.message); }
  }
}

// PL-898-030: one-time landing heal for books built before the band
// (upgrades run the SOURCE book's code, so the fresh copy arrives in
// the old geometry and this shifts it on first open). Inserts one row
// on the six content tabs, then writes the band on all of them. The
// README lands via its own version-stamp rebuild. Idempotent via the
// ' BandVersion' marker; per-sheet try/catch, never blocks a build.
function ensureNavBand_(ss) {
  // PL-B28: the band is gone. Row 1 is HIDDEN, not deleted, because 70-plus
  // writes across the builders assume content starts at row 2; deleting the row
  // would shift every one of them. A later compaction can reclaim it.
  // Idempotent, and guarded on the band's own first label so the retire can
  // never hide a row that is real content.
  try {
    if (!ss) return;
    // PL-B31: the Cashbook is not in this list — its row 1 is the entry button's
    // row now, so the retire heal would hide the button.
    var tabs = ['0. README', '2. Bank Reconciliation', '3. Restricted Funds',
                '4. Member Dashboard', '5. Income & Expenditure', '6. Assets & Liabilities'];
    for (var i = 0; i < tabs.length; i++) {
      try {
        var sh = ss.getSheetByName(tabs[i]);
        if (!sh) continue;
        // Hide the band, or an empty row 1 on a book built after the retire.
        // Anything else in A1 is real content and is left alone.
        var a1 = String(sh.getRange('A1').getValue());
        if (a1 !== NAV_BAND_FIRST_LABEL && a1 !== '') continue;
        if (!sh.isRowHiddenByUser(1)) sh.hideRows(1);
      } catch (eT) { Logger.log('nav band retire ' + tabs[i] + ': ' + eT.message); }
    }
    // PL-898-032: no frozen columns on Bank Reconciliation (Ric, 2026-10-15).
    try {
      var recSh = ss.getSheetByName('2. Bank Reconciliation');
      if (recSh && recSh.getFrozenColumns() !== 0) recSh.setFrozenColumns(0);
    } catch (eRc) {}
  } catch (e) { Logger.log('ensureNavBand_: ' + e.message); }
}

// PL-898-028: dashboard B6 (Restricted) formula refresh. Formula shapes live
// in the BOOK, so standing books keep the movements-only formula until this
// runs on open. Idempotent: no-ops once B5 already derives from the funds tab.
// Guarded on the current dashboard label (A5) so an ancient shape — which
// refreshDashboardIfStale_ rebuilds instead — is never touched here.
function ensureDashboardRestrictedFormula_(ss) {
  try {
    var dash = ss.getSheetByName('4. Member Dashboard');
    if (!dash) return;
    if (String(dash.getRange('A6').getValue()).indexOf('Restricted') !== 0) return;
    var f = String(dash.getRange('B6').getFormula());
    if (f.indexOf('3. Restricted Funds') === -1) {
      dash.getRange('B6').setFormula("=IFERROR(IF(COUNTIF('3. Restricted Funds'!$A$2:$A$201,\"Current restricted cash balance:\")=0,SUMIFS('1. Cashbook'!$I$3:$I$1001,'1. Cashbook'!$F$3:$F$1001,\"<>General\")-SUMIFS('1. Cashbook'!$J$3:$J$1001,'1. Cashbook'!$F$3:$F$1001,\"<>General\"),SUMIF('3. Restricted Funds'!$A$2:$A$201,\"Current restricted cash balance:\",'3. Restricted Funds'!$B$2:$B$201)),0)");
      dash.getRange('B6').setNumberFormat('$#,##0.00');
    }
  } catch (e) {}
}

// ============================================================
//  WELCOME SHEET — Master Template landing page (PL-873-009)
//  The static text page shipped since inception ("WELCOME TO
//  YOUR NEW LEDGER" + a turquoise note box) was plain and off-
//  brand. This rebuilds it as a styled, website-like landing
//  page using banded rows: deep navy hero with the Prism wordmark
//  and stepped prism bars (Sheets cannot render gradients — three
//  solid brand tones step through the spectrum), then a light
//  body that reads instructions-first — what this file is, what the
//  copy button does, the setup steps, the security note — and only
//  THEN the green "CREATE MY LEDGER COPY" button at the bottom, with a
//  footer carrying the copyright, site link and support email.
//  Brand tokens mirror site/index.html: navy #0B1220, panel #101A30,
//  indigo #4F5DFF, violet #7C3AED, gold #F5B547.
//  PL-873-011 (v8.8.2): page reordered as a top-to-bottom reading flow —
//  the three instruction cards sit in the order the volunteer experiences
//  them (copy → setup → security), evenly spaced (uniform 1-row gaps, no
//  dead rows inside cards), and the call to action moved to the BOTTOM of
//  the page: a "READY TO BEGIN?" section with a full-width green button
//  (merged cell + HYPERLINK to the template's /copy URL — clickable in the
//  template gallery preview as well as in an open sheet), so readers meet
//  the button only after the instructions. The old intro told preview
//  viewers to use Google's top-right USE TEMPLATE banner; the on-sheet
//  button replaces that, so the banner is no longer referenced.
// ============================================================

var WELCOME_SENTINEL = 'v18';
// PL-873-011..014: sentinel bump v1 → v6. ensureWelcomeSheet skips the
// rebuild only when B1 equals the CURRENT sentinel — raising it forces any
// earlier layout (or a half-built page from a swallowed crash) to rebuild
// once on the next open after re-pin. No manual repair, ever.
// v7 (PL-897-001): CTA to /template/preview — SUPERSEDED (self-loop).
// v8 (PL-897-002): CTA back to /copy + dead-click coach — SUPERSEDED (the
//   coach taught right-click→Open link, which formula-hyperlink cells do
//   not offer; Sheets never fires navigation for docs.google.com targets).
// v9 (PL-897-003): NO in-sheet link at all — green band instructs Google's
//   native FILE → Make a copy (present for viewers when the owner allows
//   copying); row 39 keeps the /copy URL as selectable plain text.
// v10 (PL-897-004): Jev-reviewed copy → setup handoff. Cards 1-2 stop
//   promising a clickable button; card 3 = copy → dialog → new tab → move
//   to club folder (backups follow) → Ledger Tools → Start Initial Setup
//   (taught, NOT auto-launched: Jev 0.86 alarming); CTA outcome-first
//   wording (Jev 0.72); C38 narrates Google's Copy-document dialog (0.66).
// v11 (PL-897-005): Ric's field memory + research settle the architecture —
//   /template/preview IS the distribution surface (USE TEMPLATE button,
//   signed-in chrome, top right; pre-8.9 flow). Preview shows no sheets, so
//   the copy-instruction is redundant: the band POINTS at the button, cards
//   re-point (card 3 = pure setup handoff, folder note to C26 footnote),
//   /copy fallback URL dropped, C39 = "button not visible? sign in" hint.
// v12 (PL-898-020): the ACTUAL logo (base64-embedded PNG, no new scopes)
//   replaces the cell-built brand block: the stepped bars and the
//   "PRISM LEDGER"/"by Prism Business Initiatives" text rows come out.
// v13 (PL-898-026): typography system (11pt Sora headings / 10pt Inter body /
//   9.5pt support, italics retired as a hierarchy device, heading rows 26px)
//   and a copy pass: the "Sorry" apology folded into a confident note, every
//   em/en dash in user-facing welcome text removed (Ric's standing rule).
// v17 (PL-898-030): C42 warns WHICH account to sign in with. A new club
//   often has no Google account, so a volunteer's personal one gets used and
//   owns the copy (2026-11-13). The line states the consequence, not just
//   "you are signed out", because the copy lands wherever they are signed in.
// v18 (PL-B08): support@prismbusiness.au is live (Ric, 2026-11-13), so the
//   footer mailto and every other user-facing contact line move off admin@.

var WELCOME_BRAND = {
  navy: '#0B1220', panel: '#101A30', line: '#1D2A45',
  indigo: '#4F5DFF', violet: '#7C3AED', gold: '#F5B547',
  ink: '#101828', muted: '#475467', bg: '#F7F8FB', card: '#FFFFFF',
  ok: '#12B76A', lavender: '#8FA2FF'
};

// PL-898-020: the actual Prism Business Initiatives lockup (transparent PNG,
// white type: for dark grounds), embedded here so the welcome builder needs
// NO new OAuth scopes (UrlFetch/Drive would force a re-consent prompt in
// every existing book, the PL-B05 rule). Downscaled from the 3190px master
// (images/Prism Business Intiatives - Trans.png) to 800px wide, ~2.35x the
// 340px on-sheet display width.
var PRISM_LOGO_B64 = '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';

// Idempotent: rebuilds the welcome sheet only when the sentinel in B1 is
// absent (legacy layout or blank). Club copies never run this — it is called
// only from the template branch of onOpen.
function ensureWelcomeSheet(ss) {
  try {
    var sheet = ss.getSheets()[0];
    if (!sheet) return;
    if (String(sheet.getRange('B1').getValue()) === WELCOME_SENTINEL) return;   // current layout already built
    buildWelcomeSheet(sheet);
    Logger.log('Welcome sheet rebuilt (' + WELCOME_SENTINEL + ')');
  } catch (e) {
    // PL-873-013: never silent again — from 8.8.1 to 8.8.3 a crash in this
    // builder (Range.setUnderline) was swallowed here on EVERY open, leaving
    // a half-built page (no merges, no sentinel) with zero user-visible error.
    Logger.log('ensureWelcomeSheet: ' + e.message + '\n' + (e.stack || ''));
    try { ss.toast('Welcome page rebuild failed: ' + e.message, '⚠️ LedgerCore', 10); } catch (eT) {}
  }
}

function buildWelcomeSheet(sheet) {
  var ss = sheet.getParent();
  var b = WELCOME_BRAND;

  sheet.clear();
  sheet.setConditionalFormatRules([]);
  try { sheet.getCharts().forEach(function(c) { sheet.removeChart(c); }); } catch (eCh) {}
  // PL-898-020: over-grid images (the hero logo) survive sheet.clear() —
  // remove any first so a rebuild never stacks duplicate logos.
  try { sheet.getImages().forEach(function(im) { im.remove(); }); } catch (eIm) {}
  // legacy page has merged cells (clear() keeps merges) — break them all,
  // and unhide anything a previous build hid so the canvas is predictable.
  try { sheet.getDataRange().breakApart(); } catch (eBA) {}
  try { sheet.showColumns(1, sheet.getMaxColumns()); } catch (eSC) {}
  try { sheet.showRows(1, sheet.getMaxRows()); } catch (eSR) {}

  // ---- canvas ---------------------------------------------------------
  // PL-873-014: compact canvas (~690px wide) designed to read correctly at
  // 100% zoom — Apps Script has NO zoom API (verified: zero zoom methods in
  // the Sheet class reference), so the page must look right at the default.
  // The previous ~950px/website-scale canvas opened "far too big" (user).
  // A = 16px margin, B = 44px mark column, C..I = 88px content, J = 16px.
  // Everything beyond the page is hidden, which forces the viewport to the
  // design (Sheets has no zoom API — hiding the overflow is the closest
  // equivalent).
  sheet.setColumnWidth(1, 16);
  sheet.setColumnWidth(2, 44);
  for (var c = 3; c <= 9; c++) sheet.setColumnWidth(c, 88);
  sheet.setColumnWidth(10, 16);
  sheet.setHiddenGridlines(true);
  try { sheet.hideColumns(11, Math.max(1, sheet.getMaxColumns() - 10)); } catch (eHC) {}
  try { sheet.hideRows(45, Math.max(1, sheet.getMaxRows() - 44)); } catch (eHR) {}

  // generous row heights — the "website" feel is mostly whitespace.
  // PL-873-011: uniform rhythm — every card opens with a heading row,
  // every gap is one row. No dead rows inside cards.
  // PL-873-014: heights scaled ~0.72 to match the compact canvas.
  // (PL-873-010: single-row heights via Sheet.setRowHeight — Range has no such method)
  sheet.setRowHeights(1, 12, 18);         // hero band
  sheet.setRowHeight(7, 32);              // wordmark
  sheet.setRowHeights(14, 30, 18);        // body baseline: gaps/structure rows
  sheet.setRowHeight(14, 26);             // card 1 heading (11pt Sora breathes)
  sheet.setRowHeight(18, 26);             // card 2 heading
  sheet.setRowHeight(22, 26);             // card 3 heading
  sheet.setRowHeight(28, 26);             // security heading
  // PL-873-012: body text rows get TWO-line height — merged cells do NOT
  // auto-fit in Sheets, so a wrapped 2nd line must be VISIBLE, not hidden.
  // 30px = two 10pt lines at the compact scale.
  sheet.setRowHeights(15, 2, 30);         // card 1 body
  sheet.setRowHeights(19, 2, 30);         // card 2 body
  sheet.setRowHeights(23, 4, 30);         // card 3 body + footnote
  sheet.setRowHeights(29, 8, 30);         // security card rows 29-36 (intro, steps, NOTE, bullets, note)
  sheet.setRowHeight(39, 26);             // CTA heading (rows shifted +3 by the NOTE block)
  sheet.setRowHeight(40, 34);             // the button itself
  sheet.setRowHeight(41, 30);             // CTA caption
  sheet.setRowHeight(42, 30);             // CTA hint (one line)
  sheet.setRowHeights(44, 4, 18);         // footer (shifted +3)

  // ---- HERO band (rows 1-12, navy) -------------------------------------
  sheet.getRange(1, 2, 12, 9).setBackground(b.navy);

  // PL-898-023: the actual Prism Business Initiatives lockup replaces the
  // cell-built brand block (four stepped bars + text wordmark). Base64-
  // embedded so the builder needs NO new OAuth scopes. Anchored at C3,
  // displayed 340x143 (source PNG 800x336 at ~2.35x).
  // PL-898-024: Sheet.insertImage DOES NOT EXIST in the simple-trigger
  // (AuthMode.LIMITED) context — the v12 rebuild crashed here live
  // (2026-10-12, "Unexpected error ... insertImage on object
  // SpreadsheetApp.Sheet"), the PL-873-013 setUnderline class again: the
  // strict double must mirror the RESTRICTED onOpen surface, not the full
  // reference. The rebuild therefore completes WITHOUT the logo (sentinel
  // still written: the page is stable) and applyWelcomeLogo — a full-auth
  // menu action — adds it. Copies made afterwards carry the image.
  try {
    insertWelcomeLogo_(sheet);
  } catch (eLogo) {
    Logger.log('welcome logo deferred to Ledger Tools > Apply Welcome Logo: ' + eLogo.message);
  }
  sheet.getRange('C10').setValue('Community club cash-basis bookkeeping, built on Google Sheets.')
    .setFontSize(10.5).setFontColor('#C7D0E0').setFontFamily('Inter');

  // ---- INSTRUCTION CARDS — top-to-bottom reading order (PL-873-011) -----
  // The page reads like a document: what this file is → what the button
  // does → what to do once their copy opens → the security screen they may
  // meet. The button sits at the BOTTOM ("READY TO BEGIN?") so nobody can
  // click it before reading. Cards are evenly spaced: one 26px gap row
  // between cards, a 34px heading row opening each card.

  // Card 1 (rows 14-16) — what this file is.
  // PL-873-011 note: every text row holds ONE line only — a fixed 26px row
  // clips a wrapped second line in the live sheet (user-reported). Wrap is
  // kept as a safety net, but sentences are sized to never need it.
  cardRow(sheet, 14, '1', 'THIS IS THE MASTER TEMPLATE');
  sheet.getRange('C15').setValue('The master copy of the Prism Ledger: the mold every club\'s ledger is made from.')
    .setFontSize(10).setFontColor(b.ink).setFontFamily('Inter').setWrap(true);
  sheet.getRange('C16').setValue('Not a live ledger. Make your own copy with the blue USE TEMPLATE button (top right).')
    .setFontSize(9.5).setFontColor(b.muted).setFontFamily('Inter').setWrap(true);

  // Card 2 (rows 18-20) — the blue USE TEMPLATE button (PL-897-005).
  cardRow(sheet, 18, '2', 'WHAT THE "USE TEMPLATE" BUTTON DOES');
  sheet.getRange('C19').setValue('Click USE TEMPLATE (top right) to make your club a private copy, ready for setup.')
    .setFontSize(10).setFontColor(b.ink).setFontFamily('Inter').setWrap(true);
  sheet.getRange('C20').setValue('Your club\'s file, owned by you. Nothing you click here edits the master template.')
    .setFontSize(9.5).setFontColor(b.muted).setFontFamily('Inter').setWrap(true);

  // Card 3 (rows 22-26) — the taught handoff (PL-897-004, Jev: OPT2 conf 1.00).
  // Copy (via USE TEMPLATE) → new tab in My Drive → setup menu → folder note.
  cardRow(sheet, 22, '3', 'ONCE YOUR COPY OPENS: START SETUP');
  var step3 = [
    '1.  In YOUR copy: Ledger Tools \u2192 \u{1F680} Start Initial Setup (allow 5 to 10 seconds).',
    '2.  Follow the wizard: club name, financial year, opening balances. It builds the tabs.',
    '3.  If Google shows "hasn\'t verified this app", the security card below walks you through it.'
  ];
  for (var s = 0; s < step3.length; s++) {
    sheet.getRange(23 + s, 3).setValue(step3[s])
      .setFontSize(10).setFontColor(b.ink).setFontFamily('Inter').setWrap(true);
  }
  sheet.getRange('C26').setValue('Your copy is saved in My Drive. Sharing with members? Move it into the club\'s "Current Ledger" folder (live ledger only; backups stay outside). Nightly backups follow the file.')
    .setFontSize(9.5).setFontColor(b.muted).setFontFamily('Inter').setWrap(true);

  // Security card (rows 28-36) — the Google consent screen they WILL meet.
  // PL-898-014 (Ric, field): a copied book's script is the user's own, so
  // Google goes STRAIGHT to the permission consent screen — review, Allow,
  // continue. PL-898-026d (Ric): the rare "unverified app" fallback was a
  // run-on sentence inside step 3; now a NOTE block with its own bullets so
  // a first-timer reads it as a clear order, not a paragraph.
  cardRow(sheet, 28, '!', 'FIRST-RUN SECURITY SCREEN');
  sheet.getRange('C29').setValue('First use of \u{1F680} Start Initial Setup shows a Google approval screen. That is normal, and safe:')
    .setFontSize(10).setFontColor(b.ink).setFontFamily('Inter').setWrap(true);
  sheet.getRange('C30').setValue('1.  Review the permissions: Sheets and Drive access. Your books never leave your club\'s Drive.')
    .setFontSize(10).setFontColor(b.ink).setFontFamily('Inter').setWrap(true);
  sheet.getRange('C31').setValue('2.  Click Allow. Setup continues straight after.')
    .setFontSize(10).setFontColor(b.ink).setFontFamily('Inter').setWrap(true);
  sheet.getRange('C32').setValue('NOTE: if Google says "Google hasn\'t verified this app" (rare), follow this order:')
    .setFontSize(10).setFontWeight('bold').setFontColor(b.ink).setFontFamily('Inter').setWrap(true);
  sheet.getRange('C33').setValue('\u2022   Click Advanced (bottom left).')
    .setFontSize(10).setFontColor(b.ink).setFontFamily('Inter').setWrap(true);
  sheet.getRange('C34').setValue('\u2022   Click "Go to Prism Ledger Core (unsafe)".')
    .setFontSize(10).setFontColor(b.ink).setFontFamily('Inter').setWrap(true);
  sheet.getRange('C35').setValue('\u2022   Click Allow. Setup continues.')
    .setFontSize(10).setFontColor(b.ink).setFontFamily('Inter').setWrap(true);
  sheet.getRange('C36').setValue('Seeing the approval screen again is normal: every fresh copy is a new script in Google\'s eyes, so it checks once more. Your books never leave your club\'s own Drive.')
    .setFontSize(9.5).setFontColor(b.muted).setFontFamily('Inter').setWrap(true);

  // ---- CTA zone (rows 38-42) — pointer to the USE TEMPLATE button ---------
  // (shifted +3 from rows 35-39: the security NOTE block added rows 34-36)
  sheet.getRange(38, 2, 5, 9).setBackground(b.card);
  sheet.getRange('C39').setValue('READY TO CREATE YOUR CLUB\'S LEDGER?')
    .setFontSize(11).setFontWeight('bold').setFontColor(b.navy)
    .setVerticalAlignment('middle').setFontFamily('Sora');
  sheet.getRange(40, 3, 1, 7).setBackground(b.ok);
  sheet.getRange(40, 3, 1, 7).mergeAcross();
  sheet.getRange(40, 3).setValue('⬆  CLICK "USE TEMPLATE" (BLUE BUTTON, TOP RIGHT OF THIS PAGE)')
    .setFontSize(11).setFontWeight('bold').setFontColor('#FFFFFF')
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setFontFamily('Sora');
  sheet.getRange('C41').setValue('Google makes your club\'s private copy and opens it in a new tab. This page stays as the clean template.')
    .setFontSize(9.5).setFontColor(b.muted).setFontFamily('Inter');
  sheet.getRange(42, 3, 1, 7).mergeAcross();
  sheet.getRange('C42').setValue('Sign in with the club\'s Google account, not your own. The copy lands in that account. No button means you are signed out.')
    .setFontSize(9.5).setFontColor(b.muted).setFontFamily('Inter').setHorizontalAlignment('left');

  // ---- FOOTER band (rows 44-47, navy) ------------------------------------
  // footer: 9.5pt gold links, 9pt slate copyright (the page's smallest voice)
  sheet.getRange(44, 2, 4, 9).setBackground(b.navy);
  sheet.getRange('C45').setFormula('=HYPERLINK("https://prismbusiness.au","🌐  prismbusiness.au")')
    .setFontSize(9.5).setFontColor(b.gold).setFontLine('underline').setFontFamily('Inter');
  sheet.getRange('C46').setFormula('=HYPERLINK("mailto:support@prismbusiness.au","✉️  support@prismbusiness.au, for any queries")')
    .setFontSize(9.5).setFontColor(b.gold).setFontLine('underline').setFontFamily('Inter');
  sheet.getRange('C47').setFormula('="Copyright © "&YEAR(TODAY())&" Prism Business Initiatives · All rights reserved."')
    .setFontSize(9).setFontColor('#8FA2FF').setFontFamily('Inter');

  // ---- content rows: merge each text row across the content field (C:I)
  // so wrapped text has width and never clips against a fixed row height.
  [15, 16, 19, 20, 23, 24, 25, 26, 29, 30, 31, 32, 33, 34, 35, 36, 41, 42].forEach(function(r) { sheet.getRange(r, 3, 1, 7).mergeAcross(); });

  // sentinel: WELCOME_SENTINEL in B1 (inside the navy hero band, navy-on-navy = invisible)
  sheet.getRange('B1').setValue(WELCOME_SENTINEL).setFontColor(b.navy);

  // view: park the viewport at the top of the hero
  try {
    sheet.setFrozenRows(0); sheet.setFrozenColumns(0);
    sheet.activate();
    ss.setCurrentCell(sheet.getRange('C7'));
  } catch (eV) {}
}

// One card heading row: white card band with a numbered roundel (col B,
// 44px at PL-873-014 compact scale) and a bold label spanning the content
// field (C:I merged).
function cardRow(sheet, row, num, label) {
  var b = WELCOME_BRAND;
  sheet.getRange(row, 2, 5, 9).setBackground(b.card);
  sheet.getRange(row, 2).setValue(num).setFontSize(12).setFontWeight('bold')
    .setFontColor('#FFFFFF').setBackground(b.indigo)
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setFontFamily('Sora');
  sheet.getRange(row, 3).setValue(label).setFontSize(11).setFontWeight('bold')
    .setFontColor(b.navy).setVerticalAlignment('middle').setFontFamily('Sora');
  sheet.getRange(row, 3, 1, 7).mergeAcross();
}

// PL-898-024: the image mechanics, isolated so the LIMITED-mode builder can
// attempt and defer. Full-auth contexts (menu) succeed; simple triggers throw
// and the caller catches.
// PL-898-025: two paths. The BLOB path fails in the CONTAINER (2026-10-12:
// even a full-authority menu click threw "Unexpected error ... insertImage"
// — the library Blob does not survive the library→container boundary; every
// prior library→container call in this codebase passes primitives). The URL
// path passes a STRING primitive: the container fetches and inserts it.
function insertWelcomeLogo_(sheet) {
  try { sheet.getImages().forEach(function(im) { im.remove(); }); } catch (eIm) {}
  var logoBlob = Utilities.newBlob(Utilities.base64Decode(PRISM_LOGO_B64), 'image/png');
  var logoImg = sheet.insertImage(logoBlob, 3, 3);
  logoImg.setWidth(340);
  logoImg.setHeight(143);
  return logoImg;
}

function insertWelcomeLogoByPath_(sheet) {
  try { sheet.getImages().forEach(function(im) { im.remove(); }); } catch (eIm) {}
  var logoImg = sheet.insertImage(PRISM_LOGO_URL, 3, 3);
  logoImg.setWidth(340);
  logoImg.setHeight(143);
  return logoImg;
}

// Library-context finisher (runs inside the library: upgrade flow, or a
// container WITHOUT a current forwarder). The wrapper has its own
// implementation of applyWelcomeLogo (PL-898-025) that runs in the container;
// menu clicks resolve there first.
function applyWelcomeLogo() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var sh = ss.getSheets()[0];
  var sentinel = '';
  try { sentinel = String(sh.getRange('B1').getValue()); } catch (eS) {}
  if (ss.getId() !== MASTER_TEMPLATE_ID && sentinel !== WELCOME_SENTINEL) {
    ui.alert('Not a rebuilt welcome page',
      'Open the Master Template first (its welcome rebuilds on open), then run this again.', ui.ButtonSet.OK);
    return;
  }
  var firstErr = '';
  try {
    insertWelcomeLogo_(sh);
    ss.toast('Welcome logo applied. New copies from Use Template will carry it.', '🖼 Branding', 8);
    return;
  } catch (eBlob) { firstErr = eBlob.message; }
  try {
    insertWelcomeLogoByPath_(sh);
    ss.toast('Welcome logo applied (URL path). New copies from Use Template will carry it.', '🖼 Branding', 8);
    return;
  } catch (eUrl) {
    Logger.log('applyWelcomeLogo failed both paths: ' + firstErr + ' | ' + eUrl.message + '\n' + (eUrl.stack || ''));
    ui.alert('Could not apply the logo',
      'Two methods were tried and both failed:\n1. ' + firstErr + '\n2. ' + eUrl.message +
      '\n\nUpdate the wrapper to the latest paste pack (MASTER-TEMPLATE.md), or insert by hand: Insert → Image → Image over cells, over the navy band.',
      ui.ButtonSet.OK);
  }
}

// Tiny public getters for the wrapper's own applyWelcomeLogo (underscore
// symbols are not exported across the library boundary).
function getWelcomeSentinel()   { return WELCOME_SENTINEL; }
function getMasterTemplateId()  { return MASTER_TEMPLATE_ID; }
function getWelcomeLogoUrl()    { return PRISM_LOGO_URL; }
function buildWelcomeLogoBlob() { return Utilities.newBlob(Utilities.base64Decode(PRISM_LOGO_B64), 'image/png'); }

function escapeFormulaString(str) {
  return String(str).replace(/"/g, '""');
}

function readSettings(ss) {
  var result = {
    entityName: 'Community Club', fyLabel: 'Current FY',
    fyStartDate: new Date(), fyEndDate: new Date(),
    archiveFolderName: 'Community Club Finance Archive', openingBalances: {},
    cardTerminal: 'None', squareMap: {}
  };
  var settings = ss.getSheetByName('_Settings');
  if (!settings) return result;
  var data = settings.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    var key = data[i][0], val = data[i][1];
    if (key === 'Entity Name') result.entityName = val;
    if (key === 'Financial Year') result.fyLabel = val;
    // PL-860-008: normalize to local midnight — stored values like 2026-01-01 11:00
    // (UTC-offset artifact) break SUMIFS date comparisons in the recon sheet
    if (key === 'FY Start Date') result.fyStartDate = normalizeDateOnly(val instanceof Date ? val : new Date(val));
    if (key === 'FY End Date') result.fyEndDate = normalizeDateOnly(val instanceof Date ? val : new Date(val));
    if (key === 'Archive Folder Name') result.archiveFolderName = val;
    if (String(key).indexOf('Opening Balance - ') === 0) {
      result.openingBalances[key.replace('Opening Balance - ', '')] = parseFloat(val) || 0;
    }
    if (key === 'Card Terminal') result.cardTerminal = String(val || 'None');
    if (key === 'Ledger Version') result.ledgerVersion = String(val || '');
    if (String(key) === ' ReconPrompt') result.reconPrompt = String(val || '');
    if (String(key) === ' BackupsOff') result.backupsOff = String(val || '');
    if (String(key) === ' LastBackupRun') result.lastBackupRun = val;
    if (key === 'Square Category Map') { try { result.squareMap = JSON.parse(val) || {}; } catch (e) { result.squareMap = {}; } }
  }
  return result;
}

// ---------- Pure migration helpers (PL-860-002 — no Apps Script calls; Node-testable) ----------

// headerRow: array of _Lists row-1 values. Returns 'single-v86' | 'split-v85' | 'mixed-v83' | 'empty'
function detectListsLayout(headerRow) {
  var h1 = headerRow && headerRow[1] ? String(headerRow[1]).trim() : '';
  var h2 = headerRow && headerRow[2] ? String(headerRow[2]).trim() : '';
  if (h1 === 'Category' && h2 === 'Type') return 'single-v86';
  if (h1 === 'Income Categories') return 'split-v85';
  if (h1 === 'Category Options') return 'mixed-v83';
  return 'empty';
}

// values: full _Lists grid (row 0 = headers). Returns [{name, type|null}] in sheet order, deduped.
function collectCategoriesFromLists(values, layout) {
  var out = [], seen = {};
  function push(name, type) {
    name = name ? String(name).trim() : '';
    if (!name || seen[name]) return;
    seen[name] = true;
    out.push({ name: name, type: type || null });
  }
  for (var r = 1; r < values.length; r++) {
    var row = values[r] || [];
    if (layout === 'single-v86') {
      var t = row[2] ? String(row[2]).trim() : '';
      push(row[1], (t === 'Income' || t === 'Expense') ? t : null);
    } else if (layout === 'split-v85') {
      push(row[1], 'Income');
      push(row[2], 'Expense');
    } else if (layout === 'mixed-v83') {
      push(row[1], null);
    }
  }
  return out;
}

// cbData: cashbook rows (arrays; idx0=date, 4=desc, 6=category, 8=receipt$, 9=payment$).
// Returns {catName: {receipts: total, payments: total}} for data rows only.
function harvestCashbookCategoryUsage(cbData) {
  var usage = {};
  cbData.forEach(function(row) {
    var isData = row[0] instanceof Date || (row[4] && String(row[4]).trim());
    if (!isData) return;
    var cat = row[6] ? String(row[6]).trim() : '';
    if (!cat) return;
    if (!usage[cat]) usage[cat] = { receipts: 0, payments: 0 };
    usage[cat].receipts += Number(row[8]) || 0;
    usage[cat].payments += Number(row[9]) || 0;
  });
  return usage;
}

// names: union of category names. usage: from harvest. priorTypes: {name:'Income'|'Expense'}.
// Rule: prior type wins; else usage (receipts>payments → Income; payments>receipts → Expense;
// equal-but-used → Income); unused → Expense + flagged.
function classifyCategories(names, usage, priorTypes) {
  var income = [], expense = [], flagged = [];
  priorTypes = priorTypes || {};
  names.forEach(function(name) {
    if (priorTypes[name]) {
      (priorTypes[name] === 'Income' ? income : expense).push(name);
      return;
    }
    var u = usage[name];
    if (u && (u.receipts > 0 || u.payments > 0)) {
      (u.receipts >= u.payments ? income : expense).push(name);
    } else {
      expense.push(name);
      flagged.push(name);
    }
  });
  return { income: income, expense: expense, flagged: flagged };
}

// Strip time component (kills UTC-offset artifacts like 2026-01-01 11:00).
function normalizeDateOnly(d) {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

// ---------- Pure Square import helpers (PL-870-002 — no Apps Script calls; Node-testable) ----------

// Money: '$1,426.29' | '($12.77)' | '-$0.02' | '' -> number
function parseSquareMoney(s) {
  if (s === undefined || s === null) return 0;
  s = String(s).trim();
  if (!s) return 0;
  var neg = false;
  if (s.charAt(0) === '(' && s.charAt(s.length - 1) === ')') { neg = true; s = s.slice(1, -1); }
  if (s.charAt(0) === '-') { neg = true; s = s.slice(1); }
  s = s.replace(/[$,\s"]/g, '');
  var v = parseFloat(s);
  return isNaN(v) ? 0 : (neg ? -v : v);
}

// '2 x Banrock Red (Regular), Spirits & Mixer (Regular) - note' -> [{name, qty}] (notes dropped)
function parseTxnDescription(desc) {
  if (!desc || !String(desc).trim()) return [];
  var out = [];
  var segs = String(desc).split(', ');
  for (var i = 0; i < segs.length; i++) {
    var m = segs[i].trim().match(/^(?:(\d+)\s+x\s+)?(.+?)(?:\s*\(Regular\))?(?:\s+-\s+.*)?$/);
    if (!m || !m[2]) return [];
    out.push({ name: m[2].trim(), qty: m[1] ? parseInt(m[1], 10) : 1 });
  }
  return out;
}

// Item Sales Summary rows (2D array incl. header) -> { itemName: {cat, price} }. Header-name based.
function buildItemMap(rows) {
  var h = rows[0].map(function(x) { return String(x).trim(); });
  var iN = h.indexOf('Item Name'), iC = h.indexOf('Category'),
      iS = h.indexOf('Items Sold'), iG = h.indexOf('Gross Sales'),
      iP = h.indexOf('Product Sales');
  if (iN < 0 || iC < 0 || iS < 0 || iG < 0) throw new Error('Item Sales Summary: required columns missing');
  // PL-873-001: unit price from Product Sales (qty x list price). Gross Sales is
  // refund-NETTED in Square exports — refunded items produced corrupted averages
  // (Banrock Red $4.0517 instead of $5.00) and every mixed basket containing them
  // failed price reconstruction -> whole settlements flagged "manual split needed".
  var iPrice = iP >= 0 ? iP : iG;
  var map = {};
  for (var r = 1; r < rows.length; r++) {
    var name = String(rows[r][iN] || '').trim();
    if (!name) continue;
    var sold = parseFloat(rows[r][iS]) || 0;
    map[name] = { cat: String(rows[r][iC] || '').trim(),
                  price: sold ? Math.round(parseSquareMoney(rows[r][iPrice]) / sold * 10000) / 10000 : 0 };
  }
  return map;
}

// PL-873-002: observed unit prices per item, proven by SINGLE-LINE transactions in
// THIS export ('2 x Banrock Red (Regular)' at $10.00 proves Banrock Red = $5).
// Returns { itemName: {price:true, ...} } — multiple keys = variable-priced item
// (price overridden at the till, e.g. Pumpkins sold at $5 and once at $56).
function collectItemPricePoints(txns) {
  var pts = {};
  (txns || []).forEach(function(t) {
    var segs = parseTxnDescription(t.desc);
    if (!segs || segs.length !== 1 || !segs[0].qty) return;
    var p = Math.round(t.gross / segs[0].qty * 10000) / 10000;
    if (p > 0) (pts[segs[0].name] = pts[segs[0].name] || {})[p] = true;
  });
  return pts;
}

// Attach observed price points to itemMap entries (.points) for the residual leg.
function attachItemPricePoints(itemMap, grouped) {
  var all = [];
  (grouped.deposits || []).forEach(function(d) { all = all.concat(d.txns); });
  (grouped.cash || []).forEach(function(g) { all = all.concat(g.txns); });
  var pts = collectItemPricePoints(all);
  Object.keys(itemMap).forEach(function(n) { if (pts[n]) itemMap[n].points = pts[n]; });
  return itemMap;
}

// Allocate one transaction's gross to Square categories via the item map.
// -> {ok:true, alloc:{cat:amt}} | {ok:false, reason}. Never guesses.
function allocateTxnCategories(gross, segs, itemMap) {
  if (!segs || !segs.length) return { ok: false, reason: 'empty description' };
  var unknown = segs.filter(function(s) { return !itemMap[s.name]; }).map(function(s) { return s.name; });
  if (unknown.length) return { ok: false, reason: 'unknown items: ' + unknown.join(', ') };
  var cats = {};
  segs.forEach(function(s) { cats[itemMap[s.name].cat] = true; });
  var keys = Object.keys(cats);
  if (keys.length === 1) { var a = {}; a[keys[0]] = gross; return { ok: true, alloc: a }; }
  var alloc = {}, total = 0;
  segs.forEach(function(s) {
    var c = itemMap[s.name].cat, v = Math.round(s.qty * itemMap[s.name].price * 100) / 100;
    alloc[c] = Math.round(((alloc[c] || 0) + v) * 100) / 100;
    total = Math.round((total + v) * 100) / 100;
  });
  if (Math.abs(total - gross) < 0.005) return { ok: true, alloc: alloc };
  // PL-873-002 residual leg: a VARIABLE-priced item (overridden at the till —
  // e.g. Pumpkins $5 each, but one $56 basket sale inflates the summary average)
  // breaks list-price reconstruction. If exactly ONE item name in the basket is
  // price-uncertain (observed at several prices, or its summary average was never
  // observed as a real price), and the remainder after the certain items matches
  // one of that item's OBSERVED price points, the split is arithmetic, not a guess.
  var byName = {};
  segs.forEach(function(s) { (byName[s.name] = byName[s.name] || []).push(s); });
  var names = Object.keys(byName);
  var uncertain = names.filter(function(n) {
    var pts = itemMap[n].points;
    if (!pts) return false; // no price evidence for this item -> cannot residual against it
    var keys = Object.keys(pts);
    if (keys.length > 1) return true;
    return Math.abs(parseFloat(keys[0]) - itemMap[n].price) > 0.005;
  });
  if (uncertain.length === 1) {
    var u = uncertain[0];
    var unitOf = function(n) {
      var keys = itemMap[n].points ? Object.keys(itemMap[n].points) : [];
      return keys.length === 1 ? parseFloat(keys[0]) : itemMap[n].price;
    };
    var known = 0;
    names.forEach(function(n) {
      if (n === u) return;
      byName[n].forEach(function(s) { known = Math.round((known + s.qty * unitOf(n)) * 100) / 100; });
    });
    var uQty = byName[u].reduce(function(t, s) { return t + s.qty; }, 0);
    var residual = Math.round((gross - known) * 100) / 100;
    var matched = Object.keys(itemMap[u].points || {}).some(function(pp) {
      return Math.abs(residual - parseFloat(pp) * uQty) < 0.005;
    });
    if (residual > 0 && matched) {
      var alloc2 = {};
      names.forEach(function(n) {
        if (n === u) return;
        var c = itemMap[n].cat;
        byName[n].forEach(function(s) { alloc2[c] = Math.round(((alloc2[c] || 0) + s.qty * unitOf(n)) * 100) / 100; });
      });
      alloc2[itemMap[u].cat] = Math.round(((alloc2[itemMap[u].cat] || 0) + residual) * 100) / 100;
      return { ok: true, alloc: alloc2, method: 'residual' };
    }
  }
  return { ok: false, reason: 'price reconstruction ' + total.toFixed(2) + ' != gross ' + gross.toFixed(2) };
}

// Transactions rows (2D array incl. header) -> deposits (card, by Deposit ID) + cash (by sale date).
// Non-Complete/Payment or partially refunded rows -> flagged, never imported silently.
// PL-873-003: a payment that was REFUNDED IN FULL (refund row(s) sharing its Payment ID
// netting to zero — e.g. an accidental charge reversed on the spot) cancels out: both
// legs are excluded automatically into refundPairs (no phantom income, no manual entry).
function groupSquareTransactions(rows) {
  var h = rows[0].map(function(x) { return String(x).trim(); });
  function ix(n) { return h.indexOf(n); }
  var req = ['Date','Gross Sales','Fees','Net Total','Card','Cash','Deposit ID','Deposit Date','Description','Event Type','Transaction Status','Partial Refunds','Payment ID'];
  var missing = req.filter(function(n) { return ix(n) < 0; });
  if (missing.length) throw new Error('Transactions CSV: missing columns: ' + missing.join(', '));
  // The file's own tender columns. Square's Sales Summary reports these figures,
  // so the completeness check must read them here — not the groups below, which
  // drop refunded and flagged sales. (Oct 2026: a $50 cash raffle refunded $10
  // made the grouped total read $40 short and blocked a correct import.)
  var fileTotals = { card: 0, cash: 0, fees: 0 };
  for (var ft = 1; ft < rows.length; ft++) {
    var frow = rows[ft];
    if (!frow[ix('Date')] || frow[ix('Transaction Status')] === 'Voided') continue;
    fileTotals.card += parseSquareMoney(frow[ix('Card')]);
    fileTotals.cash += parseSquareMoney(frow[ix('Cash')]);
    fileTotals.fees -= parseSquareMoney(frow[ix('Fees')]);
  }
  // Pass 1: refund legs totalled per Payment ID.
  var refundsByPayment = {};
  for (var pr = 1; pr < rows.length; pr++) {
    var prow = rows[pr];
    if (!prow[ix('Date')] || prow[ix('Event Type')] !== 'Refund') continue;
    var pid = String(prow[ix('Payment ID')] || '').trim();
    if (!pid) continue;
    if (!refundsByPayment[pid]) refundsByPayment[pid] = { total: 0, rows: [], paired: false };
    // Square books a refund in Partial Refunds; Gross Sales on a refund leg is 0.
    var rg = parseSquareMoney(prow[ix('Partial Refunds')]);
    refundsByPayment[pid].total = Math.round((refundsByPayment[pid].total + rg) * 100) / 100;
    refundsByPayment[pid].rows.push({ date: String(prow[ix('Date')]).trim(), gross: rg });
  }
  // Pass 2: group payments; pair off fully-refunded ones.
  var depMap = {}, cashMap = {}, flagged = [], refundPairs = [];
  for (var r = 1; r < rows.length; r++) {
    var row = rows[r];
    if (!row[ix('Date')]) continue;
    var evType = row[ix('Event Type')];
    if (evType === 'Refund') continue; // handled via refundsByPayment / flagged below
    var t = { date: String(row[ix('Date')]).trim(),
              gross: parseSquareMoney(row[ix('Gross Sales')]), fee: -parseSquareMoney(row[ix('Fees')]),
              net: parseSquareMoney(row[ix('Net Total')]), card: parseSquareMoney(row[ix('Card')]),
              cash: parseSquareMoney(row[ix('Cash')]), depId: String(row[ix('Deposit ID')] || '').trim(),
              depDate: String(row[ix('Deposit Date')] || '').trim(), desc: row[ix('Description')] || '',
              paymentId: String(row[ix('Payment ID')] || '').trim() };
    if (row[ix('Transaction Status')] !== 'Complete' || evType !== 'Payment' ||
        parseSquareMoney(row[ix('Partial Refunds')]) !== 0) {
      flagged.push({ date: t.date, gross: t.gross, reason: 'status/refund: ' + row[ix('Transaction Status')] + '/' + evType });
    } else if (t.paymentId && refundsByPayment[t.paymentId]) {
      var rb = refundsByPayment[t.paymentId];
      rb.paired = true;
      if (Math.abs(rb.total + t.gross) < 0.005) {
        refundPairs.push({ date: t.date, gross: t.gross, paymentId: t.paymentId }); // cancels out — excluded
      } else {
        flagged.push({ date: t.date, gross: t.gross, reason: 'partially refunded — enter manually' });
      }
    } else if (t.depId) {
      if (!depMap[t.depId]) depMap[t.depId] = { depositId: t.depId, depositDate: t.depDate, gross: 0, fees: 0, net: 0, txns: [] };
      var d = depMap[t.depId];
      d.gross = Math.round((d.gross + t.gross) * 100) / 100;
      d.fees = Math.round((d.fees + t.fee) * 100) / 100;
      d.net = Math.round((d.net + t.net) * 100) / 100;
      d.txns.push(t);
    } else if (t.cash > 0) {
      if (!cashMap[t.date]) cashMap[t.date] = { date: t.date, amount: 0, txns: [] };
      cashMap[t.date].amount = Math.round((cashMap[t.date].amount + t.cash) * 100) / 100;
      cashMap[t.date].txns.push(t);
    } else {
      flagged.push({ date: t.date, gross: t.gross, reason: 'card txn with no Deposit ID (unsettled?)' });
    }
  }
  // Refund legs whose payment is not in this export (or only partially refunds it)
  // stay flagged for manual handling.
  Object.keys(refundsByPayment).forEach(function(pid) {
    if (refundsByPayment[pid].paired) return;
    refundsByPayment[pid].rows.forEach(function(leg) {
      flagged.push({ date: leg.date, gross: leg.gross, reason: 'status/refund: Complete/Refund' });
    });
  });
  return { deposits: Object.keys(depMap).map(function(k) { return depMap[k]; }).sort(function(a, b) { return a.depositDate < b.depositDate ? -1 : 1; }),
           cash: Object.keys(cashMap).map(function(k) { return cashMap[k]; }).sort(function(a, b) { return a.date < b.date ? -1 : 1; }),
           flagged: flagged, refundPairs: refundPairs, fileTotals: fileTotals };
}

// PL-B22 (Ric's rule): money the import cannot place is never dropped and never
// stops the books. It posts to Suspense, the I&E shows that line in bold, and a
// treasurer clears it once they know what it was.
var SUSPENSE_CATEGORY = 'Suspense \u2014 Unallocated';

// Per-deposit gross totals keyed by Square category (pre-mapping) — used by preview and import.
function sumSquareCategories(deposit, itemMap) {
  var totals = {}, flagged = [];
  deposit.txns.forEach(function(t) {
    var a = allocateTxnCategories(t.gross, parseTxnDescription(t.desc), itemMap);
    if (!a.ok) { flagged.push({ date: t.date, gross: t.gross, reason: a.reason }); return; }
    Object.keys(a.alloc).forEach(function(c) { totals[c] = Math.round(((totals[c] || 0) + a.alloc[c]) * 100) / 100; });
  });
  return { totals: totals, flagged: flagged };
}

// Build cashbook rows for one deposit: per-ledger-category receipts + one fee payment row.
// mapping: {squareCat: {cat, fund}}; opts: {ref, bank, feeCategory}. Rows: [date,type,ref,desc,fund,cat,bank,receipt,payment]
// Never guesses: unmapped categories or unallocatable txns -> ok:false (manual entry required).
function buildSquareSettlementRows(deposit, itemMap, mapping, opts) {
  opts = opts || {};
  var sums = sumSquareCategories(deposit, itemMap);
  // PL-8119-001: a GUIDED FIX supplies the allocation the importer could not
  // derive (a custom amount keyed at the till, a variable-priced item). It is
  // accepted ONLY when it accounts for the unplaced money TO THE CENT, so a
  // typo in the fix panel can never post a deposit that does not add up.
  var forced = (opts.forced && opts.forced.lines && opts.forced.lines.length) ? opts.forced.lines : null;
  var usedForced = null;
  var unplaced = [];   // PL-B22: each entry becomes a Suspense receipt row
  if (sums.flagged.length) {
    if (forced) {
      var need = 0;
      sums.flagged.forEach(function(f) { need = Math.round((need + f.gross) * 100) / 100; });
      var got = 0;
      forced.forEach(function(l) { got = Math.round((got + (Number(l.amount) || 0)) * 100) / 100; });
      if (Math.abs(got - need) > 0.005) {
        return { ok: false, flagged: sums.flagged,
                 error: 'the fix adds to $' + got.toFixed(2) + ' but $' + need.toFixed(2) + ' is unplaced' };
      }
      usedForced = forced;
    } else {
      var flagTotal = 0;
      sums.flagged.forEach(function(f) { flagTotal = Math.round((flagTotal + f.gross) * 100) / 100; });
      unplaced.push({ why: 'unallocated till items', amount: flagTotal });
    }
  }
  var unmapped = Object.keys(sums.totals).filter(function(c) { return !mapping[c]; }).sort();
  unmapped.forEach(function(c) {
    unplaced.push({ why: 'Square category "' + c + '" has no ledger account', amount: sums.totals[c] });
  });
  var catTotals = {};
  Object.keys(sums.totals).forEach(function(sqCat) {
    if (!mapping[sqCat]) return;   // PL-B22: handled by the Suspense rows below
    var m = mapping[sqCat];
    var key = m.cat + '|' + (m.fund || 'General');
    catTotals[key] = Math.round(((catTotals[key] || 0) + sums.totals[sqCat]) * 100) / 100;
  });
  // Guided lines are already LEDGER categories, so they bypass the Square-name
  // mapping and land straight in the same category total.
  (usedForced || []).forEach(function(l) {
    var c = String(l.cat || '').trim();
    if (!c || !(Number(l.amount) > 0)) return;
    var fkey = c + '|' + (l.fund || 'General');
    catTotals[fkey] = Math.round(((catTotals[fkey] || 0) + (Number(l.amount) || 0)) * 100) / 100;
  });
  var rows = Object.keys(catTotals).sort().map(function(key) {
    var parts = key.split('|');
    return [deposit.depositDate, 'Receipt', opts.ref || '', 'Square sales dep ' + deposit.depositDate, parts[1], parts[0], opts.bank || '', catTotals[key], ''];
  });
  unplaced.forEach(function(u) {
    if (!(u.amount > 0)) return;
    rows.push([deposit.depositDate, 'Receipt', opts.ref || '',
      'Square sales dep ' + deposit.depositDate + ': ' + u.why,
      'General', SUSPENSE_CATEGORY, opts.bank || '', u.amount, '']);
  });
  if (deposit.fees > 0) rows.push([deposit.depositDate, 'Payment', opts.ref || '', 'Square merchant fees', 'General', opts.feeCategory || 'Bank & Merchant Fees', opts.bank || '', '', deposit.fees]);
  return { ok: true, rows: rows, receipts: deposit.gross, fees: deposit.fees, net: deposit.net,
           flagged: [], unmapped: unmapped, suspense: unplaced };
}

// Settlement self-check: receipts - fees = net (to the cent).
function validateSquareSettlement(s) {
  var diff = Math.round((s.receipts - s.fees - s.net) * 100) / 100;
  return { ok: Math.abs(diff) < 0.005, diff: diff };
}

// transfer-details rows -> per-deposit bank totals + non-sale rows (Adjustment/Payout) for flagging.
function detectSquareAnomalies(rows) {
  var h = rows[0].map(function(x) { return String(x).trim(); });
  var iT = h.indexOf('Type'), iD = h.indexOf('Deposited'), iDep = h.indexOf('Deposit ID'), iDate = h.indexOf('Deposit Date');
  if (iT < 0 || iD < 0 || iDep < 0) throw new Error('transfer-details: required columns missing');
  var totals = {}, special = [];
  for (var r = 1; r < rows.length; r++) {
    var id = String(rows[r][iDep] || '').trim(); if (!id) continue;
    totals[id] = Math.round(((totals[id] || 0) + parseSquareMoney(rows[r][iD])) * 100) / 100;
    var type = String(rows[r][iT] || '').trim();
    if (type !== 'Payment' && type !== 'GST on Fees') special.push({ type: type, date: rows[r][iDate], amount: parseSquareMoney(rows[r][iD]), depositId: id });
  }
  return { depositTotals: totals, special: special };
}

// Refs already present in the cashbook (duplicate-import guard).
function findDuplicateSquareRefs(refs, existingRefs) {
  var seen = {};
  existingRefs.forEach(function(r) { seen[String(r)] = true; });
  return refs.filter(function(r) { return seen[String(r)]; });
}

// PL-871-009/PL-872-005/PL-873-004: Cash-banking variance — per BANKING EVENT.
// All cash sale-days sharing a "Banked on" date are ONE deposit (weekly or monthly
// banking): Square's total for those days is compared against the banked total ONCE,
// giving ONE Cash Short / Cash Over row per banking date — the treasurer reconciles
// deposit slip vs Square report directly.
// squareCash: [{date, amount}] (days WRITTEN this import). cashAmts: {soldDate: amount}
// (blank = 0 share of the deposit). cashDates: {soldDate: bankingDate} (missing/blank
// = deferred day, excluded — re-import writes it later). Returns one entry per banking
// date: {bankedOn, dayCount, squareTotal, bankedTotal, variance} — variance positive
// = OVER (banked more than Square sold), negative = SHORT. Pure — Node-testable.
function computeCashBankingVariances(squareCash, cashAmts, cashDates) {
  var groups = {};
  (squareCash || []).forEach(function(g) {
    var bd = cashDates && cashDates[g.date];
    if (!bd) return; // deferred day — not part of any banking event yet
    var b = cashAmts && cashAmts[g.date] !== undefined && cashAmts[g.date] !== '' ? Number(cashAmts[g.date]) : 0;
    if (isNaN(b)) b = 0;
    if (!groups[bd]) groups[bd] = { bankedOn: bd, dayCount: 0, squareTotal: 0, bankedTotal: 0 };
    groups[bd].dayCount++;
    groups[bd].squareTotal = Math.round((groups[bd].squareTotal + g.amount) * 100) / 100;
    groups[bd].bankedTotal = Math.round((groups[bd].bankedTotal + b) * 100) / 100;
  });
  return Object.keys(groups).sort().map(function(k) {
    var e = groups[k];
    e.variance = Math.round((e.bankedTotal - e.squareTotal) * 100) / 100;
    return e;
  });
}

function getReadmeContent(config, tz) {
  var rows = [
    [config.entityName + ' — Cash-Basis Ledger (' + config.fyLabel + ')', 'title'],
    ['Ledger Core v' + PRISM_VERSION + ' — matches Ledger Tools → ℹ️ About Prism Ledger.', 'body'],
    ['▶ CLICK HERE to run Refresh README from the Ledger Tools menu (after a script update).', 'refresh'],
    ['=HYPERLINK("https://prismbusiness.au", "Copyright © " & YEAR(TODAY()) & " Prism Business Initiatives")', 'copyright'],
    ['For support email: support@prismbusiness.au', 'support'],
    ['', 'spacer'],
    ['FY Period: ' + Utilities.formatDate(config.fyStartDate, tz, 'dd MMM yyyy') + ' to ' + Utilities.formatDate(config.fyEndDate, tz, 'dd MMM yyyy'), 'body'],
    ['', 'spacer'],
    ['🏦 WHERE DO MY BANK ACCOUNTS LIVE?', 'rule_heading'],
    ['• To view account numbers & live balances: Go to 4. Member Dashboard (Bank Overview table).', 'rule'],
    ['• To select an account for a transaction: Go to 1. Cashbook → Column H (use dropdown).', 'rule'],
    ['• To ADD or REMOVE a bank account: Click 📋 Ledger Tools in the top menu.', 'rule'],
    ['', 'spacer'],
    ['HOW TO USE THIS LEDGER', 'heading'],
    ['This workbook uses cash-basis accounting. No journals, no double-entry, no balance sheet.', 'body'],
    ['If money hits the bank, record it. If money leaves the bank, record it. That is all.', 'body'],
    ['', 'spacer'],
    ['BEFORE YOU START', 'heading'],
    ['Bank statements: each month, download the statement PDF for every account from internet banking.', 'body'],
    ['     Tab 2 (Bank Reconciliation) needs the closing balance shown on each statement. No internet', 'body'],
    ['     banking access? Ask the club to arrange it before you take over as treasurer.', 'body'],
    ['Dropdowns: the little list that appears when you click a cell — pick from the list, do not type.', 'body'],
    ['Exports (Square clubs only): three files, all the same month: Payments → Transactions → Export,', 'body'],
    ['     Reports → Item Sales → Export, and Reports → Sales Summary → Export (the totals page).', 'body'],
    ['     More help: prismbusiness.au, see "Square income, explained".', 'body'],
    ['', 'spacer'],
    ['THE TABS', 'heading'],
    ['0. README  —  This page. Read it first.', 'body'],
    ['1. Cashbook  —  Enter every receipt and payment here. Use the dropdown menus.', 'body'],
    ['2. Bank Reconciliation  —  Check the cashbook matches the bank statement. Every bank account', 'body'],
    ['     has its own column — one printout shows all accounts.', 'body'],
    ['3. Restricted Funds  —  See the running balance of each restricted fund (auto-calculated).', 'body'],
    ['4. Member Dashboard  —  A simple summary for meetings. No jargon.', 'body'],
    ['5. Income & Expenditure  —  Categorised summary with Month, Custom Range, and YTD columns for AGM reporting.', 'body'],
    ['6. Assets & Liabilities  —  The year-end list of what the club owns and owes. Fill it in any time;', 'body'],
    ['     complete it before the books are archived. No balancing — the totals are just sums of the list.', 'body'],
    ['', 'spacer'],
    ['MONTHLY ROUTINE', 'heading'],
    ['1.  Enter all transactions for the month in Tab 1 (Cashbook).', 'body'],
    ['2.  Download each bank account\u2019s statement PDF for the month.', 'body'],
    ['3.  Open Tab 2 (Bank Reconciliation). Each bank account has its own column: enter that account\u2019s', 'body'],
    ['     Statement From Date and To Date, and its Statement Closing Balance from the bank PDF.', 'body'],
    ['4.  Every account\u2019s Status row should say "RECONCILED". If not, investigate any missing or', 'body'],
    ['     incorrect transaction for that account.', 'body'],
    ['5.  Once all accounts are reconciled, use Ledger Tools > Archive Reconciliation to save and start the next period.', 'body'],
    ['6.  Cash Short or Cash Over from Square cash banking shows on Tab 5 (Income & Expenditure) under', 'body'],
    ['     CASH VARIANCE — explain any variance at the meeting.', 'body'],
    ['', 'spacer'],
    ['GOLDEN RULES', 'rule_heading'],
    ['- Only enter: Date, Ref No, Description, Amounts. Use dropdowns for everything else.', 'rule'],
    ['- Never type in columns B (Txn ID) or K (Net Engine) — they are protected formulas.', 'rule'],
    ['- If you need to edit formula columns, use Ledger Tools → Temporary Unlock.', 'rule'],
    ['- Enter the amount in EITHER Receipt $ OR Payment $ — never both on the same row.', 'rule'],
    ['- The Cashbook reads newest month first — each month has its own bold title row.', 'rule'],
    ['- Back-dated an entry? Ledger Tools → ↕️ Sort Cashbook by Date puts it in its month.', 'rule'],
    ['- Always pick a Fund from the dropdown — this drives the restricted fund tracker (Tab 3).', 'rule'],
    ['- On 6. Assets & Liabilities, never type over the Cash at Bank cell — it pulls from the Bank Rec.', 'rule'],
    ['- Column N (Check) flags errors automatically — fix anything it highlights in red.', 'rule'],
    ['- After a script update, refresh the README: Ledger Tools → 🖨 Refresh README.', 'rule'],
    ['- Ctrl+Shift+R is NOT a refresh in Sheets — it right-aligns the selected cell.', 'rule'],
    ['-     To reload the page use Refresh README from Ledger Tools menu.', 'rule'],
    ['', 'spacer'],
    ['YEAR-END ROUTINE', 'heading'],
    ['1.  Complete 6. Assets & Liabilities — the year-end list of what the club owns and owes.', 'body'],
    ['2.  Run 📋 Ledger Tools → Archive Snapshot Now.', 'body'],
    ['3.  Save the archived PDF/CSV snapshot to the club records.', 'body'],
    ['4.  Create a new copy of this spreadsheet for the next financial year.', 'body']
  ];
  // PL-870-005: Square clubs get the settlement-import routine in the README.
  // PL-873-015: + daily cash-banking section (Terminal More → Reports, count
  // drawer minus float, compare to Square's cash sales, variance). Steps are
  // kept ≤ ~1 printed line (~118 chars) so rows stay the same height as the
  // sections above (auto-fit on wrapped rows made the area cramped/uneven),
  // and the block ends with a spacer so YEAR-END keeps its blank separator.
  if (config.cardTerminal === 'Square') {
    var sqRows = [
      // NB: no leading spacer — the main array's spacer before the YEAR-END
      // slot already separates the preceding section; adding one here made a
      // double blank (PL-873-015: always exactly ONE blank between sections).
      ['SQUARE (CARD TERMINAL) — DAILY CASH BANKING (CLOSE OF BUSINESS)', 'heading'],
      ['Each trading day, prove the cash before you leave:', 'body'],
      ['1.  On the Square Terminal tap "More" (bottom-right) → Reports.', 'body'],
      ['     The day\u2019s trading is shown separated into Card and Cash.', 'body'],
      ['2.  Count the cash drawer and subtract the float — the remainder is the cash TAKEN for the day.', 'body'],
      ['3.  Compare cash TAKEN with Square\u2019s Cash sales figure. They should be equal.', 'body'],
      ['4.  A difference is a variance: hunt it the same day (sale not keyed, wrong amount, drawer error).', 'body'],
      ['5.  Bank the cash TAKEN. The float stays in the drawer for tomorrow.', 'body'],
      ['6.  Seal the banking cash in a bag with a note showing: date, Square cash sales, cash', 'body'],
      ['     counted, variance (+/−), and the amount being banked. That note is the record.', 'body'],
      ['7.  At month end the note in each bag gives you the banked amount for that day\u2019s Square', 'body'],
      ['     cash sales — this is what the monthly import below asks you to enter per cash day.', 'body'],
      ['8.  Do NOT type these rows into the Cashbook — the import writes them and any Cash Short /', 'body'],
      ['     Cash Over automatically. Hand-entering Square cash would double-count it.', 'body'],
      ['', 'spacer'],
      ['SQUARE (CARD TERMINAL) MONTHLY ROUTINE', 'heading'],
      ['1.  Export THREE reports from Square Dashboard, all for the same month:', 'body'],
      ['     • Payments → Transactions → Export CSV', 'body'],
      ['     • Reports → Item Sales → Export CSV', 'body'],
      ['     • Reports → Sales Summary → Export CSV (the totals page, not the item list)', 'body'],
      ['     Plain-English guide with worked examples: prismbusiness.au, "Square income, explained".', 'body'],
      ['2.  Ledger Tools → 💳 Import Square Report → choose the files → Check Report.', 'body'],
      ['3.  Review the preview: map Square categories to ledger categories (saved for next time), confirm each', 'body'],
      ['     cash day\u2019s banking date, and enter what you ACTUALLY banked that day (the note from the', 'body'],
      ['     banking bag, or the deposit slip).', 'body'],
      ['4.  Confirm — each card deposit writes as split rows: gross income per category + one merchant-fee payment.', 'body'],
      ['     Each cash day writes its category rows on the banking date.', 'body'],
      ['5.  Cash differences: if the amount banked differs from Square\u2019s cash sales, one visible Cash Short', 'body'],
      ['     (expense) or Cash Over (income) row is written — investigate anything repeated or large.', 'body'],
      ['6.  NEVER enter Square card deposits, cash takings, or fees by hand — the import writes them.', 'body'],
      ['     Manual Square rows double-count the money.', 'body'],
      ['7.  Payouts/instant transfers/adjustments are NOT imported — enter them via the Split wizard.', 'body'],
      ['     Unbanked cash days: leave the banking date blank now, re-import the same CSV after banking —', 'body'],
      ['     already-written days are skipped automatically.', 'body'],
      ['', 'spacer']
    ];
    for (var q = 0; q < rows.length; q++) {
      if (rows[q][1] === 'heading' && rows[q][0] === 'YEAR-END ROUTINE') {
        rows.splice.apply(rows, [q, 0].concat(sqRows));
        break;
      }
    }
  }
  return rows;
}

function styleReadme(readme, readmeContent) {
  var readmeValues = readmeContent.map(function(row) { return [row[0]]; });
  // PL-898-030: the nav band occupies row 1; content starts at row 2.
  readme.getRange(2, 1, readmeValues.length, 1).setValues(readmeValues);
  // PL-873-015: whole page in Inter, minimum 11pt (headings/copyright 12pt,
  // title 16pt). Row heights stay on Sheets' auto-fit — every content row is
  // now a single ~1-line step (the long Square steps were split), so
  // auto-fit yields uniform rows; forcing heights risks clipping wrapped
  // lines (PL-873-012 lesson) and Sheets offers no auto-fit OFF switch.
  readme.getRange(2, 1, readmeContent.length, 1)
    .setFontFamily('Inter').setFontSize(11);
  readmeContent.forEach(function(row, i) {
    var cell = readme.getRange(i + 2, 1);
    var t = row[1];
    if (t === 'title') { cell.setFontSize(16).setFontWeight('bold').setFontColor('#FFFFFF').setBackground('#2F3542'); }
    else if (t === 'refresh') { cell.setFontSize(12).setFontWeight('bold').setFontColor('#0277BD').setFontLine('underline'); }
    else if (t === 'copyright') { cell.setFontSize(12).setFontWeight('bold').setBackground('#E1F5FE'); }
    else if (t === 'support') { cell.setFontSize(12).setFontWeight('bold').setBackground('#E1F5FE').setFontColor('#0277BD'); }
    else if (t === 'heading') { cell.setFontSize(12).setFontWeight('bold').setBackground('#EAEEF3'); }
    else if (t === 'rule_heading') { cell.setFontSize(12).setFontWeight('bold').setBackground('#FFEBEE').setFontColor('#B45309'); }
  });
  readme.getRange(2, 1, readmeContent.length, 1).setWrap(true);
  readme.setColumnWidth(1, 850);
  readme.setFrozenRows(2);
  try { writeNavBandOn_(readme.getParent(), readme, 0); } catch (eNb) { Logger.log('readme band: ' + eNb.message); }
  // PL-890-003: version stamp — B1 carries the library version the README was
  // rendered with. ensureReadmeCurrent/onSelectionChange compare it against
  // the live PRISM_VERSION to decide when the page has gone stale.
  readme.getRange('B2').setValue(PRISM_VERSION);
}

// ============================================================
//  ASSETS & LIABILITIES TAB (PL-890-001) — manual year-end list
//  A simple list of what the club owns and owes — NOT a balance
//  sheet. No balancing, nothing pulled from the Cashbook or
//  Dashboard. ONE sanctioned exception: the Cash at Bank row is
//  a LOCKED cell sourced from 2. Bank Reconciliation row 13
//  (each bank column's Cashbook Closing Balance) so Total Assets
//  is accurate; the reader-facing note says where it came from.
//  Everything else is typed by the treasurer. Data cells are
//  unprotected (Protection.setUnprotectedRanges) so volunteers
//  never need Temporary Unlock; the Cash at Bank value, both
//  totals and the header/notes rows stay locked, and
//  ensureAssetsCashAtBankFormula re-stamps the formula if a
//  Temporary-Unlock tamper blanks it. Year-end completion flag
//  feeds the Archive Snapshot nudge; extractAssetsState carries
//  completed content across an upgrade.
// ============================================================

// Sum of every bank column's Cashbook Closing Balance (row 13 of the
// columnar recon). $B$13:$AZ$13 spans any realistic number of accounts;
// IFERROR guards a recon tab that is missing or mid-rebuild.
var AL_CASH_AT_BANK_FORMULA = "=IFERROR(SUM('2. Bank Reconciliation'!$B$14:$AZ$14),0)";

// Layout anchors (single source of truth — the builder, the archive gate
// and the migration collector all read these).
var AL_LAYOUT = {
  note1Row: 3, note2Row: 5,
  flagRow: 7,   asAtRow: 8,          // B7 = Yes/No flag, B8 = as-at date
  bandA: 10,   hdrA: 11,             // ASSETS band + header row
  aFirst: 12, aLast: 21,             // asset data block (10 rows; row 12 = Cash at Bank)
  totA: 22,                          // TOTAL ASSETS (LIST)
  bandL: 24, hdrL: 25,               // LIABILITIES band + header row
  lFirst: 26, lLast: 35,             // liability data block (10 rows)
  totL: 36,                          // TOTAL LIABILITIES (LIST)
  footRow: 38                        // closing note
};

// Fresh-build pre-seeds for the ASSETS block (all editable/deletable).
var AL_SEEDS = [
  'Cash on Hand (float)', 'Stock on Hand', 'Furniture & Fittings',
  'Equipment', 'Other'
];

// Build (or rebuild) the 6. Assets & Liabilities tab. Pure write from
// config (+ optional config.assetsState carried by an upgrade) — same
// self-heal style as writeSettingsSheet, safe to retry idempotently.
function buildAssetsLiabilitiesTab(al, config) {
  config = config || {};
  var st = config.assetsState || null;

  // Title + contract notes
  al.getRange(2, 1).setValue('ASSETS & LIABILITIES — ' + (config.entityName || 'Club') + ' (' + (config.fyLabel || 'Current FY') + ')')
    .setFontSize(14).setFontWeight('bold');
  al.getRange('A3:A5').setValues([
    ['A simple list of what the club OWNS (assets) and OWES (liabilities). This is NOT a balance sheet —'],
    ['there is NO balancing. The totals below do NOT need to match anything.'],
    ['Complete the list at year end, before the books are archived — it can stay here all year.']
  ]).setFontStyle('italic').setFontColor('#475569').setFontSize(10);

  // Year-end completion flag + as-at date
  al.getRange(7, 1).setValue('Year-end list completed?').setFontWeight('bold');
  al.getRange(7, 2).setValue(st && st.completed ? st.completed : 'No')
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Yes', 'No'], true).setAllowInvalid(true).build());
  al.getRange(8, 1).setValue('As at:').setFontWeight('bold');
  al.getRange(8, 2).setValue(st && st.asAt ? st.asAt : '')
    .setNumberFormat('dd/mm/yyyy')   // PL-898-016: Australian date display app-wide
    .setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(true).build());

  // Column headers (assets block + liabilities block)
  var hdrs = ['Item', 'Description / Location', 'Value ($)', 'Notes'];
  var hdrCells = ['A11', 'B11', 'C11', 'D11', 'A25', 'B25', 'C25', 'D25'];
  for (var h = 0; h < 8; h++) {
    al.getRange(hdrCells[h]).setValue(hdrs[h % 4]).setFontWeight('bold').setBackground('#EAEEF3');
  }

  // Block bands
  al.getRange('A10').setValue('ASSETS').setFontWeight('bold').setBackground('#2F3542').setFontColor('#FFFFFF');
  al.getRange('A24').setValue('LIABILITIES').setFontWeight('bold').setBackground('#2F3542').setFontColor('#FFFFFF');

  // Asset rows: row 11 = Cash at Bank (LOCKED, sourced from the recon);
  // rows 12-16 pre-seeded; the rest blank. Carried upgrade rows overwrite
  // their original coordinates.
  var carried = {};
  if (st && st.rows) {
    for (var cr = 0; cr < st.rows.length; cr++) carried[st.rows[cr].row] = st.rows[cr];
  }
  al.getRange(12, 1).setValue('Cash at Bank');
  al.getRange(12, 2).setValue('All bank accounts');
  al.getRange(12, 3).setFormula(AL_CASH_AT_BANK_FORMULA);
  al.getRange(12, 4).setValue('Sourced from 2. Bank Reconciliation — checked against the bank. Do not type over this cell.');
  // PL-890-004: disagreement alarm — C12 can only be changed during a
  // Temporary Unlock window; if its value ever stops matching the Bank Rec
  // (recon row 14), E12 flags it in amber caps right beside the number.
  al.getRange(12, 5).setFormula('=IF(N(C12)<>IFERROR(SUM(\'2. Bank Reconciliation\'!$B$14:$AZ$14),0),"⚠️ DOES NOT AGREE WITH BANK RECONCILIATION","")')
    .setFontWeight('bold').setFontColor('#B45309');
  for (var r = 13; r <= 21; r++) {
    var c = carried[r];
    if (c) {
      al.getRange(r, 1).setValue(c.item || '');
      al.getRange(r, 2).setValue(c.desc || '');
      al.getRange(r, 3).setValue(c.value === '' || c.value === null || c.value === undefined ? '' : c.value);
      al.getRange(r, 4).setValue(c.notes || '');
    } else if (r - 13 < AL_SEEDS.length) {
      al.getRange(r, 1).setValue(AL_SEEDS[r - 13]);
    } else {
      al.getRange(r, 1).setValue('');
    }
  }

  // Liability rows (blank unless carried)
  for (var lr = 26; lr <= 35; lr++) {
    var cl = carried[lr];
    if (cl) {
      al.getRange(lr, 1).setValue(cl.item || '');
      al.getRange(lr, 2).setValue(cl.desc || '');
      al.getRange(lr, 3).setValue(cl.value === '' || cl.value === null || cl.value === undefined ? '' : cl.value);
      al.getRange(lr, 4).setValue(cl.notes || '');
    }
  }

  // Totals — labelled (LIST) so nobody mistakes them for a balance check
  al.getRange(22, 1).setValue('TOTAL ASSETS (LIST)').setFontWeight('bold');
  al.getRange(22, 3).setFormula('=SUM(C12:C21)').setFontWeight('bold');
  al.getRange(36, 1).setValue('TOTAL LIABILITIES (LIST)').setFontWeight('bold');
  al.getRange(36, 3).setFormula('=SUM(C26:C35)').setFontWeight('bold');

  // Footer note
  al.getRange(38, 1).setValue('Cash at bank is included automatically from 2. Bank Reconciliation — do not type over it.')
    .setFontStyle('italic').setFontColor('#475569').setFontSize(10);
  al.getRange(39, 1).setValue('Changes to Cash at Bank require Temporary Unlock (Ledger Tools). Any disagreement with the Bank Rec shows the flag beside it.')
    .setFontStyle('italic').setFontColor('#475569').setFontSize(10);

  // Formats: money on the value column (data rows + totals), date on B7
  al.getRange('C12:C36').setNumberFormat('$#,##0.00;($#,##0.00);"-"');
  al.getRange('B8').setNumberFormat('dd/mm/yyyy');   // PL-898-016: Australian date display

  // Structural protection WITH editable data ranges — volunteers type
  // straight into the list without Temporary Unlock. The Cash at Bank
  // value cell, both totals and the header/notes rows stay locked.
  // (removeEditors is left to PHASE 12's structural loop, which runs after
  // this and does not clear unprotected ranges.)
  try {
    var p = al.protect().setDescription('Structural protection');
    p.setUnprotectedRanges([
      al.getRange('A7:B8'),    // completion flag + as-at date
      al.getRange('A11:B21'),  // asset Item + Description
      al.getRange('C13:C21'),  // asset Values EXCEPT Cash at Bank (C12)
      al.getRange('D11:D21'),  // asset Notes
      al.getRange('A25:D35')   // entire liabilities list
    ]);
  } catch (eP) { Logger.log('A&L protection error: ' + eP.message); }

  al.setColumnWidth(1, 220); al.setColumnWidth(2, 240);
  al.setColumnWidth(3, 130); al.setColumnWidth(4, 320); al.setColumnWidth(5, 300);
  try { if (typeof applyAssetsVisuals_ === 'function') applyAssetsVisuals_(al); } catch (eAV) { if (typeof Logger !== 'undefined') Logger.log('A&L visuals: ' + eAV.message); }
  try { writeNavBandOn_(al.getParent(), al, 6); } catch (eNb) {}
}

// Self-heal: re-stamp the Cash at Bank formula if a volunteer overtyped it
// during a Temporary Unlock window (formula blank = tampered; a typed number
// is left alone by getFormula()==='' only when the cell holds a literal —
// getFormula() returns '' for literals too, so this re-stamps both cases).
// Idempotent, trigger-safe, never throws.
function ensureAssetsCashAtBankFormula(ss) {
  try {
    var al = ss.getSheetByName('6. Assets & Liabilities');
    if (!al) return;
    var cell = al.getRange('C12');
    if (String(cell.getFormula()) === '') cell.setFormula(AL_CASH_AT_BANK_FORMULA);
  } catch (e) { Logger.log('ensureAssetsCashAtBankFormula: ' + e.message); }
}

// PL-890-002: whole-tab self-heal — if Phase 10c died transiently during a
// build/migration (its catch-and-log hides the failure), the tab is missing
// entirely. Rebuild it in place from config. Idempotent, trigger-safe, and
// never throws (same pattern as the README self-heal, PL-871-007).
function ensureAssetsLiabilitiesSheet(ss, config) {
  try {
    if (!ss.getSheetByName('6. Assets & Liabilities')) {
      buildAssetsLiabilitiesTab(ss.insertSheet('6. Assets & Liabilities'), config || {});
      SpreadsheetApp.flush();
      Logger.log('ensureAssetsLiabilitiesSheet: tab was missing — rebuilt.');
      return true;
    }
  } catch (e) { Logger.log('ensureAssetsLiabilitiesSheet: ' + e.message); }
  return false;
}

// Pure helper — collectMigrationData feed. values = A6:D35 dump of an old
// A&L tab (getRange(6, 1, 30, 4).getValues()); dump[i] is sheet row 6+i.
// Returns {completed, asAt, rows[]} or null when the tab holds nothing.
// Formula-owned cells (Cash at Bank row 11, both totals) are never carried.
function extractAssetsState(values) {
  if (!values || !values.length) return null;
  var L = AL_LAYOUT;
  var completed = String(values[L.flagRow - 7][1] || '').trim();
  var asAt = values[L.asAtRow - 7][1] instanceof Date ? values[L.asAtRow - 7][1] : null;
  var rows = [];
  for (var i = 0; i < values.length; i++) {
    var sheetRow = 7 + i;
    var item = values[i][0], desc = values[i][1], value = values[i][2], notes = values[i][3];
    if (item === '' && desc === '' && (value === '' || value === null) && (notes === '' || notes === null)) continue;
    if (sheetRow === L.flagRow || sheetRow === L.asAtRow) continue; // flag/as-at rows live in col B — not list data
    if (sheetRow === L.bandA || sheetRow === L.bandL) continue;     // section bands
    if (sheetRow === L.aFirst) continue;                       // Cash at Bank row — formula-owned
    if (sheetRow === L.totA || sheetRow === L.totL) continue;  // totals — formula-owned
    if (sheetRow >= L.hdrA && sheetRow < L.aFirst) continue;   // assets header
    if (sheetRow >= L.hdrL && sheetRow < L.lFirst) continue;   // liabilities header
    rows.push({ kind: sheetRow < L.totA ? 'asset' : 'liability', row: sheetRow,
                item: item, desc: desc, value: value, notes: notes });
  }
  if (!rows.length && completed !== 'Yes' && !asAt) return null;
  return { completed: completed, asAt: asAt, rows: rows };
}

// Pure helper — archive gate decision. Prompt only when a human is present
// (UI available) AND the year-end flag is not 'Yes'. The 2 AM monthly
// archive trigger has no UI, so it can never prompt.
function shouldPromptAssetsCompletion(completed, hasUi) {
  if (!hasUi) return false;
  return String(completed || '').trim() !== 'Yes';
}

// ============================================================
//  SETUP FORM & DATA PROCESSOR
// ============================================================

function setupAndBuildLedger() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  if (ss.getSheetByName('_Settings')) {
    var resp = ui.alert('Ledger Already Configured', 'Re-running setup will WIPE ALL DATA and rebuild from scratch.\n\nProceed?', ui.ButtonSet.YES_NO);
    if (resp !== ui.Button.YES) return;
  }
  // Calculate default FY dates for the form
  var now = new Date();
  var y = now.getFullYear();
  var defaultFYStart = (now.getMonth() >= 6) ? (y + '-07-01') : ((y - 1) + '-07-01');
  var defaultFYEnd = (now.getMonth() >= 6) ? ((y + 1) + '-06-30') : (y + '-06-30');
  // Build the HTML by loading the template file and injecting defaults
  var template = HtmlService.createTemplateFromFile('setupDialog');
  template.defaultFYStart = defaultFYStart;
  template.defaultFYEnd = defaultFYEnd;
  var html = template.evaluate().setWidth(720).setHeight(780).setTitle('Prism Ledger Setup');
  ui.showModalDialog(html, 'Prism Ledger Setup');
}

function processSetupData(rawConfig) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tz = ss.getSpreadsheetTimeZone();
  var fyStartDate = parseDate(rawConfig.fyStart || rawConfig.fyStartDate);
  if (!fyStartDate) throw new Error('Invalid start date: ' + (rawConfig.fyStart || rawConfig.fyStartDate));
  var fyEndDate = parseDate(rawConfig.fyEnd || rawConfig.fyEndDate);
  if (!fyEndDate) {
    // Auto-calculate 12 months from start
    fyEndDate = new Date(fyStartDate.getFullYear(), fyStartDate.getMonth() + 12, fyStartDate.getDate() - 1);
  }
  fyStartDate = normalizeDateOnly(fyStartDate); // PL-860-008
  fyEndDate = normalizeDateOnly(fyEndDate);
  var fyLabel = (fyStartDate.getMonth() === 6 && fyStartDate.getDate() === 1) ?
    fyStartDate.getFullYear() + '-' + String(fyEndDate.getFullYear()).slice(2) :
    'FY ' + Utilities.formatDate(fyStartDate, tz, 'MMM yyyy');

  // Restricted funds: form sends an array (from bank checkboxes + virtual funds field)
  var restrictedFunds = rawConfig.restrictedFunds || [];
  if (typeof restrictedFunds === 'string') {
    restrictedFunds = restrictedFunds.split(',').map(function(s) { return s.trim(); }).filter(Boolean);
  }

  // Opening balances from bank accounts
  // The setup form sends the array as 'bankAccounts'; the migration engine sends 'banks'
  var banks = rawConfig.bankAccounts || rawConfig.banks;
  if (!banks || !banks.forEach) throw new Error('No bank accounts received from setup form.');
  var openingBalances = {};
  var totalBankCash = 0;
  banks.forEach(function(b) { openingBalances[b.label] = b.ob; totalBankCash += b.ob; });
  openingBalances['Total'] = totalBankCash;
  openingBalances['General'] = totalBankCash;

  // Custom categories from the setup form (Chart of Accounts)
  var incomeCategories = rawConfig.incomeCategories || ['Subscriptions','Donations','Bar Takings','Hall Hire','Rent Received','Grants-In','Interest','Suspense — Unallocated','Cash Over'];
  var expenseCategories = rawConfig.expenseCategories || ['Grants-Out','Insurance','Utilities','Welfare Spending','Admin','Bank Fees','Equipment','Travel','Functions','Cash Short'];

  var config = {
    entityName: rawConfig.entityName,
    fyLabel: fyLabel,
    fyStartDate: fyStartDate,
    fyEndDate: fyEndDate,
    bankAccounts: banks,
    restrictedFunds: restrictedFunds,
    openingBalances: openingBalances,
    incomeCategories: incomeCategories,
    expenseCategories: expenseCategories,
    cardTerminal: rawConfig.cardTerminal || 'None'
  };
  buildLedgerSystem(config);
  // PL-898-005: backups default-ON — setup installs the trigger itself.
  try { ensureBackupTrigger_(ss); } catch (eBk) { Logger.log('setup backup trigger: ' + eBk.message); }
  try { var file = DriveApp.getFileById(ss.getId()); file.setName(config.entityName + ' - Prism Ledger (' + config.fyLabel + ')'); } catch (err) { Logger.log('Could not rename file: ' + err.message); }
  refreshValidationCache();
  onOpen();
  return 'OK';
}

// ============================================================
//  LEDGER BUILDER (14-PHASE ENGINE + ERROR HANDLING + I&E TAB)
// ============================================================

// PL-871-008: Phase 4 body — pure write from config, safe to retry idempotently.
function writeSettingsSheet(settings, config) {
  var settingsRows = [['System Parameter','Value'],['Financial Year',config.fyLabel],['FY Start Date',config.fyStartDate],['FY End Date',config.fyEndDate],['Entity Name',config.entityName],['Archive Folder Name',config.entityName + ' Finance Archive'],['Card Terminal',config.cardTerminal || 'None'],['Ledger Version',PRISM_VERSION],['Total Opening Cash',config.openingBalances['Total']||0],['Opening Balance - General',config.openingBalances['General']||0],[' ReconPrompt',''],[' LastBackupRun',''],[' BeaconChecked','']];
  config.bankAccounts.forEach(function(b) { settingsRows.push(['Opening Balance - ' + b.label, b.ob || 0]); });
  settings.getRange(1, 1, settingsRows.length, 2).setValues(settingsRows);
  settings.getRange('A1:B1').setFontWeight('bold').setBackground('#EAEEF3');
  settings.setColumnWidth(1, 260); settings.setColumnWidth(2, 320);
}

// PL-871-008: Phase 5 body — pure write, safe to retry.
function writePermissionsSheet(perm) {
  perm.getRange('A1:B1').setValues([['Permission Setting','Value']]).setFontWeight('bold').setBackground('#EAEEF3');
  perm.getRange('A2:B2').setValues([['Formula Protection','Enabled']]);
  perm.getRange('A3:B3').setValues([['Temporary Unlock Until','']]);
}

// PL-898-036: merge a collected fund block with whatever the sheet already
// holds (an upgrade copy carries the source tab). Collected values win when
// present; existing sheet values fill the gaps. Pure so the harness tests it.
function mergeFundBlock_(fb, pre) {
  var keepLinked = '', preOpen = 0;
  if (pre && pre[1] && String(pre[1][0] || '').trim() === 'Linked bank account:') keepLinked = String(pre[1][1] || '').trim();
  if (pre && pre[2] && String(pre[2][0] || '').trim() === 'Opening balance (FY start):') preOpen = Number(pre[2][1]) || 0;
  return {
    linkedBank: String((fb && fb.linkedBank) || '').trim() || keepLinked,
    openingBalance: (fb && fb.openingBalance) || preOpen || 0
  };
}

function buildLedgerSystem(config) {
  var ss = config.targetSs || SpreadsheetApp.getActiveSpreadsheet();
  var tz = ss.getSpreadsheetTimeZone();
  var bankLabels = config.bankAccounts.map(function(b) { return b.label; });

  // PHASE 1: Delete existing sheets cleanly
  try {
    var temp = ss.insertSheet('___temp___');
    ss.getSheets().forEach(function(s) { if (s.getName() !== '___temp___') { try { ss.deleteSheet(s); } catch (e) {} } });
  } catch (e) { Logger.log('Phase 1 error: ' + e.message); }

  // PHASE 2: Insert fresh tab structure
  var readme, cashbook, rec, funds, dash, ie, ie_al, lists, settings, perm;
  try {
    readme = ss.insertSheet('0. README');
    cashbook = ss.insertSheet('1. Cashbook');
    rec = ss.insertSheet('2. Bank Reconciliation');
    funds = ss.insertSheet('3. Restricted Funds');
    dash = ss.insertSheet('4. Member Dashboard');
    ie = ss.insertSheet('5. Income & Expenditure');
    ie_al = ss.insertSheet('6. Assets & Liabilities');   // PL-890-001: numbered after I&E
    lists = ss.insertSheet('_Lists');
    settings = ss.insertSheet('_Settings');
    perm = ss.insertSheet('_Permissions');
    try { ss.deleteSheet(ss.getSheetByName('___temp___')); } catch (e) {}
  } catch (e) {
    Logger.log('Phase 2 error: ' + e.message);
    throw new Error('Cannot create sheet structure: ' + e.message);
  }

  // PHASE 3: Populate _Lists Tab & Named Ranges
  try {
    // v8.6 _Lists layout (PL-860-003): A=Funds, B=Category (single column — income
    // block sorted A-Z, then expense block sorted A-Z), C=Type (hidden per-row
    // "Income"/"Expense"), D=Banks, E=blank, F-H=bank details, I=Closed Banks.
    // The Type column is the upgrade path for future reportable groupings (e.g. Grants).
    var incomeCats = (config.incomeCategories || ['Subscriptions','Donations','Bar Takings','Hall Hire','Rent Received','Grants-In','Interest','Suspense — Unallocated','Cash Over']).slice().sort();
    var expenseCats = (config.expenseCategories || ['Grants-Out','Insurance','Utilities','Welfare Spending','Admin','Bank Fees','Equipment','Travel','Functions','Cash Short']).slice().sort();
    var fundOptions = ['General'].concat(config.restrictedFunds);

    // Clear any previous layout before writing (re-run safety)
    lists.getRange(2, 1, 99, 9).clearContent();
    try { lists.showColumns(9); } catch (e) {}

    lists.getRange('A1:I1').setValues([['Fund Options','Category','Type','Bank Accounts','','Bank Label','BSB','Account No','Closed Banks']]);
    lists.getRange('A1:D1').setFontWeight('bold').setBackground('#EAEEF3');
    lists.getRange('F1:I1').setFontWeight('bold').setBackground('#EAEEF3');

    // Funds (col A)
    if (fundOptions.length) lists.getRange(2, 1, fundOptions.length, 1).setValues(fundOptions.map(function(f) { return [f]; }));

    // Categories (col B) + Type (col C): income block first, then expense block
    var catRows = incomeCats.map(function(c) { return [c, 'Income']; })
      .concat(expenseCats.map(function(c) { return [c, 'Expense']; }));
    if (catRows.length) lists.getRange(2, 2, catRows.length, 2).setValues(catRows);
    lists.hideColumns(3); // Type helper

    // Banks (col D) + details (F-H)
    if (config.bankAccounts.length) {
      lists.getRange(2, 4, config.bankAccounts.length, 1).setValues(config.bankAccounts.map(function(b) { return [b.label]; }));
      lists.getRange(2, 6, config.bankAccounts.length, 3).setValues(config.bankAccounts.map(function(b) { return [b.label, b.bsb || '', b.account || '']; }));
    }

    // Named ranges — 99 rows so user-added entries are included
    ss.setNamedRange('Fund', lists.getRange(2, 1, 99, 1));
    ss.setNamedRange('Category', lists.getRange(2, 2, 99, 1));
    ss.setNamedRange('Bank', lists.getRange(2, 4, 99, 1));
    // Remove stale named ranges from older builds if present
    ['IncomeCategory','ExpenseCategory'].forEach(function(n) {
      try { ss.removeNamedRange(n); } catch (e) {}
    });
  } catch (e) { Logger.log('Phase 3 error: ' + e.message); }

  // PHASE 4: Populate _Settings Tab (PL-871-008: body extracted to
  // writeSettingsSheet so the migration self-heal can retry it)
  try {
    writeSettingsSheet(settings, config);
  } catch (e) { Logger.log('Phase 4 error: ' + e.message); }

  // PHASE 5: Populate _Permissions Tab (PL-871-008: extracted likewise)
  try {
    writePermissionsSheet(perm);
  } catch (e) { Logger.log('Phase 5 error: ' + e.message); }

  // PHASE 6: Populate 0. README Tab (uses shared helper)
  try {
    var readmeContent = getReadmeContent(config, tz);
    styleReadme(readme, readmeContent);
  } catch (e) { Logger.log('Phase 6 error: ' + e.message); }

  // PHASE 7: Populate 1. Cashbook Tab (14 Columns: A to N)
  try {
    var headers = ['Date','Txn ID','Type','Ref No','Description','Fund','Category','Bank Account','Receipt $','Payment $','Net','Receipt Attached?','Notes','Check'];
    cashbook.getRange(2, 1, 1, headers.length).setValues([headers]);
    cashbook.getRange('A2:N2').setFontWeight('bold').setBackground('#2F3542').setFontColor('#FFFFFF').setFontSize(11);
    cashbook.setFrozenRows(2);
    cashbook.getRange('A3:A1001').setNumberFormat('dd/mm/yyyy');
    cashbook.getRange('B3').setFormula('=ARRAYFORMULA(IF(A3:A1001="","","TX-"&TEXT(ROW(A3:A1001)-2,"0000")))');
    cashbook.getRange('K3').setFormula('=ARRAYFORMULA(IF(A3:A1001="","",IFERROR(N(I3:I1001)-N(J3:J1001),0)))');
    cashbook.getRange('N3').setFormula('=ARRAYFORMULA(IF(A3:A1001="","",IF((I3:I1001="")*(J3:J1001=""),"Missing Amount",IF((I3:I1001<>"")*(J3:J1001<>""),"Both Receipt & Payment Filled","OK"))))');
    var ruleDate = SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(true).build();
    var ruleType = SpreadsheetApp.newDataValidation().requireValueInList(['Receipt','Payment'],true).setAllowInvalid(true).build();
    var ruleFund = SpreadsheetApp.newDataValidation().requireValueInRange(ss.getRangeByName('Fund'),true).setAllowInvalid(true).build();
    var ruleCategory = SpreadsheetApp.newDataValidation().requireValueInRange(ss.getRangeByName('Category'),true).setAllowInvalid(true).build();
    var ruleBank = SpreadsheetApp.newDataValidation().requireValueInRange(ss.getRangeByName('Bank'),true).setAllowInvalid(true).build();
    var ruleAttach = SpreadsheetApp.newDataValidation().requireValueInList(['Yes','No','N/A'],true).setAllowInvalid(true).build();
    cashbook.getRange('A3:A1001').setDataValidation(ruleDate);
    cashbook.getRange('C3:C1001').setDataValidation(ruleType);
    cashbook.getRange('F3:F1001').setDataValidation(ruleFund);
    cashbook.getRange('G3:G1001').setDataValidation(ruleCategory);
    cashbook.getRange('H3:H1001').setDataValidation(ruleBank);
    cashbook.getRange('L3:L1001').setDataValidation(ruleAttach);
    // PL-896-003 (PL-B09): show the Net column (K) — it computes N(I)-N(J)
    // per row and is how a treasurer sees a split deposit resolve into its
    // legs ("a trap for young players" when hidden). Was hidden at build
    // since v8.6; the migration self-heal unhides it on existing books.
    try { cashbook.showColumns(11); } catch (eK) {}
    cashbook.getRange('I3:K1001').setNumberFormat('$#,##0.00;($#,##0.00);"-"');
    cashbook.setColumnWidths(1, headers.length, 110);
    cashbook.setColumnWidth(5, 200);
    cashbook.setColumnWidth(14, 220);
    applyCashbookVisuals_(cashbook);   // PL-898-027: banding CF, gridlines off
  } catch (e) { Logger.log('Phase 7 error: ' + e.message); }

  // PHASE 8: Populate 2. Bank Reconciliation Tab — columnar all-accounts layout
  // (PL-873-007). One column per bank account: one sheet prints every account's
  // recon for the committee PDF, and each account keeps its OWN dates and
  // closing-balance cell (the legacy form shared one B19 across accounts).
  // PL-896-001: From dates seed from the _ReconLog carry-forward (last
  // archived To + 1) when available — never blindly FY start. Fresh books
  // with no log get FY start as before. During a migration the derived
  // carry-forward travels in config.reconStartStates (the new book's log
  // history is written after the build), so the seed survives Phase 1's
  // sheet wipe.
  try {
    // PL-896-001: config.reconStartStates (set by the migration from the
    // old book's _ReconLog) wins; otherwise read this book's own log. A
    // fresh book has neither → FY start as before.
    var reconStartStates = config.reconStartStates || getReconStartStates_(ss);
    buildColumnarReconSheet(rec, bankLabels, {
      fyStartDate: config.fyStartDate,
      reconStates: (config.reconStates || []).concat(config.reconState ? [config.reconState] : []),
      reconStartStates: Object.keys(reconStartStates).length ? reconStartStates : null
    });
  } catch (e) { Logger.log('Phase 8 error: ' + e.message); }

  // PHASE 9: Populate 3. Restricted Funds Tab
  // PL-860-006: fund blocks carry name + linkedBank + openingBalance (fixes hardcoded
  // opening balance of 0 and positional bankLabels[idx] misassignment).
  try {
    funds.getRange('A2').setValue('RESTRICTED FUND TRACKER (CASH BASIS)').setFontSize(14).setFontWeight('bold');
    var fundBlocks = config.fundBlocks || config.restrictedFunds.map(function(f) {
      return { name: f, linkedBank: '', openingBalance: 0 };
    });
    if (fundBlocks.length === 0) {
      funds.getRange('A4').setValue('No restricted funds configured.').setFontStyle('italic').setFontColor('#475569');
    } else {
      var startRowF = 4;
      fundBlocks.forEach(function(fb) {
        var escF = escapeFormulaString(fb.name);
        var recFormula = "=SUMIFS('1. Cashbook'!$I$2:$I$1000,'1. Cashbook'!$F$2:$F$1000,\"" + escF + "\")";
        var payFormula = "=SUMIFS('1. Cashbook'!$J$2:$J$1000,'1. Cashbook'!$F$2:$F$1000,\"" + escF + "\")";
        var openRow = startRowF + 2, recRow = startRowF + 3, payRow = startRowF + 4, balRow = startRowF + 5;
        var balFormula = '=B' + openRow + '+B' + recRow + '-B' + payRow;
        // PL-898-036: the upgrade copy CARRIES this tab. A collector miss must
        // never zero a value that is already on the sheet (the 2026-10-16
        // upgrade lost the Scholarship opening and both linked banks here).
        var pre = [];
        try { pre = funds.getRange(startRowF, 1, 7, 2).getValues(); } catch (ePre) {}
        var kept = mergeFundBlock_(fb, pre);
        funds.getRange(startRowF, 1, 7, 2).setValues([['Fund:', fb.name],['Linked bank account:', kept.linkedBank],['Opening balance (FY start):', kept.openingBalance],['Receipts this FY:',recFormula],['Payments this FY:',payFormula],['Current restricted cash balance:',balFormula],['','']]);
        funds.getRange(startRowF + 1, 2).setDataValidation(ruleBank);
        funds.getRange(startRowF, 1, 1, 2).setFontWeight('bold').setBackground('#2F3542').setFontColor('#FFFFFF');
        funds.getRange('B' + openRow + ':B' + balRow).setNumberFormat('#,##0.00');
        funds.getRange('B' + balRow).setFontWeight('bold');
        startRowF += 8;
      });
    }
    funds.setColumnWidth(1, 320); funds.setColumnWidth(2, 200);
    try { if (typeof applyFundsVisuals_ === 'function') applyFundsVisuals_(funds); } catch (eFV) { if (typeof Logger !== 'undefined') Logger.log('funds visuals: ' + eFV.message); }
  } catch (e) { Logger.log('Phase 9 error: ' + e.message); }

  // PHASE 10: Populate 4. Member Dashboard Tab
  try {
    dash.getRange('A2').setValue(config.entityName + ' Member Dashboard (' + config.fyLabel + ')').setFontSize(14).setFontWeight('bold');
    dash.getRange('A3').setValue('FY: ' + Utilities.formatDate(config.fyStartDate, tz, 'dd MMM yyyy') + ' to ' + Utilities.formatDate(config.fyEndDate, tz, 'dd MMM yyyy')).setFontStyle('italic');
    dash.getRange('A5:B11').setValues([
      ['Cash in bank (all accounts):','=SUM($D$16:$D$65)'],
      // PL-898-028: Restricted derives from the fund balances (opening + movements).
      // The old movements-only sum ignored each fund's opening balance, so
      // Restricted under-showed and Free to spend over-showed on every book with
      // restricted openings. COUNTIF guard falls back to the old movement sum for
      // legacy books with no balance rows on the funds tab.
      ['Restricted (not free to spend):',"=IFERROR(IF(COUNTIF('3. Restricted Funds'!$A$2:$A$201,\"Current restricted cash balance:\")=0,SUMIFS('1. Cashbook'!$I$3:$I$1001,'1. Cashbook'!$F$3:$F$1001,\"<>General\")-SUMIFS('1. Cashbook'!$J$3:$J$1001,'1. Cashbook'!$F$3:$F$1001,\"<>General\"),SUMIF('3. Restricted Funds'!$A$2:$A$201,\"Current restricted cash balance:\",'3. Restricted Funds'!$B$2:$B$201)),0)"],
      ['Free to spend (General):','=B5-B6'],
      ['As at:',"=MAX('1. Cashbook'!$A$3:$A$1001)"],
      ['Receipts this FY:',"=SUM('1. Cashbook'!$I$3:$I$1001)"],
      ['Payments this FY:',"=SUM('1. Cashbook'!$J$3:$J$1001)"],
      ['Net cash flow:','=B9-B10']
    ]);
    dash.getRange('A5:A11').setFontWeight('bold');
    dash.getRange('B5:B7').setNumberFormat('$#,##0.00').setFontWeight('bold');
    dash.getRange('B9:B11').setNumberFormat('$#,##0.00');
    dash.getRange('B8').setNumberFormat('dd/mm/yyyy');   // PL-898-016: Australian date display
    dash.setColumnWidth(1, 300); dash.setColumnWidth(2, 180);
    refreshDashboardBankTable(config.targetSs);
    try { if (typeof applyDashboardVisuals_ === 'function') applyDashboardVisuals_(dash); } catch (eDV) { if (typeof Logger !== 'undefined') Logger.log('dashboard visuals: ' + eDV.message); }
  } catch (e) { Logger.log('Phase 10 error: ' + e.message); }

  // PHASE 10b: Populate 5. Income & Expenditure Tab — delegates to
  // buildIncomeExpenditureTab (PL-862-001) so the tab can be rebuilt in place.
  try {
    var ieIncomeCats = config.incomeCategories || ['Subscriptions','Donations','Bar Takings','Hall Hire','Rent Received','Grants-In','Interest','Suspense — Unallocated','Cash Over'];
    var ieExpenseCats = config.expenseCategories || ['Grants-Out','Insurance','Utilities','Welfare Spending','Admin','Bank Fees','Equipment','Travel','Functions','Cash Short'];
    buildIncomeExpenditureTab(ie, ieIncomeCats, ieExpenseCats, config, tz);
  } catch (e) { Logger.log('Phase 10b error: ' + e.message); }

  // PHASE 10c: Populate 6. Assets & Liabilities Tab (PL-890-001) — delegates
  // to buildAssetsLiabilitiesTab so the tab can be rebuilt in place; carries
  // config.assetsState when the migration collected it from the old book.
  try {
    buildAssetsLiabilitiesTab(ie_al, config);
  } catch (e) { Logger.log('Phase 10c error: ' + e.message); }

  // PHASE 11: Hide internal system sheets
  try { [lists, settings, perm].forEach(function(s) { try { s.hideSheet(); } catch (e) {} }); } catch (e) { Logger.log('Phase 11 error: ' + e.message); }

  // PHASE 12: Protect sheets & formula ranges (includes I&E tab)
  try {
    [readme, rec, funds, dash, ie, ie_al, lists, settings, perm].forEach(function(sheet) {
      try { var p = sheet.protect().setDescription('Structural protection'); p.removeEditors(p.getEditors()); } catch (e) {}
    });
  } catch (e) { Logger.log('Phase 12 error: ' + e.message); }

  // PHASE 13: Activate README tab (only if running locally, not migrating)
  try { if (!config.targetSs) { readme.activate(); } } catch (e) { Logger.log('Phase 13 error: ' + e.message); }

  // PHASE 14: Visual identity — tab colours (PL-898-027). Format only;
  // a failure can never block a build.
  try { ensureTabColours_(ss); } catch (e14) { Logger.log('Phase 14 error: ' + e14.message); }

  // PHASE 14b: Navigation band (PL-898-030). Writes row 1 on every visible
  // tab; a failure can never block a build (try/catch, per-tab inside).
  try { applyNavBand_(ss); } catch (e14b) { Logger.log('Phase 14b error: ' + e14b.message); }
}


// ============================================================
//  COLUMNAR BANK RECONCILIATION (PL-873-007)
//  One column per bank account: one sheet prints every account's
//  recon for the committee PDF, and each account keeps its OWN
//  dates and closing-balance cell (the legacy form shared one B19
//  across accounts). A5 = 'Statement Period →' is the layout
//  sentinel (A5) — archiveReconciliation / rebuild / migration detect
//  the layout from it.
// ============================================================

function reconColLetter(idx) {
  var s = '';
  while (idx > 0) { var m = (idx - 1) % 26; s = String.fromCharCode(65 + m) + s; idx = Math.floor((idx - 1) / 26); }
  return s;
}

// PL-898-037: this bank column's period opening. Truth order: the newest
// archived closing that ENDS before the statement From (bank-verified), then
// the FUND opening when this bank backs a restricted fund (a fund's FY-start
// money IS that bank account's opening), then _Settings, then 0.
// fundCell: the funds-tab cell holding that opening, or null.
function reconOpeningFormula_(L, fundCell) {
  // NOTE the outer '=IFERROR(' in the return provides this tier's wrapper:
  // the archive tier is a bare INDEX(...) argument (a stray inner IFERROR(
  // here shipped #ERROR! to every column on the live book, PL-898-038).
  var archive = "INDEX(FILTER('_ReconLog'!$I$2:$I$1000,TRIM('_ReconLog'!$B$2:$B$1000)=TRIM(" + L + "$5),'_ReconLog'!$D$2:$D$1000=MAX(FILTER('_ReconLog'!$D$2:$D$1000,TRIM('_ReconLog'!$B$2:$B$1000)=TRIM(" + L + "$5),'_ReconLog'!$D$2:$D$1000<" + L + "$6))),1)";
  var settings = "IFERROR(VLOOKUP(\"Opening Balance - \"&TRIM(" + L + "$5),'_Settings'!$A$2:$B$100,2,FALSE),0)";
  var fund = fundCell ? "IFERROR('3. Restricted Funds'!" + fundCell + "," + settings + ")" : settings;
  return "=IFERROR(" + archive + "," + fund + ")";
}

// The funds-tab cell whose block opening belongs to this bank (the row after a
// 'Linked bank account:' row that names the bank), or null when no fund uses it.
function fundOpeningCellFor_(funds, bank) {
  try {
    if (!funds || !bank) return null;
    var last = Math.min(Math.max(funds.getLastRow(), 1), 201);
    var colA = funds.getRange(1, 1, last, 1).getValues();
    var colB = funds.getRange(1, 2, last, 1).getValues();
    for (var i = 0; i < colA.length; i++) {
      if (String(colA[i][0] || '').trim() !== 'Linked bank account:') continue;
      if (String(colB[i][0] || '').trim() !== String(bank).trim()) continue;
      var n = i + 2;   // 1-based row of 'Opening balance (FY start):'
      if (n > last) return null;
      if (String((colA[i + 1] || [])[0] || '').trim() !== 'Opening balance (FY start):') return null;
      return 'B' + n;
    }
  } catch (e) {}
  return null;
}

// ------------------------------------------------------------
// PL-896-001: RECON START-DATE TRUTH. The From date of each bank's
// reconciliation must follow the LAST ARCHIVED reconciliation, not
// whatever the sheet happens to show — the sheet's dates reset every
// time the tab is rebuilt or the book is upgraded (the builder seeds
// FY start), which made every month's rec re-sum from 1 July.
// Truth order: 1) _ReconLog (last archived row per bank: To + 1 day,
// latest wins), 2) carried sheet state, 3) FY start.
// deriveReconStartsFromLogRows_ is pure (log rows: [dateReconciled,
// bank, from, to, …]) — Node-testable; getReconStartStates_ reads
// the sheet and never throws.
// ------------------------------------------------------------
function deriveReconStartsFromLogRows_(rows) {
  var out = {};
  (rows || []).forEach(function(r) {
    var bank = String(r[1] || '').trim();          // col B = Bank Account
    var to = (r[3] instanceof Date && !isNaN(r[3].getTime())) ? r[3] : null;  // col D = To Date
    if (!bank || !to) return;
    var next = normalizeDateOnly(new Date(to.getTime() + 86400000));
    if (!out[bank] || out[bank].getTime() < next.getTime()) out[bank] = next;
  });
  return out;
}

function getReconStartStates_(ss) {
  var out = {};
  try {
    var log = ss.getSheetByName('_ReconLog');
    if (!log || log.getLastRow() < 2) return out;
    out = deriveReconStartsFromLogRows_(log.getRange(2, 1, log.getLastRow() - 1, 4).getValues());
  } catch (e) { Logger.log('getReconStartStates_: ' + e.message); }
  return out;
}

// PL-896-001: create _ReconLog if missing (same header as the archive
// path, hidden), so the upgrade migration can carry reconciliation
// history into a fresh book — previously the log was collected from the
// old book then written only "if the sheet already exists", which it
// never does in a fresh build, silently dropping the history.
function ensureReconLogSheet(ss) {
  var log = ss.getSheetByName('_ReconLog');
  if (!log) {
    log = ss.insertSheet('_ReconLog');
    log.getRange('A1:L1').setValues([['Date Reconciled','Bank Account','From Date','To Date','Opening Balance','Receipts','Payments','Cashbook Closing','Statement Closing','Variance','Status','Archived By']]).setFontWeight('bold').setBackground('#EAEEF3');
    log.setFrozenRows(1);
    log.setColumnWidths(1, 12, 120);
    try { log.hideSheet(); } catch (eH) {}
  }
  return log;
}

// Build the all-accounts recon sheet. config: {fyStartDate, reconStates:[{bank,from,to,closing}],
// reconState:{bank,from,to,closing}} — carried state is applied to its bank's column.
// PL-896-001: if config.reconStartStates is supplied ({bank: Date}), it wins as
// the From seed — the last archived reconciliation's To + 1. Carried sheet state
// still fills From only when no log truth exists (getReconStartStates_ already
// handles the log side; the caller decides which map to pass).
function buildColumnarReconSheet(rec, bankLabels, config) {
  config = config || {};
  var states = (config.reconStates || []).slice();
  if (config.reconState && config.reconState.bank) states.push(config.reconState);
  rec.clear();
  rec.setConditionalFormatRules([]);
  rec.getRange('A2').setValue('BANK ACCOUNT RECONCILIATION — ALL ACCOUNTS').setFontSize(14).setFontWeight('bold');
  rec.getRange('A3').setValue('One column per bank account. Enter each statement\u2019s From/To dates and closing balance from its PDF, then check every account says RECONCILED.')
    .setFontStyle('italic').setFontColor('#475569').setFontSize(10);
  var ruleRecDate = SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(true).build();
  var n = bankLabels.length;
  if (!n) return;

  // Row 5: bank header row (A5 sentinel doubles as the row label)
  rec.getRange('A5').setValue('Statement Period →').setFontWeight('bold').setFontColor('#475569');
  rec.getRange(5, 2, 1, n).setValues([bankLabels]).setFontWeight('bold').setBackground('#2F3542').setFontColor('#FFFFFF').setHorizontalAlignment('right');   // PL-898-036: bank names sit over their number columns
  rec.getRange('A6').setValue('Statement From Date:').setFontWeight('bold');
  rec.getRange('A7').setValue('Statement To Date:').setFontWeight('bold');
  rec.getRange('A8').setValue('Date Reconciled:').setFontWeight('bold');

  for (var c = 0; c < n; c++) {
    var col = c + 2, L = reconColLetter(col);
    var st = null;
    for (var s = 0; s < states.length; s++) { if (states[s].bank === bankLabels[c]) st = states[s]; }
    // PL-896-001: From seed priority — log-derived carry-forward > carried
    // sheet state > FY start. Stops every rebuilt/upgraded tab from
    // re-summing the whole financial year.
    var seedFrom = (config.reconStartStates && config.reconStartStates[bankLabels[c]] instanceof Date)
      ? config.reconStartStates[bankLabels[c]]
      : (st && st.from instanceof Date ? normalizeDateOnly(st.from) : config.fyStartDate);
    rec.getRange(6, col).setValue(seedFrom).setNumberFormat('dd/mm/yyyy').setDataValidation(ruleRecDate);
    rec.getRange(7, col).setValue(st && st.to instanceof Date ? normalizeDateOnly(st.to) : new Date()).setNumberFormat('dd/mm/yyyy').setDataValidation(ruleRecDate);
    rec.getRange(8, col).setNumberFormat('dd/mm/yyyy').setDataValidation(ruleRecDate);  // blank until actually reconciled (PL-871-002)
  }

  // Section: cashbook calculations (rows 10-14)
  rec.getRange('A10').setValue('CASHBOOK CALCULATIONS').setFontWeight('bold').setBackground('#EAEEF3');
  rec.getRange('A11').setValue('Opening Balance:').setFontWeight('bold');
  rec.getRange('A12').setValue('Receipts (in statement period):');
  rec.getRange('A13').setValue('Payments (in statement period):');
  rec.getRange('A14').setValue('Cashbook Closing Balance:').setFontWeight('bold');
  // Section: bank statement (rows 16-17)
  rec.getRange('A16').setValue('BANK STATEMENT').setFontWeight('bold').setBackground('#EAEEF3');
  rec.getRange('A17').setValue('Statement Closing Balance (from PDF):').setFontWeight('bold');
  // Section: result (rows 19-21)
  rec.getRange('A19').setValue('RECONCILIATION RESULT').setFontWeight('bold').setBackground('#EAEEF3');
  rec.getRange('A20').setValue('Variance:').setFontWeight('bold');
  rec.getRange('A21').setValue('Status:').setFontWeight('bold');

  for (var c2 = 0; c2 < n; c2++) {
    var col2 = c2 + 2, L2 = reconColLetter(col2);
    var st2 = null;
    for (var s2 = 0; s2 < states.length; s2++) { if (states[s2].bank === bankLabels[c2]) st2 = states[s2]; }
    rec.getRange(11, col2).setFormula(
      // PL-898-037: the fund tier now sits between the archive and _Settings.
      // PL-898-001 (amended PL-898-009): DERIVED opening balance. The rule
      // is now: this bank's latest archive whose TO DATE is strictly BEFORE
      // the statement From (an archive must END before the new period
      // STARTS). Earlier shapes keyed on From <= statement From — which let
      // a restated period's own stale archive (To 30 Sep against a re-entered
      // From 5 Sep) pose as its own opening (field: Ric, $4,000 late grant,
      // 2302 book). TRIM both name sides — a trailing space silently empties
      // the FILTER into the _Settings fallback.
      reconOpeningFormula_(L2, fundOpeningCellFor_(rec.getParent() ? rec.getParent().getSheetByName('3. Restricted Funds') : null, bankLabels[c2])));
    rec.getRange(12, col2).setFormula('=SUMIFS(\'1. Cashbook\'!$I$3:$I$1001,\'1. Cashbook\'!$H$3:$H$1001,' + L2 + '$5,\'1. Cashbook\'!$A$3:$A$1001,">="&' + L2 + '$6,\'1. Cashbook\'!$A$3:$A$1001,"<="&' + L2 + '$7)');
    rec.getRange(13, col2).setFormula('=SUMIFS(\'1. Cashbook\'!$J$3:$J$1001,\'1. Cashbook\'!$H$3:$H$1001,' + L2 + '$5,\'1. Cashbook\'!$A$3:$A$1001,">="&' + L2 + '$6,\'1. Cashbook\'!$A$3:$A$1001,"<="&' + L2 + '$7)');
    rec.getRange(14, col2).setFormula('=' + L2 + '11+' + L2 + '12-' + L2 + '13');
    rec.getRange(17, col2).setValue(st2 && st2.closing != null && st2.closing !== '' ? st2.closing : '');
    rec.getRange(20, col2).setFormula('=' + L2 + '14-' + L2 + '17');
    // PL-898-008: status refuses to bless an empty column. The old shape
    // (ABS(variance)<0.01) called 0=0 "RECONCILED" on a blank/unworked column
    // — field: Appeals archived a hollow row (closing 0, From stuck 04-09).
    // A column is only RECONCILED when it has a From, a To, AND a statement
    // closing; anything less reads "(not worked)" and the archive's
    // not-reconciled guard catches it before it can pollute the log.
    // PL-81330-001: a closing balance of 0 is a real statement balance (Appeals
    // with the float out), so only blank blocks; 0 must not read "(not worked)".
    rec.getRange(21, col2).setFormula('=IF(OR(' + L2 + '$6="",' + L2 + '$7="",' + L2 + '$17=""),"(not worked)",IF(ABS(' + L2 + '20)<0.01,"RECONCILED","OUT BY "&TEXT(' + L2 + '20,"#,##0.00")))');
  }

  rec.getRange('A23').setValue('Standard practice: reconcile whole months — From = 1st (or the month after your last rec), To = month end, balance AS AT that date from the statement. Archive via Ledger Tools > Archive Reconciliation.')
    .setFontStyle('italic').setFontColor('#475569').setFontSize(10);

  rec.getRange(11, 2, 4, n).setNumberFormat('#,##0.00;(#,##0.00);"-"');
  rec.getRange(17, 2, 1, n).setNumberFormat('#,##0.00;(#,##0.00);"-"');
  rec.getRange(20, 2, 1, n).setNumberFormat('#,##0.00;(#,##0.00);"-"');
  var statusRange = rec.getRange(21, 2, 1, n);
  rec.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextContains('RECONCILED').setBackground('#C8E6C9').setRanges([statusRange]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextContains('OUT BY').setBackground('#FFCDD2').setRanges([statusRange]).build()
  ]);
  rec.setColumnWidth(1, 300);
  for (var w = 0; w < n; w++) rec.setColumnWidth(2 + w, 170);
  try { rec.setFrozenColumns(0); } catch (eF) {}   // PL-898-032: no column freeze on the recon (Ric, 2026-10-15)
  try { rec.setFrozenRows(1); } catch (eFR) {}
  try { if (typeof applyReconVisuals_ === 'function') applyReconVisuals_(rec); } catch (eRV) { if (typeof Logger !== 'undefined') Logger.log('recon visuals: ' + eRV.message); }
  try { writeNavBandOn_(rec.getParent(), rec, 2); } catch (eNb) {}
}

// Rebuild the recon sheet in place (old single-account form → columnar, or refresh
// columns after Add/Remove Bank Account). Carries forward whatever state it can read.
// Returns {ok, banks, error} — UI wrappers below handle messaging.
function rebuildReconSheetCore(ss) {
  var rec = ss.getSheetByName('2. Bank Reconciliation');
  if (!rec) return { ok: false, error: 'No "2. Bank Reconciliation" tab found.' };
  var lists = ss.getSheetByName('_Lists');
  var banks = lists ? lists.getRange(2, 4, 99, 1).getValues().flat().filter(function(v) { return String(v).trim(); }).map(String) : [];
  if (!banks.length) return { ok: false, error: 'No bank accounts found in _Lists.' };
  // PL-898-006: books upgraded from pre-8.9.6 lineages have NO _ReconLog —
  // create it here so the derived opening has a home (field: 0550 book).
  ensureReconLogSheet(ss);
  var states = [];
  var a7 = String(rec.getRange('A8').getValue() || '');
  if (rec.getRange('A5').getValue() === 'Statement Period →') {
    for (var c = 2; ; c++) {
      var nm = rec.getRange(5, c).getValue();
      if (!nm) break;
      states.push({ bank: nm, from: rec.getRange(7, c).getValue() || null, to: rec.getRange(8, c).getValue() || null,
                    closing: Number(rec.getRange(17, c).getValue()) || 0 });
    }
  } else if (a7.indexOf('Statement From') !== -1) {
    states.push({ bank: rec.getRange('B5').getValue() || null, from: rec.getRange('B8').getValue() || null,
                  to: rec.getRange('B9').getValue() || null, closing: Number(rec.getRange('B20').getValue()) || 0 });
  }
  var s = readSettings(ss);
  rec.getDataRange().breakApart();
  // PL-896-001: manual rebuilds also honor the _ReconLog carry-forward.
  buildColumnarReconSheet(rec, banks, { fyStartDate: s.fyStartDate, reconStates: states,
    reconStartStates: getReconStartStates_(ss) });
  SpreadsheetApp.flush();
  Logger.log('rebuildReconSheetCore: ' + banks.length + ' bank columns, ' + states.length + ' carried state(s)');
  return { ok: true, banks: banks.length };
}

function rebuildReconSheet() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    var r = rebuildReconSheetCore(ss);
    if (!r.ok) { ui.alert('Rebuild Bank Reconciliation', r.error, ui.ButtonSet.OK); return; }
    ss.toast('Bank Reconciliation rebuilt: ' + r.banks + ' account column(s).', '✅ Rebuild Complete', 6);
  } catch (e) {
    Logger.log('rebuildReconSheet error: ' + e.message);
    ui.alert('Rebuild Bank Reconciliation Failed', e.message, ui.ButtonSet.OK);
  }
}

// PL-898-006: books upgraded from pre-8.9.6 lineages start with an EMPTY
// recon log, so the derived opening falls back to the setup seed and every
// statement reads "out" by the carry-forward. This walks the bank columns
// and asks for each bank's PREVIOUS statement (from/to/closing from the
// bank PDF), seeding one RECONCILED row per bank — the log entry the club's
// paper records already prove. Field-proven flow (0550 book, tmpSeed).
function seedReconLog() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tz = ss.getSpreadsheetTimeZone();
  var rec = ss.getSheetByName('2. Bank Reconciliation');
  if (!rec || rec.getRange('A5').getValue() !== 'Statement Period →') {
    ui.alert('Seed Recon Log', 'Run this in a set-up ledger with the columnar Bank Reconciliation sheet.', ui.ButtonSet.OK);
    return;
  }
  var log = ensureReconLogSheet(ss);
  var have = {};
  var lr = log.getLastRow();
  if (lr > 1) log.getRange(2, 2, lr - 1, 1).getValues().forEach(function (r0) { have[String(r0[0]).trim()] = true; });
  var added = 0;
  for (var c = 2; ; c++) {
    var nm = String(rec.getRange(5, c).getValue() || '').trim();
    if (!nm) break;
    if (have[nm]) continue;                       // already seeded/archived
    var from = rec.getRange(6, c).getValue();
    if (!(from instanceof Date)) continue;        // no period set — skip silently
    var p1 = ui.prompt('Seed recon log — ' + nm, 'PREVIOUS period FROM date (1st of that month):', ui.ButtonSet.OK_CANCEL);
    if (p1.getSelectedButton() !== ui.Button.OK) continue;   // Cancel = skip this bank
    var p2 = ui.prompt('Seed recon log — ' + nm, 'PREVIOUS period TO date (last day of that month):', ui.ButtonSet.OK_CANCEL);
    if (p2.getSelectedButton() !== ui.Button.OK) continue;
    var p3 = ui.prompt('Seed recon log — ' + nm, 'Balance AS AT that date (from the statement or internet banking):', ui.ButtonSet.OK_CANCEL);
    if (p3.getSelectedButton() !== ui.Button.OK) continue;
    var fD = new Date(p1.getResponseText().trim());
    var tD = new Date(p2.getResponseText().trim());
    var cl = parseFloat(String(p3.getResponseText()).replace(/[^0-9.\-]/g, ''));
    if (isNaN(fD.getTime()) || isNaN(tD.getTime()) || isNaN(cl)) { ui.alert('Invalid input — skipped ' + nm + '.'); continue; }
    log.appendRow([tD, nm, fD, tD, '', '', '', '', cl, 0, 'RECONCILED (seed)', 'seed']);
    added++;
  }
  ss.toast(added + ' log row(s) seeded. Openings update immediately — then reconcile and Archive Reconciliation.', '🌱 Recon Log Seeded', 8);
}

// Silent column sync for columnar books: after Add/Remove Bank Account the recon
// sheet's columns no longer match _Lists. Rebuilds (state carried) only when the
// bank lists differ; old-layout books are left for the rebuild offer / upgrade.
function syncReconColumnsIfColumnar(ss) {
  try {
    var rec = ss.getSheetByName('2. Bank Reconciliation');
    if (!rec || rec.getRange('A5').getValue() !== 'Statement Period →') return;
    var lists = ss.getSheetByName('_Lists');
    var banks = lists ? lists.getRange(2, 4, 99, 1).getValues().flat().filter(function(v) { return String(v).trim(); }).map(String) : [];
    var cols = [];
    for (var c = 2; ; c++) { var nm = rec.getRange(5, c).getValue(); if (!nm) break; cols.push(String(nm)); }
    if (banks.join('|') === cols.join('|')) return;
    rebuildReconSheetCore(ss);
  } catch (e) { Logger.log('syncReconColumnsIfColumnar: ' + e.message); }
}


// PL-862-001: I&E tab builder, extracted from Phase 10b so the tab can be rebuilt
// in place (after re-typing categories post-migration, or after adding categories).
function buildIncomeExpenditureTab(ie, incomeCats, expenseCats, config, tz) {
  // PL-898-027: PRINT/PHONE TITLE BLOCK — light report header (no dark
  // band), entity / statement / live period line. The old "Columns update
  // themselves" note is retired: the headers now say This month / Last
  // month / Year to date and need no explaining.
  ie.getRange('A2:D2').mergeAcross().setValue(config.entityName || 'Club').setFontSize(16).setFontWeight('bold').setFontColor('#1D2A45');
  ie.getRange('A3:D3').mergeAcross().setValue('Income & Expenditure Statement').setFontSize(12).setFontColor('#334155');
  ie.getRange('A4:D4').mergeAcross().setFormula('="Month of "&TEXT(TODAY(),"mmmm yyyy")&"   ·   Year to date to "&TEXT(TODAY(),"d mmmm yyyy")&"   ·   FY ' + escapeFormulaString(config.fyLabel || '') + '"').setFontSize(11).setFontColor('#475569');

  // Summary strip (PL-898-027) — mirrors 4. Member Dashboard's three figures.
  ie.setRowHeight(5, 10);
  var dashRef = "'4. Member Dashboard'!";
  // PL-898-029: money-column headers right-aligned so each figure sits under
  // its heading (Ric, live book).
  ie.getRange('A6:C6').setValues([['CASH AT BANK', 'FREE TO SPEND', 'RESTRICTED']]).setFontSize(9).setFontColor('#475569').setBackground('#F7F8FB').setHorizontalAlignment('right');
  ie.getRange('D7').setBackground('#F7F8FB');
  ie.getRange('A7').setFormula('=IFERROR(' + dashRef + 'B5,0)');
  ie.getRange('B7').setFormula('=IFERROR(' + dashRef + 'B7,0)');
  ie.getRange('C7').setFormula('=IFERROR(' + dashRef + 'B6,0)');
  ie.getRange('A7:C7').setNumberFormat('$#,##0.00').setFontSize(12).setFontWeight('bold').setFontColor('#1D2A45').setBackground('#F7F8FB');
  ie.getRange('D7').setBackground('#F7F8FB');
  ie.setRowHeight(8, 10);

  // Row 8: Column headers — light and ruled; prints as a report page.
  var headerRow = 9;
  ie.getRange(headerRow, 1, 1, 4).setValues([['Category', 'This month', 'Last month', 'Year to date']])
    .setFontWeight('bold').setFontColor('#1D2A45');
  ie.getRange(headerRow, 2, 1, 3).setHorizontalAlignment('right');
  ie.getRange(headerRow, 1, 1, 4).setBorder(null, null, true, null, null, null, '#1D2A45', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  ie.setFrozenRows(headerRow);

  var row = headerRow + 1;
  var firstDataRow = row;

  // INCOME section header
  ie.getRange(row, 1, 1, 4).setValues([['INCOME','','','']]).setFontWeight('bold').setBackground('#E8F5E9').setFontColor('#2E7D32');
  row++;
  var incomeFirstRow = row;

  incomeCats.forEach(function(cat) {
    var escCat = escapeFormulaString(cat);
    ie.getRange(row, 1).setValue(cat);
    // PL-B22: the Suspense line is the alarm a member reads — always bold.
    if (/^suspense/i.test(String(cat))) ie.getRange(row, 1, 1, 4).setFontWeight('bold');
    // Col B: Current Month (month-to-date based on TODAY)
    ie.getRange(row, 2).setFormula("=SUMIFS('1. Cashbook'!$I$2:$I$1000,'1. Cashbook'!$G$2:$G$1000,\"" + escCat + "\",'1. Cashbook'!$A$2:$A$1000,\">=\"&DATE(YEAR(TODAY()),MONTH(TODAY()),1),'1. Cashbook'!$A$2:$A$1000,\"<=\"&TODAY())");
    // Col C: Last Month (whole of previous calendar month) — PL-898-016
    ie.getRange(row, 3).setFormula("=SUMIFS('1. Cashbook'!$I$2:$I$1000,'1. Cashbook'!$G$2:$G$1000,\"" + escCat + "\",'1. Cashbook'!$A$2:$A$1000,\">=\"&EOMONTH(TODAY(),-2)+1,'1. Cashbook'!$A$2:$A$1000,\"<=\"&EOMONTH(TODAY(),-1))");
    // Col D: Year to Date (FY start to today) — PL-898-016: now bounded at
    // TODAY, so it matches what a member expects "to date" to mean and can
    // never disagree with a range column through future-dated rows.
    ie.getRange(row, 4).setFormula("=SUMIFS('1. Cashbook'!$I$2:$I$1000,'1. Cashbook'!$G$2:$G$1000,\"" + escCat + "\",'1. Cashbook'!$A$2:$A$1000,\">=\"&DATE(YEAR(TODAY())-IF(MONTH(TODAY())<7,1,0),7,1),'1. Cashbook'!$A$2:$A$1000,\"<=\"&TODAY())");
    ie.getRange(row, 2, 1, 3).setNumberFormat('$#,##0.00;($#,##0.00);"-"');
    row++;
  });
  var incomeLastRow = row - 1;
  var totalIncomeRow = row;
  ie.getRange(row, 1).setValue('Total Income').setFontWeight('bold');
  ie.getRange(row, 2).setFormula('=SUM(B' + incomeFirstRow + ':B' + incomeLastRow + ')');
  ie.getRange(row, 3).setFormula('=SUM(C' + incomeFirstRow + ':C' + incomeLastRow + ')');
  ie.getRange(row, 4).setFormula('=SUM(D' + incomeFirstRow + ':D' + incomeLastRow + ')');
  ie.getRange(row, 2, 1, 3).setFontWeight('bold').setNumberFormat('$#,##0.00;($#,##0.00);"-"');
  ie.getRange(row, 1, 1, 4).setBackground('#E8F5E9');
  ie.getRange(row, 1, 1, 4).setBorder(true, null, null, null, null, null, '#94A3B8', SpreadsheetApp.BorderStyle.SOLID);
  row += 2;

  // EXPENDITURE section header
  ie.getRange(row, 1, 1, 4).setValues([['EXPENDITURE','','','']]).setFontWeight('bold').setBackground('#FFEBEE').setFontColor('#B45309');
  row++;
  var expenseFirstRow = row;

  expenseCats.forEach(function(cat) {
    var escCat = escapeFormulaString(cat);
    ie.getRange(row, 1).setValue(cat);
    // Col B: Current Month
    ie.getRange(row, 2).setFormula("=SUMIFS('1. Cashbook'!$J$2:$J$1000,'1. Cashbook'!$G$2:$G$1000,\"" + escCat + "\",'1. Cashbook'!$A$2:$A$1000,\">=\"&DATE(YEAR(TODAY()),MONTH(TODAY()),1),'1. Cashbook'!$A$2:$A$1000,\"<=\"&TODAY())");
    // Col C: Last Month — PL-898-016
    ie.getRange(row, 3).setFormula("=SUMIFS('1. Cashbook'!$J$2:$J$1000,'1. Cashbook'!$G$2:$G$1000,\"" + escCat + "\",'1. Cashbook'!$A$2:$A$1000,\">=\"&EOMONTH(TODAY(),-2)+1,'1. Cashbook'!$A$2:$A$1000,\"<=\"&EOMONTH(TODAY(),-1))");
    // Col D: Year to Date (bounded at today) — PL-898-016
    ie.getRange(row, 4).setFormula("=SUMIFS('1. Cashbook'!$J$2:$J$1000,'1. Cashbook'!$G$2:$G$1000,\"" + escCat + "\",'1. Cashbook'!$A$2:$A$1000,\">=\"&DATE(YEAR(TODAY())-IF(MONTH(TODAY())<7,1,0),7,1),'1. Cashbook'!$A$2:$A$1000,\"<=\"&TODAY())");
    ie.getRange(row, 2, 1, 3).setNumberFormat('$#,##0.00;($#,##0.00);"-"');
    row++;
  });
  var expenseLastRow = row - 1;
  var totalExpRow = row;
  ie.getRange(row, 1).setValue('Total Expenditure').setFontWeight('bold');
  ie.getRange(row, 2).setFormula('=SUM(B' + expenseFirstRow + ':B' + expenseLastRow + ')');
  ie.getRange(row, 3).setFormula('=SUM(C' + expenseFirstRow + ':C' + expenseLastRow + ')');
  ie.getRange(row, 4).setFormula('=SUM(D' + expenseFirstRow + ':D' + expenseLastRow + ')');
  ie.getRange(row, 2, 1, 3).setFontWeight('bold').setNumberFormat('$#,##0.00;($#,##0.00);"-"');
  ie.getRange(row, 1, 1, 4).setBackground('#FFEBEE');
  ie.getRange(row, 1, 1, 4).setBorder(true, null, null, null, null, null, '#94A3B8', SpreadsheetApp.BorderStyle.SOLID);
  row += 2;

  // SURPLUS / DEFICIT
  ie.getRange(row, 1).setValue('NET SURPLUS / (DEFICIT)').setFontWeight('bold').setFontSize(12);
  ie.getRange(row, 2).setFormula('=B' + totalIncomeRow + '-B' + totalExpRow);
  ie.getRange(row, 3).setFormula('=C' + totalIncomeRow + '-C' + totalExpRow);
  ie.getRange(row, 4).setFormula('=D' + totalIncomeRow + '-D' + totalExpRow);
  ie.getRange(row, 2, 1, 3).setFontWeight('bold').setFontSize(12).setNumberFormat('$#,##0.00;($#,##0.00);"-"');

  // PL-873-006: CASH VARIANCE block — members' information source is the I&E and
  // bank rec, not the cash book; if cash is short or over it needs visibility HERE
  // for transparency and action. Three lines: Cash Short (expense), Cash Over
  // (income) and bolded NET CASH VARIANCE (Over − Short; negative = net short).
  // Categories may be absent (migrated books) — SUMIFS just returns 0.
  ie.getRange(row, 1, 1, 4).setBorder(true, null, null, null, null, null, '#1D2A45', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  var surplusRow = row;
  row += 2;
  ie.getRange(row, 1).setValue('CASH VARIANCE (spotlight — already included in the figures above)').setFontWeight('bold').setBackground('#FFF8E1').setFontColor('#B45309');
  row++;
  var varianceRows = [
    { label: 'Cash Short (banked less than recorded sales)', amtCol: 'J', cat: 'Cash Short' },
    { label: 'Cash Over (banked more than recorded sales)', amtCol: 'I', cat: 'Cash Over' }
  ];
  varianceRows.forEach(function(v) {
    var escVar = escapeFormulaString(v.cat);
    var vc = '$' + v.amtCol + '$2:$' + v.amtCol + '$1000';
    ie.getRange(row, 1).setValue(v.label);
    ie.getRange(row, 2).setFormula("=SUMIFS('1. Cashbook'!" + vc + ",'1. Cashbook'!$G$2:$G$1000,\"" + escVar + "\",'1. Cashbook'!$A$2:$A$1000,\">=\"&DATE(YEAR(TODAY()),MONTH(TODAY()),1),'1. Cashbook'!$A$2:$A$1000,\"<=\"&TODAY())");
    ie.getRange(row, 3).setFormula("=SUMIFS('1. Cashbook'!" + vc + ",'1. Cashbook'!$G$2:$G$1000,\"" + escVar + "\",'1. Cashbook'!$A$2:$A$1000,\">=\"&EOMONTH(TODAY(),-2)+1,'1. Cashbook'!$A$2:$A$1000,\"<=\"&EOMONTH(TODAY(),-1))");
    ie.getRange(row, 4).setFormula("=SUMIFS('1. Cashbook'!" + vc + ",'1. Cashbook'!$G$2:$G$1000,\"" + escVar + "\",'1. Cashbook'!$A$2:$A$1000,\">=\"&DATE(YEAR(TODAY())-IF(MONTH(TODAY())<7,1,0),7,1),'1. Cashbook'!$A$2:$A$1000,\"<=\"&TODAY())");
    ie.getRange(row, 2, 1, 3).setNumberFormat('$#,##0.00;($#,##0.00);"-"');
    row++;
  });
  var shortRow = row - 2, overRow = row - 1;
  ie.getRange(row, 1).setValue('NET CASH VARIANCE (over/(short))').setFontWeight('bold');
  ie.getRange(row, 2).setFormula('=B' + overRow + '-B' + shortRow);
  ie.getRange(row, 3).setFormula('=C' + overRow + '-C' + shortRow);
  ie.getRange(row, 4).setFormula('=D' + overRow + '-D' + shortRow);
  ie.getRange(row, 2, 1, 3).setFontWeight('bold').setNumberFormat('$#,##0.00;($#,##0.00);"-"');
  ie.getRange(row, 1, 1, 4).setBackground('#FFF8E1');
  ie.getRange(row, 1, 1, 4).setBorder(true, null, null, null, null, null, '#E7D9B8', SpreadsheetApp.BorderStyle.SOLID);
  var netVarRow = row;

  // Conditional formatting: green positive / red negative on surplus AND net variance
  var cfRanges = [ie.getRange(surplusRow, 2, 1, 3), ie.getRange(netVarRow, 2, 1, 3)];
  ie.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0).setBackground('#C8E6C9').setRanges(cfRanges).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(0).setBackground('#FFCDD2').setRanges(cfRanges).build()
  ]);


  // PL-898-027: committee notes (preserved across rebuilds via cfg.ieNotes)
  // and the print footer. The notes cell is the one place a treasurer types
  // prose on this tab; the rebuild/heal/migration paths carry its value.
  var notesLabelRow = netVarRow + 2;
  ie.getRange(notesLabelRow, 1).setValue(IE_NOTES_LABEL).setFontWeight('bold').setFontSize(10).setFontColor('#475569');
  var notesRow = notesLabelRow + 1;
  ie.getRange(notesRow, 1, 1, 4).mergeAcross().setValue(config.ieNotes || '').setFontSize(10).setFontColor('#334155').setWrap(true);
  ie.setRowHeight(notesRow, 44);
  ie.getRange(notesRow, 1, 1, 4).setBorder(true, true, true, true, null, null, '#CBD5E1', SpreadsheetApp.BorderStyle.DASHED);
  var footRow = notesRow + 2;
  ie.getRange(footRow, 1, 1, 4).mergeAcross().setFormula('="Printed from Prism Books · "&TEXT(TODAY(),"d mmmm yyyy")').setFontSize(9).setFontColor('#475569');

  // Column widths + frozen category column (phone reading) + clean canvas.
  ie.setColumnWidth(1, 280);
  ie.setColumnWidth(2, 140);
  ie.setColumnWidth(3, 140);
  ie.setColumnWidth(4, 140);
  try { ie.setFrozenColumns(1); } catch (eFC) {}
  try { ie.setHiddenGridlines(true); } catch (eHG) {}
  try { writeNavBandOn_(ie.getParent(), ie, 5); } catch (eNb) {}
}

// PL-862-001: rebuild 5. Income & Expenditure in the ACTIVE file from the current
// _Lists Type column. Required after re-typing migration-classified categories
// (I&E rows are build-time literals — re-typing _Lists alone does NOT move them).
function rebuildIncomeExpenditure() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var lists = ss.getSheetByName('_Lists');
  var ie = ss.getSheetByName('5. Income & Expenditure');
  if (!lists || !ie) { ui.alert('Rebuild I&E', 'Requires both _Lists and 5. Income & Expenditure tabs.', ui.ButtonSet.OK); return; }
  try {
    // PL-873-006: the CASH VARIANCE block sums the 'Cash Short'/'Cash Over'
    // categories — books whose migrated category list lacks them would show a
    // silent $0.00. Ensure both exist (addCategoryToLists no-ops on duplicates).
    addCategoryToLists(ss, 'Cash Short', 'Expense');
    addCategoryToLists(ss, 'Cash Over', 'Income');
    var pairs = collectCategoriesFromLists(lists.getDataRange().getValues(), 'single-v86');
    var income = [], expense = [];
    pairs.forEach(function(p) { (p.type === 'Income' ? income : expense).push(p.name); });
    income.sort(); expense.sort();
    var s = readSettings(ss);
    var cfg = { entityName: s.entityName, fyLabel: s.fyLabel, fyStartDate: s.fyStartDate, fyEndDate: s.fyEndDate };
    cfg.ieNotes = readIeNotes_(ie);          // PL-898-027: carry typed notes
    ie.getDataRange().breakApart();          // merged title rows block re-merge
    ie.clear();                              // contents + formats; protection survives
    ie.setConditionalFormatRules([]);        // stale rules survive clear() — reset
    buildIncomeExpenditureTab(ie, income, expense, cfg, ss.getSpreadsheetTimeZone());
    SpreadsheetApp.flush();
    ss.toast('I&E rebuilt: ' + income.length + ' income, ' + expense.length + ' expense categories.', '✅ Rebuild Complete', 6);
    Logger.log('rebuildIncomeExpenditure: income=' + income.length + ', expense=' + expense.length);
    // PL-873-007: offer the columnar recon rebuild in the same sitting — no new
    // menu item or wrapper forwarder needed, so existing books can adopt it.
    var recSh = ss.getSheetByName('2. Bank Reconciliation');
    if (recSh && recSh.getRange('A5').getValue() !== 'Statement Period →') {
      var wantRec = ui.alert('Rebuild Bank Reconciliation Too?',
        'This ledger still uses the old single-account reconciliation form (one bank at a time, one shared closing balance).\n\n' +
        'Rebuild it as the all-accounts layout? One column per bank account on one sheet — one printout for the committee, and each account keeps its own dates and closing balance.\n\n' +
        '(Bank accounts, opening balances and the archive log are untouched.)',
        ui.ButtonSet.YES_NO);
      if (wantRec === ui.Button.YES) rebuildReconSheet();
    }
  } catch (e) {
    Logger.log('rebuildIncomeExpenditure error: ' + e.message);
    ui.alert('Rebuild I&E Failed', e.message, ui.ButtonSet.OK);
  }
}


// ============================================================
//  SPLIT TRANSACTION WIZARD
// ============================================================

var SPLIT_WIZARD_HTML = `
<style>
  body{font-family:Arial,sans-serif;padding:15px;color:#2c3e50;font-size:13px}
  .form-group{margin-bottom:12px}
  label{font-weight:bold;display:block;margin-bottom:4px}
  input,select{width:100%;padding:6px;box-sizing:border-box;border:1px solid #ccc;border-radius:4px}
  table{width:100%;border-collapse:collapse;margin-top:10px}
  th,td{padding:4px;border:1px solid #ddd;text-align:left;font-size:12px}
  .status-box{padding:10px;border-radius:4px;margin:12px 0;font-weight:bold;text-align:center}
  .valid{background:#d4edda;color:#155724}.invalid{background:#f8d7da;color:#721c24}
  .btn{padding:8px 16px;border:none;border-radius:4px;cursor:pointer;font-weight:bold}
  .btn-add{background:#27ae60;color:#fff}.btn-submit{background:#2980b9;color:#fff;width:100%;margin-top:10px}
  .btn-submit:disabled{background:#95a5a6;cursor:not-allowed}
</style>
<h3>New Transaction</h3>
<div class="form-group"><label>Date</label><input type="date" id="txnDate"></div>
<div class="form-group"><label>Money in or out, and how much reached the bank ($)</label>
  <div style="display:flex;gap:10px"><select id="txnType" onchange="refreshCats();validateSplit()"><option>Receipt</option><option>Payment</option></select>
  <input type="number" id="totalAmt" placeholder="0.00" step="0.01" oninput="validateSplit()"></div></div>
<div class="form-group"><label>Merchant fee ($) — money in only. The lines must add up to the bank amount plus this fee</label>
  <input type="number" id="feeAmt" placeholder="0.00" step="0.01" oninput="validateSplit()"></div>
<div class="form-group"><label>Bank Account &amp; Reference</label>
  <div style="display:flex;gap:10px"><select id="bankAcc"></select><input type="text" id="refNo" placeholder="e.g. SQ-20260725"></div></div>
<h4>What it was for</h4>
<table><thead><tr><th>Category</th><th>Fund</th><th>Description</th><th>Amount ($)</th></tr></thead><tbody id="splitBody"></tbody></table>
<button class="btn btn-add" style="margin-top:5px" onclick="addRow()">+ Add Split Line</button>
<div id="statusBox" class="status-box invalid">Target: $0.00</div>
<div id="postMsg" class="status-box invalid" style="display:none"></div>
<button id="submitBtn" class="btn btn-submit" disabled onclick="submitSplit()">Post Transaction</button>
<script>
var CATS = __CATS__, FUNDS = __FUNDS__, BANKS = __BANKS__;
document.getElementById('txnDate').value = new Date().toISOString().split('T')[0];
BANKS.forEach(function(b){ var o = document.createElement('option'); o.text = b; document.getElementById('bankAcc').add(o); });
function opts(list){ var h = ''; list.forEach(function(c){ h += '<option>' + c + '</option>'; }); return h; }
// Only accounts of the right kind: income for money in, expense for money out.
function catNames(){
  var isR = document.getElementById('txnType').value === 'Receipt';
  return CATS.filter(function(c){
    var t = String(c.t || '').toLowerCase();
    return !t || (isR ? t === 'income' : t === 'expense');
  }).map(function(c){ return c.n; });
}
function refreshCats(){
  var names = catNames();
  document.querySelectorAll('.cat-input').forEach(function(sel){
    var keep = sel.value; sel.innerHTML = opts(names);
    if (names.indexOf(keep) !== -1) sel.value = keep;
  });
}
function addRow(){
  var tr = document.createElement('tr');
  tr.innerHTML = '<td><select class="cat-input">' + opts(catNames()) + '</select></td>' +
    '<td><select class="fund-input">' + opts(FUNDS) + '</select></td>' +
    '<td><input type="text" class="desc-input"></td>' +
    '<td><input type="number" class="amt-input" step="0.01" oninput="validateSplit()" placeholder="0.00"></td>';
  document.getElementById('splitBody').appendChild(tr);
}
function validateSplit(){
  var isR = document.getElementById('txnType').value === 'Receipt';
  var total = parseFloat(document.getElementById('totalAmt').value) || 0;
  var fee = isR ? (parseFloat(document.getElementById('feeAmt').value) || 0) : 0;
  var sum = 0;
  document.querySelectorAll('.amt-input').forEach(function(inp){ sum += parseFloat(inp.value) || 0; });
  var target = Math.round((total + fee) * 100) / 100;
  var diff = Math.round((target - sum) * 100) / 100;
  var box = document.getElementById('statusBox'), btn = document.getElementById('submitBtn');
  if (total > 0 && diff === 0 && document.querySelectorAll('#splitBody tr').length) {
    box.className = 'status-box valid';
    box.innerHTML = 'The lines match the bank amount. Ready to post.';
    btn.disabled = false;
  } else {
    box.className = 'status-box invalid';
    if (!(total > 0)) box.innerHTML = 'Enter the amount that went through the bank.';
    else if (diff > 0) box.innerHTML = 'Still to allocate: $' + diff.toFixed(2) + ' of $' + target.toFixed(2) + '.';
    else box.innerHTML = 'The lines are $' + Math.abs(diff).toFixed(2) + ' too much. Take that much back out.';
    btn.disabled = true;
  }
}
function submitSplit(){
  var rows = [];
  document.querySelectorAll('#splitBody tr').forEach(function(tr){
    rows.push({ cat: tr.querySelector('.cat-input').value, fund: tr.querySelector('.fund-input').value,
      desc: tr.querySelector('.desc-input').value, amt: parseFloat(tr.querySelector('.amt-input').value) || 0 });
  });
  var payload = { date: document.getElementById('txnDate').value, type: document.getElementById('txnType').value,
    bank: document.getElementById('bankAcc').value, ref: document.getElementById('refNo').value,
    fee: document.getElementById('feeAmt').value, total: document.getElementById('totalAmt').value, items: rows };
  document.getElementById('submitBtn').disabled = true;
  var box = document.getElementById('statusBox'), msg = document.getElementById('postMsg');
  google.script.run.withSuccessHandler(function(r){
    if (r && r.ok === false) {
      msg.style.display = 'block';
      msg.innerHTML = r.message || 'Nothing was posted.';
      document.getElementById('submitBtn').disabled = false;
      return;
    }
    google.script.host.close();
  }).withFailureHandler(function(e){
    msg.style.display = 'block';
    msg.innerHTML = 'Nothing was posted: ' + e.message;
    document.getElementById('submitBtn').disabled = false;
  }).processSplitTxn(payload);
}
addRow();
</script>`;

// _Lists columns: 1 fund, 2 category, 3 type (income/expense), 4 bank.
function catsWithType_(lists) {
  if (!lists) return [];
  var names = lists.getRange(2, 2, 99, 1).getValues().flat().map(String);
  var types = lists.getRange(2, 3, 99, 1).getValues().flat().map(String);
  var out = [];
  for (var i = 0; i < names.length; i++) {
    var n = String(names[i] || '').trim();
    if (n) out.push({ n: n, t: String(types[i] || '').trim() });
  }
  return out;
}

// PL-B29: the panel's name stays alive as an alias. A book whose menu was built
// by 8.13.19-8.13.21 is still holding that item until it is reopened, and clicking
// it must open the one screen instead of throwing "not a function".
function showNewTransactionDialog() { return showSplitTxnWizard(); }

function showSplitTxnWizard() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var lists = ss.getSheetByName('_Lists');
  function col(c) { return lists ? lists.getRange(2, c, 99, 1).getValues().flat().filter(function(v) { return String(v).trim(); }).map(String) : []; }
  var html = HtmlService.createHtmlOutput(SPLIT_WIZARD_HTML
    .replace('__CATS__', JSON.stringify(catsWithType_(lists)))
    .replace('__FUNDS__', JSON.stringify(col(1)))
    .replace('__BANKS__', JSON.stringify(col(4))))
    .setWidth(620).setHeight(680).setTitle('New Transaction');
  SpreadsheetApp.getUi().showModalDialog(html, 'New Transaction');
}

// Writes split rows; skips formula columns B/K/N (PL-870-004 — the old version wrote
// through them and stored string dates that SUMIFS could not match).
function processSplitTxn(data) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var cashbook = ss.getSheetByName('1. Cashbook');
  if (!cashbook) return { ok: false, message: 'The 1. Cashbook sheet is missing.' };
  // The dialog's gate can be bypassed, so the numbers are checked again here:
  // nothing is written unless the lines really do add up to the bank amount.
  var lists = ss.getSheetByName('_Lists');
  function listCol(c) { return lists ? lists.getRange(2, c, 99, 1).getValues().flat().filter(function(v) { return String(v).trim(); }).map(String) : []; }
  var cats = catsWithType_(lists);
  var incomeCats = [], expenseCats = [];
  cats.forEach(function(c) {
    var t = String(c.t).toLowerCase();
    if (t === 'income') incomeCats.push(c.n);
    else if (t === 'expense') expenseCats.push(c.n);
    else { incomeCats.push(c.n); expenseCats.push(c.n); }
  });
  var check = validateSplitTxn_(data, { incomeCats: incomeCats, expenseCats: expenseCats, funds: listCol(1), banks: listCol(4) });
  if (!check.ok) return { ok: false, message: check.errors.join(' ') };
  var isR = data.type === 'Receipt';
  var out = (data.items || []).map(function(item) {
    return { type: data.type, ref: data.ref || '', desc: item.desc || '', fund: item.fund || 'General',
             cat: item.cat, bank: data.bank, receipt: isR ? item.amt : '', payment: isR ? '' : item.amt };
  });
  var fee = parseFloat(data.fee) || 0;
  if (isR && fee > 0) out.push({ type: 'Payment', ref: data.ref || '', desc: 'Merchant fees', fund: 'General',
    cat: data.feeCategory || 'Bank & Merchant Fees', bank: data.bank, receipt: '', payment: fee });
  if (!out.length) return;
  var dp = String(data.date).split('-');
  var dObj = dp.length === 3 ? new Date(+dp[0], +dp[1] - 1, +dp[2]) : new Date(data.date);
  // PL-872-006: format I/J as currency for the posted rows — the column format
  // is $#,##0.00 (no decimals shown on whole dollars), which made imported
  // amounts look unformatted next to the split-wizard's 2-dp style.
  var startRow = lastCashbookDataRow(cashbook) + 1, n = out.length;
  cashbook.getRange(startRow, 1, n, 1).setValues(out.map(function() { return [dObj]; }));
  cashbook.getRange(startRow, 3, n, 8).setValues(out.map(function(r) { return [r.type, r.ref, r.desc, r.fund, r.cat, r.bank, r.receipt, r.payment]; }));
  cashbook.getRange(startRow, 12, n, 2).setValues(out.map(function() { return ['No', '']; }));
  cashbook.getRange(startRow, 9, n, 2).setNumberFormat('$#,##0.00;($#,##0.00);"-"');
  // PL-896-002: re-lay into month blocks (newest first) so back-dated entries
  // land in their month instead of the bottom of the sheet.
  try { sortCashbookChronologically(ss); } catch (eSort) { Logger.log('split sort: ' + eSort.message); }
  ss.toast(out.length + ' row(s) posted to the cashbook.', 'Saved', 5);
  return { ok: true, message: 'Posted ' + out.length + ' row(s).' };
}

// ============================================================
//  SQUARE SETTLEMENT IMPORT (PL-870-003)
// ============================================================

var SQUARE_IMPORT_HTML = `
<style>
  body{font-family:Arial,sans-serif;padding:16px;color:#2c3e50;font-size:13px}
  h3{margin:0 0 12px} h4{margin:14px 0 6px}
  input,select{padding:5px;border:1px solid #ccc;border-radius:4px;box-sizing:border-box}
  .file-row{margin-bottom:8px}
  /* PL-8119-003: the bank box must never collapse to an empty sliver or share
     a line with a neighbour that can be clicked instead. */
  /* PL-8119-004: the deposit account is a list of visible choices, not a
     native <select>. A dropdown's popup is drawn by the browser outside the
     dialog's own layer and gets clipped or covered inside a modeless Apps
     Script dialog, which reads to a treasurer as "the options did not load".
     All accounts are now on screen, one click each. */
  #bankPick{margin-top:6px}
  .bankopt{display:block;padding:5px 2px;cursor:pointer;font-size:13px}
  .bankopt input{margin-right:6px}
  #bankWarn{margin-top:6px}
  #errbar{display:none;margin:0 0 10px;padding:8px 10px;border-radius:4px;background:#FEF3C7;border:1px solid #F5D08A;color:#B45309;font-size:12px}
  /* PL-8119-005: the running library version is printed in the dialog, so a
     screenshot identifies the code that produced it. Two support rounds were
     spent guessing whether a re-pin had taken effect. */
  .ver{font-size:11px;color:#94a3b8;font-weight:normal}
  /* PL-8119-003: the past-imports panel is bounded and scrolls inside its own
     box, so a long report can never push or sit over the bank selector. */
  .hist-wrap{margin-top:20px;padding-top:10px;border-top:1px solid #e2e8f0}
  #historyBox{display:none;margin-top:8px;max-height:200px;overflow:auto;border:1px solid #e2e8f0;border-radius:4px;padding:6px;background:#fbfcfd}
  #historyBox table{margin-top:0}
  table{width:100%;border-collapse:collapse;margin-top:8px;font-size:12px}
  th,td{padding:5px;border:1px solid #ddd;text-align:left}
  th{background:#2F3542;color:#fff}
  .ok{color:#2E7D32;font-weight:bold}.warn{color:#b45309;font-weight:bold}.bad{color:#B45309;font-weight:bold}
  .cashRow.deferred td{color:#94a3b8;background:#f8fafc}
  .deferredTag{display:none;margin-left:6px;font-size:11px;color:#64748b;font-weight:bold;white-space:nowrap}
  .btn{padding:9px 18px;border:none;border-radius:4px;cursor:pointer;font-weight:bold;margin-top:12px}
  .btn-go{background:#0277BD;color:#fff}.btn-cancel{background:#e2e8f0}
  .note{font-size:11px;color:#64748b}
  #progress{display:none;padding:14px;text-align:center;color:#0277BD;font-weight:bold}
</style>
<div id="errbar"></div>
<div id="jswarn" style="margin:0 0 10px;padding:8px 10px;border-radius:4px;background:#FEF3C7;border:1px solid #F5D08A;color:#B45309;font-size:12px">⚠️ This window is not running its script. Close it and open it again from Ledger Tools. If this line is still here, send a screenshot of it.</div>
<div id="phase1">
  <h3>💳 Import Square Report <span class="ver">v__VERSION__</span></h3>
  <div class="file-row"><b>1. Transactions export *</b> <span class="note">(Square Dashboard → Payments → Transactions → Export CSV)</span><br><input type="file" id="fTxns" accept=".csv"></div>
  <div class="file-row"><b>2. Item Sales Summary *</b> <span class="note">(Reports → Item Sales)</span><br><input type="file" id="fItems" accept=".csv"></div>
  <div class="file-row"><b>3. Transfer Details</b> <span class="note">(optional — enables payout/adjustment detection)</span><br><input type="file" id="fTransfer" accept=".csv"></div>
  <div class="file-row"><b>4. Sales Summary *</b> <span class="note">(Reports, then Sales Summary, then Export — the totals page, not the item list)</span><br><input type="file" id="fSummary" accept=".csv"></div>
  <div class="file-row"><label>Deposit into bank account</label><div id="bankPick">__BANKHTML__</div><div id="bankWarn" class="note"></div></div>
  <button class="btn btn-go" onclick="runPreview()">Check Report →</button>
  <div class="hist-wrap"><a href="#" style="font-size:14px" onclick="toggleHistory(); return false;">🕘 View past imports (Square report history)</a><div id="historyBox"></div></div>
</div>
<div id="progress">⏳ Reading Square report…</div>
<div id="phase2" style="display:none"></div>
<div id="phase3" style="display:none"></div>
<div id="phase4" style="display:none"></div>
<script>
// PL-8119-006: the account choices are plain HTML produced by the server.
// There is no BANKS placeholder left for a failed substitution to break, and no
// boot code that has to run for the control to appear.
// PL-8119-007: the warning above is real HTML that only this first statement
// can remove. A screenshot then proves whether the page script ran at all.
(function(){ var w = document.getElementById('jswarn'); if (w) w.style.display = 'none'; })();
var TX = '', IT = '', TR = '', SM = '';
var PV = null;   // PL-8119-001: the preview payload, kept so the guided fix can pre-fill itself
var FIX = null;  // the deposit currently being fixed
// PL-8119-004: report a script failure on screen. A dialog that dies quietly
// is indistinguishable from one whose data is missing, and that ambiguity has
// cost this project two wrong diagnoses.
window.onerror = function(msg, src, line){
  var bar = document.getElementById('errbar');
  if (bar) { bar.style.display = 'block'; bar.innerHTML = '⚠️ This window hit an error: ' + msg + ' (line ' + line + '). Close and reopen it; if it repeats, send this line.'; }
  return false;
};
// PL-8119-006: the chosen account is read straight off the checked radio, so
// no boot code has to run for the selection to work.
function chosenBank(){
  var r = document.querySelector('input[name="bankRadio"]:checked');
  return r ? r.value : '';
}
// PL-8119-011: card settlements always land in the trading account; it is the
// CASH that a club may split between accounts (Ric, 2026-10-27). So the choice
// sits on the cash rows. The list is read from the account radios the server
// already rendered — one source of truth, no new placeholder.
function bankSelectHtml(sold){
  var cur = chosenBank(), out = '';
  document.querySelectorAll('#bankPick input[name="bankRadio"]').forEach(function(r){
    out += '<option' + (r.value === cur ? ' selected' : '') + '>' + esc(r.value) + '</option>';
  });
  return '<select class="cashBank" data-sold="' + sold + '">' + out + '</select>';
}
function readFile(id, cb){ var f = document.getElementById(id).files[0]; if (!f) { cb(''); return; } var r = new FileReader(); r.onload = function(e){ cb(e.target.result); }; r.readAsText(f); }
// PL-873-008: past-import history — fetches the last imports from the
// _SquareImportLog sheet so a closed import can still be re-checked.
var HIST_LOADED = false;
function toggleHistory(){
  var box = document.getElementById('historyBox');
  if (box.style.display === 'block') { box.style.display = 'none'; return; }
  box.style.display = 'block';
  if (!HIST_LOADED) {
    box.innerHTML = '<span class="note">loading…</span>';
    google.script.run.withSuccessHandler(function(h){
      HIST_LOADED = true;
      var html = '';
      if (!h || !h.length) { html = '<span class="note">No imports logged yet — imports from v8.8 onwards appear here (each import is also saved to the hidden _SquareImportLog tab for full detail).</span>'; }
      else {
        html = '<table style="margin-top:6px"><tr><th>Imported</th><th>Bank</th><th>Rows</th><th>Report</th></tr>';
        h.forEach(function(im){
          html += '<tr><td>' + esc(im.ts || '') + '</td><td>' + esc(im.bank || '') + '</td><td>' + (im.rowsWritten || 0) + '</td>' +
            '<td>' + im.reportLines.map(esc).join('<br>') + '</td></tr>';
        });
        html += '</table><div class="note" style="margin-top:4px">Banking-event detail rows are in the hidden _SquareImportLog tab (Ledger Tools → Temporary Unlock to view).</div>';
      }
      box.innerHTML = html;
    }).withFailureHandler(function(e){ box.innerHTML = '<span class="note">Could not load history: ' + esc(e.message) + '</span>'; })
      .getSquareImportHistory(10);
  }
}
function show(id){ ['phase1','phase2','phase3','phase4','progress'].forEach(function(p){ document.getElementById(p).style.display = p === id ? 'block' : 'none'; }); }
function esc(s){ return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;'); }
// PL-873-004: live banking reconciliation worksheet — recomputes on every edit of
// the cash banking boxes so the treasurer sees deposit-vs-Square differences
// BEFORE confirming. Mirrors computeCashBankingVariances server-side.
function updateBankSummary(CASH_SQ){
  var dates = {}, amts = {};
  document.querySelectorAll('.cashDate').forEach(function(i){ dates[i.getAttribute('data-sold')] = i.value; });
  document.querySelectorAll('.cashAmt').forEach(function(i){ amts[i.getAttribute('data-sold')] = i.value; });
  // PL-873-005: deferred visual state — a day with no banking date greys out,
  // its amount box disables (it counts for nothing) and the ⏳ tag shows, so
  // deliberate parking is visibly different from an overlooked row.
  document.querySelectorAll('tr.cashRow').forEach(function(tr){
    var isDeferred = !dates[tr.getAttribute('data-sold')];
    tr.className = isDeferred ? 'cashRow deferred' : 'cashRow';
    var tag = tr.querySelector('.deferredTag');
    if (tag) tag.style.display = isDeferred ? 'inline' : 'none';
    var amt = tr.querySelector('.cashAmt');
    if (amt) amt.disabled = isDeferred;
  });
  var groups = {}, deferred = [];
  Object.keys(CASH_SQ).forEach(function(sold){
    var bd = dates[sold];
    if (!bd) { deferred.push(sold); return; }
    var b = amts[sold] === '' || amts[sold] === undefined || isNaN(parseFloat(amts[sold])) ? 0 : parseFloat(amts[sold]);
    if (!groups[bd]) groups[bd] = { sq: 0, bank: 0, days: 0 };
    groups[bd].sq += CASH_SQ[sold]; groups[bd].bank += b; groups[bd].days++;
  });
  var lines = [];
  Object.keys(groups).sort().forEach(function(bd){
    var g = groups[bd];
    var sq = Math.round(g.sq * 100) / 100, bank = Math.round(g.bank * 100) / 100;
    var v = Math.round((bank - sq) * 100) / 100;
    lines.push('Deposit ' + bd + ': Square cash $' + sq.toFixed(2) + ' (' + g.days + ' sale day' + (g.days > 1 ? 's' : '') + ') vs you banked $' + bank.toFixed(2) + ' → ' +
      (Math.abs(v) < 0.005 ? '<span class="ok">✓ matches</span>'
        : v < 0 ? '<span class="warn">Cash Short $' + Math.abs(v).toFixed(2) + '</span> (one row written)'
        : '<span class="warn">Cash Over $' + v.toFixed(2) + '</span> (one row written)'));
  });
  deferred.forEach(function(s){ lines.push('⏳ ' + s + ': deferred — not banked yet; nothing is written now. After the next banking, re-import this same file and the day writes dated the actual banking day.'); });
  document.getElementById('bankSummary').innerHTML = lines.length ? '<b>Banking reconciliation preview:</b><br>' + lines.join('<br>') : '';
}
function runPreview(){
  if (!document.getElementById('fTxns').files[0] || !document.getElementById('fItems').files[0]) { alert('Choose the transactions export and the Item Sales report first.'); return; }
  // PL-8119-003: never import under a blank bank account.
  if (!chosenBank()) { alert('Choose the bank account this money was deposited into. If no accounts are listed, add them on the _Lists tab, column D, then reopen this dialog.'); return; }
  if (!document.getElementById('fSummary').files[0]) { alert('The Sales Summary file is missing. In Square, open Reports, then Sales Summary, then Export. Use the same dates as your transactions export.'); return; }
  readFile('fTxns', function(a){ TX = a; readFile('fItems', function(b){ IT = b; readFile('fSummary', function(d){ SM = d; readFile('fTransfer', function(c){ TR = c;
    show('progress');
    google.script.run.withSuccessHandler(renderPreview).withFailureHandler(function(e){ show('phase1'); alert('Import check failed: ' + e.message); })
      .squareImportPreview({ transactions: TX, items: IT, transfer: TR, summary: SM, bank: chosenBank() });
  }); }); }); });
}
function renderPreview(p){
  if (!p.ok) {
    var e = p.summaryError || {};
    document.getElementById('phase2').innerHTML = '<h3>\u26a0\ufe0f Check stopped</h3><p class="warn">' + esc(e.message || 'The check could not finish. Close this window and open it again from Ledger Tools.') + '</p>' +
      '<button class="btn btn-cancel" onclick="show(\\'phase1\\')">Back to the files</button>';
    show('phase2'); return;
  }
  var h = '<h3>Import Preview</h3>';
  h += '<h4>Card settlements (' + p.deposits.length + ')</h4><table><tr><th>Skip</th><th>Deposit</th><th>Ref</th><th>Gross</th><th>Fees</th><th>Net</th><th>Status</th></tr>';
  p.deposits.forEach(function(d){
    var st = d.dup ? '<span class="warn">already imported — will skip</span>'
      : d.needsManual ? '<span class="warn">part of this goes to Suspense</span>'
      : !d.valid ? '<span class="bad">out of balance</span>'
      : '<span class="ok">✓</span>';
    // PL-8119-001: any row that is not a plain tick gets a way through it.
    if (d.dup || d.needsManual || !d.valid) {
      st += ' <button class="btn btn-cancel" style="padding:2px 8px;margin:0" onclick="openFix(\\'' + d.depositId + '\\')">🧭 Fix this</button>';
    }
    var cats = [];
    Object.keys(d.sqCatTotals).forEach(function(c){ cats.push(esc(c) + ' $' + d.sqCatTotals[c].toFixed(2)); });
    h += '<tr><td><input type="checkbox" class="skip" data-dep="' + d.depositId + '"' + (d.dup ? ' checked' : '') + '></td>' +
      '<td>' + d.depositDate + '</td><td>' + d.ref + '</td><td>' + d.gross.toFixed(2) + '</td><td>' + d.fees.toFixed(2) + '</td><td>' + d.net.toFixed(2) + '</td><td>' + st + '</td></tr>' +
      '<tr><td></td><td colspan="6" class="note">' + cats.join(' · ') + (d.bankTotal !== undefined ? ' · bank report: $' + d.bankTotal.toFixed(2) : '') + '</td></tr>';
  });
  h += '</table>';
  if (p.summaryTotals) h += '<p class="ok">\u2705 Square summary matches this export \u2014 card ' + money(p.summaryTotals.card) + ', cash ' + money(p.summaryTotals.cash) + ', fees ' + money(p.summaryTotals.fees) + '.</p>';
  if (p.unmappedCategories.length) {
    h += '<h4>Map Square categories (remembered for next time)</h4><table><tr><th>Square category</th><th>Ledger category</th><th>Fund</th></tr>';
    p.unmappedCategories.forEach(function(c){
      h += '<tr><td>' + esc(c) + '</td><td><select class="mapCat" data-sq="' + esc(c) + '"><option value="">— choose —</option>';
      p.ledgerCategories.forEach(function(lc){ h += '<option' + (lc === c ? ' selected' : '') + '>' + esc(lc) + '</option>'; });
      h += '</select></td><td><select class="mapFund" data-sq="' + esc(c) + '">';
      p.funds.forEach(function(f){ h += '<option>' + esc(f) + '</option>'; });
      h += '</select></td><td><button class="btn btn-cancel" style="padding:3px 8px;margin:0" data-sq="' + esc(c) + '" onclick="prefillNew(this)">+ New</button></td></tr>';
    });
    h += '</table>';
    h += '<div class="file-row"><b>➕ Create category without closing:</b> <input type="text" id="newCatName" placeholder="Category name"> <select id="newCatType"><option>Income</option><option>Expense</option></select> <button class="btn btn-go" style="padding:5px 12px;margin:0" onclick="runAddCategory()">Create</button> <span class="note" id="newCatMsg"></span></div>';
  }
  if (p.cash.length) {
    h += '<h4>Cash takings — confirm date banked and amount actually banked</h4>' +
      '<table><tr><th>Sold on</th><th>Square cash</th><th>Banked on</th><th>Cash banked ($)</th><th>Bank</th></tr>';
    p.cash.forEach(function(g){
      if (g.dup) {
        h += '<tr><td>' + g.date + '</td><td>$' + g.amount.toFixed(2) + '</td>' +
          '<td colspan="3" class="note">already imported — will skip</td></tr>';
        return;
      }
      h += '<tr class="cashRow" data-sold="' + g.date + '"><td>' + g.date + '</td><td>$' + g.amount.toFixed(2) + '</td>' +
        '<td><input type="date" class="cashDate" data-sold="' + g.date + '" value="">' +
        '<span class="deferredTag">⏳ deferred — not banked yet</span></td>' +
        '<td><input type="number" step="0.01" class="cashAmt" data-sold="' + g.date + '" value="' + g.amount.toFixed(2) + '"></td>' +
         '<td>' + bankSelectHtml(g.date) + '</td></tr>';
    });
    h += '</table><div id="bankSummary" class="note" style="margin-top:6px"></div>' +
      '<div class="file-row" style="margin-top:6px"><button class="btn btn-cancel" onclick="openCashHelp()">🧭 A cash day is missing, or was not banked?</button></div>' +
      '<div class="note" style="margin-top:4px"><b>HOW TO USE:</b> days with the SAME "Banked on" date are ONE deposit — only the SUM per date matters (for one monthly deposit, put the deposit-slip total in one box and 0 in the rest). The summary above compares each deposit against Square\u2019s cash and the import writes ONE Cash Short / Cash Over row per banking date for any difference. Days already imported are marked and don\u2019t count in the summary. Day not banked yet? Clear its "Banked on" date — the row greys out as ⏳ deferred and nothing is written now; re-importing this same file after banking writes only that day, dated the banking day.</div>';
  }
  if (p.refundPairs && p.refundPairs.length) {
    h += '<h4 class="note">ℹ️ Refunded in full — excluded automatically (no entry needed)</h4><table><tr><th>Date</th><th>Gross</th><th>Detail</th></tr>';
    p.refundPairs.forEach(function(pr){ h += '<tr><td>' + pr.date + '</td><td>$' + pr.gross.toFixed(2) + '</td><td>sale + matching refund cancel out</td></tr>'; });
    h += '</table>';
  }
  if (p.anomalies.length) {
    h += '<h4 class="warn">⚠️ Non-sale bank movements (NOT imported — enter manually)</h4><table><tr><th>Type</th><th>Date</th><th>Amount</th></tr>';
    p.anomalies.forEach(function(a){ h += '<tr><td>' + esc(a.type) + '</td><td>' + a.date + '</td><td>$' + a.amount.toFixed(2) + '</td></tr>'; });
    h += '</table>';
  }
  if (p.txnFlagged.length) {
    h += '<h4 class="warn">⚠️ Transactions excluded (refund/status — enter manually if needed)</h4><table><tr><th>Date</th><th>Gross</th><th>Reason</th></tr>';
    p.txnFlagged.forEach(function(f){ h += '<tr><td>' + f.date + '</td><td>$' + f.gross.toFixed(2) + '</td><td>' + esc(f.reason) + '</td></tr>'; });
    h += '</table>';
  }
  h += '<div class="file-row"><label>Fee category</label><select id="feeCat">';
  p.ledgerCategories.forEach(function(lc){ h += '<option' + (lc === p.feeCategory ? ' selected' : '') + '>' + esc(lc) + '</option>'; });
  h += '</select></div>';
  h += '<button class="btn btn-go" onclick="runConfirm()">✅ Import Selected Settlements</button> <button class="btn btn-cancel" onclick="google.script.host.close()">Cancel</button>';
  var el = document.getElementById('phase2');
  el.innerHTML = h;
  PV = p;   // PL-8119-001
  el.setAttribute('data-mapping', JSON.stringify(p.mapping));
  var CASH_SQ = {};
  (p.cash || []).forEach(function(g){ if (!g.dup) CASH_SQ[g.date] = g.amount; });  // skipped days don't count in the worksheet
  document.querySelectorAll('.cashDate,.cashAmt').forEach(function(inp){
    inp.onchange = function(){ updateBankSummary(CASH_SQ); };
    inp.oninput = function(){ updateBankSummary(CASH_SQ); };
  });
  if (p.cash.length) updateBankSummary(CASH_SQ);
  show('phase2');
}
function runConfirm(overrides, manualCashDays){
  var mapping = JSON.parse(document.getElementById('phase2').getAttribute('data-mapping') || '{}');
  var missing = [];
  document.querySelectorAll('.mapCat').forEach(function(sel){
    if (!sel.value) { missing.push(sel.getAttribute('data-sq')); return; }
    var fund = document.querySelector('.mapFund[data-sq="' + sel.getAttribute('data-sq') + '"]');
    mapping[sel.getAttribute('data-sq')] = { cat: sel.value, fund: fund ? fund.value : 'General' };
  });
  if (missing.length) { alert('Choose a ledger category for: ' + missing.join(', ')); return; }
  var skips = []; document.querySelectorAll('.skip:checked').forEach(function(c){ skips.push(c.getAttribute('data-dep')); });
  var cashDates = {}; document.querySelectorAll('.cashDate').forEach(function(inp){ cashDates[inp.getAttribute('data-sold')] = inp.value; });
  var cashAmts = {}; document.querySelectorAll('.cashAmt').forEach(function(inp){ cashAmts[inp.getAttribute('data-sold')] = inp.value; });
  var cashBanks = {}; document.querySelectorAll('.cashBank').forEach(function(sel){ cashBanks[sel.getAttribute('data-sold')] = sel.value; });
  show('progress');
  google.script.run.withSuccessHandler(renderResult).withFailureHandler(function(e){ show('phase2'); alert('Import failed: ' + e.message); })
    .squareImportConfirm({ transactions: TX, items: IT, summary: SM, mapping: mapping, skips: skips, cashDates: cashDates, cashAmts: cashAmts,
      bank: chosenBank(), cashBanks: cashBanks, feeCategory: document.getElementById('feeCat').value,
      overrides: overrides || {}, manualCashDays: manualCashDays || [] });
}
function prefillNew(btn){
  document.getElementById('newCatName').value = btn.getAttribute('data-sq');
  document.getElementById('newCatMsg').textContent = '';
  document.getElementById('newCatName').focus();
}
function runAddCategory(){
  var name = document.getElementById('newCatName').value.trim();
  if (!name) { alert('Enter a category name'); return; }
  var type = document.getElementById('newCatType').value;
  document.getElementById('newCatMsg').textContent = 'creating…';
  google.script.run.withSuccessHandler(function(r){
    if (r.error) { document.getElementById('newCatMsg').textContent = r.error; return; }
    document.getElementById('newCatMsg').textContent = '✓ added to ' + r.type + ' categories';
    document.querySelectorAll('.mapCat').forEach(function(sel){
      var o = document.createElement('option'); o.text = r.name; sel.add(o);
      if (sel.getAttribute('data-sq') === r.name) sel.value = r.name;
    });
    var feeSel = document.getElementById('feeCat');
    if (feeSel && r.type === 'Expense') { var o2 = document.createElement('option'); o2.text = r.name; feeSel.add(o2); }
  }).withFailureHandler(function(e){ document.getElementById('newCatMsg').textContent = 'failed: ' + e.message; })
    .squareAddCategory({ name: name, type: type });
}
function renderResult(r){
  var attn = r.report.filter(function(l){ return l.indexOf('needs manual entry') !== -1; }).length;
  var h = '<h3>' + (r.ok && !attn ? '✅ Import Complete' : '⚠️ Import — Review') + '</h3>';
  if (attn) h += '<p class="warn">⚠️ ' + attn + ' item(s) were NOT imported (see "needs manual entry" below) — nothing was guessed; enter them by hand before your next bank reconciliation.</p>';
  h += '<p><b>' + r.rowsWritten + '</b> rows written to the cashbook (' + r.rowsFound + ' verified on re-read).</p><table><tr><th>Detail</th></tr>';
  r.report.forEach(function(line){ h += '<tr><td>' + esc(line) + '</td></tr>'; });
  h += '</table>' + (r.importId ? '<p class="note">Logged as ' + esc(r.importId) + ' — re-checkable any time via 🕘 View past imports on the import screen.</p>' : '') +
    (r.logError ? '<p class="warn">⚠️ The rows above are in the cashbook, but the import log could not be written (' + esc(r.logError) + '). Only the re-checkable history is missing.</p>' : '') +
    (r.report.some(function(l){ return l.indexOf('needs manual entry') !== -1 || l.indexOf('no banking date') !== -1; })
      ? '<button class="btn btn-cancel" onclick="show(\\'phase1\\'); runPreview()">↩ Continue clearing the rest</button> ' : '') +
    '<button class="btn btn-go" onclick="google.script.host.close()">Close</button>';
  document.getElementById('phase3').innerHTML = h; show('phase3');
}
// ============================================================
//  PL-8119-001/002: GUIDED FIX
//  A Square import refuses anything it cannot place to the
//  cent. That is correct, and completely opaque to a treasurer.
//  These two panels turn a refusal into a short conversation:
//  they pre-fill everything the preview already knows, ask the
//  one question that resolves it, and post through the SAME
//  import call, so nothing is retyped and no new endpoint or
//  wrapper change is needed.
// ============================================================
function pvDeposit(id){
  var d = null;
  ((PV && PV.deposits) || []).forEach(function(x){ if (x.depositId === id) d = x; });
  return d;
}
function money(v){ return '$' + (Math.round((Number(v) || 0) * 100) / 100).toFixed(2); }
function openFix(depId){
  var d = pvDeposit(depId);
  if (!d) { alert('That deposit is not in this preview any more. Run the check again.'); return; }
  if (d.dup) {
    document.getElementById('phase4').innerHTML =
      '<h3>\u2705 ' + esc(d.ref) + ' is already in the cashbook</h3>' +
      '<p>Nothing to fix. Square will send this deposit again in every export for the life of the club, and it is skipped every time on its reference.</p>' +
      '<button class="btn btn-cancel" onclick="show(\\'phase2\\')">Back</button>';
    show('phase4'); return;
  }
  var lines = d.flagged || [];
  var need = 0;
  lines.forEach(function(f){ need = Math.round((need + f.gross) * 100) / 100; });
  var why = lines.length ? String(lines[0].reason || '') : '';
  FIX = { depId: depId, need: need, reason: why };
  // The importer only ever refuses for three reasons, so the panel asks one of
  // three things. Naming the reason is most of the handholding.
  var kind = /unknown items/i.test(why) ? 'unknown'
           : /empty description/i.test(why) ? 'custom'
           : 'variable';
  var h = '<h3>🧭 Fix ' + esc(d.ref) + '</h3>';
  h += '<p>Square placed <b>' + money(d.gross - need) + '</b> of this <b>' + money(d.gross) + '</b> deposit. ' +
       '<b>' + money(need) + '</b> is not placed, so nothing has been written for it yet.</p>';
  if (why) h += '<p class="note">Square said: ' + esc(why) + '</p>';

  if (kind === 'unknown') {
    h += '<h4>An item on the sale is not in your Item Sales report</h4>' +
      '<p>That is nearly always the two files covering different date ranges, so the sale is in one and not in the other.</p>' +
      '<h4>Get the missing detail</h4>' +
      '<ol>' +
      '<li>Open the Square Dashboard.</li>' +
      '<li>Go to <b>Reports</b>, then <b>Item Sales</b>, then <b>Export CSV</b>. Set the range to the whole month.</li>' +
      '<li>Go to <b>Payments</b>, then <b>Transactions</b>, then <b>Export CSV</b>. Set the SAME range.</li>' +
      '<li>Come back here and run the check again with both new files.</li>' +
      '</ol>' +
      '<p class="note">Nothing has been lost. This deposit has not been written, and it will still be in Square tomorrow.</p>' +
      '<button class="btn btn-cancel" onclick="show(\\'phase2\\')">Back</button>';
  } else {
    h += '<h4>What was the ' + money(need) + '?</h4>' +
      '<p class="note">A custom amount keyed at the till is the usual answer: raffle tickets, a donation, a pay-what-you-want item. ' +
      'Square has no item line for those, so it cannot guess which category the money belongs to.</p>' +
      '<p class="note">Not sure? Square Dashboard, <b>Payments</b>, then <b>Transactions</b>, then <b>Export CSV</b>. ' +
      'Open the sale dated ' + esc(d.depositDate || d.ref) + ' in Square and look for the line with no item name, or a price you typed in.</p>' +
      '<div class="file-row"><label>That money was</label><select id="fixCat">';
    (PV.ledgerCategories || []).forEach(function(lc){ h += '<option>' + esc(lc) + '</option>'; });
    h += '</select></div>' +
      '<div class="file-row"><label>Fund</label><select id="fixFund">';
    (PV.funds || []).forEach(function(f){ h += '<option>' + esc(f) + '</option>'; });
    h += '</select></div>' +
      '<div class="file-row"><label>Amount</label><input type="number" step="0.01" id="fixAmt" value="' + need.toFixed(2) + '"></div>' +
      '<p id="fixBal" class="note"></p>' +
      '<button class="btn btn-go" id="fixGo" onclick="postFix()">\u2705 Post this deposit</button> ' +
      '<button class="btn btn-cancel" onclick="show(\\'phase2\\')">Back</button>';
  }
  document.getElementById('phase4').innerHTML = h;
  if (kind !== 'unknown') {
    var inp = document.getElementById('fixAmt');
    inp.oninput = checkFix; inp.onchange = checkFix;
    checkFix();
  }
  show('phase4');
}
function checkFix(){
  var el = document.getElementById('fixAmt');
  if (!el || !FIX) return;
  var v = Math.round((Number(el.value) || 0) * 100) / 100;
  var bal = Math.abs(v - FIX.need) < 0.005;
  var p = document.getElementById('fixBal');
  if (p) p.innerHTML = bal
    ? '<b>' + money(v) + ' of ' + money(FIX.need) + '. This balances and can post.</b>'
    : 'You have entered ' + money(v) + '. It has to come to ' + money(FIX.need) + ' before this can post, because the deposit must add up to the cent.';
  var btn = document.getElementById('fixGo');
  if (btn) btn.disabled = !bal;
}
function postFix(){
  var el = document.getElementById('fixAmt');
  if (!el || !FIX) return;
  var v = Math.round((Number(el.value) || 0) * 100) / 100;
  if (Math.abs(v - FIX.need) > 0.005) { checkFix(); return; }
  // PL-8119-012: the row arrived ticked (that is why it was refused) and the
  // server skips a ticked row whatever allocation we send — three live runs
  // wrote 0 rows for this reason. Fixing a deposit means un-skipping it.
  var box = document.querySelector('.skip[data-dep="' + FIX.depId + '"]');
  if (box) box.checked = false;
  var over = {};
  over[FIX.depId] = { lines: [{
    cat: document.getElementById('fixCat').value,
    fund: document.getElementById('fixFund').value,
    amount: v
  }] };
  runConfirm(over, null);
}
function openCashHelp(){
  var cash = (PV && PV.cash) || [];
  var h = '<h3>🧭 A cash day is missing, or was not banked</h3>';
  if (cash.length) {
    h += '<p>Square records cash against the day it was SOLD. This file carries ' + cash.length + ' cash day(s):</p>' +
      '<table><tr><th>Sold on</th><th>Square cash</th><th>What will happen</th></tr>';
    cash.forEach(function(g){
      h += '<tr><td>' + esc(g.date) + '</td><td>' + money(g.amount) + '</td><td>' +
        (g.dup ? 'already in the book, skipped' : 'written when you import, dated the day you banked it') + '</td></tr>';
    });
    h += '</table>';
  } else {
    h += '<p class="note">This file carries no cash days at all.</p>';
  }
  h += '<h4>Two things cause this, and they are different</h4>' +
    '<p><b>1. It was not banked yet.</b> Clear the "Banked on" date on that row above and the day is deferred. Nothing is written now, ' +
    'and re-importing the same file after you bank it writes only that day, dated the real banking day. The money is not missing, it is waiting.</p>' +
    '<p><b>2. The sale is not in the file.</b> If the day you expected is not in the list above, the Transactions CSV does not carry it. ' +
    'Either the export range missed it, or Square never recorded it as a cash sale. Pull a fresh export for the whole month from the ' +
    'Square Dashboard, <b>Payments</b>, <b>Transactions</b>, <b>Export CSV</b>, and import again first.</p>' +
    '<h4>If the export genuinely cannot reach it</h4>' +
    '<p class="note">Enter it here and it is posted with the same reference an imported cash day would get, so a later import skips it instead of doubling it.</p>' +
    '<div class="file-row"><label>Sold on</label><input type="date" id="mcdDate"></div>' +
    '<div class="file-row"><label>Cash taken</label><input type="number" step="0.01" id="mcdAmt"></div>' +
    '<div class="file-row"><label>Category</label><select id="mcdCat">';
  ((PV && PV.ledgerCategories) || []).forEach(function(lc){ h += '<option>' + esc(lc) + '</option>'; });
  h += '</select></div><div class="file-row"><label>Fund</label><select id="mcdFund">';
  ((PV && PV.funds) || []).forEach(function(f){ h += '<option>' + esc(f) + '</option>'; });
  h += '</select></div>' +
    '<button class="btn btn-go" onclick="postManualCash()">\u2705 Add this cash day</button> ' +
    '<button class="btn btn-cancel" onclick="show(\\'phase2\\')">Back</button>';
  document.getElementById('phase4').innerHTML = h;
  show('phase4');
}
function postManualCash(){
  var d = document.getElementById('mcdDate').value;
  var a = Math.round((Number(document.getElementById('mcdAmt').value) || 0) * 100) / 100;
  if (!d) { alert('Give the day the cash was sold.'); return; }
  if (!(a > 0)) { alert('Give the amount of cash taken that day.'); return; }
  runConfirm(null, [{ date: d, amount: a,
    cat: document.getElementById('mcdCat').value,
    fund: document.getElementById('mcdFund').value,
    note: 'Square cash takings (added from the import, sold ' + d + ')' }]);
}

</script>`;

function showSquareImportDialog() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var lists = ss.getSheetByName('_Lists');
  var banks = lists ? lists.getRange(2, 4, 99, 1).getValues().flat().filter(function(v) { return String(v).trim(); }).map(String) : [];
  // PL-8119-004: if _Lists cannot supply the accounts, use the ones the
  // cashbook itself names on every row. The dialog must never open with no
  // choices when the book plainly knows its banks.
  if (!banks.length) {
    try {
      var cbForBanks = ss.getSheetByName('1. Cashbook');
      if (cbForBanks) {
        var firstB = cashbookFirstDataRow_(cbForBanks);
        var seenB = {};
        cbForBanks.getRange(firstB, 7, 300, 1).getValues().flat().forEach(function(v) {
          var b = String(v).trim();
          if (b && !seenB[b]) { seenB[b] = 1; banks.push(b); }
        });
      }
    } catch (eBanks) { Logger.log('bank fallback: ' + eBanks.message); }
  }
  // PL-872-007: date-range warning — Square exports default to periods that
  // can include the 1st of the NEXT month (a 31st sale settles on the 1st),
  // which lands those rows in the wrong month. Warn before the file pick.
  SpreadsheetApp.getUi().alert('Download Square Reports First',
    'You need THREE CSV files from Square Dashboard BEFORE starting, all for the same date range:\n\n' +
    '1.  Transactions — Payments → Transactions → Export CSV\n' +
    '2.  Item Sales Summary — Reports → Item Sales → Export CSV\n' +
    '3.  Sales Summary — Reports → Sales Summary → Export CSV (the totals page, not the item list)\n\n' +
    'The Sales Summary is what the import checks the other two against. Without it the import cannot prove the export is complete and will not write anything.\n\n' +
    'DATE RANGE WARNING: set the export period to the MONTH you are importing (e.g. 1 Jul – 31 Jul). ' +
    'Square sometimes includes the 1st of the next month — sales made on the last day settle the next day. ' +
    'Rows dated outside your intended month will land in the wrong period; check the dates in the preview before confirming.',
    SpreadsheetApp.getUi().ButtonSet.OK);
  // PL-8119-005: tell the dialog which library version built it, and where
  // its account list came from when the list is empty. Both exist to make a
  // support question answerable from one screenshot.
  var bankSrc = banks.length
    ? banks.length + ' account(s)'
    : (lists ? '_Lists found, column D empty' : '_Lists tab not found') + ', cashbook gave nothing';
  // PL-8119-006: the account list is emitted as finished HTML. A field report
  // of "it won't allow bank selection" survived four code changes because the
  // control depended on page script; now the radios exist before any script
  // runs, and the selection is read from the checked radio at submit time.
  var bankHtml = banks.length
    ? banks.map(function(b, i) {
        var safe = String(b).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
        return '<label class="bankopt"><input type="radio" name="bankRadio" value="' + safe + '"' +
               (i === 0 ? ' checked' : '') + '><span>' + safe + '</span></label>';
      }).join('')
    : '<span class="bad">⚠️ No bank accounts found (' + bankSrc + ').</span>';
  var html = HtmlService.createHtmlOutput(
      SQUARE_IMPORT_HTML
        .replace('__BANKHTML__', bankHtml)
        .replace('__VERSION__', PRISM_VERSION))
    .setWidth(780).setHeight(680).setTitle('Import Square Report');
  SpreadsheetApp.getUi().showModelessDialog(html, '💳 Import Square Report');  // PL-872-005: modeless so it can be moved aside to see the cashbook (modal tried 8.13.7/138 for a dead script — no effect, reverted)
}

// PASS 1 (read-only): parse + allocate + validate; returns the preview payload for the dialog.
// PL-B21: Square's Sales Summary is the only document that states the period
// totals independently of the line detail. Compare it with what the export
// carries BEFORE anything is written, so a short export is refused by name
// instead of posting quietly (23 Oct 2026: summary 143.00, export 103.00).
function fmtSqMoney_(v) { return '$' + (Math.round((Number(v) || 0) * 100) / 100).toFixed(2); }
function parseSquareSummaryTotals(csvText) {
  var out = { card: null, cash: null, fees: null };
  if (!csvText) return out;
  Utilities.parseCsv(csvText).forEach(function(row) {
    var label = String(row[0] || '').replace(/"/g, '').trim().toLowerCase();
    if (!row[1]) return;
    if (label === 'card') out.card = parseSquareMoney(row[1]);
    else if (label === 'cash') out.cash = parseSquareMoney(row[1]);
    else if (label === 'fees') out.fees = Math.abs(parseSquareMoney(row[1]));
  });
  return out;
}
function squareExportTotals(grouped) {
  // fileTotals is the export's own Card/Cash/Fees columns — the figures Square's
  // Sales Summary restates. Never recompute these from the grouped buckets.
  var t = grouped.fileTotals || { card: 0, cash: 0, fees: 0 };
  return { card: Math.round(t.card * 100) / 100, cash: Math.round(t.cash * 100) / 100, fees: Math.round(t.fees * 100) / 100 };
}
function checkSquareSummaryTotals(summaryText, grouped) {
  var s = parseSquareSummaryTotals(summaryText);
  if (s.card === null && s.cash === null) {
    return { ok: false, missing: true,
      message: 'The Sales Summary file is missing. In Square, open Reports, then Sales Summary, then Export. Use the same dates as your transactions export, then choose the file and try again.' };
  }
  var f = squareExportTotals(grouped);
  var diffs = [];
  ['card', 'cash', 'fees'].forEach(function(k) {
    if (s[k] === null) return;
    var diff = Math.round((f[k] - s[k]) * 100) / 100;
    if (Math.abs(diff) > 0.005) diffs.push({ key: k, summary: s[k], file: f[k], diff: diff });
  });
  if (!diffs.length) return { ok: true, summary: s, file: f };
  // Treasurer-facing wording: name the two files they picked, say the gap in
  // plain words, say nothing was saved, then tell them what to do next.
  var label = { card: 'Card', cash: 'Cash', fees: 'Fees' };
  var parts = diffs.map(function(d) {
    return label[d.key] + ': the Sales Summary shows ' + fmtSqMoney_(d.summary) +
      ', and the transactions export adds up to ' + fmtSqMoney_(d.file) +
      (d.diff < 0 ? ', which is ' + fmtSqMoney_(Math.abs(d.diff)) + ' short'
                  : ', which is ' + fmtSqMoney_(Math.abs(d.diff)) + ' too much');
  });
  return { ok: false, diffs: diffs, summary: s, file: f,
    message: 'These two Square reports do not match, so nothing was added to the cashbook. ' +
      parts.join('. ') + '. Check that both files are for the same dates, then download them both again from Square and retry.' };
}
function squareImportPreview(p) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var itemMap = buildItemMap(Utilities.parseCsv(p.items));
  var grouped = groupSquareTransactions(Utilities.parseCsv(p.transactions));
  attachItemPricePoints(itemMap, grouped);  // PL-873-002: observed prices for the residual leg
  var summaryCheck = checkSquareSummaryTotals(p.summary, grouped);   // PL-B21
  if (!summaryCheck.ok) return { ok: false, summaryError: summaryCheck };
  var anom = p.transfer ? detectSquareAnomalies(Utilities.parseCsv(p.transfer)) : { depositTotals: {}, special: [] };
  var s = readSettings(ss);
  var mapping = s.squareMap || {};
  var lists = ss.getSheetByName('_Lists');
  function col(c) { return lists ? lists.getRange(2, c, 99, 1).getValues().flat().filter(function(v) { return String(v).trim(); }).map(String) : []; }
  var cb = ss.getSheetByName('1. Cashbook');
  var existingRefs = cb && cb.getLastRow() > 1 ? cb.getRange(2, 4, cb.getLastRow() - 1, 1).getValues().flat().map(String) : [];
  var allUnmapped = {};
  var deposits = grouped.deposits.map(function(d) {
    var ref = 'SQ-' + d.depositDate.replace(/-/g, '');
    var sums = sumSquareCategories(d, itemMap);
    var v = validateSquareSettlement({ receipts: d.gross, fees: d.fees, net: d.net });
    var unmapped = Object.keys(sums.totals).filter(function(c) { return !mapping[c]; });
    unmapped.forEach(function(c) { allUnmapped[c] = true; });
    return { depositId: d.depositId, depositDate: d.depositDate, ref: ref, gross: d.gross, fees: d.fees, net: d.net,
             txnCount: d.txns.length, sqCatTotals: sums.totals, unmapped: unmapped,
             needsManual: sums.flagged.length > 0, flagged: sums.flagged, valid: v.ok,
             dup: findDuplicateSquareRefs([ref], existingRefs).length > 0,
             bankTotal: anom.depositTotals[d.depositId] };
  });
  grouped.cash.forEach(function(g) {
    var sums = sumSquareCategories({ txns: g.txns }, itemMap);
    Object.keys(sums.totals).forEach(function(c) { if (!mapping[c]) allUnmapped[c] = true; });
  });
  return { ok: true, deposits: deposits,
           cash: grouped.cash.map(function(g) { return { date: g.date, amount: g.amount, txnCount: g.txns.length,
             dup: findDuplicateSquareRefs(['SQC-' + g.date.replace(/-/g, '')], existingRefs).length > 0 }; }),
           txnFlagged: grouped.flagged, refundPairs: grouped.refundPairs || [], anomalies: anom.special,
           unmappedCategories: Object.keys(allUnmapped).sort(),
           summaryTotals: summaryCheck.summary,
           ledgerCategories: col(2), funds: col(1), mapping: mapping, feeCategory: 'Bank & Merchant Fees' };
}

// PASS 2: write rows (skips formula columns B/K/N), save mapping, verify by re-reading.
function squareImportConfirm(p) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  saveSquareMapping(ss, p.mapping || {});
  var itemMap = buildItemMap(Utilities.parseCsv(p.items));
  var grouped = groupSquareTransactions(Utilities.parseCsv(p.transactions));
  attachItemPricePoints(itemMap, grouped);  // PL-873-002
  var summaryCheck = checkSquareSummaryTotals(p.summary, grouped);   // PL-B21
  if (!summaryCheck.ok) {
    return { ok: false, rowsWritten: 0, rowsFound: 0, importId: '',
      report: [summaryCheck.message + ' Nothing was written to the cashbook.'] };
  }
  var cb = ss.getSheetByName('1. Cashbook');
  var existingRefs = cb && cb.getLastRow() > 1 ? cb.getRange(2, 4, cb.getLastRow() - 1, 1).getValues().flat().map(String) : [];
  var rowsOut = [], report = [];
  (grouped.refundPairs || []).forEach(function(pr) {
    report.push('Refunded in full: ' + pr.date + ' $' + pr.gross.toFixed(2) + ' — sale + refund cancel out, excluded (no entry needed)');
  });
  grouped.deposits.forEach(function(d) {
    var ref = 'SQ-' + d.depositDate.replace(/-/g, '');
    // PL-8119-013: an explicit allocation outranks a stale tick. The guided fix
    // posts through this same call, so a row that arrived ticked was skipped
    // before its override was ever read — no version could place the $44.
    var over = (p.overrides || {})[d.depositId] || null;
    if (p.skips && p.skips.indexOf(d.depositId) !== -1 && !over) { report.push(ref + ': skipped by user'); return; }
    if (findDuplicateSquareRefs([ref], existingRefs).length) { report.push(ref + ': already in cashbook — skipped'); return; }
    var built = buildSquareSettlementRows(d, itemMap, p.mapping,
      { ref: ref, bank: p.bank, feeCategory: p.feeCategory,
        forced: over });
    if (!built.ok) { report.push(ref + ': needs manual entry (' + (built.error ? built.error : (built.unmapped ? 'unmapped: ' + built.unmapped.join(', ') : 'unallocated txns')) + ')'); return; }
    built.rows.forEach(function(r) { rowsOut.push(r); });
    var depSusp = 0;
    (built.suspense || []).forEach(function(u) { depSusp = Math.round((depSusp + u.amount) * 100) / 100; });
    report.push(ref + ': ' + built.rows.length + ' rows (net ' + d.net.toFixed(2) + ')' +
      (depSusp > 0 ? ' (' + fmtSqMoney_(depSusp) + ' to Suspense)' : ''));
  });
  // PL-872-005: summed-banking fix — with monthly banking, SEVERAL sale days
  // can share one banking event. The per-day "Cash banked" boxes add up to
  // ONE deposit, so banked totals accumulate per sale-day-group, and the
  // variance compares the banked SUM against Square's SUM for those days.
  var writtenCashDays = [];
  grouped.cash.forEach(function(g) {
    var ref = 'SQC-' + g.date.replace(/-/g, '');
    var bd = p.cashDates ? p.cashDates[g.date] : null;
    if (!bd) { report.push(ref + ': no banking date given — skipped'); return; }
    if (findDuplicateSquareRefs([ref], existingRefs).length) { report.push(ref + ': already in cashbook — skipped'); return; }
    var sums = sumSquareCategories({ txns: g.txns }, itemMap);
    var cashBank = (p.cashBanks && p.cashBanks[g.date]) || p.bank;
    Object.keys(sums.totals).filter(function(c) { return p.mapping[c]; }).sort().forEach(function(sqCat) {
      var m = p.mapping[sqCat];
      rowsOut.push([bd, 'Receipt', ref, 'Square cash takings (sold ' + g.date + ')', m.fund || 'General', m.cat,
        cashBank, sums.totals[sqCat], '']);
    });
    // PL-B22: the takings were banked, so a till split we cannot place must not
    // lose the day — it posts to Suspense like everything else we cannot place.
    var cashUnplaced = [];
    if (sums.flagged.length) {
      var flagTotal = 0;
      sums.flagged.forEach(function(f) { flagTotal = Math.round((flagTotal + f.gross) * 100) / 100; });
      cashUnplaced.push({ why: 'unallocated till items', amount: flagTotal });
    }
    Object.keys(sums.totals).filter(function(c) { return !p.mapping[c]; }).sort().forEach(function(c) {
      cashUnplaced.push({ why: 'Square category "' + c + '" has no ledger account', amount: sums.totals[c] });
    });
    cashUnplaced.forEach(function(u) {
      if (!(u.amount > 0)) return;
      rowsOut.push([bd, 'Receipt', ref, 'Square cash takings (sold ' + g.date + '): ' + u.why,
        'General', SUSPENSE_CATEGORY, cashBank, u.amount, '']);
    });
    writtenCashDays.push(g);
    report.push(ref + ': cash ' + g.amount.toFixed(2) + ' banked ' + bd);
  });
  // PL-8119-002: a cash day the export does not carry at all (export range
  // missed it, or the sale was never a cash transaction in Square). The guided
  // panel collects the date, amount and category, and it is posted here with
  // the same SQC- ref and the same duplicate guard as an imported day.
  (p.manualCashDays || []).forEach(function(md) {
    if (!md || !md.date) return;
    var mref = 'SQC-' + String(md.date).replace(/-/g, '');
    if (findDuplicateSquareRefs([mref], existingRefs).length) { report.push(mref + ': already in cashbook - skipped'); return; }
    if (rowsOut.some(function(r) { return r[2] === mref; })) { report.push(mref + ': given twice - skipped'); return; }
    var amt = Math.round((Number(md.amount) || 0) * 100) / 100;
    if (!(amt > 0)) { report.push(mref + ': no amount given - skipped'); return; }
    rowsOut.push([md.date, 'Receipt', mref,
      String(md.note || 'Square cash takings (added from the import)'),
      md.fund || 'General', md.cat || 'Bar Sales',
      (p.cashBanks && p.cashBanks[md.date]) || p.bank, amt, '']);
    report.push(mref + ': cash ' + amt.toFixed(2) + ' added for ' + md.date);
  });
  // PL-873-004: cash-banking variance — ONE comparison per banking event (all
  // sale-days sharing a "Banked on" date = one deposit). Categories stay at TRUE
  // sale values; the difference becomes one visible Cash Short (payment) /
  // Cash Over (receipt) row per banking date. Duplicate-guarded vs re-imports.
  var cashVariances = computeCashBankingVariances(writtenCashDays, p.cashAmts || {}, p.cashDates || {});
  cashVariances.forEach(function(v) {
    var vRef = 'SQV-' + v.bankedOn.replace(/-/g, '');
    var dayWord = v.dayCount + ' sale day' + (v.dayCount > 1 ? 's' : '');
    if (Math.abs(v.variance) < 0.005) {
      report.push('Banking ' + v.bankedOn + ': banked $' + v.bankedTotal.toFixed(2) + ' matches Square cash $' + v.squareTotal.toFixed(2) + ' (' + dayWord + ') ✓');
      return;
    }
    if (findDuplicateSquareRefs([vRef], existingRefs).length) { report.push(vRef + ': variance row already in cashbook — skipped'); return; }
    var short = v.variance < 0;
    // shortcut: a cash variance row uses the top account, not the account chosen
    // for that banking date; upgrade if clubs start splitting cash variances.
    rowsOut.push([v.bankedOn, short ? 'Payment' : 'Receipt', vRef,
      'Cash ' + (short ? 'short' : 'over') + ' (banked ' + v.bankedTotal.toFixed(2) + ' vs Square ' + v.squareTotal.toFixed(2) + ', ' + dayWord + ')',
      'General', short ? 'Cash Short' : 'Cash Over', p.bank, short ? '' : v.variance, short ? Math.abs(v.variance) : '']);
    report.push(vRef + ': cash ' + (short ? 'SHORT by $' + Math.abs(v.variance).toFixed(2) : 'OVER by $' + v.variance.toFixed(2)) + ' on ' + v.bankedOn +
      ' (banked $' + v.bankedTotal.toFixed(2) + ' vs Square $' + v.squareTotal.toFixed(2) + ', ' + dayWord + ')');
  });
  // PL-B22: the one line a treasurer cannot miss.
  var toSuspense = 0;
  rowsOut.forEach(function(r) {
    if (String(r[5]) === SUSPENSE_CATEGORY) toSuspense = Math.round((toSuspense + (Number(r[7]) || 0)) * 100) / 100;
  });
  if (toSuspense > 0) {
    report.push('\u26a0\ufe0f ' + fmtSqMoney_(toSuspense) + ' could not be placed in a proper account, so it went to '
      + SUSPENSE_CATEGORY + '. The Income & Expenditure report shows that line in bold until someone clears it.');
  }
  rowsOut.sort(function(a, b) { return a[0] < b[0] ? -1 : 1; });
  var found = 0;
  if (rowsOut.length) {
    var startRow = lastCashbookDataRow(cb) + 1, n = rowsOut.length;
    cb.getRange(startRow, 1, n, 1).setValues(rowsOut.map(function(r) {
      var dp = String(r[0]).split('-'); return [new Date(+dp[0], +dp[1] - 1, +dp[2])];
    }));
    cb.getRange(startRow, 3, n, 8).setValues(rowsOut.map(function(r) { return [r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8]]; }));
    cb.getRange(startRow, 12, n, 2).setValues(rowsOut.map(function() { return ['No', '']; }));
    cb.getRange(startRow, 9, n, 2).setNumberFormat('$#,##0.00;($#,##0.00);"-"');  // PL-872-006: consistent currency formatting on imported rows
    SpreadsheetApp.flush();
    refreshDashboardBankTable();
    SpreadsheetApp.flush();
    var refs = {}; rowsOut.forEach(function(r) { refs[r[2]] = true; });
    cb.getRange(startRow, 4, n, 1).getValues().flat().forEach(function(v) { if (refs[String(v)]) found++; });
    // PL-896-002: re-lay into month blocks so imported rows land in their
    // month (back-dated cash days included) instead of at the bottom.
    try { sortCashbookChronologically(ss); } catch (eSort) { Logger.log('square import sort: ' + eSort.message); }
    Logger.log('Square import: ' + n + ' rows written, ' + found + ' verified. ' + report.join(' | '));
  }
  // PL-873-008: persist the import report (incl. skips/refusals/banking events)
  // so it can be recalled after the dialog closes — non-fatal on error.
  var result = { ok: found === rowsOut.length, rowsWritten: rowsOut.length, rowsFound: found, report: report };
  var logRes = logSquareImport(ss, result, cashVariances, p.bank);
  if (logRes && logRes.importId) result.importId = logRes.importId;
  if (logRes && logRes.error) result.logError = logRes.error;
  return result;
}

// ===== PL-B30: make entry hard to miss =====================================
// Entry is the most frequent thing a treasurer does, and the menu item alone was
// too quiet (Jev scored it 1.16/4). Two answers, both cheap:
//   D  a button on the Cashbook itself, shipped as a PNG inside the library so
//      the book needs no Drive file, no sharing and no setup step;
//   B  one prompt on open, but only when work is clearly waiting, and only once
//      per state — the same house pattern as promptIfReconUnarchived, because a
//      prompt that reappears on every open is the one thing volunteers learn to
//      dismiss without reading.
var BTN_TITLE = 'Prism: New Transaction';
var ENTRY_PROMPT_ROW = ' EntryPrompt';
// 300x54 PNG, white on #1D2A45 with a green edge bar. 2.5 KB.
var BTN_PNG_B64 = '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';

function lastCashbookDate_(cb) {
  var last = cb.getLastRow();
  if (last < 2) return null;
  var vals = cb.getRange(1, 1, last, 1).getValues();
  var max = null;
  for (var i = 0; i < vals.length; i++) {
    var v = vals[i][0];
    if (v instanceof Date && (!max || v.getTime() > max.getTime())) max = v;
  }
  return max;
}

// Idempotent: the button is found by its own alt text, so opening the book a
// thousand times leaves one button, and a treasurer who deletes it gets it back.
function ensureEntryButton_(ss) {
  try {
    var cb = ss.getSheetByName('1. Cashbook');
    if (!cb) return;
    // PL-B31: the button sat in column P and was invisible on a laptop. Row 1 is
    // free since the band retired, so it becomes the button's row: cleared,
    // shown, made tall, and frozen with the headings. No new row means none of
    // the writers that start at row 2 shift.
    try {
      var top = cb.getRange(1, 1, 1, 15);
      if (String(cb.getRange('A1').getValue()) !== '') top.clearContent();
      if (cb.isRowHiddenByUser(1)) cb.showRows(1);
      if (cb.getRowHeight(1) < 50) cb.setRowHeight(1, 52);
      if (cb.getFrozenRows() < 2) cb.setFrozenRows(2);
    } catch (eTop) { Logger.log('entry button row: ' + eTop.message); }
    var imgs = cb.getImages();
    var kept = null;
    for (var i = 0; i < imgs.length; i++) {
      var t = '';
      try { t = String(imgs[i].getAltTextTitle()); } catch (eA) { continue; }
      if (t !== BTN_TITLE) continue;
      if (kept) {
        // a second copy from an older release: keep one, drop the rest
        try { imgs[i].remove(); } catch (eR) {}
        continue;
      }
      kept = imgs[i];
    }
    if (kept) {
      // PL-B32: an existing button is MOVED to the top-left, not left where an
      // older release anchored it. Returning early is what left it in column P.
      try { kept.setAnchorCell(cb.getRange(1, 1)); } catch (eM) { Logger.log('entry button move: ' + eM.message); }
      try { kept.assignScript('showSplitTxnWizard'); } catch (eS) {}
      return;
    }
    var blob = Utilities.newBlob(Utilities.base64Decode(BTN_PNG_B64), 'image/png', 'new-transaction.png');
    var img = cb.insertImage(blob, 1, 1);
    img.setAltTextTitle(BTN_TITLE);
    img.setAltTextDescription('Opens the New Transaction form.');
    img.assignScript('showSplitTxnWizard');
  } catch (e) { Logger.log('entry button: ' + e.message); }
}

// Silent unless the book looks untouched: nothing at all, nothing this month, or
// nothing for over a week. The state signature changes only when the book does.
function promptEntryIfDue_(ui, ss, clock) {
  try {
    var cb = ss.getSheetByName('1. Cashbook');
    var settings = ss.getSheetByName('_Settings');
    if (!cb || !settings) return;
    var tz = ss.getSpreadsheetTimeZone();
    var last = lastCashbookDate_(cb);
    // clock is a test seam: the idle branch is only reachable 8+ days into a month,
    // so a real clock makes the suite pass or fail by calendar date.
    var now = clock || new Date();
    var sig = null, why = '';
    if (!last) {
      sig = 'empty';
      why = 'The cashbook has no entries yet.';
    } else {
      var iso = Utilities.formatDate(last, tz, 'yyyy-MM-dd');
      if (Utilities.formatDate(last, tz, 'yyyy-MM') !== Utilities.formatDate(now, tz, 'yyyy-MM')) {
        sig = 'stale:' + iso;
        why = 'The last entry was on ' + Utilities.formatDate(last, tz, 'd MMMM') +
              '. Nothing has been entered for ' + Utilities.formatDate(now, tz, 'MMMM') + ' yet.';
      } else {
        var days = Math.floor((now.getTime() - last.getTime()) / 86400000);
        if (days > 7) {
          sig = 'idle:' + iso;
          why = 'The last entry was on ' + Utilities.formatDate(last, tz, 'd MMMM') + ', ' + days + ' days ago.';
        }
      }
    }
    if (!sig) return;
    var data = settings.getDataRange().getValues();
    var row = -1;
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]) === ENTRY_PROMPT_ROW) { row = i + 1; break; }
    }
    if (row !== -1 && String(settings.getRange(row, 2).getValue()) === sig) return;
    // Record the state BEFORE asking: a "No" is an answer, not an invitation to
    // ask again five seconds later.
    if (row === -1) {
      row = settings.getLastRow() + 1;
      settings.getRange(row, 1).setValue(ENTRY_PROMPT_ROW);
    }
    settings.getRange(row, 2).setValue(sig);
    var res = ui.alert('Add a transaction?', why + '\n\nDo you want to add one now?', ui.ButtonSet.YES_NO);
    if (res === ui.Button.YES) showSplitTxnWizard();
  } catch (e) { Logger.log('entry prompt: ' + e.message); }
}
// ===== end PL-B30 ==========================================================

// ===== PL-B27/PL-B29: entry validation (shared by the New Transaction screen)
// The Split Transaction Wizard is the one door for every entry now, so its
// validator lives here: pure, no sheet access, so a test can pin every refusal.
function parseTxnDate_(s) {
  var t = String(s || '').trim();
  var m = t.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/) || t.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  if (!m) return null;
  var y, mo, d;
  if (m[1].length === 4) { y = +m[1]; mo = +m[2]; d = +m[3]; } else { d = +m[1]; mo = +m[2]; y = +m[3]; }
  var dt = new Date(y, mo - 1, d);
  if (dt.getFullYear() !== y || dt.getMonth() !== mo - 1 || dt.getDate() !== d) return null;
  if (y < 2000 || y > 2100) return null;
  return dt;
}

// Checks a whole entry: the date, the type, the bank, every line, and — the one
// that matters — that the lines add up to what actually reached the bank.
function validateSplitTxn_(data, cfg) {
  cfg = cfg || {};
  data = data || {};
  var errs = [];
  var dt = parseTxnDate_(data.date);
  if (!dt) errs.push('The date is not a real date.');
  var type = String(data.type || '').trim();
  if (type !== 'Receipt' && type !== 'Payment') errs.push('Choose whether this money came in or went out.');
  var bank = String(data.bank || '').trim();
  if (!bank) errs.push('Choose the bank account this went through.');
  else if ((cfg.banks || []).length && cfg.banks.indexOf(bank) === -1) errs.push('"' + bank + '" is not one of the bank accounts.');

  var want = type === 'Receipt' ? (cfg.incomeCats || []) : (cfg.expenseCats || []);
  var items = data.items || [];
  if (!items.length) errs.push('Add at least one line.');
  var sum = 0;
  for (var i = 0; i < items.length; i++) {
    var it = items[i] || {};
    var line = 'Line ' + (i + 1) + ': ';
    var amt = Math.round((Number(it.amt) || 0) * 100) / 100;
    var cat = String(it.cat || '').trim();
    var fund = String(it.fund || '').trim();
    if (!(amt > 0)) errs.push(line + 'the amount must be more than zero.');
    if (!cat) errs.push(line + 'choose a category.');
    else if (want.length && want.indexOf(cat) === -1) {
      errs.push(line + '"' + cat + '" cannot hold money ' + (type === 'Receipt' ? 'in' : 'out') + '. Pick a different category.');
    }
    if (fund && (cfg.funds || []).length && cfg.funds.indexOf(fund) === -1) errs.push(line + '"' + fund + '" is not one of the funds.');
    sum += amt;
  }

  var fee = type === 'Receipt' ? Math.round((Number(data.fee) || 0) * 100) / 100 : 0;
  var total = Math.round((Number(data.total) || 0) * 100) / 100;
  var target = Math.round((total + fee) * 100) / 100;
  if (!(total > 0)) errs.push('Enter the amount that went through the bank.');
  else if (Math.abs(Math.round((sum - target) * 100) / 100) > 0.004) {
    errs.push('The lines add up to ' + fmtSqMoney_(sum) + ' but the bank amount is ' + fmtSqMoney_(target) +
      ', so nothing was posted. Make the lines add up before posting.');
  }
  if (errs.length) return { ok: false, errors: errs, total: target };
  return { ok: true, errors: [], total: target };
}

// ===== PL-B24: Check This Month =============================================
// Is the book's bound script at least `min`? Used to show a menu item only where
// the forwarder that serves it exists.
function wrapperAtLeast_(v, min) {
  var a = String(v || '0').split('.'), b = String(min).split('.');
  for (var i = 0; i < 3; i++) {
    var x = Number(a[i]) || 0, y = Number(b[i]) || 0;
    if (x > y) return true;
    if (x < y) return false;
  }
  return true;
}

// One button a volunteer can press before the committee meeting: it says what
// the month adds up to and names anything a reader of the I&E could not trust.
// The $50 "Donations" gap found by hand on 2026-10-28 is exactly what this
// catches: a category that exists on a row but not in the income list, which the
// I&E silently cannot show.
function auditMonthRows_(rows, cfg) {
  cfg = cfg || {};
  var income = {}, expense = {};
  (cfg.incomeCats || []).forEach(function(c) { income[String(c).trim()] = 1; });
  (cfg.expenseCats || []).forEach(function(c) { expense[String(c).trim()] = 1; });
  var checkCats = !!(cfg.incomeCats || []).length || !!(cfg.expenseCats || []).length;
  var r2 = function(n) { return Math.round(n * 100) / 100; };
  var out = { count: 0, receipts: 0, payments: 0, net: 0, suspense: 0, suspenseCount: 0,
              unknown: [], issues: [] };
  (rows || []).forEach(function(row) {
    var type = String(row[1] || '').trim(), ref = String(row[2] || '').trim();
    var desc = String(row[3] || '').trim(), fund = String(row[4] || '').trim();
    var cat = String(row[5] || '').trim(), bank = String(row[6] || '').trim();
    var rec = Number(row[7]) || 0, pay = Number(row[8]) || 0;
    var tag = ref || desc || 'one row';
    out.count++;
    out.receipts = r2(out.receipts + rec);
    out.payments = r2(out.payments + pay);
    if (!row[0]) out.issues.push(tag + ' has no date.');
    if (!cat) out.issues.push(tag + ' has no category.');
    if (!fund) out.issues.push(tag + ' has no fund.');
    if (!bank) out.issues.push(tag + ' has no bank account.');
    if (rec && pay) out.issues.push(tag + ' has both money in and money out.');
    if (!rec && !pay) out.issues.push(tag + ' has no amount.');
    if (cat && /^suspense/i.test(cat)) {
      out.suspense = r2(out.suspense + rec - pay);
      out.suspenseCount++;
    }
    if (checkCats && cat && !income[cat] && !expense[cat]) {
      out.unknown.push({ tag: tag, cat: cat, amount: r2(rec - pay) });
    }
    if (type === 'Receipt' && cat && expense[cat]) out.issues.push(tag + ' is money in but its category is an expense.');
    if (type === 'Payment' && cat && income[cat]) out.issues.push(tag + ' is money out but its category is income.');
  });
  out.net = r2(out.receipts - out.payments);
  return out;
}

// The book's own categories, for the check above.
function monthCheckConfig_(ss) {
  var cfg = {};
  try {
    var st = readSettings(ss) || {};
    cfg.incomeCats = st.incomeCategories || [];
    cfg.expenseCats = st.expenseCategories || [];
  } catch (e) {}
  return cfg;
}

function checkThisMonth() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var cb = ss.getSheetByName('1. Cashbook');
  if (!cb) { ui.alert('Check This Month', 'The 1. Cashbook sheet is missing, so there is nothing to check.', ui.ButtonSet.OK); return; }
  var tz = Session.getScriptTimeZone();
  var now = new Date();
  var from = new Date(now.getFullYear(), now.getMonth(), 1);
  var to = new Date(now.getFullYear(), now.getMonth() + 1, 0, 23, 59, 59, 999);
  var last = lastCashbookDataRow(cb);
  var rows = [];
  if (last >= 2) {
    cb.getRange(2, 1, last - 1, 9).getValues().forEach(function(r) {
      var d = (r[0] instanceof Date) ? r[0] : new Date(r[0]);
      if (!isNaN(d.getTime()) && d >= from && d <= to) rows.push(r);
    });
  }
  var res = auditMonthRows_(rows, monthCheckConfig_(ss));
  var month = Utilities.formatDate(from, tz, 'MMMM yyyy');
  var money = function(n) { return (n < 0 ? '-$' : '$') + Math.abs(n).toFixed(2); };
  var lines = [month + ': ' + res.count + (res.count === 1 ? ' entry.' : ' entries.'),
               'Money in:   ' + money(res.receipts),
               'Money out:  ' + money(res.payments),
               'Net:        ' + money(res.net)];
  var notes = [];
  if (res.suspenseCount) {
    notes.push(money(Math.abs(res.suspense)) + ' is sitting in ' + SUSPENSE_CATEGORY +
      ' (' + res.suspenseCount + (res.suspenseCount === 1 ? ' entry' : ' entries') +
      '). Clear it with Ledger Tools, Clear Suspense Account.');
  }
  var unknownTotal = 0;
  res.unknown.forEach(function(u) { unknownTotal = Math.round((unknownTotal + u.amount) * 100) / 100; });
  if (res.unknown.length) {
    var names = {};
    res.unknown.forEach(function(u) { names[u.cat] = 1; });
    notes.push(money(Math.abs(unknownTotal)) + ' is in ' + (Object.keys(names).length === 1 ? 'a category' : Object.keys(names).length + ' categories') +
      ' the Income & Expenditure report cannot show (' + Object.keys(names).join(', ') +
      '). Add it to the categories list, or move those rows.');
  }
  res.issues.slice(0, 6).forEach(function(i) { notes.push(i); });
  if (res.issues.length > 6) notes.push('and ' + (res.issues.length - 6) + ' more rows like that.');
  var body = lines.join('\n');
  if (notes.length) {
    body += '\n\n' + notes.length + (notes.length === 1 ? ' thing needs' : ' things need') + ' attention:\n\n• ' + notes.join('\n• ');
  } else {
    body += '\n\nNothing needs attention.';
  }
  ui.alert('Check This Month', body, ui.ButtonSet.OK);
}
// ===== end PL-B24 ===========================================================

// ===== PL-B23: the Suspense clearing screen =================================
// Ric's spec (2026-10-28): "Give the suspense account an edit ability. User can
// go in and change the category where the funds have to go to clear the account.
// Needs to display all entries when clearing."
// The I&E already nets a re-categorised row out of Suspense by formula, so
// clearing is one column write per row: no journals, nothing else to keep in step.
var SUSPENSE_HTML = `<!DOCTYPE html><html><head><base target="_top"><style>
 body{font-family:Arial,Helvetica,sans-serif;font-size:13px;margin:14px;color:#1D2A45}
 h3{margin:0 0 6px;font-size:16px}
 .lead{margin:0 0 12px;color:#374151}
 table{border-collapse:collapse;width:100%}
 th,td{border-bottom:1px solid #E2E8F0;padding:6px 4px;text-align:left;vertical-align:top}
 th{background:#F8FAFC;font-size:11px;letter-spacing:.04em;text-transform:uppercase}
 .amt{text-align:right;white-space:nowrap}
 .btn{background:#1D2A45;color:#fff;border:0;border-radius:4px;padding:8px 14px;cursor:pointer;font-size:13px}
 .btn[disabled]{opacity:.5;cursor:default}
 .msg{margin:12px 0 0;font-weight:bold}
 .ok{color:#2E7D32}.warn{color:#B45309}
 .empty{padding:14px;background:#F1F5F9;border-radius:4px}
 .ref{color:#64748B}
 select{font-size:13px;padding:3px;max-width:230px}
</style></head><body>
<h3>Clear the Suspense account</h3>
<p class="lead" id="lead">Checking the books...</p>
<div id="list"></div>
<p class="msg" id="msg"></p>
<script>
function esc(s){return String(s===null||s===undefined?'':s).replace(/[&<>"]/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c];});}
function money(n){return '$'+(Math.round(n*100)/100).toFixed(2);}
function load(){
  google.script.run.withSuccessHandler(draw).withFailureHandler(function(e){
    document.getElementById('lead').textContent='Could not read the books: '+e.message;
  }).getSuspenseEntries();
}
function draw(d){
  var lead=document.getElementById('lead');
  if(!d.ok){lead.textContent=d.message||'Could not read the books.';return;}
  if(!d.entries.length){
    lead.textContent='';
    document.getElementById('list').innerHTML='<div class="empty">Nothing is waiting to be cleared. The Suspense account is empty.</div>';
    return;
  }
  lead.innerHTML=d.entries.length+(d.entries.length===1?' entry worth ':' entries worth ')+'<b>'+money(d.total)+'</b> is waiting to be put in the right account. Choose an account for each one, then save.';
  var h='<table><tr><th>Date</th><th>What it was</th><th class="amt">Amount</th><th>Put it under</th></tr>';
  d.entries.forEach(function(e){
    h+='<tr><td>'+esc(e.date)+'</td><td>'+esc(e.desc)+(e.ref?'<br><span class="ref">'+esc(e.ref)+'</span>':'')+'</td>'+
       '<td class="amt">'+money(e.amount)+'</td><td><select data-row="'+e.row+'"><option value="">(leave it for now)</option>';
    d.categories.forEach(function(c){h+='<option value="'+esc(c)+'">'+esc(c)+'</option>';});
    h+='</select></td></tr>';
  });
  h+='</table><p><button class="btn" id="save" onclick="save()">Save these choices</button></p>';
  document.getElementById('list').innerHTML=h;
}
function save(){
  var picks={}, n=0;
  document.querySelectorAll('select[data-row]').forEach(function(sel){
    if(sel.value){picks[sel.getAttribute('data-row')]=sel.value;n++;}
  });
  var msg=document.getElementById('msg');
  if(!n){msg.className='msg warn';msg.textContent='Choose an account for at least one entry first.';return;}
  var b=document.getElementById('save'); if(b) b.disabled=true;
  msg.className='msg'; msg.textContent='Saving...';
  google.script.run.withSuccessHandler(function(r){
    msg.className='msg '+(r.ok?'ok':'warn');
    msg.textContent=r.message||'';
    if(r.ok) load(); else { var b2=document.getElementById('save'); if(b2) b2.disabled=false; }
  }).withFailureHandler(function(e){
    var b3=document.getElementById('save'); if(b3) b3.disabled=false;
    msg.className='msg warn'; msg.textContent='Could not save: '+e.message;
  }).applySuspenseClearing(picks);
}
load();
</script></body></html>`;

// Pure: decide what the clearing screen writes. A row that is no longer in
// Suspense is skipped, never overwritten: the books may have moved since the list
// was drawn.
function planSuspenseClearing_(current, picks, validCats) {
  var valid = {};
  (validCats || []).forEach(function(c) { valid[String(c).trim()] = true; });
  var writes = [], skipped = [], errors = [];
  Object.keys(picks || {}).forEach(function(row) {
    var cat = String(picks[row] || '').trim();
    if (!cat) return;
    if (/^suspense/i.test(cat)) { errors.push('Row ' + row + ': pick a real account, not Suspense itself.'); return; }
    if (!valid[cat]) { errors.push('Row ' + row + ': ' + cat + ' is not one of the income categories.'); return; }
    if (!/^suspense/i.test(String((current || {})[row] || '').trim())) { skipped.push(Number(row)); return; }
    writes.push({ row: Number(row), cat: cat });
  });
  return { writes: writes, skipped: skipped, errors: errors };
}

function suspenseDate_(v) {
  if (!v) return '';
  var d = (v instanceof Date) ? v : new Date(v);
  if (isNaN(d.getTime())) return String(v);
  try { return Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd/MM/yyyy'); } catch (e) { return String(v); }
}

// Every row still sitting in Suspense, plus the accounts it could move to.
function getSuspenseEntries() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var cb = ss.getSheetByName('1. Cashbook');
  if (!cb) return { ok: false, message: 'The cashbook sheet is missing.' };
  var last = lastCashbookDataRow(cb);
  var entries = [], total = 0;
  if (last >= 2) {
    cb.getRange(2, 1, last - 1, 9).getValues().forEach(function(r, i) {
      if (!/^suspense/i.test(String(r[6] || '').trim())) return;
      var amt = Math.round(((Number(r[8]) || 0) - (Number(r[9]) || 0)) * 100) / 100;
      total = Math.round((total + amt) * 100) / 100;
      entries.push({ row: i + 2, date: suspenseDate_(r[0]), desc: String(r[4] || ''),
                     ref: String(r[3] || ''), amount: amt });
    });
  }
  var lists = ss.getSheetByName('_Lists');
  var cats = lists ? lists.getRange(2, 2, 99, 1).getValues().flat().filter(function(v) { return String(v).trim(); }).map(String) : [];
  return { ok: true, total: total, entries: entries,
           categories: cats.filter(function(c) { return !/^suspense/i.test(c); }) };
}

function openSuspenseClearing() {
  var ui = SpreadsheetApp.getUi();
  try {
    ui.showModalDialog(HtmlService.createHtmlOutput(SUSPENSE_HTML), 'Clear the Suspense account');
  } catch (err) {
    ui.alert('Could not open the clearing screen', err.message, ui.ButtonSet.OK);
  }
}

// Write the treasurer's choices. Column G only; the I&E follows by formula.
function applySuspenseClearing(picks) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var cb = ss.getSheetByName('1. Cashbook');
  if (!cb) return { ok: false, message: 'The cashbook sheet is missing.' };
  var rows = Object.keys(picks || {});
  if (!rows.length) return { ok: false, message: 'Nothing was chosen, so nothing was saved.' };
  var current = {};
  rows.forEach(function(r) { current[r] = String(cb.getRange(Number(r), 7).getValue() || ''); });
  var lists = ss.getSheetByName('_Lists');
  var cats = lists ? lists.getRange(2, 2, 99, 1).getValues().flat().filter(function(v) { return String(v).trim(); }).map(String) : [];
  var plan = planSuspenseClearing_(current, picks, cats);
  if (plan.errors.length) return { ok: false, message: plan.errors.join(' ') };
  plan.writes.forEach(function(w) { cb.getRange(w.row, 7).setValue(w.cat); });
  SpreadsheetApp.flush();
  var left = getSuspenseEntries();
  var msg = plan.writes.length + (plan.writes.length === 1 ? ' entry cleared.' : ' entries cleared.');
  if (plan.skipped.length) msg += ' ' + plan.skipped.length + ' had already been moved and were left alone.';
  msg += left.total > 0
    ? ' ' + fmtSqMoney_(left.total) + ' is still in Suspense.'
    : ' The Suspense account is empty.';
  return { ok: true, changed: plan.writes.length, skipped: plan.skipped.length, remaining: left.total, message: msg };
}
// ===== end PL-B23 ==========================================================

// True last data row of the cashbook, via column A — the ARRAYFORMULA columns (B/K/N)
// output "" down to row 1000, so getLastRow() lies (PL-871-001: imports/splits were
// landing at ~row 1001, invisible and outside the $2:$1000 SUMIFS ranges).
function lastCashbookDataRow(cb) {
  // PL-8118-002: derive the window from the heading row (PL-8117-001 fixed the
  // same hardcoded assumption in the sorter). Reading rows 2..1000 while the
  // data area runs 3..1001 left the final row invisible, so on a full book an
  // import appended one row too early and overwrote real data.
  var first = cashbookFirstDataRow_(cb);
  var colA = cb.getRange(first, 1, 1002 - first, 1).getValues().flat();
  var last = first - 1;
  for (var i = 0; i < colA.length; i++) { if (colA[i] !== '' && colA[i] !== null) last = i + first; }
  return last;
}

// ============================================================
//  PL-896-002: CHRONOLOGICAL CASHBOOK WITH MONTH BLOCKS (PL-B06)
//  The cashbook reads newest month first: a bold month title row
//  ("— September 2026 —"), then that month's rows ascending by
//  date; previous months below; undated/incomplete rows sink to
//  the bottom. Title rows carry text ONLY in column D (Ref No) —
//  nothing reads D — with A/E/I/J empty, so SUMIFS, the B/K/N
//  ARRAYFORMULAs (keyed on A), the migration validRows filter
//  (A date or E text), restoreFromBackup's filter and the
//  category-usage harvester all skip them by construction.
//  Pure core (orderMonthBlocks_) is Node-testable.
// ============================================================

var CB_TITLE_RE_ = /^— .+ —$/;

// items: [{key: 'YYYY-MM' | null, t: <epoch ms for stable asc sort>, vals: <10 cols C..J,L..M>}]
// Returns {keys: [YYYY-MM newest first], byMonth: {key: [items asc]}, undated: [items]}.
function orderMonthBlocks_(items) {
  var dated = items.filter(function(it) { return it.key; });
  var undated = items.filter(function(it) { return !it.key; });
  var byMonth = {};
  dated.forEach(function(it) { (byMonth[it.key] = byMonth[it.key] || []).push(it); });
  var keys = Object.keys(byMonth).sort().reverse();
  keys.forEach(function(k) { byMonth[k].sort(function(a, b) { return a.t - b.t; }); });
  return { keys: keys, byMonth: byMonth, undated: undated };
}

// Re-lay the cashbook into month blocks. Silent when called from the
// import/split/migration paths; the menu entry (sortCashbookByDate)
// adds the toast. Never throws past validation — a failed sort must
// never lose data, so it validates BEFORE the first write.
// PL-897-006: ATOMIC + VALUE-FAITHFUL. Field report (2026-09-29): "sorting
// the dates chronologically, but it isn't taking the rest of the row with
// it". The 8.9.6 design had two holes: (1) THREE separate band writes
// (A | C..J | L..M) — a mid-write failure leaves A sorted while the data
// bands stay put, and the auto-sort paths swallow errors; (2) static values
// living in B/K/N (typed by hand or carried by migration) never travelled
// because those columns were skipped by design. Now: ONE read of A..N
// (values + formulas), ONE write. A column containing ANY formula is
// formula-driven: formula cells keep their formula; the spill cells of an
// ARRAYFORMULA are written back as '' so the array re-spills; only fully
// static columns' values move with their row. In a standard build B (Txn ID)
// and K (Net) are row-2 array formulas — they stay put and recalculate.
// PL-8117-001: DERIVE the first data row — never hardcode it.
// The sorter was written when row 1 was the heading row and row 2 the first
// transaction. The PL-898-030 nav band then inserted a row above every tab,
// so the headings moved to row 2 and the data to row 3, while the sorter kept
// reading from row 2. In a live book that made it read the HEADINGS as an
// undated transaction and write the month bands straight over them: the
// treasurer lost the column headings, the B/K/N ARRAYFORMULAs (the array
// census looks for the formula in the FIRST row it reads, so one row off and
// it writes the spill values as static text) and therefore every new row's
// Txn ID and Net. Find the heading row by its own label.
function cashbookFirstDataRow_(cb) {
  var probe;
  try { probe = cb.getRange(1, 1, 4, 1).getValues(); } catch (eP) { return 3; }
  for (var i = 0; i < probe.length; i++) {
    if (String(probe[i][0]).trim() === 'Date') return i + 2;
  }
  return 3;   // healed geometry: row 1 nav band, row 2 headings, row 3 data
}

// ============================================================
//  CASHBOOK SHAPE HEAL (PL-8117-002)
//  The headings row and the three ARRAYFORMULAs are the two things a
//  volunteer cannot put back by hand. A book that lost them shows no
//  column labels and a blank Txn ID / Net on every new entry. Both are
//  rebuilt from the same text the builder writes, compare-and-set style,
//  so a healthy book pays two reads and returns untouched.
// ============================================================
var CB_HEADERS_ = ['Date','Txn ID','Type','Ref No','Description','Fund','Category','Bank Account','Receipt $','Payment $','Net','Receipt Attached?','Notes','Check'];
var CB_ARR_B_ = '=ARRAYFORMULA(IF(A3:A1001="","","TX-"&TEXT(ROW(A3:A1001)-2,"0000")))';
var CB_ARR_K_ = '=ARRAYFORMULA(IF(A3:A1001="","",IFERROR(N(I3:I1001)-N(J3:J1001),0)))';
var CB_ARR_N_ = '=ARRAYFORMULA(IF(A3:A1001="","",IF((I3:I1001="")*(J3:J1001=""),"Missing Amount",IF((I3:I1001<>"")*(J3:J1001<>""),"Both Receipt & Payment Filled","OK"))))';

// '— October 2026 —' — the band label. Must stay byte-identical to the text
// sortCashbookChronologically writes, or a row never recognises its own block.
function cashbookMonthLabel_(d, tz) {
  return '— ' + Utilities.formatDate(d, tz, 'MMMM yyyy') + ' —';
}

// The month label of the nearest band above `row` ('' when there is none).
function cashbookBandAbove_(cb, row) {
  if (row <= 3) return '';
  var col;
  try { col = cb.getRange(3, 4, row - 3, 1).getValues(); } catch (e) { return ''; }
  for (var i = col.length - 1; i >= 0; i--) {
    var t = String(col[i][0] || '').trim();
    if (CB_TITLE_RE_.test(t)) return t;
  }
  return '';
}

function ensureCashbookShape_(ss) {
  var cb = ss.getSheetByName('1. Cashbook');
  if (!cb) return false;
  var repaired = false;
  // 1. Headings. Signature is the label in A2: the sort that read the heading
  //    row as a transaction blanked column A and put a month band in row 2.
  var a2 = '';
  try { a2 = String(cb.getRange(2, 1).getValue()).trim(); } catch (eA) { return false; }
  if (a2 !== 'Date') {
    try {
      cb.getRange(2, 1, 1, CB_HEADERS_.length).setValues([CB_HEADERS_]);
      cb.getRange(2, 1, 1, CB_HEADERS_.length).setFontWeight('bold').setBackground('#2F3542')
        .setFontColor('#FFFFFF').setFontSize(11).setHorizontalAlignment('left');
      repaired = true;
    } catch (eH) { return false; }
  }
  // 2. The three ARRAYFORMULAs. Clear the whole column first: a stored static
  //    value in a spill cell blocks the array ("Array result was not expanded"),
  //    which is how a sorted book ends up with TX text above a broken grid.
  var wanted = [[3, 2, CB_ARR_B_], [3, 11, CB_ARR_K_], [3, 14, CB_ARR_N_]];
  wanted.forEach(function(w) {
    try {
      if (cb.getRange(w[0], w[1]).getFormula() === w[2]) return;
      cb.getRange(w[0], w[1], 999, 1).clearContent();
      cb.getRange(w[0], w[1]).setFormula(w[2]);
      repaired = true;
    } catch (eF) {
      if (typeof Logger !== 'undefined') Logger.log('cashbook shape col ' + w[1] + ': ' + eF.message);
    }
  });
  // 3. Frozen band + headings. A volunteer scrolls a 1000-row book; the labels
  //    have to stay on screen or every column has to be remembered.
  try { if (cb.getFrozenRows() < 2) { cb.setFrozenRows(2); repaired = true; } } catch (eR) {}
  // 4. Re-lay the month blocks when the headings had to come back: writing them
  //    over row 2 destroys whatever band was sitting there.
  if (repaired) {
    try { sortCashbookChronologically(ss); } catch (eS) {
      if (typeof Logger !== 'undefined') Logger.log('cashbook shape sort: ' + eS.message);
    }
  }
  return repaired;
}

// PL-8117-003: sort the moment a FINISHED entry lands outside its month block.
// A new entry always appends BELOW the oldest block, so without this every entry
// needs a remembered menu click to reach its month. The completeness gate is
// what makes an automatic move safe: date, description, category, bank and an
// amount all present means the volunteer has finished the row, so it cannot
// move out from under someone still typing into it.
function autoSortCashbookAfterEdit_(ss, cb, editRow, editRows) {
  if (!cb || editRows !== 1 || editRow < 3) return null;
  var tz = ss.getSpreadsheetTimeZone();
  var r;
  try { r = cb.getRange(editRow, 1, 1, 13).getValues()[0]; } catch (eR) { return null; }
  var date = r[0];
  if (!(date instanceof Date) || isNaN(date.getTime())) return null;
  var desc = String(r[4] || '').trim(), cat = String(r[6] || '').trim(),
      bank = String(r[7] || '').trim(), amt = (Number(r[8]) || 0) + (Number(r[9]) || 0);
  if (!desc || !cat || !bank || !amt) return null;
  var label = cashbookMonthLabel_(date, tz);
  if (cashbookBandAbove_(cb, editRow) === label) return null;   // already home
  var isNewMonth = true;
  try {
    isNewMonth = !cb.getRange(3, 4, 999, 1).getValues().some(function(b) {
      return String(b[0] || '').trim() === label;
    });
  } catch (eK) {}
  var res = sortCashbookChronologically(ss);
  if (res && res.ok && isNewMonth) {
    try {
      ss.toast(Utilities.formatDate(date, tz, 'MMMM yyyy') + ' block created at the top of the book.',
        '↕️ Cashbook Sorted', 6);
    } catch (eT) {}
  }
  return res;
}

function sortCashbookChronologically(ss) {
  var cb = ss.getSheetByName('1. Cashbook');
  if (!cb) return { ok: false, error: 'no cashbook' };
  var tz = ss.getSpreadsheetTimeZone();
  var MAXR = 999;   // 999 value rows from FIRST — the A3:A1001 ceiling every
                    // SUMIFS range and the three ARRAYFORMULAs share
  var WIDTH = 14;   // A..N in ONE read; written as contiguous non-array runs
  var FIRST = cashbookFirstDataRow_(cb);
  var vals = cb.getRange(FIRST, 1, MAXR, WIDTH).getValues();
  var fmls = cb.getRange(FIRST, 1, MAXR, WIDTH).getFormulas();
  // PL-897-006: per-column formula census. A column with exactly one formula,
  // in the first data row, is ARRAY-DRIVEN (B Txn ID / K Net / N Check in a
  // standard build) — it must NOT be written: the array keeps spilling and
  // recalculates over the re-laid rows. Every other column is written, so
  // static values AND per-row formulas travel with their row.
  var colIsArray = [];
  for (var c = 0; c < WIDTH; c++) {
    var fCount = 0, fRow = -1;
    for (var r = 0; r < MAXR; r++) { if (fmls[r][c] !== '') { fCount++; fRow = r; } }
    colIsArray[c] = (fCount === 1 && fRow === 0);
  }
  var items = [];
  var lastContent = -1;   // highest read row that carries content or a band
  for (var i = 0; i < MAXR; i++) {
    var a = vals[i][0];
    var isTitle = CB_TITLE_RE_.test(String(vals[i][3] || '').trim());  // title: text in col D only
    // PL-897-006: spill VALUES in array columns (B/K/N display down every
    // empty row) are NOT row content — else every row becomes phantom
    // "undated". Per-row formulas count; array columns never do.
    var hasContent = vals[i].some(function(v, ci) {
      if (colIsArray[ci]) return false;
      if (fmls[i][ci] !== '') return true;
      return v !== '' && v !== null;
    });
    if (isTitle) lastContent = i;
    if (a instanceof Date && !isNaN(a.getTime())) {
      lastContent = i;
      items.push({ t: a.getTime(), key: Utilities.formatDate(a, tz, 'yyyy-MM'),
                   date: normalizeDateOnly(a), vals: vals[i], fml: fmls[i] });
    } else if (hasContent && !isTitle) {
      lastContent = i;
      items.push({ t: Infinity, key: null, date: null, vals: vals[i], fml: fmls[i] });  // undated → bottom
    }
  }
  var plan = orderMonthBlocks_(items);
  var outVals = [], titleRows = [];
  function titleLabel(k) {
    var p = k.split('-');
    return '— ' + Utilities.formatDate(new Date(+p[0], +p[1] - 1, 1), tz, 'MMMM yyyy') + ' —';
  }
  function outRow(it, forTitle) {
    var row = [];
    for (var c = 0; c < WIDTH; c++) {
      // Title rows: text ONLY in column D (Ref No) — the one column no
      // consumer reads (SUMIFS, migration verify filter, restore filter).
      if (forTitle) { row.push(c === 3 ? it : ''); continue; }
      if (c === 0) { row.push(it.date || ''); continue; }              // normalised date
      if (colIsArray[c]) { row.push(''); continue; }                   // array col: never written
      if (it.fml[c] !== '') { row.push(it.fml[c]); continue; }         // per-row formula travels
      row.push(it.vals[c]);                                            // static value travels
    }
    return row;
  }
  plan.keys.forEach(function(k) {
    titleRows.push(outVals.length);
    outVals.push(outRow(titleLabel(k), true));
    plan.byMonth[k].forEach(function(it) { outVals.push(outRow(it, false)); });
  });
  plan.undated.forEach(function(it) { outVals.push(outRow(it, false)); });
  if (outVals.length > MAXR) return { ok: false, error: 'over ' + MAXR + ' rows — review the row budget' };
  // Write only the span that carries content, and clear the tail down to the
  // last previously-used row. Writing all 999 rows on every sort is what made
  // an on-entry auto-sort too slow for a volunteer to live with.
  var writeRows = Math.max(outVals.length, lastContent + 1, 1);
  var pad = [];
  for (var p = 0; p < WIDTH; p++) pad.push('');
  while (outVals.length < writeRows) { outVals.push(pad.slice()); }
  // PL-897-006: write contiguous RUNS of non-array columns. When no column
  // is array-driven this is ONE atomic A..N write; with arrays present the
  // runs leave those columns untouched (spill re-computes). All runs fire
  // back-to-back on data read in the same call — no user-visible partial state.
  var runs = [];
  for (var wc = 0; wc < WIDTH; wc++) {
    if (colIsArray[wc]) continue;
    var last = runs[runs.length - 1];
    if (last && wc === last.c0 + last.n) last.n++;
    else runs.push({ c0: wc, n: 1 });
  }
  runs.forEach(function(run) {
    var runVals = outVals.map(function(row) { return row.slice(run.c0, run.c0 + run.n); });
    cb.getRange(FIRST, 1 + run.c0, writeRows, run.n).setValues(runVals);
  });
  // Styling: reset weights/fills on the value area (number formats untouched),
  // then band the title rows. Old title styling is removed by the reset.
  // Never from row 2 — that is the heading row and its dark fill is a property
  // of the sheet, not of the data.
  cb.getRange(FIRST, 1, writeRows, WIDTH).setFontWeight('normal').setBackground(null);
  titleRows.forEach(function(idx) {
    cb.getRange(FIRST + idx, 1, 1, WIDTH).setFontWeight('bold').setBackground('#EAEEF3');
  });
  return { ok: true, months: plan.keys.length, txns: items.length - plan.undated.length, undated: plan.undated.length };
}

// Menu entry — needs the wrapper forwarder (wrapper 8.7.4+).
function sortCashbookByDate() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var r = sortCashbookChronologically(ss);
  if (r && r.ok) ss.toast(r.months + ' month block(s), ' + r.txns + ' transaction row(s)' + (r.undated ? ', ' + r.undated + ' undated at the bottom' : '') + '.', '↕️ Cashbook Sorted', 6);
  else if (r) ss.toast(r.error || 'Sort failed.', '↕️ Cashbook Sort', 6);
}

// Persist the Square→ledger category mapping in _Settings ('Square Category Map', JSON).
function saveSquareMapping(ss, map) {
  var settings = ss.getSheetByName('_Settings');
  if (!settings) return;
  var data = settings.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === 'Square Category Map') { settings.getRange(i + 1, 2).setValue(JSON.stringify(map)); return; }
  }
  settings.getRange(data.length + 1, 1, 1, 2).setValues([['Square Category Map', JSON.stringify(map)]]);
}

// ============================================================
//  SQUARE IMPORT LOG (PL-873-008)
//  Once the import dialog closes, the report is gone — treasurers
//  could not re-check what was imported, skipped or refused. Every
//  confirm now writes a hidden _SquareImportLog sheet: one header
//  row per import (timestamp, bank, rows written/verified, the
//  full report) plus one detail row per BANKING EVENT (banked vs
//  Square cash, variance) so past imports can be re-checked line
//  by line. The dialog's history panel reads it back.
// ============================================================

function ensureSquareImportLog(ss) {
  var log = ss.getSheetByName('_SquareImportLog');
  if (!log) {
    log = ss.insertSheet('_SquareImportLog');
    // PL-8118-001: EACH cosmetic step owns its own try/catch. One unguarded
    // throw in here (column widths, frozen row) aborted the log write in the
    // caller, whose catch was silent: the import reported success and logged
    // nothing, so a treasurer checking the log tab saw an empty sheet and
    // concluded the import had done nothing at all.
    try {
      log.getRange(1, 1, 1, 8).setValues([['Imported At','Bank Account','Rows Written','Rows Verified','Report','Import ID','Row Type','Detail']]);
      log.getRange(1, 1, 1, 8).setFontWeight('bold').setBackground('#EAEEF3');
    } catch (eHdr) { if (typeof Logger !== 'undefined') Logger.log('square log header: ' + eHdr.message); }
    try { log.setFrozenRows(1); } catch (eFrz) {}
    try { log.setColumnWidths(1, 8, [160, 140, 100, 100, 420, 130, 90, 420]); } catch (eW) {}
  }
  return log;
}

// Persist one import. result: the squareImportConfirm return value;
// cashVariances: [{bankedOn, dayCount, squareTotal, bankedTotal, variance}].
function logSquareImport(ss, result, cashVariances, bank) {
  // PL-8118-001: returns {importId, error}. The failure is REPORTED to the
  // dialog instead of being swallowed, because "logged" is the only promise
  // this tab makes: an empty log with no message reads as a failed import.
  var log, ts = new Date();
  try {
    log = ensureSquareImportLog(ss);
  } catch (eOpen) {
    Logger.log('square log tab: ' + eOpen.message);
    return { importId: '', error: 'could not open the log tab (' + eOpen.message + ')' };
  }
  var importId = '';
  try {
    importId = 'SQI-' + Utilities.formatDate(ts, ss.getSpreadsheetTimeZone(), 'yyyyMMdd-HHmmss');
    var out = [[
      ts, bank || '', result.rowsWritten || 0, result.rowsFound || 0,
      (result.report || []).join('\n'), importId, 'IMPORT', ''
    ]];
    (cashVariances || []).forEach(function(v) {
      out.push([
        ts, bank || '', '', '',
        'Banking event ' + v.bankedOn + ': ' + v.dayCount + ' sale day(s), Square cash $' +
          v.squareTotal.toFixed(2) + ', banked $' + v.bankedTotal.toFixed(2) +
          (Math.abs(v.variance) < 0.005 ? ' — matches' : (v.variance < 0 ? ' — SHORT $' : ' — OVER $') + Math.abs(v.variance).toFixed(2)),
        importId, 'BANKING', v.bankedOn
      ]);
    });
    // ONE write for the whole import, so a mid-way throw cannot leave a
    // half-written history. Data first; cosmetics never gate it.
    log.getRange(log.getLastRow() + 1, 1, out.length, 8).setValues(out);
    SpreadsheetApp.flush();
  } catch (eWrite) {
    Logger.log('square log write: ' + eWrite.message);
    return { importId: '', error: eWrite.message };
  }
  try { if (!log.isSheetHidden()) log.hideSheet(); } catch (eHide) {}
  return { importId: importId, error: '' };
}

// Read back the most recent imports for the dialog's history panel.
// Returns [{importId, ts, bank, rowsWritten, reportLines, banking:[{date,square,banked,variance}]}]
function getSquareImportHistory(limit) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var log = ss.getSheetByName('_SquareImportLog');
  if (!log) return [];
  limit = limit || 10;
  var data = log.getDataRange().getValues();
  var tz = ss.getSpreadsheetTimeZone();
  var imports = {}, order = [];
  for (var i = 1; i < data.length; i++) {
    var id = String(data[i][5] || '');
    if (!id) continue;
    if (!imports[id]) {
      imports[id] = { importId: id, ts: Utilities.formatDate(new Date(data[i][0]), tz, 'yyyy-MM-dd HH:mm'), bank: data[i][1], rowsWritten: data[i][2],
                      reportLines: String(data[i][4] || '').split('\n').filter(Boolean), banking: [] };
      order.push(id);
    }
    if (String(data[i][6]) === 'BANKING' && data[i][7]) imports[id].banking.push(String(data[i][7]));
  }
  return order.slice(-limit).reverse().map(function(id) { return imports[id]; });
}

// ============================================================
//  BANK ACCOUNT MANAGEMENT (restored from v5)
// ============================================================

function addBankAccount() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var lists = ss.getSheetByName('_Lists');
  if (!lists) { ui.alert('Error: _Lists sheet not found.'); return; }
  var resp = ui.prompt('Add Bank Account', 'Enter a label for the new bank account:', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  var label = (resp.getResponseText() || '').trim();
  if (!label) { ui.alert('Label is required.'); return; }
  resp = ui.prompt('Add Bank Account', 'Enter the BSB for "' + label + '" (6 digits):', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  var bsb = (resp.getResponseText() || '').trim();
  resp = ui.prompt('Add Bank Account', 'Enter the account number for "' + label + '":', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  var acct = (resp.getResponseText() || '').trim();
  var labelRow = 2;
  while (lists.getRange(labelRow, 4).getValue()) labelRow++;
  var detailRow = 2;
  while (lists.getRange(detailRow, 6).getValue()) detailRow++;
  lists.getRange(labelRow, 4).setValue(label);
  lists.getRange(detailRow, 6, 1, 3).setValues([[label, bsb, acct]]);
  ss.setNamedRange('Bank', lists.getRange(2, 4, 99, 1));
  var cashbook = ss.getSheetByName('1. Cashbook');
  if (cashbook) {
    var ruleBank = SpreadsheetApp.newDataValidation().requireValueInRange(ss.getRangeByName('Bank'), true).setAllowInvalid(true).build();
    cashbook.getRange(2, 8, 999, 1).setDataValidation(ruleBank);
  }
  syncReconColumnsIfColumnar(ss);  // PL-873-007: new bank gets its own recon column
  refreshValidationCache();
  ui.alert('Bank Account Added', label + ' has been added.', ui.ButtonSet.OK);
}

function removeBankAccount() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var lists = ss.getSheetByName('_Lists');
  var cashbook = ss.getSheetByName('1. Cashbook');
  if (!lists || !cashbook) { ui.alert('Error: Required sheets not found.'); return; }
  var bankRange = ss.getRangeByName('Bank');
  var banks = bankRange.getValues().flat().filter(function(v) { return String(v).trim(); });
  if (banks.length <= 1) { ui.alert('Cannot Remove', 'You must have at least one bank account.', ui.ButtonSet.OK); return; }
  var bankList = 'Select a bank account to remove (enter the number):\n\n';
  banks.forEach(function(b, i) { bankList += (i + 1) + '. ' + b + '\n'; });
  var resp = ui.prompt('Remove Bank Account', bankList, ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  var idx = parseInt(resp.getResponseText(), 10) - 1;
  if (isNaN(idx) || idx < 0 || idx >= banks.length) { ui.alert('Invalid selection.'); return; }
  var bankToRemove = banks[idx];
  var receipts = cashbook.getRange(2, 9, 999, 1).getValues();
  var payments = cashbook.getRange(2, 10, 999, 1).getValues();
  var bankCol = cashbook.getRange(2, 8, 999, 1).getValues();
  var balance = 0;
  for (var i = 0; i < bankCol.length; i++) {
    if (bankCol[i][0] === bankToRemove) balance += (receipts[i][0] || 0) - (payments[i][0] || 0);
  }
  if (Math.abs(balance) > 0.01) {
    ui.alert('Cannot Remove', 'The balance of "' + bankToRemove + '" is $' + balance.toFixed(2) + '.\nFunds must be transferred and recorded first.', ui.ButtonSet.OK);
    return;
  }
  var confirm = ui.alert('Confirm Removal', 'Remove bank account "' + bankToRemove + '"?\n\nBalance: $0.00\nA snapshot archive will be created first.', ui.ButtonSet.YES_NO);
  if (confirm !== ui.Button.YES) return;
  try { archiveLedgerToDrive(); } catch (e) {}
  var closedRow = 2; // v8.6: Closed Banks moved from col J(10) to col I(9) — PL-860-003
  while (lists.getRange(closedRow, 9).getValue()) closedRow++;
  lists.getRange(closedRow, 9).setValue(bankToRemove);
  var maxRows = 100;
  var allLabels = lists.getRange(2, 4, maxRows, 1).getValues().filter(function(v) { return v[0]; });
  allLabels.splice(idx, 1);
  lists.getRange(2, 4, maxRows, 1).clearContent();
  lists.getRange(2, 4, allLabels.length, 1).setValues(allLabels);
  var allDetails = lists.getRange(2, 6, maxRows, 3).getValues().filter(function(v) { return v[0]; });
  allDetails.splice(idx, 1);
  lists.getRange(2, 6, maxRows, 3).clearContent();
  lists.getRange(2, 6, allDetails.length, 3).setValues(allDetails);
  ss.setNamedRange('Bank', lists.getRange(2, 4, 99, 1));
  var ruleBank = SpreadsheetApp.newDataValidation().requireValueInRange(ss.getRangeByName('Bank'), true).setAllowInvalid(true).build();
  cashbook.getRange(2, 8, 999, 1).setDataValidation(ruleBank);
  var rec = ss.getSheetByName('2. Bank Reconciliation');
  if (rec && rec.getRange('A5').getValue() !== 'Statement Period →') rec.getRange('B5').setDataValidation(ruleBank);  // legacy dropdown only
  syncReconColumnsIfColumnar(ss);  // PL-873-007: dropped bank's column removed, others' state kept
  refreshValidationCache();
  ui.alert('Bank Account Removed', '"' + bankToRemove + '" has been removed.\nArchive snapshot saved.', ui.ButtonSet.OK);
}

// ============================================================
//  UTILITIES & ONEDIT
// ============================================================

function goToCategories() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var listsSheet = ss.getSheetByName('_Lists');
  if (listsSheet) {
    listsSheet.activate();
    listsSheet.getRange('B1').activate();
    ss.toast('One category list (Column B): Income block on top, Expense block below. Use Ledger Tools → Add Category to add entries — never type directly here.', 'Manage Categories', 8);
  }
}

// PL-860-005: guided category entry — keeps blocks, types and sort order intact
function addCategory() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var lists = ss.getSheetByName('_Lists');
  if (!lists) return;
  var nameResp = ui.prompt('Add Category', 'Category name:', ui.ButtonSet.OK_CANCEL);
  if (nameResp.getSelectedButton() !== ui.Button.OK) return;
  var name = nameResp.getResponseText().trim();
  if (!name) return;
  var typeResp = ui.prompt('Add Category', 'Type for "' + name + '" — enter INCOME or EXPENSE:', ui.ButtonSet.OK_CANCEL);
  if (typeResp.getSelectedButton() !== ui.Button.OK) return;
  var type = /^i/i.test(typeResp.getResponseText().trim()) ? 'Income' : 'Expense';
  // Duplicate check
  var existing = lists.getRange(2, 2, 99, 1).getValues().flat().filter(Boolean).map(String);
  if (existing.indexOf(name) !== -1) { ui.alert('"' + name + '" already exists.'); return; }
  var err = addCategoryToLists(ss, name, type);
  if (err) { ui.alert(err); return; }
  ss.toast('"' + name + '" added to ' + type + ' categories.', 'Added', 5);
}

// PL-871-003: shared category insertion (menu Add Category + Square import preview).
// Returns null on success, or an error string.
function addCategoryToLists(ss, name, type) {
  var lists = ss.getSheetByName('_Lists');
  if (!lists) return 'Error: _Lists sheet not found';
  name = String(name || '').trim();
  if (!name) return 'Error: category name is empty';
  type = /^i/i.test(String(type || '')) ? 'Income' : 'Expense';
  var existing = lists.getRange(2, 2, 99, 1).getValues().flat().filter(Boolean).map(String);
  if (existing.indexOf(name) !== -1) return '"' + name + '" already exists';
  var types = lists.getRange(2, 3, 99, 1).getValues().flat();
  var insertAt = 2;
  for (var i = 0; i < types.length; i++) { if (types[i] === type) insertAt = i + 3; }
  lists.insertRowBefore(insertAt);
  lists.getRange(insertAt, 2, 1, 2).setValues([[name, type]]);
  sortCategoriesByType(true);
  refreshValidationCache();
  return null;
}

// Called from the Square import preview's inline "+ New" button.
function squareAddCategory(p) {
  var err = addCategoryToLists(SpreadsheetApp.getActiveSpreadsheet(), p.name, p.type);
  return { error: err, name: String(p.name || '').trim(),
           type: /^i/i.test(String(p.type || '')) ? 'Income' : 'Expense' };
}

function sortCategoriesByType(silent) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var lists = ss.getSheetByName('_Lists');
  if (!lists) return;
  var data = lists.getRange(2, 2, 99, 2).getValues();
  var inc = [], exp = [], untyped = [];
  data.forEach(function(r) {
    var n = r[0] ? String(r[0]).trim() : '';
    if (!n) return;
    var t = r[1] ? String(r[1]).trim() : '';
    if (t === 'Income') inc.push(n);
    else if (t === 'Expense') exp.push(n);
    else untyped.push(n);
  });
  // Untyped entries default to Expense (same rule as migration classification)
  var rows = inc.sort().map(function(c) { return [c, 'Income']; })
    .concat(exp.concat(untyped).sort().map(function(c) { return [c, 'Expense']; }));
  lists.getRange(2, 2, 99, 2).clearContent();
  if (rows.length) lists.getRange(2, 2, rows.length, 2).setValues(rows);
  if (!silent) {
    ss.toast(untyped.length ? 'Sorted. ' + untyped.length + ' untyped categories defaulted to Expense — fix via Add Category if needed.'
                            : 'Categories sorted.', 'Categories', 6);
  }
}

// PL-861-001: accepts an explicit target spreadsheet. During upgrade migration
// the ACTIVE spreadsheet is the SOURCE file — without this, the bank table was
// written into the source and the new ledger's Member Dashboard was left blank.
function refreshDashboardBankTable(targetSs) {
  var ss = targetSs || SpreadsheetApp.getActiveSpreadsheet();
  var dash = ss.getSheetByName('4. Member Dashboard');
  var lists = ss.getSheetByName('_Lists');
  if (!dash || !lists) return;
  var banks = lists.getRange(2, 4, 50, 1).getValues().flat().filter(function(v) { return String(v).trim(); });
  var bsbs = lists.getRange(2, 7, 50, 1).getValues().flat();
  var accts = lists.getRange(2, 8, 50, 1).getValues().flat();
  var bankTableStart = 15;
  // PL-898-011: header gains 'Reconciled to' — Ric: members viewing the
  // dashboard never see the recon sheet once periods are archived, so the
  // dashboard itself must say how current each balance is.
  dash.getRange(bankTableStart, 1, 50, 5).clearContent();
  // PL-898-033: dark header bar to match the mock (same read as the cashbook header).
  dash.getRange(bankTableStart, 1, 1, 5).setValues([['Bank Account', 'BSB', 'Account No', 'Live balance', 'Reconciled to']])
    .setFontWeight('bold').setBackground('#2F3542').setFontColor('#FFFFFF');
  try { dash.setRowHeight(bankTableStart, 24); } catch (eRH) {}
  if (banks.length === 0) return;
  var bankDataRows = [];
  banks.forEach(function(b, i) {
    var escB = escapeFormulaString(b);
    // PL-898-011: live balance derives from the RECON LOG CHAIN, not
    // _Settings + all-time movement. The old shape double-counted once
    // archives stopped rewriting _Settings (FY-start frozen): _Settings
    // opening + every receipt/payment since FY start = opening again plus
    // the archived months. New rule, script-computed per archive:
    //   FY-start _Settings value
    //   + cashbook movement AFTER the newest archived To for this bank
    // (pre-archiving books with no log rows keep the old all-time shape,
    // which is correct while _Settings is untouched).
    var latestTo = null, latestClosing = null;
    var log = ss.getSheetByName('_ReconLog');
    if (log && log.getLastRow() > 1) {
      var rows = log.getRange(2, 1, log.getLastRow() - 1, 12).getValues();
      rows.forEach(function(r) {
        if (String(r[1]).trim() !== String(b).trim()) return;
        var t = r[3];
        if (t instanceof Date && (!latestTo || t > latestTo)) { latestTo = t; latestClosing = parseFloat(r[8]) || 0; }
      });
    }
    var balFormula;
    if (latestTo) {
      // Base = the latest ARCHIVED CLOSING (bank-verified), then movement
      // after that date. (NOT _Settings: frozen at FY-start, so it would
      // under-state by everything archived since FY start.) Leading '=' is
      // ESSENTIAL — without it the cell is text, not a formula (field:
      // 1037 book showed '29819.71+SUMI…' as text, headline $0.00).
      var cutoff = Utilities.formatDate(latestTo, ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd');
      balFormula = '=' + latestClosing
        + '+SUMIFS(\'1. Cashbook\'!$I$2:$I$1000,\'1. Cashbook\'!$H$2:$H$1000,"' + escB + '",\'1. Cashbook\'!$A$2:$A$1000,">' + cutoff + '")'
        + '-SUMIFS(\'1. Cashbook\'!$J$2:$J$1000,\'1. Cashbook\'!$H$2:$H$1000,"' + escB + '",\'1. Cashbook\'!$A$2:$A$1000,">' + cutoff + '")';
    } else {
      // Never archived: FY-start seed + all-time movement (Settings untouched
      // in these books, so the old shape is exact).
      balFormula = '=IFERROR(VLOOKUP("Opening Balance - "&"' + escB + '",_Settings!$A$2:$B$100,2,FALSE),0)'
        + '+SUMIFS(\'1. Cashbook\'!$I$2:$I$1000,\'1. Cashbook\'!$H$2:$H$1000,"' + escB + '")'
        + '-SUMIFS(\'1. Cashbook\'!$J$2:$J$1000,\'1. Cashbook\'!$H$2:$H$1000,"' + escB + '")';
    }
    var recdLabel = latestTo ? Utilities.formatDate(latestTo, ss.getSpreadsheetTimeZone(), 'd MMM yyyy') : 'Never';
    bankDataRows.push([b, bsbs[i] || '', accts[i] || '', balFormula, recdLabel]);
  });
  dash.getRange(bankTableStart + 1, 1, bankDataRows.length, 5).setValues(bankDataRows);
  dash.getRange(bankTableStart + 1, 4, bankDataRows.length, 1).setNumberFormat('$#,##0.00').setFontWeight('bold');
}

function toggleFormulaProtection() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var perm = ss.getSheetByName('_Permissions');
  if (!perm) return;
  var next = (perm.getRange('B2').getValue() === 'Enabled') ? 'Disabled' : 'Enabled';
  perm.getRange('B2').setValue(next);
  refreshValidationCache();
  SpreadsheetApp.getUi().alert('Formula protection is now ' + next.toUpperCase() + '.');
}

function temporaryUnlock() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var perm = ss.getSheetByName('_Permissions');
  if (!perm) return;
  var resp = ui.prompt('Temporary Unlock', 'Minutes to unlock:', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  var mins = parseInt(resp.getResponseText(), 10);
  if (isNaN(mins)) return;
  perm.getRange('B2').setValue('Enabled');
  perm.getRange('B3').setValue(new Date(new Date().getTime() + mins * 60000));
  refreshValidationCache();
  ui.alert('Unlocked for ' + mins + ' minutes.');
}

function relockNow() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var perm = ss.getSheetByName('_Permissions');
  if (perm) perm.getRange('B3').clearContent();
  refreshValidationCache();
  SpreadsheetApp.getUi().alert('Formula cells locked.');
}

function refreshValidationCache() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var cache = CacheService.getScriptCache();
  var lists = ss.getSheetByName('_Lists');
  if (!lists) return;
  // v8.6 (PL-860-003): Funds col A(1), Categories single col B(2), Type col C(3), Banks col D(4)
  var funds = lists.getRange(2, 1, 50, 1).getValues().flat().filter(Boolean);
  var catPairs = lists.getRange(2, 2, 99, 2).getValues();
  var allCats = [], incCats = [], expCats = [];
  catPairs.forEach(function(p) {
    var n = p[0] ? String(p[0]).trim() : '';
    if (!n) return;
    allCats.push(n);
    if (String(p[1]).trim() === 'Income') incCats.push(n); else expCats.push(n);
  });
  var banks = lists.getRange(2, 4, 50, 1).getValues().flat().filter(Boolean);
  cache.put('valid_funds', JSON.stringify(funds), 21600);
  cache.put('valid_cats', JSON.stringify(allCats), 21600);
  cache.put('valid_income_cats', JSON.stringify(incCats), 21600);
  cache.put('valid_expense_cats', JSON.stringify(expCats), 21600);
  cache.put('valid_banks', JSON.stringify(banks), 21600);
}

function isProtectionActive(ss) {
  var perm = ss.getSheetByName('_Permissions');
  if (!perm || perm.getRange('B2').getValue() !== 'Enabled') return false;
  var unlockUntil = perm.getRange('B3').getValue();
  return !(unlockUntil instanceof Date && new Date() < unlockUntil);
}

// PL-898-004: "RECONCILED but never archived" is the silent killer — a
// treasurer can verify every number on screen (Ric did, twice: the Aug recon
// was RECONCILED on paper but never archived, so September opened at the
// stale FY-start seed and the log lost its carry-forward). This prompt fires
// onOpen, ONLY when the recon sheet shows a complete result that has NOT been
// archived: at least one bank column filled (From+To+Statement Closing) with
// RECONCILED status and a blank Date Reconciled — i.e. exactly the state the
// on-screen guidance asks the user to follow up with one click. Archived or
// empty sheets stay silent; dismissing (No) sets a flag so the prompt shows
// once per state, not on every open.
function promptIfReconUnarchived(ui, ss) {
  try {
    var rec = ss.getSheetByName('2. Bank Reconciliation');
    if (!rec) return;
    var settings = ss.getSheetByName('_Settings');
    if (!settings) return;
    // columnar layout only (A5 marker); legacy layout books are phased out
    if (String(rec.getRange('A5').getValue()) !== 'Statement Period →') return;
    var pending = [];
    for (var c = 2; ; c++) {
      var nm = rec.getRange(5, c).getValue();
      if (!nm) break;
      var from = rec.getRange(6, c).getValue();
      var to = rec.getRange(7, c).getValue();
      var stmt = rec.getRange(17, c).getValue();
      var status = String(rec.getRange(21, c).getValue());
      var stamp = rec.getRange(8, c).getValue();
      var filled = from instanceof Date && to instanceof Date && stmt !== '' && stmt !== null;
      if (filled && String(status).indexOf('RECONCILED') !== -1 && !stamp) pending.push(String(nm));
    }
    if (!pending.length) return;
    // one-shot-per-state guard in _Settings (row value ' ReconPrompt: <fromISO>;<bank list>')
    var fromIso = Utilities.formatDate(rec.getRange(6, 2).getValue(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd');
    var stateSig = fromIso + ';' + pending.join(',');
    var s = readSettings(ss);
    if (s.reconPrompt === stateSig) return;   // already dismissed this exact state
    var data = settings.getDataRange().getValues();
    var existing = null;
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]) === ' ReconPrompt') { existing = i + 1; break; }
    }
    if (existing) settings.getRange(existing, 2).setValue(stateSig);
    else settings.getRange(settings.getLastRow() + 1, 1, 1, 2).setValues([[' ReconPrompt', stateSig]]);
    ui.alert('📋 Reconciled — one step left',
      'You have a completed reconciliation for:\n\n• ' + pending.join('\n• ') +
      '\n\nNothing is saved until you archive it — the next period\u2019s opening balance comes from the archive.\n\nArchive now?',
      ui.ButtonSet.YES_NO);
    // NOTE: the YES branch cannot run archiveReconciliation directly (no
    // spreadsheet-bound UI context mid-onOpen) — the user clicks the menu
    // item right after; the alert exists to make the step unmissable.
  } catch (eU) { Logger.log('promptIfReconUnarchived: ' + eU.message); }
}

// PL-898-012: dashboards built before 8.9.24 keep the old table (no
// 'Reconciled to' column) and the old headline — re-pinning the library does
// NOT re-run the builder. Self-heal on open: rebuild when stale. Field:
// 1037 book showed old numbers after pinning 96.
function refreshDashboardIfStale_(ss) {
  try {
    var dash = ss.getSheetByName('4. Member Dashboard');
    var lists = ss.getSheetByName('_Lists');
    if (!dash || !lists) return;
    var banks = lists.getRange(2, 4, 50, 1).getValues().flat().filter(function(v) { return String(v).trim(); });
    if (!banks.length) return;
    var stale = String(dash.getRange(15, 5).getValue() || '') !== 'Reconciled to';
    var staleHeadline = String(dash.getRange('B5').getFormula() || '').indexOf('SUM($D$16:$D$65)') === -1;
    // PL-898-013: text-in-D detection — the 8.9.24 build wrote balance cells
    // WITHOUT a leading '=' (number + string concat), so D15 held literal
    // text and the headline summed to $0.00. A healthy row always has a
    // formula in D; text means broken → rebuild.
    var staleBalanceCell = dash.getRange(16, 4).getFormula() === '' && String(dash.getRange(16, 4).getValue() || '') !== '';
    if (!stale && !staleHeadline && !staleBalanceCell) return;
    refreshDashboardBankTable(ss);
    if (staleHeadline) dash.getRange('B5').setValue('=SUM($D$16:$D$65)');
    Logger.log('refreshDashboardIfStale_: dashboard rebuilt (was pre-8.9.24 format)');
  } catch (eDh) { Logger.log('dash self-heal: ' + eDh.message); }
}

// PL-898-016: I&E self-heal — standing books keep the old Custom-Range
// layout (dropdown, F4/G4 helpers, 'Selected Range'/'YTD (Full FY)'
// headers) until rebuilt; pinning the library does NOT re-run builders.
// onOpen detects the old header row and rebuilds the tab from _Lists —
// same self-heal pattern as the dashboard. Rebuild is safe: it re-derives
// categories and preserves protections; data lives in the Cashbook.
// PL-898-027: the signature check is now the NEW layout's header row
// (A8 === 'Category'); every older layout (including the 8.9.16 one)
// rebuilds into the print/phone design, and typed committee notes are
// read BEFORE clear() and passed back through cfg.ieNotes.
// PL-898-029: format-only heal — right-align the I&E money-column headers so
// each figure sits under its heading (strip: CASH AT BANK / FREE TO SPEND /
// RESTRICTED; table: This month / Last month / Year to date). Alignment is
// format, never values; idempotent once set.
function ensureIeStripAlignment_(ie) {
  try {
    if (!ie) return;
    if (ie.getRange('B6').getHorizontalAlignment() !== 'right') {
      ie.getRange('A6:C6').setHorizontalAlignment('right');
    }
    if (ie.getRange('C9').getHorizontalAlignment() !== 'right') {
      ie.getRange('B9:D9').setHorizontalAlignment('right');
    }
  } catch (e) {}
}

function refreshIncomeExpenditureIfStale_(ss) {
  try {
    var ie = ss.getSheetByName('5. Income & Expenditure');
    var lists = ss.getSheetByName('_Lists');
    if (!ie || !lists) return;
    if (String(ie.getRange(1, 1).getValue()) === 'README' && String(ie.getRange(9, 1).getValue()) === 'Category') {   // already current (band + new layout)
      ensureIeStripAlignment_(ie);
      return;
    }
    var pairs = collectCategoriesFromLists(lists.getDataRange().getValues(), 'single-v86');
    var income = [], expense = [];
    pairs.forEach(function (p) { (p.type === 'Income' ? income : expense).push(p.name); });
    income.sort(); expense.sort();
    var s = readSettings(ss);
    var cfg = { entityName: s.entityName, fyLabel: s.fyLabel, fyStartDate: s.fyStartDate, fyEndDate: s.fyEndDate };
    cfg.ieNotes = readIeNotes_(ie);
    ie.getDataRange().breakApart();
    ie.clear();
    ie.setConditionalFormatRules([]);
    buildIncomeExpenditureTab(ie, income, expense, cfg, ss.getSpreadsheetTimeZone());
    SpreadsheetApp.flush();
    ss.toast('Income & Expenditure updated: new print-friendly layout, with a summary strip at the top.', '✅ I&E Updated', 8);
    Logger.log('refreshIncomeExpenditureIfStale_: I&E rebuilt to PL-898-027 layout');
  } catch (eIe) { Logger.log('I&E self-heal: ' + eIe.message); }
}

function onEdit(e) {
  if (!e || !e.range) return;
  var sh = e.range.getSheet();
  var sheetName = sh.getName();

  // PL-890-003: A&L guard — restore the Cash-at-Bank formula if a volunteer
  // types over C12. Sheet protections CANNOT bind the book owner (whoever
  // ran setup/upgrade is an implicit editor of every protection they
  // created), so this edit-time restore is the foolproofing layer that
  // actually holds — same contract as the Cashbook B/K/N guard below.
  // Reverts the typed value and tells the user why.
  if (sheetName === '6. Assets & Liabilities') {
    var ssAL = e.source || SpreadsheetApp.getActiveSpreadsheet();
    // Does the edit touch C12? (single cell OR a pasted range spanning it)
    var rr = e.range.getRow(), nr = e.range.getNumRows();
    var cc = e.range.getColumn(), nc = e.range.getNumColumns();
    if (rr <= 12 && rr + nr - 1 >= 12 && cc <= 3 && cc + nc - 1 >= 3) {
      var alCell = sh.getRange('C12');
      // PL-890-004: while protection is on, revert ANYTHING that is not the
      // sanctioned formula — typed values, pasted constants, pasted formulas.
      // During a Temporary Unlock window the change persists by design, and
      // the E12 alarm then flags any disagreement with the Bank Rec.
      if (isProtectionActive(ssAL) && String(alCell.getFormula()) !== AL_CASH_AT_BANK_FORMULA) {
        alCell.setFormula(AL_CASH_AT_BANK_FORMULA);
        ssAL.toast('Cash at Bank is sourced from 2. Bank Reconciliation — your entry was reverted. To change it, use Ledger Tools → Temporary Unlock.', '🔒 Locked', 8);
      }
    }
    return;
  }

  if (sheetName !== '1. Cashbook') return;
  var startRow = e.range.getRow();
  var numRows = e.range.getNumRows();
  var startCol = e.range.getColumn();
  var numCols = e.range.getNumColumns();
  if (startRow < 2) return;
  var ss = e.source || SpreadsheetApp.getActiveSpreadsheet();

  // Protect formula columns B (2), K (11), and N (14) — restore if tampered
  for (var c = startCol; c < startCol + numCols; c++) {
    if (c === 2 || c === 11 || c === 14) {
      if (isProtectionActive(ss)) {
        if (c === 2) sh.getRange('B3').setFormula('=ARRAYFORMULA(IF(A3:A1001="","","TX-"&TEXT(ROW(A3:A1001)-2,"0000")))');
        if (c === 11) sh.getRange('K3').setFormula('=ARRAYFORMULA(IF(A3:A1001="","",IFERROR(N(I3:I1001)-N(J3:J1001),0)))');
        if (c === 14) sh.getRange('N3').setFormula('=ARRAYFORMULA(IF(A3:A1001="","",IF((I3:I1001="")*(J3:J1001=""),"Missing Amount",IF((I3:I1001<>"")*(J3:J1001<>""),"Both Receipt & Payment Filled","OK"))))');
        ss.toast('Formula cells are protected.', 'Locked', 4);
        return;
      }
    }
  }

  // Read data for validation checks (cols A to M = 13 columns)
  var readCount = Math.min(startRow + numRows - 1, 1001) - startRow + 1;
  var data = sh.getRange(startRow, 1, readCount, 13).getValues();

  for (var i = 0; i < data.length; i++) {
    var dateVal = data[i][0], recVal = data[i][8], payVal = data[i][9];

    // Auto-populate date if missing but row has data
    if (!dateVal && (data[i][4] || recVal || payVal)) {
      var prevRowIndex = startRow + i - 1;
      var fillDate = new Date();
      if (prevRowIndex >= 3) {
        var prevVal = sh.getRange(prevRowIndex, 1).getValue();
        if (prevVal instanceof Date && !isNaN(prevVal.getTime())) fillDate = prevVal;
      }
      sh.getRange(startRow + i, 1).setValue(fillDate);
    }

    // Toast warnings only — do NOT write to the Check column (N has ARRAYFORMULA)
    var issues = [];
    // Date check: accept Date objects AND date-formatted strings/serials
    if (dateVal) {
      if (dateVal instanceof Date) {
        if (isNaN(dateVal.getTime())) issues.push('Invalid date');
      } else if (typeof dateVal === 'string' && dateVal.trim() !== '') {
        // String dates — try to parse
        var parsed = new Date(dateVal);
        if (isNaN(parsed.getTime())) issues.push('Invalid date');
      }
    }
    if (recVal && payVal) issues.push('Both Receipt & Payment filled');
    if (recVal < 0 || payVal < 0) issues.push('Amount cannot be negative');

    if (issues.length > 0) {
      ss.toast('Row ' + (startRow + i) + ': ' + issues.join('; '), 'Validation', 5);
    }
  }
  // Do NOT write to column N — the ARRAYFORMULA handles the Check column automatically

  // PL-8117-003: file a finished entry into its month block, newest month first.
  // Gated on the row being COMPLETE inside the helper, so a half-typed row is
  // never moved. Never throws: a sort failure must not swallow the edit.
  try { autoSortCashbookAfterEdit_(ss, sh, startRow, numRows); }
  catch (eAuto) { if (typeof Logger !== 'undefined') Logger.log('cashbook auto-sort: ' + eAuto.message); }
}

// ============================================================
//  ARCHIVAL (refactored to use readSettings helper)
// ============================================================

// ------------------------------------------------------------
// PL-890-005/006: ledger HOME FOLDER — the Drive folder the live
// ledger FILE sits in. Backups ("X - Auto Backups") and the
// archive snapshot tree ("X Finance Archive") belong THERE, not in
// My Drive root, so a club's whole filing system is one place.
// Rules:
//   - Never resolve the home of the Master Template (the mold must
//     never acquire club folder trees).
//   - File in root → home IS root (unchanged legacy behaviour).
//   - If the file has multiple parents (shared drives) use the first.
//   - Never throws — falls back to Drive root on any error.
// ------------------------------------------------------------
function getLedgerHomeFolder_(ss) {
  try {
    if (ss && ss.getId && ss.getId() === MASTER_TEMPLATE_ID) return DriveApp.getRootFolder();
    var parents = DriveApp.getFileById(ss.getId()).getParents();
    if (parents.hasNext()) return parents.next();
  } catch (e) { Logger.log('getLedgerHomeFolder_: ' + e.message); }
  return DriveApp.getRootFolder();
}

// ------------------------------------------------------------
// PL-898-015: MACHINERY FOLDER — where backups, the archive tree and
// superseded files belong. Ric's convention (2026-10-01): the ledger
// may live in a folder of its own ("Current Ledger") shared view-only
// with members — that folder must contain ONLY the live ledger. All
// treasurer machinery belongs OUTSIDE it.
// Rule (deterministic, zero configuration), refined PL-898-015b after
// Ric adopted a root-level Current Ledger:
//   - home is My Drive root                          → machinery = home
//     (legacy behaviour).
//   - home is a ROOT-LEVEL folder holding only the ledger
//                                                    → machinery = My
//     Drive root (root IS the club folder in that layout; backups and
//     archives sit beside the shared folder, as Ric's do).
//   - home sits below a parent and holds only the ledger
//                                                    → machinery = parent.
//   - anything else (siblings/subfolders beside the ledger — a genuine
//     working folder)                                → machinery = home.
// Never throws; falls back to home.
// ------------------------------------------------------------
function aloneInFolder_(folder, ss) {
  if (folder.getFolders().hasNext()) return false;
  var files = folder.getFiles();
  while (files.hasNext()) {
    if (String(files.next().getId()) === String(ss.getId())) continue;
    return false;
  }
  return true;
}

function getLedgerMachineryFolder_(ss) {
  try {
    var home = getLedgerHomeFolder_(ss);
    if (!home || home.getId() === DriveApp.getRootFolder().getId()) return home;
    var alone = aloneInFolder_(home, ss);
    var parents = home.getParents();
    if (!parents.hasNext()) {
      // root-level members folder: machinery beside it, in My Drive root
      return alone ? DriveApp.getRootFolder() : home;
    }
    return alone ? parents.next() : home;
  } catch (e) { Logger.log('getLedgerMachineryFolder_: ' + e.message); }
  try { return getLedgerHomeFolder_(ss); } catch (e2) { return DriveApp.getRootFolder(); }
}

function archiveLedgerToDrive() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var now = new Date();
  var tz = ss.getSpreadsheetTimeZone();
  var s = readSettings(ss);
  // PL-890-001: year-end nudge — if the A&L list is not marked complete,
  // confirm with a human before snapshotting. This function also runs as the
  // 2 AM monthly trigger with NO UI available (getUi() throws there), so the
  // hasUi probe keeps the trigger path silent and unhindered.
  try {
    var alSheet = ss.getSheetByName('6. Assets & Liabilities');
    if (alSheet) {
      var hasUi = false;
      try { SpreadsheetApp.getUi(); hasUi = true; } catch (eUi) {}
      if (shouldPromptAssetsCompletion(alSheet.getRange('B7').getValue(), hasUi)) {
        var alUi = SpreadsheetApp.getUi();
        var alGo = alUi.alert('Assets & Liabilities Not Complete',
          'The year-end list on 6. Assets & Liabilities is not marked complete.\n\nArchive the snapshot anyway?',
          alUi.ButtonSet.YES_NO);
        if (alGo !== alUi.Button.YES) return;
      }
    }
  } catch (eAL) { Logger.log('A&L archive gate error: ' + eAL.message); }
  var timestamp = Utilities.formatDate(now, tz, 'yyyy-MM-dd_HH-mm');
  // PL-890-006: archive tree lives in the ledger's home folder (was root).
  var rootFolder = getFolderRef(getLedgerMachineryFolder_(ss), s.archiveFolderName);
  var snapshotFolder = getFolderRef(rootFolder, 'Snapshot_' + timestamp);
  var pdfBlob = ss.getAs('application/pdf').setName(s.entityName + '_Ledger_' + timestamp + '.pdf');
  snapshotFolder.createFile(pdfBlob);
  var cashbookSheet = ss.getSheetByName('1. Cashbook');
  if (cashbookSheet) {
    var rawData = cashbookSheet.getDataRange().getValues();
    var csv = rawData.map(function(row) {
      return row.map(function(cell) {
        var v = (cell === null || cell === undefined) ? '' : String(cell);
        if (v.indexOf(',') !== -1 || v.indexOf('"') !== -1 || v.indexOf('\n') !== -1) v = '"' + v.replace(/"/g, '""') + '"';
        return v;
      }).join(',');
    }).join('\n');
    var csvBlob = Utilities.newBlob(csv, 'text/csv', s.entityName + '_Cashbook_' + timestamp + '.csv');
    snapshotFolder.createFile(csvBlob);
  }
  var logSheet = ss.getSheetByName('_ArchiveLog') || ss.insertSheet('_ArchiveLog');
  if (logSheet.getLastRow() === 0) { logSheet.getRange('A1:D1').setValues([['Archived', 'PDF URL', 'Folder URL', 'Status']]).setFontWeight('bold'); }
  logSheet.getRange(logSheet.getLastRow() + 1, 1, 1, 4).setValues([[now, snapshotFolder.getUrl(), snapshotFolder.getUrl(), 'Snapshot archived (PDF + CSV)']]);
}

function archiveReconciliation() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tz = ss.getSpreadsheetTimeZone();
  var rec = ss.getSheetByName('2. Bank Reconciliation');
  if (!rec) { ui.alert('Error: Bank Reconciliation sheet not found.'); return; }

  // PL-873-007: columnar layout — one archive row per bank column
  if (String(rec.getRange('A5').getValue()) === 'Statement Period →') {
    archiveColumnarReconciliation(ui, ss, rec, tz);
    return;
  }

  // Read current reconciliation values (legacy single-account form, +1 band row)
  var bankAccount = rec.getRange('B5').getValue();
  var fromDate = rec.getRange('B8').getValue();
  var toDate = rec.getRange('B9').getValue();
  var dateReconciled = rec.getRange('B10').getValue() || new Date(); // stamp today if left blank (PL-871-002)
  var openingBal = rec.getRange('B13').getValue();
  var receipts = rec.getRange('B14').getValue();
  var payments = rec.getRange('B15').getValue();
  var cashbookClosing = rec.getRange('B16').getValue();
  var stmtClosing = rec.getRange('B20').getValue();
  var variance = rec.getRange('B23').getValue();
  var status = rec.getRange('B24').getValue();

  // Check it's reconciled
  if (String(status).indexOf('RECONCILED') === -1) {
    var proceed = ui.alert('Not Reconciled',
      'The current reconciliation shows: ' + status + '\n\nArchive anyway?',
      ui.ButtonSet.YES_NO);
    if (proceed !== ui.Button.YES) return;
  }

  // Get or create the _ReconLog sheet
  var logSheet = ss.getSheetByName('_ReconLog');
  if (!logSheet) {
    logSheet = ss.insertSheet('_ReconLog');
    logSheet.getRange('A1:L1').setValues([['Date Reconciled','Bank Account','From Date','To Date','Opening Balance','Receipts','Payments','Cashbook Closing','Statement Closing','Variance','Status','Archived By']]).setFontWeight('bold').setBackground('#EAEEF3');
    logSheet.setFrozenRows(1);
    logSheet.setColumnWidths(1, 12, 120);
  }

  // Append the reconciliation record
  var user = (Session.getActiveUser && Session.getActiveUser().getEmail()) || 'unknown';
  logSheet.getRange(logSheet.getLastRow() + 1, 1, 1, 12).setValues([[
    dateReconciled, bankAccount, fromDate, toDate, openingBal, receipts, payments,
    cashbookClosing, stmtClosing, variance, status, user
  ]]);

  // Format the new row
  var lastRow = logSheet.getLastRow();
  logSheet.getRange(lastRow, 1, 1, 4).setNumberFormat('yyyy-mm-dd');
  logSheet.getRange(lastRow, 5, 1, 6).setNumberFormat('#,##0.00;(#,##0.00);"-"');

  // PL-898-011: _Settings is FROZEN at FY-start setup values. The legacy
  // archive's carry-forward rewrite (Opening Balance - <bank> = statement
  // closing, Total recomputed) made 'live balance' double-count: the dash
  // formula adds ALL-TIME cashbook movement on top of a _Settings value that
  // (after month-aligned archiving) already contains it. The _ReconLog is
  // the truth chain; the log row above already records this archive.
  var settings = ss.getSheetByName('_Settings');
  // PL-898-011: carry-forward rewrite REMOVED — _Settings stays at FY-start
  // setup values for the whole year; the _ReconLog row above is the record
  // of this archive, and the recon sheet derives its opening from the log.
  // (The deleted block set 'Opening Balance - <bank>' = statement closing
  // and recomputed 'Total Opening Cash' — correct only while the dashboard
  // added FY-to-date movement; it double-counts under all-time movement.)
  if (settings) { void 0; }

  // Reset the reconciliation form for the next period
  // Set From Date = day after the previous To Date
  var nextFrom = new Date(toDate.getTime() + 86400000); // +1 day
  rec.getRange('B8').setValue(nextFrom);
  // To Date = today
  rec.getRange('B9').setValue(new Date());
  // Date reconciled = blank (user fills when they do next recon) — PL-871-002
  rec.getRange('B10').clearContent();
  // Statement closing balance = 0 (user enters from next PDF)
  rec.getRange('B20').setValue(0);

  // Hide the log sheet
  try { logSheet.hideSheet(); } catch (e) {}

  ui.alert('Reconciliation Archived',
    'Reconciliation for ' + bankAccount + ' has been saved to the log.\n\n' +
    'Opening balance for ' + bankAccount + ' updated to ' + stmtClosing.toFixed(2) + '.\n' +
    'Next period starts from ' + Utilities.formatDate(nextFrom, tz, 'dd MMM yyyy') + '.',
    ui.ButtonSet.OK);
}

// PL-873-007: columnar archiver — one _ReconLog row per bank column, then each
// column is rolled to its own next period (from = prev to + 1 day, closing = 0,
// date-reconciled cleared). Opening balances update per bank in _Settings.
function archiveColumnarReconciliation(ui, ss, rec, tz) {
  // Read every bank column
  var banks = [];
  for (var c = 2; ; c++) {
    var nm = rec.getRange(5, c).getValue();
    if (!nm) break;
    // PL-898-010: a column with no From date is not being worked (fresh
    // month after rollover) — SKIP it entirely instead of warning. Field:
    // archiving Trading+Appeals dragged Scholarship's empty October along.
    var fromV = rec.getRange(6, c).getValue();
    if (!(fromV instanceof Date)) continue;
    banks.push({
      bank: String(nm), col: c,
      from: fromV,
      to: rec.getRange(7, c).getValue(),
      dateReconciled: rec.getRange(8, c).getValue() || new Date(),  // stamp today if blank (PL-871-002)
      opening: rec.getRange(11, c).getValue(),
      receipts: rec.getRange(12, c).getValue(),
      payments: rec.getRange(13, c).getValue(),
      cashbookClosing: rec.getRange(14, c).getValue(),
      stmtClosing: rec.getRange(17, c).getValue(),
      variance: rec.getRange(20, c).getValue(),
      status: rec.getRange(21, c).getValue()
    });
  }
  if (!banks.length) { ui.alert('Archive Reconciliation', 'No bank account columns found on the sheet.', ui.ButtonSet.OK); return; }

  // Warn (allowing override) if any account is not reconciled
  var unreconciled = banks.filter(function(b) { return String(b.status).indexOf('RECONCILED') === -1; });
  if (unreconciled.length) {
    var list = unreconciled.map(function(b) { return '• ' + b.bank + ': ' + b.status; }).join('\n');
    var proceed = ui.alert('Not Reconciled',
      'These accounts are not reconciled:\n' + list + '\n\nArchive anyway?',
      ui.ButtonSet.YES_NO);
    if (proceed !== ui.Button.YES) return;
  }

  // Get or create the _ReconLog sheet (same columns as legacy)
  var logSheet = ss.getSheetByName('_ReconLog');
  if (!logSheet) {
    logSheet = ss.insertSheet('_ReconLog');
    logSheet.getRange('A1:L1').setValues([['Date Reconciled','Bank Account','From Date','To Date','Opening Balance','Receipts','Payments','Cashbook Closing','Statement Closing','Variance','Status','Archived By']]).setFontWeight('bold').setBackground('#EAEEF3');
    logSheet.setFrozenRows(1);
    logSheet.setColumnWidths(1, 12, 120);
  }

  var user = (Session.getActiveUser && Session.getActiveUser().getEmail()) || 'unknown';
  var settings = ss.getSheetByName('_Settings');
  var archived = [];


  // PL-898-009: RE-ARCHIVING must SUPERSEDE, not append. Field: Ric received
  // a $4,000 grant after reconciling September and re-ran the period — but
  // the derived-opening formula takes the FIRST matching row, so the stale
  // original would keep winning forever. Before writing, delete any existing
  // log rows for the SAME BANK whose period OVERLAPS the new one (same-bank,
  // overlapping window = the same reconciliation, restated). Bottom-up so
  // deletion indices stay valid. A seed row (e.g. 01-08..31-08) never
  // overlaps the new September window and survives untouched.
  var logData = logSheet.getLastRow() > 1 ? logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 4).getValues() : [];
  for (var d = logData.length - 1; d >= 0; d--) {
    var lb = String(logData[d][1]).trim();
    var lf = logData[d][2], lt = logData[d][3];
    for (var bIdx = 0; bIdx < banks.length; bIdx++) {
      var nb = banks[bIdx];
      if (String(nb.bank).trim() !== lb) continue;
      if (!(nb.from instanceof Date) || !(nb.to instanceof Date)) continue;
      if (!(lf instanceof Date) || !(lt instanceof Date)) continue;
      if (lf <= nb.to && lt >= nb.from) { logSheet.deleteRow(d + 2); break; }
    }
  }

  banks.forEach(function(b) {
    logSheet.getRange(logSheet.getLastRow() + 1, 1, 1, 12).setValues([[
      b.dateReconciled, b.bank, b.from, b.to, b.opening, b.receipts, b.payments,
      b.cashbookClosing, b.stmtClosing, b.variance, b.status, user
    ]]);
    var lastRow = logSheet.getLastRow();
    logSheet.getRange(lastRow, 1, 1, 4).setNumberFormat('yyyy-mm-dd');
    logSheet.getRange(lastRow, 5, 1, 6).setNumberFormat('#,##0.00;(#,##0.00);"-"');
    archived.push(b.bank + ' ✓');

    // PL-898-011: _Settings carry-forward REMOVED — the log is the truth
    // chain; _Settings stays frozen at FY-start values (see legacy path).

    // Roll this column to the next period — PL-898-008: BLANK the To date and
    // statement closing (an inverted From>To window broke all SUMIFS and the
    // variance showed the whole opening; field: 2302 book). Next From = 1st
    // of the month AFTER the archived To (month-aligned practice, Ric's
    // directive), not To+1.
    if (b.to instanceof Date && !isNaN(b.to.getTime())) {
      rec.getRange(6, b.col).setValue(new Date(b.to.getFullYear(), b.to.getMonth() + 1, 1));
    }
    rec.getRange(7, b.col).clearContent();
    rec.getRange(8, b.col).clearContent();
    rec.getRange(17, b.col).clearContent();
  });

  // PL-898-011: Total Opening Cash recompute REMOVED with the carry-forward
  // — _Settings stays at FY-start values.

  try { logSheet.hideSheet(); } catch (eH) {}
  // PL-898-011: refresh the dashboard so Live balance / Reconciled reflect
  // the fresh log rows immediately (members see current truth, not stale).
  try { refreshDashboardBankTable(ss); } catch (eD) { Logger.log('dash refresh: ' + eD.message); }
  ui.alert('Reconciliation Archived',
    archived.length + ' account(s) archived to the log:\n' + archived.join('\n') + '\n\n' +
    'Next period: From = 1st of the next month, To + closing blank. The Member Dashboard reflects this archive on refresh.',
    ui.ButtonSet.OK);
}

function installArchiveTrigger() {
  var ui = SpreadsheetApp.getUi();
  ScriptApp.getProjectTriggers().forEach(function(t) { if (t.getHandlerFunction() === 'archiveLedgerToDrive') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('archiveLedgerToDrive').timeBased().onMonthDay(1).atHour(2).create();
  ui.alert('Archive Trigger Installed', 'Monthly PDF + CSV snapshot on the 1st of each month at ~2:00 AM.', ui.ButtonSet.OK);
}

// ============================================================
//  AUTOMATED ROLLING BACKUP ENGINE (3-DAY RETENTION)
// ============================================================

function runDailyRollingBackup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tz = ss.getSpreadsheetTimeZone();
  var s = readSettings(ss);
  // PL-898-005: opt-out honoured + heartbeat. A treasurer who turned backups
  // off is never re-armed behind their back. The stamp lives on the seeded
  // ' LastBackupRun' row (NEVER a fixed row — _Settings rows shift with the
  // bank count); About reads it as proof of life.
  if (String(s.backupsOff) === 'yes') return;
  try {
    var sh = ss.getSheetByName('_Settings');
    if (sh) {
      var lr = sh.getLastRow();
      var col = sh.getRange(1, 1, lr, 1).getValues();
      var hbRow = 0;
      for (var ih = 0; ih < lr; ih++) { if (String(col[ih][0]) === ' LastBackupRun') { hbRow = ih + 1; break; } }
      if (!hbRow) { hbRow = lr + 1; sh.getRange(hbRow, 1).setValue(' LastBackupRun'); }
      sh.getRange(hbRow, 2).setValue(new Date());
    }
  } catch (eHb) { Logger.log('backup heartbeat: ' + eHb.message); }
  var folderName = s.entityName + ' - Auto Backups';
  // PL-890-005: the backup folder belongs NEXT TO THE LEDGER FILE, not in
  // My Drive root. PL-898-015: "next to" means the MACHINERY folder — when
  // the ledger lives alone in its own (members-shared) folder, backups go
  // one level up so the members' view holds only the live ledger. Legacy
  // folders in root (pre-8.9.4 books) keep being reused so nothing orphans.
  var home = getLedgerMachineryFolder_(ss);
  var backupFolder = null;
  var homeHits = home.getFoldersByName(folderName);
  if (homeHits.hasNext()) {
    backupFolder = homeHits.next();
  } else {
    var rootHits = DriveApp.getFoldersByName(folderName);
    if (rootHits.hasNext()) { backupFolder = rootHits.next(); }   // legacy folder anywhere in My Drive (pre-8.9.4)
    else { backupFolder = home.createFolder(folderName); }
  }
  var timestamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var backupFileName = 'BACKUP: ' + s.entityName + ' (' + timestamp + ')';
  DriveApp.getFileById(ss.getId()).makeCopy(backupFileName, backupFolder);
  var files = backupFolder.getFiles();
  var fileArray = [];
  while (files.hasNext()) { fileArray.push(files.next()); }
  fileArray.sort(function(a, b) { return b.getDateCreated().getTime() - a.getDateCreated().getTime(); });
  if (fileArray.length > 3) { for (var j = 3; j < fileArray.length; j++) { fileArray[j].setTrashed(true); } }
  // PL-898-003: nightly sweep — bin [SUPERSEDED yyyy-mm-dd] files once their
  // stamp is 30+ days old (Trash keeps 30-day recovery, so total window is
  // generous). Sweep runs in the LEDGER's context: PL-898-015 machinery
  // folder first (where supersedes now land), then the ledger's own folder
  // and root (legacy placements). Best-effort; never blocks the backup.
  try {
    var home = getLedgerHomeFolder_(ss);
    var mach = getLedgerMachineryFolder_(ss);
    // home's parent too (PL-898-015 belt-and-braces): a retiree moved up one
    // level by supersede can never be orphaned from the sweep. Only files
    // whose name starts [SUPERSEDED are touched, so wide scanning is safe.
    var hpIt = home.getParents();
    var sSw = readSettings(ss);
    var archF = null;
    try { archF = getFolderRef(getLedgerMachineryFolder_(ss), sSw.archiveFolderName || (sSw.entityName + ' Finance Archive')).getFoldersByName('Superseded Ledgers').hasNext()
        ? getFolderRef(getLedgerMachineryFolder_(ss), sSw.archiveFolderName || (sSw.entityName + ' Finance Archive')).getFoldersByName('Superseded Ledgers').next() : null; } catch (eA) {}
    var iters = [mach, home, archF, DriveApp.getRootFolder()].filter(function (x) { return x; });
    if (hpIt.hasNext()) iters.push(hpIt.next());
    var cut = new Date(); cut.setDate(cut.getDate() - 30);
    iters.forEach(function(folder) {
      var hits = folder.getFilesByType(DriveApp.getFileById(ss.getId()).getMimeType());
      while (hits.hasNext()) {
        var hf = hits.next();
        var m = String(hf.getName()).match(/^\[SUPERSEDED (\d{4}-\d{2}-\d{2})\]/);
        if (m && new Date(m[1] + 'T00:00:00') < cut) hf.setTrashed(true);
      }
    });
  } catch (eSw) { Logger.log('superseded sweep: ' + eSw.message); }
}

function installDailyBackupTrigger() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  // PL-898-005: explicit re-enable also CLEARS the opt-out flag (a treasurer
  // who turned backups off and re-runs this expects them back on).
  try {
    var sh = ss.getSheetByName('_Settings');
    if (sh) {
      var lr = sh.getLastRow();
      var col = sh.getRange(1, 1, lr, 1).getValues();
      for (var io = 0; io < lr; io++) {
        if (String(col[io][0]) === ' BackupsOff') { sh.getRange(io + 1, 2).clearContent(); break; }
      }
    }
  } catch (eC) { Logger.log('clear BackupsOff: ' + eC.message); }
  removeBackupTriggers_();
  ScriptApp.newTrigger('runDailyRollingBackup').timeBased().everyDays(1).atHour(2).create();
  ss.toast('Daily Rolling Backups ON — 3-day history kept. Next run ~2am tonight.', 'Backup System Active', 5);
}

// PL-898-005: trigger management helpers. The trigger belongs to each book's
// OWN script context, so it cannot survive an upgrade (new book = new script,
// no triggers) — that is how books silently lost backups after every update
// (field: Ric, Auto Backups folder never appeared). Countermeasures:
//  1. startInitialSetup installs the trigger automatically (default-ON);
//  2. onOpen self-heal re-arms it in any set-up book that lacks it
//     (covers upgraded copies, restored copies, hand-made copies);
//  3. ' BackupsOff' in _Settings is the explicit opt-out;
//  4. runDailyRollingBackup stamps ' LastBackupRun' so status can prove life.
function removeBackupTriggers_() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'runDailyRollingBackup') ScriptApp.deleteTrigger(t);
  });
}

function backupTriggerInstalled_() {
  return ScriptApp.getProjectTriggers().some(function(t) {
    return t.getHandlerFunction() === 'runDailyRollingBackup';
  });
}

// Self-heal: silent, no UI, never blocks the menu. Only fires in a set-up
// book (Entity Name present) without an explicit opt-out.
function ensureBackupTrigger_(ss) {
  try {
    var s = readSettings(ss);
    if (!s.entityName) return;                    // not set up yet — setup will install
    if (s.backupsOff === 'yes') return;           // explicit opt-out honoured
    if (backupTriggerInstalled_()) return;        // healthy — nothing to do
    ScriptApp.newTrigger('runDailyRollingBackup').timeBased().everyDays(1).atHour(2).create();
    Logger.log('ensureBackupTrigger_: daily backup trigger re-armed (was lost — upgrade or copy)');
  } catch (eT) { Logger.log('ensureBackupTrigger_: ' + eT.message); }
}

// ============================================================
//  RESTORE FROM BACKUP
// ============================================================

function restoreFromBackup() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = readSettings(ss);
  var folderName = s.entityName + ' - Auto Backups';

  // Find backup folder — PL-890-005: the ledger's home folder FIRST (where
  // 8.9.4+ backups live), then My Drive root (where pre-8.9.4 backups were
  // created), so restores work on books upgraded from either layout.
  // PL-898-015: home here means the MACHINERY folder (see backup writer).
  var backupFolder = null;
  var homeHits = getLedgerMachineryFolder_(ss).getFoldersByName(folderName);
  if (homeHits.hasNext()) {
    backupFolder = homeHits.next();
  } else {
    var rootHits = DriveApp.getFoldersByName(folderName);
    if (rootHits.hasNext()) backupFolder = rootHits.next();
  }
  if (!backupFolder) {
    ui.alert('No Backups Found', 'No backup folder was found for "' + s.entityName + '".\n\nBackups are stored in a folder named "' + folderName + '" next to your ledger file (backups made before v8.9.4 may sit in My Drive root).', ui.ButtonSet.OK);
    return;
  }

  // List backup files (newest first)
  var files = backupFolder.getFiles();
  var fileArray = [];
  while (files.hasNext()) { fileArray.push(files.next()); }
  fileArray.sort(function(a, b) { return b.getDateCreated().getTime() - a.getDateCreated().getTime(); });

  if (fileArray.length === 0) {
    ui.alert('No Backups Found', 'The backup folder exists but contains no backup files.', ui.ButtonSet.OK);
    return;
  }

  // Build selection list
  var listText = 'Select a backup to restore (enter the number):\n\n';
  var tz = ss.getSpreadsheetTimeZone();
  fileArray.forEach(function(f, i) {
    var created = Utilities.formatDate(f.getDateCreated(), tz, 'dd MMM yyyy HH:mm');
    var size = (f.getSize() / 1024).toFixed(0) + ' KB';
    listText += (i + 1) + '. ' + f.getName() + '\n    Created: ' + created + ' | Size: ' + size + '\n\n';
  });

  var resp = ui.prompt('Restore from Backup', listText, ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  var idx = parseInt(resp.getResponseText(), 10) - 1;
  if (isNaN(idx) || idx < 0 || idx >= fileArray.length) {
    ui.alert('Invalid selection.');
    return;
  }

  var backupFile = fileArray[idx];
  var confirm = ui.alert('Confirm Restore',
    'This will RESTORE cashbook data from:\n\n' + backupFile.getName() + '\n\n' +
    'The current cashbook data will be REPLACED with the backup data.\n' +
    'Your current sheet structure, formulas, and settings will be preserved.\n\n' +
    'A snapshot of the current state will be saved first.\n\nProceed?',
    ui.ButtonSet.YES_NO);
  if (confirm !== ui.Button.YES) return;

  // Save current state first
  try { archiveLedgerToDrive(); } catch (e) {}

  // Open the backup file
  var backupSs = SpreadsheetApp.openById(backupFile.getId());
  var backupCb = backupSs.getSheetByName('1. Cashbook');
  if (!backupCb) {
    ui.alert('Restore Failed', 'The backup file does not contain a "1. Cashbook" sheet.', ui.ButtonSet.OK);
    return;
  }

  // Read all cashbook data from backup (14 columns A-N)
  var backupLastRow = backupCb.getLastRow();
  if (backupLastRow < 2) {
    ui.alert('Restore Failed', 'The backup file has no cashbook transactions to restore.', ui.ButtonSet.OK);
    return;
  }
  var backupData = backupCb.getRange(2, 1, backupLastRow - 1, 14).getValues();
  // Filter to rows with a date or description
  var validRows = backupData.filter(function(row) {
    return row[0] instanceof Date || (row[4] && String(row[4]).trim());
  });

  if (validRows.length === 0) {
    ui.alert('Restore Failed', 'No valid transaction rows found in the backup.', ui.ButtonSet.OK);
    return;
  }

  // Also restore _Settings (opening balances may have changed)
  var backupSettings = backupSs.getSheetByName('_Settings');
  var currentSettings = ss.getSheetByName('_Settings');
  if (backupSettings && currentSettings) {
    var bsData = backupSettings.getDataRange().getValues();
    // Find and update opening balances in current settings
    for (var i = 1; i < bsData.length; i++) {
      var key = bsData[i][0];
      var val = bsData[i][1];
      if (String(key).indexOf('Opening Balance') === 0 || key === 'Total Opening Cash') {
        // Find matching row in current settings
        var csData = currentSettings.getDataRange().getValues();
        var found = false;
        for (var j = 1; j < csData.length; j++) {
          if (csData[j][0] === key) {
            currentSettings.getRange(j + 1, 2).setValue(val);
            found = true;
            break;
          }
        }
        if (!found) {
          // Add the row
          currentSettings.getRange(currentSettings.getLastRow() + 1, 1, 1, 2).setValues([[key, val]]);
        }
      }
    }
  }

  // Also restore _Lists (categories, funds, banks may have been edited)
  var backupLists = backupSs.getSheetByName('_Lists');
  var currentLists = ss.getSheetByName('_Lists');
  if (backupLists && currentLists) {
    var blData = backupLists.getDataRange().getValues();
    // v8.6 (PL-860-004): layout-aware restore via shared helpers; categories are
    // unioned with cashbook usage and classified into the single-column + Type layout
    var layout = detectListsLayout(blData[0]);
    var funds = [], banks = [], bankDetails = [];
    // mixed-v83 → banks col C(idx 2), details E-G(idx 4-6); split-v85/single-v86 → banks col D(idx 3), details F-H(idx 5-7)
    var bankCol = (layout === 'mixed-v83') ? 2 : 3;
    var detCol = (layout === 'mixed-v83') ? 4 : 5;
    for (var r = 1; r < blData.length; r++) {
      if (blData[r][0]) funds.push(String(blData[r][0]).trim());
      if (blData[r][bankCol]) banks.push(String(blData[r][bankCol]).trim());
      if (blData[r][detCol]) bankDetails.push({ label: blData[r][detCol], bsb: blData[r][detCol + 1] || '', account: blData[r][detCol + 2] || '' });
    }

    // Categories: union of sheet list + cashbook usage, classified
    var pairs = collectCategoriesFromLists(blData, layout);
    var usage = harvestCashbookCategoryUsage(backupData);
    var prior = {};
    pairs.forEach(function(p) { if (p.type) prior[p.name] = p.type; });
    var names = pairs.map(function(p) { return p.name; });
    Object.keys(usage).forEach(function(n) { if (names.indexOf(n) === -1) names.push(n); });
    var cls = classifyCategories(names, usage, prior);
    var catRows = cls.income.slice().sort().map(function(c) { return [c, 'Income']; })
      .concat(cls.expense.slice().sort().map(function(c) { return [c, 'Expense']; }));
    currentLists.getRange(2, 2, 99, 2).clearContent();
    if (catRows.length) currentLists.getRange(2, 2, catRows.length, 2).setValues(catRows);

    if (funds.length > 0) {
      currentLists.getRange(2, 1, 99, 1).clearContent();
      currentLists.getRange(2, 1, funds.length, 1).setValues(funds.map(function(f) { return [f]; }));
    }
    if (banks.length > 0) {
      currentLists.getRange(2, 4, 99, 1).clearContent();
      currentLists.getRange(2, 4, banks.length, 1).setValues(banks.map(function(b) { return [b]; }));
      // Write bank details to cols F-H
      currentLists.getRange(2, 6, 99, 3).clearContent();
      bankDetails.forEach(function(bd, i) {
        currentLists.getRange(2 + i, 6, 1, 3).setValues([[bd.label, bd.bsb, bd.account]]);
      });
    }
  }

  // Clear current cashbook data rows (preserve header row 1 and formulas)
  var currentCb = ss.getSheetByName('1. Cashbook');
  var currentLastRow = currentCb.getLastRow();
  if (currentLastRow > 1) {
    // Clear data columns only (A, C-J, L-M) — preserve B, K, N (formula columns)
    currentCb.getRange(2, 1, currentLastRow - 1, 1).clearContent();  // A (Date)
    currentCb.getRange(2, 3, currentLastRow - 1, 8).clearContent();  // C-J
    currentCb.getRange(2, 12, currentLastRow - 1, 2).clearContent(); // L-M
  }

  // Write restored data into current cashbook (skip formula columns B, K, N)
  var rCount = validRows.length;
  currentCb.getRange(2, 1, rCount, 1).setValues(validRows.map(function(r) { return [r[0] instanceof Date ? normalizeDateOnly(r[0]) : r[0]]; }));
  currentCb.getRange(2, 3, rCount, 8).setValues(validRows.map(function(r) { return r.slice(2, 10); }));
  currentCb.getRange(2, 12, rCount, 2).setValues(validRows.map(function(r) { return r.slice(11, 13); }));

  // Refresh caches and recalculate
  refreshValidationCache();
  refreshDashboardBankTable();
  SpreadsheetApp.flush();

  ui.alert('Restore Complete',
    validRows.length + ' transactions restored from backup.\n\n' +
    'Settings (opening balances) and _Lists (categories, funds, banks) have also been restored.\n\n' +
    'A snapshot of the previous state was saved to your archive folder.',
    ui.ButtonSet.OK);
}

// ============================================================
//  HELPERS
// ============================================================

function getFolderRef(parent, name) {
  var it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function parseDate(str) {
  if (!str) return null;
  str = str.trim();
  var d = new Date(str);
  if (!isNaN(d.getTime())) return d;
  var parts = str.split(/[\/\-]/);
  if (parts.length === 3) {
    if (parseInt(parts[0], 10) <= 31) { d = new Date(parseInt(parts[2], 10), parseInt(parts[1], 10) - 1, parseInt(parts[0], 10)); }
    else { d = new Date(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10)); }
    if (!isNaN(d.getTime())) return d;
  }
  return null;
}

// ============================================================
//  REFRESH README (refactored to use shared helpers)
// ============================================================

function refreshReadmeOnly() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tz = ss.getSpreadsheetTimeZone();
  var readme = ss.getSheetByName('0. README');
  if (!readme) { ss.toast('0. README sheet not found.', 'Error', 5); return; }
  var s = readSettings(ss);
  var config = { entityName: s.entityName, fyLabel: s.fyLabel, fyStartDate: s.fyStartDate, fyEndDate: s.fyEndDate, cardTerminal: s.cardTerminal };
  try { var protections = readme.getProtections(SpreadsheetApp.ProtectionType.SHEET); protections.forEach(function(p) { p.remove(); }); } catch (e) {}
  readme.clearContents().clearFormats();
  var readmeContent = getReadmeContent(config, tz);
  styleReadme(readme, readmeContent);
  try { var p = readme.protect().setDescription('Structural protection'); p.removeEditors(p.getEditors()); } catch (e) {}
  ss.toast('0. README tab refreshed!', 'Success', 5);
}

// PL-890-003: README self-refresh — the page carries a version stamp (B2,
// written by styleReadme). When it lags the live library version, the README
// was rendered by an older build (pre-8.9 pages have no stamp at all), so
// rebuild it once. Silent no-op when current; never throws.
function ensureReadmeCurrent(ss) {
  try {
    var readme = ss.getSheetByName('0. README');
    if (!readme) return false;
    if (String(readme.getRange('B2').getValue()) === PRISM_VERSION) return false;
    refreshReadmeOnly();
    return true;
  } catch (e) { Logger.log('ensureReadmeCurrent: ' + e.message); return false; }
}

// PL-890-003: click-to-run — selecting A2 or A3 of the README fires Refresh
// README (A2 is the version line, A3 the labelled "CLICK HERE" instruction),
// so the natural reflex of clicking the instruction works and nobody has to
// memorise the menu. Selecting anywhere else is a no-op. Also self-refreshes
// a stale README first (version stamp behind the library — covers fresh
// copies, upgrades and in-place re-pins without anyone running anything).
function onSelectionChange(e) {
  try {
    if (!e || !e.range) return;
    var sh = e.range.getSheet();
    var ss = e.source || SpreadsheetApp.getActiveSpreadsheet();
    if (sh.getName() === 'Welcome' && ss.getId() === MASTER_TEMPLATE_ID &&
        e.range.getRow() === 37 && e.range.getColumn() === 3) {
      return;
    }
    if (sh.getName() !== '0. README') return;
    if (ensureReadmeCurrent(ss)) return;
    var r = e.range.getRow(), c = e.range.getColumn();
    if (c === 1 && (r === 2 || r === 3)) refreshReadmeOnly();
  } catch (eS) { Logger.log('onSelectionChange: ' + eS.message); }
}

// ============================================================
//  1-CLICK SAAS MIGRATION ENGINE
// ============================================================

var MASTER_TEMPLATE_ID = '1dV_ld-C_vSPM9Vn7EmSknLZMmzXI4InydxIKs_eSCpU';
// PL-8116-001: the library's OWN container — the "Master Script Holder"
// spreadsheet. It is infrastructure, not a ledger, and it must never present
// a Setup or Upgrade menu. onOpen returns immediately when ss.getId() is this.
var LIBRARY_HOST_ID = '1NJApgYjn79uKi_CzAquM9JZJRHbu2JI8C8o0NgyHZYE';
// PL-898-021 (PL-B16): the update beacon. A tiny version file in the Prism
// Books Drive folder, published anyone-with-link, holds the CURRENT release
// version. onOpen reads it with DriveApp — a scope every book already holds,
// so NO re-consent prompt ever (the PL-B05 rule that stalled this feature);
// no UrlFetch. Checked at most once per day per book (a ' BeaconChecked'
// stamp in _Settings, same pattern as ' LastBackupRun'); silent offline;
// toasts only when published > running. Ric updates the file at every cut.
var BEACON_FILE_ID = '11KPrykD58DtLP0PnvY0BlIQAcTh981zI';
var BEACON_TOAST_SECONDS = 15;
// PL-898-025: public URL of the published logo (anyone-with-link) for the
// container-side fallback insertion path (string primitive — survives the
// library→container boundary where the Blob does not).
var PRISM_LOGO_URL = 'https://drive.google.com/uc?export=download&id=1HUVxe05s_NEMkgfUPV-GSK3PgnUKC7Pb';

// PL-898-021: the beacon check. Reads the published version file (DriveApp —
// the scope every book already holds, so no re-consent ever), compares
// semantically against PRISM_VERSION, and toasts at most once a day when the
// book is behind. Every failure path is SILENT: offline, file missing or
// unreadable, malformed content — the book must never fail to open, or nag,
// because the beacon hiccupped. The ' BeaconChecked' stamp is written BEFORE
// the read: a transient failure must not turn into a read attempt on every
// single open; tomorrow's first open re-checks.
function checkForUpdateBeacon_(ss) {
  var sh = ss.getSheetByName('_Settings');
  if (!sh) return;
  var now = new Date();
  var lr = sh.getLastRow();
  var col = sh.getRange(1, 1, Math.max(lr, 1), 2).getValues();
  var stampRow = 0;
  for (var i = 0; i < lr; i++) {
    if (String(col[i][0]) === ' BeaconChecked') { stampRow = i + 1; break; }
  }
  if (stampRow && col[stampRow - 1][1]) {
    try {
      var last = col[stampRow - 1][1];
      if (last instanceof Date && (now - last) < 20 * 60 * 60 * 1000) return;   // checked today already
    } catch (eD) { Logger.log('beacon stamp: ' + eD.message); }
  }
  if (stampRow) {
    sh.getRange(stampRow, 2).setValue(now);
  } else {
    sh.getRange(lr + 1, 1).setValue(' BeaconChecked');
    sh.getRange(lr + 1, 2).setValue(now);
  }
  var raw;
  try {
    raw = DriveApp.getFileById(BEACON_FILE_ID).getBlob().getDataAsString('UTF-8');
  } catch (eR) {
    Logger.log('beacon read: ' + eR.message);
    return;                                    // silent: offline / missing / unshared
  }
  var pubS = String(raw).trim();
  var m = pubS.match(/^(\d+)\.(\d+)\.(\d+)$/);
  if (!m) return;                              // malformed beacon: silent
  var cur = String(PRISM_VERSION).match(/^(\d+)\.(\d+)\.(\d+)$/);
  if (!cur) return;
  // semantic compare: 8.9.10 must beat 8.9.9 (a string compare would not)
  var pub = [Number(m[1]), Number(m[2]), Number(m[3])];
  var run = [Number(cur[1]), Number(cur[2]), Number(cur[3])];
  for (var c = 0; c < 3; c++) {
    if (pub[c] > run[c]) {
      try {
        ss.toast('You are running Ledger Core v' + PRISM_VERSION + '. Current version: ' + pubS +
          '. Run ✨ Upgrade to Latest Version from the Ledger Tools menu.', '🆕 Update Available', BEACON_TOAST_SECONDS);
      } catch (eT) {}
      return;
    }
    if (pub[c] < run[c]) return;               // book is NEWER than published: never nag
  }
  // equal: book is current, stay silent
}

// PL-860-010: two-step upgrade — dry-run report first, migration only on Proceed.
function startUpgradeMigration() {
  if (!checkLicense()) return;
  var ui = SpreadsheetApp.getUi();

  // PL-872-002: never upgrade the Master Template (the mold) — even if
  // invoked from an old wrapper's stale menu entry.
  try {
    if (SpreadsheetApp.getActiveSpreadsheet().getId() === MASTER_TEMPLATE_ID) {
      ui.alert('Master Template',
        'This file is the Master Template — the mold new ledgers are built from.\n\n' +
        'Upgrades run in club ledger files ( Ledger Tools → ✨ Upgrade), never here.',
        ui.ButtonSet.OK);
      return;
    }
  } catch (eT) {}

  // PL-872-003: already-latest check. The file's build version is stamped in
  // _Settings at build/migration time. Same version → say so and make the
  // user consciously choose to re-build anyway.
  var s = readSettings(SpreadsheetApp.getActiveSpreadsheet());
  if (s.ledgerVersion === PRISM_VERSION) {
    var cont = ui.alert('Already on the Latest Version',
      'This ledger was built by Prism Ledger v' + PRISM_VERSION + ', which is the current version.\n\n' +
      'Upgrading again creates a fresh copy of the SAME version — only useful to rebuild a damaged file.\n\n' +
      'Continue anyway?', ui.ButtonSet.YES_NO);
    if (cont !== ui.Button.YES) return;
  }

  var resp = ui.alert('Upgrade Prism Ledger',
    'This creates a NEW upgraded copy of your ledger and transfers your data.\n\n' +
    'A backup of this file is taken first. If every verification check passes, the old file is renamed "[SUPERSEDED]" and moved to Trash (recoverable for 30 days). If anything fails, the old file is left untouched.\n\n' +
    'A dry-run report is shown before anything happens. Continue?', ui.ButtonSet.YES_NO);
  if (resp !== ui.Button.YES) return;

  // PASS 1: dry-run (read-only)
  var data = collectMigrationData(SpreadsheetApp.getActiveSpreadsheet());
  var st = data.stats;
  var row = function(k, v) { return '<tr><td style="padding:3px 10px 3px 0;color:#475569;">' + k + '</td><td><b>' + v + '</b></td></tr>'; };
  // PL-898-022: check the MOLD before the pour. The new book is a fresh copy
  // of the template (executeMigrationProcess), so it inherits the template's
  // CURRENT library pin and welcome sentinel — nothing in this flow can move
  // them (2026-10-11 Wedderburn: upgrade ran on stale-pin 104, new book said
  // 8.9.32 while the running code was newer; the repo/paste pack version is
  // irrelevant, only the template's saved state matters). The welcome
  // sentinel is the honest runtime proxy for "the template was re-pinned AND
  // reopened": warn loudly in the report the admin reviews before proceeding.
  var templateCheck = '';
  try {
    var tmpl = SpreadsheetApp.openById(MASTER_TEMPLATE_ID);
    var tmplSentinel = String(tmpl.getSheets()[0].getRange('B1').getValue());
    if (tmplSentinel !== WELCOME_SENTINEL) {
      templateCheck = row('⚠️ TEMPLATE IS STALE', 'welcome ' + (tmplSentinel || 'empty') +
        ', expected ' + WELCOME_SENTINEL + '. Open the Master Template once in the browser, re-check its Libraries pin, THEN upgrade. This upgrade would build the new book from the old mold.');
    } else {
      templateCheck = row('Template check', 'current (' + tmplSentinel + ') — new book inherits the latest mold');
    }
  } catch (eTmpl) {
    templateCheck = row('Template check', 'could not read the template (' + eTmpl.message + ') — verify its pin manually');
  }
  var dryHtml = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial,sans-serif;padding:16px;">' +
    '<h3 style="margin:0 0 10px;">Dry-Run Report</h3>' +
    '<table style="font-size:13px;border-collapse:collapse;">' +
    row('Source layout detected', st.layout) +
    row('Transactions to transfer', st.txns + ' (receipts ' + st.receipts.toFixed(2) + ' / payments ' + st.payments.toFixed(2) + ')') +
    row('Bank accounts', st.banks) +
    row('Categories', st.incomeCats + ' income, ' + st.expenseCats + ' expense') +
    row('Restricted fund blocks', st.fundBlocks) +
    row('Reconciliation state', st.recon ? 'found — will carry over' : 'none found') +
    row('Assets & Liabilities list', st.assets ? 'found — ' + st.assetsRows + ' row(s) will carry over' : 'none found') +
    templateCheck +
    '</table>' +
    (st.flagged.length ? '<p style="font-size:12px;color:#b45309;margin:10px 0 0;">Defaulted to Expense (review after upgrade in _Lists):<br>' + st.flagged.join(', ') + '</p>' : '') +
    '<p style="font-size:12px;color:#666;margin:12px 0 0;">Proceed with the upgrade?</p>' +
    '<div style="margin-top:12px;">' +
    '<button onclick="google.script.run' +
      '.withSuccessHandler(function(){google.script.host.close();})' +
      '.withFailureHandler(function(err){ alert(\'Could not start the upgrade: \' + err.message + \'\\n\\nThe bound script in this file is missing the migrationConfirmed function — re-paste the current bound script from MASTER-TEMPLATE.md (SYNC doc Step C), save, hard-refresh, and try again.\'); })' +
      '.migrationConfirmed()" ' +
      'style="padding:8px 18px;background:#0277BD;color:#fff;border:none;border-radius:4px;cursor:pointer;">Proceed</button> ' +
    '<button onclick="google.script.host.close()" style="padding:8px 18px;cursor:pointer;">Cancel</button>' +
    '</div></div>'
  ).setWidth(520).setHeight(400);
  ui.showModelessDialog(dryHtml, 'Upgrade Dry-Run');
}

// Called by the dry-run dialog's Proceed button (via wrapper forwarder).
function migrationConfirmed() {
  var ui = SpreadsheetApp.getUi();
  var progressHtml = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial,sans-serif;padding:30px;text-align:center;">' +
    '<h3>⏳ Upgrading Ledger...</h3>' +
    '<p style="color:#666;font-size:12px;">Creating backup, extracting data, building new ledger, and transferring transactions.</p>' +
    '<p style="color:#666;font-size:12px;">Please do not close this window.</p>' +
    '<div style="margin-top:20px;width:200px;height:6px;background:#e2e8f0;border-radius:3px;margin-left:auto;margin-right:auto;overflow:hidden;">' +
    '<div style="height:100%;width:30%;background:#2563eb;border-radius:3px;animation:pulse 1.5s ease-in-out infinite;"></div>' +
    '</div>' +
    '<style>@keyframes pulse{0%{width:10%}50%{width:70%}100%{width:10%}}</style>' +
    '</div>'
  ).setWidth(350).setHeight(200);
  ui.showModelessDialog(progressHtml, 'Upgrade in Progress');

  try {
    runDailyRollingBackup();
    var result = executeMigrationProcess(MASTER_TEMPLATE_ID);

    var v = result.verify;
    // PL-890-007: retire the old book ONLY on a fully verified upgrade —
    // renamed "[SUPERSEDED] …" and moved to Trash (30-day recovery). The
    // pre-upgrade backup already ran above; verification gates the cleanup,
    // so a failed check leaves the old file exactly where it was. The
    // confirmation dialog is shown BEFORE the trash step — the treasurer is
    // sitting in the old file, so the success message (with the new file's
    // link) must already be on screen when the file they are in is retired.
    var doRetire = v.ok;

    var html = HtmlService.createHtmlOutput(
      '<div style="font-family:Arial,sans-serif;padding:20px;text-align:center;">' +
      '<h2 style="color:' + (v.ok ? '#2E7D32' : '#b45309') + ';">' + (v.ok ? '✅ Upgrade Complete' : '⚠️ Upgrade Complete — Review') + '</h2>' +
      '<p style="font-size:13px;text-align:left;background:#f8fafc;padding:10px;border-radius:6px;">' + v.lines.join('<br>') + '</p>' +
      (result.flagged.length ? '<p style="font-size:12px;color:#b45309;text-align:left;">Categories defaulted to Expense (review in _Lists): ' + result.flagged.join(', ') + '</p>' : '') +
    // PL-898-003: retire is RENAME-ONLY (file stays in the folder, recoverable,
    // nightly sweep bins it after 30 days) — copy updated to match.
      (doRetire ? '<p style="font-size:12px;color:#475569;text-align:left;">🗄 Your previous ledger file is renamed "[SUPERSEDED <date>] …" and moved into your Finance Archive → Superseded Ledgers — nothing is deleted. The nightly sweep moves it to Trash after 30 days (recoverable even then).</p>' :
                 '<p style="font-size:12px;color:#475569;text-align:left;">Your old file remains in place' + (v.ok ? '' : ' (verification needs review)') + ' — safe to archive or delete once you are happy with the new ledger.</p>') +
      '<br><a href="' + result.url + '" target="_blank" style="display:inline-block;padding:12px 24px;background:#0277BD;color:#fff;text-decoration:none;border-radius:6px;font-weight:bold;font-size:14px;">Open New Ledger File</a>' +
      '</div>'
    ).setWidth(520).setHeight(560);
    ui.showModalDialog(html, v.ok ? 'Success' : 'Review Needed');

    if (doRetire) supersedeOldLedger_();

  } catch (err) {
    ui.alert('Migration Failed', 'An error occurred: ' + err.message + '\n\nYour data is safe — use ♻️ Restore Data from Backup to recover if needed.', ui.ButtonSet.OK);
  }
}

// PL-890-007: after a VERIFIED upgrade, retire this (old) book — rename
// "[SUPERSEDED] <original name>" and move to Trash. Trash is deliberate:
// recoverable for 30 days, so even a wrong cleanup is reversible. Never
// throws (best-effort cleanup; a failure must not scare the treasurer —
// the upgrade itself already succeeded and the backup exists).
// PL-898-003: rename-only retire. The old flow binned the source WHILE the
// user was sitting in it — Google replaces the open tab with the "File is in
// the bin" interstitial, burying the Success dialog and its "Open New Ledger
// File" button (field: Ric, twice). Now the upgrade only RENAMES to
// "[SUPERSEDED] …"; the tab stays alive, the link works like it always did,
// and the file stays fully recoverable. Aging out is the nightly sweep's job:
// installDailyBackupTrigger's onOpen tick bins any [SUPERSEDED] file older
// than 30 days (Trash keeps 30-day recovery, so nothing is lost sooner).
function supersedeOldLedger_() {
  try {
    var oldSs = SpreadsheetApp.getActiveSpreadsheet();
    if (oldSs.getId() === MASTER_TEMPLATE_ID) return false;   // never retire the mold
    var f = DriveApp.getFileById(oldSs.getId());
    if (String(f.getName()).indexOf('[SUPERSEDED') !== 0) {
      f.setName('[SUPERSEDED ' + Utilities.formatDate(new Date(), oldSs.getSpreadsheetTimeZone(), 'yyyy-MM-dd') + '] ' + f.getName());
    }
    // PL-898-015: move the retiree OUT of the ledger's folder when that
    // folder is the members-shared kind. At this moment the NEW book already
    // sits beside the old one, so "only the ledger" can never hold —
    // supersede uses its own rule instead: home has NO subfolders and AT
    // MOST ONE other file (in the upgrade flow that one is the new book;
    // a stray document moving out is harmless and still swept at day 30 —
    // whereas NOT moving leaves TWO books visible to members).
    // Destination: the parent folder — or, for a ROOT-LEVEL Current Ledger
    // (PL-898-015b, Ric's layout), My Drive root, which members never see.
    try {
      var home = getLedgerHomeFolder_(oldSs);
      var hp = home.getParents();
      var membersStyle = false;
      if (!home.getFolders().hasNext() && home.getId() !== DriveApp.getRootFolder().getId()) {
        var others = 0;
        var fs = home.getFiles();
        while (fs.hasNext()) {
          var sf = fs.next();
          if (String(sf.getId()) === String(oldSs.getId())) continue;
          others++;
          if (others > 1) break;
        }
        membersStyle = others <= 1;
      }
      if (membersStyle) {
        // PL-898-017 (Ric): retirees belong in the club's historical store,
        // not loose in the machinery folder — move into
        // "<Entity> Finance Archive / Superseded Ledgers" (created on demand).
        // The nightly sweep still collects them there after 30 days.
        var sSup = readSettings(oldSs);
        var machF = getLedgerMachineryFolder_(oldSs);
        var archF = getFolderRef(machF, sSup.archiveFolderName || (sSup.entityName + ' Finance Archive'));
        var supF = getFolderRef(archF, 'Superseded Ledgers');
        f.moveTo(supF);
      }
    } catch (eMv) { Logger.log('supersede move: ' + eMv.message); }
    Logger.log('supersedeOldLedger_: old book renamed [SUPERSEDED] (binning deferred to nightly sweep)');
    return true;
  } catch (e) {
    Logger.log('supersedeOldLedger_ failed: ' + e.message);
    return false;
  }
}

// PL-860-009: PASS 1 — read-only collection of everything the migration needs.
// Used by the dry-run dialog (no writes) and by executeMigrationProcess.
function collectMigrationData(sourceSs) {
  var s = readSettings(sourceSs);
  var data = { settings: s, layout: 'empty', banks: [], fundNames: [], fundBlocks: [],
               reconState: null, reconLog: null, cbData: [], validRows: [],
               categories: { income: [], expense: [], flagged: [] }, stats: {} };

  // Cashbook
  var cashbook = sourceSs.getSheetByName('1. Cashbook');
  var lastRow = cashbook ? cashbook.getLastRow() : 1;
  data.cbData = lastRow > 2 ? cashbook.getRange(3, 1, lastRow - 2, 14).getValues() : [];
  data.validRows = data.cbData.filter(function(row) {
    return row[0] instanceof Date || (row[4] && String(row[4]).trim());
  });

  // _Lists: layout + banks + funds + categories
  var lists = sourceSs.getSheetByName('_Lists');
  if (lists) {
    var listsData = lists.getDataRange().getValues();
    if (listsData.length > 0) {
      data.layout = detectListsLayout(listsData[0]);
      // Bank columns by layout: mixed-v83 → banks col C(idx2), details E-G(idx4-6);
      // split-v85 / single-v86 → banks col D(idx3), details F-H(idx5-7)
      var bankColIdx = (data.layout === 'mixed-v83') ? 2 : 3;
      var detIdx = (data.layout === 'mixed-v83') ? 4 : 5;
      for (var r = 1; r < listsData.length; r++) {
        var f = listsData[r][0];
        if (f && String(f).trim() && String(f).trim() !== 'General') data.fundNames.push(String(f).trim());
        if (listsData[r][bankColIdx]) {
          data.banks.push({
            label: String(listsData[r][bankColIdx]).trim(),
            bsb: listsData[r][detIdx + 1] || '',
            account: listsData[r][detIdx + 2] || '',
            ob: s.openingBalances[listsData[r][bankColIdx]] || 0
          });
        }
      }
      // Categories: union of sheet list + every category used in the cashbook, classified
      var pairs = collectCategoriesFromLists(listsData, data.layout);
      var usage = harvestCashbookCategoryUsage(data.cbData);
      var prior = {};
      pairs.forEach(function(p) { if (p.type) prior[p.name] = p.type; });
      var names = pairs.map(function(p) { return p.name; });
      Object.keys(usage).forEach(function(n) { if (names.indexOf(n) === -1) names.push(n); });
      data.categories = classifyCategories(names, usage, prior);
      Logger.log('Migration collect: layout=' + data.layout + ', banks=' + data.banks.length +
        ', funds=' + data.fundNames.length + ', cats=' + names.length +
        ' (income=' + data.categories.income.length + ', expense=' + data.categories.expense.length +
        ', flagged=' + data.categories.flagged.length + ')');
    }
  }

  // Restricted fund blocks (name + linked bank + opening balance) from the funds tab
  var ftab = sourceSs.getSheetByName('3. Restricted Funds');
  if (ftab) {
    var fv = ftab.getRange(1, 1, Math.min(Math.max(ftab.getLastRow(), 1), 60), 2).getValues();
    for (var i = 0; i < fv.length; i++) {
      if (String(fv[i][0] || '').trim() === 'Fund:' && fv[i][1]) {
        data.fundBlocks.push({
          name: String(fv[i][1]).trim(),
          // PL-898-036: trim-tolerant label match (a stray space used to fall
          // through to the blank fallback and lose every opening balance).
          linkedBank: (fv[i + 1] && String(fv[i + 1][0] || '').trim() === 'Linked bank account:') ? String(fv[i + 1][1] || '').trim() : '',
          openingBalance: (fv[i + 2] && String(fv[i + 2][0] || '').trim() === 'Opening balance (FY start):') ? (Number(fv[i + 2][1]) || 0) : 0
        });
        i += 6; // skip to next block
      }
    }
  }
  // Fallback: synthesize blocks from fund names if the tab held none
  if (data.fundBlocks.length === 0) {
    data.fundBlocks = data.fundNames.map(function(f) { return { name: f, linkedBank: '', openingBalance: 0 }; });
  }

  // Recon state — detect layout by label position
  var rec = sourceSs.getSheetByName('2. Bank Reconciliation');
  if (rec) {
    var a3 = String(rec.getRange('A4').getValue() || '');
    var a7 = String(rec.getRange('A8').getValue() || '');
    // PL-873-007: columnar source layout — carry EVERY account's state
    if (String(rec.getRange('A5').getValue()) === 'Statement Period →') {
      data.reconStates = [];
      for (var rc = 2; ; rc++) {
        var rnm = rec.getRange(5, rc).getValue();
        if (!rnm) break;
        data.reconStates.push({ bank: String(rnm), from: rec.getRange(6, rc).getValue() || null,
                                to: rec.getRange(7, rc).getValue() || null,
                                closing: Number(rec.getRange(17, rc).getValue()) || 0 });
      }
      data.reconState = data.reconStates.length ? data.reconStates[0] : null;
    } else if (a7.indexOf('Statement From') !== -1) {
      // v8.4+ layout: B4 bank, B7 from, B8 to, B19 statement closing
      data.reconState = { bank: rec.getRange('B5').getValue() || null,
                          from: rec.getRange('B8').getValue() || null,
                          to: rec.getRange('B9').getValue() || null,
                          closing: Number(rec.getRange('B20').getValue()) || 0 };
    } else if (a3.indexOf('Statement Verification') !== -1) {
      // Old layout: B4 bank, B3 verification date → maps to 'to'; find closing by label scan
      var closing = null;
      var colA = rec.getRange(1, 1, Math.min(Math.max(rec.getLastRow(), 1), 30), 2).getValues();
      for (var j = 0; j < colA.length; j++) {
        if (String(colA[j][0]).toLowerCase().indexOf('closing') !== -1 && colA[j][1] !== '' && !isNaN(Number(colA[j][1]))) {
          closing = Number(colA[j][1]);
        }
      }
      data.reconState = { bank: rec.getRange('B5').getValue() || null, from: null,
                          to: rec.getRange('B4').getValue() || null, closing: closing };
    }
  }
  var logSheet = sourceSs.getSheetByName('_ReconLog');
  if (logSheet && logSheet.getLastRow() > 1) {
    data.reconLog = logSheet.getRange(2, 1, logSheet.getLastRow() - 1, logSheet.getLastColumn()).getValues();
  }

  // PL-890-001: Assets & Liabilities tab (v8.9+ books) — carry the completed
  // year-end list across the upgrade. Absent (pre-8.9) or never-completed
  // tabs yield null, so fresh books start from the pre-seeded template.
  var alTab = sourceSs.getSheetByName('6. Assets & Liabilities');
  data.assetsState = (alTab && alTab.getLastRow() >= AL_LAYOUT.aFirst) ?
    extractAssetsState(alTab.getRange(7, 1, 30, 4).getValues()) : null;

  // PL-898-027: carry the I&E committee-notes cell across the upgrade.
  var srcIe = sourceSs.getSheetByName('5. Income & Expenditure');
  data.ieNotes = srcIe ? readIeNotes_(srcIe) : '';

  // Stats for the dry-run report and post-migration verification
  data.stats = {
    txns: data.validRows.length,
    receipts: data.validRows.reduce(function(t, r) { return t + (Number(r[8]) || 0); }, 0),
    payments: data.validRows.reduce(function(t, r) { return t + (Number(r[9]) || 0); }, 0),
    banks: data.banks.length,
    incomeCats: data.categories.income.length,
    expenseCats: data.categories.expense.length,
    flagged: data.categories.flagged,
    fundBlocks: data.fundBlocks.length,
    recon: !!data.reconState,
    assets: !!data.assetsState,
    assetsRows: data.assetsState ? data.assetsState.rows.length : 0,
    layout: data.layout
  };
  return data;
}

// PL-860-009: PASS 2 — build + inject + verify.
function executeMigrationProcess(templateId, preCollected) {
  var oldSs = SpreadsheetApp.getActiveSpreadsheet();
  var data = preCollected || collectMigrationData(oldSs);
  var s = data.settings;
  var tz = oldSs.getSpreadsheetTimeZone();

  var newFile = DriveApp.getFileById(templateId).makeCopy(s.entityName + ' Ledger — Upgraded ' +
    Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HHmm'));
  var newSs = SpreadsheetApp.openById(newFile.getId());

  // PL-872-004: the upgraded file belongs where the SOURCE file lives, not in
  // My Drive root. makeCopy() without a folder drops it in the executing
  // user's root — treasurers then work on the wrong file (1-Sep incident:
  // output created in My Drive while the club's live files sat in
  // Treasury/2026). Move it next to the source; non-fatal if it fails.
  var outputLocation = 'My Drive (root)';
  try {
    var srcParents = DriveApp.getFileById(oldSs.getId()).getParents();
    if (srcParents.hasNext()) {
      newFile.moveTo(srcParents.next());
      outputLocation = 'source folder';
    }
  } catch (eMove) {
    Logger.log('Migration: could not move output to source folder: ' + eMove.message);
  }

  var fyStartDate = s.fyStartDate instanceof Date ? s.fyStartDate : new Date(s.fyStartDate);
  var fyEndDate = s.fyEndDate instanceof Date ? s.fyEndDate : new Date(s.fyEndDate);
  var fyLabel = (fyStartDate.getMonth() === 6 && fyStartDate.getDate() === 1) ?
    fyStartDate.getFullYear() + '-' + String(fyEndDate.getFullYear()).slice(2) :
    'FY ' + Utilities.formatDate(fyStartDate, tz, 'MMM yyyy');

  var openingBals = s.openingBalances;
  var totalBankCash = 0;
  data.banks.forEach(function(b) { totalBankCash += b.ob; });
  openingBals['Total'] = totalBankCash;
  openingBals['General'] = totalBankCash;

  var config = {
    targetSs: newSs,
    entityName: s.entityName,
    fyLabel: fyLabel,
    fyStartDate: normalizeDateOnly(fyStartDate),
    fyEndDate: normalizeDateOnly(fyEndDate),
    bankAccounts: data.banks,
    restrictedFunds: data.fundNames,
    fundBlocks: data.fundBlocks,
    openingBalances: openingBals,
    incomeCategories: data.categories.income.slice().sort(),
    expenseCategories: data.categories.expense.slice().sort(),
    cardTerminal: s.cardTerminal || 'None',
    reconState: data.reconState,
    reconStates: data.reconStates || null,
    reconStartStates: (function() {
      // PL-896-001: carry-forward truth from the old book's _ReconLog —
      // last archived To + 1 per bank. Empty when the old book has no log.
      if (!data.reconLog || !data.reconLog.length) return null;
      var starts = deriveReconStartsFromLogRows_(data.reconLog);
      return Object.keys(starts).length ? starts : null;
    })(),
    reconLogRows: data.reconLog || null,
    assetsState: data.assetsState || null,
    ieNotes: data.ieNotes || ''
  };

  Logger.log('Migration: Calling buildLedgerSystem — ' + config.bankAccounts.length + ' banks, ' +
    config.fundBlocks.length + ' fund blocks, ' +
    (config.incomeCategories.length + config.expenseCategories.length) + ' categories');
  buildLedgerSystem(config);
  // PL-898-005: the nightly-backup trigger CANNOT survive an upgrade (new
  // book = new script context). Re-arm it here so upgraded books never
  // silently lose backups — the exact field failure Ric hit.
  try { ensureBackupTrigger_(newSs); } catch (eBk) { Logger.log('migration backup trigger: ' + eBk.message); }
  SpreadsheetApp.flush();

  // PL-890-002: A&L self-heal — Phase 10c failures are caught+logged inside
  // buildLedgerSystem, so re-check the tab exists here and rebuild it once
  // (with the carried state) before verification runs.
  var alSelfHealed = ensureAssetsLiabilitiesSheet(newSs, config);

  // PL-871-007: README self-heal — Phase 6 failures are caught+logged inside
  // buildLedgerSystem (transient Sheets backend errors, PL-B02), so re-check A1
  // here and rebuild the README once before declaring the build done.
  var readmeSheet = newSs.getSheetByName('0. README');
  var readmeOk = !!readmeSheet && String(readmeSheet.getRange('A1').getValue()).trim() !== '';
  if (!readmeOk && readmeSheet) {
    try {
      styleReadme(readmeSheet, getReadmeContent(config, tz));
      SpreadsheetApp.flush();
      readmeOk = String(readmeSheet.getRange('A1').getValue()).trim() !== '';
    } catch (e) { Logger.log('README self-heal error: ' + e.message); }
  }

  // PL-871-008: _Settings/_Permissions self-heal — Phase 4/5 failures are
  // caught+logged inside buildLedgerSystem (same blind spot PL-B02 fixed for
  // the README; 2026-08-31 v52 run shipped a complete ledger with blank
  // _Settings, killing the Square menu gate). Both are pure writes from
  // config, so an idempotent retry is safe.
  var settingsSheet = newSs.getSheetByName('_Settings');
  var permSheet = newSs.getSheetByName('_Permissions');
  var settingsOk = !!settingsSheet && String(settingsSheet.getRange('A1').getValue()) === 'System Parameter';
  var permOk = !!permSheet && String(permSheet.getRange('A1').getValue()) === 'Permission Setting';
  if (!settingsOk && settingsSheet) {
    try {
      writeSettingsSheet(settingsSheet, config);
      SpreadsheetApp.flush();
      settingsOk = String(settingsSheet.getRange('A1').getValue()) === 'System Parameter';
    } catch (e) { Logger.log('_Settings self-heal error: ' + e.message); }
  }
  if (!permOk && permSheet) {
    try {
      writePermissionsSheet(permSheet);
      SpreadsheetApp.flush();
      permOk = String(permSheet.getRange('A1').getValue()) === 'Permission Setting';
    } catch (e) { Logger.log('_Permissions self-heal error: ' + e.message); }
  }

  // Inject old cashbook data.
  // PL-897-007: the 8.9.6-era inject wrote A | C..J | L..M as THREE separate
  // band writes with a 14-column sheet under it — the same split-write design
  // that desynced rows in the sorter (PL-897-006). Field evidence 2026-09-29:
  // a live upgrade produced dates sorted as their own list beside stale data
  // (description/amounts stuck in old order). The inject now uses the SAME
  // array-aware run-write as the sorter (one read of A..N values+formulas,
  // array columns never written, everything else written as contiguous
  // non-array runs), then sorts, then VERIFY-GATES: dates and Ref/Description
  // must still be row-aligned or the migration reports ✗ loudly.
  var newCb = newSs.getSheetByName('1. Cashbook');
  var validRows = data.validRows;
  if (newCb && validRows.length > 0) {
    var rCount = validRows.length;
    var W2 = 14, MAXR2 = 999;
    var existFmls = newCb.getRange(2, 1, MAXR2, W2).getFormulas();
    var colIsArr2 = [];
    for (var c2 = 0; c2 < W2; c2++) {
      var fc = 0, fr = -1;
      for (var r2 = 0; r2 < MAXR2; r2++) { if (existFmls[r2][c2] !== '') { fc++; fr = r2; } }
      colIsArr2[c2] = (fc === 1 && fr === 0);
    }
    var outRows2 = validRows.map(function(r) {
      var row = [];
      for (var c3 = 0; c3 < W2; c3++) {
        if (colIsArr2[c3]) { row.push(''); continue; }   // array col: never written
        if (c3 === 0) { row.push(r[0] instanceof Date ? normalizeDateOnly(r[0]) : r[0]); continue; }
        row.push(r[c3]);                                  // same A..N layout: direct copy
      }
      return row;
    });
    var runs2 = [];
    for (var rc = 0; rc < W2; rc++) {
      if (colIsArr2[rc]) continue;
      var lastRun = runs2[runs2.length - 1];
      if (lastRun && rc === lastRun.c0 + lastRun.n) lastRun.n++;
      else runs2.push({ c0: rc, n: 1 });
    }
    runs2.forEach(function(run) {
      var rv = outRows2.map(function(row) { return row.slice(run.c0, run.c0 + run.n); });
      newCb.getRange(2, 1 + run.c0, rCount, run.n).setValues(rv);
    });
    // PL-896-002: normalise into month blocks (newest month first) so
    // every upgrade lays the cashbook out consistently — and so books
    // predating the month-block layout are converted once, here.
    try { sortCashbookChronologically(newSs); } catch (eSort) { Logger.log('migration sort: ' + eSort.message); }
    // PL-896-003 (PL-B09): unhide the Net column (K) on books upgraded from
    // versions that hid it at build — same self-heal class as the README fix.
    try { newCb.showColumns(11); } catch (eK) {}
    Logger.log('Migration: Injected ' + rCount + ' rows');
  } else {
    Logger.log('Migration: No valid rows to write. newCb=' + (!!newCb) + ', validRows=' + validRows.length);
  }

  // Copy recon archive log if present
  if (data.reconLog && data.reconLog.length) {
    var newLog = newSs.getSheetByName('_ReconLog');
    if (newLog) newLog.getRange(2, 1, data.reconLog.length, data.reconLog[0].length).setValues(data.reconLog);
  }
  // PL-896-001: the migration MUST deliver the old book's reconciliation
  // history. Previously this block wrote only "if the sheet already
  // exists" — _ReconLog never exists in a fresh build, so the log was
  // collected from the old book and silently dropped. The hidden log is
  // now created (ensureReconLogSheet) and the rows written, so the
  // carry-forward truth and the audit trail survive every upgrade.
  if (config.reconLogRows && config.reconLogRows.length) {
    try {
      var recLog = ensureReconLogSheet(newSs);
      var existing = recLog.getLastRow() > 1 ?
        recLog.getRange(2, 1, recLog.getLastRow() - 1, Math.max(1, recLog.getLastColumn())).getValues() : [];
      var seen = {};
      existing.forEach(function(r) { seen[String(r[1]) + '|' + String(r[3])] = true; });
      var fresh = config.reconLogRows.filter(function(r) {
        return !seen[String(r[1]) + '|' + String(r[3])];
      });
      if (fresh.length) {
        recLog.getRange(recLog.getLastRow() + 1, 1, fresh.length, config.reconLogRows[0].length).setValues(fresh);
      }
    } catch (eLog) { Logger.log('Migration: _ReconLog write failed: ' + eLog.message); }
  }

  SpreadsheetApp.flush();
  refreshDashboardBankTable(newSs);
  SpreadsheetApp.flush();

  // PASS 3: verification — re-read the new file and compare against source stats
  var verify = { ok: true, lines: [] };
  var checkCb = newSs.getSheetByName('1. Cashbook');
  // PL-896-002: month title rows carry text only in column D — this filter
  // (date in A OR text in E) skips them, so titles never count as txns.
  var newRows = checkCb.getRange(2, 1, 998, 10).getValues().filter(function(r) {
    return r[0] instanceof Date || (r[4] && String(r[4]).trim());
  });
  var newReceipts = newRows.reduce(function(t, r) { return t + (Number(r[8]) || 0); }, 0);
  var newPayments = newRows.reduce(function(t, r) { return t + (Number(r[9]) || 0); }, 0);
  function chk(label, expected, actual) {
    var ok = Math.abs(expected - actual) < 0.005;
    if (!ok) verify.ok = false;
    verify.lines.push((ok ? '✓ ' : '✗ ') + label + ': ' + actual + (ok ? '' : ' (expected ' + expected + ')'));
  }
  chk('Transactions', data.stats.txns, newRows.length);
  chk('Receipts total', data.stats.receipts, newReceipts);
  chk('Payments total', data.stats.payments, newPayments);
  // PL-897-007: row-alignment gate — every (date, Ref) pair collected from
  // the old book must exist IDENTICALLY in the new book. This is the loud
  // tripwire for any date/data desync (the field failure behind the split-
  // write refactor): mis-paired rows now fail the verification report
  // instead of silently shipping.
  var oldPairs = {};
  var pairTotal = 0;
  data.validRows.forEach(function(r) {
    if (r[0] instanceof Date && r[3] && String(r[3]).trim()) {
      oldPairs[String(r[3]).trim() + '|' + normalizeDateOnly(r[0]).getTime()] = true;
      pairTotal++;
    }
  });
  if (pairTotal > 0) {
    var pairBad = 0;
    newRows.forEach(function(r) {
      if (r[0] instanceof Date && r[3] && String(r[3]).trim()) {
        if (!oldPairs[String(r[3]).trim() + '|' + r[0].getTime()]) pairBad++;
      }
    });
    var pairOk = pairBad === 0;
    if (!pairOk) verify.ok = false;
    verify.lines.push((pairOk ? '✓ ' : '✗ ') + 'Cashbook row alignment: ' +
      (pairOk ? 'date/Ref pairs intact (' + pairTotal + ')' :
        pairBad + ' of ' + pairTotal + ' row(s) MISALIGNED — restore the original pre-upgrade book and upgrade THAT (this copy was already damaged)'));
  }
  var newLists = newSs.getSheetByName('_Lists');
  var newCatCount = newLists.getRange(2, 2, 99, 1).getValues().flat().filter(Boolean).length;
  chk('Categories', data.stats.incomeCats + data.stats.expenseCats, newCatCount);
  var newFundCount = newSs.getSheetByName('3. Restricted Funds')
    .getRange(1, 1, 60, 1).getValues().flat().filter(function(v) { return v === 'Fund:'; }).length;
  chk('Fund blocks', data.stats.fundBlocks, newFundCount);
  // PL-890-001/002: A&L carry-over — verify every carried row landed at its
  // coordinates on the rebuilt tab (item text + value). A MISSING tab is a
  // hard ✗ (Phase 10c swallowed a failure and the self-heal could not run) —
  // it must never masquerade as "fresh list".
  var newAl = newSs.getSheetByName('6. Assets & Liabilities');
  var alOk = true;
  if (!newAl) {
    alOk = false;
    verify.lines.push('✗ Assets & Liabilities tab missing' + (alSelfHealed ? ' (self-heal attempted — check logs)' : ' — fix: re-run the upgrade or run ensureAssetsLiabilitiesSheet'));
  } else if (data.assetsState && data.assetsState.rows.length) {
    var alVals = newAl.getRange(6, 1, 30, 4).getValues();
    var alLanded = 0;
    data.assetsState.rows.forEach(function(ar) {
      var vr = alVals[ar.row - 6] || ['', '', '', ''];
      var sameItem = String(vr[0]).trim() === String(ar.item || '').trim();
      var sameVal = (ar.value === '' || ar.value === null) ? (vr[2] === '' || vr[2] === null) : (Number(vr[2]) === Number(ar.value));
      if (sameItem && sameVal) alLanded++;
    });
    alOk = (alLanded === data.assetsState.rows.length);
    verify.lines.push((alOk ? '✓ ' : '✗ ') + 'Assets & Liabilities carried: ' + alLanded + ' row(s)' + (alOk ? '' : ' (expected ' + data.assetsState.rows.length + ')'));
  } else {
    verify.lines.push('ℹ️ Assets & Liabilities: fresh list (nothing to carry)');
  }
  if (alSelfHealed) verify.lines.push('ℹ️ Assets & Liabilities tab was missing after the build — self-healed (re-check its contents).');
  if (!alOk) verify.ok = false;
  // PL-871-007: surface README state — previously invisible (Phase 6 catch+log)
  if (!readmeOk) verify.ok = false;
  verify.lines.push((readmeOk ? '✓ ' : '✗ ') + 'README populated' + (readmeOk ? '' : ' — fix: run refreshReadmeOnly in the new file'));
  // PL-871-008: surface _Settings/_Permissions state
  if (!settingsOk) verify.ok = false;
  verify.lines.push((settingsOk ? '✓ ' : '✗ ') + 'Settings populated' + (settingsOk ? '' : ' — fix: copy _Settings A:B from the source file'));
  if (!permOk) verify.ok = false;
  verify.lines.push((permOk ? '✓ ' : '✗ ') + 'Permissions populated' + (permOk ? '' : ' — fix: copy _Permissions A1:B3 from the source file'));
  // PL-872-004: where the output file landed (informational, never flips ok)
  verify.lines.push('ℹ️ New file saved in: ' + outputLocation + (outputLocation === 'My Drive (root)' ? ' — move it to your ledger folder' : ''));

  Logger.log('Migration: Verification ' + (verify.ok ? 'OK' : 'MISMATCH') + ' — ' + verify.lines.join(' | '));

  return { url: newSs.getUrl(), txnCount: validRows.length, bankCount: data.banks.length,
           fundCount: data.fundBlocks.length, flagged: data.categories.flagged, verify: verify };
}
