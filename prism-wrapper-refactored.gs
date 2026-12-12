/**
 * Master Template Bound Script (Wrapper) — Prism Ledger
 * Copyright Prism Business Initiatives
 *
 * WRAPPER_VERSION: 8.7.12  (pairs with LedgerCore library PRISM_VERSION 8.13.19+)
 * Support: support@prismbusiness.au
 *
 * PL-872-001: onOpen now passes WRAPPER_VERSION to the library — a toast warns
 * when this bound script is older than the pinned library version.
 * PL-890-003: onSelectionChange forwarder — README A2/A3 click-to-refresh.
 * PL-896-002: sortCashbookByDate forwarder — ↕️ Sort Cashbook by Date menu item.
 * PL-898-002: rebuildBankReconciliation forwarder — 🔁 Rebuild Bank Reconciliation.
 * PL-898-006: seedReconLog forwarder — 🌱 Seed Recon Log (first upgrade).
 * PL-898-019: getSquareImportHistory forwarder — 💳 Import Square Report
 *   "🕘 View past imports" panel. Shipped v8.8.0 library-only: the dialog's
 * PL-898-024: applyWelcomeLogo forwarder — 🖼 Apply Welcome Logo (template
 *   branding finisher; library 8.9.36).
 * PL-B27: showNewTransactionDialog + addCashbookTxn forwarders — ➕ New Transaction
 *   entry panel (library 8.13.19).
 * PL-B24: checkThisMonth forwarder — 🔎 Check This Month (library 8.13.18).
 * PL-B23: openSuspenseClearing + getSuspenseEntries + applySuspenseClearing
 *   forwarders — the 🧹 Clear Suspense Account menu item (library 8.13.17).
 * PL-898-025: applyWelcomeLogo implemented LOCALLY (8.7.9) — the library Blob
 *   does not survive the library→container boundary; this container version
 *   tries the blob via library helper, then the URL primitive path.
 *   google.script.run resolves against THIS script, so without a forwarder
 *   the panel failed silently in every book. Guarded now by
 *   test/wrapper-endpoints.test.js (every menu/run/trigger endpoint must
 *   have a forwarder).
 * LESSON (Ric, 2026-09-30): the header comment lagged the variable across two
 * bumps — keep this line in the same patch as the WRAPPER_VERSION change.
 *
 * This is the CONTAINER script that lives inside the Master Google Sheet.
 * It forwards all calls to the LedgerCore library to protect the IP.
 *
 * IMPORTANT: Every function in the library that is called by:
 *   - Menu items (onOpen)
 *   - google.script.run (from HTML forms)
 *   - Time-based triggers
 * MUST have a forwarder here, or it will fail silently.
 *
 * Change tracking: bump WRAPPER_VERSION on every edit and log the change
 * in CHANGELOG.md (developer changelog).
 */

var WRAPPER_VERSION = '8.7.12';

function getWrapperVersion() { return WRAPPER_VERSION; }

function onOpen(e) {
  try {
    LedgerCore.onOpen(e, WRAPPER_VERSION);  // PL-872-001: handshake — library warns when this script is stale
  } catch (err) {
    Logger.log('LedgerCore.onOpen failed: ' + err.message);
    try {
      SpreadsheetApp.getUi().alert(
        '⚠️ Ledger Tools',
        'The Ledger Tools system could not load.\n\nError: ' + err.message +
        '\n\nPlease contact support: support@prismbusiness.au',
        SpreadsheetApp.getUi().ButtonSet.OK
      );
    } catch (e2) {
      // UI not available yet — silent fail on auto-open
    }
  }
}

function onEdit(e) {
  try {
    LedgerCore.onEdit(e);
  } catch (err) {
    Logger.log('LedgerCore.onEdit failed: ' + err.message);
  }
}

function onSelectionChange(e) {
  try {
    LedgerCore.onSelectionChange(e);
  } catch (err) {
    Logger.log('LedgerCore.onSelectionChange failed: ' + err.message);
  }
}

// --- Forwarder Functions ---
// Menu items
function setupAndBuildLedger()        { LedgerCore.setupAndBuildLedger(); }
function startUpgradeMigration()      { LedgerCore.startUpgradeMigration(); }
function showSplitTxnWizard()         { LedgerCore.showSplitTxnWizard(); }
function goToCategories()             { LedgerCore.goToCategories(); }
function addCategory()                { LedgerCore.addCategory(); }
function sortCategoriesByType()       { LedgerCore.sortCategoriesByType(); }
function sortCashbookByDate()         { LedgerCore.sortCashbookByDate(); }
function rebuildBankReconciliation()  { LedgerCore.rebuildReconSheet(); }
function seedReconLog()               { LedgerCore.seedReconLog(); }
function rebuildIncomeExpenditure()   { LedgerCore.rebuildIncomeExpenditure(); }
function toggleFormulaProtection()    { LedgerCore.toggleFormulaProtection(); }
function temporaryUnlock()            { LedgerCore.temporaryUnlock(); }
function relockNow()                  { LedgerCore.relockNow(); }
function archiveLedgerToDrive()       { LedgerCore.archiveLedgerToDrive(); }
function archiveReconciliation()      { LedgerCore.archiveReconciliation(); }
function installArchiveTrigger()      { LedgerCore.installArchiveTrigger(); }
function installDailyBackupTrigger()  { LedgerCore.installDailyBackupTrigger(); }
function restoreFromBackup()          { LedgerCore.restoreFromBackup(); }
function showAbout()                  { LedgerCore.showAbout(); }
// PL-B23: the Suspense clearing screen (screen + its two google.script.run endpoints)
// PL-B27/L29: the entry panel was merged into the wizard, so these two forwarders
// are unused. They stay until the next wrapper bump, when they are deleted.
function showNewTransactionDialog()   { LedgerCore.showNewTransactionDialog(); }   // PL-B27 dead
function addCashbookTxn(p)            { return LedgerCore.addCashbookTxn(p); }     // PL-B27
function checkThisMonth()             { LedgerCore.checkThisMonth(); }   // PL-B24
function openSuspenseClearing()       { LedgerCore.openSuspenseClearing(); }
function getSuspenseEntries()         { return LedgerCore.getSuspenseEntries(); }
function applySuspenseClearing(p)     { return LedgerCore.applySuspenseClearing(p); }

// HTML form callbacks (called via google.script.run)
function processSetupData(config)     { return LedgerCore.processSetupData(config); }
function processSplitTxn(data)        { return LedgerCore.processSplitTxn(data); }
function showSquareImportDialog()     { LedgerCore.showSquareImportDialog(); }
function squareImportPreview(p)       { return LedgerCore.squareImportPreview(p); }
function squareImportConfirm(p)       { return LedgerCore.squareImportConfirm(p); }
function squareAddCategory(p)         { return LedgerCore.squareAddCategory(p); }
function getSquareImportHistory(l)    { return LedgerCore.getSquareImportHistory(l); }  // PL-898-019
function applyWelcomeLogo() {
  // PL-898-025: implemented HERE, not forwarded. The library's blob path dies
  // at the library→container boundary (2026-10-12: "Unexpected error ...
  // insertImage on object SpreadsheetApp.Sheet" even from a full-authority
  // menu click). This local version tries blob-via-library-helper first, then
  // the STRING-primitive URL path, and only then surrenders with guidance.
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheets()[0];
  var sentinel = '';
  try { sentinel = String(sh.getRange('B1').getValue()); } catch (eS) {}
  if (ss.getId() !== LedgerCore.getMasterTemplateId() && sentinel !== LedgerCore.getWelcomeSentinel()) {
    ui.alert('Not a rebuilt welcome page',
      'Open the Master Template first (its welcome rebuilds on open), then run this again.', ui.ButtonSet.OK);
    return;
  }
  var firstErr = '';
  try {
    try { sh.getImages().forEach(function (im) { im.remove(); }); } catch (eIm) {}
    var img = sh.insertImage(LedgerCore.buildWelcomeLogoBlob(), 3, 3);
    img.setWidth(340); img.setHeight(143);
    ss.toast('Welcome logo applied. New copies from Use Template will carry it.', '🖼 Branding', 8);
    return;
  } catch (eBlob) { firstErr = eBlob.message; }
  try {
    try { sh.getImages().forEach(function (im) { im.remove(); }); } catch (eIm2) {}
    var img2 = sh.insertImage(LedgerCore.getWelcomeLogoUrl(), 3, 3);
    img2.setWidth(340); img2.setHeight(143);
    ss.toast('Welcome logo applied (URL path). New copies from Use Template will carry it.', '🖼 Branding', 8);
  } catch (eUrl) {
    Logger.log('applyWelcomeLogo failed both paths: ' + firstErr + ' | ' + eUrl.message);
    ui.alert('Could not apply the logo',
      'Two methods were tried and both failed:\n1. ' + firstErr + '\n2. ' + eUrl.message +
      '\n\nUpdate the wrapper to the latest paste pack (MASTER-TEMPLATE.md), or insert by hand: Insert → Image → Image over cells, over the navy band.',
      ui.ButtonSet.OK);
  }
}
// (the library's applyWelcomeLogo remains for library-context callers)
function migrationConfirmed()         { LedgerCore.migrationConfirmed(); }

// Trigger callbacks (called by time-based triggers — MUST exist in container scope)
function runDailyRollingBackup()      { LedgerCore.runDailyRollingBackup(); }

// Utility forwarders
function addBankAccount()             { LedgerCore.addBankAccount(); }
function removeBankAccount()          { LedgerCore.removeBankAccount(); }
function refreshReadmeOnly()          { LedgerCore.refreshReadmeOnly(); }
function refreshDashboardBankTable()  { LedgerCore.refreshDashboardBankTable(); }
function getVersion()                 { return LedgerCore.getVersion(); }
