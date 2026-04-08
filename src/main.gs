/**
 * DSKO - Hlavní orchestrátor
 * Řídí denní stahování dat ze všech srovnávačů
 * a sestavování souhrnných reportů
 */

/**
 * ============================================
 * DENNÍ AUTOMATICKÝ IMPORT
 * Tato funkce se spouští každý den přes trigger
 * ============================================
 */
function dailyImport() {
  Logger.log('=== DSKO Daily Import - Start ===');
  logToSheet('System', '=== Denní import zahájen ===', 'INFO');

  var startTime = new Date();

  // 1. Stáhni data z Heureka CZ a SK (Heureka Group API)
  try {
    fetchAllHeurekaData();
  } catch (e) {
    logToSheet('System', 'Heureka import selhal: ' + e.message, 'ERROR');
  }

  // 2. Stáhni data z Arukereso přes PP API (detailní per-produkt data)
  //    Pokud PP API selže (IP whitelist), data jsou k dispozici z fetchAllHeurekaData()
  try {
    fetchArukeresoPPData();
  } catch (e) {
    logToSheet('System', 'Arukereso PP API import selhal: ' + e.message, 'ERROR');
  }

  // 3. Stáhni data ze Zboží.cz (Sklik Fenix API)
  try {
    fetchZboziData();
  } catch (e) {
    logToSheet('System', 'Zbozi.cz import selhal: ' + e.message, 'ERROR');
  }

  // 4. Stáhni data z FAVI CZ a SK
  try {
    fetchAllFaviData();
  } catch (e) {
    logToSheet('System', 'FAVI import selhal: ' + e.message, 'ERROR');
  }

  // 5. Sestav souhrnný report
  try {
    buildSouhrnReport();
  } catch (e) {
    logToSheet('System', 'Souhrn selhal: ' + e.message, 'ERROR');
  }

  var endTime = new Date();
  var duration = Math.round((endTime - startTime) / 1000);
  logToSheet('System', '=== Denní import dokončen za ' + duration + 's ===', 'OK');
  Logger.log('=== DSKO Daily Import - Done (' + duration + 's) ===');
}

/**
 * ============================================
 * RUČNÍ SPUŠTĚNÍ - Jednotlivé zdroje
 * ============================================
 */
function manualImportHeureka() {
  fetchAllHeurekaData();
  buildSouhrnReport();
}

function manualImportArukereso() {
  fetchArukeresoPPData();
  buildSouhrnReport();
}

function manualImportZbozi() {
  fetchZboziData();
  buildSouhrnReport();
}

function manualImportFavi() {
  fetchAllFaviData();
  buildSouhrnReport();
}

function manualBuildSouhrn() {
  buildSouhrnReport();
}

/**
 * ============================================
 * HISTORICKÝ IMPORT
 * Pro počáteční naplnění dat
 * ============================================
 */
function importHistoricalData() {
  logToSheet('System', 'Historický import zahájen...', 'INFO');

  // Heureka XML report obsahuje posledních 90 dní
  // Stačí stáhnout jednou a data se naplní
  fetchAllHeurekaData();

  // Zboží.cz - záleží na API, může být omezené
  fetchZboziData();

  // FAVI - ruční CSV import
  // Instrukce: Stáhni CSV z FAVI admin za každý měsíc a importuj

  // Sestav souhrn
  buildSouhrnReport();

  logToSheet('System', 'Historický import dokončen.', 'OK');
}

/**
 * ============================================
 * SETUP - Nastavení triggerů
 * Spustit JEDNOU pro aktivaci denního importu
 * ============================================
 */
function setupDailyTrigger() {
  // Smaž existující triggery pro tuto funkci
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'dailyImport') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }

  // Vytvoř nový trigger - každý den v 6:00 ráno
  ScriptApp.newTrigger('dailyImport')
    .timeBased()
    .atHour(6)
    .everyDays(1)
    .inTimezone('Europe/Prague')
    .create();

  Logger.log('Denní trigger nastaven na 6:00 CET.');
  logToSheet('System', 'Denní trigger nastaven na 6:00 CET.', 'OK');
}

/**
 * Odstraní všechny triggery
 */
function removeTriggers() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    ScriptApp.deleteTrigger(triggers[i]);
  }
  Logger.log('Všechny triggery odstraněny.');
  logToSheet('System', 'Všechny triggery odstraněny.', 'INFO');
}

/**
 * ============================================
 * INICIALIZACE - Vytvoření struktury spreadsheet
 * Spustit JEDNOU na začátku
 * ============================================
 */
function initializeSpreadsheet() {
  var ssId = getProperty('SPREADSHEET_ID');
  if (!ssId || ssId === 'ZADEJ_SPREADSHEET_ID') {
    Logger.log('ERROR: Nejdříve nastav SPREADSHEET_ID v Script Properties!');
    return;
  }

  var ss = SpreadsheetApp.openById(ssId);

  // Vytvoř všechny listy
  var sheets = [
    { name: CONFIG.SHEETS.HEUREKA_CZ, headers: CONFIG.HEADERS },
    { name: CONFIG.SHEETS.HEUREKA_SK, headers: CONFIG.HEADERS },
    { name: CONFIG.SHEETS.ARUKERESO, headers: CONFIG.HEADERS },
    { name: CONFIG.SHEETS.ZBOZI, headers: CONFIG.HEADERS },
    { name: CONFIG.SHEETS.FAVI_CZ, headers: CONFIG.HEADERS },
    { name: CONFIG.SHEETS.FAVI_SK, headers: CONFIG.HEADERS },
    { name: CONFIG.SHEETS.SOUHRN, headers: CONFIG.SOUHRN_HEADERS },
    { name: CONFIG.SHEETS.MESICNI_SOUHRN, headers: ['Mesic', 'Srovnavac', 'Naklady', 'Kliky', 'Objednavky', 'Trzby', 'PNO', 'Konverze'] },
    { name: CONFIG.SHEETS.LOG, headers: ['Timestamp', 'Zdroj', 'Zprava', 'Status'] }
  ];

  for (var i = 0; i < sheets.length; i++) {
    getOrCreateSheet(ss, sheets[i].name, sheets[i].headers);
  }

  // Vytvoř import sheety
  getOrCreateSheet(ss, 'Heureka CZ_import', ['Instrukce: Vlož sem CSV data z Heureka CZ (sluzby.heureka.cz → Statistiky → Stáhnout report)']);
  getOrCreateSheet(ss, 'Heureka SK_import', ['Instrukce: Vlož sem CSV data z Heureka SK (sluzby.heureka.sk → Statistiky → Stáhnout report)']);
  getOrCreateSheet(ss, 'FAVI CZ_import', ['Instrukce: Vlož sem CSV data z FAVI CZ admin']);
  getOrCreateSheet(ss, 'FAVI SK_import', ['Instrukce: Vlož sem CSV data z FAVI SK admin']);
  getOrCreateSheet(ss, 'Zbozi_import', ['Instrukce: Vlož sem CSV data ze Zboží.cz admin']);
  getOrCreateSheet(ss, 'Arukereso_import', ['Instrukce: Vlož sem CSV data z Arukereso admin']);

  Logger.log('Spreadsheet inicializován úspěšně.');
  logToSheet('System', 'Spreadsheet inicializován.', 'OK');
}

/**
 * ============================================
 * MENU - Vlastní menu v Google Sheets
 * ============================================
 */
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('DSKO Import')
    .addItem('Denní import (vše)', 'dailyImport')
    .addSeparator()
    .addItem('Import Heureka CZ/SK', 'manualImportHeureka')
    .addItem('Import Arukereso (PP API)', 'manualImportArukereso')
    .addItem('Import Zbozi.cz', 'manualImportZbozi')
    .addItem('Import FAVI CZ/SK', 'manualImportFavi')
    .addSeparator()
    .addItem('Import FAVI CZ z CSV', 'importFaviCZ')
    .addItem('Import FAVI SK z CSV', 'importFaviSK')
    .addItem('Import Zbozi.cz z CSV', 'importZboziCSV')
    .addSeparator()
    .addItem('Sestavit souhrnný report', 'manualBuildSouhrn')
    .addItem('Historický import', 'importHistoricalData')
    .addSeparator()
    .addSubMenu(ui.createMenu('Nastavení')
      .addItem('Inicializovat spreadsheet', 'initializeSpreadsheet')
      .addItem('Nastavit denní trigger', 'setupDailyTrigger')
      .addItem('Odstranit triggery', 'removeTriggers')
      .addItem('Nastavit API klíče', 'setupProperties'))
    .addToUi();
}
