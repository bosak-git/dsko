/**
 * DSKO - Arukereso Connector (PP API)
 *
 * PP API flow (3 kroky):
 * 1. GenerateExport  → vygeneruje export, vrátí Hash
 * 2. ListExport      → polling dokud Status = "ready" (nebo timeout)
 * 3. Download        → stáhne CSV s daty
 *
 * Fallback: Spending/Current → pouze celkové denní náklady (bez produktů)
 *
 * Auth: Header 'Api-Key: {klíč}'
 * Base URL: https://ppapi.arukereso.com/v1.0
 *
 * DŮLEŽITÉ: PP API vyžaduje IP whitelisting v Arukereso admin.
 * Nastav whitelist na: Arukereso admin → Nastavení → PP API → IP adresy
 * Apps Script běží na Google serverech (34.x.x.x, 35.x.x.x rozsahy).
 * Pokud whitelist nejde nastavit → Arukereso data se načítají přes heureka.gs
 * (Heureka Group API - api.heureka.group, stejný formát dat).
 */

var ARUKERESO_API_BASE = 'https://ppapi.arukereso.com/v1.0';

// Maximální počet pokusů při pollingu ListExport (každý pokus čeká 3s → max 45s)
var ARUKERESO_MAX_POLL_ATTEMPTS = 15;

// ============================================================
// HLAVNÍ FUNKCE
// ============================================================

/**
 * Stáhne data z Arukereso za včerejšek
 * Voláno z main.gs v dailyImport()
 */
function fetchArukeresoPPData() {
  var apiKey = getProperty('ARUKERESO_API_KEY');
  if (!apiKey || apiKey.indexOf('ZADEJ') > -1) {
    logToSheet('Arukereso', 'PP API klíč není nastaven. Přeskakuji PP API.', 'WARN');
    return;
  }

  var ss = SpreadsheetApp.openById(getProperty('SPREADSHEET_ID'));
  var sheet = getOrCreateSheet(ss, CONFIG.SHEETS.ARUKERESO, CONFIG.HEADERS);

  var yesterday = getYesterday();
  var dateStr = formatDate(yesterday);

  logToSheet('Arukereso', 'PP API - stahování za ' + dateStr + '...', 'INFO');

  // Krok 1: GenerateExport → ListExport (polling) → Download
  var rows = fetchArukeseroViaExport(apiKey, dateStr, dateStr);

  // Fallback: Spending/Current (jen celkové náklady za den)
  if (rows.length === 0) {
    logToSheet('Arukereso', 'Export API selhalo. Zkouším Spending/Current...', 'WARN');
    rows = fetchArukeseroSpending(apiKey, dateStr);
  }

  if (rows.length === 0) {
    logToSheet('Arukereso',
      'PP API nedostupné. Zkontroluj IP whitelist v Arukereso admin. ' +
      'Data jsou k dispozici přes Heureka Group API (heureka.gs).',
      'WARN'
    );
    return;
  }

  var newRows = filterNewRows(sheet, rows);
  if (newRows.length > 0) {
    var startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, newRows.length, newRows[0].length).setValues(newRows);
    logToSheet('Arukereso', 'PP API: Importováno ' + newRows.length + ' řádků za ' + dateStr, 'OK');
  } else {
    logToSheet('Arukereso', 'Data za ' + dateStr + ' již existují.', 'INFO');
  }
}

// ============================================================
// EXPORT FLOW: GenerateExport → ListExport → Download
// ============================================================

/**
 * Spustí generování exportu, čeká na dokončení a stáhne data.
 *
 * Endpoint GenerateExport:
 *   GET /Stat/GenerateExport?DateFrom=YYYY-MM-DD&DateTill=YYYY-MM-DD
 *   Headers: Api-Key: {klíč}
 *   Response: { "Code": 0, "Result": "{hash}" }
 *
 * @param {string} apiKey
 * @param {string} dateFrom  YYYY-MM-DD
 * @param {string} dateTo    YYYY-MM-DD
 * @returns {Array} pole řádků pro Google Sheets
 */
function fetchArukeseroViaExport(apiKey, dateFrom, dateTo) {
  // --- KROK 1: GenerateExport ---
  var genUrl = ARUKERESO_API_BASE + '/Stat/GenerateExport' +
               '?DateFrom=' + dateFrom + '&DateTill=' + dateTo;

  var genResponse = fetchUrl(genUrl, {
    'headers': { 'Api-Key': apiKey }
  });

  if (!genResponse.success) {
    logToSheet('Arukereso', 'GenerateExport selhal: HTTP ' + genResponse.code +
      (genResponse.code === 403 ? ' (IP není whitelistována v Arukereso admin)' : ''), 'ERROR');
    return [];
  }

  var genData;
  try {
    genData = JSON.parse(genResponse.data);
  } catch (e) {
    logToSheet('Arukereso', 'GenerateExport parse error: ' + e.message, 'ERROR');
    return [];
  }

  if (genData.Code !== 0) {
    logToSheet('Arukereso', 'GenerateExport error: ' + (genData.Message || 'Code ' + genData.Code), 'ERROR');
    return [];
  }

  var hash = genData.Result;
  logToSheet('Arukereso', 'Export zahájen, Hash: ' + hash + '. Čekám na dokončení...', 'INFO');

  // --- KROK 2: ListExport (polling dokud Status = "ready") ---
  var ready = waitForExportReady(apiKey, hash);
  if (!ready) {
    logToSheet('Arukereso', 'Export nedokončen v časovém limitu. Zkus znovu nebo stáhni CSV ručně.', 'ERROR');
    return [];
  }

  // --- KROK 3: Download ---
  return downloadArukeseroExport(apiKey, hash, dateFrom);
}

/**
 * Polling ListExport dokud export není připraven nebo nevyprší timeout.
 *
 * Endpoint ListExport:
 *   GET /Stat/ListExport
 *   Headers: Api-Key: {klíč}
 *   Response: {
 *     "Code": 0,
 *     "Hash": "response_hash",
 *     "Result": [
 *       { "QueuedTime": "2019-02-18 08:00:00", "From": "2019-02-01", "To": "2019-02-10",
 *         "Hash": "download_hash", "DataSource": "AKONLY" }
 *     ]
 *   }
 *
 * DŮLEŽITÉ: Neexistuje pole "Status". Export je připraven tehdy,
 * když se jeho Hash OBJEVÍ v poli Result. Pokud tam není → ještě se zpracovává.
 *
 * downloadHash = hodnota z Result pole GenerateExport response
 *
 * @returns {boolean} true pokud hash se objevil v ListExport (= soubor je připraven)
 */
function waitForExportReady(apiKey, downloadHash) {
  var listUrl = ARUKERESO_API_BASE + '/Stat/ListExport';

  for (var attempt = 1; attempt <= ARUKERESO_MAX_POLL_ATTEMPTS; attempt++) {
    Utilities.sleep(3000); // čekej 3s mezi pokusy

    var response = fetchUrl(listUrl, {
      'headers': { 'Api-Key': apiKey }
    });

    if (!response.success) {
      logToSheet('Arukereso', 'ListExport selhal: HTTP ' + response.code, 'WARN');
      continue;
    }

    try {
      var data = JSON.parse(response.data);
      if (data.Code !== 0) {
        logToSheet('Arukereso', 'ListExport error: ' + (data.Message || 'Code ' + data.Code), 'WARN');
        continue;
      }

      var exports = data.Result || [];
      for (var i = 0; i < exports.length; i++) {
        // Hash se rovná → soubor je připraven ke stažení
        if (exports[i].Hash === downloadHash) {
          logToSheet('Arukereso', 'Export připraven (pokus ' + attempt + '). From: ' +
            exports[i].From + ', To: ' + exports[i].To, 'INFO');
          return true;
        }
      }

      logToSheet('Arukereso', 'Export se zpracovává, pokus ' + attempt + '/' + ARUKERESO_MAX_POLL_ATTEMPTS + '...', 'INFO');
    } catch (e) {
      logToSheet('Arukereso', 'ListExport parse error: ' + e.message, 'WARN');
    }
  }

  return false; // timeout
}

/**
 * Stáhne hotový export.
 *
 * Endpoint Download:
 *   GET /Stat/Download?Hash={downloadHash}
 *   Headers: Api-Key: {klíč}
 *
 * Úspěšná response: přímo obsah CSV souboru (ne JSON obal)
 * Chybová response: JSON { "Code": 1150, "Message": "Invalid hash code.", ... }
 *
 * downloadHash = hodnota z Result pole GenerateExport (= Hash v ListExport)
 */
function downloadArukeseroExport(apiKey, downloadHash, fallbackDate) {
  var dlUrl = ARUKERESO_API_BASE + '/Stat/Download?Hash=' + downloadHash;

  var response = fetchUrl(dlUrl, {
    'headers': { 'Api-Key': apiKey }
  });

  if (!response.success) {
    logToSheet('Arukereso', 'Download selhal: HTTP ' + response.code, 'ERROR');
    return [];
  }

  var body = response.data;

  // Pokud je to JSON → chyba (úspěšná response je přímo CSV)
  try {
    var jsonData = JSON.parse(body);
    if (jsonData.Code !== undefined && jsonData.Code !== 0) {
      logToSheet('Arukereso', 'Download error Code ' + jsonData.Code + ': ' + (jsonData.Message || ''), 'ERROR');
      return [];
    }
  } catch (e) {
    // Není JSON → je to CSV, pokračujeme
  }

  if (!body || body.trim().length === 0) {
    logToSheet('Arukereso', 'Download: prázdný soubor.', 'WARN');
    return [];
  }

  logToSheet('Arukereso', 'CSV stažen (' + body.length + ' znaků).', 'INFO');
  return parseArukeseroCSV(body, fallbackDate);
}

// ============================================================
// FALLBACK: Spending/Current
// ============================================================

/**
 * Vrátí aktuální denní útrata (bez produktového detailu).
 * Použij jako fallback když GenerateExport nefunguje.
 *
 * Endpoint Spending/Current:
 *   GET /Spending/Current
 *   Headers: Api-Key: {klíč}
 *   Response: { "Code": 0, "Result": 1234.56 }  ← celkové náklady v HUF
 */
function fetchArukeseroSpending(apiKey, dateStr) {
  var url = ARUKERESO_API_BASE + '/Spending/Current';

  var response = fetchUrl(url, {
    'headers': { 'Api-Key': apiKey }
  });

  if (!response.success) {
    logToSheet('Arukereso', 'Spending/Current selhal: HTTP ' + response.code, 'ERROR');
    return [];
  }

  try {
    var data = JSON.parse(response.data);
    if (data.Code === 0 && data.Result !== null && data.Result !== undefined) {
      var spending = parseNum(data.Result);
      logToSheet('Arukereso', 'Spending/Current: ' + spending + ' HUF za ' + dateStr, 'OK');
      return [[
        dateStr,
        'Arukereso',
        '',
        'Celkové denní náklady (Spending/Current)',
        '',
        0,       // kliky - nemáme
        0,       // CPC
        spending,
        0,       // objednávky
        0,       // tržby
        0,       // PNO
        0        // konverze
      ]];
    }
  } catch (e) {
    logToSheet('Arukereso', 'Spending/Current parse error: ' + e.message, 'ERROR');
  }

  return [];
}

// ============================================================
// PARSOVÁNÍ CSV
// ============================================================

/**
 * Parsuje CSV data z Arukereso exportu.
 *
 * Typické CSV hlavičky (maďarsky):
 * datum;termékazonosító;termék_neve;kategória;kattintások;CPC;költség;rendelések;bevétel
 *
 * Nebo anglicky:
 * date;product_id;product_name;category;clicks;cpc;cost;orders;revenue
 */
function parseArukeseroCSV(csvString, fallbackDate) {
  var rows = [];
  var lines = csvString.split('\n');

  if (lines.length < 2) return rows;

  var separator = (lines[0].indexOf(';') > -1) ? ';' : ',';
  var headers = lines[0].split(separator).map(function(h) {
    return h.trim().replace(/"/g, '').toLowerCase();
  });

  var colMap = {
    date:        findColIdx(headers, ['date', 'datum', 'day', 'nap', 'dátum']),
    itemId:      findColIdx(headers, ['id', 'product_id', 'termékazonosító', 'item_id', 'offer_id', 'ajánlat_id', 'termek_id']),
    productName: findColIdx(headers, ['name', 'product_name', 'termék_neve', 'title', 'ajánlat_neve', 'termek_neve']),
    category:    findColIdx(headers, ['category', 'kategória', 'kategoria', 'category_id']),
    clicks:      findColIdx(headers, ['clicks', 'kattintás', 'kattintasok', 'kattintások', 'visits']),
    cpc:         findColIdx(headers, ['cpc', 'avg_cpc', 'átlagos_cpc', 'atlagos_cpc']),
    cost:        findColIdx(headers, ['cost', 'costs', 'spending', 'költség', 'koltseg', 'kiadás', 'kiadas']),
    orders:      findColIdx(headers, ['orders', 'rendelés', 'rendelesek', 'rendelések', 'megrendelés']),
    revenue:     findColIdx(headers, ['revenue', 'sales', 'bevétel', 'bevetel', 'árbevétel', 'arbevetel']),
    conversions: findColIdx(headers, ['conversions', 'konverzió', 'konverzio'])
  };

  for (var i = 1; i < lines.length; i++) {
    var line = lines[i].trim();
    if (!line) continue;

    var cols = line.split(separator).map(function(c) { return c.trim().replace(/"/g, ''); });

    var date = colMap.date >= 0 ? cols[colMap.date] : fallbackDate;
    if (!date) continue;

    var cost     = colMap.cost >= 0     ? parseNum(cols[colMap.cost])     : 0;
    var revenue  = colMap.revenue >= 0  ? parseNum(cols[colMap.revenue])  : 0;
    var clicks   = colMap.clicks >= 0   ? parseNum(cols[colMap.clicks])   : 0;
    var orders   = colMap.orders >= 0   ? parseNum(cols[colMap.orders])   : 0;
    var cpc      = colMap.cpc >= 0      ? parseNum(cols[colMap.cpc])      : (clicks > 0 ? Math.round((cost / clicks) * 100) / 100 : 0);
    var pno      = revenue > 0          ? Math.round((cost / revenue) * 10000) / 100 : 0;
    var convCount = colMap.conversions >= 0 ? parseNum(cols[colMap.conversions]) : orders;

    rows.push([
      date,
      'Arukereso',
      colMap.itemId >= 0      ? cols[colMap.itemId]      : '',
      colMap.productName >= 0 ? cols[colMap.productName] : '',
      colMap.category >= 0    ? cols[colMap.category]    : '',
      clicks,
      cpc,
      Math.round(cost * 100) / 100,
      orders,
      Math.round(revenue * 100) / 100,
      pno,
      convCount
    ]);
  }

  return rows;
}

// ============================================================
// HISTORICKÝ IMPORT (max 30 dní zpětně dle PP API omezení)
// ============================================================

function importHistoryArukereso() {
  var apiKey = getProperty('ARUKERESO_API_KEY');
  if (!apiKey || apiKey.indexOf('ZADEJ') > -1) {
    logToSheet('Arukereso', 'API klíč není nastaven.', 'ERROR');
    return;
  }

  var endDate   = getYesterday();
  var startDate = new Date(endDate);
  startDate.setDate(startDate.getDate() - 29); // max 30 dní

  var dateFrom = formatDate(startDate);
  var dateTo   = formatDate(endDate);

  logToSheet('Arukereso', 'Historický import: ' + dateFrom + ' – ' + dateTo, 'INFO');

  var rows = fetchArukeseroViaExport(apiKey, dateFrom, dateTo);

  if (rows.length > 0) {
    var ss    = SpreadsheetApp.openById(getProperty('SPREADSHEET_ID'));
    var sheet = getOrCreateSheet(ss, CONFIG.SHEETS.ARUKERESO, CONFIG.HEADERS);
    var newRows = filterNewRows(sheet, rows);

    if (newRows.length > 0) {
      var startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, newRows.length, newRows[0].length).setValues(newRows);
      logToSheet('Arukereso', 'Historický import: ' + newRows.length + ' řádků.', 'OK');
    }
  }
}

// ============================================================
// RUČNÍ CSV IMPORT (záloha)
// ============================================================

/**
 * Import z ručně staženého CSV ze administrace Arukereso.
 * 1. Stáhni CSV z admin.arukereso.hu
 * 2. Vlož do sheetu "Arukereso_import"
 * 3. Spusť importArukeresoCSV()
 */
function importArukeresoCSV() {
  var ss = SpreadsheetApp.openById(getProperty('SPREADSHEET_ID'));
  var importSheet = ss.getSheetByName('Arukereso_import');

  if (!importSheet) {
    logToSheet('Arukereso', 'Sheet "Arukereso_import" neexistuje. Vytvoř ho a vlož CSV data.', 'ERROR');
    return;
  }

  var data = importSheet.getDataRange().getValues();
  if (data.length < 2) {
    logToSheet('Arukereso', 'Žádná data v import sheetu.', 'WARN');
    return;
  }

  // Sestavit CSV string ze Sheets dat
  var csvString = data.map(function(row) { return row.join(';'); }).join('\n');
  var rows = parseArukeseroCSV(csvString, '');

  if (rows.length > 0) {
    var targetSheet = getOrCreateSheet(ss, CONFIG.SHEETS.ARUKERESO, CONFIG.HEADERS);
    var newRows = filterNewRows(targetSheet, rows);

    if (newRows.length > 0) {
      var startRow = targetSheet.getLastRow() + 1;
      targetSheet.getRange(startRow, 1, newRows.length, newRows[0].length).setValues(newRows);
      logToSheet('Arukereso', 'CSV import: ' + newRows.length + ' řádků.', 'OK');
    } else {
      logToSheet('Arukereso', 'Všechna CSV data již existují.', 'INFO');
    }
  }
}

// ============================================================
// POMOCNÁ FUNKCE
// ============================================================

function findColIdx(headers, aliases) {
  for (var i = 0; i < headers.length; i++) {
    var h = headers[i].toLowerCase().replace(/\s+/g, '_');
    for (var j = 0; j < aliases.length; j++) {
      if (h === aliases[j] || h.indexOf(aliases[j]) > -1) return i;
    }
  }
  return -1;
}
