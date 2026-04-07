/**
 * DSKO - Arukereso Connector
 * Stahuje data z Arukereso.hu přes PP API
 *
 * Arukereso má VLASTNÍ API (ne Heureka Group API!)
 * Dokumentace:
 * - GenerateExport: https://www.arukereso.hu/static/ppapi_stat_generate_export.html
 * - ListExport: https://www.arukereso.hu/static/ppapi_stat_list_export.html
 * - Download: https://www.arukereso.hu/static/ppapi_stat_download.html
 * - Spending/Current: https://www.arukereso.hu/static/ppapi_spending_current.html
 *
 * API flow:
 * 1. GenerateExport (datumy) → hash
 * 2. ListExport → zjistit stav
 * 3. Download (hash) → CSV data
 *
 * Auth: Header 'Api-Key: KLÍČ'
 * Base URL: https://ppapi.arukereso.com/v1.0/
 * POZOR: Vyžaduje IP whitelisting v admin!
 */

var ARUKERESO_API_BASE = 'https://ppapi.arukereso.com/v1.0';

/**
 * Hlavní funkce - stáhne data z Arukereso
 */
function fetchArukeresoPPData() {
  var apiKey = getProperty('ARUKERESO_API_KEY');
  if (!apiKey || apiKey.indexOf('ZADEJ') > -1) {
    logToSheet('Arukereso', 'API klíč není nastaven.', 'WARN');
    return;
  }

  var ss = SpreadsheetApp.openById(getProperty('SPREADSHEET_ID'));
  var sheet = getOrCreateSheet(ss, CONFIG.SHEETS.ARUKERESO, CONFIG.HEADERS);

  var yesterday = getYesterday();
  var dateStr = formatDate(yesterday);

  logToSheet('Arukereso', 'Stahování dat za ' + dateStr + '...', 'INFO');

  // Krok 1: Zkus GenerateExport + Download
  var rows = fetchArukeseroViaExport(apiKey, dateStr, dateStr);

  // Krok 2: Pokud export nefunguje (IP whitelist), zkus Spending/Current
  if (rows.length === 0) {
    logToSheet('Arukereso', 'Export API nedostupné (pravděpodobně IP whitelist). Zkouším Spending/Current...', 'WARN');
    rows = fetchArukeseroSpending(apiKey, dateStr);
  }

  if (rows.length === 0) {
    logToSheet('Arukereso', 'Žádná data. Zkontroluj IP whitelist v admin Arukereso.', 'WARN');
    return;
  }

  var newRows = filterNewRows(sheet, rows);
  if (newRows.length > 0) {
    var startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, newRows.length, newRows[0].length).setValues(newRows);
    logToSheet('Arukereso', 'Importováno ' + newRows.length + ' řádků za ' + dateStr, 'OK');
  } else {
    logToSheet('Arukereso', 'Data za ' + dateStr + ' již existují.', 'INFO');
  }
}

/**
 * Stáhne data přes GenerateExport → ListExport → Download
 */
function fetchArukeseroViaExport(apiKey, dateFrom, dateTo) {
  // Krok 1: Generuj export
  var genUrl = ARUKERESO_API_BASE + '/Stat/GenerateExport?DateFrom=' + dateFrom + '&DateTill=' + dateTo;
  var genResponse = fetchUrl(genUrl, {
    'headers': { 'Api-Key': apiKey }
  });

  if (!genResponse.success) {
    logToSheet('Arukereso', 'GenerateExport failed: HTTP ' + genResponse.code, 'ERROR');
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
  logToSheet('Arukereso', 'Export generován, hash: ' + hash, 'INFO');

  // Krok 2: Počkej na dokončení (max 30s)
  Utilities.sleep(3000);

  // Krok 3: Stáhni data
  var dlUrl = ARUKERESO_API_BASE + '/Stat/Download?Hash=' + hash;
  var dlResponse = fetchUrl(dlUrl, {
    'headers': { 'Api-Key': apiKey }
  });

  if (!dlResponse.success) {
    // Zkus ještě jednou po chvíli
    Utilities.sleep(5000);
    dlResponse = fetchUrl(dlUrl, {
      'headers': { 'Api-Key': apiKey }
    });

    if (!dlResponse.success) {
      logToSheet('Arukereso', 'Download failed: HTTP ' + dlResponse.code, 'ERROR');
      return [];
    }
  }

  var dlData;
  try {
    dlData = JSON.parse(dlResponse.data);
  } catch (e) {
    logToSheet('Arukereso', 'Download parse error: ' + e.message, 'ERROR');
    return [];
  }

  if (dlData.Code !== 0 || !dlData.Result) {
    logToSheet('Arukereso', 'Download error: ' + (dlData.Message || 'No result'), 'ERROR');
    return [];
  }

  // Result obsahuje CSV data
  return parseArukeseroCSV(dlData.Result, dateFrom);
}

/**
 * Parsuje CSV data z Arukereso exportu
 */
function parseArukeseroCSV(csvString, fallbackDate) {
  var rows = [];
  var lines = csvString.split('\n');

  if (lines.length < 2) return rows;

  var separator = (lines[0].indexOf(';') > -1) ? ';' : ',';
  var headers = lines[0].split(separator).map(function(h) {
    return h.trim().replace(/"/g, '').toLowerCase();
  });

  // Mapování Arukereso sloupců
  var colMap = {
    date: findColIdx(headers, ['date', 'datum', 'day', 'nap']),
    itemId: findColIdx(headers, ['id', 'product_id', 'item_id', 'offer_id', 'ajánlat_id']),
    productName: findColIdx(headers, ['name', 'product_name', 'title', 'ajánlat_neve', 'termék']),
    category: findColIdx(headers, ['category', 'kategória', 'category_id']),
    clicks: findColIdx(headers, ['clicks', 'kattintás', 'kattintások', 'visits']),
    cpc: findColIdx(headers, ['cpc', 'avg_cpc', 'átlagos_cpc']),
    cost: findColIdx(headers, ['cost', 'costs', 'spending', 'költség', 'kiadás']),
    orders: findColIdx(headers, ['orders', 'rendelés', 'rendelések', 'megrendelés']),
    revenue: findColIdx(headers, ['revenue', 'sales', 'bevétel', 'árbevétel']),
    conversions: findColIdx(headers, ['conversions', 'konverzió'])
  };

  for (var i = 1; i < lines.length; i++) {
    var line = lines[i].trim();
    if (!line) continue;

    var cols = line.split(separator).map(function(c) { return c.trim().replace(/"/g, ''); });

    var date = colMap.date >= 0 ? cols[colMap.date] : fallbackDate;
    if (!date) continue;

    var cost = colMap.cost >= 0 ? parseNum(cols[colMap.cost]) : 0;
    var revenue = colMap.revenue >= 0 ? parseNum(cols[colMap.revenue]) : 0;
    var clicks = colMap.clicks >= 0 ? parseNum(cols[colMap.clicks]) : 0;
    var orders = colMap.orders >= 0 ? parseNum(cols[colMap.orders]) : 0;
    var cpc = colMap.cpc >= 0 ? parseNum(cols[colMap.cpc]) : (clicks > 0 ? Math.round((cost / clicks) * 100) / 100 : 0);
    var pno = revenue > 0 ? Math.round((cost / revenue) * 10000) / 100 : 0;

    rows.push([
      date,
      'Arukereso',
      colMap.itemId >= 0 ? cols[colMap.itemId] : '',
      colMap.productName >= 0 ? cols[colMap.productName] : '',
      colMap.category >= 0 ? cols[colMap.category] : '',
      clicks,
      cpc,
      Math.round(cost * 100) / 100,
      orders,
      Math.round(revenue * 100) / 100,
      pno,
      colMap.conversions >= 0 ? parseNum(cols[colMap.conversions]) : orders
    ]);
  }

  return rows;
}

/**
 * Fallback: Stáhne aktuální denní náklady přes Spending/Current
 * Vrací pouze agregovanou částku za den (ne per-produkt)
 */
function fetchArukeseroSpending(apiKey, dateStr) {
  var url = ARUKERESO_API_BASE.replace('ppapi.arukereso.com', 'www.arukereso.hu') + '/Spending/Current';
  var response = fetchUrl(url, {
    'headers': { 'Api-Key': apiKey }
  });

  // Zkus i alternativní URL
  if (!response.success) {
    url = 'https://www.arukereso.hu/v1.0/Spending/Current';
    response = fetchUrl(url, {
      'headers': { 'Api-Key': apiKey }
    });
  }

  if (!response.success) return [];

  try {
    var data = JSON.parse(response.data);
    if (data.Code === 0 && data.Result !== null) {
      var spending = parseNum(data.Result);
      return [[
        dateStr,
        'Arukereso',
        '',
        'Celkové denní náklady',
        '',
        0,    // kliky - nemáme
        0,    // CPC
        spending,
        0,    // objednávky
        0,    // tržby
        0,    // PNO
        0     // konverze
      ]];
    }
  } catch (e) {
    logToSheet('Arukereso', 'Spending parse error: ' + e.message, 'ERROR');
  }

  return [];
}

/**
 * Historický import z Arukereso (max 30 dní zpětně)
 */
function importHistoryArukereso() {
  var apiKey = getProperty('ARUKERESO_API_KEY');
  if (!apiKey) return;

  var endDate = getYesterday();
  var startDate = new Date(endDate);
  startDate.setDate(startDate.getDate() - 29); // Max 30 dní

  var rows = fetchArukeseroViaExport(apiKey, formatDate(startDate), formatDate(endDate));

  if (rows.length > 0) {
    var ss = SpreadsheetApp.openById(getProperty('SPREADSHEET_ID'));
    var sheet = getOrCreateSheet(ss, CONFIG.SHEETS.ARUKERESO, CONFIG.HEADERS);
    var newRows = filterNewRows(sheet, rows);

    if (newRows.length > 0) {
      var startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, newRows.length, newRows[0].length).setValues(newRows);
      logToSheet('Arukereso', 'Historický import: ' + newRows.length + ' řádků.', 'OK');
    }
  }
}

/**
 * Pomocná funkce - najde index sloupce
 */
function findColIdx(headers, aliases) {
  for (var i = 0; i < headers.length; i++) {
    for (var j = 0; j < aliases.length; j++) {
      if (headers[i].indexOf(aliases[j]) > -1) return i;
    }
  }
  return -1;
}
