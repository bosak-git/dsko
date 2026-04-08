/**
 * DSKO - Heureka Connector
 * Stahuje denní data z Heureka CZ, Heureka SK a Arukereso.hu
 *
 * API: https://api.heureka.group/v1/reports/conversions
 * Auth: Header x-heureka-api-key
 * Parametr: ?date=YYYY-MM-DD (vrací data za jeden den)
 *
 * Response obsahuje pro každý produkt:
 * - visits: { total, free, bidded, not_bidded }
 * - costs_with_vat / costs_without_vat: { total, bidded, not_bidded }
 * - orders: { total, free, bidded, not_bidded }
 * - revenue: { total, free, bidded, not_bidded }
 * - shop_item: { id, name }
 * - portal_category: { id }
 * - metadata: date, product_card_id, on_bidded_position, satellite_name, click_source
 */

var HEUREKA_API_URL = 'https://api.heureka.group/v1/reports/conversions';

/**
 * Hlavní funkce - stáhne data ze všech Heureka zdrojů
 */
function fetchAllHeurekaData() {
  // Arukereso používá PP API (arukereso.gs) - NE Heureka Group API
  var sources = [
    {
      name: 'Heureka CZ',
      apiKeyProp: 'HEUREKA_CZ_API_KEY',
      sheetName: CONFIG.SHEETS.HEUREKA_CZ
    },
    {
      name: 'Heureka SK',
      apiKeyProp: 'HEUREKA_SK_API_KEY',
      sheetName: CONFIG.SHEETS.HEUREKA_SK
    }
  ];

  var ss = SpreadsheetApp.openById(getProperty('SPREADSHEET_ID'));

  for (var i = 0; i < sources.length; i++) {
    try {
      fetchHeurekaSource(ss, sources[i]);
    } catch (e) {
      logToSheet(sources[i].name, 'Chyba při stahování: ' + e.message, 'ERROR');
    }
  }
}

/**
 * Stáhne data z jednoho Heureka zdroje za včerejšek
 */
function fetchHeurekaSource(ss, source) {
  var apiKey = getProperty(source.apiKeyProp);
  if (!apiKey || apiKey.indexOf('ZADEJ') > -1) {
    logToSheet(source.name, 'API klíč není nastaveno. Přeskakuji.', 'WARN');
    return;
  }

  var sheet = getOrCreateSheet(ss, source.sheetName, CONFIG.HEADERS);
  var yesterday = getYesterday();
  var dateStr = formatDate(yesterday);

  logToSheet(source.name, 'Stahování dat za ' + dateStr + '...', 'INFO');

  var rows = fetchHeurekaDay(apiKey, dateStr, source.name);

  if (rows.length === 0) {
    logToSheet(source.name, 'Žádná data pro ' + dateStr, 'WARN');
    return;
  }

  var newRows = filterNewRows(sheet, rows);
  if (newRows.length > 0) {
    var startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, newRows.length, newRows[0].length).setValues(newRows);
    logToSheet(source.name, 'Importováno ' + newRows.length + ' řádků za ' + dateStr, 'OK');
  } else {
    logToSheet(source.name, 'Data za ' + dateStr + ' již existují.', 'INFO');
  }
}

/**
 * Stáhne data za jeden den z Heureka API
 */
function fetchHeurekaDay(apiKey, dateStr, sourceName) {
  var url = HEUREKA_API_URL + '?date=' + dateStr;

  var response = fetchUrl(url, {
    'method': 'get',
    'headers': {
      'x-heureka-api-key': apiKey,
      'Accept': 'application/json'
    }
  });

  if (!response.success) {
    logToSheet(sourceName, 'API chyba pro ' + dateStr + ': HTTP ' + response.code, 'ERROR');
    return [];
  }

  return parseHeurekaApiResponse(response.data, dateStr, sourceName);
}

/**
 * Parsuje JSON odpověď z Heureka API
 *
 * Struktura odpovědi:
 * {
 *   "conversions": [
 *     {
 *       "date": "2026-04-06",
 *       "product_card_id": 123,
 *       "on_bidded_position": true,
 *       "satellite_name": "heureka.cz",
 *       "click_source": "...",
 *       "shop_item": { "id": "ABC123", "name": "Název produktu" },
 *       "portal_category": { "id": 456 },
 *       "visits": { "total": 10, "free": 3, "bidded": 5, "not_bidded": 2 },
 *       "costs_with_vat": { "total": 15.50, "bidded": 12.00, "not_bidded": 3.50 },
 *       "costs_without_vat": { "total": 12.81, ... },
 *       "orders": { "total": 2, "free": 0, "bidded": 1, "not_bidded": 1 },
 *       "revenue": { "total": 1500.00, "free": 0, "bidded": 800.00, "not_bidded": 700.00 }
 *     }
 *   ]
 * }
 */
function parseHeurekaApiResponse(jsonString, dateStr, sourceName) {
  var rows = [];

  // Heureka SK posílá náklady a tržby v EUR → převedeme na CZK
  var eurCzkRate = 0;
  if (sourceName === 'Heureka SK') {
    eurCzkRate = getCurrencyRate('EUR', 'CZK');
    if (eurCzkRate === 0) {
      // Záložní pevný kurz - aktualizuj ručně pokud Frankfurter nefunguje
      eurCzkRate = 25.20;
      logToSheet(sourceName, 'WARN: Live kurz EUR/CZK nedostupný, používám záložní ' + eurCzkRate, 'WARN');
    } else {
      logToSheet(sourceName, 'Kurz EUR/CZK: ' + eurCzkRate, 'INFO');
    }
  }

  try {
    var data = JSON.parse(jsonString);
    var conversions = data.conversions || data.data || data.items || [];

    // Pokud odpověď je přímo pole
    if (Array.isArray(data)) {
      conversions = data;
    }

    for (var i = 0; i < conversions.length; i++) {
      var item = conversions[i];

      // Produkt info
      var shopItem = item.shop_item || {};
      var itemId = shopItem.id || item.item_id || '';
      var itemName = shopItem.name || item.name || '';

      // Kategorie
      var category = '';
      if (item.portal_category) {
        category = item.portal_category.id || item.portal_category.name || '';
      }

      // Visits (kliky)
      var visits = item.visits || {};
      var clicks = parseNum(visits.total || item.clicks || item.total_visits || 0);

      // Náklady (s DPH - odpovídá nastavení "Zobrazovat náklady včetně DPH")
      var costsVat = item.costs_with_vat || {};
      var costsNoVat = item.costs_without_vat || {};
      var cost = parseNum(costsVat.total || costsNoVat.total || item.cost || item.costs || 0);

      // Objednávky
      var ordersObj = item.orders || {};
      var orders = parseNum(ordersObj.total || item.total_orders || 0);

      // Tržby
      var revenueObj = item.revenue || {};
      var revenue = parseNum(revenueObj.total || item.total_revenue || 0);

      // EUR → CZK konverze pro Heureka SK
      if (eurCzkRate > 0) {
        cost = Math.round(cost * eurCzkRate * 100) / 100;
        revenue = Math.round(revenue * eurCzkRate * 100) / 100;
      }

      // CPC (průměrná cena za klik) - počítáme až po konverzi
      var cpc = clicks > 0 ? Math.round((cost / clicks) * 100) / 100 : 0;

      // PNO (poměr nákladů na obrat)
      var pno = revenue > 0 ? Math.round((cost / revenue) * 10000) / 100 : 0;

      // Konverze = objednávky
      var conversionsCount = orders;

      // Datum z API nebo fallback
      var date = item.date || dateStr;

      rows.push([
        date,
        sourceName,
        String(itemId),
        itemName,
        String(category),
        clicks,
        cpc,
        Math.round(cost * 100) / 100,
        orders,
        Math.round(revenue * 100) / 100,
        pno,
        conversionsCount
      ]);
    }
  } catch (e) {
    logToSheet(sourceName, 'Chyba parsování API odpovědi: ' + e.message, 'ERROR');
    Logger.log('Parse error for ' + sourceName + ': ' + e.message);
    Logger.log('Response preview: ' + jsonString.substring(0, 500));
  }

  return rows;
}

/**
 * HISTORICKÝ IMPORT - Stáhne data za rozsah dní
 * Heureka API vrací data po jednom dni, takže iterujeme
 *
 * Použití: fetchHeurekaDateRange('HEUREKA_CZ_API_KEY', 'Heureka CZ', '2026-03-01', '2026-04-06')
 */
function fetchHeurekaDateRange(apiKeyProp, sourceName, startDate, endDate) {
  var apiKey = getProperty(apiKeyProp);
  if (!apiKey || apiKey.indexOf('ZADEJ') > -1) {
    logToSheet(sourceName, 'API klíč není nastaven.', 'ERROR');
    return;
  }

  var ss = SpreadsheetApp.openById(getProperty('SPREADSHEET_ID'));
  var sheetName;
  if (sourceName === 'Heureka CZ') sheetName = CONFIG.SHEETS.HEUREKA_CZ;
  else if (sourceName === 'Heureka SK') sheetName = CONFIG.SHEETS.HEUREKA_SK;
  else sheetName = CONFIG.SHEETS.ARUKERESO;

  var sheet = getOrCreateSheet(ss, sheetName, CONFIG.HEADERS);

  var current = new Date(startDate);
  var end = new Date(endDate);
  var totalImported = 0;

  while (current <= end) {
    var dateStr = formatDate(current);
    var rows = fetchHeurekaDay(apiKey, dateStr, sourceName);

    if (rows.length > 0) {
      var newRows = filterNewRows(sheet, rows);
      if (newRows.length > 0) {
        var startRow = sheet.getLastRow() + 1;
        sheet.getRange(startRow, 1, newRows.length, newRows[0].length).setValues(newRows);
        totalImported += newRows.length;
      }
    }

    current.setDate(current.getDate() + 1);

    // Pauza aby se nepřekročil rate limit
    Utilities.sleep(500);
  }

  logToSheet(sourceName, 'Historický import ' + startDate + ' - ' + endDate + ': ' + totalImported + ' řádků.', 'OK');
}

/**
 * Pomocné funkce pro historický import - spustit ručně
 */
/**
 * Historický import Heureka CZ - 13 měsíců zpět
 * Heureka API vrací data den po dni, takže iterujeme od startDate do včerejška.
 * POZN: API nemusí mít data starší než 90 dní – co nevrátí, přeskočíme.
 */
function importHistoryHeurekaCZ() {
  var yesterday = formatDate(getYesterday());
  var startDate = get13MonthsAgo();
  logToSheet('Heureka CZ', 'Historický import: ' + startDate + ' → ' + yesterday, 'INFO');
  fetchHeurekaDateRange('HEUREKA_CZ_API_KEY', 'Heureka CZ', startDate, yesterday);
}

function importHistoryHeurekaSK() {
  var yesterday = formatDate(getYesterday());
  var startDate = get13MonthsAgo();
  logToSheet('Heureka SK', 'Historický import: ' + startDate + ' → ' + yesterday, 'INFO');
  fetchHeurekaDateRange('HEUREKA_SK_API_KEY', 'Heureka SK', startDate, yesterday);
}

/**
 * ============================================
 * CSV FALLBACK - Import ze staženého CSV
 * Pro případ, že API nefunguje
 * ============================================
 *
 * Postup:
 * 1. Na Heurece klikni "Stáhnout report" (stáhne CSV)
 * 2. Otevři Google Sheets → vytvoř list "Heureka CZ_import"
 * 3. Vlož CSV data
 * 4. Spusť importHeurekaCsvCZ()
 */
function importHeurekaCSV(sourceName, importSheetName, targetSheetName) {
  var ss = SpreadsheetApp.openById(getProperty('SPREADSHEET_ID'));
  var importSheet = ss.getSheetByName(importSheetName);

  if (!importSheet) {
    logToSheet(sourceName, 'Sheet "' + importSheetName + '" neexistuje.', 'ERROR');
    return;
  }

  var data = importSheet.getDataRange().getValues();
  if (data.length < 2) {
    logToSheet(sourceName, 'Žádná data v import sheetu.', 'WARN');
    return;
  }

  // Najdi řádek s CSV hlavičkami - hledáme řádek kde první buňka je "date" nebo "datum"
  // (CSV může být vložen pod instrukční text)
  var headerRowIndex = -1;
  for (var r = 0; r < data.length; r++) {
    var firstCell = String(data[r][0]).toLowerCase().trim();
    if (firstCell === 'date' || firstCell === 'datum' || firstCell === 'den') {
      headerRowIndex = r;
      break;
    }
  }

  if (headerRowIndex === -1) {
    logToSheet(sourceName, 'Nenalezena CSV hlavička (řádek začínající "date"/"datum"). ' +
      'Zkontroluj že CSV je správně vloženo do sheetu.', 'ERROR');
    return;
  }

  logToSheet(sourceName, 'Hlavička CSV nalezena na řádku ' + (headerRowIndex + 1), 'INFO');

  var headers = data[headerRowIndex].map(function(h) { return String(h).toLowerCase().trim(); });
  var colMap = mapCSVColumns(headers);
  var rows = [];

  for (var i = 1; i < data.length; i++) {
    var cols = data[i];
    var date = cols[colMap.date];
    if (date instanceof Date) {
      date = formatDate(date);
    }
    if (!date) continue;

    var cost = colMap.cost >= 0 ? parseNum(cols[colMap.cost]) : 0;
    var revenue = colMap.revenue >= 0 ? parseNum(cols[colMap.revenue]) : 0;
    var clicks = colMap.clicks >= 0 ? parseNum(cols[colMap.clicks]) : 0;
    var pno = colMap.pno >= 0 ? parseNum(cols[colMap.pno]) : 0;

    if (pno === 0 && revenue > 0 && cost > 0) {
      pno = Math.round((cost / revenue) * 10000) / 100;
    }

    var cpc = clicks > 0 ? Math.round((cost / clicks) * 100) / 100 : 0;

    rows.push([
      String(date),
      sourceName,
      colMap.itemId >= 0 ? String(cols[colMap.itemId]) : '',
      colMap.productName >= 0 ? String(cols[colMap.productName]) : '',
      colMap.category >= 0 ? String(cols[colMap.category]) : '',
      clicks,
      cpc,
      Math.round(cost * 100) / 100,
      colMap.orders >= 0 ? parseNum(cols[colMap.orders]) : 0,
      Math.round(revenue * 100) / 100,
      pno,
      colMap.conversions >= 0 ? parseNum(cols[colMap.conversions]) : 0
    ]);
  }

  if (rows.length > 0) {
    var targetSheet = getOrCreateSheet(ss, targetSheetName, CONFIG.HEADERS);
    var newRows = filterNewRows(targetSheet, rows);

    if (newRows.length > 0) {
      var startRow = targetSheet.getLastRow() + 1;
      targetSheet.getRange(startRow, 1, newRows.length, newRows[0].length).setValues(newRows);
      logToSheet(sourceName, 'CSV import: ' + newRows.length + ' řádků.', 'OK');
    }
  }
}

/**
 * Mapuje CSV hlavičky na pozice sloupců
 * Podporuje české i anglické názvy
 */
function mapCSVColumns(headers) {
  var map = {
    date: -1, itemId: -1, productName: -1, category: -1,
    clicks: -1, cpc: -1, cost: -1, orders: -1,
    revenue: -1, pno: -1, conversions: -1
  };

  var mappings = {
    date: ['date', 'datum', 'den', 'day'],
    itemId: ['shop_item_id', 'item_id', 'id', 'product_id', 'sku'],
    productName: ['shop_item_name', 'produkt', 'product', 'productname', 'nazev', 'name', 'nazev'],
    category: ['portal_category_id', 'kategorie', 'category', 'categorytext'],
    clicks: ['visits_total', 'kliky', 'clicks', 'kliknuti', 'prokliky', 'visits'],
    cpc: ['cpc', 'avg_cpc', 'cena_za_klik'],
    cost: ['costs_with_vat_total', 'naklady', 'cost', 'costs', 'total_cost', 'spend', 'naklady'],
    orders: ['orders_total', 'objednavky', 'orders', 'total_orders', 'objednavky'],
    revenue: ['revenue_total', 'trzby', 'revenue', 'sales', 'total_revenue', 'obrat', 'trzby'],
    pno: ['pno', 'cos', 'cost_of_sales'],
    conversions: ['orders_total', 'konverze', 'conversions', 'conv']
  };

  for (var key in mappings) {
    var aliases = mappings[key];
    for (var i = 0; i < headers.length; i++) {
      var h = headers[i].toLowerCase().replace(/\s+/g, '_').replace(/[áà]/g, 'a')
              .replace(/[éè]/g, 'e').replace(/[íì]/g, 'i').replace(/[óò]/g, 'o')
              .replace(/[úùů]/g, 'u').replace(/[ýỳ]/g, 'y').replace(/[řŕ]/g, 'r')
              .replace(/[šś]/g, 's').replace(/[žź]/g, 'z').replace(/[čć]/g, 'c')
              .replace(/[ňń]/g, 'n').replace(/[ťt]/g, 't').replace(/[ďd]/g, 'd');
      if (aliases.indexOf(h) > -1) {
        map[key] = i;
        break;
      }
      // Partial match fallback
      for (var a = 0; a < aliases.length; a++) {
        if (h.indexOf(aliases[a]) > -1) {
          map[key] = i;
          break;
        }
      }
      if (map[key] >= 0) break;
    }
  }

  return map;
}

/**
 * Filtruje řádky - odstraní ty, které už v sheetu existují
 */
function filterNewRows(sheet, rows) {
  if (sheet.getLastRow() <= 1) return rows;

  var existingData = sheet.getDataRange().getValues();
  var existingKeys = {};

  for (var i = 1; i < existingData.length; i++) {
    var dateVal = existingData[i][0];
    if (dateVal instanceof Date) {
      dateVal = formatDate(dateVal);
    }
    var key = String(dateVal) + '|' + String(existingData[i][1]) + '|' + String(existingData[i][2]);
    existingKeys[key] = true;
  }

  return rows.filter(function(row) {
    var key = String(row[0]) + '|' + String(row[1]) + '|' + String(row[2]);
    return !existingKeys[key];
  });
}

function importHeurekaCsvCZ() { importHeurekaCSV('Heureka CZ', 'Heureka CZ_import', CONFIG.SHEETS.HEUREKA_CZ); }
function importHeurekaCsvSK() { importHeurekaCSV('Heureka SK', 'Heureka SK_import', CONFIG.SHEETS.HEUREKA_SK); }
function importArukeresoCsv() { importHeurekaCSV('Arukereso', 'Arukereso_import', CONFIG.SHEETS.ARUKERESO); }
