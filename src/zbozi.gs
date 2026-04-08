/**
 * DSKO - Zboží.cz Connector (Sklik API Fénix)
 *
 * POZOR: Starý Zboží API skončil 16. března 2026.
 * Nové API: Sklik API Fénix (REST, JSON)
 * Dokumentace: https://api.sklik.cz/fenix/
 *
 * === AUTENTIZACE (2 kroky) ===
 * 1. Vygeneruj API klíč (Refresh Token) v Sklik administraci:
 *    Sklik → Nastavení → Správa klíčů API Fénix → Vytvořit klíč
 *    Ulož jako ZBOZI_API_KEY v Script Properties.
 *
 * 2. Skript si automaticky vyžádá Access Token před každým voláním.
 *    Access Token má omezenou platnost → proto ho získáváme vždy znovu.
 *
 * === SHOP ID (premiseId) ===
 * premiseId = ID tvého obchodu v Sklik/Nákupy systému.
 * Najdeš ho přes GET /nakupy/shops nebo v URL Sklik administrace.
 * Ulož jako ZBOZI_SHOP_ID v Script Properties.
 *
 * === ENDPOINTS ===
 * Base URL: https://api.sklik.cz/v1
 * - GET /user/me                        → info o účtu + access_token
 * - GET /nakupy/shops                   → seznam obchodů + premiseId
 * - GET /nakupy/shops/{premiseId}/statistics  → denní statistiky
 *
 * === STATISTIKY RESPONSE (předpokládaná struktura) ===
 * {
 *   "statistics": [
 *     {
 *       "date": "2026-04-07",
 *       "clicks": 150,
 *       "impressions": 2000,
 *       "cost": 120.50,         // v CZK s DPH
 *       "orders": 5,
 *       "conversionValue": 8500.00,
 *       "cpc": 0.80
 *     }
 *   ]
 * }
 */

var FENIX_API_BASE = 'https://api.sklik.cz/v1';

// ============================================================
// HLAVNÍ FUNKCE
// ============================================================

/**
 * Stáhne data ze Zboží.cz (Sklik Fenix API) za včerejšek
 */
function fetchZboziData() {
  var shopId = getProperty('ZBOZI_SHOP_ID');
  var apiKey = getProperty('ZBOZI_API_KEY');

  if (!shopId || !apiKey || apiKey.indexOf('ZADEJ') > -1) {
    logToSheet('Zbozi.cz', 'API klíč nebo Shop ID není nastaveno. Přeskakuji.', 'WARN');
    return;
  }

  var ss = SpreadsheetApp.openById(getProperty('SPREADSHEET_ID'));
  var sheet = getOrCreateSheet(ss, CONFIG.SHEETS.ZBOZI, CONFIG.HEADERS);

  logToSheet('Zbozi.cz', 'Fenix API - začínám stahování...', 'INFO');

  var accessToken = getFenixAccessToken(apiKey);
  if (!accessToken) {
    logToSheet('Zbozi.cz', 'Nepodařilo se získat Access Token. Zkontroluj API klíč.', 'ERROR');
    return;
  }

  var yesterday = getYesterday();
  var dateStr = formatDate(yesterday);

  try {
    var rows = fetchZboziStats(accessToken, shopId, dateStr, dateStr);

    if (rows.length === 0) {
      logToSheet('Zbozi.cz', 'Žádná data pro datum ' + dateStr, 'WARN');
      return;
    }

    var newRows = filterNewRows(sheet, rows);
    if (newRows.length > 0) {
      var startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, newRows.length, newRows[0].length).setValues(newRows);
      logToSheet('Zbozi.cz', 'Importováno ' + newRows.length + ' řádků pro ' + dateStr, 'OK');
    } else {
      logToSheet('Zbozi.cz', 'Data pro ' + dateStr + ' již existují.', 'INFO');
    }
  } catch (e) {
    logToSheet('Zbozi.cz', 'Chyba: ' + e.message, 'ERROR');
  }
}

// ============================================================
// FENIX API - AUTENTIZACE
// ============================================================

/**
 * Získá Access Token z Refresh Tokenu (API klíče)
 *
 * Refresh Token = API klíč vygenerovaný v Sklik administraci
 * Access Token = krátkodobý token pro volání API
 *
 * Endpoint: GET /user/me (s Refresh Token v Authorization)
 * Response: { "accessToken": "...", ... }
 */
function getFenixAccessToken(refreshToken) {
  var url = FENIX_API_BASE + '/user/me';

  var response = fetchUrl(url, {
    'method': 'get',
    'headers': {
      'Authorization': 'bearer ' + refreshToken,
      'Accept': 'application/json'
    }
  });

  if (!response.success) {
    logToSheet('Zbozi.cz', 'Fenix auth selhal: HTTP ' + response.code, 'ERROR');
    return null;
  }

  try {
    var data = JSON.parse(response.data);
    // Access Token může být přímo v poli accessToken nebo session
    var token = data.accessToken || data.access_token || data.session || data.token;
    if (!token) {
      // Pokud API vrací access token jinak, logni raw response pro ladění
      logToSheet('Zbozi.cz', 'Access Token nenalezen v response. Raw: ' + response.data.substring(0, 200), 'ERROR');
      return null;
    }
    return token;
  } catch (e) {
    logToSheet('Zbozi.cz', 'Chyba parsování auth response: ' + e.message, 'ERROR');
    return null;
  }
}

// ============================================================
// FENIX API - STATISTIKY
// ============================================================

/**
 * Stáhne statistiky z Fenix API
 *
 * Endpoint: GET /nakupy/shops/{premiseId}/statistics
 * Parametry: dateFrom, dateTo (YYYY-MM-DD)
 *
 * POZN: Pokud endpoint nefunguje, zkus alternativy v kódu níže.
 */
function fetchZboziStats(accessToken, shopId, dateFrom, dateTo) {
  // Primární endpoint pro statistiky obchodu
  var url = FENIX_API_BASE + '/nakupy/shops/' + shopId + '/statistics' +
            '?dateFrom=' + dateFrom + '&dateTo=' + dateTo;

  var response = fetchUrl(url, {
    'method': 'get',
    'headers': {
      'Authorization': 'bearer ' + accessToken,
      'Accept': 'application/json'
    }
  });

  if (!response.success) {
    logToSheet('Zbozi.cz', 'Stats endpoint selhal (HTTP ' + response.code + '). Zkouším alternativu...', 'WARN');

    // Alternativa 1: agregované statistiky na úrovni kampaní
    response = fetchZboziCampaignStats(accessToken, shopId, dateFrom, dateTo);
    if (!response) return [];
  }

  return parseZboziStatsResponse(response.data, dateFrom);
}

/**
 * Alternativní endpoint - statistiky přes kampaně
 */
function fetchZboziCampaignStats(accessToken, shopId, dateFrom, dateTo) {
  // Nejdřív načti seznam kampaní pro daný obchod
  var campaignsUrl = FENIX_API_BASE + '/nakupy/campaigns?premiseId=' + shopId;
  var campResponse = fetchUrl(campaignsUrl, {
    'method': 'get',
    'headers': {
      'Authorization': 'bearer ' + accessToken,
      'Accept': 'application/json'
    }
  });

  if (!campResponse.success) {
    logToSheet('Zbozi.cz', 'Campaigns endpoint selhal: HTTP ' + campResponse.code, 'ERROR');
    return null;
  }

  try {
    var campaigns = JSON.parse(campResponse.data);
    var items = campaigns.items || campaigns.campaigns || campaigns.data || [];

    if (items.length === 0) {
      logToSheet('Zbozi.cz', 'Žádné kampaně nalezeny pro premiseId: ' + shopId, 'WARN');
      return null;
    }

    // Vezmi první kampaň a stáhni její statistiky
    // (nebo sečti za všechny kampaně)
    var allRows = [];
    var aggregated = { clicks: 0, cost: 0, orders: 0, revenue: 0 };
    var hasData = false;

    for (var i = 0; i < items.length; i++) {
      var campaignId = items[i].id || items[i].campaignId;
      if (!campaignId) continue;

      var statsUrl = FENIX_API_BASE + '/nakupy/campaigns/' + campaignId + '/statistics' +
                     '?dateFrom=' + dateFrom + '&dateTo=' + dateTo;

      var statsResp = fetchUrl(statsUrl, {
        'method': 'get',
        'headers': {
          'Authorization': 'bearer ' + accessToken,
          'Accept': 'application/json'
        }
      });

      if (statsResp.success) {
        try {
          var statsData = JSON.parse(statsResp.data);
          var stats = statsData.statistics || statsData.data || statsData;
          if (Array.isArray(stats)) {
            for (var j = 0; j < stats.length; j++) {
              aggregated.clicks += parseNum(stats[j].clicks);
              aggregated.cost += parseNum(stats[j].cost || stats[j].price || stats[j].totalCost);
              aggregated.orders += parseNum(stats[j].orders || stats[j].conversions);
              aggregated.revenue += parseNum(stats[j].conversionValue || stats[j].revenue || stats[j].sales);
              hasData = true;
            }
          }
        } catch (e) {
          // ignoruj chybu a pokračuj na další kampaň
        }
      }

      Utilities.sleep(200); // rate limiting
    }

    if (!hasData) return null;

    // Vrať jako fake response object pro parseZboziStatsResponse
    var fakeData = JSON.stringify({
      statistics: [{
        date: dateFrom,
        clicks: aggregated.clicks,
        cost: aggregated.cost,
        orders: aggregated.orders,
        conversionValue: aggregated.revenue
      }]
    });

    return { success: true, data: fakeData, code: 200 };

  } catch (e) {
    logToSheet('Zbozi.cz', 'Chyba alternativního endpointu: ' + e.message, 'ERROR');
    return null;
  }
}

/**
 * Parsuje JSON odpověď ze Zboží/Fenix API
 *
 * Předpokládaná struktura:
 * {
 *   "statistics": [
 *     {
 *       "date": "2026-04-07",
 *       "clicks": 150,
 *       "cost": 120.50,       // náklady celkem (s DPH)
 *       "orders": 5,
 *       "conversionValue": 8500.00,
 *       "impressions": 2000,
 *       "cpc": 0.80
 *     }
 *   ]
 * }
 */
function parseZboziStatsResponse(jsonString, fallbackDate) {
  var rows = [];

  try {
    var data = JSON.parse(jsonString);

    // Různé možné struktury odpovědi
    var items = data.statistics || data.stats || data.data || data.items || data.report || [];

    // Pokud je odpověď přímo pole
    if (Array.isArray(data)) items = data;

    // Pokud je to objekt s jedním dnem (ne array)
    if (!Array.isArray(items) && typeof items === 'object') items = [items];

    for (var i = 0; i < items.length; i++) {
      var item = items[i];

      var date = item.date || item.day || item.datum || fallbackDate;
      var clicks = parseNum(item.clicks || item.kliknuti || 0);
      var cost = parseNum(item.cost || item.price || item.totalCost || item.naklady || item.spend || 0);
      var orders = parseNum(item.orders || item.conversions || item.objednavky || 0);
      var revenue = parseNum(item.conversionValue || item.revenue || item.sales || item.trzby || 0);
      var cpc = clicks > 0 ? Math.round((cost / clicks) * 100) / 100 : 0;
      var pno = revenue > 0 ? Math.round((cost / revenue) * 10000) / 100 : 0;

      rows.push([
        String(date),
        'Zbozi.cz',
        item.id || item.offerId || item.productId || '',
        item.name || item.productName || item.title || 'Celkový přehled',
        item.category || item.categoryName || '',
        clicks,
        cpc,
        Math.round(cost * 100) / 100,
        orders,
        Math.round(revenue * 100) / 100,
        pno,
        orders // konverze = objednávky
      ]);
    }
  } catch (e) {
    logToSheet('Zbozi.cz', 'Chyba parsování stats response: ' + e.message, 'ERROR');
    Logger.log('Raw response: ' + jsonString.substring(0, 500));
  }

  return rows;
}

// ============================================================
// HISTORICKÝ IMPORT
// ============================================================

/**
 * Stáhne historická data za rozsah dní
 * Použití: fetchZboziDateRange('2026-03-01', '2026-04-06')
 */
function fetchZboziDateRange(dateFrom, dateTo) {
  var shopId = getProperty('ZBOZI_SHOP_ID');
  var apiKey = getProperty('ZBOZI_API_KEY');

  if (!shopId || !apiKey) {
    logToSheet('Zbozi.cz', 'API klíč není nastaven.', 'ERROR');
    return;
  }

  var accessToken = getFenixAccessToken(apiKey);
  if (!accessToken) return;

  var ss = SpreadsheetApp.openById(getProperty('SPREADSHEET_ID'));
  var sheet = getOrCreateSheet(ss, CONFIG.SHEETS.ZBOZI, CONFIG.HEADERS);

  // Fenix API pravděpodobně podporuje rozsah dat přímo
  var rows = fetchZboziStats(accessToken, shopId, dateFrom, dateTo);

  if (rows.length > 0) {
    var newRows = filterNewRows(sheet, rows);
    if (newRows.length > 0) {
      var startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, newRows.length, newRows[0].length).setValues(newRows);
      logToSheet('Zbozi.cz', 'Historický import: ' + newRows.length + ' řádků (' + dateFrom + ' – ' + dateTo + ')', 'OK');
    }
  }
}

/**
 * Pomocná funkce - spustit ručně pro historická data
 */
function importHistoryZbozi() {
  fetchZboziDateRange('2026-03-01', formatDate(getYesterday()));
}

// ============================================================
// POMOCNÝ NÁSTROJ - Zjistit premiseId
// ============================================================

/**
 * Vypíše do logu všechny obchody a jejich premiseId
 * Spusť jednou ručně pokud nevíš své ZBOZI_SHOP_ID
 */
function listZboziShops() {
  var apiKey = getProperty('ZBOZI_API_KEY');
  if (!apiKey) {
    Logger.log('ERROR: ZBOZI_API_KEY není nastaven.');
    return;
  }

  var accessToken = getFenixAccessToken(apiKey);
  if (!accessToken) return;

  var url = FENIX_API_BASE + '/nakupy/shops';
  var response = fetchUrl(url, {
    'method': 'get',
    'headers': {
      'Authorization': 'bearer ' + accessToken,
      'Accept': 'application/json'
    }
  });

  if (response.success) {
    Logger.log('Shops response: ' + response.data);
    logToSheet('Zbozi.cz', 'Shops: ' + response.data.substring(0, 500), 'INFO');
  } else {
    Logger.log('Shops endpoint failed: HTTP ' + response.code);
  }
}

// ============================================================
// CSV FALLBACK - Ruční import ze staženého CSV
// ============================================================

/**
 * Import Zboží.cz dat z CSV souboru (záloha když API nefunguje)
 * 1. Stáhni CSV z Sklik/Zboží.cz admin
 * 2. Vlož data do sheetu "Zbozi_import"
 * 3. Spusť importZboziCSV()
 */
function importZboziCSV() {
  var ss = SpreadsheetApp.openById(getProperty('SPREADSHEET_ID'));
  var importSheet = ss.getSheetByName('Zbozi_import');

  if (!importSheet) {
    logToSheet('Zbozi.cz', 'Sheet "Zbozi_import" neexistuje. Vytvoř ho a vlož CSV data.', 'ERROR');
    return;
  }

  var data = importSheet.getDataRange().getValues();
  if (data.length < 2) {
    logToSheet('Zbozi.cz', 'Žádná data v sheetu "Zbozi_import".', 'WARN');
    return;
  }

  var headers = data[0].map(function(h) { return String(h).toLowerCase().trim(); });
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
      'Zbozi.cz',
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
    var targetSheet = getOrCreateSheet(ss, CONFIG.SHEETS.ZBOZI, CONFIG.HEADERS);
    var newRows = filterNewRows(targetSheet, rows);

    if (newRows.length > 0) {
      var startRow = targetSheet.getLastRow() + 1;
      targetSheet.getRange(startRow, 1, newRows.length, newRows[0].length).setValues(newRows);
      logToSheet('Zbozi.cz', 'CSV import: ' + newRows.length + ' řádků.', 'OK');
    }
  }
}
