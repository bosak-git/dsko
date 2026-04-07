/**
 * DSKO - Zboží.cz Connector
 * Stahuje denní data z Zboží.cz přes Sklik/Fenix API
 *
 * Zboží.cz bylo převedeno pod Sklik, API je nyní na api.sklik.cz
 * Dokumentace: https://api.zbozi.cz/ (redirect na api.sklik.cz/fenix/)
 *
 * Autentizace: Shop ID + API Key
 */

var ZBOZI_API_BASE = 'https://api.zbozi.cz';

/**
 * Hlavní funkce pro stažení dat ze Zboží.cz
 */
function fetchZboziData() {
  var shopId = getProperty('ZBOZI_SHOP_ID');
  var apiKey = getProperty('ZBOZI_API_KEY');

  if (!shopId || !apiKey || shopId === 'ZADEJ_SHOP_ID') {
    logToSheet('Zbozi.cz', 'API klíč nebo Shop ID není nastaveno. Přeskakuji.', 'WARN');
    return;
  }

  var ss = SpreadsheetApp.openById(getProperty('SPREADSHEET_ID'));
  var sheet = getOrCreateSheet(ss, CONFIG.SHEETS.ZBOZI, CONFIG.HEADERS);

  logToSheet('Zbozi.cz', 'Začínám stahování dat...', 'INFO');

  // Stáhni data za včerejšek (nebo poslední dostupný den)
  var yesterday = getYesterday();
  var dateStr = formatDate(yesterday);

  try {
    var rows = fetchZboziStats(shopId, apiKey, dateStr);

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

/**
 * Stáhne statistiky ze Zboží.cz API
 *
 * POZNAMKA: Přesná struktura API se může lišit.
 * Zboží.cz API (nyní pod Sklik) poskytuje:
 * - Statistiky kampaní po segmentech, značkách, kategoriích, nabídkách
 * - Ceny za proklik
 * - Stav kreditu
 *
 * Po získání přístupu k API dokumentaci uprav endpointy a parsování.
 */
function fetchZboziStats(shopId, apiKey, dateStr) {
  var rows = [];

  // =====================================================
  // VARIANTA A: Zboží.cz REST API (nové API pod Sklik)
  // =====================================================
  var statsUrl = ZBOZI_API_BASE + '/v1/shop/' + shopId + '/stats';

  var response = fetchUrl(statsUrl, {
    'method': 'get',
    'headers': {
      'Authorization': 'Bearer ' + apiKey,
      'Content-Type': 'application/json',
      'Accept': 'application/json'
    }
  });

  if (response.success) {
    rows = parseZboziJsonResponse(response.data, dateStr);
  } else {
    // =====================================================
    // VARIANTA B: Sklik API (DRAK/XML-RPC)
    // Pokud REST API nefunguje, zkusíme Sklik XML-RPC
    // =====================================================
    logToSheet('Zbozi.cz', 'REST API selhalo (HTTP ' + response.code + '). Zkouším Sklik API...', 'WARN');
    rows = fetchViaSklikApi(shopId, apiKey, dateStr);
  }

  // =====================================================
  // VARIANTA C: CSV fallback
  // Pokud ani API nefunguje, data se musí nahrát ručně
  // =====================================================
  if (rows.length === 0) {
    logToSheet('Zbozi.cz',
      'API nedostupné. Nahraj data ručně do sheetu "' + CONFIG.SHEETS.ZBOZI + '" ' +
      'nebo stáhni CSV z administrace Zboží.cz a použij funkci importZboziCSV().',
      'WARN'
    );
  }

  return rows;
}

/**
 * Parsuje JSON odpověď ze Zboží.cz API
 */
function parseZboziJsonResponse(jsonString, dateStr) {
  var rows = [];

  try {
    var data = JSON.parse(jsonString);

    // Struktura odpovědi závisí na konkrétním endpointu
    // Upravit podle skutečné API dokumentace
    var items = data.items || data.offers || data.products || data.stats || [];

    if (Array.isArray(items)) {
      for (var i = 0; i < items.length; i++) {
        var item = items[i];
        rows.push([
          dateStr,
          'Zbozi.cz',
          item.id || item.item_id || item.offer_id || '',
          item.name || item.product_name || item.title || '',
          item.category || item.category_name || '',
          parseNum(item.clicks),
          parseNum(item.cpc || item.avg_cpc),
          parseNum(item.cost || item.costs || item.spend),
          parseNum(item.orders || item.transactions),
          parseNum(item.revenue || item.sales),
          parseNum(item.pno || item.cos),
          parseNum(item.conversions || item.orders || 0)
        ]);
      }
    }
  } catch (e) {
    logToSheet('Zbozi.cz', 'Chyba parsování JSON: ' + e.message, 'ERROR');
  }

  return rows;
}

/**
 * Stáhne data přes Sklik XML-RPC API
 * Zboží.cz je nyní integrováno do Sklik systému
 *
 * Sklik API: https://api.sklik.cz/
 * Metoda: zbozi.stats (nebo podobná)
 */
function fetchViaSklikApi(shopId, apiKey, dateStr) {
  var rows = [];

  try {
    var sklikUrl = 'https://api.sklik.cz/jsonApi/zbozi/';

    var payload = {
      'session': apiKey,
      'shopId': shopId,
      'dateFrom': dateStr,
      'dateTo': dateStr,
      'statGranularity': 'daily'
    };

    var response = fetchUrl(sklikUrl, {
      'method': 'post',
      'contentType': 'application/json',
      'payload': JSON.stringify(payload)
    });

    if (response.success) {
      var data = JSON.parse(response.data);
      if (data.report && Array.isArray(data.report)) {
        for (var i = 0; i < data.report.length; i++) {
          var item = data.report[i];
          rows.push([
            dateStr,
            'Zbozi.cz',
            item.id || '',
            item.name || '',
            item.category || '',
            parseNum(item.clicks),
            parseNum(item.avgCpc),
            parseNum(item.totalMoney || item.cost),
            parseNum(item.conversions),
            parseNum(item.conversionValue || item.revenue),
            0, // PNO se dopočítá
            parseNum(item.conversions)
          ]);
        }

        // Dopočítej PNO
        rows.forEach(function(row) {
          if (row[9] > 0 && row[7] > 0) {
            row[10] = Math.round((row[7] / row[9]) * 10000) / 100;
          }
        });
      }
    }
  } catch (e) {
    logToSheet('Zbozi.cz', 'Sklik API chyba: ' + e.message, 'ERROR');
  }

  return rows;
}

/**
 * Import Zboží.cz dat z CSV souboru
 * Spustit ručně po nahrání CSV do sheetu "Zbozi_import"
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

    rows.push([
      String(date),
      'Zbozi.cz',
      cols[colMap.itemId] || '',
      cols[colMap.productName] || '',
      cols[colMap.category] || '',
      parseNum(cols[colMap.clicks]),
      parseNum(cols[colMap.cpc]),
      parseNum(cols[colMap.cost]),
      parseNum(cols[colMap.orders]),
      parseNum(cols[colMap.revenue]),
      parseNum(cols[colMap.pno]),
      parseNum(cols[colMap.conversions])
    ]);
  }

  if (rows.length > 0) {
    var targetSheet = getOrCreateSheet(ss, CONFIG.SHEETS.ZBOZI, CONFIG.HEADERS);
    var newRows = filterNewRows(targetSheet, rows);

    if (newRows.length > 0) {
      var startRow = targetSheet.getLastRow() + 1;
      targetSheet.getRange(startRow, 1, newRows.length, newRows[0].length).setValues(newRows);
      logToSheet('Zbozi.cz', 'Importováno ' + newRows.length + ' řádků z CSV.', 'OK');
    }
  }
}
