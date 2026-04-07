/**
 * DSKO - FAVI Connector
 * FAVI CZ a SK - nemá veřejné API
 *
 * Strategie pro denní data:
 * 1. Automatický scraping přes přihlášení do admin (hlavní metoda)
 * 2. Ruční CSV import jako fallback (měsíční CSV z admin)
 *
 * FAVI admin: https://partner.favi.cz / https://partner.favi.sk
 * Statistiky: Přehled obchodu → Přehled nákladů
 * Export: CSV dostupný vždy za předchozí měsíc
 */

var FAVI_URLS = {
  CZ: {
    login: 'https://partner.favi.cz/login',
    stats: 'https://partner.favi.cz/statistics/costs',
    export: 'https://partner.favi.cz/statistics/costs/export'
  },
  SK: {
    login: 'https://partner.favi.sk/login',
    stats: 'https://partner.favi.sk/statistics/costs',
    export: 'https://partner.favi.sk/statistics/costs/export'
  }
};

/**
 * Hlavní funkce pro stažení dat z FAVI CZ a SK
 */
function fetchAllFaviData() {
  var sources = [
    {
      name: 'FAVI CZ',
      country: 'CZ',
      emailKey: 'FAVI_CZ_EMAIL',
      passKey: 'FAVI_CZ_PASSWORD',
      sheetName: CONFIG.SHEETS.FAVI_CZ
    },
    {
      name: 'FAVI SK',
      country: 'SK',
      emailKey: 'FAVI_SK_EMAIL',
      passKey: 'FAVI_SK_PASSWORD',
      sheetName: CONFIG.SHEETS.FAVI_SK
    }
  ];

  var ss = SpreadsheetApp.openById(getProperty('SPREADSHEET_ID'));

  for (var i = 0; i < sources.length; i++) {
    try {
      fetchFaviSource(ss, sources[i]);
    } catch (e) {
      logToSheet(sources[i].name, 'Chyba: ' + e.message, 'ERROR');
    }
  }
}

/**
 * Stáhne data z jednoho FAVI zdroje
 * Pokusí se o automatický scraping, jinak oznámí nutnost ručního importu
 */
function fetchFaviSource(ss, source) {
  var email = getProperty(source.emailKey);
  var password = getProperty(source.passKey);

  if (!email || !password) {
    logToSheet(source.name,
      'Přihlašovací údaje nejsou nastaveny. ' +
      'Použij ruční import: nahraj CSV do sheetu "' + source.name + '_import" ' +
      'a spusť funkci importFaviCSV("' + source.country + '").',
      'WARN'
    );
    return;
  }

  logToSheet(source.name, 'Pokouším se o automatické stahování...', 'INFO');

  var urls = FAVI_URLS[source.country];
  var session = loginToFavi(urls.login, email, password, source.name);

  if (!session) {
    logToSheet(source.name,
      'Automatické přihlášení selhalo. FAVI pravděpodobně vyžaduje CAPTCHA nebo 2FA. ' +
      'Použij ruční CSV import.',
      'WARN'
    );
    return;
  }

  // Stáhni CSV export za včerejšek
  var yesterday = getYesterday();
  var dateStr = formatDate(yesterday);

  var exportUrl = urls.export + '?date_from=' + dateStr + '&date_to=' + dateStr;
  var response = fetchUrl(exportUrl, {
    'headers': {
      'Cookie': session
    }
  });

  if (response.success) {
    var rows = parseFaviCSV(response.data, source.name);
    var sheet = getOrCreateSheet(ss, source.sheetName, CONFIG.HEADERS);
    var newRows = filterNewRows(sheet, rows);

    if (newRows.length > 0) {
      var startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, newRows.length, newRows[0].length).setValues(newRows);
      logToSheet(source.name, 'Importováno ' + newRows.length + ' řádků.', 'OK');
    }
  } else {
    logToSheet(source.name, 'Export dat selhal: ' + response.error, 'ERROR');
  }
}

/**
 * Přihlášení do FAVI admin
 * POZNAMKA: Toto nemusí fungovat pokud FAVI používá CAPTCHA, CSRF tokeny
 * nebo jiné ochranné mechanismy. V takovém případě použij ruční CSV import.
 */
function loginToFavi(loginUrl, email, password, sourceName) {
  try {
    // Nejdříve GET pro získání CSRF tokenu
    var getResponse = fetchUrl(loginUrl);
    if (!getResponse.success) return null;

    // Hledej CSRF token v HTML
    var csrfMatch = getResponse.data.match(/name="_token"\s+value="([^"]+)"/);
    var csrf = csrfMatch ? csrfMatch[1] : '';

    // Extrahuj cookies
    // Pozn: UrlFetchApp v Apps Script nemá přímý přístup k Set-Cookie hlavičkám
    // Toto je limitace - pokud FAVI vyžaduje cookies, scraping nebude fungovat

    var payload = '_token=' + csrf + '&email=' + encodeURIComponent(email) + '&password=' + encodeURIComponent(password);

    var postResponse = UrlFetchApp.fetch(loginUrl, {
      'method': 'post',
      'payload': payload,
      'contentType': 'application/x-www-form-urlencoded',
      'followRedirects': false,
      'muteHttpExceptions': true
    });

    var responseCode = postResponse.getResponseCode();

    // 302 redirect = úspěšné přihlášení
    if (responseCode === 302 || responseCode === 301) {
      var cookies = postResponse.getAllHeaders()['Set-Cookie'];
      if (cookies) {
        if (Array.isArray(cookies)) {
          return cookies.map(function(c) { return c.split(';')[0]; }).join('; ');
        }
        return cookies.split(';')[0];
      }
    }

    logToSheet(sourceName, 'Login vrátil HTTP ' + responseCode, 'WARN');
    return null;
  } catch (e) {
    logToSheet(sourceName, 'Login chyba: ' + e.message, 'ERROR');
    return null;
  }
}

/**
 * Parsuje FAVI CSV export
 * FAVI CSV typicky obsahuje: datum, produkt, kategorie, kliky, CPC, náklady
 */
function parseFaviCSV(csvString, sourceName) {
  var rows = [];
  var lines = csvString.split('\n');

  if (lines.length < 2) return rows;

  var separator = (lines[0].indexOf(';') > -1) ? ';' : ',';
  var headers = lines[0].split(separator).map(function(h) {
    return h.trim().replace(/"/g, '').toLowerCase();
  });

  // FAVI specifické mapování sloupců
  var colMap = {
    date: findColIndex(headers, ['datum', 'date', 'den', 'day']),
    itemId: findColIndex(headers, ['id', 'product_id', 'item_id', 'produkt_id', 'sku']),
    productName: findColIndex(headers, ['produkt', 'product', 'nazev', 'name', 'název']),
    category: findColIndex(headers, ['kategorie', 'category']),
    clicks: findColIndex(headers, ['kliky', 'clicks', 'prokliky']),
    cpc: findColIndex(headers, ['cpc', 'cena_za_klik', 'avg_cpc']),
    cost: findColIndex(headers, ['naklady', 'cost', 'costs', 'spend', 'cena', 'náklady']),
    orders: findColIndex(headers, ['objednavky', 'orders', 'objednávky']),
    revenue: findColIndex(headers, ['trzby', 'revenue', 'sales', 'tržby', 'obrat']),
    pno: findColIndex(headers, ['pno', 'cos']),
    conversions: findColIndex(headers, ['konverze', 'conversions'])
  };

  for (var i = 1; i < lines.length; i++) {
    var line = lines[i].trim();
    if (!line) continue;

    var cols = line.split(separator).map(function(c) { return c.trim().replace(/"/g, ''); });

    var date = colMap.date >= 0 ? cols[colMap.date] : '';
    if (!date) continue;

    var cost = colMap.cost >= 0 ? parseNum(cols[colMap.cost]) : 0;
    var revenue = colMap.revenue >= 0 ? parseNum(cols[colMap.revenue]) : 0;
    var pno = colMap.pno >= 0 ? parseNum(cols[colMap.pno]) : 0;

    if (pno === 0 && revenue > 0 && cost > 0) {
      pno = Math.round((cost / revenue) * 10000) / 100;
    }

    rows.push([
      date,
      sourceName,
      colMap.itemId >= 0 ? cols[colMap.itemId] : '',
      colMap.productName >= 0 ? cols[colMap.productName] : '',
      colMap.category >= 0 ? cols[colMap.category] : '',
      colMap.clicks >= 0 ? parseNum(cols[colMap.clicks]) : 0,
      colMap.cpc >= 0 ? parseNum(cols[colMap.cpc]) : 0,
      cost,
      colMap.orders >= 0 ? parseNum(cols[colMap.orders]) : 0,
      revenue,
      pno,
      colMap.conversions >= 0 ? parseNum(cols[colMap.conversions]) : 0
    ]);
  }

  return rows;
}

/**
 * Pomocná funkce - najde index sloupce podle aliasů
 */
function findColIndex(headers, aliases) {
  for (var i = 0; i < headers.length; i++) {
    var h = headers[i].replace(/\s+/g, '_');
    for (var j = 0; j < aliases.length; j++) {
      if (h === aliases[j]) return i;
    }
  }
  return -1;
}

/**
 * RUČNÍ IMPORT - Import FAVI dat z Google Sheets
 * 1. Stáhni CSV z FAVI admin (Přehled obchodu → Export)
 * 2. Vytvoř sheet "FAVI CZ_import" nebo "FAVI SK_import"
 * 3. Vlož CSV data do sheetu
 * 4. Spusť tuto funkci
 */
function importFaviCSV(country) {
  var sourceName = 'FAVI ' + country;
  var ss = SpreadsheetApp.openById(getProperty('SPREADSHEET_ID'));
  var importSheetName = sourceName + '_import';
  var importSheet = ss.getSheetByName(importSheetName);

  if (!importSheet) {
    logToSheet(sourceName,
      'Sheet "' + importSheetName + '" neexistuje. ' +
      'Vytvoř ho, vlož CSV data z FAVI admin a spusť znovu.',
      'ERROR'
    );
    return;
  }

  var data = importSheet.getDataRange().getValues();
  if (data.length < 2) {
    logToSheet(sourceName, 'Žádná data v import sheetu.', 'WARN');
    return;
  }

  var headers = data[0].map(function(h) { return String(h).toLowerCase().trim(); });
  var csvString = data.map(function(row) { return row.join(';'); }).join('\n');
  var rows = parseFaviCSV(csvString, sourceName);

  if (rows.length > 0) {
    var targetSheetName = country === 'CZ' ? CONFIG.SHEETS.FAVI_CZ : CONFIG.SHEETS.FAVI_SK;
    var targetSheet = getOrCreateSheet(ss, targetSheetName, CONFIG.HEADERS);
    var newRows = filterNewRows(targetSheet, rows);

    if (newRows.length > 0) {
      var startRow = targetSheet.getLastRow() + 1;
      targetSheet.getRange(startRow, 1, newRows.length, newRows[0].length).setValues(newRows);
      logToSheet(sourceName, 'Importováno ' + newRows.length + ' řádků z CSV.', 'OK');
    } else {
      logToSheet(sourceName, 'Všechna data z CSV již existují.', 'INFO');
    }
  }
}

/**
 * Pomocné funkce pro ruční import
 */
function importFaviCZ() { importFaviCSV('CZ'); }
function importFaviSK() { importFaviCSV('SK'); }
