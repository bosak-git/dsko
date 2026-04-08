/**
 * DSKO - Utility funkce
 */

/**
 * Získá aktuální směnný kurz přes Frankfurter API (ECB data, zdarma, bez API klíče)
 * Kurz se cachuje po dobu běhu skriptu (globální proměnná).
 *
 * Příklad: getCurrencyRate('EUR', 'CZK') → 25.15
 *
 * @param {string} from - zdrojová měna (např. 'EUR')
 * @param {string} to   - cílová měna (např. 'CZK')
 * @returns {number} kurz, nebo 0 při chybě
 */
/**
 * Zjistí veřejnou IP adresu Apps Script serveru.
 * Spusť jednou ručně a výslednou IP zadej do Arukereso admin → Nastavení API → IP adresa.
 * POZN: IP se může čas od času změnit (Google Cloud dynamické IP).
 */
function getMyIP() {
  // Zkouší více služeb pro ověření IP
  var services = [
    'https://api.ipify.org?format=json',
    'https://api4.my-ip.io/ip.json',
    'https://ipinfo.io/json'
  ];

  for (var i = 0; i < services.length; i++) {
    try {
      var response = UrlFetchApp.fetch(services[i], { muteHttpExceptions: true });
      if (response.getResponseCode() === 200) {
        var data = JSON.parse(response.getContentText());
        var ip = data.ip || data.query || '';
        if (ip) {
          Logger.log('Apps Script IP (' + services[i] + '): ' + ip);
          logToSheet('System', 'Apps Script IP: ' + ip + ' → přidej do Arukereso admin whitelist', 'INFO');
          return ip;
        }
      }
    } catch (e) {
      Logger.log('IP check failed (' + services[i] + '): ' + e.message);
    }
  }
  return null;
}

var _rateCache = {};

function getCurrencyRate(from, to) {
  var cacheKey = from + '_' + to;
  if (_rateCache[cacheKey]) return _rateCache[cacheKey];

  try {
    var url = 'https://api.frankfurter.app/latest?from=' + from + '&to=' + to;
    var response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });

    if (response.getResponseCode() === 200) {
      var data = JSON.parse(response.getContentText());
      var rate = data.rates && data.rates[to] ? data.rates[to] : 0;
      if (rate > 0) {
        _rateCache[cacheKey] = rate;
        Logger.log('Kurz ' + from + '/' + to + ': ' + rate + ' (ECB ' + data.date + ')');
        return rate;
      }
    }
  } catch (e) {
    Logger.log('getCurrencyRate chyba: ' + e.message);
  }

  Logger.log('WARN: Nepodařilo se získat kurz ' + from + '/' + to + '. Používám záložní hodnotu.');
  return 0;
}

/**
 * Vrátí datum ve formátu YYYY-MM-DD
 */
function formatDate(date) {
  return Utilities.formatDate(date, 'Europe/Prague', 'yyyy-MM-dd');
}

/**
 * Vrátí včerejší datum
 */
function getYesterday() {
  var d = new Date();
  d.setDate(d.getDate() - 1);
  return d;
}

/**
 * Vrátí první den měsíce před 13 měsíci (pro historický import)
 * Např. pokud je duben 2026 → vrátí 2025-03-01
 */
function get13MonthsAgo() {
  var d = new Date();
  d.setDate(1);
  d.setMonth(d.getMonth() - 13);
  return formatDate(d);
}

/**
 * Vrátí YYYY-MM-01 z datového stringu YYYY-MM-DD nebo YYYY-MM
 * Používá se pro měsíční agregaci – Looker Studio rozpozná jako datum
 */
function getMonthStart(dateStr) {
  return String(dateStr).substring(0, 7) + '-01';
}

/**
 * Vrátí číslo ISO týdne pro dané datum
 * Formát: "YYYY-Wxx" (např. "2026-W14")
 */
function getISOWeek(date) {
  var d = new Date(date);
  d.setHours(0, 0, 0, 0);
  d.setDate(d.getDate() + 3 - (d.getDay() + 6) % 7);
  var week1 = new Date(d.getFullYear(), 0, 4);
  var weekNum = 1 + Math.round(((d.getTime() - week1.getTime()) / 86400000 - 3 + (week1.getDay() + 6) % 7) / 7);
  return d.getFullYear() + '-W' + (weekNum < 10 ? '0' : '') + weekNum;
}

/**
 * Vrátí rozsah týdne pro dané datum (pondělí - neděle)
 * Formát: "1.4.-7.4."
 */
function getWeekRange(date) {
  var d = new Date(date);
  var day = d.getDay();
  var diffToMonday = (day === 0) ? -6 : 1 - day;

  var monday = new Date(d);
  monday.setDate(d.getDate() + diffToMonday);

  var sunday = new Date(monday);
  sunday.setDate(monday.getDate() + 6);

  return monday.getDate() + '.' + (monday.getMonth() + 1) + '.-' +
         sunday.getDate() + '.' + (sunday.getMonth() + 1) + '.';
}

/**
 * Parsuje XML string a vrátí dokument
 */
function parseXml(xmlString) {
  return XmlService.parse(xmlString);
}

/**
 * Bezpečné parsování čísla
 */
function parseNum(value) {
  if (!value) return 0;
  var num = parseFloat(String(value).replace(',', '.').replace(/\s/g, ''));
  return isNaN(num) ? 0 : num;
}

/**
 * Logování do Log sheetu
 */
function logToSheet(source, message, status) {
  try {
    var ss = SpreadsheetApp.openById(getProperty('SPREADSHEET_ID'));
    var logSheet = ss.getSheetByName(CONFIG.SHEETS.LOG);
    if (!logSheet) {
      logSheet = ss.insertSheet(CONFIG.SHEETS.LOG);
      logSheet.appendRow(['Timestamp', 'Zdroj', 'Zprava', 'Status']);
    }
    logSheet.appendRow([new Date(), source, message, status || 'INFO']);
  } catch (e) {
    Logger.log('Log error: ' + e.message);
  }
}

/**
 * HTTP GET request s error handling
 */
function fetchUrl(url, options) {
  var defaultOptions = {
    'method': 'get',
    'muteHttpExceptions': true,
    'headers': {}
  };

  var mergedOptions = Object.assign({}, defaultOptions, options || {});

  try {
    var response = UrlFetchApp.fetch(url, mergedOptions);
    var code = response.getResponseCode();

    if (code === 200) {
      return {
        success: true,
        data: response.getContentText(),
        code: code
      };
    } else {
      logToSheet('HTTP', 'Request failed: ' + url + ' (HTTP ' + code + ')', 'ERROR');
      return {
        success: false,
        data: null,
        code: code,
        error: 'HTTP ' + code
      };
    }
  } catch (e) {
    logToSheet('HTTP', 'Request exception: ' + url + ' - ' + e.message, 'ERROR');
    return {
      success: false,
      data: null,
      code: 0,
      error: e.message
    };
  }
}

/**
 * Zkontroluje, zda data pro daný datum a srovnávač už existují
 * Zabrání duplicitnímu importu
 */
function dataExists(sheet, date, srovnavac) {
  var data = sheet.getDataRange().getValues();
  var dateStr = formatDate(date);

  for (var i = 1; i < data.length; i++) {
    var rowDate = data[i][0];
    if (rowDate instanceof Date) {
      rowDate = formatDate(rowDate);
    }
    if (String(rowDate) === dateStr && String(data[i][1]) === srovnavac) {
      return true;
    }
  }
  return false;
}

/**
 * Získá nebo vytvoří sheet s hlavičkami
 */
function getOrCreateSheet(ss, sheetName, headers) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.appendRow(headers);
    // Formátování hlavičky
    var headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#4285F4');
    headerRange.setFontColor('#FFFFFF');
    sheet.setFrozenRows(1);
  }
  return sheet;
}
