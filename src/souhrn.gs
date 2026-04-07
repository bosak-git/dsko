/**
 * DSKO - Souhrnný report
 * Agreguje data ze všech srovnávačů do jednoho souhrnného listu
 * s týdenními součty pro Looker Studio blending
 */

/**
 * Hlavní funkce - sestaví souhrnný report ze všech srovnávačů
 */
function buildSouhrnReport() {
  var ss = SpreadsheetApp.openById(getProperty('SPREADSHEET_ID'));

  logToSheet('Souhrn', 'Začínám sestavování souhrnného reportu...', 'INFO');

  var allSheets = [
    CONFIG.SHEETS.HEUREKA_CZ,
    CONFIG.SHEETS.HEUREKA_SK,
    CONFIG.SHEETS.ARUKERESO,
    CONFIG.SHEETS.ZBOZI,
    CONFIG.SHEETS.FAVI_CZ,
    CONFIG.SHEETS.FAVI_SK
  ];

  // Sbírka všech denních agregací
  var dailyAggregations = {};

  for (var s = 0; s < allSheets.length; s++) {
    var sheetName = allSheets[s];
    var sheet = ss.getSheetByName(sheetName);

    if (!sheet || sheet.getLastRow() <= 1) continue;

    var data = sheet.getDataRange().getValues();

    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      var date = row[0];
      if (date instanceof Date) {
        date = formatDate(date);
      }
      date = String(date);
      if (!date || date === 'undefined') continue;

      var srovnavac = String(row[1]);
      var key = date + '|' + srovnavac;

      if (!dailyAggregations[key]) {
        dailyAggregations[key] = {
          datum: date,
          srovnavac: srovnavac,
          naklady: 0,
          kliky: 0,
          objednavky: 0,
          trzby: 0,
          konverze: 0
        };
      }

      dailyAggregations[key].kliky += parseNum(row[5]);
      dailyAggregations[key].naklady += parseNum(row[7]);
      dailyAggregations[key].objednavky += parseNum(row[8]);
      dailyAggregations[key].trzby += parseNum(row[9]);
      dailyAggregations[key].konverze += parseNum(row[11]);
    }
  }

  // Přeměň na řádky a seřaď
  var souhrnRows = [];
  for (var key in dailyAggregations) {
    var agg = dailyAggregations[key];
    var pno = agg.trzby > 0 ? Math.round((agg.naklady / agg.trzby) * 10000) / 100 : 0;

    var dateObj = new Date(agg.datum);
    var tyden = getISOWeek(dateObj) + ' (' + getWeekRange(dateObj) + ')';

    souhrnRows.push([
      agg.datum,
      tyden,
      agg.srovnavac,
      Math.round(agg.naklady * 100) / 100,
      agg.kliky,
      agg.objednavky,
      Math.round(agg.trzby * 100) / 100,
      pno,
      agg.konverze
    ]);
  }

  // Seřaď podle data a srovnávače
  souhrnRows.sort(function(a, b) {
    if (a[0] < b[0]) return -1;
    if (a[0] > b[0]) return 1;
    return a[2].localeCompare(b[2]);
  });

  // Zapiš do souhrnného listu
  var souhrnSheet = getOrCreateSheet(ss, CONFIG.SHEETS.SOUHRN, CONFIG.SOUHRN_HEADERS);

  // Vymaž starý obsah (ponech hlavičku)
  if (souhrnSheet.getLastRow() > 1) {
    souhrnSheet.getRange(2, 1, souhrnSheet.getLastRow() - 1, CONFIG.SOUHRN_HEADERS.length).clearContent();
  }

  if (souhrnRows.length > 0) {
    souhrnSheet.getRange(2, 1, souhrnRows.length, souhrnRows[0].length).setValues(souhrnRows);

    // Formátování
    formatSouhrnSheet(souhrnSheet, souhrnRows.length);

    logToSheet('Souhrn', 'Souhrnný report sestaven: ' + souhrnRows.length + ' řádků.', 'OK');
  } else {
    logToSheet('Souhrn', 'Žádná data pro souhrnný report.', 'WARN');
  }

  // Sestav i týdenní pivot
  buildWeeklyPivot(ss, souhrnRows);
}

/**
 * Sestaví týdenní pivot tabulku
 * Řádky = týdny, Sloupce = srovnávače + celkem
 */
function buildWeeklyPivot(ss, souhrnRows) {
  var weeklySheetName = 'Tydenni souhrn';
  var weeklySheet = ss.getSheetByName(weeklySheetName);

  if (!weeklySheet) {
    weeklySheet = ss.insertSheet(weeklySheetName);
  } else {
    weeklySheet.clearContents();
  }

  // Agregace po týdnech a srovnávačích
  var weeklyData = {};
  var allSrovnavace = {};

  for (var i = 0; i < souhrnRows.length; i++) {
    var row = souhrnRows[i];
    var tyden = row[1];
    var srovnavac = row[2];
    var naklady = row[3];

    allSrovnavace[srovnavac] = true;

    if (!weeklyData[tyden]) {
      weeklyData[tyden] = { celkem: 0 };
    }
    if (!weeklyData[tyden][srovnavac]) {
      weeklyData[tyden][srovnavac] = 0;
    }

    weeklyData[tyden][srovnavac] += naklady;
    weeklyData[tyden].celkem += naklady;
  }

  // Seřaď srovnávače
  var srovnavacList = Object.keys(allSrovnavace).sort();

  // Hlavička
  var pivotHeaders = ['Tyden'].concat(srovnavacList).concat(['CELKEM']);
  weeklySheet.appendRow(pivotHeaders);

  // Data
  var weekKeys = Object.keys(weeklyData).sort();
  var pivotRows = [];

  for (var w = 0; w < weekKeys.length; w++) {
    var week = weekKeys[w];
    var pivotRow = [week];

    for (var s = 0; s < srovnavacList.length; s++) {
      var val = weeklyData[week][srovnavacList[s]] || 0;
      pivotRow.push(Math.round(val * 100) / 100);
    }

    pivotRow.push(Math.round(weeklyData[week].celkem * 100) / 100);
    pivotRows.push(pivotRow);
  }

  if (pivotRows.length > 0) {
    weeklySheet.getRange(2, 1, pivotRows.length, pivotRows[0].length).setValues(pivotRows);
  }

  // Formátování
  var headerRange = weeklySheet.getRange(1, 1, 1, pivotHeaders.length);
  headerRange.setFontWeight('bold');
  headerRange.setBackground('#34A853');
  headerRange.setFontColor('#FFFFFF');
  weeklySheet.setFrozenRows(1);

  // Formát čísel jako měna
  if (pivotRows.length > 0) {
    weeklySheet.getRange(2, 2, pivotRows.length, srovnavacList.length + 1)
      .setNumberFormat('#,##0.00');
  }

  // Auto-resize
  for (var c = 1; c <= pivotHeaders.length; c++) {
    weeklySheet.autoResizeColumn(c);
  }
}

/**
 * Formátování souhrnného listu
 */
function formatSouhrnSheet(sheet, rowCount) {
  // Formát pro náklady a tržby (měna)
  sheet.getRange(2, 4, rowCount, 1).setNumberFormat('#,##0.00'); // Náklady
  sheet.getRange(2, 7, rowCount, 1).setNumberFormat('#,##0.00'); // Tržby
  sheet.getRange(2, 8, rowCount, 1).setNumberFormat('#,##0.00 "%"'); // PNO

  // Auto-resize sloupců
  for (var c = 1; c <= CONFIG.SOUHRN_HEADERS.length; c++) {
    sheet.autoResizeColumn(c);
  }
}
