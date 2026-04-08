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

  // Sestav týdenní pivot
  buildWeeklyPivot(ss, souhrnRows);

  // Sestav měsíční souhrn
  buildMonthlySouhrn(ss, souhrnRows);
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
 * Sestaví měsíční souhrn - agregace dat podle měsíce a srovnávače.
 *
 * Sheet "Mesicni souhrn":
 * Mesic | Srovnavac | Naklady | Kliky | Objednavky | Trzby | PNO | Konverze
 *
 * Jeden řádek = jeden měsíc + jeden srovnávač.
 * Slouží jako primární datový zdroj pro Looker Studio (13 měsíců zpět).
 *
 * @param {Spreadsheet} ss
 * @param {Array} souhrnRows - řádky ze souhrnného listu (denní data)
 */
function buildMonthlySouhrn(ss, souhrnRows) {
  var monthlyData = {};

  for (var i = 0; i < souhrnRows.length; i++) {
    var row = souhrnRows[i];
    var dateStr = String(row[0]); // YYYY-MM-DD
    var srovnavac = String(row[2]);

    // Měsíc jako první den měsíce YYYY-MM-01 → Looker Studio ho rozpozná jako datum
    // a umí formátovat jako "březen 2025", "April 2025" atd. dle locale
    var mesic = getMonthStart(dateStr);
    var key = mesic + '|' + srovnavac;

    if (!monthlyData[key]) {
      monthlyData[key] = {
        mesic: mesic,
        srovnavac: srovnavac,
        naklady: 0,
        kliky: 0,
        objednavky: 0,
        trzby: 0,
        konverze: 0
      };
    }

    monthlyData[key].naklady     += parseNum(row[3]);
    monthlyData[key].kliky       += parseNum(row[4]);
    monthlyData[key].objednavky  += parseNum(row[5]);
    monthlyData[key].trzby       += parseNum(row[6]);
    monthlyData[key].konverze    += parseNum(row[8]);
  }

  // Seřaď: nejdřív podle měsíce, pak podle srovnávače
  var monthlyRows = [];
  for (var key in monthlyData) {
    var m = monthlyData[key];
    var pno = m.trzby > 0 ? Math.round((m.naklady / m.trzby) * 10000) / 100 : 0;
    monthlyRows.push([
      m.mesic,
      m.srovnavac,
      Math.round(m.naklady * 100) / 100,
      m.kliky,
      m.objednavky,
      Math.round(m.trzby * 100) / 100,
      pno,
      m.konverze
    ]);
  }

  monthlyRows.sort(function(a, b) {
    if (a[0] < b[0]) return -1;
    if (a[0] > b[0]) return 1;
    return a[1].localeCompare(b[1]);
  });

  // Zapiš do sheetu
  var headers = ['Mesic', 'Srovnavac', 'Naklady', 'Kliky', 'Objednavky', 'Trzby', 'PNO', 'Konverze'];
  var sheet = ss.getSheetByName(CONFIG.SHEETS.MESICNI_SOUHRN);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEETS.MESICNI_SOUHRN);
    var hRange = sheet.getRange(1, 1, 1, headers.length);
    hRange.setValues([headers]);
    hRange.setFontWeight('bold');
    hRange.setBackground('#F57C00');
    hRange.setFontColor('#FFFFFF');
    sheet.setFrozenRows(1);
  } else {
    if (sheet.getLastRow() > 1) {
      sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).clearContent();
    }
  }

  if (monthlyRows.length > 0) {
    sheet.getRange(2, 1, monthlyRows.length, headers.length).setValues(monthlyRows);

    // Formátování čísel
    sheet.getRange(2, 3, monthlyRows.length, 1).setNumberFormat('#,##0.00'); // Naklady
    sheet.getRange(2, 6, monthlyRows.length, 1).setNumberFormat('#,##0.00'); // Trzby
    sheet.getRange(2, 7, monthlyRows.length, 1).setNumberFormat('#,##0.00'); // PNO

    for (var c = 1; c <= headers.length; c++) {
      sheet.autoResizeColumn(c);
    }
  }

  logToSheet('Souhrn', 'Měsíční souhrn sestaven: ' + monthlyRows.length + ' řádků.', 'OK');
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
