/**
 * DSKO - Konfigurace
 * Centrální konfigurace pro všechny srovnávače
 */

// ============================================
// NASTAVENÍ SPREADSHEET STRUKTURY
// ============================================
var CONFIG = {
  // Názvy listů v Google Sheets
  SHEETS: {
    HEUREKA_CZ: 'Heureka CZ',
    HEUREKA_SK: 'Heureka SK',
    ARUKERESO: 'Arukereso',
    ZBOZI: 'Zbozi.cz',
    FAVI_CZ: 'FAVI CZ',
    FAVI_SK: 'FAVI SK',
    SOUHRN: 'Souhrn',
    MESICNI_SOUHRN: 'Mesicni souhrn',
    LOG: 'Log'
  },

  // Hlavičky sloupců (jednotný formát pro všechny srovnávače)
  HEADERS: [
    'Datum',
    'Srovnavac',
    'Produkt_ID',
    'Produkt_nazev',
    'Kategorie',
    'Kliky',
    'CPC',
    'Naklady',
    'Objednavky',
    'Trzby',
    'PNO',
    'Konverze'
  ],

  // Hlavičky pro souhrnný list (denní agregace po srovnávačích)
  SOUHRN_HEADERS: [
    'Datum',
    'Tyden',
    'Srovnavac',
    'Naklady',
    'Kliky',
    'Objednavky',
    'Trzby',
    'PNO',
    'Konverze'
  ]
};

/**
 * Získá hodnotu z Script Properties
 */
function getProperty(key) {
  return PropertiesService.getScriptProperties().getProperty(key);
}

/**
 * Nastaví hodnotu do Script Properties
 */
function setProperty(key, value) {
  PropertiesService.getScriptProperties().setProperty(key, value);
}

/**
 * SETUP FUNKCE - Spustit jednou ručně pro nastavení API klíčů
 * Upravte hodnoty níže a spusťte tuto funkci v Apps Script editoru
 */
function setupProperties() {
  var props = PropertiesService.getScriptProperties();

  props.setProperties({
    // Google Sheet ID (z URL: docs.google.com/spreadsheets/d/TOTO_JE_ID/edit)
    'SPREADSHEET_ID': 'ZADEJ_SPREADSHEET_ID',

    // Heureka CZ - API klíč z: sluzby.heureka.cz → Statistiky a reporty → API měření konverzí
    'HEUREKA_CZ_API_KEY': 'ZADEJ_API_KLIC_CZ',

    // Heureka SK - API klíč z: sluzby.heureka.sk → Statistiky a reporty → API měření konverzí
    'HEUREKA_SK_API_KEY': 'ZADEJ_API_KLIC_SK',

    // Arukereso - API klíč z admin panelu Arukereso
    'ARUKERESO_API_KEY': 'ZADEJ_API_KLIC_ARUKERESO',

    // Zbozi.cz (Sklik Fenix API)
    // ZBOZI_API_KEY = Refresh Token (API klíč z Sklik → Nastavení → Správa klíčů API Fénix)
    // ZBOZI_SHOP_ID = premiseId (zjistíš přes funkci listZboziShops() nebo v URL Sklik admin)
    'ZBOZI_SHOP_ID': 'ZADEJ_PREMISE_ID',
    'ZBOZI_API_KEY': 'ZADEJ_FENIX_REFRESH_TOKEN',

    // FAVI - login údaje (pro budoucí scraping, zatím CSV)
    'FAVI_CZ_EMAIL': '',
    'FAVI_CZ_PASSWORD': '',
    'FAVI_SK_EMAIL': '',
    'FAVI_SK_PASSWORD': ''
  });

  Logger.log('Properties nastaveny úspěšně.');
}
