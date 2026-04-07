# DSKO - Looker Studio Reporting pro zbožové srovnávače

## Přehled projektu
Tvorba Looker Studio reportů pro klienta provozujícího e-shop na zbožových srovnávačích:
- **Heureka.CZ**
- **Heureka.SK**
- **Arukereso.hu** (součást Heureka Group od 2016)
- Případně další zbožové srovnávače klienta

## Heureka Group REST API (CZ, SK, Arukereso)

### Endpoint
`GET https://api.heureka.group/v1/reports/conversions?date=YYYY-MM-DD`

### Autentizace
Header: `x-heureka-api-key: VÁŠ_API_KLÍČ`
- API klíč: sluzby.heureka.cz → Statistiky a reporty → API měření konverzí
- Stejné API pro CZ, SK i Arukereso (různé API klíče pro každý e-shop)
- Dokumentace: https://api.heureka.group/v1/reports/docs

### CSV export (fallback)
- sluzby.heureka.cz → Statistiky a reporty → Statistiky (Nové) → "Stáhnout report"
- Formát: `report-YYYY-MM-DD-to-YYYY-MM-DD.csv`

### Struktura dat (CSV i API - identická)
```
date, product_card_id, on_bidded_position, satellite_name, click_source,
shop_item_id, shop_item_name, portal_category_id,
visits_total, visits_free, visits_bidded, visits_not_bidded,
costs_with_vat_total, costs_with_vat_bidded, costs_with_vat_not_bidded,
costs_without_vat_total, costs_without_vat_bidded, costs_without_vat_not_bidded,
orders_total, orders_free, orders_bidded, orders_not_bidded,
revenue_total, revenue_free, revenue_bidded, revenue_not_bidded
```

### Mapování na náš jednotný formát
| Heureka pole | Náš sloupec | Poznámka |
|---|---|---|
| date | Datum | YYYY-MM-DD |
| shop_item_id | Produkt_ID | |
| shop_item_name | Produkt_nazev | |
| portal_category_id | Kategorie | číslo ID |
| visits_total | Kliky | celkové návštěvy |
| costs_with_vat_total | Naklady | s DPH |
| vypočteno | CPC | Naklady / Kliky |
| orders_total | Objednavky | |
| revenue_total | Trzby | |
| vypočteno | PNO | (Naklady / Trzby) * 100 |

### Klient: TvujRegal.cz
- E-shop: regály, kovové regály, dřevěné regály, zahradní doplňky
- Hlavní kategorie na Heurece: 2389 (regály), 1726 (dřevěné), 1188, 2882, 4961

## Arukereso.hu
- Součást Heureka Group → podobné administrační rozhraní
- Standardní XML/CSV feed formáty
- Statistiky dostupné přes admin panel obdobně jako u Heureky
- Integrace přes Mergado (mergado.com/integration/arukereso)

## Looker Studio - klíčové postupy

### Připojení Google Sheets jako data source
1. V Looker Studiu kliknout na **Add data** (Přidat data)
2. Vybrat konektor **Google Sheets**
3. Vybrat spreadsheet a worksheet
4. Nastavit options → **ADD**

### Blending dat (sloučení více zdrojů)
- Lze sloučit až **5 data sources** v jednom reportu
- Funguje jako **LEFT OUTER JOIN**
- Vyžaduje **join key** - sdílená dimenze mezi zdroji (např. datum, produkt)
- Postup: v komponentě grafu/tabulky zvolit **Blend Data**

### Týdenní agregace dat
- Funkce `YEARWEEK(Date)` - vrací rok a číslo týdne
- Pro vlastní týdenní rozsahy (např. 1.4.-7.4.) použít calculated field:
  ```
  CASE
    WHEN Date >= DATE(2026, 4, 1) AND Date <= DATE(2026, 4, 7) THEN "1.4.-7.4."
    WHEN Date >= DATE(2026, 4, 8) AND Date <= DATE(2026, 4, 14) THEN "8.4.-14.4."
    ...
  END
  ```
- Nebo použít ISO Week s filtrem na date range

### Calculated fields (vypočítaná pole)
- Příklady: `Price * Discount`, `TODAY() - 7`
- Podmínky: `IF(FINAL GRADE > 35, "PASS", "FAIL")`
- PNO výpočet: `Náklady / Tržby * 100`

## Struktura reportů

### Report 1: Heureka.CZ
- Přehled nákladů, kliků, konverzí, PNO
- Denní/týdenní/měsíční pohled
- Top produkty a kategorie

### Report 2: Heureka.SK
- Stejná struktura jako CZ

### Report 3: Arukereso.hu
- Stejná struktura přizpůsobená HU trhu

### Report 4: Souhrnný report všech srovnávačů
- Všechny zbožové srovnávače klienta
- Náklady sčítané po týdnech (pondělí-neděle)
- Celkové náklady, kliky, konverze, PNO
- Srovnání výkonu mezi srovnávači
- Tabulka s týdenními součty (sloupce: Týden, Heureka CZ, Heureka SK, Arukereso, Další srovnávače, Celkem)

## Doporučená struktura Google Sheets pro souhrnný report

### Sheet: "Náklady srovnávače"
| Datum | Srovnávač | Náklady | Kliky | Konverze | Tržby | PNO |
|-------|-----------|---------|-------|----------|-------|-----|
| 2026-04-01 | Heureka CZ | ... | ... | ... | ... | ... |
| 2026-04-01 | Heureka SK | ... | ... | ... | ... | ... |
| 2026-04-01 | Arukereso | ... | ... | ... | ... | ... |

- Jeden řádek = jeden den + jeden srovnávač
- V Looker Studiu pak agregace přes YEARWEEK() nebo vlastní calculated field pro týdny

## Architektura řešení

### Přehled
Google Apps Script + Google Sheets (datový sklad) + denní automatické stahování + Looker Studio

### Srovnávače klienta
| Srovnávač | Metoda získání dat | Automatizace |
|-----------|-------------------|--------------|
| Heureka CZ | XML report (fixní URL, 1x denně) | Plná |
| Heureka SK | XML report (fixní URL, 1x denně) | Plná |
| Arukereso.hu | XML report (Heureka Group) | Plná |
| Zboží.cz | Sklik/Fenix API (REST) | Plná |
| FAVI CZ | CSV import z admin | Ruční (nemá API) |
| FAVI SK | CSV import z admin | Ruční (nemá API) |

### Struktura projektu
```
DSKO/
├── CLAUDE.md              # Dokumentace
├── .env.example           # Šablona pro API klíče
├── appsscript.json        # Apps Script manifest
└── src/
    ├── config.gs          # Konfigurace, Script Properties
    ├── utils.gs           # Utility funkce (datum, HTTP, parsování)
    ├── heureka.gs         # Heureka CZ/SK/Arukereso connector
    ├── zbozi.gs           # Zboží.cz connector (Sklik API)
    ├── favi.gs            # FAVI CZ/SK (scraping + CSV import)
    ├── souhrn.gs          # Souhrnný report, týdenní pivot
    └── main.gs            # Orchestrátor, triggery, menu
```

### Google Sheets struktura
| List | Účel |
|------|------|
| Heureka CZ | Denní data z Heureka.cz |
| Heureka SK | Denní data z Heureka.sk |
| Arukereso | Denní data z Arukereso.hu |
| Zbozi.cz | Denní data ze Zboží.cz |
| FAVI CZ | Denní data z FAVI.cz |
| FAVI SK | Denní data z FAVI.sk |
| Souhrn | Agregovaná data - denní po srovnávačích |
| Tydenni souhrn | Pivot: týdny × srovnávače × náklady |
| Log | Logy importu |
| FAVI CZ_import | Pro ruční CSV import z FAVI CZ |
| FAVI SK_import | Pro ruční CSV import z FAVI SK |
| Zbozi_import | Pro ruční CSV import ze Zboží.cz |

## Nasazení (Deployment)

### Krok 1: Vytvoření Google Sheets
1. Vytvořit nový Google Spreadsheet
2. Zkopírovat jeho ID z URL (mezi `/d/` a `/edit`)

### Krok 2: Google Apps Script
1. Jít na https://script.google.com → Nový projekt
2. Zkopírovat obsah všech `.gs` souborů z `src/` do editoru
3. Soubory vytvořit ve správném pořadí: config → utils → heureka → zbozi → favi → souhrn → main
4. Upravit `appsscript.json` (Project Settings → Show manifest file)

### Krok 3: Konfigurace
1. Spustit funkci `setupProperties()` - vyplnit API klíče
2. Nastavit `SPREADSHEET_ID` na ID vytvořeného spreadsheet
3. Zadat XML URL pro Heureka CZ/SK/Arukereso z administrace
4. Zadat Shop ID a API klíč pro Zboží.cz
5. (Volitelně) FAVI přihlašovací údaje

### Krok 4: Inicializace
1. Spustit `initializeSpreadsheet()` - vytvoří všechny listy
2. Spustit `importHistoricalData()` - naplní historická data
3. Spustit `setupDailyTrigger()` - nastaví denní import v 6:00

### Krok 5: Looker Studio
1. Vytvořit nový report v Looker Studio
2. Add data → Google Sheets → vybrat spreadsheet
3. Přidat listy jako data sources:
   - "Souhrn" pro souhrnný přehled
   - "Tydenni souhrn" pro týdenní pivot
   - Jednotlivé listy pro detailní reporty
4. Nastavit date range filtry, grafy, tabulky

### Krok 5b: Looker Studio - Blend pro souhrnný report
1. Přidat všechny sheety jako data sources
2. Resource → Manage blended data → Add a blend
3. Join key: Datum
4. Metriky: Náklady, Kliky, Objednávky, Tržby z každého zdroje
5. Calculated field pro PNO: `SUM(Naklady) / SUM(Trzby) * 100`

## Údržba
- **Denní trigger** běží automaticky v 6:00 CET
- **FAVI data** je nutné importovat ručně (CSV z admin každý měsíc)
- **Log sheet** sleduje stav importů a chyby
- **Custom menu** v Sheets: DSKO Import → jednotlivé akce
