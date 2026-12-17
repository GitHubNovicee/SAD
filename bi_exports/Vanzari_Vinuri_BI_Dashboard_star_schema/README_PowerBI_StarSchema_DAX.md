# Vânzări Vinuri (Tema 2) — BI Dashboard — Model Star Schema & Măsuri DAX

## 1. Deschidere în Power BI Desktop (Ready to Show — 0 erori de cale)
1. Dublu-click pe **`Vanzari_Vinuri_BI_Dashboard.pbit`**.
2. Datele Star Schema sunt încorporate comprimat direct în șablon (`DataFolder` nu mai solicită dialog de parametru): Power BI Desktop încarcă automat toate tabelele, relațiile, ierarhiile și cele 46 de măsuri DAX (inclusiv fallback automat dacă un folder extern nu există).
3. După deschidere în Power BI Desktop, puteți apăsa **`File -> Save As (.pbix)`** dacă doriți salvarea unui snapshot `.pbix` cu cache VertiPaq integrat.
4. *Opțional*: în `Home -> Transform data -> DataFolder` puteți indica manual calea unui folder cu CSV-uri externe (`./Vanzari_Vinuri_BI_Dashboard_star_schema`).

## 2. Arhitectura Star Schema generată
- **`Fact_Sales` (`Sales.csv`)**: 446 linii tranzacții (`Order Number`, `Order Date`, `Delivery Date`, `CustomerKey`, `StoreKey`, `ProductKey`, `Quantity`, `Revenue USD`, `Cost USD`, plus coloanele DAX `Profit USD`, `Channel`, `Delivery Days`, `Delivery Bucket`).
- **`Dim_Customers` (`Customers.csv`)**: 125 clienți + coloane DAX `Age`, `Age Group`, `Lifetime Revenue`, `Customer Segment` (`1-VIP` &ge; 1,576.69).
- **`Dim_Products` (`Products.csv`)**: 15 produse + coloane DAX `Price Tier` (`37.7` / `38.7` / `39.7`), `Unit Margin %`, `Units Sold`.
- **`Dim_Stores` (`Stores.csv`)**: 5 locații (`StoreKey = 0` Online + magazine regionale cu `Square Meters`).
- **`Dim_Date`**: Tabel calendaristic DAX (`CALENDAR`) pe ani calendaristici compleți (`1 Ian – 31 Dec`, acoperind atât `Order Date`, cât și `Delivery Date`) + 2 relații către `Fact_Sales` (`Order Date` activă, `Delivery Date` activată prin `USERELATIONSHIP`).
- **`Exchange_Rates` (`Exchange_Rates.csv`)** + **`Currency Selector`** (`RON, EUR, USD, GBP, CAD, AUD`) + **`Growth Target`** (`GENERATESERIES(0, 0.5, 0.01)`).

## 3. Valori KPI de control (pentru verificare la prezentare)
- **Total Revenue (RON) [SUM]**: `106,988.58 RON` | **[AVERAGE / Linie]**: `239.88 RON`
- **Total Profit (RON) [SUM]**: `40,789.85 RON` (`38.1%`) | **[AVERAGE / Linie]**: `91.46 RON`
- **Profit Verification Diff (Lab 6 Tut. 11)**: `[Total Profit] - SUM(Fact_Sales[Profit USD]) = 0.00 RON`
- **Orders**: `220` | **Avg Order Value**: `486.31 RON`
- **Active Customers**: `125` (din care **VIP**: `13`)
- **Online Share %**: `34.0%` | **On-time Delivery %**: `77.1%`

## 4. Note metodologice Lab 6 (OLAP, Ierarhii, DAX în cascadă & Power BI Web / Excel PowerPivot)
1. **Regula de proiectare a ierarhiilor geografice (evitarea erorii `DimGeography` din AdventureWorks)**:
   - Toate dimensiunile cu ierarhii (`Dim_Customers`: `Continent -> Country -> State -> City`, `Dim_Products`: `Category -> Subcategory -> Brand -> Product Name`, `Dim_Stores`: `State -> Store Label`, `Dim_Date`: `Year -> Quarter -> Month -> Date`) au **relație directă `1 -> *` către `Fact_Sales`**. Astfel, propagarea filtrului OLAP este exactă pe fiecare nivel expandat (`+` / `-`), evitând repetiția carteziană a totalului general pe fiecare rând.
2. **Măsuri DAX în cascadă & comutare agregare KPI `SUM` vs `AVERAGE` (Tutoriale 11–14)**:
   - Cascadă **`SUM`**: `[Total Revenue]` & `[Total Cost]` &rarr; `[Total Profit] = [Total Revenue] - [Total Cost]` &rarr; `[Profit Margin %] = DIVIDE([Total Profit], [Total Revenue])` &rarr; `[Revenue Target]` &rarr; `[KPI Status]`.
   - Verificare integritate (Tut. 11): `[Profit Verification Diff] = [Total Profit] - SUM(Fact_Sales[Profit USD])`.
   - Cascadă **`AVERAGE`** (Tut. 14): `[Avg Revenue per Line] = AVERAGE(Fact_Sales[Revenue USD])`, `[Avg Cost per Line] = AVERAGE(Fact_Sales[Cost USD])`, `[Avg Profit per Line]`, `[Avg Revenue Target (AVG)]`, `[KPI Status (AVG)]`.
3. **Deschidere în Power BI Web (`app.powerbi.com`) / Excel PowerPivot**:
   - Încărcați fișierul companion **`*_PowerBI_Web_StarSchema.xlsx`** în **`app.powerbi.com`** (`New -> Semantic model / Upload -> Excel`) sau deschideți-l direct în Excel / PowerPivot: cele 6 tabele OpenXML Star Schema au coloane de tip Date native și stiluri complete Excel.
