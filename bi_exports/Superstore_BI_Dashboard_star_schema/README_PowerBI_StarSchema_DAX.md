# Superstore Retail — BI Dashboard — Model Star Schema & Măsuri DAX

## 1. Deschidere în Power BI Desktop (Ready to Show — 0 erori de cale)
1. Dublu-click pe **`Superstore_BI_Dashboard.pbit`**.
2. Datele Star Schema sunt încorporate comprimat direct în șablon (`DataFolder` nu mai solicită dialog de parametru): Power BI Desktop încarcă automat toate tabelele, relațiile, ierarhiile și cele 46 de măsuri DAX (inclusiv fallback automat dacă un folder extern nu există).
3. După deschidere în Power BI Desktop, puteți apăsa **`File -> Save As (.pbix)`** dacă doriți salvarea unui snapshot `.pbix` cu cache VertiPaq integrat.
4. *Opțional*: în `Home -> Transform data -> DataFolder` puteți indica manual calea unui folder cu CSV-uri externe (`./Superstore_BI_Dashboard_star_schema`).

## 2. Arhitectura Star Schema generată
- **`Fact_Sales` (`Sales.csv`)**: 9,994 linii tranzacții (`Order Number`, `Order Date`, `Delivery Date`, `CustomerKey`, `StoreKey`, `ProductKey`, `Quantity`, `Revenue USD`, `Cost USD`, plus coloanele DAX `Profit USD`, `Channel`, `Delivery Days`, `Delivery Bucket`).
- **`Dim_Customers` (`Customers.csv`)**: 793 clienți + coloane DAX `Age`, `Age Group`, `Lifetime Revenue`, `Customer Segment` (`1-VIP` &ge; 6,038.48).
- **`Dim_Products` (`Products.csv`)**: 1,850 produse + coloane DAX `Price Tier` (`8.65` / `50.94` / `168.54`), `Unit Margin %`, `Units Sold`.
- **`Dim_Stores` (`Stores.csv`)**: 50 locații (`StoreKey = 0` Online + magazine regionale cu `Square Meters`).
- **`Dim_Date`**: Tabel calendaristic DAX (`CALENDAR`) pe ani calendaristici compleți (`1 Ian – 31 Dec`, acoperind atât `Order Date`, cât și `Delivery Date`) + 2 relații către `Fact_Sales` (`Order Date` activă, `Delivery Date` activată prin `USERELATIONSHIP`).
- **`Exchange_Rates` (`Exchange_Rates.csv`)** + **`Currency Selector`** (`USD, RON, EUR, GBP, CAD, AUD`) + **`Growth Target`** (`GENERATESERIES(0, 0.5, 0.01)`).

## 3. Valori KPI de control (pentru verificare la prezentare)
- **Total Revenue (USD) [SUM]**: `2,297,200.86 USD` | **[AVERAGE / Linie]**: `229.86 USD`
- **Total Profit (USD) [SUM]**: `286,397.02 USD` (`12.5%`) | **[AVERAGE / Linie]**: `28.66 USD`
- **Profit Verification Diff (Lab 6 Tut. 11)**: `[Total Profit] - SUM(Fact_Sales[Profit USD]) = 0.00 USD`
- **Orders**: `5,009` | **Avg Order Value**: `458.61 USD`
- **Active Customers**: `793` (din care **VIP**: `80`)
- **Online Share %**: `32.7%` | **On-time Delivery %**: `100.0%`

## 4. Note metodologice Lab 6 (OLAP, Ierarhii, DAX în cascadă & Power BI Web / Excel PowerPivot)
1. **Regula de proiectare a ierarhiilor geografice (evitarea erorii `DimGeography` din AdventureWorks)**:
   - Toate dimensiunile cu ierarhii (`Dim_Customers`: `Continent -> Country -> State -> City`, `Dim_Products`: `Category -> Subcategory -> Brand -> Product Name`, `Dim_Stores`: `State -> Store Label`, `Dim_Date`: `Year -> Quarter -> Month -> Date`) au **relație directă `1 -> *` către `Fact_Sales`**. Astfel, propagarea filtrului OLAP este exactă pe fiecare nivel expandat (`+` / `-`), evitând repetiția carteziană a totalului general pe fiecare rând.
2. **Măsuri DAX în cascadă & comutare agregare KPI `SUM` vs `AVERAGE` (Tutoriale 11–14)**:
   - Cascadă **`SUM`**: `[Total Revenue]` & `[Total Cost]` &rarr; `[Total Profit] = [Total Revenue] - [Total Cost]` &rarr; `[Profit Margin %] = DIVIDE([Total Profit], [Total Revenue])` &rarr; `[Revenue Target]` &rarr; `[KPI Status]`.
   - Verificare integritate (Tut. 11): `[Profit Verification Diff] = [Total Profit] - SUM(Fact_Sales[Profit USD])`.
   - Cascadă **`AVERAGE`** (Tut. 14): `[Avg Revenue per Line] = AVERAGE(Fact_Sales[Revenue USD])`, `[Avg Cost per Line] = AVERAGE(Fact_Sales[Cost USD])`, `[Avg Profit per Line]`, `[Avg Revenue Target (AVG)]`, `[KPI Status (AVG)]`.
3. **Deschidere în Power BI Web (`app.powerbi.com`) / Excel PowerPivot**:
   - Încărcați fișierul companion **`*_PowerBI_Web_StarSchema.xlsx`** în **`app.powerbi.com`** (`New -> Semantic model / Upload -> Excel`) sau deschideți-l direct în Excel / PowerPivot: cele 6 tabele OpenXML Star Schema au coloane de tip Date native și stiluri complete Excel.
