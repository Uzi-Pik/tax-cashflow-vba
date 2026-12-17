# Tax cash flow in Excel VBA

A six-month cash forecast for a tax practice. The demo has 576 postings across eight fictional clients. Search by client ID, name or line of work, then compare base, downside and upside cash flow in the same UserForm. The chart separates booked months from forecast months. The reserve is a planning amount, not a calculation of tax due.

**Test status:** The `.xlsm` contains the native VBA project and UserForm, checked by reading the saved file back. The worksheet calculations and the Bank of Israel endpoint were checked separately. VBA compilation, the UserForm, chart export and live refresh have not yet been run in Windows desktop Excel. `VerifyOffline` runs the included checks on a fresh copy without contacting the bank.

![Six-month forecast and sensitivity table in the workbook](docs/workbook-preview.png)

## Open the workbook

- [Tax-Cashflow.xlsm](Tax-Cashflow.xlsm) contains the VBA modules and the embedded MSForms designer. On **Windows desktop Excel**, use **Open VBA workbench** on the Dashboard (or run `OpenTaxWorkbench` from Developer > Macros). Inspect the source before allowing its macros under your existing policy. Do not change the global macro settings.
- [Tax-Cashflow-Preview.xlsx](Tax-Cashflow-Preview.xlsx) is the macro-free version. Its formulas, worksheet chart, booked ledger and sensitivity table can be inspected without running VBA. The worksheet shows all eight clients; the form handles client-level forecasts.

Try searching for `C104` (Harbor Metering) or `Toolmaking`. Change the stress from 12% to 20%, recalculate, then compare the downside cash and sensitivity grid. Double-clicking a matching client also recalculates. Nothing is fetched on open.

## How the forecast works

1. The ledger keeps each receipt or spending entry in ILS or USD. Booked cash uses that posting's stored FX rate; fetching a new rate never rewrites a historical figure.
2. Each forecast month starts with the same month last year, applies separate receipt and spending adjustments, and converts projected USD at the selected rate. Downside reduces receipts by the stress rate and adds half that rate to spending. Upside reverses both moves.
3. The reserve applies the chosen percentage to each positive base month. The grid crosses three stress levels with USD/ILS at -5%, unchanged and +5%. The trailing receipts backtest is the sum of absolute forecast errors divided by the sum of actual receipts, using last year's corresponding months as the forecast.

Under the starting assumptions (8% receipts, 6% spending, 25% reserve, 12% stress and an illustrative 3.45 ILS/USD), the all-client base forecast is ILS 697,223 before a planning reserve of ILS 174,306. The model is cash-based and does not handle VAT, statutory tax rates, filing, receivables aging or cash balances. It is a portfolio example, not a tool for preparing a return.

## Market data

**Refresh BoI FX** requests the latest ten published observations of `RER_USD_ILS` via the [Bank of Israel SDMX guide](https://www.boi.org.il/information/bank-paymnts/guide/api-guide/) and its [CSV endpoint](https://edge.boi.gov.il/FusionEdgeServer/sdmx/v2/data/dataflow/BOI.STATISTICS/EXR/1.0/RER_USD_ILS?format=csv&lastNObservations=10). It uses the newest observation date, not the request time, and rejects a response more than seven calendar days old. A failed refresh leaves the previous cache untouched. A stale downloaded snapshot cannot drive a fresh calculation; use a labeled manual assumption or refresh. Only the public series query goes to the bank. The workbook ships with illustrative FX, not a saved official-rate history.

There is no Tel Aviv Stock Exchange feed in this version. [TASE Data Hub](https://www.tase.co.il/en/content/products_lobby/data_services) offers separate access for internal use and redistribution. The project does not scrape it, embed an API credential or redistribute quotes.

## Source and checks

- [`src/modules`](src/modules): ledger validation and monthly roll-up, scenario calculation, CSV parsing, rate cache, chart bridge and offline checks.
- [`src/forms`](src/forms): UserForm control geometry and VBA events. The chart is rendered by Excel, then shown in the form as an image; the temporary file is removed after loading. Nothing needs an external chart library.
- [`tools`](tools): fictional workbook generator and cross-platform packaging scripts. [`Build-Workbook.ps1`](Build-Workbook.ps1) is an alternative source-build route on Windows desktop Excel. See [build and verification](docs/verification.md).
