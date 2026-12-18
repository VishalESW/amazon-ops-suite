# YoY Amazon Sales report: data map

Reference: `WHOOSH YoY AMAZON SALES Apr 30, 2025 YOY.xlsx`. Template (figures removed):
`assets/yoy_report_template.xlsx`.

## Workbook layout

| Sheet | Contents |
|---|---|
| Amazon Total YoY | One block per marketplace (38 rows, every 39 rows): each metric by month for the last 8 years with a YoY % column, a % table (return %, fee and ad ratios), the budget table in the home currency (B–E), FX cells (C2:E3) and the seasonality table. |
| Amazon <Market> | One sheet per marketplace with sales. Ten year blocks of 17 rows, newest first: 12 months plus a total. |

The marketplaces are whichever ones in the seller account have transactions, e.g. Demister gets Amazon USA and Amazon Canada.

## Market sheet columns

| Col | Field | Source (Finances API, `listTransactions` 2024-06-19) | Source (Date Range CSV) |
|---|---|---|---|
| C | FBM Sales | `Shipment` › `Sales/ProductCharges` where the item's `fulfillmentNetwork` = MFN | `type=Order`, fulfillment = Seller, product sales |
| D | FBA Sales | same, `fulfillmentNetwork` = AFN | `type=Order`, fulfillment = Amazon, product sales |
| E | Other Sales | Shipping and gift-wrap credits, `Sales/Other`, FBA inventory reimbursements (net of clawbacks), positive adjustments | shipping credits + gift wrap credits + other on orders and refunds; positive adjustments |
| F | Promos Rebates / Discounts | `Expenses/PromoRebates` (shipments) + `Refunded Expenses/PromoRebates` | promotional rebates |
| G | Total Gross Sales | formula | formula |
| H / I | FBM / FBA Returns | `Refund` › `Refunded Sales/ProductCharges` split by network (falls back to the order's shipment) | `type=Refund`, product sales, split by fulfillment |
| J, K | Total Returns, Total Net Sales | formula | formula |
| L | Referral Fees | `AmazonFees/Commission`, closing fees, digital services fee, net of commission refunded on returns (`Refunded Expenses/AmazonFees`) | selling fees |
| M | FBA Fulfillment Fees | `AmazonFees/FBAPerUnitFulfillmentFee` (+ weight/order fees), shipping and gift-wrap chargebacks | fba fees |
| N | Advertising Costs | `ProductAdsPayment` (Amazon's ad charges, "Cost of Advertising") | `Service Fee` "Cost of Advertising" |
| O | Storage + Inventory Fees | `ServiceFee` storage, long-term storage, inbound placement and transport, removal and disposal | `FBA Inventory Fee`, storage service fees |
| P | COGS (xx%) | formula: (FBM+FBA sales) × (1 − % in the header). Edit the % in the header cell. | |
| Q | Other Costs | Other service fees (subscription, coupon and deal fees, Vine), negative adjustments, `Refunded Expenses/Other` | other transaction fees, remaining service fees, negative adjustments |
| R–AA | Totals and ratios | formulas | formulas |

These are excluded: tax (marketplace facilitator), `Transfer`/disbursements, debt recovery, account reserves (`ReserveCredit`/`ReserveDebit`, which are funds Amazon holds back and later releases, not sales or costs), and the release copy of a deferred sale (`DEFERRED_TRANSACTION_ID`), which keeps sales from being counted twice. Months are taken by posted date, as in Seller Central's Date Range report.

## Source limits (tested on a live account)

| Source | Result |
|---|---|
| `GET_DATE_RANGE_FINANCIAL_TRANSACTION_DATA` via the Reports API | Refused: "report type 1202 is not allowed". It can only be requested in Seller Central. |
| Finances API v0 and 2024-06-19 | Works, with full detail and the FBA/FBM flag, but keeps **730 days** only. |
| Settlement reports (Reports API) | Last 90 days only. |
| Seller Central MCP connector | LWA client authentication fails (its stored credentials are stale). |

So the last 2 years come from the API, and each month is saved in `yoy_months`, so history keeps building up. Older years come from uploaded Date Range CSVs (Payments › Reports Repository › Date Range Report › Transaction).

## Total sheet

- The H–O month links point to each market sheet's year blocks, same as the reference.
- Budget actuals (column D) are the sum of each marketplace's net product sales × FX to the home currency. The home currency is the account's own marketplace.
- FX cells are pre-filled with ECB rates (frankfurter.app) and can be edited.
- Budget figures (column C, the market table and the seasonality budget) are left as inputs.

## Month cut-off

Transactions are counted in the month of their posted date in the marketplace's own time zone. North America (US, CA, MX) uses Pacific time, the same as Seller Central's reports. Without this, sales from the last hours of each month land in the wrong month.

## Saved inputs (budget, COGS %, FX)

These are stored per account in the app (`settings` scope `yoy:<account_id>`) and written into every new download. They are entered on the YoY page, or loaded from an edited report via "Load from report".

- **Budget** for the report year:
  - Monthly budget goes in Amazon Total YoY C6:C17 (actuals in D are that year's net product sales × FX).
  - The yearly budget per marketplace goes in the table under "Budget YYYY".
  - The seasonality table takes its yearly total and monthly split from the monthly budget.
- **COGS %**: the "COGS (nn%)" header on each marketplace sheet. COGS = (FBA+FBM sales) × (1 − nn%).
- **FX**: a saved rate wins; a blank rate means today's ECB rate.

## Product data, unit-cost COGS, Summary tab

- **Per-SKU monthly totals** (`yoy_products`) come from each transaction's item lines, which add up exactly to the transaction. Each item carries its SKU, ASIN and quantity. The same applies to CSV imports (using the sku and quantity columns). Each SKU gets units, sales, promos, returns, returned units, referral fees and FBA fees.
- **Unit costs** are saved per marketplace and SKU in the app, in that marketplace's currency. They are entered on the YoY page (table or CSV `sku,unit_cost[,marketplace]`), or typed into the Products tab's blue column and loaded back with "Load from report". For months with product data:
  - COGS = Σ units × unit cost.
  - SKUs without a cost use sales × (1 − COGS %).
  - Older months keep the % formula.
- **Products <Market>** tab: one row per SKU for the report year, compared with the same months last year.
  - Columns: units, sales, promos, returns, net sales, return %, referral, FBA, unit cost, COGS, contribution (before ads, storage and other account costs), margin, LY units / net sales, YoY %, and monthly net sales.
- **Summary** tab, first in the workbook:
  - Year to date vs the same months last year, plus budget YTD, for each metric, in the home currency.
  - A table by marketplace.
  - Monthly series with two charts (net sales this year vs last year, total net $).
  - The top 10 products.
  - All of it is formulas over Amazon Total YoY and the Products tabs.

## Ad spend per product, live view, client PDF

- **Ad spend per product:** AdLabs entity `product`, by month and ASIN (`yoy_ads`).
  - This covers Sponsored Products and Display, plus Sponsored Brands split across its ASINs.
  - Each ASIN's spend is split across its SKUs by sales share.
  - The AdLabs profile for each marketplace is matched by account name and country, and can be overridden in the saved inputs (`ad_profiles`).
  - It is campaign-attributed spend, so it can differ from Amazon's monthly ad invoice (the Advertising Costs column).
- **Live view** (`/yoy/view`):
  - Built from saved data only (no Amazon calls), through `utils/yoy_summary.compute`. That uses the same logic as the workbook and matches its formulas.
  - Shows headline cards, monthly net sales against last year and budget, total net $ by month, cost mix, marketplaces and top products, with account / year / marketplace filters.
- **Client PDF** (`utils/yoy_pdf.py`, reportlab): 2 pages from the same summary.
  - Built together with each report, and on demand from the live view.
