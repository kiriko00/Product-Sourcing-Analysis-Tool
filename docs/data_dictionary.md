# Data dictionary

## Import conventions

CSV files use UTF-8 and a header row. Excel imports use the active tab and row 1 unless `--sheet` and `--header-row` are supplied. Lowercase snake_case headers and their equivalent space-separated labels are accepted. Identifiers, model names and size fields use text, even when they look numeric. Dates use `YYYY-MM-DD` in CSV or native dates in Excel. Dates between 1901 and 2200 are supported. Prices and costs use plain USD numbers with at most two decimal places. Enter zero for a known zero expense. Input fields accept literal values.

Supply research targets or comparable listings before opportunities or inventory so each Product ID exists. Record amounts and dates at the individual unit level. Keep private exports and generated workbooks inside `.local/`.

## `--targets` and `import-targets` input

Required fields are `product_id`, `title`, `brand`, `model`, `category`, `size`, and `condition`. Reuse the same Product ID across conditions of one identical variant. Each registered product-condition combination is analyzed across supported marketplaces, even when source data is missing.

## `import-comps` input

| Field | Meaning and constraints |
| --- | --- |
| `listing_id` | Globally unique stable listing ID. Prefix a provider ID with the marketplace if IDs can overlap. |
| `product_id` | Stable ID for the exact brand, model, category and size or variant. |
| `title` | Human-readable product name. The first title imported for a Product ID stays in the catalogue. |
| `brand`, `model`, `category`, `size` | Required identity fields. Example sizes include `US 9`, `M`, `Black`, and `One Size`. |
| `condition` | `New`, `Like New`, `Good`, or `Fair`. |
| `marketplace` | `eBay`, `Depop`, `Poshmark`, `Grailed`, `Vinted`, or `Facebook Marketplace`. |
| `asking_price` | Observed asking item price, strictly positive when available. Leave blank when the source does not show it. |
| `sold_price` | Actual item sale price, strictly positive when known. Leave blank if unknown or active. |
| `shipping_cost` | Observed shipping amount, zero or greater. Leave blank when unpublished. |
| `currency` | `USD`. Convert foreign prices consistently before supplying them as USD. |
| `listing_date` | Date the listing began, on or before observation. Leave blank if the date is unavailable. |
| `sale_date` | Actual sale date when known. Between the known listing date and observation. Explicitly sold records with no sale date remain visible and do not count in recent sales. |
| `status` | `Active` or `Sold`. |
| `observation_date` | Date the source observed the listed state or transaction. |
| `source_url` | Public HTTP(S) listing URL. Required for Public Listing. A supplied URL must be unique within its marketplace. Remove sensitive query parameters before importing. |
| `evidence_ref` | Optional local filename and row, screenshot label, or another evidence reference. |
| `source_type` | `Public Listing`, `Manual` for supplied evidence, `Authorized Export`, or `Authorized API`. `Synthetic` is reserved for the isolated test fixture. |

An identical listing reimport is idempotent. Multiple rows for one ID in a batch are rejected. Same-day evidence can fill blank fields while preserving known facts. A later observation may update an active listing or mark it sold, with stable product, marketplace, currency and any known listing date. It can also fill a missing sold price or sale date. A conflicting ID or source URL rejects the entire batch.

## `import-opportunities` input

| Field | Meaning and constraints |
| --- | --- |
| `opportunity_id` | Stable, unique sourcing record ID. |
| `product_id` | Existing Product ID. |
| `condition` | Same condition categories as comparables. |
| `purchase_price` | Offer price before acquisition expenses, zero or greater. |
| `acquisition_expenses` | Inbound shipping, repair costs and other acquisition expenses, zero or greater. |
| `source`, `notes` | Optional sourcing channel and context. |

## `import-inventory` input

| Field | Meaning and constraints |
| --- | --- |
| `inventory_id` | Stable, unique record ID for a purchased unit. |
| `product_id`, `condition` | Existing Product ID and observed condition. |
| `purchase_date` | Date acquired. |
| `purchase_price`, `acquisition_expenses` | Original purchase price and total acquisition-related extras, both required. |
| `listing_date`, `asking_price`, `marketplace` | Required once Listed or Sold. Listing date must be on or after purchase and asking price must be positive. |
| `status` | `Purchased`, `Ready to List`, `Listed`, `Sold`, or `Returned`. Returned represents an acquisition returned before a completed resale. |
| `sale_date`, `sale_price`, `actual_expenses` | Required for Sold. Sale date is on or after listing. Actual expenses cover selling fees, fulfillment and other costs outside acquisition. |
| `planned_net_profit` | Optional profit estimate captured at the time of the decision. Used as the baseline for actual profit variance. |
| `notes` | Optional inventory context. |

## Generated workbook fields

`sync-workbook` recognizes the input columns above on Purchasing Decisions and Inventory Management. It also persists the marketplace fees, fulfillment amounts, minimum profit and minimum ROI from the editable cells in Assumptions and Settings. Calculated columns and layout are rebuilt from the database. The hidden Record Version column contains the fingerprint of the exported input row. Leave it intact on existing rows and blank on new rows. For a standalone CSV or XLSX import, the entered input fields replace the matching record by ID. Optional fields left blank are stored as missing.

Pricing Analysis displays one row per observed or requested product-condition pair per marketplace. Sold in Window includes only dated sales. Active in Window and Total Comps are pre-filter observation counts. Timed Sales are recent sales with both dates. Sold Without Date counts unresolved sale dates. Evidence Status gives the main gap for each row. Sold Prices Used counts the valid priced observations retained after outlier handling. Price quartiles and min/max reflect the Estimate Basis. Confidence runs from 0% to 100%. Days P25 and Days P75 describe the observed completed-sale distribution. [Methodology](methodology.md)

## SQLite tables and views

| Object | Grain and relationships |
| --- | --- |
| `products` | One row per exact matched product variant. Primary key `product_id`. A unique normalized `match_key` prevents alias IDs. |
| `research_targets` | One registered condition per catalogue product, including targets with no listing evidence. |
| `marketplaces` | One row per supported marketplace. Unique name and integer primary key. |
| `marketplace_fees` | One illustrative schedule per marketplace. Rates are fractions, and fixed charge, shipping and packaging are USD. |
| `comparable_listings` | Latest accepted observation per `listing_id`. Foreign keys reference the product and marketplace. |
| `sourcing_opportunities` | One potential purchase per `opportunity_id`. References the catalogue product. |
| `inventory` | One purchased unit per `inventory_id`. References a product and optionally a marketplace. |
| `sales_transactions` | One completed sale per inventory unit. The inventory ID is both primary key and foreign key. |
| `analysis_results` | Latest run's selected marketplace and rank per opportunity. References the opportunity and optionally a marketplace. Includes cutoff, score and explanation. |
| `workspace_metadata`, `workbook_exports` | Workspace mode, synced financial overrides and fixture seed state, plus recognized workbook fingerprints by path. |
| `listing_details`, `inventory_details` | Read views that join marketplace names, product attributes or transaction values from their owning tables. |
