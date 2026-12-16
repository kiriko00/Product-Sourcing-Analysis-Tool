# Product Sourcing Analysis

**Decide what to buy, what to offer, and where to resell it.** An independent reseller can compare completed sales and active listings, estimate take-home profit after fees and shipping, and see how long a purchase may tie up cash. The Excel dashboard brings sourcing decisions and realized inventory performance into one workbook.

**[Download the demonstration Excel workbook](outputs/Product_Sourcing_Analysis.xlsx?raw=true)**

The sample includes **7,258 synthetic comparable listings**, **125 product variants**, **125 potential purchases**, and **41 inventory records** across eBay, Depop, Poshmark, Grailed, Vinted, and Facebook Marketplace. At the January 15, 2026 cutoff, the model flags **30** opportunities as Buy or Strong Buy. Across all priced opportunities, including expected losses, potential net profit totals **$1,416.23**. Open stock holds **$1,982.56** in acquisition capital, and completed inventory sales have earned **$65.60**. All observations and outcomes in this example are generated.

![Rendered Excel executive dashboard with recommendation counts, market activity, and inventory performance](docs/screenshots/executive-dashboard.png)

Workbook previews were rendered in LibreOffice Calc.

## Run the demo

Run these commands from the repository root with Python 3.9–3.12 installed.

```sh
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python main.py demo
```

On Windows, create the environment with `py -m venv .venv` and activate it with `.venv\Scripts\Activate.ps1` in PowerShell. The same install and demo commands then apply. The demo initializes `.local/demo.sqlite`, runs the analysis and generates or verifies the sample workbook. After you edit demo records, the default demo export moves to `.local/demo/` to keep the published example clean. No credentials, paid services, or network calls are needed after dependency installation.

## What you can do in Excel

| Worksheet | What it helps you decide |
| --- | --- |
| Executive Dashboard | Review the highest-ranked purchases, compare marketplace activity, and track tied-up cash and realized profit. |
| Pricing Analysis | Filter exact product variants and conditions by marketplace. Compare sold and asking prices separately, inspect the price distribution, and see the sample size and timing range. |
| Purchasing Decisions | Type a new purchase price or acquisition expense. See the expected profit, ROI, score, ranking and recommendation update for the currently modeled marketplace. |
| Inventory Management | Track acquisition, listing and sale details. See aging actions, realized ROI and variance from the recorded profit plan. |
| Comparable Listings | Inspect the source observations and their provenance. |
| Assumptions and Settings | Inspect the fee schedule, shipping assumptions, scoring benchmarks, and allowed Product IDs. |
| Instructions and Methodology | Follow the workflow and interpret the estimates. |

![Rendered purchasing worksheet showing scores, editable costs, and recommendation colors](docs/screenshots/purchasing-decisions.png)

Amber cells contain editable inputs. Keep existing record IDs stable. New rows need unique IDs and an existing Product ID. Change product identity or condition and refresh the workbook to reselect evidence. The workbook uses standard Excel tables, filters, validation, conditional formats and charts, with financial formulas and saved results. Macros are unnecessary.

## Save edits and refresh

Use a private working copy to try the round trip with synthetic data:

```sh
python main.py demo --output .local/practice.xlsx
# Edit Purchasing Decisions or Inventory Management and save the workbook in Excel.
python main.py --demo-workspace sync-workbook .local/practice.xlsx
python main.py --demo-workspace workbook --output .local/practice.xlsx
```

Sync imports both input tables in one transaction. It checks stable IDs and the hidden record version before updating an existing row. A stale edit or invalid row rejects the entire sync. Add new records beneath the table with a blank Record Version. Deleting a row in Excel leaves the database record intact. Sync persists the input fields. Refresh rebuilds the workbook's presentation and recomputes the marketplace choice. Keep a backup if you add custom formulas, sheets or formatting.

For your own data, initialize the personal workspace and place inputs and output inside `.local/`. Use the column definitions from the data dictionary and stable IDs from your own exports. Omit `--demo-workspace` for a personal sync. [Data dictionary](docs/data_dictionary.md)

```sh
python main.py init-db
python main.py import-comps .local/my-comparables.csv
python main.py import-opportunities .local/my-opportunities.xlsx --sheet Opportunities
python main.py import-inventory .local/my-inventory.xlsx --sheet Inventory
python main.py workbook
# After editing and saving the generated .local/Product_Sourcing_Analysis.xlsx
python main.py sync-workbook .local/Product_Sourcing_Analysis.xlsx
python main.py workbook
```

Refresh checks the destination file's fingerprint before replacing it. If it sees an unexpected change, sync the saved workbook or export to another filename. Use `--replace-workbook` only when you intend to discard changes in an existing destination.

## Command reference

Pass global options before the subcommand, for example `python main.py --demo-workspace --as-of 2026-01-15 rank`. CSV and standalone XLSX imports accept field headers on row 1 by default. For Excel, `--sheet NAME` selects a tab and `--header-row N` locates the header. Use `sync-workbook` for the generated workbook.

| Command after `python main.py` | Action |
| --- | --- |
| `demo [--output PATH]` | Seed the dedicated synthetic database once, analyze, rank and export. |
| `generate-demo-data [--directory DIR]` | Write the three deterministic synthetic CSVs. Existing differing files are protected. |
| `init-db` | Initialize SQLite and load configured fees. |
| `import-comps PATH` | Validate and import comparable listings. A later compatible snapshot can update an existing listing by ID. |
| `import-opportunities PATH` | Insert or update sourcing records by opportunity ID. |
| `import-inventory PATH` | Insert or update inventory and completed sales by inventory ID. |
| `analyze` | Print counts of product-condition pairs, market comparisons and price estimates. |
| `rank` | Store the ranked results in SQLite and print the top ten. |
| `sync-workbook PATH` | Import both editable worksheet inputs with stale-edit detection. |
| `workbook [--output PATH]` | Refresh models and rankings from SQLite and generate the Excel workbook. |
| `reset-demo --yes` | Clear synthetic workspace records. Existing workbook files stay on disk. |

Global options include `--db PATH`, `--config PATH`, `--as-of YYYY-MM-DD` and `--demo-workspace`. Personal report dates default to today. The demo uses the fixed January 15, 2026 cutoff.

## How the model works

Python handles ingestion and orchestration. SQLite stores normalized records and the latest ranking snapshot. Pandas groups the marketplace observations and NumPy calculates quantiles and weighted prices. XlsxWriter generates the Excel workbook. OpenPyXL reads uploaded sheets and verifies output structure and saved values. Pytest and GitHub Actions cover core calculations and the round trip.

```mermaid
flowchart LR
    A["Authorized exports or a synthetic generator"] --> B["CSV / XLSX validation"]
    B --> C[("SQLite workspace")]
    C --> D["Condition-matched pricing and sold-time proxy"]
    D --> E["Marketplace economics and ranking"]
    E --> C
    E --> F["Excel decision workbook"]
    C --> F
    F -->|"Sync sourcing and inventory edits"| B
```

Pricing uses exact brand, model, category and variant identity, with the same condition and marketplace. Recent sold prices feed a recency-weighted median. When sold prices are unavailable, a discounted asking price gives a provisional estimate. Timing is a **sold-only median proxy**. Active records are right-censored, and a sold-only sample can understate the wait for slow or unsold items.

| Component | Weight | Full-score benchmark |
| --- | ---: | --- |
| Expected ROI | 25% | 75% ROI |
| Resale speed | 25% | Linear decline from full points at 0 days to zero at 60 days |
| Expected net profit | 20% | $65 |
| Profit per day | 15% | $4 per day |
| Market demand | 10% | 6 observed sales in the recent window |
| Data confidence | 5% | 100% evidence score |

The default Buy gates require positive profit, profit of at least $15, ROI of at least 25%, confidence of at least 50%, and an available resale time. Scores at or above 72 qualify for Strong Buy after the gates. A score of at least 53 qualifies for Buy, and 33 or higher can qualify for Monitor. Thresholds, fees, minimums and weights live in [config/settings.json](config/settings.json). [Formulas, sample rules and limitations](docs/methodology.md)

## Database design

Foreign keys connect listings, offers and inventory to a unique product variant. Each marketplace has one fee schedule. A sold inventory unit can have one sales transaction. The analysis table stores one selected marketplace and rank per opportunity. Workspace metadata and workbook fingerprints support the local workflow.

```mermaid
erDiagram
    PRODUCTS ||--o{ COMPARABLE_LISTINGS : identifies
    MARKETPLACES ||--o{ COMPARABLE_LISTINGS : hosts
    MARKETPLACES ||--|| MARKETPLACE_FEES : configures
    PRODUCTS ||--o{ SOURCING_OPPORTUNITIES : identifies
    PRODUCTS ||--o{ INVENTORY : identifies
    MARKETPLACES o|--o{ INVENTORY : lists
    INVENTORY ||--o| SALES_TRANSACTIONS : closes
    SOURCING_OPPORTUNITIES ||--o| ANALYSIS_RESULTS : ranks
    MARKETPLACES o|--o{ ANALYSIS_RESULTS : selected_for
    PRODUCTS {
        text product_id PK
        text match_key UK
        text brand
        text model
        text category
        text size
    }
    COMPARABLE_LISTINGS {
        text listing_id PK
        text product_id FK
        integer marketplace_id FK
        real asking_price
        real sold_price
        text observation_date
    }
    MARKETPLACES {
        integer marketplace_id PK
        text name UK
    }
    MARKETPLACE_FEES {
        integer marketplace_id PK, FK
        real selling_rate
        real processing_rate
    }
    SOURCING_OPPORTUNITIES {
        text opportunity_id PK
        text product_id FK
        real purchase_price
    }
    INVENTORY {
        text inventory_id PK
        text product_id FK
        integer marketplace_id FK
        text status
    }
    SALES_TRANSACTIONS {
        text inventory_id PK, FK
        text sale_date
        real sale_price
    }
    ANALYSIS_RESULTS {
        text opportunity_id PK, FK
        integer marketplace_id FK
        integer rank UK
        real score
    }
```

The [analytical queries](database/analytical_queries.sql) show joins, grouped aggregations, common table expressions, window functions, a subquery, market comparisons, inventory age bands and product-level realized ROI. With the SQLite command-line client installed:

```sh
sqlite3 -header -column .local/demo.sqlite < database/analytical_queries.sql
```

## Verification

```sh
python -m pytest -q
```

Tests cover validation, SQLite constraints, product matching, pricing, fees, profit and ROI, resale timing, ranking, inventory aging, and Excel structure and cached formulas. The end-to-end test generates a demo workbook, edits both input tables, verifies that an unsynced file is protected, and verifies that changes survive sync and refresh. [GitHub Actions workflow](.github/workflows/tests.yml)

## Scope and next steps

The model uses USD and illustrative fee schedules. Observed sales volume depends on the completeness of the import. Resale estimates have no out-of-sample performance evidence. The timing range describes completed sales and can miss slower, censored inventory. The active-listing price is an asking observation. Shipping is modeled separately. Taxes, currency conversion and post-sale refunds are outside the current model.

An authorized API or licensed export can map provider records to the existing comparable-listing schema, keeping native IDs, observation dates, and provenance. Useful next steps include an import history for full as-of replay, survival estimates with defensible censoring, and time-split validation on authorized real sales. [Methodology and integration notes](docs/methodology.md)

MIT licensed. [License](LICENSE)
