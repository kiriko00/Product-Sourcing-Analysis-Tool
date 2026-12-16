# Product Sourcing Analysis

This project is a recreated and enhanced version of a product sourcing and market analysis tool I previously used in my reselling business. The original tool was developed and maintained outside of GitHub. This repository documents its functionality, analytical methodology, and technical implementation while keeping proprietary business data private.

**Decide what to buy, what to offer, and where to resell it.** An independent reseller can compare completed sales and active listings, estimate take-home profit after fees and shipping, and see how long a purchase may tie up cash. The Excel dashboard brings sourcing decisions and realized inventory performance into one workbook.

## Start the operational workspace

Run from the repository root with Python 3.9–3.12.

```sh
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python main.py
```

On Windows, create the environment with `py -m venv .venv` and activate it with `.\.venv\Scripts\Activate.ps1` in PowerShell. The default command opens or initializes `.local/workspace.sqlite` and generates `.local/Product_Sourcing_Analysis.xlsx`. A fresh workspace starts empty. Keep source files and research notes in `.local/research/` so Git ignores them.

## Request sourcing research in Codex

> Research a Patagonia Better Sweater in men's size M and Good condition on eBay and Depop. My offer is $28 plus $5 inbound shipping. Record verified sales and asking prices, recalculate my decisions, and refresh Excel.

Codex can work from accessible public listing pages, links, screenshots, pasted observations, CSV, or Excel exports. The importer supports eBay, Depop, Poshmark, Grailed, Vinted, and Facebook Marketplace. Codex prepares the evidence for import and identifies gaps. Accepted listings retain their source and observation date, and unavailable optional fields stay blank in SQLite and Excel. [Codex research workflow](docs/research_workflow.md)

Import normalized files, run the analysis, and update Excel together with one command:

```sh
python main.py refresh --targets .local/research/targets.csv \
  --comparables .local/research/observations.csv \
  --opportunities .local/research/offers.csv
```

Pass whichever files are available. Add `--inventory FILE` to import inventory and sale records. Each option can be repeated. CSV and standalone XLSX use row 1 headers. XLSX imports read the active sheet by default. [Input columns and accepted values](docs/data_dictionary.md)

## Work in Excel

| Worksheet | What it helps you do |
| --- | --- |
| Executive Dashboard | Review ranked purchases, marketplace evidence, tied-up cash, and realized profit. |
| Pricing Analysis | Filter exact product variants by condition and marketplace. See the missing sold prices and dates, price distribution, and timing coverage. |
| Purchasing Decisions | Edit cost inputs and see profit, ROI, rank, and recommendation recalculate for the selected marketplace. |
| Inventory Management | Record acquisition, listing, and sale details. Review aging, realized ROI, and variance from recorded plans. |
| Comparable Listings | Inspect recorded observations and where they came from, including partial evidence. |
| Assumptions and Settings | Edit selling and processing fees, shipping, packaging, minimum profit, and minimum ROI. |
| Instructions and Methodology | Follow the working process and interpret results. |

The workbook uses standard Excel tables, filters, formulas, charts, and conditional formatting. Change amber inputs, then save and close Excel before running:

```sh
python main.py refresh --sync .local/Product_Sourcing_Analysis.xlsx
```

Excel formulas update profit, ROI, scores, and ranks for the selected marketplace as you edit costs or financial assumptions. Sync saves those inputs and any sourcing or inventory edits to SQLite. Refresh then reevaluates marketplace selection. Keep stable IDs and hidden versions intact. To add rows, enter a unique ID and leave Record Version blank. Deleting an Excel row leaves its SQLite record intact. Refresh leaves the saved file in place if it detects a conflicting edit or an unexpected change to the destination. [Round-trip workflow](docs/research_workflow.md)

## Other commands

Global options go before the subcommand. Use `--db PATH` for a separate workspace, `--config PATH` for configuration defaults, and `--as-of YYYY-MM-DD` for a report cutoff. The operational report uses today's date by default.

| Command after `python main.py` | Action |
| --- | --- |
| `refresh [--targets FILE] [--comparables FILE] [--opportunities FILE] [--inventory FILE]` | Import, rerank, and export. Use `--sync PATH` for saved workbook edits or `--output PATH` for a separate workbook. |
| `init-db` | Initialize SQLite and load marketplace fee configuration. |
| `import-targets PATH` | Register variants and conditions before evidence is available. |
| `import-comps PATH`, `import-opportunities PATH`, `import-inventory PATH` | Import records separately. Use `--sheet NAME` and `--header-row N` for standalone Excel exports. |
| `analyze`, `rank` | Review evidence coverage or calculate rankings in SQLite. |
| `workbook`, `sync-workbook PATH` | Export or persist workbook inputs as separate steps. |

## How the model works

Python validates local CSV and Excel imports and coordinates refreshes. SQLite stores normalized records and the latest ranking snapshot. The analysis groups marketplace observations with pandas and uses NumPy for weighted medians and timing quartiles. XlsxWriter generates the Excel workbook with cached formula results. openpyxl reads Excel imports and is used by the tests to verify workbook structure and saved values.

```mermaid
flowchart LR
    A["Public listings or supplied evidence"] --> I["Local CSV or XLSX inputs"]
    I --> B["Python validation"]
    B --> C[("SQLite workspace")]
    C --> D["Condition-matched pricing and sold-time proxy"]
    D --> E["Marketplace economics and ranking"]
    E --> C
    E --> F["Excel decision workbook"]
    C --> F
    F -->|"Sync sourcing, inventory and financial edits"| B
```

Pricing matches exact brand, model, category, and variant, then groups observations by condition and marketplace. By default, it uses a 120-day window and a 45-day weighting half-life for completed sales. It applies an interquartile-range outlier filter when at least five priced observations are available in the relevant sold or asking-price series. If eligible sold prices are unavailable, 85% of the median eligible active ask gives a provisional estimate. The resale-time estimate is the median days from listing to sale, using completed sales with both dates. This can understate the wait for slow or unsold items.

Expected profit subtracts acquisition costs, selling and processing fees, outbound shipping, and packaging from estimated resale proceeds. ROI divides expected profit by acquisition cost. Profit per day divides expected profit by estimated days to sell. The maximum purchase price uses both the minimum profit and ROI thresholds.

| Component | Weight | Full-score benchmark |
| --- | ---: | --- |
| Expected ROI | 25% | 75% ROI |
| Resale speed | 25% | Linear decline from full points at 0 days to zero at 60 days |
| Expected net profit | 20% | $65 |
| Profit per day | 15% | $4 per day |
| Market demand | 10% | 6 observed sales in the recent window |
| Data confidence | 5% | 100% evidence score |

The model combines six weighted components into a score from 0 to 100. Marketplace selection compares the recommendation tier first, then score, confidence, and expected net profit. The default Buy gates require expected profit of at least $15, ROI of at least 25%, confidence of at least 50%, an eligible completed sale with a recorded price, and an available resale-time estimate. Eligible scores of 72 and 53 are the thresholds for Strong Buy and Buy. A score of 33 or higher can qualify for Monitor. Synced financial inputs override their defaults in the local SQLite workspace. [Configuration](config/settings.json) · [Formulas and limitations](docs/methodology.md)

## Database design

Foreign keys connect listings, offers, and inventory to a unique product variant. Each marketplace has one fee schedule, and each sold inventory unit can have one sales transaction. Research targets track product and condition combinations even before evidence is available. The latest analysis stores one rank per opportunity and a selected marketplace when a price estimate is available. `workspace_metadata` stores financial overrides and `workbook_exports` stores file fingerprints for safe refreshes. [SQLite schema](database/schema.sql)

```mermaid
erDiagram
    PRODUCTS ||--o{ COMPARABLE_LISTINGS : identifies
    PRODUCTS ||--o{ RESEARCH_TARGETS : tracks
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
    RESEARCH_TARGETS {
        text product_id PK, FK
        text condition PK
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
sqlite3 -header -column .local/workspace.sqlite < database/analytical_queries.sql
```

## Verification

```sh
python -m pytest -q
```

Tests cover validation, SQLite constraints, product matching, pricing, fees, profit and ROI, resale timing, ranking, inventory aging, and Excel structure and cached formulas. The end-to-end tests cover operational import and refresh, evidence gaps, editable assumptions, and protection of unsynced and stale workbooks. [GitHub Actions workflow](.github/workflows/tests.yml)

## Scope

The model uses USD and illustrative fee schedules. Observed sales volume depends on the completeness of the import. Resale estimates have no out-of-sample performance evidence. The timing range describes completed sales and can miss slower, censored inventory. The active-listing price is an asking observation. Shipping is modeled separately. Taxes, currency conversion and post-sale refunds are outside the current model.

An authorized API or licensed export can map provider records to the existing comparable-listing schema, keeping native IDs, observation dates, and provenance. Useful next steps include an import history for full as-of replay, survival estimates with defensible censoring, and time-split validation on authorized real sales. [Methodology and integration notes](docs/methodology.md)

An optional synthetic test fixture runs only with `python main.py demo`. Its SQLite database and workbook stay under separate paths in `.local/`. The operational workspace rejects synthetic imports.

MIT licensed. [License](LICENSE)
