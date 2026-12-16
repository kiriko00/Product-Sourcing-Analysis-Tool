"""Macro-free decision workbook with cached, Excel-native financial formulas."""

from dataclasses import dataclass
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from io import BytesIO
from pathlib import Path
from math import ceil
from zipfile import ZipFile

import xlsxwriter
from xlsxwriter.utility import xl_col_to_name

from .assumptions import FEE_FIRST, FEE_LAST, MINIMUM_ROWS, VERSION_CELL, financial_version
from .database import CONDITIONS, FEE_FIELDS, MARKETS, RANK_METRICS, STATUSES
from .ingestion import COMPARABLE, INVENTORY, OPPORTUNITY, version
from .inventory import inventory_summary

SHEETS = ("Executive Dashboard", "Pricing Analysis", "Purchasing Decisions", "Inventory Management",
          "Comparable Listings", "Assumptions and Settings", "Instructions and Methodology")
HEADER = 5  # Zero-based. Input headers are on Excel row 6.
FIRST = HEADER + 1
NAVY, TEAL, TEXT, MUTED, RULE = "#173043", "#087F78", "#182F40", "#536979", "#D5E1E7"
CURRENCY = '"$"#,##0.00;("$"#,##0.00);"$"0.00'
NUMBER = '#,##0.0;(#,##0.0);0.0'
PERCENT = '0.0%;(0.0%);0.0%'
INTEGER = '#,##0'
DATE = 'mmm d, yyyy'
STAT_COLORS = {
    "Strong Buy": ("#D6EEE5", "#075943"), "Buy": ("#E6F3EA", "#275B3E"),
    "Monitor": ("#FFF1CD", "#705016"), "Avoid": ("#F9E4E2", "#8A342D"),
}


@dataclass(frozen=True)
class Field:
    key: str
    label: str
    width: int
    kind: str = "text"


def fields(specs):
    return tuple(Field(*spec) for spec in specs)


PRICES = fields((
    ("title", "Product", 32), ("size", "Size or variant", 15), ("condition", "Condition", 13),
    ("marketplace", "Marketplace", 23), ("sold_median", "Median sold", 14, "usd"),
    ("ask_median", "Median ask", 14, "usd"), ("estimate", "Estimated resale", 17, "usd"),
    ("listing_price", "List price guide", 17, "usd"), ("days", "Median days", 13, "days"),
    ("confidence", "Confidence", 13, "pct"), ("sold_count", "Sold in window", 16, "int"),
    ("gap", "Evidence status", 35), ("timed_sales", "Timed sales", 13, "int"),
    ("undated_sales", "Sold without date", 18, "int"),
    ("active_count", "Active in window", 17, "int"), ("comparable_count", "Total comps", 13, "int"),
    ("priced_sales", "Sold prices used", 16, "int"), ("basis", "Estimate basis", 20),
    ("days_low", "Days P25", 12, "days"), ("days_high", "Days P75", 12, "days"),
    ("price_min", "Minimum price", 15, "usd"), ("price_q1", "Price P25", 13, "usd"),
    ("price_q3", "Price P75", 13, "usd"), ("price_max", "Maximum price", 15, "usd"),
    ("ask_average", "Average ask", 14, "usd"), ("sold_average", "Average sold", 14, "usd"),
    ("premium", "vs sold-market median", 23, "usd"), ("brand", "Brand", 19),
    ("model", "Model", 28), ("category", "Category", 15), ("product_id", "Product ID", 13),
))

PURCHASE = fields((
    ("rank", "Rank", 8, "int"), ("title", "Product and variant", 43), ("decision", "Recommendation", 17),
    ("points", "Score", 10, "days"), ("purchase_price", "Purchase Price", 16, "usd"),
    ("acquisition_expenses", "Acquisition Expenses", 21, "usd"), ("resale", "Est. resale", 13, "usd"),
    ("net_profit", "Est. net profit", 15, "usd"), ("roi", "Est. ROI", 12, "pct"),
    ("days", "Median days", 13, "days"), ("maximum_purchase", "Max purchase", 15, "usd"),
    ("marketplace", "Best marketplace", 23), ("confidence", "Confidence", 13, "pct"),
    ("gate", "Recommendation explanation", 58, "wrap"),
    ("velocity", "Profit per day", 15, "usd"), ("margin", "Est. margin", 13, "pct"),
    ("spread", "Gross spread", 14, "usd"), ("selling_fee", "Marketplace fee", 17, "usd"),
    ("processing_fee", "Processing fee", 16, "usd"), ("shipping", "Seller shipping", 16, "usd"),
    ("packaging", "Packaging", 13, "usd"), ("acquisition", "Total acquisition", 18, "usd"),
    ("total_cost", "Total expected cost", 19, "usd"), ("sold_count", "Sold in window", 16, "int"),
    ("opportunity_id", "Opportunity ID", 16), ("product_id", "Product ID", 13),
    ("condition", "Condition", 13), ("source", "Source", 28), ("notes", "Notes", 32, "wrap"),
    *((metric + "_points", metric.title() + " points", 15, "days") for metric in RANK_METRICS),
    ("matched_market", "Model market", 20), ("matched_product", "Model product", 15),
    ("matched_condition", "Model condition", 15), ("modeled_resale", "Model resale", 15, "usd"),
    ("modeled_days", "Model days", 14, "days"), ("modeled_confidence", "Model confidence", 17, "pct"),
    ("modeled_sales", "Model sales", 14, "int"), ("evidence_current", "Match current", 15),
    ("priced_sales", "Model priced sales", 19, "int"),
    ("record_version", "Record Version", 18),
))

STOCK = fields((
    ("inventory_id", "Inventory ID", 15), ("title", "Product and variant", 43), ("status", "Status", 16),
    ("purchase_date", "Purchase Date", 16, "date"), ("purchase_price", "Purchase Price", 15, "usd"),
    ("acquisition_expenses", "Acquisition Expenses", 21, "usd"), ("acquisition", "Acquisition cost", 17, "usd"),
    ("listing_date", "Listing Date", 15, "date"), ("asking_price", "Asking Price", 13, "usd"),
    ("resale_value", "Est. resale", 14, "usd"), ("days_inventory", "Days in stock", 14, "int"),
    ("reprice", "Aging action", 15), ("marketplace", "Marketplace", 23),
    ("sale_date", "Sale Date", 15, "date"), ("sale_price", "Sale Price", 13, "usd"),
    ("actual_expenses", "Actual Expenses", 17, "usd"), ("realized_profit", "Realized profit", 16, "usd"),
    ("actual_roi", "Actual ROI", 13, "pct"), ("actual_days", "Actual days to sell", 19, "int"),
    ("planned_net_profit", "Planned Net Profit", 19, "usd"), ("variance", "Profit vs plan", 15, "usd"),
    ("estimated_market", "Valuation market", 23), ("product_id", "Product ID", 14),
    ("condition", "Condition", 13), ("notes", "Notes", 32, "wrap"),
    ("is_open", "Open flag", 12, "int"), ("model_value", "Model value", 14, "usd"),
    ("model_market", "Model market", 21), ("model_product", "Model product", 17),
    ("model_condition", "Model condition", 17), ("model_listing_market", "Model listing market", 21),
    ("record_version", "Record Version", 18),
))

LISTINGS = fields((
    ("listing_id", "Listing ID", 15), ("product_id", "Product ID", 13), ("title", "Title", 34),
    ("brand", "Brand", 19), ("model", "Model", 27), ("category", "Category", 16),
    ("size", "Size", 14), ("condition", "Condition", 14), ("marketplace", "Marketplace", 23),
    ("asking_price", "Asking Price", 14, "usd"), ("sold_price", "Sold Price", 14, "usd"),
    ("shipping_cost", "Shipping Cost", 15, "usd"), ("currency", "Currency", 12),
    ("listing_date", "Listing Date", 16, "date"), ("sale_date", "Sale Date", 16, "date"),
    ("status", "Status", 12), ("observation_date", "Observation Date", 18, "date"),
    ("source_url", "Source URL", 40), ("source_type", "Source Type", 22),
    ("evidence_ref", "Evidence Ref", 36),
))

FEES = fields((
    ("marketplace", "Marketplace", 24), ("selling_rate", "Selling rate", 15, "pct"),
    ("processing_rate", "Processing rate", 16, "pct"), ("fixed_fee", "Fixed processing", 18, "usd"),
    ("shipping", "Seller shipping", 16, "usd"), ("packaging", "Packaging", 15, "usd"),
    ("fee_status", "Input status", 16),
))

GUIDE = (
    ("01  Review the dashboard", "Start with the ranked purchases and compare expected profit with cash already tied up in stock. Potential profit sums all priced opportunities, including expected losses. Realized profit comes from completed inventory sales."),
    ("02  Check the evidence", "Filter Pricing Analysis by product, variant, condition and marketplace. Evidence status identifies missing recent sales, prices or timing. Comparable Listings retains partial observations and their sources. Discounted asks are provisional."),
    ("03  Edit an opportunity", "Amber cells contain inputs. Change purchase price or acquisition expenses to see margins, rank and recommendation recalculate for the currently modeled marketplace. Edit product or condition and refresh to find new evidence and compare marketplaces."),
    ("04  Maintain your inventory", "Use a unique Inventory ID and an existing Product ID. Record purchase price and acquisition expenses separately. List and sale dates are Excel dates. Enter zero when an expense is known to be zero. A Sold row requires a sale date, sale price and actual selling expenses."),
    ("05  Save financial inputs and refresh", "Adjust amber marketplace fees, fulfillment costs, minimum profit and minimum ROI. Edit the existing worksheet cells. Save and close Excel, then run python main.py refresh --sync PATH. This persists the editable inputs and recalculates marketplace choice."),
    ("06  Add rows and import research", "Add records beneath the existing tables with stable IDs and a blank Record Version. Use refresh --targets and --comparables to register exact products and import researched CSV or Excel data. The research runbook describes accepted evidence."),
    ("07  Interpret resale time", "Median days uses completed sales with both dates. Active listings with a known start date give a minimum elapsed time and remain right-censored. A sold-only median can understate wait time. The displayed range is the middle 50% of observed durations."),
    ("08  Read purchase recommendations", "Six weighted inputs contribute up to 100 points. A Buy or Strong Buy needs a confirmed sold price, resale time, positive expected profit, and the minimum profit, ROI and confidence. Missing score inputs earn zero points."),
    ("09  Interpret inventory values", "Open inventory excludes Sold and Returned. Valuation uses matched sold-price estimates and may cover only part of the stock. Turnover is period acquisition cost of sold units divided by average opening and closing inventory at cost. Returned rows are excluded from that proxy."),
    ("10  Know the scope", "All prices are USD item prices. Confirm fees and fulfillment for your account and category. Forecasts depend on the available observations. No independent historical evaluation has been performed."),
)


class Workbook:
    def __init__(self, path, as_of, mode):
        self.book = xlsxwriter.Workbook(str(path), {"strings_to_formulas": False, "strings_to_urls": False})
        self.book.set_properties({"title": "Product Sourcing Analysis", "author": "Product Sourcing Analysis",
                                  "created": datetime.combine(date.fromisoformat(as_of), datetime.min.time())})
        self.book.set_calc_mode("auto_except_tables")
        self.as_of = as_of
        self.mode = mode
        self.tabs = {name: self.book.add_worksheet(name) for name in SHEETS}
        self.formats = {}
        self.cfg = {}

    def format(self, kind="text", edit=False):
        key = kind, edit
        if key not in self.formats:
            props = {"font_name": "Calibri", "font_size": 10, "font_color": TEXT, "valign": "vcenter"}
            if kind in ("usd", "pct", "int", "days", "date"):
                props.update({"num_format": {"usd": CURRENCY, "pct": PERCENT, "int": INTEGER,
                                             "days": NUMBER, "date": DATE}[kind], "align": "right"})
            if kind in ("note", "wrap"):
                props["text_wrap"] = True
            if kind in ("text", "wrap"):
                props["indent"] = 1
            if kind == "note":
                props["font_color"] = MUTED
            if kind == "title":
                props.update(font_size=14, bold=True, bottom=1, bottom_color=RULE)
            if kind == "band":
                props.update(bold=True, bg_color=NAVY, font_color="white")
            if kind == "label":
                props.update(bold=True, bg_color="#E8F0F4", font_color=NAVY, indent=1)
            if kind.startswith("card_"):
                props.update(bold=True, bg_color="#F2F7F9", font_color=NAVY, indent=1,
                             num_format={"usd": CURRENCY, "pct": PERCENT, "int": INTEGER,
                                         "days": NUMBER}[kind[5:]])
            if edit:
                props.update(bg_color="#FFF2D7", font_color="#184987")
            self.formats[key] = self.book.add_format(props)
        return self.formats[key]

    def setup(self, name, title, note, end_col, freeze=None):
        ws = self.tabs[name]
        ws.hide_gridlines(2)
        ws.set_default_row(15)
        ws.set_row(1, 24)
        ws.set_row(4, 27)
        ws.set_column(0, 0, 2)
        ws.write(1, 1, title, self.format("title"))
        for col in range(2, end_col + 1):
            ws.write_blank(1, col, None, self.format("title"))
        ws.merge_range(2, 1, 2, min(end_col, 4), name, self.format("note"))
        note_end = min(end_col, 9)
        ws.merge_range(4, 1, 4, note_end, note, self.format("note"))
        ws.set_landscape()
        ws.set_margins(0.25, 0.25, 0.25, 0.25)
        ws.fit_to_pages(1, 0)
        if freeze:
            ws.freeze_panes(FIRST, freeze)
            ws.repeat_rows(0, HEADER)
        return ws

    def write(self, ws, r, c, value, kind="text", edit=False):
        fmt = self.format(kind, edit)
        if value is None:
            ws.write_blank(r, c, None, fmt)
        elif kind == "date":
            ws.write_datetime(r, c, date.fromisoformat(value), fmt)
        else:
            ws.write(r, c, value, fmt)

    def formula(self, ws, r, c, expression, result, kind="text", fmt=None):
        ws.write_formula(r, c, expression, fmt or self.format(kind), "" if result is None else result)

    def table(self, ws, name, columns, rows, editable=(), formulas=None, hidden=(), header=HEADER):
        end = header + max(1, len(rows))
        ws.set_row(header, 22)
        for c, field in enumerate(columns, 1):
            ws.set_column(c, c, field.width, None, {"hidden": field.key in hidden})
        ws.add_table(header, 1, end, len(columns), {
            "name": name, "style": "Table Style Medium 2",
            "columns": [{"header": col.label} for col in columns],
        })
        for idx, row in enumerate(rows or [{}], header + 1):
            def cell(key):
                return f"{xl_col_to_name(positions(columns)[key])}{idx + 1}"

            expressions = formulas(cell) if formulas and row else {}
            lines = max((ceil(len(row.get(f.key) or "") / (f.width - 5))
                         for f in columns if f.kind == "wrap"), default=1)
            if lines > 1:
                ws.set_row(idx, min(400, 15 * lines))
            for c, field in enumerate(columns, 1):
                value = row.get(field.key)
                if field.key in expressions:
                    if field.key in ("roi", "margin", "actual_roi") and value is None:
                        value = "n.a."
                    self.formula(ws, idx, c, expressions[field.key], value, field.kind)
                else:
                    self.write(ws, idx, c, value, field.kind, field.key in editable)
        return end

    def validate(self, ws, columns, keys, specification, end):
        for key in keys:
            col = positions(columns)[key]
            ws.data_validation(FIRST, col, min(end + 250, 1048575), col, specification)

    def assumptions(self, settings, products):
        ws = self.setup(SHEETS[5], "Model assumptions",
                        "Amber cells are editable. Confirm starting fees against your account. Save and sync to persist changes.", 10, 2)
        self.table(ws, "FeeSchedule", FEES,
                   [dict(marketplace=name, fee_status="Ready", **settings["marketplaces"][name]) for name in MARKETS],
                   editable=FEE_FIELDS)
        for row in range(FEE_FIRST, FEE_LAST + 1):
            self.formula(ws, row - 1, 7,
                         f'=IF(AND(COUNT(C{row}:G{row})=5,MIN(C{row}:G{row})>=0,MAX(C{row}:G{row})<=1000000000,'
                         f'SUM(C{row}:D{row})<1),"Ready","Check inputs")', "Ready")
        ws.data_validation(f"C{FEE_FIRST}:D{FEE_LAST}", positive_validation(0, 0.999999999))
        ws.data_validation(f"E{FEE_FIRST}:G{FEE_LAST}", positive_validation(0))
        pricing, ranking, inventory = (settings[key] for key in ("pricing", "ranking", "inventory"))
        drivers = [
            ("as_of", "Report date", self.as_of, "date", "Cutoff for evidence and inventory age"),
            ("minimum_profit", "Minimum profit", ranking["minimum_profit"], "usd", "Buy threshold per item"),
            ("minimum_roi", "Minimum ROI", ranking["minimum_roi"], "pct", "Buy threshold on total acquisition"),
            ("minimum_confidence", "Minimum confidence", ranking["minimum_confidence"], "pct", "Evidence floor for a Buy"),
            *((name, name.replace("_", " ").title(), value, "days", "Recommendation score boundary")
              for name, value in ranking["thresholds"].items()),
            *((f"weight_{key}", f"Weight / {key.upper() if key == 'roi' else key}", value, "pct", "Share of maximum score")
              for key, value in ranking["weights"].items()),
            *((f"target_{key}", f"Benchmark / {key.upper() if key == 'roi' else key}", value,
               {"roi": "pct", "profit": "usd", "velocity": "usd", "speed": "days", "demand": "int"}[key],
               "Zero speed points at this many days" if key == "speed" else "Full metric points at this level")
              for key, value in ranking["targets"].items()),
            *((key, key.replace("_", " ").title(), value,
               "pct" if key in ("asking_discount", "listing_markup") else "int", detail)
              for (key, value), detail in zip(
                  ((key, pricing[key]) for key in ("lookback_days", "half_life_days", "minimum_timing_sales",
                                                   "minimum_range_sales", "asking_discount", "listing_markup")),
                  ("Recent evidence window", "Sold-price recency decay in days", "Completed sales for a median",
                   "Completed sales for timing quartiles", "Multiplier for ask-based proxy", "Multiplier for list price guide"))),
            ("aging_days", "Inventory alert age", inventory["aging_days"], "int", "Calendar days since acquisition"),
            ("turnover_days", "Turnover period", inventory["turnover_days"], "int", "Trailing days to measure turnover"),
        ]
        ws.merge_range("B15:E15", "Analysis settings", self.format("band"))
        for r, (key, label, value, kind, detail) in enumerate(drivers, 15):
            ws.write(r, 1, label, self.format("text"))
            self.write(ws, r, 2, value, kind, key in MINIMUM_ROWS)
            ws.merge_range(r, 3, r, 4, detail, self.format("wrap"))
            self.cfg[key] = f"'{ws.name}'!$C${r + 1}"
        profit_row, roi_row = (MINIMUM_ROWS[key][0] for key in ("minimum_profit", "minimum_roi"))
        ws.data_validation(f"C{profit_row}", positive_validation(0))
        ws.data_validation(f"C{roi_row}", positive_validation(0, 1e6))
        self.formula(ws, profit_row - 1, 5,
                     f'=IF(AND(COUNT(C{profit_row}:C{roi_row})=2,MIN(C{profit_row}:C{roi_row})>=0,'
                     f'C{profit_row}<=1000000000,C{roi_row}<=1000000),"Ready","Check inputs")', "Ready")
        self.cfg["threshold_status"] = f"'{ws.name}'!$F${profit_row}"
        ws.write_string(VERSION_CELL, financial_version(settings))
        ws.set_column("M:M", 12, None, {"hidden": True})
        ws.set_column("B:B", 25)
        ws.set_column("D:E", 25)
        ws.merge_range("B46:E46", "Financial definitions", self.format("band"))
        metrics = (
            ("Gross spread", "Estimated item price less purchase price."),
            ("Net profit", "Resale proceeds less acquisition, fees and fulfillment."),
            ("ROI", "Net profit divided by purchase price and acquisition expenses."),
            ("Profit margin", "Net profit divided by estimated resale proceeds."),
            ("Profit velocity", "Net profit divided by estimated days to sell."),
            ("Max purchase", "Highest offer that meets both profit and ROI floors."),
            ("Realized profit", "Actual sale less acquisition and actual selling costs."),
        )
        for r, (label, detail) in enumerate(metrics, 46):
            ws.write(r, 1, label, self.format())
            ws.merge_range(r, 2, r, 4, detail, self.format("note"))
            ws.set_row(r, 26)
        catalog = ("Product ID", "Product", "Variant")
        ws.set_column("I:I", 13)
        ws.set_column("J:J", 40)
        ws.set_column("K:K", 16)
        ws.add_table(14, 8, 14 + max(1, len(products)), 10, {
            "name": "ProductCatalogue", "style": "Table Style Medium 2",
            "columns": [{"header": item} for item in catalog],
        })
        for r, product in enumerate(products, 15):
            for c, key in enumerate(("product_id", "title", "size"), 8):
                self.write(ws, r, c, product[key])
        self.book.define_name("ProductIDs", f"='{ws.name}'!$I$16:$I${15 + max(1, len(products))}")

    def purchase_sheet(self, rows):
        ws = self.setup(SHEETS[2], "Evaluate a purchase",
                        "Amber inputs are imported by stable ID. Price edits recalculate here. Refresh to reselect the best marketplace.",
                        len(PURCHASE), 3)
        for row in rows:
            row["record_version"] = version(row, OPPORTUNITY)
            row["matched_market"] = row["marketplace"]
            row["matched_product"] = row["product_id"]
            row["matched_condition"] = row["condition"]
            row["evidence_current"] = True
            for key, source in (("modeled_resale", "resale"), ("modeled_days", "days"),
                                ("modeled_confidence", "confidence"), ("modeled_sales", "sold_count")):
                row[key] = row[source]
            for metric, value in row["contributions"].items():
                row[metric + "_points"] = value
            row["gate"] = self.purchase_explanation(row)
            if row["marketplace"] is None:
                row["shipping"] = row["packaging"] = None
        hidden = {f.key for f in PURCHASE[35:]}
        end = self.table(ws, "Purchasing", PURCHASE, rows, editable=set(OPPORTUNITY) - {"opportunity_id"},
                         formulas=lambda cell: self.purchase_formulas(cell, max(1, len(rows))),
                         hidden=hidden)
        self.validate(ws, PURCHASE, ("purchase_price", "acquisition_expenses"), positive_validation(0), end)
        self.validate(ws, PURCHASE, ("condition",), list_validation(CONDITIONS), end)
        self.validate(ws, PURCHASE, ("product_id",), list_validation("=ProductIDs"), end)
        for label, (bg, fg) in STAT_COLORS.items():
            col = positions(PURCHASE)["decision"]
            ws.conditional_format(FIRST, col, end, col, {"type": "cell", "criteria": "equal to",
                "value": f'"{label}"', "format": self.book.add_format({"bg_color": bg, "font_color": fg, "bold": True})})
        self.bars(ws, PURCHASE, "points", end, 100)
        self.bars(ws, PURCHASE, "confidence", end, 1)
        return end

    def purchase_explanation(self, row):
        if row["resale"] is None:
            return "Resale estimate unavailable"
        timing = f'{row["days"]:.1f} days' if row["days"] is not None else "time unavailable"
        confidence_pct = (Decimal(str(row["confidence"])) * 100).quantize(Decimal("1"), rounding=ROUND_HALF_UP)
        return f'{row["gate"]}. {row["sold_count"]} recent sold, {confidence_pct}% confidence, {timing}.'

    def purchase_formulas(self, c, count):
        setting = self.cfg
        match = c("evidence_current")
        market, resale, profit, roi, days, conf, demand = map(
            c, ("marketplace", "resale", "net_profit", "roi", "days", "confidence", "sold_count"))
        buy, strong, monitor, min_profit, min_roi, floor = (
            setting[k] for k in ("buy", "strong_buy", "monitor", "minimum_profit", "minimum_roi", "minimum_confidence")
        )
        costs = [c(key) for key in ("selling_fee", "processing_fee", "shipping", "packaging")]
        acq, price, expense, points = map(c, ("acquisition", "purchase_price", "acquisition_expenses", "points"))
        thresholds_valid = f'{setting["threshold_status"]}="Ready"'
        confirmed = f'{c("priced_sales")}>0'
        eligible = (f'AND({thresholds_valid},{confirmed},COUNT({roi})=1,{days}<>"",'
                    f'{conf}>={floor},{profit}>={min_profit},{roi}>={min_roi})')
        market_range = "'Assumptions and Settings'!$B$7:$H$12"

        def fee(index):
            return f"VLOOKUP({market},{market_range},{index},FALSE)"

        invalid_fees = f'OR({market}="",IFERROR({fee(7)}<>"Ready",TRUE))'
        check = (f'IF(NOT({match}),"Refresh changed product or condition",'
                 f'IF({resale}="","Resale estimate unavailable",'
                 f'IF(OR({invalid_fees},NOT({thresholds_valid})),"Review financial assumptions",'
                 f'IF({profit}="","Enter valid acquisition costs",IF({profit}<=0,"No expected profit",'
                 f'IF(OR(COUNT({roi})<>1,{days}=""),"ROI or resale time unavailable",'
                 f'IF(NOT({confirmed}),"Confirmed sold prices unavailable",'
                 f'IF({conf}<{floor},"Below confidence floor",'
                 f'IF(OR({profit}<{min_profit},{roi}<{min_roi}),"Below profit or ROI floor","All purchase gates pass")))))))))')

        components = {
            "roi": f'IF(COUNT({roi})=0,0,MAX(0,MIN(1,{roi}/{setting["target_roi"]})))',
            "speed": f'IF({days}="",0,MAX(0,1-{days}/{setting["target_speed"]}))',
            "profit": f'IF({profit}="",0,MAX(0,MIN(1,{profit}/{setting["target_profit"]})))',
            "velocity": f'IF({c("velocity")}="",0,MAX(0,MIN(1,{c("velocity")}/{setting["target_velocity"]})))',
            "demand": f'MIN(1,{demand}/{setting["target_demand"]})',
            "confidence": conf,
        }
        raw_score = 'SUM(' + ','.join(c(k + "_points") for k in components) + ')'
        proceeds = f'({resale}-SUM({",".join(costs)}))'
        ceiling = f'MIN({proceeds}-{min_profit},{proceeds}/(1+{min_roi}))-{expense}'
        start, end = FIRST + 1, FIRST + count
        point_col = xl_col_to_name(positions(PURCHASE)["points"])
        return {
            "evidence_current": f'=AND({c("product_id")}={c("matched_product")},{c("condition")}={c("matched_condition")})',
            "marketplace": f'=IF(AND({match},{c("matched_market")}<>""),{c("matched_market")},"")',
            "resale": f'=IF(AND({match},{c("modeled_resale")}<>""),{c("modeled_resale")},"")',
            "days": f'=IF(AND({match},{c("modeled_days")}<>""),{c("modeled_days")},"")',
            "confidence": f'=IF({match},{c("modeled_confidence")},0)',
            "sold_count": f'=IF({match},{c("modeled_sales")},0)',
            "acquisition": f'=IF(AND(COUNT({price},{expense})=2,MIN({price},{expense})>=0),{price}+{expense},"")',
            "spread": f'=IF(OR({resale}="",{acq}=""),"",{resale}-{price})',
            "selling_fee": f'=IF({invalid_fees},"",{resale}*{fee(2)})',
            "processing_fee": f'=IF({invalid_fees},"",{resale}*{fee(3)}+{fee(4)})',
            "shipping": f'=IF({invalid_fees},"",{fee(5)})',
            "packaging": f'=IF({invalid_fees},"",{fee(6)})',
            "total_cost": f'=IF(OR({resale}="",{acq}="",{invalid_fees}),"",SUM({acq},{",".join(costs)}))',
            "net_profit": f'=IF({c("total_cost")}="","",{resale}-{c("total_cost")})',
            "roi": f'=IF({profit}="","n.a.",IFERROR({profit}/{acq},"n.a."))',
            "margin": f'=IF({profit}="","n.a.",IFERROR({profit}/{resale},"n.a."))',
            "velocity": f'=IF(OR({profit}="",{days}="",{days}=0),"",{profit}/{days})',
            "maximum_purchase": f'=IF(OR({profit}="",NOT({thresholds_valid})),"",IF({ceiling}<0,"",ROUNDDOWN(ROUND({ceiling},9),2)))',
            **{key + "_points": f'=100*{setting["weight_" + key]}*({expression})'
               for key, expression in components.items()},
            "points": f'=IF(OR({profit}="",{profit}<=0,NOT({thresholds_valid})),0,ROUND(IF({eligible},{raw_score},MIN({raw_score},MAX(0,{buy}-0.01))),2))',
            "decision": f'=IF(OR({profit}="",{profit}<=0),"Avoid",IF(AND({eligible},{points}>={strong}),"Strong Buy",'
                        f'IF(AND({eligible},{points}>={buy}),"Buy",IF({points}>={monitor},"Monitor","Avoid"))))',
            "rank": f'=COUNTIF(${point_col}${start}:${point_col}${end},">"&{points})+COUNTIF(${point_col}${start}:{points},{points})',
            "gate": f'={check}&IF({resale}="","",". "&{demand}&" recent sold, "&TEXT({conf},"0%")&" confidence, "&'
                    f'IF({days}="","time unavailable",TEXT({days},"0.0")&" days")&".")',
        }

    def stock_sheet(self, rows):
        ws = self.setup(SHEETS[3], "Manage inventory",
                        "Amber inputs are imported by stable ID. Enter actual selling expenses separately from acquisition expenses.",
                        len(STOCK), 3)
        for row in rows:
            row.update(record_version=version(row, INVENTORY), model_value=row["resale_value"],
                       model_market=row["estimated_market"], model_product=row["product_id"],
                       model_condition=row["condition"], model_listing_market=row["marketplace"])
        hidden = {f.key for f in STOCK[25:]}
        end = self.table(ws, "Stock", STOCK, rows, editable=set(INVENTORY) - {"inventory_id"},
                         formulas=self.stock_formulas, hidden=hidden)
        self.validate(ws, STOCK, ("purchase_price", "acquisition_expenses", "actual_expenses"),
                      positive_validation(0), end)
        self.validate(ws, STOCK, ("asking_price", "sale_price"), positive_validation(0.01), end)
        self.validate(ws, STOCK, ("status",), list_validation(STATUSES), end)
        self.validate(ws, STOCK, ("condition",), list_validation(CONDITIONS), end)
        self.validate(ws, STOCK, ("marketplace",), list_validation(MARKETS), end)
        self.validate(ws, STOCK, ("product_id",), list_validation("=ProductIDs"), end)
        col = positions(STOCK)["reprice"]
        ws.conditional_format(FIRST, col, end, col, {"type": "text", "criteria": "containing", "value": "Review",
            "format": self.book.add_format({"bg_color": "#FFF1CD", "font_color": "#705016", "bold": True})})
        return end

    def stock_formulas(self, c):
        state, start, listed, sold, sale_price, costs, original, extras, acq = map(
            c, ("status", "purchase_date", "listing_date", "sale_date", "sale_price",
                "actual_expenses", "purchase_price", "acquisition_expenses", "acquisition"))
        active, value, age, profit, plan = map(c, ("is_open", "resale_value", "days_inventory",
                                                 "realized_profit", "planned_net_profit"))
        return {
            "is_open": f'=--OR({state}="Listed",{state}="Purchased",{state}="Ready to List")',
            "acquisition": f'=IF(AND(COUNT({original},{extras})=2,MIN({original},{extras})>=0),{original}+{extras},"")',
            "days_inventory": f'=IF(AND({active}=1,COUNT({start})=1,{start}<={self.cfg["as_of"]}),{self.cfg["as_of"]}-{start},"")',
            "resale_value": f'=IF(AND({active}=1,{c("model_value")}<>"",{c("product_id")}={c("model_product")},'
                            f'{c("condition")}={c("model_condition")},IF({c("marketplace")}="","",{c("marketplace")})='
                            f'IF({c("model_listing_market")}="","",{c("model_listing_market")})),{c("model_value")},"")',
            "estimated_market": f'=IF({value}="","",{c("model_market")})',
            "reprice": f'=IF(OR({age}="",{age}<{self.cfg["aging_days"]}),"",IF({state}="Listed","Review price","List item"))',
            "actual_days": f'=IF(AND({state}="Sold",COUNT({listed},{sold},{start})=3,{listed}>={start},'
                           f'{sold}>={listed},{sold}<={self.cfg["as_of"]}),{sold}-{listed},"")',
            "realized_profit": f'=IF(AND({c("actual_days")}<>"",{acq}<>"",COUNT({sale_price},{costs})=2,'
                               f'{sale_price}>0,{costs}>=0),{sale_price}-{acq}-{costs},"")',
            "actual_roi": f'=IF({profit}="","n.a.",IFERROR({profit}/{acq},"n.a."))',
            "variance": f'=IF(OR({profit}="",COUNT({plan})<>1),"",{profit}-{plan})',
        }

    def bars(self, ws, columns, key, end, upper):
        col = positions(columns)[key]
        ws.conditional_format(FIRST, col, end, col, {"type": "data_bar", "bar_color": "#88C8BF",
            "min_type": "num", "min_value": 0, "max_type": "num", "max_value": upper})

    def dashboard(self, purchase, purchase_end, stock, stock_end, pricing, price_end, settings):
        context = "See Pricing Analysis for coverage and Purchasing Decisions for ranked offers."
        if not any(row["comparable_count"] for row in pricing):
            context = "No current marketplace evidence. Import researched listings and refresh."
        ws = self.setup(SHEETS[0], "Product Sourcing Analysis",
                        f'{"SYNTHETIC FIXTURE" if self.mode == "demo" else "OPERATIONAL WORKSPACE"}'
                        f'   /   {self.as_of}   /   USD. {context}',
                        13)
        ws.set_column("B:M", 12)
        ws.set_tab_color(TEAL)
        ws.activate()
        ws.print_area("B2:M51")
        ws.fit_to_pages(1, 1)
        ws.set_zoom(95)
        p = lambda key: range_ref(SHEETS[2], PURCHASE, key, purchase_end)
        s = lambda key: range_ref(SHEETS[3], STOCK, key, stock_end)
        pr = lambda key: range_ref(SHEETS[1], PRICES, key, price_end)
        inv = inventory_summary(stock, self.as_of, settings["inventory"]["turnover_days"])
        buy = sum(row["decision"] in ("Strong Buy", "Buy") for row in purchase)

        def average(records, key):
            values = [row[key] for row in records if row[key] is not None]
            return sum(values) / len(values) if values else None

        def avg_range(ref):
            return f'=IF(COUNT({ref})=0,"",AVERAGE({ref}))'

        metrics = [
            ("Opportunities evaluated", "int", f"=COUNTA({p('opportunity_id')})", len(purchase)),
            ("Recommended purchases", "int", f'=COUNTIF({p("decision")},"Strong Buy")+COUNTIF({p("decision")},"Buy")', buy),
            ("Average expected ROI", "pct", avg_range(p("roi")), average(purchase, "roi")),
            ("Average resale days", "days", avg_range(p("days")), average(purchase, "days")),
            ("Total potential net profit", "usd", f'=IF(COUNT({p("net_profit")})=0,"",SUM({p("net_profit")}))',
             sum(r["net_profit"] or 0 for r in purchase) if any(r["net_profit"] is not None for r in purchase) else None),
            ("Current inventory value", "usd", f'=IF(COUNT({s("resale_value")})=0,"",SUM({s("resale_value")}))',
             inv["resale"] if inv["valued"] else None),
            ("Capital tied up in stock", "usd", f'=SUMIF({s("is_open")},1,{s("acquisition")})', inv["capital"]),
            ("Realized profit", "usd", f'=SUM({s("realized_profit")})', inv["realized"]),
        ]
        for idx, (label, kind, formula, value) in enumerate(metrics):
            row = 7 + 3 * (idx // 4)
            col = 1 + 3 * (idx % 4)
            ws.set_row(row, 16)
            ws.set_row(row + 1, 20)
            ws.merge_range(row, col, row, col + 2, label, self.format("label"))
            card = self.format("card_" + kind)
            ws.merge_range(row + 1, col, row + 1, col + 2, "", card)
            self.formula(ws, row + 1, col, formula, value, fmt=card)

        def group_row(row, labels, cells):
            for label, (left, right) in zip(labels, cells):
                if left == right:
                    ws.write(row, left, label, self.format("label"))
                else:
                    ws.merge_range(row, left, row, right, label, self.format("label"))

        ws.merge_range("B30:M30", "Top-ranked opportunities", self.format("band"))
        group_row(30, ("Rank", "Product", "Marketplace", "Est. profit", "Est. ROI", "Days", "Recommendation"),
                  ((1, 1), (2, 4), (5, 6), (7, 7), (8, 8), (9, 9), (10, 12)))
        centered = self.book.add_format({"font_name": "Calibri", "font_size": 10,
                                         "align": "center", "valign": "vcenter", "font_color": MUTED})
        for i in range(8):
            r = 31 + i
            best = purchase[i] if i < len(purchase) else None
            if best:
                ws.write(r, 1, i + 1, centered)
            for key, kind, left, right in (
                ("title", "text", 2, 4), ("marketplace", "text", 5, 6),
                ("net_profit", "usd", 7, 7), ("roi", "pct", 8, 8),
                ("days", "days", 9, 9), ("decision", "text", 10, 12),
            ):
                ref = p(key)
                source = f'INDEX({ref},MATCH(B{r + 1},{p("rank")},0))'
                if right > left:
                    ws.merge_range(r, left, r, right, "", self.format(kind))
                value = best[key] if best else None
                if best and key == "roi" and value is None:
                    value = "n.a."
                self.formula(ws, r, left, f'=IF(B{r + 1}="","",IF({source}="","",{source}))',
                             value, kind)
        for label, (bg, fg) in STAT_COLORS.items():
            ws.conditional_format("K32:M39", {"type": "formula", "criteria": f'=$K32="{label}"',
                "format": self.book.add_format({"bg_color": bg, "font_color": fg, "bold": True})})

        ws.merge_range("B41:G41", "Recent marketplace evidence", self.format("band"))
        group_row(41, ("Marketplace", "Sold", "Active"), ((1, 3), (4, 4), (5, 5)))
        for i, market in enumerate(MARKETS, 42):
            ws.merge_range(i, 1, i, 3, market, self.format())
            for key, col in (("sold_count", 4), ("active_count", 5)):
                total = sum(row[key] for row in pricing if row["marketplace"] == market)
                self.formula(ws, i, col, f'=SUMIF({pr("marketplace")},B{i + 1},{pr(key)})', total, "int")
        ws.merge_range("H41:M41", "Inventory performance", self.format("band"))
        turnover_days = settings["inventory"]["turnover_days"]
        cutoff = (date.fromisoformat(self.as_of) - timedelta(days=turnover_days - 1)).isoformat()
        self.write(ws, 42, 14, cutoff, "date")
        after, before = '">="&$O$43', '"<"&$O$43'
        opening = (f'SUMIFS({s("acquisition")},{s("purchase_date")},{before},{s("sale_date")},"",'
                   f'{s("status")},"<>Returned")+SUMIFS({s("acquisition")},{s("purchase_date")},{before},'
                   f'{s("sale_date")},{after},{s("status")},"Sold")')
        closing = '$H$12'
        cogs = f'SUMIFS({s("acquisition")},{s("sale_date")},{after},{s("status")},"Sold")'
        self.formula(ws, 43, 14, "=" + opening, inv["opening"], "usd")
        self.formula(ws, 44, 14, "=" + cogs, inv["cogs"], "usd")
        ws.set_column("O:Q", 14, None, {"hidden": True})
        stats = [
            ("Total acquisition value", "usd", f'=SUM({s("acquisition")})', inv["acquisition"]),
            ("Stock with a resale estimate", "text", f'=COUNT({s("resale_value")})&" / "&SUM({s("is_open")})',
             f'{inv["valued"]} / {inv["open_count"]}'),
            ("Average age of open stock", "days", avg_range(s("days_inventory")), inv["average_age"]),
            ("Average actual days to sell", "days", avg_range(s("actual_days")), inv["average_actual_days"]),
            (f"Inventory turnover / {turnover_days} days", "days", f'=IF($O$44+{closing}=0,"",2*$O$45/($O$44+{closing}))',
             inv["turnover"]),
            ("Realized profit vs recorded plans", "usd", f'=IF(COUNT({s("variance")})=0,"",SUM({s("variance")}))',
             sum(row["variance"] for row in stock if row["variance"] is not None)
             if any(row["variance"] is not None for row in stock) else None),
        ]
        for r, (label, kind, formula, value) in enumerate(stats, 42):
            ws.merge_range(r, 7, r, 10, label, self.format())
            ws.merge_range(r, 11, r, 12, "", self.format(kind))
            self.formula(ws, r, 11, formula, value, kind)
        ws.merge_range("B50:M50", "Timing uses completed sales. The scatter chart includes opportunities with a price and timing at refresh.",
                       self.format("note"))

        market_chart = self.book.add_chart({"type": "bar"})
        for name, col, color in (("Sold", 4, TEAL), ("Active", 5, "#91AEBE")):
            market_chart.add_series({"name": name, "categories": [ws.name, 42, 1, 47, 1],
                                     "values": [ws.name, 42, col, 47, col], "fill": {"color": color},
                                     "border": {"none": True}})
        market_chart.set_title({"name": "Comparable listings by marketplace", "name_font": {"size": 12}})
        market_chart.set_legend({"position": "top", "font": {"size": 9}})
        market_axis = {"min": 0, "major_gridlines": {"visible": False}, "num_font": {"size": 9}}
        if not any(row["comparable_count"] for row in pricing):
            market_axis.update(major_unit=1, max=1)
        market_chart.set_x_axis(market_axis)
        market_chart.set_y_axis({"reverse": True, "num_font": {"size": 9}})
        chart_style(market_chart)
        ws.insert_chart("B14", market_chart, {"x_offset": 1, "y_offset": 3})

        scatter = self.book.add_chart({"type": "scatter"})
        cohort = [(i, row) for i, row in enumerate(purchase, FIRST) if row["days"] is not None]
        for r, (i, row) in enumerate(cohort):
            for col, key in ((15, "days"), (16, "net_profit")):
                value_cell = ref_at(SHEETS[2], PURCHASE, key, i)
                self.formula(ws, r, col, f'=IF({value_cell}="","",{value_cell})', row[key], "days")
        scatter.add_series({"name": "Evaluated opportunities", "categories": [ws.name, 0, 15, max(0, len(cohort) - 1), 15],
                            "values": [ws.name, 0, 16, max(0, len(cohort) - 1), 16],
                            "marker": {"type": "circle", "size": 4, "fill": {"color": TEAL}, "border": {"none": True}}})
        scatter.show_hidden_data()
        scatter.show_blanks_as("gap")
        scatter.set_legend({"none": True})
        scatter.set_title({"name": "Profit versus resale time", "name_font": {"size": 12}})
        scatter.set_x_axis({"name": "Estimated days to sell", "name_font": {"size": 9}, "min": 0,
                            "major_gridlines": {"visible": False}, "num_font": {"size": 9}, "label_position": "low"})
        scatter.set_y_axis({"name": "Expected net profit (USD)", "name_font": {"size": 9},
                            "major_gridlines": {"visible": True, "line": {"color": "#E8EDF0"}},
                            "num_format": '$#,##0;($#,##0)', "num_font": {"size": 9}})
        chart_style(scatter)
        ws.insert_chart("H14", scatter, {"x_offset": 1, "y_offset": 3})

    def instructions(self):
        ws = self.setup(SHEETS[6], "Using the workbook",
                        "Save your working copy in .local before entering personal records.", 7)
        ws.set_column("B:H", 15)
        for idx, (title, body) in enumerate(GUIDE):
            row = 6 + 3 * idx
            ws.merge_range(row, 1, row, 7, title, self.format("band"))
            ws.set_row(row + 1, 45)
            ws.merge_range(row + 1, 1, row + 1, 7, body, self.format("wrap"))
        ws.print_area("B2:H36")
        ws.set_portrait()
        ws.fit_to_pages(1, 1)


def positions(columns):
    return {field.key: idx for idx, field in enumerate(columns, 1)}


def ref_at(sheet, columns, key, row):
    col = xl_col_to_name(positions(columns)[key])
    return f"'{sheet}'!${col}${row + 1}"


def range_ref(sheet, columns, key, end):
    col = xl_col_to_name(positions(columns)[key])
    return f"'{sheet}'!${col}${FIRST + 1}:${col}${end + 1}"


def list_validation(values):
    return {"validate": "list", "source": values if isinstance(values, str) else list(values),
            "error_title": "Select a valid value", "error_message": "Choose an item from the list."}


def positive_validation(minimum, maximum=1e9):
    return {"validate": "decimal", "criteria": "between", "minimum": minimum, "maximum": maximum,
            "error_title": "Enter a valid amount", "error_message": "Enter a number within the allowed range."}


def chart_style(chart):
    chart.set_size({"width": 520, "height": 294})
    chart.set_chartarea({"border": {"color": RULE}, "fill": {"color": "white"}})
    chart.set_plotarea({"border": {"none": True}})


def apply_calculation_settings(path):
    # XlsxWriter sets automatic recalculation. Set the workbook-wide iteration
    # defaults in its calculation properties without reopening other XLSX parts.
    with ZipFile(BytesIO(path.read_bytes())) as source, ZipFile(path, "w") as output:
        for part in source.infolist():
            content = source.read(part)
            if part.filename == "xl/workbook.xml":
                content = content.replace(b"<calcPr ", b'<calcPr iterate="1" iterateCount="100" iterateDelta="0.001" ', 1)
            output.writestr(part, content)


def export_workbook(path, conn, as_of, mode, settings, prices, opportunities, inventory):
    book = Workbook(Path(path), as_of, mode)
    products = conn.execute("SELECT * FROM products ORDER BY product_id").fetchall()
    book.assumptions(settings, products)
    ws = book.setup(SHEETS[1], "Compare resale prices",
                    "Exact product, variant and condition. Price quartiles use sold prices first. Blank cells indicate unavailable evidence.",
                    len(PRICES), 3)
    pricing = [row for pair in prices.values() for row in pair]
    price_end = book.table(ws, "Pricing", PRICES, pricing)
    book.bars(ws, PRICES, "confidence", price_end, 1)
    purchase_end = book.purchase_sheet(opportunities)
    stock_end = book.stock_sheet(inventory)
    ws = book.setup(SHEETS[4], "Comparable listing observations",
                    "Source Type identifies provenance. Synthetic observations are demonstration data. Item prices exclude shipping.",
                    len(LISTINGS), 3)
    comparable_rows = [dict(row) for row in conn.execute(
        "SELECT * FROM listing_details WHERE observation_date <= ? ORDER BY listing_id", (as_of,)
    )]
    book.table(ws, "Comparables", LISTINGS, comparable_rows)
    book.instructions()
    book.dashboard(opportunities, purchase_end, inventory, stock_end, pricing, price_end, settings)
    book.book.close()
    apply_calculation_settings(Path(path))
