"""SQLite connection, workspace isolation and persisted settings."""

import math
import json
import sqlite3
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
MARKETS = ("eBay", "Depop", "Poshmark", "Grailed", "Vinted", "Facebook Marketplace")
CONDITIONS = ("New", "Like New", "Good", "Fair")
STATUSES = ("Purchased", "Ready to List", "Listed", "Sold", "Returned")
FEE_FIELDS = ("selling_rate", "processing_rate", "fixed_fee", "shipping", "packaging")
RANK_METRICS = ("roi", "speed", "profit", "velocity", "demand", "confidence")


def load_settings(path):
    with Path(path).open(encoding="utf-8") as file:
        return validate_settings(json.load(file))


def validate_settings(settings):
    def require(path, value, low, high, whole=False):
        if (type(value) not in (int, float) or not math.isfinite(value)
                or not low <= value <= high or (whole and type(value) is not int)):
            raise ValueError(f"{path} must be between {low} and {high}"
                             + (" and a whole number" if whole else ""))

    pricing = settings["pricing"]
    for key in ("lookback_days", "half_life_days", "minimum_timing_sales", "minimum_range_sales"):
        require(f"pricing.{key}", pricing[key], 1, 3650, whole=True)
    if pricing["minimum_range_sales"] < pricing["minimum_timing_sales"]:
        raise ValueError("Minimum range sample must be at least the minimum timing sample")
    require("pricing.asking_discount", pricing["asking_discount"], 0.01, 1)
    require("pricing.listing_markup", pricing["listing_markup"], 1, 3)

    ranking = settings["ranking"]
    if set(ranking["weights"]) != set(RANK_METRICS):
        raise ValueError("Ranking weights must cover the six configured metrics")
    for key, value in ranking["weights"].items():
        require(f"ranking.weights.{key}", value, 0, 1)
    if not math.isclose(sum(ranking["weights"].values()), 1, abs_tol=1e-9):
        raise ValueError("Ranking weights must sum to 1")
    for key in RANK_METRICS[:-1]:
        require(f"ranking.targets.{key}", ranking["targets"][key], 0.00001, 1e9)
    require("ranking.minimum_profit", ranking["minimum_profit"], 0, 1e9)
    require("ranking.minimum_roi", ranking["minimum_roi"], 0, 1e6)
    require("ranking.minimum_confidence", ranking["minimum_confidence"], 0.01, 1)
    limits = [ranking["thresholds"][key] for key in ("monitor", "buy", "strong_buy")]
    for value in limits:
        require("ranking.thresholds", value, 0, 100)
    if not limits[0] < limits[1] < limits[2]:
        raise ValueError("Thresholds must increase from Monitor to Buy to Strong Buy")

    for key in ("aging_days", "turnover_days"):
        require(f"inventory.{key}", settings["inventory"][key], 1, 3650, whole=True)
    if set(settings["marketplaces"]) != set(MARKETS):
        raise ValueError("Configure fees for all six supported marketplaces")
    for name, fees in settings["marketplaces"].items():
        for field in FEE_FIELDS:
            require(f"{name}.{field}", fees[field], 0, 1 if field.endswith("rate") else 1e9)
        if fees["selling_rate"] + fees["processing_rate"] >= 1:
            raise ValueError(f"Combined fee rates for {name} must be below 100%")
    return settings


def connect(path):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(path, timeout=15)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def initialize(conn, settings, mode):
    conn.execute("BEGIN IMMEDIATE")
    tables = conn.execute("SELECT name FROM sqlite_master WHERE type = 'table'").fetchall()
    if tables and not workspace_mode(conn, mode):
        raise ValueError(f"Database is not a {mode} workspace")
    schema = (ROOT / "database" / "schema.sql").read_text(encoding="utf-8")
    columns = [row["name"] for row in conn.execute("PRAGMA table_info(comparable_listings)")]
    migrate = columns and "evidence_ref" not in columns
    if migrate:
        conn.execute("DROP VIEW IF EXISTS listing_details")
        conn.execute("ALTER TABLE comparable_listings RENAME TO legacy_comparable_listings")
        for index in ("comparable_source_url", "comparable_match", "comparable_sales"):
            conn.execute(f"DROP INDEX IF EXISTS {index}")
    statement = ""
    for line in schema.splitlines(keepends=True):
        statement += line
        if sqlite3.complete_statement(statement):
            conn.execute(statement)
            statement = ""
    if migrate:
        # Column names here come from the prior application schema, not imported data.
        previous = ", ".join('"' + column.replace('"', '""') + '"' for column in columns)
        conn.execute(f"INSERT INTO comparable_listings ({previous}) SELECT {previous} FROM legacy_comparable_listings")
        conn.execute("DROP TABLE legacy_comparable_listings")
    conn.execute("INSERT OR IGNORE INTO workspace_metadata VALUES ('mode', ?)", (mode,))
    if not workspace_mode(conn, mode):
        raise ValueError(f"Database is not a {mode} workspace")
    conn.executemany("INSERT OR IGNORE INTO marketplaces(name) VALUES (?)",
                     ((name,) for name in MARKETS))
    apply_fees(conn, effective_settings(conn, settings))
    conn.commit()


def workspace_mode(conn, mode):
    table = conn.execute("SELECT 1 FROM sqlite_master WHERE name = 'workspace_metadata'").fetchone()
    if table is None:
        return False
    row = conn.execute("SELECT value FROM workspace_metadata WHERE key = 'mode'").fetchone()
    return row is not None and row["value"] == mode


def marketplace_ids(conn):
    return {row["name"]: row["marketplace_id"] for row in conn.execute("SELECT * FROM marketplaces")}


def financial_values(settings):
    return {
        "marketplaces": {name: {field: float(settings["marketplaces"][name][field])
                                for field in FEE_FIELDS} for name in MARKETS},
        "ranking": {key: float(settings["ranking"][key]) for key in ("minimum_profit", "minimum_roi")},
    }


def effective_settings(conn, settings):
    row = conn.execute("SELECT value FROM workspace_metadata WHERE key = 'financial_overrides'").fetchone()
    if row is None:
        return settings
    overrides = json.loads(row["value"])
    return validate_settings({
        **settings,
        "marketplaces": {name: {**settings["marketplaces"][name], **overrides["marketplaces"].get(name, {})}
                         for name in MARKETS},
        "ranking": {**settings["ranking"], **overrides["ranking"]},
    })


def apply_fees(conn, settings):
    ids = marketplace_ids(conn)
    conn.executemany(
        """INSERT INTO marketplace_fees VALUES (?, ?, ?, ?, ?, ?)
           ON CONFLICT(marketplace_id) DO UPDATE SET selling_rate=excluded.selling_rate,
           processing_rate=excluded.processing_rate, fixed_fee=excluded.fixed_fee,
           shipping=excluded.shipping, packaging=excluded.packaging""",
        ((ids[name], *(settings["marketplaces"][name][field] for field in FEE_FIELDS))
         for name in MARKETS),
    )
