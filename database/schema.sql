PRAGMA foreign_keys = ON;

CREATE TABLE IF NOT EXISTS workspace_metadata (
    key TEXT PRIMARY KEY NOT NULL,
    value TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS products (
    product_id TEXT PRIMARY KEY NOT NULL CHECK (length(trim(product_id)) > 0),
    title TEXT NOT NULL,
    brand TEXT NOT NULL,
    model TEXT NOT NULL,
    category TEXT NOT NULL,
    size TEXT NOT NULL,
    match_key TEXT NOT NULL UNIQUE
);

CREATE TABLE IF NOT EXISTS marketplaces (
    marketplace_id INTEGER PRIMARY KEY,
    name TEXT NOT NULL UNIQUE
);

CREATE TABLE IF NOT EXISTS research_targets (
    product_id TEXT NOT NULL REFERENCES products(product_id),
    condition TEXT NOT NULL CHECK (condition IN ('New', 'Like New', 'Good', 'Fair')),
    PRIMARY KEY (product_id, condition)
);

CREATE TABLE IF NOT EXISTS marketplace_fees (
    marketplace_id INTEGER PRIMARY KEY REFERENCES marketplaces(marketplace_id),
    selling_rate REAL NOT NULL CHECK (selling_rate >= 0 AND selling_rate < 1),
    processing_rate REAL NOT NULL CHECK (processing_rate >= 0 AND processing_rate < 1),
    fixed_fee REAL NOT NULL CHECK (fixed_fee BETWEEN 0 AND 1000000000),
    shipping REAL NOT NULL CHECK (shipping BETWEEN 0 AND 1000000000),
    packaging REAL NOT NULL CHECK (packaging BETWEEN 0 AND 1000000000),
    CHECK (selling_rate + processing_rate < 1)
);

CREATE TABLE IF NOT EXISTS comparable_listings (
    listing_id TEXT PRIMARY KEY NOT NULL CHECK (length(trim(listing_id)) > 0),
    product_id TEXT NOT NULL REFERENCES products(product_id),
    condition TEXT NOT NULL CHECK (condition IN ('New', 'Like New', 'Good', 'Fair')),
    marketplace_id INTEGER NOT NULL REFERENCES marketplaces(marketplace_id),
    asking_price REAL CHECK (asking_price BETWEEN 0.01 AND 1000000000),
    sold_price REAL CHECK (sold_price BETWEEN 0.01 AND 1000000000),
    shipping_cost REAL CHECK (shipping_cost BETWEEN 0 AND 1000000000),
    currency TEXT NOT NULL CHECK (currency = 'USD'),
    listing_date TEXT CHECK (date(listing_date, '+0 days') IS listing_date),
    sale_date TEXT CHECK (date(sale_date, '+0 days') IS sale_date),
    status TEXT NOT NULL CHECK (status IN ('Active', 'Sold')),
    observation_date TEXT NOT NULL CHECK (date(observation_date, '+0 days') IS observation_date),
    source_url TEXT,
    source_type TEXT NOT NULL CHECK (source_type IN ('Synthetic', 'Manual', 'Public Listing', 'Authorized Export', 'Authorized API')),
    evidence_ref TEXT,
    CHECK (source_type <> 'Public Listing' OR source_url IS NOT NULL),
    CHECK (listing_date <= observation_date),
    CHECK ((status = 'Active' AND sold_price IS NULL AND sale_date IS NULL)
        OR (status = 'Sold' AND (sale_date IS NULL OR
           ((listing_date IS NULL OR listing_date <= sale_date) AND sale_date <= observation_date))))
);

CREATE UNIQUE INDEX IF NOT EXISTS comparable_source_url
    ON comparable_listings(marketplace_id, source_url) WHERE source_url IS NOT NULL;
CREATE INDEX IF NOT EXISTS comparable_match
    ON comparable_listings(product_id, condition, marketplace_id, observation_date);
CREATE INDEX IF NOT EXISTS comparable_sales
    ON comparable_listings(marketplace_id, sale_date) WHERE status = 'Sold';

CREATE TABLE IF NOT EXISTS sourcing_opportunities (
    opportunity_id TEXT PRIMARY KEY NOT NULL CHECK (length(trim(opportunity_id)) > 0),
    product_id TEXT NOT NULL REFERENCES products(product_id),
    condition TEXT NOT NULL CHECK (condition IN ('New', 'Like New', 'Good', 'Fair')),
    purchase_price REAL NOT NULL CHECK (purchase_price BETWEEN 0 AND 1000000000),
    acquisition_expenses REAL NOT NULL CHECK (acquisition_expenses BETWEEN 0 AND 1000000000),
    source TEXT,
    notes TEXT
);

CREATE TABLE IF NOT EXISTS inventory (
    inventory_id TEXT PRIMARY KEY NOT NULL CHECK (length(trim(inventory_id)) > 0),
    product_id TEXT NOT NULL REFERENCES products(product_id),
    condition TEXT NOT NULL CHECK (condition IN ('New', 'Like New', 'Good', 'Fair')),
    purchase_date TEXT NOT NULL CHECK (date(purchase_date, '+0 days') IS purchase_date),
    purchase_price REAL NOT NULL CHECK (purchase_price BETWEEN 0 AND 1000000000),
    acquisition_expenses REAL NOT NULL CHECK (acquisition_expenses BETWEEN 0 AND 1000000000),
    listing_date TEXT CHECK (date(listing_date, '+0 days') IS listing_date AND listing_date >= purchase_date),
    asking_price REAL CHECK (asking_price BETWEEN 0.01 AND 1000000000),
    marketplace_id INTEGER REFERENCES marketplaces(marketplace_id),
    status TEXT NOT NULL CHECK (status IN ('Purchased', 'Ready to List', 'Listed', 'Sold', 'Returned')),
    planned_net_profit REAL CHECK (planned_net_profit BETWEEN -1000000000 AND 1000000000),
    notes TEXT,
    CHECK (status NOT IN ('Listed', 'Sold') OR
           (listing_date IS NOT NULL AND asking_price IS NOT NULL AND marketplace_id IS NOT NULL))
);
CREATE INDEX IF NOT EXISTS inventory_aging ON inventory(status, purchase_date);

CREATE TABLE IF NOT EXISTS sales_transactions (
    inventory_id TEXT PRIMARY KEY NOT NULL REFERENCES inventory(inventory_id),
    sale_date TEXT NOT NULL CHECK (date(sale_date, '+0 days') IS sale_date),
    sale_price REAL NOT NULL CHECK (sale_price BETWEEN 0.01 AND 1000000000),
    actual_expenses REAL NOT NULL CHECK (actual_expenses BETWEEN 0 AND 1000000000)
);
CREATE INDEX IF NOT EXISTS sales_by_date ON sales_transactions(sale_date);

CREATE TRIGGER IF NOT EXISTS sale_insert_guard BEFORE INSERT ON sales_transactions
WHEN NOT EXISTS (SELECT 1 FROM inventory WHERE inventory_id = NEW.inventory_id
                 AND status = 'Sold' AND listing_date <= NEW.sale_date)
BEGIN
    SELECT RAISE(ABORT, 'sale requires Sold inventory and a valid sale date');
END;

CREATE TRIGGER IF NOT EXISTS sale_update_guard BEFORE UPDATE ON sales_transactions
WHEN NOT EXISTS (SELECT 1 FROM inventory WHERE inventory_id = NEW.inventory_id
                 AND status = 'Sold' AND listing_date <= NEW.sale_date)
BEGIN
    SELECT RAISE(ABORT, 'sale requires Sold inventory and a valid sale date');
END;

CREATE TRIGGER IF NOT EXISTS inventory_sale_guard BEFORE UPDATE ON inventory
WHEN EXISTS (SELECT 1 FROM sales_transactions WHERE inventory_id = OLD.inventory_id
             AND (NEW.status <> 'Sold' OR NEW.listing_date > sale_date))
BEGIN
    SELECT RAISE(ABORT, 'inventory edit conflicts with its sale');
END;

CREATE TABLE IF NOT EXISTS analysis_results (
    opportunity_id TEXT PRIMARY KEY NOT NULL REFERENCES sourcing_opportunities(opportunity_id),
    as_of TEXT NOT NULL,
    marketplace_id INTEGER REFERENCES marketplaces(marketplace_id),
    rank INTEGER NOT NULL UNIQUE CHECK (rank > 0),
    score REAL NOT NULL CHECK (score BETWEEN 0 AND 100),
    confidence REAL NOT NULL CHECK (confidence BETWEEN 0 AND 1),
    recommendation TEXT NOT NULL CHECK (recommendation IN ('Strong Buy','Buy','Monitor','Avoid')),
    expected_resale REAL,
    net_profit REAL,
    roi REAL,
    estimated_days REAL,
    explanation TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS workbook_exports (
    path TEXT PRIMARY KEY NOT NULL,
    digest TEXT NOT NULL
);

CREATE VIEW IF NOT EXISTS listing_details AS
SELECT l.listing_id, p.product_id, p.title, p.brand, p.model, p.category, p.size,
       l.condition, m.name AS marketplace, l.asking_price, l.sold_price, l.shipping_cost,
       l.currency, l.listing_date, l.sale_date, l.status, l.observation_date, l.source_url, l.source_type,
       l.evidence_ref
FROM comparable_listings l JOIN products p USING (product_id) JOIN marketplaces m USING (marketplace_id);

CREATE VIEW IF NOT EXISTS inventory_details AS
SELECT i.inventory_id, i.product_id, i.condition, i.purchase_date, i.purchase_price,
       i.acquisition_expenses, i.listing_date, i.asking_price, m.name AS marketplace, i.status,
       s.sale_date, s.sale_price, s.actual_expenses, i.planned_net_profit, i.notes
FROM inventory i LEFT JOIN marketplaces m USING (marketplace_id)
LEFT JOIN sales_transactions s USING (inventory_id);
