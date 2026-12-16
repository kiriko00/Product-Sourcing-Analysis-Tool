from contextlib import closing

import pytest

from src.database import ROOT, connect, initialize, load_settings


@pytest.fixture
def settings():
    return load_settings(ROOT / "config" / "settings.json")


@pytest.fixture
def conn(tmp_path, settings):
    with closing(connect(tmp_path / "test.sqlite")) as db:
        initialize(db, settings, "personal")
        yield db


@pytest.fixture
def listing():
    return dict(listing_id="L-001", product_id="P-001", title="Brand Trail Model", brand="Brand",
                model="Trail Model", category="Footwear", size="US 9", condition="Good", marketplace="eBay",
                asking_price="130.00", sold_price=None, shipping_cost="8.00", currency="USD",
                listing_date="2026-01-01", sale_date=None, status="Active",
                observation_date="2026-01-10", source_url="https://example.com/listing/001",
                source_type="Manual", evidence_ref=None)
