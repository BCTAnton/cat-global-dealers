PRAGMA foreign_keys = ON;

CREATE TABLE IF NOT EXISTS dealer_groups (
    dealer_group_id TEXT PRIMARY KEY,
    dealer_group_name TEXT NOT NULL,
    website_domain TEXT,
    headquarters_location TEXT,
    UNIQUE (dealer_group_name, website_domain)
);

CREATE TABLE IF NOT EXISTS dealerships (
    dealer_id TEXT PRIMARY KEY,
    physical_location_key TEXT NOT NULL,
    dealer_group_id TEXT REFERENCES dealer_groups(dealer_group_id),
    dealership_name TEXT NOT NULL,
    street_address TEXT,
    city TEXT,
    county TEXT,
    state_province TEXT,
    postal_code TEXT,
    country TEXT,
    latitude REAL,
    longitude REAL,
    website TEXT,
    phone TEXT,
    original_source TEXT NOT NULL,
    original_dealer_id TEXT,
    website_verification_status TEXT NOT NULL DEFAULT 'unknown',
    UNIQUE (dealer_id, physical_location_key)
);

CREATE INDEX IF NOT EXISTS idx_dealerships_location
    ON dealerships(physical_location_key);
CREATE INDEX IF NOT EXISTS idx_dealerships_geo
    ON dealerships(country, state_province, county);
CREATE INDEX IF NOT EXISTS idx_dealerships_group
    ON dealerships(dealer_group_id);

CREATE TABLE IF NOT EXISTS manufacturers (
    manufacturer_id TEXT PRIMARY KEY,
    manufacturer_name TEXT NOT NULL UNIQUE,
    parent_company TEXT,
    manufacturer_type TEXT NOT NULL DEFAULT 'unknown',
    website TEXT,
    discovery_source TEXT,
    verification_status TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS manufacturer_aliases (
    alias_id TEXT PRIMARY KEY,
    manufacturer_id TEXT NOT NULL REFERENCES manufacturers(manufacturer_id),
    manufacturer_alias TEXT NOT NULL,
    UNIQUE (manufacturer_id, manufacturer_alias)
);
CREATE INDEX IF NOT EXISTS idx_manufacturer_alias
    ON manufacturer_aliases(manufacturer_alias);

CREATE TABLE IF NOT EXISTS equipment_categories (
    category_id TEXT PRIMARY KEY,
    standardized_category TEXT NOT NULL UNIQUE,
    category_definition TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS equipment_models (
    model_id TEXT PRIMARY KEY,
    manufacturer_id TEXT NOT NULL REFERENCES manufacturers(manufacturer_id),
    model_name TEXT NOT NULL,
    category_id TEXT REFERENCES equipment_categories(category_id),
    original_equipment_description TEXT,
    classification_source TEXT,
    verification_status TEXT NOT NULL DEFAULT 'unverified',
    UNIQUE (manufacturer_id, model_name)
);

CREATE TABLE IF NOT EXISTS dealer_source_records (
    source_record_id TEXT PRIMARY KEY,
    dealer_id TEXT NOT NULL REFERENCES dealerships(dealer_id),
    source_name TEXT NOT NULL,
    original_dealer_id TEXT,
    source_url TEXT,
    raw_product_text TEXT,
    raw_record_json TEXT NOT NULL,
    extracted_at TEXT NOT NULL,
    UNIQUE (source_name, source_record_id)
);

CREATE TABLE IF NOT EXISTS dealer_manufacturers (
    dealer_manufacturer_id TEXT PRIMARY KEY,
    dealer_id TEXT REFERENCES dealerships(dealer_id),
    dealer_group_id TEXT REFERENCES dealer_groups(dealer_group_id),
    manufacturer_id TEXT NOT NULL REFERENCES manufacturers(manufacturer_id),
    relationship_type TEXT NOT NULL,
    evidence_scope TEXT NOT NULL,
    confidence_level TEXT NOT NULL,
    verification_status TEXT NOT NULL,
    first_verified_date TEXT,
    last_verified_date TEXT,
    CHECK (
        (dealer_id IS NOT NULL AND dealer_group_id IS NULL)
        OR (dealer_id IS NULL AND dealer_group_id IS NOT NULL)
    ),
    UNIQUE (
        dealer_id,
        dealer_group_id,
        manufacturer_id,
        relationship_type,
        evidence_scope
    )
);
CREATE INDEX IF NOT EXISTS idx_dealer_manufacturers_manufacturer
    ON dealer_manufacturers(manufacturer_id, relationship_type);
CREATE INDEX IF NOT EXISTS idx_dealer_manufacturers_group
    ON dealer_manufacturers(dealer_group_id);

CREATE TABLE IF NOT EXISTS dealer_equipment_coverage (
    dealer_equipment_id TEXT PRIMARY KEY,
    dealer_id TEXT NOT NULL REFERENCES dealerships(dealer_id),
    manufacturer_id TEXT NOT NULL REFERENCES manufacturers(manufacturer_id),
    category_id TEXT NOT NULL REFERENCES equipment_categories(category_id),
    relationship_type TEXT NOT NULL,
    evidence_scope TEXT NOT NULL,
    confidence_level TEXT NOT NULL,
    verification_status TEXT NOT NULL,
    first_verified_date TEXT,
    last_verified_date TEXT,
    UNIQUE (
        dealer_id,
        manufacturer_id,
        category_id,
        relationship_type,
        evidence_scope
    )
);

CREATE TABLE IF NOT EXISTS dealer_inventory (
    inventory_id TEXT PRIMARY KEY,
    dealer_id TEXT NOT NULL REFERENCES dealerships(dealer_id),
    manufacturer_id TEXT REFERENCES manufacturers(manufacturer_id),
    model_id TEXT REFERENCES equipment_models(model_id),
    category_id TEXT REFERENCES equipment_categories(category_id),
    equipment_condition TEXT,
    relationship_type TEXT NOT NULL,
    listing_url TEXT,
    listing_date TEXT,
    last_seen_date TEXT
);

CREATE TABLE IF NOT EXISTS extraction_evidence (
    evidence_id TEXT PRIMARY KEY,
    dealer_id TEXT REFERENCES dealerships(dealer_id),
    dealer_group_id TEXT REFERENCES dealer_groups(dealer_group_id),
    manufacturer_id TEXT REFERENCES manufacturers(manufacturer_id),
    category_id TEXT REFERENCES equipment_categories(category_id),
    source_url TEXT NOT NULL,
    supporting_source_text TEXT NOT NULL,
    extraction_method TEXT NOT NULL,
    evidence_scope TEXT NOT NULL,
    verification_date TEXT,
    extracted_at TEXT NOT NULL,
    confidence_level TEXT NOT NULL,
    relationship_type TEXT,
    source_content_hash TEXT,
    linked_relationship_identifier TEXT,
    CHECK (dealer_id IS NOT NULL OR dealer_group_id IS NOT NULL)
);
CREATE INDEX IF NOT EXISTS idx_evidence_manufacturer
    ON extraction_evidence(manufacturer_id, evidence_scope);
CREATE INDEX IF NOT EXISTS idx_evidence_dealer
    ON extraction_evidence(dealer_id);

CREATE TABLE IF NOT EXISTS scraping_runs (
    scraping_run_id TEXT PRIMARY KEY,
    started_at TEXT NOT NULL,
    completed_at TEXT,
    run_scope TEXT NOT NULL,
    status TEXT NOT NULL,
    total_runtime_seconds REAL,
    http_requests INTEGER NOT NULL DEFAULT 0,
    unique_websites INTEGER NOT NULL DEFAULT 0,
    cache_hits INTEGER NOT NULL DEFAULT 0,
    successful_extractions INTEGER NOT NULL DEFAULT 0,
    failed_extractions INTEGER NOT NULL DEFAULT 0,
    notes TEXT
);

CREATE TABLE IF NOT EXISTS scraping_logs (
    scraping_log_id TEXT PRIMARY KEY,
    scraping_run_id TEXT NOT NULL REFERENCES scraping_runs(scraping_run_id),
    dealer_id TEXT REFERENCES dealerships(dealer_id),
    website TEXT,
    scraping_status TEXT NOT NULL,
    error_message TEXT,
    request_count INTEGER NOT NULL DEFAULT 0,
    runtime_seconds REAL,
    last_scraped_date TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS http_cache (
    cache_key TEXT PRIMARY KEY,
    requested_url TEXT NOT NULL,
    response_status INTEGER,
    response_headers_json TEXT,
    response_body BLOB,
    content_hash TEXT,
    fetched_at TEXT NOT NULL,
    expires_at TEXT
);

CREATE TABLE IF NOT EXISTS pilot_sample (
    pilot_id TEXT PRIMARY KEY,
    dealer_id TEXT NOT NULL REFERENCES dealerships(dealer_id),
    sample_stratum TEXT NOT NULL,
    sample_reason TEXT NOT NULL,
    validation_status TEXT NOT NULL,
    UNIQUE (dealer_id)
);
