-- K-SACCR portfolio database: one SQLite file per portfolio (#865).
-- Generated from docs/csv/contract.json by tools/portfolio_schema.py --write; do not edit by hand.
-- PRAGMA application_id = 1263747922;  -- 0x4B534352
-- PRAGMA user_version = 2;  -- the schema version
-- PRAGMA foreign_keys = ON;  -- on every connection
-- Contract version 7; Counterparties v2, NettingSets v3, Trades v1, BankNettingSets v1, BankTrades v1.
CREATE TABLE ksaccr_meta (
    name TEXT NOT NULL PRIMARY KEY CHECK (name <> ''),
    value TEXT NOT NULL
);

CREATE TABLE counterparties (
    position INTEGER NOT NULL UNIQUE CHECK (typeof(position) = 'integer' AND position > 0),
    record_key TEXT NOT NULL PRIMARY KEY CHECK (typeof(record_key) = 'text' AND record_key <> ''),
    "counterparty_id" TEXT NOT NULL DEFAULT '' CHECK (typeof("counterparty_id") = 'text' AND "counterparty_id" <> '' AND length("counterparty_id") <= 64 AND instr("counterparty_id", '|') = 0 AND instr("counterparty_id", '#') = 0),
    "counterparty_name" TEXT NOT NULL DEFAULT '' CHECK (typeof("counterparty_name") = 'text' AND "counterparty_name" <> '' AND length("counterparty_name") <= 500),
    "report_category" TEXT NOT NULL DEFAULT '' CHECK (typeof("report_category") = 'text' AND "report_category" IN ('', 'BANK', 'NBFI', 'CORPORATE', 'CCP', 'CLEARING_BROKER')),
    "intragroup" TEXT NOT NULL DEFAULT '' CHECK (typeof("intragroup") = 'text' AND "intragroup" IN ('', 'Y', 'N')),
    "investment_firm" TEXT NOT NULL DEFAULT '' CHECK (typeof("investment_firm") = 'text' AND "investment_firm" IN ('', 'Y', 'N')),
    "internal_ead_limit" TEXT NOT NULL DEFAULT '' CHECK (typeof("internal_ead_limit") = 'text' AND ("internal_ead_limit" = '' OR "internal_ead_limit" NOT GLOB '*[^0-9.eE+-]*')),
    "lei" TEXT NOT NULL DEFAULT '' CHECK (typeof("lei") = 'text' AND ("lei" = '' OR "lei" GLOB '[A-Z0-9][A-Z0-9][A-Z0-9][A-Z0-9][A-Z0-9][A-Z0-9][A-Z0-9][A-Z0-9][A-Z0-9][A-Z0-9][A-Z0-9][A-Z0-9][A-Z0-9][A-Z0-9][A-Z0-9][A-Z0-9][A-Z0-9][A-Z0-9][0-9][0-9]')),
    "national_code" TEXT NOT NULL DEFAULT '' CHECK (typeof("national_code") = 'text' AND length("national_code") <= 500),
    "country" TEXT NOT NULL DEFAULT '' CHECK (typeof("country") = 'text' AND ("country" = '' OR "country" GLOB '[A-Z][A-Z]')),
    "comment" TEXT NOT NULL DEFAULT '' CHECK (typeof("comment") = 'text' AND length("comment") <= 500),
    CHECK (record_key = upper("counterparty_id") OR "counterparty_id" GLOB '*[^ -~]*')
);

CREATE TABLE netting_sets (
    position INTEGER NOT NULL UNIQUE CHECK (typeof(position) = 'integer' AND position > 0),
    record_key TEXT NOT NULL PRIMARY KEY CHECK (typeof(record_key) = 'text' AND record_key <> '' AND record_key NOT IN ('TOTAL', 'TOTAL CRR', 'TOTAL BCBS')),
    counterparty_id_key TEXT REFERENCES counterparties (record_key),
    "netting_set_id" TEXT NOT NULL DEFAULT '' CHECK (typeof("netting_set_id") = 'text' AND "netting_set_id" <> '' AND length("netting_set_id") <= 64 AND instr("netting_set_id", '|') = 0 AND instr("netting_set_id", '#') = 0),
    "counterparty" TEXT NOT NULL DEFAULT '' CHECK (typeof("counterparty") = 'text' AND length("counterparty") <= 500),
    "margined" TEXT NOT NULL DEFAULT '' CHECK (typeof("margined") = 'text' AND "margined" IN ('', 'Y', 'N')),
    "clearing_role" TEXT NOT NULL DEFAULT '' CHECK (typeof("clearing_role") = 'text' AND "clearing_role" IN ('', 'N', 'CM', 'CLIENT', 'CCP', 'MULTI')),
    "remargin_period_business_days" TEXT NOT NULL DEFAULT '' CHECK (typeof("remargin_period_business_days") = 'text' AND ("remargin_period_business_days" = '' OR "remargin_period_business_days" NOT GLOB '*[^0-9-]*')),
    "large_or_illiquid" TEXT NOT NULL DEFAULT '' CHECK (typeof("large_or_illiquid") = 'text' AND "large_or_illiquid" IN ('', 'Y', 'N')),
    "margin_disputes" TEXT NOT NULL DEFAULT '' CHECK (typeof("margin_disputes") = 'text' AND "margin_disputes" IN ('', 'Y', 'N')),
    "mpor_override_business_days" TEXT NOT NULL DEFAULT '' CHECK (typeof("mpor_override_business_days") = 'text' AND ("mpor_override_business_days" = '' OR "mpor_override_business_days" NOT GLOB '*[^0-9-]*')),
    "variation_margin_net_amount" TEXT NOT NULL DEFAULT '' CHECK (typeof("variation_margin_net_amount") = 'text' AND ("variation_margin_net_amount" = '' OR "variation_margin_net_amount" NOT GLOB '*[^0-9.eE+-]*')),
    "independent_collateral_net_amount" TEXT NOT NULL DEFAULT '' CHECK (typeof("independent_collateral_net_amount") = 'text' AND ("independent_collateral_net_amount" = '' OR "independent_collateral_net_amount" NOT GLOB '*[^0-9.eE+-]*')),
    "threshold_amount" TEXT NOT NULL DEFAULT '' CHECK (typeof("threshold_amount") = 'text' AND ("threshold_amount" = '' OR "threshold_amount" NOT GLOB '*[^0-9.eE+-]*')),
    "minimum_transfer_amount" TEXT NOT NULL DEFAULT '' CHECK (typeof("minimum_transfer_amount") = 'text' AND ("minimum_transfer_amount" = '' OR "minimum_transfer_amount" NOT GLOB '*[^0-9.eE+-]*')),
    "alpha_factor" TEXT NOT NULL DEFAULT '' CHECK (typeof("alpha_factor") = 'text' AND ("alpha_factor" = '' OR "alpha_factor" NOT GLOB '*[^0-9.eE+-]*')),
    "regime_override" TEXT NOT NULL DEFAULT '' CHECK (typeof("regime_override") = 'text' AND "regime_override" IN ('', 'CRR', 'BCBS')),
    "margin_agreements" TEXT NOT NULL DEFAULT '' CHECK (typeof("margin_agreements") = 'text' AND "margin_agreements" IN ('', 'MIXED', 'SHARED')),
    "qccp" TEXT NOT NULL DEFAULT '' CHECK (typeof("qccp") = 'text' AND "qccp" IN ('', 'Y', 'N')),
    "ccp_retains_variation_margin" TEXT NOT NULL DEFAULT '' CHECK (typeof("ccp_retains_variation_margin") = 'text' AND "ccp_retains_variation_margin" IN ('', 'Y', 'N')),
    "counterparty_sector" TEXT NOT NULL DEFAULT '' CHECK (typeof("counterparty_sector") = 'text' AND "counterparty_sector" IN ('', 'CB', 'GG', 'CI', 'OFC', 'NFC', 'HH')),
    "counterparty_id" TEXT NOT NULL DEFAULT '' CHECK (typeof("counterparty_id") = 'text' AND length("counterparty_id") <= 64 AND instr("counterparty_id", '|') = 0 AND instr("counterparty_id", '#') = 0),
    CHECK (record_key = upper("netting_set_id") OR "netting_set_id" GLOB '*[^ -~]*'),
    CHECK (("counterparty_id" = '') = (counterparty_id_key IS NULL)),
    CHECK (counterparty_id_key IS NULL OR counterparty_id_key = upper("counterparty_id") OR "counterparty_id" GLOB '*[^ -~]*')
);

CREATE INDEX netting_sets_counterparty_id_key ON netting_sets (counterparty_id_key);

CREATE TABLE trades (
    position INTEGER NOT NULL UNIQUE CHECK (typeof(position) = 'integer' AND position > 0),
    record_key TEXT NOT NULL PRIMARY KEY CHECK (typeof(record_key) = 'text' AND record_key <> ''),
    netting_set_id_key TEXT NOT NULL REFERENCES netting_sets (record_key),
    "trade_id" TEXT NOT NULL DEFAULT '' CHECK (typeof("trade_id") = 'text' AND "trade_id" <> '' AND length("trade_id") <= 64 AND instr("trade_id", '|') = 0 AND instr("trade_id", '#') = 0),
    "netting_set_id" TEXT NOT NULL DEFAULT '' CHECK (typeof("netting_set_id") = 'text' AND "netting_set_id" <> '' AND length("netting_set_id") <= 64 AND instr("netting_set_id", '|') = 0 AND instr("netting_set_id", '#') = 0),
    "asset_class" TEXT NOT NULL DEFAULT '' CHECK (typeof("asset_class") = 'text' AND "asset_class" <> '' AND "asset_class" IN ('IR', 'FX', 'CR', 'EQ', 'CO', 'OT')),
    "sub_class" TEXT NOT NULL DEFAULT '' CHECK (typeof("sub_class") = 'text' AND length("sub_class") <= 64 AND instr("sub_class", '|') = 0 AND instr("sub_class", '#') = 0),
    "risk_factor" TEXT NOT NULL DEFAULT '' CHECK (typeof("risk_factor") = 'text' AND "risk_factor" <> '' AND length("risk_factor") <= 64 AND instr("risk_factor", '|') = 0 AND instr("risk_factor", '#') = 0),
    "instrument" TEXT NOT NULL DEFAULT '' CHECK (typeof("instrument") = 'text' AND "instrument" IN ('', 'Linear', 'Option', 'CDO')),
    "direction" TEXT NOT NULL DEFAULT '' CHECK (typeof("direction") = 'text' AND "direction" <> '' AND "direction" IN ('Long', 'Short')),
    "option_type" TEXT NOT NULL DEFAULT '' CHECK (typeof("option_type") = 'text' AND "option_type" IN ('', 'Call', 'Put')),
    "nature" TEXT NOT NULL DEFAULT '' CHECK (typeof("nature") = 'text' AND "nature" IN ('', 'Standard', 'Basis', 'Volatility')),
    "hedging_set_label" TEXT NOT NULL DEFAULT '' CHECK (typeof("hedging_set_label") = 'text' AND length("hedging_set_label") <= 64 AND instr("hedging_set_label", '|') = 0 AND instr("hedging_set_label", '#') = 0),
    "notional_amount" TEXT NOT NULL DEFAULT '' CHECK (typeof("notional_amount") = 'text' AND "notional_amount" <> '' AND ("notional_amount" NOT GLOB '*[^0-9.eE+-]*')),
    "notional_currency" TEXT NOT NULL DEFAULT '' CHECK (typeof("notional_currency") = 'text' AND ("notional_currency" = '' OR "notional_currency" GLOB '[A-Z][A-Z][A-Z]')),
    "market_value_amount" TEXT NOT NULL DEFAULT '' CHECK (typeof("market_value_amount") = 'text' AND "market_value_amount" <> '' AND ("market_value_amount" NOT GLOB '*[^0-9.eE+-]*')),
    "market_value_currency" TEXT NOT NULL DEFAULT '' CHECK (typeof("market_value_currency") = 'text' AND ("market_value_currency" = '' OR "market_value_currency" GLOB '[A-Z][A-Z][A-Z]')),
    "start_date" TEXT NOT NULL DEFAULT '' CHECK (typeof("start_date") = 'text' AND ("start_date" = '' OR ("start_date" GLOB '[0-9][0-9][0-9][0-9]-[0-9][0-9]-[0-9][0-9]' AND "start_date" BETWEEN '1950-01-01' AND '2200-12-31'))),
    "end_date" TEXT NOT NULL DEFAULT '' CHECK (typeof("end_date") = 'text' AND ("end_date" = '' OR ("end_date" GLOB '[0-9][0-9][0-9][0-9]-[0-9][0-9]-[0-9][0-9]' AND "end_date" BETWEEN '1950-01-01' AND '2200-12-31'))),
    "maturity_date" TEXT NOT NULL DEFAULT '' CHECK (typeof("maturity_date") = 'text' AND ("maturity_date" = '' OR ("maturity_date" GLOB '[0-9][0-9][0-9][0-9]-[0-9][0-9]-[0-9][0-9]' AND "maturity_date" BETWEEN '1950-01-01' AND '2200-12-31'))),
    "option_expiry_date" TEXT NOT NULL DEFAULT '' CHECK (typeof("option_expiry_date") = 'text' AND ("option_expiry_date" = '' OR ("option_expiry_date" GLOB '[0-9][0-9][0-9][0-9]-[0-9][0-9]-[0-9][0-9]' AND "option_expiry_date" BETWEEN '1950-01-01' AND '2200-12-31'))),
    "underlying_price" TEXT NOT NULL DEFAULT '' CHECK (typeof("underlying_price") = 'text' AND ("underlying_price" = '' OR "underlying_price" NOT GLOB '*[^0-9.eE+-]*')),
    "strike_price" TEXT NOT NULL DEFAULT '' CHECK (typeof("strike_price") = 'text' AND ("strike_price" = '' OR "strike_price" NOT GLOB '*[^0-9.eE+-]*')),
    "lambda_price" TEXT NOT NULL DEFAULT '' CHECK (typeof("lambda_price") = 'text' AND ("lambda_price" = '' OR "lambda_price" NOT GLOB '*[^0-9.eE+-]*')),
    "attachment_rate" TEXT NOT NULL DEFAULT '' CHECK (typeof("attachment_rate") = 'text' AND ("attachment_rate" = '' OR "attachment_rate" NOT GLOB '*[^0-9.eE+-]*')),
    "detachment_rate" TEXT NOT NULL DEFAULT '' CHECK (typeof("detachment_rate") = 'text' AND ("detachment_rate" = '' OR "detachment_rate" NOT GLOB '*[^0-9.eE+-]*')),
    "economic_trade_id" TEXT NOT NULL DEFAULT '' CHECK (typeof("economic_trade_id") = 'text' AND length("economic_trade_id") <= 64 AND instr("economic_trade_id", '|') = 0 AND instr("economic_trade_id", '#') = 0),
    "mtm_leg" TEXT NOT NULL DEFAULT '' CHECK (typeof("mtm_leg") = 'text' AND "mtm_leg" IN ('', 'Y', 'N')),
    "settlement_type" TEXT NOT NULL DEFAULT '' CHECK (typeof("settlement_type") = 'text' AND "settlement_type" IN ('', 'N', 'STM')),
    "next_reset_date" TEXT NOT NULL DEFAULT '' CHECK (typeof("next_reset_date") = 'text' AND ("next_reset_date" = '' OR ("next_reset_date" GLOB '[0-9][0-9][0-9][0-9]-[0-9][0-9]-[0-9][0-9]' AND "next_reset_date" BETWEEN '1950-01-01' AND '2200-12-31'))),
    "comment" TEXT NOT NULL DEFAULT '' CHECK (typeof("comment") = 'text' AND length("comment") <= 500),
    CHECK (record_key = upper("trade_id") OR "trade_id" GLOB '*[^ -~]*'),
    CHECK (("netting_set_id" = '') = (netting_set_id_key IS NULL)),
    CHECK (netting_set_id_key IS NULL OR netting_set_id_key = upper("netting_set_id") OR "netting_set_id" GLOB '*[^ -~]*')
);

CREATE INDEX trades_netting_set_id_key ON trades (netting_set_id_key);

CREATE TABLE bank_netting_sets (
    position INTEGER NOT NULL UNIQUE CHECK (typeof(position) = 'integer' AND position > 0),
    record_key TEXT NOT NULL PRIMARY KEY CHECK (typeof(record_key) = 'text' AND record_key <> ''),
    "netting_set_id" TEXT NOT NULL DEFAULT '' CHECK (typeof("netting_set_id") = 'text' AND "netting_set_id" <> '' AND length("netting_set_id") <= 64 AND instr("netting_set_id", '|') = 0 AND instr("netting_set_id", '#') = 0),
    "regime" TEXT NOT NULL DEFAULT '' CHECK (typeof("regime") = 'text' AND "regime" <> '' AND "regime" IN ('BCBS', 'CRR')),
    "ead" TEXT NOT NULL DEFAULT '' CHECK (typeof("ead") = 'text' AND ("ead" = '' OR "ead" NOT GLOB '*[^0-9.eE+-]*')),
    "rc" TEXT NOT NULL DEFAULT '' CHECK (typeof("rc") = 'text' AND ("rc" = '' OR "rc" NOT GLOB '*[^0-9.eE+-]*')),
    "pfe" TEXT NOT NULL DEFAULT '' CHECK (typeof("pfe") = 'text' AND ("pfe" = '' OR "pfe" NOT GLOB '*[^0-9.eE+-]*')),
    "addon_aggregate" TEXT NOT NULL DEFAULT '' CHECK (typeof("addon_aggregate") = 'text' AND ("addon_aggregate" = '' OR "addon_aggregate" NOT GLOB '*[^0-9.eE+-]*')),
    "addon_ir" TEXT NOT NULL DEFAULT '' CHECK (typeof("addon_ir") = 'text' AND ("addon_ir" = '' OR "addon_ir" NOT GLOB '*[^0-9.eE+-]*')),
    "addon_fx" TEXT NOT NULL DEFAULT '' CHECK (typeof("addon_fx") = 'text' AND ("addon_fx" = '' OR "addon_fx" NOT GLOB '*[^0-9.eE+-]*')),
    "addon_cr" TEXT NOT NULL DEFAULT '' CHECK (typeof("addon_cr") = 'text' AND ("addon_cr" = '' OR "addon_cr" NOT GLOB '*[^0-9.eE+-]*')),
    "addon_eq" TEXT NOT NULL DEFAULT '' CHECK (typeof("addon_eq") = 'text' AND ("addon_eq" = '' OR "addon_eq" NOT GLOB '*[^0-9.eE+-]*')),
    "addon_co" TEXT NOT NULL DEFAULT '' CHECK (typeof("addon_co") = 'text' AND ("addon_co" = '' OR "addon_co" NOT GLOB '*[^0-9.eE+-]*')),
    "addon_ot" TEXT NOT NULL DEFAULT '' CHECK (typeof("addon_ot") = 'text' AND ("addon_ot" = '' OR "addon_ot" NOT GLOB '*[^0-9.eE+-]*')),
    "multiplier" TEXT NOT NULL DEFAULT '' CHECK (typeof("multiplier") = 'text' AND ("multiplier" = '' OR "multiplier" NOT GLOB '*[^0-9.eE+-]*')),
    "comment" TEXT NOT NULL DEFAULT '' CHECK (typeof("comment") = 'text' AND length("comment") <= 500),
    CHECK (record_key = upper("netting_set_id") OR "netting_set_id" GLOB '*[^ -~]*')
);

CREATE TABLE bank_trades (
    position INTEGER NOT NULL UNIQUE CHECK (typeof(position) = 'integer' AND position > 0),
    record_key TEXT NOT NULL PRIMARY KEY CHECK (typeof(record_key) = 'text' AND record_key <> ''),
    "trade_id" TEXT NOT NULL DEFAULT '' CHECK (typeof("trade_id") = 'text' AND "trade_id" <> '' AND length("trade_id") <= 64 AND instr("trade_id", '|') = 0 AND instr("trade_id", '#') = 0),
    "notional" TEXT NOT NULL DEFAULT '' CHECK (typeof("notional") = 'text' AND ("notional" = '' OR "notional" NOT GLOB '*[^0-9.eE+-]*')),
    "mtm" TEXT NOT NULL DEFAULT '' CHECK (typeof("mtm") = 'text' AND ("mtm" = '' OR "mtm" NOT GLOB '*[^0-9.eE+-]*')),
    "maturity" TEXT NOT NULL DEFAULT '' CHECK (typeof("maturity") = 'text' AND ("maturity" = '' OR "maturity" NOT GLOB '*[^0-9.eE+-]*')),
    "supervisory_duration" TEXT NOT NULL DEFAULT '' CHECK (typeof("supervisory_duration") = 'text' AND ("supervisory_duration" = '' OR "supervisory_duration" NOT GLOB '*[^0-9.eE+-]*')),
    "adjusted_notional" TEXT NOT NULL DEFAULT '' CHECK (typeof("adjusted_notional") = 'text' AND ("adjusted_notional" = '' OR "adjusted_notional" NOT GLOB '*[^0-9.eE+-]*')),
    "supervisory_delta" TEXT NOT NULL DEFAULT '' CHECK (typeof("supervisory_delta") = 'text' AND ("supervisory_delta" = '' OR "supervisory_delta" NOT GLOB '*[^0-9.eE+-]*')),
    "mf_unmargined" TEXT NOT NULL DEFAULT '' CHECK (typeof("mf_unmargined") = 'text' AND ("mf_unmargined" = '' OR "mf_unmargined" NOT GLOB '*[^0-9.eE+-]*')),
    "mf_margined" TEXT NOT NULL DEFAULT '' CHECK (typeof("mf_margined") = 'text' AND ("mf_margined" = '' OR "mf_margined" NOT GLOB '*[^0-9.eE+-]*')),
    "effective_notional_unmargined" TEXT NOT NULL DEFAULT '' CHECK (typeof("effective_notional_unmargined") = 'text' AND ("effective_notional_unmargined" = '' OR "effective_notional_unmargined" NOT GLOB '*[^0-9.eE+-]*')),
    "effective_notional_margined" TEXT NOT NULL DEFAULT '' CHECK (typeof("effective_notional_margined") = 'text' AND ("effective_notional_margined" = '' OR "effective_notional_margined" NOT GLOB '*[^0-9.eE+-]*')),
    "standalone_addon" TEXT NOT NULL DEFAULT '' CHECK (typeof("standalone_addon") = 'text' AND ("standalone_addon" = '' OR "standalone_addon" NOT GLOB '*[^0-9.eE+-]*')),
    "comment" TEXT NOT NULL DEFAULT '' CHECK (typeof("comment") = 'text' AND length("comment") <= 500),
    CHECK (record_key = upper("trade_id") OR "trade_id" GLOB '*[^ -~]*')
);

CREATE TABLE runs (
    run_id TEXT NOT NULL PRIMARY KEY CHECK (typeof(run_id) = 'text' AND run_id <> ''),
    state TEXT NOT NULL CHECK (state IN ('DONE', 'FAILED', 'CANCELLED')),
    started TEXT NOT NULL CHECK (started <> ''),
    finished TEXT NOT NULL DEFAULT '',
    engine TEXT NOT NULL DEFAULT '',
    engine_version TEXT NOT NULL DEFAULT '',
    fingerprint TEXT NOT NULL DEFAULT '',
    error_code TEXT NOT NULL DEFAULT '',
    document BLOB NOT NULL CHECK (typeof(document) = 'blob')
);

CREATE TABLE run_inputs (
    run_id TEXT NOT NULL REFERENCES runs (run_id) ON DELETE CASCADE,
    kind TEXT NOT NULL CHECK (kind IN ('NettingSets', 'Trades', 'Counterparties', 'BankNettingSets', 'BankTrades')),
    name TEXT NOT NULL CHECK (name <> ''),
    size INTEGER NOT NULL CHECK (typeof(size) = 'integer' AND size >= 0),
    sha256 TEXT NOT NULL CHECK (length(sha256) = 64 AND sha256 NOT GLOB '*[^0-9a-f]*'),
    PRIMARY KEY (run_id, kind)
);

CREATE TABLE history (
    kind TEXT NOT NULL PRIMARY KEY CHECK (kind IN ('RunHistory', 'ResultsHistory')),
    document TEXT NOT NULL CHECK (typeof(document) = 'text'),
    changed TEXT NOT NULL CHECK (changed <> '')
);

CREATE TABLE run_parameters (
    run_id TEXT NOT NULL REFERENCES runs (run_id) ON DELETE CASCADE,
    source TEXT NOT NULL CHECK (source IN ('setting', 'request', 'used')),
    code TEXT NOT NULL CHECK (code <> ''),
    value TEXT NOT NULL,
    PRIMARY KEY (run_id, source, code)
);
