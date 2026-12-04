PRAGMA foreign_keys = ON;

CREATE TABLE IF NOT EXISTS valuation_runs (
	run_id TEXT PRIMARY KEY,
	run_timestamp TEXT NOT NULL,
	valuation_date TEXT NOT NULL,
	triggered_by TEXT NOT NULL,
	status TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS desk_positions (
	run_id TEXT NOT NULL,
	position_id TEXT NOT NULL,
	book_id TEXT NOT NULL,
	desk_name TEXT NOT NULL,
	asset_class TEXT NOT NULL,
	fair_value_level TEXT NOT NULL,
	instrument_id TEXT NOT NULL,
	currency TEXT NOT NULL,
	notional TEXT NOT NULL,
	desk_price TEXT NOT NULL,
	valuation_date TEXT NOT NULL,
	PRIMARY KEY (run_id, position_id),
	FOREIGN KEY (run_id) REFERENCES valuation_runs (run_id)
);

CREATE TABLE IF NOT EXISTS market_quotes (
	instrument_id TEXT NOT NULL,
	quote_timestamp TEXT NOT NULL,
	bid_price TEXT NOT NULL,
	mid_price TEXT NOT NULL,
	ask_price TEXT NOT NULL,
	fx_rate_to_usd TEXT NOT NULL,
	source TEXT NOT NULL,
	PRIMARY KEY (instrument_id, quote_timestamp)
);

CREATE TABLE IF NOT EXISTS tolerance_rules (
	asset_class TEXT NOT NULL,
	fair_value_level TEXT NOT NULL,
	green_bps TEXT NOT NULL,
	amber_bps TEXT NOT NULL,
	max_quote_age_hours INTEGER NOT NULL,
	stale_penalty_bps TEXT NOT NULL,
	level3_model_bps TEXT NOT NULL,
	PRIMARY KEY (asset_class, fair_value_level)
);

CREATE TABLE IF NOT EXISTS valuation_results (
	run_id TEXT NOT NULL,
	position_id TEXT NOT NULL,
	mtm_desk_usd TEXT NOT NULL,
	mtm_ind_usd TEXT NOT NULL,
	ipv_price_diff TEXT NOT NULL,
	ipv_pnl_diff_usd TEXT NOT NULL,
	ipv_diff_bps TEXT NOT NULL,
	bid_offer_fva_usd TEXT NOT NULL,
	stale_pva_usd TEXT NOT NULL,
	model_pva_usd TEXT NOT NULL,
	total_adjustment_usd TEXT NOT NULL,
	rag_status TEXT NOT NULL,
	exception_reason TEXT,
	PRIMARY KEY (run_id, position_id),
	FOREIGN KEY (run_id) REFERENCES valuation_runs (run_id),
	FOREIGN KEY (run_id, position_id)
		REFERENCES desk_positions (run_id, position_id)
);

CREATE TABLE IF NOT EXISTS audit_log (
	log_id INTEGER PRIMARY KEY AUTOINCREMENT,
	run_id TEXT NOT NULL,
	event_timestamp TEXT NOT NULL,
	actor TEXT NOT NULL,
	action TEXT NOT NULL,
	details TEXT NOT NULL,
	FOREIGN KEY (run_id) REFERENCES valuation_runs (run_id)
);

CREATE TRIGGER IF NOT EXISTS trg_audit_no_update
BEFORE UPDATE ON audit_log
BEGIN
	SELECT RAISE(ABORT, 'Audit log is immutable');
END;

CREATE TRIGGER IF NOT EXISTS trg_audit_no_delete
BEFORE DELETE ON audit_log
BEGIN
	SELECT RAISE(ABORT, 'Audit log is immutable');
END;