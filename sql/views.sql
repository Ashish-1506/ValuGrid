-- decimal_sum and decimal_add are registered by valugrid.db connections to
-- preserve exact Decimal aggregation for TEXT-backed financial values.
CREATE VIEW IF NOT EXISTS vw_desk_summary AS
SELECT
	vr.run_id AS run_id,
	dp.desk_name AS desk_name,
	COUNT(*) AS position_count,
	decimal_sum(vr.mtm_desk_usd) AS total_desk_mtm_usd,
	decimal_sum(vr.mtm_ind_usd) AS total_independent_mtm_usd,
	decimal_sum(vr.ipv_pnl_diff_usd) AS net_ipv_pnl_diff_usd,
	decimal_sum(vr.bid_offer_fva_usd) AS total_bid_offer_fva_usd,
	decimal_sum(decimal_add(vr.stale_pva_usd, vr.model_pva_usd)) AS total_pva_usd,
	decimal_sum(vr.total_adjustment_usd) AS total_valuation_adjustments_usd,
	SUM(CASE WHEN vr.rag_status = 'GREEN' THEN 1 ELSE 0 END) AS green_count,
	SUM(CASE WHEN vr.rag_status = 'AMBER' THEN 1 ELSE 0 END) AS amber_count,
	SUM(CASE WHEN vr.rag_status = 'RED' THEN 1 ELSE 0 END) AS red_count
FROM valuation_results AS vr
JOIN desk_positions AS dp
	ON dp.run_id = vr.run_id AND dp.position_id = vr.position_id
GROUP BY vr.run_id, dp.desk_name;

CREATE VIEW IF NOT EXISTS vw_red_amber_exceptions AS
SELECT
	vr.run_id,
	vr.position_id,
	dp.book_id,
	dp.desk_name,
	dp.asset_class,
	dp.fair_value_level,
	dp.instrument_id,
	vr.mtm_desk_usd,
	vr.mtm_ind_usd,
	vr.ipv_price_diff,
	vr.ipv_pnl_diff_usd,
	vr.ipv_diff_bps,
	vr.bid_offer_fva_usd,
	vr.stale_pva_usd,
	vr.model_pva_usd,
	vr.total_adjustment_usd,
	vr.rag_status,
	vr.exception_reason
FROM valuation_results AS vr
JOIN desk_positions AS dp
	ON dp.run_id = vr.run_id AND dp.position_id = vr.position_id
WHERE vr.rag_status IN ('RED', 'AMBER')
ORDER BY ABS(vr.ipv_pnl_diff_usd) DESC;