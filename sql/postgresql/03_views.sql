-- Riverstone Capital Request Tracker: analysis views (PostgreSQL)
-- Each view answers one business question from docs/world-design.md.
-- Power BI reads the base tables. These views are for analysts who work in SQL.

-- 1. Where are the requests in the pipeline, by season?
CREATE OR REPLACE VIEW riverstone.v_pipeline_by_status AS
SELECT season,
       status,
       COUNT(*)                         AS requests,
       SUM(total_cost)                  AS total_ask,
       ROUND(AVG(vetting_pct), 3)       AS avg_vetting_pct,
       SUM(CASE WHEN sla_status = 'Overdue' THEN 1 ELSE 0 END) AS overdue
FROM riverstone.requests
GROUP BY season, status;

-- 2. Which support team is the bottleneck?
CREATE OR REPLACE VIEW riverstone.v_team_turnaround AS
SELECT a.team,
       t.target_business_days,
       COUNT(*) FILTER (WHERE a.response <> 'Pending')                     AS answers,
       COUNT(*) FILTER (WHERE a.response = 'Pending')                      AS outstanding,
       ROUND(AVG(a.turnaround_business_days), 1)                           AS avg_turnaround_days,
       ROUND(AVG(CASE WHEN a.within_target = 'Yes' THEN 1.0
                      WHEN a.within_target = 'No' THEN 0.0 END), 3)       AS pct_within_target,
       COUNT(*) FILTER (WHERE a.response = 'Reject')                       AS rejections
FROM riverstone.approvals a
JOIN riverstone.support_teams t ON t.team = a.team
GROUP BY a.team, t.target_business_days;

-- 3. How much was asked and funded, by season and funding source?
CREATE OR REPLACE VIEW riverstone.v_funding_by_source AS
SELECT season,
       funding_source,
       COUNT(*)                                                     AS requests,
       SUM(amount_requested)                                        AS asked,
       SUM(amount_allocated)                                        AS funded,
       ROUND(SUM(amount_allocated) / NULLIF(SUM(amount_requested), 0), 3) AS pct_funded,
       COUNT(*) FILTER (WHERE decision = 'Deferred')                AS deferred
FROM riverstone.funding_decisions
GROUP BY season, funding_source;

-- 4. How long does each procurement step take?
CREATE OR REPLACE VIEW riverstone.v_procurement_cycle_times AS
SELECT season,
       COUNT(*)                                          AS funded_requests,
       ROUND(AVG(po_date - funding_date), 1)             AS avg_days_funding_to_po,
       ROUND(AVG(delivered_date - po_date), 1)           AS avg_days_po_to_delivery,
       ROUND(AVG(paid_date - invoice_date), 1)           AS avg_days_invoice_to_paid,
       COUNT(*) FILTER (WHERE eta_slipped = 'Yes')       AS eta_slipped,
       COUNT(*) FILTER (WHERE three_way_match LIKE 'Fail%') AS match_failures
FROM riverstone.procurement
GROUP BY season;

-- 5. How much did the office save, and where did the savings come from?
CREATE OR REPLACE VIEW riverstone.v_savings AS
SELECT season,
       SUM(baseline_amount)                                             AS baseline,
       SUM(po_amount)                                                   AS po_total,
       SUM(negotiated_discount)                                         AS negotiated_discount,
       SUM(trade_in_credit)                                             AS trade_in_credit,
       SUM(bundling_discount)                                           AS bundling_discount,
       SUM(overrun)                                                     AS overrun,
       SUM(COALESCE(negotiated_discount, 0) + COALESCE(trade_in_credit, 0)
           + COALESCE(bundling_discount, 0) - COALESCE(overrun, 0))     AS net_savings
FROM riverstone.procurement
WHERE po_date IS NOT NULL
GROUP BY season;

-- 6. Is each coordinator over capacity this season?
CREATE OR REPLACE VIEW riverstone.v_coordinator_workload AS
SELECT r.season,
       r.coordinator,
       COUNT(*)                     AS requests,
       SUM(r.effort_hours)          AS effort_hours,
       MAX(p.season_capacity_hours) AS capacity_hours,
       ROUND(SUM(r.effort_hours)::NUMERIC / NULLIF(MAX(p.season_capacity_hours), 0), 3) AS load_pct
FROM riverstone.requests r
JOIN riverstone.people p ON p.person = r.coordinator
GROUP BY r.season, r.coordinator;

-- 7. Do Biomed's high-risk suggestions become requests?
CREATE OR REPLACE VIEW riverstone.v_biomed_conversion AS
SELECT list_season,
       program,
       COUNT(*) FILTER (WHERE recommended = 'Yes')                                   AS recommended,
       COUNT(*) FILTER (WHERE pm_decision IN ('Request submitted', 'Added to existing request')) AS converted,
       ROUND(COUNT(*) FILTER (WHERE pm_decision IN ('Request submitted', 'Added to existing request'))::NUMERIC
             / NULLIF(COUNT(*) FILTER (WHERE recommended = 'Yes'), 0), 3)            AS conversion_rate,
       ROUND(AVG(age_years), 1)                                                      AS avg_age_years
FROM riverstone.biomed_risk_list
GROUP BY list_season, program;

-- 8. Which requests carried forward, and how many times?
CREATE OR REPLACE VIEW riverstone.v_carry_forwards AS
SELECT request_id, season, title, program, carry_forward_count, carried_from_id, status, funding_status
FROM riverstone.requests
WHERE stream = 'Carry-forward';
