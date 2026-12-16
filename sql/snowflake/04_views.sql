-- Riverstone Capital Request Tracker: analysis views (Snowflake)
-- The same business questions as sql/postgresql/03_views.sql, in Snowflake SQL.

USE ROLE RIVERSTONE_LOADER;
USE WAREHOUSE RIVERSTONE_WH;
USE SCHEMA RIVERSTONE.CAPITAL;

-- 1. Where are the requests in the pipeline, by season?
CREATE OR REPLACE VIEW V_PIPELINE_BY_STATUS AS
SELECT season, status,
       COUNT(*)                          AS requests,
       SUM(total_cost)                   AS total_ask,
       ROUND(AVG(vetting_pct), 3)        AS avg_vetting_pct,
       COUNT_IF(sla_status = 'Overdue')  AS overdue
FROM REQUESTS
GROUP BY season, status;

-- 2. Which support team is the bottleneck?
CREATE OR REPLACE VIEW V_TEAM_TURNAROUND AS
SELECT a.team, t.target_business_days,
       COUNT_IF(a.response <> 'Pending')          AS answers,
       COUNT_IF(a.response = 'Pending')           AS outstanding,
       ROUND(AVG(a.turnaround_business_days), 1)  AS avg_turnaround_days,
       ROUND(AVG(IFF(a.within_target = 'Yes', 1, IFF(a.within_target = 'No', 0, NULL))), 3) AS pct_within_target,
       COUNT_IF(a.response = 'Reject')            AS rejections
FROM APPROVALS a
JOIN SUPPORT_TEAMS t ON t.team = a.team
GROUP BY a.team, t.target_business_days;

-- 3. How much was asked and funded, by season and funding source?
CREATE OR REPLACE VIEW V_FUNDING_BY_SOURCE AS
SELECT season, funding_source,
       COUNT(*)                AS requests,
       SUM(amount_requested)   AS asked,
       SUM(amount_allocated)   AS funded,
       ROUND(DIV0(SUM(amount_allocated), SUM(amount_requested)), 3) AS pct_funded,
       COUNT_IF(decision = 'Deferred') AS deferred
FROM FUNDING_DECISIONS
GROUP BY season, funding_source;

-- 4. How long does each procurement step take?
CREATE OR REPLACE VIEW V_PROCUREMENT_CYCLE_TIMES AS
SELECT season,
       COUNT(*)                                                AS funded_requests,
       ROUND(AVG(DATEDIFF('day', funding_date, po_date)), 1)   AS avg_days_funding_to_po,
       ROUND(AVG(DATEDIFF('day', po_date, delivered_date)), 1) AS avg_days_po_to_delivery,
       ROUND(AVG(DATEDIFF('day', invoice_date, paid_date)), 1) AS avg_days_invoice_to_paid,
       COUNT_IF(eta_slipped = 'Yes')                           AS eta_slipped,
       COUNT_IF(three_way_match LIKE 'Fail%')                  AS match_failures
FROM PROCUREMENT
GROUP BY season;

-- 5. How much did the office save, and where did the savings come from?
CREATE OR REPLACE VIEW V_SAVINGS AS
SELECT season,
       SUM(baseline_amount) AS baseline, SUM(po_amount) AS po_total,
       SUM(negotiated_discount) AS negotiated_discount, SUM(trade_in_credit) AS trade_in_credit,
       SUM(bundling_discount) AS bundling_discount, SUM(overrun) AS overrun,
       SUM(ZEROIFNULL(negotiated_discount) + ZEROIFNULL(trade_in_credit)
           + ZEROIFNULL(bundling_discount) - ZEROIFNULL(overrun)) AS net_savings
FROM PROCUREMENT
WHERE po_date IS NOT NULL
GROUP BY season;

-- 6. Is each coordinator over capacity this season?
CREATE OR REPLACE VIEW V_COORDINATOR_WORKLOAD AS
SELECT r.season, r.coordinator,
       COUNT(*) AS requests, SUM(r.effort_hours) AS effort_hours,
       MAX(p.season_capacity_hours) AS capacity_hours,
       ROUND(DIV0(SUM(r.effort_hours), MAX(p.season_capacity_hours)), 3) AS load_pct
FROM REQUESTS r
JOIN PEOPLE p ON p.person = r.coordinator
GROUP BY r.season, r.coordinator;

-- 7. Do Biomed's high-risk suggestions become requests?
CREATE OR REPLACE VIEW V_BIOMED_CONVERSION AS
SELECT list_season, program,
       COUNT_IF(recommended = 'Yes') AS recommended,
       COUNT_IF(pm_decision IN ('Request submitted', 'Added to existing request')) AS converted,
       ROUND(DIV0(COUNT_IF(pm_decision IN ('Request submitted', 'Added to existing request')),
                  COUNT_IF(recommended = 'Yes')), 3) AS conversion_rate,
       ROUND(AVG(age_years), 1) AS avg_age_years
FROM BIOMED_RISK_LIST
GROUP BY list_season, program;

-- 8. Which requests carried forward, and how many times?
CREATE OR REPLACE VIEW V_CARRY_FORWARDS AS
SELECT request_id, season, title, program, carry_forward_count, carried_from_id, status, funding_status
FROM REQUESTS
WHERE stream = 'Carry-forward';
