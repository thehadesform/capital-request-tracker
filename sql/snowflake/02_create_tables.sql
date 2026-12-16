-- Riverstone Capital Request Tracker: Snowflake tables
-- Run 01_setup.sql first. All data is fictional.

USE ROLE RIVERSTONE_LOADER;
USE WAREHOUSE RIVERSTONE_WH;
USE SCHEMA RIVERSTONE.CAPITAL;

-- Snowflake records primary and foreign keys but does not enforce them.

CREATE OR REPLACE TABLE RIVERSTONE.CAPITAL.sites (
    site_code                    VARCHAR,
    site_name                    VARCHAR,
    site_type                    VARCHAR,
    PRIMARY KEY (site_code)
);

CREATE OR REPLACE TABLE RIVERSTONE.CAPITAL.programs (
    program                      VARCHAR,
    program_manager              VARCHAR,
    coordinator                  VARCHAR,
    PRIMARY KEY (program)
);

CREATE OR REPLACE TABLE RIVERSTONE.CAPITAL.departments (
    department                   VARCHAR,
    program                      VARCHAR,
    PRIMARY KEY (department),
    FOREIGN KEY (program) REFERENCES RIVERSTONE.CAPITAL.programs (program)
);

CREATE OR REPLACE TABLE RIVERSTONE.CAPITAL.people (
    person                       VARCHAR,
    role                         VARCHAR,
    weekly_request_hours         INTEGER,
    season_capacity_hours        INTEGER,
    PRIMARY KEY (person)
);

CREATE OR REPLACE TABLE RIVERSTONE.CAPITAL.support_teams (
    team                         VARCHAR,
    checks                       VARCHAR,
    target_business_days         INTEGER,
    applies_to                   VARCHAR,
    PRIMARY KEY (team)
);

CREATE OR REPLACE TABLE RIVERSTONE.CAPITAL.funding_sources (
    funding_source               VARCHAR,
    source_type                  VARCHAR,
    guaranteed                   VARCHAR,
    spend_by_march_31            VARCHAR,
    rule                         VARCHAR,
    envelope_fy2024_25           NUMERIC(14,2),
    envelope_fy2025_26           NUMERIC(14,2),
    envelope_fy2026_27           NUMERIC(14,2),
    PRIMARY KEY (funding_source)
);

CREATE OR REPLACE TABLE RIVERSTONE.CAPITAL.vendors (
    vendor                       VARCHAR,
    country                      VARCHAR,
    contract_status              VARCHAR,
    PRIMARY KEY (vendor)
);

CREATE OR REPLACE TABLE RIVERSTONE.CAPITAL.requests (
    request_id                   VARCHAR,
    season                       VARCHAR,
    season_index                 INTEGER,
    stream                       VARCHAR,
    title                        VARCHAR,
    site_code                    VARCHAR,
    building                     VARCHAR,
    department                   VARCHAR,
    program                      VARCHAR,
    device_type                  VARCHAR,
    vendor                       VARCHAR,
    need_type                    VARCHAR,
    category                     VARCHAR,
    quantity                     INTEGER,
    unit_price                   NUMERIC(14,2),
    equipment_cost               NUMERIC(14,2),
    it_cost                      NUMERIC(14,2),
    facilities_cost              NUMERIC(14,2),
    service_agreement_cost       NUMERIC(14,2),
    service_years                INTEGER,
    contingency                  NUMERIC(14,2),
    total_cost                   NUMERIC(14,2),
    annual_opex                  NUMERIC(14,2),
    opex_type                    VARCHAR,
    year1_consumables            VARCHAR,
    is_imaging                   VARCHAR,
    it_path                      VARCHAR,
    facilities_path              VARCHAR,
    trial_type                   VARCHAR,
    trial_status                 VARCHAR,
    shared_fleet                 VARCHAR,
    fast_track                   VARCHAR,
    has_final_quote              VARCHAR,
    requestor                    VARCHAR,
    program_manager              VARCHAR,
    coordinator                  VARCHAR,
    submitted_date               DATE,
    status                       VARCHAR,
    status_date                  DATE,
    approved_date                DATE,
    hold_reason                  VARCHAR,
    days_open                    INTEGER,
    days_in_status               INTEGER,
    vetting_pct                  NUMERIC(6,4),
    support_approvals            INTEGER,
    sla_status                   VARCHAR,
    late_in_stage                VARCHAR,
    priority_rank                INTEGER,
    program_rank                 INTEGER,
    prioritization_outcome       VARCHAR,
    funding_status               VARCHAR,
    funding_source               VARCHAR,
    funded_amount                NUMERIC(14,2),
    deferral_reason              VARCHAR,
    procurement_stage            VARCHAR,
    carried_from_id              VARCHAR,
    carry_forward_count          INTEGER,
    biomed_asset_id              VARCHAR,
    effort_hours                 INTEGER,
    PRIMARY KEY (request_id),
    FOREIGN KEY (site_code) REFERENCES RIVERSTONE.CAPITAL.sites (site_code),
    FOREIGN KEY (department) REFERENCES RIVERSTONE.CAPITAL.departments (department),
    FOREIGN KEY (program) REFERENCES RIVERSTONE.CAPITAL.programs (program),
    FOREIGN KEY (coordinator) REFERENCES RIVERSTONE.CAPITAL.people (person),
    FOREIGN KEY (vendor) REFERENCES RIVERSTONE.CAPITAL.vendors (vendor)
);

CREATE OR REPLACE TABLE RIVERSTONE.CAPITAL.stage_history (
    request_id                   VARCHAR,
    step                         INTEGER,
    from_status                  VARCHAR,
    to_status                    VARCHAR,
    changed_at                   TIMESTAMP_NTZ,
    changed_by_type              VARCHAR,
    changed_by                   VARCHAR,
    action                       VARCHAR,
    days_in_from_status          NUMERIC(8,1),
    PRIMARY KEY (request_id, step),
    FOREIGN KEY (request_id) REFERENCES RIVERSTONE.CAPITAL.requests (request_id)
);

CREATE OR REPLACE TABLE RIVERSTONE.CAPITAL.approvals (
    request_id                   VARCHAR,
    team                         VARCHAR,
    requested_date               DATE,
    response_date                DATE,
    response                     VARCHAR,
    target_business_days         INTEGER,
    turnaround_business_days     INTEGER,
    within_target                VARCHAR,
    PRIMARY KEY (request_id, team),
    FOREIGN KEY (request_id) REFERENCES RIVERSTONE.CAPITAL.requests (request_id),
    FOREIGN KEY (team) REFERENCES RIVERSTONE.CAPITAL.support_teams (team)
);

CREATE OR REPLACE TABLE RIVERSTONE.CAPITAL.checklist (
    request_id                   VARCHAR,
    vendor_docs_received         INTEGER,
    vendor_docs_required         INTEGER,
    year1_consumables            VARCHAR,
    opex_type                    VARCHAR,
    reviewed_by_lead_date        DATE,
    signed_by_director_date      DATE,
    PRIMARY KEY (request_id),
    FOREIGN KEY (request_id) REFERENCES RIVERSTONE.CAPITAL.requests (request_id)
);

CREATE OR REPLACE TABLE RIVERSTONE.CAPITAL.it_assessments (
    request_id                   VARCHAR,
    intake_ticket_date           DATE,
    os_fit                       VARCHAR,
    network_drops                VARCHAR,
    data_storage                 VARCHAR,
    server_needs                 VARCHAR,
    proposal_type                VARCHAR,
    it_estimate                  NUMERIC(14,2),
    seed_funding_needed          VARCHAR,
    privacy_review               VARCHAR,
    security_review              VARCHAR,
    completed_date               DATE,
    days_to_complete             INTEGER,
    PRIMARY KEY (request_id),
    FOREIGN KEY (request_id) REFERENCES RIVERSTONE.CAPITAL.requests (request_id)
);

CREATE OR REPLACE TABLE RIVERSTONE.CAPITAL.facilities_assessments (
    request_id                   VARCHAR,
    facilities_team              VARCHAR,
    work_type                    VARCHAR,
    requested_date               DATE,
    estimate                     NUMERIC(14,2),
    quick_estimate               VARCHAR,
    completed_date               DATE,
    days_to_complete             INTEGER,
    PRIMARY KEY (request_id),
    FOREIGN KEY (request_id) REFERENCES RIVERSTONE.CAPITAL.requests (request_id)
);

CREATE OR REPLACE TABLE RIVERSTONE.CAPITAL.biomed_risk_list (
    asset_id                     VARCHAR,
    list_season                  VARCHAR,
    list_issued                  DATE,
    site_code                    VARCHAR,
    department                   VARCHAR,
    program                      VARCHAR,
    device_type                  VARCHAR,
    age_years                    INTEGER,
    risk_score                   INTEGER,
    age_score                    INTEGER,
    support_score                INTEGER,
    total_score                  INTEGER,
    replacement_cost             NUMERIC(14,2),
    recommended                  VARCHAR,
    pm_decision                  VARCHAR,
    linked_request_id            VARCHAR,
    PRIMARY KEY (asset_id),
    FOREIGN KEY (department) REFERENCES RIVERSTONE.CAPITAL.departments (department),
    FOREIGN KEY (site_code) REFERENCES RIVERSTONE.CAPITAL.sites (site_code)
);

CREATE OR REPLACE TABLE RIVERSTONE.CAPITAL.funding_decisions (
    request_id                   VARCHAR,
    season                       VARCHAR,
    funding_source               VARCHAR,
    amount_requested             NUMERIC(14,2),
    amount_allocated             NUMERIC(14,2),
    decision                     VARCHAR,
    decision_date                DATE,
    PRIMARY KEY (request_id),
    FOREIGN KEY (request_id) REFERENCES RIVERSTONE.CAPITAL.requests (request_id),
    FOREIGN KEY (funding_source) REFERENCES RIVERSTONE.CAPITAL.funding_sources (funding_source)
);

CREATE OR REPLACE TABLE RIVERSTONE.CAPITAL.procurement (
    request_id                   VARCHAR,
    season                       VARCHAR,
    funding_source               VARCHAR,
    funding_date                 DATE,
    target_month                 DATE,
    requisition_type             VARCHAR,
    prepo_start_date             DATE,
    requisition_date             DATE,
    po_number                    VARCHAR,
    po_date                      DATE,
    baseline_amount              NUMERIC(14,2),
    first_quote_amount           NUMERIC(14,2),
    po_amount                    NUMERIC(14,2),
    negotiated_discount          NUMERIC(14,2),
    trade_in_credit              NUMERIC(14,2),
    bundling_discount            NUMERIC(14,2),
    overrun                      NUMERIC(14,2),
    lead_time_days               INTEGER,
    eta_original                 DATE,
    eta_check_date               DATE,
    eta_current                  DATE,
    eta_slipped                  VARCHAR,
    delivered_date               DATE,
    inspection_date              DATE,
    in_service_date              DATE,
    invoice_date                 DATE,
    invoice_amount               NUMERIC(14,2),
    paid_date                    DATE,
    three_way_match              VARCHAR,
    handover_date                DATE,
    surplus_action               VARCHAR,
    us_vendor_exemption          VARCHAR,
    procurement_stage            VARCHAR,
    PRIMARY KEY (request_id),
    FOREIGN KEY (request_id) REFERENCES RIVERSTONE.CAPITAL.requests (request_id)
);

CREATE OR REPLACE TABLE RIVERSTONE.CAPITAL.renewals (
    renewal_id                   VARCHAR,
    department                   VARCHAR,
    program                      VARCHAR,
    site_code                    VARCHAR,
    item                         VARCHAR,
    contract_type                VARCHAR,
    vendor                       VARCHAR,
    annual_cost                  NUMERIC(14,2),
    term_years                   INTEGER,
    current_end_date             DATE,
    renewal_due_date             DATE,
    renewal_status               VARCHAR,
    operating_budget_check       VARCHAR,
    funding_source               VARCHAR,
    PRIMARY KEY (renewal_id),
    FOREIGN KEY (department) REFERENCES RIVERSTONE.CAPITAL.departments (department)
);

CREATE OR REPLACE TABLE RIVERSTONE.CAPITAL.milestones (
    season                       VARCHAR,
    task_id                      VARCHAR,
    phase                        VARCHAR,
    task                         VARCHAR,
    owner_role                   VARCHAR,
    start_date                   DATE,
    finish_date                  DATE,
    forecast_finish_date         DATE,
    pct_complete                 NUMERIC(6,4),
    PRIMARY KEY (season, task_id)
);

CREATE OR REPLACE TABLE RIVERSTONE.CAPITAL.snapshots (
    snapshot_date                DATE,
    season                       VARCHAR,
    requests                     INTEGER,
    total_ask                    NUMERIC(14,2),
    avg_vetting_pct              NUMERIC(6,4),
    fully_approved               INTEGER,
    overdue                      INTEGER,
    source                       VARCHAR,
    PRIMARY KEY (snapshot_date)
);
