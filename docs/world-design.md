# Riverstone Health Network: the world behind the Capital Request Tracker

Everything in this repository is made up. The organization, sites, people, vendors, request numbers and dollar figures are fictional. Any match with a real organization or person is a coincidence.

This document is the single reference for the fake data, the three data sources (Excel, SQL and Snowflake) and every report page. It describes how a hospital capital equipment office works, end to end, in a fictional network. A later business case can be built on the same data.

---

## 1. The organization

**Riverstone Health Network** runs four sites. A central **Capital Planning Office (CPO)** owns every request to buy clinical equipment, from the first request to the final payment and handover.

Departments can't buy capital equipment themselves. Even when a foundation or a donor pays, the CPO runs the request, so that every support team checks it and every running cost is known before money is committed.

**Why the CPO exists (its charter in one paragraph):** before the CPO, each hospital ran its own requests. Nurses did the admin. Leaders saw the purchase price but not the running cost. Donor chances were lost because nobody could pull the facts together in time. Urgent replacements cost more. The CPO fixes this with one process, one system of record and one prioritized list per year.

### Sites and buildings

| Code | Site | Type |
| --- | --- | --- |
| RGH | Riverstone General Hospital | Adult acute care |
| RCH | Riverstone Children's Hospital | Pediatric acute care |
| LMC | Lakeview Maternity Centre | Maternity and newborn care |
| NCH | Northfield Community Health Centre | Clinics and day programs |

RGH has two buildings: the **Main Building** and the newer **Summit Tower**. Work in Summit Tower goes to the **Tower Facilities** team. Work everywhere else goes to **Facilities Operations**.

### Programs and departments

Each department belongs to a program. Each program has one **Program Manager (PM)** who ranks that program's requests.

| Program | Departments |
| --- | --- |
| Surgical Services | Operating Rooms, Day Surgery, Anesthesia, Sterile Core |
| Critical Care | Adult ICU, Pediatric ICU, Neonatal ICU |
| Emergency and Trauma | Emergency, Trauma Bay |
| Medical Imaging | Radiology, Ultrasound, Nuclear Medicine |
| Medicine | Cardiology, Respiratory Therapy, Medical Inpatients |
| Women and Newborn | Labour and Delivery, Antepartum and Postpartum |
| Pediatrics | Pediatric Medicine, Pediatric Clinics |
| Rehab and Community | Rehabilitation, Mental Health, Ambulatory Clinics |
| Diagnostics | Laboratory, Pathology |

---

## 2. Roles and governance

| Role (fictional twin) | What they do |
| --- | --- |
| **Requestor** | Clinical lead who asks for the equipment and confirms clinical fit |
| **Program Manager** | Ranks the program's requests, confirms carry-forwards, approves surplus disposal |
| **Program Director / Executive Director** | Approves that their operating budget can absorb the running cost |
| **Equipment Coordinator (Operations)** | Helps departments submit complete requests, runs department trials, signs the handover checklist |
| **Capital Coordinator ("Agent")** | Owns 20 to 30 requests each, from intake through vetting, purchase and handover |
| **Capital Planning Lead (2)** | One leads vetting and Pre-PO, one leads Post-PO and payment. They review checklists and propose funding paths |
| **Director, Capital Planning** | Approves every checklist, signs capital requisitions, chairs the prioritization meeting |
| **Equipment Prioritization Committee (EPC)** | Clinical chiefs and executive directors who rank the list and suggest funding sources |
| **Chief Operating Officer** | Endorses the final list |

**Cadence:** weekly team status meeting, weekly leadership update, two-weekly meeting with the Director, monthly procurement plan, weekly snapshot of the numbers, lessons learned at season close.

**Capital Coordinators in the data:** Jordan Ellis, Priya Raman, Marcus Delgado, Hana Sato, Leo Brennan and Grace Mendel. Requestors and PMs are random generated names.

---

## 3. The support teams and their forms

Every capital request goes to **seven support teams** before leadership sees it. Each team answers **Approve**, **Reject** or **Pending** in its own form. Each team also has its own turnaround target, so the report can show which team holds a request past its target.

| Team (twin) | What it checks | What it can trigger | Turnaround target |
| --- | --- | --- | --- |
| **Biomedical Engineering (Biomed)** | Service model, who installs, maintenance type, warranty, training, yearly service cost | Inspection and tagging on delivery | 10 business days |
| **Clinical Technology (ClinTech)** | Four yes/no questions: operating system fit, network drops, data storage, server or database needs | A "No" on any question starts the IT path (section 5) | 15 business days |
| **Regional Digital Health (RDH)** | The network-wide IT view: interfaces, records systems, hosting, privacy and security needs | The IT Intake Ticket and Solution Proposal | 20 business days |
| **Facilities Operations / Tower Facilities** | Space, power, utilities, mounting, structure | A Facilities Estimate Request or a Minor Works order | 15 business days |
| **Infection Prevention** | The item can be cleaned with approved hospital products | Cleaning conditions | 5 business days |
| **Sterile Processing** | Items that enter the body can be reprocessed | Capacity check | 7 business days |
| **Equipment Logistics Depot** | Asset tagging, storage, loaner stock | Storage plan | 5 business days |

**Imaging Biomed** is a separate department. It signs off as an eighth team on imaging requests only (radiology, ultrasound, nuclear medicine), with a 10 business day target.

The Director gives the last sign-off after senior leadership.

---

## 4. Where requests come from (four streams)

| Stream | What it is | Timing |
| --- | --- | --- |
| **Carry-forward** | A request deferred in a past season. Same make, model and scope only. | Reconfirmed with PMs April to July |
| **Biomed risk list** | Biomed scores every asset on risk, age and cost to support (0 to 12). Items scoring 7 or more and costing over $8,000 go to each PM as suggestions. | List out May 1, decisions by August 15 |
| **New submission** | A fresh request from a department | Portal closes August 31 |
| **Urgent replacement** | A failed device that can't wait for the season | Any time. Bridged by the carryover reserve with COO sign-off |

If a Biomed suggestion matches a request that already exists, the CPO adds quantity to it. It doesn't open a duplicate.

---

## 5. Request categories and paths

### Category

| Category | Rule | Purchase route |
| --- | --- | --- |
| **Minor** | Unit price under $10,000 | Purchase requisition in the ERP. Full vetting only for fleets or items with dependencies. |
| **Capital** | Unit price $10,000 or more | Capital requisition. Full vetting. |
| **Capital Project** | Meets at least 3 of 10 tests: 5+ vendors, an IT database part, renovation, a competitive bid, several trials, a multi-year service contract, many consumables, a business case, over $1M, first system of its kind in the province | Capital requisition plus a project plan and status reports |

### Need type

| Need type | What it means | Extra rule |
| --- | --- | --- |
| Like-for-like Replacement | Same make and model as the old unit | No year-1 consumables needed. Surplus form after delivery. |
| Updated Model Replacement | Newer model of the same device | Year-1 consumables needed |
| Net New Replacement | Different device to replace an old one | Year-1 consumables needed |
| New | A new service or capability | Equipment cycle summary, space check, running cost approval |
| Expansion | More units of an existing item | Running cost approval |
| Upgrade | A newer version of a system, bought as capital | Usually the IT path. Can be funded while scope is still being set. |
| Renewal | Renewing a service contract, licence or subscription for equipment already in use | Paid from the department's **operating budget**, not capital funding. It goes to the Planning and Budget team for an operating budget check, and it stays off the capital priority list. |

### Fast-track like-for-like replacement

A replacement can skip ahead when the make, model and configuration are exactly the same as the unit it replaces. The price can be different. In that case, the request skips the vendor package and the support team round. It goes to a quote refresh, the running cost check and then the purchase order. If anything in the configuration changes, it goes through full vetting.

### Dependency paths

**IT path** (any "No" on the ClinTech form)
1. IT Intake Ticket. A digital health analyst is assigned.
2. Technology Assessment Form.
3. Solution Proposal. A **Discovery** proposal is for complex work and needs seed funding from the department. A **Delivery** proposal is the implementation plan and quote, and takes 2 weeks to 2 months.
4. Privacy Review if patient data is stored or sent.
5. Security Risk Review if the risk is high.

IT estimates always include 30% contingency.

**Facilities path**
- A Minor Works order for small jobs.
- A Facilities Estimate Request for renovation. It takes 2 weeks to 6 months.
- For province deadlines, a quick estimate with ±50% accuracy is accepted.

**Trial path**
- A **department trial** is run by the Equipment Coordinator.
- A **site-wide trial** is run by a committee: kickoff, vendor pool, configuration, demos, trial period, decision, Biomed review.
- If a trial ends after August 31, the request carries forward.

---

## 6. Vetting stages (the request list status)

| Order | Status value | Vetting % | Who acts |
| --- | --- | --- | --- |
| 1 | Not Started | 0% | Coordinator |
| 2 | Pending- Request Initiation | 5% | Requestor (reminder every 7 days) |
| 2 | Completed- Request Initiation | 10% | Coordinator |
| 3 | Pending- Clinical | 15% | Requestor |
| 3 | Approved- Clinical | 20% | Coordinator |
| 4 | Vendor Engagement | 25% | Coordinator |
| 4 | Pending- Vendor Engagement | 30% | Vendor |
| 4 | Completed- Vendor Engagement | 35% | Coordinator |
| 5 | Pending- Support Services | 60% plus about 3.6 points per team approval (25 points shared by the 7 teams) | Seven support teams |
| 5 | Approved- Support Services | 85% | Coordinator |
| 6 | Pending- Senior Leadership | 95% | Director or executive director |
| 7 | Approved- Senior Leadership | 100% | Checklist review |
| 8 | On Hold | 0% | Coordinator |
| 9 | Cancelled | n/a | Program Manager |

**Vendor package:** 10 documents.
- brochure
- quote
- warranty
- service information
- add-ons list
- consumables list
- trade-in details
- device licence
- instructions for use
- equipment safety summary

**Checklist:** the coordinator completes it. A Capital Planning Lead reviews it, then the Director signs it.

**Service levels:** every stage and every support team has its own target, because each department works to its own deadline.

| Stage | Target |
| --- | --- |
| Request Initiation | 14 days |
| Clinical | 14 days |
| Vendor Engagement | 21 days |
| Support Services | Each team's own target (section 3) |
| Senior Leadership | 14 days |

A request is late in a stage when it passes that stage's target. It is also flagged **Overdue overall** after 90 days open without full approval.

### Holds and the rules around them

| Hold reason | Meaning | First contact |
| --- | --- | --- |
| H1 Priority | The department said it is not urgent this season | Program Manager |
| H2 Model not final | Trial pending or no decision | Equipment Coordinator |
| H3 Scope not final | Renovation, IT, quote or consumables missing (the most common) | Coordinator chases the missing piece |

- **Pause rule:** a make or model change at any stage resets the request to intake as a new request, with an October 31 deadline.
- **Silence rule:**
  - For carry-forwards, no PM answer keeps the request on hold.
  - For routine follow-ups, no answer after the final notice counts as yes.
- **Every deferral needs a written reason.**

---

## 7. Running cost rule

Every request states its **annual operating cost**. The running cost impact is one of:

- **No net new cost**: the department confirms in writing that it absorbs the cost.
- **Net new, approved**: the Planning and Budget team approves the highest expected cost.
- **Net new, pending**: purchase can't start.

Senior leadership approves the running cost, not the equipment itself.

---

## 8. Funding

| Funding source (twin) | Rule |
| --- | --- |
| **Children's Foundation Annual Grant** | About $2.5M a year, guaranteed, for listed items. Unspent money moves to the carryover reserve. |
| **Riverstone Foundation Donor Fund** | Not guaranteed. The foundation finds donors for listed items. |
| **Lakeview Foundation** | Donor-led, for maternity and newborn items |
| **Province Major Capital** | Unit price $100,000 and up. Eligibility only. Must be spent by March 31. |
| **Province Minor Capital** | Unit price under $100,000. Must be spent by March 31. |
| **Province Digital Fund** | IT-heavy requests |
| **Province Year-End Fund** | Not guaranteed. $2M to $5M. Riverstone policy: used for fleet purchases, and the only province route for minor items under $10,000. |
| **Department Operating Budget** | Pays for renewals (service contracts, licences, subscriptions). Not capital money. |
| **Carryover Reserve** | Bridge only: a timing gap, an urgent replacement with a payback plan, or a justified top-up. Never a substitute for missing funding. |

**Funding status:** Not Submitted, Submitted, Funded, Partially Funded, Deferred.

### How savings are counted

Savings on each funded request = **baseline price − final PO price**.
- The baseline is the approved funding amount. If there is none, it is the first vendor quote.
- The savings are split into three parts, so the report can show where they came from:
  - **Negotiated discount:** price cut won from the vendor
  - **Trade-in credit:** value of the old unit taken back by the vendor
  - **Bundling discount:** extra discount from buying several items from one vendor at once
- A final price above the baseline shows as a negative saving (an overrun).

**Funding rules:**
- Approved doesn't mean funded.
- Province money is used first, and duplicates are removed from the foundation list.
- A pooled approval is split across its requests, never repeated on each row.

**Prioritization outcome tags:** Endorsed, Subject to Trial, On Hold, Minor Route, New Request.

**Signing authority:**

| Level | Up to |
| --- | --- |
| 1 | $10,000 |
| 2 | $50,000 |
| 3 | $100,000 (Director) |
| 4 | $500,000 |
| 5 | $1,000,000 |
| 6 | $3,000,000 |

---

## 9. After funding: procurement stages

| Stage | What happens | Rules |
| --- | --- | --- |
| **Funded** | Request moves to the funded list. A procurement line is created. | Automated (section 11) |
| **Planning** | The lead sets a target month | Purchases are planned to finish by fiscal year end. Same-vendor items are bundled. |
| **Pre-PO** | Refresh quote, reconfirm Biomed, check contacts, contract check, signing level, running cost, foundation account code, raise the requisition, Director signs | Consumables, service and training go on separate purchase orders. A contract change needs a sole-source case or a quote round. |
| **Post-PO** | Vendor confirms ETA. Requestor, Equipment Coordinator, Biomed and Facilities are told. | Recheck the ETA at 75% of the lead time |
| **Delivered** | Inspection, delivery to end location, quality check, requestor sign-off | A replaced unit goes through the surplus form: trade-in, transfer, donation or scrap |
| **Payment** | Invoice, 3-way match (PO, invoice, receipt) | Net 30. Alert at 25 days. Accrue at year end. |
| **Reconciliation** | Funding ledger updated (committed vs spent) | Never move back a stage |
| **Handover** | Operations transition checklist: PO, received date, inspection date, software, warranty, maintenance support, service PO, consumables PO | Capital sign-off, then Operations sign-off |

---

## 10. Season calendar

The fiscal year runs **April 1 to March 31**. The data holds three seasons:

- **FY2024-25**, planned in 2023. Fully funded and bought.
- **FY2025-26**, planned in 2024. Funded in April 2025, with purchases still in progress.
- **FY2026-27**, planned in 2025. The current season: vetted, ranked and submitted for funding.

The report's as-of date is **December 15, 2025**.

| Date (FY2026-27 season) | Milestone |
| --- | --- |
| April 15, 2025 | Grant money arrives. Carry-forward review starts. |
| May 1 | Biomed risk list out |
| May 22 | PM engagement on carry-forward and Biomed items |
| June 2 | Submission portal announced |
| July 18 | Carry-forwards confirmed |
| July 31 | Carry-forward quotes refreshed |
| August 15 | Biomed decisions made |
| August 29 | Portal closes |
| September 5 | Program ranks recorded |
| September 26 | Vendor engagement complete |
| October 24 | Support team engagement complete. Draft priority list. |
| October 31 | Checklists signed |
| November 5 and 10 | Prioritization meetings |
| November 18 | COO endorsement |
| November 28 | Foundation booklets and province package final |
| December 5 | Submission |
| January 2026 | Notional funding |
| April 2026 | Funding letters, purchasing starts |

---

## 11. System of record and automation

The CPO tracks everything in a **request portal built on lists**, like a SharePoint site. Each list is one table, joined on the **Request ID** (for example CR-1042). Simple automation flows, like Power Automate, do the routine work. Coordinators make the decisions.

| List | One row per |
| --- | --- |
| Request Intake | Request (current state) |
| Stage History | Status change (from, to, when, who or which flow) |
| Support Team Engagement | Request per team |
| Request Checklist | Request (vendor documents, running cost type, reviews) |
| IT Assessments | Request that triggered the IT path |
| Facilities Assessments | Request that needs facilities work |
| Biomed Risk List | Asset scored by Biomed |
| Funding Decisions | Request per funding source |
| Funded Procurement | Funded request (planning to handover) |
| Renewals | Renewal paid from an operating budget |
| Season Plan | Season task |
| Weekly Snapshots | Week |
| Reference lists | Sites, departments, programs, people, teams, funding sources |

**Automation flows** (each writes a row to Stage History):

| Trigger | What the flow does |
| --- | --- |
| A request form is submitted | Numbers the request, creates its rows, sends a receipt |
| Status set to Request Initiation | Sends the form, reminds every 7 days |
| Status set to Vendor Engagement | Sends the vendor template email |
| Status set to Support Services | Sends seven team forms (eight for imaging) |
| A team answers | Records the answer and tells the coordinator |
| Every 2 days | If all seven teams approved, sets Approved- Support Services |
| Status set to Senior Leadership | Sends the approval request |
| Funding set to Funded | Moves the request to the funded list and creates a procurement line |
| Target month set | Moves the request to Pre-PO |
| PO number entered | Moves the request to Post-PO |
| 75% of lead time | Sends an ETA check reminder |
| Mondays 8 AM | Sends arrivals this week and unpaid invoices |
| Invoice 25 days old | Sends an aging alert |
| Handover set to Start | Sends the checklist to the Equipment Coordinator |

---

## 12. The data sets

| Table | Grain | Rows |
| --- | --- | --- |
| Requests | Request | 495 (150, 165 and 180 by season) |
| StageHistory | Status change | 4,122 |
| Approvals | Request per team | 2,286 |
| Checklist | Request | 495 |
| ITAssessments | Request on the IT path | 95 |
| FacilitiesAssessments | Request needing facilities work | 53 |
| BiomedRiskList | Scored asset | 1,650 |
| FundingDecisions | Request per funding source | 363 |
| Procurement | Funded request | 145 |
| Renewals | Service contract, licence or subscription renewal | 80 |
| Milestones | Season task | 46 |
| Snapshots | Week | 75 |
| Sites, Departments, Programs, People, Teams, FundingSources | Reference rows | small |
| Date | Day (built in Power BI) | 1,461 (April 1, 2023 to March 31, 2027, so intake a year ahead is covered) |

**Example request IDs and vendors:**
- Request IDs run from CR-1001.
- Vendors are fictional: Apex Medical Systems, Northwind Imaging, Helix Diagnostics, Summit Surgical, ClearView Monitoring, BluePeak Respiratory, Meridian Infusion and Orion Lab Systems.

**Cost figures:**
- Equipment cost is quantity times unit price.
- Contingency is 15% of equipment, and 30% on IT and facilities estimates.
- Service agreements run 3 to 7 years.
- Total ask over the three seasons is about $110M.

---

## 13. Business questions the data and dashboards answer

| Page | Business questions |
| --- | --- |
| **Season Overview** | How many requests and dollars are in the season? How far along is vetting? How many days are left to the deadline? What share is fully approved, and how much is overdue? |
| **Intake and Streams** | How many requests came from each stream? Did every request arrive with a final model and quote? Did every program send its ranked list on time? |
| **Vetting Pipeline** | Where are requests stuck? How many days do requests spend in each stage? Which holds (priority, model, scope) block the most dollars? How many vendor packages are incomplete? |
| **Support Team Approvals** | Which team is the bottleneck? What is each team's average turnaround against its own target? How many sign-offs are still outstanding? |
| **IT and Facilities Dependencies** | Which requests need IT or renovation work? How long do those paths take? How much contingency do they add? |
| **Biomed Risk Replacement** | How many high-risk assets have a request? Which programs ignore Biomed's suggestions? How old is the fleet by program? |
| **Prioritization and Funding** | How much was asked vs funded, by source? Which requests were deferred, and why? How much is carried forward? Is province money used first? |
| **Cost and Running Impact** | What does the ask cost by part (equipment, IT, service, contingency)? What will it cost to run each year? How much net new running cost is still unapproved? How much do renewals add to operating budgets? |
| **Procurement Pipeline** | How many funded requests sit in each procurement stage? How long from funding to PO and from PO to delivery? Which deliveries passed 75% of lead time? Which invoices are past 25 days? |
| **Value and Savings** | How much was saved against the baseline, and how much came from discounts, trade-ins and bundling? How many urgent requests needed funding? How many past-season requests are still waiting? How much extra funding was won year over year? |
| **Team Workload and Season Plan** | How many effort hours does each coordinator carry against capacity? Is the season plan on time, and which tasks are late? |
| **Budget What-If** | If the budget is $X, which ranked requests fit and which drop out? |
| **Request Detail** (drill-through) | Everything about one request on one page, including its full stage history |

### Planned measures

- Request counts and total ask
- Average vetting %
- % fully approved
- Overdue count and %
- Days open and average days in each stage
- Sign-offs outstanding, team turnaround and % of answers within each team's target
- Requests late in their current stage
- Vendor documents complete %
- Biomed conversion rate
- Funded amount and funded %
- Deferred with reason %
- Funding from Province first %
- Annual operating cost, and net new running cost pending
- Procurement cycle times (funding to PO, PO to delivery, delivery to payment)
- ETA at risk count
- Invoices past 25 days
- 3-way match pass rate
- Savings and cost avoidance
- Urgent requests funded
- Carry-forward count and how many times each request rolled
- Year-over-year funding growth
- Coordinator hours vs capacity
- Plan % complete and late milestones

**Effort hours per request (for workload):** set for this project, based on how much work each path needs.

| What the request involves | Hours |
| --- | --- |
| Minor request | 4 |
| Capital request | 10 |
| Capital Project | 30 |
| Plus the IT path | +6 |
| Plus the facilities path | +6 |
| Plus a site-wide trial | +4 |
| Fast-track like-for-like | 3 in total |
| Carry-forward with no change | 2 in total |

Each coordinator has 30 hours a week for request work. The workload page compares the hours they carry against that capacity.

---

## 14. Data platforms

The same data is offered in three places, so the report can switch sources with one Power Query parameter:

1. **Excel workbook:** one sheet per list. This is how small teams export from a list site.
2. **SQL database (PostgreSQL scripts):** tables, keys, seed inserts and views that shape the star schema.
3. **Snowflake:** warehouse and role setup, a stage, `COPY INTO` from CSV, and the same views.

A live Snowflake account is needed to run the third option. The scripts and guide are included.

## 15. Ready for a business case later

The data keeps what a business case needs:
- effort hours and capacity per coordinator
- cycle times
- savings
- urgent requests
- funding won by source
- running costs

A later business case for a new system or more staff can use the same tables.
