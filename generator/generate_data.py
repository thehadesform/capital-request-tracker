"""
Riverstone Health Network - Capital Request Tracker
Fake data generator.

Everything this script makes is fictional. It follows the rules in docs/world-design.md.
Run:  python generator/generate_data.py
It writes CSV files to data/csv/ and one Excel workbook to data/excel/.
The random seed is fixed, so every run gives the same data.
"""

import csv
import math
import os
import random
from datetime import date, datetime, timedelta

random.seed(20251215)

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CSV_DIR = os.path.join(ROOT, "data", "csv")
XLSX_PATH = os.path.join(ROOT, "data", "excel", "Riverstone_Capital_Data.xlsx")

AS_OF = date(2025, 12, 15)

# ---------------------------------------------------------------------------
# Reference data
# ---------------------------------------------------------------------------

SITES = [
    ("RGH", "Riverstone General Hospital", "Adult acute care"),
    ("RCH", "Riverstone Children's Hospital", "Pediatric acute care"),
    ("LMC", "Lakeview Maternity Centre", "Maternity and newborn care"),
    ("NCH", "Northfield Community Health Centre", "Clinics and day programs"),
]

PROGRAMS = {
    "Surgical Services": "Dana Whitfield",
    "Critical Care": "Omar Haddad",
    "Emergency and Trauma": "Lucia Moreno",
    "Medical Imaging": "Peter Lindqvist",
    "Medicine": "Aisha Kamara",
    "Women and Newborn": "Rachel Ortiz",
    "Pediatrics": "Kenji Watanabe",
    "Rehab and Community": "Fiona Gallagher",
    "Diagnostics": "Samuel Okafor",
}

# coordinator -> programs they own
COORDINATORS = {
    "Jordan Ellis": ["Surgical Services"],
    "Priya Raman": ["Critical Care", "Emergency and Trauma"],
    "Marcus Delgado": ["Medical Imaging"],
    "Hana Sato": ["Women and Newborn", "Pediatrics"],
    "Leo Brennan": ["Medicine", "Rehab and Community"],
    "Grace Mendel": ["Diagnostics"],
}

OTHER_PEOPLE = [
    ("Nadia Brooks", "Capital Planning Lead (Vetting and Pre-PO)", 0),
    ("Victor Ames", "Capital Planning Lead (Post-PO and Payment)", 0),
    ("Elena Fischer", "Director, Capital Planning", 0),
    ("Sam Patel", "Equipment Coordinator (Operations)", 0),
    ("Ruth Nakamura", "Equipment Coordinator (Operations)", 0),
    ("Diego Alvarez", "Equipment Coordinator (Operations)", 0),
]

SUPPORT_TEAMS = [
    # team, what it checks, target business days, applies to
    ("Biomed", "Service model, install, maintenance, warranty, training", 10, "All requests"),
    ("Clinical Technology", "Operating system, network drops, storage, servers", 15, "All requests"),
    ("Regional Digital Health", "Interfaces, records systems, hosting, privacy and security", 20, "All requests"),
    ("Facilities", "Space, power, utilities, mounting, structure", 15, "All requests"),
    ("Infection Prevention", "Cleaning with approved hospital products", 5, "All requests"),
    ("Sterile Processing", "Reprocessing of items that enter the body", 7, "All requests"),
    ("Equipment Depot", "Asset tagging, storage, loaner stock", 5, "All requests"),
    ("Imaging Biomed", "Imaging review and imaging system link", 10, "Imaging requests only"),
]
STANDARD_TEAMS = [t[0] for t in SUPPORT_TEAMS[:7]]
TEAM_TARGET = {t[0]: t[2] for t in SUPPORT_TEAMS}
TEAM_SPEED = {  # multiplier on target, >1 means slower on average
    "Biomed": 0.9, "Clinical Technology": 1.25, "Regional Digital Health": 1.2,
    "Facilities": 1.05, "Infection Prevention": 0.8, "Sterile Processing": 0.9,
    "Equipment Depot": 0.7, "Imaging Biomed": 1.0,
}

FUNDING_SOURCES = [
    # source, type, guaranteed, spend by March 31, rule, envelope FY2024-25, FY2025-26, FY2026-27
    ("Children's Foundation Annual Grant", "Foundation", "Yes", "No",
     "About $2.5M a year for listed pediatric items. Unspent money moves to the carryover reserve.", 2300000, 2500000, 2600000),
    ("Riverstone Foundation Donor Fund", "Foundation", "No", "No",
     "Donor-funded items picked by the foundation.", 2200000, 2900000, 3000000),
    ("Lakeview Foundation", "Foundation", "No", "No",
     "Donor-led, for maternity and newborn items.", 900000, 1150000, 1200000),
    ("Province Major Capital", "Province", "No", "Yes",
     "Unit price $100,000 and up. Eligibility only.", 8000000, 9200000, 9500000),
    ("Province Minor Capital", "Province", "No", "Yes",
     "Unit price $10,000 to under $100,000.", 4200000, 4800000, 5000000),
    ("Province Digital Fund", "Province", "No", "Yes",
     "IT-heavy requests.", 1500000, 1900000, 2000000),
    ("Province Year-End Fund", "Province", "No", "Yes",
     "Riverstone policy: covers fleet purchases and is the only province route for minor items under $10,000.", 2400000, 3000000, 3000000),
    ("Carryover Reserve", "Reserve", "No", "No",
     "Bridge only: timing gaps, urgent replacements with a payback plan, justified top-ups.", 500000, 600000, 600000),
    ("Department Operating Budget", "Operating", "Yes", "Yes",
     "Pays for renewals of service contracts, licences and subscriptions.", 0, 0, 0),
]

VENDORS = [
    ("Apex Medical Systems", "Canada", "On contract"),
    ("Northwind Imaging", "Canada", "On contract"),
    ("Helix Diagnostics", "Canada", "On contract"),
    ("Summit Surgical", "Canada", "On contract"),
    ("ClearView Monitoring", "Canada", "On contract"),
    ("BluePeak Respiratory", "United States", "On contract"),
    ("Meridian Infusion", "Canada", "Off contract"),
    ("Orion Lab Systems", "Canada", "On contract"),
    ("Cedarline Furniture Medical", "Canada", "On contract"),
    ("Harbor Rehab Technologies", "United States", "Off contract"),
]

# department -> (program, sites, catalog)
# catalog item: (device, min_price, max_price, max_qty, flags)
# flags: i=imaging, t=IT likely, r=renovation likely, f=fleet, s=enters body (sterile processing), v=vendor
DEPARTMENTS = {
    "Operating Rooms": ("Surgical Services", ["RGH", "RCH"], [
        ("Surgical Table", 45000, 90000, 3, "v:Summit Surgical"),
        ("Anesthesia Machine", 60000, 120000, 3, "t|v:Apex Medical Systems"),
        ("Surgical Microscope", 150000, 450000, 1, "s|v:Summit Surgical"),
        ("Electrosurgical Unit", 12000, 30000, 4, "v:Summit Surgical"),
        ("Video Laparoscopy Tower", 90000, 250000, 2, "t|s|v:Summit Surgical"),
        ("Surgical Light", 25000, 60000, 4, "r|v:Summit Surgical"),
        ("Warming Cabinet", 6000, 9500, 3, "v:Cedarline Furniture Medical"),
    ]),
    "Day Surgery": ("Surgical Services", ["RGH", "RCH", "NCH"], [
        ("Stretcher", 8000, 14000, 10, "f|v:Cedarline Furniture Medical"),
        ("Patient Monitor", 12000, 20000, 8, "f|t|v:ClearView Monitoring"),
        ("Recliner Chair", 2000, 4500, 12, "f|v:Cedarline Furniture Medical"),
    ]),
    "Anesthesia": ("Surgical Services", ["RGH", "RCH"], [
        ("Video Laryngoscope", 8000, 15000, 6, "s|v:Apex Medical Systems"),
        ("Nerve Block Ultrasound", 40000, 70000, 2, "t|v:Northwind Imaging"),
        ("Infusion Pump", 4000, 6500, 40, "f|t|v:Meridian Infusion"),
    ]),
    "Sterile Core": ("Surgical Services", ["RGH", "RCH"], [
        ("Washer Disinfector", 120000, 260000, 2, "r|v:Apex Medical Systems"),
        ("Steam Sterilizer", 180000, 400000, 1, "r|v:Apex Medical Systems"),
        ("Scope Drying Cabinet", 25000, 45000, 2, "v:Apex Medical Systems"),
    ]),
    "Adult ICU": ("Critical Care", ["RGH"], [
        ("Ventilator", 45000, 70000, 8, "f|v:BluePeak Respiratory"),
        ("Patient Monitor", 12000, 20000, 12, "f|t|v:ClearView Monitoring"),
        ("ICU Bed", 18000, 30000, 10, "f|v:Cedarline Furniture Medical"),
        ("Dialysis Machine", 35000, 55000, 3, "t|v:Apex Medical Systems"),
    ]),
    "Pediatric ICU": ("Critical Care", ["RCH"], [
        ("Ventilator", 45000, 70000, 6, "f|v:BluePeak Respiratory"),
        ("Patient Monitor", 12000, 20000, 10, "f|t|v:ClearView Monitoring"),
        ("Heater-Cooler Unit", 40000, 80000, 2, "v:Apex Medical Systems"),
    ]),
    "Neonatal ICU": ("Critical Care", ["LMC", "RCH"], [
        ("Incubator", 35000, 60000, 8, "f|v:Apex Medical Systems"),
        ("Infant Warmer", 20000, 35000, 6, "f|v:Apex Medical Systems"),
        ("Neonatal Ventilator", 50000, 80000, 4, "f|v:BluePeak Respiratory"),
        ("Phototherapy Unit", 6000, 9500, 6, "f|v:Apex Medical Systems"),
    ]),
    "Emergency": ("Emergency and Trauma", ["RGH", "RCH"], [
        ("Defibrillator", 25000, 40000, 10, "f|v:ClearView Monitoring"),
        ("Point-of-Care Ultrasound", 40000, 80000, 3, "t|v:Northwind Imaging"),
        ("Stretcher", 8000, 14000, 12, "f|v:Cedarline Furniture Medical"),
        ("Rapid Infuser", 25000, 40000, 3, "v:Meridian Infusion"),
        ("Bladder Scanner", 12000, 18000, 4, "f|v:Northwind Imaging"),
    ]),
    "Trauma Bay": ("Emergency and Trauma", ["RGH"], [
        ("Rapid Infuser", 25000, 40000, 2, "v:Meridian Infusion"),
        ("Portable X-ray", 150000, 250000, 1, "i|t|v:Northwind Imaging"),
        ("Fluid Warmer", 5000, 8000, 4, "v:Meridian Infusion"),
    ]),
    "Radiology": ("Medical Imaging", ["RGH", "RCH"], [
        ("CT Scanner", 1200000, 2500000, 1, "i|t|r|v:Northwind Imaging"),
        ("MRI Coil Upgrade", 150000, 400000, 1, "i|t|u|v:Northwind Imaging"),
        ("Digital X-ray Room", 350000, 700000, 1, "i|t|r|v:Northwind Imaging"),
        ("Fluoroscopy System", 600000, 1100000, 1, "i|t|r|v:Northwind Imaging"),
    ]),
    "Ultrasound": ("Medical Imaging", ["RGH", "LMC", "RCH"], [
        ("Ultrasound System", 90000, 180000, 2, "i|t|v:Northwind Imaging"),
        ("Ultrasound Probe", 8000, 16000, 4, "i|s|v:Northwind Imaging"),
    ]),
    "Nuclear Medicine": ("Medical Imaging", ["RGH"], [
        ("SPECT-CT System", 1000000, 1800000, 1, "i|t|r|v:Northwind Imaging"),
        ("Dose Calibrator", 15000, 30000, 1, "i|v:Northwind Imaging"),
    ]),
    "Cardiology": ("Medicine", ["RGH", "RCH"], [
        ("ECG Cart", 12000, 20000, 6, "f|t|v:ClearView Monitoring"),
        ("Holter System", 40000, 90000, 1, "t|u|v:ClearView Monitoring"),
        ("Echo System", 180000, 300000, 1, "i|t|v:Northwind Imaging"),
        ("Stress Test System", 60000, 110000, 1, "t|v:ClearView Monitoring"),
    ]),
    "Respiratory Therapy": ("Medicine", ["RGH", "RCH"], [
        ("High-Flow Therapy Unit", 6000, 9500, 10, "f|v:BluePeak Respiratory"),
        ("Ventilator", 45000, 70000, 4, "f|v:BluePeak Respiratory"),
        ("Blood Gas Analyzer", 30000, 60000, 2, "t|v:Orion Lab Systems"),
    ]),
    "Medical Inpatients": ("Medicine", ["RGH"], [
        ("Hospital Bed", 8000, 14000, 20, "f|v:Cedarline Furniture Medical"),
        ("Vital Signs Monitor", 4000, 7000, 20, "f|t|v:ClearView Monitoring"),
        ("Patient Lift", 8000, 15000, 4, "r|v:Cedarline Furniture Medical"),
    ]),
    "Labour and Delivery": ("Women and Newborn", ["LMC"], [
        ("Fetal Monitor", 18000, 35000, 8, "f|t|v:ClearView Monitoring"),
        ("Birthing Bed", 25000, 45000, 6, "f|v:Cedarline Furniture Medical"),
        ("Infant Warmer", 20000, 35000, 4, "f|v:Apex Medical Systems"),
    ]),
    "Antepartum and Postpartum": ("Women and Newborn", ["LMC"], [
        ("Fetal Monitor", 18000, 35000, 4, "f|t|v:ClearView Monitoring"),
        ("Breast Pump", 3000, 5000, 12, "f|v:Meridian Infusion"),
        ("Vital Signs Monitor", 4000, 7000, 10, "f|t|v:ClearView Monitoring"),
    ]),
    "Pediatric Medicine": ("Pediatrics", ["RCH"], [
        ("Pediatric Bed", 9000, 16000, 12, "f|v:Cedarline Furniture Medical"),
        ("Patient Monitor", 12000, 20000, 8, "f|t|v:ClearView Monitoring"),
        ("Infusion Pump", 4000, 6500, 30, "f|t|v:Meridian Infusion"),
    ]),
    "Pediatric Clinics": ("Pediatrics", ["RCH", "NCH"], [
        ("Exam Table", 5000, 9000, 6, "v:Cedarline Furniture Medical"),
        ("Audiometer", 12000, 25000, 2, "t|v:Helix Diagnostics"),
        ("Vision Screener", 8000, 12000, 2, "v:Helix Diagnostics"),
    ]),
    "Rehabilitation": ("Rehab and Community", ["NCH", "RGH"], [
        ("Body-Weight Support Treadmill", 90000, 160000, 1, "r|v:Harbor Rehab Technologies"),
        ("Therapy Plinth", 4000, 7000, 6, "v:Cedarline Furniture Medical"),
        ("Gait Analysis System", 120000, 220000, 1, "t|v:Harbor Rehab Technologies"),
    ]),
    "Mental Health": ("Rehab and Community", ["NCH", "RCH"], [
        ("Safety Bed", 6000, 9500, 10, "f|v:Cedarline Furniture Medical"),
        ("Staff Duress Alarm System", 300000, 700000, 1, "t|r|v:ClearView Monitoring"),
        ("Seclusion Room Camera System", 40000, 90000, 1, "t|r|v:ClearView Monitoring"),
    ]),
    "Ambulatory Clinics": ("Rehab and Community", ["NCH"], [
        ("Exam Table", 5000, 9000, 8, "v:Cedarline Furniture Medical"),
        ("Spirometer", 8000, 14000, 3, "t|v:Helix Diagnostics"),
        ("Dermatoscope", 6000, 9000, 3, "v:Helix Diagnostics"),
    ]),
    "Laboratory": ("Diagnostics", ["RGH", "RCH"], [
        ("Chemistry Analyzer", 250000, 600000, 1, "t|v:Orion Lab Systems"),
        ("Blood Bank Refrigerator", 18000, 30000, 2, "v:Orion Lab Systems"),
        ("Centrifuge", 8000, 15000, 3, "v:Orion Lab Systems"),
        ("Biosafety Cabinet", 20000, 35000, 2, "r|v:Orion Lab Systems"),
    ]),
    "Pathology": ("Diagnostics", ["RGH"], [
        ("Tissue Processor", 90000, 150000, 1, "v:Orion Lab Systems"),
        ("Digital Slide Scanner", 180000, 350000, 1, "t|v:Orion Lab Systems"),
        ("Cryostat", 40000, 70000, 1, "v:Orion Lab Systems"),
    ]),
}

DEPT_WEIGHT = {
    "Operating Rooms": 9, "Day Surgery": 4, "Anesthesia": 4, "Sterile Core": 3, "Adult ICU": 6,
    "Pediatric ICU": 5, "Neonatal ICU": 6, "Emergency": 7, "Trauma Bay": 2, "Radiology": 5,
    "Ultrasound": 4, "Nuclear Medicine": 2, "Cardiology": 4, "Respiratory Therapy": 4,
    "Medical Inpatients": 5, "Labour and Delivery": 5, "Antepartum and Postpartum": 3,
    "Pediatric Medicine": 4, "Pediatric Clinics": 3, "Rehabilitation": 3, "Mental Health": 3,
    "Ambulatory Clinics": 3, "Laboratory": 4, "Pathology": 2,
}

FIRST = ["Amelia", "Noah", "Olivia", "Liam", "Maya", "Ethan", "Sofia", "Lucas", "Chloe", "Mateo",
         "Zara", "Owen", "Isla", "Arjun", "Leah", "Kai", "Nora", "Ravi", "Ella", "Jonah", "Mina",
         "Felix", "Ivy", "Tariq", "Hazel", "Ben", "Yara", "Cole", "Anya", "Theo"]
LAST = ["Bennett", "Chen", "Dubois", "Evans", "Farah", "Garcia", "Holloway", "Iqbal", "Jensen",
        "Kowalski", "Larsen", "Mbeki", "Novak", "O'Neill", "Petrov", "Quinn", "Ramsay", "Singh",
        "Tremblay", "Usman", "Valdez", "Wong", "Xu", "Yilmaz", "Zimmer", "Abbott", "Byrne",
        "Castro", "Doyle", "Ferreira"]

STATUS_WEIGHT = {
    "Not Started": 0.0, "Pending- Request Initiation": 0.05, "Completed- Request Initiation": 0.10,
    "Pending- Clinical": 0.15, "Approved- Clinical": 0.20, "Vendor Engagement": 0.25,
    "Pending- Vendor Engagement": 0.30, "Completed- Vendor Engagement": 0.35,
    "Pending- Support Services": 0.60, "Approved- Support Services": 0.85,
    "Pending- Senior Leadership": 0.95, "Approved- Senior Leadership": 1.0,
    "On Hold": 0.0, "Cancelled": 0.0,
}

STAGE_TARGET = {  # days allowed in each waiting status
    "Pending- Request Initiation": 14, "Pending- Clinical": 14, "Pending- Vendor Engagement": 21,
    "Pending- Senior Leadership": 14,
}

FULL_PATH = [
    "Not Started", "Pending- Request Initiation", "Completed- Request Initiation", "Pending- Clinical",
    "Approved- Clinical", "Vendor Engagement", "Pending- Vendor Engagement",
    "Completed- Vendor Engagement", "Pending- Support Services", "Approved- Support Services",
    "Pending- Senior Leadership", "Approved- Senior Leadership",
]
FAST_PATH = [
    "Not Started", "Pending- Request Initiation", "Completed- Request Initiation", "Pending- Clinical",
    "Approved- Clinical", "Pending- Senior Leadership", "Approved- Senior Leadership",
]
CARRY_PATH = [
    "Not Started", "Pending- Request Initiation", "Completed- Request Initiation",
    "Completed- Vendor Engagement", "Approved- Senior Leadership",
]

# who moves a request INTO each status
MOVER = {
    "Pending- Request Initiation": ("Coordinator", "Request Initiation form sent"),
    "Completed- Request Initiation": ("Flow", "Information Intake - Request Initiation"),
    "Pending- Clinical": ("Coordinator", "Clinical engagement form sent"),
    "Approved- Clinical": ("Flow", "Information Intake - Requestor Response"),
    "Vendor Engagement": ("Coordinator", "Vendor engagement started"),
    "Pending- Vendor Engagement": ("Flow", "Vendor Engagement email"),
    "Completed- Vendor Engagement": ("Coordinator", "Vendor package complete"),
    "Pending- Support Services": ("Flow", "Engagement - Support Services"),
    "Approved- Support Services": ("Flow", "Approved Support Services check"),
    "Pending- Senior Leadership": ("Flow", "Senior Leadership Approval request"),
    "Approved- Senior Leadership": ("Flow", "Senior Leadership response"),
    "On Hold": ("Coordinator", "Placed on hold"),
    "Cancelled": ("Program Manager", "Cancelled by Program Manager"),
}

SEASONS = [
    # name, index, submission window start, end, funding letter date, report deadline
    ("FY2024-25", 1, date(2023, 4, 3), date(2023, 8, 31), date(2024, 4, 15)),
    ("FY2025-26", 2, date(2024, 4, 1), date(2024, 8, 30), date(2025, 4, 15)),
    ("FY2026-27", 3, date(2025, 4, 7), date(2025, 8, 29), None),
]
SEASON_SIZE = {"FY2024-25": 150, "FY2025-26": 165, "FY2026-27": 180}


def rnd_name():
    return f"{random.choice(FIRST)} {random.choice(LAST)}"


def add_bdays(d, n):
    n = max(0, int(round(n)))
    while n > 0:
        d += timedelta(days=1)
        if d.weekday() < 5:
            n -= 1
    return d


def lognorm(mean, spread=0.5):
    mu = math.log(max(mean, 0.5)) - spread ** 2 / 2
    return random.lognormvariate(mu, spread)


def rand_date(a, b):
    return a + timedelta(days=random.randint(0, (b - a).days))


def money(x):
    return round(x / 10.0) * 10.0


def flags_of(item):
    fl = item[4].split("|")
    vendor = [f[2:] for f in fl if f.startswith("v:")][0]
    return set(f for f in fl if not f.startswith("v:")), vendor


# ---------------------------------------------------------------------------
# Build requests
# ---------------------------------------------------------------------------

requests = []
stage_history = []
approvals = []
checklists = []
it_rows = []
fac_rows = []
funding_rows = []
proc_rows = []
next_id = [1001]
dept_names = list(DEPARTMENTS)
dept_w = [DEPT_WEIGHT[d] for d in dept_names]
program_coord = {p: c for c, ps in COORDINATORS.items() for p in ps}


def new_id():
    rid = f"CR-{next_id[0]}"
    next_id[0] += 1
    return rid


def make_request(season, stream, submitted, base=None):
    sname, sidx = season[0], season[1]
    if base is None:
        dept = random.choices(dept_names, weights=dept_w)[0]
        program, sites, catalog = DEPARTMENTS[dept]
        site = random.choice(sites)
        item = random.choice(catalog)
        flags, vendor = flags_of(item)
        device = item[0]
        unit = money(random.uniform(item[1], item[2]))
        qty = random.randint(1, item[3])
        if "f" in flags and qty < 3 and random.random() < 0.5:
            qty = random.randint(3, max(3, item[3]))
        r = random.random()
        if "u" in flags:
            need = "Upgrade"
        elif stream == "Biomed risk list":
            need = random.choices(["Like-for-like Replacement", "Updated Model Replacement",
                                   "Net New Replacement"], [5, 4, 1])[0]
        else:
            need = random.choices(
                ["Like-for-like Replacement", "Updated Model Replacement", "Net New Replacement",
                 "New", "Expansion", "Upgrade"], [22, 20, 6, 22, 22, 8])[0]
        building = "Main Building"
        if site == "RGH" and dept in ("Adult ICU", "Operating Rooms", "Emergency", "Trauma Bay",
                                      "Radiology", "Nuclear Medicine", "Laboratory"):
            building = random.choice(["Main Building", "Summit Tower"])
        rec = dict(dept=dept, program=program, site=site, device=device, unit=unit, qty=qty,
                   flags=flags, vendor=vendor, need=need, building=building)
    else:
        rec = {k: base[k] for k in ("dept", "program", "site", "device", "unit", "qty", "flags",
                                     "vendor", "need", "building")}
        rec["unit"] = money(rec["unit"] * random.uniform(1.0, 1.08))  # quote refresh
    flags = rec["flags"]
    equipment = rec["unit"] * rec["qty"]
    it_path = ("t" in flags and random.random() < 0.55) or ("i" in flags and random.random() < 0.6)
    fac_path = ("r" in flags and random.random() < 0.75) or (random.random() < 0.04)
    it_cost = money(equipment * random.uniform(0.04, 0.12) * 1.3) if it_path else 0.0
    fac_cost = money(equipment * random.uniform(0.08, 0.30) * 1.3) if fac_path else 0.0
    service_years = 0
    service_cost = 0.0
    if rec["unit"] >= 40000 and random.random() < 0.55:
        service_years = random.randint(3, 7)
        service_cost = money(equipment * random.uniform(0.05, 0.09) * service_years)
    contingency = money(equipment * 0.15)
    total = equipment + it_cost + fac_cost + service_cost + contingency
    consumables = money(equipment * random.uniform(0.0, 0.08)) if "s" in flags or random.random() < 0.3 else 0.0
    annual_opex = money(service_cost / service_years if service_years else 0) + consumables
    if rec["need"] in ("New", "Expansion", "Net New Replacement", "Updated Model Replacement"):
        opex_type = random.choices(["No net new cost", "Net new, approved", "Net new, pending"], [3, 5, 2])[0]
    else:
        opex_type = "No net new cost"
    if annual_opex == 0:
        opex_type = "No net new cost"
    year1_consumables = "Yes" if rec["need"] != "Like-for-like Replacement" and consumables > 0 else "Not needed"
    unit = rec["unit"]
    category = "Minor" if unit < 10000 else "Capital"
    tests = sum([
        random.random() < 0.03,                 # 5+ vendors
        it_path and "t" in flags,               # IT database part
        fac_path,                               # renovation
        total > 500000,                         # competitive bid
        random.random() < 0.05,                 # several trials
        service_years >= 5,                     # multi-year service
        "s" in flags and consumables > 20000,   # many consumables
        total > 750000,                         # business case
        total > 1000000,                        # over $1M
        random.random() < 0.01,                 # first in province
    ])
    if category == "Capital" and tests >= 3:
        category = "Capital Project"
    fleet = "Yes" if "f" in flags and rec["qty"] >= 3 else "No"
    trial_type = "None"
    trial_status = "Not required"
    if rec["need"] in ("New", "Net New Replacement", "Updated Model Replacement") and random.random() < 0.3:
        trial_type = random.choices(["Department trial", "Site-wide trial"], [3, 1])[0]
        trial_status = random.choices(["Completed", "In progress", "Pending"], [6, 2, 2])[0]
    fast = (rec["need"] == "Like-for-like Replacement" and not it_path and not fac_path
            and stream != "Carry-forward" and random.random() < 0.45)
    coord = program_coord[rec["program"]]
    req = dict(
        request_id=new_id(), season=sname, season_index=sidx, stream=stream,
        title="", site_code=rec["site"], building=rec["building"], department=rec["dept"],
        program=rec["program"], device_type=rec["device"], vendor=rec["vendor"],
        need_type=rec["need"], category=category, quantity=rec["qty"], unit_price=unit,
        equipment_cost=equipment, it_cost=it_cost, facilities_cost=fac_cost,
        service_agreement_cost=service_cost, service_years=service_years, contingency=contingency,
        total_cost=total, annual_opex=annual_opex, opex_type=opex_type,
        year1_consumables=year1_consumables, is_imaging="Yes" if "i" in flags else "No",
        it_path="Yes" if it_path else "No", facilities_path="Yes" if fac_path else "No",
        trial_type=trial_type, trial_status=trial_status, shared_fleet=fleet,
        fast_track="Yes" if fast else "No", requestor=rnd_name(),
        program_manager=PROGRAMS[rec["program"]], coordinator=coord,
        submitted_date=submitted, has_final_quote="Yes" if random.random() < 0.82 else "No",
        carried_from_id="", carry_forward_count=0, biomed_asset_id="",
        _flags=flags,
    )
    verb = {"Like-for-like Replacement": "Replace", "Updated Model Replacement": "Replace with newer model",
            "Net New Replacement": "Replace with new device", "New": "New", "Expansion": "Add",
            "Upgrade": "Upgrade"}[rec["need"]]
    plural = "s" if rec["qty"] > 1 and not rec["device"].endswith("System") else ""
    req["title"] = f"{verb} {rec['device']}{plural} ({rec['qty']}) - {rec['dept']}"
    if stream == "Urgent replacement":
        req["title"] = f"Urgent: replace failed {rec['device']} - {rec['dept']}"
    return req, rec


def simulate(req, season):
    """Walk the request through its statuses and return the history."""
    sidx = season[1]
    current = sidx == 3
    slow = 1.2 if current else 1.0
    stream = req["stream"]
    if stream == "Carry-forward":
        path = CARRY_PATH
    elif req["fast_track"] == "Yes" or stream == "Urgent replacement":
        path = FAST_PATH
    else:
        path = FULL_PATH
    t = datetime.combine(req["submitted_date"], datetime.min.time()) + timedelta(hours=random.randint(8, 16))
    hist = [("Not Started", t)]
    # decide a hold or cancel
    hold_at, hold_reason, cancel_at = None, "", None
    roll = random.random()
    if stream != "Urgent replacement":
        if req["trial_status"] in ("Pending", "In progress") and roll < 0.40:
            hold_at, hold_reason = random.choice(["Completed- Request Initiation", "Approved- Clinical"]), "H2 Model not final"
        elif roll < 0.04:
            hold_at, hold_reason = "Completed- Request Initiation", "H1 Priority"
        elif roll < 0.09 and path is FULL_PATH:
            hold_at, hold_reason = random.choice(["Completed- Vendor Engagement", "Pending- Support Services"]), "H3 Scope not final"
        elif roll < 0.12:
            cancel_at = random.choice(["Completed- Request Initiation", "Approved- Clinical"])
    req["hold_reason"] = ""
    team_rows = []
    first = {
        "Pending- Request Initiation": (2, 25) if stream != "Urgent replacement" else (0, 2),
    }
    for i, status in enumerate(path[1:], start=1):
        prev = path[i - 1]
        if status == "Pending- Request Initiation":
            lo, hi = first[status]
            if stream == "Carry-forward":
                lo, hi = 1, 10
            gap = random.uniform(lo, hi) * slow
            if current and random.random() < 0.25:
                gap += random.uniform(10, 45)
        elif prev.startswith("Pending-") and prev != "Pending- Support Services":
            target = STAGE_TARGET.get(prev, 10)
            gap = lognorm(target * 0.75 * slow, 0.55)
            if stream == "Urgent replacement":
                gap = random.uniform(0.5, 3)
        elif prev == "Pending- Support Services":
            gap = None  # set from team answers
        else:
            gap = random.uniform(0.5, 5) * slow
        if prev == "Pending- Support Services":
            start = hist[-1][1].date()
            teams = list(STANDARD_TEAMS) + (["Imaging Biomed"] if req["is_imaging"] == "Yes" else [])
            last = start
            rejected = False
            for team in teams:
                bd = lognorm(TEAM_TARGET[team] * TEAM_SPEED[team] * slow, 0.5)
                ans_date = add_bdays(start, bd)
                resp = "Approve"
                if random.random() < 0.025:
                    resp = "Reject"
                    rejected = True
                team_rows.append([team, start, ans_date, resp])
                last = max(last, ans_date)
            # the flow checks every 2 days
            done = last + timedelta(days=(2 - (last - start).days % 2) % 2)
            t_next = datetime.combine(done, datetime.min.time()) + timedelta(hours=6)
            if rejected and hold_at is None:
                hold_at, hold_reason = "Pending- Support Services", "H3 Scope not final"
        else:
            t_next = hist[-1][1] + timedelta(days=gap, hours=random.randint(0, 6))
        if t_next.date() > AS_OF:
            break
        if hold_at == prev and hold_reason:
            hist.append(("On Hold", t_next))
            req["hold_reason"] = hold_reason
            break
        if cancel_at == prev:
            hist.append(("Cancelled", t_next))
            break
        hist.append((status, t_next))
    # approvals: answers after AS_OF or after a hold stay pending
    stop = hist[-1][1].date()
    for team, start, ans, resp in team_rows:
        if ans > AS_OF or (hist[-1][0] in ("On Hold", "Cancelled") and ans > stop and resp == "Approve"):
            approvals.append(dict(request_id=req["request_id"], team=team, requested_date=start,
                                  response_date="", response="Pending", target_business_days=TEAM_TARGET[team],
                                  turnaround_business_days="", within_target=""))
        else:
            bd = sum(1 for k in range((ans - start).days) if (start + timedelta(days=k + 1)).weekday() < 5)
            approvals.append(dict(request_id=req["request_id"], team=team, requested_date=start,
                                  response_date=ans, response=resp, target_business_days=TEAM_TARGET[team],
                                  turnaround_business_days=bd,
                                  within_target="Yes" if bd <= TEAM_TARGET[team] else "No"))
    return hist


def finish_request(req, hist, season):
    sidx = season[1]
    status, last_t = hist[-1]
    req["status"] = status
    req["status_date"] = last_t.date()
    approved_t = next((t for s, t in hist if s == "Approved- Senior Leadership"), None)
    req["approved_date"] = approved_t.date() if approved_t else ""
    end = approved_t.date() if approved_t else AS_OF
    req["days_open"] = (end - req["submitted_date"]).days
    req["days_in_status"] = (AS_OF - last_t.date()).days if not approved_t else 0
    n_ok = sum(1 for a in approvals if a["request_id"] == req["request_id"]
               and a["team"] in STANDARD_TEAMS and a["response"] == "Approve")
    w = STATUS_WEIGHT[status]
    if status == "Pending- Support Services":
        w = 0.60 + 0.25 / 7 * n_ok
    req["vetting_pct"] = round(min(w, 1.0), 4)
    req["support_approvals"] = n_ok
    if status == "Approved- Senior Leadership":
        req["sla_status"] = "Done"
    elif sidx < 3 or status == "Cancelled":
        req["sla_status"] = "Closed"
    elif status == "On Hold":
        req["sla_status"] = "On hold"
    elif req["days_open"] > 90:
        req["sla_status"] = "Overdue"
    else:
        req["sla_status"] = "On track"
    tgt = STAGE_TARGET.get(status)
    req["late_in_stage"] = "Yes" if (sidx == 3 and tgt and req["days_in_status"] > tgt) else "No"
    # stage history rows
    for k in range(1, len(hist)):
        s_from, t_from = hist[k - 1]
        s_to, t_to = hist[k]
        kind, label = MOVER[s_to]
        stage_history.append(dict(
            request_id=req["request_id"], step=k, from_status=s_from, to_status=s_to,
            changed_at=t_to.strftime("%Y-%m-%d %H:%M"), changed_by_type=kind,
            changed_by=req["coordinator"] if kind == "Coordinator" else (req["program_manager"] if kind == "Program Manager" else "Automation flow"),
            action=label, days_in_from_status=round((t_to - t_from).total_seconds() / 86400, 1)))
    # checklist
    reached = [s for s, _ in hist]
    if "Completed- Vendor Engagement" in reached or status == "Approved- Senior Leadership":
        docs = 10
    elif status == "Pending- Vendor Engagement":
        docs = random.randint(3, 9)
    elif "Vendor Engagement" in reached:
        docs = random.randint(1, 4)
    else:
        docs = 0 if req["fast_track"] == "No" else 2
    rev = dirs = ""
    if approved_t:
        rv = approved_t.date() + timedelta(days=random.randint(2, 10))
        if rv <= AS_OF:
            rev = rv
            dv = rv + timedelta(days=random.randint(1, 7))
            dirs = dv if dv <= AS_OF else ""
    checklists.append(dict(request_id=req["request_id"], vendor_docs_received=docs,
                           vendor_docs_required=10 if req["fast_track"] == "No" else 2,
                           year1_consumables=req["year1_consumables"], opex_type=req["opex_type"],
                           reviewed_by_lead_date=rev, signed_by_director_date=dirs))
    # IT path
    if req["it_path"] == "Yes" and "Pending- Support Services" in reached:
        start = next(t for s, t in hist if s == "Pending- Support Services").date()
        answers = {"os_fit": "Yes", "network_drops": "Yes", "data_storage": "Yes", "server_needs": "Yes"}
        for key in random.sample(list(answers), random.randint(1, 3)):
            answers[key] = "No"
        proposal = "Discovery" if req["total_cost"] > 400000 or random.random() < 0.2 else "Delivery"
        days = lognorm(60 if proposal == "Discovery" else 30, 0.45)
        done = start + timedelta(days=int(days))
        it_rows.append(dict(request_id=req["request_id"], intake_ticket_date=start + timedelta(days=random.randint(1, 5)),
                            os_fit=answers["os_fit"], network_drops=answers["network_drops"],
                            data_storage=answers["data_storage"], server_needs=answers["server_needs"],
                            proposal_type=proposal, it_estimate=req["it_cost"],
                            seed_funding_needed="Yes" if proposal == "Discovery" else "No",
                            privacy_review="Yes" if answers["data_storage"] == "No" or random.random() < 0.3 else "No",
                            security_review="Yes" if answers["network_drops"] == "No" and random.random() < 0.6 else "No",
                            completed_date=done if done <= AS_OF else "",
                            days_to_complete=int(days) if done <= AS_OF else ""))
    if req["facilities_path"] == "Yes" and "Pending- Support Services" in reached:
        start = next(t for s, t in hist if s == "Pending- Support Services").date()
        team = "Tower Facilities" if req["building"] == "Summit Tower" else "Facilities Operations"
        work = "Facilities Estimate Request" if req["facilities_cost"] > 30000 else "Minor Works"
        days = lognorm(70 if work == "Facilities Estimate Request" else 18, 0.5)
        done = start + timedelta(days=int(days))
        fac_rows.append(dict(request_id=req["request_id"], facilities_team=team, work_type=work,
                             requested_date=start, estimate=req["facilities_cost"],
                             quick_estimate="Yes" if work == "Facilities Estimate Request" and random.random() < 0.25 else "No",
                             completed_date=done if done <= AS_OF else "",
                             days_to_complete=int(days) if done <= AS_OF else ""))


# biomed risk list (issued each May 1 for seasons 2 and 3)
biomed_rows = []


def biomed_list(season, issue_date, n):
    out = []
    for k in range(n):
        dept = random.choices(dept_names, weights=dept_w)[0]
        program, sites, catalog = DEPARTMENTS[dept]
        item = random.choice(catalog)
        flags, vendor = flags_of(item)
        age = random.randint(2, 18)
        risk = random.choices([1, 2, 3, 4], [2, 3, 3, 2])[0]
        age_score = 0 if age < 5 else 1 if age < 8 else 2 if age < 11 else 3 if age < 14 else 4
        support = random.choices([0, 1, 2, 3, 4], [3, 3, 2, 1, 1])[0]
        if age > 12:
            support = min(4, support + 1)
        total = risk + age_score + support
        cost = money(random.uniform(item[1], item[2]))
        rec = "Yes" if total >= 7 and cost > 8000 else "No"
        out.append(dict(asset_id=f"BM-{season[1]}{k + 10001}", list_season=season[0], list_issued=issue_date,
                        site_code=random.choice(sites), department=dept, program=program,
                        device_type=item[0], age_years=age, risk_score=risk, age_score=age_score,
                        support_score=support, total_score=total, replacement_cost=cost,
                        recommended=rec, pm_decision="" if rec == "No" else "No response",
                        linked_request_id="", _vendor=vendor, _flags=flags))
    return out


season_reqs = {s[0]: [] for s in SEASONS}
prior_deferred = []
for season in SEASONS:
    sname, sidx, start, end, letter = season
    n = SEASON_SIZE[sname]
    pending_new = []
    # carry-forwards from the previous season
    for old in prior_deferred:
        if old["status"] == "Cancelled":
            continue
        if random.random() < 0.7:
            sub = rand_date(date(start.year, 4, 15), date(start.year, 6, 10))
            req, _ = make_request(season, "Carry-forward", sub, base=old["_rec"])
            req["carried_from_id"] = old["request_id"]
            req["carry_forward_count"] = old["carry_forward_count"] + 1
            req["fast_track"] = "No"
            req["title"] = old["title"]
            pending_new.append((req, old["_rec"]))
        elif random.random() < 0.5:
            # model changed: becomes a new request with full vetting
            sub = rand_date(date(start.year, 5, 1), end)
            req, rec = make_request(season, "New submission", sub, base=old["_rec"])
            req["need_type"] = "Updated Model Replacement" if "Replace" in old["need_type"] else old["need_type"]
            req["fast_track"] = "No"
            pending_new.append((req, rec))
    # biomed list
    blist = []
    if sidx >= 1:
        blist = biomed_list(season, date(start.year, 5, 1), 450 + 50 * sidx)
        biomed_rows.extend(blist)
        recs = [b for b in blist if b["recommended"] == "Yes"]
        random.shuffle(recs)
        for b in recs:
            r = random.random()
            if r < 0.14:
                b["pm_decision"] = "Request submitted"
            elif r < 0.26:
                b["pm_decision"] = "Added to existing request"
            elif r < 0.48:
                b["pm_decision"] = "Declined"
            elif r < 0.70:
                b["pm_decision"] = "Deferred to next season"
    else:
        recs = []
    # new + biomed + urgent requests
    biomed_new = [b for b in recs if b["pm_decision"] == "Request submitted"]
    count_new = n - len(pending_new)
    for k in range(max(count_new, len(biomed_new) + 10)):
        if k < len(biomed_new):
            b = biomed_new[k]
            sub = rand_date(date(start.year, 5, 15), end)
            req, rec = make_request(season, "Biomed risk list", sub)
            # point the request at the scored asset's department and device
            catalog = DEPARTMENTS[b["department"]][2]
            item = next(i for i in catalog if i[0] == b["device_type"])
            flags, vendor = flags_of(item)
            req2, rec2 = req, rec
            rec2.update(dept=b["department"], program=b["program"], site=b["site_code"], device=b["device_type"],
                        vendor=vendor, flags=flags)
            req2.update(department=b["department"], program=b["program"], site_code=b["site_code"],
                        device_type=b["device_type"], vendor=vendor, coordinator=program_coord[b["program"]],
                        program_manager=PROGRAMS[b["program"]], is_imaging="Yes" if "i" in flags else "No",
                        biomed_asset_id=b["asset_id"])
            req2["title"] = f"Replace {b['device_type']} ({req2['quantity']}) - {b['department']}"
            b["linked_request_id"] = req2["request_id"]
            pending_new.append((req2, rec2))
        else:
            stream = "Urgent replacement" if random.random() < 0.03 else "New submission"
            sub = rand_date(start, end) if stream == "New submission" else rand_date(start, min(AS_OF, end + timedelta(days=150)))
            req, rec = make_request(season, stream, sub)
            if stream == "Urgent replacement":
                req["need_type"] = "Like-for-like Replacement"
                req["fast_track"] = "Yes"
            pending_new.append((req, rec))
    # added-to-existing: link to a same-device request if one exists
    for b in recs:
        if b["pm_decision"] == "Added to existing request":
            match = [r for r, _ in pending_new if r["device_type"] == b["device_type"] and r["department"] == b["department"]]
            if match:
                b["linked_request_id"] = match[0]["request_id"]
            else:
                b["pm_decision"] = "Declined"
    pending_new.sort(key=lambda x: x[0]["submitted_date"])
    for req, rec in pending_new:
        hist = simulate(req, season)
        finish_request(req, hist, season)
        req["_rec"] = rec
        requests.append(req)
        season_reqs[sname].append(req)
    # prioritization and funding
    approved = [r for r in season_reqs[sname] if r["status"] == "Approved- Senior Leadership"]
    for r in season_reqs[sname]:
        r["priority_rank"] = ""
        r["program_rank"] = ""
        r["prioritization_outcome"] = ""
        r["funding_status"] = "Not submitted"
        r["funding_source"] = ""
        r["funded_amount"] = 0.0
        r["deferral_reason"] = ""
    prio_done = date(start.year, 11, 18)

    def score(r):
        s = random.uniform(0, 3)
        s += {"Like-for-like Replacement": 3, "Updated Model Replacement": 2.6, "Net New Replacement": 2.2,
              "Upgrade": 1.8, "New": 1.4, "Expansion": 1.0}[r["need_type"]]
        if r["stream"] == "Biomed risk list":
            s += 1.5
        if r["stream"] == "Urgent replacement":
            s += 10
        if r["stream"] == "Carry-forward":
            s += 0.4
        return s

    ranked = sorted(approved, key=score, reverse=True)
    if sidx < 3 or AS_OF >= prio_done:
        for i, r in enumerate(ranked, 1):
            r["priority_rank"] = i
            if r["trial_status"] in ("Pending", "In progress"):
                r["prioritization_outcome"] = "Subject to Trial"
            elif r["category"] == "Minor":
                r["prioritization_outcome"] = "Minor Route"
            else:
                r["prioritization_outcome"] = "Endorsed"
        by_prog = {}
        for r in ranked:
            by_prog.setdefault(r["program"], []).append(r)
        for prog, lst in by_prog.items():
            for i, r in enumerate(lst, 1):
                r["program_rank"] = i
    # funding decisions (seasons 1 and 2 are decided; season 3 is submitted)
    env = {fs[0]: fs[4 + sidx] * 0.62 for fs in FUNDING_SOURCES}

    def pick_source(r):
        if r["stream"] == "Urgent replacement":
            return "Carryover Reserve"
        if r["category"] == "Minor":
            return "Province Year-End Fund"
        if r["unit_price"] >= 100000:
            return "Province Major Capital"
        if r["it_cost"] > 0.15 * r["equipment_cost"] or (r["need_type"] == "Upgrade" and r["it_path"] == "Yes"):
            return "Province Digital Fund"
        if r["shared_fleet"] == "Yes" and random.random() < 0.35:
            return "Province Year-End Fund"
        if r["site_code"] == "RCH" and random.random() < 0.6:
            return "Children's Foundation Annual Grant"
        if r["site_code"] == "LMC" and random.random() < 0.6:
            return "Lakeview Foundation"
        if random.random() < 0.55:
            return "Province Minor Capital"
        return "Riverstone Foundation Donor Fund"

    for r in ranked:
        if not r["priority_rank"]:
            continue
        src = pick_source(r)
        r["funding_source"] = src
        if sidx == 3:
            r["funding_status"] = "Submitted"
            funding_rows.append(dict(request_id=r["request_id"], season=sname, funding_source=src,
                                     amount_requested=r["total_cost"], amount_allocated=0.0,
                                     decision="Submitted", decision_date=""))
            continue
        if r["prioritization_outcome"] == "Subject to Trial":
            r["funding_status"] = "Deferred"
            r["deferral_reason"] = "Trial not complete"
            decision, alloc = "Deferred", 0.0
        elif env[src] >= r["total_cost"]:
            env[src] -= r["total_cost"]
            decision, alloc = "Funded", r["total_cost"]
        elif env[src] >= 0.4 * r["total_cost"]:
            alloc = money(env[src])
            env[src] = 0
            decision = "Partially Funded"
        else:
            # try the donor fund before deferring (province first, then foundation)
            alt = "Riverstone Foundation Donor Fund"
            if src != alt and env[alt] >= r["total_cost"]:
                env[alt] -= r["total_cost"]
                src = alt
                r["funding_source"] = alt
                decision, alloc = "Funded", r["total_cost"]
            else:
                decision, alloc = "Deferred", 0.0
                r["deferral_reason"] = "Funding envelope used"
        r["funding_status"] = decision
        r["funded_amount"] = alloc
        ddate = letter if r["stream"] != "Urgent replacement" else r["approved_date"] + timedelta(days=random.randint(2, 10))
        funding_rows.append(dict(request_id=r["request_id"], season=sname, funding_source=src,
                                 amount_requested=r["total_cost"], amount_allocated=alloc,
                                 decision=decision, decision_date=ddate))
    for r in season_reqs[sname]:
        if sidx < 3 and r["status"] == "On Hold":
            r["deferral_reason"] = {"H1 Priority": "Not urgent this season", "H2 Model not final": "Trial not complete",
                                    "H3 Scope not final": "Scope not final"}.get(r["hold_reason"], "On hold")
    prior_deferred = [r for r in season_reqs[sname]
                      if r["funding_status"] == "Deferred" or (r["status"] == "On Hold" and r["hold_reason"] != "H1 Priority")
                      or (r["status"] == "On Hold" and random.random() < 0.5)]

# ---------------------------------------------------------------------------
# Procurement for funded requests
# ---------------------------------------------------------------------------
PROC_STAGES = ["Planning", "Pre-PO", "Post-PO", "Delivered", "Payment", "Reconciliation", "Handover complete"]
vendor_count = {}
for r in requests:
    if r["funding_status"] in ("Funded", "Partially Funded"):
        vendor_count[(r["season"], r["vendor"])] = vendor_count.get((r["season"], r["vendor"]), 0) + 1
po_seq = [450001]
for r in requests:
    if r["funding_status"] not in ("Funded", "Partially Funded"):
        continue
    f = next(x for x in funding_rows if x["request_id"] == r["request_id"])
    fdate = f["decision_date"]
    urgent = r["stream"] == "Urgent replacement"
    if urgent:
        target = fdate
    else:
        tm = random.choices(range(0, 9), [8, 9, 9, 8, 6, 5, 4, 3, 2])[0]
        y, m = fdate.year, fdate.month + tm
        y += (m - 1) // 12
        m = (m - 1) % 12 + 1
        target = date(y, m, 1)
    req_type = "Purchase Requisition" if r["category"] == "Minor" else "Capital Requisition"
    pre_start = max(target, fdate)
    req_date = pre_start + timedelta(days=random.randint(5, 30) if not urgent else random.randint(1, 4))
    po_date = req_date + timedelta(days=random.randint(4, 21) if not urgent else random.randint(1, 3))
    lead = random.randint(25, 90)
    if r["unit_price"] > 300000:
        lead = random.randint(110, 210)
    elif r["unit_price"] > 60000:
        lead = random.randint(50, 130)
    eta0 = po_date + timedelta(days=lead)
    slip = random.randint(10, 60) if random.random() < 0.28 else 0
    eta = eta0 + timedelta(days=slip)
    eta_check = po_date + timedelta(days=int(lead * 0.75))
    delivered = eta + timedelta(days=random.randint(-3, 3))
    inspection = delivered + timedelta(days=random.randint(2, 10))
    in_service = inspection + timedelta(days=random.randint(1, 14))
    invoice = delivered + timedelta(days=random.randint(0, 20))
    paid = invoice + timedelta(days=int(lognorm(26, 0.35)))
    match = random.choices(["Pass", "Fail - credit memo needed", "Fail - receipt not posted"], [88, 7, 5])[0]
    if match != "Pass":
        paid += timedelta(days=random.randint(10, 30))
    handover = in_service + timedelta(days=random.randint(5, 20))
    baseline = r["funded_amount"]
    first_quote = r["total_cost"]
    eq = r["equipment_cost"] * (baseline / r["total_cost"] if r["total_cost"] else 1)
    negotiated = money(eq * random.uniform(0.0, 0.08))
    trade_in = money(eq * random.uniform(0.02, 0.10)) if "Replacement" in r["need_type"] and random.random() < 0.3 else 0.0
    bundling = money(eq * random.uniform(0.01, 0.04)) if vendor_count.get((r["season"], r["vendor"]), 0) >= 3 and random.random() < 0.5 else 0.0
    overrun = money(eq * random.uniform(0.02, 0.08)) if random.random() < 0.06 else 0.0
    po_amount = baseline - negotiated - trade_in - bundling + overrun
    surplus = ""
    if "Replacement" in r["need_type"]:
        surplus = "Trade-in" if trade_in > 0 else random.choices(["Scrap", "Transfer", "Donation"], [5, 3, 2])[0]

    def on(d):
        return d if d <= AS_OF else ""

    row = dict(request_id=r["request_id"], season=r["season"], funding_source=r["funding_source"],
               funding_date=fdate, target_month=target, requisition_type=req_type,
               prepo_start_date=on(pre_start), requisition_date=on(req_date), po_number="", po_date=on(po_date),
               baseline_amount=baseline, first_quote_amount=first_quote, po_amount=po_amount if on(po_date) else "",
               negotiated_discount=negotiated if on(po_date) else "", trade_in_credit=trade_in if on(po_date) else "",
               bundling_discount=bundling if on(po_date) else "", overrun=overrun if on(po_date) else "",
               lead_time_days=lead if on(po_date) else "", eta_original=eta0 if on(po_date) else "",
               eta_check_date=eta_check if on(po_date) else "", eta_current=eta if on(po_date) else "",
               eta_slipped="Yes" if slip and on(po_date) else ("No" if on(po_date) else ""),
               delivered_date=on(delivered) if on(po_date) else "", inspection_date=on(inspection) if on(po_date) else "",
               in_service_date=on(in_service) if on(po_date) else "", invoice_date=on(invoice) if on(po_date) else "",
               invoice_amount="", paid_date=on(paid) if on(po_date) else "", three_way_match="",
               handover_date=on(handover) if on(po_date) else "", surplus_action=surplus,
               us_vendor_exemption="Yes" if r["vendor"] in ("BluePeak Respiratory", "Harbor Rehab Technologies") else "No",
               procurement_stage="")
    if row["po_date"]:
        row["po_number"] = f"PO-{po_seq[0]}"
        po_seq[0] += 1
    if row["invoice_date"]:
        row["invoice_amount"] = po_amount if match == "Pass" else money(po_amount * random.uniform(1.01, 1.05))
        row["three_way_match"] = match
    # stage
    if row["handover_date"]:
        st = "Handover complete"
    elif row["paid_date"]:
        st = "Reconciliation"
    elif row["invoice_date"]:
        st = "Payment"
    elif row["delivered_date"]:
        st = "Delivered"
    elif row["po_date"]:
        st = "Post-PO"
    elif row["prepo_start_date"]:
        st = "Pre-PO"
    else:
        st = "Planning"
    row["procurement_stage"] = st
    proc_rows.append(row)
    r["procurement_stage"] = st
for r in requests:
    r.setdefault("procurement_stage", "")

# effort hours (Riverstone's own weighting)
for r in requests:
    if r["stream"] == "Carry-forward":
        h = 2
    elif r["fast_track"] == "Yes":
        h = 3
    else:
        h = {"Minor": 4, "Capital": 10, "Capital Project": 30}[r["category"]]
        h += 6 if r["it_path"] == "Yes" else 0
        h += 6 if r["facilities_path"] == "Yes" else 0
        h += 4 if r["trial_type"] == "Site-wide trial" else 0
    r["effort_hours"] = h

# ---------------------------------------------------------------------------
# Renewals (operating funded)
# ---------------------------------------------------------------------------
renewals = []
renew_items = [("Service contract", "Ventilator fleet"), ("Service contract", "Patient monitor fleet"),
               ("Service contract", "CT Scanner"), ("Software licence", "Holter System"),
               ("Software licence", "Gait Analysis System"), ("Service contract", "Chemistry Analyzer"),
               ("Subscription", "Dose tracking software"), ("Service contract", "Steam Sterilizer"),
               ("Software licence", "Digital Slide Scanner"), ("Service contract", "Infusion pump fleet"),
               ("Subscription", "Fetal monitoring central station"), ("Service contract", "Ultrasound fleet")]
for k in range(80):
    ctype, item = random.choice(renew_items)
    dept = random.choices(dept_names, weights=dept_w)[0]
    program, sites, _ = DEPARTMENTS[dept]
    end = rand_date(date(2025, 10, 1), date(2027, 3, 31))
    annual = money(random.uniform(5000, 180000) if ctype == "Service contract" else random.uniform(3000, 60000))
    due = end - timedelta(days=90)
    if end <= AS_OF:
        status = random.choices(["Renewed", "Lapsed"], [9, 1])[0]
    elif due <= AS_OF:
        status = random.choice(["In review", "Renewed", "In review"])
    else:
        status = "Not started"
    check = "Approved" if status == "Renewed" else ("Pending" if status == "In review" else "Not started")
    renewals.append(dict(renewal_id=f"RN-{2001 + k}", department=dept, program=program, site_code=random.choice(sites),
                         item=f"{ctype} - {item}", contract_type=ctype,
                         vendor=random.choice([v[0] for v in VENDORS]), annual_cost=annual,
                         term_years=random.choice([1, 1, 2, 3]), current_end_date=end, renewal_due_date=due,
                         renewal_status=status, operating_budget_check=check,
                         funding_source="Department Operating Budget"))

# ---------------------------------------------------------------------------
# Season plan (milestones) for the current season, and last season done
# ---------------------------------------------------------------------------
milestones = []
plan = [
    ("1", "Initiation", "Season charter and timeline", "Capital Planning Lead", (4, 7), (4, 25)),
    ("1.1", "Initiation", "Charter review with Director", "Director, Capital Planning", (4, 21), (4, 25)),
    ("2", "Planning", "Coordinator onboarding and training", "Capital Planning Lead", (4, 28), (5, 23)),
    ("2.1", "Planning", "Support team training sessions", "Capital Planning Lead", (6, 2), (6, 13)),
    ("3", "Intake", "Carry-forward review with Program Managers", "Capital Coordinators", (4, 15), (7, 18)),
    ("3.1", "Intake", "Carry-forward quote refresh", "Capital Coordinators", (6, 2), (7, 31)),
    ("3.2", "Intake", "Biomed risk list issued", "Biomed", (5, 1), (5, 1)),
    ("3.3", "Intake", "Biomed decisions with Program Managers", "Capital Coordinators", (5, 5), (8, 15)),
    ("3.4", "Intake", "Submission portal announced", "Capital Planning Lead", (6, 2), (6, 2)),
    ("3.5", "Intake", "Submission portal open", "Capital Coordinators", (6, 2), (8, 29)),
    ("3.6", "Intake", "Program ranked lists received", "Program Managers", (8, 29), (9, 5)),
    ("4", "Vetting", "Vendor engagement complete", "Capital Coordinators", (6, 9), (9, 26)),
    ("4.1", "Vetting", "Support team engagement complete", "Capital Coordinators", (7, 7), (10, 24)),
    ("4.2", "Vetting", "Senior leadership approvals", "Capital Coordinators", (8, 4), (10, 24)),
    ("4.3", "Vetting", "Checklists reviewed and signed", "Capital Planning Lead", (9, 15), (10, 31)),
    ("5", "Prioritization", "Draft priority list", "Capital Planning Lead", (10, 20), (10, 24)),
    ("5.1", "Prioritization", "Foundation review of draft list", "Director, Capital Planning", (10, 27), (10, 31)),
    ("5.2", "Prioritization", "Prioritization meetings", "Director, Capital Planning", (11, 5), (11, 10)),
    ("5.3", "Prioritization", "COO endorsement", "Director, Capital Planning", (11, 17), (11, 18)),
    ("6", "Submission", "Foundation booklets", "Capital Planning Lead", (11, 10), (11, 28)),
    ("6.1", "Submission", "Province budget package", "Capital Planning Lead", (11, 10), (11, 28)),
    ("6.2", "Submission", "Final submission", "Director, Capital Planning", (12, 1), (12, 5)),
    ("7", "Closing", "Lessons learned and season report", "Capital Planning Lead", (12, 8), (12, 19)),
]
for sname, year in (("FY2025-26", 2024), ("FY2026-27", 2025)):
    for tid, phase, task, owner, (sm, sd), (fm, fd) in plan:
        s = date(year, sm, sd)
        f = date(year, fm, fd)
        if sname == "FY2025-26":
            fc = f + timedelta(days=random.choice([0, 0, 0, 3, 7]))
            pct = 1.0
        else:
            slip = random.choices([0, 0, 0, 4, 9, 15], [5, 5, 5, 3, 2, 1])[0]
            fc = f + timedelta(days=slip)
            if fc <= AS_OF:
                pct = 1.0
            elif s > AS_OF:
                pct = 0.0
            else:
                pct = round(min(0.95, (AS_OF - s).days / max(1, (fc - s).days)), 2)
        milestones.append(dict(season=sname, task_id=tid, phase=phase, task=task, owner_role=owner,
                               start_date=s, finish_date=f, forecast_finish_date=fc, pct_complete=pct))

# ---------------------------------------------------------------------------
# Weekly snapshots, rebuilt from the stage history
# ---------------------------------------------------------------------------
hist_by_req = {}
for h in stage_history:
    hist_by_req.setdefault(h["request_id"], []).append(h)
snapshots = []
for sname, s0, s1 in (("FY2025-26", date(2024, 4, 1), date(2024, 12, 16)), ("FY2026-27", date(2025, 4, 7), AS_OF)):
    d = s0
    while d <= s1:
        reqs = [r for r in season_reqs[sname] if r["submitted_date"] <= d]
        tot = cnt = vet = full = over = 0
        for r in reqs:
            st = "Not Started"
            for h in hist_by_req.get(r["request_id"], []):
                if datetime.strptime(h["changed_at"], "%Y-%m-%d %H:%M").date() <= d:
                    st = h["to_status"]
            if st == "Cancelled":
                continue
            cnt += 1
            tot += r["total_cost"]
            w = STATUS_WEIGHT[st]
            vet += w
            if st == "Approved- Senior Leadership":
                full += 1
            elif (d - r["submitted_date"]).days > 90 and st != "On Hold":
                over += 1
        snapshots.append(dict(snapshot_date=d, season=sname, requests=cnt, total_ask=round(tot, 2),
                              avg_vetting_pct=round(vet / cnt, 4) if cnt else 0, fully_approved=full,
                              overdue=over, source="Weekly snapshot flow"))
        d += timedelta(days=7)

# ---------------------------------------------------------------------------
# Write files
# ---------------------------------------------------------------------------
REQ_COLS = ["request_id", "season", "season_index", "stream", "title", "site_code", "building", "department",
            "program", "device_type", "vendor", "need_type", "category", "quantity", "unit_price",
            "equipment_cost", "it_cost", "facilities_cost", "service_agreement_cost", "service_years",
            "contingency", "total_cost", "annual_opex", "opex_type", "year1_consumables", "is_imaging",
            "it_path", "facilities_path", "trial_type", "trial_status", "shared_fleet", "fast_track",
            "has_final_quote", "requestor", "program_manager", "coordinator", "submitted_date", "status",
            "status_date", "approved_date", "hold_reason", "days_open", "days_in_status", "vetting_pct",
            "support_approvals", "sla_status", "late_in_stage", "priority_rank", "program_rank",
            "prioritization_outcome", "funding_status", "funding_source", "funded_amount", "deferral_reason",
            "procurement_stage", "carried_from_id", "carry_forward_count", "biomed_asset_id", "effort_hours"]

for r in requests:
    for k in ("unit_price", "equipment_cost", "it_cost", "facilities_cost", "service_agreement_cost",
              "contingency", "total_cost", "annual_opex", "funded_amount"):
        r[k] = round(float(r[k]), 2)

tables = {
    "sites": (["site_code", "site_name", "site_type"], [dict(zip(["site_code", "site_name", "site_type"], s)) for s in SITES]),
    "programs": (["program", "program_manager", "coordinator"],
                 [dict(program=p, program_manager=pm, coordinator=program_coord[p]) for p, pm in PROGRAMS.items()]),
    "departments": (["department", "program"], [dict(department=d, program=v[0]) for d, v in DEPARTMENTS.items()]),
    "people": (["person", "role", "weekly_request_hours", "season_capacity_hours"],
               [dict(person=c, role="Capital Coordinator", weekly_request_hours=30, season_capacity_hours=30 * 26) for c in COORDINATORS]
               + [dict(person=p, role=r, weekly_request_hours=h, season_capacity_hours=h * 26) for p, r, h in OTHER_PEOPLE]),
    "support_teams": (["team", "checks", "target_business_days", "applies_to"],
                      [dict(zip(["team", "checks", "target_business_days", "applies_to"], t)) for t in SUPPORT_TEAMS]),
    "funding_sources": (["funding_source", "source_type", "guaranteed", "spend_by_march_31", "rule",
                         "envelope_fy2024_25", "envelope_fy2025_26", "envelope_fy2026_27"],
                        [dict(zip(["funding_source", "source_type", "guaranteed", "spend_by_march_31", "rule",
                                   "envelope_fy2024_25", "envelope_fy2025_26", "envelope_fy2026_27"], f)) for f in FUNDING_SOURCES]),
    "vendors": (["vendor", "country", "contract_status"], [dict(zip(["vendor", "country", "contract_status"], v)) for v in VENDORS]),
    "requests": (REQ_COLS, requests),
    "stage_history": (["request_id", "step", "from_status", "to_status", "changed_at", "changed_by_type",
                       "changed_by", "action", "days_in_from_status"], stage_history),
    "approvals": (["request_id", "team", "requested_date", "response_date", "response", "target_business_days",
                   "turnaround_business_days", "within_target"], approvals),
    "checklist": (["request_id", "vendor_docs_received", "vendor_docs_required", "year1_consumables", "opex_type",
                   "reviewed_by_lead_date", "signed_by_director_date"], checklists),
    "it_assessments": (["request_id", "intake_ticket_date", "os_fit", "network_drops", "data_storage",
                        "server_needs", "proposal_type", "it_estimate", "seed_funding_needed", "privacy_review",
                        "security_review", "completed_date", "days_to_complete"], it_rows),
    "facilities_assessments": (["request_id", "facilities_team", "work_type", "requested_date", "estimate",
                                "quick_estimate", "completed_date", "days_to_complete"], fac_rows),
    "biomed_risk_list": (["asset_id", "list_season", "list_issued", "site_code", "department", "program",
                          "device_type", "age_years", "risk_score", "age_score", "support_score", "total_score",
                          "replacement_cost", "recommended", "pm_decision", "linked_request_id"], biomed_rows),
    "funding_decisions": (["request_id", "season", "funding_source", "amount_requested", "amount_allocated",
                           "decision", "decision_date"], funding_rows),
    "procurement": (["request_id", "season", "funding_source", "funding_date", "target_month", "requisition_type",
                     "prepo_start_date", "requisition_date", "po_number", "po_date", "baseline_amount",
                     "first_quote_amount", "po_amount", "negotiated_discount", "trade_in_credit",
                     "bundling_discount", "overrun", "lead_time_days", "eta_original", "eta_check_date",
                     "eta_current", "eta_slipped", "delivered_date", "inspection_date", "in_service_date",
                     "invoice_date", "invoice_amount", "paid_date", "three_way_match", "handover_date",
                     "surplus_action", "us_vendor_exemption", "procurement_stage"], proc_rows),
    "renewals": (["renewal_id", "department", "program", "site_code", "item", "contract_type", "vendor",
                  "annual_cost", "term_years", "current_end_date", "renewal_due_date", "renewal_status",
                  "operating_budget_check", "funding_source"], renewals),
    "milestones": (["season", "task_id", "phase", "task", "owner_role", "start_date", "finish_date",
                    "forecast_finish_date", "pct_complete"], milestones),
    "snapshots": (["snapshot_date", "season", "requests", "total_ask", "avg_vetting_pct", "fully_approved",
                   "overdue", "source"], snapshots),
}


def fmt(v):
    if isinstance(v, (date, datetime)):
        return v.isoformat()
    return v


os.makedirs(CSV_DIR, exist_ok=True)
for name, (cols, rows) in tables.items():
    with open(os.path.join(CSV_DIR, f"{name}.csv"), "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(cols)
        for row in rows:
            w.writerow([fmt(row.get(c, "")) for c in cols])

# Excel workbook: one sheet per list, header in row 1, real dates and numbers
try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.worksheet.table import Table, TableStyleInfo
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    about = wb.active
    about.title = "about"
    lines = [
        "Riverstone Health Network - Capital Request Tracker data",
        "All data in this workbook is fictional. It was made by generator/generate_data.py.",
        f"As-of date: {AS_OF.isoformat()}",
        "Each sheet is one list from the request portal. Power Query reads the sheets by name.",
        "Keep the sheet names and the header row as they are, or the Power BI refresh will fail.",
    ]
    for i, line in enumerate(lines, 1):
        about.cell(row=i, column=1, value=line)
    about["A1"].font = Font(bold=True, size=14)
    about.column_dimensions["A"].width = 100
    for name, (cols, rows) in tables.items():
        ws = wb.create_sheet(name)
        ws.append(cols)
        for row in rows:
            vals = []
            for c in cols:
                v = row.get(c, "")
                vals.append(None if v == "" else v)
            ws.append(vals)
        for ci, c in enumerate(cols, 1):
            ws.column_dimensions[get_column_letter(ci)].width = max(12, min(40, len(c) + 4))
            if c.endswith("_date") or c in ("submitted_date", "list_issued", "target_month", "eta_original",
                                             "eta_current", "eta_check_date", "snapshot_date"):
                for cell in ws.iter_cols(min_col=ci, max_col=ci, min_row=2):
                    for x in cell:
                        x.number_format = "yyyy-mm-dd"
        ws.freeze_panes = "A2"
        ref = f"A1:{get_column_letter(len(cols))}{max(2, len(rows) + 1)}"
        tab = Table(displayName=f"tbl_{name}", ref=ref)
        tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        ws.add_table(tab)
    os.makedirs(os.path.dirname(XLSX_PATH), exist_ok=True)
    wb.save(XLSX_PATH)
except ImportError:
    print("openpyxl is not installed, so the Excel workbook was skipped. The CSV files were written.")

print("Rows written:")
for name, (cols, rows) in tables.items():
    print(f"  {name:24s} {len(rows):6d}")
