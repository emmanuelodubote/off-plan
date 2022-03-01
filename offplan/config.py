"""Fixed facts about the fictional company and the budget it set for the year."""

FY = 2022
COMPANY = "Pecan Ridge Mechanical"
TAGLINE = "Fictional commercial HVAC contractor, Texas. Synthetic data, illustrative only."
SEED = 2026

MONTHS = list(range(1, 13))
MONTH_LABELS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]

# P&L lines in report order: (line, section). Section decides the sign of a variance.
LINES = [
    ("Installation revenue", "Revenue"),
    ("Service revenue", "Revenue"),
    ("Parts revenue", "Revenue"),
    ("Materials", "Cost of sales"),
    ("Direct labor", "Cost of sales"),
    ("Subcontractors", "Cost of sales"),
    ("Fleet & fuel", "Cost of sales"),
    ("Salaries & benefits", "Operating expense"),
    ("Rent & facilities", "Operating expense"),
    ("Marketing", "Operating expense"),
    ("Software & IT", "Operating expense"),
    ("Insurance", "Operating expense"),
    ("Professional fees", "Operating expense"),
    ("Travel & meals", "Operating expense"),
]
SECTION = dict(LINES)

# Chart of accounts: account -> (name, P&L line)
ACCOUNTS = {
    4000: ("Installation revenue", "Installation revenue"),
    4100: ("Service revenue", "Service revenue"),
    4200: ("Parts sales", "Parts revenue"),
    5000: ("Equipment & materials", "Materials"),
    5100: ("Field labor", "Direct labor"),
    5200: ("Subcontractors", "Subcontractors"),
    5300: ("Fleet, fuel & maintenance", "Fleet & fuel"),
    6000: ("Office salaries & benefits", "Salaries & benefits"),
    6100: ("Rent & facilities", "Rent & facilities"),
    6200: ("Marketing", "Marketing"),
    6300: ("Software & IT", "Software & IT"),
    6400: ("Insurance", "Insurance"),
    6500: ("Professional fees", "Professional fees"),
    6600: ("Travel & meals", "Travel & meals"),
}
LINE_ACCOUNT = {line: acct for acct, (_, line) in ACCOUNTS.items()}

# Counterparties and the account each one normally posts to. "Multiple" means the
# counterparty legitimately posts to several accounts, so it cannot be checked.
# All names are invented.
PARTIES = {
    "Project billing": 4000,
    "Service billing": 4100,
    "Parts billing": 4200,
    "Trinity Supply Co": 5000,
    "Pecos Copper & Coil": 5000,
    "Brazos Equipment": 5000,
    "Llano Controls": 5000,
    "Payroll - field": 5100,
    "Rio Grande Ductwork": 5200,
    "Sabine Electrical": 5200,
    "Hill Country Cranes": 5200,
    "Fleet fuel card": 5300,
    "Lone Oak Truck Service": 5300,
    "Payroll - office": 6000,
    "Northpark Properties": 6100,
    "Bright Signal Media": 6200,
    "Bluestem Print": 6200,
    "FieldOps Cloud": 6300,
    "Ledgerly": 6300,
    "Deskware Suite": 6300,
    "Prairie Mutual Insurance": 6400,
    "Harlan & Pike CPAs": 6500,
    "Ortiz Law": 6500,
    "Corporate card": "Multiple",
}

# ---- Budget drivers -------------------------------------------------------
# Monthly drivers (one value per month)
BUDGET_MONTHLY = {
    "Installation projects completed": [22, 24, 30, 32, 34, 30, 28, 28, 32, 34, 30, 24],
    "Service calls": [900, 850, 950, 1100, 1400, 1800, 2000, 1950, 1500, 1150, 950, 900],
    "Trucks in service": [58] * 6 + [62] * 6,
    "Office headcount": [38] * 12,
    "Marketing spend": [40000, 40000, 55000, 55000, 50000, 45000, 40000, 40000, 45000, 45000, 40000, 35000],
    "Professional fees": [18000, 18000, 78000, 18000, 18000, 18000, 18000, 18000, 18000, 18000, 18000, 24000],
}
MONTHLY_UNITS = {
    "Installation projects completed": "projects",
    "Service calls": "calls",
    "Trucks in service": "trucks",
    "Office headcount": "people",
    "Marketing spend": "$",
    "Professional fees": "$",
}

# Single-value drivers: name -> (value, unit)
BUDGET_RATES = {
    "Average installation project value": (85000, "$ per project"),
    "Average service ticket": (420, "$ per call"),
    "Parts sold per service call": (180, "$ per call"),
    "Materials cost, % of installation revenue": (0.42, "%"),
    "Parts cost, % of parts revenue": (0.60, "%"),
    "Field hours per installation project": (320, "hours"),
    "Field hours per service call": (2.5, "hours"),
    "Field labor rate, fully loaded": (46, "$ per hour"),
    "Subcontractors, % of installation revenue": (0.12, "%"),
    "Fleet cost per truck per month": (1900, "$"),
    "Office cost per head per month": (7800, "$"),
    "Rent & facilities per month": (62000, "$"),
    "Software & IT per month": (28000, "$"),
    "Insurance per month": (55000, "$"),
    "Travel & meals per month": (12000, "$"),
}

# Review thresholds: a variance is material if it passes BOTH.
MATERIALITY_USD = 25000
MATERIALITY_PCT = 0.05
