"""Builds the synthetic year: budget, operating actuals and a general ledger with planted errors.

The clean ledger is generated first and kept as the "truth". Bookkeeping errors are then
planted into a copy, which is what the workbook receives. Every planted error is written to
an answer key, so the workbook's checks can be scored against it.
"""

from __future__ import annotations

import calendar
import datetime as dt
from dataclasses import dataclass

import numpy as np
import pandas as pd

from . import config as C


@dataclass
class Dataset:
    budget: pd.DataFrame  # index: line, columns: 1..12
    ops: pd.DataFrame  # index: metric, columns: 1..12 (actual operating volumes)
    gl: pd.DataFrame  # ledger as posted, with planted errors, ids assigned
    truth: pd.DataFrame  # correct P&L, index: line, columns: 1..12
    answer_key: pd.DataFrame  # one row per planted error
    decoys: pd.DataFrame  # legitimate entries that look suspicious


# ---------------------------------------------------------------- budget
def budget_pnl() -> pd.DataFrame:
    """Python mirror of the Budget sheet formulas (used to test the workbook)."""
    m, r = C.BUDGET_MONTHLY, {k: v for k, (v, _) in C.BUDGET_RATES.items()}
    rows = {}
    proj = np.array(m["Installation projects completed"], float)
    calls = np.array(m["Service calls"], float)
    inst = proj * r["Average installation project value"]
    svc = calls * r["Average service ticket"]
    parts = calls * r["Parts sold per service call"]
    rows["Installation revenue"] = inst
    rows["Service revenue"] = svc
    rows["Parts revenue"] = parts
    rows["Materials"] = inst * r["Materials cost, % of installation revenue"] + parts * r["Parts cost, % of parts revenue"]
    hours = proj * r["Field hours per installation project"] + calls * r["Field hours per service call"]
    rows["Direct labor"] = hours * r["Field labor rate, fully loaded"]
    rows["Subcontractors"] = inst * r["Subcontractors, % of installation revenue"]
    rows["Fleet & fuel"] = np.array(m["Trucks in service"]) * r["Fleet cost per truck per month"]
    rows["Salaries & benefits"] = np.array(m["Office headcount"]) * r["Office cost per head per month"]
    rows["Rent & facilities"] = np.full(12, r["Rent & facilities per month"], float)
    rows["Marketing"] = np.array(m["Marketing spend"], float)
    rows["Software & IT"] = np.full(12, r["Software & IT per month"], float)
    rows["Insurance"] = np.full(12, r["Insurance per month"], float)
    rows["Professional fees"] = np.array(m["Professional fees"], float)
    rows["Travel & meals"] = np.full(12, r["Travel & meals per month"], float)
    df = pd.DataFrame(rows, index=C.MONTHS).T
    return df.loc[[line for line, _ in C.LINES]]


# ---------------------------------------------------------------- helpers
def _day(rng, year, month, lo=1, hi=None) -> dt.date:
    last = calendar.monthrange(year, month)[1]
    return dt.date(year, month, int(rng.integers(lo, min(hi or last, last) + 1)))


def _split(rng, total: float, n: int, spread: float = 4.0) -> list[float]:
    """Split total into n positive amounts (cents) that add back exactly."""
    if n == 1:
        return [round(total, 2)]
    w = rng.dirichlet(np.full(n, spread))
    cents = np.floor(w * round(total * 100)).astype(int)
    cents[-1] += round(total * 100) - cents.sum()
    return [c / 100 for c in cents]


class _Ledger:
    def __init__(self, rng):
        self.rng = rng
        self.rows: list[dict] = []
        self.inv_seq: dict[str, int] = {}

    def invoice_no(self, party: str) -> str:
        """Each supplier numbers its invoices in its own format."""
        base = {"Trinity Supply Co": 10000, "Pecos Copper & Coil": 2000, "Brazos Equipment": 70000,
                "Llano Controls": 500}.get(party, 1000 + 1000 * (len(self.inv_seq) % 9))
        n = self.inv_seq.get(party, base) + int(self.rng.integers(1, 4))
        self.inv_seq[party] = n
        style = sum(map(ord, party)) % 3
        return [f"INV-{n:05d}", f"{n}", f"INV{n}"][style]

    def add(self, post, svc, typ, party, account, desc, amount, invoice="", ref="", **tags):
        row = dict(post_date=post, svc_date=svc, type=typ, party=party, invoice=invoice, ref=ref,
                   account=account, desc=desc, amount=round(float(amount), 2), uid=len(self.rows),
                   # where the entry truly belongs; planting errors changes account/post_date only
                   true_account=account, true_post=post, in_truth=True)
        row.update(tags)
        self.rows.append(row)
        return self.rows[-1]

    def bill(self, party, account, year, month, total, n, desc, **kw):
        for amt in _split(self.rng, total, n):
            d = _day(self.rng, year, month)
            self.add(d, d - dt.timedelta(days=int(self.rng.integers(0, d.day))), "Invoice", party,
                     account, desc, amt, invoice=self.invoice_no(party), **kw)


# ---------------------------------------------------------------- actual year
def _actual_drivers(rng):
    bm = C.BUDGET_MONTHLY
    proj_f = [1.0, 0.96, 1.03, 0.80, 0.78, 0.82, 1.0, 1.04, 1.10, 1.12, 1.08, 0.96]  # Q2 permit delays
    call_f = [1.02, 0.98, 1.0, 1.03, 1.05, 1.08, 1.17, 1.15, 1.04, 1.0, 0.98, 1.01]  # hot summer
    a = {}
    a["projects"] = [round(b * f) for b, f in zip(bm["Installation projects completed"], proj_f)]
    a["calls"] = [round(b * f) for b, f in zip(bm["Service calls"], call_f)]
    a["ticket"] = [420 * 0.98 * (1 + rng.normal(0, 0.01)) for _ in C.MONTHS]
    a["parts_per_call"] = [180 * 1.05 * (1 + rng.normal(0, 0.01)) for _ in C.MONTHS]
    a["mat_pct"] = [0.42] * 4 + [0.445] * 8  # copper price rise from May
    a["hrs_proj"] = 335
    a["hrs_call"] = 2.7
    a["rate"] = [46] * 5 + [49.5] * 3 + [47] * 4  # summer overtime, then a pay rise
    a["subs_pct"] = 0.13
    a["truck_cost"] = [1900 * 1.06 * (1 + rng.normal(0, 0.02)) for _ in C.MONTHS]
    a["headcount"] = [38] * 6 + [40] * 6
    a["head_cost"] = [7800 * (1 + rng.normal(0, 0.01)) for _ in C.MONTHS]
    a["marketing"] = [b * 0.85 * (1 + rng.normal(0, 0.03)) for b in bm["Marketing spend"]]
    a["prof"] = [b * (1 + rng.normal(0, 0.06)) for b in bm["Professional fees"]]
    a["travel"] = [12000 * (1 + rng.normal(0, 0.12)) for _ in C.MONTHS]
    return a


def _clean_ledger(rng) -> tuple[_Ledger, pd.DataFrame, list[dict]]:
    y = C.FY
    L = _Ledger(rng)
    a = _actual_drivers(rng)
    ops = {k: [] for k in ["Installation projects completed", "Service calls", "Field hours",
                           "Field labor rate", "Trucks in service", "Office headcount"]}
    accruals = []
    acr = iter(range(1, 999))

    # Opening accrual from December of the prior year: reversed and invoiced in January.
    L.add(dt.date(y, 1, 1), dt.date(y - 1, 12, 31), "Reversal", "Rio Grande Ductwork", 5200,
          "Reverse Dec accrual, duct work", -41250.00, ref="ACR-2512-01")
    L.add(dt.date(y, 1, 12), dt.date(y - 1, 12, 18), "Invoice", "Rio Grande Ductwork", 5200,
          "Duct work, Dec jobs", 41250.00, invoice=L.invoice_no("Rio Grande Ductwork"), ref="ACR-2512-01")

    for i, mo in enumerate(C.MONTHS):
        last = dt.date(y, mo, calendar.monthrange(y, mo)[1])
        # Revenue: one billing per completed project, weekly service and parts batches.
        n_proj = a["projects"][i]
        inst_total = 0.0
        for _ in range(n_proj):
            v = 85000 * 1.03 * rng.lognormal(0, 0.22)
            d = _day(rng, y, mo)
            L.add(d, d, "Billing", "Project billing", 4000, "Project completion billing", v,
                  invoice=f"PJ-{y}-{len(L.rows):04d}")
            inst_total += round(v, 2)
        svc_total = a["calls"][i] * a["ticket"][i]
        parts_total = a["calls"][i] * a["parts_per_call"][i]
        for k, (amt_s, amt_p) in enumerate(zip(_split(rng, svc_total, 4, 30), _split(rng, parts_total, 4, 30))):
            d = dt.date(y, mo, 7 * (k + 1))
            L.add(d, d, "Billing", "Service billing", 4100, f"Service billing week {k + 1}", amt_s,
                  invoice=f"SB-{y}{mo:02d}-{k + 1}")
            L.add(d, d, "Billing", "Parts billing", 4200, f"Parts billing week {k + 1}", amt_p,
                  invoice=f"PB-{y}{mo:02d}-{k + 1}")

        # Materials: invoices spread across four suppliers.
        mat = inst_total * a["mat_pct"][i] + parts_total * 0.60
        for party, share in zip(["Trinity Supply Co", "Pecos Copper & Coil", "Brazos Equipment", "Llano Controls"],
                                rng.dirichlet([8, 5, 4, 2])):
            L.bill(party, 5000, y, mo, mat * share, int(rng.integers(5, 11)), "Equipment and materials")

        # Field labor: semi-monthly payroll.
        hours = n_proj * a["hrs_proj"] + a["calls"][i] * a["hrs_call"]
        for k, amt in enumerate(_split(rng, hours * a["rate"][i], 2, 200)):
            d = dt.date(y, mo, 15) if k == 0 else last
            L.add(d, d, "Payroll", "Payroll - field", 5100, f"Field payroll {'1st' if k == 0 else '2nd'} half", amt,
                  invoice=f"PR-F-{y}{mo:02d}{'AB'[k]}")

        # Subcontractors: about 30% of each month's work is invoiced the next month, so it is accrued.
        subs = inst_total * a["subs_pct"]
        for party, share in zip(["Rio Grande Ductwork", "Sabine Electrical", "Hill Country Cranes"],
                                rng.dirichlet([6, 4, 2])):
            part = subs * share
            if party == "Rio Grande Ductwork":
                accrued = round(part * 0.30, 2)
                accruals.append((party, 5200, mo, accrued, "duct work"))
                part -= accrued
            L.bill(party, 5200, y, mo, part, int(rng.integers(2, 5)), "Subcontracted works")

        # Fleet: fuel card statement plus truck servicing.
        fleet = C.BUDGET_MONTHLY["Trucks in service"][i] * a["truck_cost"][i]
        fuel, maint = fleet * 0.7, fleet * 0.3
        L.add(last - dt.timedelta(days=2), last - dt.timedelta(days=3), "Invoice", "Fleet fuel card", 5300,
              "Fuel card statement", fuel, invoice=L.invoice_no("Fleet fuel card"))
        L.bill("Lone Oak Truck Service", 5300, y, mo, maint, 2, "Truck servicing")

        # Office payroll.
        for k, amt in enumerate(_split(rng, a["headcount"][i] * a["head_cost"][i], 2, 200)):
            d = dt.date(y, mo, 15) if k == 0 else last
            L.add(d, d, "Payroll", "Payroll - office", 6000, f"Office payroll {'1st' if k == 0 else '2nd'} half", amt,
                  invoice=f"PR-O-{y}{mo:02d}{'AB'[k]}")

        # Fixed monthly bills: identical amounts every month (these must not look like duplicates).
        d = dt.date(y, mo, 1)
        L.add(d, d, "Invoice", "Northpark Properties", 6100, "Office and yard lease", 62000.00,
              invoice=L.invoice_no("Northpark Properties"))
        for party, amt in [("FieldOps Cloud", 16500.00), ("Ledgerly", 4200.00), ("Deskware Suite", 7300.00)]:
            d = dt.date(y, mo, 3)
            L.add(d, d, "Invoice", party, 6300, "Monthly subscription", amt, invoice=L.invoice_no(party))
        d = dt.date(y, mo, 5)
        L.add(d, d, "Invoice", "Prairie Mutual Insurance", 6400, "Monthly premium", 55000.00,
              invoice=L.invoice_no("Prairie Mutual Insurance"))

        # Marketing.
        for party, share in zip(["Bright Signal Media", "Bluestem Print"], [0.75, 0.25]):
            L.bill(party, 6200, y, mo, a["marketing"][i] * share, 2, "Campaign costs")

        # Professional fees: the March audit fee is accrued and billed in April; legal is billed as incurred.
        prof = a["prof"][i]
        if mo == 3:
            accruals.append(("Harlan & Pike CPAs", 6500, mo, 60000.00, "year-end audit"))
            prof -= 60000
        L.bill("Harlan & Pike CPAs", 6500, y, mo, prof * 0.7, 1, "Accounting services")
        L.bill("Ortiz Law", 6500, y, mo, prof * 0.3, 1, "Legal services")

        # Corporate card: mostly travel, some client entertainment booked to marketing.
        for amt in _split(rng, a["travel"][i], 10, 3):
            d = _day(rng, y, mo)
            L.add(d, d, "Card", "Corporate card", 6600, "Travel and meals", amt)
        d = _day(rng, y, mo)
        L.add(d, d, "Card", "Corporate card", 6200, "Client entertainment", round(800 + rng.random() * 900, 2))

        ops["Installation projects completed"].append(n_proj)
        ops["Service calls"].append(a["calls"][i])
        ops["Field hours"].append(hours)
        ops["Field labor rate"].append(a["rate"][i])
        ops["Trucks in service"].append(C.BUDGET_MONTHLY["Trucks in service"][i])
        ops["Office headcount"].append(a["headcount"][i])

    # Accruals: booked on the last day, reversed on the 1st, invoice arrives mid-month with the same ref.
    for party, acct, mo, amt, what in accruals:
        ref = f"ACR-{C.FY % 100}{mo:02d}-{next(acr):02d}"
        last = dt.date(y, mo, calendar.monthrange(y, mo)[1])
        L.add(last, last, "Accrual", party, acct, f"Accrue {what}, invoice not yet received", amt, ref=ref)
        if mo < 12:  # the December reversal and invoice fall in next year's ledger
            first = dt.date(y, mo + 1, 1)
            L.add(first, last, "Reversal", party, acct, f"Reverse {what} accrual", -amt, ref=ref)
            inv_day = dt.date(y, mo + 1, int(rng.integers(8, 20)))
            L.add(inv_day, last - dt.timedelta(days=int(rng.integers(0, 20))), "Invoice", party, acct,
                  f"Invoice for accrued {what}", amt, invoice=L.invoice_no(party), ref=ref)

    ops_df = pd.DataFrame(ops, index=C.MONTHS).T
    return L, ops_df, []


# ---------------------------------------------------------------- decoys and planted errors
def _rows(L, **match):
    return [r for r in L.rows if all(r.get(k) == v for k, v in match.items())]



def _add_decoys(rng, L: _Ledger) -> list[dict]:
    """Legitimate entries that a careless check would flag."""
    decoys = []
    # Repeat orders: same supplier, same amount, a few days apart, different invoice numbers.
    for mo in (2, 6, 10):
        cands = [r for r in L.rows if r["party"] == "Trinity Supply Co" and r["post_date"].month == mo
                 and r["post_date"].day <= 20]
        src = cands[int(rng.integers(len(cands)))]
        d = src["post_date"] + dt.timedelta(days=int(rng.integers(2, 8)))
        row = L.add(d, d, "Invoice", src["party"], 5000, "Repeat order, same spec", src["amount"],
                    invoice=L.invoice_no(src["party"]))
        decoys.append({**row, "why_suspicious": "Same supplier and amount within days of an earlier invoice"})
    # Same invoice number, different supplier.
    for mo in (4, 8):
        src = next(r for r in L.rows if r["party"] == "Pecos Copper & Coil" and r["post_date"].month == mo)
        d = _day(rng, C.FY, mo)
        row = L.add(d, d, "Invoice", "Llano Controls", 5000, "Controls and sensors",
                    round(src["amount"] * 0.37, 2), invoice=src["invoice"])
        decoys.append({**row, "why_suspicious": "Invoice number already used by another supplier"})
    # December accrual left open: correct, the reversal belongs to next year.
    for r in _rows(L, type="Accrual"):
        if r["post_date"].month == 12:
            decoys.append({**r, "why_suspicious": "Accrual with no reversal in this year's ledger"})
    # Identical fixed bills every month.
    r = _rows(L, party="Northpark Properties")[1]
    decoys.append({**r, "why_suspicious": "Same supplier and amount as every other month"})
    return decoys


def _swap_digits(inv: str) -> str:
    digits = [i for i, ch in enumerate(inv) if ch.isdigit()]
    i, j = digits[-2], digits[-1]
    s = list(inv)
    s[i], s[j] = s[j], s[i]
    return "".join(s)


def _variant(inv: str) -> str:
    """Retype an invoice number the way a clerk might: drop the prefix or leading zeros."""
    core = inv.replace("INV-", "").replace("INV", "")
    return core.lstrip("0") if inv.startswith("INV") else f"INV-{int(core):05d}"


def _plant(rng, L: _Ledger) -> list[dict]:
    key = []
    inv = [r for r in L.rows if r["type"] == "Invoice" and r["ref"] == "" and r["post_date"].year == C.FY]

    def pick(party, month, ok=lambda r: True):
        cands = [r for r in inv if r["party"] == party and r["post_date"].month == month
                 and r["post_date"].day <= 22 and not r.get("planted") and ok(r)]
        r = cands[int(rng.integers(len(cands)))]
        r["planted"] = True
        return r

    # 1. Duplicates: the same bill entered again a few days later, invoice number retyped.
    for party, mo in [("Trinity Supply Co", 2), ("Pecos Copper & Coil", 5), ("Brazos Equipment", 7),
                      ("Trinity Supply Co", 9), ("Sabine Electrical", 10), ("Lone Oak Truck Service", 11)]:
        src = pick(party, mo)
        d = src["post_date"] + dt.timedelta(days=int(rng.integers(2, 9)))
        dup = L.add(d, src["svc_date"], "Invoice", party, src["account"], src["desc"], src["amount"],
                    invoice=_variant(src["invoice"]), planted=True, in_truth=False)
        key.append(dict(uid=dup["uid"], issue="Duplicate", detectable=True,
                        note=f"Re-entry of {src['invoice']} as {dup['invoice']}"))
    # A duplicate the rules cannot see: two digits swapped when retyped.
    src = pick("Brazos Equipment", 3, ok=lambda r: _swap_digits(r["invoice"]) != r["invoice"])
    d = src["post_date"] + dt.timedelta(days=4)
    dup = L.add(d, src["svc_date"], "Invoice", src["party"], src["account"], src["desc"], src["amount"],
                invoice=_swap_digits(src["invoice"]), planted=True, in_truth=False)
    key.append(dict(uid=dup["uid"], issue="Duplicate", detectable=False,
                    note=f"Re-entry of {src['invoice']} with digits swapped ({dup['invoice']})"))

    # 2. Unreversed accruals: the reversal was never posted, so the cost lands twice.
    for acc in [r for r in L.rows if r["type"] == "Accrual" and r["post_date"].month in (3, 6, 9)
                and (r["party"] != "Rio Grande Ductwork" or r["post_date"].month != 3)]:
        rev = next(r for r in L.rows if r["type"] == "Reversal" and r["ref"] == acc["ref"])
        rev["deleted"] = True
        key.append(dict(uid=acc["uid"], issue="Unreversed accrual", detectable=True,
                        note=f"Reversal of {acc['ref']} missing in month {acc['post_date'].month + 1}"))

    # 3. Misposted: right supplier, wrong account.
    for party, mo, wrong in [("Sabine Electrical", 2, 5000), ("FieldOps Cloud", 4, 6200),
                             ("Lone Oak Truck Service", 6, 6600), ("Pecos Copper & Coil", 8, 5200),
                             ("Northpark Properties", 10, 6300), ("Prairie Mutual Insurance", 11, 6500)]:
        r = pick(party, mo)
        key.append(dict(uid=r["uid"], issue="Misposted", detectable=True, true_account=r["account"],
                        note=f"Posted to {wrong}, belongs in {r['account']}"))
        r["account"] = wrong
    # A misposting the rules cannot see: a card purchase of materials booked to travel.
    d = _day(rng, C.FY, 5)
    card = L.add(d, d, "Card", "Corporate card", 5000, "Copper fittings, urgent job", 6840.00, planted=True)
    key.append(dict(uid=card["uid"], issue="Misposted", detectable=False, true_account=5000,
                    note="Card purchase of materials booked to travel; card has no default account"))
    card["account"] = 6600

    # 4. Cut-off: last month's bill booked this month with no accrual.
    for party, mo in [("Trinity Supply Co", 3), ("Bright Signal Media", 5), ("Brazos Equipment", 8),
                      ("Llano Controls", 10)]:
        r = pick(party, mo)
        r["post_date"] = dt.date(C.FY, mo + 1, int(rng.integers(2, 7)))
        r["svc_date"] = dt.date(C.FY, mo, min(r["svc_date"].day, 28))
        key.append(dict(uid=r["uid"], issue="Cut-off", detectable=True,
                        note=f"Month {mo} cost booked in month {mo + 1}"))
    # Prior-year bill booked in January: belongs in last year's accounts, not this year's.
    r = L.add(dt.date(C.FY, 1, 6), dt.date(C.FY - 1, 12, 19), "Invoice", "Pecos Copper & Coil", 5000,
              "Equipment and materials", 18420.00, invoice=L.invoice_no("Pecos Copper & Coil"),
              planted=True, in_truth=False)
    key.append(dict(uid=r["uid"], issue="Cut-off", detectable=True, note="Prior-year bill booked in January"))
    return key


# ---------------------------------------------------------------- assemble
def _pnl(gl: pd.DataFrame) -> pd.DataFrame:
    g = gl.assign(line=gl["account"].map(lambda a: C.ACCOUNTS[a][1]), month=gl["post_date"].map(lambda d: d.month))
    p = g.pivot_table(index="line", columns="month", values="amount", aggfunc="sum").reindex(
        index=[line for line, _ in C.LINES], columns=C.MONTHS).fillna(0.0)
    return p


def build() -> Dataset:
    rng = np.random.default_rng(C.SEED)
    L, ops, _ = _clean_ledger(rng)
    decoys = _add_decoys(rng, L)
    key = _plant(rng, L)
    t = pd.DataFrame([r for r in L.rows if r["in_truth"]])
    t = t[t["true_post"].map(lambda d: d.year) == C.FY]
    truth = _pnl(t.assign(account=t["true_account"], post_date=t["true_post"]))
    gl = pd.DataFrame([r for r in L.rows if not r.get("deleted")])
    gl = gl[gl["post_date"].map(lambda d: d.year) == C.FY]
    gl = gl.sort_values(["post_date", "uid"]).reset_index(drop=True)
    gl.insert(0, "id", np.arange(1, len(gl) + 1))
    uid_to_id = dict(zip(gl["uid"], gl["id"]))

    key_df = pd.DataFrame(key)
    key_df["id"] = key_df["uid"].map(uid_to_id)
    key_df = key_df.merge(gl[["id", "party", "account", "amount", "post_date"]], on="id")
    dec_df = pd.DataFrame(decoys)
    dec_df["id"] = dec_df["uid"].map(uid_to_id)

    # The ledger keeps only what a real extract would show.
    gl = gl[["id", "post_date", "svc_date", "type", "party", "invoice", "ref", "account", "desc", "amount", "uid"]]
    return Dataset(budget=budget_pnl(), ops=ops, gl=gl, truth=truth, answer_key=key_df,
                   decoys=dec_df[["id", "party", "invoice", "amount", "why_suspicious"]])
