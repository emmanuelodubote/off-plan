"""Scores the recalculated workbook against the generator's answer key and clean truth, and runs the
reviewer's release tests (1 to 3) by editing a copy of the workbook and recalculating it.

Run: uv run python build.py --recalc && uv run pytest
"""

import datetime as dt
import shutil
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

from build import recalc
from offplan import config as C
from offplan import generate
from offplan.workbook import GL_FIRST, ROW, SUMMARY_ITEMS, SUMMARY_TABLE_TOP

OUT = Path(__file__).parents[1] / "output"
SRC = OUT / "Off_Plan_FY2022.xlsx"
RECALC = OUT / "recalculated" / "Off_Plan_FY2022.xlsx"
APPROVED_COL = 32  # GL_Detail column AF
REVIEW_COL = 31  # AE


@pytest.fixture(scope="module")
def wb():
    if not RECALC.exists():
        pytest.skip("run `python build.py --recalc` first")
    return openpyxl.load_workbook(RECALC, data_only=True)


@pytest.fixture(scope="module")
def ds():
    return generate.build()


def edited(tmp_path_factory, name, edit) -> openpyxl.Workbook:
    """Copy the workbook, apply `edit(workbook)`, recalculate in LibreOffice, return the values."""
    d = tmp_path_factory.mktemp(name)
    src = d / SRC.name
    shutil.copy(SRC, src)
    w = openpyxl.load_workbook(src)
    edit(w)
    w.save(src)
    return openpyxl.load_workbook(recalc(src, d / "rc"), data_only=True)


def grid(ws) -> pd.DataFrame:
    rows = {line: [ws.cell(row=ROW[line], column=4 + i).value for i in range(12)] for line, _ in C.LINES}
    return pd.DataFrame(rows, index=C.MONTHS).T


def column(wb, col) -> pd.Series:
    ws = wb["GL_Detail"]
    rows = [(ws.cell(row=r, column=2).value, ws.cell(row=r, column=col).value)
            for r in range(GL_FIRST, ws.max_row + 1) if ws.cell(row=r, column=2).value]
    return pd.DataFrame(rows, columns=["id", "v"]).set_index("id")["v"].fillna("")


def checks(wb) -> dict:
    ws = wb["Checks"]
    return {ws.cell(row=r, column=2).value: ws.cell(row=r, column=6).value
            for r in range(7, 40) if ws.cell(row=r, column=2).value and ws.cell(row=r, column=6).value}


def summary_block(wb):
    ws = wb["Summary"]
    table = [[ws.cell(row=SUMMARY_TABLE_TOP + i, column=c).value for c in range(3, 9)] for i in range(len(SUMMARY_ITEMS))]
    chart = [[ws.cell(row=r, column=c).value for c in (17, 18)] for r in range(7, 7 + len(C.LINES))]
    return table, chart


# ---------------------------------------------------------------- as built
def test_all_model_checks_pass(wb):
    st = checks(wb)
    assert len(st) == 18 and all(s == "OK" for s in st.values()), st


def test_budget_matches_drivers(wb, ds):
    pd.testing.assert_frame_equal(grid(wb["Budget"]).astype(float), ds.budget.astype(float), check_names=False)


def test_original_rules_find_every_detectable_error_with_the_right_label(wb, ds):
    f = column(wb, 20)
    key = ds.answer_key[ds.answer_key.detectable]
    assert f.reindex(key["id"]).tolist() == key["issue"].tolist()


def test_original_rules_flag_nothing_else(wb, ds):
    f = column(wb, 20)
    flagged = set(f[f != ""].index)
    assert flagged == set(ds.answer_key.loc[ds.answer_key.detectable, "id"])
    assert not flagged & set(ds.decoys["id"])


def test_review_flags_route_the_two_errors_the_rules_miss(wb, ds):
    r = column(wb, REVIEW_COL)
    r = r[r != ""]
    missed = ds.answer_key[~ds.answer_key.detectable].set_index("issue")["id"]
    assert r[missed["Duplicate"]] == "Possible duplicate"
    assert r[missed["Misposted"]] == "Card line: check account"
    # Besides those: the first copy of the duplicate pair, and one other posting reusing its invoice number
    assert sorted(r.value_counts().items()) == [("Card line: check account", 1), ("Invoice no. reused", 1),
                                                ("Possible duplicate", 1), ("Possible duplicate (first entry)", 1)]
    assert not set(r.index) & set(ds.decoys["id"])


def test_proposed_pnl_equals_truth_apart_from_the_two_review_items(wb, ds):
    diff = grid(wb["Adjusted"]).astype(float) - ds.truth
    missed = ds.answer_key[~ds.answer_key.detectable]
    expected = pd.DataFrame(0.0, index=diff.index, columns=diff.columns)
    for m in missed.itertuples():
        expected.loc[C.ACCOUNTS[m.account][1], m.post_date.month] += m.amount
        if m.issue == "Misposted":
            expected.loc[C.ACCOUNTS[m.true_account][1], m.post_date.month] -= m.amount
    pd.testing.assert_frame_equal(diff.round(2), expected.round(2), check_names=False)


def test_nothing_counts_as_approved_until_someone_approves(wb):
    pd.testing.assert_frame_equal(grid(wb["Approved"]), grid(wb["Actuals"]))


def test_summary_states_proposed_share(wb):
    assert round(wb["Summary"]["G7"].value, 3) == 0.315


# ---------------------------------------------------------------- release tests
def test_release_1_full_year_summary_ignores_the_month_picked(wb, tmp_path_factory):
    def pick_april(w):
        w["Variance"]["M2"] = "Single month"
        w["Variance"]["M3"] = "Apr"
    got = edited(tmp_path_factory, "t1", pick_april)
    assert got["Variance"]["P3"].value == 4  # the Variance sheet did switch to April
    assert summary_block(got) == summary_block(wb)
    assert all(s == "OK" for s in checks(got).values())


def test_release_2_appended_posting_is_picked_up(wb, ds, tmp_path_factory):
    last = GL_FIRST + len(ds.gl)

    def append(w):
        ws = w["GL_Detail"]
        for c, v in zip(range(2, 13), [9999, dt.datetime(C.FY, 6, 15), None, dt.datetime(C.FY, 6, 10), "Invoice",
                                       "Trinity Supply Co", "INV-99999", None, 5000, "Appended test posting",
                                       500000.0]):
            if v is not None:
                ws.cell(row=last, column=c, value=v)
    got = edited(tmp_path_factory, "t2", append)
    mat = ROW["Materials"]
    assert got["Actuals"].cell(row=mat, column=16).value == pytest.approx(
        wb["Actuals"].cell(row=mat, column=16).value + 500000)
    gl = got["GL_Detail"]
    assert gl.cell(row=last, column=13).value == "Materials"  # tests ran on the new row
    assert gl.cell(row=last, column=20).value in ("", None)  # and found nothing wrong with it
    st = checks(got)
    assert st["Import: ledger postings agree to the source extract count"] == "ERROR"
    assert st["Import: ledger dollars agree to the source extract total"] == "ERROR"
    assert st["Overall model status"] == "ERROR"


@pytest.mark.parametrize("cell,delta", [("K2", 1), ("K3", 1)])
def test_release_3_control_total_mismatch_fails(cell, delta, tmp_path_factory):
    def change(w):
        w["GL_Detail"][cell] = w["GL_Detail"][cell].value + delta
    got = edited(tmp_path_factory, f"t3{cell}", change)
    assert checks(got)["Overall model status"] == "ERROR"
    assert got["Cover"]["C8"].value == "ERROR"


def test_approving_every_flag_reproduces_the_truth(ds, tmp_path_factory):
    def approve(w):
        ws = w["GL_Detail"]
        ids = set(ds.answer_key["id"])
        for i, row in enumerate(ds.gl.itertuples(index=False)):
            if row.id in ids:
                ws.cell(row=GL_FIRST + i, column=APPROVED_COL, value="Yes")
    got = edited(tmp_path_factory, "appr", approve)
    pd.testing.assert_frame_equal(grid(got["Approved"]).astype(float).round(2), ds.truth.round(2), check_names=False)
    assert all(s == "OK" for s in checks(got).values())
    eb, er, ep = (got[s].cell(row=ROW["EBITDA"], column=16).value for s in ("Budget", "Actuals", "Approved"))
    assert round((er - ep) / (er - eb), 3) == 0.359
