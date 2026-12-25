import pathlib
import shutil
import subprocess
import sys

import pytest
from openpyxl import load_workbook

ROOT = pathlib.Path(__file__).resolve().parent.parent
BOOK = ROOT / "hedge_fund_nav_pack.xlsx"


def nav_by_hand(final=True):
    """The same month worked out again in plain Python, without reading the workbook."""
    opening_mv = 60000*52.40 + 25000*104.80 + 30000*88.10 + 80000*33.60 - 40000*41.30 - 55000*28.10 + 2000000*.985
    opening_nav = 5480000 + opening_mv + 2000000*.06*166/360 - 25000 - 6500 - 182000
    hwm = opening_nav / 14000
    units = 14000 + round(1000000 / hwm, 4)
    fixed = 1 if final else 0
    cash = 5480000 + 1000000 - 25000 - 6500 - 182000 + 60000 - 40000*.20
    cash += 45000 * (.55 if final else .50)
    cash += -20000*61.25 - 200 + 15000*54.10 - 150 + 10000*27.60 - 100 - 12000*33.95 - 120 - 15000*39.80 - 150 - 8000*63.10 - 80
    cash += fixed * (10000*55.20 - 100)
    mv = (45000 - 10000*fixed)*55.90 + (50000 if final else 25000)*53.10 + 35000*(91.60 if final else 88.10) + 92000*34.70
    mv += -25000*38.90 - 65000*28.95 + 28000*64.40 + 2000000*.989
    other = 92000*.30 + 2000000*.06*15/360 + 50000*1.10 - 9800 - 5000*91.20 - 50
    fees = round((opening_nav + 1000000)*.02*30/365, 2) + 6500 + round((40000*41.30 + 55000*28.10)*.01*30/360, 2)
    gross = cash + mv + other - fees
    fee = round(max(0, gross/units - hwm)*units*.20, 2)
    return gross - fee, units, fee


def values(path):
    return load_workbook(path, data_only=True)


def test_nav_matches_independent_calculation():
    nav, units, fee = nav_by_hand()
    s = values(BOOK)["Summary"]
    assert s["B7"].value == pytest.approx(nav, abs=.01)
    assert s["B8"].value == pytest.approx(units, abs=1e-6)
    assert s["B9"].value == pytest.approx(nav / units, abs=1e-6)
    assert values(BOOK)["Accruals"]["B27"].value == pytest.approx(fee, abs=.01)


def test_reconciliation_bridge_gives_the_draft_nav():
    nav, units, _ = nav_by_hand(final=False)
    assert values(BOOK)["Summary"]["B25"].value == pytest.approx(nav / units, abs=1e-6)


def test_all_checks_pass_and_no_formula_errors():
    wb = values(BOOK)
    assert all(wb["Checks"][f"C{r}"].value == "PASS" for r in range(5, 19))
    for ws in wb:
        for row in ws.iter_rows(values_only=True):
            assert not any(isinstance(v, str) and v.startswith("#") for v in row)


def test_every_formula_has_a_saved_value():
    formulas, saved = load_workbook(BOOK), values(BOOK)
    for ws in formulas:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    assert saved[ws.title][c.coordinate].value is not None, f"{ws.title}!{c.coordinate}"


def test_only_the_planted_breaks_are_found():
    r = values(BOOK)["Recon"]
    pos = {r[f"A{i}"].value: r[f"D{i}"].value for i in range(5, 13) if abs(r[f"D{i}"].value) > .001}
    cash = {r[f"A{i}"].value: round(r[f"D{i}"].value, 2) for i in range(16, 33) if abs(r[f"D{i}"].value) > .001}
    assert pos == {"BWE": 10000, "CDF": -25000, "DMT": 5000}
    assert cash == {"T006": -551900, "DIV-BWE": -2250, "WIRE-X": 1250}


@pytest.mark.skipif(not shutil.which("soffice"), reason="needs LibreOffice")
def test_draft_version_fails_the_right_checks(tmp_path):
    subprocess.run([sys.executable, ROOT / "build_workbook.py", tmp_path / "draft.xlsx", "Draft"], check=True)
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", tmp_path / "out", tmp_path / "draft.xlsx"], check=True)
    wb = values(tmp_path / "out/draft.xlsx")
    failed = {wb["Checks"][f"A{r}"].value for r in range(5, 19) if wb["Checks"][f"C{r}"].value == "FAIL"}
    assert failed == {"No unexplained position breaks", "No unexplained cash breaks", "No unexplained value differences",
                      "Every price used is within tolerance of the second source"}
    nav, units, _ = nav_by_hand(final=False)
    assert wb["Summary"]["B9"].value == pytest.approx(nav / units, abs=1e-6)
