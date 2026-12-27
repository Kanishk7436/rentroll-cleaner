"""
End-to-end: generate the sample export, clean it, validate it - then corrupt the
cleaned workbook in ways a bad transform would, and check the validator fails.
"""

import shutil
import subprocess
import sys
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ["generate_sample_data.py", "clean_rent_roll.py", "validate_rent_roll.py"]


def run(script, cwd):
    return subprocess.run([sys.executable, script], cwd=cwd, capture_output=True, text=True)


@pytest.fixture
def workdir(tmp_path):
    for name in SCRIPTS:
        shutil.copy(ROOT / name, tmp_path / name)
    assert run("generate_sample_data.py", tmp_path).returncode == 0
    cleaned = run("clean_rent_roll.py", tmp_path)
    assert cleaned.returncode == 0, cleaned.stderr
    return tmp_path


def report(workdir):
    return (workdir / "validation_report.txt").read_text()


def validate(workdir):
    """Run the validator; return (exit code, its printed summary, the report file)."""
    result = run("validate_rent_roll.py", workdir)
    return result.returncode, result.stdout, report(workdir)


def edit_cleaned(workdir, unit, column, value):
    """Overwrite one cell of the cleaned workbook, found by unit and column header."""
    path = workdir / "Rent_Roll_Organized.xlsx"
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    headers = [c.value for c in ws[1]]
    col = headers.index(column) + 1
    for row in ws.iter_rows(min_row=2):
        if str(row[0].value) == str(unit):
            ws.cell(row=row[0].row, column=col, value=value)
            break
    else:
        raise AssertionError(f"unit {unit} not found")
    wb.save(path)


def test_clean_output_has_one_row_per_unit(workdir):
    cleaned = pd.read_excel(workdir / "Rent_Roll_Organized.xlsx")
    assert cleaned["Unit"].tolist() == [101, 102, 201, 202, 301, 302, 401, 402]
    assert {"Total Charges", "Move In", "Lease Expiration", "Balance"} <= set(cleaned.columns)
    charge_cols = cleaned.columns[cleaned.columns.get_loc("Amount"):cleaned.columns.get_loc("Total Charges")]
    sums = cleaned[charge_cols].fillna(0).sum(axis=1)
    assert (sums - cleaned["Total Charges"].fillna(0)).abs().max() < 0.01


def test_validator_passes_a_correct_clean(workdir):
    code, summary, text = validate(workdir)
    assert code == 0, summary
    assert "Result: PASS" in text
    for line in ("Missing/extra units: 0 / 0", "Metadata mismatches: 0", "Charge mismatches: 0"):
        assert line in summary


def test_validator_catches_a_changed_charge(workdir):
    edit_cleaned(workdir, 101, "outpark", 55)
    code, summary, text = validate(workdir)
    assert code != 0 and "Result: FAIL" in text
    assert "Charge mismatches: 0" not in summary


def test_validator_catches_a_changed_lease_date(workdir):
    edit_cleaned(workdir, 202, "Lease Expiration", "2030-01-01")
    code, summary, text = validate(workdir)
    assert code != 0 and "Result: FAIL" in text
    assert "Metadata mismatches: 0" not in summary


def test_validator_catches_a_dropped_unit(workdir):
    path = workdir / "Rent_Roll_Organized.xlsx"
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    for row in ws.iter_rows(min_row=2):
        if str(row[0].value) == "301":
            ws.delete_rows(row[0].row)
            break
    wb.save(path)
    code, summary, text = validate(workdir)
    assert code != 0 and "Result: FAIL" in text
    assert "Missing/extra units: 0 / 0" not in summary
