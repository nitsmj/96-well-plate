"""Automated tests for WellPlate Studio backend logic and Flask routes."""

from __future__ import annotations

import io
import os
import sys

import openpyxl
import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(__file__)))

from app import app
from plate_logic import compute_plate_analysis, generate_plate_pdf, index_to_alpha, inspect_spreadsheet_bytes


def _make_sample_xlsx() -> bytes:
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "PlateRead"
    # Place headers at row 2, col B..E, and data at C3:E4
    ws1["B2"] = "Row/Col"
    ws1["C2"] = 1
    ws1["D2"] = 2
    ws1["E2"] = 3
    ws1["B3"] = "A"
    ws1["C3"] = 0.050
    ws1["D3"] = 0.450
    ws1["E3"] = 0.850
    ws1["B4"] = "B"
    ws1["C4"] = 0.070
    ws1["D4"] = 0.040  # lower than blank mean -> tests negative result
    ws1["E4"] = 1.250

    ws2 = wb.create_sheet("Metadata")
    ws2["A1"] = "Sample"
    ws2["B1"] = "Conc"
    ws2["A2"] = "Drug X"
    ws2["B2"] = 10

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_index_to_alpha() -> None:
    assert index_to_alpha(0) == "A"
    assert index_to_alpha(7) == "H"
    assert index_to_alpha(25) == "Z"
    assert index_to_alpha(26) == "AA"


def test_inspect_xlsx_multi_sheet() -> None:
    xlsx_bytes = _make_sample_xlsx()
    res = inspect_spreadsheet_bytes(xlsx_bytes, "assay.xlsx")
    assert res["filename"] == "assay.xlsx"
    assert len(res["sheets"]) == 2
    s1, s2 = res["sheets"]
    assert s1["name"] == "PlateRead"
    assert s1["rows"] == 4
    assert s1["cols"] == 5
    # Coordinates preserved: C3 is row index 2, col index 2
    assert s1["data"][2][2] == 0.05
    assert s2["name"] == "Metadata"
    assert s2["data"][1][0] == "Drug X"


def test_inspect_csv() -> None:
    csv_bytes = b"0.1,0.2,0.3\n0.4,0.5,0.6\n"
    res = inspect_spreadsheet_bytes(csv_bytes, "plate.csv")
    assert len(res["sheets"]) == 1
    assert res["sheets"][0]["rows"] == 2
    assert res["sheets"][0]["cols"] == 3
    assert res["sheets"][0]["data"][1][2] == "0.6"


def test_inspect_unsupported_format() -> None:
    with pytest.raises(ValueError):
        inspect_spreadsheet_bytes(b"hello", "notes.docx")


def test_blank_subtraction_math_and_negative_preservation() -> None:
    plate = {
        "rows": 2,
        "cols": 3,
        "wells": {
            "A1": {"role": "blank", "label": "Blank", "rawValue": "0.050", "subtractBlank": True},
            "B1": {"role": "blank", "label": "Blank", "rawValue": "0.070", "subtractBlank": False},
            "A2": {"role": "sample", "label": "Drug A", "concentration": "10", "unit": "µM", "rawValue": "0.450", "subtractBlank": True},
            "B2": {"role": "sample", "label": "Drug A", "concentration": "10", "unit": "µM", "rawValue": "0.040", "subtractBlank": True},
            "A3": {"role": "control", "label": "Ctrl", "rawValue": "0.850", "subtractBlank": False},
        },
    }
    analysis = compute_plate_analysis(plate)
    assert analysis["blankIds"] == ["A1", "B1"]
    assert analysis["blankMean"] == pytest.approx(0.060)
    # Blank well itself must not be blank-subtracted
    assert analysis["wells"]["A1"]["subtractBlank"] is False
    assert analysis["wells"]["A1"]["correctedValue"] is None
    # Positive corrected
    assert analysis["wells"]["A2"]["correctedValue"] == pytest.approx(0.390)
    # Negative corrected preserved cleanly
    assert analysis["wells"]["B2"]["correctedValue"] == pytest.approx(-0.020)
    # Unselected well stays unsubtracted
    assert analysis["wells"]["A3"]["correctedValue"] is None
    # Replicate summary for Drug A 10 µM
    drug_grp = [g for g in analysis["replicates"] if g["label"] == "Drug A"][0] if "replicates" in analysis else [
        g for g in analysis["replicateSummary"] if g["label"] == "Drug A"
    ][0]
    assert drug_grp["n"] == 2
    assert drug_grp["meanRaw"] == pytest.approx(0.245)
    assert drug_grp["meanCorrected"] == pytest.approx(0.185)


@pytest.mark.parametrize(
    "rows,cols,label",
    [
        (2, 3, "6-Well"),
        (3, 4, "12-Well"),
        (4, 6, "24-Well"),
        (6, 8, "48-Well"),
        (8, 12, "96-Well"),
        (2, 13, "Custom 26-Well"),
    ],
)
def test_generate_pdf_layouts(rows: int, cols: int, label: str) -> None:
    plate = {
        "title": f"Test {label}",
        "notes": "570 nm absorbance",
        "rows": rows,
        "cols": cols,
        "plateLabel": label,
        "wells": {
            "A1": {"role": "blank", "label": "Media", "rawValue": "0.055", "subtractBlank": False},
            "A2": {"role": "sample", "label": "Treated", "concentration": "50", "unit": "µM", "rawValue": "0.755", "subtractBlank": True},
        },
    }
    pdf_bytes = generate_plate_pdf(plate)
    assert pdf_bytes.startswith(b"%PDF-")
    assert len(pdf_bytes) > 1500


def test_flask_routes() -> None:
    client = app.test_client()

    r_home = client.get("/")
    assert r_home.status_code == 200
    assert b"WellPlate Studio" in r_home.data

    r_health = client.get("/api/health")
    assert r_health.status_code == 200
    assert r_health.get_json() == {"status": "ok"}

    xlsx_bytes = _make_sample_xlsx()
    r_excel = client.post(
        "/api/excel/inspect",
        data={"file": (io.BytesIO(xlsx_bytes), "sample.xlsx")},
        content_type="multipart/form-data",
    )
    assert r_excel.status_code == 200
    body = r_excel.get_json()
    assert len(body["sheets"]) == 2

    r_pdf = client.post(
        "/api/export/pdf",
        json={
            "title": "MTT Plate",
            "rows": 8,
            "cols": 12,
            "plateLabel": "96-Well",
            "wells": {
                "A1": {"role": "blank", "label": "Blank", "rawValue": "0.04", "subtractBlank": False},
                "A2": {"role": "sample", "label": "S1", "concentration": "10", "unit": "µM", "rawValue": "0.54", "subtractBlank": True},
            },
        },
    )
    assert r_pdf.status_code == 200
    assert r_pdf.mimetype == "application/pdf"
    assert r_pdf.data.startswith(b"%PDF-")
