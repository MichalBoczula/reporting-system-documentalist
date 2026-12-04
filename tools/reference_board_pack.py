"""Generate the board artifact from the pinned departmental and financial source packages."""

import json
import sys
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from openpyxl import load_workbook
from reporting_system_financial_analyst import analyze as financial_analysis
from reporting_system_hr_analyst import analyze as hr_analysis
from reporting_system_production_analyst import analyze as production_analysis
from reporting_system_sales_analyst import analyze as sales_analysis

from reporting_system_documentalist import render


def hr_reference(contract_dir, payload):
    """Use the closed June example and explicit zero-activity submissions for the other H1 months."""
    fixtures = contract_dir.parent / "hr/v1/fixtures"
    blobs = {}
    refs = []
    for year in (2025, 2026):
        for number in range(1, 7):
            month = f"{year}-{number:02}"
            name = f"HR/{month}.xlsx"
            if month == "2026-06":
                content = (fixtures / "HR-2026-06-example.xlsx").read_bytes()
            else:
                book = load_workbook(fixtures / "HR-monthly-template.xlsx")
                book["Submission"]["B2"] = month
                book["Submission"]["E2"] = "Closed"
                buf = BytesIO()
                book.save(buf)
                book.close()
                content = buf.getvalue()
            blobs[name, "frozen-v1"] = content
            refs.append({"blob": name, "version_id": "frozen-v1"})
    request = {
        "run_id": payload["sales"]["run_id"],
        "department": "HR",
        "workbooks": refs,
        "period": payload["period"],
        "comparison": payload["comparison"],
    }
    return hr_analysis(request, lambda name, version: blobs[name, version]).handoff


def main(contract_dir, destination):
    payload = {
        "period": {"from_month": "2026-01", "through_month": "2026-06"},
        "comparison": {"from_month": "2025-01", "through_month": "2025-06"},
    }
    with ZipFile(contract_dir / "fixtures/h1-reference.zip") as archive:
        manifest = json.loads(archive.read("manifests/complete.json"))

        def read_blob(name, version):
            if version != "frozen-v1":
                raise ValueError("Unexpected fixture revision")
            return archive.read(name)

        for department, analyst in (("Sales", sales_analysis), ("Production", production_analysis)):
            paths = [p for p in manifest["workbooks"] if p.startswith(department + "/")]
            request = {
                "run_id": "h1-reference",
                "period": payload["period"],
                "comparison": payload["comparison"],
                "department": department,
                "products": {"blob": manifest["products"], "version_id": "frozen-v1"},
                "workbooks": [{"blob": p, "version_id": "frozen-v1"} for p in paths],
            }
            payload[department.lower()] = analyst(request, read_blob).handoff
    payload["hr"] = hr_reference(contract_dir, payload)
    report = financial_analysis(payload)
    pair = render(report, "H1-2026", 1)
    book = load_workbook(BytesIO(pair["xlsx"]), read_only=True)
    metrics = {row[0]: row[2] for row in list(book["Metrics"].values)[1:]}
    assert metrics["period/net_revenue_pln"] == 10510
    assert metrics["comparison/net_revenue_pln"] == 8000
    assert metrics["delta/net_revenue_pln"] == 2510
    assert metrics["period/investment_pln"] == 83000
    assert metrics["period/personnel_cost_pln"] == 4150.25
    assert metrics["period/combined_cost_pln"] == 20270.25
    assert metrics["comparison/combined_cost_pln"] == metrics["comparison/production_cost_pln"]
    assert book["Personnel costs"]["C4"].value == 1650.25
    assert book["Personnel costs"]["D4"].value == 0
    assert book["Personnel by cost center"].max_row == 4
    book.close()
    destination.mkdir(parents=True, exist_ok=True)
    for ext, data in pair.items():
        (destination / f"H1-2026.{ext}").write_bytes(data)


if __name__ == "__main__":
    main(Path(sys.argv[1]), Path(sys.argv[2]))
