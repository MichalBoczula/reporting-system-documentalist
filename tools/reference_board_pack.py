"""Generate the board artifact from the pinned departmental and financial source packages."""

import json
import sys
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from openpyxl import load_workbook
from reporting_system_financial_analyst import analyze as financial_analysis
from reporting_system_production_analyst import analyze as production_analysis
from reporting_system_sales_analyst import analyze as sales_analysis

from reporting_system_documentalist import render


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
    report = financial_analysis(payload)
    pair = render(report, "H1-2026", 1)
    book = load_workbook(BytesIO(pair["xlsx"]), read_only=True)
    metrics = {row[0]: row[2] for row in list(book["Metrics"].values)[1:]}
    assert metrics["period/net_revenue_pln"] == 10510
    assert metrics["comparison/net_revenue_pln"] == 8000
    assert metrics["delta/net_revenue_pln"] == 2510
    assert metrics["period/investment_pln"] == 83000
    book.close()
    destination.mkdir(parents=True, exist_ok=True)
    for ext, data in pair.items():
        (destination / f"H1-2026.{ext}").write_bytes(data)


if __name__ == "__main__":
    main(Path(sys.argv[1]), Path(sys.argv[2]))
