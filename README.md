# Reporting System Documentalist

Version 0.3.0 renders a board workbook and presentation from the same approved Finance output. Three-department editions include a personnel cost comparison, a monthly cost-center and category breakdown in Excel, and a board slide explaining the combined cost. Two-department editions retain the original layout.

```python
from reporting_system_documentalist import render, stage

files = render(report, edition="H1-2026", revision=1)  # keys: xlsx, pptx
handoff = stage(report, "H1-2026", 1, private_blob_container)
```

The workbook contains the summary, chart data, complete financial metrics, findings, metric links, and row-level evidence. The board deck presents the period, revision, financial measures, a native editable chart when numeric data is available, findings and a source index. Missing ratios use a dash. The workbook retains full finding and source text.

Both Office files are reopened to check edition metadata, approved figures and chart data before staging. The Azure SDK writes private edition paths of the form editions/<edition>/r<revision>/report.xlsx and report.pptx. Each successful write is read back and hashed. Retrying an identical report reuses matching bytes. Changed content at the same revision fails and requires a new revision. A storage failure can leave one private file. The function returns a publication handoff only after checking both files. The supervisor owns the atomic catalog publication.

## Development

Use Python 3.14 and uv. Run `uv sync --locked`, `uv run ruff check src tests tools`, `uv run ruff format --check src tests tools` and `uv build`. Set `RS_CONTRACT_DIR` to the supervisor's contracts/v1 directory for pytest. Set `RS_AZURITE` to the connection string of a disposable Blob emulator to run the SDK integration test. CI runs both the recovery test and the Azurite test.

To generate the sample board pack, install the Sales, Production, HR and Finance packages from the revisions pinned in CI using `uv pip install`. Run `uv run --no-sync python tools/reference_board_pack.py "$RS_CONTRACT_DIR" ./board-pack`. CI also exports the example deck to PDF and checks the rendered page count and headline figures. The downloadable board-pack-H1-2026 workflow artifact includes the two Office files and the rendered preview.
