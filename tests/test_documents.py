import json
import os
from dataclasses import dataclass, field
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from unittest import TestCase, skipUnless

from azure.core.exceptions import ResourceExistsError
from azure.storage.blob import BlobServiceClient
from openpyxl import load_workbook
from pptx import Presentation

from reporting_system_documentalist import render, stage


def fixture():
    path = Path(os.environ["RS_CONTRACT_DIR"]) / "examples/handoffs.json"
    return json.loads(path.read_text())["FinanceOutput"]


@dataclass
class FakeContainer:
    blobs: dict = field(default_factory=dict)
    fail_deck: bool = False

    def get_blob_client(self, path):
        owner = self

        class Blob:
            def upload_blob(self, data, *, overwrite, content_settings):
                assert not overwrite and content_settings.content_type
                if owner.fail_deck and path.endswith(".pptx"):
                    raise OSError("second upload interrupted")
                if path in owner.blobs:
                    raise ResourceExistsError("already stored")
                owner.blobs[path] = data

            def download_blob(self):
                return self

            def readall(self):
                return owner.blobs[path]

        return Blob()


class DocumentTests(TestCase):
    def test_period_revision_numbers_and_data_chart(self):
        report = fixture()
        files = render(report, "H1-2026", 2)
        book = load_workbook(BytesIO(files["xlsx"]))
        deck = Presentation(BytesIO(files["pptx"]))
        self.assertEqual(book["Summary"]["B2"].value, 2)
        self.assertEqual(book["Metrics"]["C2"].value, 2510)
        self.assertEqual(book["Chart data"]["B2"].value, 2510)
        self.assertEqual(book["Evidence"]["F2"].value, "INV-4102-01")
        (chart,) = [s.chart for p in deck.slides for s in p.shapes if s.has_chart]
        self.assertEqual(chart.series[0].values, (2510.0,))
        self.assertEqual(len(deck.slides), 5)

    def test_no_metrics_and_untrusted_text(self):
        report = fixture()
        report["metrics"][0]["label"] = "=1+2"
        book = load_workbook(BytesIO(render(report, "edition", 1)["xlsx"]))
        self.assertEqual(book["Metrics"]["B2"].data_type, "s")
        report.update(metrics=[], findings=[])
        self.assertTrue(render(report, "empty", 1)["pptx"])

    def test_duplicate_and_unknown_metric_references(self):
        report = fixture()
        report["metrics"].append(report["metrics"][0])
        with self.assertRaisesRegex(ValueError, "metric ID"):
            render(report, "edition", 1)
        report["metrics"].pop()
        report["findings"][0]["metric_ids"] = ["missing"]
        with self.assertRaisesRegex(ValueError, "metric ID"):
            render(report, "edition", 1)

    def test_partial_upload_retry_and_edition_collision(self):
        report = fixture()
        store = FakeContainer(fail_deck=True)
        with self.assertRaisesRegex(OSError, "interrupted"):
            stage(report, "H1-2026", 1, store)
        self.assertEqual(list(store.blobs), ["editions/H1-2026/r1/report.xlsx"])
        store.fail_deck = False
        refs = stage(report, "H1-2026", 1, store)
        self.assertEqual(stage(report, "H1-2026", 1, store), refs)
        for ext in ("xlsx", "pptx"):
            self.assertEqual(sha256(store.blobs[refs[ext]["blob"]]).hexdigest(), refs[ext]["sha256"])
        report["metrics"][0]["value"] = 100
        with self.assertRaisesRegex(ValueError, "Existing edition bytes differ"):
            stage(report, "H1-2026", 1, store)

    @skipUnless(os.getenv("RS_AZURITE"), "Requires the Azurite test container")
    def test_azure_sdk_pair(self):
        service = BlobServiceClient.from_connection_string(os.environ["RS_AZURITE"], api_version="2023-11-03")
        container = service.create_container("board-pack-test")
        try:
            refs = stage(fixture(), "H1-2026", 1, container)
            self.assertEqual(stage(fixture(), "H1-2026", 1, container), refs)
            self.assertEqual(len(list(container.list_blobs())), 2)
        finally:
            container.delete_container()
