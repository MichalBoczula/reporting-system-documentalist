"""Stage a verified edition in a private Azure Blob container."""

from urllib.parse import quote

from azure.core.exceptions import ResourceExistsError
from azure.storage.blob import ContentSettings

from .render import digest, render

MIME = {
    "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
}


def stage(report, edition, revision, container):
    """Return refs only once both immutable blobs can be read back and matched by SHA-256."""
    if edition in (".", ".."):
        raise ValueError("Invalid edition path segment")
    pair = render(report, edition, revision)
    refs = {"run_id": report["run_id"]}
    for ext, data in pair.items():
        checksum = digest(data)
        path = f"editions/{quote(edition, safe='')}/r{revision}/report.{ext}"
        blob = container.get_blob_client(path)
        try:
            blob.upload_blob(data, overwrite=False, content_settings=ContentSettings(content_type=MIME[ext]))
        except ResourceExistsError:
            pass  # A retry must verify the stored bytes, including after a partial earlier write.
        if digest(blob.download_blob().readall()) != checksum:
            raise ValueError(f"Existing edition bytes differ at {path}")
        refs[ext] = {"blob": path, "sha256": checksum}
    return refs
