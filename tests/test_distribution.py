from importlib.metadata import distribution

import reporting_system_documentalist


def test_distribution_includes_importable_package() -> None:
    package = distribution("reporting-system-documentalist")

    assert package.metadata["Name"] == "reporting-system-documentalist"
    assert reporting_system_documentalist.__spec__ is not None
