# Specialist distribution

Every pull request builds and imports the wheel in a fresh environment. The wheel and SHA256SUMS are attached to CI as `wheel-<commit>`. On main the same tested files are published as GitHub Release assets under `v<package version>`. Change the version in pyproject.toml and refresh uv.lock whenever the wheel changes. Existing releases are compared byte for byte before reuse.

Consumers pin the distribution version and verify the wheel SHA-256 before installation. For version 0.1.0, use the asset `reporting_system_documentalist-0.1.0-py3-none-any.whl` in the [releases](https://github.com/MichalBoczula/reporting-system-documentalist/releases). The supervisor integration check can consume the PR artifact before the first release.

