"""Fixture-only tests for required Windows setup artifacts and their checksums."""

import runpy
from pathlib import Path

import pytest

SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "release_checksums.py"
check = runpy.run_path(str(SCRIPT))["check"]


@pytest.fixture
def assets(tmp_path):
    for name in (
        "office-janitor.exe",
        "office-janitor-setup.exe",
        "office-janitor.msi",
        "office-janitor.26.22.0.nupkg",
        "office_janitor.whl",
        "office_janitor.tar.gz",
        "config.example.json",
    ):
        (tmp_path / name).write_bytes(name.encode())
    check(tmp_path, "26.22", write=True)
    return tmp_path


def test_all_assets_verify(assets):
    check(assets, "26.22")


@pytest.mark.parametrize("name", ["office-janitor-setup.exe", "office-janitor.msi"])
@pytest.mark.parametrize("change", ["missing", "empty", "wrong_hash"])
def test_failed_setup_integrity(assets, name, change):
    path = assets / name
    if change == "missing":
        path.unlink()
    else:
        path.write_bytes(b"" if change == "empty" else b"unexpected contents")
    with pytest.raises(ValueError):
        check(assets, "26.22")


def test_missing_checksum_manifest_fails(assets):
    (assets / "SHA256SUMS.txt").unlink()
    with pytest.raises(ValueError, match="SHA256SUMS.txt"):
        check(assets, "26.22")
