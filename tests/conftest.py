import pytest

from vba import mac


@pytest.fixture(autouse=True)
def files_folder(tmp_path, monkeypatch):
    """Never the user's own folders for files that macros use and snapshots: prune deletes there."""
    folder = tmp_path / "work-files"
    monkeypatch.setattr(mac, "FILES", folder)
    monkeypatch.setattr(mac, "SNAPSHOTS", tmp_path / "excel-snapshots")
    return folder
