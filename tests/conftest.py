import pytest

from vba import mac


@pytest.fixture(autouse=True)
def files_folder(tmp_path, monkeypatch):
    """Never the user's own folders for files that macros use and snapshots: prune deletes there."""
    folder = tmp_path / "work-files"
    monkeypatch.setattr(mac, "FILES", folder)
    monkeypatch.setattr(mac, "SNAPSHOTS", tmp_path / "excel-snapshots")
    return folder


@pytest.fixture(autouse=True)
def no_applescript(monkeypatch):
    """Never the user's own apps: a test that reaches real AppleScript would control an app that runs, and
    System Events asks whatever runs the tests (a terminal, Publish.app) for the Accessibility permission.
    A test that needs AppleScript fakes osa itself."""
    def refuse(script, *args, **kwargs):
        raise AssertionError(f"a test sent real AppleScript: {script.strip().splitlines()[0]} {args}")
    monkeypatch.setattr(mac, "osa", refuse)
