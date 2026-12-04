import sys

import pytest

from vba import files, mac

REAL_OFFICE = str(files.OFFICE)


def refuse_office(event, args):
    """The user's Office folder holds their macro files and the tool's own; tests stay out of it. Reading it
    also makes macOS ask whatever runs the tests (a terminal, an agent) for access to another app's data."""
    if event in ("open", "os.remove", "os.rename", "os.mkdir", "os.listdir", "os.scandir", "shutil.copyfile") \
            and args and str(args[0]).startswith(REAL_OFFICE):
        raise PermissionError(f"a test reached the user's Office folder: {event} {args[0]}")


sys.addaudithook(refuse_office)


@pytest.fixture(autouse=True)
def no_office(tmp_path, monkeypatch):
    """Every Office location of the tool, in the test's own folder instead."""
    office = tmp_path / "Office"
    content = office / "User Content.localized"
    folders = {key: content / folder.relative_to(mac.CONTENT) for key, folder in mac.FOLDERS.items()}
    monkeypatch.setattr(files, "OFFICE", office)
    monkeypatch.setattr(mac, "GROUP", office)
    monkeypatch.setattr(mac, "CONTENT", content)
    monkeypatch.setattr(mac, "RESULT", office / "vba_result.txt")
    monkeypatch.setattr(mac, "LOADER", content / "Startup.localized/Excel/VBALoader.xlam")
    monkeypatch.setattr(mac, "FOLDERS", folders)
    for name in ("VBA_HOME", "VBA_WORD_FILE", "VBA_EXCEL_FILE", "VBA_POWERPOINT_FILE"):
        monkeypatch.delenv(name, raising=False)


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
    System Events asks whatever runs the tests (a terminal, an agent) for the Accessibility permission.
    A test that needs AppleScript fakes osa itself."""
    def refuse(script, *args, **kwargs):
        raise AssertionError(f"a test sent real AppleScript: {script.strip().splitlines()[0]} {args}")
    monkeypatch.setattr(mac, "osa", refuse)
