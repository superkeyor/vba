import json
import subprocess
import sys
from pathlib import Path

import pytest

from vba import VBAError, core, files, mcp

CODE = "Public Sub First()\n    Beep\nEnd Sub\n\nPublic Function Twice(n)\n    Twice = n * 2\nEnd Function\n"
NEW = "Public Sub First()\n    Debug.Print 1\nEnd Sub\n"


@pytest.fixture(autouse=True)
def closed(monkeypatch, tmp_path):
    monkeypatch.setenv("VBA_HOME", str(tmp_path / "home"))
    monkeypatch.setattr(files, "running", lambda host: False)


def make(app, folder):
    host = files.HOSTS[app]
    return host, files.build(host, CODE, folder / f"mine{host.dev[-5:]}")


@pytest.mark.parametrize("app", files.HOSTS)
def test_round_trip(app, tmp_path):
    host, path = make(app, tmp_path)
    before = path.read_bytes()
    assert [p["name"] for p in core.list_macros(host, path)["modules"]["Module1"]] == ["First", "Twice"]
    assert "Twice" in core.extract(host, ["Twice"], path)

    assert core.apply(host, NEW, path, dry_run=True)["files"][0]["changed"]
    assert path.read_bytes() == before and not (tmp_path / "home").exists()

    done = core.apply(host, NEW, path)["files"][0]
    assert done["replaced"] == ["First"] and files.Path(done["backup"]).read_bytes() == before
    assert "Debug.Print 1" in core.extract(host, ["First"], path)
    assert "n * 2" in core.extract(host, ["Twice"], path)

    after = path.read_bytes()
    assert not core.apply(host, NEW, path)["files"][0]["changed"]
    assert path.read_bytes() == after
    assert list(path.parent.glob(".vba-*")) == [] and len(list((tmp_path / "home" / files.ARCHIVES).iterdir())) == 1


def test_powerpoint_source_and_addin_stay_in_step(tmp_path):
    host, addin = make("powerpoint", tmp_path)
    files.retype(addin, tmp_path / "mine.pptm", host.retype[1], host.retype[0])
    with pytest.raises(VBAError, match="is the source"):
        core.apply(host, NEW, addin)
    assert len(core.apply(host, NEW, tmp_path / "mine.pptm")["files"]) == 2
    assert core.extract(host, ["First"], addin) == core.extract(host, ["First"], tmp_path / "mine.pptm")


def test_apply_refuses_while_the_app_runs(tmp_path, monkeypatch):
    host, path = make("word", tmp_path)      # a template: Word may have it loaded from anywhere
    before = path.read_bytes()
    monkeypatch.setattr(files, "running", lambda h: True)
    with pytest.raises(VBAError, match="quit Microsoft Word first: it may have mine.dotm open"):
        core.apply(host, NEW, path)
    assert path.read_bytes() == before


def document(tmp_path, folder=None):
    """A Word document with macros, which Word only has open with a lock file beside it."""
    host, template = make("word", tmp_path)
    path = (folder or tmp_path) / "Long name.docm"
    path.parent.mkdir(parents=True, exist_ok=True)
    files.retype(template, path, *reversed(host.retype))
    return host, path


def test_a_document_the_running_app_does_not_hold_can_change(tmp_path, monkeypatch):
    host, path = document(tmp_path)
    monkeypatch.setattr(files, "running", lambda h: True)
    assert core.apply(host, NEW, path)["files"][0]["changed"]


@pytest.mark.parametrize("why", ["lock", "short lock", "macro file", "office folder"])
def test_a_document_the_running_app_may_hold_is_refused(tmp_path, monkeypatch, why):
    host, path = document(tmp_path, files.OFFICE / "x" if why == "office folder" else None)
    if why == "lock":
        path.with_name("~$" + path.name).touch()
    if why == "short lock":                  # Word drops the first two letters of a long name
        path.with_name("~$" + path.name[2:]).touch()
    if why == "macro file":
        monkeypatch.setenv("VBA_WORD_FILE", str(path))
    monkeypatch.setattr(files, "running", lambda h: True)
    before = path.read_bytes()
    with pytest.raises(VBAError, match="quit Microsoft Word first: it may have Long name.docm open"):
        core.apply(host, NEW, path)
    assert path.read_bytes() == before
    monkeypatch.setattr(files, "running", lambda h: False)
    assert core.apply(host, NEW, path)["files"][0]["changed"]


def test_bad_files(tmp_path):
    host = files.HOSTS["word"]
    with pytest.raises(VBAError, match="word files are"):
        core.apply(host, NEW, tmp_path / "a.docx")
    with pytest.raises(VBAError, match="no such file"):
        core.list_macros(host, tmp_path / "a.dotm")


def test_unsupported_characters_are_refused(tmp_path):
    host, path = make("word", tmp_path)
    before = path.read_bytes()
    with pytest.raises(Exception):
        core.apply(host, 'Sub First()\n    MsgBox "你\U0001f600"\nEnd Sub\n', path)
    assert path.read_bytes() == before


@pytest.mark.parametrize("app", files.HOSTS)
def test_remove_and_restore(app, tmp_path):
    host, path = make(app, tmp_path)
    before = path.read_bytes()
    assert core.remove(host, ["FIRST"], path, dry_run=True)["files"][0]["changed"]
    assert path.read_bytes() == before and not (tmp_path / "home").exists()

    done = core.remove(host, ["FIRST"], path)["files"][0]
    assert done["removed"] == ["First"] and done["used_by"] == []
    assert [p["name"] for p in core.list_macros(host, path)["modules"]["Module1"]] == ["Twice"]
    with pytest.raises(VBAError, match="not found: First"):
        core.remove(host, ["First"], path)

    removed = path.read_bytes()
    name = core.restore(host, file=path)["backups"][0]
    assert "+Public Sub First" in core.restore(host, name, path, dry_run=True)["diff"] and path.read_bytes() == removed
    done = core.restore(host, name, path)
    assert path.read_bytes() == before and files.Path(done["backup"]).read_bytes() == removed
    assert not core.restore(host, name, path)["changed"] and len(core.restore(host, file=path)["backups"]) == 2
    for bad in ("nope", "../" + name):
        with pytest.raises(VBAError, match="no backup"):
            core.restore(host, bad, path)


def test_remove_names_what_still_uses_it(tmp_path):
    host, path = make("word", tmp_path)
    core.apply(host, "Sub User()\n    First\nEnd Sub\n", path)
    assert core.remove(host, ["First"], path, dry_run=True)["files"][0]["used_by"] == ["User"]


def test_remove_takes_a_type_and_names_what_still_uses_it(tmp_path):
    host = files.HOSTS["word"]
    code = ("Option Explicit\n\n' a date found in a cell\nPrivate Type DateMatch\n    startPos As Long\nEnd Type\n"
            "Private Const LIMIT As Long = 3\nPrivate a As Long, b As Long\n\n"
            "Sub Uses()\n    Dim m As DateMatch\nEnd Sub\n\nSub Other()\n    Debug.Print LIMIT\nEnd Sub\n")
    path = files.build(host, code, tmp_path / "mine.dotm")
    answer = core.remove(host, ["DateMatch"], path, dry_run=True)["files"][0]
    assert answer["removed"] == ["DateMatch"] and answer["used_by"] == ["Uses"]
    assert "-Private Type DateMatch" in answer["diff"] and "-' a date found in a cell" in answer["diff"]
    with pytest.raises(VBAError, match="remove them together"):
        core.remove(host, ["a"], path)
    core.remove(host, ["Uses", "DateMatch", "a", "B"], path)
    left = core.extract(host, ["Other"], path)
    assert "DateMatch" not in left and "Private a" not in left and "Private Const LIMIT" in left
    with pytest.raises(VBAError, match="not found: DateMatch"):
        core.remove(host, ["DateMatch"], path)


def test_remove_names_declarations_that_still_use_it(tmp_path):
    host = files.HOSTS["word"]
    code = "Private Type T\n    x As Long\nEnd Type\nPrivate kept As T\n\nSub A()\nEnd Sub\n"
    path = files.build(host, code, tmp_path / "mine.dotm")
    assert core.remove(host, ["T"], path, dry_run=True)["files"][0]["used_by"] == ["the declarations of Module1"]


def test_remove_and_restore_refuse_while_the_app_runs(tmp_path, monkeypatch):
    host, path = make("word", tmp_path)
    name = files.backup(path).name
    before = path.read_bytes()
    monkeypatch.setattr(files, "running", lambda h: True)
    for action in (lambda: core.remove(host, ["First"], path), lambda: core.restore(host, name, path)):
        with pytest.raises(VBAError, match="quit Microsoft Word"):
            action()
    assert path.read_bytes() == before


def test_damaged_backup_is_not_restored(tmp_path):
    host, path = make("word", tmp_path)
    before = path.read_bytes()
    bad = files.backup(path)
    bad.write_bytes(b"not a file")
    with pytest.raises(VBAError, match="cannot be read"):
        core.restore(host, bad.name, path)
    assert path.read_bytes() == before


def test_prune(tmp_path):
    home = tmp_path / "home"
    names = {
        files.ARCHIVES: ["a-20200101-000000-000000.dotm", "a-20200102-000000-000000.dotm", "b-20200101-000000-000000.dotm",
                    "mine.dotm", "c-20209999-000000-000000.dotm"],
    }
    for folder, found in names.items():
        (home / folder).mkdir(parents=True)
        for name in found:
            (home / folder / name).touch()
    expected = {"a-20200101-000000-000000.dotm"}
    assert {files.Path(f).name for f in core.prune(dry_run=True)["files"]} == expected
    assert len(list(home.rglob("*.*"))) == 5
    core.prune()
    assert {p.name for p in home.rglob("*.*")} == {n for found in names.values() for n in found} - expected
    assert core.prune()["files"] == []
    for days in (-1, 999999999):
        with pytest.raises(VBAError, match="0 to 36500"):
            core.prune(days)


def test_prune_files_for_macros(tmp_path, monkeypatch, files_folder):
    monkeypatch.setenv("VBA_HOME", str(tmp_path / "home"))
    monkeypatch.setattr(core.live, "folder", lambda name: files_folder if name == "FILES" else None)
    (files_folder / "sub").mkdir(parents=True)
    for name in ("a.png", "sub/b.png", "open.docx", "~$open.docx"):
        (files_folder / name).touch()
    assert core.prune(days=1)["files"] == []        # new ones stay
    expected = {"a.png", "sub/b.png"}             # an open file and its lock file stay
    assert {Path(f).relative_to(files_folder).as_posix() for f in core.prune(days=0, dry_run=True)["files"]} == expected
    core.prune(days=0)
    assert {p.relative_to(files_folder).as_posix() for p in files_folder.rglob("*.*")} == {"open.docx", "~$open.docx"}


def test_prune_snapshots(tmp_path, monkeypatch):
    monkeypatch.setenv("VBA_HOME", str(tmp_path / "home"))
    folder = tmp_path / files.SNAPSHOTS
    folder.mkdir()
    monkeypatch.setattr(core.live, "folder", lambda name: folder if name == "SNAPSHOTS" else None)
    for name in ("a-20200101-000000-000000.xlsx", "a-20200102-000000-000000.xlsx", "b-20200101-000000-000000.xlsx"):
        (folder / name).touch()
    assert [Path(f).name for f in core.prune()["files"]] == ["a-20200101-000000-000000.xlsx"]   # the newest stays


def test_remove_looks_in_all_modules(tmp_path):
    host, path = make("word", tmp_path)
    file = host.library(path)
    file.vba_project().add_module("Other", "Sub Third()\r\nEnd Sub\r\n")
    file.save(path)
    file.close()
    with pytest.raises(VBAError, match="not found: Nope"):
        core.remove(host, ["Nope"], path)
    with pytest.raises(VBAError, match="--module: "):
        core.remove(host, ["First", "Third"], path)
    with pytest.raises(VBAError, match="no procedure"):
        core.apply(host, "' nothing", path)
    assert core.remove(host, ["Third"], path)["files"][0]["module"] == "Other"


@pytest.mark.parametrize("name", ["a.dotm", "a.ppam"])
def test_damaged_file(tmp_path, name):
    path = tmp_path / name
    path.write_bytes(b"not a file")
    with pytest.raises(VBAError, match="cannot be read"):
        core.list_macros(files.HOSTS["word" if name.endswith("dotm") else "powerpoint"], path)

def test_windows_paths_and_process_check(tmp_path, monkeypatch):
    monkeypatch.undo()
    monkeypatch.setattr(sys, "platform", "win32")
    monkeypatch.setenv("APPDATA", str(tmp_path))
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "local"))
    monkeypatch.delenv("VBA_HOME", raising=False)
    assert core.default_file("word") == tmp_path / "Microsoft/Templates/Normal.dotm"
    assert core.default_file("powerpoint") is None
    assert files.home() == tmp_path / "local/vba"
    for out, code, expected in (("WINWORD.EXE  1 Console", 0, True), ("INFO: No tasks", 0, False), ("", 1, None)):
        answer = subprocess.CompletedProcess([], code, out, "")
        monkeypatch.setattr(subprocess, "run", lambda *a, **k: answer)
        if expected is None:
            with pytest.raises(VBAError, match="cannot see"):
                files.running(files.HOSTS["word"])
        else:
            assert files.running(files.HOSTS["word"]) == expected


@pytest.mark.parametrize("platform, message", [("win32", "not written for Windows yet"), ("linux", "need Microsoft Office")])
def test_live_is_refused_elsewhere(platform, message, monkeypatch):
    monkeypatch.setattr(sys, "platform", platform)
    monkeypatch.setattr(subprocess, "run", lambda *a, **k: pytest.fail("ran something"))
    for host in files.HOSTS.values():
        for action in (lambda: core.load(host, CODE), lambda: core.unload(host), lambda: core.status(host),
                       lambda: core.run_code(host, CODE, "First", new=True)):
            with pytest.raises(VBAError, match=message):
                action()


def test_mcp_changes_files_like_the_command_line(tmp_path):
    host, path = make("word", tmp_path)
    before = path.read_bytes()

    def call(name, **args):
        answer = mcp.call(name, {"app": "word", "file": str(path), **args})
        assert not answer["isError"], answer
        return answer["content"][0]["text"]
    assert "Debug.Print 1" in call("apply", code=NEW, dry_run=True) and path.read_bytes() == before
    bas = tmp_path / "new.bas"
    bas.write_text(NEW, encoding="utf-8")
    assert call("apply", code_file=str(bas), dry_run=True) == call("apply", code=NEW, dry_run=True)
    call("apply", code=NEW)
    assert "Debug.Print 1" in call("extract", names=["First"])
    call("remove", names=["First"])
    name = json.loads(call("restore"))["backups"][-1]
    call("restore", backup=name)
    assert path.read_bytes() == before
    assert json.loads(mcp.call("prune", {"dry_run": True})["content"][0]["text"])["files"] == []
