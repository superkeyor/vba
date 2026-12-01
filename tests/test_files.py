import pytest

from vba import VBAError, core, files

CODE = "Public Sub First()\n    Beep\nEnd Sub\n\nPublic Function Twice(n)\n    Twice = n * 2\nEnd Function\n"
NEW = "Public Sub First()\n    Debug.Print 1\nEnd Sub\n"


@pytest.fixture(autouse=True)
def closed(monkeypatch, tmp_path):
    monkeypatch.setenv("VBA_HOME", str(tmp_path / "home"))
    monkeypatch.setattr(core.mac, "running", lambda host: False)


def make(app, folder):
    host = files.HOSTS[app]
    return host, files.build(host, CODE, folder / f"mine{host.dev[-5:]}")


@pytest.mark.parametrize("app", files.HOSTS)
def test_round_trip(app, tmp_path):
    host, path = make(app, tmp_path)
    before = path.read_bytes()
    assert [p["name"] for p in core.list_macros(host, path)["modules"]["Module1"]] == ["First", "Twice"]
    assert "Twice" in core.pull(host, ["Twice"], path)

    assert core.install(host, NEW, path, dry_run=True)["files"][0]["changed"]
    assert path.read_bytes() == before and not (tmp_path / "home").exists()

    done = core.install(host, NEW, path)["files"][0]
    assert done["replaced"] == ["First"] and files.Path(done["backup"]).read_bytes() == before
    assert "Debug.Print 1" in core.pull(host, ["First"], path)
    assert "n * 2" in core.pull(host, ["Twice"], path)

    after = path.read_bytes()
    assert not core.install(host, NEW, path)["files"][0]["changed"]
    assert path.read_bytes() == after
    assert list(path.parent.glob(".vba-*")) == [] and len(list((tmp_path / "home/backups").iterdir())) == 1


def test_powerpoint_source_and_addin_stay_in_step(tmp_path):
    host, addin = make("powerpoint", tmp_path)
    files.retype(addin, tmp_path / "mine.pptm", host.retype[1], host.retype[0])
    with pytest.raises(VBAError, match="is the source"):
        core.install(host, NEW, addin)
    assert len(core.install(host, NEW, tmp_path / "mine.pptm")["files"]) == 2
    assert core.pull(host, ["First"], addin) == core.pull(host, ["First"], tmp_path / "mine.pptm")


def test_install_refuses_while_the_app_runs(tmp_path, monkeypatch):
    host, path = make("word", tmp_path)
    before = path.read_bytes()
    monkeypatch.setattr(core.mac, "running", lambda h: True)
    with pytest.raises(VBAError, match="quit Microsoft Word"):
        core.install(host, NEW, path)
    assert path.read_bytes() == before


def test_bad_files(tmp_path):
    host = files.HOSTS["word"]
    with pytest.raises(VBAError, match="word files are"):
        core.install(host, NEW, tmp_path / "a.docx")
    with pytest.raises(VBAError, match="no such file"):
        core.list_macros(host, tmp_path / "a.dotm")


def test_unsupported_characters_are_refused(tmp_path):
    host, path = make("word", tmp_path)
    before = path.read_bytes()
    with pytest.raises(Exception):
        core.install(host, 'Sub First()\n    MsgBox "你\U0001f600"\nEnd Sub\n', path)
    assert path.read_bytes() == before
