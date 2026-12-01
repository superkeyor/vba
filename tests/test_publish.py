import importlib.util
import subprocess
from pathlib import Path

import pytest

spec = importlib.util.spec_from_file_location("vba_publish", Path(__file__).resolve().parents[1] / "scripts/publish.py")
publisher = importlib.util.module_from_spec(spec)
spec.loader.exec_module(publisher)


@pytest.fixture
def root(tmp_path, monkeypatch):
    (tmp_path / "pyproject.toml").write_text('[project]\nname = "vba"\nversion = "0.1.9"\n')
    monkeypatch.setattr(publisher, "ROOT", tmp_path)
    monkeypatch.setenv("UV_PUBLISH_TOKEN", "secret")
    return tmp_path


def fake_uv(root, calls, fail=None):
    def run(args, **kw):
        calls.append((args, kw))
        if args[1] == fail:
            raise subprocess.CalledProcessError(2, args)
        if args[1] == "version":
            p = root / "pyproject.toml"
            p.write_text(p.read_text().replace("0.1.9", "0.2.0"))
        if args[1] == "build":
            version = publisher.project_version()
            for name in (f"vba-{version}.tar.gz", f"vba-{version}-py3-none-any.whl"):
                (Path(args[3]) / name).touch()
    return run


@pytest.mark.parametrize("version, part", [("0.1.0", "patch"), ("0.1.9", "minor"), ("0.9.9", "major")])
def test_bump(version, part):
    assert publisher.bump_component(version) == part


@pytest.mark.parametrize("version", ["1.0", "0.10.0", "0.1.0rc1", None])
def test_bad_version(version):
    with pytest.raises(ValueError):
        publisher.bump_component(version)


def test_release(root, monkeypatch):
    (root / "dist").mkdir()
    (root / "dist/vba-0.1.9.tar.gz").touch()
    calls = []
    monkeypatch.setattr(publisher.subprocess, "run", fake_uv(root, calls))
    assert publisher.main([]) == 0
    assert [args[1] for args, _ in calls] == ["version", "build", "publish"]
    args, kw = calls[-1]
    assert "secret" not in args and kw["env"]["UV_PUBLISH_TOKEN"] == "secret"
    assert sorted(p.name for p in (root / "dist").iterdir()) == ["vba-0.2.0-py3-none-any.whl", "vba-0.2.0.tar.gz"]


def test_dry_run_changes_nothing(root, monkeypatch):
    calls = []
    monkeypatch.setattr(publisher.subprocess, "run", fake_uv(root, calls))
    assert publisher.main(["-n"]) == 0
    assert [args[1] for args, _ in calls] == ["build"]
    assert publisher.project_version() == "0.1.9" and not (root / "dist").exists()


@pytest.mark.parametrize("fail, version", [("build", "0.1.9"), ("publish", "0.2.0")])
def test_version_is_restored_only_before_the_upload(root, monkeypatch, fail, version):
    monkeypatch.setattr(publisher.subprocess, "run", fake_uv(root, [], fail))
    assert publisher.main([]) == 2
    assert publisher.project_version() == version


def test_credentials(tmp_path, monkeypatch, capsys):
    monkeypatch.delenv("UV_PUBLISH_TOKEN", raising=False)
    monkeypatch.setattr(Path, "home", lambda: tmp_path)
    for text in (None, "[other]\n", "[pypi]\nusername = me\npassword = secret\n",
                 "[pypi]\nrepository = https://elsewhere\nusername = __token__\npassword = secret\n"):
        if text:
            (tmp_path / ".pypirc").write_text(text)
        with pytest.raises(ValueError) as e:
            publisher.publish_token()
        assert "secret" not in str(e.value)
    (tmp_path / ".pypirc").write_text("[pypi]\nusername = __token__\npassword = secret\n")
    assert publisher.publish_token() == "secret"
