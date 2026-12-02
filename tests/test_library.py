"""The tool's own macros: their source, and how load, run and list use them. Without Office."""

import json
import re

import pytest

from vba import VBAError, cli, core, files, library, mac, mcp, runner, source

APPS = ["word", "excel", "powerpoint"]


@pytest.mark.parametrize("app", APPS)
def test_source(app):
    host = files.HOSTS[app]
    text = library.code(host)
    procs = source.procedures(text)
    assert procs and all(p.name.startswith("VBALib" if p.private else "VBA") for p in procs)
    assert not any(p.name.lower().startswith("vbadev") for p in procs)
    lines = text.split("\n")
    inside = {i for p in procs for i in range(p.start, p.end)}
    for i, line in enumerate(lines):
        # nothing at module level: it shares the add-in with the code given
        assert i in inside or not source.without_comment(line).strip(), f"{app} line {i + 1}: {line}"
        # nothing that opens a dialog or stops in the editor
        assert not re.search(r"\b(MsgBox|InputBox|Stop)\b|^\s*End\s*$", source.without_comment(line)), line
    for m in library.macros(host):
        assert m["about"], f"{m['name']} needs the comments above it"
        assert m["usage"].startswith(m["name"])
    # arguments are text, as run gives them
    for p in procs:
        if not p.private:
            head = next(source.logical_lines(p.text.split("\n")))[2]
            args = [a for a in head[head.index("(") + 1:head.rindex(")")].split(",") if a.strip()]
            assert all(re.search(r"\bAs String\b", a) for a in args), head


@pytest.mark.parametrize("app", APPS)
def test_built_into_the_add_in(app, tmp_path):
    host = files.HOSTS[app]
    out = files.build(host, "Sub Mine()\nEnd Sub\n", tmp_path / host.dev, {library.MODULE: library.code(host)})
    with files.Project(host, out) as p:
        modules = p.modules()
    assert source.normalize(modules[library.MODULE]).rstrip() == library.code(host).rstrip()
    assert "Sub Mine()" in modules["Module1"]


def test_usage():
    word = {m["name"]: m["usage"] for m in library.macros(files.HOSTS["word"])}
    assert word["VBAReplaceAll"] == ('VBAReplaceAll findText replaceText [matchCase="false"] [wholeWord="false"] '
                                     '[wildcards="false"]')


def test_runner_calls_library_macros():
    text = runner.build(files.HOSTS["word"], "", "vbareadtext", ["2"], "Document1", "n1", "/r.txt")
    assert 'vbaDevOut = VBAReadText("2")' in text and "VBALibWordClean" not in text
    with pytest.raises(VBAError, match="no macro"):
        runner.build(files.HOSTS["word"], "", "VBALibWordClean", [], "Document1", "n1", "/r.txt")


def test_names_are_taken(tmp_path, monkeypatch):
    monkeypatch.setenv("VBA_WORD_FILE", str(tmp_path / "none.dotm"))
    with pytest.raises(VBAError, match="library has VBAReadText"):
        core.check_dev(files.HOSTS["word"], "Function VBAReadText()\nEnd Function")
    with pytest.raises(VBAError, match="library has vbalibwordclean"):
        core.check_dev(files.HOSTS["word"], "Sub vbalibwordclean()\nEnd Sub")


def test_run_needs_no_load(tmp_path, monkeypatch):
    monkeypatch.setenv("VBA_HOME", str(tmp_path))
    ran = []
    monkeypatch.setattr(core, "run_code", lambda host, code, macro, args, **w: ran.append((code, macro)) or {})
    core.run(files.HOSTS["word"], "VBAReadText")
    assert ran == [("", "VBAReadText")]
    with pytest.raises(VBAError, match="nothing is loaded"):
        core.run(files.HOSTS["word"], "Mine")


def test_run_code_skips_checks_for_no_code(monkeypatch):
    monkeypatch.setattr(mac, "prepare", lambda h: None)
    monkeypatch.setattr(core, "target", lambda *a: ("Document1", None, False))
    monkeypatch.setattr(mac, "run", lambda host, code, macro, *a: f"{code!r} {macro}")
    assert core.run_code(files.HOSTS["word"], "", "VBAReadText", new=True)["result"] == "'' VBAReadText"


def test_list(capsys):
    cli.main(["word", "list", "--library"])
    out = capsys.readouterr().out
    assert out.startswith("VBAReadText [first=") and "\n    Replace text everywhere" in out
    answer = mcp.respond({"jsonrpc": "2.0", "id": 1, "method": "tools/call",
                          "params": {"name": "list", "arguments": {"app": "excel", "library": True}}})
    listed = json.loads(answer["result"]["content"][0]["text"])["library"]
    assert [m["name"] for m in listed] == ["VBAReadRange"]
