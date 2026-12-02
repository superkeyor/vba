"""The live layer without Office: what is sent, and what is refused."""

import io
import json
import sys

import pytest

from vba import Busy, VBAError, cli, core, files, live, mac, mcp, runner, source

WORD = files.HOSTS["word"]
CODE = "Sub Go(a, b)\nEnd Sub\nFunction Name()\nEnd Function\nPrivate Sub Hidden()\nEnd Sub\n"


@pytest.mark.parametrize("text, vba", [
    ("", '""'), ('say "hi"', '"say ""hi"""'), ("é", "ChrW(233)"), ("a\nb", '"a" & ChrW(10) & "b"'),
    ("\U0001f600", "ChrW(-10179) & ChrW(-8704)")])
def test_literal(text, vba):
    assert runner.literal(text) == vba


def test_decode():
    assert runner.decode("a\\u000Ab\\u00E9\\u005C\\uD83D\\uDE00") == "a\nbé\\\U0001f600"


def test_posix():
    assert mac.posix("/a/b.docx") == "/a/b.docx"
    assert mac.posix("Book1") == "Book1"
    assert mac.posix("https://x/y") == "https://x/y"
    assert mac.posix("No Such Volume:Users:me:a.docx") == "/Users/me/a.docx"


def test_same_file(tmp_path):
    path = tmp_path / "a.docx"
    path.touch()
    assert mac.same_file(str(path), path)
    assert not mac.same_file("a.docx", path)
    assert not mac.same_file(str(tmp_path / "b.docx"), path)
    one = files.Path("/Users/me/OneDrive/Work/My Doc.docx")
    assert mac.same_file("https://h/personal/me/Documents/Work/My%20Doc.docx", one)
    assert not mac.same_file("https://h/personal/me/Documents/Other/My%20Doc.docx", one)
    assert not mac.same_file("https://h/My%20Doc.docx", one)


def test_runner():
    text = runner.build(WORD, CODE, "go", ["1", 'x"'], "/tmp/d/a.docx", "n1", "/r.txt")
    assert 'Go "1", "x"""' in text and 'want = "/d/a.docx"' in text and "{" not in text
    assert "vbaDevOut = Name()" in runner.build(WORD, CODE, "NAME", [], "Document1", "n1", "/r.txt")
    source.procedures(text)
    with pytest.raises(VBAError, match="no macro Nope"):
        runner.build(WORD, CODE, "Nope", [], "Document1", "n1", "/r.txt")


def test_runner_keeps_braces_in_arguments():
    assert 'Go "{result} {active}", "{x}"' in runner.build(WORD, CODE, "Go", ["{result} {active}", "{x}"], "Document1", "n1", "/r.txt")


def test_one_undo_step():
    for app, sign in (("word", "StartCustomRecord \"VBA Name\""), ("powerpoint", None), ("excel", None)):
        text = runner.build(files.HOSTS[app], CODE, "Name", [], "Document1", "n1", "/r.txt")
        assert "{" not in text and (sign in text if sign else "Undo" not in text)
    text = runner.build(WORD, CODE, "Name", [], "Document1", "n1", "/r.txt")
    assert text.index("vbaDevLevel = ") < text.index("vbaDevOut = Name()") and text.count(runner.UNDO["word"][1]) == 2
    assert source.procedures(text)


def test_track():
    text = runner.build(WORD, CODE, "Name", [], "Document1", "n1", "/r.txt", "on")
    assert "TrackRevisions = False" in runner.build(WORD, CODE, "Name", [], "Document1", "n1", "/r.txt", "off")
    assert text.index("TrackRevisions = True") < text.index("vbaDevOut = Name()") and text.count(runner.UNTRACK) == 2
    assert "TrackRevisions = True" not in runner.build(WORD, CODE, "Name", [], "Document1", "n1", "/r.txt")
    with pytest.raises(VBAError, match="--track is for word"):
        core.run_code(files.HOSTS["excel"], CODE, "Name", new=True, track="on")
    with pytest.raises(VBAError, match="1 to 600"):
        core.run_code(WORD, CODE, "Name", new=True, timeout=0)


def test_dev_code_is_checked(monkeypatch, tmp_path):
    monkeypatch.setenv("VBA_WORD_FILE", str(tmp_path / "none.dotm"))
    for bad in ("Sub AutoOpen()\nEnd Sub", "Sub VBADevRun()\nEnd Sub", "' empty"):
        with pytest.raises(VBAError):
            core.check_dev(WORD, bad)
    assert "ThisDocument" in core.check_dev(WORD, "Sub A()\n    ThisDocument.Save\nEnd Sub")[0]
    assert core.check_dev(WORD, "Sub A()\n    ' ThisDocument\n    s.TextFrame.Name = 1\nEnd Sub") == []


@pytest.mark.parametrize("doc, new", [(None, False), ("a.docx", True)])
def test_target_must_be_named(doc, new):
    with pytest.raises(VBAError, match="--doc PATH or --new"):
        core.target(WORD, doc, new)


@pytest.mark.parametrize("suffix", [".docm", ".doc", ".dot", ".potm", ".ppt", ".PPS", ".xls"])
def test_macro_files_are_not_opened(tmp_path, monkeypatch, suffix):
    monkeypatch.setattr(mac, "active", lambda host: "Document1")
    path = tmp_path / f"a{suffix}"
    path.touch()
    with pytest.raises(VBAError, match="open it yourself"):
        mac.open_target(WORD, path)


@pytest.mark.parametrize("suffix, in_place, copied", [
    (".xlsx", False, True), (".xlsm", False, None), (".XLSB", False, None), (".xls", False, None), (".xltm", False, None), (".xlsm", True, False)])
def test_excel_copy(tmp_path, monkeypatch, suffix, in_place, copied):
    started = []
    monkeypatch.setenv("VBA_HOME", str(tmp_path / "home"))
    monkeypatch.setattr(mac, "start", lambda h: started.append(h))
    monkeypatch.setattr(mac, "open_target", lambda h, p: p.name)
    path = tmp_path / f"a{suffix}"
    path.touch()
    if copied is None:
        with pytest.raises(VBAError, match="save it as .xlsx"):
            core.target(files.HOSTS["excel"], str(path))
        assert not started
    else:
        assert core.target(files.HOSTS["excel"], str(path), in_place=in_place)[2] is copied
    assert (tmp_path / "home/copies").exists() is bool(copied)


def test_excel_load_needs_a_workbook(monkeypatch):
    sent = []
    monkeypatch.setattr(mac, "ensure_loader", lambda h: None)
    monkeypatch.setattr(mac, "tell", lambda h, body, *a, **k: sent.append(body) or "missing value")
    monkeypatch.setattr(files, "build", lambda *a: pytest.fail("built"))
    monkeypatch.setattr(mac, "set_loaded", lambda *a: pytest.fail("changed something"))
    with pytest.raises(VBAError, match="open any workbook"):
        mac.load(files.HOSTS["excel"], CODE)
    assert sent == ["return full name of active workbook"]


def test_exec_unloads_after_an_error(monkeypatch):
    done = []
    monkeypatch.setattr(core, "unload", lambda host: done.append(host))
    with pytest.raises(VBAError, match="no macro"):
        core.execute(WORD, CODE, "Nope", new=True)
    assert done == [WORD]


def test_nothing_is_sent_during_a_dialog(monkeypatch):
    sent = []
    monkeypatch.setattr(mac, "running", lambda h: True)
    monkeypatch.setattr(mac, "dialogs", lambda h: "[] stuck")
    monkeypatch.setattr(mac, "osa", lambda *a, **k: sent.append(a))
    for action in (lambda: mac.tell(WORD, "x"), lambda: mac.load(WORD, CODE), lambda: mac.unload(WORD),
                   lambda: mac.unload(files.HOSTS["excel"]), lambda: core.execute(WORD, CODE, "Name", new=True)):
        with pytest.raises(Busy, match="stuck"):
            action()
    assert core.status(files.HOSTS["excel"])["loaded"] == "unknown"
    assert sent == []


def test_nothing_is_sent_during_a_dialog_at_launch(monkeypatch):
    sent = []
    monkeypatch.setattr(mac, "running", lambda h: False)
    monkeypatch.setattr(mac.subprocess, "run", lambda *a, **k: None)
    monkeypatch.setattr(mac, "time", type("T", (), {"sleep": staticmethod(lambda s: None)}))
    monkeypatch.setattr(mac, "dialogs", lambda h: "[] Sign in")
    monkeypatch.setattr(mac, "osa", lambda *a, **k: sent.append(a))
    with pytest.raises(Busy, match="Sign in"):
        mac.start(WORD)
    assert sent == []


def test_exec_leaves_a_busy_app_alone(monkeypatch):
    def busy(*a, **k):
        raise Busy("stuck")
    monkeypatch.setattr(core, "run_code", busy)
    monkeypatch.setattr(core, "unload", lambda h: pytest.fail("sent something"))
    with pytest.raises(Busy, match="still loaded"):
        core.execute(WORD, CODE, "Name", new=True)


def test_excel_gets_its_loader_before_it_starts(monkeypatch):
    done = []
    monkeypatch.setattr(core, "check_dev", lambda *a: [])
    monkeypatch.setattr(mac, "ensure_loader", lambda h: done.append("loader"))
    monkeypatch.setattr(core, "target", lambda *a: done.append("target") or ("Book1", None, False))
    monkeypatch.setattr(mac, "run", lambda *a: "")
    core.run_code(files.HOSTS["excel"], CODE, "Name", new=True)
    assert done == ["loader", "target"]


@pytest.mark.parametrize("argv", [[], ["-h"], ["--help"], ["word", "exec", "--help"], ["help"], ["word", "help"]])
def test_help(argv, capsys):
    assert cli.main(argv) == 0
    out = capsys.readouterr().out
    assert out == cli.HELP and all(f"vba APP {a}" in out for a in ("list", "extract", "load", "run", "exec", "unload", "apply", "remove", "restore", "status"))


@pytest.mark.parametrize("argv", [["word"], ["word", "nope"], ["nope", "list"], ["word", "run"], ["ppt", "list"]])
def test_bad_command(argv, capsys, monkeypatch):
    monkeypatch.delenv("VBA_POWERPOINT_FILE", raising=False)
    assert cli.main(argv) == 1
    assert capsys.readouterr().err.startswith("vba: ")


def ask(method, params=None, id=1):
    return mcp.respond({"jsonrpc": "2.0", "id": id, "method": method, "params": params or {}})


def test_mcp_protocol():
    assert ask("initialize", {"protocolVersion": "2025-06-18"})["result"]["protocolVersion"] == "2025-06-18"
    assert ask("initialize", {"protocolVersion": "1"})["result"]["protocolVersion"] == mcp.VERSIONS[0]
    assert ask("ping")["result"] == {}
    assert ask("nope")["error"]["code"] == -32601
    assert mcp.respond({"jsonrpc": "2.0", "method": "notifications/initialized"}) is None
    assert mcp.respond([])["error"]["code"] == -32600


def test_mcp_help():
    answer = ask("tools/call", {"name": "help"})["result"]
    assert not answer["isError"] and answer["content"][0]["text"].endswith(cli.HELP)


def test_mcp_tools():
    tools = {t["name"]: t for t in ask("tools/list")["result"]["tools"]}
    # MCP mirrors the command line
    actions = next(a for a in cli.parser()._actions if a.dest == "action").choices
    assert set(tools) == {*actions, "prune", "help"}
    for name, sub in actions.items():
        options = {a.dest for a in sub._actions} - {"help", "out"}     # code is text both ways
        assert set(tools[name]["inputSchema"]["properties"]) == options | {"app"}, name
    assert set(tools["prune"]["inputSchema"]["properties"]) == {"days", "dry_run"}
    assert tools["list"]["annotations"]["readOnlyHint"] and not tools["exec"]["annotations"]["readOnlyHint"]
    assert ask("tools/call", {"name": "nope", "arguments": {}})["error"]["code"] == -32602


@pytest.mark.parametrize("name, args, message", [
    ("list", {}, "missing: app"),
    ("list", {"app": "nope"}, "unknown app"),
    ("list", {"app": "word", "x": 1}, "unknown argument"),
    ("extract", {"app": "word", "names": []}, "empty"),
    ("extract", {"app": "word", "names": [1]}, "expected strings"),
    ("apply", {"app": "word"}, "missing: code"),
    ("remove", {"app": "word", "names": []}, "empty"),
    ("restore", {"app": "word", "dry_run": "yes"}, "expected boolean"),
    ("exec", {"app": "word", "code": CODE, "macro": "Go", "track": "maybe"}, "on or off"),
    ("prune", {"days": -1}, "0 to 36500"),
    ("unload", {"app": "word", "loader": True}, "--loader is for excel"),
    ("exec", {"app": "word", "code": CODE, "macro": "Go", "timeout": 0}, "1 to 600"),
])
def test_mcp_refuses(name, args, message):
    answer = ask("tools/call", {"name": name, "arguments": args})["result"]
    assert answer["isError"] and message in answer["content"][0]["text"]


def test_mcp_stream(monkeypatch):
    class Stream:
        buffer = io.BytesIO()
    given = io.BytesIO(b'{"jsonrpc":"2.0","id":1,"method":"ping"}\n\nnot json\n{"jsonrpc":"2.0","method":"x"}\n')
    monkeypatch.setattr(sys, "stdin", type("In", (), {"buffer": given}))
    monkeypatch.setattr(sys, "stdout", Stream)
    mcp.serve()
    lines = [json.loads(x) for x in Stream.buffer.getvalue().splitlines()]
    assert [x.get("result", x.get("error", {}).get("code")) for x in lines] == [{}, -32700]


@pytest.mark.parametrize("message, reset, after, raised", [
    ("", False, "", None),                                        # some other dialog: left alone
    ("Compile error:\n\nSyntax error", True, "", None),          # Excel: break mode, then reset
    ("Compile error in hidden module", False, "", None),         # Word and PowerPoint
    ("Compile error:", False, "[] Save?", Busy),                  # another dialog stays
])
def test_compile_error_is_closed_and_reported(monkeypatch, message, reset, after, raised):
    breaks = ["[x [break]] the VBA editor is in break mode"] * 2 if reset else []
    sent, shown = [], iter([""] + breaks + [after, after])     # free before the run
    monkeypatch.setattr(mac, "load", lambda *a: None)
    monkeypatch.setattr(mac, "time", type("T", (), {"sleep": staticmethod(lambda s: None)}))
    monkeypatch.setattr(mac, "dialogs", lambda h: next(shown))

    def busy(*a, **k):
        raise Busy("waiting on a dialog")
    monkeypatch.setattr(mac, "tell", busy)
    monkeypatch.setattr(mac, "osa", lambda script, *a, **k: sent.append(script) or (message if script == mac.DISMISS else "reset"))
    expected = Busy if not message else raised or VBAError
    with pytest.raises(expected) as e:
        mac.run(WORD, CODE, "Name", [], "Document1", 60)
    if expected is VBAError:
        assert str(e.value).startswith("Name: Compile error") and type(e.value) is VBAError
        assert ("hidden module" in message) == ("say this of any compile error" in str(e.value))
    assert sent == [mac.DISMISS] + ([mac.RESET] * 2 if reset else [])


def test_backend(monkeypatch):
    monkeypatch.setattr(sys, "platform", "darwin")
    assert live.backend() is mac
