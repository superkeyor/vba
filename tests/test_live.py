"""The live layer without Office: what is sent, and what is refused."""

import io
import json
import sys
import threading
from pathlib import Path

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


def test_runner_snapshot():
    excel = files.HOSTS["excel"]
    text = runner.build(excel, CODE, "Go", [], "/d/a.xlsx", "n1", "/r.txt", snapshot="/s/a-1.xlsx")
    assert 'VBADevSnapshot("/s/a-1.xlsx")' in text and "ActiveWorkbook.SaveCopyAs p" in text
    assert text.index("VBADevSnapshot(") < text.index("    Go")       # before the macro, after the target check
    assert text.index("VBADevTarget()") < text.index("VBADevSnapshot(")
    source.procedures(text)
    assert "SaveCopyAs" not in runner.build(excel, CODE, "Go", [], "/d/a.xlsx", "n1", "/r.txt")
    with pytest.raises(VBAError, match="for excel"):
        runner.build(WORD, CODE, "Go", [], "/d/a.docx", "n1", "/r.txt", snapshot="/s/a.docx")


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


@pytest.mark.parametrize("suffix", [".xlsx", ".xlsm"])
def test_excel_uses_the_file_itself(tmp_path, monkeypatch, suffix):
    monkeypatch.setenv("VBA_HOME", str(tmp_path / "home"))
    monkeypatch.setattr(mac, "start", lambda h: None)
    monkeypatch.setattr(mac, "open_target", lambda h, p: str(p))
    path = tmp_path / f"a{suffix}"
    path.touch()
    assert core.target(files.HOSTS["excel"], str(path)) == (str(path), path)


def excel_run(monkeypatch, tmp_path, run):
    monkeypatch.setattr(mac, "prepare", lambda h: None)
    monkeypatch.setattr(mac, "start", lambda h: None)
    monkeypatch.setattr(mac, "open_target", lambda h, p: str(p))
    monkeypatch.setattr(mac, "run", run)
    mac.SNAPSHOTS.mkdir(parents=True, exist_ok=True)
    path = tmp_path / "a.xlsx"
    path.touch()
    return path


def test_excel_saves_a_snapshot_and_keeps_the_newest_two(tmp_path, monkeypatch):
    given = []

    def run(host, code, macro, args, target, timeout, track, snapshot):
        given.append(snapshot)
        Path(snapshot).touch()          # as the runner would
        return "", []
    path = excel_run(monkeypatch, tmp_path, run)
    other = mac.SNAPSHOTS / "b-20200101-000000-000000.xlsx"
    other.touch()
    for _ in range(3):
        answer = core.run_code(files.HOSTS["excel"], CODE, "Name", doc=str(path))
    assert answer["snapshot"] == given[-1] and Path(given[-1]).parent == mac.SNAPSHOTS
    assert sorted(mac.SNAPSHOTS.iterdir()) == sorted([Path(given[1]), Path(given[2]), other])


def test_excel_error_names_the_snapshot(tmp_path, monkeypatch):
    def run(host, code, macro, args, target, timeout, track, snapshot):
        Path(snapshot).touch()
        raise VBAError("Name: Error 9: Subscript out of range")
    path = excel_run(monkeypatch, tmp_path, run)
    with pytest.raises(VBAError, match=r"Subscript out of range\nthe workbook as it was before this run: .*a-.*\.xlsx"):
        core.run_code(files.HOSTS["excel"], CODE, "Name", doc=str(path))

    def no_snapshot(*a):
        raise VBAError("could not save a snapshot of the workbook, so nothing was run")
    monkeypatch.setattr(mac, "run", no_snapshot)
    with pytest.raises(VBAError) as e:
        core.run_code(files.HOSTS["excel"], CODE, "Name", doc=str(path))
    assert "as it was before" not in str(e.value)


def test_new_files_have_no_snapshot(monkeypatch):
    given = []
    monkeypatch.setattr(mac, "prepare", lambda h: None)
    monkeypatch.setattr(core, "target", lambda *a: ("Book1", None))
    monkeypatch.setattr(mac, "run", lambda *a: given.append(a[-1]) or ("", []))
    assert "snapshot" not in core.run_code(files.HOSTS["excel"], CODE, "Name", new=True)
    assert given == [""]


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

    def fails(*a, **k):
        raise VBAError("Name: Error 6: Overflow")
    monkeypatch.setattr(core, "run_code", fails)
    with pytest.raises(VBAError, match="Overflow"):
        core.execute(WORD, CODE, "Name", new=True)
    assert done == [WORD]


@pytest.mark.parametrize("where, message", [
    ({"new": True, "macro": "Nope"}, "no macro Nope"),
    ({"doc": "Document1", "close": True}, "--close is for --new"),
    ({}, "say what to run on"),
    ({"new": True, "timeout": 0}, "1 to 600"),
])
def test_exec_sends_nothing_after_a_mistake_in_what_it_was_given(monkeypatch, where, message):
    """Not even an unload: the app may run, with the user's own work in it."""
    monkeypatch.setattr(core, "unload", lambda host: pytest.fail("unloaded"))
    monkeypatch.setattr(live, "backend", lambda: pytest.fail("reached the app"))
    macro = where.pop("macro", "Name")
    with pytest.raises(VBAError, match=message):
        core.execute(WORD, CODE, macro, **where)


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
    monkeypatch.setattr(core, "target", lambda *a: done.append("target") or ("Book1", None))
    monkeypatch.setattr(mac, "run", lambda *a: ("", []))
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
        options = {a.dest for a in sub._actions} - {"help", "out"}     # extract gives text
        # code: the command line's CODE.bas, as text (code) or as the file (code_file)
        more = {"code_file"} if "code" in options else set()
        assert set(tools[name]["inputSchema"]["properties"]) == options | more | {"app"}, name
    assert set(tools["prune"]["inputSchema"]["properties"]) == {"days", "dry_run"}
    assert tools["list"]["annotations"]["readOnlyHint"] and not tools["exec"]["annotations"]["readOnlyHint"]
    assert ask("tools/call", {"name": "nope", "arguments": {}})["error"]["code"] == -32602


@pytest.mark.parametrize("name, args, message", [
    ("list", {}, "missing: app"),
    ("list", {"app": "nope"}, "unknown app"),
    ("list", {"app": "word", "x": 1}, "unknown argument"),
    ("extract", {"app": "word", "names": []}, "empty"),
    ("extract", {"app": "word", "names": [1]}, "expected strings"),
    ("apply", {"app": "word"}, "give code or code_file"),
    ("apply", {"app": "word", "code": CODE, "code_file": "/tmp/a.bas"}, "give code or code_file"),
    ("load", {"app": "word", "code_file": "/no/such/a.bas"}, "no such file"),
    ("exec", {"app": "word", "code": CODE, "macro": "Go", "doc": "Document1", "close": True}, "--close is for --new"),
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


NOSLEEP = type("T", (), {"sleep": staticmethod(lambda s: None)})


def closing(monkeypatch, messages, sent):
    """osa that closes the given messages one by one, then finds none."""
    left = iter(messages)
    monkeypatch.setattr(mac, "osa", lambda script, *a, **k: sent.append(script) or (
        next(left, "") if script == mac.CLOSE else "reset"))


@pytest.mark.parametrize("message, reset, after, raised", [
    ("", False, "", None),                                        # some other dialog: left alone
    ("Compile error:\n\nSyntax error", True, "", None),          # Excel: break mode, then reset
    ("Compile error in hidden module", False, "", None),         # Word and PowerPoint
    ("Compile error:", False, "[] Save?", Busy),                  # another dialog stays
])
def test_compile_error_is_closed_and_reported(monkeypatch, tmp_path, message, reset, after, raised):
    breaks = ["[x [break]] the VBA editor is in break mode"] * 2 if reset else []
    sent, shown = [], iter([""] + breaks + [after, after])     # free before the run
    monkeypatch.setattr(mac, "RESULT", tmp_path / "result.txt")
    monkeypatch.setattr(mac, "load", lambda *a: None)
    monkeypatch.setattr(mac, "time", NOSLEEP)
    monkeypatch.setattr(mac, "dialogs", lambda h: next(shown))

    def busy(*a, **k):
        raise Busy("waiting on a dialog")
    monkeypatch.setattr(mac, "tell", busy)
    closing(monkeypatch, [message] if message else [], sent)
    expected = Busy if not message else raised or VBAError
    with pytest.raises(expected) as e:
        mac.run(WORD, CODE, "Name", [], "Document1", 60)
    if expected is VBAError:
        assert str(e.value).startswith("Name: did not finish\nthe tool closed Microsoft Word's message: Compile error")
        assert type(e.value) is VBAError
        assert ("hidden module" in message) == ("of any compile error" in str(e.value))
    if expected is Busy and message:
        assert "the tool closed Microsoft Word's message: Compile error" in str(e.value)
    resets = [mac.RESET] * 2 if reset else []
    assert sent[:len(resets) + 2] == [mac.CLOSE, mac.CLOSE] + resets if message else sent == [mac.CLOSE]
    assert mac.RESET not in sent[len(resets) + 2:]


def test_macro_goes_on_after_its_message_is_closed(monkeypatch, tmp_path):
    sent, result = [], tmp_path / "result.txt"
    monkeypatch.setattr(mac, "RESULT", result)
    monkeypatch.setattr(mac, "load", lambda *a: None)
    monkeypatch.setattr(mac, "files", type("F", (), {"stamp": staticmethod(lambda: "N1")}))
    monkeypatch.setattr(mac, "time", NOSLEEP)
    monkeypatch.setattr(mac, "dialogs", lambda h: "")

    def busy(*a, **k):
        result.write_text("N1\nOK\ndone\n")       # the macro finishes once the message is gone
        raise Busy("waiting on a dialog")
    monkeypatch.setattr(mac, "tell", busy)
    closing(monkeypatch, ["Saved."], sent)
    assert mac.run(WORD, CODE, "Name", [], "Document1", 60) == ("done", ["Saved."])
    assert not result.exists()


def test_access_to_a_file_is_refused_and_explained(monkeypatch, tmp_path, files_folder):
    sent, args, result = [], [], tmp_path / "result.txt"
    monkeypatch.setattr(mac, "RESULT", result)
    monkeypatch.setattr(mac, "load", lambda *a: None)
    monkeypatch.setattr(mac, "files", type("F", (), {"stamp": staticmethod(lambda: "N1")}))
    monkeypatch.setattr(mac, "time", NOSLEEP)
    monkeypatch.setattr(mac, "dialogs", lambda h: "")

    def busy(*a, **k):
        result.write_text("N1\nERR\nerror 5152: no such file\n")   # the macro fails once access is refused
        raise Busy("waiting on a dialog")
    monkeypatch.setattr(mac, "tell", busy)
    asked = 'Grant File Access Microsoft Word needs access to the file named "a.png".'
    left = iter([asked])
    monkeypatch.setattr(mac, "osa", lambda script, *a, **k: sent.append(script) or args.append(a) or next(left, ""))
    with pytest.raises(VBAError) as e:
        mac.run(WORD, CODE, "Name", [], "Document1", 60)
    assert str(e.value).startswith("Name: error 5152")
    assert f"the tool closed Microsoft Word's message: {asked}" in str(e.value)
    assert f"refused the access with Cancel: copy the file into {files_folder}" in str(e.value)
    assert args[0] == ("Microsoft Word", mac.ACCESS)


def test_closed_messages_are_reported(monkeypatch, capsys):
    monkeypatch.setattr(mac, "prepare", lambda h: None)
    monkeypatch.setattr(core, "target", lambda *a: ("Document1", None))
    monkeypatch.setattr(mac, "run", lambda *a: ("done", ["Saved."]))
    assert core.run_code(WORD, CODE, "Name", new=True)["closed"] == ["Microsoft Word: Saved."]
    monkeypatch.setattr(mac, "run", lambda *a: ("done", []))
    assert "closed" not in core.run_code(WORD, CODE, "Name", new=True)
    monkeypatch.setattr(core, "dev_source", lambda h: type("P", (), {"is_file": lambda s: True,
                                                                     "read_text": lambda s, **k: CODE})())
    monkeypatch.setattr(mac, "run", lambda *a: ("done", ["Saved."]))
    cli.main(["word", "run", "Name", "--new"])
    assert "note: the tool closed this message: Microsoft Word: Saved." in capsys.readouterr().err


def test_message_is_closed_while_the_macro_runs(monkeypatch, tmp_path):
    """Not only after the timeout: the macro waits on its message, so the command would not return before."""
    sent, result, gone = [], tmp_path / "result.txt", threading.Event()
    monkeypatch.setattr(mac, "RESULT", result)
    monkeypatch.setattr(mac, "POLL", 0.01)
    monkeypatch.setattr(mac, "load", lambda *a: None)
    monkeypatch.setattr(mac, "files", type("F", (), {"stamp": staticmethod(lambda: "N1")}))
    monkeypatch.setattr(mac, "time", NOSLEEP)
    monkeypatch.setattr(mac, "dialogs", lambda h: "")

    def tell(*a, **k):                      # the macro: shows its message, then finishes once it is closed
        assert gone.wait(5), "the message was not closed while the macro ran"
        result.write_text("N1\nOK\ndone\n")
    monkeypatch.setattr(mac, "tell", tell)

    def osa(script, *a, **k):
        sent.append(script)
        if script == mac.CLOSE and not gone.is_set():
            gone.set()
            return "Error 6: Overflow"
        return ""
    monkeypatch.setattr(mac, "osa", osa)
    assert mac.run(WORD, CODE, "Name", [], "Document1", 600) == ("done", ["Error 6: Overflow"])


def test_compile_error_closed_during_the_run_says_the_macro_did_not_finish(monkeypatch, tmp_path):
    """As Word does: its compile error is closed while the command waits, which then fails with its own error."""
    gone = threading.Event()
    monkeypatch.setattr(mac, "RESULT", tmp_path / "result.txt")
    monkeypatch.setattr(mac, "POLL", 0.01)
    monkeypatch.setattr(mac, "load", lambda *a: None)
    monkeypatch.setattr(mac, "time", NOSLEEP)
    monkeypatch.setattr(mac, "dialogs", lambda h: "")

    def tell(*a, **k):
        assert gone.wait(5)
        raise VBAError("Microsoft Word got an error: Can’t continue run VB macro. (-1708)")
    monkeypatch.setattr(mac, "tell", tell)

    def osa(script, *a, **k):
        if script == mac.CLOSE and not gone.is_set():
            gone.set()
            return "Compile error in hidden module: 'Module1'."
        return ""
    monkeypatch.setattr(mac, "osa", osa)
    with pytest.raises(VBAError) as e:
        mac.run(WORD, CODE, "Name", [], "Document1", 600)
    assert str(e.value).startswith("Name: did not finish\nthe tool closed Microsoft Word's message: Compile error")
    assert "of any compile error" in str(e.value) and "Can’t continue" not in str(e.value)


def test_a_dialog_with_a_choice_during_the_run_is_reported_with_what_was_closed(monkeypatch, tmp_path):
    release = threading.Event()
    monkeypatch.setattr(mac, "RESULT", tmp_path / "result.txt")
    monkeypatch.setattr(mac, "POLL", 0.01)
    monkeypatch.setattr(mac, "load", lambda *a: None)
    monkeypatch.setattr(mac, "time", NOSLEEP)
    shown = iter(["", "[] Save changes?"])                   # free before the run, then a choice stays
    monkeypatch.setattr(mac, "dialogs", lambda h: next(shown, "[] Save changes?"))
    monkeypatch.setattr(mac, "tell", lambda *a, **k: release.wait(5))
    left = iter(["Saved."])
    monkeypatch.setattr(mac, "osa", lambda script, *a, **k: next(left, "") if script == mac.CLOSE else "")
    try:
        with pytest.raises(Busy, match="answer it yourself: \\[\\] Save changes\\?\nthe tool closed .*Saved."):
            mac.run(WORD, CODE, "Name", [], "Document1", 600)
    finally:
        release.set()


def test_an_unsaved_file_is_chosen_by_its_name(monkeypatch):
    sent, front = [], ["Document1"]

    def tell(h, body, *a, **k):
        sent.append((body, a))
        if body.startswith("activate object"):
            front[0] = a[0]
        return "Document1\nDocument2" if "name of every document" in body else ""
    monkeypatch.setattr(mac, "tell", tell)
    monkeypatch.setattr(mac, "active", lambda h: front[0])
    assert mac.open_named(WORD, "Document2") == "Document2"
    assert sent[-1] == ("activate object document (item 1 of argv)", ("Document2",))
    with pytest.raises(VBAError, match="no open file Document9; open are: Document1, Document2"):
        mac.open_named(WORD, "Document9")
    with pytest.raises(VBAError, match="give the full path"):
        mac.open_named(WORD, "a.docx")
    with pytest.raises(VBAError, match="PowerPoint cannot"):
        mac.open_named(files.HOSTS["powerpoint"], "Presentation1")


def test_target_takes_an_unsaved_file_by_name(monkeypatch, tmp_path):
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(mac, "start", lambda h: None)
    monkeypatch.setattr(mac, "open_named", lambda h, n: f"named {n}")
    monkeypatch.setattr(mac, "open_target", lambda h, p: f"path {p.name}")
    assert core.target(WORD, "Document2") == ("named Document2", None)
    (tmp_path / "Document3").touch()                        # a file of that name here is a file
    assert core.target(WORD, "Document3") == ("path Document3", tmp_path / "Document3")


@pytest.mark.parametrize("fails", [False, True])
def test_close_closes_the_new_file_also_after_an_error(monkeypatch, capsys, fails):
    shut = []
    monkeypatch.setattr(mac, "prepare", lambda h: None)
    monkeypatch.setattr(core, "target", lambda *a: ("Document7", None))
    monkeypatch.setattr(mac, "close_target", lambda h, n: shut.append(n))

    def run(*a):
        if fails:
            raise VBAError("Name: Error 6: Overflow")
        return "done", []
    monkeypatch.setattr(mac, "run", run)
    if fails:
        with pytest.raises(VBAError, match="Overflow"):
            core.run_code(WORD, CODE, "Name", new=True, close=True)
    else:
        assert core.run_code(WORD, CODE, "Name", new=True, close=True)["target_closed"]
    assert shut == ["Document7"]
    monkeypatch.setattr(mac, "run", lambda *a: (_ for _ in ()).throw(Busy("waiting on a dialog")))
    with pytest.raises(Busy):
        core.run_code(WORD, CODE, "Name", new=True, close=True)
    assert shut == ["Document7"]                            # nothing goes to an app that waits


def test_close_that_fails_is_a_warning(monkeypatch):
    monkeypatch.setattr(mac, "prepare", lambda h: None)
    monkeypatch.setattr(core, "target", lambda *a: ("Document7", None))
    monkeypatch.setattr(mac, "run", lambda *a: ("done", []))

    def refuse(h, n):
        raise VBAError("Word got an error")
    monkeypatch.setattr(mac, "close_target", refuse)
    answer = core.run_code(WORD, CODE, "Name", new=True, close=True)
    assert not answer["target_closed"] and answer["warnings"] == ["Document7 stays open: Word got an error"]


EXCEL = files.HOSTS["excel"]


def test_excel_refuses_a_second_workbook_of_the_same_name(monkeypatch, tmp_path):
    other, path = tmp_path / "x/a.xlsx", tmp_path / "y/A.xlsx"
    for f in (other, path):
        f.parent.mkdir()
        f.touch()
    monkeypatch.setattr(mac, "tell", lambda h, body, *a, **k: "" if "active" in body else f"Book1\tBook1\na.xlsx\t{other}\n")
    monkeypatch.setattr(mac.subprocess, "run", lambda *a, **k: pytest.fail("opened"))
    with pytest.raises(VBAError, match="already has another workbook named A.xlsx"):
        mac.open_target(EXCEL, path)


def test_excel_brings_an_open_workbook_to_the_front(monkeypatch, tmp_path):
    """A OneDrive workbook goes by its web address: its local path would open a second one."""
    path = tmp_path / "OneDrive/Work/My Book.xlsx"
    path.parent.mkdir(parents=True)
    path.touch()
    web = "https://h-my.sharepoint.com/personal/me/Documents/Work/My%20Book.xlsx"
    sent, front = [], iter(["Book1", web])

    def tell(h, body, *a, **k):
        sent.append((body, a))
        if "active" in body:
            return next(front)
        return f"Book1\tBook1\nMy Book.xlsx\t{web}\n" if "repeat" in body else ""
    monkeypatch.setattr(mac, "tell", tell)
    monkeypatch.setattr(mac, "time", NOSLEEP)
    monkeypatch.setattr(mac.subprocess, "run", lambda *a, **k: pytest.fail("opened"))
    monkeypatch.setattr(mac, "same_file", lambda name, p: name == web)
    assert mac.open_target(EXCEL, path) == web
    assert ("activate object workbook (item 1 of argv)", ("My Book.xlsx",)) in sent


def test_open_closes_the_message_it_causes(monkeypatch, tmp_path):
    sent, path = [], tmp_path / "a.xlsx"
    path.touch()
    answers = iter(["", ""])                 # the active workbook, then the open workbooks: none

    def tell(h, body, *a, **k):
        try:
            return next(answers)
        except StopIteration:
            raise Busy("waiting on a dialog") from None
    monkeypatch.setattr(mac, "tell", tell)
    monkeypatch.setattr(mac.subprocess, "run", lambda *a, **k: None)
    monkeypatch.setattr(mac, "time", NOSLEEP)
    monkeypatch.setattr(mac, "dialogs", lambda h: "")
    closing(monkeypatch, ["Sorry, Excel can't open two workbooks with the same name at the same time."], sent)
    with pytest.raises(VBAError, match="did not open a.xlsx\nthe tool closed Microsoft Excel's message: Sorry"):
        mac.open_target(EXCEL, path)
    assert sent == [mac.CLOSE, mac.CLOSE]


def test_backend(monkeypatch):
    monkeypatch.setattr(sys, "platform", "darwin")
    assert live.backend() is mac


# --- Word: a document protected for forms, and an add-in entry left without its file -------------------

def word_app(monkeypatch, answers):
    """Word that runs, answering each AppleScript body by the first key it contains; records what was sent."""
    sent = []

    def tell(host, body, *args, **k):
        sent.append((body, args))
        for key, answer in answers.items():
            if key in body:
                return answer.pop(0) if isinstance(answer, list) else answer
        return ""
    monkeypatch.setattr(mac, "tell", tell)
    monkeypatch.setattr(mac, "running", lambda host: True)
    monkeypatch.setattr(mac, "start", lambda host: None)
    return sent


def test_word_refuses_to_load_while_a_form_is_open(monkeypatch):
    sent = word_app(monkeypatch, {mac.FORMS: "Form.docx\n"})
    with pytest.raises(VBAError, match="protected for filling in forms is open: Form.docx"):
        mac.load(WORD, CODE)
    assert not any("add addin" in body for body, _ in sent)
    assert not mac.dev_path(WORD).exists()


def test_word_unload_removes_the_entry_even_when_not_installed(monkeypatch):
    mac.dev_path(WORD).parent.mkdir(parents=True)
    mac.dev_path(WORD).touch()
    sent = word_app(monkeypatch, {"if vbaName is": ["ok 1", "none 0"], mac.FORMS: ""})
    assert mac.unload(WORD) is True
    assert any("delete add in (item 1 of argv)" in body for body, _ in sent)
    assert not mac.dev_path(WORD).exists()


def test_word_unload_keeps_the_file_when_word_keeps_the_entry(monkeypatch):
    mac.dev_path(WORD).parent.mkdir(parents=True)
    mac.dev_path(WORD).touch()
    word_app(monkeypatch, {"if vbaName is": "ok 1", mac.FORMS: ""})
    with pytest.raises(VBAError, match="kept its entry"):
        mac.unload(WORD)
    assert mac.dev_path(WORD).exists()       # an entry without its file would break every later command


def test_word_unload_waits_while_a_form_is_open(monkeypatch):
    mac.dev_path(WORD).parent.mkdir(parents=True)
    mac.dev_path(WORD).touch()
    sent = word_app(monkeypatch, {"if vbaName is": "ok 1", mac.FORMS: "Form.docx\n"})
    with pytest.raises(VBAError, match="Form.docx"):
        mac.unload(WORD)
    assert mac.dev_path(WORD).exists()
    assert not any("delete add in" in body for body, _ in sent)


def test_word_drops_a_broken_entry_by_the_position_it_was_seen(monkeypatch):
    sent = word_app(monkeypatch, {"if vbaName is (item 1": ["broken 2", "none 0"], mac.FORMS: ""})
    assert mac.unload(WORD) is False
    drop = [(body, args) for body, args in sent if "delete add in (item 1 of argv as integer)" in body]
    assert drop and drop[0][1] == ("2", "VBADev.dotm")
    assert 'contains ("\\"" & (item 2 of argv)' in drop[0][0]    # checked again before the delete


def test_word_says_when_it_keeps_a_broken_entry(monkeypatch):
    word_app(monkeypatch, {"if vbaName is (item 1": "broken 1", mac.FORMS: ""})
    with pytest.raises(VBAError, match="kept a broken entry"):
        mac.unload(WORD)


def test_find_names_our_entry_only():
    assert "if vbaName is (item 1 of argv) then" in mac.FIND
    assert 'e contains ("\\"" & (item 1 of argv) & "\\"")' in mac.FIND
    assert "get ({flag} of add in i) as text" in mac.FIND        # an entry that gives its name but nothing else
    assert mac.FIND.rstrip().endswith('return "none 0"')


def test_word_entry_without_its_file_is_broken(monkeypatch):
    sent = word_app(monkeypatch, {"if vbaName is (item 1": ["ok 3", "none 0"], mac.FORMS: ""})
    assert not mac.dev_path(WORD).exists()
    assert mac.unload(WORD) is False
    drop = [args for body, args in sent if "delete add in (item 1 of argv as integer)" in body]
    assert drop == [("3", "VBADev.dotm")]


def test_word_status_reports_a_broken_entry_and_forms(monkeypatch):
    word_app(monkeypatch, {"if vbaName is (item 1": "broken 1", mac.FORMS: "A.docx\nB.docx\n"})
    monkeypatch.setattr(mac, "dialogs", lambda host: "")
    answer = mac.status(WORD)
    assert answer["broken_entry"] is True and answer["forms_protected"] == ["A.docx", "B.docx"]
    assert answer["loaded"] is False


def test_powerpoint_entry_without_its_file_is_its_normal_state(monkeypatch):
    ppt = files.HOSTS["powerpoint"]
    sent = word_app(monkeypatch, {"if vbaName is (item 1": "ok 2", "loaded of add in": "false"})
    assert mac.entry(ppt) == ("ok", 2) and not mac.dev_path(ppt).exists()
    assert mac.is_loaded(ppt) is False
    assert not any("delete add in" in body for body, _ in sent)
