"""MCP server over stdio: newline-delimited JSON-RPC, standard library only.

It mirrors the command line: the same commands and options. Code comes as text or as the path of a .bas file,
and goes back as text (no -o).
"""

import json
import sys

from . import VBAError, __version__, cli, core

VERSIONS = ("2025-11-25", "2025-06-18", "2025-03-26", "2024-11-05")
APP = {"type": "string", "enum": ["word", "excel", "powerpoint"]}
TEXT = {"type": "string"}
FILE = {"type": "string", "description": "Macro file; default Normal.dotm or PERSONAL.XLSB"}
WHERE = {
    "macro": {"type": "string", "description": "Sub or Function to run; a Function's value is returned"},
    "args": {"type": "array", "items": TEXT, "description": "Passed as text"},
    "doc": {"type": "string", "description": ("Full path of the file to run on, or in Word and Excel the name of "
                                              "an open file that was never saved (such as Document2). "
                                              "Give this or new.")},
    "new": {"type": "boolean", "description": "Run on a new blank file, left open unless close"},
    "close": {"type": "boolean", "description": "With new: close the new file without saving after the run"},
    "track": {"type": "string", "enum": ["on", "off"],
              "description": "Word: Track Changes for the run, then as it was; default as the document has it"},
    "timeout": {"type": "integer", "minimum": 1, "maximum": 600},
}
DRY_RUN = {"type": "boolean", "description": "Show the change without writing"}
NAMES = {"type": "array", "items": TEXT, "minItems": 1}
MODULE = {"type": "string", "description": "Module, when the names do not tell which one"}
CODE = {"type": "string", "description": "VBA source of a standard module. Give this or code_file."}
CODE_FILE = {"type": "string", "description": "Full path of a .bas file with the source, instead of code: "
                                              "for long code, or code you edit between runs"}

INSTRUCTIONS = (
    "Runs VBA in the user's own Word, Excel or PowerPoint on a Mac, and changes their macro files. "
    "For a task that a macro from list with library does, run that instead. "
    "Word and PowerPoint change the open file, and each run is one undo step. "
    "Excel changes the open workbook too, but cannot undo a macro: before each run the tool saves a snapshot, "
    "named in the answer and in an error. Nothing is saved; the macro or the user saves. Unload when done. "
    "Before apply, remove, restore or prune: run it with dry_run, show the user the result, and wait for their OK. "
    "They quit the app themselves. A message with one button, such as a compile error or an Excel alert, is closed "
    "and its text comes back in closed, or in the error as 'the tool closed'; at the end of your reply, tell the "
    "user each message the tool closed and what it said. A dialog with a choice is reported, never clicked, for "
    "the user to answer. Files a macro reads or writes, such as pictures to insert or PDFs to export, go in the "
    "work_files folder that status shows: copy them there first and use that path, or the app asks for access, which "
    "the tool refuses. On OneDrive a file's FullName and Path are web addresses: give a macro explicit local paths, "
    "and after a save check the file on disk. "
    "Write each macro self-contained: a step that only it uses goes inline, its settings in Const lines inside it; "
    "a Private helper only for code that two or more procedures use (help, note 14). "
    "For long code, or code you change between runs, write a .bas file and pass code_file instead of code. "
    "Test on new files with close, so that they do not pile up. "
    "Call help for the workflow and limits."
)

HELP = """\
Here the commands are tools of the same names, and an option such as --dry-run is dry_run.
Code is text (code) or a .bas file (code_file); extract gives text, so it has no -o.
The rest is the command line help:

""" + cli.HELP

# name: (description, properties, required, read-only, call)
TOOLS = {
    "help": ("Workflow for fixing a macro, what apply does, and the limits. Read this first.",
             {}, [], True, lambda h, a: HELP),
    "status": ("Whether the app runs, the dev add-in is loaded, or a dialog is open.",
               {"app": APP}, ["app"], True, lambda h, a: core.status(h)),
    "list": ("Macros in the user's macro file, or with library the tool's own, tested ones to run instead of writing code.",
             {"app": APP, "file": FILE,
              "library": {"type": "boolean", "description": "The tool's own macros, with how to call them"}},
             ["app"], True, lambda h, a: core.list_macros(h, a.get("file"), a.get("library", False))),
    "extract": ("Source of macros with the procedures and declarations they use.",
                {"app": APP, "names": NAMES, "file": FILE},
                ["app", "names"], True, lambda h, a: core.extract(h, a["names"], a.get("file"))),
    "load": ("Load code into the running app as a dev add-in, replacing what was loaded.",
             {"app": APP, "code": CODE, "code_file": CODE_FILE}, ["app"], False,
             lambda h, a: core.load(h, code_of(a))),
    "run": ("Run a macro of the code last given to load, or of the library (list with library), on one file; "
            "the code stays loaded. New code: load or exec.",
            {"app": APP, **WHERE}, ["app", "macro"], False,
            lambda h, a: core.run(h, a["macro"], a.get("args", []), **where(a))),
    "exec": ("Run a macro of the code given here on one file, in one step: load, run, unload. "
             "Replaces what was loaded.",
             {"app": APP, "code": CODE, "code_file": CODE_FILE, **WHERE}, ["app", "macro"], False,
             lambda h, a: core.execute(h, code_of(a), a["macro"], a.get("args", []), **where(a))),
    "unload": ("Remove the dev add-in.",
               {"app": APP, "loader": {"type": "boolean", "description": "Excel, closed: also remove the loader add-in"}},
               ["app"], False, lambda h, a: core.unload(h, a.get("loader", False))),
    "apply": (("Replace or add macros in the user's macro file. Not while the app may have the file open "
               "(help, note 8). Backs up first."),
              {"app": APP, "code": CODE, "code_file": CODE_FILE, "file": FILE, "module": MODULE, "dry_run": DRY_RUN},
              ["app"], False,
              lambda h, a: core.apply(h, code_of(a), a.get("file"), a.get("module"), a.get("dry_run", False))),
    "remove": ("Delete macros, or module-level declarations such as a Type or a Const, from the user's macro file. "
               "Not while the app may have the file open (help, note 8). Backs up first.",
               {"app": APP, "names": NAMES, "file": FILE, "module": MODULE, "dry_run": DRY_RUN}, ["app", "names"], False,
               lambda h, a: core.remove(h, a["names"], a.get("file"), a.get("module"), a.get("dry_run", False))),
    "restore": ("List the backups of the user's macro file, or put one back as the whole file. "
                "Puts one back only while the app cannot have the file open (help, note 8). Backs up first.",
                {"app": APP, "backup": {"type": "string", "description": "Name from the list; leave out to list"},
                 "file": FILE, "dry_run": DRY_RUN}, ["app"], False,
                lambda h, a: core.restore(h, a.get("backup"), a.get("file"), a.get("dry_run", False))),
    "prune": ("Permanently delete this tool's old backups, Excel snapshots and files for macros, except the newest "
              "backup and snapshot of each file name and files that are open. Macros are not touched.",
              {"days": {"type": "integer", "minimum": 0, "maximum": 36500,
                        "description": "Delete only what is at least this old; default 30"}, "dry_run": DRY_RUN},
              [], False, lambda h, a: core.prune(a.get("days", 30), a.get("dry_run", False))),
}
KINDS = {"string": str, "array": list, "boolean": bool, "integer": int}


def where(a):
    return {"doc": a.get("doc"), "new": a.get("new", False), "timeout": a.get("timeout", 60),
            "track": a.get("track"), "close": a.get("close", False)}


def code_of(a):
    """The code given as text or as a .bas file: exactly one of them."""
    if ("code" in a) == ("code_file" in a):
        raise VBAError("give code or code_file")
    return a["code"] if "code" in a else core.read_code(a["code_file"])


def check(args, properties, required):
    missing = [k for k in required if k not in args]
    if missing:
        raise VBAError(f"missing: {', '.join(missing)}")
    for key, value in args.items():
        rule = properties.get(key)
        if rule is None:
            raise VBAError(f"unknown argument: {key}")
        if not isinstance(value, KINDS[rule["type"]]) or (rule["type"] == "integer" and isinstance(value, bool)):
            raise VBAError(f"{key}: expected {rule['type']}")
        if value not in rule.get("enum", [value]) and key != "app":     # get_host knows short names too
            raise VBAError(f"{key}: {' or '.join(rule['enum'])}")
        if rule["type"] == "array" and not all(isinstance(v, str) for v in value):
            raise VBAError(f"{key}: expected strings")
        if rule["type"] == "array" and len(value) < rule.get("minItems", 0):
            raise VBAError(f"{key}: empty")
        if rule["type"] == "integer" and not rule["minimum"] <= value <= rule["maximum"]:
            raise VBAError(f"{key}: {rule['minimum']} to {rule['maximum']}")


def listing():
    return [{"name": name, "description": text,
             "inputSchema": {"type": "object", "properties": props, "required": required,
                             "additionalProperties": False},
             "annotations": {"readOnlyHint": reads, "destructiveHint": not reads, "openWorldHint": False}}
            for name, (text, props, required, reads, _) in TOOLS.items()]


def call(name, args):
    _, props, required, _, action = TOOLS[name]
    try:
        check(args, props, required)
        answer = action(core.get_host(args["app"]) if "app" in props else None, args)
        text, bad = answer if isinstance(answer, str) else json.dumps(answer, ensure_ascii=False, indent=2), False
    except Exception as e:  # one bad call must not end the session
        text, bad = str(e) if isinstance(e, VBAError) else f"{type(e).__name__}: {e}", True
    return {"content": [{"type": "text", "text": text}], "isError": bad}


def respond(message):
    """The answer to one message, or None for a notification."""
    if not isinstance(message, dict) or not isinstance(message.get("method"), str):
        if isinstance(message, dict) and ("result" in message or "error" in message):
            return None
        return {"jsonrpc": "2.0", "id": None, "error": {"code": -32600, "message": "invalid request"}}
    if "id" not in message:
        return None
    method, params, answer = message["method"], message.get("params") or {}, {"jsonrpc": "2.0", "id": message["id"]}
    if method == "initialize":
        asked = params.get("protocolVersion")
        answer["result"] = {"protocolVersion": asked if asked in VERSIONS else VERSIONS[0],
                            "capabilities": {"tools": {}}, "instructions": INSTRUCTIONS,
                            "serverInfo": {"name": "vba", "version": __version__}}
    elif method == "ping":
        answer["result"] = {}
    elif method == "tools/list":
        answer["result"] = {"tools": listing()}
    elif method == "tools/call" and params.get("name") in TOOLS and isinstance(params.get("arguments", {}), dict):
        answer["result"] = call(params["name"], params.get("arguments", {}))
    elif method == "tools/call":
        answer["error"] = {"code": -32602, "message": "unknown tool or bad arguments"}
    else:
        answer["error"] = {"code": -32601, "message": f"no method {method}"}
    return answer


def serve():
    for line in sys.stdin.buffer:
        if not line.strip():
            continue
        try:
            answer = respond(json.loads(line))
        except ValueError:
            answer = {"jsonrpc": "2.0", "id": None, "error": {"code": -32700, "message": "not JSON"}}
        if answer is not None:
            sys.stdout.buffer.write(json.dumps(answer, ensure_ascii=False).encode() + b"\n")
            sys.stdout.buffer.flush()
    return 0
