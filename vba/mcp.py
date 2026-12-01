"""MCP server over stdio: newline-delimited JSON-RPC, standard library only.

install is left out on purpose: changing the user's own macro files takes a person at the command line.
Excel always works on a copy for the same reason.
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
    "doc": {"type": "string", "description": "Full path of the file to run on. Give this or new."},
    "new": {"type": "boolean", "description": "Run on a new blank file, left open"},
    "timeout": {"type": "integer", "minimum": 1, "maximum": 600},
}
CODE = {"type": "string", "description": "VBA source of a standard module"}

INSTRUCTIONS = (
    "Runs VBA in the user's own Word, Excel or PowerPoint on a Mac. Show the user the code before its first run on "
    "a real file. Word and PowerPoint change the open file (in Word, wrap edits in Application.UndoRecord); Excel "
    "works on a copy because it cannot undo macros. Unload when done. A dialog is reported, never clicked. "
    "Call vba_help for the workflow and limits."
)

HELP = """\
Here list, pull, load, run, exec, unload and status are the tools vba_list, vba_pull and so on.
Code is passed as text, not as a file. There is no install, --in-place or --loader: give the user the edited
code as a .bas file and the install command to run. The rest is the command line help:

""" + cli.HELP

# name: (description, properties, required, read-only, call)
TOOLS = {
    "vba_help": ("Workflow for fixing a macro, what install does, and the limits. Read this first.",
                 {}, [], True, lambda h, a: HELP),
    "vba_status": ("Whether the app runs, the dev add-in is loaded, or a dialog is open.",
                   {"app": APP}, ["app"], True, lambda h, a: core.status(h)),
    "vba_list": ("Macros in the user's macro file.",
                 {"app": APP, "file": FILE}, ["app"], True, lambda h, a: core.list_macros(h, a.get("file"))),
    "vba_pull": ("Source of macros with the procedures they use.",
                 {"app": APP, "names": {"type": "array", "items": TEXT, "minItems": 1}, "file": FILE},
                 ["app", "names"], True, lambda h, a: core.pull(h, a["names"], a.get("file"))),
    "vba_load": ("Load code into the running app as a dev add-in, replacing what was loaded.",
                 {"app": APP, "code": CODE}, ["app", "code"], False, lambda h, a: core.load(h, a["code"])),
    "vba_run": ("Run a macro of the loaded code on one file.",
                {"app": APP, **WHERE}, ["app", "macro"], False,
                lambda h, a: core.run(h, a["macro"], a.get("args", []), **where(a))),
    "vba_exec": ("Load code, run a macro on one file, unload.",
                 {"app": APP, "code": CODE, **WHERE}, ["app", "code", "macro"], False,
                 lambda h, a: core.execute(h, a["code"], a["macro"], a.get("args", []), **where(a))),
    "vba_unload": ("Remove the dev add-in.",
                   {"app": APP}, ["app"], False, lambda h, a: core.unload(h)),
}
KINDS = {"string": str, "array": list, "boolean": bool, "integer": int}


def where(a):
    return {"doc": a.get("doc"), "new": a.get("new", False), "timeout": a.get("timeout", 60)}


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
