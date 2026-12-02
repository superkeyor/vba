"""Macros that come with the tool, in macros/APP.bas: tested, in every dev add-in, and run by name like any other.

Their public names start with VBA, private ones with VBALib. The comment lines right above a macro describe it,
and are what list --library shows. They take and return text, and need no module-level declarations.
"""

import re
from pathlib import Path

from . import source

FOLDER = Path(__file__).parent / "macros"
MODULE = "VBALibrary"


def code(host):
    path = FOLDER / f"{host.key}.bas"
    return source.normalize(path.read_text(encoding="utf-8")) if path.is_file() else ""


def macros(host):
    """[{name, usage, about}] of the public macros."""
    text = code(host)
    lines = text.split("\n")
    found = []
    for p in source.procedures(text):
        if p.private:
            continue
        about = [line.strip().lstrip("'").strip() for line in lines[source.above_comments(lines, p.start):p.start]]
        found.append({"name": p.name, "usage": usage(p), "about": about})
    return found


def usage(proc):
    """Such as VBAReadText [first="1"] [last=""]: arguments in order, optional ones in brackets."""
    head = next(source.logical_lines(proc.text.split("\n")))[2]
    inside = head[head.index("(") + 1:head.rindex(")")]
    words = [proc.name]
    for arg in filter(None, (a.strip() for a in inside.split(","))):
        m = re.match(r"(?i)(Optional\s+)?(?:ByVal\s+|ByRef\s+)?(\w+)(?:\s+As\s+\w+)?(?:\s*=\s*(.+))?$", arg)
        words.append(f"[{m[2]}={m[3]}]" if m[1] else m[2])
    return " ".join(words)


def names(host):
    """Every procedure name of the library, lower case: the code given must not reuse one."""
    return {p.name.lower() for p in source.procedures(code(host))}
