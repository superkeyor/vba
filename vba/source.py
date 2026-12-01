"""VBA source text: find, extract and replace procedures."""

import re
from dataclasses import dataclass

from . import VBAError

PROC = re.compile(
    r"^\s*(?:(?P<scope>Public|Private|Friend)\s+)?(?:Static\s+)?"
    r"(?P<kind>Sub|Function|Property\s+(?:Get|Let|Set))\s+(?P<name>\w+)",
    re.I,
)
# Hidden in the editor: a macro's description or shortcut key, on lines inside the procedure
MEMBER = re.compile(r"^\s*Attribute \w+\.VB_\w+")
BLOCK = re.compile(r"^\s*(?:(?:Public|Private)\s+)?(?:Type|Enum)\s+\w+|^\s*#", re.I)
DECLARED = re.compile(
    r"^\s*(?:(?:Public|Private|Global|Dim|Const|WithEvents|Declare|PtrSafe|Sub|Function)\s+)+(?P<name>\w+)", re.I
)
# Office runs these by itself, so loading one would be a side effect
AUTO = re.compile(r"^(?:Auto_?(?:Open|Exec|New|Close|Exit|Add|Remove)|(?:Document|Workbook|Presentation|App)_\w+)$", re.I)


@dataclass(frozen=True)
class Proc:
    name: str
    kind: str       # sub, function, property get/let/set
    private: bool
    start: int      # line index of the declaration
    end: int        # line index after End Sub/Function/Property
    text: str

    @property
    def key(self):
        return (self.name.lower(), self.kind if self.kind.startswith("property") else "")


def normalize(text):
    """Line feeds only, without the hidden Attribute lines."""
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    return "\n".join(line for line in lines if not re.match(r"^Attribute VB_\w+ = ", line))


def without_comment(line):
    """The code on a line: no strings, no comment."""
    line = re.sub(r'"(?:[^"]|"")*"', '""', line)
    return re.sub(r"^\s*Rem\b.*", "", line.split("'")[0], flags=re.I)


def logical_lines(lines):
    """(first index, index after the last, joined text), with ' _' continuations joined."""
    i = 0
    while i < len(lines):
        j = i
        text = lines[i]
        while re.search(r"\s_\s*$", lines[j]) and j + 1 < len(lines):
            j += 1
            text = re.sub(r"_\s*$", "", text) + lines[j]
        yield i, j + 1, text
        i = j + 1


def procedures(text):
    lines = normalize(text).split("\n")
    found, start, match = [], None, None
    for first, after, joined in logical_lines(lines):
        code = without_comment(joined)
        if start is None:
            match = PROC.match(code)
            if not match:
                continue
            start = first
            word = match["kind"].split()[0]
            closing = re.compile(rf"(?:^|:)\s*End\s+{word}\b", re.I)
        if closing.search(code):
            kind = " ".join(match["kind"].lower().split())
            private = (match["scope"] or "").lower() == "private"
            found.append(Proc(match["name"], kind, private, start, after, "\n".join(lines[start:after])))
            start = None
    if start is not None:
        raise VBAError(f"{match['name']}: no End {match['kind'].split()[0]}")
    return found


def declarations(text):
    """Lines above the first procedure that are code, joined and trimmed."""
    lines = normalize(text).split("\n")
    procs = procedures(text)
    head = lines[:procs[0].start] if procs else lines
    return [(joined if after == first + 1 else "\n".join(head[first:after])).rstrip()
            for first, after, joined in logical_lines(head) if without_comment(joined).strip()]


def visible(text):
    """A procedure as the editor shows it."""
    return "\n".join(line for line in text.split("\n") if not MEMBER.match(line))


def with_members(text, old):
    """text with the hidden lines of the procedure it replaces, right below the declaration."""
    lines = visible(text).split("\n")
    hidden = [line for line in old.split("\n") if MEMBER.match(line)]
    _, after, _ = next(logical_lines(lines))
    return lines[:after] + hidden + lines[after:]


def squash(line):
    return " ".join(line.split()).lower()


def called(proc, names):
    """The names in names (lower case) that proc uses."""
    code = " ".join(without_comment(line) for line in proc.text.split("\n"))
    return {w.lower() for w in re.findall(r"\w+", code)} & names - {proc.name.lower()}


def extract(text, wanted):
    """The wanted procedures, every procedure of the module they use, and the declarations."""
    procs = procedures(text)
    by_name = {}
    for p in procs:
        by_name.setdefault(p.name.lower(), []).append(p)
    missing = [w for w in wanted if w.lower() not in by_name]
    if missing:
        raise VBAError(f"not found: {', '.join(missing)}")
    todo, keep = [w.lower() for w in wanted], set()
    while todo:
        name = todo.pop()
        if name in keep:
            continue
        keep.add(name)
        for p in by_name[name]:
            todo.extend(called(p, by_name.keys()))
    parts = ["\n".join(declarations(text))] if declarations(text) else []
    parts += [visible(p.text) for p in procs if p.name.lower() in keep]
    return "\n\n".join(parts) + "\n"


def split_module(text):
    """(hidden lines at the top, the other lines). Attribute lines stay in place, so indexes refer to the part below them."""
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    head = 0
    while head < len(lines) and lines[head].startswith("Attribute VB_"):
        head += 1
    attributes, body = lines[:head], lines[head:]
    if any(re.match(r"^Attribute VB_\w+ = ", line) for line in body):
        raise VBAError("Attribute lines inside the module are not supported")
    return attributes, body


def above_comments(body, start):
    """The index where the comments that belong to the procedure at start begin."""
    while start > 0 and body[start - 1].lstrip().startswith("'"):
        start -= 1
    return start


def remove(target, wanted):
    """(target without the wanted procedures and the comments right above them, names removed)"""
    attributes, body = split_module(target)
    wanted = {w.lower(): w for w in wanted}
    gone = [p for p in procedures("\n".join(body)) if p.name.lower() in wanted]
    missing = [w for key, w in wanted.items() if key not in {p.name.lower() for p in gone}]
    if missing:
        raise VBAError(f"not found: {', '.join(missing)}")
    for p in reversed(gone):
        start = above_comments(body, p.start)
        del body[start:p.end]
        # one blank line stays between the neighbors
        while start < len(body) and not body[start].strip() and (start == 0 or not body[start - 1].strip()):
            del body[start]
    return "\n".join(attributes + body), list(dict.fromkeys(p.name for p in gone))


def merge(target, new):
    """target with the procedures of new replaced or appended: (text, replaced, added).

    Only those lines change. Declarations that target lacks are added above its first procedure,
    unless that would redefine a name or needs judgement (Type, Enum, #If, Option).
    """
    attributes, body = split_module(target)
    new_procs = procedures(new)
    if not new_procs:
        raise VBAError("the source has no procedure")
    if len({p.key for p in new_procs}) != len(new_procs):
        raise VBAError("the source defines a procedure twice")
    old = {}
    for p in procedures("\n".join(body)):
        if p.key in old:
            raise VBAError(f"the target defines {p.name} twice")
        old[p.key] = p

    present = declarations("\n".join(body))
    have = {squash(d) for d in present}
    names = {m["name"].lower() for d in present if (m := DECLARED.match(d))}
    extra = [d for d in declarations(new) if squash(d) not in have]
    for d in extra:
        m = DECLARED.match(d)
        if BLOCK.match(d) or not m:
            raise VBAError(f"add this declaration in the VBA editor first: {d.strip()}")
        if m["name"].lower() in names:
            raise VBAError(f"already declared differently: {d.strip()}")

    replaced, added = [], []
    for p in sorted(new_procs, key=lambda p: -old[p.key].start if p.key in old else 0):
        if p.key in old:
            body[old[p.key].start:old[p.key].end] = with_members(p.text, old[p.key].text)
            replaced.append(p.name)
        else:
            added.append(p)
    if extra:
        first = above_comments(body, min((p.start for p in old.values()), default=len(body)))
        body[first:first] = extra + [""]
    for p in added:
        while body and not body[-1].strip():
            body.pop()
        body += ([""] if body else []) + visible(p.text).split("\n") + [""]
    return "\n".join(attributes + body), replaced, [p.name for p in added]
