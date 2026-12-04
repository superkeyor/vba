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


def declarations(text, needed=None):
    """Lines above the first procedure that are code, joined and trimmed.

    needed: code (lower-case words) that the declarations are for. Then only the declarations it uses come,
    with those that they use in turn; Option and #If lines always come.
    """
    lines = normalize(text).split("\n")
    procs = procedures(text)
    head = lines[:procs[0].start] if procs else lines
    skip = set()
    if needed is not None:
        decls, words = declared(text), set(needed)
        used, grew = set(), True
        while grew:
            grew = False
            for d in decls:
                if d.start not in used and words & {n.lower() for n in d.names}:
                    used.add(d.start)
                    words |= words_of(d.text)
                    grew = True
        skip = {i for d in decls if d.start not in used for i in range(d.start, d.end)}
    return [(joined if after == first + 1 else "\n".join(head[first:after])).rstrip()
            for first, after, joined in logical_lines(head) if without_comment(joined).strip() and first not in skip]


def words_of(code):
    """The lower-case words of code, without its strings and comments."""
    return {w.lower() for line in code.split("\n") for w in re.findall(r"\w+", without_comment(line))}


BLOCK_NAME = re.compile(r"^\s*(?:(?:Public|Private)\s+)?(?P<word>Type|Enum)\s+(?P<name>\w+)", re.I)
# after a comma: Dim a As Long, b; Declare's own commas are inside its parentheses
MORE = re.compile(r"^\s*(?:WithEvents\s+)?(?P<name>\w+)", re.I)


@dataclass(frozen=True)
class Decl:
    names: tuple    # what the declaration declares: one name, or several after Dim a, b
    start: int      # line index of its first line
    end: int        # line index after its last line (End Type, End Enum)
    text: str
    block: bool = False     # a Type or Enum


def top_level_parts(code):
    """code split at the commas that are not inside parentheses."""
    parts, depth, part = [], 0, ""
    for ch in code:
        depth += {"(": 1, ")": -1}.get(ch, 0)
        if ch == "," and depth == 0:
            parts.append(part)
            part = ""
        else:
            part += ch
    return parts + [part]


def declared(text):
    """The module-level declarations: Type and Enum blocks, constants, variables and Declare lines."""
    lines = normalize(text).split("\n")
    procs = procedures(text)
    head = lines[:procs[0].start] if procs else lines
    found, block = [], None
    for first, after, joined in logical_lines(head):
        code = without_comment(joined)
        if m := (None if block else BLOCK_NAME.match(code)):
            block = (m["word"], m["name"], first)
            code = code[m.end():]           # it may close on the same line: Enum E: A: End Enum
        if block:
            if re.search(rf"(?:^|:)\s*End\s+{block[0]}\b", code, re.I):
                found.append(Decl((block[1],), block[2], after, "\n".join(head[block[2]:after]), True))
                block = None
            continue
        if not code.strip() or code.lstrip().startswith("#") or re.match(r"^\s*Option\b", code, re.I):
            continue
        names = []
        # several statements may share the line: Const A = 1: Const B = 2 (strings are blanked out above)
        for statement in code.split(":"):
            m = DECLARED.match(statement)
            if not m:
                continue
            names.append(m["name"])
            if not re.search(r"\bDeclare\b", statement, re.I):
                names += [n["name"] for part in top_level_parts(statement)[1:] if (n := MORE.match(part))]
        if names:
            found.append(Decl(tuple(names), first, after, "\n".join(head[first:after])))
    if block:
        raise VBAError(f"{block[1]}: no End {block[0]}")
    return found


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
    """The wanted procedures, every procedure of the module they use, and the declarations they use."""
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
    lines = normalize(text).split("\n")
    kept = [p for p in procs if p.name.lower() in keep]
    head = declarations(text, set().union(*(words_of(p.text) for p in kept)))
    parts = ["\n".join(head)] if head else []
    parts += ["\n".join(comments_of(lines, p) + [visible(p.text)]) for p in kept]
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


def comments_of(lines, proc):
    """The comment lines right above a procedure: its description."""
    return lines[above_comments(lines, proc.start):proc.start]


def names_in(text):
    """The lower-case names of a module's procedures and module-level declarations."""
    return ({p.name.lower() for p in procedures(text)}
            | {n.lower() for d in declared(text) for n in d.names})


def remove(target, wanted):
    """(target without the wanted procedures and module-level declarations, and the comments right above
    them, names removed)

    A declaration of several names (Dim a, b) goes only with all of them.
    """
    attributes, body = split_module(target)
    text = "\n".join(body)
    wanted = {w.lower(): w for w in wanted}
    # (names, first line, line after the last), in the order of the module
    gone = [((p.name,), p.start, p.end) for p in procedures(text) if p.name.lower() in wanted]
    for d in declared(text):
        mine = [n for n in d.names if n.lower() in wanted]
        if mine and len(mine) != len(d.names):
            raise VBAError(f"{d.text.strip()} declares {', '.join(d.names)}: remove them together, "
                           "or split it in the VBA editor first")
        if mine:
            gone.append((d.names, d.start, d.end))
    gone.sort(key=lambda g: g[1])
    names = list(dict.fromkeys(n for g in gone for n in g[0]))
    missing = [w for key, w in wanted.items() if key not in {n.lower() for n in names}]
    if missing:
        raise VBAError(f"not found: {', '.join(missing)}")
    for _, first, end in reversed(gone):
        start = above_comments(body, first)
        del body[start:end]
        # one blank line stays between the neighbors
        while start < len(body) and not body[start].strip() and (start == 0 or not body[start - 1].strip()):
            del body[start]
    return "\n".join(attributes + body), names


def code_of_block(text):
    """A Type or Enum block without comments and spacing, to compare two of them."""
    return "\n".join(squash(without_comment(line)) for line in text.split("\n") if without_comment(line).strip())


def new_declarations(target, new):
    """The declarations of new that target lacks, in order, each as its text: a Type or Enum block whole.

    Refuses one that would redefine a name of target, and #If and Option lines, which need judgement.
    """
    have = {squash(d) for d in declarations(target)}
    theirs = {n.lower(): d for d in declared(target) for n in d.names}
    blocks = {d.start: d for d in declared(new) if d.block}
    lines = normalize(new).split("\n")
    procs = procedures(new)
    head = lines[:procs[0].start] if procs else lines
    extra, inside = [], 0
    for first, after, joined in logical_lines(head):
        if first < inside or not without_comment(joined).strip():
            continue
        if first in blocks:
            block = blocks[first]
            inside = block.end
            there = theirs.get(block.names[0].lower())
            if there is None:
                extra.append(block.text.rstrip())
            elif code_of_block(there.text) != code_of_block(block.text):
                raise VBAError(f"already declared differently: {head[first].strip()}")
            continue
        d = (joined if after == first + 1 else "\n".join(head[first:after])).rstrip()
        if squash(d) in have:
            continue
        m = DECLARED.match(d)
        if BLOCK.match(d) or not m:
            raise VBAError(f"add this declaration in the VBA editor first: {d.strip()}")
        if m["name"].lower() in theirs:
            raise VBAError(f"already declared differently: {d.strip()}")
        extra.append(d)
    return extra


def merge(target, new):
    """target with the procedures of new replaced or appended: (text, replaced, added).

    Only those lines change. The comments right above a procedure in new come with it, and replace the old ones;
    a procedure without any keeps the old ones. Declarations that target lacks, Type and Enum blocks too, are
    added above its first procedure, unless that would redefine a name or needs judgement (#If, Option).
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

    extra = new_declarations("\n".join(body), new)

    # where new declarations go: the lines above it do not change below
    first = above_comments(body, min((p.start for p in old.values()), default=len(body)))
    new_lines = normalize(new).split("\n")
    replaced, added = [], []
    for p in sorted(new_procs, key=lambda p: -old[p.key].start if p.key in old else 0):
        if p.key in old:
            was = old[p.key]
            # the comments right above come with the procedure; without any, the old ones stay
            comments = comments_of(new_lines, p)
            start = above_comments(body, was.start) if comments else was.start
            body[start:was.end] = comments + with_members(p.text, was.text)
            replaced.append(p.name)
        else:
            added.append(p)
    if extra:
        body[first:first] = extra + [""]
    for p in added:
        while body and not body[-1].strip():
            body.pop()
        body += ([""] if body else []) + comments_of(new_lines, p) + visible(p.text).split("\n") + [""]
    return "\n".join(attributes + body), replaced, [p.name for p in added]
