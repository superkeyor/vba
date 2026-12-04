"""Office files on disk, through pyOpenVBA. No Office needed, any platform."""

import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from pyopenvba import ExcelFile, PowerPointFile, WordFile

from . import VBAError, source


# files that can hold macros: opening one may prompt
MACRO_TYPES = (
    ".docm", ".dotm", ".doc", ".dot",
    ".xlsm", ".xlsb", ".xltm", ".xlam", ".xls", ".xlt", ".xla",
    ".pptm", ".potm", ".ppsm", ".ppam", ".ppt", ".pot", ".pps", ".ppa",
)
STAMP = "%Y%m%d-%H%M%S-%f"
STAMPED = re.compile(r"(?P<stem>.+)-(?P<stamp>\d{8}-\d{6}-\d{6})(?P<suffix>\.\w+)")


@dataclass(frozen=True)
class Host:
    key: str
    app: str            # application and process name on a Mac
    exe: str            # process name on Windows
    library: type
    created: str        # extension that pyOpenVBA can create
    dev: str            # file name of the dev add-in
    editable: tuple
    retype: tuple = ()  # content types (as created, as add-in) when the extensions differ
    extra: str = ""     # extension pyOpenVBA can only read: edited under the created type


HOSTS = {
    "word": Host(
        "word", "Microsoft Word", "WINWORD.EXE", WordFile, ".docm", "VBADev.dotm", (".dotm", ".docm"),
        (b"application/vnd.ms-word.document.macroEnabled.main+xml",
         b"application/vnd.ms-word.template.macroEnabledTemplate.main+xml"),
    ),
    "excel": Host("excel", "Microsoft Excel", "EXCEL.EXE", ExcelFile, ".xlam", "VBADev.xlam", (".xlsb", ".xlsm", ".xlam")),
    "powerpoint": Host(
        "powerpoint", "Microsoft PowerPoint", "POWERPNT.EXE", PowerPointFile, ".pptm", "VBADev.ppam", (".pptm", ".ppam"),
        (b"application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml",
         b"application/vnd.ms-powerpoint.addin.macroEnabled.main+xml"),
        ".ppam",
    ),
}


# Office's shared folder on a Mac: its apps read and write here without asking for access
OFFICE = Path.home() / "Library/Group Containers/UBF8T346G9.Office"
# the tool's folders in home(); on a Mac WORK and SNAPSHOTS are always in OFFICE / "vba", where Office never asks
WORK = "work-files"             # pictures a macro reads, exports it writes
SNAPSHOTS = "excel-snapshots"   # the workbook before each Excel run
ARCHIVES = "macro-archives"     # macro files before apply, remove and restore change them
LOADED = "loaded-code"          # source of the code currently loaded


def home():
    """ARCHIVES and LOADED; on a Mac by default the folder of WORK and SNAPSHOTS too."""
    path = os.environ.get("VBA_HOME")
    if path:
        return Path(path).expanduser()
    if sys.platform == "darwin":
        return OFFICE / "vba"
    if sys.platform == "win32":
        return Path(os.environ.get("LOCALAPPDATA", Path.home() / "AppData/Local")) / "vba"
    return Path(os.environ.get("XDG_DATA_HOME", Path.home() / ".local/share")) / "vba"


def running(host):
    """Whether the app runs. Office runs on a Mac and on Windows only."""
    if sys.platform == "darwin":
        return subprocess.run(["pgrep", "-x", host.app], capture_output=True).returncode == 0
    if sys.platform == "win32":
        try:
            done = subprocess.run(["tasklist", "/FI", f"IMAGENAME eq {host.exe}", "/NH"],
                                  capture_output=True, text=True, errors="replace")
        except OSError as e:
            raise VBAError(f"cannot see whether {host.app} runs ({e})") from None
        if done.returncode:
            raise VBAError(f"cannot see whether {host.app} runs (tasklist failed)")
        return host.exe.lower() in done.stdout.lower()
    return False


def stamp():
    return datetime.now().strftime(STAMP)


def retype(src, dst, old, new):
    """Copy an Office package with one content type replaced."""
    with zipfile.ZipFile(src) as a, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as b:
        for name in a.namelist():
            data = a.read(name)
            if name == "[Content_Types].xml":
                if old not in data:
                    raise VBAError(f"{src}: unexpected content type")
                data = data.replace(old, new)
            b.writestr(name, data)


def changed_parts(a, b):
    with zipfile.ZipFile(a) as x, zipfile.ZipFile(b) as y:
        names = set(x.namelist()) | set(y.namelist())
        both = set(x.namelist()) & set(y.namelist())
        return sorted(n for n in names if n not in both or x.read(n) != y.read(n))


def check(host, path):
    path = Path(path).expanduser().resolve()
    if path.suffix.lower() not in host.editable:
        raise VBAError(f"{path.name}: {host.key} files are {', '.join(host.editable)}")
    if not path.is_file():
        raise VBAError(f"no such file: {path}")
    return path


class Project:
    """A private copy of a file, so that the original is only ever read here."""

    def __init__(self, host, path):
        self.host, self.path = host, check(host, path)
        self._tmp = tempfile.TemporaryDirectory()
        tmp = Path(self._tmp.name)
        self.original = tmp / ("original" + self.path.suffix)
        shutil.copyfile(self.path, self.original)
        self.work = self.original
        try:
            if self.path.suffix.lower() == host.extra:
                self.work = tmp / ("work" + host.created)
                retype(self.original, self.work, host.retype[1], host.retype[0])
            self.file = host.library(self.work)
        except Exception as e:      # whatever a damaged file makes the library raise
            self._tmp.cleanup()
            raise VBAError(f"{self.path.name} cannot be read: {e}") from None

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        self.file.close()
        self._tmp.cleanup()

    def modules(self):
        return {name: self.file.get_module(name) for name in self.file.module_names()}

    def procedures(self):
        return {name: source.procedures(text) for name, text in self.modules().items()}

    def module_for(self, names, wanted=None):
        """The module that new code belongs in."""
        procs = self.procedures()
        if wanted:
            match = [m for m in procs if m.lower() == wanted.lower()]
            if not match:
                raise VBAError(f"no module {wanted}; there is {', '.join(procs)}")
            return match[0]
        names = {n.lower() for n in names}
        holders = [m for m, ps in procs.items() if names & {p.name.lower() for p in ps}]
        holders = holders or [m for m, ps in procs.items() if ps]
        if len(holders) != 1:
            raise VBAError(f"name the module with --module: {', '.join(holders or procs)}")
        return holders[0]

    def saved(self, module, text):
        """The file with one module changed, as a checked temporary file."""
        others = {m: t for m, t in self.modules().items() if m != module}
        self.file.set_module(module, text.replace("\n", "\r\n"))
        tmp = Path(self._tmp.name)
        out = tmp / ("out" + self.work.suffix)
        self.file.save(out)
        back = self.host.library(out)
        try:
            problems = list(back.validate())
            if source.normalize(back.get_module(module)).rstrip() != source.normalize(text).rstrip():
                problems.append("the code does not read back the same")
            if any(back.get_module(m) != t for m, t in others.items()):
                problems.append("another module changed")
        finally:
            back.close()
        if self.work is not self.original:
            final = tmp / ("final" + self.path.suffix)
            retype(out, final, *self.host.retype)
            out = final
        bad = [p for p in changed_parts(self.original, out) if not p.endswith("vbaProject.bin")]
        if bad:
            problems.append(f"other parts changed: {', '.join(bad)}")
        if problems:
            raise VBAError("not written: " + "; ".join(problems))
        return out


def backup(path):
    """Outside the original's folder: Office opens whatever lies in a startup folder."""
    folder = home() / ARCHIVES
    folder.mkdir(parents=True, exist_ok=True)
    copy = folder / f"{path.stem}-{stamp()}{path.suffix}"
    shutil.copy2(path, copy)
    if copy.read_bytes() != path.read_bytes():
        raise VBAError(f"the backup {copy} does not match")
    return copy


def stamped(folder):
    """(path, original name, time) of the files that this tool put in a folder of its own, newest first.

    folder: a name in home(), or a full path.
    """
    found = []
    for path in (home() / folder).glob("*"):
        m = STAMPED.fullmatch(path.name)
        if not m or path.name.startswith("~$") or path.is_symlink() or not path.is_file():
            continue
        try:
            # from the name: a copy keeps the modification time of its original
            when = datetime.strptime(m["stamp"], STAMP)
        except ValueError:
            continue
        found.append((path, m["stem"] + m["suffix"], when))
    return sorted(found, key=lambda f: f[2], reverse=True)


def replace(path, new):
    """Put new in place of path in one step, keeping its permissions."""
    tmp = path.with_name(f".vba-{stamp()}.tmp")
    try:
        shutil.copyfile(new, tmp)
        shutil.copymode(path, tmp)
        os.replace(tmp, path)
    finally:
        tmp.unlink(missing_ok=True)


def build(host, code, out, more=None):
    """An add-in file with the code in Module1, and more modules as {name: code}."""
    modules = {"Module1": code, **(more or {})}
    out = Path(out)
    with tempfile.TemporaryDirectory() as tmp:
        made = Path(tmp) / ("made" + host.created)
        file = host.library.create_new(made)
        for name, text in modules.items():
            text = text.replace("\r\n", "\n").replace("\n", "\r\n")
            if name in file.module_names():
                file.set_module(name, text)
            else:
                file.vba_project().add_module(name, text)
        file.save(made)
        file.close()
        back = host.library(made)
        try:
            problems = list(back.validate())
            for name, text in modules.items():
                if source.normalize(back.get_module(name)).rstrip() != source.normalize(text).rstrip():
                    problems.append(f"{name} does not read back the same (unsupported characters?)")
        finally:
            back.close()
        if problems:
            raise VBAError("cannot build the add-in: " + "; ".join(problems))
        if host.retype:
            retype(made, out, *host.retype)
        else:
            shutil.copyfile(made, out)
    return out
