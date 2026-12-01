"""Read, change, debug and install VBA for Word, Excel and PowerPoint."""

from importlib.metadata import PackageNotFoundError, version

try:
    __version__ = version("vba")
except PackageNotFoundError:
    __version__ = "0"


class VBAError(Exception):
    """A problem to show to the user as is."""


class Busy(VBAError):
    """The app waits on a dialog or a macro. Sending it anything more can make it quit (Excel does)."""
