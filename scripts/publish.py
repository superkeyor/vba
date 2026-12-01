"""Bump, build and upload; publish.sh owns the checks before and the Git steps after."""

import argparse
import configparser
import os
import re
import shutil
import subprocess
import sys
import tempfile
import tomllib
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
PUBLISH_URL = "https://upload.pypi.org/legacy/"


def publish_token():
    """Read environment credentials or the standard PyPI section without exposing secrets."""
    token = os.environ.get("UV_PUBLISH_TOKEN", "").strip()
    if token:
        return token
    config = configparser.ConfigParser(interpolation=None)
    try:
        with (Path.home() / ".pypirc").open(encoding="utf-8") as stream:
            config.read_file(stream)
    except (OSError, UnicodeError, configparser.Error):
        raise ValueError(
            "Cannot read ~/.pypirc; supply UV_PUBLISH_TOKEN or a valid [pypi] token configuration."
        ) from None
    if not config.has_section("pypi"):
        raise ValueError("Missing [pypi] section in ~/.pypirc.")
    repository = config.get("pypi", "repository", fallback=PUBLISH_URL).strip()
    if repository.rstrip("/") != PUBLISH_URL.rstrip("/"):
        raise ValueError("The ~/.pypirc [pypi] repository must be the standard PyPI upload URL.")
    username = config.get("pypi", "username", fallback="").strip()
    token = config.get("pypi", "password", fallback="").strip()
    if username != "__token__" or not token:
        raise ValueError("The ~/.pypirc [pypi] section requires username = __token__ and a password token.")
    return token


def bump_component(version):
    """Select uv's bump component while preserving single-digit minor/patch rollover."""
    if not isinstance(version, str) or not re.fullmatch(r"\d+\.\d\.\d", version):
        raise ValueError("Release version must have a numeric major and single-digit minor and patch.")
    _, minor, patch = version.split(".")
    if patch != "9":
        return "patch"
    return "major" if minor == "9" else "minor"


def project_version():
    return tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))["project"]["version"]


def build(directory, version):
    subprocess.run(["uv", "build", "--out-dir", str(directory)], cwd=ROOT, check=True)
    artifacts = [directory / f"vba-{version}.tar.gz", directory / f"vba-{version}-py3-none-any.whl"]
    if any(not artifact.is_file() for artifact in artifacts):
        raise ValueError("uv build did not produce the expected sdist and universal wheel.")
    return artifacts


def release(dry_run):
    token = publish_token()
    component = bump_component(project_version())
    with tempfile.TemporaryDirectory(prefix="vba-release-") as directory:
        if dry_run:
            build(Path(directory), project_version())
            print(f"Would bump {project_version()} ({component}) and upload.", flush=True)
            return
        pyproject = ROOT / "pyproject.toml"
        before = pyproject.read_bytes()
        try:
            subprocess.run(["uv", "version", "--bump", component, "--frozen"], cwd=ROOT, check=True)
            version = project_version()
            artifacts = build(Path(directory), version)
            dist = ROOT / "dist"
            dist.mkdir(exist_ok=True)
            for previous in dist.glob("vba-*"):
                previous.unlink()
            retained = [shutil.copy2(artifact, dist / artifact.name) for artifact in artifacts]
        except BaseException:
            # nothing is uploaded yet
            pyproject.write_bytes(before)
            raise
        subprocess.run(
            ["uv", "publish", "--publish-url", PUBLISH_URL, "--trusted-publishing", "never", *map(str, retained)],
            cwd=ROOT, env={**os.environ, "UV_PUBLISH_TOKEN": token}, check=True,
        )
    print(f"Published vba {version}; artifacts retained in dist/.", flush=True)


def main(argv=None):
    parser = argparse.ArgumentParser(
        description="Bump, build and upload vba with uv; use publish.sh for the complete release.",
        epilog="Credentials: UV_PUBLISH_TOKEN, otherwise ~/.pypirc [pypi]. Never pass secrets as arguments.",
    )
    parser.add_argument("-n", "--dry-run", action="store_true", help="build only")
    try:
        release(parser.parse_args(argv).dry_run)
    except subprocess.CalledProcessError as exc:
        print(f"Release command failed (exit {exc.returncode}). Any completed uploads remain published; "
              "inspect the version and PyPI before retrying.", file=sys.stderr)
        return exc.returncode if exc.returncode > 0 else 1
    except (OSError, ValueError, KeyError) as exc:
        print(f"Release failed: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
