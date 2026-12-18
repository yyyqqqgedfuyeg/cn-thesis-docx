"""Safe OOXML ZIP extraction, atomic rezipping, and OPC target resolution."""

from __future__ import annotations

import os
import posixpath
import re
import stat
import tempfile
import urllib.parse
import zipfile
from pathlib import Path, PureWindowsPath

_SCHEME_RE = re.compile(r"^[A-Za-z][A-Za-z0-9+.\-]*:")
XML_SPACE = " \t\r\n"


def _names_another_root(name: str) -> bool:
    return bool(PureWindowsPath(name).anchor)


def opc_target(target: str, source_part: str, target_mode: str = "") -> str | None:
    """Resolve an OPC relationship target relative to source_part."""
    if not target or target_mode.lower() == "external":
        return None
    target = urllib.parse.unquote(target)
    if _SCHEME_RE.match(target):
        return None
    if "\\" in target:
        raise ValueError(f"Relationship target is not a POSIX part name: {target!r}")

    joined = target.lstrip("/") if target.startswith("/") else posixpath.join(posixpath.dirname(source_part), target)
    parts: list[str] = []
    for segment in posixpath.normpath(joined).split("/"):
        if segment in ("", "."):
            continue
        if segment == "..":
            if not parts:
                raise ValueError(f"Relationship target escapes the package: {target!r}")
            parts.pop()
        else:
            parts.append(segment)

    if not parts:
        raise ValueError(f"Relationship target resolves to nothing: {target!r}")
    if _names_another_root("/".join(parts)):
        raise ValueError(f"Relationship target is not a part name: {target!r}")
    return "/".join(parts)


def rendered_text(text: str, preserve: bool) -> str:
    return text if preserve else text.strip(XML_SPACE)


def safe_extract(zf: zipfile.ZipFile, dest: Path) -> None:
    """Extract an OOXML archive while blocking symlinks and path traversal."""
    dest = dest.resolve()
    for info in zf.infolist():
        if stat.S_ISLNK(info.external_attr >> 16):
            raise ValueError(f"Symlink archive entry not allowed: {info.filename!r}")
        if _names_another_root(info.filename):
            raise ValueError(f"Unsafe archive entry: {info.filename!r}")
        target = (dest / info.filename).resolve()
        if not target.is_relative_to(dest):
            raise ValueError(f"Unsafe archive entry: {info.filename!r}")
        zf.extract(info, dest)


def rezip(src_dir: Path, out_path: Path) -> None:
    """Atomically repack an unpacked OOXML directory into a valid .docx archive."""
    files = sorted(p for p in src_dir.rglob("*") if p.is_file())
    ct = src_dir / "[Content_Types].xml"
    out_path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=out_path.name + ".", suffix=".tmp", dir=out_path.parent)
    tmp_out = Path(tmp_name)
    try:
        with os.fdopen(fd, "wb") as fh:
            with zipfile.ZipFile(fh, "w", zipfile.ZIP_DEFLATED) as zf:
                if ct.exists():
                    zf.write(ct, ct.relative_to(src_dir), compress_type=zipfile.ZIP_STORED)
                for f in files:
                    if f == ct:
                        continue
                    zf.write(f, f.relative_to(src_dir))
        if out_path.exists():
            mode = out_path.stat().st_mode & 0o777
        else:
            umask = os.umask(0)
            os.umask(umask)
            mode = 0o666 & ~umask
        os.chmod(tmp_out, mode)
        os.replace(tmp_out, out_path)
    finally:
        if tmp_out.exists():
            tmp_out.unlink()
