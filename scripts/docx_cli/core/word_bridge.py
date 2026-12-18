"""Cross-platform bridge for invoking local Microsoft Word (macOS / Windows)."""

from __future__ import annotations

import os
import platform
import re
import shutil
import subprocess
import sys
import uuid
import zipfile
from pathlib import Path
from typing import Any

from lxml import etree as LET

from ..errors import DocxCliError, ERR_FILE_NOT_FOUND, ERR_WORD_BRIDGE_FAILED

_MACOS_LOCATE_DOC_SNIPPET = r'''
    open inFile
    set docCount to count of documents
    set docObj to missing value
    repeat with di from 1 to docCount
        set d to document di
        if (posix full name of d) is equal to inPath then
            set docObj to d
            exit repeat
        end if
    end repeat
    if docObj is missing value then set docObj to active document
'''

_MACOS_REFRESH_SNIPPET = r'''
    set fCount to count of fields of docObj
    set fieldsUpdated to 0
    repeat with fi from 1 to fCount
        set fObj to field fi of docObj
        set fType to field type of fObj
        if fType is not field toc and fType is not field hyperlink and fType is not field page ref then
            if update field fObj then
                set fieldsUpdated to fieldsUpdated + 1
            end if
        end if
    end repeat
    set tocCount to count of tables of contents of docObj
    repeat with ti from 1 to tocCount
        update (table of contents ti of docObj)
    end repeat
'''


_MACOS_CLOSE_DOC_SNIPPET = r'''
    set closedAny to false
    repeat with di from (count of documents) to 1 by -1
        try
            set d to document di
            set dPath to posix full name of d
            if dPath is equal to outPath or dPath is equal to inPath then
                close d saving no
                set closedAny to true
            end if
        end try
    end repeat
    if not closedAny then
        try
            close docObj saving no
        end try
    end if
'''


_UPDATE_FIELDS_TAG_RE = re.compile(rb"<w:updateFields\b[^>]*/\s*>|<w:updateFields\b[^>]*>.*?</w:updateFields>")
_THEME_FONT_ATTR_RE = re.compile(rb'\s+w:(?:asciiTheme|hAnsiTheme|eastAsiaTheme|csTheme)="[^"]*"')
_LATENT_STYLES_RE = re.compile(rb"<w:latentStyles\b[^>]*>.*?</w:latentStyles>|<w:latentStyles\b[^>]*/\s*>", re.DOTALL)


_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_W = f"{{{_W_NS}}}"


def _snapshot_gallery_style_rpr(styles_bytes: bytes) -> dict[str, dict[str, Any]]:
    """Capture explicit rFonts & sz/szCs on gallery styles (keyed by lowercase style name) before Word save."""
    snap: dict[str, dict[str, Any]] = {}
    try:
        root = LET.fromstring(styles_bytes)
    except Exception:
        return snap
    for st in root.findall(f"{_W}style"):
        if st.get(f"{_W}qFormat") is None and st.find(f"{_W}qFormat") is None:
            continue
        nm = st.find(f"{_W}name")
        sname = (nm.get(f"{_W}val") or "").lower() if nm is not None else ""
        if not sname:
            continue
        rpr = st.find(f"{_W}rPr")
        if rpr is None:
            continue
        entry: dict[str, Any] = {}
        rf = rpr.find(f"{_W}rFonts")
        if rf is not None and rf.attrib:
            entry["rFonts"] = dict(rf.attrib)
        sz = rpr.find(f"{_W}sz")
        if sz is not None and sz.get(f"{_W}val"):
            entry["sz"] = sz.get(f"{_W}val")
        sz_cs = rpr.find(f"{_W}szCs")
        if sz_cs is not None and sz_cs.get(f"{_W}val"):
            entry["szCs"] = sz_cs.get(f"{_W}val")
        if entry:
            snap[sname] = entry
    return snap


def _restore_gallery_style_rpr(styles_bytes: bytes, snap: dict[str, dict[str, Any]]) -> bytes:
    """Re-hydrate explicit rFonts & sz stripped by Word deduplication against docDefaults."""
    if not snap:
        return styles_bytes
    try:
        root = LET.fromstring(styles_bytes)
    except Exception:
        return styles_bytes
    changed = False
    for st in root.findall(f"{_W}style"):
        nm = st.find(f"{_W}name")
        sname = (nm.get(f"{_W}val") or "").lower() if nm is not None else ""
        if sname not in snap:
            continue
        spec = snap[sname]
        rpr = st.find(f"{_W}rPr")
        if rpr is None:
            rpr = LET.SubElement(st, f"{_W}rPr")
        if "rFonts" in spec:
            rf = rpr.find(f"{_W}rFonts")
            if rf is None:
                rf = LET.SubElement(rpr, f"{_W}rFonts")
            for k, v in spec["rFonts"].items():
                if k not in rf.attrib:
                    rf.set(k, v)
            changed = True
        if "sz" in spec and rpr.find(f"{_W}sz") is None:
            el = LET.SubElement(rpr, f"{_W}sz")
            el.set(f"{_W}val", spec["sz"])
            changed = True
        if "szCs" in spec and rpr.find(f"{_W}szCs") is None:
            el = LET.SubElement(rpr, f"{_W}szCs")
            el.set(f"{_W}val", spec["szCs"])
            changed = True
    return LET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True) if changed else styles_bytes


def _prepare_macos_docx_without_update_prompt(src: Path) -> tuple[Path, bool, bytes | None, dict[str, dict[str, Any]]]:
    """Copy a .docx to /tmp with <w:updateFields> stripped so macOS Word won't block on modal prompt.

    Also snapshots curated <w:latentStyles> (when defSemiHidden='1') and gallery style rPrs so Word
    save cannot re-pollute the gallery or strip explicit fonts/sizes via docDefaults deduplication.
    """
    work = Path("/tmp") / f"docx_bridge_{os.getpid()}_{uuid.uuid4().hex[:8]}.docx"
    had_update_fields = False
    curated_latent_bytes: bytes | None = None
    style_rpr_snap: dict[str, dict[str, Any]] = {}
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(work, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/settings.xml" and _UPDATE_FIELDS_TAG_RE.search(data):
                had_update_fields = True
                data = _UPDATE_FIELDS_TAG_RE.sub(b"", data)
            elif item.filename == "word/styles.xml":
                m = _LATENT_STYLES_RE.search(data)
                if m and b'defSemiHidden="1"' in m.group(0):
                    curated_latent_bytes = m.group(0)
                style_rpr_snap = _snapshot_gallery_style_rpr(data)
            zout.writestr(item, data)
    return work, had_update_fields, curated_latent_bytes, style_rpr_snap


def _postprocess_refreshed_docx(
    docx_path: Path,
    *,
    restore_update_fields: bool,
    curated_latent_bytes: bytes | None = None,
    style_rpr_snap: dict[str, dict[str, Any]] | None = None,
) -> None:
    """Strip theme font attrs Word re-introduced during TOC refresh, restore updateFields, latentStyles & gallery rPr."""
    tmp = docx_path.with_name(f".{docx_path.stem}_uf_{uuid.uuid4().hex[:6]}.docx")
    try:
        with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "word/document.xml":
                    data = _THEME_FONT_ATTR_RE.sub(b"", data)
                elif item.filename == "word/styles.xml":
                    data = _THEME_FONT_ATTR_RE.sub(b"", data)
                    if curated_latent_bytes is not None:
                        if _LATENT_STYLES_RE.search(data):
                            data = _LATENT_STYLES_RE.sub(lambda _m: curated_latent_bytes, data, count=1)
                        else:
                            data = data.replace(b"</w:docDefaults>", b"</w:docDefaults>" + curated_latent_bytes, 1)
                    if style_rpr_snap:
                        data = _restore_gallery_style_rpr(data, style_rpr_snap)
                elif (
                    restore_update_fields
                    and item.filename == "word/settings.xml"
                    and not _UPDATE_FIELDS_TAG_RE.search(data)
                ):
                    data = data.replace(b"</w:settings>", b'<w:updateFields w:val="true"/></w:settings>', 1)
                zout.writestr(item, data)
        shutil.move(str(tmp), str(docx_path))
    finally:
        if tmp.exists():
            try:
                tmp.unlink()
            except OSError:
                pass


def _cleanup_temp_docx(work: Path) -> None:
    for candidate in (work, work.with_name(f"~${work.name[2:]}")):
        if candidate.exists():
            try:
                candidate.unlink()
            except OSError:
                pass


def _ensure_input(path: str | Path) -> Path:
    resolved = Path(path).expanduser().resolve()
    if not resolved.is_file():
        raise DocxCliError(ERR_FILE_NOT_FOUND, f"Input document not found: {resolved}")
    return resolved


def _run_osascript(script: str, args: list[str], timeout: int = 120) -> str:
    try:
        proc = subprocess.run(
            ["osascript", "-e", script, "--", *args],
            capture_output=True,
            text=True,
            timeout=timeout,
            check=False,
        )
    except subprocess.TimeoutExpired as exc:
        raise DocxCliError(
            ERR_WORD_BRIDGE_FAILED,
            "macOS Microsoft Word automation timed out. Check if Word is showing a permission/modal dialog.",
        ) from exc
    except FileNotFoundError as exc:
        raise DocxCliError(ERR_WORD_BRIDGE_FAILED, "osascript not found on macOS.") from exc

    if proc.returncode != 0:
        err = (proc.stderr or proc.stdout or "").strip()
        hint = ""
        if "-1743" in err or "Not authorized" in err or "permission" in err.lower():
            hint = " Please grant Automation permission for Terminal/Antigravity -> Microsoft Word in macOS Privacy & Security."
        raise DocxCliError(
            ERR_WORD_BRIDGE_FAILED,
            f"Microsoft Word automation failed: {err}{hint}",
        )
    return proc.stdout.strip()


def _parse_refresh_counts(raw: str) -> tuple[int, int]:
    toc_updated = 0
    fields_updated = 0
    for part in raw.split():
        if part.startswith("toc="):
            try:
                toc_updated = int(part.split("=", 1)[1])
            except ValueError:
                pass
        elif part.startswith("fields="):
            try:
                fields_updated = int(part.split("=", 1)[1])
            except ValueError:
                pass
    return toc_updated, fields_updated


def _convert_macos(src: Path, dst: Path) -> Path:
    dst.parent.mkdir(parents=True, exist_ok=True)
    script = (
        "on run argv\n"
        "    set inPath to item 1 of argv\n"
        "    set outPath to item 2 of argv\n"
        "    set inFile to POSIX file inPath\n"
        '    tell application "Microsoft Word"\n'
        "        activate\n"
        + _MACOS_LOCATE_DOC_SNIPPET
        + "        save as docObj file name outPath file format format document\n"
        + _MACOS_CLOSE_DOC_SNIPPET
        + "    end tell\n"
        "    return outPath\n"
        "end run\n"
    )
    _run_osascript(script, [str(src), str(dst)])
    if not dst.is_file():
        raise DocxCliError(
            ERR_WORD_BRIDGE_FAILED,
            f"Word reported success but output .docx was not created: {dst}",
        )
    return dst


def _convert_windows(src: Path, dst: Path) -> Path:
    dst.parent.mkdir(parents=True, exist_ok=True)
    try:
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise DocxCliError(
            ERR_WORD_BRIDGE_FAILED,
            "pywin32 (win32com.client) is required on Windows to automate Microsoft Word.",
        ) from exc

    word = None
    doc = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(str(src), ReadOnly=True)
        # 16 = wdFormatXMLDocument (.docx)
        doc.SaveAs2(str(dst), FileFormat=16)
    except Exception as exc:
        raise DocxCliError(ERR_WORD_BRIDGE_FAILED, f"Windows Word COM conversion failed: {exc}") from exc
    finally:
        if doc is not None:
            try:
                doc.Close(False)
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass

    if not dst.is_file():
        raise DocxCliError(ERR_WORD_BRIDGE_FAILED, f"Word COM did not produce: {dst}")
    return dst


def convert_doc_to_docx(input_path: str | Path, output_path: str | Path | None = None) -> Path:
    """Convert legacy .doc to .docx via local Microsoft Word (macOS / Windows)."""
    src = _ensure_input(input_path)
    dst = Path(output_path).expanduser().resolve() if output_path else src.with_suffix(".docx")

    system = platform.system().lower()
    if system == "darwin":
        return _convert_macos(src, dst)
    if system == "windows":
        return _convert_windows(src, dst)
    raise DocxCliError(
        ERR_WORD_BRIDGE_FAILED,
        f"Unsupported OS for local Microsoft Word bridge: {sys.platform}",
    )


def open_in_word(input_path: str | Path) -> Path:
    """Launch local Microsoft Word and open the document for manual inspection."""
    src = _ensure_input(input_path)
    system = platform.system().lower()
    if system == "darwin":
        script = r'''
on run argv
    set inFile to POSIX file (item 1 of argv)
    tell application "Microsoft Word"
        activate
        open inFile
    end tell
    return item 1 of argv
end run
'''
        _run_osascript(script, [str(src)])
        return src
    if system == "windows":
        try:
            import win32com.client  # type: ignore
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = True
            word.Documents.Open(str(src))
            return src
        except Exception as exc:
            raise DocxCliError(ERR_WORD_BRIDGE_FAILED, f"Windows Word open failed: {exc}") from exc
    raise DocxCliError(ERR_WORD_BRIDGE_FAILED, f"Unsupported OS: {sys.platform}")


def refresh_document_fields_detailed(
    input_path: str | Path,
    output_path: str | Path | None = None,
) -> dict[str, Any]:
    """Refresh all TOC and non-TOC fields via local Microsoft Word and return detailed stats."""
    src = _ensure_input(input_path)
    dst = Path(output_path).expanduser().resolve() if output_path else src
    dst.parent.mkdir(parents=True, exist_ok=True)

    system = platform.system().lower()
    if system == "darwin":
        work_src = src
        had_update_fields = False
        curated_latent_bytes = None
        style_rpr_snap: dict[str, dict[str, Any]] = {}
        is_temp_work = False
        if src.suffix.lower() == ".docx":
            work_src, had_update_fields, curated_latent_bytes, style_rpr_snap = _prepare_macos_docx_without_update_prompt(src)
            is_temp_work = True
        try:
            script = (
                "on run argv\n"
                "    set inPath to item 1 of argv\n"
                "    set outPath to item 2 of argv\n"
                "    set inFile to POSIX file inPath\n"
                '    tell application "Microsoft Word"\n'
                + _MACOS_LOCATE_DOC_SNIPPET
                + _MACOS_REFRESH_SNIPPET
                + "        if inPath is equal to outPath then\n"
                "            save docObj\n"
                "        else\n"
                "            save as docObj file name outPath file format format document\n"
                "        end if\n"
                + _MACOS_CLOSE_DOC_SNIPPET
                + "    end tell\n"
                '    return "toc=" & tocCount & " fields=" & fieldsUpdated\n'
                "end run\n"
            )
            work_out = work_src if is_temp_work else dst
            raw = _run_osascript(script, [str(work_src), str(work_out)])
            if is_temp_work:
                shutil.copy2(str(work_out), str(dst))
                _postprocess_refreshed_docx(
                    dst,
                    restore_update_fields=had_update_fields,
                    curated_latent_bytes=curated_latent_bytes,
                    style_rpr_snap=style_rpr_snap,
                )
        finally:
            if is_temp_work:
                _cleanup_temp_docx(work_src)
        toc_updated, fields_updated = _parse_refresh_counts(raw)
        return {
            "output_path": dst,
            "toc_updated": toc_updated,
            "fields_updated": fields_updated,
        }

    if system == "windows":
        word = None
        doc = None
        try:
            import win32com.client  # type: ignore
            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            doc = word.Documents.Open(str(src))
            fields_updated = doc.Fields.Update()
            toc_updated = doc.TablesOfContents.Count
            for toc in doc.TablesOfContents:
                toc.Update()
            if src == dst:
                doc.Save()
            else:
                doc.SaveAs2(str(dst), FileFormat=16)
            return {
                "output_path": dst,
                "toc_updated": int(toc_updated),
                "fields_updated": int(fields_updated or 0),
            }
        except Exception as exc:
            raise DocxCliError(ERR_WORD_BRIDGE_FAILED, f"Windows Word field refresh failed: {exc}") from exc
        finally:
            if doc is not None:
                try:
                    doc.Close(False)
                except Exception:
                    pass
            if word is not None:
                try:
                    word.Quit()
                except Exception:
                    pass

    raise DocxCliError(ERR_WORD_BRIDGE_FAILED, f"Unsupported OS: {sys.platform}")


def refresh_document_fields(input_path: str | Path, output_path: str | Path | None = None) -> Path:
    """Refresh all TOC and cross-reference REF fields via local Microsoft Word and save."""
    return refresh_document_fields_detailed(input_path, output_path)["output_path"]


def export_to_pdf(
    input_path: str | Path,
    output_pdf: str | Path | None = None,
    *,
    refresh_fields: bool = True,
) -> Path:
    """Export .docx to .pdf via local Microsoft Word (optionally refreshing fields first)."""
    src = _ensure_input(input_path)
    dst = Path(output_pdf).expanduser().resolve() if output_pdf else src.with_suffix(".pdf")
    dst.parent.mkdir(parents=True, exist_ok=True)

    system = platform.system().lower()
    if system == "darwin":
        refresh_flag = "1" if refresh_fields else "0"
        work_src = src
        is_temp_work = False
        if src.suffix.lower() == ".docx":
            work_src, _, _, _ = _prepare_macos_docx_without_update_prompt(src)
            is_temp_work = True
        try:
            script = (
                "on run argv\n"
                "    set inPath to item 1 of argv\n"
                "    set outPath to item 2 of argv\n"
                "    set doRefresh to item 3 of argv\n"
                "    set inFile to POSIX file inPath\n"
                '    tell application "Microsoft Word"\n'
                + _MACOS_LOCATE_DOC_SNIPPET
                + '        if doRefresh is equal to "1" then\n'
                + _MACOS_REFRESH_SNIPPET
                + "        end if\n"
                "        save as docObj file name outPath file format format PDF\n"
                + _MACOS_CLOSE_DOC_SNIPPET
                + "    end tell\n"
                "    return outPath\n"
                "end run\n"
            )
            _run_osascript(script, [str(work_src), str(dst), refresh_flag])
        finally:
            if is_temp_work:
                _cleanup_temp_docx(work_src)
        if not dst.is_file():
            raise DocxCliError(ERR_WORD_BRIDGE_FAILED, f"Word did not produce PDF: {dst}")
        return dst

    if system == "windows":
        word = None
        doc = None
        try:
            import win32com.client  # type: ignore
            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            doc = word.Documents.Open(str(src), ReadOnly=True)
            if refresh_fields:
                doc.Fields.Update()
                for toc in doc.TablesOfContents:
                    toc.Update()
            # 17 = wdFormatPDF
            doc.SaveAs2(str(dst), FileFormat=17)
        except Exception as exc:
            raise DocxCliError(ERR_WORD_BRIDGE_FAILED, f"Windows Word PDF export failed: {exc}") from exc
        finally:
            if doc is not None:
                try:
                    doc.Close(False)
                except Exception:
                    pass
            if word is not None:
                try:
                    word.Quit()
                except Exception:
                    pass
        if not dst.is_file():
            raise DocxCliError(ERR_WORD_BRIDGE_FAILED, f"Word COM did not produce PDF: {dst}")
        return dst

    raise DocxCliError(ERR_WORD_BRIDGE_FAILED, f"Unsupported OS: {sys.platform}")
