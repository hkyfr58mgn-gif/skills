"""
Excel Formula Recalculation Script

LibreOffice recalculates a *copy* of the workbook. Only the computed values are
written back into the original file's <v> elements: its formulas, styles, charts,
shapes, external links and every other part stay byte-for-byte as they were.

Formulas LibreOffice cannot evaluate (a function it lacks, a link to another
workbook) keep whatever cached value they already held and are listed under
`not_computed`.
"""

import json
import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile
from pathlib import Path, PurePosixPath

from lxml import etree

from office.soffice import get_soffice_env, run_soffice

MACRO_FILENAME = "Module1.xba"
SOFFICE_MISSING = "soffice not found on PATH; LibreOffice is required to recalculate"

MAX_LOCATIONS = 100

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
WORKSHEET_REL = NS_REL + "/worksheet"
M = "{%s}" % NS_MAIN

EXTERNAL_REF_RE = re.compile(r"""(?<![\w"\[])'?\[\d+\][^!"\[\]]*'?!""")
# LibreOffice writes a function it does not know back in lowercase. With the
# _xlfn. prefix that means an Excel function LibreOffice lacks (XLOOKUP, LET...);
# without it, a misspelled or unprefixed name, which is a real #NAME?.
UNKNOWN_XLFN_RE = re.compile(r"_xlfn\.(?:_xl\w+\.)?[a-z][a-z0-9_.]*\s*\(")

RECALCULATE_MACRO = """<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE script:module PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "module.dtd">
<script:module xmlns:script="http://openoffice.org/2000/script" script:name="Module1" script:language="StarBasic">
    Sub RecalculateAndSave()
      ThisComponent.calculateAll()
      ThisComponent.store()
      ThisComponent.close(True)
    End Sub
</script:module>"""


# ---------------------------------------------------------------- LibreOffice


def has_gtimeout():
    try:
        subprocess.run(["gtimeout", "--version"], capture_output=True, timeout=1, check=False)
        return True
    except (FileNotFoundError, subprocess.TimeoutExpired):
        return False


def _stamp(path):
    st = os.stat(path)
    return st.st_mtime_ns, st.st_size


def setup_libreoffice_macro(profile_dir: Path, timeout=30):
    url = profile_dir.as_uri()
    try:
        run_soffice(
            ["--headless", "--terminate_after_init", f"-env:UserInstallation={url}"],
            capture_output=True,
            timeout=timeout,
        )
    except FileNotFoundError:
        return None, SOFFICE_MISSING
    except subprocess.TimeoutExpired:
        return None, "LibreOffice timed out creating its profile; formulas were NOT recalculated"

    macro_dir = profile_dir / "user" / "basic" / "Standard"
    if not macro_dir.exists():
        return None, "LibreOffice did not create a usable profile; formulas were NOT recalculated"

    try:
        (macro_dir / MACRO_FILENAME).write_text(RECALCULATE_MACRO)
    except OSError as e:
        return None, f"Could not install the recalculation macro: {e}"

    return url, None


def run_libreoffice(copy_path: str, timeout: int, profile_dir: Path):
    """Recalculate and save copy_path in place. Returns an error string or None."""
    started = time.monotonic()
    profile_url, err = setup_libreoffice_macro(profile_dir, timeout=timeout)
    if err:
        return err

    timeout = max(5, int(timeout - (time.monotonic() - started)))
    before = _stamp(copy_path)

    cmd = [
        "soffice",
        "--headless",
        "--norestore",
        f"-env:UserInstallation={profile_url}",
        "vnd.sun.star.script:Standard.Module1.RecalculateAndSave?language=Basic&location=application",
        copy_path,
    ]
    if platform.system() == "Linux" and shutil.which("timeout"):
        cmd = ["timeout", str(timeout)] + cmd
    elif platform.system() == "Darwin" and has_gtimeout():
        cmd = ["gtimeout", str(timeout)] + cmd

    timed_out = (
        f"LibreOffice timed out after {timeout}s; formulas were NOT recalculated. "
        "Re-run with a longer timeout."
    )
    try:
        result = subprocess.run(
            cmd, capture_output=True, text=True, env=get_soffice_env(), timeout=timeout + 15
        )
    except subprocess.TimeoutExpired:
        return timed_out
    except FileNotFoundError:
        return SOFFICE_MISSING

    if result.returncode == 124:
        return timed_out
    if result.returncode != 0:
        detail = (result.stderr or "").strip() or f"soffice exited {result.returncode}"
        return f"LibreOffice failed to recalculate: {detail}"
    if _stamp(copy_path) == before:
        return (
            "LibreOffice exited cleanly but never saved its copy, so nothing was "
            "recalculated. Check that no other LibreOffice instance is running, then retry."
        )
    return None


# ------------------------------------------------------------- package parsing


def _parse(data: bytes):
    parser = etree.XMLParser(remove_blank_text=False, resolve_entities=False, huge_tree=True)
    return etree.fromstring(data, parser)


def sheet_paths(archive: zipfile.ZipFile):
    """Map sheet name -> worksheet part path, in workbook order."""
    workbook = _parse(archive.read("xl/workbook.xml"))
    rels = _parse(archive.read("xl/_rels/workbook.xml.rels"))
    targets = {}
    for rel in rels.iter("{%s}Relationship" % NS_PKG_REL):
        if rel.get("Type") != WORKSHEET_REL:
            continue
        target = rel.get("Target")
        if target.startswith("/"):
            path = target.lstrip("/")
        else:
            parts = []
            for p in PurePosixPath("xl", target).parts:
                if p == "..":
                    parts.pop()
                elif p != ".":
                    parts.append(p)
            path = "/".join(parts)
        targets[rel.get("Id")] = path

    result = {}
    sheets = workbook.find(M + "sheets")
    for sheet in sheets if sheets is not None else []:
        rid = sheet.get("{%s}id" % NS_REL)
        if rid in targets:
            result[sheet.get("name")] = targets[rid]
    return result


def shared_strings(archive: zipfile.ZipFile):
    try:
        root = _parse(archive.read("xl/sharedStrings.xml"))
    except KeyError:
        return []
    out = []
    for si in root.iter(M + "si"):
        out.append(
            "".join(t.text or "" for t in si.iter(M + "t") if t.getparent().tag != M + "rPh")
        )
    return out


def cell_text(c, strings):
    """Return (type, text) for a cell as LibreOffice saved it, or None if it has no value."""
    t = c.get("t", "n")
    if t == "inlineStr":
        is_ = c.find(M + "is")
        if is_ is None:
            return None
        return "str", "".join(x.text or "" for x in is_.iter(M + "t"))
    v = c.find(M + "v")
    if v is None:
        return None
    text = v.text or ""
    if t == "s":
        try:
            return "str", strings[int(text)]
        except (ValueError, IndexError):
            return None
    if t in ("str", "b", "e"):
        return t, text
    return "n", text


# ------------------------------------------------------------- cell addresses


def split_ref(ref):
    m = re.fullmatch(r"\$?([A-Z]+)\$?(\d+)", ref)
    col = 0
    for ch in m.group(1):
        col = col * 26 + ord(ch) - 64
    return col, int(m.group(2))


def col_letters(col):
    s = ""
    while col:
        col, r = divmod(col - 1, 26)
        s = chr(65 + r) + s
    return s


def range_cells(ref):
    if ":" not in ref:
        return [ref]
    a, b = ref.split(":")
    c1, r1 = split_ref(a)
    c2, r2 = split_ref(b)
    return [
        f"{col_letters(c)}{r}"
        for r in range(min(r1, r2), max(r1, r2) + 1)
        for c in range(min(c1, c2), max(c1, c2) + 1)
    ]


def unbalanced(formula: str) -> bool:
    depth = 0
    in_str = in_sheet = False
    for ch in formula:
        if in_str:
            in_str = ch != '"'
        elif in_sheet:
            in_sheet = ch != "'"
        elif ch == '"':
            in_str = True
        elif ch == "'":
            in_sheet = True
        elif ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
            if depth < 0:
                return True
    return depth != 0 or in_str


# --------------------------------------------------------------- write-back


def set_value(c, typ, text):
    for child in list(c):
        if child.tag in (M + "v", M + "is"):
            c.remove(child)
    if typ == "n":
        c.attrib.pop("t", None)
    else:
        c.set("t", typ)
    v = etree.Element(M + "v")
    v.text = text
    f = c.find(M + "f")
    if f is not None:
        f.addnext(v)
    else:
        c.insert(0, v)
    # keep the tail whitespace layout tidy
    v.tail = None


def ensure_cell(sheet_data, ref, style):
    """Return the <c> for ref, creating its row and cell in order if missing."""
    col, row = split_ref(ref)
    row_el = None
    for r in sheet_data.iterfind(M + "row"):
        n = int(r.get("r"))
        if n == row:
            row_el = r
            break
        if n > row:
            row_el = etree.Element(M + "row", r=str(row))
            r.addprevious(row_el)
            break
    if row_el is None:
        row_el = etree.SubElement(sheet_data, M + "row", r=str(row))

    for c in row_el.iterfind(M + "c"):
        ccol, _ = split_ref(c.get("r"))
        if ccol == col:
            return c
        if ccol > col:
            new = etree.Element(M + "c", r=ref)
            if style:
                new.set("s", style)
            c.addprevious(new)
            return new
    new = etree.SubElement(row_el, M + "c", r=ref)
    if style:
        new.set("s", style)
    return new


def serialize(root, original: bytes) -> bytes:
    standalone = None
    head = original[:200]
    if b'standalone="yes"' in head:
        standalone = True
    elif b'standalone="no"' in head:
        standalone = False
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=standalone)


# ------------------------------------------------------------------- recalc


def recalc(filename, timeout=30):
    if not Path(filename).exists():
        return {"error": f"File {filename} does not exist"}
    abs_path = str(Path(filename).absolute())
    if not os.access(abs_path, os.W_OK):
        return {"error": f"{filename} is not writable; recalculation writes values into it"}
    if not zipfile.is_zipfile(abs_path):
        return {"error": f"{filename} is not an .xlsx/.xlsm package"}

    try:
        get_soffice_env()
    except Exception as e:
        return {"error": f"Could not prepare the LibreOffice environment: {e}"}

    with tempfile.TemporaryDirectory(prefix="recalc-", ignore_cleanup_errors=True) as tmp:
        tmp = Path(tmp)
        copy_path = tmp / ("copy" + Path(abs_path).suffix.lower())
        shutil.copyfile(abs_path, copy_path)
        profile = tmp / "profile"
        profile.mkdir()

        err = run_libreoffice(str(copy_path), timeout, profile)
        if err:
            return {"error": err}

        try:
            return write_back(abs_path, str(copy_path), tmp)
        except Exception as e:
            return {"error": f"Could not write computed values back: {e}; the file is unchanged"}


def write_back(abs_path, copy_path, tmp: Path):
    with zipfile.ZipFile(copy_path) as copy_zip:
        copy_sheets = sheet_paths(copy_zip)
        copy_strings = shared_strings(copy_zip)
        computed = {}  # sheet -> ref -> (type, text, lo_formula)
        for name, path in copy_sheets.items():
            cells = {}
            root = _parse(copy_zip.read(path))
            for c in root.iter(M + "c"):
                val = cell_text(c, copy_strings)
                if val is None:
                    continue
                f = c.find(M + "f")
                cells[c.get("r")] = (val[0], val[1], (f.text or "") if f is not None else None)
            computed[name] = cells

    errors = {}
    not_computed = []
    total_formulas = 0
    new_parts = {}
    needs_full_calc = False

    def add_error(kind, loc):
        errors.setdefault(kind, []).append(loc)

    with zipfile.ZipFile(abs_path) as orig_zip:
        orig_sheets = sheet_paths(orig_zip)
        for name, path in orig_sheets.items():
            raw = orig_zip.read(path)
            root = _parse(raw)
            sheet_data = root.find(M + "sheetData")
            if sheet_data is None:
                continue
            lo_cells = computed.get(name, {})
            changed = False

            formula_cells = [c for c in sheet_data.iter(M + "c") if c.find(M + "f") is not None]
            array_targets = []  # (ref, style) for non-anchor cells of array formulas

            for c in formula_cells:
                total_formulas += 1
                ref = c.get("r")
                loc = f"{name}!{ref}"
                f = c.find(M + "f")
                ftext = f.text or ""
                lo = lo_cells.get(ref)
                v = c.find(M + "v")
                cached_type = c.get("t", "n")
                had_good_value = v is not None and (v.text or "") != "" and cached_type != "e"

                if ftext and unbalanced(ftext):
                    add_error("unbalanced brackets", loc)
                    continue

                external = bool(EXTERNAL_REF_RE.search(ftext))
                lacks_fn = lo is not None and lo[2] is not None and UNKNOWN_XLFN_RE.search(lo[2])
                lo_failed = lo is None or (lo[0] == "e" and lo[1] == "#NAME?")
                if external or lacks_fn or (lo_failed and had_good_value):
                    not_computed.append(loc)
                    needs_full_calc = True
                    continue
                if lo is None:
                    continue

                set_value(c, lo[0], lo[1])
                changed = True
                if lo[0] == "e":
                    add_error(lo[1], loc)

                if f.get("t") == "array" and f.get("ref"):
                    for r in range_cells(f.get("ref")):
                        if r != ref:
                            array_targets.append((r, c.get("s")))

            for ref, style in array_targets:
                lo = lo_cells.get(ref)
                if lo is None:
                    continue
                cell = ensure_cell(sheet_data, ref, style)
                if cell.find(M + "f") is not None:
                    continue
                set_value(cell, lo[0], lo[1])
                changed = True
                if lo[0] == "e":
                    add_error(lo[1], f"{name}!{ref}")

            if changed:
                new_parts[path] = serialize(root, raw)

        if needs_full_calc:
            raw = orig_zip.read("xl/workbook.xml")
            wb = _parse(raw)
            calc = wb.find(M + "calcPr")
            if calc is None:
                calc = etree.SubElement(wb, M + "calcPr")
                # calcPr must follow these siblings and precede the rest
                order = ["oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr",
                         "smartTagTypes", "webPublishing", "fileRecoveryPr",
                         "webPublishObjects", "extLst"]
                for tag in order:
                    sib = wb.find(M + tag)
                    if sib is not None:
                        sib.addprevious(calc)
                        break
            if calc.get("fullCalcOnLoad") != "1":
                calc.set("fullCalcOnLoad", "1")
                new_parts["xl/workbook.xml"] = serialize(wb, raw)

        if new_parts:
            out = tmp / "out.zip"
            with zipfile.ZipFile(out, "w") as dst:
                for info in orig_zip.infolist():
                    data = new_parts.get(info.filename)
                    if data is None:
                        dst.writestr(info, orig_zip.read(info.filename))
                    else:
                        dst.writestr(info, data, compress_type=zipfile.ZIP_DEFLATED)

    if new_parts:
        staged = abs_path + ".recalc-tmp"
        shutil.copyfile(out, staged)
        shutil.copymode(abs_path, staged)
        os.replace(staged, abs_path)

    total_errors = sum(len(v) for v in errors.values())
    result = {
        "status": "success" if total_errors == 0 else "errors_found",
        "total_formulas": total_formulas,
        "total_errors": total_errors,
        "error_summary": {},
    }
    for kind, locs in errors.items():
        entry = {"count": len(locs), "locations": locs[:MAX_LOCATIONS]}
        if len(locs) > MAX_LOCATIONS:
            entry["locations_truncated"] = len(locs) - MAX_LOCATIONS
        result["error_summary"][kind] = entry
    if not_computed:
        result["not_computed"] = {
            "count": len(not_computed),
            "locations": not_computed[:MAX_LOCATIONS],
            "note": (
                "LibreOffice cannot evaluate these (a function it lacks, or a link to another "
                "workbook). They keep their previous cached value, if any, and the workbook is "
                "set to recalculate fully when Excel opens it."
            ),
        }
        if len(not_computed) > MAX_LOCATIONS:
            result["not_computed"]["locations_truncated"] = len(not_computed) - MAX_LOCATIONS
    return result


def main():
    # --force is accepted for compatibility; external links are never touched now.
    args = [a for a in sys.argv[1:] if a != "--force"]
    if not args:
        print("Usage: python recalc.py <excel_file> [timeout_seconds]")
        print("\nRecalculates formulas with LibreOffice on a copy and writes only the")
        print("computed values back into the file. Returns JSON:")
        print("  - status: 'success' or 'errors_found'")
        print("  - total_formulas, total_errors")
        print("  - error_summary: per error type (#DIV/0!, #NAME?, unbalanced brackets...)")
        print("  - not_computed: formulas LibreOffice cannot evaluate (kept as they were)")
        print("\nOn any failure the JSON has an 'error' key and no 'status'.")
        sys.exit(1)

    filename = args[0]
    timeout = int(args[1]) if len(args) > 1 else 30
    result = recalc(filename, timeout)
    print(json.dumps(result, indent=2))
    sys.exit(1 if "error" in result else 0)


if __name__ == "__main__":
    main()
