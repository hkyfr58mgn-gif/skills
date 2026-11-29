"""Accept all tracked changes in a DOCX file.

Works directly on the package XML, without LibreOffice: only the parts that hold
tracked changes are rewritten, and every other part (custom properties,
numbering, headers, comments, content controls...) is copied byte-for-byte.

What "accept" means, as Word does it:
  - insertions (<w:ins>, <w:moveTo>) keep their content and lose the wrapper;
  - deletions (<w:del>, <w:moveFrom>) are removed with their content;
  - formatting changes (<w:rPrChange>, <w:pPrChange>, ...) keep the new formatting;
  - a deleted paragraph mark joins the paragraph to the next one, which keeps
    the next paragraph's properties, so a paragraph whose text was all deleted
    vanishes;
  - a deleted table row is removed, and an emptied table with it.

Usage: python accept_changes.py in.docx out.docx
"""

import argparse
import os
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path

from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = "{%s}" % W_NS

# Wrappers whose content is kept.
UNWRAP = {"ins", "moveTo"}
# Elements removed together with their content.
REMOVE = {
    "del", "moveFrom",
    "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd",
    "customXmlInsRangeStart", "customXmlInsRangeEnd",
    "customXmlDelRangeStart", "customXmlDelRangeEnd",
    "customXmlMoveFromRangeStart", "customXmlMoveFromRangeEnd",
    "customXmlMoveToRangeStart", "customXmlMoveToRangeEnd",
}
# Anchors that outlive the text they sit in: a deletion keeps them.
ANCHORS = {
    "bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd",
    "permStart", "permEnd",
}
# Property-change records: the current properties are the accepted ones.
PROPERTY_CHANGES = {
    "rPrChange", "pPrChange", "sectPrChange", "tblPrChange", "tblPrExChange",
    "trPrChange", "tcPrChange", "tblGridChange", "numberingChange",
}
# Revision markers inside property elements (a paragraph mark, a row, a cell).
MARKERS = {"ins", "del", "moveFrom", "moveTo", "cellIns", "cellMerge"}
PROPERTY_PARENTS = {"rPr", "trPr", "tcPr", "pPr"}


def local(el):
    tag = el.tag
    if not isinstance(tag, str) or not tag.startswith(W):
        return None
    return tag[len(W):]


def remove_keep_tail(el):
    """Remove el; lxml would otherwise drop the text that follows it."""
    parent = el.getparent()
    if el.tail:
        prev = el.getprevious()
        if prev is not None:
            prev.tail = (prev.tail or "") + el.tail
        else:
            parent.text = (parent.text or "") + el.tail
    parent.remove(el)


def unwrap(el):
    parent = el.getparent()
    idx = parent.index(el)
    for child in list(el):
        parent.insert(idx, child)
        idx += 1
    remove_keep_tail(el)


def has_content(p):
    """True if the paragraph holds anything besides its properties."""
    return any(local(c) != "pPr" for c in p)


def mark_deleted(p):
    ppr = p.find(W + "pPr")
    if ppr is None:
        return False
    rpr = ppr.find(W + "rPr")
    return rpr is not None and (rpr.find(W + "del") is not None or rpr.find(W + "moveFrom") is not None)


def accept_tree(root):
    """Accept every tracked change under root. Returns the number accepted."""
    count = 0

    # Paragraph marks first: read them before the markers are stripped.
    deleted_marks = [p for p in root.iter(W + "p") if mark_deleted(p)]
    deleted_rows = [
        tr for tr in root.iter(W + "tr")
        if tr.find(W + "trPr") is not None
        and (tr.find(W + "trPr").find(W + "del") is not None
             or tr.find(W + "trPr").find(W + "moveFrom") is not None)
    ]
    deleted_cells = [
        tc for tc in root.iter(W + "tc")
        if tc.find(W + "tcPr") is not None and tc.find(W + "tcPr").find(W + "cellDel") is not None
    ]

    # 1. Revision markers inside property elements, and property-change records.
    for el in list(root.iter()):
        name = local(el)
        if name is None:
            continue
        parent = el.getparent()
        pname = local(parent) if parent is not None else None
        if name in PROPERTY_CHANGES:
            remove_keep_tail(el)
            count += 1
        elif name in MARKERS and pname in PROPERTY_PARENTS:
            remove_keep_tail(el)
            count += 1
        elif name == "cellDel" and pname == "tcPr":
            remove_keep_tail(el)

    # 2. Deleted rows and cells.
    for tr in deleted_rows:
        tbl = tr.getparent()
        tbl.remove(tr)
        count += 1
        if tbl.find(W + "tr") is None:
            remove_keep_tail(tbl)
    for tc in deleted_cells:
        if tc.getparent() is not None:
            tc.getparent().remove(tc)
            count += 1

    # 3. Run-level insertions and deletions (innermost first, so nesting works).
    for el in reversed(list(root.iter())):
        name = local(el)
        if not attached(el, root):
            continue
        if name in REMOVE:
            for child in list(el):
                if local(child) in ANCHORS:
                    el.addprevious(child)
                elif local(child) == "r" and child.find(W + "commentReference") is not None:
                    # A comment's reference run survives; its deleted text does not.
                    for c in list(child):
                        if local(c) not in ("rPr", "commentReference"):
                            child.remove(c)
                    el.addprevious(child)
            remove_keep_tail(el)
            count += 1
        elif name in UNWRAP:
            unwrap(el)
            count += 1

    # 4. Deleted paragraph marks: join each paragraph to the next one.
    for p in deleted_marks:
        parent = p.getparent()
        if parent is None:
            continue
        count += 1
        nxt = p.getnext()
        while nxt is not None and local(nxt) in ("bookmarkStart", "bookmarkEnd", "proofErr"):
            nxt = nxt.getnext()
        content = [c for c in p if local(c) != "pPr"]
        if nxt is not None and local(nxt) == "p":
            nppr = nxt.find(W + "pPr")
            at = 1 if nppr is not None and nxt.index(nppr) == 0 else 0
            for c in content:
                nxt.insert(at, c)
                at += 1
            remove_keep_tail(p)
        elif not content and not is_required(p):
            remove_keep_tail(p)
        # Otherwise the paragraph is the last one before a table or the end of
        # its container: Word keeps it, and so do we.

    return count


def attached(el, root):
    while el is not None:
        if el is root:
            return True
        el = el.getparent()
    return False


def is_required(p):
    """A cell, comment, footnote... must keep at least one paragraph, and the
    body and a table cell must end with one."""
    parent = p.getparent()
    blocks = [c for c in parent if local(c) in ("p", "tbl", "sdt")]
    if local(parent) in ("body", "tc") and blocks and blocks[-1] is p:
        return True
    return local(parent) != "body" and sum(local(c) == "p" for c in parent) <= 1


def xml_parts(names):
    for name in names:
        if name.startswith("word/") and name.endswith(".xml") and "/_rels/" not in name:
            yield name


def serialize(root, original: bytes) -> bytes:
    standalone = None
    head = original[:200]
    if b'standalone="yes"' in head:
        standalone = True
    elif b'standalone="no"' in head:
        standalone = False
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=standalone)


def write_package(src, path, changed):
    with zipfile.ZipFile(path, "w") as dst:
        for info in src.infolist():
            data = changed.get(info.filename)
            if data is None:
                dst.writestr(info, src.read(info.filename))
            else:
                dst.writestr(info, data, compress_type=zipfile.ZIP_DEFLATED)


def accept_changes(input_file: str, output_file: str) -> tuple[int | None, str]:
    input_path = Path(input_file)
    output_path = Path(output_file)

    if not input_path.exists():
        return None, f"Error: Input file not found: {input_file}"
    if input_path.suffix.lower() not in (".docx", ".docm", ".dotx", ".dotm"):
        return None, f"Error: Input file is not a DOCX file: {input_file}"
    if not zipfile.is_zipfile(input_path):
        return None, f"Error: Input file is not a valid DOCX package: {input_file}"

    parser = etree.XMLParser(resolve_entities=False, huge_tree=True)
    changed = {}
    total = 0
    try:
        with zipfile.ZipFile(input_path) as src:
            for name in xml_parts(src.namelist()):
                raw = src.read(name)
                if b"Change" not in raw and not any(
                    f"<w:{t}".encode() in raw for t in ("ins", "del", "move", "cell", "customXml")
                ):
                    continue
                root = etree.fromstring(raw, parser)
                n = accept_tree(root)
                if n:
                    changed[name] = serialize(root, raw)
                    total += n

            output_path.parent.mkdir(parents=True, exist_ok=True)
            with tempfile.NamedTemporaryFile(
                dir=output_path.parent, suffix=".docx", delete=False
            ) as tmp:
                tmp_path = Path(tmp.name)
            try:
                if not changed:
                    shutil.copyfile(input_path, tmp_path)
                else:
                    write_package(src, tmp_path, changed)
                if output_path.exists():
                    shutil.copymode(output_path, tmp_path)
                else:
                    umask = os.umask(0)
                    os.umask(umask)
                    os.chmod(tmp_path, 0o666 & ~umask)
                tmp_path.replace(output_path)
            except BaseException:
                tmp_path.unlink(missing_ok=True)
                raise
    except (etree.XMLSyntaxError, zipfile.BadZipFile, KeyError, OSError) as e:
        return None, f"Error: Could not accept changes: {e}"

    parts = ", ".join(sorted(changed)) or "none"
    return total, (
        f"Accepted {total} tracked change(s): {input_file} -> {output_file} "
        f"(rewrote: {parts})"
    )


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Accept all tracked changes in a DOCX file")
    parser.add_argument("input_file", help="Input DOCX file with tracked changes")
    parser.add_argument("output_file", help="Output DOCX file (clean, no tracked changes)")
    args = parser.parse_args()

    total, message = accept_changes(args.input_file, args.output_file)
    print(message)
    if total is None:
        sys.exit(1)
