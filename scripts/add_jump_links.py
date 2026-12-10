# -*- coding: utf-8 -*-
"""Add/rebuild Ctrl+click jump links from in-text citation numbers to the
EndNote bibliography entries in a DOCX.

Run this AFTER all EndNote field updates are final. Word/EndNote's
"Update Citations and Bibliography" deletes these hyperlinks and _ENREF_
bookmarks, so this script must be the LAST step.

Handles both:
  - fresh documents from build_endnote_docx.py (bookmarks already present)
  - documents re-saved by EndNote (bookmarks gone, display compressed to ranges
    like [1-3], [21, 25-27]) -> --rebuild recreates bibliography bookmarks

Usage:
  python add_jump_links.py --docx input.docx --out output.docx
  python add_jump_links.py --docx input.docx --out output.docx --rebuild
  python add_jump_links.py --docx input.docx --inplace --rebuild

Dependencies: lxml (pip install lxml).
"""
import argparse
import copy
import os
import re
import shutil
import sys
import zipfile

try:
    from lxml import etree as ET
except ImportError:
    print("ERROR: lxml required. pip install lxml", file=sys.stderr)
    sys.exit(1)

from cite_format import tokens_from_display

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XMLSPACE = "{http://www.w3.org/XML/1998/namespace}space"
q = lambda t: "{%s}%s" % (W, t)
# Merged mode: [5,6] / [5-8] / [3,5-8,12]
# Separate mode: [29][30][31]  -> brackets appear inside the captured group.
CITE = re.compile(r"^\[([\d,\-\s\]\[]+)\]$")
BIB_STYLE = "EndNoteBibliography"


def log(*a):
    print(*a, file=sys.stderr, flush=True)


CITE_STYLE = "EndNoteCiteLink"


def detect_cite_style(styles_xml):
    """EndNote may rename our styleId on update (EndNoteCiteLink ->
    EndNoteSuperscriptLink). Use whichever currently exists in the DOCX."""
    for sid in ("EndNoteCiteLink", "EndNoteSuperscriptLink"):
        if ('w:styleId="%s"' % sid) in styles_xml:
            return sid
    return "EndNoteCiteLink"


def ensure_cite_style(rpr):
    """Return a deep copy of rPr carrying the saved superscript-hyperlink style."""
    out = copy.deepcopy(rpr) if rpr is not None else ET.Element(q("rPr"))
    if out.find(q("rStyle")) is None:
        rs = ET.Element(q("rStyle"))
        rs.set(q("val"), CITE_STYLE)
        out.insert(0, rs)
    return out


def make_r(text, rpr):
    r = ET.Element(q("r"))
    r.append(ensure_cite_style(rpr))
    t = ET.SubElement(r, q("t"))
    if text != text.strip() or text in ("[", "]", "-", ",", ", "):
        t.set(XMLSPACE, "preserve")
    t.text = text
    return r


def make_link(n, rpr):
    h = ET.Element(q("hyperlink"))
    h.set(q("anchor"), "_ENREF_%s" % n)
    h.set(q("history"), "1")
    h.append(make_r(str(n), rpr))
    return h


def parse_inner(inner):
    """Return token list [(kind, text, num)]; kind in num/sep.

    Numbers are sorted by first appearance. Both display modes are accepted:
      merged   -> [39], [4,5], [1-3], [21,25-27], [3,5-8,12]
      separate -> [29][30][31] (each bracket carries one number)
    """
    return tokens_from_display("[" + inner + "]")


def field_display_runs(par, sep_run):
    """Given a separate run, return (parent, idx, mid_runs, end_idx) up to its paired end."""
    ch = list(par)
    idx = ch.index(sep_run)
    depth, ei = 0, None
    for j in range(idx + 1, len(ch)):
        stop = False
        for fc in ch[j].findall(q("fldChar")):
            ty = fc.get(q("fldCharType"))
            if ty == "begin":
                depth += 1
            elif ty == "end":
                if depth == 0:
                    ei = j; stop = True; break
                depth -= 1
        if stop:
            break
    if ei is None:
        return par, idx, [], None
    return par, idx, ch[idx + 1:ei], ei


def rebuild_bookmarks(root):
    """Recreate _ENREF_n bookmarks on EndNoteBibliography paragraphs by leading number."""
    for bm in list(root.iter(q("bookmarkStart"))):
        if (bm.get(q("name")) or "").startswith("_ENREF_"):
            bid = bm.get(q("id"))
            bm.getparent().remove(bm)
            for e in list(root.iter(q("bookmarkEnd"))):
                if e.get(q("id")) == bid:
                    e.getparent().remove(e); break
    bib = []
    for p in root.iter(q("p")):
        st = [s.get(q("val")) for s in p.iter(q("pStyle"))]
        if st and st[0] == BIB_STYLE:
            txt = "".join(t.text or "" for t in p.iter(q("t")))
            # Handle [1], 1., (1) and "1" leading styles produced by different
            # EndNote output styles / our own generator.
            m = re.match(r"\s*(?:\[\s*(\d+)\s*\]|(\d+)\s*\.|\(\s*(\d+)\s*\))", txt)
            if m:
                bib.append((int(m.group(1) or m.group(2) or m.group(3)), p))
    nums = sorted(n for n, _ in bib)
    if not nums:
        log("ERROR: no numbered bibliography paragraphs found for --rebuild"); sys.exit(1)
    nid = 5000
    for n, p in bib:
        bs = ET.Element(q("bookmarkStart")); bs.set(q("id"), str(nid)); bs.set(q("name"), "_ENREF_%d" % n)
        be = ET.Element(q("bookmarkEnd")); be.set(q("id"), str(nid))
        ch = list(p); ins = 1 if ch and ch[0].tag == q("pPr") else 0
        p.insert(ins, bs); p.insert(ins + 1, be); nid += 1
    log("bookmarks rebuilt:", len(bib), "range:", min(nums), "-", max(nums))
    return set(nums)


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--docx", required=True)
    ap.add_argument("--out", help="Output docx (default: <stem>-linked.docx)")
    ap.add_argument("--inplace", action="store_true", help="Overwrite input docx")
    ap.add_argument("--rebuild", action="store_true", help="Recreate bibliography bookmarks first")
    args = ap.parse_args()

    zin = zipfile.ZipFile(args.docx)
    global CITE_STYLE
    try:
        CITE_STYLE = detect_cite_style(
            zin.read("word/styles.xml").decode("utf-8", "ignore"))
    except Exception:
        pass
    log("cite style id:", CITE_STYLE)
    raw = zin.read("word/document.xml")
    root = ET.fromstring(raw)

    if args.rebuild:
        bib_nums = rebuild_bookmarks(root)
    else:
        bib_nums = {int(b.get(q("name")).split("_")[-1])
                    for b in root.iter(q("bookmarkStart"))
                    if (b.get(q("name")) or "").startswith("_ENREF_")}
        log("existing bookmarks:", len(bib_nums))

    seps = [r for r in root.iter(q("r"))
            if any(fc.get(q("fldCharType")) == "separate" for fc in r.findall(q("fldChar")))]
    conv = links = 0
    seen = []
    for s in seps:
        par, idx, mid, ei = field_display_runs(s.getparent(), s)
        if not mid or ei is None:
            continue
        txt = "".join(t.text or "" for r in mid for t in r.iter(q("t")))
        m = CITE.match(txt.strip())
        if not m:
            continue
        rpr = None
        for r_ in mid:
            rp = r_.find(q("rPr"))
            if rp is not None:
                rpr = rp; break
        toks = parse_inner(m.group(1))
        new = [make_r("[", rpr)]
        for kind, val, num in toks:
            if kind == "num":
                new.append(make_link(num, rpr)); links += 1; seen.append(num)
            else:
                new.append(make_r(val, rpr))
        new.append(make_r("]", rpr))
        for e in mid:
            par.remove(e)
        for k, ne in enumerate(new):
            par.insert(idx + 1 + k, ne)
        conv += 1

    bm_names = {b.get(q("name")) for b in root.iter(q("bookmarkStart"))}
    bad = [n for n in seen if "_ENREF_%d" % n not in bm_names]
    if bad:
        log("ERROR: broken link targets", sorted(set(bad))); sys.exit(1)
    log("fields converted:", conv, "number links:", links)

    out = args.docx if args.inplace else (args.out or os.path.splitext(args.docx)[0] + "-linked.docx")
    if args.inplace:
        tmp = out + ".tmp"
    else:
        tmp = out
    newraw = ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            zout.writestr(item, newraw if item.filename == "word/document.xml" else zin.read(item.filename))
    zin.close()
    if args.inplace:
        shutil.move(tmp, out)
    log("written:", out)


if __name__ == "__main__":
    main()
