# -*- coding: utf-8 -*-
"""Verify an EndNote DOCX: field counts, bookmarks, jump links, code leakage.

Uses raw XML checks (no Word required) and optionally Word COM for field types.

Usage:
  python verify_docx.py --docx input.docx [--word]

Dependencies: standard library; --word needs pywin32.
"""
import argparse
import re
import sys
import zipfile
from collections import Counter


def log(*a):
    print(*a, flush=True)


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--docx", required=True)
    ap.add_argument("--word", action="store_true", help="Also verify via Word COM")
    args = ap.parse_args()

    z = zipfile.ZipFile(args.docx)
    xml = z.read("word/document.xml").decode("utf-8")
    cite = xml.count("ADDIN EN.CITE")
    reflist = xml.count("ADDIN EN.REFLIST")
    b64 = xml.count("fldData")
    bm = set(re.findall(r'w:name="(_ENREF_\d+)"', xml))
    links = re.findall(r'<w:hyperlink w:anchor="(_ENREF_\d+)"', xml)
    broken = sorted(set(links) - bm)
    styles = z.read("word/styles.xml").decode("utf-8") if "word/styles.xml" in z.namelist() else ""
    sup = xml.count('w:val="superscript"')
    log("=== XML checks ===")
    log("ADDIN EN.CITE fields:", cite)
    log("ADDIN EN.REFLIST field:", reflist, "(0 = static bibliography)")
    log("fldData payloads:", b64)
    log("_ENREF_ bookmarks:", len(bm))
    log("jump links:", len(links), "distinct anchors:", len(set(links)))
    log("superscript runs:", sup)
    for sid in ("EndNoteCiteLink", "EndNoteSuperscriptLink", "Hyperlink", "EndNoteBibliography"):
        log("saved style %s:" % sid, "yes" if ('w:styleId="%s"' % sid) in styles else "no")
    log("saved style by name:", "yes" if 'EndNote Superscript Link' in styles else "no")
    log("broken jump targets:", broken if broken else "none")

    # After an EndNote update the fldData count can legitimately drop (EndNote
    # rewrites fields), so do not gate on b64 >= cite here.
    ok = cite > 0 and len(bm) > 0 and len(links) > 0 and not broken
    log("RESULT:", "PASS" if ok else "CHECK NEEDED")

    if args.word:
        try:
            import win32com.client as w
            w.gencache.EnsureDispatch("Word.Application")
            wd = w.Dispatch("Word.Application"); wd.Visible = False; wd.DisplayAlerts = 0
            try:
                d = wd.Documents.Open(args.docx, ReadOnly=True)
                types = Counter()
                en = 0
                for i in range(1, d.Fields.Count + 1):
                    f = d.Fields.Item(i); types[f.Type] += 1
                    if "EN.CITE" in f.Code.Text:
                        en += 1
                        if en == 1:
                            log("first field result:", repr(f.Result.Text))
                log("=== Word COM checks ===")
                log("fields total:", d.Fields.Count, "types:", dict(types), "EN.CITE:", en)
                log("hyperlinks:", d.Hyperlinks.Count, "bookmarks(visible):", d.Bookmarks.Count)
                # Word COM addresses styles by display name, not by styleId.
                m = re.search(r'<w:style[^>]*w:styleId="EndNoteCiteLink"[^>]*>.*?'
                              r'<w:name w:val="([^"]+)"', styles, re.S)
                label = m.group(1) if m else "EndNote Superscript Link"
                try:
                    log("saved style in Word:", d.Styles(label).NameLocal, "(selectable)")
                except Exception:
                    log("saved style in Word: missing (tried name %r)" % label)
                sample = [n for n in (1, 24, 25, 26) if d.Bookmarks.Exists("_ENREF_%d" % n)]
                log("_ENREF_ Exists() sample:", sample)
                d.Close(0)
            finally:
                wd.Quit()
        except Exception as e:
            log("Word COM check skipped:", repr(e)[:200])


if __name__ == "__main__":
    main()
