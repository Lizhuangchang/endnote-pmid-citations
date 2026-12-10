# -*- coding: utf-8 -*-
"""Custom build: body [n] + Vancouver reference list carrying [PMID: xxxx].

Numbering authority = the existing reference list order (nth entry -> ref n).
Body [n] citations are turned into genuine ADDIN EN.CITE fields bound to the
PubMed record of reference n. The reference list becomes an updatable
ADDIN EN.REFLIST field with _ENREF_n bookmarks. Original Vancouver text of
each entry is preserved verbatim (no metadata rewriting of the visible list).
"""
import argparse, base64, html, json, os, re, sys, time, zipfile, collections
from lxml import etree as ET

from cite_format import (format_display, normalize_mode,
                         MODE_MERGED, MODE_SEPARATE)

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
Q = lambda t: "{%s}%s" % (W, t)
XMLSPACE = "{http://www.w3.org/XML/1998/namespace}space"


def xesc(s):
    return (str(s).replace("&", "&amp;").replace("<", "&lt;")
            .replace(">", "&gt;").replace('"', "&quot;"))


def patch_styles(styles_xml, cite_style, style_label):
    adds = []
    if 'w:styleId="Hyperlink"' not in styles_xml:
        adds.append('<w:style w:type="character" w:styleId="Hyperlink">'
                    '<w:name w:val="Hyperlink"/><w:uiPriority w:val="99"/>'
                    '<w:unhideWhenUsed/><w:rPr><w:color w:val="0563C1"/>'
                    '<w:u w:val="single"/></w:rPr></w:style>')
    if 'w:styleId="EndNoteBibliography"' not in styles_xml:
        adds.append('<w:style w:type="paragraph" w:styleId="EndNoteBibliography">'
                    '<w:name w:val="EndNote Bibliography"/><w:uiPriority w:val="1"/>'
                    '<w:qFormat/><w:pPr><w:ind w:left="720" w:hanging="720"/></w:pPr>'
                    '<w:rPr><w:sz w:val="18"/></w:rPr></w:style>')
    if cite_style and ('w:styleId="%s"' % cite_style) not in styles_xml:
        adds.append('<w:style w:type="character" w:customStyle="1" w:styleId="%s">'
                    '<w:name w:val="%s"/><w:basedOn w:val="Hyperlink"/>'
                    '<w:uiPriority w:val="1"/><w:qFormat/>'
                    '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>'
                    '</w:style>' % (xesc(cite_style), xesc(style_label)))
    if not adds:
        return styles_xml
    return styles_xml.replace("</w:styles>", "".join(adds) + "</w:styles>")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--docx", required=True)
    ap.add_argument("--meta", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--db-id")
    ap.add_argument("--cite-style", default="EndNoteCiteLink")
    ap.add_argument("--style-label", default="EndNote Superscript Link")
    ap.add_argument("--cite-format", type=normalize_mode, default=MODE_MERGED,
                    help="merged (default) = [5,6]/[5-8]/[3,5-8,12]; "
                         "separate = [29][30][31][32][33]; "
                         "numbers sorted by assigned (first-appearance) number")
    args = ap.parse_args()

    D = json.load(open(args.meta, encoding="utf-8"))
    META = D["meta"]
    db_id = args.db_id or ("endnote%dref0000000000000000" % int(time.time()))
    ts = str(int(time.time()))

    zin = zipfile.ZipFile(args.docx)
    xml = zin.read("word/document.xml").decode("utf-8")
    root = ET.fromstring(xml.encode("utf-8"))
    body_el = root.find(".//" + Q("body"))
    paras = root.findall(".//" + Q("p"))
    texts = ["".join(t.text or "" for t in p.iter(Q("t"))) for p in paras]

    # ---- locate reference block: paragraphs carrying [PMID: xxxx] ----
    ref_idx = [i for i, t in enumerate(texts) if re.search(r"PMID\s*[:：]\s*\d", t)]
    # keep the contiguous block with the most entries (the reference list)
    blocks = []
    for i in ref_idx:
        if not blocks or i > blocks[-1][-1] + 1:
            blocks.append([i])
        else:
            blocks[-1].append(i)
    block = max(blocks, key=len)
    ref_set = set(block)
    ref_pos = {idx: n for n, idx in enumerate(block, 1)}
    n_refs = len(block)
    print("reference paragraphs:", n_refs, "range", block[0], "-", block[-1])

    # n -> pmid from the reference list order
    pmid_by_n = {}
    for n, idx in enumerate(block, 1):
        m = re.search(r"PMID\s*[:：]\s*(\d+)", texts[idx])
        pmid_by_n[n] = m.group(1) if m else None
    missing = [n for n, p in pmid_by_n.items() if not p or p not in META]
    print("refs with resolvable metadata:", n_refs - len(missing), "/", n_refs)
    if missing:
        print("unresolved refs:", missing)

    def en_record(n, p):
        m = META[p]
        authors = "".join("<author>%s</author>" % xesc(a + ", " + b if b else a)
                          for a, b in m["authors"])
        parts = [
            "<rec-number>%d</rec-number>" % n,
            '<foreign-keys><key app="EN" db-id="%s" timestamp="%s">%d</key></foreign-keys>'
            % (db_id, ts, n),
            '<ref-type name="Journal Article">17</ref-type>',
            "<contributors><authors>%s</authors></contributors>" % authors,
            "<titles><title>%s</title><secondary-title>%s</secondary-title></titles>"
            % (xesc(m["title"]), xesc(m.get("iso") or m["journal"])),
            "<periodical><full-title>%s</full-title></periodical>" % xesc(m["journal"]),
        ]
        for tag in ("pages", "volume", "number"):
            if m.get(tag):
                parts.append("<%s>%s</%s>" % (tag, xesc(m[tag]), tag))
        parts.append("<dates><year>%s</year></dates>" % xesc(m.get("year", "")))
        parts.append("<accession-num>%s</accession-num>" % p)
        parts.append("<urls><related-urls><url>https://pubmed.ncbi.nlm.nih.gov/%s/</url>"
                     "</related-urls></urls>" % p)
        if m.get("doi"):
            parts.append("<electronic-resource-num>%s</electronic-resource-num>" % xesc(m["doi"]))
        return "<record>%s</record>" % "".join(parts)

    def make_field(nums_in):
        nums = sorted(set(n for n in nums_in if n in pmid_by_n and pmid_by_n[n] in META))
        if not nums:
            return None
        if args.cite_format == MODE_SEPARATE and len(nums) > 1:
            return "".join(f for f in (make_field([n]) for n in nums) if f)
        display = format_display(nums, args.cite_format)
        cites = []
        for i, n in enumerate(nums):
            p = pmid_by_n[n]
            m = META[p]
            last = m["authors"][0][0] if m["authors"] else ""
            bits = ["<Author>%s</Author>" % xesc(last),
                    "<Year>%s</Year>" % xesc(m.get("year", "")),
                    "<RecNum>%d</RecNum>" % n]
            if i == 0:
                bits.append("<DisplayText>%s</DisplayText>" % display)
            bits.append(en_record(n, p))
            cites.append("<Cite>%s</Cite>" % "".join(bits))
        enxml = "<EndNote>%s</EndNote>" % "".join(cites)
        b64 = base64.b64encode(enxml.encode("utf-8")).decode("ascii")
        rpr = '<w:rPr><w:rStyle w:val="%s"/></w:rPr>' % xesc(args.cite_style)
        return ("<w:r><w:fldChar w:fldCharType=\"begin\">"
                "<w:fldData xml:space=\"preserve\">%s</w:fldData></w:fldChar></w:r>"
                "<w:r><w:instrText xml:space=\"preserve\"> ADDIN EN.CITE %s </w:instrText></w:r>"
                "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>"
                "<w:r>%s<w:t>%s</w:t></w:r>"
                "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>" % (b64, xesc(enxml), rpr, display))

    # ---- rebuild body paragraphs: [n][m][k]... -> ONE merged CITE field ----
    # Range deliberately spans adjacent brackets so a citation cluster such as
    # [29][30][31][32][33] is merged into a single field and formatted by
    # format_nums() -> [29-33]. Optional whitespace BETWEEN brackets is allowed,
    # but no trailing whitespace is consumed (so the following text keeps its space).
    BR_ONE = r"\[\s*\d+(?:\s*,\s*\d+)*\s*\]"
    BR = (re.compile(BR_ONE) if args.cite_format == MODE_SEPARATE
          else re.compile(BR_ONE + r"(?:\s*" + BR_ONE + r")*"))
    fields = 0
    for pi, p in enumerate(paras):
        if pi in ref_set:
            continue
        txt = texts[pi]
        mfirst = BR.search(txt)
        if not mfirst:
            continue
        # map char position -> rPr from original runs
        runs, pos = [], 0
        for r in p.findall(Q("r")):
            tval = "".join(t.text or "" for t in r.iter(Q("t")))
            rp = r.find(Q("rPr"))
            rpr_xml = ET.tostring(rp, encoding="unicode") if rp is not None else ""
            # strip xmlns declarations that lxml may inject on serialization
            rpr_xml = re.sub(r'\sxmlns:[^=]+="[^"]*"', "", rpr_xml)
            runs.append((pos, pos + len(tval), rpr_xml))
            pos += len(tval)

        def rpr_at(idx):
            for a, b, rp in runs:
                if a <= idx < b:
                    return rp
            return runs[0][2] if runs else ""

        def text_run(rpr, text):
            return '<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % (rpr, xesc(text)) if text else ""

        pieces, last = [], 0
        for m in BR.finditer(txt):
            if m.start() > last:
                pieces.append(text_run(rpr_at(last), txt[last:m.start()]))
            nums = [int(v) for v in re.findall(r"\d+", m.group(0))]
            fld = make_field(nums)
            if fld:
                pieces.append(fld); fields += 1
            else:
                pieces.append(text_run(rpr_at(m.start()), m.group(0)))
            last = m.end()
        if last < len(txt):
            pieces.append(text_run(rpr_at(last), txt[last:]))
        # replace paragraph content: remove all child elements except pPr, then append pieces
        for ch in list(p):
            if ch.tag != Q("pPr"):
                p.remove(ch)
        ppr = p.find(Q("pPr"))
        ins_pos = list(p).index(ppr) + 1 if ppr is not None else 0
        # append raw XML pieces by parsing each fragment under a wrapper
        wrapper = ET.fromstring('<w:p xmlns:w="%s">%s</w:p>' % (W, "".join(pieces)))
        for ch in list(wrapper):
            p.insert(ins_pos, ch); ins_pos += 1
    print("CITE fields built:", fields)

    # ---- reference list: add _ENREF_n bookmarks; wrap in EN.REFLIST field ----
    begin = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
             '<w:r><w:instrText xml:space="preserve"> ADDIN EN.REFLIST </w:instrText></w:r>'
             '<w:r><w:fldChar w:fldCharType="separate"/></w:r>')
    end = '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    def inject_xml(p, xml_frag, at_start):
        wrapper = ET.fromstring('<w:p xmlns:w="%s">%s</w:p>' % (W, xml_frag))
        ppr = p.find(Q("pPr"))
        base = list(p).index(ppr) + 1 if ppr is not None else 0
        off = 0
        for ch in list(wrapper):
            p.insert(base + off, ch); off += 1
    for n, idx in enumerate(block, 1):
        p = paras[idx]
        bs = '<w:bookmarkStart w:id="%d" w:name="_ENREF_%d"/><w:bookmarkEnd w:id="%d"/>' % (9000+n, n, 9000+n)
        inject_xml(p, bs, True)
        if n == 1:
            inject_xml(p, begin, True)
        if n == n_refs:
            # append end field before paragraph close (after all content)
            wrapper = ET.fromstring('<w:p xmlns:w="%s">%s</w:p>' % (W, end))
            for ch in list(wrapper):
                p.append(ch)
        # set bibliography paragraph style
        ppr = p.find(Q("pPr"))
        if ppr is None:
            ppr = ET.Element(Q("pPr")); p.insert(0, ppr)
        ps = ppr.find(Q("pStyle"))
        if ps is None:
            ps = ET.Element(Q("pStyle")); ppr.insert(0, ps)
        ps.set(Q("val"), "EndNoteBibliography")

    new_xml = ET.tostring(root, encoding="unicode")
    # restore XML declaration if present in source
    decl = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' if xml.lstrip().startswith("<?xml") else ""
    with zipfile.ZipFile(args.out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename == "word/document.xml":
                data = (decl + new_xml).encode("utf-8")
            elif item.filename == "word/styles.xml":
                data = patch_styles(zin.read(item.filename).decode("utf-8"),
                                    args.cite_style, args.style_label).encode("utf-8")
            else:
                data = zin.read(item.filename)
            zout.writestr(item, data)
    zin.close()
    print("DOCX:", args.out)
    print("EN.CITE:", new_xml.count("ADDIN EN.CITE"),
          "EN.REFLIST:", new_xml.count("ADDIN EN.REFLIST"),
          "bookmarks:", len(re.findall(r'w:name="_ENREF_', new_xml)))

    # ---- libraries ----
    stem = os.path.splitext(os.path.basename(args.docx))[0]
    outdir = os.path.dirname(args.out)
    xml_lines = ['<?xml version="1.0" encoding="UTF-8"?>', "<xml>", "<records>"]
    ris, enw = [], []
    for n in range(1, n_refs + 1):
        p = pmid_by_n[n]
        m = META[p]
        authors = "".join("<author><last-name>%s</last-name><first-name>%s</first-name></author>"
                          % (xesc(a), xesc(b)) for a, b in m["authors"])
        xml_lines.append(
            "<record><rec-number>%d</rec-number>"
            '<ref-type name="Journal Article">17</ref-type>'
            "<contributors><authors>%s</authors></contributors>"
            "<titles><title>%s</title><secondary-title>%s</secondary-title></titles>"
            "<periodical><full-title>%s</full-title></periodical>"
            "<pages>%s</pages><volume>%s</volume><number>%s</number>"
            "<dates><year>%s</year></dates><accession-num>%s</accession-num>"
            "<electronic-resource-num>%s</electronic-resource-num>"
            "<urls><related-urls><url>https://pubmed.ncbi.nlm.nih.gov/%s/</url></related-urls></urls>"
            "</record>"
            % (n, authors, xesc(m["title"]), xesc(m.get("iso") or m["journal"]),
               xesc(m["journal"]), xesc(m.get("pages", "")), xesc(m.get("volume", "")),
               xesc(m.get("number", "")), xesc(m.get("year", "")), p, xesc(m.get("doi") or ""), p))
        r = ["TY  - JOUR"] + ["AU  - %s, %s" % (a, b) for a, b in m["authors"]]
        r += ["TI  - " + m["title"], "PY  - " + m.get("year", ""), "JF  - " + m["journal"],
              "JO  - " + (m.get("iso") or m["journal"]), "VL  - " + m.get("volume", ""),
              "IS  - " + m.get("number", ""), "SP  - " + m.get("pages", ""),
              "DO  - " + (m.get("doi") or ""), "AN  - PMID: " + p,
              "UR  - https://pubmed.ncbi.nlm.nih.gov/%s/" % p, "ER  - "]
        ris.append("\n".join(r))
        e = ["%0 Journal Article"] + ["%%A %s, %s" % (a, b) for a, b in m["authors"]]
        e += ["%T " + m["title"], "%J " + m["journal"], "%D " + m.get("year", ""),
              "%V " + m.get("volume", ""), "%N " + m.get("number", ""),
              "%P " + m.get("pages", ""), "%R " + (m.get("doi") or ""),
              "%M " + p, "%1 " + str(n)]
        enw.append("\n".join(e))
    xml_lines += ["</records>", "</xml>"]
    open(os.path.join(outdir, stem + "-EndNote库.xml"), "w", encoding="utf-8", newline="\n").write("\n".join(xml_lines))
    open(os.path.join(outdir, stem + "-EndNote库.ris"), "w", encoding="utf-8", newline="\n").write("\n".join(ris))
    open(os.path.join(outdir, stem + "-EndNote库.enw"), "w", encoding="utf-8", newline="\n").write("\n\n".join(enw) + "\n")
    print("libraries written to", outdir, "records", n_refs)


if __name__ == "__main__":
    main()
