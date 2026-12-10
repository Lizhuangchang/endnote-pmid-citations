# -*- coding: utf-8 -*-
"""Convert inline PMID markers in a DOCX into genuine EndNote CITE fields.

Produces:
  <stem>-EndNote域.docx      body markers -> real EndNote fields; bibliography + _ENREF_ bookmarks
  <stem>-EndNote库.xml/.ris/.enw   importable EndNote libraries (same records as fields)

Algorithm (hard-won, see references/endnote_field_spec.md):
  - numbering by FIRST APPEARANCE in body, same PMID reuses same number
  - field = begin(fldData base64) + instrText(ADDIN EN.CITE <EndNote>...) + separate
            + w:t([n,...]) + end   -> Word field type 81 (wdFieldAddin), NOT plain text
  - bibliography paragraphs styled EndNoteBibliography with _ENREF_n bookmarks
  - multi-PMID groups: one field, multiple <Cite>, DisplayText only on first

Usage:
  python build_endnote_docx.py --docx input.docx --meta meta.json --outdir ./out
  python build_endnote_docx.py --docx input.docx --meta meta.json --outdir ./out \
      --title "参考文献" --db-id endnote261209ref0000000000000000
Dependencies: Python standard library only.
"""
import argparse
import base64
import collections
import html
import json
import os
import re
import sys
import time
import zipfile

from cite_format import (format_display, normalize_mode,
                         MODE_MERGED, MODE_SEPARATE)

FIX_DEFAULT = {}


def log(*a):
    print(*a, file=sys.stderr, flush=True)


def xesc(s):
    return (str(s).replace("&", "&amp;").replace("<", "&lt;")
            .replace(">", "&gt;").replace('"', "&quot;"))


def patch_styles_xml(styles_xml, cite_style, style_label):
    """Save reusable styles inside the DOCX so they show up in Word's style gallery.
    - Hyperlink: blue underlined character style used by Word hyperlinks.
    - EndNoteBibliography: paragraph style for the reference list.
    - <cite_style>: character style = superscript + hyperlink look, qFormat so it
      can be picked directly from the Styles pane for manually added citations.
    """
    adds = []
    if 'w:styleId="Hyperlink"' not in styles_xml:
        adds.append('<w:style w:type="character" w:styleId="Hyperlink">'
                    '<w:name w:val="Hyperlink"/>'
                    '<w:uiPriority w:val="99"/><w:unhideWhenUsed/>'
                    '<w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr>'
                    '</w:style>')
    if 'w:styleId="EndNoteBibliography"' not in styles_xml:
        adds.append('<w:style w:type="paragraph" w:styleId="EndNoteBibliography">'
                    '<w:name w:val="EndNote Bibliography"/>'
                    '<w:uiPriority w:val="1"/><w:qFormat/>'
                    '<w:pPr><w:ind w:left="720" w:hanging="720"/></w:pPr>'
                    '<w:rPr><w:sz w:val="18"/></w:rPr>'
                    '</w:style>')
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
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--docx", required=True, help="Source DOCX containing PMID markers")
    ap.add_argument("--meta", required=True, help="meta.json from fetch_pubmed_metadata.py")
    ap.add_argument("--outdir", required=True, help="Output directory")
    ap.add_argument("--stem", help="Output filename stem (default: source stem)")
    ap.add_argument("--title", default="参考文献（EndNote 域对应条目）", help="Bibliography heading text")
    ap.add_argument("--db-id", help="EndNote db-id for foreign keys (auto-generated if omitted)")
    ap.add_argument("--superscript", action="store_true",
                    help="Render the [n] display text as superscript (SCI style)")
    ap.add_argument("--reflist-field", action="store_true", default=True,
                    help="Build the bibliography as a real, EndNote-updatable ADDIN EN.REFLIST field (default)")
    ap.add_argument("--static-bibliography", action="store_true",
                    help="Fallback: plain bibliography paragraphs instead of an EN.REFLIST field")
    ap.add_argument("--cite-style", default="EndNoteCiteLink",
                    help="styleId of the character style saved in the doc for superscript hyperlink citations")
    ap.add_argument("--style-label", default="EndNote Superscript Link",
                    help="Display name of that character style in Word's style gallery")
    ap.add_argument("--cite-format", type=normalize_mode, default=MODE_MERGED,
                    help="Citation display: merged (default) = [5,6]/[5-8]/[3,5-8,12]; "
                         "separate = [29][30][31][32][33]. Numbers are always sorted by "
                         "first appearance (assigned number) in both modes.")
    args = ap.parse_args()

    D = json.load(open(args.meta, encoding="utf-8"))
    META, FIX = D["meta"], D.get("fix", FIX_DEFAULT)
    stem = args.stem or os.path.splitext(os.path.basename(args.docx))[0]
    db_id = args.db_id or ("endnote%dref0000000000000000" % int(time.time()))
    timestamp = str(int(time.time()))
    os.makedirs(args.outdir, exist_ok=True)
    OUT_DOCX = os.path.join(args.outdir, stem + "-EndNote域.docx")
    OUT_XML = os.path.join(args.outdir, stem + "-EndNote库.xml")
    OUT_RIS = os.path.join(args.outdir, stem + "-EndNote库.ris")
    OUT_ENW = os.path.join(args.outdir, stem + "-EndNote库.enw")

    def norm_pmids(nums):
        # Do NOT restrict digit count: raw markers may be short typos (e.g. 40613)
        # that fix-map corrects to a full PMID. Reject only if not in META.
        out = []
        for raw in nums:
            p = FIX.get(raw, raw)
            if re.fullmatch(r"\d+", p) and p not in out and p in META:
                out.append(p)
        return out

    # ---- 1. numbering by first appearance ----
    zin = zipfile.ZipFile(args.docx)
    xml = zin.read("word/document.xml").decode("utf-8")
    plain = html.unescape(re.sub(r"<[^>]+>", "", xml))
    order = []
    for m in re.finditer(r"PMID\s*[:：]\s*(\d+)|pubmed\.ncbi\.nlm\.nih\.gov/(\d+)", plain, re.I):
        for p in norm_pmids([m.group(1) or m.group(2)]):
            if p not in order:
                order.append(p)
    log("numbering: %d unique PMIDs" % len(order))
    if not order:
        log("ERROR: no PMIDs resolved from document"); sys.exit(1)
    pmid2n = {p: i + 1 for i, p in enumerate(order)}

    # ---- 2. EndNote record XML ----
    def en_record(n, p):
        m = META[p]
        authors = "".join("<author>%s</author>" % xesc(a + ", " + b if b else a)
                          for a, b in m["authors"])
        doi = m.get("doi") or ""
        parts = [
            "<rec-number>%d</rec-number>" % n,
            '<foreign-keys><key app="EN" db-id="%s" timestamp="%s">%d</key></foreign-keys>'
            % (db_id, timestamp, n),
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
        if doi:
            parts.append("<electronic-resource-num>%s</electronic-resource-num>" % xesc(doi))
        return "<record>%s</record>" % "".join(parts)

    def en_cite_xml(pmids, display):
        cites = []
        for i, p in enumerate(pmids):
            n = pmid2n[p]
            m = META[p]
            last = m["authors"][0][0] if m["authors"] else ""
            bits = ["<Author>%s</Author>" % xesc(last),
                    "<Year>%s</Year>" % xesc(m.get("year", "")),
                    "<RecNum>%d</RecNum>" % n]
            if i == 0:
                bits.append("<DisplayText>%s</DisplayText>" % display)
            bits.append(en_record(n, p))
            cites.append("<Cite>%s</Cite>" % "".join(bits))
        return "<EndNote>%s</EndNote>" % "".join(cites)

    def make_field(pmids):
        ns = [pmid2n[p] for p in pmids]
        # Order by first-appearance number, then render with the selected mode:
        # merged  -> [5,6] / [5-8] / [3,5-8,12]
        # separate -> [29][30][31][32][33] (one bracket per number)
        display = format_display(ns, args.cite_format)
        enxml = en_cite_xml(pmids, display)
        b64 = base64.b64encode(enxml.encode("utf-8")).decode("ascii")
        # Saved character style on the display run: gives superscript + hyperlink
        # look, is selectable from Word's style gallery, and is carried onto the
        # jump hyperlinks by add_jump_links.py.
        rpr_bits = []
        if args.cite_style:
            rpr_bits.append('<w:rStyle w:val="%s"/>' % xesc(args.cite_style))
        if args.superscript:
            rpr_bits.append('<w:vertAlign w:val="superscript"/>')
        disp_rpr = ('<w:rPr>%s</w:rPr>' % "".join(rpr_bits)) if rpr_bits else ""
        return ("<w:r><w:fldChar w:fldCharType=\"begin\">"
                "<w:fldData xml:space=\"preserve\">%s</w:fldData></w:fldChar></w:r>"
                "<w:r><w:instrText xml:space=\"preserve\"> ADDIN EN.CITE %s </w:instrText></w:r>"
                "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>"
                "<w:r>%s<w:t>%s</w:t></w:r>"
                "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>" % (b64, xesc(enxml), disp_rpr, display))

    # ---- 3. marker detection (bracketed blocks + bare PMIDs) ----
    BRACKET = re.compile(r"[\[【\{（(][^\]】\}）)]{0,400}?PMID\s*[:：]\s*\d[^\]】\}）)]{0,400}?[\]】\}）)]", re.I | re.S)
    BARE = re.compile(r"PMID\s*[:：]\s*(\d+)", re.I)
    ANN_SKIP = re.compile(r"PMID|[\d\s;,，；:：\[\]【】\{\}（）()]", re.I)

    def make_fields(pmids):
        """merged -> one multi-Cite field; separate -> one field per number.

        Both modes emit numbers sorted by their assigned (first-appearance)
        number, so typing order inside a marker never changes the display order.
        """
        if args.cite_format == MODE_SEPARATE and len(pmids) > 1:
            ordered = sorted(pmids, key=lambda p: pmid2n[p])
            return "".join(make_field([p]) for p in ordered)
        return make_field(pmids)

    def replacement(block, bare=False):
        nums = re.findall(r"\d+", block)
        pmids = norm_pmids(nums)
        if not pmids:
            return block
        core = make_fields(pmids)
        if bare:
            return core
        # Keep any short Chinese annotation inside the bracket block (e.g. the
        # cancer-type tag in "【PMID: 43065517 结直肠癌】"). Strip only the PMID
        # markers and punctuation; do NOT wipe the whole bracket, otherwise the
        # author's manually added annotation is silently lost.
        a = BARE.sub("", block)
        a = ANN_SKIP.sub("", a)
        # Wrap the annotation in a real run: this string is appended verbatim
        # alongside the field XML, so bare text would be ignored by Word.
        ann = ('<w:r><w:t xml:space="preserve">（%s）</w:t></w:r>' % xesc(a)
               if 1 <= len(a) <= 16 else "")
        return core + ann

    # ---- 4. rewrite paragraphs, preserving rPr by char position ----
    para_re = re.compile(r"<w:p(?:\s[^>]*)?>.*?</w:p>", re.S)
    run_re = re.compile(r"(<w:r(?:\s[^>]*)?>)(.*?)(</w:r>)", re.S)
    t_re = re.compile(r"<w:t(?:\s[^>]*)?>(.*?)</w:t>", re.S)
    stats = collections.Counter()

    def process_para(pm):
        p = pm.group(0)
        if "PMID" not in p:
            return p
        runs, pos = [], 0
        for rm in run_re.finditer(p):
            rp = re.search(r"<w:rPr>.*?</w:rPr>", rm.group(2), re.S)
            rpr = rp.group(0) if rp else ""
            txt = "".join(html.unescape(t) for t in t_re.findall(rm.group(2)))
            runs.append((pos, pos + len(txt), rpr)); pos += len(txt)
        full = "".join(html.unescape(t) for t in t_re.findall(p))
        if not full.strip() or full.strip() == "】":
            return ""
        segs, last = [], 0
        for m in BRACKET.finditer(full):
            if m.start() < last:
                continue
            if m.start() > last:
                segs.append((full[last:m.start()], last, m.start()))
            segs.append((replacement(m.group(0)), m.start(), m.end()))
            last = m.end(); stats["brackets"] += 1
        if last < len(full):
            segs.append((full[last:], last, len(full)))
        out = []
        for text, s, e in segs:
            if "<w:r>" not in text and BARE.search(text):
                prev = 0
                for bm in BARE.finditer(text):
                    if bm.start() > prev:
                        out.append((text[prev:bm.start()], s + prev, s + bm.start()))
                    out.append((replacement(bm.group(0), bare=True), s + bm.start(), s + bm.end()))
                    prev = bm.end()
                if prev < len(text):
                    out.append((text[prev:], s + prev, s + e))
            else:
                out.append((text, s, e))

        def rpr_at(idx):
            for a, b, r in runs:
                if a <= idx < b:
                    return r
            return runs[0][2] if runs else ""

        def text_run(rpr, text):
            return '<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % (rpr, xesc(text)) if text else ""

        pieces = []
        for text, s, e in out:
            if "<w:fldChar" in text:
                pieces.append(text)
            else:
                pieces.append(text_run(rpr_at(s), text))
        ppr = re.search(r"<w:pPr>.*?</w:pPr>", p, re.S)
        open_tag = re.match(r"<w:p(?:\s[^>]*)?>", p).group(0)
        return open_tag + (ppr.group(0) if ppr else "") + "".join(pieces) + "</w:p>"

    new_xml = para_re.sub(process_para, xml)

    # ---- 5. bibliography + _ENREF_ bookmarks ----
    def ref_text(n):
        m = META[order[n - 1]]
        names = [(a + " " + b).strip() for a, b in m["authors"]]
        astr = ", ".join(names[:6]) + (" et al." if len(names) > 6 else "")
        tail = "%s %s;%s(%s):%s." % (m["journal"], m.get("year", ""),
                                     m.get("volume", ""), m.get("number", ""), m.get("pages", ""))
        parts = [astr + ".", m["title"] + ".", tail]
        if m.get("doi"):
            parts.append("DOI: " + m["doi"] + ".")
        parts.append("PMID: " + order[n - 1])
        return "[%d] %s" % (n, " ".join(parts))

    head = ('<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>'
            '<w:r><w:rPr><w:b/></w:rPr><w:t>%s</w:t></w:r></w:p>' % xesc(args.title))
    refs = []
    nrefs = len(order)
    for n in range(1, nrefs + 1):
        entry = ('<w:bookmarkStart w:id="%d" w:name="_ENREF_%d"/>'
                 '<w:bookmarkEnd w:id="%d"/>'
                 '<w:r><w:t xml:space="preserve">%s</w:t></w:r>'
                 % (1000 + n, n, 1000 + n, xesc(ref_text(n))))
        if args.reflist_field and not args.static_bibliography:
            # A real EndNote bibliography field spans from the first entry's
            # begin/separate to the last entry's end. EndNote then regenerates
            # format, numbering and entry count on "Update Citations and Bibliography".
            if n == 1:
                entry = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                         '<w:r><w:instrText xml:space="preserve"> ADDIN EN.REFLIST </w:instrText></w:r>'
                         '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' + entry)
            if n == nrefs:
                entry += '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        refs.append('<w:p><w:pPr><w:pStyle w:val="EndNoteBibliography"/></w:pPr>'
                    + entry + '</w:p>')
    insert = head + "".join(refs)
    pos = new_xml.rfind("<w:sectPr")
    if pos < 0:
        log("ERROR: no <w:sectPr> to insert bibliography before"); sys.exit(1)
    new_xml = new_xml[:pos] + insert + new_xml[pos:]

    with zipfile.ZipFile(OUT_DOCX, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename == "word/document.xml":
                data = new_xml.encode("utf-8")
            elif item.filename == "word/styles.xml":
                data = patch_styles_xml(
                    zin.read(item.filename).decode("utf-8"),
                    args.cite_style, args.style_label).encode("utf-8")
            else:
                data = zin.read(item.filename)
            zout.writestr(item, data)
    zin.close()
    log("DOCX:", OUT_DOCX)
    log("fields:", new_xml.count("ADDIN EN.CITE"), "bookmarks:", len(re.findall(r'w:name="_ENREF_', new_xml)))
    log("bibliography:", "EN.REFLIST (updatable)" if (args.reflist_field and not args.static_bibliography) else "static")
    log("saved style:", args.cite_style or "none")

    # ---- 6. library files ----
    xml_lines = ['<?xml version="1.0" encoding="UTF-8"?>', "<xml>", "<records>"]
    ris, enw = [], []
    for n, p in enumerate(order, 1):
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
            "<urls><related-urls><url>https://pubmed.ncbi.nlm.nih.gov/%s/</url></related-urls></urls></record>"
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
    open(OUT_XML, "w", encoding="utf-8", newline="\n").write("\n".join(xml_lines))
    open(OUT_RIS, "w", encoding="utf-8", newline="\n").write("\n".join(ris))
    open(OUT_ENW, "w", encoding="utf-8", newline="\n").write("\n\n".join(enw) + "\n")
    log("libraries:", OUT_XML, OUT_RIS, OUT_ENW)


if __name__ == "__main__":
    main()
