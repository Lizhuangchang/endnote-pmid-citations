# -*- coding: utf-8 -*-
"""Convert a DOCX that ALREADY uses [n] numeric citations + a GB/T 7714
reference list (no PMID, no DOI) into a genuine EndNote system.

This is the companion to build_endnote_docx.py, which requires PMID markers.
This script handles documents where the author has already numbered references
 manually (e.g. a thesis proposal), so metadata is parsed from the existing
 GB/T 7714 entries instead of fetched from PubMed.

Produces:
  <stem>-EndNote域.docx       body [n] -> superscript ADDIN EN.CITE fields;
                               existing reference paragraphs get _ENREF_n
                               bookmarks (matched to the auto-number [n]);
                               styles saved in styles.xml.
  <stem>-EndNote库.xml/.ris/.enw   importable libraries built from parsed entries.

Usage:
  python build_endnote_from_numbered.py --docx input.docx --outdir OUT \
      --title "参考文献" --superscript \
      --cite-style EndNoteCiteLink --style-label "EndNote Superscript Link"

Notes:
  - Numbering is taken from the document as-is: the Nth reference paragraph
    is reference n. Body [n] reuses that number. No re-sort, noPMID lookup.
  - The document's reference paragraphs may be an auto-numbered list
    (w:numPr with lvlText "[%1]"). Bookmarks are added by paragraph order,
    so the displayed [n] and the bookmark _ENREF_n agree.
  - Body [n] may be split across runs (e.g. "[1" + ",2]" with修订 markers in
    between). We reconstruct per-paragraph by character position, preserving
    each run's rPr, exactly like build_endnote_docx.py.
Dependencies: standard library only.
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

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XMLSPACE = "{http://www.w3.org/XML/1998/namespace}space"
q = lambda t: "{%s}%s" % (W, t)


def log(*a):
    print(*a, file=sys.stderr, flush=True)


def xesc(s):
    return (str(s).replace("&", "&amp;").replace("<", "&lt;")
            .replace(">", "&gt;").replace('"', "&quot;"))


# ---------------------------------------------------------------- GB/T 7714 parsing
def parse_gb7714(entry):
    """Parse one GB/T 7714-style reference into structured fields.

    Handles forms like:
      'CRAIK D J, DALY N L, BOND T, et al. Plant cyclotides: A unique family
       ... [J]. J Mol Biol, 1999, 294(4): 1327-36.'
      '项斌, 杜国华, 王煦辰, 等. 快速分离与鉴定天山堇菜中的天然环肽 [J].
       药学学报, 2010, 45(11): 1402-9.'
    Returns dict with authors(list of [last, first]), year, title, journal,
    volume, number, pages, type_tag.
    """
    s = entry.strip()
    tag = ""
    mtag = re.search(r"\[([A-Z])\]", s)
    if mtag:
        tag = mtag.group(1)
    # authors: text before first period+space that precedes title.
    # GB/T: "AUTHORS. TITLE [J]. JOURNAL, YEAR..."
    m = re.match(r"^(.*?\.)\s+(.+?)\s*\[([A-Z])\]\s*\.\s*(.*)$", s, re.S)
    if not m:
        # fallback: split on " [J]. " etc.
        m2 = re.split(r"\s*\[[A-Z]\]\s*\.\s*", s, maxsplit=1)
        if len(m2) == 2:
            head, tail = m2
            am = re.match(r"^(.*\.)\s+(.+)$", head, re.S)
            authors_str = am.group(1) if am else head
            title = am.group(2) if am else head
            tail = tail
        else:
            authors_str, title, tail = "", s, ""
    else:
        authors_str, title, tag, tail = m.group(1), m.group(2), m.group(3), m.group(4)

    authors = []
    astr = authors_str.strip().rstrip(".")
    for part in re.split(r",\s*", astr):
        part = part.strip()
        if not part or part.lower() in ("et al", "等", "etal"):
            continue
        if re.search(r"[\u4e00-\u9fa5]", part):
            authors.append([part, ""])
        else:
            toks = part.split()
            if len(toks) == 1:
                authors.append([toks[0], ""])
            else:
                authors.append([toks[0], " ".join(toks[1:])])

    year = ""
    ym = re.search(r"\b(19|20)\d{2}\b", tail)
    if ym:
        year = ym.group(0)

    journal, volume, number, pages = "", "", "", ""
    # tail like "J Mol Biol, 1999, 294(4): 1327-36."
    jm = re.match(r"^\s*(.*?)\s*,\s*(?:19|20)\d{2}\b(.*)$", tail, re.S)
    if jm:
        journal = jm.group(1).strip()
        rest = jm.group(2)
    else:
        rest = tail
    vm = re.search(r"\b(\d+)\s*\(\s*([^)]+?)\s*\)\s*:\s*([0-9\-–]+)", rest)
    if vm:
        volume, number, pages = vm.group(1), vm.group(2), vm.group(3)
    else:
        vm2 = re.search(r"\b(\d+)\s*:\s*([0-9\-–]+)", rest)
        if vm2:
            volume, pages = vm2.group(1), vm2.group(2)

    return {
        "authors": authors,
        "year": year,
        "title": title.strip().rstrip("."),
        "journal": journal.rstrip("."),
        "volume": volume,
        "number": number,
        "pages": pages,
        "type_tag": tag,
    }


def record_xml(n, p, tag):
    """Build an EndNote <record> from parsed metadata (no PMID/DOI)."""
    authors = "".join(
        "<author>%s</author>" % xesc(a + ", " + b if b else a)
        for a, b in p["authors"])
    parts = [
        "<rec-number>%d</rec-number>" % n,
        '<foreign-keys><key app="EN" db-id="%s" timestamp="%s">%d</key></foreign-keys>'
        % (tag["db_id"], tag["timestamp"], n),
        '<ref-type name="Journal Article">17</ref-type>',
        "<contributors><authors>%s</authors></contributors>" % authors,
        "<titles><title>%s</title><secondary-title>%s</secondary-title></titles>"
        % (xesc(p["title"]), xesc(p["journal"])),
        "<periodical><full-title>%s</full-title></periodical>" % xesc(p["journal"]),
    ]
    for fld in ("pages", "volume", "number"):
        if p.get(fld):
            parts.append("<%s>%s</%s>" % (fld, xesc(p[fld]), fld))
    parts.append("<dates><year>%s</year></dates>" % xesc(p.get("year", "")))
    return "<record>%s</record>" % "".join(parts)


def cite_xml(pmids_as_nums, parsed, display, tag):
    """Build <EndNote> payload for a CITE field. Items are reference numbers."""
    cites = []
    for i, n in enumerate(pmids_as_nums):
        p = parsed[n]
        last = p["authors"][0][0] if p["authors"] else ""
        bits = ["<Author>%s</Author>" % xesc(last),
                "<Year>%s</Year>" % xesc(p.get("year", "")),
                "<RecNum>%d</RecNum>" % n]
        if i == 0:
            bits.append("<DisplayText>%s</DisplayText>" % display)
        bits.append(record_xml(n, p, tag))
        cites.append("<Cite>%s</Cite>" % "".join(bits))
    return "<EndNote>%s</EndNote>" % "".join(cites)


def make_field(nums, parsed, tag, cite_style, superscript, mode=MODE_MERGED):
    display = format_display(nums, mode)
    enxml = cite_xml(nums, parsed, display, tag)
    b64 = base64.b64encode(enxml.encode("utf-8")).decode("ascii")
    rpr_bits = []
    if cite_style:
        rpr_bits.append('<w:rStyle w:val="%s"/>' % xesc(cite_style))
    if superscript:
        rpr_bits.append('<w:vertAlign w:val="superscript"/>')
    disp_rpr = ('<w:rPr>%s</w:rPr>' % "".join(rpr_bits)) if rpr_bits else ""
    return ("<w:r><w:fldChar w:fldCharType=\"begin\">"
            "<w:fldData xml:space=\"preserve\">%s</w:fldData></w:fldChar></w:r>"
            "<w:r><w:instrText xml:space=\"preserve\"> ADDIN EN.CITE %s </w:instrText></w:r>"
            "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>"
            "<w:r>%s<w:t>%s</w:t></w:r>"
            "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>" % (b64, xesc(enxml), disp_rpr, display))


def patch_styles_xml(styles_xml, cite_style, style_label):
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


# ---------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--docx", required=True)
    ap.add_argument("--outdir", required=True)
    ap.add_argument("--stem")
    ap.add_argument("--title", default="参考文献")
    ap.add_argument("--superscript", action="store_true")
    ap.add_argument("--cite-style", default="EndNoteCiteLink")
    ap.add_argument("--style-label", default="EndNote Superscript Link")
    ap.add_argument("--reflist-field", action="store_true", default=True)
    ap.add_argument("--static-bibliography", action="store_true")
    ap.add_argument("--cite-format", type=normalize_mode, default=MODE_MERGED,
                    help="merged (default) = [5,6]/[5-8]/[3,5-8,12]; "
                         "separate = [29][30][31][32][33]; "
                         "numbers sorted by assigned (first-appearance) number")
    args = ap.parse_args()

    stem = args.stem or os.path.splitext(os.path.basename(args.docx))[0]
    os.makedirs(args.outdir, exist_ok=True)
    OUT_DOCX = os.path.join(args.outdir, stem + "-EndNote域.docx")
    OUT_XML = os.path.join(args.outdir, stem + "-EndNote库.xml")
    OUT_RIS = os.path.join(args.outdir, stem + "-EndNote库.ris")
    OUT_ENW = os.path.join(args.outdir, stem + "-EndNote库.enw")

    zin = zipfile.ZipFile(args.docx)
    xml = zin.read("word/document.xml").decode("utf-8")

    para_re = re.compile(r"<w:p(?:\s[^>]*)?>.*?</w:p>", re.S)
    paras = para_re.findall(xml)
    full = [html.unescape("".join(re.findall(r"<w:t(?:\s[^>]*)?>(.*?)</w:t>", p, re.S))) for p in paras]

    # ---- 1. locate reference paragraphs and parse them ----
    ref_idx = [i for i, t in enumerate(full)
               if re.match(r"^\s*[A-Z\u4e00-\u9fa5]", t) and
               re.search(r"\[[A-Z]\]", t) and
               re.search(r"(19|20)\d{2}", t)]
    if not ref_idx:
        log("ERROR: no GB/T 7714 reference paragraphs found"); sys.exit(1)
    # keep contiguous block
    blocks = []
    for i in ref_idx:
        if not blocks or i > blocks[-1][-1] + 1:
            blocks.append([i])
        else:
            blocks[-1].append(i)
    block = max(blocks, key=len)
    log("reference paragraphs:", len(block), "range", block[0], "-", block[-1])

    parsed = {}
    parse_failed = []
    for n, i in enumerate(block, 1):
        parsed[n] = parse_gb7714(full[i])
        if not parsed[n]["title"] or not parsed[n]["authors"]:
            parse_failed.append((n, full[i][:80]))
    if parse_failed:
        log("")
        log("=" * 72)
        log("ACTION REQUIRED: %d 条 GB/T 7714 文献未能解析出标题/作者:" % len(parse_failed))
        for n, snippet in parse_failed:
            log("  ref[%d]: %s" % (n, snippet))
        log("这些文献【不会】被编造元数据；正文 [n] 仍保留为真实 CITE 域，可跳转。")
        log("请人工核查原文条目格式，或直接在 EndNote 中手工补全。")
        log("生成待核查清单: python check_unresolved.py --docx <输出域文档> --out <目录>")
        log("=" * 72)

    tag = {"db_id": "endnote%dref0000000000000000" % int(time.time()),
           "timestamp": str(int(time.time()))}

    # ---- 2. body [n] -> CITE fields, preserving rPr by char position ----
    # Merge adjacent brackets [n][m][k]... into one CITE field so the shared
    # format_numbers() rule (2 -> comma, 3+ -> hyphen range, mixed) applies.
    BR_ONE = r"\[\s*\d+(?:\s*,\s*\d+)*\s*\]"
    BR_RE = (re.compile(BR_ONE) if getattr(args, "cite_format", MODE_MERGED) == MODE_SEPARATE
             else re.compile(BR_ONE + r"(?:\s*" + BR_ONE + r")*"))
    run_re = re.compile(r"(<w:r(?:\s[^>]*)?>)(.*?)(</w:r>)", re.S)
    t_re = re.compile(r"<w:t(?:\s[^>]*)?>(.*?)</w:t>", re.S)
    ppr_re = re.compile(r"<w:pPr>.*?</w:pPr>", re.S)
    stats = collections.Counter()

    def process_body_para(p):
        txt = html.unescape("".join(t_re.findall(p)))
        if not BR_RE.search(txt):
            return p
        # map character positions -> rPr
        runs, pos = [], 0
        for rm in run_re.finditer(p):
            rp = re.search(r"<w:rPr>.*?</w:rPr>", rm.group(2), re.S)
            rpr = rp.group(0) if rp else ""
            tval = "".join(html.unescape(t) for t in t_re.findall(rm.group(2)))
            runs.append((pos, pos + len(tval), rpr)); pos += len(tval)
        def rpr_at(idx):
            for a, b, r in runs:
                if a <= idx < b:
                    return r
            return runs[0][2] if runs else ""
        def text_run(rpr, text):
            return '<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % (rpr, xesc(text)) if text else ""

        pieces, last = [], 0
        for m in BR_RE.finditer(txt):
            if m.start() > last:
                pieces.append(text_run(rpr_at(last), txt[last:m.start()]))
            nums = [int(x) for x in re.findall(r"\d+", m.group(0))]
            nums = sorted(set(n for n in nums if n in parsed))
            if nums:
                if args.cite_format == MODE_SEPARATE and len(nums) > 1:
                    pieces.append("".join(
                        make_field([n], parsed, tag, args.cite_style,
                                   args.superscript, args.cite_format) for n in nums))
                else:
                    pieces.append(make_field(nums, parsed, tag, args.cite_style,
                                             args.superscript, args.cite_format))
                stats["fields"] += 1
            else:
                pieces.append(text_run(rpr_at(m.start()), m.group(0)))
            last = m.end()
        if last < len(txt):
            pieces.append(text_run(rpr_at(last), txt[last:]))

        ppr = ppr_re.search(p)
        open_tag = re.match(r"<w:p(?:\s[^>]*)?>", p).group(0)
        return open_tag + (ppr.group(0) if ppr else "") + "".join(pieces) + "</w:p>"

    # ---- 3./4. single indexed pass over the ORIGINAL xml (preserves root element) ----
    # For each paragraph: body -> CITE fields; reference -> _ENREF_n bookmark,
    # plus REFLIST begin on the first and end on the last reference paragraph.
    ref_set = set(block)
    ref_pos = {idx: n for n, idx in enumerate(block, 1)}
    begin = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
             '<w:r><w:instrText xml:space="preserve"> ADDIN EN.REFLIST </w:instrText></w:r>'
             '<w:r><w:fldChar w:fldCharType="separate"/></w:r>')
    end = '<w:r><w:fldChar w:fldCharType="end"/></w:r>'

    def transform_para(pm):
        p = pm.group(0)
        idx = counter[0]; counter[0] += 1
        if idx in ref_set:
            n = ref_pos[idx]
            open_tag = re.match(r"<w:p(?:\s[^>]*)?>", p).group(0)
            rest = p[len(open_tag):]
            ppr = re.search(r"<w:pPr>.*?</w:pPr>", rest, re.S)
            ins = ppr.end() if ppr else 0
            bs = '<w:bookmarkStart w:id="%d" w:name="_ENREF_%d"/><w:bookmarkEnd w:id="%d"/>' % (9000+n, n, 9000+n)
            out = open_tag + rest[:ins] + bs + rest[ins:]
            if args.reflist_field and not args.static_bibliography:
                if n == 1:
                    out = open_tag + rest[:ins] + begin + bs + rest[ins:]
                if n == len(block):
                    out = out[:-len("</w:p>")] + end + "</w:p>"
            return out
        return process_body_para(p)

    counter = [0]
    new_xml2 = para_re.sub(transform_para, xml)

    # ---- 5. write docx ----
    with zipfile.ZipFile(OUT_DOCX, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename == "word/document.xml":
                data = new_xml2.encode("utf-8")
            elif item.filename == "word/styles.xml":
                data = patch_styles_xml(
                    zin.read(item.filename).decode("utf-8"),
                    args.cite_style, args.style_label).encode("utf-8")
            else:
                data = zin.read(item.filename)
            zout.writestr(item, data)
    zin.close()
    log("DOCX:", OUT_DOCX)
    log("CITE fields:", new_xml2.count("ADDIN EN.CITE"),
        "REFLIST:", new_xml2.count("ADDIN EN.REFLIST"),
        "bookmarks:", len(re.findall(r'w:name="_ENREF_', new_xml2)))

    # ---- 6. library files ----
    xml_lines = ['<?xml version="1.0" encoding="UTF-8"?>', "<xml>", "<records>"]
    ris, enw = [], []
    for n in range(1, len(parsed) + 1):
        p = parsed[n]
        authors = "".join("<author><last-name>%s</last-name><first-name>%s</first-name></author>"
                          % (xesc(a), xesc(b)) for a, b in p["authors"])
        xml_lines.append(
            "<record><rec-number>%d</rec-number>"
            '<ref-type name="Journal Article">17</ref-type>'
            "<contributors><authors>%s</authors></contributors>"
            "<titles><title>%s</title><secondary-title>%s</secondary-title></titles>"
            "<periodical><full-title>%s</full-title></periodical>"
            "<pages>%s</pages><volume>%s</volume><number>%s</number>"
            "<dates><year>%s</year></dates></record>"
            % (n, authors, xesc(p["title"]), xesc(p["journal"]), xesc(p["journal"]),
               xesc(p.get("pages", "")), xesc(p.get("volume", "")),
               xesc(p.get("number", "")), xesc(p.get("year", ""))))
        r = ["TY  - JOUR"] + ["AU  - %s, %s" % (a, b) for a, b in p["authors"]]
        r += ["TI  - " + p["title"], "PY  - " + p.get("year", ""), "JF  - " + p["journal"],
              "VL  - " + p.get("volume", ""), "IS  - " + p.get("number", ""),
              "SP  - " + p.get("pages", ""), "ER  - "]
        ris.append("\n".join(r))
        e = ["%0 Journal Article"] + ["%%A %s, %s" % (a, b) for a, b in p["authors"]]
        e += ["%T " + p["title"], "%J " + p["journal"], "%D " + p.get("year", ""),
              "%V " + p.get("volume", ""), "%N " + p.get("number", ""),
              "%P " + p.get("pages", ""), "%1 " + str(n)]
        enw.append("\n".join(e))
    xml_lines += ["</records>", "</xml>"]
    open(OUT_XML, "w", encoding="utf-8", newline="\n").write("\n".join(xml_lines))
    open(OUT_RIS, "w", encoding="utf-8", newline="\n").write("\n".join(ris))
    open(OUT_ENW, "w", encoding="utf-8", newline="\n").write("\n\n".join(enw) + "\n")
    log("libraries:", OUT_XML, OUT_RIS, OUT_ENW)
    log("parsed refs:", len(parsed))


if __name__ == "__main__":
    main()
