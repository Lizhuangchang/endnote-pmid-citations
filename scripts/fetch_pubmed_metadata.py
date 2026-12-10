# -*- coding: utf-8 -*-
"""Fetch bibliographic metadata from PubMed for PMIDs / PubMed URLs / DOIs.

Outputs a single JSON cache consumed by build_endnote_docx.py:
  {
    "order": [pmid, ...],          # first-appearance order in the source document
    "meta":  {pmid: {...}},        # full record fields
    "fix":   {"typo": "pmid"}      # optional PMID typo corrections
  }

Usage:
  # Extract PMIDs from a source DOCX automatically (first appearance order):
  python fetch_pubmed_metadata.py --docx input.docx --out meta.json

  # Or pass identifiers directly:
  python fetch_pubmed_metadata.py --pmids 12345678 23456789 --out meta.json
  python fetch_pubmed_metadata.py --pmids "https://pubmed.ncbi.nlm.nih.gov/12345678/" \
      10.1000/xyz --out meta.json

  # Apply known PMID typo corrections:
  python fetch_pubmed_metadata.py --docx input.docx --fix-map fix.json --out meta.json

Dependencies: Python standard library only. Network access to NCBI eutils required.
"""
import argparse
import json
import re
import sys
import time
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET

EUTILS = "https://eutils.ncbi.nlm.nih.gov/entrez/eutils"
BATCH = 200


def log(*a):
    print(*a, file=sys.stderr, flush=True)


def extract_pmids_from_docx(path):
    """Read word/document.xml and return unique PMIDs in first-appearance order."""
    import html
    import zipfile
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf-8", "ignore")
    text = html.unescape(re.sub(r"<[^>]+>", "", xml))
    order = []
    # PMID with full/half-width colon; also bare pubmed URLs
    for m in re.finditer(r"PMID\s*[:：]\s*(\d+)|pubmed\.ncbi\.nlm\.nih\.gov/(\d+)", text, re.I):
        pmid = m.group(1) or m.group(2)
        if pmid not in order:
            order.append(pmid)
    return order


def pmc_to_pmid(pmcid):
    """Resolve a PMCID (e.g. PMC1234567) to a PMID via NCBI ID Converter."""
    url = ("https://www.ncbi.nlm.nih.gov/pmc/utils/idconv/v1.0/?ids=%s&format=json"
           % urllib.parse.quote(pmcid))
    try:
        with urllib.request.urlopen(url, timeout=20) as r:
            data = json.loads(r.read().decode("utf-8"))
        for rec in data.get("records", []):
            if rec.get("pmid"):
                return rec["pmid"]
    except Exception as e:
        log("PMC lookup failed", pmcid, repr(e))
    return None


def search_pmids(query, retmax=20):
    """Keyword-search PubMed, return PMIDs ordered by relevance."""
    url = "%s/esearch.fcgi" % EUTILS
    data = urllib.parse.urlencode({
        "db": "pubmed", "term": query, "retmode": "json",
        "retmax": retmax, "sort": "relevance"}).encode()
    req = urllib.request.Request(url, data=data)
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            payload = json.loads(r.read().decode("utf-8"))
        return payload.get("esearchresult", {}).get("idlist", [])
    except Exception as e:
        log("PubMed search failed", repr(e))
        return []


def normalize(identifiers):
    """Turn PMIDs, PubMed URLs, PMCIDs, DOIs into PMIDs where possible."""
    pmids = []
    dois = []
    for s in identifiers:
        s = str(s).strip()
        if not s:
            continue
        m = re.search(r"pubmed\.ncbi\.nlm\.nih\.gov/(\d+)", s, re.I)
        if m:
            p = m.group(1)
        elif re.fullmatch(r"\d+", s):
            p = s
        elif re.fullmatch(r"PMC\d+", s, re.I):
            p = pmc_to_pmid(s)
            if not p:
                continue
        else:
            # Treat as DOI (strip doi: prefix)
            d = re.sub(r"^doi\s*[:：]\s*", "", s, flags=re.I)
            if "/" in d:
                dois.append(d)
            continue
        if p and p not in pmids:
            pmids.append(p)
    return pmids, dois


def read_identifier_file(path):
    """Read identifiers from a plain text file (one per line or comma/space separated)."""
    raw = open(path, encoding="utf-8").read()
    return [x for x in re.split(r"[\s,，;；]+", raw) if x]


def pmid_from_doi(doi):
    url = "%s/esearch.fcgi?db=pubmed&term=%s[doi]&retmode=json" % (
        EUTILS, urllib.parse.quote(doi))
    try:
        with urllib.request.urlopen(url, timeout=20) as r:
            data = json.loads(r.read().decode("utf-8"))
        ids = data.get("esearchresult", {}).get("idlist", [])
        return ids[0] if ids else None
    except Exception as e:
        log("DOI lookup failed", doi, repr(e))
        return None


def esummary(pmids):
    """Return {pmid: summary dict} using NCBI esummary."""
    out = {}
    for i in range(0, len(pmids), BATCH):
        chunk = pmids[i:i + BATCH]
        url = "%s/esummary.fcgi" % EUTILS
        data = urllib.parse.urlencode({
            "db": "pubmed", "id": ",".join(chunk), "retmode": "json"}).encode()
        req = urllib.request.Request(url, data=data)
        with urllib.request.urlopen(req, timeout=60) as r:
            payload = json.loads(r.read().decode("utf-8"))
        result = payload.get("result", {})
        for p in chunk:
            d = result.get(p)
            if not d or d.get("error"):
                log("esummary missing", p)
                continue
            authors = []
            for a in d.get("authors", []):
                if a.get("authtype") != "Author":
                    continue
                name = a.get("name", "")
                if "," in name:
                    last, first = name.split(",", 1)
                else:
                    # NCBI esummary author name is "Surname Initials" (family first),
                    # e.g. "Sung H", "Ferlay J", "De Souza L". Take the FIRST token
                    # as surname unless the trailing token is clearly a multi-letter
                    # family name and the leading part looks like given initials.
                    parts = name.split()
                    if len(parts) >= 2 and re.fullmatch(r"[A-Z]{1,3}\.?", parts[0]):
                        # Already "Initials Surname" -> keep old behaviour.
                        last, first = parts[-1], " ".join(parts[:-1])
                    else:
                        last, first = (parts[0] if parts else ""), " ".join(parts[1:])
                authors.append([last.strip(), first.strip()])
            out[p] = {
                "pmid": p,
                "authors": authors,
                "year": str(d.get("pubdate", ""))[:4] or d.get("epubdate", "")[:4],
                "title": d.get("title", ""),
                "journal": d.get("fulljournalname") or d.get("source", ""),
                "iso": d.get("source", ""),
                "volume": d.get("volume", ""),
                "issue": d.get("issue", ""),
                "number": d.get("issue", ""),
                "pages": d.get("pages", ""),
                "doi": next((x["value"] for x in d.get("articleids", [])
                             if x.get("idtype") == "doi"), ""),
            }
        time.sleep(0.4)
    return out


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--docx", help="Source DOCX to extract PMIDs from (first-appearance order)")
    ap.add_argument("--pmids", nargs="*", default=[], help="PMIDs / PubMed URLs / PMCIDs / DOIs")
    ap.add_argument("--pmid-file", help="Text file with identifiers (one per line or comma/space separated)")
    ap.add_argument("--search", action="append", default=[],
                    help="Keyword search on PubMed (repeatable); appends top hits by relevance")
    ap.add_argument("--retmax", type=int, default=20, help="Max hits per --search (default 20)")
    ap.add_argument("--fix-map", help="JSON file mapping typo PMID -> correct PMID")
    ap.add_argument("--out", required=True, help="Output meta.json path")
    args = ap.parse_args()

    identifiers = list(args.pmids)
    if args.pmid_file:
        identifiers += read_identifier_file(args.pmid_file)
    for q in args.search:
        identifiers += search_pmids(q, args.retmax)

    if args.docx:
        order = extract_pmids_from_docx(args.docx)
        extra, dois = normalize(identifiers)
        for p in extra:
            if p not in order:
                order.append(p)
    else:
        order, dois = normalize(identifiers)
    for d in dois:
        p = pmid_from_doi(d)
        if p and p not in order:
            order.append(p)
    fix = json.load(open(args.fix_map, encoding="utf-8")) if args.fix_map else {}
    order = [fix.get(p, p) for p in order]
    # de-duplicate after correction, preserving order
    order = list(dict.fromkeys(order))
    log("unique PMIDs:", len(order))
    if not order:
        log("ERROR: no PMIDs found"); sys.exit(1)

    meta = esummary(order)
    missing = [p for p in order if p not in meta]
    json.dump({"order": order, "meta": meta, "fix": fix},
              open(args.out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    log("written:", args.out)
    if missing:
        log("")
        log("=" * 72)
        log("ACTION REQUIRED: %d 个 PMID 在 PubMed 未找到元数据: %s" % (len(missing), missing))
        log("这些文献【不会】被编造条目。请人工导入或核查，二选一：")
        log("  (1) PMID 笔误 -> 写入 fix.json {\"错\": \"对\"}，重跑本脚本加 --fix-map fix.json")
        log("  (2) 本无 PMID -> 用标题在 PubMed 检索，拿到 PMID/DOI 后以 --pmids 追加重跑")
        log("  (3) 生成待核查清单: python check_unresolved.py --meta %s --out <目录>" % args.out)
        log("=" * 72)


if __name__ == "__main__":
    main()
