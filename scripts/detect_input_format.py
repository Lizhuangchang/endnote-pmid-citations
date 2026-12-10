#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Detect which input manuscript pattern a DOCX conforms to before building.

Patterns (see references/input_docx_formats.md):
  A - body carries PMID markers / PubMed URLs; no hand-written reference list.
  B - body [n] + a contiguous GB/T 7714 reference list (no PMID).
  C - body [n] + a contiguous Vancouver reference list with [PMID: xxxx].

Read-only: never modifies the source DOCX. Reports the verdict, the evidence
counts behind it, a ready-to-run command chain, and a pre-build self-check.
"""
import argparse
import json
import re
import sys
import zipfile

from lxml import etree

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

PMID_ANY = re.compile(r"PMID\s*[:：]\s*(\d+)", re.I)
PMID_IN_PARA = re.compile(r"PMID\s*[:：]\s*\d", re.I)
PUBMED_URL = re.compile(r"pubmed\.ncbi\.nlm\.nih\.gov/(\d+)", re.I)
GBT_LEAD = re.compile(r"^\s*[A-Z\u4e00-\u9fa5]")
J_TAG = re.compile(r"\[[A-Z]\]")
YEAR = re.compile(r"(?:19|20)\d{2}")
CITATION_BR = re.compile(r"\[([^\]]*)\]")
PURE_NUMS = re.compile(r"^\s*\d+(?:\s*,\s*\d+)*\s*$")
RANGE_ABBR = re.compile(r"\[\s*\d+\s*[-–—]\s*\d+\s*\]")


def body_citation_numbers(text):
    """Extract every number inside citation brackets: [1], [5,6]; skip [5-8]."""
    out = []
    for m in CITATION_BR.finditer(text):
        inner = m.group(1)
        if PURE_NUMS.match(inner):
            out.extend(int(x) for x in re.findall(r"\d+", inner))
    return out


def para_texts(path):
    """Return (paragraph visible texts, raw document.xml string)."""
    with zipfile.ZipFile(path) as z:
        raw = z.read("word/document.xml").decode("utf-8", "ignore")
    root = etree.fromstring(raw.encode("utf-8"))
    texts = ["".join(t.text or "" for t in p.iter(W + "t"))
             for p in root.iter(W + "p")]
    return texts, raw


def longest_block(indices):
    """Same rule as the builders: keep the longest contiguous paragraph run."""
    blocks = []
    for i in indices:
        if not blocks or i > blocks[-1][-1] + 1:
            blocks.append([i])
        else:
            blocks[-1].append(i)
    return max(blocks, key=len) if blocks else []


def is_tail(block, total):
    """A reference list sits in the last third (or last 30 paragraphs)."""
    if not block:
        return False
    return block[0] >= max(0, total - max(30, total // 3))


def detect(path):
    texts, raw = para_texts(path)
    n = len(texts)
    has_field = ("ADDIN EN.CITE" in raw) or ("ADDIN EN.REFLIST" in raw)

    # Vancouver block: paragraphs carrying [PMID: n], as in Step 2d.
    van_idx = [i for i, t in enumerate(texts) if PMID_IN_PARA.search(t)]
    van = longest_block(van_idx)
    if not (len(van) >= 2 and is_tail(van, n)):
        van = []

    # GB/T block: leading text + [J]-like tag + year, as in Step 2b.
    gbt_idx = [i for i, t in enumerate(texts)
               if GBT_LEAD.match(t) and J_TAG.search(t) and YEAR.search(t)]
    gbt = longest_block(gbt_idx)
    if gbt and any(PMID_IN_PARA.search(texts[i]) for i in gbt):
        gbt = []
    if not (len(gbt) >= 2 and is_tail(gbt, n)):
        gbt = []

    ref_block = van or gbt
    body_idx = [i for i in range(n) if i not in set(ref_block)]
    body_text = "\n".join(texts[i] for i in body_idx)

    body_pmids = [int(x) for x in PMID_ANY.findall(body_text)]
    body_urls = [int(x) for x in PUBMED_URL.findall(body_text)]
    body_nums = body_citation_numbers(body_text)
    range_abbr = len(RANGE_ABBR.findall(body_text))
    ref_count = len(ref_block)
    # Reference-list explicit numbers (e.g. "29. Smith...") for C; B uses
    # paragraph order as the authority and has no such visible numbers.
    ref_nums = []
    if van:
        for i in van:
            m = re.match(r"\s*(\d+)[\.\)、]", texts[i])
            if m:
                ref_nums.append(int(m.group(1)))

    # Verdict: body marker style decides; reference-list style only disambiguates.
    if van and body_nums:
        pattern = "C"
    elif gbt and body_nums:
        pattern = "B"
    elif (body_pmids or body_urls) and not van and not gbt:
        pattern = "A"
    elif body_nums and not ref_block:
        pattern = "UNKNOWN"
    else:
        pattern = "UNKNOWN"

    body_max = max(body_nums) if body_nums else 0
    # Continuity is a property of the reference list (visible "n." numbers),
    # not of in-text citations: a manuscript may legitimately cite only some refs.
    seq = ref_nums if ref_nums else (list(range(1, ref_count + 1)) if ref_block else [])
    missing = [k for k in range(1, (max(seq) if seq else 0) + 1) if k not in set(seq)]

    checks = []
    checks.append(("源文件为未建域干净稿", not has_field,
                   "检测到 ADDIN EN.CITE/REFLIST，需还原原始稿再构建" if has_field else "无已有域"))
    if pattern in ("B", "C"):
        checks.append(("正文最大编号 = 文末条目数", body_max == ref_count,
                       "正文 max=%d，文末条目=%d" % (body_max, ref_count)))
        checks.append(("文末编号连续无缺号", bool(seq) and not missing,
                       "缺号: %s" % missing[:20] if missing else
                       ("连续" if seq else "未检出可见编号，按段落顺序编号")))
    checks.append(("正文无 [n-m] 范围缩写", range_abbr == 0,
                   "发现 %d 处范围缩写，脚本不解析" % range_abbr if range_abbr else "无"))
    if pattern == "C":
        ok = all(PMID_IN_PARA.search(texts[i]) for i in van)
        checks.append(("文末每条均带 [PMID: n]", ok,
                       "%d/%d 条带 PMID" % (sum(1 for i in van if PMID_IN_PARA.search(texts[i])), len(van))))

    evidence = {
        "paragraphs": n,
        "body_unique_pmids": len(set(body_pmids + body_urls)),
        "body_num_tokens": len(body_nums),
        "body_max_num": body_max,
        "vancouver_block_paras": len(van),
        "gbt_block_paras": len(gbt),
        "range_abbr_in_body": range_abbr,
        "existing_endnote_fields": has_field,
    }

    commands = {
        "A": [
            "python scripts/fetch_pubmed_metadata.py --docx SRC.docx --out meta.json",
            "python scripts/build_endnote_docx.py --docx SRC.docx --meta meta.json --outdir OUT --cite-format merged",
            "python scripts/add_jump_links.py --docx OUT/SRC-EndNote域.docx --out OUT/SRC-EndNote域-linked.docx",
        ],
        "B": [
            "python scripts/build_endnote_from_numbered.py --docx SRC.docx --outdir OUT --cite-format merged",
            "python scripts/add_jump_links.py --docx OUT/SRC-EndNote域.docx --out OUT/SRC-EndNote域-linked.docx",
        ],
        "C": [
            "# 先按文末顺序提取 PMID 列表到 ids.txt（一行一个），再：",
            "python scripts/fetch_pubmed_metadata.py --pmid-file ids.txt --out meta.json",
            "python scripts/build_endnote_from_vancouver.py --docx SRC.docx --meta meta.json --out OUT/SRC-EndNote域.docx --cite-format merged",
            "python scripts/add_jump_links.py --docx OUT/SRC-EndNote域.docx --out OUT/SRC-EndNote域-linked.docx",
        ],
        "UNKNOWN": ["# 无可用构建链：先按 references/input_docx_formats.md 整理源文档。"],
    }

    return {
        "file": path,
        "pattern": pattern,
        "pattern_name": {
            "A": "正文 PMID 标记（自动编号）",
            "B": "正文 [n] + 文末 GB/T 7714",
            "C": "正文 [n] + 文末 Vancouver 带 PMID",
            "UNKNOWN": "无法识别 / 不合格输入",
        }[pattern],
        "evidence": evidence,
        "checks": [{"item": a, "ok": b, "detail": c} for a, b, c in checks],
        "commands": commands[pattern],
    }


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--docx", required=True, help="Source DOCX to classify (read-only)")
    ap.add_argument("--json", action="store_true", help="Emit machine-readable JSON")
    args = ap.parse_args()

    try:
        result = detect(args.docx)
    except Exception as exc:
        print("ERROR: cannot read DOCX: %s" % exc, file=sys.stderr)
        sys.exit(2)

    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return

    print("=" * 72)
    print("FILE   :", result["file"])
    print("PATTERN: %s — %s" % (result["pattern"], result["pattern_name"]))
    print("=" * 72)
    print("Evidence:")
    for k, v in result["evidence"].items():
        print("  %-26s %s" % (k, v))
    print("Pre-build self-check:")
    for c in result["checks"]:
        print("  [%s] %-30s %s" % ("OK" if c["ok"] else "FAIL", c["item"], c["detail"]))
    print("Suggested commands (replace SRC.docx / OUT / ids.txt):")
    for cmd in result["commands"]:
        print("  " + cmd)
    print("=" * 72)
    if any(not c["ok"] for c in result["checks"]):
        print("ACTION REQUIRED: fix the FAIL items before building.")


if __name__ == "__main__":
    main()
