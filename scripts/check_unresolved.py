# -*- coding: utf-8 -*-
"""Audit an EndNote conversion for references that could NOT be resolved,
and emit an explicit manual-import / verification checklist.

Two input modes:
  (A) --meta meta.json            PMID/URL/DOI workflow (Step 1 output)
      -> flags PMIDs with no esummary record (PubMed has no metadata).
  (B) --docx <EndNote域.docx>     numbered + GB/T 7714 workflow (Step 2b output)
      -> flags CITE fields whose record has an empty title / author, i.e. the
         GB/T 7714 entry could not be parsed into structured metadata.

Outputs (default: alongside --out / --meta):
  <stem>-unresolved.json   machine-readable list (for re-feed / fix-map)
  <stem>-待人工核查.md      human-readable checklist with concrete next steps

The script NEVER fabricates metadata. If a reference cannot be resolved, it is
listed for the user to import manually (correct PMID/DOI) or verify by hand.

Usage:
  python check_unresolved.py --meta meta.json --out OUT
  python check_unresolved.py --docx OUT/<stem>-EndNote域.docx --out OUT
"""
import argparse
import json
import os
import re
import sys
import zipfile
import html


def log(*a):
    print(*a, file=sys.stderr, flush=True)


def audit_meta(meta_path):
    """Return list of unresolved dicts from a Step-1 meta.json."""
    d = json.load(open(meta_path, encoding="utf-8"))
    order, meta = d.get("order", []), d.get("meta", {})
    fix = d.get("fix", {})
    unresolved = []
    for p in order:
        m = meta.get(p)
        if not m or not m.get("title") or not m.get("authors"):
            unresolved.append({
                "identifier": p,
                "corrected_from": next((k for k, v in fix.items() if v == p), ""),
                "reason": "PubMed 无 esummary 记录 / 元数据不完整（标题或作者为空）",
                "context": "PMID: %s" % p,
                "action": "人工核对 PMID 是否正确；若是笔误，用 --fix-map 修正后重跑 Step 1；或手工提供正确文献条目。",
            })
    return unresolved, len(order)


def audit_docx(docx_path):
    """Return (unresolved list, unique-reference count) from a CITE-field DOCX.

    Count UNIQUE reference records (by <rec-number>), not CITE field count:
    one field can cite several records, so field count understates the true
    reference total. Records are gathered from each field's base64 <fldData>
    (authoritative, survives EndNote updates), falling back to the unescaped
    instrText payload when fldData is absent.
    """
    import base64
    z = zipfile.ZipFile(docx_path)
    xml = z.read("word/document.xml").decode("utf-8", "ignore")
    blobs = re.findall(r"<w:fldData[^>]*>(.*?)</w:fldData>", xml, re.S)
    payloads = []
    for b in blobs:
        try:
            payloads.append(base64.b64decode(b.strip()).decode("utf-8", "ignore"))
        except Exception:
            pass
    if not payloads:
        instr = re.findall(r"<w:instrText[^>]*>(.*?)</w:instrText>", xml, re.S)
        payloads = [html.unescape(s) for s in instr if "ADDIN EN.CITE" in html.unescape(s)]

    # Map each unique record number -> (title, first author) across all payloads.
    records = {}
    for s in payloads:
        for block in re.findall(r"<record>.*?</record>", s, re.S):
            rn = re.search(r"<rec-number>(\d+)</rec-number>", block)
            key = rn.group(1) if rn else None
            if key is None:
                continue
            title_m = re.search(r"<titles>.*?<title>(.*?)</title>", block, re.S)
            author_m = re.search(r"<author>(.*?)</author>", block, re.S)
            title = title_m.group(1).strip() if title_m else ""
            author = author_m.group(1).strip() if author_m else ""
            if key not in records or (not records[key][0] and title):
                records[key] = (title, author)

    unresolved = []
    for key in sorted(records, key=lambda x: int(x) if x.isdigit() else x):
        title, author = records[key]
        if not title or not author:
            unresolved.append({
                "identifier": "ref[%s]" % key,
                "corrected_from": "",
                "reason": "文献条目未能解析出标题/作者（结构化元数据为空）",
                "context": "第 %s 条参考文献；对应正文引用 [%s]" % (key, key),
                "action": "人工核对原文文献条目格式；若为特殊格式（会议/专利/中文非标准），手工补全 EndNote 条目。",
            })
    return unresolved, len(records)


def _build_md(stem, items, source_desc, total, success):
    """Compose the single human-readable delivery + audit checklist."""
    unresolved = len(items)
    docx_name = stem + "-EndNote域-linked.docx"
    enw_name = stem + "-EndNote库.enw"
    lines = [
        "# EndNote 构建结果汇总与人工核查清单",
        "",
        "## 一、构建结果",
        "",
        "- 核查对象：%s" % source_desc,
        "- 文献总数：**%d**" % total,
        "- 成功构建 EndNote：**%d 篇**（已生成正文 CITE 域、可实时更新的参考文献与库文件）" % success,
        "- 未构建 EndNote / 需人工处理：**%d 篇**" % unresolved,
        "",
        "> 说明：脚本对未找到/不完整的文献**未编造任何条目**，也未静默丢弃。",
        "> 未构建的文献逐条列在第三节，请人工导入或核查。",
        "",
        "## 二、交付文件清单（4 个文件）",
        "",
        "1. **构建 EndNote 文献的 Word 文档**：`%s`" % docx_name,
        "   - 含上标 `[n]` 引用、Ctrl+click 跳转至对应参考文献、可实时更新的 `EN.REFLIST` 参考文献域。",
        "2. **XXXX.EndNote Import File (.enw)**：`%s`（已在输出目录，可在 EndNote 中 `File → Import` 直接导入）。" % enw_name,
        "3. **未构建 EndNote 的文献清单**：`%s`（即本文件，请人工导入或核查）。" % (stem + "-未构建EndNote文献清单.md"),
        "4. **功能与操作步骤说明**：`EndNote引用skill-功能与操作步骤.md`（写明功能、支持范围、操作步骤与 `.enl` 手动导出方法）。",
        "",
        "> 关于 `.enl`：`XXXX.EndNote Library (.enl)` 需从上述 Word 文档**手动导出**（步骤见第四节）；脚本无法可靠自动生成 `.enl`，故不作为独立交付文件。",
        "",
        "## 三、未构建 EndNote 的文献（请人工导入或核查）",
        "",
    ]
    if not items:
        lines.append("✅ 所有文献均已成功构建，无需人工处理。")
    else:
        lines.append("| # | 标识 | 未找到原因 | 建议操作 |")
        lines.append("|---|---|---|---|")
        for i, it in enumerate(items, 1):
            def cell(x):
                return str(x).replace("|", "\\|").replace("\n", " ")
            lines.append("| %d | %s | %s | %s |" % (
                i, cell(it["identifier"]), cell(it["reason"]), cell(it["action"])))
        lines += [
            "",
            "### 具体操作路径",
            "",
            "1. **PMID 笔误/查不到**：确认正确 PMID，写入 `fix.json`（`{\"错误PMID\": \"正确PMID\"}`），重跑 Step 1 时使用 `--fix-map fix.json`。",
            "2. **本就没有 PMID**：在 PubMed 用标题检索，拿到 PMID/DOI 后，以 `--pmids` 追加到 Step 1 重新抓取。",
            "3. **GB/T 7714 解析失败**：人工补全该条目的作者/题名/期刊/年卷期页，直接在 EndNote 中新建条目，或修正原文格式后重跑 Step 2b。",
            "4. **确实无法找到**：保留原文的 `[n]` 与普通文本，不强行构造成 EndNote 域；定稿前由作者确认该引用是否必要。",
        ]
    lines += [
        "",
        "## 四、在 Word 中手动导出 XXXX.EndNote Library (.enl)",
        "",
        "1. 用 Word 打开 `%s`。" % docx_name,
        "2. 确认功能区出现 **EndNote** 选项卡；若未出现，在 `文件 → 选项 → 加载项` 中启用 EndNote（COM 加载项）。",
        "3. 先选定最终输出样式（**数字样式**，如 Chinese Std GBT7714 / Nature），点击 **Update Citations and Bibliography**。",
        "4. 依次点击 **EndNote → Export to EndNote → Export Traveling Library → A new EndNote library**。",
        "5. 保存为 `XXXX.EndNote Library (.enl)`。该 `.enl` 为漫游库，包含本文引用的全部条目。",
        "6. 注意：更新文献或切换样式会清空正文跳转；导出后若仍需跳转，重跑 `add_jump_links.py --rebuild`。",
        "7. 若菜单无响应，可在 EndNote 中 `File → Import` 导入同目录的 `.enw` / `.xml` / `.ris` 生成完整库。",
        "",
    ]
    return "\n".join(lines) + "\n"


def write_checklist(out_dir, items, source_desc, total):
    # out_dir is a directory; name files after the audited source instead.
    stem = getattr(write_checklist, "_stem", "endnote")
    success = total - len(items)
    jpath = os.path.join(out_dir, stem + "-unresolved.json")
    old_md = os.path.join(out_dir, stem + "-待人工核查.md")
    delivery_md = os.path.join(out_dir, stem + "-未构建EndNote文献清单.md")

    json.dump({"source": source_desc, "total_references": total,
               "success_count": success, "unresolved_count": len(items),
               "items": items},
              open(jpath, "w", encoding="utf-8"), ensure_ascii=False, indent=1)

    content = _build_md(stem, items, source_desc, total, success)
    # New canonical delivery filename + legacy filename for backward compatibility.
    open(delivery_md, "w", encoding="utf-8").write(content)
    open(old_md, "w", encoding="utf-8").write(content)
    return jpath, delivery_md


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--meta", help="Step 1 output meta.json")
    ap.add_argument("--docx", help="Step 2b output <stem>-EndNote域.docx")
    ap.add_argument("--out", required=True, help="Output directory for checklist files")
    ap.add_argument("--stem", help="Output filename stem (default: source stem)")
    args = ap.parse_args()

    if not args.meta and not args.docx:
        ap.error("provide --meta or --docx")
    if args.meta and args.docx:
        ap.error("provide only one of --meta or --docx")

    os.makedirs(args.out, exist_ok=True)
    if args.meta:
        items, total = audit_meta(args.meta)
        source = "meta.json (PMID 流程): " + args.meta
        default_stem = os.path.splitext(os.path.basename(args.meta))[0]
    else:
        items, total = audit_docx(args.docx)
        source = "EndNote 域文档 (编号流程): " + args.docx
        default_stem = os.path.splitext(os.path.basename(args.docx))[0].replace("-EndNote域", "")
    write_checklist._stem = args.stem or default_stem

    jpath, mpath = write_checklist(args.out, items, source, total)
    log("核查:", source)
    log("文献总数: %d | 成功构建 EndNote: %d | 未构建: %d" % (
        total, total - len(items), len(items)))
    log("JSON:", jpath)
    log("交付清单:", mpath)
    legacy = os.path.join(args.out, (args.stem or os.path.splitext(os.path.basename(args.meta or args.docx))[0].replace("-EndNote域", "")) + "-待人工核查.md")
    log("（兼容副本:", legacy, "）")
    if items:
        log("ACTION REQUIRED: %d 条文献未找到/未解析，请人工导入或核查（见清单）。" % len(items))
    else:
        log("OK: 所有文献均已成功构建，无需人工处理。")


if __name__ == "__main__":
    main()
