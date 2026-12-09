# EndNote PMID Citations Skill

把 Word 文稿里的 PMID / PubMed 链接 / PMCID / DOI / 关键词检索结果，转换成一套真实可用的 EndNote 引用系统。

## 功能

- 抓取 PubMed 元数据（标题、作者、期刊、年份、DOI、PMCID）。
- 生成真实 `ADDIN EN.CITE` 域（Word 域类型 81），按首次出现顺序编号，上标显示。
- 编号规则：连续 2 篇用逗号 `[5,6]`；连续 3 篇及以上用短横线 `[5-8]`；混合 `[3,5-8,12]`。
- 生成真实 `ADDIN EN.REFLIST` 文献域，可在 Word 中实时更新格式与条数。
- 文档内保存可选样式 `EndNote Superscript Link`。
- `Ctrl+click` 跳转：正文 `[n]` 跳到文末对应文献（内部书签 `_ENREF_n`）。
- 导出可导入 EndNote 的库文件：XML / RIS / ENW。
- 交付核查：报告总数 / 成功数 / 未构建数，未找到的文献生成人工导入或核查清单，绝不编造元数据。

## 输出文件（4 个）

1. `<stem>-EndNote域-linked.docx` — 构建好的 Word 域文档。
2. `<stem>-EndNote库.enw` — EndNote 导入文件。
3. `<stem>-未构建EndNote文献清单.md` — 未构建文献清单（供人工导入/核查）。
4. `EndNote引用skill-功能与操作步骤.md` — 功能、支持范围与操作步骤（含 `.enl` 手动导出）。

`.enl` 需在 Word 中手动导出（EndNote 选项卡 → Export to EndNote → Export Traveling Library），脚本不生成。

## 安装

把本目录复制到 `~/.workbuddy/skills/endnote-pmid-citations/`（WorkBuddy 用户级 skill 目录）。

## 环境

- Python 3.13 + `lxml` + `pywin32`。
- Word 2016+ / EndNote X9+（Word COM 验证需要）。
- 经 Word 2016 + EndNote X9 实测。

## 使用

调用 `@skill:endnote-pmid-citations`，按 `SKILL.md` 的步骤执行：

1. `fetch_pubmed_metadata.py` — 抓取元数据到 `meta.json`。
2. `build_endnote_docx.py` — 构建上标 CITE 域、可更新文献域、保存样式、导出库。
   - 无 PMID 但有 `[n]` + GB/T 7714 文献列表时用 `build_endnote_from_numbered.py`。
3. `add_jump_links.py` — 添加 / 重建 `Ctrl+click` 跳转（必须最后运行）。
4. `verify_docx.py --word` — 验证域、书签、链接、样式。
5. `check_unresolved.py` — 交付核查，统计成功 / 未构建数并生成清单。

## 重要约束

- 切换 EndNote 样式或点击"更新引用与参考文献"会清空正文跳转 → 重跑 `add_jump_links.py --rebuild`。
- `Ctrl+click` 不能改成单击（Word 内部书签机制）。
- 找不到文献绝不编造，必须生成人工导入/核查清单。
- 作者-日期样式（APA 等）无 `[n]` 编号，跳转机制不适用；须用数字样式。

## 文件结构

```
SKILL.md                         主说明与流程
references/endnote_field_spec.md 域结构规范与坑点
scripts/
  cite_format.py                 编号规则（共用）
  fetch_pubmed_metadata.py       元数据抓取
  build_endnote_docx.py          PMID 流程构建
  build_endnote_from_numbered.py 编号流程构建（无 PMID）
  add_jump_links.py              跳转链接
  verify_docx.py                 验证
  check_unresolved.py            交付核查清单
  export_traveling_library.py    尝试自动导出 .enl（实测静默失败）
```
