# EndNote CITE 域与跳转书签：实测格式规范

本文件记录从真实 EndNote 域文档反解、并经 Word 2016 + EndNote X9 实测验证的格式细节。这些是非公开知识，务必按此实现。

## 1. 真正的 EndNote 引文域长什么样

Word 中真正的 EndNote 引文是 `ADDIN EN.CITE` 域，Word 域类型 = **81 (wdFieldAddin)**，不是纯文本、不是超链接。一个域由 5 个 run 组成：

```xml
<w:r><w:fldChar w:fldCharType="begin">
  <w:fldData xml:space="preserve">BASE64_ENXML</w:fldData>
</w:fldChar></w:r>
<w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE &lt;EndNote&gt;...&lt;/EndNote&gt; </w:instrText></w:r>
<w:r><w:fldChar w:fldCharType="separate"/></w:r>
<w:r><w:t>[3]</w:t></w:r>            <!-- 域结果 = 可见编号 -->
<w:r><w:fldChar w:fldCharType="end"/></w:r>
```

- `instrText` 内容是 XML 转义后的 `ADDIN EN.CITE <EndNote>…</EndNote>`。
- `fldData` 是同一段 `<EndNote>…</EndNote>` 的 base64，供 EndNote X9 识别漫游库。
- `<EndNote>` 内可含多个 `<Cite>`（一组多文献时），每个 `<Cite>` 含 `<Author>/<Year>/<RecNum>` + 完整 `<record>`；`<DisplayText>` 只放第一个。
- `<record>` 关键标签：`<rec-number>`, `<foreign-keys><key app="EN" db-id="…" timestamp="…">`, `<ref-type name="Journal Article">17`, `<contributors><authors>`, `<titles><title>/<secondary-title>`, `<periodical><full-title>`, `<pages>/<volume>/<number>`, `<dates><year>`, `<accession-num>`（PMID）, `<urls><related-urls><url>`, `<electronic-resource-num>`（DOI）。

反解模板来源：`D:/Obsidian/workbuddy-obsidian/PDAC/PDAC-review26/Manuscript_Revised_v2.docx`。

## 2. 编号规则

- 按正文**首次出现顺序**编号，`[1]` 起；同一 PMID 多处引用复用同一编号。
- 切勿依赖外部缓存的 order：EndNote 更新或缓存顺序可能与正文首次出现不一致。
- 多文献组的显示格式由 `scripts/cite_format.py` 统一（build 与 add_jump_links 共用）：
  - 编号先按首次出现顺序升序排列（不管原文标记里的书写顺序），如 `[5,6,7,8,3]` → `[3,5-8]`；
  - **连续 2 篇**用逗号：`[11,12]`；
  - **连续 3 篇及以上**用短横线连接起讫：`[1-3]`、`[5-8]`；
  - 混合组并存：`[3,5-8,12]`。
- 该规则同时写入 `DisplayText`，EndNote 更新后一般保持；若 EndNote 把 2 篇组压成 `[1-2]`，跑 `add_jump_links.py --rebuild` 会按规则改回 `[1,2]`（实测）。跳转脚本仍需兼容 `[1-3]`、`[21, 25-27]` 等历史范围格式。

## 3. 文末参考文献与书签

- 每段参考文献段落：`<w:pPr><w:pStyle w:val="EndNoteBibliography"/></w:pPr>` + `<w:bookmarkStart w:name="_ENREF_n"/>` + `<w:bookmarkEnd/>` + 条目文字。
- 书签是内部跳转的目标。Word 把 `_` 开头的隐藏书签**不计入** `Bookmarks.Count`，但 `Bookmarks.Exists("_ENREF_39")` 返回 True。校验务必用 `Exists()`。

## 3b. 可实时更新的参考文献域：ADDIN EN.REFLIST

真实 EndNote 文档（实测 `D:/GDPU/sci 论文/PDAC投稿/.../ijms-4401369-revised-260722-endnote.docx`）的文末参考文献不是静态段落，而是一个跨多段的 `ADDIN EN.REFLIST` 域：

```xml
<!-- 第一条文献所在段：域开始 + 指令 + separate -->
<w:p><w:pPr><w:pStyle w:val="EndNoteBibliography"/></w:pPr>
  <w:r><w:fldChar w:fldCharType="begin"/></w:r>
  <w:r><w:instrText xml:space="preserve"> ADDIN EN.REFLIST </w:instrText></w:r>
  <w:r><w:fldChar w:fldCharType="separate"/></w:r>
  <w:bookmarkStart w:name="_ENREF_1"/>…条目文字…<w:bookmarkEnd/>
</w:p>
<!-- 中间条目：普通 EndNoteBibliography 段 -->
<!-- 最后一条：条目文字后追加 -->
<w:r><w:fldChar w:fldCharType="end"/></w:r>
```

- Word 中 `EN.REFLIST` 也是域类型 81（wdFieldAddin）；实测 21 个 81 域 = 20 CITE + 1 REFLIST。
- 只要 CITE 域里带完整 `<record>`/`fldData`，EndNote 就能据此重算文献表：点「Update Citations and Bibliography」后**格式、编号、条目数自动更新**。
- 代价：更新会重写 CITE 域结果（编号可能压成 `[1-3]`）、清空正文 hyperlink 和部分 `_ENREF_` 书签 → 之后跑一次 `add_jump_links.py --rebuild` 即可全部恢复。已模拟「清空书签 + 改 `[1,2]`→`[1-2]`」验证，26 书签 / 24 链接全部重建、无断链。
- 回退选项 `--static-bibliography` 生成静态段落（不可更新，但不会被 EndNote 改动）。

## 3c. 保存在文档里的可选样式

`build_endnote_docx.py` 会向 `word/styles.xml` 注入三个带 `w:qFormat` 的样式，用户可在 Word 样式窗格直接选用：

| styleId | 类型 | 作用 |
|---|---|---|
| `EndNoteCiteLink` | character | 上标 + 超链接外观；基于 Hyperlink；`w:vertAlign superscript` |
| `Hyperlink` | character | 蓝色下划线 |
| `EndNoteBibliography` | paragraph | 悬挂缩进的参考文献段 |

- 显示 run 带 `<w:rStyle w:val="EndNoteCiteLink"/>`，`add_jump_links.py` 复制该 rPr 到 hyperlink run，所以链接也保持上标+超链接外观。
- **括号内中文注释（癌种等）**：`【PMID: 42351142 乳腺癌】` 这类标记，短注释（1–16 字）经提取后必须以 `<w:r><w:t>（乳腺癌）</w:t></w:r>` 真实 run 追加到域后；若只拼裸文本，Word 会忽略、python-docx 也读不到（实测踩坑）。`replacement()` 现用 `BARE.sub` 去 PMID + `ANN_SKIP.sub` 去标点保留中文，再包 run。
- **Word COM 按显示名取样式**：`d.Styles("EndNote Superscript Link")` 有效，`d.Styles("EndNoteCiteLink")` 无效。`verify_docx.py` 已从 styles.xml 解析 label 再查。
- **EndNote 会在更新/换样式时重命名 styleId**：`EndNoteCiteLink` → `EndNoteSuperscriptLink`（显示名仍是 "EndNote Superscript Link"，带 `w:vertAlign superscript` + `w:qFormat`）。`add_jump_links.py` 用 `detect_cite_style()` 从 styles.xml 自动选中现有 ID，因此重跑 `--rebuild` 后超链接 run 的 `w:rStyle` 指向有效样式；`verify_docx.py` 同时接受两个 ID。

## 4. Ctrl+点击跳转

- = `<w:hyperlink w:anchor="_ENREF_n" w:history="1"><w:r><w:t>n</w:t></w:r></w:hyperlink>`。
- 纯内部书签锚点，**不需要** `word/_rels/document.xml.rels` 关系条目。
- Word 中被 hyperlink 包裹的内容计为域类型 **88 (wdFieldHyperlink)**；`d.Hyperlinks.Count` 能读到。
- 用户在 Word 中需**按住 Ctrl 再单击**数字才跳转（Word 内部链接标准行为，无法改为单击）。

## 5. 关键坑（务必遵守）

1. **EndNote 更新与跳转互斥（但可恢复）**：执行「Update Citations and Bibliography」、**切换 EndNote 输出样式**（如 Chinese Std GBT7714 → APA / MDPI / Int J Molecular Sciences）或任何触发域重算的操作后，EndNote 会用 `DisplayText` 重写 CITE 域结果，**删除正文 hyperlink 和部分 `_ENREF_` 书签**，并把引用重排成范围格式。因此跳转脚本必须是流程最后一步；若文献被更新或换过样式，跑一次 `add_jump_links.py --rebuild` 即可恢复（已模拟验证）。最佳流程：先在 Word 里定好最终样式并更新文献，保存，最后再跑跳转脚本，之后不再换样式。文末 `EN.REFLIST` 域本身不会坏，格式/条目数由 EndNote 自动重算。范围格式 `[1-3]` 只给两端数字加链接，中间数字无链接——这是 EndNote 重写的结果，符合预期。
   - 若换成 Author-Date 类样式（APA / Chicago Author-Date），正文变成 `(Author, Year)`，没有 `[n]` 编号，`[n]` 跳转机制天然不适用；需切回数字样式再重建。
2. **不要用正则逐 run 改 XML**：域的 `separate`/`end` run 个别带 `<w:rPr>`（如 `<w:rFonts w:eastAsiaTheme="minorEastAsia"/>`），纯正则会漏匹配（实测 118/119、113/119 反复）。用 **lxml** 解析，遍历 `<w:r>` 找 `fldCharType=separate`，同层往后找配对 `end`（用 depth 跳过嵌套域）。lxml 序列化能保持原 `xmlns:w` 前缀。
3. **显示域代码开关**：若 Word 显示 `{ ADDIN EN.CITE … }`，是本机「显示域代码」全局开关被打开，非文档错误。按 `Alt+F9` 或在选项→高级关闭。`Field.Result.Text` 始终正常显示 `[1,2,3]`。
4. **.enl 不要手工构造**：`.enl` 是 MyISAM 表（zip 内 `refs.MYD` + `refs.frm`，记录 = 4 字节 recnum + 10 个 3 字节长度前缀字段 + 变长分隔），手工构建极易损坏。交付 XML/RIS/ENW 三种可导入格式，`.enl` 让用户用 Word 菜单一键生成。
5. **找不到文献绝不编造（用户硬性规则 2026-12-09）**：PMID 无 esummary 记录、或 GB/T 7714 解析不出标题/作者时，**不得虚构元数据、不得静默丢弃引用**。两个 builder 均打印 `ACTION REQUIRED` 横幅；`check_unresolved.py` 生成 `<stem>-unresolved.json` + `<stem>-待人工核查.md`，逐条给出「PMID 笔误→fix-map 重跑 / 本无 PMID→标题检索后 --pmids 追加 / 解析失败→修原文或手工补 / 确实找不到→保留 [n] 由作者定稿前确认」。最终回复必须明确告知用户有几条需人工导入/核查、清单位置。这与用户「证据分层、不虚标」一致。

## 6. ENEXPORTTRAVELINGLIBRARY 宏的实测限制

- EndNote X9 装在 `D:/Program Files (x86)/EndNote X9`；CWYW 加载项在 Word 内已加载。
- `w.Run('ENEXPORTTRAVELINGLIBRARY')` 能调用（VBA 里是对 `EndNote Cwyw.dll` 的直接导出函数），但**静默返回、不弹对话框、不产出 .enl**，无论 EndNote 是否在运行。
- PowerShell COM 被安全策略禁；Python `pywin32` COM 可用（`pip install pywin32` 到托管 python）。`WScript.Shell` 被 LOLBin 黑名单拦，`reg.exe` 也被拦。
- 结论：宏自动化不可靠。可靠替代是 Word 菜单手动导出，或 EndNote `File → Import` 导入 XML/RIS/ENW。
