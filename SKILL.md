---
name: word-axmath-conversion
description: Convert math PDF/DOCX to editable Word with AxMath, or format existing math handouts. Covers literal question numbers, non-collapsible titles, answer space, figures, and Word verification.
---

# AxMath 数学资料排版

**每次新任务先读本文件。** 以用户指定的最新版、修改范围和交付要求为准。在副本上工作，保留原件。接续手调稿时先确认已调范围和实际留白，再按相近题型接排。只改局部时保留其他版式和现有公式。

[全部文件导航](README.md) · [按现象排查](docs/REPAIR_REFERENCE.md)

## 先选任务

| 手上的任务 | 读这里 |
|---|---|
| 已有 Word，只排版或修版 | [练习册版式与验收](docs/MATH_LAYOUT_REFERENCE.md) → [题号与标题样式](docs/NUMBERING_AND_OUTLINE.md)、[Word 段落与题图规则](docs/LAYOUT_RULES.md)。用现有公式，完成样页后再排整册。 |
| PDF 转可编辑 Word | [MinerU 识别与交接](docs/MINERU_API.md) → 以所得 DOCX 的副本接上排版或公式转换。以原 PDF 核对题文、公式和图表。 |
| 生成或转换 AxMath | [首轮生成、官方转换与终稿验收](docs/AXMATH_CONVERSION_WORKFLOW.md)。有正文里的独立变量、数字或表达式时，同时读[正文数学内容处理](docs/BODY_SINGLE_CHARACTER_MATH.md)。 |
| 在本机运行或恢复转换 | [Windows 本机运行与 CLI](docs/CODEX_DIRECT.md)。有可验证断点时从原运行目录恢复。 |
| Word 卡住、版式有误或诊断报错 | [排错手册](docs/REPAIR_REFERENCE.md)。有 `NEXT_ACTION.json` 就按它定位，修复后复核受影响的部分。 |

## 整册排版先落实这些要求

- **每小节的题号从 1 重新连续编号。** 新排时按小节内主问题的顺序，用普通文字写成 `1.题干`、`2.题干`、`3.题干`；换页不重新编号。保留星号、小问标号和题目顺序。当前任务要求保留原题号或只改局部时，按本次要求执行。题目和标题使用无自动编号、无 Heading 折叠的样式，分别核对适用的 Word/WPS 显示。
- **题号紧接题干，能同行就不人为换行。** 题号左对齐，后面不加空格、Tab 或换行，直接接文字或行内公式。同一题干中一行能放下的文字和行内公式连续排版，超出行宽时自然换行；小问、图表和作答空间按内容合理保留。
- **标题单独居中一行，从新页页首开始。** 章、附录、节、习题组、综合题组和每套试题带首题同页。紧接的上下级标题可在同一新页依次排开。同层标题的字号和粗体统一。
- **先留答题空间，再确定每页题量。** 短题通常每页 4 道，长题按题干、图和小问排 3、2 或 1 道。整题、小问、图和图注及书写空间同页。留白和移页用普通 Enter 空段，关闭所有 Word story 段落及继承的四项分页设置，保留自然换行。
- **正文按约定缩进，图号紧贴题图下方。** 新排默认楷体、正文左右各缩进 3 个字符。文字与相邻行内公式直接相接。题图和图号分别居中，逐图对照原稿，核对 Word 中实际显示。
- **默认只交 Word。** 用最终稿的 Word 页面视图逐题逐页确认题文、公式、图表、起页和实际可写高度；重新分页后读取实测页数，核对交付副本哈希。默认不生成临时或交付 PDF；用户本次明确要求 PDF 时按要求导出。

## 公式转换按这一顺序做

1. 冻结排版工作稿并核对 SHA-256。逐次登记原有公式、来自 PDF 的公式和正文数学字符，在首次生成前完成来源目标清单。编号和说明文字仍是普通文字。
2. 通过官方 AxMath 宏生成原生可编辑 OLE。源 OfficeMath 用 `AMSMML2AM`，经来源核定的 TeX 用 `AMSTeX2AM`。有 OfficeMath 时，按工作流预检、正式转换，再用 `READY_FOR_GPT_REVIEW.json` 的路径和哈希做诊断，确认后添加独立正文目标。
3. 绑定终稿公式映射，完成一次完整内部 TeX 导出和对应的逐页验收。默认使用 Word 页面视图分支。已有 AxMath 的纯排版任务保留原对象，直接按排版标准验收。

Word/AxMath 只在独立、已确认归属的本机任务进程中运行。保留用户原有 Word/WPS 会话。工作区清理、临时文件和交付格式按本次任务要求执行。
