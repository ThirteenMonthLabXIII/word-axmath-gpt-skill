# AxMath 转换与验收

创建或转换公式时按本页顺序执行。任务入口见 [SKILL.md](../SKILL.md)，题号、标题、图和答题空间按[练习册排版标准](MATH_LAYOUT_REFERENCE.md)准备。

[首轮准备](#0-首轮生成硬规则) → [预检、转换与诊断](#1-预检正式转换与诊断) → [公式映射与终稿验收](#4-公式映射与终稿验收)

有断点读[中断续跑](#2-官方批次与中断续跑)，有报错读[排错手册](REPAIR_REFERENCE.md)。

## 文件与进程约束

- 不覆盖源稿或正式完成稿；每一次修复写新 DOCX。冻结源稿和工作稿均绑定 SHA-256。
- 用户原有 Word/WPS 进程不可关闭、终止、修改；只操作经过 PID 和创建时间确证的本任务 Word 进程。
- Word COM 源稿读取与 AxMath 修改相互隔离（**source-reading from AxMath mutation**）；RPC 失败弃用已污染的 COM 实例。WPS 不能替代正式 Word+AxMath 转换。
- 每批 `doc.Save()`、进度检查、可验证断点恢复和最终 AxMath 可编辑性不可删除。
- OfficeMath 转换以冻结 OfficeMath/OMML 为语义来源；由扫描资料新建公式时以原 PDF 及对应题目为准，OCR 仅供对照。禁止凭宽度、页数或外观猜公式，禁止直接用损坏 AxMath 导出的 TeX 作为语义源。
- OfficeMath 与 AxMath 不是全部公式类型：旧版 Equation Editor 3.0（如 `Equation.3`）、MathType（如 `Equation.DSMT4`）及未知 OLE 必须计入预检，不能仅凭 OfficeMath=0 / AxMath 数目一致宣告完成。
- 禁止全局修改 OLE 大小、`w:position`、预览媒体或盲目拆长公式。页面数量只是观察数据，不是修复目标。

## 0. 首轮生成硬规则

### 0.1 准备并冻结工作稿

1. 保留原 PDF 或 DOCX。使用 MinerU 时同时保留 `mineru_original.docx` 及原始结果。记录原件哈希，建立新的排版工作副本。
2. 先按[编号与标题样式](NUMBERING_AND_OUTLINE.md)记录 Word 中真实显示的原题号和小节对应关系，再按本次排版要求写为普通文字；新排默认每小节重新从 1 连续编号。按[段落与题图规则](LAYOUT_RULES.md)处理题干换行、分页、题图与公式边界，准备覆盖编号、正文数学目标、公式与图的样页。正文和公式的其他标点按原文保留。
3. 准备完后以 `frozen_source.docx` 冻结并记录 SHA-256。后续预检、建图和转换使用这个版本。

仅当用户明确要求统一正文中文句号时，使用以下命令从排版工作稿生成冻结副本。脚本只处理主文档普通 `w:t`，保护公式、OLE、图片、字段和其他包部件。报告须记录替换数，符合目标的正文中文句号残留数为零。

```powershell
python scripts\normalize_body_punctuation.py --source "format_prepared.docx" --output "frozen_source.docx" --report "review\BODY_PUNCTUATION.json"
```

### 0.2 从冻结来源建公式清单

生成前必须创建哈希绑定的 SOURCE_FINAL_FORMULA_MAP.json 模板：

    python scripts\math_layout_contract.py map-template --source "<预先冻结的 frozen_source.docx 绝对路径>" --out "<final-review>\SOURCE_FINAL_FORMULA_MAP.json"

`--inspect-only` 不创建 READY；建图时使用已经冻结的输入路径。正式转换会创建一份额外的冻结副本：单份文档读取 READY 的 `documents[0].frozen_source` 和 `documents[0].frozen_source_sha256`，与建图输入核对哈希一致。诊断使用 READY 的副本；最终映射和比较继续使用映射中记录的原冻结路径与同一哈希，不能把两个不同路径当成同一路径。模板会为来源中的每个 OfficeMath/AxMath 对象建立 source_formula 目标；每个目标都必须在生成前从冻结来源填写 source_anchor 和 expected_tex，禁止从终稿导出反推。随后必须补齐两类目标：

- source_formula_visual：PDF/扫描图中的源公式未以 OMML/AxMath 对象存在时，按 PDF 页码和区域建立目标，并填写源式 expected_tex。
- added_body_math：正文中应生成 AxMath 的独立字母、数字及表达式逐次建立目标，填写来源锚点、准确 `source_text` 和 `expected_tex`。必须逐题识别；模板只列示例，不会自动发现这些目标。分类、计划与操作见 [BODY_SINGLE_CHARACTER_MATH.md](BODY_SINGLE_CHARACTER_MATH.md)。

目标清单必须在首次生成公式前冻结。不得等到终稿发现多出对象或少了公式，再临时猜测来源。

### 0.3 公式生成规则

- 源 OfficeMath/OMML 使用官方 AxMath 转换宏 AMSMML2AM；从冻结来源核定的 TeX 以及正文数学目标使用官方 AMSTeX2AM。必须生成真实、可编辑的 AxMath OLE，禁止用斜体普通文字、Word 公式或图片代替。
- 调用宏前先划清文字边界：中文说明、题号、题目标记等非数学内容先分离为普通 Word 文字，数学部分单独生成 AxMath。例如“求”和 *(2) 留在普通正文，不要塞进 OLE 再等终稿导出后补猜。
- 源式为大积分时使用 \int，禁止生成 \smallint。normalize_axmath_tex.py 会把来源 TeX 中的 smallint 规范为 int；最终 AxMath 原始导出若仍出现 smallint，验收直接失败。
- 下置极限统一使用 \underset{...}{\lim}；同时有上下限时使用 \underset{下标}{\lim}^{上标}。不要使用 \lim\limits 或 \nolimits：实机往返已确认 AxMath 导出可能规范化掉 limits，导致下置位置丢失。仅上置脚本可写成 \lim^{...}。limsup/liminf 不得误识别为 lim。
- 导数撇号、分式、根式、矩阵、方程数组、分隔符、上下标、关系符和运算符必须按冻结来源保真；禁止凭损坏 AxMath 对象自己的 TeX 导出反向猜原式。

## 1. 预检、正式转换与诊断

以下命令从仓库根目录运行。已有 AxMath 和普通正文、没有 OfficeMath 时，从冻结来源的副本按[正文数学内容处理](BODY_SINGLE_CHARACTER_MATH.md)生成已登记的目标。当前 `map-template` 遇到 OfficeMath 和 AxMath 混合源会拒绝，需按预检结果处理。

**预检（不会修改 DOCX）：**
```powershell
python scripts\one_click_convert.py --input "<frozen_source.docx>" --inspect-only
```

**批量转换（只转换一次，不重复重头做）：**
```powershell
python scripts\one_click_convert.py --input "<frozen_source.docx>"
```

`--inspect-only` 只输出预检 JSON；正式转换后读取生成的 `READY_FOR_GPT_REVIEW.json`，单份输入选用 `documents[0].frozen_source` 和 `documents[0].working_docx`。先确认 READY 的冻结哈希与建图来源一致。**不得**从旧聊天推断路径或跳过诊断。仅有 AxMath 和正文文字、无 OfficeMath 时不运行本节批量转换/数量诊断。

**转换后唯一正常诊断：**
```powershell
python scripts\diagnose_after_conversion.py --source "<frozen_source>" --working "<working_docx>" --outdir "<review>"
```

读取 `NEXT_ACTION.json`。有异常时先[按诊断修复](#3-按诊断修复)。当其 `status=ready_for_strict_final_compare` 时，按[正文数学内容处理](BODY_SINGLE_CHARACTER_MATH.md)添加已登记的目标（如有），再[验收终稿](#4-公式映射与终稿验收)。正常诊断只使用 DOCX/XML 快筛和必要的少量 Word 证实；`--deep-geometry` 仅在真实视觉问题难以定位时显式使用。

该状态表示进入最终验收阶段；`NEXT_ACTION.json` 的建议文字可能仍指向会生成临时 PDF 的 `strict_final_compare.py`。默认只交 Word 时按[4.3 Word 页面视图](#43-默认只交-word不生成-pdf)验收，不照搬该 PDF 路线。

预检会检查冻结原稿可读性、OfficeMath/AxMath 数量、段落、Windows Word PID、AxMath.dotm、PowerShell、Python 依赖（psutil、pywin32、lxml、numpy、Pillow、PyMuPDF、omml2latex）。中文路径控制台编码错误不等于 DOCX 损坏。

**旧式公式预检与阻断**：预检额外输出所有 OLE 的 `ProgID`、所在 Word story/段落、异常对象清单；可单独运行 `python scripts/embedded_object_inventory.py "<docx>"` 定位。当 `state=blocked_unhandled_embedded_math` 时，禁止执行正式转换。按[旧式或未知公式对象](REPAIR_REFERENCE.md#旧式或未知公式对象)处理，通过新副本的预检后继续。

## 2. 官方批次与中断续跑

AxMath 2.7.0.58 的 `AMSMML2AM` **单次**约处理 64–66 个公式；这是插件内部机制，不去绕过。Skill 的总调用次数**没有 64 轮上限**：只要剩余 OfficeMath 大于零就继续，但每一轮必须有严格递减进度，否则停止。

- `WaitingConvert=1` 仅用作完成确认，不是调速开关；本机截图与已验证的正常批次暂停提示严格一致时，可关闭该任务所属弹窗。Office 命令冲突提示不得作为人工确认门槛：识别到属于当前转换任务的冲突提示时，先将提示文本和必要的窗口信息写入本轮日志，再自动关闭提示、恢复转换流程；不得保留弹窗并等待用户确认。若无法确认弹窗归属，不得盲目关闭其他程序窗口，按看门狗失败/超时策略结束本轮并报告原因，不得无限等待。视觉识别不匹配时继续按原看门狗规则失败关闭。
- 每批保存后原子写入 `<working.docx>.conversion-checkpoint.json`。源稿、工作稿的路径和 SHA-256、残余 OfficeMath 数及轮数一致时才续跑。检查点不匹配时保留进度并定位原因。
- 同一用户的转换互斥。Word/AxMath 每轮看门狗默认 1800 秒。高级 `run_skill.py` 支持 `--watchdog-seconds`（最短 60 秒）。它只操作 PID 与进程创建时间已证实属于任务的进程。
- 断点恢复既不重新覆盖工作副本，也不跳过事后完整诊断。

已有运行目录续跑（仅单份文档）：
```powershell
python scripts\one_click_convert.py --input "<frozen_source.docx>" --resume-run "<existing-run-dir>"
```

高级单文件续跑：`python scripts\run_skill.py --input "<frozen.docx>" --output "<partial-working.docx>" --resume`。其余内部 PowerShell/看门狗脚本由入口调用，不要手工并发运行。

### 精确重复公式复用（仅重复较多时）

原稿有至少 64 个 **XML 完全相同** 的重复 OfficeMath、且预检没有其他类型公式对象时，可先用 `python axmath.py cache-analyze --input "<original.docx>"` 只读计数。满足条件后，在新的目录执行：

```powershell
python axmath.py cache-prepare --input "<original.docx>" --outdir "<new-cache-workspace>"
python axmath.py convert --input "<new-cache-workspace>\prepared\<stem>_unique.docx"
python axmath.py cache-restore --manifest "<new-cache-workspace>\CACHE_MANIFEST.json" --ready "<unique-run>\READY_FOR_GPT_REVIEW.json" --output "<new-cache-workspace>\<stem>_AxMath-reused.docx"
```

`cache-prepare` 冻结原稿、用书签暂存重复公式位置；官方 `convert` 只转换每种原样公式的首个实例，仍按 AxMath 的 64–66 式批次保存与断点续跑；`cache-restore` 为重复位置复制**真实 AxMath OLE**及其预览，独立分配关系和对象 ID。它校验原稿/准备稿哈希、官方完整 checkpoint、公式总数、段落与非公式文本，然后生成新工作稿。中断时只对准备稿和其已有 run 使用 `axmath.py resume`，不得重头转换。任何准备、恢复或审计失败都保留现场，不能把缓存结果当成交付。

随后必须以 `CACHE_MANIFEST.json` 的 `frozen_source` 和 `cache-restore` 的 `working_docx` 运行原有 `axmath.py diagnose`；诊断、定向修复和第 4 节逐页验收标准**完全相同**。`cache-restore --raw` 只供与旧转换阶段公平比较，不作普通交付。重复不足 64 个、存在不支持的公式结构或用户要求原样逐式转换时，直接使用普通 `convert`。

## 3. 按诊断修复

从本次 `NEXT_ACTION.json` 的类别进入[排错手册](REPAIR_REFERENCE.md)，按照当前冻结来源和具体目标定向修复。每次修复写到新文件，修复后重新诊断并核对受影响部分。已有核对记录须与当前文件哈希一致。

## 4. 公式映射与终稿验收

### 4.1 将来源目标绑定到终稿

生成后填写 SOURCE_FINAL_FORMULA_MAP.json：

- source_formula：每个源对象记录一个或多个 final_ordinals；一源拆成多个终稿 OLE 合法。
- source_formula_visual / added_body_math：每个目标必须有 source_anchor、expected_tex 和 final_ordinals；added_body_math 还须填写来源准确的 source_text。
- final.path、final.sha256、final.axmath_count 必须对应最终候选 DOCX。
- 每个源公式都必须有归属；每个终稿 AxMath 对象必须且只能归属一个目标。新增对象、拆分对象不得漏记。
- 验收不再要求源公式总数与终稿 OLE 总数相等；由映射清单验证覆盖率，并按映射汇总核对结构、撇号、极限位置、运算符和对象数量。

### 4.2 完整导出并核对

诊断队列的关键问题处理完后，对最终候选做一次只读的 `-AllAxMath` 完整内部导出。空内容、控制字符或语义不符时回到[对应公式的语义修复](REPAIR_REFERENCE.md#e-内部公式和数学语义)。来源已有 AxMath 时，保留来源的完整内部导出供两种验收路径使用。

```powershell
powershell -File scripts\inspect_axmath_tex.ps1 -InputDocx "<final.docx>" -AllAxMath -OutputJson "<final-review>\FINAL_AXMATH_INTERNAL_TEX.json"
```

用下方符合交付要求的一条路径核对映射与页面。核实所有数学公式是可读、可编辑的 AxMath，没有残留 OfficeMath、旧式公式或未确认的 OLE。核对普通题号、来源标点、源文件哈希与本任务 Word 进程状态。修复时先复核受影响对象，再对交付候选做一次最终验收。

### 4.3 默认只交 Word，不生成 PDF

```powershell
python scripts\math_layout_contract.py validate --source "<映射中的冻结来源绝对路径>" --final "<final.docx>" --internal-audit "<final-review>\FINAL_AXMATH_INTERNAL_TEX.json" --formula-map "<final-review>\SOURCE_FINAL_FORMULA_MAP.json" --out "<final-review>\MATH_LAYOUT_VALIDATION.json"
```

来源已有 AxMath 时追加 `--source-internal-audit "<来源的完整内部导出.json>"`。若按 M2-B 拆行，先按[修复流程](REPAIR_REFERENCE.md#m2-b-按原有视觉行拆分)验证修复记录，并核对其成功状态及源稿、最终稿哈希；再追加 `--repair-ledger "<verified-ledger.json>"`。当前 `math_layout_contract.py validate` 只在报告中记录该路径，不会独立验证修复记录，应以修复流程和哈希核对结果为准。验证须为 `passed=true`。有 `added_body_math` 时按[正文数学内容验收](BODY_SINGLE_CHARACTER_MATH.md)运行一次 `body_math_text_contract.py`。

用真实 Word 页面视图按题号、正文和公式锚点对照原始资料，逐页检查公式、配图、图注和留白，必要时放大行内公式。可用 `snapshot_docx.py --profile geometry` 或 `audit_docx.py` 辅助结构核对。`strict_final_compare.py`、`axmath.py compare` 和 `snapshot_docx.py` 的 `full` 模式都会生成临时 PDF，这个分支不调用它们。按实际已验收的范围报告 Word 结果。

### 4.4 允许生成临时 PDF

当前任务明确要求 PDF 或允许生成临时 PDF，且内部 TeX 导出通过后，运行一次源稿与终稿比较。

```powershell
python scripts\strict_final_compare.py --source "<映射中的冻结来源绝对路径>" --final "<final.docx>" --outdir "<final-review>" --expected-source-sha256 "<映射中的 source.sha256>" --internal-audit "<final-review>\FINAL_AXMATH_INTERNAL_TEX.json" --formula-map "<final-review>\SOURCE_FINAL_FORMULA_MAP.json"
```

若按 `M2-B` 完成拆行，追加 `--repair-ledger "<verified-ledger.json>"`。编号选项按[运行选项](#5-产物与运行选项)在各阶段保持一致。
来源已含 AxMath 时追加 `--source-internal-audit "<来源的完整内部导出.json>"`。

最终比较必须重新打开 Word、逐页渲染源稿和结果、生成全部并排截图。**相同页码不等于相同内容**：公式重排可改变页数和页边界，必须按题号、正文短语、公式序号等内容锚点跨页追踪。GPT **实际查看源稿和结果稿每一页**，对小型行内公式放大或裁出足够清晰的局部视图；检查 AxMath 正文语义、撇号/集合符号、跨行、居中、边界、背景/边框、正文与分页差异，并在 `VISUAL_REVIEW.json` 写明跨页锚点和局部视图证据后：

```powershell
python scripts\finalize_visual_review.py --report "<final-review>\STRICT_FINAL_COMPARE.json" --review "<final-review>\VISUAL_REVIEW.json"
```

只有逐页验收完成并且 `acceptance_pass=true` 时，才报告 PDF 辅助比较通过。

比较命令已经执行映射和正文投影验证，无需再单独运行一遍 `math_layout_contract.py validate`。

## 5. 产物与运行选项

正常成功仅需 `SOURCE_STATE.json`（原稿预检和断点来源）、`READY_FOR_GPT_REVIEW.json`（**唯一转换交接状态**）、冻结源稿、可恢复转换工作稿、`.conversion-checkpoint.json`、`.skill-report.json` 和必要的 AxMath watcher 日志。

- 没有可替换编号时，`working_docx` **直接指向转换工作稿**，不复制整份含 OLE 的 DOCX。
- 转换及核查默认 `--numbering-scope preserve`，仅表示转换链本身不改编号，并不等于已满足排版要求。先在排版工作稿按 [NUMBERING_AND_OUTLINE.md](NUMBERING_AND_OUTLINE.md) 完成本次要求的逐小节编号，用英文半角普通文字并去掉编号后的空格，再冻结该稿进入转换链。`line-start` 只处理部分顿号，不能完成括号、列表物化或空格修复；`anywhere` 还可能改变 `第1、2项`，不得用它做全文替换。旧运行目录续跑前检查其原编号策略，所有阶段保持一致。
- 正常成功不写多份内容重复的运行结果、控制状态和日志 JSON；失败时保留诊断与恢复证据。旧运行目录中的历史文件不主动删除。
- 只有异常时才生成详细修复文件；无超宽公式不启动 Word 多行探针，无撇号风险不生成撇号审核表。
- 转换期间不做全量几何 COM 扫描；最终逐页查看需基于当前候选文件。仅在任务允许 PDF 时使用 PDF 渲染；旧 PDF 缓存不能冒充当前文件的验收证据。

工具位置与仓库自检见[维护指南](MAINTAINERS.md)。
