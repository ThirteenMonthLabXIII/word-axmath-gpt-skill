# AxMath 数学资料排版 Skill

将数学 PDF 或 DOCX 整理为含可编辑 AxMath 公式的 Word 资料，也可修订现有练习册的题号、标题、图和答题留白。

**[开始处理文档 · SKILL.md](SKILL.md)**　｜　**[遇到问题 · 排错手册](docs/REPAIR_REFERENCE.md)**

## 文件导航

### 排版规则

| 想确认什么 | 规则文件 |
|---|---|
| 用哪份稿，标题怎么起页，每页几题，留白和页数怎么验收 | [数学习题册排版标准](docs/MATH_LAYOUT_REFERENCE.md) |
| 题号怎么写，自动列表怎么解除，如何处理 Heading 折叠 | [题号与标题样式](docs/NUMBERING_AND_OUTLINE.md) |
| 正文缩进、四项分页设置、公式两侧空白、图和图号 | [Word 段落与题图规则](docs/LAYOUT_RULES.md) |

### 执行工作流

| 当前阶段 | 从这里走 |
|---|---|
| 从数学 PDF 得到 DOCX | [MinerU 识别、恢复与交接](docs/MINERU_API.md) |
| 冻结源稿、建公式清单、官方转换、断点续跑、最终验收 | [AxMath 转换与验收](docs/AXMATH_CONVERSION_WORKFLOW.md) |
| 把正文变量、数学数字或表达式变成可编辑公式 | [正文数学内容处理](docs/BODY_SINGLE_CHARACTER_MATH.md) |
| 在 Windows 使用命令行或让 Codex 发现 Skill | [本机运行与 CLI](docs/CODEX_DIRECT.md) |

### 排错与维护

| 需要什么 | 文件 |
|---|---|
| 缺图、标题错页、页数异常、Word 卡住或公式错误 | [按现象和诊断类别排查](docs/REPAIR_REFERENCE.md) |
| 工具在什么位置，如何做静态检查 | [工具目录](docs/MAINTAINERS.md#工具目录) · [维护验证](docs/MAINTAINERS.md#reproducible-verification) |
| 查看旧版本的实测记录和历史命令 | [历史技术背景](docs/TECHNICAL_BACKGROUND.md) · [变更记录](CHANGELOG.md) |

## 运行与维护

- [axmath.py](axmath.py) 是本机命令行入口。[scripts/](scripts/) 保存转换、诊断及检查工具，例如 [转换后诊断](scripts/diagnose_after_conversion.py)。
- 实际生成和验收需要本机安装 Microsoft Word 和 AxMath。Python 依赖见 [requirements.txt](requirements.txt)。
- [贡献指南](CONTRIBUTING.md) · [文档与凭据安全](SECURITY.md) · [MIT 许可证](LICENSE)
