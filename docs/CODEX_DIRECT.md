# Windows 本机运行与 CLI

处理文件先读 [SKILL.md](../SKILL.md)。PDF 的识别渠道与交接见 [MinerU 指南](MINERU_API.md)。在支持 Word COM 的 Windows 用户会话中运行转换，使用本机终端、Python、PowerShell、Microsoft Word 和 AxMath。Codex 使用本机能力，后台任务仅操作已确认属于任务的 Word 进程。

## 启动前

- 十三月电脑的仓库位于 `D:\CHATGPT\skills\word-axmath-gpt-skill`，Python 优先使用 `D:\我的python\python3.12\python.exe`。
- 清欢电脑的仓库位于 `D:\work\axmath\word-axmath-gpt-skill`。
- 从仓库根目录运行 `python axmath.py --help`，或使用 `axmath.py` 的绝对路径。子命令也支持 `--help`，输入路径可以包含空格和中文。缺少依赖时按 [requirements.txt](../requirements.txt) 安装。
- 现有断点、隔离进程、只交 Word 等限制以 [转换工作流](AXMATH_CONVERSION_WORKFLOW.md) 为准。纳入公式清单的来源、工作稿和哈希以本次生成的文件为准。

## 命令速查

[axmath.py](../axmath.py) 封装现有工具。具体参数、顺序和交接字段按 [转换工作流](AXMATH_CONVERSION_WORKFLOW.md) 执行。

| `python axmath.py` 子命令 | 用途与底层工具 |
|---|---|
| `inspect` / `convert` / `resume` | [one_click_convert.py](../scripts/one_click_convert.py) 的预检、正式转换与续跑。 |
| `status --path "<运行目录或复核目录>"` | 只读摘要 `READY_FOR_GPT_REVIEW.json`、`NEXT_ACTION.json` 等现场状态。 |
| `diagnose` | [diagnose_after_conversion.py](../scripts/diagnose_after_conversion.py) 进行转换后诊断。 |
| `compare` / `finalize` | [strict_final_compare.py](../scripts/strict_final_compare.py) 与 [finalize_visual_review.py](../scripts/finalize_visual_review.py)。仅在允许生成临时 PDF 时使用这条验收路径。 |
| `cache-analyze` / `cache-prepare` / `cache-restore` | [完全相同的重复公式复用](AXMATH_CONVERSION_WORKFLOW.md#精确重复公式复用仅重复较多时)。实际公式仍通过官方宏生成。 |

## Codex 自动发现

可在任务指令中直接写出 `SKILL.md` 的绝对路径。需要自动发现时，用目录联接指向权威仓库。以下是十三月电脑的设置示例，已有目标目录时保留它。

```powershell
$skillRepository = "D:\CHATGPT\skills\word-axmath-gpt-skill"
$skillJunction = Join-Path $HOME ".agents\skills\word-axmath-conversion"
New-Item -ItemType Directory -Force -Path (Split-Path $skillJunction) | Out-Null
if (-not (Test-Path -LiteralPath $skillJunction)) {
    New-Item -ItemType Junction -Path $skillJunction -Target $skillRepository | Out-Null
}
```

新联接可能需在新会话中才能发现。它通过本机文件系统指向同一份 Skill。
