# Maintenance and evidence guide / 维护与验收证据

This document helps users and external maintainers reproduce the claims of the **word-axmath-gpt-skill** repository. It is not evidence of external user counts or a claim that conversion is fully automatic in every document.

## What is maintained

This repository provides a Windows-oriented local workflow that converts Microsoft Word native OfficeMath/OMML into editable AxMath OLE and then audits formula identity, structure, content and layout. The maintained code consists of the CLI `axmath.py`, scripts for conversion and fault classification, hash-bound frozen-source checkpoints, guarded local repairs, post-conversion diagnostics, and regression tests.

The central contract is deliberately conservative:

1. Freeze the source rather than editing it in place.
2. Perform the official conversion once; resume from a checkpoint instead of repeating it.
3. Diagnose via `NEXT_ACTION.json` and only apply the documented repair for the actual failure class.
4. Review internal formula content and all affected pages before final acceptance.

Read [SKILL.md](../SKILL.md) before processing a document. [README.md](../README.md) indexes the rules and workflows. [CODEX_DIRECT.md](CODEX_DIRECT.md) lists the CLI commands.

## 工具目录

| 工具位置 | 用途 | 操作说明 |
|---|---|---|
| [axmath.py](../axmath.py) | 本机 CLI | [Windows 命令速查](CODEX_DIRECT.md#命令速查) |
| [mineru_api.py](../scripts/mineru_api.py) | PDF 识别、恢复与 DOCX 交接 | [MinerU 指南](MINERU_API.md) |
| [one_click_convert.py](../scripts/one_click_convert.py)、[run_skill.py](../scripts/run_skill.py)、[convert_officemath_to_axmath.ps1](../scripts/convert_officemath_to_axmath.ps1) | 预检和官方转换，以及入口调用的底层工具 | [AxMath 转换工作流](AXMATH_CONVERSION_WORKFLOW.md) |
| [body_math.py](../scripts/body_math.py)、[body_math_text_contract.py](../scripts/body_math_text_contract.py) | 正文数学目标的定位、生成与核对 | [正文数学内容处理](BODY_SINGLE_CHARACTER_MATH.md) |
| [inspect_word_pagination.ps1](../scripts/inspect_word_pagination.ps1)、[inspect_question_numbering.py](../scripts/inspect_question_numbering.py)、[inspect_layout_rules.py](../scripts/inspect_layout_rules.py) | Word 分页、编号及段落结构的只读检查 | [排版检查](LAYOUT_RULES.md#五首轮门槛和验收) |
| [diagnose_after_conversion.py](../scripts/diagnose_after_conversion.py)、[scripts/](../scripts/) 内的 `repair_*` 和 `validate_local_*` | 诊断后按实际异常调用对应的定向修复与复核工具 | [排错手册](REPAIR_REFERENCE.md) |
| [inspect_axmath_tex.ps1](../scripts/inspect_axmath_tex.ps1)、[math_layout_contract.py](../scripts/math_layout_contract.py)、[strict_final_compare.py](../scripts/strict_final_compare.py)、[finalize_visual_review.py](../scripts/finalize_visual_review.py) | 公式映射、内部导出、最终比较与验收记录 | [AxMath 转换与验收](AXMATH_CONVERSION_WORKFLOW.md) |
| [repo_selfcheck.py](../scripts/repo_selfcheck.py)、[scripts/](../scripts/) 内的 `test_*.py` 和 [assets/](../scripts/assets/) | 仓库静态检查、回归测试及批次弹窗参考图 | [维护验证](#reproducible-verification) |

## Reproducible verification

Windows, Python 3.11 and `requirements.txt` dependencies are used for static checks. To inspect the test suite without launching Office:

```powershell
python -m pip install -r requirements.txt
python scripts/repo_selfcheck.py
python -m compileall -q scripts
python scripts/test_legacy_ole_gate.py
python scripts/test_internal_content_gate.py
python -m unittest discover -s scripts -p "test_axmath_cli.py" -v
```

The complete no-Office CI checks, including PowerShell script parsing, are in [repository-static-check.yml](../.github/workflows/repository-static-check.yml). **A passing CI run is not a successful real Word/AxMath conversion or visual acceptance.** Production use requires a licensed Word and AxMath installation in an interactive Windows session and a page-by-page review.

## Honest limitations

- Word and AxMath proprietary applications, their license keys, and third-party plug-ins are **not** included or licensed by this repository.
- Real conversion timing and visual fidelity depend on the input DOCX, Office/AxMath versions and Windows state. Synthetic checks do not validate customer files.
- No audited third-party user counts, download figures, broad community adoption or external endorsements are asserted.
- Distinguish runnable tests from manually inspected outputs; report negative cases and unresolved classes honestly.

## Maintainership workflow

Issues should contain a reproducible synthetic example (never private source documents), environment information, and a diagnostic report with secret values removed. For PRs, preserve frozen-source hashing, non-overwrite guarantees, and explicit human/agent-reviewed acceptance gates. See [CONTRIBUTING.md](../CONTRIBUTING.md) and the repository's Git history and CI run records for verifiable activity.
