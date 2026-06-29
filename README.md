# Invoice Verify Codex Skill

English first, Chinese supplementary. This repository contains a portable Codex skill for legally held Chinese VAT invoice PDF/OFD files.

中文：本仓库是可复用的 Codex skill，用于合法持有的中国增值税发票 PDF/OFD 批量解析、查验和留痕。

## What It Does

- Parse invoice fields from PDF/OFD files.
- Generate `发票信息.xlsx`.
- Verify invoices on the National VAT Invoice Verification Platform.
- Save complete `发票详情` result screenshots.
- Generate `发票查验记录.xlsx`.
- Resume interrupted batches and retry failed invoices with low attempt counts.

## Install For Codex

Copy or clone this folder to:

```text
$CODEX_HOME/skills/invoice-verify/
```

Then invoke:

```text
$invoice-verify
```

The canonical agent instructions are in [`SKILL.md`](SKILL.md). Scripts live in [`scripts/`](scripts/).

## Minimal Run

```powershell
$PROJECT_ROOT = "C:\Users\Lehe\Desktop\invoice-project"
$SCRIPTS = "$env:USERPROFILE\.codex\skills\invoice-verify\scripts"
$PY = "C:\Users\Lehe\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"
$env:INVOICE_VERIFY_PROJECT_ROOT = $PROJECT_ROOT
$env:PYTHONUTF8 = "1"

& $PY "$SCRIPTS\..\setup.py" --check
& $PY "$SCRIPTS\run_all.py" --all --workers 1 --min-delay 2 --max-delay 4
```

The project root must contain `发票文件/`.

## Repository Hygiene

Do not commit private invoice files or generated outputs. `.gitignore` excludes common project data such as `发票文件/`, `查验截图/`, `_batches/`, `查验进度.json`, and generated Excel workbooks.
