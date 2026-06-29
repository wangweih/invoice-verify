---
name: invoice-verify
description: "Use when Codex needs to batch process legally held Chinese VAT invoice PDF/OFD files: parse invoice fields, generate invoice information Excel files, verify invoices on the National VAT Invoice Verification Platform, save complete result screenshots, resume interrupted runs, retry failed invoices with low attempt counts, and clean failed screenshots. 中文：用于批量解析、查验并留痕合法持有的中国增值税发票。"
---

# Invoice Verify

## Purpose / 用途

Use this skill to process a project folder containing Chinese VAT invoice PDF/OFD files. It extracts invoice fields, builds Excel workbooks, verifies each invoice on the National VAT Invoice Verification Platform, saves complete "Invoice Details" result screenshots, and creates an audit-ready verification record.

中文：本 skill 用于批量处理中国增值税发票 PDF/OFD，完成票面解析、Excel 汇总、全国增值税发票查验平台查验、完整结果截图和查验记录表生成。

## Compliance Boundary / 合规边界

Use only for invoices legally held by the user or the user's organization. The official platform may limit each invoice to five verification attempts per day. Prefer resume, targeted retries, and single-invoice reruns to avoid wasting attempts.

中文：仅用于本人或本单位合法持有发票的自查核对。平台可能限制每张发票每日最多查验 5 次，执行时必须优先使用断点续查、低频重试和单票定向重跑。

## Project Layout / 项目目录

Always set the project root explicitly. Do not rely on the current working directory.

```powershell
$PROJECT_ROOT = "C:\Users\Lehe\Desktop\invoice-project"
$SCRIPTS = "$env:USERPROFILE\.codex\skills\invoice-verify\scripts"
$PY = "C:\Users\Lehe\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"
$env:INVOICE_VERIFY_PROJECT_ROOT = $PROJECT_ROOT
$env:PYTHONUTF8 = "1"
```

The project root must contain an invoice input folder named `发票文件`.

```text
invoice-project/
  发票文件/
    invoice-1.pdf
    invoice-2.ofd
```

If the user placed PDF/OFD files directly in the project root, create `发票文件` and copy the originals into it. Do not move or delete the user's source files.

```powershell
$invoiceDir = Join-Path $PROJECT_ROOT "发票文件"
New-Item -ItemType Directory -Force -Path $invoiceDir | Out-Null
Get-ChildItem -LiteralPath $PROJECT_ROOT -File |
  Where-Object { $_.Extension -match '^(?i)\.(pdf|ofd)$' } |
  ForEach-Object { Copy-Item -LiteralPath $_.FullName -Destination (Join-Path $invoiceDir $_.Name) -Force }
```

## Setup / 依赖准备

Run the dependency check before the first use or whenever the runtime changes.

```powershell
& $PY "$SCRIPTS\..\setup.py" --check
```

Install missing dependencies and Playwright Chromium when needed.

```powershell
& $PY "$SCRIPTS\..\setup.py"
```

Core Python dependencies are `playwright`, `pdfplumber`, `pikepdf`, `openpyxl`, `ddddocr`, and `lxml`. `pypdf` is optional but recommended for embedded XML fallback parsing.

## Standard Workflow / 标准流程

For small or normal batches, run the full pipeline with one worker first.

```powershell
& $PY "$SCRIPTS\..\setup.py" --check
& $PY "$SCRIPTS\run_all.py" --all --workers 1 --min-delay 2 --max-delay 4
```

What `--all` does:

1. Extract invoice fields into `_batches/parsed.json`.
2. Generate or refresh `发票信息.xlsx`.
3. Verify invoices on the official platform with resume enabled.
4. Clean failed screenshots for invoices that finally succeeded.
5. Refresh `发票查验记录.xlsx`.

If you need step-by-step control:

```powershell
& $PY "$SCRIPTS\run_all.py" --step extract
& $PY "$SCRIPTS\run_all.py" --step excel
& $PY "$SCRIPTS\run_all.py" --step verify --resume --workers 1 --min-delay 2 --max-delay 4
& $PY "$SCRIPTS\run_all.py" --step cleanup
& $PY "$SCRIPTS\verification_record.py"
```

After extraction, inspect the summary. If all files are marked manual/error, fix parsing before platform verification.

中文：解析阶段如果显示“成功 0，需人工/失败 N”，先修复解析，不要进入平台查验。

## Large Batch and Stuck Run Recovery / 大批量与卡顿恢复

The official platform can stall after several consecutive invoices in the same browser session. If progress stops for more than about three minutes and `查验进度.json` does not update, stop the current verification process and continue with single-invoice fresh-browser retries.

```powershell
# Preview remaining non-success invoices without touching the platform.
& $PY "$SCRIPTS\run_pending_singles.py" --dry-run

# Retry each remaining invoice in an independent process/browser.
& $PY "$SCRIPTS\run_pending_singles.py" --timeout 180 --max-attempts 2 --min-delay 2 --max-delay 4
```

For one known problematic invoice, use a targeted rerun:

```powershell
& $PY "$SCRIPTS\verify.py" --single 26447000001091743332 --debug
```

`--single` updates `查验进度.json`, `发票信息.xlsx`, and `发票查验记录.xlsx`.

## Output Files / 输出文件

The pipeline writes all outputs under the project root:

- `发票信息.xlsx`: parsed invoice fields, verification status, screenshot file name, and notes.
- `发票查验记录.xlsx`: audit workbook with `查验汇总` and `查验明细` sheets.
- `查验截图/发票号码_YYMMDD.jpg`: successful verification result screenshots.
- `查验截图/_failed/`: diagnostic screenshots for failed attempts; successful reruns clean matching failed screenshots.
- `查验进度.json`: resumable verification state.
- `_batches/parsed.json`: cached parsing results.

Do not commit project outputs or invoice files to GitHub unless the user explicitly asks and confirms privacy requirements.

中文：默认不要上传发票原件、截图、Excel 结果或进度文件到 GitHub。

## Screenshot Acceptance / 截图验收

A successful screenshot must be a complete capture of the visible `发票详情` result dialog. It must not be the platform home page, the input form page, a CAPTCHA error page, or a viewport-only short screenshot.

Acceptance rules:

- Width is normally `1600`.
- Long list invoices usually produce screenshots taller than `1800` pixels.
- Simple single-page result dialogs can be complete at about `1300-1800` pixels high, for example `1600x1348`.
- The image must include the result dialog title `发票详情`, verification count/time, invoice body, line items when present, bottom red notice, and close button.
- `发票查验记录.xlsx` column `截图完整性` must be `长截图`.

Implementation notes:

- `screenshot.py` expands the visible result dialog's internal scroll containers before full-page capture.
- Do not rely only on Playwright `page.screenshot(full_page=True)`, because the page itself may not scroll while the dialog body does.
- `utils.screenshot_completeness(width, height)` is the shared local heuristic used by both `verification_record.py` and `acceptance_check.py`.

中文：高度不是唯一标准。旧式错误短图通常约 `1600x1052`；简单单页完整弹窗可能约 `1600x1348`。

## Success Criteria / 成功判定

Verification succeeds only when all of these are true:

- A visible result dialog exists.
- Dialog text contains `发票详情`.
- Dialog text contains `发票号码`.
- Dialog text contains the current invoice number.

Do not treat normal page text such as `查验结果说明`, `发票查验说明`, or `验证码错误` as a successful result. CAPTCHA error pages must go through retry/failure handling and can only be saved under `_failed/`.

## Hardened Lessons / 已固化问题

- Some fully digital invoice PDFs show empty labels near `发票号码` and `开票日期`; real values can appear near the national supervision stamp and tax bureau text. `extract_invoice.py` includes fallback parsing, covered by `tests/test_extract_text_fallback.py`.
- Buyer/seller names can appear on the line after `购买方/销售方`, followed by taxpayer IDs. If parsed results contain label fragments such as `售/方`, fix parsing before rebuilding Excel.
- A single CAPTCHA failure or timeout does not prove an invoice is invalid. Retry with low attempt counts, then clean matching `_failed` screenshots after success.
- PowerShell 5 can mangle Chinese property names when reading BOM/UTF-8 text in ad hoc scripts. Prefer the bundled Python scripts for cross-project orchestration.
- Complete single-page result screenshots can be around `1600x1348`; do not rerun solely because the height is below `1800`.

## Efficient Review Flow / 高效复查流程

When the user reports incomplete screenshots, wrong pages, or specific problem invoices:

1. Inspect the reported screenshot and any reference image first.
2. Check image dimensions with PIL; old viewport-only bad captures are often around `1600x1052`.
3. Use `utils.screenshot_completeness()` and visible content to decide whether the screenshot is complete.
4. Rerun only the affected invoice with `verify.py --single 发票号码 --debug`.
5. Refresh `发票查验记录.xlsx` with `verification_record.py`.
6. Confirm `_failed/` has no leftover failed screenshots for invoices that are now successful.

## Final Validation / 完成前检查

Before handoff, run:

```powershell
& $PY -m compileall "$SCRIPTS\utils.py" "$SCRIPTS\verify.py" "$SCRIPTS\screenshot.py" "$SCRIPTS\verification_record.py" "$SCRIPTS\run_all.py" "$SCRIPTS\extract_invoice.py" "$SCRIPTS\run_pending_singles.py" "$SCRIPTS\acceptance_check.py"
& $PY "$SCRIPTS\verification_record.py"
& $PY "$SCRIPTS\acceptance_check.py"
```

Expected `acceptance_check.py` success indicators:

- `PARSED_ROWS` equals the batch invoice count.
- `SUCCESS` equals the batch invoice count.
- `FAILED` is `0`.
- `SCREENSHOT_JPG` equals the batch invoice count.
- `FAILED_JPG` is `0`.
- `SMALL_SCREENSHOTS` is `0`.
- `INFO_ROWS`, `INFO_SUCCESS`, `RECORD_ROWS`, `RECORD_SUCCESS`, and `LONG_SCREENSHOTS` equal the batch invoice count.
- The final line is `CHECK_OK`.

If `SMALL_SCREENSHOTS` is not `0` or `LONG_SCREENSHOTS` is below the batch invoice count, first confirm whether the image is truly incomplete. Rerun only affected invoices.

## Repository Compatibility / 仓库与其他 Agent 兼容

For Codex, install or copy this folder as:

```text
$CODEX_HOME/skills/invoice-verify/
```

For other agent skill systems, use `SKILL.md` as the canonical instruction file and treat `scripts/` as executable resources. The skill is designed so that another agent can reproduce the workflow by:

1. Reading `SKILL.md`.
2. Setting `INVOICE_VERIFY_PROJECT_ROOT`.
3. Running `setup.py --check`.
4. Running the standard pipeline.
5. Running final validation.

Do not include private invoice files, generated Excel files, screenshots, `_batches/`, or `查验进度.json` in reusable skill repositories.

## Bundled Files / 文件清单

```text
SKILL.md                         Canonical Codex skill instructions
setup.py                         Dependency check/install helper
agents/openai.yaml               Codex UI metadata
references/field_mapping.md      Invoice type to verification-field mapping
scripts/utils.py                 Paths, progress, dates, amounts, screenshot names
scripts/extract_invoice.py       PDF/OFD invoice parser
scripts/build_excel.py           Generate/update 发票信息.xlsx
scripts/verification_record.py   Generate/update 发票查验记录.xlsx
scripts/captcha.py               CAPTCHA screenshot, refresh, OCR, Chinese-result filter
scripts/verify.py                Platform verification, success checks, status write-back
scripts/screenshot.py            Complete result-dialog screenshots and failed screenshots
scripts/split_batches.py         Batch splitting by worker count
scripts/run_all.py               Full pipeline orchestrator
scripts/run_pending_singles.py   Fresh-browser single-invoice retry runner
scripts/acceptance_check.py      Final handoff checks
tests/test_extract_text_fallback.py
tests/test_screenshot_completeness.py
```
