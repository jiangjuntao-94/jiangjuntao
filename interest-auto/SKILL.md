---
name: interest-auto
description: Auto-fill monthly interest formulas in Chinese Excel workbooks for media financing cost and fund income sheets. Use when asked to run interest_auto, fill monthly financing cost, fill monthly fund income, or update workbooks with sheets such as "传媒2026年每月融资成本明细" and "传媒2026年每月资金收益明细" based on the AB1 judgment date.
---

# Interest Auto

## Workflow

Use this skill for Chinese monthly interest workbooks that split annual financing cost or fund income into month columns according to a judgment date in `AB1`.

1. Use the Spreadsheets skill and `load_workspace_dependencies` to get the bundled Node.js executable and node modules path.
2. Create or reuse a writable run directory inside the workspace, such as `F:\codex\.codex_spreadsheet_work\interest_auto_run`.
3. Run `scripts/fill_interest_auto.mjs` with the bundled Node.js executable.
4. Verify the reported target columns and updated row counts. Render or inspect the edited sheets before final delivery.
5. Save the final `.xlsx` to a user-visible workspace output directory. If Node can only write inside the run directory, export there first and copy the finished file with PowerShell.

## Script

Run the bundled script with:

```powershell
& '<bundled-node.exe>' '<skill-dir>\scripts\fill_interest_auto.mjs' `
  --input '<workbook.xlsx>' `
  --node-modules '<bundled-node-modules>' `
  --output '<run-dir>\output.xlsx'
```

Optional flags:

- `--sheets cost,income`: limit processing to financing cost, fund income, or both. Default is both.
- `--max-rows 1000`: scan this many rows from each matching sheet.
- `--dry-run`: report rows and formulas without exporting.

## Sheet Logic

For `传媒2026年每月融资成本明细`:

- Judgment date: `AB1`.
- Month columns: `L:W` for January to December.
- Fill the column matching the month in `AB1`.
- Only update rows where `A`, `B`, `C`, `D`, and `E` all have content.
- Formula pattern: `D列发行总额 * E列票+费利率 * 当前月覆盖天数 / 365`.
- Coverage uses `B列起始日` and `C列到期日`.

For `传媒2026年每月资金收益明细`:

- Judgment date: `AB1`.
- Month columns: `O:Z` for January to December.
- Fill the column matching the month in `AB1`.
- Only update rows where `A`, `D`, `F`, `G`, and `H` all have content.
- Formula pattern: `D列购买金额（万元） * H列利率 * 当前月覆盖天数 / 365 * 10000`.
- Coverage uses `F列起息日` and `G列到期日`.

The generated formulas use the month column position and `YEAR($AB$1)`, so they remain consistent with the workbook's month layout. They avoid `DATEDIF` because some spreadsheet runtimes may surface it as `#NAME?`.

## Verification

After running the script, inspect the reported target columns:

- Financing cost with `AB1` in April should update column `O`.
- Fund income with `AB1` in April should update column `R`.

Scan the target column for `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, and `#N/A`. Existing unrelated errors in other columns or sheets should be reported but not silently "fixed" unless the user asks for that.
