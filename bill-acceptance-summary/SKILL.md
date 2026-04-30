---
name: bill-acceptance-summary
description: Use this skill when the user needs to process Chinese commercial/bank acceptance bill Excel files, especially files with columns such as 票据金额, 出票日期, 票据到期日, 出票人全称, 承兑人银行, and wants an output workbook that preserves the original detail sheet while adding a dynamic summary sheet by issuer and acceptor bank with outstanding amount and current-year issued amount.
---

# Bill Acceptance Summary

Use this skill to turn an acceptance-bill detail workbook into a two-sheet Excel file:

- `Sheet1`: original detail data preserved
- `汇总`: summary by `出票人全称 + 承兑人银行`

The summary has:

1. `出票人全称`
2. `承兑人银行`
3. `存续金额`
4. `本年开票金额`
5. `判断条件`

Default judgment cells:

- `汇总!E2`: current-year issued amount year, default `2026`
- `汇总!E3`: outstanding cutoff date, default `2026-04-30`

The amount columns contain formulas so users can change `E2` or `E3` and recalculate.

## Workflow

1. Locate the source `.xlsx`, usually in the user-provided `input` folder.
2. Ask for or infer the output folder. Request write permission if it is outside the workspace.
3. Extract the workbook into a temporary workspace folder with PowerShell `System.IO.Compression.ZipFile`.
4. Run `scripts/build_summary_workbook.js <extracted-xlsx-dir>`.
5. Repack the extracted folder into a standard ZIP-based `.xlsx`.
6. Write the result to the requested output folder.
7. Validate the final workbook:
   - file header starts with `50 4B 03 04`
   - contains `xl/worksheets/sheet1.xml` and `xl/worksheets/sheet2.xml`
   - `sheet2.xml` parses as XML
   - summary formulas include `SUMPRODUCT`
   - nonzero formula caches exist for normal data

## Expected Input Schema

The bundled script assumes the source workbook's first sheet has the same column layout as the exported `应付票据查看` file:

- `G`: 票据(包)金额
- `H`: 出票日期
- `I`: 票据到期日
- `J`: 出票人全称
- `O`: 承兑人银行

If the user's workbook has different columns, inspect row 1 and patch the `idx` map in the script before running.

## Commands

Use PowerShell to extract:

```powershell
$src = 'D:\工作\codex\input\source.xlsx'
$work = Join-Path (Get-Location) ('workbook_' + (Get-Date -Format 'HHmmss'))
New-Item -ItemType Directory -Path $work | Out-Null
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::ExtractToDirectory($src, $work)
```

Run the builder from the skill directory:

```powershell
node C:\Users\Administrator\.codex\skills\bill-acceptance-summary\scripts\build_summary_workbook.js $work
```

Repack as a valid `.xlsx`:

```powershell
$out = 'D:\工作\codex\output\出票人承兑银行汇总_含明细_可调条件.xlsx'
if (Test-Path -LiteralPath $out) { Remove-Item -LiteralPath $out -Force }
$zip = [System.IO.Compression.ZipFile]::Open($out, [System.IO.Compression.ZipArchiveMode]::Create)
try {
  Get-ChildItem -LiteralPath $work -Recurse -File | ForEach-Object {
    $rel = $_.FullName.Substring($work.Length).TrimStart([char]92).Replace([char]92, [char]47)
    [System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $_.FullName, $rel, [System.IO.Compression.CompressionLevel]::Optimal) | Out-Null
  }
} finally {
  if ($zip) { $zip.Dispose() }
}
```

## Important Notes

- Do not use `tar -a -cf` for `.xlsx`; it can create a TAR file with an `.xlsx` extension.
- The source dates may be text values. The script uses `SUMPRODUCT` and coerces text dates inside formulas.
- `汇总!E3` is written as a real Excel date serial, not a text date.
- If Excel still shows stale values, tell the user to press `Ctrl + Alt + F9` or enable automatic calculation.
