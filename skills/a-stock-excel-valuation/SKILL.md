---
name: a-stock-excel-valuation
description: Generate A-share valuation Excel workbooks from a user-edited template using disclosure-date PE/PS backtesting, total-share capital, public financial statements, Tonghuashun forecasts, target-price scenarios, PEG, and red-font change marking. Use when the user asks to analyze an A-share stock with the established investment-analysis Excel strategy or to create/update a stock analysis workbook.
---

# A股估值 Excel 分析

## What This Skill Does

Use this skill to generate an A-share stock analysis workbook from a user-edited Excel template. The workflow fetches public market/financial data, fills `月度数据` and `季度财报`, and updates `结论分析` using the final agreed strategy.

Core rules:

- Use unadjusted close (`fqt=0`) as of the close-date row.
- Use **total share capital** for every share-capital field, not float shares.
- Match share capital by each row's close date using Tonghuashun F10 `A股历次股本变动`; never backfill historical rows with current share capital.
- PE/PS TTM uses total market capitalization and the latest public financial reports available by disclosure date.
- Mark all cells changed by the generator with red font.
- Preserve the user's formula/layout template whenever possible; locate sheets by name, not fixed XML sheet number.

## Required Local Scripts

Bundled scripts:

- `scripts/build-stock-data.js`: fetches Eastmoney/Tonghuashun data and writes JSON.
- `scripts/write-stock-workbook.ps1`: copies a template workbook and writes the analysis.
- `scripts/set-workbook-recalc.ps1`: sets workbook recalculation flags.

Run from the project workspace containing the target Excel files. On Windows PowerShell, use UTF-8 capable scripts as bundled here.

## Standard Workflow

1. Identify stock parameters:
   - `CODE`: six-digit stock code, e.g. `300442`.
   - `EAST_CODE`: exchange-prefixed code for Eastmoney, e.g. `SZ300442` or `SH600000`.
   - `SECUCODE`: e.g. `300442.SZ`.
   - `SECI`: Eastmoney secid, `0.xxxxxx` for Shenzhen and `1.xxxxxx` for Shanghai.
   - `THS_CODE`: six-digit code for Tonghuashun.
   - `COMPANY`: Chinese company name.

2. Generate data JSON:

```powershell
$env:CODE='300442'
$env:EAST_CODE='SZ300442'
$env:SECUCODE='300442.SZ'
$env:SECI='0.300442'
$env:THS_CODE='300442'
$env:COMPANY='润泽科技'
$env:OUT='tools/runze-data.json'
node .\skills\a-stock-excel-valuation\scripts\build-stock-data.js
```

3. Generate workbook from the user-approved template:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\skills\a-stock-excel-valuation\scripts\write-stock-workbook.ps1 `
  -Source "C:\Users\Administrator\Desktop\投资分析\润泽科技分析_披露日PE回测修正版2.xlsx" `
  -Data "C:\Users\Administrator\Desktop\投资分析\tools\runze-data.json" `
  -Target "C:\Users\Administrator\Desktop\投资分析\润泽科技分析_披露日PE回测终版.xlsx" `
  -CompanyName "润泽科技"
```

4. Set recalculation:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\skills\a-stock-excel-valuation\scripts\set-workbook-recalc.ps1 `
  -Path "C:\Users\Administrator\Desktop\投资分析\润泽科技分析_披露日PE回测终版.xlsx"
```

## Workbook Rules

Expected sheets:

- `月度数据`
- `季度财报`
- `图表`
- `结论分析`

Remove extra `Sheet1` if present. Keep `图表`.

`月度数据`:

- D column: total shares matched by close date.
- E column: `D*C`, total market capitalization.
- Q-X: PE TTM, PE mean/std/high/low/percentile.
- Y-AF: PS TTM, PS mean/std/high/low/percentile.
- Include both `±1σ` and `±0.5σ` values.

`季度财报`:

- D column: total shares matched by quarter close date.
- E column: `D*C`.
- P-W: quarterly PE TTM scenario fields.
- X-AE: quarterly PS TTM scenario fields.

`结论分析`:

- B5 must be `总股本（亿股）`.
- Target prices divide by `$B$5`.
- PE scenarios use six rows: `-1σ`, `-0.5σ`, mean, `+0.5σ`, `+1σ`, `2倍低值`.
- PS scenarios use the same six-row pattern.
- G/H sensitivity formulas must be formulas, not cached values only.
- PEG uses institutional forecast net-profit growth; revenue growth is auxiliary and must not be described as standard PEG.

## Validation Checklist

Before final response, inspect the generated xlsx directly:

- Workbook contains only `月度数据`, `季度财报`, `图表`, `结论分析`.
- `月度数据!D2` equals current total shares, and historical D rows match historical share-capital dates.
- `结论分析!B5` equals current total shares.
- `月度数据!E2 = D2*C2`; `季度财报!E2 = D2*C2`.
- `结论分析` target price cache satisfies `D = C/B5`.
- H-column sensitivity cells in all scenario rows contain formulas.
- Open/recalc flags are set.

## Important Defaults

- Generate a new workbook rather than overwriting a user-edited template unless the user explicitly asks to overwrite.
- If public-source network calls fail due to sandboxing, request escalation and explain the need to access Eastmoney/Tonghuashun public data.
- Do not write the generated workbook into the skill; keep workbooks in the project workspace.
