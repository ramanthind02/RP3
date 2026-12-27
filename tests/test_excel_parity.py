"""Live Excel Smoke Audit, 5-Regime Golden Parity, and Adversarial Edge-Case Harness.

Runs read-only smoke checks on RP3.xlsx and executes all mutating parity + adversarial tests
inside an isolated hidden Excel COM instance against a temporary clone (%TEMP%\\RP3_verify_clone.xlsx)
so the user's open RP3.xlsx is never modified or disturbed.

Usage:
    python tests/test_excel_parity.py               # Run full audit & verify parity
    python tests/test_excel_parity.py --write-golden # Also write/refresh tests/golden_baselines.json
"""

from __future__ import annotations

import argparse
import json
import math
import subprocess
import sys
import tempfile
from dataclasses import asdict
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
WORKBOOK = ROOT / "RP3.xlsx"
GOLDEN_PATH = ROOT / "tests" / "golden_baselines.json"
sys.path.insert(0, str(ROOT / "tools"))

import rp3_replica as rp3  # noqa: E402


REGIMES: list[tuple[str, rp3.RP3Config]] = [
    ("regime_1_active_baseline", rp3.RP3Config()),
    (
        "regime_2_zero_comm_fractional_daily_comp",
        rp3.RP3Config(
            rebalance="Daily",
            compound=True,
            comm_per_share=0.0,
            min_comm=0.0,
            max_comm_pct=0.0,
            slippage_bps=2.0,
            fractional_shares=True,
            order_type="Market Near Close",
        ),
    ),
    (
        "regime_3_margin_6pct_borrow_weekly_comp",
        rp3.RP3Config(
            rebalance="Weekly",
            trade_buffer=0.05,
            compound=True,
            account_type="Margin",
            max_leverage=2.0,
            margin_rate=0.06,
            slippage_bps=1.0,
        ),
    ),
    (
        "regime_4_flat_5usd_mintrade500_cashyield",
        rp3.RP3Config(
            comm_per_share=0.0,
            min_comm=5.0,
            max_comm_pct=1.0,
            min_trade_usd=500.0,
            cash_rate=0.03,
            slippage_bps=2.0,
            order_type="Limit Near Close",
        ),
    ),
    (
        "regime_5a_vol_window_20",
        rp3.RP3Config(vol_window=20),
    ),
    (
        "regime_5b_vol_window_120",
        rp3.RP3Config(vol_window=120),
    ),
]


PS_HARNESS = r"""
param(
  [string]$WorkbookPath,
  [string]$SpecJsonPath,
  [string]$OutJsonPath
)
$ErrorActionPreference = "Stop"

$spec = Get-Content -Raw -Path $SpecJsonPath | ConvertFrom-Json
$tmpClone = Join-Path $env:TEMP ("RP3_verify_clone_" + [guid]::NewGuid().ToString("N").Substring(0,8) + ".xlsx")
Copy-Item -Path $WorkbookPath -Destination $tmpClone -Force

$xl = $null
$wb = $null

function Get-FormulaErrors($book) {
  $errs = @()
  foreach ($ws in $book.Worksheets) {
    $vals = $ws.UsedRange.Value2
    $r0 = $ws.UsedRange.Row
    $c0 = $ws.UsedRange.Column
    if ($vals -is [System.Array]) {
      for ($r = $vals.GetLowerBound(0); $r -le $vals.GetUpperBound(0); $r++) {
        for ($c = $vals.GetLowerBound(1); $c -le $vals.GetUpperBound(1); $c++) {
          $v = $vals[$r,$c]
          if ($v -is [int] -and $v -lt -2146826000) {
            if ($ws.Name -eq "ChartData" -and $v -eq -2146826246) { continue }
            $cellR = $r0 + $r - $vals.GetLowerBound(0)
            $cellC = $c0 + $c - $vals.GetLowerBound(1)
            $errs += @{
              sheet = $ws.Name
              cell  = ("R" + $cellR + "C" + $cellC)
              addr  = $ws.Cells.Item($cellR, $cellC).Address($false, $false)
              text  = $ws.Cells.Item($cellR, $cellC).Text
              code  = $v
            }
          }
        }
      }
    }
  }
  return $errs
}

function Wait-Calc($app) {
  $app.Calculate()
  while ($app.CalculationState -ne 0) { Start-Sleep -Milliseconds 150 }
}

function Apply-Config($pm, $cfg) {
  $pm.Range("B3").Formula  = [string]$cfg.target_vol.VTI
  $pm.Range("B4").Formula  = [string]$cfg.target_vol.TLT
  $pm.Range("B5").Formula  = [string]$cfg.target_vol.GLD
  $pm.Range("B6").Formula  = [string]$cfg.vol_window
  $pm.Range("B7").Formula  = [string]$cfg.max_leverage
  $pm.Range("B8").Formula  = [string]$cfg.trade_buffer
  $pm.Range("B9").Value2   = [string]$cfg.rebalance
  $pm.Range("B10").Formula = [string]$cfg.start_equity
  $pm.Range("B11").Value2  = $(if ($cfg.compound) { "Yes" } else { "No" })
  $pm.Range("B12").Formula = [string]$cfg.comm_per_share
  $pm.Range("B13").Formula = [string]$cfg.min_comm
  $pm.Range("B14").Formula = [string]$cfg.max_comm_pct
  $pm.Range("B23").Value2  = [string]$cfg.account_type
  $pm.Range("B24").Formula = [string]$cfg.min_cash_pct
  $pm.Range("B26").Formula = [string]$cfg.slippage_bps
  $pm.Range("B27").Formula = [string]$cfg.cash_rate
  $pm.Range("B28").Formula = [string]$cfg.min_trade_usd
  $pm.Range("B29").Formula = [string]$cfg.margin_rate
  $pm.Range("B30").Value2  = $(if ($cfg.fractional_shares) { "Yes" } else { "No" })
  $pm.Range("B31").Value2  = [string]$cfg.order_type
}

function Read-Metrics($book) {
  $da = $book.Worksheets.Item("Dashboard")
  $bt = $book.Worksheets.Item("Backtest")
  $pm = $book.Worksheets.Item("Parameters")
  $lv = $book.Worksheets.Item("Live")
  return @{
    ann_return           = $da.Range("B5").Value2
    ann_vol              = $da.Range("E5").Value2
    sharpe               = $da.Range("H5").Value2
    max_dd               = $da.Range("K5").Value2
    turnover_half        = $da.Range("N5").Value2
    ending_nav           = $da.Range("Q5").Value2
    sortino              = $bt.Range("D33").Value2
    calmar               = $bt.Range("D34").Value2
    avg_dd               = $bt.Range("I30").Value2
    longest_dd_days      = $bt.Range("I31").Value2
    pct_days_in_dd       = $bt.Range("I32").Value2
    var_95               = $bt.Range("I36").Value2
    mean_gross           = $bt.Range("N29").Value2
    max_gross            = $bt.Range("N30").Value2
    cap_binding_pct      = $bt.Range("N31").Value2
    rebalance_trade_days = $bt.Range("N32").Value2
    total_commission     = $pm.Range("G8").Value2
    ann_2025             = $bt.Range("N24").Value2
    ann_2024             = $bt.Range("N23").Value2
    ann_2022             = $bt.Range("N21").Value2
    live_lag_vol         = @{ VTI = $lv.Range("D5").Value2; TLT = $lv.Range("D6").Value2; GLD = $lv.Range("D7").Value2 }
    live_tgt_w           = @{ VTI = $lv.Range("E5").Value2; TLT = $lv.Range("E6").Value2; GLD = $lv.Range("E7").Value2 }
    live_tgt_sh          = @{ VTI = $lv.Range("H5").Value2; TLT = $lv.Range("H6").Value2; GLD = $lv.Range("H7").Value2 }
    live_decision        = @{ VTI = $lv.Range("L5").Text;   TLT = $lv.Range("L6").Text;   GLD = $lv.Range("L7").Text }
    live_total_cost      = $lv.Range("M8").Value2
    live_cash            = $lv.Range("D3").Value2
  }
}

try {
  $xl = New-Object -ComObject Excel.Application
  $xl.Visible = $false
  $xl.DisplayAlerts = $false
  $xl.AskToUpdateLinks = $false
  $wb = $xl.Workbooks.Open($tmpClone, 0, $false)
  $xl.Calculation = -4105
  Wait-Calc $xl

  $pm = $wb.Worksheets.Item("Parameters")
  $lv = $wb.Worksheets.Item("Live")
  $da = $wb.Worksheets.Item("Dashboard")

  # 1. Smoke audit on untouched clone
  $sheets = @()
  $visCount = 0; $hidCount = 0
  foreach ($ws in $wb.Worksheets) {
    $sheets += @{ name = $ws.Name; visible = $ws.Visible }
    if ($ws.Visible -eq -1) { $visCount++ } else { $hidCount++ }
  }
  $badNames = @()
  foreach ($nm in $wb.Names) {
    if ($nm.RefersTo -match '#REF!') { $badNames += $nm.Name }
  }
  $totalCharts = 0; $badCharts = @()
  foreach ($ws in $wb.Worksheets) {
    foreach ($co in $ws.ChartObjects()) {
      $totalCharts++
      foreach ($sc in $co.Chart.SeriesCollection()) {
        if ($sc.Formula -match '#REF!') { $badCharts += "$($ws.Name)/$($co.Name)" }
      }
    }
  }
  $dvs = @{}
  foreach ($addr in @("B9","B11","B23","B30","B31")) {
    try { $dvs[$addr] = $pm.Range($addr).Validation.Formula1 } catch { $dvs[$addr] = "MISSING" }
  }
  $hlCount = 0; $badHls = @()
  foreach ($sn in @("Dashboard","Live","Backtest","Parameters","Setup")) {
    $ws = $wb.Worksheets.Item($sn)
    foreach ($hl in $ws.Hyperlinks) {
      $hlCount++
      if (-not $hl.SubAddress) { $badHls += "$sn!$($hl.Range.Address)" }
    }
  }
  $ibkrHits = @()
  foreach ($ws in $wb.Worksheets) {
    $arr = $ws.UsedRange.Formula
    if ($arr -is [System.Array]) {
      for ($r = $arr.GetLowerBound(0); $r -le $arr.GetUpperBound(0); $r++) {
        for ($c = $arr.GetLowerBound(1); $c -le $arr.GetUpperBound(1); $c++) {
          if ([string]$arr[$r,$c] -match 'IBKR') { $ibkrHits += "$($ws.Name)!R${r}C${c}" }
        }
      }
    }
  }
  $smoke = @{
    sheet_count    = $wb.Worksheets.Count
    visible_sheets = $visCount
    hidden_sheets  = $hidCount
    formula_errors = @(Get-FormulaErrors $wb)
    broken_names   = $badNames
    total_charts   = $totalCharts
    broken_charts  = $badCharts
    validations    = $dvs
    hyperlinks     = $hlCount
    bad_hyperlinks = $badHls
    ibkr_refs      = $ibkrHits
  }

  # 2. Multi-regime golden parity checks
  $regimeResults = @{}
  foreach ($reg in $spec.regimes) {
    $xl.Calculation = -4135
    Apply-Config $pm $reg.config
    $lv.Range("B3").Formula = "10000"
    $lv.Range("I5").Formula = "0"
    $lv.Range("I6").Formula = "0"
    $lv.Range("I7").Formula = "0"
    $xl.Calculation = -4105
    Wait-Calc $xl
    $regimeResults[$reg.name] = @{
      metrics = Read-Metrics $wb
      errors  = @(Get-FormulaErrors $wb)
    }
  }

  # 3. Live blotter 4 position states (on baseline regime)
  $xl.Calculation = -4135
  Apply-Config $pm $spec.regimes[0].config
  $xl.Calculation = -4105
  $liveStates = @{}
  foreach ($st in $spec.live_states) {
    $lv.Range("B3").Formula = [string]$st.equity
    $lv.Range("I5").Formula = [string]$st.shares.VTI
    $lv.Range("I6").Formula = [string]$st.shares.TLT
    $lv.Range("I7").Formula = [string]$st.shares.GLD
    Wait-Calc $xl
    $liveStates[$st.name] = @{
      errors         = @(Get-FormulaErrors $wb)
      cash           = $lv.Range("D3").Value2
      decision       = @{ VTI = $lv.Range("L5").Text; TLT = $lv.Range("L6").Text; GLD = $lv.Range("L7").Text }
      trade_sh       = @{ VTI = $lv.Range("J5").Value2; TLT = $lv.Range("J6").Value2; GLD = $lv.Range("J7").Value2 }
      trade_val      = @{ VTI = $lv.Range("K5").Value2; TLT = $lv.Range("K6").Value2; GLD = $lv.Range("K7").Value2 }
      est_cost       = $lv.Range("M8").Value2
      banner         = $lv.Range("H11").Text
      vti_line       = $lv.Range("H12").Text
    }
  }

  # 4. Adversarial Excel edge cases
  $adv = @{}

  # Adv A: MinCashPct = 100% (0% gross cap -> 0 portfolio vol!)
  $xl.Calculation = -4135
  Apply-Config $pm $spec.regimes[0].config
  $pm.Range("B24").Formula = "1.0"
  $lv.Range("B3").Formula = "10000"
  $lv.Range("I5:I7").Formula = "0"
  $xl.Calculation = -4105
  Wait-Calc $xl
  $adv["min_cash_100pct"] = @{
    errors = @(Get-FormulaErrors $wb)
    eff_cap = $pm.Range("B25").Value2
    sharpe = $da.Range("H5").Text
    sortino = $wb.Worksheets.Item("Backtest").Range("D33").Text
    scaled_ret = $da.Range("C6").Text
  }

  # Adv B: TargetVol = 0% on all 3 assets
  $xl.Calculation = -4135
  Apply-Config $pm $spec.regimes[0].config
  $pm.Range("B3:B5").Formula = "0"
  $xl.Calculation = -4105
  Wait-Calc $xl
  $adv["target_vol_0pct"] = @{
    errors = @(Get-FormulaErrors $wb)
    sharpe = $da.Range("H5").Text
    sortino = $wb.Worksheets.Item("Backtest").Range("D33").Text
  }

  # Adv C: TradeBuffer = 0% and TradeBuffer = 200%
  $xl.Calculation = -4135
  Apply-Config $pm $spec.regimes[0].config
  $pm.Range("B8").Formula = "0"
  $xl.Calculation = -4105
  Wait-Calc $xl
  $adv["buffer_0pct"] = @{
    errors = @(Get-FormulaErrors $wb)
    trades = $wb.Worksheets.Item("Backtest").Range("N32").Value2
  }
  $pm.Range("B8").Formula = "2.0"
  Wait-Calc $xl
  $adv["buffer_200pct"] = @{
    errors = @(Get-FormulaErrors $wb)
    trades = $wb.Worksheets.Item("Backtest").Range("N32").Value2
  }

  # Adv D: Cash rounding overdraft probe on small accounts ($1,000, $2,500) with 0% vs 2% reserve
  $xl.Calculation = -4135
  Apply-Config $pm $spec.regimes[0].config
  $pm.Range("B24").Formula = "0"
  $lv.Range("I5:I7").Formula = "0"
  $xl.Calculation = -4105
  $lv.Range("B3").Formula = "1000"
  Wait-Calc $xl
  $adv["small_1k_0pct_reserve"] = @{
    trade_notional = $lv.Range("K8").Value2
    est_cost       = $lv.Range("M8").Value2
    post_cash      = 1000 - $lv.Range("K8").Value2 - $lv.Range("M8").Value2
    live_banner    = $lv.Range("H11").Text
    errors         = @(Get-FormulaErrors $wb)
  }
  $pm.Range("B24").Formula = "0.02"
  $lv.Range("B3").Formula = "1000"
  Wait-Calc $xl
  $adv["small_1k_2pct_reserve"] = @{
    trade_notional = $lv.Range("K8").Value2
    est_cost       = $lv.Range("M8").Value2
    post_cash      = 1000 - $lv.Range("K8").Value2 - $lv.Range("M8").Value2
    live_banner    = $lv.Range("H11").Text
    errors         = @(Get-FormulaErrors $wb)
  }

  # Adv E: Stale Ticker Gate (shift one ticker latest date in LiveLatest back 1 day)
  $xl.Calculation = -4135
  Apply-Config $pm $spec.regimes[0].config
  $lv.Range("B3").Formula = "10000"
  $lv.Range("I5:I7").Formula = "0"
  $ll = $wb.Worksheets.Item("LiveLatest")
  $origDate = [double]$ll.Range("B2").Value2
  $ll.Range("B2").Formula = [string]($origDate - 1)
  $xl.Calculation = -4105
  Wait-Calc $xl
  $adv["stale_ticker_gate"] = @{
    dash_freshness = $da.Range("M12").Text
    live_banner    = $lv.Range("H11").Text
    live_vti_line  = $lv.Range("H12").Text
    live_decisions = @{ VTI = $lv.Range("L5").Text; TLT = $lv.Range("L6").Text; GLD = $lv.Range("L7").Text }
    dash_banner    = $da.Range("K11").Text
    errors         = @(Get-FormulaErrors $wb)
  }

  $payload = @{
    smoke         = $smoke
    regimes       = $regimeResults
    live_states   = $liveStates
    adversarial   = $adv
  }
  $payload | ConvertTo-Json -Depth 10 | Set-Content -Path $OutJsonPath -Encoding UTF8
} finally {
  if ($wb) { try { $wb.Close($false) } catch {} }
  if ($xl) { try { $xl.Quit() } catch {} }
  [System.GC]::Collect()
  [System.GC]::WaitForPendingFinalizers()
  if (Test-Path $tmpClone) { Remove-Item -Path $tmpClone -Force -ErrorAction SilentlyContinue }
}
"""


def compare_value(label: str, xl_val: Any, py_val: Any, tol: float, failures: list[str]) -> None:
    if py_val is None and (xl_val is None or xl_val == ""):
        return
    if not isinstance(xl_val, (int, float)) or not isinstance(py_val, (int, float)):
        failures.append(f"{label}: type mismatch Excel={xl_val!r} vs Python={py_val!r}")
        return
    diff = abs(float(xl_val) - float(py_val))
    scale = max(1.0, abs(float(py_val)))
    if diff > tol * scale:
        failures.append(f"{label}: Excel={xl_val:.10g} vs Python={py_val:.10g} (diff={diff:.3e}, tol={tol*scale:.3e})")


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--write-golden", action="store_true")
    args = parser.parse_args()

    bt_prices = rp3.load_prices(rp3.RAW_BACKTEST)
    live_prices = rp3.load_prices(rp3.RAW_LIVE)

    # Pre-compute Python baselines & live states
    py_regimes = {name: rp3.run_backtest(cfg, bt_prices) for name, cfg in REGIMES}
    base_cfg = REGIMES[0][1]
    base_live = rp3.run_live_blotter(base_cfg, live_prices, live_equity=10_000.0)
    live_states_spec = [
        {"name": "empty_10k", "equity": 10_000.0, "shares": {"VTI": 0, "TLT": 0, "GLD": 0}},
        {"name": "exact_hold", "equity": 10_000.0, "shares": base_live["tgt_sh"]},
        {
            "name": "single_asset_drift",
            "equity": 10_000.0,
            "shares": {"VTI": 0, "TLT": base_live["tgt_sh"]["TLT"], "GLD": base_live["tgt_sh"]["GLD"]},
        },
        {"name": "over_allocated", "equity": 10_000.0, "shares": {"VTI": 30, "TLT": 100, "GLD": 20}},
        {"name": "zero_equity", "equity": 0.0, "shares": {"VTI": 0, "TLT": 0, "GLD": 0}},
    ]
    py_live_states = {
        st["name"]: rp3.run_live_blotter(base_cfg, live_prices, live_equity=st["equity"], current_shares=st["shares"])
        for st in live_states_spec
    }

    with tempfile.TemporaryDirectory() as td:
        td_path = Path(td)
        ps_path = td_path / "harness.ps1"
        spec_path = td_path / "spec.json"
        out_path = td_path / "out.json"
        ps_path.write_text(PS_HARNESS, encoding="utf-8")
        spec_payload = {
            "regimes": [{"name": n, "config": asdict(c)} for n, c in REGIMES],
            "live_states": live_states_spec,
        }
        spec_path.write_text(json.dumps(spec_payload, indent=2), encoding="utf-8")

        proc = subprocess.run(
            [
                "powershell",
                "-NoProfile",
                "-ExecutionPolicy",
                "Bypass",
                "-File",
                str(ps_path),
                "-WorkbookPath",
                str(WORKBOOK),
                "-SpecJsonPath",
                str(spec_path),
                "-OutJsonPath",
                str(out_path),
            ],
            capture_output=True,
            text=True,
            check=False,
        )
        if proc.returncode != 0:
            print("POWERSHELL HARNESS FAILED:")
            print(proc.stdout)
            print(proc.stderr)
            return 2

        xl_data = json.loads(out_path.read_text(encoding="utf-8-sig"))

    failures: list[str] = []
    warnings: list[str] = []

    # 1. Smoke audit assertions
    sm = xl_data["smoke"]
    print("=== 1. SMOKE AUDIT ===")
    print(
        f"Sheets={sm['sheet_count']} (vis={sm['visible_sheets']}, hid={sm['hidden_sheets']}) | "
        f"FormulaErrors={len(sm['formula_errors'])} | BrokenNames={len(sm['broken_names'])} | "
        f"Charts={sm['total_charts']} (broken={len(sm['broken_charts'])}) | "
        f"Hyperlinks={sm['hyperlinks']} (bad={len(sm['bad_hyperlinks'])}) | IBKR_Refs={len(sm['ibkr_refs'])}"
    )
    if sm["sheet_count"] != 12 or sm["visible_sheets"] != 5:
        failures.append(f"Unexpected sheet layout: {sm['sheet_count']} total, {sm['visible_sheets']} visible")
    if sm["formula_errors"]:
        failures.append(f"Smoke formula errors: {sm['formula_errors'][:5]}")
    if sm["broken_names"]:
        failures.append(f"Broken names: {sm['broken_names']}")
    if sm["broken_charts"]:
        failures.append(f"Broken charts: {sm['broken_charts']}")
    if sm["bad_hyperlinks"]:
        failures.append(f"Bad hyperlinks: {sm['bad_hyperlinks']}")
    if sm["ibkr_refs"]:
        failures.append(f"Remaining IBKR refs: {sm['ibkr_refs']}")
    for k, expected_dv in [("B9", "=$D$4:$D$6"), ("B11", "=$D$8:$D$9"), ("B23", "=$D$11:$D$12"), ("B30", "=$D$8:$D$9"), ("B31", "=$D$14:$D$17")]:
        if sm["validations"].get(k) != expected_dv:
            failures.append(f"Validation mismatch on {k}: got {sm['validations'].get(k)!r}, expected {expected_dv!r}")

    # 2. Multi-regime golden parity
    print("\n=== 2. 6-REGIME EXCEL vs PYTHON PARITY ===")
    golden_out: dict[str, Any] = {}
    for name, _ in REGIMES:
        xm = xl_data["regimes"][name]["metrics"]
        xe = xl_data["regimes"][name]["errors"]
        pm = py_regimes[name]
        if xe:
            failures.append(f"{name}: Excel formula errors: {xe[:5]}")
        reg_fail_start = len(failures)
        for field_name, tol in [
            ("ann_return", 1e-8),
            ("ann_vol", 1e-8),
            ("sharpe", 1e-7),
            ("sortino", 1e-7),
            ("calmar", 1e-7),
            ("max_dd", 1e-8),
            ("avg_dd", 1e-8),
            ("longest_dd_days", 1e-12),
            ("pct_days_in_dd", 1e-8),
            ("var_95", 1e-8),
            ("ending_nav", 1e-7),
            ("mean_gross", 1e-8),
            ("max_gross", 1e-8),
            ("cap_binding_pct", 1e-8),
            ("rebalance_trade_days", 1e-12),
            ("total_commission", 1e-6),
        ]:
            compare_value(f"{name}.{field_name}", xm[field_name], pm[field_name], tol, failures)
        compare_value(f"{name}.ann_2025", xm["ann_2025"], pm["annual_returns"]["2025"], 1e-8, failures)
        compare_value(f"{name}.ann_2024", xm["ann_2024"], pm["annual_returns"]["2024"], 1e-8, failures)
        compare_value(f"{name}.ann_2022", xm["ann_2022"], pm["annual_returns"]["2022"], 1e-8, failures)
        status = "PASS" if len(failures) == reg_fail_start else "FAIL"
        print(
            f"  [{status}] {name:42s} | NAV=${xm['ending_nav']:,.2f} | Sharpe={xm['sharpe']:.4f} | "
            f"Sortino={xm['sortino']:.4f} | Trades={int(xm['rebalance_trade_days'])} | Errs={len(xe)}"
        )
        golden_out[name] = {
            "ann_return": round(pm["ann_return"], 10),
            "ann_vol": round(pm["ann_vol"], 10),
            "sharpe": round(pm["sharpe"], 10),
            "sortino": round(pm["sortino"], 10),
            "max_dd": round(pm["max_dd"], 10),
            "ending_nav": round(pm["ending_nav"], 6),
            "total_commission": round(pm["total_commission"], 6),
            "rebalance_trade_days": pm["rebalance_trade_days"],
            "ann_2025": round(pm["annual_returns"]["2025"], 10),
            "ann_2022": round(pm["annual_returns"]["2022"], 10),
        }

    # 3. Live blotter 5 position states parity
    print("\n=== 3. LIVE BLOTTER 5-STATE PARITY ===")
    for st in live_states_spec:
        sname = st["name"]
        xs = xl_data["live_states"][sname]
        ps = py_live_states[sname]
        if xs["errors"]:
            failures.append(f"live.{sname}: Excel errors {xs['errors'][:5]}")
        st_fail_start = len(failures)
        compare_value(f"live.{sname}.cash", xs["cash"], ps["cash_before"], 1e-7, failures)
        compare_value(f"live.{sname}.est_cost", xs["est_cost"], ps["total_est_cost"], 1e-6, failures)
        for t in rp3.TICKERS:
            if xs["decision"][t] != ps["decision"][t]:
                failures.append(f"live.{sname}.decision[{t}]: Excel={xs['decision'][t]} vs Python={ps['decision'][t]}")
            compare_value(f"live.{sname}.trade_sh[{t}]", xs["trade_sh"][t], ps["trade_sh"][t], 1e-8, failures)
        status = "PASS" if len(failures) == st_fail_start else "FAIL"
        print(f"  [{status}] {sname:20s} | Decisions={xs['decision']} | Cost=${xs['est_cost']:.2f} | Cash=${xs['cash']:,.2f}")

    # 4. Adversarial Excel edge cases (hard safety assertions!)
    print("\n=== 4. LIVE EXCEL ADVERSARIAL PROBES ===")
    adv = xl_data["adversarial"]
    for k, v in adv.items():
        err_n = len(v.get("errors", []))
        print(f"  {k:24s} -> {json.dumps(v)}")
        if err_n > 0:
            failures.append(f"Adversarial [{k}] triggered {err_n} Excel formula error(s): {v['errors'][:5]}")

    # Hard assertion 1: Stale-ticker gate MUST force Hold on all 3 assets & STOP on both Dashboard and Live!
    sg = adv["stale_ticker_gate"]
    if any(dec != "Hold" for dec in sg["live_decisions"].values()):
        failures.append(f"stale_ticker_gate failed to block Live!L5:L7: {sg['live_decisions']}")
    if not sg["dash_banner"].startswith("STOP"):
        failures.append(f"stale_ticker_gate Dashboard!K11 not STOP: {sg['dash_banner']!r}")
    if not sg["live_banner"].startswith("STOP"):
        failures.append(f"stale_ticker_gate Live!H11 not STOP: {sg['live_banner']!r}")
    if "STOP" not in sg["live_vti_line"]:
        failures.append(f"stale_ticker_gate Live!H12 still emitting order: {sg['live_vti_line']!r}")

    # Hard assertion 2: Small-account cash overdraft MUST trigger WARNING banner in Live!H11!
    ov = adv["small_1k_0pct_reserve"]
    if ov["post_cash"] < 0 and not ov["live_banner"].startswith("WARNING"):
        failures.append(f"small_1k_0pct_reserve overdraft ({ov['post_cash']:.2f}) did not trigger WARNING: {ov['live_banner']!r}")

    # 5. Optional golden baseline file write or compare
    if args.write_golden and not failures:
        GOLDEN_PATH.write_text(json.dumps(golden_out, indent=2), encoding="utf-8")
        print(f"\nPinned golden baselines written to {GOLDEN_PATH}")
    elif GOLDEN_PATH.exists():
        pinned = json.loads(GOLDEN_PATH.read_text(encoding="utf-8"))
        for rname, metrics in pinned.items():
            for mkey, expected_val in metrics.items():
                compare_value(f"golden.{rname}.{mkey}", golden_out[rname][mkey], expected_val, 1e-8, failures)

    print("\n=== SUMMARY ===")
    if warnings:
        print(f"ADVERSARIAL FINDINGS ({len(warnings)}):")
        for w in warnings:
            print("  [!] " + w)
    if failures:
        print(f"FAILURES ({len(failures)}):")
        for f in failures:
            print("  [X] " + f)
        return 1
    print("ALL SMOKE + PARITY + GOLDEN CHECKS PASSED.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
