# RP3 — 3-Asset Risk Premia Workbook

A portable, Excel-native portfolio research and live execution workbook for a **3-Asset Risk Premia (RP3)** strategy across **VTI** (US equities), **TLT** (long-duration US Treasuries), and **GLD** (gold). Built with portable Power Query price ingestion, broker-neutral execution controls, and an independent Python reference engine + automated verification suite.

---

## Architecture

```mermaid
flowchart LR
    CSV["Yahoo CSVs<br/>(data/live & data/backtest)"] --> PQ["Power Query ETL<br/>(fnCleanYahoo, LiveWide, BacktestWide)"]
    PQ --> Engine["Engine & ChartData<br/>(Daily Backtest, 2004–2026)"]
    PQ --> Live["Live Blotter<br/>(Freshness Gate, Orders, Cash Guard)"]
    Params["Parameters<br/>(Vol Targets, Account Mode, Fees)"] --> Engine
    Params --> Live
    Engine --> Dash["Dashboard & Backtest<br/>(KPIs, Heatmap, 10 Charts)"]
    Live --> Dash
    CSV --> Replica["tools/rp3_replica.py<br/>(Independent Python Oracle)"]
    Replica --> Tests["tests/<br/>(Unit, Golden Parity, Stress, Adversarial)"]
    Dash -. "COM Parity (<1e-7)" .-> Tests
```

---

## Key Features

- **Equal-volatility risk premia sizing**: Uses 1-day lagged rolling log-return volatility (`STDEV.S` on `Adj Close`) with pro-rata gross exposure capping to prevent look-ahead bias.
- **Broker-neutral execution & live simulation controls (`Parameters`)**:
  - **Account mode**: `Cash (No Margin)` (caps gross exposure at $\le 100\% - c_{\min}$ for standard cash/IRA/TFSA accounts) or `Margin` (uses `MaxLeverage`).
  - **Flexible fee schedule**: Supports zero-commission, flat-ticket, and per-share brokers via `CommPerShare`, `MinComm`, `MaxCommPct`, and `SlippageBps`.
  - **Financing & sizing**: Configurable `CashRate` (idle cash yield when gross $< 100\%$), `MarginRate` (borrow drag when gross $> 100\%$), `FractionalShares` (`Yes`/`No` with automatic decimal display), `OrderType` (`MOC`, `Market Near Close`, `Limit Near Close`, `Market Open`), and `MinTradeUSD`.
- **Safety-interlocked live execution blotter (`Live`)**:
  - Inline editable Account Equity (`B3`) and Current Shares (`I5:I7`).
  - **Data Freshness Gate**: Hard-blocks `"Trade"` badges, `Dashboard` rebalance banners, and copy-ready order lines if any ticker CSV is stale.
  - **Cash Overdraft Guard**: Computes post-trade cash and displays a `WARNING` banner if whole-share rounding exceeds available cash in `Cash (No Margin)` mode.
- **Institutional analytics (`Dashboard` & `Backtest`)**:
  - Native and 10-vol scaled KPI cards, 6 `Dashboard` charts, a 2005–2026 monthly/annual heatmap (exact in both constant-dollar and compounded modes), 27 extended diagnostics (Sortino, Calmar, drawdown duration, daily 95% VaR, skew, cap binding %, per-asset P&L), and 4 `Backtest` charts (Rolling 252-Day Sharpe, Rolling 252-Day Volatility, Cumulative Asset P&L, Monthly Return Histogram).
- **Zero hardcoded paths**: `Setup` resolves the workbook directory dynamically via `CELL("filename")` and feeds `SetupLiveFolder` / `SetupBacktestFolder` into Power Query, with an optional custom path override in `Setup!B5`.

---

## Quick Start (Windows + Desktop Excel)

1. **Clone the repository**:
   ```bash
   git clone https://github.com/ramanthind02/RP3.git
   ```
2. **Open `RP3.xlsx`** in desktop Microsoft Excel on Windows (keep `data/` alongside `RP3.xlsx`).
3. **Refresh price data**: Click **Data -> Refresh All**.
   - `Setup` auto-detects the workbook folder and passes `data\live\raw` and `data\backtest\raw` to Power Query.
   - To point to CSVs stored elsewhere, enter a custom root folder in **`Setup!B5`**.
4. **Configure strategy & broker profile**: Review **`Parameters`** (`B3:B14` for model/fee parameters and `B23:B31` for account mode, financing, fractional shares, and order type).
5. **Size live trades**: Open **`Live`**, enter your sleeve equity in **`B3`** and held shares in **`I5:I7`**, confirm all 3 tickers show **`Synced`** in the Data Freshness Gate, and review the **Copy-Ready Order Instructions**.

---

## Workbook Tabs

### Visible Tabs

| Tab | Purpose |
|---|---|
| **`Dashboard`** | Executive summary: 6 KPI cards (native & 10-vol scaled), dynamic config/cost ribbon, Live Allocation Snapshot, Execution Status & Data Freshness card, and 6 charts (Portfolio Value, Drawdown, Held Weights, Gross Exposure vs. Cap, Lagged Volatility, Calendar Year Returns). |
| **`Live`** | Daily/weekly/monthly execution blotter: inline editable Account Equity (`B3`) & Current Shares (`I5:I7`), safety-gated `Trade`/`Hold` badges, Data Freshness Gate, Copy-Ready Order Instructions (adapts to `OrderType` & `FractionalShares`), Post-Trade Cash guard, Target vs. Current Weight chart, and workflow checklist. |
| **`Backtest`** | Monthly & annual return matrix (`2005–2026`) with pastel diverging heatmap (additive for constant-dollar, geometric for compounded), 27 extended diagnostics, and 4 charts (Rolling 252d Sharpe, Rolling 252d Volatility, Cumulative Gross P&L by Asset, Monthly Return Distribution). |
| **`Parameters`** | Strategy, brokerage fee, and live-execution inputs (`B3:B14`, `B23:B31`), read-only mirror of Live positions (`B16:B20`), and a real-time **Live Impact Preview** card (`E3:G12`). |
| **`Setup`** | Portable Power Query folder configuration (`Auto-detected` or custom override in `B5`), Quick-Start Guide, and Power Query table reference. |

### Hidden Calculation & Data Tabs

- **`Engine`**: Daily backtest engine (log returns, lagged rolling vol, target weights, buffer/notional rebalance gating, drifted held weights, whole/fractional share rounding, commissions + slippage, idle cash yield, margin borrow drag, NAV, drawdown).
- **`ChartData`**: `NA()`-clean chart feeds plus non-array helper columns for Sortino downside variance (`NegRetSq`) and compounded monthly/annual returns (`Log1pRet`).
- **`LivePrices`**, **`LiveWide`**, **`LiveLatest`**, **`BacktestPrices`**, **`BacktestWide`**: Power Query output tables.

---

## Strategy Rules & Formulas

1. **Volatility estimate**: Rolling `VolWindow`-day sample standard deviation (`STDEV.S`) of daily log returns on `Adj Close`, annualised by $\sqrt{252}$ and **lagged 1 trading day**.
2. **Unconstrained target weight**:
   $$w_i^{\text{unc}} = \frac{\sigma_{\text{target}, i}}{\hat{\sigma}_{i, t-1}}$$
3. **Effective gross exposure cap**:
   $$L_{\text{eff}} = \begin{cases} \min(L_{\max},\; \max(0,\; 1 - c_{\min})) & \text{if AccountType = Cash (No Margin)} \\ L_{\max} & \text{if AccountType = Margin} \end{cases}$$
   If $\sum_i w_i^{\text{unc}} > L_{\text{eff}}$, all weights scale pro rata so total gross equals $L_{\text{eff}}$.
4. **Rebalancing & buffer**: On scheduled rebalance days (`Daily`, `Weekly`, or `Monthly`), orders trigger only when at least one asset's drifted weight differs from its target weight by more than `TradeBuffer / 2`, the share delta is non-zero, and total rebalance notional is at least `MinTradeUSD`.
5. **Transaction costs & financing**:
   - **Brokerage commission** (using unadjusted `Close`):
     $$\text{Comm} = \min\Big(\text{MaxCommPct} \cdot |\Delta q| \cdot P,\; \max\big(\text{MinComm},\; \text{CommPerShare} \cdot |\Delta q|\big)\Big)$$
   - **Slippage**: $|\Delta q| \cdot P \cdot (\text{SlippageBps} / 10{,}000)$.
   - **Cash yield & margin financing**:
     $$+\max(0,\; 1 - \text{Gross}_{t-1})\cdot\frac{\text{CashRate}}{252} - \max(0,\; \text{Gross}_{t-1} - 1)\cdot\frac{\text{MarginRate}}{252}$$

---

## Broker-Neutral Configuration Examples

Adjust `Parameters!B12:B14` and `B23:B31` to match any equity/ETF venue:

| Broker Profile | `CommPerShare` | `MinComm` | `MaxCommPct` | `SlippageBps` | `FractionalShares` | `OrderType` |
|---|---|---|---|---|---|---|
| **Zero-commission fractional** (e.g. Fidelity, Schwab, Alpaca) | `$0.000` | `$0.00` | `0.00%` | `1.5–3.0 bps` | `Yes` | `Market Near Close` |
| **Per-share tiered / fixed** | `$0.005` | `$1.00` | `1.00%` | `1.0–2.0 bps` | `No` / `Yes` | `MOC` |
| **Flat ticket fee** (e.g. `$5.00` per order) | `$0.000` | `$5.00` | `100.00%` | `1.0–2.0 bps` | `No` | `Limit Near Close` |
| **Percentage-of-notional** (e.g. `10 bps` + `2 bps` spread) | `$0.000` | `$0.00` | `100.00%` | `12.0 bps` | `No` | `Limit Near Close` |

---

## Parameters Reference

### Model & Fee Parameters (`Parameters!B3:B14`)

| Parameter | Named Range | Description |
|---|---|---|
| VTI / TLT / GLD vol target | `TargetVolVTI`, `TargetVolTLT`, `TargetVolGLD` | Per-asset annualised volatility target (default `5.00%` each). |
| Vol window | `VolWindow` | Rolling lookback in trading days (default `60`). |
| Max leverage | `MaxLeverage` | Gross exposure cap used in `Margin` mode (default `2.00`). |
| Trade buffer | `TradeBuffer` | Full no-trade band; trades trigger when drift exceeds `TradeBuffer / 2`. |
| Rebalance frequency | `RebalanceFreq` | `Daily`, `Weekly`, or `Monthly`. |
| Starting equity | `StartEquity` | Backtest starting capital in USD. |
| Compound profits | `CompoundProfits` | `No` = constant-dollar sizing; `Yes` = compound off NAV. |
| Commission schedule | `CommPerShare`, `MinComm`, `MaxCommPct` | Broker-neutral fee schedule (per-share, flat-ticket, or zero-commission). |

### Live Execution & Account Constraints (`Parameters!B23:B31`)

| Parameter | Named Range | Description |
|---|---|---|
| Account type | `AccountType` | `Cash (No Margin)` or `Margin`. |
| Min cash reserve | `MinCashPct` | Cash cushion held back in Cash mode for share rounding & close-price drift. |
| Effective gross cap | `EffectiveMaxLeverage` | Formula-driven active cap enforced across `Engine`, `Live`, and charts. |
| Estimated slippage (bps) | `SlippageBps` | Bid-ask & execution friction in basis points of traded notional. |
| Idle cash interest (p.a.) | `CashRate` | Annual yield credited on uninvested cash when gross `< 100%`. |
| Min trade notional ($) | `MinTradeUSD` | Minimum total dollar rebalance required to trigger orders. |
| Margin borrow rate (p.a.) | `MarginRate` | Annual financing rate debited when gross `> 100%` in Margin mode. |
| Fractional shares | `FractionalShares` | `No` = whole shares (`ROUND 0`); `Yes` = fractional (`4` decimals). |
| Execution order type | `OrderType` | `MOC`, `Market Near Close`, `Limit Near Close`, or `Market Open`. |

---

## Updating Price Data

1. Save Yahoo Finance daily historical prices for `VTI`, `TLT`, and `GLD`:
   - **Live blotter (~1 year of daily bars)**: `data/live/raw/{VTI,TLT,GLD}.csv`
   - **Backtest history (Nov 2004–present)**: `data/backtest/raw/{VTI,TLT,GLD}.csv`
2. Both standard comma-separated CSVs and raw tab-separated Yahoo Finance table pastes are handled automatically by `fnCleanYahoo.pq` (strips dividend/split rows, duplicate headers, and thousands commas).
3. Click **Data -> Refresh All** in Excel and confirm all 3 tickers show **`Synced`**.

---

## Python Reference Engine & Verification Suite

All tests use Python's standard library only (zero third-party packages required):

```bash
# 1. Run standalone Python backtest replica (updates tools/rp3_replica_result.json)
python tools/rp3_replica.py

# 2. Run unit math oracles, look-ahead bias proof, CSV parser, synthetic shocks,
#    5,499-row accounting invariants, crisis stress & monotonicity sweeps
python tests/test_rp3_suite.py

# 3. Run live Excel COM smoke audit, 6-regime Excel-vs-Python golden parity (<1e-7),
#    5-state Live blotter parity, and adversarial safety probes on an isolated temp clone
python tests/test_excel_parity.py
```

### Verification Coverage

- **Unit & analytical oracles**: Exact closed-form alternating-return volatility check, Excel `ROUND` half-away-from-zero verification, 1-day look-ahead bias proof (`0.0` sensitivity to future bars), ISO week-53 rollover, compounded vs. constant-dollar annual return reconciliation (`1e-12`).
- **6-regime Excel ↔ Python golden parity (`tests/golden_baselines.json`)**: Active Cash baseline, Zero-Comm Fractional Daily Compounded, Margin 2.0x with 6% Borrow Weekly Compounded, Flat `$5` Ticket + `$500` Min Trade + 3% Cash Yield, and `VolWindow = 20 / 120`.
- **Adversarial safety probes**: Stale-ticker CSV hard-interlock (`STOP` / `Hold` across `Dashboard` and `Live`), zero-vol / `100%` min-cash degenerate `#DIV/0!` immunity, and small-account cash rounding overdraft warnings.

---

## Repository Layout

```text
RP3/
├── RP3.xlsx                       # Excel research & live execution workbook
├── README.md                      # Documentation
├── .gitignore                     # Excludes Excel lock files & Python caches
├── data/
│   ├── live/raw/                  # Live Yahoo CSVs (~1 yr): VTI.csv, TLT.csv, GLD.csv
│   └── backtest/raw/              # Full-history Yahoo CSVs: VTI.csv, TLT.csv, GLD.csv
├── queries/                       # Source Power Query (.pq) definitions mirrored in RP3.xlsx
│   ├── fnCleanYahoo.pq
│   ├── pLiveFolder.pq
│   ├── pBacktestFolder.pq
│   ├── LivePrices.pq
│   ├── LiveWide.pq
│   ├── LiveLatest.pq
│   ├── BacktestPrices.pq
│   └── BacktestWide.pq
├── tools/
│   ├── rp3_replica.py             # Parameterized Python reference engine & Live blotter replica
│   └── rp3_replica_result.json    # Latest baseline replica output
└── tests/
    ├── test_rp3_suite.py          # Unit, math oracle, synthetic adversarial & crisis stress suite
    ├── test_excel_parity.py       # Live Excel smoke, 6-regime parity & adversarial COM harness
    └── golden_baselines.json      # Pinned 6-regime regression baselines
```

---

## Disclaimer

This repository is provided for educational and quantitative research purposes only and does not constitute investment or financial advice. Verify all data feeds, sizing outputs, and broker constraints independently before placing live orders.
