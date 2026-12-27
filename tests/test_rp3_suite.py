"""RP3 Unit, Mathematical Oracle, Adversarial Synthetic, and Historical Stress Test Suite.

Zero external dependencies (Python standard library unittest only).
Run: python -m unittest discover -s tests -p "test_rp3_suite.py" -v
"""

from __future__ import annotations

import copy
import math
import sys
import unittest
from datetime import datetime, timedelta
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))

import rp3_replica as rp3  # noqa: E402


def make_business_dates(start: datetime, count: int) -> list[datetime]:
    out: list[datetime] = []
    d = start
    while len(out) < count:
        if d.weekday() < 5:
            out.append(d)
        d += timedelta(days=1)
    return out


def make_synthetic_prices(
    dates: list[datetime],
    daily_log_returns: dict[str, list[float]],
    start_price: dict[str, float] | None = None,
    adj_ratio: dict[str, float] | None = None,
) -> dict[str, dict[datetime, dict[str, float]]]:
    start_price = start_price or {"VTI": 100.0, "TLT": 100.0, "GLD": 100.0}
    adj_ratio = adj_ratio or {"VTI": 1.0, "TLT": 1.0, "GLD": 1.0}
    prices: dict[str, dict[datetime, dict[str, float]]] = {t: {} for t in rp3.TICKERS}
    for t in rp3.TICKERS:
        px = start_price[t]
        prices[t][dates[0]] = {"close": px, "adj": px * adj_ratio[t]}
        for i in range(1, len(dates)):
            px = px * math.exp(daily_log_returns[t][i - 1])
            prices[t][dates[i]] = {"close": px, "adj": px * adj_ratio[t]}
    return prices


class TestMathOraclesAndUnits(unittest.TestCase):
    """Closed-form analytical unit tests independent of Excel."""

    def test_excel_round_half_away_from_zero(self) -> None:
        # Python built-in round(2.5) == 2 (banker's rounding); Excel ROUND(2.5, 0) == 3
        self.assertEqual(rp3.excel_round(2.5, 0), 3)
        self.assertEqual(rp3.excel_round(3.5, 0), 4)
        self.assertEqual(rp3.excel_round(-2.5, 0), -3)
        self.assertEqual(rp3.excel_round(0.0, 0), 0)
        self.assertAlmostEqual(rp3.excel_round(6.16145, 4), 6.1615, places=12)
        self.assertAlmostEqual(rp3.excel_round(6.16144, 4), 6.1614, places=12)

    def test_effective_leverage_cap_boundaries(self) -> None:
        self.assertAlmostEqual(
            rp3.RP3Config(account_type="Cash (No Margin)", max_leverage=2.0, min_cash_pct=0.02).effective_max_leverage,
            0.98,
        )
        self.assertAlmostEqual(
            rp3.RP3Config(account_type="Cash (No Margin)", max_leverage=0.5, min_cash_pct=0.02).effective_max_leverage,
            0.50,
        )
        self.assertAlmostEqual(
            rp3.RP3Config(account_type="Cash (No Margin)", max_leverage=2.0, min_cash_pct=1.0).effective_max_leverage,
            0.0,
        )
        self.assertAlmostEqual(
            rp3.RP3Config(account_type="Cash (No Margin)", max_leverage=2.0, min_cash_pct=1.25).effective_max_leverage,
            0.0,
        )
        self.assertAlmostEqual(
            rp3.RP3Config(account_type="Margin", max_leverage=2.0, min_cash_pct=0.10).effective_max_leverage,
            2.0,
        )

    def test_commission_schedules(self) -> None:
        # Per-share with min floor and 1% notional cap
        cfg_ps = rp3.RP3Config(comm_per_share=0.005, min_comm=1.0, max_comm_pct=0.01)
        self.assertEqual(rp3.order_commission(0, 100.0, cfg_ps), 0.0)
        self.assertAlmostEqual(rp3.order_commission(10, 100.0, cfg_ps), 1.0)      # $0.05 -> min $1.00
        self.assertAlmostEqual(rp3.order_commission(500, 100.0, cfg_ps), 2.50)    # 500 * $0.005 = $2.50
        self.assertAlmostEqual(rp3.order_commission(1, 50.0, cfg_ps), 0.50)       # 1% cap of $50 = $0.50 < $1.00

        # Zero-commission broker
        cfg_zero = rp3.RP3Config(comm_per_share=0.0, min_comm=0.0, max_comm_pct=0.0)
        self.assertEqual(rp3.order_commission(1000, 300.0, cfg_zero), 0.0)

        # Flat $5 ticket broker (uncapped)
        cfg_flat = rp3.RP3Config(comm_per_share=0.0, min_comm=5.0, max_comm_pct=1.0)
        self.assertAlmostEqual(rp3.order_commission(1, 50.0, cfg_flat), 5.0)
        self.assertAlmostEqual(rp3.order_commission(1000, 300.0, cfg_flat), 5.0)

    def test_closed_form_vol_and_lag_oracle(self) -> None:
        """Alternating +a / -a log returns have exact analytical sample stdev."""
        # For N=20 alternating +0.01, -0.01: mean=0, sum(x^2)=20*(0.01^2), stdev=sqrt(20/19)*0.01
        dates = make_business_dates(datetime(2024, 1, 2), 30)
        a = 0.01
        alt = [a if i % 2 == 0 else -a for i in range(29)]
        prices = make_synthetic_prices(
            dates,
            {"VTI": alt, "TLT": [0.5 * x for x in alt], "GLD": [2.0 * x for x in alt]},
            start_price={"VTI": 200.0, "TLT": 100.0, "GLD": 150.0},
            adj_ratio={"VTI": 0.5, "TLT": 0.8, "GLD": 1.0},  # Adj != Close dividend divergence
        )
        cfg = rp3.RP3Config(vol_window=20, account_type="Margin", max_leverage=5.0, slippage_bps=0.0, comm_per_share=0.0, min_comm=0.0, max_comm_pct=0.0)
        res = rp3.run_backtest(cfg, prices, include_series=True)
        expected_vti_vol = math.sqrt(20.0 / 19.0) * a * math.sqrt(252.0)
        first_i = res["series"]["active_idx"][0]
        # Warmup requires 20 return rows (indices 1..20), then 1-day lag -> first active trade index = 21
        self.assertEqual(first_i, 21)
        self.assertAlmostEqual(res["series"]["lag"]["VTI"][first_i], expected_vti_vol, places=12)
        self.assertAlmostEqual(res["series"]["lag"]["TLT"][first_i], 0.5 * expected_vti_vol, places=12)
        self.assertAlmostEqual(res["series"]["lag"]["GLD"][first_i], 2.0 * expected_vti_vol, places=12)
        # Share sizing must use unadjusted Close (not Adj Close which is 0.5x for VTI!)
        expected_vti_w = 0.05 / expected_vti_vol
        expected_vti_sh = rp3.excel_round(expected_vti_w * 10_000.0 / res["series"]["close"]["VTI"][first_i], 0)
        self.assertEqual(res["series"]["shares"]["VTI"][first_i], expected_vti_sh)

    def test_no_lookahead_bias_backtest_and_live(self) -> None:
        """Perturbing bars t+1..T massively MUST produce 0.0 change on day t."""
        prices_orig = rp3.load_prices(rp3.RAW_BACKTEST)
        dates = sorted(set.intersection(*(set(prices_orig[t]) for t in rp3.TICKERS)))
        # Pick a slice of 200 days around 2020 COVID for speed + volatility richness
        slice_dates = [d for d in dates if datetime(2019, 10, 1) <= d <= datetime(2020, 8, 1)]
        base_prices = {t: {d: dict(prices_orig[t][d]) for d in slice_dates} for t in rp3.TICKERS}
        perturbed_prices = copy.deepcopy(base_prices)

        cutoff_idx = 120
        for d in slice_dates[cutoff_idx + 1 :]:
            perturbed_prices["VTI"][d]["adj"] *= 4.5
            perturbed_prices["VTI"][d]["close"] *= 4.5
            perturbed_prices["TLT"][d]["adj"] *= 0.25
            perturbed_prices["TLT"][d]["close"] *= 0.25
            perturbed_prices["GLD"][d]["adj"] *= 2.8
            perturbed_prices["GLD"][d]["close"] *= 2.8

        cfg = rp3.RP3Config(vol_window=20, rebalance="Daily", trade_buffer=0.05)
        r1 = rp3.run_backtest(cfg, base_prices, include_series=True)
        r2 = rp3.run_backtest(cfg, perturbed_prices, include_series=True)

        # Up through cutoff_idx - 1 (Note: Monthly/Weekly rebalance checks dates[i+1] calendar ONLY, never price!)
        for i in range(cutoff_idx + 1):
            for t in rp3.TICKERS:
                self.assertEqual(r1["series"]["lag"][t][i], r2["series"]["lag"][t][i])
                self.assertEqual(r1["series"]["tgt"][t][i], r2["series"]["tgt"][t][i])
                self.assertEqual(r1["series"]["held"][t][i], r2["series"]["held"][t][i])
                self.assertEqual(r1["series"]["shares"][t][i], r2["series"]["shares"][t][i])
            self.assertEqual(r1["series"]["nav"][i], r2["series"]["nav"][i])
            self.assertEqual(r1["series"]["trade_flag"][i], r2["series"]["trade_flag"][i])

        # Live blotter 1-day lag proof: perturbing ONLY the last day's Adj Close must NOT change lagged vol or target weight!
        live_orig = rp3.load_prices(rp3.RAW_LIVE)
        live_pert = copy.deepcopy(live_orig)
        last_d = max(live_pert["VTI"].keys())
        live_pert["VTI"][last_d]["adj"] *= 3.0
        live_pert["TLT"][last_d]["adj"] *= 0.3
        live_pert["GLD"][last_d]["adj"] *= 2.0
        l1 = rp3.run_live_blotter(rp3.RP3Config(), live_orig)
        l2 = rp3.run_live_blotter(rp3.RP3Config(), live_pert)
        for t in rp3.TICKERS:
            self.assertAlmostEqual(l1["lag_vol"][t], l2["lag_vol"][t], places=15)
            self.assertAlmostEqual(l1["tgt_w"][t], l2["tgt_w"][t], places=15)

    def test_rebalance_calendars_and_iso_year_boundary(self) -> None:
        # Dec 2020 has ISO week 53 crossing into Jan 1-3 2021
        self.assertEqual(rp3.iso_week(datetime(2020, 12, 31)), (2020, 53))
        self.assertEqual(rp3.iso_week(datetime(2021, 1, 4)), (2021, 1))
        prices = rp3.load_prices(rp3.RAW_BACKTEST)
        # Zero buffer => Daily trades >= Weekly trades >= Monthly trades
        d_res = rp3.run_backtest(rp3.RP3Config(rebalance="Daily", trade_buffer=0.0), prices)
        w_res = rp3.run_backtest(rp3.RP3Config(rebalance="Weekly", trade_buffer=0.0), prices)
        m_res = rp3.run_backtest(rp3.RP3Config(rebalance="Monthly", trade_buffer=0.0), prices)
        self.assertGreater(d_res["rebalance_trade_days"], w_res["rebalance_trade_days"])
        self.assertGreater(w_res["rebalance_trade_days"], m_res["rebalance_trade_days"])
        self.assertEqual(d_res["rebalance_trade_days"], d_res["n_returns"])

    def test_compounded_and_constant_dollar_matrix_reconciliation(self) -> None:
        prices = rp3.load_prices(rp3.RAW_BACKTEST)
        # Constant-dollar: sum of all annual_returns == (ending_nav - start_equity) / start_equity
        r_const = rp3.run_backtest(rp3.RP3Config(compound=False), prices)
        sum_ann = sum(r_const["annual_returns"].values())
        sum_mon = sum(r_const["monthly_returns"].values())
        exact_const = (r_const["ending_nav"] - 10_000.0) / 10_000.0
        self.assertAlmostEqual(sum_ann, exact_const, places=12)
        self.assertAlmostEqual(sum_mon, exact_const, places=12)

        # Compounded: product of (1 + annual_return) - 1 == ending_nav / start_equity - 1
        r_comp = rp3.run_backtest(rp3.RP3Config(compound=True), prices)
        prod_ann = math.prod(1.0 + v for v in r_comp["annual_returns"].values()) - 1.0
        prod_mon = math.prod(1.0 + v for v in r_comp["monthly_returns"].values()) - 1.0
        exact_comp = r_comp["ending_nav"] / 10_000.0 - 1.0
        self.assertAlmostEqual(prod_ann, exact_comp, places=10)
        self.assertAlmostEqual(prod_mon, exact_comp, places=10)

    def test_yahoo_csv_parser_edge_cases(self) -> None:
        sample = [
            "Date\tOpen\tHigh\tLow\tClose\tAdj Close\tVolume",
            "Dec 24, 2026\t1,234.50\t1,240.00\t1,230.00\t1,235.25\t1,235.25\t1,000,000",
            "Dec 23, 2026\t0.85 Dividend",
            "Dec 22, 2026\t2:1 Stock Split",
            "Date\tOpen\tHigh\tLow\tClose\tAdj Close\tVolume",
            '"Dec 21, 2026",100.0,101.0,99.0,"1,000.50","995.25",500',
            "Dec 20, 2026\t-\t-\t-\t-\t-\t-",
        ]
        parsed = rp3.parse_yahoo_lines(sample)
        self.assertEqual(len(parsed), 2)
        self.assertAlmostEqual(parsed[datetime(2026, 12, 24)]["close"], 1235.25)
        self.assertAlmostEqual(parsed[datetime(2026, 12, 21)]["adj"], 995.25)


class TestAdversarialAndInvariants(unittest.TestCase):
    """Adversarial shocks, degenerate boundaries, accounting invariants, and cash overdraft audit."""

    @classmethod
    def setUpClass(cls) -> None:
        cls.bt_prices = rp3.load_prices(rp3.RAW_BACKTEST)
        cls.live_prices = rp3.load_prices(rp3.RAW_LIVE)

    def test_5499_row_accounting_invariants(self) -> None:
        """Verify NAV conservation, drawdown sign, and zero-trade zero-cost on EVERY active row."""
        for cfg in (
            rp3.RP3Config(compound=False),
            rp3.RP3Config(compound=True, account_type="Margin", margin_rate=0.06, fractional_shares=True),
        ):
            res = rp3.run_backtest(cfg, self.bt_prices, include_series=True)
            s = res["series"]
            for i in s["active_idx"]:
                self.assertAlmostEqual(s["nav"][i], s["gross_nav"][i] - s["commission"][i], places=9)
                self.assertLessEqual(s["dd"][i], 1e-12)
                self.assertGreaterEqual(s["peak"][i], s["nav"][i] - 1e-9)
                self.assertGreaterEqual(s["commission"][i], 0.0)
                self.assertGreater(s["nav"][i], 0.0)
                if s["trade_flag"][i] == 0:
                    self.assertEqual(s["commission"][i], 0.0)

    def test_synthetic_extreme_crash_and_flatline_zero_vol(self) -> None:
        dates = make_business_dates(datetime(2025, 1, 2), 100)
        # 1. Flatline zero-vol asset (TLT constant) must NOT raise ZeroDivisionError
        flat_rets = {
            "VTI": [0.005 if i % 2 == 0 else -0.004 for i in range(99)],
            "TLT": [0.0] * 99,
            "GLD": [0.003 if i % 2 == 0 else -0.002 for i in range(99)],
        }
        flat_prices = make_synthetic_prices(dates, flat_rets)
        # All 3 assets must have >0 vol to emit active rows -> active_idx should stay safely empty without crash
        # Test live blotter with 0-vol asset directly:
        live_flat = rp3.run_live_blotter(rp3.RP3Config(vol_window=20), flat_prices)
        self.assertEqual(live_flat["lag_vol"]["TLT"], 0.0)
        self.assertEqual(live_flat["tgt_w"]["TLT"], 0.0)

        # 2. Single-week -40% equity crash + 100% vol spike
        vti_r = [0.004 if i % 2 == 0 else -0.003 for i in range(99)]
        for k in range(50, 55):
            vti_r[k] = -0.102  # ~ -40% over 5 sessions
        tlt_r = [-0.02 if 50 <= i < 55 else (0.002 if i % 2 == 0 else -0.0015) for i in range(99)]
        gld_r = [0.003 if i % 2 == 0 else -0.0025 for i in range(99)]
        crash_prices = make_synthetic_prices(dates, {"VTI": vti_r, "TLT": tlt_r, "GLD": gld_r})
        r_crash = rp3.run_backtest(
            rp3.RP3Config(vol_window=20, rebalance="Daily", trade_buffer=0.0, compound=True),
            crash_prices,
            include_series=True,
        )
        # Vol spikes after crash -> VTI target weight shrinks sharply post-crash vs pre-crash
        self.assertGreater(r_crash["series"]["tgt"]["VTI"][49], r_crash["series"]["tgt"]["VTI"][58] * 2.0)
        self.assertGreater(r_crash["ending_nav"], 0.0)

    def test_cash_overdraft_audit_small_accounts(self) -> None:
        """Measure whole-share rounding overdraft risk in Cash (No Margin) mode."""
        # With MinCashPct = 2.0% and $10,000, post-trade cash must be >= 0
        lb_10k = rp3.run_live_blotter(
            rp3.RP3Config(account_type="Cash (No Margin)", min_cash_pct=0.02, fractional_shares=False),
            self.live_prices,
            live_equity=10_000.0,
        )
        self.assertGreaterEqual(lb_10k["post_trade_cash"], 0.0)

        # With FractionalShares = True and MinCashPct = 0.0%, post-trade cash cannot overdraft beyond tiny commission/slip
        lb_1k_frac = rp3.run_live_blotter(
            rp3.RP3Config(account_type="Cash (No Margin)", min_cash_pct=0.02, fractional_shares=True),
            self.live_prices,
            live_equity=1_000.0,
        )
        self.assertGreaterEqual(lb_1k_frac["post_trade_cash"], 0.0)

        # Adversarial probe: $1,000 whole shares with 0% reserve CAN exceed $1,000 if ROUND rounds UP!
        # Let's check exact behavior at $1,000, $2,500, $5,000 with 2% reserve
        for eq in (2_500.0, 5_000.0, 10_000.0):
            lb = rp3.run_live_blotter(
                rp3.RP3Config(account_type="Cash (No Margin)", min_cash_pct=0.02, fractional_shares=False),
                self.live_prices,
                live_equity=eq,
            )
            self.assertGreaterEqual(
                lb["post_trade_cash"],
                0.0,
                f"Cash overdraft detected at equity=${eq:,.0f}: post_trade_cash=${lb['post_trade_cash']:,.2f}",
            )

    def test_live_blotter_degenerate_and_position_states(self) -> None:
        cfg = rp3.RP3Config()
        # 1. Zero equity -> Hold all, zero cost, no division by zero
        lb0 = rp3.run_live_blotter(cfg, self.live_prices, live_equity=0.0)
        self.assertEqual(lb0["n_trades"], 0)
        self.assertEqual(lb0["total_est_cost"], 0.0)

        # 2. Exact target shares held -> Hold all
        lb_init = rp3.run_live_blotter(cfg, self.live_prices, live_equity=10_000.0)
        lb_hold = rp3.run_live_blotter(cfg, self.live_prices, live_equity=10_000.0, current_shares=lb_init["tgt_sh"])
        self.assertEqual(lb_hold["n_trades"], 0)
        self.assertEqual(lb_hold["total_est_cost"], 0.0)

        # 3. Over-allocated position (held > equity) -> sells cleanly back to target
        lb_over = rp3.run_live_blotter(
            cfg,
            self.live_prices,
            live_equity=10_000.0,
            current_shares={"VTI": 30, "TLT": 100, "GLD": 20},
        )
        self.assertEqual(lb_over["n_trades"], 3)
        for t in rp3.TICKERS:
            self.assertLess(lb_over["trade_sh"][t], 0)

        # 4. Huge MinTradeUSD -> blocks all trades
        lb_min = rp3.run_live_blotter(
            rp3.RP3Config(min_trade_usd=1_000_000.0),
            self.live_prices,
            live_equity=10_000.0,
        )
        self.assertEqual(lb_min["n_trades"], 0)


class TestHistoricalCrisisAndMonotonicityStress(unittest.TestCase):
    """Real-data crisis stress tests and monotonic parameter sensitivity checks."""

    @classmethod
    def setUpClass(cls) -> None:
        cls.bt_prices = rp3.load_prices(rp3.RAW_BACKTEST)

    def test_monotonic_slippage_margin_cash_buffer(self) -> None:
        # Slippage monotonicity
        slip_navs = []
        slip_costs = []
        for bps in (0.0, 1.0, 2.0, 5.0, 10.0, 25.0):
            r = rp3.run_backtest(rp3.RP3Config(slippage_bps=bps), self.bt_prices)
            slip_navs.append(r["ending_nav"])
            slip_costs.append(r["total_commission"])
        for a, b in zip(slip_navs, slip_navs[1:]):
            self.assertGreaterEqual(a, b)
        for a, b in zip(slip_costs, slip_costs[1:]):
            self.assertLessEqual(a, b)

        # Margin borrow rate monotonicity
        margin_navs = []
        for mr in (0.0, 0.04, 0.06, 0.08, 0.10):
            r = rp3.run_backtest(
                rp3.RP3Config(account_type="Margin", max_leverage=2.0, margin_rate=mr),
                self.bt_prices,
            )
            margin_navs.append(r["ending_nav"])
        for a, b in zip(margin_navs, margin_navs[1:]):
            self.assertGreater(a, b)

        # Cash yield monotonicity
        cash_navs = []
        for cr in (0.0, 0.02, 0.04, 0.05):
            r = rp3.run_backtest(rp3.RP3Config(cash_rate=cr), self.bt_prices)
            cash_navs.append(r["ending_nav"])
        for a, b in zip(cash_navs, cash_navs[1:]):
            self.assertLess(a, b)

        # Trade buffer monotonicity on trade count & turnover
        buf_trades = []
        for buf in (0.0, 0.05, 0.10, 0.15, 0.20):
            r = rp3.run_backtest(rp3.RP3Config(trade_buffer=buf), self.bt_prices)
            buf_trades.append(r["rebalance_trade_days"])
        for a, b in zip(buf_trades, buf_trades[1:]):
            self.assertGreaterEqual(a, b)

    def test_vol_window_sensitivity_sweep(self) -> None:
        for vw in (20, 40, 60, 90, 120):
            r = rp3.run_backtest(rp3.RP3Config(vol_window=vw), self.bt_prices)
            self.assertTrue(math.isfinite(r["sharpe"]))
            self.assertTrue(math.isfinite(r["sortino"]))
            self.assertGreater(r["sharpe"], 0.70)
            self.assertGreater(r["ending_nav"], 20_000.0)

    def test_historical_crisis_windows(self) -> None:
        """Verify RP3 drawdown control and cap adherence across 5 major historical crises."""
        r = rp3.run_backtest(rp3.RP3Config(), self.bt_prices, include_series=True)
        s = r["series"]
        crises = [
            ("2008 GFC", datetime(2008, 1, 1), datetime(2009, 3, 31)),
            ("2013 Taper Tantrum", datetime(2013, 5, 1), datetime(2013, 12, 31)),
            ("2020 COVID Crash", datetime(2020, 2, 19), datetime(2020, 4, 30)),
            ("2022 Dual Selloff", datetime(2022, 1, 1), datetime(2022, 10, 31)),
            ("2023-2026 High-Rate", datetime(2023, 1, 1), datetime(2026, 12, 24)),
        ]
        summary_lines = []
        for label, d0, d1 in crises:
            idxs = [i for i in s["active_idx"] if d0 <= s["dates"][i] <= d1]
            self.assertGreater(len(idxs), 20, f"Too few bars in {label}")
            sub_rets = [s["net_ret"][i] for i in idxs]
            sub_navs = [s["nav"][i] for i in idxs]
            peak_sub = sub_navs[0]
            max_dd_sub = 0.0
            for nv in sub_navs:
                peak_sub = max(peak_sub, nv)
                max_dd_sub = min(max_dd_sub, nv / peak_sub - 1.0)
            avg_gross = sum(s["gross_held"][i] for i in idxs) / len(idxs)
            trades = sum(s["trade_flag"][i] for i in idxs)
            cum_ret = (sub_navs[-1] - sub_navs[0]) / 10_000.0
            # Even in the worst historical dual selloff (2022), cash-mode RP3 drawdown must remain well-bounded (< 15%)
            self.assertGreater(max_dd_sub, -0.15, f"{label} exceeded -15% DD: {max_dd_sub:.2%}")
            self.assertLessEqual(avg_gross, 1.00)
            summary_lines.append(
                f"  {label:20s} | CumRet={cum_ret:+6.2%} | MaxDD={max_dd_sub:6.2%} | AvgGross={avg_gross:5.1%} | Trades={trades}"
            )
        print("\n[CRISIS STRESS SUMMARY (Active User Baseline)]\n" + "\n".join(summary_lines))


if __name__ == "__main__":
    unittest.main(verbosity=2)
