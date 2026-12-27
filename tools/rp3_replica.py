"""Independent RP3 replica matching the Excel Engine, Backtest, and Live blotter rules."""

from __future__ import annotations

import json
import math
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
RAW_BACKTEST = ROOT / "data" / "backtest" / "raw"
RAW_LIVE = ROOT / "data" / "live" / "raw"
TICKERS = ("VTI", "TLT", "GLD")


@dataclass(frozen=True)
class RP3Config:
    target_vol: dict[str, float] = field(
        default_factory=lambda: {"VTI": 0.05, "TLT": 0.05, "GLD": 0.05}
    )
    vol_window: int = 60
    max_leverage: float = 2.0
    trade_buffer: float = 0.10
    rebalance: str = "Monthly"  # "Daily", "Weekly", "Monthly"
    start_equity: float = 10_000.0
    compound: bool = False
    comm_per_share: float = 0.005
    min_comm: float = 1.0
    max_comm_pct: float = 0.01
    account_type: str = "Cash (No Margin)"  # "Cash (No Margin)" or "Margin"
    min_cash_pct: float = 0.02
    slippage_bps: float = 1.0
    cash_rate: float = 0.00
    min_trade_usd: float = 0.0
    margin_rate: float = 0.00
    fractional_shares: bool = False
    order_type: str = "MOC"

    @property
    def effective_max_leverage(self) -> float:
        if self.account_type == "Cash (No Margin)":
            return min(self.max_leverage, max(0.0, 1.0 - self.min_cash_pct))
        return self.max_leverage


def parse_yahoo_lines(lines: list[str]) -> dict[datetime, dict[str, float]]:
    """Parse Yahoo Finance tab- or comma-delimited history (mirrors fnCleanYahoo.pq)."""
    rows: dict[datetime, dict[str, float]] = {}
    for raw in lines:
        line = raw.strip()
        if not line:
            continue
        if "\t" in line:
            parts = [p.strip() for p in line.split("\t")]
        else:
            # Handle quoted comma-formatted dates like "Dec 24, 2026",364.72,...
            parts = _split_csv_line(line)
        if len(parts) < 6:
            continue
        date_text, second = parts[0].strip('"'), parts[1].strip('"')
        if date_text.lower() == "date" or date_text.startswith("Date,"):
            continue
        if "Dividend" in second or "Split" in second:
            continue
        close_str = parts[4].strip('"').replace(",", "")
        adj_str = parts[5].strip('"').replace(",", "")
        if not close_str or close_str == "-" or not adj_str or adj_str == "-":
            continue
        date = _parse_date(date_text)
        rows[date] = {"close": float(close_str), "adj": float(adj_str)}
    return rows


def _split_csv_line(line: str) -> list[str]:
    out: list[str] = []
    cur: list[str] = []
    in_quotes = False
    for ch in line:
        if ch == '"':
            in_quotes = not in_quotes
        elif ch == "," and not in_quotes:
            out.append("".join(cur).strip())
            cur = []
        else:
            cur.append(ch)
    out.append("".join(cur).strip())
    return out


def _parse_date(text: str) -> datetime:
    for fmt in ("%b %d, %Y", "%Y-%m-%d", "%m/%d/%Y"):
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            continue
    raise ValueError(f"Unsupported date format: {text!r}")


def parse_yahoo(path: Path) -> dict[datetime, dict[str, float]]:
    with path.open(encoding="utf-8") as handle:
        return parse_yahoo_lines(handle.readlines())


def load_prices(raw_dir: Path = RAW_BACKTEST) -> dict[str, dict[datetime, dict[str, float]]]:
    return {ticker: parse_yahoo(raw_dir / f"{ticker}.csv") for ticker in TICKERS}


def sample_stdev(values: list[float]) -> float:
    n = len(values)
    if n < 2:
        return 0.0
    mean = sum(values) / n
    var = sum((x - mean) ** 2 for x in values) / (n - 1)
    return math.sqrt(var)


def percentile_inc(values: list[float], q: float) -> float:
    """Matches Excel PERCENTILE.INC(values, q)."""
    s = sorted(values)
    n = len(s)
    if n == 0:
        return 0.0
    if n == 1:
        return s[0]
    pos = q * (n - 1)
    lo = int(math.floor(pos))
    hi = int(math.ceil(pos))
    if lo == hi:
        return s[lo]
    return s[lo] + (pos - lo) * (s[hi] - s[lo])


def iso_week(date: datetime) -> tuple[int, int]:
    iso = date.isocalendar()
    return iso.year, iso.week


def excel_round(value: float, digits: int = 0) -> float:
    """Exact Excel ROUND(value, digits): half away from zero."""
    q = Decimal("1") if digits == 0 else Decimal(f"1e-{digits}")
    d = Decimal(str(value)).quantize(q, rounding=ROUND_HALF_UP)
    return int(d) if digits == 0 else float(d)


def order_commission(shares: float, price: float, cfg: RP3Config) -> float:
    qty = abs(shares)
    if qty == 0:
        return 0.0
    raw = max(cfg.min_comm, cfg.comm_per_share * qty)
    return min(cfg.max_comm_pct * qty * price, raw)


def run_backtest(
    cfg: RP3Config | None = None,
    prices: dict[str, dict[datetime, dict[str, float]]] | None = None,
    include_series: bool = False,
) -> dict[str, Any]:
    cfg = cfg or RP3Config()
    prices = prices if prices is not None else load_prices(RAW_BACKTEST)
    eff_cap = cfg.effective_max_leverage
    round_digits = 4 if cfg.fractional_shares else 0

    dates = sorted(set.intersection(*(set(prices[t]) for t in TICKERS)))
    adj = {t: [prices[t][d]["adj"] for d in dates] for t in TICKERS}
    close = {t: [prices[t][d]["close"] for d in dates] for t in TICKERS}
    n = len(dates)

    logret: dict[str, list[float | None]] = {t: [None] * n for t in TICKERS}
    vol: dict[str, list[float | None]] = {t: [None] * n for t in TICKERS}
    lag: dict[str, list[float | None]] = {t: [None] * n for t in TICKERS}
    unc: dict[str, list[float | None]] = {t: [None] * n for t in TICKERS}
    tgt: dict[str, list[float | None]] = {t: [None] * n for t in TICKERS}
    held: dict[str, list[float | None]] = {t: [None] * n for t in TICKERS}

    port_ret: list[float | None] = [None] * n
    gross_nav_arr: list[float | None] = [None] * n
    nav: list[float | None] = [None] * n
    peak: list[float | None] = [None] * n
    dd: list[float | None] = [None] * n
    turnover: list[float | None] = [None] * n
    rebal: list[int | None] = [None] * n
    trade_flag: list[int | None] = [None] * n
    gross_unc_arr: list[float | None] = [None] * n
    gross_tgt: list[float | None] = [None] * n
    gross_held: list[float | None] = [None] * n
    shares: dict[str, list[float | None]] = {t: [None] * n for t in TICKERS}
    commission: list[float | None] = [None] * n
    net_ret: list[float | None] = [None] * n

    for i in range(1, n):
        for t in TICKERS:
            logret[t][i] = math.log(adj[t][i] / adj[t][i - 1])

    for i in range(n):
        for t in TICKERS:
            window = [
                logret[t][j]
                for j in range(max(1, i - cfg.vol_window + 1), i + 1)
                if logret[t][j] is not None
            ]
            counted = sum(1 for j in range(1, i + 1) if logret[t][j] is not None)
            if counted < cfg.vol_window:
                vol[t][i] = None
            else:
                vol[t][i] = sample_stdev(window) * math.sqrt(252)
            if i == 0 or vol[t][i - 1] is None:
                lag[t][i] = None
            else:
                lag[t][i] = vol[t][i - 1]
            if lag[t][i] is None or lag[t][i] <= 0:
                unc[t][i] = None
            else:
                unc[t][i] = cfg.target_vol[t] / lag[t][i]

        if any(unc[t][i] is None for t in TICKERS):
            continue

        gross_unc = sum(unc[t][i] for t in TICKERS)
        gross_unc_arr[i] = gross_unc
        for t in TICKERS:
            tgt[t][i] = (
                unc[t][i] * eff_cap / gross_unc
                if gross_unc > eff_cap and gross_unc > 0
                else unc[t][i]
            )
        gross_tgt[i] = sum(tgt[t][i] for t in TICKERS)

        if cfg.rebalance == "Daily":
            rebal[i] = 1
        elif cfg.rebalance == "Weekly":
            last = i == n - 1
            week_change = (not last) and iso_week(dates[i + 1]) != iso_week(dates[i])
            rebal[i] = 1 if last or week_change else 0
        else:
            last = i == n - 1
            month_change = (not last) and dates[i + 1].month != dates[i].month
            rebal[i] = 1 if last or month_change else 0

        prior_held = all(held[t][i - 1] is not None for t in TICKERS) if i > 0 else False
        if prior_held:
            port_ret[i] = sum(
                held[t][i - 1] * (adj[t][i] / adj[t][i - 1] - 1) for t in TICKERS
            )
        else:
            port_ret[i] = None

        if nav[i - 1] is None:
            gross_nav = cfg.start_equity
        else:
            cash_ret = max(0.0, 1.0 - gross_held[i - 1]) * (cfg.cash_rate / 252.0)
            margin_drag = max(0.0, gross_held[i - 1] - 1.0) * (cfg.margin_rate / 252.0)
            if cfg.compound:
                gross_nav = nav[i - 1] * (1.0 + port_ret[i] + cash_ret - margin_drag)
            else:
                gross_nav = nav[i - 1] + cfg.start_equity * (
                    port_ret[i] + cash_ret - margin_drag
                )
        gross_nav_arr[i] = gross_nav

        sizing = gross_nav if cfg.compound else cfg.start_equity

        if not prior_held:
            for t in TICKERS:
                held[t][i] = tgt[t][i]
            trade_flag[i] = 1
            turnover[i] = gross_tgt[i]
        else:
            drifted = {
                t: held[t][i - 1] * (adj[t][i] / adj[t][i - 1]) / (1.0 + port_ret[i])
                for t in TICKERS
            }
            breach = any(abs(drifted[t] - tgt[t][i]) > cfg.trade_buffer / 2.0 for t in TICKERS)
            est_notional = sum(abs(tgt[t][i] - drifted[t]) for t in TICKERS) * sizing
            if rebal[i] == 1 and breach and est_notional >= cfg.min_trade_usd:
                for t in TICKERS:
                    held[t][i] = tgt[t][i]
                trade_flag[i] = 1
                turnover[i] = sum(abs(tgt[t][i] - drifted[t]) for t in TICKERS)
            else:
                for t in TICKERS:
                    held[t][i] = drifted[t]
                trade_flag[i] = 0
                turnover[i] = 0.0

        gross_held[i] = sum(held[t][i] for t in TICKERS)

        prior_shares = all(shares[t][i - 1] is not None for t in TICKERS) if i > 0 else False
        if (not prior_shares) or trade_flag[i] == 1:
            for t in TICKERS:
                shares[t][i] = excel_round(held[t][i] * sizing / close[t][i], round_digits)
        else:
            for t in TICKERS:
                shares[t][i] = shares[t][i - 1]

        slip_rate = cfg.slippage_bps / 10_000.0
        if not prior_shares:
            commission[i] = sum(
                order_commission(shares[t][i], close[t][i], cfg)
                + abs(shares[t][i]) * close[t][i] * slip_rate
                for t in TICKERS
            )
        elif trade_flag[i] == 1:
            commission[i] = sum(
                order_commission(shares[t][i] - shares[t][i - 1], close[t][i], cfg)
                + abs(shares[t][i] - shares[t][i - 1]) * close[t][i] * slip_rate
                for t in TICKERS
            )
        else:
            commission[i] = 0.0

        nav[i] = gross_nav - commission[i]
        if nav[i - 1] is None:
            net_ret[i] = (
                (nav[i] / cfg.start_equity - 1.0)
                if cfg.compound
                else (nav[i] - cfg.start_equity) / cfg.start_equity
            )
        elif cfg.compound:
            net_ret[i] = nav[i] / nav[i - 1] - 1.0
        else:
            net_ret[i] = (nav[i] - nav[i - 1]) / cfg.start_equity

        peak[i] = nav[i] if peak[i - 1] is None else max(peak[i - 1], nav[i])
        dd[i] = nav[i] / peak[i] - 1.0 if peak[i] > 0 else 0.0

    active_idx = [i for i in range(n) if net_ret[i] is not None]
    rets = [net_ret[i] for i in active_idx]
    turns = [turnover[i] for i in active_idx]
    dds = [dd[i] for i in active_idx]
    navs = [nav[i] for i in active_idx]
    held_gross = [gross_held[i] for i in active_idx]
    unc_gross = [gross_unc_arr[i] for i in active_idx]
    tflags = [trade_flag[i] for i in active_idx]

    mean_ret = sum(rets) / len(rets)
    ann_return = mean_ret * 252.0
    ann_vol = sample_stdev(rets) * math.sqrt(252.0)
    sharpe = (ann_return / ann_vol) if ann_vol > 0 else None
    downside_var = sum(r * r for r in rets if r < 0) / len(rets)
    downside_ann = math.sqrt(downside_var) * math.sqrt(252.0)
    sortino = (ann_return / downside_ann) if downside_ann > 0 else None
    max_dd = min(dds)
    calmar = (ann_return / abs(max_dd)) if max_dd < 0 else None
    avg_dd = sum(dds) / len(dds)
    pct_days_in_dd = sum(1 for d in dds if d < 0) / len(dds)

    cur_dd_days = 0
    longest_dd_days = 0
    for d in dds:
        if d < 0:
            cur_dd_days += 1
            if cur_dd_days > longest_dd_days:
                longest_dd_days = cur_dd_days
        else:
            cur_dd_days = 0

    var_95 = percentile_inc(rets, 0.05)
    cap_binding_pct = sum(1 for g in unc_gross if g > eff_cap) / len(unc_gross)
    rebalance_trade_days = sum(tflags)

    # Monthly & annual return matrix (mirrors Backtest!B4:N25)
    monthly_buckets: dict[tuple[int, int], list[float]] = {}
    annual_buckets: dict[int, list[float]] = {}
    for i in active_idx:
        d = dates[i]
        r = net_ret[i]
        monthly_buckets.setdefault((d.year, d.month), []).append(r)
        annual_buckets.setdefault(d.year, []).append(r)

    if cfg.compound:
        monthly_returns = {
            f"{y}-{m:02d}": math.exp(sum(math.log(1.0 + r) for r in rs)) - 1.0
            for (y, m), rs in sorted(monthly_buckets.items())
        }
        annual_returns = {
            str(y): math.exp(sum(math.log(1.0 + r) for r in rs)) - 1.0
            for y, rs in sorted(annual_buckets.items())
        }
    else:
        monthly_returns = {
            f"{y}-{m:02d}": sum(rs)
            for (y, m), rs in sorted(monthly_buckets.items())
        }
        annual_returns = {
            str(y): sum(rs) for y, rs in sorted(annual_buckets.items())
        }

    years = (dates[-1] - dates[1]).days / 365.25
    turnover_half_calendar = 0.5 * sum(turns) / years
    turnover_one_way_252 = (sum(turns) / len(turns)) * 252.0
    first_trade = active_idx[0]
    last = active_idx[-1]

    result: dict[str, Any] = {
        "n_dates": n,
        "first_date": dates[0].strftime("%Y-%m-%d"),
        "last_date": dates[-1].strftime("%Y-%m-%d"),
        "first_trade_date": dates[first_trade].strftime("%Y-%m-%d"),
        "first_trade_row_excel": first_trade + 2,
        "ann_return": ann_return,
        "ann_vol": ann_vol,
        "sharpe": sharpe,
        "sortino": sortino,
        "calmar": calmar,
        "max_dd": max_dd,
        "avg_dd": avg_dd,
        "longest_dd_days": longest_dd_days,
        "pct_days_in_dd": pct_days_in_dd,
        "var_95": var_95,
        "ending_nav": navs[-1],
        "n_returns": len(rets),
        "turnover_half_calendar": turnover_half_calendar,
        "turnover_one_way_252": turnover_one_way_252,
        "mean_gross": sum(held_gross) / len(held_gross),
        "max_gross": max(held_gross),
        "cap_binding_pct": cap_binding_pct,
        "rebalance_trade_days": rebalance_trade_days,
        "last_lag_vol": {t: lag[t][last] for t in TICKERS},
        "last_target": {t: tgt[t][last] for t in TICKERS},
        "last_held": {t: held[t][last] for t in TICKERS},
        "last_gross_tgt": gross_tgt[last],
        "last_nav": nav[last],
        "last_dd": dd[last],
        "last_close": {t: close[t][last] for t in TICKERS},
        "first_trade_weights": {t: held[t][first_trade] for t in TICKERS},
        "first_trade_nav": nav[first_trade],
        "first_trade_turnover": turnover[first_trade],
        "first_trade_commission": commission[first_trade],
        "first_trade_shares": {t: shares[t][first_trade] for t in TICKERS},
        "total_commission": sum(commission[i] for i in active_idx),
        "last_shares": {t: shares[t][last] for t in TICKERS},
        "last_commission": commission[last],
        "scaled_10_return": (ann_return * 0.1 / ann_vol) if ann_vol > 0 else None,
        "scaled_10_dd": (max_dd * 0.1 / ann_vol) if ann_vol > 0 else None,
        "monthly_returns": monthly_returns,
        "annual_returns": annual_returns,
    }

    if include_series:
        result["series"] = {
            "dates": dates,
            "active_idx": active_idx,
            "adj": adj,
            "close": close,
            "lag": lag,
            "unc": unc,
            "tgt": tgt,
            "held": held,
            "gross_unc": gross_unc_arr,
            "gross_held": gross_held,
            "gross_nav": gross_nav_arr,
            "nav": nav,
            "peak": peak,
            "dd": dd,
            "trade_flag": trade_flag,
            "commission": commission,
            "net_ret": net_ret,
            "shares": shares,
        }

    return result


def run_live_blotter(
    cfg: RP3Config | None = None,
    live_prices: dict[str, dict[datetime, dict[str, float]]] | None = None,
    live_equity: float = 10_000.0,
    current_shares: dict[str, float] | None = None,
) -> dict[str, Any]:
    """Mirror the Live tab sizing, buffer gating, cash calculation, and cost estimation."""
    cfg = cfg or RP3Config()
    live_prices = live_prices if live_prices is not None else load_prices(RAW_LIVE)
    current_shares = current_shares or {t: 0.0 for t in TICKERS}
    eff_cap = cfg.effective_max_leverage
    round_digits = 4 if cfg.fractional_shares else 0

    latest_dates = {t: max(live_prices[t].keys()) for t in TICKERS}
    is_synced = len(set(latest_dates.values())) == 1
    dates = sorted(set.intersection(*(set(live_prices[t]) for t in TICKERS)))
    last_idx = len(dates) - 1
    as_of = dates[last_idx]

    lag_vol: dict[str, float] = {}
    unc_w: dict[str, float] = {}
    close_px: dict[str, float] = {}
    adj_px: dict[str, float] = {}
    for t in TICKERS:
        adj_series = [live_prices[t][d]["adj"] for d in dates]
        close_px[t] = live_prices[t][as_of]["close"]
        adj_px[t] = live_prices[t][as_of]["adj"]
        # Live!D5 uses lagged log returns from (last_idx - vol_window) .. (last_idx - 1)
        log_rets = [
            math.log(adj_series[j] / adj_series[j - 1])
            for j in range(last_idx - cfg.vol_window, last_idx)
        ]
        lag_vol[t] = sample_stdev(log_rets) * math.sqrt(252.0)
        unc_w[t] = (cfg.target_vol[t] / lag_vol[t]) if lag_vol[t] > 0 else 0.0

    gross_unc = sum(unc_w.values())
    tgt_w = {
        t: (unc_w[t] * eff_cap / gross_unc if gross_unc > eff_cap and gross_unc > 0 else unc_w[t])
        for t in TICKERS
    }
    curr_w = {
        t: (0.0 if live_equity <= 0 else current_shares[t] * close_px[t] / live_equity)
        for t in TICKERS
    }
    tgt_val = {t: tgt_w[t] * live_equity for t in TICKERS}
    tgt_sh = {t: excel_round(tgt_val[t] / close_px[t], round_digits) for t in TICKERS}
    trade_sh = {t: tgt_sh[t] - current_shares[t] for t in TICKERS}
    trade_val = {t: trade_sh[t] * close_px[t] for t in TICKERS}

    breach_notional = sum(
        abs(trade_val[t])
        for t in TICKERS
        if abs(curr_w[t] - tgt_w[t]) > cfg.trade_buffer / 2.0
    )
    decision: dict[str, str] = {}
    est_cost: dict[str, float] = {}
    slip_rate = cfg.slippage_bps / 10_000.0
    for t in TICKERS:
        if (
            is_synced
            and abs(curr_w[t] - tgt_w[t]) > cfg.trade_buffer / 2.0
            and trade_sh[t] != 0
            and breach_notional >= cfg.min_trade_usd
        ):
            decision[t] = "Trade"
            est_cost[t] = (
                order_commission(trade_sh[t], close_px[t], cfg)
                + abs(trade_sh[t]) * close_px[t] * slip_rate
            )
        else:
            decision[t] = "Hold"
            est_cost[t] = 0.0

    cash_before = live_equity - sum(current_shares[t] * close_px[t] for t in TICKERS)
    post_trade_notional = sum(
        (tgt_sh[t] if decision[t] == "Trade" else current_shares[t]) * close_px[t]
        for t in TICKERS
    )
    post_trade_cash = live_equity - post_trade_notional - sum(est_cost.values())

    return {
        "as_of": as_of.strftime("%Y-%m-%d"),
        "latest_dates": {t: d.strftime("%Y-%m-%d") for t, d in latest_dates.items()},
        "is_synced": is_synced,
        "close": close_px,
        "adj": adj_px,
        "lag_vol": lag_vol,
        "gross_unc": gross_unc,
        "tgt_w": tgt_w,
        "curr_w": curr_w,
        "tgt_val": tgt_val,
        "tgt_sh": tgt_sh,
        "curr_sh": dict(current_shares),
        "trade_sh": trade_sh,
        "trade_val": trade_val,
        "decision": decision,
        "est_cost": est_cost,
        "total_est_cost": sum(est_cost.values()),
        "total_trade_val": sum(trade_val.values()),
        "cash_before": cash_before,
        "post_trade_notional": post_trade_notional,
        "post_trade_cash": post_trade_cash,
        "n_trades": sum(1 for d in decision.values() if d == "Trade"),
    }


def run() -> dict[str, Any]:
    return run_backtest(RP3Config())


if __name__ == "__main__":
    result = run()
    out = ROOT / "tools" / "rp3_replica_result.json"
    out.write_text(json.dumps(result, indent=2), encoding="utf-8")
    print(json.dumps({k: v for k, v in result.items() if k not in ("monthly_returns", "annual_returns")}, indent=2))
