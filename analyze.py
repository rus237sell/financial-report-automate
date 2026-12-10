"""
analyze.py -- automatic financial analysis (v2).

Given current- and prior-period statement-line totals, this module produces
what a CFO would ask for before the board meeting:

  * variance analysis  -- $ and % change by line, with movers flagged
  * red flags          -- rule-based warnings (margin compression, AR
                          outpacing revenue, thin liquidity, ...)
  * narrative          -- plain-English bullets summarizing the period

All thresholds are parameters, not hard-coded magic, so the analyzer can
be tuned without touching the rules.
"""

from __future__ import annotations


def _pct(cur: float, prior: float) -> float | None:
    if prior == 0:
        return None
    return (cur - prior) / abs(prior)


def variance_rows(cur: dict, prior: dict | None,
                  pct_threshold: float = 0.10,
                  abs_threshold: float = 1000.0) -> list[dict]:
    """One row per statement line: current, prior, $ change, % change, flag."""
    rows = []
    for line in cur:
        c = cur.get(line, 0.0)
        p = (prior or {}).get(line, 0.0)
        change = c - p
        pct = _pct(c, p)
        flagged = (
            prior is not None
            and abs(change) >= abs_threshold
            and pct is not None
            and abs(pct) >= pct_threshold
        )
        rows.append({
            "line": line, "current": c, "prior": p,
            "change": change, "pct": pct, "flagged": flagged,
        })
    # Biggest absolute movers first.
    rows.sort(key=lambda r: (-abs(r["change"]), r["line"]))
    return rows


def kpis(totals: dict) -> dict[str, float | None]:
    """The eighteen dashboard KPIs from statement-line totals."""
    rev = totals.get("Revenue", 0) or 0
    gp = totals.get("Revenue", 0) - totals.get("Cost of Goods Sold", 0)
    opex = sum(totals.get(l, 0) for l in [
        "Salaries & Wages", "Payroll Taxes & Benefits", "Rent & Facilities",
        "Professional Fees", "Sales & Marketing",
        "Depreciation & Amortization", "Interest Expense",
        "Other Operating Expenses"])
    oi = gp - opex
    ni = oi + totals.get("Other Income (Expense), net", 0)
    ie = totals.get("Interest Expense", 0) or 0
    cash = totals.get("Cash & Cash Equivalents", 0) or 0
    ar = totals.get("Accounts Receivable", 0) or 0
    inv = totals.get("Inventory", 0) or 0
    ap = totals.get("Accounts Payable", 0) or 0
    cpltd = totals.get("Current Portion of Long-Term Debt", 0) or 0
    cogs = totals.get("Cost of Goods Sold", 0) or 0
    # This engine's operating income sits below interest (interest is in the
    # opex sum above), so EBIT = operating income + interest expense.
    ebit = oi + ie
    ca = sum(totals.get(l, 0) for l in [
        "Cash & Cash Equivalents", "Accounts Receivable", "Inventory",
        "Prepaid Expenses", "Other Current Assets"])
    cl = sum(totals.get(l, 0) for l in [
        "Accounts Payable", "Accrued Expenses", "Deferred Revenue",
        "Current Portion of Long-Term Debt", "Other Current Liabilities"])
    tl = cl + totals.get("Long-Term Debt", 0) + totals.get(
        "Other Noncurrent Liabilities", 0)
    eq = totals.get("Common Stock", 0) + totals.get(
        "Retained Earnings, Beginning", 0) + ni
    # Total assets = current assets + net PP&E + other noncurrent assets.
    # This is the one balance-sheet total the other KPIs never needed:
    # D/E divides liabilities by equity, but nothing divided by assets.
    ta = ca + totals.get("Property & Equipment, net", 0) + totals.get(
        "Other Noncurrent Assets", 0)
    return {
        "Net Profit Margin": (ni / rev) if rev else None,
        "Gross Margin": (gp / rev) if rev else None,
        "Operating Margin": (oi / rev) if rev else None,
        "Operating Expense Ratio": (opex / rev) if rev else None,
        "Current Ratio": (ca / cl) if cl else None,
        "Debt to Equity": (tl / eq) if eq else None,
        "Interest Coverage": (ebit / ie) if ie else None,
        "Cash Runway": (cash / (opex / 12)) if opex else None,
        # DSO uses annualized daily sales: monthly revenue is one-twelfth of
        # the annual run-rate, so AR / (rev * 12 / 365).
        "Days Sales Outstanding": (ar / (rev * 12 / 365)) if rev else None,
        # Cash conversion cycle: days cash is tied up between paying
        # suppliers and collecting from customers = DSO + DIO - DPO, where
        # DIO/DPO run inventory and payables against annualized daily COGS
        # the same way DSO runs receivables against daily sales.
        "Cash Conversion Cycle": _ccc(rev, cogs, ar, inv, ap),
        # Quick ratio: only the most liquid current assets (cash +
        # receivables) against current liabilities -- no inventory or
        # prepaids, which cannot be sold or recovered on short notice.
        "Quick Ratio": ((cash + ar) / cl) if cl else None,
        # Cash ratio: cash alone against current liabilities -- the
        # strictest liquidity test, one notch below the quick ratio
        # (which also counts receivables). By construction it must
        # satisfy cash ratio = quick ratio - AR / CL, so it
        # cross-checks the quick ratio, and cash ratio x CL must
        # return the cash balance itself. None when there are no
        # current liabilities to cover.
        "Cash Ratio": (cash / cl) if cl else None,
        # Debt service coverage: EBIT against the period's debt service --
        # interest plus scheduled principal. The current portion of LTD is
        # the principal due over the next 12 months, so one month of it is
        # CPLTD / 12, matching the monthly interest expense.
        "Debt Service Coverage": _dscr(ebit, ie, cpltd),
        # Equity ratio: the share of total assets funded by equity rather
        # than creditors. The complement of the liabilities share, so it
        # is NOT 1 / (1 + D/E) unless the balance sheet balances -- when
        # it does not, the two disagree and that disagreement is itself
        # a check (see test). None when there are no assets to fund.
        "Equity Ratio": (eq / ta) if ta else None,
        # Return on assets: net income per dollar of total assets -- the
        # earnings counterpart to the equity ratio's funding share, on
        # the same denominator. By construction it must satisfy the
        # DuPont identity ROA = net margin x (revenue / total assets),
        # and ROA / equity ratio = return on equity, so it cross-checks
        # both the margin KPIs and the v6 solvency pair. None when
        # there are no assets to earn on.
        "Return on Assets": (ni / ta) if ta else None,
        # Return on equity: net income per dollar of equity -- the
        # leverage-adjusted counterpart to ROA. By construction it must
        # satisfy ROE = ROA / equity ratio, and the three-factor DuPont
        # identity ROE = net margin x asset turnover x (assets / equity),
        # so it cross-checks the margin, turnover, and solvency KPIs at
        # once. None when there is no equity to earn on.
        "Return on Equity": (ni / eq) if eq else None,
        # Asset turnover: revenue per dollar of total assets -- the
        # middle DuPont factor, previously only implied inside the ROA
        # and ROE identities. On its own it separates "earns a lot per
        # sale" from "sells a lot per asset dollar": ROA must equal
        # net margin x asset turnover, and ROE must equal ROA x
        # (assets / equity), so it cross-checks both. None when there
        # are no assets to turn over.
        "Asset Turnover": (rev / ta) if ta else None,
        # Debt ratio: total liabilities per dollar of total assets --
        # the creditor counterpart to the equity ratio. On a balanced
        # sheet debt ratio + equity ratio must equal 1, and debt ratio
        # must equal (D/E) / (1 + D/E), so it cross-checks both
        # solvency KPIs; off a balanced sheet the gap vs 1 - equity
        # ratio is itself a check. None when there are no assets.
        "Debt Ratio": (tl / ta) if ta else None,
        # Balance gap: total assets minus (total liabilities + equity).
        # Zero on a balanced sheet; the equity/debt ratio identities
        # above silently assume that, so the gap is surfaced on its
        # own -- a non-zero gap means an unmapped or mis-signed line,
        # not a solvency signal. _balance_gap_pct is None with no assets.
        "_balance_gap": ta - (tl + eq),
        "_balance_gap_pct": ((ta - (tl + eq)) / ta) if ta else None,
        "_revenue": rev, "_net_income": ni, "_opex": opex, "_cash": cash,
        "_total_assets": ta, "_equity": eq, "_total_liabilities": tl,
        "_ar": ar, "_inventory": inv, "_ap": ap, "_cogs": cogs,
        "_dio": (inv / (cogs * 12 / 365)) if cogs else None,
        "_dpo": (ap / (cogs * 12 / 365)) if cogs else None,
    }


def _dscr(ebit: float, interest: float, cpltd: float) -> float | None:
    """EBIT / (interest + CPLTD/12), or None when there is no debt service."""
    service = interest + cpltd / 12
    if not service:
        return None
    return ebit / service


def _ccc(rev: float, cogs: float, ar: float, inv: float,
         ap: float) -> float | None:
    """DSO + DIO - DPO in days, or None when revenue or COGS is missing."""
    if not rev or not cogs:
        return None
    return (ar / (rev * 12 / 365) + inv / (cogs * 12 / 365)
            - ap / (cogs * 12 / 365))


def red_flags(cur: dict, prior: dict | None,
              cur_k: dict, prior_k: dict | None) -> list[tuple[str, str]]:
    """Return [(severity, message)] -- 'high', 'medium', or 'low'."""
    flags: list[tuple[str, str]] = []

    def pp_move(key):
        if prior_k and cur_k.get(key) is not None and prior_k.get(key) is not None:
            return (cur_k[key] - prior_k[key]) * 100
        return None

    if prior is not None:
        npm = pp_move("Net Profit Margin")
        if npm is not None and npm <= -2:
            flags.append(("high",
                          f"Net margin compressed {abs(npm):.1f}pp vs prior period."))
        rev_pct = _pct(cur.get("Revenue", 0), prior.get("Revenue", 0))
        if rev_pct is not None and rev_pct <= -0.05:
            flags.append(("high", f"Revenue declined {abs(rev_pct):.1%} vs prior period."))
        opex_pct = _pct(cur_k["_opex"], (prior_k or {}).get("_opex", 0))
        if (rev_pct is not None and opex_pct is not None
                and opex_pct - rev_pct > 0.03):
            flags.append(("medium",
                          "Operating expenses growing faster than revenue."))
        ar_pct = _pct(cur.get("Accounts Receivable", 0),
                      prior.get("Accounts Receivable", 0))
        if (rev_pct is not None and ar_pct is not None
                and ar_pct - rev_pct > 0.05):
            flags.append(("medium",
                          "Receivables outpacing revenue -- collection risk building."))
        gm = pp_move("Gross Margin")
        if gm is not None and gm <= -2:
            flags.append(("medium",
                          f"Gross margin compressed {abs(gm):.1f}pp -- check pricing/COGS."))

    cash = cur_k["_cash"]
    rw = cur_k.get("Cash Runway")
    if cash < 0:
        flags.append(("high", "Cash balance is negative -- immediate attention."))
    elif rw is not None and rw < 3:
        sev = "high" if rw < 1 else "medium"
        flags.append((sev,
                      f"Cash runway {rw:.1f} months -- less than 3 months "
                      "of operating expenses covered."))

    cr, dte = cur_k.get("Current Ratio"), cur_k.get("Debt to Equity")
    if cr is not None and cr < 1.5:
        flags.append(("medium", f"Current ratio {cr:.2f} -- liquidity is thin."))
    qr = cur_k.get("Quick Ratio")
    if qr is not None and qr < 1.0:
        flags.append(("high" if qr < 0.5 else "medium",
                      f"Quick ratio {qr:.2f} -- cash and receivables alone "
                      "do not cover current liabilities."))
    cashr = cur_k.get("Cash Ratio")
    if cashr is not None and cashr < 0.20:
        flags.append(("high" if cashr < 0.10 else "medium",
                      f"Cash ratio {cashr:.2f} -- cash alone covers "
                      "only a small share of current liabilities."))
    if dte is not None and dte > 1.5:
        flags.append(("medium", f"Debt-to-equity {dte:.2f} -- leverage is elevated."))
    ic = cur_k.get("Interest Coverage")
    if ic is not None and ic < 2.0:
        flags.append(("high" if ic < 1.5 else "medium",
                      f"Interest coverage {ic:.2f}x -- debt-service cushion is thin."))
    dscr = cur_k.get("Debt Service Coverage")
    if dscr is not None and dscr < 1.25:
        flags.append(("high" if dscr < 1.0 else "medium",
                      f"Debt service coverage {dscr:.2f}x -- earnings "
                      "barely cover interest plus scheduled principal."))
    er = cur_k.get("Equity Ratio")
    if er is not None and er < 0.30:
        flags.append(("high" if er < 0.20 else "medium",
                      f"Equity ratio {er:.1%} -- creditors fund more than "
                      "70% of total assets."))
    roa = cur_k.get("Return on Assets")
    if roa is not None and roa < 0.05:
        flags.append(("high" if roa < 0 else "medium",
                      f"Return on assets {roa:.1%} -- assets are "
                      "earning little or nothing this period."))
    roe = cur_k.get("Return on Equity")
    if roe is not None and roe < 0.08:
        flags.append(("high" if roe < 0 else "medium",
                      f"Return on equity {roe:.1%} -- equity is "
                      "earning little or nothing this period."))
    dr = cur_k.get("Debt Ratio")
    if dr is not None and dr > 0.70:
        flags.append(("high" if dr > 0.80 else "medium",
                      f"Debt ratio {dr:.1%} -- creditors fund more than "
                      "70% of total assets."))
    at = cur_k.get("Asset Turnover")
    if at is not None and at < 0.50:
        flags.append(("high" if at < 0.25 else "medium",
                      f"Asset turnover {at:.2f}x -- assets are "
                      "generating little revenue this period."))
    gap = cur_k.get("_balance_gap")
    gap_pct = cur_k.get("_balance_gap_pct")
    if gap is not None and gap_pct is not None:
        # Tolerance covers rounding only: $1 and 0.5% of assets.
        if abs(gap) > 1.0 and abs(gap_pct) > 0.005:
            flags.append(("high" if abs(gap_pct) > 0.05 else "medium",
                          f"Balance sheet out of balance by "
                          f"{_fmt_money(abs(gap))} ({abs(gap_pct):.1%} of "
                          "total assets) -- check for unmapped or "
                          "mis-signed accounts before trusting the "
                          "solvency ratios."))
    dso = cur_k.get("Days Sales Outstanding")
    if dso is not None and dso > 45:
        sev = "medium" if dso <= 60 else "high"
        flags.append((sev,
                      f"Days sales outstanding {dso:.0f} days -- collections are "
                      "slipping vs the 45-day target."))
    ccc = cur_k.get("Cash Conversion Cycle")
    if ccc is not None and ccc > 60:
        sev = "medium" if ccc <= 90 else "high"
        flags.append((sev,
                      f"Cash conversion cycle {ccc:.0f} days -- cash is tied up "
                      "in receivables and inventory well over two months."))

    order = {"high": 0, "medium": 1, "low": 2}
    flags.sort(key=lambda f: order[f[0]])
    return flags


def _fmt_money(x: float) -> str:
    return f"${x:,.0f}"


def budget_variance_rows(cur: dict, budget: dict | None,
                         pct_threshold: float = 0.15,
                         abs_threshold: float = 2000.0) -> list[dict]:
    """Actual vs budget by GL line, mirroring variance_rows."""
    rows = []
    for line in cur:
        c = cur.get(line, 0.0)
        b = (budget or {}).get(line, 0.0)
        if c == 0 and b == 0:
            continue
        change = c - b
        pct = _pct(c, b)
        flagged = (
            budget is not None
            and abs(change) >= abs_threshold
            and pct is not None
            and abs(pct) >= pct_threshold
        )
        rows.append({"line": line, "actual": c, "budget": b,
                     "change": change, "pct": pct, "flagged": flagged})
    rows.sort(key=lambda r: (-abs(r["change"]), r["line"]))
    return rows


def budget_flags(cur: dict, budget: dict | None) -> list[tuple[str, str]]:
    """Flag material budget misses: (severity, message)."""
    flags: list[tuple[str, str]] = []
    if budget is None:
        return flags
    cur_k, bud_k = kpis(cur), kpis(budget)
    ni_pct = _pct(cur_k["_net_income"], bud_k["_net_income"])
    if ni_pct is not None and abs(ni_pct) >= 0.10:
        verb = "beat" if ni_pct > 0 else "missed"
        flags.append(("medium" if abs(ni_pct) < 0.25 else "high",
                      f"Net income {verb} budget by {abs(ni_pct):.1%}."))
    for r in budget_variance_rows(cur, budget):
        if r["flagged"] and r["line"] not in ("Revenue", "Net Income"):
            d = "over" if r["change"] > 0 else "under"
            pct = f"{abs(r['pct']):.1%}" if r["pct"] is not None else "n/a"
            flags.append(("low",
                          f"{r['line']} came in {d} budget by {pct} "
                          f"({_fmt_money(abs(r['change']))})."))
    return flags


def budget_bullet(cur: dict, budget: dict | None,
                  budget_label: str = "budget") -> str | None:
    """One-line budget verdict for the narrative, or None without a budget."""
    if budget is None:
        return None
    cur_k, bud_k = kpis(cur), kpis(budget)
    ni_pct = _pct(cur_k["_net_income"], bud_k["_net_income"])
    if ni_pct is None:
        return None
    verb = "beat" if ni_pct >= 0 else "missed"
    return (f"Against {budget_label}, net income of {_fmt_money(cur_k['_net_income'])} "
            f"{verb} by {abs(ni_pct):.1%} "
            f"(budgeted {_fmt_money(bud_k['_net_income'])}).")


def narrative_bullets(cur: dict, prior: dict | None,
                      cur_k: dict, prior_k: dict | None,
                      prior_label: str = "prior period") -> list[str]:
    """Plain-English summary bullets for the packet's Analysis tab."""
    bullets: list[str] = []
    rev, ni = cur_k["_revenue"], cur_k["_net_income"]
    npm = cur_k.get("Net Profit Margin")

    if prior is not None and prior_k is not None:
        rev_pct = _pct(rev, prior_k["_revenue"])
        ni_pct = _pct(ni, prior_k["_net_income"])
        rev_dir = ("up" if (rev_pct or 0) >= 0 else "down")
        ni_dir = ("up" if (ni_pct or 0) >= 0 else "down")
        rev_s = f"{abs(rev_pct):.1%}" if rev_pct is not None else "n/a"
        ni_s = f"{abs(ni_pct):.1%}" if ni_pct is not None else "n/a"
        npm_pp = ""
        if npm is not None and prior_k.get("Net Profit Margin") is not None:
            dpp = (npm - prior_k["Net Profit Margin"]) * 100
            npm_pp = f" ({dpp:+.1f}pp vs {prior_label})"
        bullets.append(
            f"Revenue of {_fmt_money(rev)} was {rev_dir} {rev_s} vs {prior_label}; "
            f"net income of {_fmt_money(ni)} was {ni_dir} {ni_s}, "
            f"a {npm:.1%} net margin{npm_pp}."
        )
        # Top movers.
        movers = [r for r in variance_rows(cur, prior) if r["flagged"]][:3]
        if movers:
            parts = []
            for m in movers:
                d = "up" if m["change"] >= 0 else "down"
                pct = f"{abs(m['pct']):.1%}" if m["pct"] is not None else "n/a"
                parts.append(f"{m['line']} {d} {pct} ({_fmt_money(abs(m['change']))})")
            bullets.append("Largest movers: " + "; ".join(parts) + ".")
        # Margin story.
        gm = cur_k.get("Gross Margin")
        if gm is not None and prior_k.get("Gross Margin") is not None:
            dpp = (gm - prior_k["Gross Margin"]) * 100
            verb = "expanded" if dpp >= 0 else "compressed"
            bullets.append(
                f"Gross margin {verb} to {gm:.1%} ({dpp:+.1f}pp) -- "
                f"{'COGS grew slower than revenue' if dpp >= 0 else 'watch pricing and input costs'}."
            )
    else:
        bullets.append(
            f"Revenue of {_fmt_money(rev)} with net income of {_fmt_money(ni)} "
            f"({npm:.1%} net margin)." if npm is not None else
            f"Revenue of {_fmt_money(rev)}; net income {_fmt_money(ni)}."
        )

    cr, dte = cur_k.get("Current Ratio"), cur_k.get("Debt to Equity")
    if cr is not None and dte is not None:
        bullets.append(
            f"Liquidity is {'comfortable' if cr >= 2 else 'adequate' if cr >= 1.5 else 'tight'} "
            f"(current ratio {cr:.2f}); leverage at {dte:.2f}x debt-to-equity."
        )
    qr = cur_k.get("Quick Ratio")
    if qr is not None:
        bullets.append(
            f"Quick ratio is {qr:.2f} -- cash and receivables "
            f"{'cover' if qr >= 1 else 'do not cover'} current liabilities "
            "without selling inventory."
        )
    cashr = cur_k.get("Cash Ratio")
    if cashr is not None:
        bullets.append(
            f"Cash ratio is {cashr:.2f} -- cash alone covers "
            f"{cashr:.1%} of current liabilities, before collecting "
            "any receivables."
        )
    dscr = cur_k.get("Debt Service Coverage")
    if dscr is not None:
        bullets.append(
            f"Debt service coverage is {dscr:.2f}x -- earnings cover "
            f"interest plus scheduled principal {dscr:.1f} times over."
        )
    er = cur_k.get("Equity Ratio")
    if er is not None:
        bullets.append(
            f"Equity ratio is {er:.1%} -- equity funds {er:.1%} of total "
            "assets, creditors fund the rest."
        )
    roa = cur_k.get("Return on Assets")
    if roa is not None:
        bullets.append(
            f"Return on assets is {roa:.1%} -- each dollar of assets "
            f"earned ${roa:.2f} of net income this period."
        )
    roe = cur_k.get("Return on Equity")
    if roe is not None:
        bullets.append(
            f"Return on equity is {roe:.1%} -- each dollar of equity "
            f"earned ${roe:.2f} of net income this period."
        )
    at = cur_k.get("Asset Turnover")
    if at is not None:
        bullets.append(
            f"Asset turnover is {at:.2f}x -- each dollar of assets "
            f"generated ${at:.2f} of revenue this period."
        )
    dr = cur_k.get("Debt Ratio")
    if dr is not None:
        bullets.append(
            f"Debt ratio is {dr:.1%} -- creditors fund {dr:.1%} of total "
            "assets, equity funds the rest."
        )
    gap = cur_k.get("_balance_gap")
    gap_pct = cur_k.get("_balance_gap_pct")
    if gap is not None and gap_pct is not None:
        if abs(gap) <= 1.0 or abs(gap_pct) <= 0.005:
            bullets.append(
                "Balance sheet balances -- assets equal liabilities "
                "plus equity."
            )
        else:
            bullets.append(
                f"Balance sheet is out of balance by "
                f"{_fmt_money(abs(gap))} ({abs(gap_pct):.1%} of total "
                "assets) -- assets do not equal liabilities plus equity."
            )
    dso = cur_k.get("Days Sales Outstanding")
    if dso is not None:
        bullets.append(
            f"Collections running at {dso:.0f} days sales outstanding "
            f"({'on target' if dso <= 45 else 'above the 45-day target'})."
        )
    ccc = cur_k.get("Cash Conversion Cycle")
    dio, dpo = cur_k.get("_dio"), cur_k.get("_dpo")
    if ccc is not None and dio is not None and dpo is not None and dso is not None:
        bullets.append(
            f"Cash conversion cycle is {ccc:.0f} days "
            f"({dso:.0f} to collect + {dio:.0f} of inventory "
            f"- {dpo:.0f} to pay suppliers)."
        )
    return bullets
