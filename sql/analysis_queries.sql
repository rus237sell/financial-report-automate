-- analysis_queries.sql -- the analytical queries behind the packet.
-- Run these against the SQLite store built by db.py (or --db packet.db).
-- Replace the period labels with the months you want to compare.

-- 1. Monthly P&L by GL line ----------------------------------------------
SELECT line, total
FROM v_line_totals
WHERE period = 'January 2026' AND kind = 'actual'
ORDER BY total DESC;

-- 2. Variance vs prior period ($ and %) ----------------------------------
SELECT cur.line                               AS line,
       cur.total                               AS current,
       prior.total                             AS prior,
       cur.total - COALESCE(prior.total, 0)    AS change,
       CASE WHEN COALESCE(prior.total, 0) != 0
            THEN (cur.total - prior.total) / ABS(prior.total)
       END                                    AS pct_change
FROM      (SELECT line, total FROM v_line_totals
           WHERE period = 'January 2026' AND kind = 'actual') cur
LEFT JOIN (SELECT line, total FROM v_line_totals
           WHERE period = 'December 2025' AND kind IN ('actual','prior')) prior
       ON prior.line = cur.line
ORDER BY ABS(cur.total - COALESCE(prior.total, 0)) DESC;

-- 3. KPI ratios in one row -----------------------------------------------
WITH t AS (
  SELECT
    SUM(CASE WHEN line = 'Revenue' THEN total ELSE 0 END) AS revenue,
    SUM(CASE WHEN line = 'Cost of Goods Sold' THEN total ELSE 0 END) AS cogs,
    SUM(CASE WHEN line IN ('Salaries & Wages','Payroll Taxes & Benefits',
          'Rent & Facilities','Professional Fees','Sales & Marketing',
          'Depreciation & Amortization','Interest Expense',
          'Other Operating Expenses') THEN total ELSE 0 END) AS opex,
    SUM(CASE WHEN line = 'Other Income (Expense), net'
          THEN total ELSE 0 END) AS other_net,
    SUM(CASE WHEN line = 'Cash & Cash Equivalents'
          THEN total ELSE 0 END) AS cash,
    SUM(CASE WHEN line = 'Accounts Receivable'
          THEN total ELSE 0 END) AS ar,
    SUM(CASE WHEN line = 'Inventory'
          THEN total ELSE 0 END) AS inventory,
    SUM(CASE WHEN line = 'Accounts Payable'
          THEN total ELSE 0 END) AS ap,
    SUM(CASE WHEN line = 'Interest Expense'
          THEN total ELSE 0 END) AS interest_expense,
    SUM(CASE WHEN line = 'Current Portion of Long-Term Debt'
          THEN total ELSE 0 END) AS cpltd,
    SUM(CASE WHEN line IN ('Cash & Cash Equivalents','Accounts Receivable',
          'Inventory','Prepaid Expenses','Other Current Assets')
          THEN total ELSE 0 END) AS current_assets,
    SUM(CASE WHEN line IN ('Accounts Payable','Accrued Expenses',
          'Deferred Revenue','Current Portion of Long-Term Debt',
          'Other Current Liabilities') THEN total ELSE 0 END) AS current_liab,
    SUM(CASE WHEN line IN ('Accounts Payable','Accrued Expenses',
          'Deferred Revenue','Current Portion of Long-Term Debt',
          'Other Current Liabilities','Long-Term Debt',
          'Other Noncurrent Liabilities') THEN total ELSE 0 END) AS total_liab,
    SUM(CASE WHEN line = 'Common Stock' THEN total ELSE 0 END) AS common_stock,
    SUM(CASE WHEN line = 'Retained Earnings, Beginning'
          THEN total ELSE 0 END) AS retained_begin,
    SUM(CASE WHEN line = 'Property & Equipment, net'
          THEN total ELSE 0 END) AS ppe_net,
    SUM(CASE WHEN line = 'Other Noncurrent Assets'
          THEN total ELSE 0 END) AS other_noncurrent_assets
  FROM v_line_totals
  WHERE period = 'January 2026' AND kind = 'actual'
)
SELECT
  (revenue - cogs - opex + other_net) / revenue        AS net_profit_margin,
  (revenue - cogs) / revenue                          AS gross_margin,
  (revenue - cogs - opex) / revenue                   AS operating_margin,
  opex / revenue                                      AS opex_ratio,
  current_assets / current_liab                       AS current_ratio,
  -- Quick ratio: cash + receivables only (no inventory or prepaids)
  CASE WHEN COALESCE(current_liab, 0) = 0 THEN NULL
       ELSE (cash + ar) / current_liab
  END AS quick_ratio,
  -- Cash ratio: cash alone / current liabilities -- the strictest
  -- liquidity test. Must satisfy cash_ratio = quick_ratio - ar /
  -- current_liab, so it cross-checks the quick ratio.
  CASE WHEN COALESCE(current_liab, 0) = 0 THEN NULL
       ELSE cash / current_liab
  END AS cash_ratio,
  total_liab / (common_stock + retained_begin
                + (revenue - cogs - opex + other_net)) AS debt_to_equity,
  -- EBIT = operating margin line + interest (interest sits inside opex)
  CASE WHEN COALESCE(interest_expense, 0) = 0 THEN NULL
       ELSE ((revenue - cogs - opex) + interest_expense) / interest_expense
  END AS interest_coverage,
  -- Debt service coverage: EBIT / (interest + CPLTD/12) -- the current
  -- portion is 12 months of principal, so one month of it matches the
  -- monthly interest expense
  CASE WHEN COALESCE(interest_expense, 0) + COALESCE(cpltd, 0) / 12 = 0
       THEN NULL
       ELSE ((revenue - cogs - opex) + interest_expense)
            / (interest_expense + cpltd / 12)
  END AS debt_service_coverage,
  CASE WHEN COALESCE(opex, 0) = 0 THEN NULL
       ELSE cash / (opex / 12)
  END AS cash_runway,
  -- DSO: AR against annualized daily sales (monthly revenue x 12 / 365)
  CASE WHEN COALESCE(revenue, 0) = 0 THEN NULL
       ELSE ar / (revenue * 12 / 365)
  END AS days_sales_outstanding,
  -- DIO / DPO: inventory and payables against annualized daily COGS
  CASE WHEN COALESCE(cogs, 0) = 0 THEN NULL
       ELSE inventory / (cogs * 12 / 365)
  END AS days_inventory_outstanding,
  CASE WHEN COALESCE(cogs, 0) = 0 THEN NULL
       ELSE ap / (cogs * 12 / 365)
  END AS days_payable_outstanding,
  -- Cash conversion cycle: DSO + DIO - DPO
  CASE WHEN COALESCE(revenue, 0) = 0 OR COALESCE(cogs, 0) = 0 THEN NULL
       ELSE ar / (revenue * 12 / 365) + inventory / (cogs * 12 / 365)
            - ap / (cogs * 12 / 365)
  END AS cash_conversion_cycle,
  -- Equity ratio: total equity / total assets, where total assets is
  -- current assets + net PP&E + other noncurrent assets. Equity here is
  -- the same denominator debt_to_equity uses above.
  CASE WHEN COALESCE(current_assets, 0) + COALESCE(ppe_net, 0)
            + COALESCE(other_noncurrent_assets, 0) = 0 THEN NULL
       ELSE (common_stock + retained_begin
             + (revenue - cogs - opex + other_net))
            / (current_assets + ppe_net + other_noncurrent_assets)
  END AS equity_ratio,
  -- Return on assets: net income / total assets, on the same
  -- denominator as equity_ratio. Must satisfy the DuPont identity
  -- ROA = net_profit_margin x (revenue / total assets).
  CASE WHEN COALESCE(current_assets, 0) + COALESCE(ppe_net, 0)
            + COALESCE(other_noncurrent_assets, 0) = 0 THEN NULL
       ELSE (revenue - cogs - opex + other_net)
            / (current_assets + ppe_net + other_noncurrent_assets)
  END AS return_on_assets,
  -- Return on equity: net income / total equity, on the same equity
  -- as equity_ratio. Must satisfy ROE = return_on_assets /
  -- equity_ratio, and the three-factor DuPont identity ROE =
  -- net_profit_margin x (revenue / total assets) x (total assets /
  -- total equity).
  CASE WHEN COALESCE(common_stock, 0) + COALESCE(retained_begin, 0)
            + (revenue - cogs - opex + other_net) = 0 THEN NULL
       ELSE (revenue - cogs - opex + other_net)
            / (common_stock + retained_begin
               + (revenue - cogs - opex + other_net))
  END AS return_on_equity,
  -- Asset turnover: revenue / total assets, on the same denominator
  -- as return_on_assets. Must satisfy the DuPont identity
  -- return_on_assets = net_profit_margin x asset_turnover.
  CASE WHEN COALESCE(current_assets, 0) + COALESCE(ppe_net, 0)
            + COALESCE(other_noncurrent_assets, 0) = 0 THEN NULL
       ELSE revenue
            / (current_assets + ppe_net + other_noncurrent_assets)
  END AS asset_turnover,
  -- Debt ratio: total liabilities / total assets, on the same
  -- denominator as equity_ratio. On a balanced sheet it must
  -- satisfy debt_ratio + equity_ratio = 1 and debt_ratio =
  -- debt_to_equity / (1 + debt_to_equity).
  CASE WHEN COALESCE(current_assets, 0) + COALESCE(ppe_net, 0)
            + COALESCE(other_noncurrent_assets, 0) = 0 THEN NULL
       ELSE total_liab
            / (current_assets + ppe_net + other_noncurrent_assets)
  END AS debt_ratio,
  -- Balance gap: total assets - (total liabilities + equity). Zero
  -- on a balanced sheet; the equity/debt ratio identities above
  -- assume that, so a non-zero gap flags an unmapped or mis-signed
  -- line rather than a solvency signal.
  (current_assets + ppe_net + other_noncurrent_assets)
    - (total_liab + common_stock + retained_begin
       + (revenue - cogs - opex + other_net)) AS balance_gap,
  CASE WHEN COALESCE(current_assets, 0) + COALESCE(ppe_net, 0)
            + COALESCE(other_noncurrent_assets, 0) = 0 THEN NULL
       ELSE ((current_assets + ppe_net + other_noncurrent_assets)
             - (total_liab + common_stock + retained_begin
                + (revenue - cogs - opex + other_net)))
            / (current_assets + ppe_net + other_noncurrent_assets)
  END AS balance_gap_pct
FROM t;

-- 4. Top movers vs prior (the story behind the variance) -----------------
SELECT line, change, pct_change
FROM (
  SELECT cur.line                            AS line,
         cur.total - COALESCE(prior.total, 0) AS change,
         CASE WHEN COALESCE(prior.total, 0) != 0
              THEN (cur.total - prior.total) / ABS(prior.total)
         END                                 AS pct_change
  FROM      (SELECT line, total FROM v_line_totals
             WHERE period = 'January 2026' AND kind = 'actual') cur
  LEFT JOIN (SELECT line, total FROM v_line_totals
             WHERE period = 'December 2025') prior
         ON prior.line = cur.line
)
WHERE ABS(change) >= 1000 AND ABS(pct_change) >= 0.10
ORDER BY ABS(change) DESC
LIMIT 5;

-- 5. Red-flag checks ------------------------------------------------------
-- Margin compression > 2pp vs prior
SELECT 'margin compression' AS flag,
       (cur_m - prior_m) * 100 AS pp_change
FROM (SELECT (SUM(CASE WHEN line='Revenue' THEN total ELSE 0 END)
             - SUM(CASE WHEN line='Cost of Goods Sold' THEN total ELSE 0 END)
             - SUM(CASE WHEN line IN ('Salaries & Wages','Payroll Taxes & Benefits',
                 'Rent & Facilities','Professional Fees','Sales & Marketing',
                 'Depreciation & Amortization','Interest Expense',
                 'Other Operating Expenses') THEN total ELSE 0 END)
             + SUM(CASE WHEN line='Other Income (Expense), net' THEN total ELSE 0 END))
             / SUM(CASE WHEN line='Revenue' THEN total ELSE 0 END) AS cur_m
      FROM v_line_totals WHERE period='January 2026' AND kind='actual'),
     (SELECT (SUM(CASE WHEN line='Revenue' THEN total ELSE 0 END)
             - SUM(CASE WHEN line='Cost of Goods Sold' THEN total ELSE 0 END)
             - SUM(CASE WHEN line IN ('Salaries & Wages','Payroll Taxes & Benefits',
                 'Rent & Facilities','Professional Fees','Sales & Marketing',
                 'Depreciation & Amortization','Interest Expense',
                 'Other Operating Expenses') THEN total ELSE 0 END)
             + SUM(CASE WHEN line='Other Income (Expense), net' THEN total ELSE 0 END))
             / SUM(CASE WHEN line='Revenue' THEN total ELSE 0 END) AS prior_m
      FROM v_line_totals WHERE period='December 2025')
WHERE (cur_m - prior_m) * 100 <= -2;

-- Receivables growing > 5pp faster than revenue
SELECT 'AR outpacing revenue' AS flag,
       ar_growth - rev_growth AS pp_gap
FROM (SELECT
        (SELECT (cur.total - prior.total) / ABS(prior.total)
         FROM (SELECT total FROM v_line_totals
               WHERE period='January 2026' AND line='Accounts Receivable') cur,
              (SELECT total FROM v_line_totals
               WHERE period='December 2025' AND line='Accounts Receivable') prior
        ) AS ar_growth,
        (SELECT (cur.total - prior.total) / ABS(prior.total)
         FROM (SELECT total FROM v_line_totals
               WHERE period='January 2026' AND line='Revenue') cur,
              (SELECT total FROM v_line_totals
               WHERE period='December 2025' AND line='Revenue') prior
        ) AS rev_growth)
WHERE ar_growth - rev_growth > 0.05;

-- Balance sheet out of balance (> $1 and > 0.5% of total assets)
WITH s AS (
  SELECT
    SUM(CASE WHEN line IN ('Cash & Cash Equivalents','Accounts Receivable',
          'Inventory','Prepaid Expenses','Other Current Assets',
          'Property & Equipment, net','Other Noncurrent Assets')
          THEN total ELSE 0 END) AS total_assets,
    SUM(CASE WHEN line IN ('Accounts Payable','Accrued Expenses',
          'Deferred Revenue','Current Portion of Long-Term Debt',
          'Other Current Liabilities','Long-Term Debt',
          'Other Noncurrent Liabilities','Common Stock',
          'Retained Earnings, Beginning') THEN total ELSE 0 END)
    + (SUM(CASE WHEN line='Revenue' THEN total ELSE 0 END)
       - SUM(CASE WHEN line='Cost of Goods Sold' THEN total ELSE 0 END)
       - SUM(CASE WHEN line IN ('Salaries & Wages','Payroll Taxes & Benefits',
             'Rent & Facilities','Professional Fees','Sales & Marketing',
             'Depreciation & Amortization','Interest Expense',
             'Other Operating Expenses') THEN total ELSE 0 END)
       + SUM(CASE WHEN line='Other Income (Expense), net'
               THEN total ELSE 0 END)) AS liab_plus_equity
  FROM v_line_totals WHERE period='January 2026' AND kind='actual'
)
SELECT 'balance sheet out of balance' AS flag,
       total_assets - liab_plus_equity AS balance_gap,
       (total_assets - liab_plus_equity) / total_assets AS balance_gap_pct
FROM s
WHERE total_assets != 0
  AND ABS(total_assets - liab_plus_equity) > 1
  AND ABS((total_assets - liab_plus_equity) / total_assets) > 0.005;

-- 6. Budget vs actual -----------------------------------------------------
SELECT cur.line                            AS line,
       cur.total                            AS actual,
       bud.total                            AS budget,
       cur.total - COALESCE(bud.total, 0)   AS variance,
       CASE WHEN COALESCE(bud.total, 0) != 0
            THEN (cur.total - bud.total) / ABS(bud.total)
       END                                  AS pct_variance
FROM      (SELECT line, total FROM v_line_totals
           WHERE period = 'January 2026' AND kind = 'actual') cur
LEFT JOIN (SELECT line, total FROM v_line_totals
           WHERE kind = 'budget') bud
       ON bud.line = cur.line
ORDER BY ABS(cur.total - COALESCE(bud.total, 0)) DESC;
