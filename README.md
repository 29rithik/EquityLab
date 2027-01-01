# EquityLab

**Which operating assumptions would justify a company's share price?** EquityLab is an interactive discounted cash flow model by [Rithik Myla](https://github.com/29rithik). It lets an analyst build a valuation, compare three investment cases and show what would change the conclusion.

Open `index.html` in a browser to try the General Mills case. No installation, account or API key is needed. The Python edition adds SEC filing lookup by ticker or company name.

## Start with a research question

The built-in case uses [General Mills' FY2025 financial statements](https://investors.generalmills.com/press-releases/press-release-details/2025/General-Mills-Reports-Fiscal-2025-Fourth-quarter-and-Full-year-Results-and-Provides-Fiscal-2026-Outlook/default.aspx) for the year ended May 25, 2025. The **$45 comparison price is hypothetical**. The forecast is an illustration using that historical baseline. It excludes subsequent results and transactions.

| Question | Result with the starting assumptions |
| --- | ---: |
| What is the base case worth per share? | $43.62 |
| How much of enterprise value comes from the terminal period? | 73.41% |
| What annual sales growth supports $45, with margin held at 16.5%? | 1.98% |
| What EBIT margin supports $45, with sales growth held at 1.5%? | 16.82% |
| What does the model imply at 8.0% WACC and 1.0% terminal growth? | $38.63 |

The two reverse DCF results are **separate** ways to reach $45. A useful next step is to ask whether higher prices, unit volume or cost savings could support either assumption. Changing WACC by half a percentage point also moves the estimate by nearly $5 a share. That sensitivity matters when assessing a $1.38 gap to the reference price.

### Walk through the model

1. In **Valuation**, adjust revenue growth, EBIT margin, WACC or terminal growth. Click a sensitivity cell to apply both rates. **Reset** restores those four drivers to their values when the model was loaded.
2. In **Scenarios**, edit bear and bull assumptions and assign probabilities. They must total 100% for the weighted result. **Reset spreads** rebuilds both cases around the current base using ±3 percentage points of growth and ±2 points of margin. The exit multiple check is a separate valuation method.
3. In **Financials**, trace unlevered cash flows and review the historical figures, source information and analyst assumptions.
4. In **Research note**, write the thesis, catalysts and evidence that would change your view. Print to PDF or download a Markdown copy.
5. Choose **Save & import** and save the model as JSON before closing the page. Reloading starts a fresh example. Keep private research files off public repositories.

| Case | Annual sales growth | EBIT margin | Weight | Value per share |
| --- | ---: | ---: | ---: | ---: |
| Bear | −1.50% | 14.50% | 25% | $27.73 |
| Base | 1.50% | 16.50% | 50% | $43.62 |
| Bull | 4.50% | 18.50% | 25% | $62.73 |
| Probability-weighted value | | | 100% | **$44.42** |

All cases share the same discount rate, capital structure, reinvestment ratios, tax rate and terminal growth. Calculations use unrounded values.

## Use your own company

| | Browser edition | Python edition |
| --- | --- | --- |
| File | [index.html](index.html) | [rithiks_dcf_auto_sync_v2.py](rithiks_dcf_auto_sync_v2.py) |
| Setup | Open directly or host on GitHub Pages | Run with Python 3.9 or newer |
| Data entry | Manual, saved JSON or SEC Company Facts JSON | Same options plus SEC search |
| Price | Enter a reference price and label it with its date or source | Same |
| Exports | Excel, CSV, JSON, Markdown and print | Same |

**Manual entry.** Choose **Load company**, then **Enter a company**. Enter dollar amounts and share counts in millions. A company with 500 million diluted shares uses `500`. Enter 7.5 for a 7.5% rate in the app. In Excel, enter rates as percentages. The starter ratios are editable estimates.

**SEC file import.** Find the company's CIK in [EDGAR](https://www.sec.gov/edgar/search/). Under **Load company**, expand **Get a company’s SEC financials**, enter the CIK and open the JSON link. Save the data as a JSON file and select it in the import field. Review the latest fiscal year, debt, cash and diluted shares. Enter any missing figures. The [SEC data service](https://www.sec.gov/search-filings/edgar-application-programming-interfaces) does not support direct cross-origin requests from browser pages.

**Python lookup.** From the folder containing the Python file, run the following command. Replace the example name and email with an identifying application name and a real contact email for SEC requests.

```bash
python rithiks_dcf_auto_sync_v2.py --user-agent "EquityLab Your Name you@example.com"
```

Open [localhost on port 8000](http://127.0.0.1:8000/), choose **Load company**, type a ticker and select **Find company**. The server can also read the `SEC_USER_AGENT` environment variable. Keep contact details in your local configuration. Running without a user agent still supports the example and file imports. Stop the server with Ctrl+C.

The lookup uses annual US GAAP data from Form 10-K and 10-K/A filings. When available, the model estimates sales growth from historical compound growth and operating ratios from up to five annual observations. Confirm XBRL classifications, debt maturities, short-term borrowings and unusual items against the filing. The weighted-average diluted share count is a proxy. Confirm the current fully diluted count separately. A ticker lookup retrieves financials only. Prices, market risk inputs and terminal assumptions require analyst judgment.

## Valuation method

The forecast uses a constant growth rate and operating ratios over 1 to 20 years, with year-end discounting. The sample starts with $19,486.6 million of sales, $363.9 million in cash, $14,878.6 million in financial debt, $12 million in noncontrolling interests and 557.5 million diluted shares. The forecast uses five years, 7.5% WACC, 1.0% perpetual growth and a 21% assumed tax rate.

| Calculation | Method |
| --- | --- |
| NOPAT | Revenue × EBIT margin × (1 − tax rate) |
| Incremental working capital | Change in revenue × assumed incremental working capital ratio |
| Free cash flow to the firm | NOPAT + depreciation and amortization − capital expenditures − incremental working capital |
| Terminal value | Final forecast FCFF × (1 + perpetual growth) ÷ (WACC − perpetual growth) |
| Enterprise value | Present value of forecast cash flows + present value of terminal value |
| Equity value | Enterprise value + cash − financial debt − other claims |
| Fair value per share | Equity value ÷ diluted shares |
| Exit multiple check | Final-year EBITDA × assumed EV/EBITDA replaces the perpetual-growth terminal value before discounting |

The **WACC calculator** computes the cost of equity using CAPM and combines it with the after-tax cost of debt using market-value weights. Select **Use WACC** to apply it. The starting calculator inputs are independent examples. The reverse DCF varies one input at a time, scans for crossings and uses bisection. It searches −50% to 50% growth or 0% to 100% margin and leaves unavailable or ambiguous results blank.

## Exports and validation

The nine-sheet Excel workbook includes Investment Summary, Historical Financials, Forecast Model, DCF Valuation, Sensitivity Analysis, Assumptions, Sources & Checks, Scenarios and Research Note. Blue cells are editable. Forecasts, the equity bridge, scenario prices and the sensitivity table use Excel formulas. The research note and reverse DCF estimates are snapshots. Re-run those in the app after changing inputs.

JSON restores the inputs, cases and notes. Original EquityLab JSON exports restore their available base assumptions. CSV contains the forecast schedule. Only the Python server needs network access for automatic SEC search. Browser exports run locally without external packages.

Run the Python calculation checks with the following command.

```bash
python rithiks_dcf_auto_sync_v2.py --test
```

Run the same file with `--html` to create `EquityLab-offline.html`. The optional legacy Python endpoint for seven-sheet workbooks requires XlsxWriter. The dashboard's nine-sheet export works without it.

## Publish on GitHub Pages

Keep the website file named exactly `index.html` at the root of the publishing branch. Under **Settings → Pages**, choose **Deploy from a branch**, select **main** and **/(root)**, and save. [GitHub Pages setup guide](https://docs.github.com/en/pages/getting-started-with-github-pages/configuring-a-publishing-source-for-your-github-pages-site)

## Scope

This educational model is intended for operating companies with sustainable positive cash flows. Adjust for nonoperating investments, leases, pensions, unusual charges, acquisitions and divestitures where appropriate. The forecast assumes stable operating ratios, immediate tax effects and no midyear discounting. Banks, insurers and REITs typically require specialized methods. The sample is a historical exercise and provides no current recommendation.
