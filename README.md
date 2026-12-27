# Hedge Fund NAV Pack

> This project is **Episode 18: The split nobody booked** of [Alpha Analyst](https://alpha-analyst.github.io/#ep-hedge-fund-nav-pack), my portfolio told as a manga.

A month-end NAV for a made-up long/short hedge fund, built in Excel. It goes from trades to NAV per unit, reconciles to a prime broker statement, and finds five planted breaks on the way.

Everything here is fictional: the fund, investors, securities and broker statement. It is a practice project, not client work.

![Summary sheet](docs/summary.png)

## What it shows

| | Before reconciliation | After |
|---|---:|---:|
| NAV per unit | 1,027.0494 | 1,116.1091 |
| Return for November | -5.34% | 2.87% |
| Control checks passed | 10 of 14 | 14 of 14 |

The draft books made a good month look like a loss. The biggest cause was one missed 2-for-1 stock split, worth $1,327,500.

| Planted break | How it shows up | Action |
|---|---|---|
| Sale of 10,000 Brightwater shares never booked | Position and cash | Book the trade |
| 2-for-1 split in Calder missed | Position | Book 25,000 new shares |
| Brightwater dividend booked at 0.50, correct rate 0.55 | Cash | Correct the dividend |
| Dunmore price unchanged since October | Price check and value | Use the second source |
| $1,250 wire fee charged by the broker in error | Cash | Leave the books alone, ask the broker to reverse it |

A sixth difference is only timing: a trade made on 30 November settles on 1 December, so the broker does not show it yet.

## Try it

Open `hedge_fund_nav_pack.xlsx`. On the **Inputs** sheet, change the yellow cell from `Final` to `Draft` and watch the NAV and the checks change.

## The sheets, in working order

| Sheet | Question it answers |
|---|---|
| Inputs | What are the fee terms and opening balances? |
| Pricing | Is each price right, and is any stale? |
| Trades | What was bought and sold, and what was the gain? |
| CorpActions | What did splits, dividends and coupons change? |
| Positions | What does the fund hold and what is it worth? |
| OTC | What is the swap worth, and does the counterparty agree? |
| Cash | What is settled cash? |
| Broker, Recon | Does the broker agree? If not, why? |
| Accruals | What does the fund owe in fees? |
| Journals, TrialBalance | Is every entry booked and balanced? |
| Investors | What is each investor's share? |
| Financials | What are the net assets and net income? |
| Checks, Summary | Can the NAV be released? |

## How it was checked

- 14 control checks inside the workbook.
- `tests/test_nav.py` works out the same NAV in plain Python without reading the workbook, for both versions, and the answers match.
- The tests confirm that only the planted breaks appear.

```
pip install openpyxl pytest
python -m pytest
```

`python build_workbook.py new.xlsx` rebuilds the file. Open it in Excel or LibreOffice to calculate the formulas. The saved values in this repo came from LibreOffice; the file has not been opened in Microsoft Excel.

## Simplifications

- One class of units and one prime broker, all in US dollars.
- The performance fee was charged at 31 October, so the new investor joins exactly at the high-water mark. A real fund with investors joining at different levels needs equalisation or series accounting.
- Monthly weighted average cost, not tax lots.
- No interest on cash, withholding tax or margin rules.
- NAV per unit is not rounded before it is used for the redemption.
