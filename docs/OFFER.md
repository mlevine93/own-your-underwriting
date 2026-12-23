# The offer price and the 10-year forecast

Give the app a T-12 (required), and ideally the rent roll, the broker's offering memo, a tax bill, an insurance quote, a loan quote
and market data. Press **Build my offer**. You get:

- the most you can pay and still hit every return target you typed, and which target sets it
- a 10-year forecast, line by line, that follows every input as you change it
- what that price returns, and what the asking price returns on the same inputs

## In simple English

You say "I need a 15% levered IRR and at least a 5% cash-on-cash in year 1". The tool works backwards to the highest price where both are
true. Anything above that price misses one of them. It tells you which one, so you know what to negotiate or rethink.

It is not a prediction. Nobody can promise a 10-year forecast is right. What this does is get the math right, show what your inputs
imply, and show how wrong you can be before the price stops working.

## What it will not do

- It never fills in an assumption by itself. Values from your documents and market data show up next to the input they belong in, with the
  page or date they came from, and you press to use one.
- "Fill with a starter case" uses round numbers we picked so you can see the model work. They're highlighted, counted at the top, and red
  in the workbook until you replace them. They aren't market data.
- It never forecasts rent growth. A forecast shown from your own market export is labeled as your vendor's.
- If a target can't be met, or an input it needs is blank (an exit cap for an IRR, a rate for a loan), there's no offer, and it says why.

## How the price is solved

Every yearly cash flow is a straight line in the price and the loan: price only changes the equity, the percentage closing costs and taxes
that are reassessed to the price. Your lender's limits (LTV, DSCR, debt yield) are straight lines in the price too. So each return target
has one exact price, with no Goal Seek and no circular references, and the loan is re-sized at every price. The offer is the lowest of them.

The Offer Price tab does the same with live formulas, so changing a yellow cell in Excel changes the offer there too. Before a workbook is
handed over, the app's engine and the workbook's own formulas have to agree to the dollar; if they ever don't, the download stops.

## The inputs

- Return targets: levered IRR, equity multiple, unlevered IRR, year-1 and average cash-on-cash, going-in cap, yield on cost
- Income: starting rent (T-12, rent roll market rent, or typed), growth by year, vacancy, loss-to-lease, concessions, bad debt by year
- Loss-to-lease can be worked out lease by lease: each lease pays today's rent until it ends, then resets to that month's market rent for 12
  months. Subsidized units keep their gap. Leases with no end date are taken to reset after 12 months, and counted.
- Expenses: growth overall or line by line, management fee, taxes typed or reassessed to the price, insurance, reserves
- Debt: pick the loan size (lender limits or a set amount), fixed or floating (spread, index by year, rate cap), and amortizing, partial
  interest-only or full interest-only. Fees and a refinance too. Only the inputs a choice needs are shown, and a choice that's still missing one
  says so. With partial interest-only, the amortization schedule starts when the interest-only years end
- Exit and costs, renovations and capital by year, a GP / LP split

## Capital spending: when it's funded and who pays

- When: after closing as the work is done, all at closing, or a split (`capex_upfront`)
- Who pays for what comes after closing: the property's cash flow, new equity from the partners, or a split (`capex_equity`)

What changes, in simple English:

- New equity vs cash flow: the yearly and monthly IRR are the same, because the same dollars go in and come out at the same time. The equity
  multiple and cash-on-cash change, because more equity is in the deal and more cash is paid out.
- Setting money aside at closing lowers the IRR a little, because it sits idle (no interest is assumed) until it's spent.
- If you ask cash flow to pay for more than it can, the screen counts the months that fall short and by how much.

The equity multiple is everything paid out / all equity put in. Cash-on-cash in year 1 uses equity put in by the end of year 1; the average uses all
of it. The screen shows the same plan paid for each way, side by side.

## By month

Press **By month** on the forecast, or open the Monthly Cash Flow tab. Every 12 months add up to the year on the Pro Forma, and the workbook checks
that on the tab. Inside a year:

- rent and most costs are level; loss-to-lease follows each lease when it's worked out lease by lease; renovation premiums start as units finish;
  the management fee follows income; debt service is monthly; capital spending is spread evenly
- a refinance and the sale land in the last month of their year

IRR targets can be measured on yearly or monthly cash flows (`irr_basis`). Monthly counts cash in the month it moves, so it's usually higher for the
same deal, and so is the offer. Compare a monthly IRR only with another monthly IRR. The monthly figure is the monthly IRR compounded over 12 months.

## Tools on the screen

- Try a different price: every return at that price, next to your targets
- What moves your offer: each driver one step up and down
- What you'd have to believe: how far one input has to move for the ask (or a price you type) to work
- Offer by growth and exit cap, and by hold period
- Test your offer across a range: 1,000 versions inside the lows and highs you type. It measures your ranges, not the market. Drivers move
  independently, so the real spread can be wider
- Check before you send it: facts about your inputs worth a second look (seller's taxes, exit cap under going-in cap, negative leverage...)
- Compare cases side by side; save your usual inputs as defaults (kept in this browser only)
- Workbook (with an Inputs Log that says where each input came from), IC memo, IC deck, or save to your deals

## From the command line

```
oyu --export-inputs my-inputs.csv          # every input, explained, blank
oyu rent-roll.xlsx t12.xlsx --om om.pdf --inputs my-inputs.csv --out deal.xlsx
```

Percents can be `5.5%` or `0.055`. A yearly list is separated by spaces, with `-` for a year left blank: `6% 5% - 4%`.

## Limits

- Growth steps up once a year, and the sale is at the end of a year. Taxes and insurance are spread evenly, not on their due dates.
- The GP / LP split runs on the yearly cash flows.
- A floating index is typed by year, not by month.
- One property at a time, not portfolios.
- Self-host only: the hosted app and the in-browser try page don't have it.
- DSCR sizing uses year-1 underwritten NOI (the T-12 with your tax, insurance and fee changes) less reserves, as Quick Underwrite does.

Code: `oyu/forecast.py` (engine), `oyu/offer_tab.py` and `oyu/monthly_tab.py` (Excel tabs), `oyu/calc.py` (stored results), `oyu/offer.py` (inputs, sources, checks),
`oyu/offer_page.py` (screen). Tests: `tests/test_offer.py`.
