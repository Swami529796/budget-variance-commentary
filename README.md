# Budget Variance Analysis with Automatic Commentary (Python)

Compares actuals with budget for every cost centre and account, works out which variances matter, splits sales and gross margin into price, volume and mix, and drafts the month-end commentary in plain sentences ("Sales revenue (Namkeen) is Rs 13.8 lakh below budget: volume 2,640 cases below budget partly offset by a 3.0% higher price... [reason]"). The sentences come from fixed rules and a wording file, not from a language model: the same numbers always give the same words. The analyst reviews the draft and writes the "why".

![Python](https://img.shields.io/badge/Python-3776AB?style=flat&logo=python&logoColor=white)
![pandas](https://img.shields.io/badge/pandas-150458?style=flat&logo=pandas&logoColor=white)
![Jinja2](https://img.shields.io/badge/Jinja2-B41717?style=flat&logo=jinja&logoColor=white)
![Excel](https://img.shields.io/badge/Excel-openpyxl-217346?style=flat&logo=microsoftexcel&logoColor=white)
![Tests](https://img.shields.io/badge/tests-8%20passing-brightgreen?style=flat)
![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg?style=flat)

---

## The Problem

At every month-end the FP&A (financial planning and analysis) team of Kaveri Snacks & Foods, a made-up packaged-food company, compares actuals with the budget for 10 cost centres and about 26 account lines, then spends two or three days writing commentary for the management pack. The same problems come up every month:

- **Inconsistent.** One analyst writes "Rs 12,40,000 adverse", another "1.24 mn unfavourable", a third forgets whether a cost under budget is good or bad.
- **Wrong priorities.** A Rs 1 lakh overspend on software gets a paragraph because it is 18% over budget, while a Rs 7 lakh revenue gap gets nothing.
- **Price and volume mixed up.** "Namkeen sales are down" hides that the company sold 8% fewer cases but at a 3% higher price, which is a pricing decision, not a demand problem.
- **Patterns missed.** A marketing overspend in October that reverses in November is a timing shift, not a problem. A power bill that is over budget every single month since June is a problem, but each month it looks small.

## The Solution

```bash
python variance_commentary.py
```

1. **Read and check** the actuals and budget files. Column names, account types and the P&L line for each account come from `config.yaml`. Every row that cannot be used is reported with a reason, never dropped silently.
2. **Calculate variances** (variance = actual minus budget) for the month, the quarter to date (QTD) and the year to date (YTD). Each one is labelled **favourable** or **unfavourable** by account type: more revenue is favourable, more cost is unfavourable.
3. **Apply materiality.** A line is *material* (worth commenting on) only if its variance passes **both** tests: at least Rs 5 lakh **and** at least 5% of its budget for a month (Rs 10 lakh and Rs 15 lakh for QTD and YTD).
4. **Split the drivers.** For lines with volumes: how much came from selling more or fewer units and how much from the price per unit. Across products: a full price-volume-mix (PVM) split of revenue and gross margin, checked to add up exactly.
5. **Flag patterns.** *Timing*: over budget one month and under the next by a similar amount (within 25%). *Recurring*: the same direction three or more months running.
6. **Draft the commentary** from `templates/commentary.yaml`: one sentence per material line, largest first, amounts in Rs lakh and crore, the drivers and flags in words, each ending with `[reason]` for the analyst. Plus an executive summary paragraph.
7. **Write** an Excel workbook, a Markdown commentary file and two charts.

```mermaid
flowchart LR
    A[actuals.csv<br>budget.csv] --> B[Load and check<br>column names from config]
    C[config.yaml<br>materiality, P&L lines] --> B
    B --> D[Month / QTD / YTD variances<br>favourable or unfavourable]
    D --> E[Materiality:<br>Rs AND % of budget]
    D --> F[Price-volume-mix<br>by product]
    D --> G[Timing and<br>recurring flags]
    E & F & G --> H[Sentence rules]
    T[templates/commentary.yaml<br>the wording] --> H
    H --> I[variance_report.xlsx<br>commentary.md<br>charts]
```

## Results on the Sample Data

The sample is a year of budget (April 2026 to March 2027) and eight months of actuals for Kaveri Snacks & Foods, with four stories planted on purpose (see [About the Data](#about-the-data)). The report month is November 2026. This is the console output of the command above:

```
Kaveri Snacks & Foods Pvt Ltd (sample data): November 2026 close, FY 2026-27
Input problems reported: 3

Rs lakh                    Month act   budget     var    YTD act   budget     var
Revenue                        986.4    990.0    -3.6     7431.9   7479.0   -47.1
Material cost                  563.6    567.6    +4.0     4247.1   4284.6   +37.5
Gross margin                   422.8    422.4    +0.4     3184.8   3194.4    -9.6
Employee costs                 101.8    102.0    +0.2      817.9    816.0    -1.9
Advertising & promotion         40.5     58.0   +17.5      422.4    424.0    +1.6
Power & fuel                    46.3     40.0    -6.3      370.4    332.0   -38.4
Freight & warehousing           48.2     47.0    -1.2      373.0    376.0    +3.0
Other operating expenses        37.8     37.0    -0.8      296.1    296.0    -0.1
Unmapped operating expenses       0.2      0.0    -0.2        0.2      0.0    -0.2
Total operating expenses       274.7    284.0    +9.3     2280.1   2244.0   -36.1
EBITDA                         148.1    138.4    +9.7      904.8    950.4   -45.6
(var = effect on profit: + favourable, - unfavourable)

Material lines, November 2026: 4 of 26
Material lines, Q3 to date (Oct-Nov 2026): 3 of 26
Material lines, Year to date (Apr-Nov 2026): 1 of 26
PVM check, November 2026: largest gap between parts and total = revenue Rs 0.000000, gross margin Rs 0.000000
PVM check, Year to date (Apr-Nov 2026): largest gap between parts and total = revenue Rs 0.000000, gross margin Rs 0.000000
```

(1 lakh = 1,00,000 rupees; 1 crore = 100 lakh. EBITDA = earnings before interest, tax, depreciation and amortisation, here gross margin minus operating expenses.)

### 1. The drafted commentary for November

Only 4 of the 26 lines pass both materiality tests, so only 4 sentences are written, largest first:

> 1. Advertising & promotion (Marketing) is Rs 17.5 lakh (31.8%) under budget, favourable. Likely timing: it reverses a Rs 18.0 lakh overspend in October 2026. [reason]
> 2. Sales revenue (Namkeen) is Rs 13.8 lakh (5.2%) below budget, unfavourable: volume 2,640 cases below budget (Rs 21.1 lakh) partly offset by a 3.0% higher price (Rs 7.3 lakh). Unfavourable for 4 months running, since August 2026. [reason]
> 3. Material cost (Namkeen) is Rs 10.8 lakh (7.0%) under budget, favourable: volume 2,640 cases below budget (Rs 12.4 lakh) partly offset by a 1.1% higher cost per case (Rs 1.6 lakh). Favourable for 3 months running, since September 2026. [reason]
> 4. Power & fuel (Plant Operations) is Rs 6.3 lakh (15.9%) over budget, unfavourable. Unfavourable for 6 months running, since June 2026. [reason]

And the executive summary paragraph:

> November 2026: revenue Rs 9.86 crore, Rs 3.6 lakh (0.4%) below budget; gross margin Rs 4.23 crore (42.9% of revenue against 42.7% budgeted), Rs 42,501 above budget; EBITDA Rs 1.48 crore against a budget of Rs 1.38 crore, Rs 9.7 lakh favourable. The three largest drivers were Advertising & promotion (Marketing, Rs 17.5 lakh favourable), Sales revenue (Namkeen, Rs 13.8 lakh unfavourable) and Material cost (Namkeen, Rs 10.8 lakh favourable).

**What this says.** November's EBITDA beat looks good, but most of it is the marketing money spent a month early, so it is not a saving. The planted stories are all found: the Namkeen price rise is named as a price effect that only partly offsets the lost volume, the marketing swing is called timing, and the power overrun is called out as six months running. The two planted immaterial items get no sentence: Biscuits revenue is Rs 7.3 lakh over budget but only 2.2%, and software licences are 18% over budget but only Rs 1.1 lakh.

The recurring flag on Namkeen revenue says "since August", one month earlier than the planted price rise in September. That is the sample's random noise: August happened to be Rs 3.0 lakh below budget as well, above the Rs 2 lakh floor for the recurring flag. The flag reports what the numbers show, which is why each sentence still needs an analyst.

### 2. Year to date: EBITDA bridge

![EBITDA bridge, budget to actual, year to date](images/ebitda_bridge.png)

The bridge walks from budget EBITDA (Rs 9.50 crore) to actual (Rs 9.05 crore). Every step comes from the gross-margin PVM split or an operating-expense line, and the steps add up to the total gap exactly (the check row in the PVM bridge sheet is zero).

**What this says.** The two big adverse steps are the power tariff (Rs 38.4 lakh) and lower sales volume (Rs 25.5 lakh of margin). Higher selling prices won back Rs 23.7 lakh, leaving a gap of Rs 45.6 lakh. Advertising, which caused the biggest swings month by month, is only Rs 1.6 lakh favourable for the year.

### 3. Price-volume-mix, year to date

Revenue (Rs; actual minus budget):

| Product | Budget cases | Actual cases | Budget price | Actual price | Volume | Mix | Price | Total |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| Beverages | 1,83,000 | 1,80,941 | 900 | 901 | -13,16,006 | -5,37,094 | 2,58,531 | -15,94,569 |
| Biscuits | 4,05,000 | 4,06,953 | 600 | 599 | -19,41,649 | 31,13,449 | -3,34,665 | 8,37,135 |
| Namkeen | 2,43,000 | 2,36,358 | 800 | 810 | -15,53,319 | -37,60,281 | 23,37,558 | -29,76,042 |
| Noodles | 2,02,500 | 2,00,990 | 720 | 721 | -11,64,989 | 77,789 | 1,10,779 | -9,76,421 |
| **Total** | | | | | **-59,75,963** | **-11,06,137** | **23,72,203** | **-47,09,897** |

The formulas, in plain words:

- **Volume**: the change in total cases sold, shared out in the budgeted product mix and valued at each product's budget price.
- **Mix**: the change in each product's share of the cases, valued at its budget price. Selling relatively more of the cheaper Biscuits and less of the dearer Namkeen gives a negative mix overall.
- **Price**: the change in price per case, times the cases actually sold.
- Volume + mix for a product = (actual cases - budget cases) x budget price, so volume + mix + price = actual revenue - budget revenue, with nothing left over. The tool checks this for every product and prints the largest gap (Rs 0.000000 above).

Gross margin uses the budget margin per case instead of the price for volume and mix, the same price effect, and adds a **cost per unit** effect (the change in material cost per case times actual cases). For the year: volume -Rs 25.5 lakh, mix -Rs 4.3 lakh, price +Rs 23.7 lakh, cost per unit -Rs 3.4 lakh, total -Rs 9.6 lakh.

### 4. Where the variances sit: cost centre by month

![Variance heatmap by cost centre and month](images/variance_heatmap.png)

**What this says.** Plant Operations is amber every month from June: a small overrun each month that adds up to the largest drag of the year (Rs 38.9 lakh, mostly power). Marketing's -18.0 in October and +17.5 in November cancel out. Namkeen is mildly amber from August on, the lost volume after its price rise.

### 5. Full-year outlook

From `output/commentary.md`. Outlook = YTD actual + budget for the remaining four months. Run-rate = YTD actual / YTD budget x full-year budget (it assumes the YTD gap continues at the same rate, while keeping the budget's seasonality).

| P&L line | FY budget | Outlook | vs budget | Run-rate | vs budget |
|---|---:|---:|---:|---:|---:|
| Revenue | Rs 110.16 crore | Rs 109.69 crore | -Rs 47.1 lakh | Rs 109.47 crore | -Rs 69.4 lakh |
| Gross margin | Rs 47.02 crore | Rs 46.92 crore | -Rs 9.6 lakh | Rs 46.88 crore | -Rs 14.1 lakh |
| Power & fuel | Rs 4.92 crore | Rs 5.30 crore | Rs 38.4 lakh | Rs 5.49 crore | Rs 57.0 lakh |
| EBITDA | Rs 13.42 crore | Rs 12.96 crore | -Rs 45.6 lakh | Rs 12.77 crore | -Rs 64.4 lakh |

**What this says.** If the rest of the year goes to budget, EBITDA lands Rs 45.6 lakh short. If the power overrun and volume shortfall continue, the gap grows to about Rs 64 lakh. The power tariff is the item to re-forecast first.

## Output

`output/variance_report.xlsx`:

| Sheet | Contents |
|---|---|
| Summary P&L | Month, QTD and YTD: actual, budget, variance, %, favourable/(adverse) and prior year, in Rs lakh. Favourable cells shaded blue, unfavourable amber |
| Variance detail | Every cost centre and account for each period, with the volume and price effects, materiality and the flags |
| Monthly detail | The month-by-month variances behind the timing and recurring flags |
| PVM bridge | Revenue and gross-margin PVM by product (month and YTD) with a check column, the formulas in words, and the EBITDA bridge |
| Commentary | The executive summaries and every drafted sentence, with an empty **Analyst comment** column |
| Outlook | Full-year budget, YTD actual + remaining budget, and the run-rate view |
| Data issues | Every input problem with the action taken |

Also `output/commentary.md` (the full commentary, ready to paste into the pack) and the two charts above.

## What It Handles

| Situation | What the tool does |
|---|---|
| Revenue vs cost | Favourable or unfavourable decided by the account type, so "under budget" is good for a cost and bad for revenue |
| Big in rupees, small in % (or the reverse) | Not material: both tests must pass. An unbudgeted line needs only the rupee test |
| A line with volumes | The sentence names the volume and price (or cost per unit) effects, the causes first, then "partly offset by" |
| Over one month, under the next | "Likely timing: it reverses a Rs 18.0 lakh overspend in October 2026." |
| Same direction month after month | "Unfavourable for 6 months running, since June 2026." |
| Wording the team wants changed | Edit `templates/commentary.yaml`; no code change |
| Your own column names or account types | Set them under `columns` and `account_types` in `config.yaml` |
| An account not mapped to a P&L line | Reported and shown as "Unmapped ..." so the totals still tie |
| Bad rows (no amount, unknown account type, bad date) | Skipped and listed in Data issues, with the file row number |
| Duplicate rows for the same month and line | Added together and reported |
| A budgeted line with no actual, or an actual with no budget | Taken as zero and reported |
| Amount that does not equal volume x rate | Reported; the amount is used |
| A product with no volume on one side (new or dropped) | Not split into PVM; shown as "new or dropped" and reported |

## How to Use

```bash
pip install -r requirements.txt
```

Recreate the sample data (optional; it is included):

```bash
python make_sample_data.py
```

Run on the sample data:

```bash
python variance_commentary.py
```

Report an earlier month:

```bash
python variance_commentary.py --month 2026-10
```

Run on your own files:

```bash
python variance_commentary.py --actuals my_actuals.csv --budget my_budget.csv --config my_config.yaml
```

Run the tests:

```bash
python -m pytest
```

| Option | Default | Description |
|---|---|---|
| `--config` | `config.yaml` | Column names, account types, materiality, flags, P&L line mapping |
| `--actuals` | `data/actuals.csv` | Actuals: month, cost centre, account, account type, amount; optional volume, rate, prior year |
| `--budget` | `data/budget.csv` | Budget for the full year, same columns |
| `--template` | `templates/commentary.yaml` | The wording of every sentence (Jinja2 templates) |
| `--month` | latest month in the actuals | The month to report, e.g. `2026-10` |
| `--output` | `output/` | Where the workbook, Markdown and charts go |
| `--no-charts` | off | Skip the PNG charts |
| `--quiet` | off | Do not print each input problem as it is found |

Main settings in `config.yaml`:

| Setting | Sample value | Meaning |
|---|---|---|
| `materiality.month` | `abs: 500000, pct: 5` | Rs 5 lakh and 5% of budget, both needed |
| `materiality.qtd` / `ytd` | Rs 10 lakh / Rs 15 lakh, 5% | Larger periods need larger variances |
| `flags.timing_tolerance_pct` | `25` | The two months must net to within 25% of the larger one |
| `flags.recurring_months` | `3` | Months running in the same direction before a line is called recurring |
| `drivers.min_share` | `0.10` | A driver is named only if it is at least 10% of the variance |
| `pl_lines` | | Which accounts make up each P&L line, in report order |

## About the Data

The data is created by `make_sample_data.py` with a fixed seed: four product lines (Biscuits, Namkeen, Noodles, Beverages) sold in cases, six overhead cost centres, a 12-month budget and eight months of actuals. The planted stories are a 3% Namkeen price rise from September with about 8% fewer cases sold, Rs 18 lakh of November's Diwali campaign spent in October, a power tariff increase from June that the budget missed, and two immaterial November variances. Two input problems are planted too (an amount of "n/a" and an unmapped bank-charges account). Everything else has small random noise, so the results are realistic but tidy; real ledgers have more lines and messier patterns.

Limits of the method:

- **The rules find the "what", not the "why".** The timing flag is a hint from the numbers; only the analyst knows whether the campaign really moved. That is why every sentence ends with `[reason]`.
- **Thresholds are judgement calls.** A line just under the materiality line gets no sentence, however interesting. The Variance detail sheet shows every line for that reason.
- **PVM needs a common unit.** Volume and mix add up cases across products, which is fair when the products are sold in comparable cases. For very different units, use one product group at a time or a weighted unit.
- **The run-rate is a simple extrapolation,** not a forecast. It does not know about price increases or one-off events still to come.

## Project Structure

```
budget-variance-commentary/
├── variance_commentary.py     # loading, variances, PVM, flags, commentary, workbook and charts
├── make_sample_data.py        # recreates the sample data (fixed seed, planted stories)
├── config.yaml                # column names, materiality, flags, P&L line mapping
├── templates/
│   └── commentary.yaml        # the wording of every sentence
├── data/
│   ├── actuals.csv            # April to November 2026, with prior year
│   └── budget.csv             # April 2026 to March 2027
├── tests/
│   └── test_variance.py       # 8 tests
├── images/                    # charts shown in this README
├── requirements.txt
├── README.md
└── LICENSE
```

## Roadmap

- [ ] Compare against the latest forecast as well as the budget
- [ ] Carry the analyst's reasons forward, so a recurring variance keeps last month's explanation as a starting point
- [ ] Read actuals straight from a trial-balance export with a chart-of-accounts mapping

---

**Author:** [Swaminathan Narayanan](https://www.linkedin.com/in/swaminathan-narayanan-9781a7154/): Data Analytics | Excel & VBA Automation | Python | SQL | Power BI
