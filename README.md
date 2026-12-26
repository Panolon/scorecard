# Scorecard generator

## Basel slotting criteria

This repo builds scorecards for rating specialised lending, such as real estate finance, where repayment depends mainly on the cash flows of the financed asset. The approach is modelled on the Basel Committee's **supervisory slotting approach**, published by the Bank for International Settlements (BIS):

> [Basel Framework, CRE33: IRB approach: supervisory slotting approach for specialised lending](https://www.bis.org/committees/bcbs/basel-framework/81422/chapter.pdf) (effective 15 December 2019, last updated 8 December 2022)

## Overview

From a single weights table (`weights.xlsx`), you can generate a scorecard, test it on sample customers and analyse how its weights behave. Each step is one command and takes about a second or less with the included table, so you can adjust the weights and check the effect straight away.

| Step | Command | What you get |
|---|---|---|
| **Generate** | `main.py` | A ready-to-use Excel scorecard with dropdowns, scores and a grade |
| **[Test](#testing-the-scorecard-with-sample-customers)** | `test_scorecard.py` | The lowest, highest and random sample customers scored side by side, with Excel's totals checked against Python's |
| **[Analyse](#analysing-the-weights)** | `analyze.py` | An offline HTML report showing which variables drive the score, how scores and grades are distributed, and how sensitive grades are to changes in the weights |

Preview of the analysis report for the included `weights.xlsx` (*Complete and stabilised* theme, simulated customers):

[![Analysis report: summary figures, each factor's share of the score, swing by variable and score distribution](docs/analysis-preview.png)](analysis.html)

The full report, [analysis.html](analysis.html), also covers grade sensitivity, a weight stress test and a breakdown of individual customers' scores. Download it and open it in a browser, as GitHub shows only its source code.

In the scorecard workbook, pick a category for each item from a dropdown, and Excel calculates the scores and the grade.

The generated workbook needs only Excel. All scoring is done with Excel formulas, so the file can be filled in, emailed and kept on file without Python.

## Quick start

Requires Python 3.10+.

```
pip install openpyxl xlsxwriter
python main.py weights.xlsx -o scorecard.xlsx
```

| Option | Meaning |
|---|---|
| `weights` | Input weights table (default `weights.xlsx`) |
| `-o`, `--output` | Output workbook (default `scorecard.xlsx`) |
| `--force` | Generate the workbook even if the weights table has errors (for previewing a work in progress) |

If the table has problems, the script lists them with their row numbers (and theme, if there are several) and stops without generating anything.

## Input: the weights table

Each sheet holds one flat table. Row 1 is a header and is skipped. You can add as many factors, sub-factors, variables and categories as you need.

| A | B | C | D | E | F | G | H |
|---|---|---|---|---|---|---|---|
| Factor | W | Sub-factor | W | Variable | W | Category | Points |
| Financial strength | 0.25 | Market conditions | 0.25 | | | Strong: Supply and demand in equilibrium; new competing properties equal to or below forecast demand | 100 |
| | | | | | | Good: Supply and demand in equilibrium; new competing properties roughly equal to forecast demand | 70 |
| | | | | | | Satisfactory: Roughly in equilibrium; competing properties arriving or planned; design may not be state of the art | 40 |
| | | | | | | Weak: Weak market, recovery uncertain; losing tenants at lease expiry; new leases on less favourable terms | 10 |
| | | Financial ratios and advance rate | 0.25 | DSCR | 0.5 | Strong: DSCR is strong | 100 |
| | | | | | | Good: DSCR is satisfactory | 70 |
| | | | | | | Satisfactory: DSCR has deteriorated | 40 |
| | | | | | | Weak: DSCR has deteriorated significantly | 10 |

This is an excerpt from the *Complete and stabilised* sheet of `weights.xlsx`. The factors, sub-factors and category descriptions are adapted from [CRE33.14](https://www.bis.org/committees/bcbs/basel-framework/81422/chapter.pdf).

Rules:

- **One row per category.** Each category gets the points in column H. Points can be negative.
- **A blank cell means "same as the row above".** You only need to fill in a factor, sub-factor or variable on its first row. You can repeat it on later rows if you like, but a repeated weight must be identical each time.
- **A sub-factor can be scored directly.** Leave the Variable name blank (as for Market conditions above) and it is scored as a single variable with weight 1. Its W cell can be blank or 1.
- **Weights must sum to 1** at each level: across all factors, across the sub-factors of each factor, and across the variables of each sub-factor.
- **List only the categories an analyst can choose.** The dropdown offers exactly the categories in the table, with no automatic "Non-applicable" option.
- **Category names can be any length.** Within a variable, two names must not differ only in upper/lower case.

### Themes: one sheet per theme

To score the same kind of deal under different weightings, for example *Complete and stabilised*, *Complete but not stabilised* and *Construction phase* (the property phases in [CRE33.14](https://www.bis.org/committees/bcbs/basel-framework/81422/chapter.pdf)), put each weighting on its own sheet in the same workbook. **The sheet name is the theme name.** A workbook with only one sheet (plus an optional `Grades` sheet) is a single-theme scorecard with no theme selector.

- **Items are matched across themes by name** (Factor / Sub-factor / Variable). A theme can leave out items or add its own, and each theme sets its own weights.
- **Each theme's weights must sum to 1** at every level, checked theme by theme.
- **A variable used in several themes must have the same categories and points in each.** The order can differ; the first theme's order is used.
- **Theme names are limited by Excel's sheet-name rules:** at most 31 characters, and none of `[ ] : * ? / \`.

### Optional: grade bands

Add a sheet named `Grades` with a grade name in column A and a minimum score in column B (row 1 is a header). You can also add a column headed **PD** with each grade's probability of default, as a proportion (`0.016`) or a percentage (`1.6%`):

| Grade | Min score | PD |
|---|---|---|
| Strong | 75 | 0.8% |
| Fair | 50 | 1.6% |
| Satisfactory | 25 | 5.6% |
| Weak | -100 | 16% |

The PDs above are examples and they equal twice the expected loss rates implied by CRE33.9 for specialised lending other than high-volatility commercial real estate (expected loss risk weight × 8%), which is what PD = expected loss ÷ LGD gives with an assumed loss given default (LGD) of 50%:

| Example grade | CRE33 category | CRE33.9 weight | Expected loss (× 8%) | PD at 50% LGD |
|---|---|---|---|---|
| Strong | Strong | 5% | 0.4% | 0.8% |
| Fair | Good | 10% | 0.8% | 1.6% |
| Satisfactory | Satisfactory | 35% | 2.8% | 5.6% |
| Weak | Weak | 100% | 8% | 16% |

Replace them with PDs calibrated to your own portfolio before using them for IFRS 9 or any other real purpose.

If there is no `Grades` sheet, placeholder bands are used: Strong 80, Good 60, Satisfactory 40, Weak 0, with no PD. The bands are shared by all themes.

If PD is given, it must be filled in for every grade and be between 0 and 1. You get a warning if PD doesn't rise from the best grade to the worst.

## Output: the scorecard workbook

| Sheet | Contents |
|---|---|
| **Summary** | A **Theme** dropdown at the top (only when there are several themes). One row per factor (linked to its sheet) with weight, score, weighted score and number of unanswered items. Below that: the total score, the grade, the grade's PD (if the Grades sheet has a PD column), and the grade bands, which you can edit. |
| **Weights** | The factor, sub-factor and variable names, then a column group per theme with that theme's weights and the *Overall weight* (factor × sub-factor × variable). Cells are blank where an item is not in that theme. |
| **One sheet per factor** | The factor row and its total, then each sub-factor followed by its variables. Each variable has a dropdown (yellow cell), and its categories and points are listed alongside. The factor score is in the top right, and the selected theme is shown under the title. |

The sheets are protected. Only the dropdowns, the theme selector and the grade bands can be edited. To change weights or categories, edit the input table and generate the workbook again.

### Switching theme

The Weight column on every sheet follows the theme selected on the Summary, and all scores recalculate. Items that are not part of the selected theme are **greyed out**, show a weight of 0%, and are left out of the scores and the Unanswered count. A factor that isn't used at all shows "(not used in this theme)" under its title.

Switching theme keeps the analyst's answers. Answers on items outside the theme are kept but ignored, so switching back restores them.

### How scores are calculated

- **Variable score:** the points of the selected category.
- **Sub-factor score:** the weighted average of its variable scores.
- **Factor score:** the weighted average of its sub-factor scores.
- **Total score:** the weighted average of the factor scores.
- **Grade:** the highest band whose minimum score the total reaches. A total below every band gets the lowest grade.
- **PD:** the PD of that grade, from the grade-band table.

All weights are those of the selected theme.

**Unanswered items** are left out, and the remaining weights at that level are re-scaled to sum to 1. For example, if one of two equally weighted variables is unanswered, the other counts 100%. If nothing under a sub-factor or factor is answered, that whole level is left out the same way. Unanswered items are counted in the *Unanswered* column on the Summary sheet, so check that it shows 0 before you rely on the score.

**Items not in the selected theme** are left out in the same way, but they are not counted as unanswered.

## Testing the scorecard with sample customers

`test_scorecard.py` scores made-up customers and writes them side by side to `test.xlsx`:

```
python test_scorecard.py weights.xlsx -o test.xlsx --n 3 --seed 42
```

| Customer | Selection on every variable | Purpose |
|---|---|---|
| Lowest | The category with the fewest points | Lowest possible score |
| Highest | The category with the most points | Highest possible score |
| Random 1..n | A uniformly random category | Typical cases |

`--n` sets the number of random customers (default 3). `--seed` makes the random picks repeatable (default 42). `--force` runs even if the weights table has errors.

`test.xlsx` has one sheet per theme. The customers are the same on every sheet, so you can compare a customer across themes, and each sheet lists only that theme's items, with its weights. On each sheet, each customer has a *Selection / Points / Weighted* column group. The rows show every factor, sub-factor and variable, followed by the total score and the grade. The selections are dropdowns and the scores are Excel formulas, so you can change a selection to try another case. The *Scales* sheet lists every variable's categories.

The script also scores each customer in Python and prints the totals. The *Python total / check* row in `test.xlsx` shows **OK** when Excel's total matches the Python total. It shows **DIFF** after you change a selection, because the Python value is the one from when the file was generated.

## Analysing the weights

`analyze.py` writes an HTML report on how the weights drive customer scores. The report works offline and has one tab per theme.

```
pip install numpy
python analyze.py weights.xlsx -o analysis.html --sims 20000 --seed 42 --shock 0.1
```

With every item answered, the total is `Σ W × points`, where `W = w_factor × w_subfactor × w_variable`. The report shows:

| Section | What it shows |
|---|---|
| Tiles | Number of variables, effective number of variables `1 / ΣW²`, score range, expected score and spread |
| Where the score comes from | Each factor's share of the weight, of the swing and of the variance |
| Swing by variable | `W × (max − min points)`: how far each variable can move the score |
| Score distribution | Scores of simulated customers, with the grade bands and the share in each |
| Grade sensitivity | Share of customers whose grade changes when one variable moves one category |
| Factor weight stress test | Share of customers whose grade changes when a factor weight moves by ±`--shock` |
| One customer's score | Waterfall from the average customer to the final score, for the test customers |
| All variables | Sortable table of the numbers above |

Simulated customers pick each category with equal chance, as in `test_scorecard.py`. `--customers` sets the number of random customers in the waterfall (default 3). The script stops if the weights table has errors.

## Project layout

```
main.py                 command-line entry point
test_scorecard.py       writes test.xlsx with Lowest / Highest / Random test customers
analyze.py              writes an HTML report on how the weights drive scores
scorecard/
  model.py              data classes: Factor > SubFactor > Variable > Category (each item has a weight per theme), Grade, Issue
  reader.py             reads each theme sheet (filling blanks from the row above), combines the themes, reads the Grades sheet
  validate.py           checks per theme that weights sum to 1, that every item has categories, etc.
  scoring.py            scores a customer in Python, using the same rules as the workbook
  writer.py             builds the output workbook with xlsxwriter
```



## License

Released under the [MIT License](LICENSE).

The licence does not cover material from the Basel Framework, which is © Bank for International Settlements. This includes the CRE33 wording adapted in `weights.xlsx`, `analysis.html` and this README. Check the [BIS website](https://www.bis.org) for its terms of use before reusing that material. This project is not affiliated with or endorsed by the BIS.
