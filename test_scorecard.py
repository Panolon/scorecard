"""Score test customers through the scorecard and write them to test.xlsx.

    python test_scorecard.py weights.xlsx -o test.xlsx --n 3 --seed 42

Customers:
    Lowest     the lowest-point category on every variable (the scorecard's lower bound)
    Highest    the highest-point category on every variable (the upper bound)
    Random k   a uniform pick among each variable's categories

test.xlsx has one sheet per theme (the same customers scored with that theme's
weights and items) and one column group per customer. Every selection is a dropdown, and
all scores are Excel formulas using the scorecard's logic, so selections can be
changed to try other cases. The script also scores each customer in Python and
prints the results. A check row in the workbook compares the two.
"""
import argparse
import random
import sys

import xlsxwriter
from xlsxwriter.utility import xl_col_to_name

from scorecard.reader import read_scorecard
from scorecard.scoring import grade_for, iter_variables, score_card, variable_key
from scorecard.validate import validate
from scorecard.writer import _formats, _pct, _sheet_names, dropdown

ITEM, WEIGHT, LEVEL, FIRST_CUSTOMER_COL = 0, 1, 2, 3
FIRST_ROW = 6  # 1-based row of the first factor
NUMERIC = ">-1E+300"  # SUMIFS criterion matching any number, so excluded items ("") drop out


def make_customers(card, n: int, seed: int) -> list[tuple[str, dict]]:
    """Return [(name, picks)] for Lowest, Highest and n uniform random customers.

    `picks` maps variable_key(...) to a category name ("" for a variable
    without categories, which only happens with --force).
    """
    rng = random.Random(seed)
    lowest, highest = {}, {}
    randoms = [{} for _ in range(n)]
    for f, s, v in iter_variables(card):
        key, cats = variable_key(f, s, v), v.categories
        lowest[key] = min(cats, key=lambda c: c.points).name if cats else ""
        highest[key] = max(cats, key=lambda c: c.points).name if cats else ""
        for picks in randoms:
            picks[key] = rng.choice(cats).name if cats else ""
    return [("Lowest", lowest), ("Highest", highest)] + [(f"Random {k}", p) for k, p in enumerate(randoms, start=1)]


def write_test_workbook(card, customers, path, seed: int) -> None:
    """Write one comparison sheet per theme and the category lists they use ("Scales")."""
    wb = xlsxwriter.Workbook(path)
    fmt = _formats(wb)
    if len(card.themes) > 1:
        sheet_names = _sheet_names([f"Test - {t}" for t in card.themes])
    else:
        sheet_names = ["Test customers"]
    sheets = [wb.add_worksheet(name) for name in sheet_names]
    scales = _scales_sheet(wb.add_worksheet("Scales"), card, fmt)
    for ws, theme in zip(sheets, card.themes):
        _test_sheet(ws, card, theme, customers, scales, fmt, seed)
    sheets[0].activate()
    wb.close()


def _test_sheet(ws, card, theme: str, customers, scales, fmt, seed: int) -> None:
    """Write the comparison sheet for one theme: its items, then a column group per customer."""
    ws.set_column(ITEM, ITEM, 50)
    ws.set_column(WEIGHT, WEIGHT, 9)
    ws.set_column(LEVEL, LEVEL, None, None, {"hidden": True})
    title = "Scorecard test customers" + (f" - {theme}" if len(card.themes) > 1 else "")
    ws.write(0, ITEM, title, fmt["title"])
    ws.write(1, ITEM, f"Lowest / Highest: lowest / highest-point category on every variable. "
                      f"Random: uniform over each variable's categories (seed {seed}).", fmt["note"])
    ws.write(3, ITEM, "Item", fmt["header"])
    ws.write(3, WEIGHT, "Weight", fmt["header"])
    ws.write(4, ITEM, "", fmt["header"])
    ws.write(4, WEIGHT, "", fmt["header"])

    # Plan the rows of the theme's items: (1-based row, level, node, child range).
    rows, r = [], FIRST_ROW
    for f in (f for f in card.factors if f.in_theme(theme)):
        f_entry = [r, "F", f, None]
        rows.append(f_entry)
        r += 1
        for s in (s for s in f.subfactors if s.in_theme(theme)):
            s_entry = [r, "S", s, None]
            rows.append(s_entry)
            r += 1
            for v in (v for v in s.variables if v.in_theme(theme)):
                rows.append([r, "V", (f, s, v), None])
                r += 1
            s_entry[3] = (s_entry[0] + 1, r - 1)
        f_entry[3] = (f_entry[0] + 1, r - 1)
    last = r - 1
    total_row, grade_row, check_row = last + 2, last + 3, last + 4
    g0 = check_row + 4  # first row of the grade bands table
    g1 = g0 + len(card.grades) - 1

    for row, level, node, _ in rows:
        if level == "V":
            f, s, v = node
            ws.write(row - 1, ITEM, v.name, fmt["var"])
            ws.write_number(row - 1, WEIGHT, v.weight(theme), _pct(fmt, "num", v.weight(theme)))
        else:
            style = "factor" if level == "F" else "sub"
            ws.write(row - 1, ITEM, node.name, fmt[style])
            ws.write_number(row - 1, WEIGHT, node.weight(theme), _pct(fmt, style + "_num", node.weight(theme)))
        ws.write_string(row - 1, LEVEL, level)

    for k, (name, picks) in enumerate(customers):
        c0 = FIRST_CUSTOMER_COL + 3 * k
        sel, pts, wtd = (xl_col_to_name(c0 + j) for j in range(3))
        ws.set_column(c0, c0, 32)
        ws.set_column(c0 + 1, c0 + 2, 9)
        ws.merge_range(3, c0, 3, c0 + 2, name, fmt["header"])
        for j, label in enumerate(["Selection", "Points", "Weighted"]):
            ws.write(4, c0 + j, label, fmt["header"])

        for row, level, node, children in rows:
            i = row - 1
            if level == "V":
                key = variable_key(*node)
                ws.write_string(i, c0, picks[key], fmt["input"])
                options, lookup = scales[key]
                if options:
                    ws.data_validation(i, c0, i, c0, dropdown(options, node[2].categories))
                score = f'=IF({sel}{row}="","",{lookup.format(cell=f"{sel}{row}")})'
                ws.write_formula(i, c0 + 1, score, fmt["num"])
                ws.write_formula(i, c0 + 2, f'=IF(ISNUMBER({pts}{row}),$B{row}*{pts}{row},"")', fmt["num"])
            else:
                style = "factor" if level == "F" else "sub"
                ws.write_blank(i, c0, None, fmt[style])
                ws.write_formula(i, c0 + 1, _average(wtd, "V" if level == "S" else "S", *children), fmt[style + "_num"])
                ws.write_formula(i, c0 + 2, f'=IF(ISNUMBER({pts}{row}),$B{row}*{pts}{row},"")', fmt[style + "_num"])

        total = f"{pts}{total_row}"
        ws.write_formula(total_row - 1, c0 + 1, _average(wtd, "F", FIRST_ROW, last), fmt["kpi"])
        names, mins = f"$A${g0}:$A${g1}", f"$B${g0}:$B${g1}"
        match = f"INDEX({names},MATCH(TRUE,INDEX({mins}<={total},0),0))"
        ws.write_formula(grade_row - 1, c0 + 1, f'=IF(ISNUMBER({total}),IFERROR({match},INDEX({names},ROWS({names}))),"")', fmt["kpi_text"])

        expected = score_card(card, picks, theme)["total"]
        if expected is None:
            ws.write_string(check_row - 1, c0 + 1, "", fmt["num"])
            ws.write_formula(check_row - 1, c0 + 2, f'=IF({total}="","OK","DIFF")', fmt["text"])
        else:
            ws.write_number(check_row - 1, c0 + 1, expected, fmt["num"])
            ws.write_formula(check_row - 1, c0 + 2, f'=IF(ISNUMBER({total}),IF(ABS({total}-{pts}{check_row})<1E-9,"OK","DIFF"),"DIFF")', fmt["text"])

    ws.write(total_row - 1, ITEM, "Total score", fmt["total_label"])
    ws.write(grade_row - 1, ITEM, "Grade", fmt["total_label"])
    ws.write(check_row - 1, ITEM, "Python total (as generated) / check", fmt["note"])

    ws.write(g0 - 3, ITEM, "Grade bands (keep sorted from highest to lowest min score)", fmt["note"])
    ws.write(g0 - 2, ITEM, "Grade", fmt["header"])
    ws.write(g0 - 2, WEIGHT, "Min score", fmt["header"])
    for k, g in enumerate(card.grades):
        ws.write_string(g0 - 1 + k, ITEM, g.name, fmt["text"])
        ws.write_number(g0 - 1 + k, WEIGHT, g.min_score, fmt["text"])

    ws.freeze_panes(5, FIRST_CUSTOMER_COL)


def _average(wtd: str, child: str, first: int, last: int) -> str:
    """Formula for the weighted average of the applicable `child` rows in first..last (same as the scorecard)."""
    applicable = f'SUMIFS($B${first}:$B${last},$C${first}:$C${last},"{child}",{wtd}{first}:{wtd}{last},"{NUMERIC}")'
    return f'=IFERROR(SUMIFS({wtd}{first}:{wtd}{last},$C${first}:$C${last},"{child}")/{applicable},"")'


def _scales_sheet(ws, card, fmt) -> dict:
    """List every variable's categories and points; return {key: (dropdown source or None, lookup template)}."""
    ws.set_column(0, 0, 50)
    ws.set_column(1, 1, 60)
    ws.set_column(2, 2, 9)
    for col, label in enumerate(["Variable", "Category", "Points"]):
        ws.write(0, col, label, fmt["header"])
    out, r = {}, 2  # 1-based row of the next category
    for f, s, v in iter_variables(card):
        ws.write(r - 1, 0, f"{f.name} / {s.name} / {v.name}", fmt["sub"])
        first = r
        for c in v.categories:
            ws.write_string(r - 1, 1, c.name, fmt["text"])
            ws.write_number(r - 1, 2, c.points, fmt["text"])
            r += 1
        if v.categories:
            # MATCH on "=" instead of VLOOKUP: no 255-character limit and no wildcards.
            cats, pts = f"Scales!$B${first}:$B${r - 1}", f"Scales!$C${first}:$C${r - 1}"
            out[variable_key(f, s, v)] = (f"={cats}", f"INDEX({pts},MATCH(TRUE,INDEX({cats}={{cell}},0),0))")
        else:
            out[variable_key(f, s, v)] = (None, '""')
            r += 1  # keep the label row clear of the next variable
        r += 1
    ws.protect("", {"format_columns": True})
    return out


def main(argv=None) -> int:
    """Read and validate the weights table, generate the test customers, write test.xlsx and print their scores."""
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("weights", nargs="?", default="weights.xlsx", help="input weights table (default: weights.xlsx)")
    parser.add_argument("-o", "--output", default="test.xlsx", help="output workbook (default: test.xlsx)")
    parser.add_argument("--n", type=int, default=3, help="number of random customers (default: 3)")
    parser.add_argument("--seed", type=int, default=42, help="random seed (default: 42)")
    parser.add_argument("--force", action="store_true", help="run even if the weights table has errors")
    args = parser.parse_args(argv)

    try:
        card, issues = read_scorecard(args.weights)
    except (FileNotFoundError, PermissionError) as exc:
        print(f"Cannot read {args.weights}: {exc}", file=sys.stderr)
        return 1
    issues += validate(card)
    for issue in issues:
        print(issue, file=sys.stderr)
    errors = sum(i.level == "error" for i in issues)
    if errors and not args.force:
        print(f"\n{errors} error(s) in the weights table. Fix them or rerun with --force.", file=sys.stderr)
        return 1

    customers = make_customers(card, args.n, args.seed)
    try:
        write_test_workbook(card, customers, args.output, args.seed)
    except PermissionError:
        print(f"Cannot write {args.output}: close it in Excel and try again.", file=sys.stderr)
        return 1

    for theme in card.themes:
        if len(card.themes) > 1:
            print(f"\n== {theme} ==")
        print(f"{'Customer':<12}{'Total':>10}  Grade")
        for name, picks in customers:
            total = score_card(card, picks, theme)["total"]
            shown = "excluded" if total is None else f"{total:.2f}"
            print(f"{name:<12}{shown:>10}  {grade_for(card, total) or '-'}")
    print(f"\nWrote {args.output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
