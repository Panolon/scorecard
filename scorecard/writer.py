"""Render a Scorecard as a self-contained Excel workbook with live formulas.

Sheets: Summary, Weights, then one sheet per factor. On a factor sheet every
variable has a dropdown fed by its category scale (listed beside it), and all
scores are Excel formulas. An unanswered item is left out and the remaining
weights at that level are re-scaled to sum to 1.

With several themes, a dropdown on the Summary (named cell `Theme`) selects
the theme. Each item's per-theme weights sit in hidden columns and the visible
weight follows the selected theme. Items not in the theme are greyed out and
left out the same way.
"""
from __future__ import annotations

import math
import re

import xlsxwriter
from xlsxwriter.utility import xl_col_to_name

from .model import Factor, Scorecard

# Factor sheet columns (0-based for xlsxwriter, letters for formulas).
ITEM, SEL, WEIGHT, SCORE, WEIGHTED, CAT, PTS = 0, 1, 2, 3, 4, 6, 7
LEVEL, APPLIES, IN_THEME, THEME_W = 10, 11, 12, 13  # hidden: K level, L applicable, M in theme, N.. weight per theme
FACTOR_ROW = 4  # 1-based row holding the factor totals
FIRST_ROW = 6   # 1-based row of the first sub-factor
PCT_DECIMALS = 3  # max decimals shown on weights (overall weights can be e.g. 0.874%)
EXCEL_VALIDATION_MAX = 255  # longest value Excel's data validation (and VLOOKUP/MATCH) can compare
GREY = {"font_color": "#A6A6A6", "bg_color": "#F2F2F2"}  # items not in the selected theme

# Summary sheet: theme selector and the hidden theme list.
THEME_CELL, THEME_LIST_COL = "$B$2", "H"


def write_workbook(card: Scorecard, path) -> None:
    """Write the scorecard workbook to `path`: Summary, Weights, then one sheet per factor."""
    wb = xlsxwriter.Workbook(path)
    fmt = _formats(wb)
    multi = len(card.themes) > 1
    n = len(card.themes)
    wb.define_name("ThemeList", f"=Summary!${THEME_LIST_COL}$1:${THEME_LIST_COL}${n}")
    wb.define_name("Theme", f"=Summary!{THEME_CELL}" if multi else f"=Summary!${THEME_LIST_COL}$1")

    names = _sheet_names([f.name for f in card.factors])
    summary = wb.add_worksheet("Summary")
    weights = wb.add_worksheet("Weights")
    for factor, name in zip(card.factors, names):
        _factor_sheet(wb.add_worksheet(name), factor, card.themes, fmt)
    _weights_sheet(weights, card, fmt)
    _summary_sheet(summary, card, names, fmt)
    wb.close()


def _formats(wb):
    """Create the cell formats used across all sheets, keyed by role (title, header, input, ...)."""
    base = {"font_name": "Calibri", "font_size": 10, "valign": "vcenter"}

    def f(**kw):
        """Add a format built on the shared base style."""
        return wb.add_format({**base, **kw})

    styles = {
        "title": dict(bold=True, font_size=14, font_color="#1F3864"),
        "header": dict(bold=True, bg_color="#D9D9D9", bottom=1),
        "factor": dict(bold=True, bg_color="#1F3864", font_color="white"),
        "factor_num": dict(bold=True, bg_color="#1F3864", font_color="white", num_format="0.00"),
        "sub": dict(bold=True, bg_color="#DDEBF7"),
        "sub_num": dict(bold=True, bg_color="#DDEBF7", num_format="0.00"),
        "var": dict(indent=1, text_wrap=True),
        "num": dict(num_format="0.00"),
        "input": dict(bg_color="#FFF2CC", border=1, border_color="#BFBFBF", locked=False, text_wrap=True),
        "select": dict(bg_color="#FFF2CC", border=1, border_color="#BFBFBF", locked=False, text_wrap=True, align="center"),
        "input_num": dict(bg_color="#FFF2CC", border=1, border_color="#BFBFBF", locked=False),
        "scale_head": dict(italic=True, bg_color="#DDEBF7", bottom=1),
        "scale": dict(text_wrap=True),
        "scale_num": dict(),
        "total": dict(bold=True, top=1, num_format="0.00"),
        "total_label": dict(bold=True, top=1),
        "kpi_label": dict(bold=True, align="right"),
        "kpi": dict(bold=True, font_size=12, bg_color="#1F3864", font_color="white", num_format="0.00", align="center"),
        "kpi_text": dict(bold=True, font_size=12, bg_color="#1F3864", font_color="white", align="center"),
        "note": dict(italic=True, font_color="#7F7F7F"),
        "theme": dict(bold=True, font_color="#C65911"),
        "text": dict(),
        "link": dict(font_color="#0563C1", underline=1),
    }
    fmt = {name: f(**kw) for name, kw in styles.items()}
    # Percentage variants for weights, with 0 to PCT_DECIMALS decimals (picked per value by _pct).
    for name in ("num", "factor_num", "sub_num", "total", "kpi", "input_num"):
        fmt[name + "_pct"] = [
            f(**{**styles[name], "num_format": "0" + ("." + "0" * d if d else "") + "%"})
            for d in range(PCT_DECIMALS + 1)
        ]
    fmt["grey"] = wb.add_format(GREY)  # conditional format, so no base style
    return fmt


def _pct(fmt, role: str, *values: float):
    """Percentage format in style `role` with only the decimals the values need (23%, 23.5%).

    With several values (one per theme), uses enough decimals for all of them.
    """
    def decimals(value):
        pct = value * 100
        return next((d for d in range(PCT_DECIMALS) if math.isclose(pct, round(pct, d), abs_tol=1e-9)), PCT_DECIMALS)

    return fmt[role + "_pct"][max((decimals(v) for v in values), default=0)]


def _theme_weights(ws, i: int, node, themes: list[str]) -> tuple[str, str]:
    """Write `node`'s per-theme weights into the hidden columns of 0-based row `i`.

    Returns formulas for the selected theme's weight (0 if not in the theme) and
    for whether the node is in the selected theme.
    """
    for k, theme in enumerate(themes):
        if node.in_theme(theme):
            ws.write_number(i, THEME_W + k, node.weight(theme))
    r = i + 1
    first, last = xl_col_to_name(THEME_W), xl_col_to_name(THEME_W + len(themes) - 1)
    pick = f"INDEX(${first}{r}:${last}{r},MATCH(Theme,ThemeList,0))"
    return f"={pick}", f'={pick}<>""'


def _factor_sheet(ws, factor: Factor, themes: list[str], fmt) -> None:
    """Lay out one factor: title and score box on top, the factor row, then each sub-factor and its variables.

    Hidden columns K (level: F/S/V), L (applicable) and M (in selected theme)
    let the factor and sub-factor formulas average only their direct,
    applicable children; N onwards hold the weight in each theme.
    """
    ws.set_column(ITEM, ITEM, 45)
    ws.set_column(SEL, SEL, 45)
    ws.set_column(WEIGHT, WEIGHTED, 10)
    ws.set_column(5, 5, 2)
    ws.set_column(CAT, CAT, 55)
    ws.set_column(PTS, PTS, 8)
    ws.set_column(LEVEL, THEME_W + len(themes) - 1, None, None, {"hidden": True})

    ws.write(0, ITEM, factor.name, fmt["title"])
    if len(themes) > 1:
        ws.write_formula(1, ITEM, f'="Theme: "&Theme&IF($M${FACTOR_ROW},""," (not used in this theme)")', fmt["theme"])
    ws.write(0, CAT, "Weighted score", fmt["kpi_label"])
    ws.write_formula(0, PTS, f"=E{FACTOR_ROW}", fmt["kpi"])
    ws.write(1, CAT, "Score (0-100)", fmt["kpi_label"])
    ws.write_formula(1, PTS, f"=D{FACTOR_ROW}", fmt["kpi"])
    for col, label in zip(range(ITEM, WEIGHTED + 1), ["Item", "Selection", "Weight", "Score", "Weighted score"]):
        ws.write(2, col, label, fmt["header"])

    r = FIRST_ROW  # 1-based
    for sub in factor.subfactors:
        sub_row = r
        r += 1
        for var in sub.variables:
            r = _variable_block(ws, var, r, themes, fmt)
        _level_row(ws, sub_row, sub, "S", "V", sub_row + 1, r - 1, themes, fmt, "sub")
        r += 1
    _level_row(ws, FACTOR_ROW, factor, "F", "S", FIRST_ROW, r - 1, themes, fmt, "factor")

    if len(themes) > 1:
        ws.conditional_format(FACTOR_ROW - 1, ITEM, r - 1, WEIGHTED, {
            "type": "formula", "criteria": f'=AND($K{FACTOR_ROW}<>"",NOT($M{FACTOR_ROW}))', "format": fmt["grey"]})
    ws.freeze_panes(3, 0)
    ws.protect("", {"format_columns": True, "format_rows": True})


def _variable_block(ws, var, r: int, themes: list[str], fmt) -> int:
    """Write a variable row plus its scale; return the next free 1-based row.

    The row starting at `r` gets the dropdown, weight, score and weighted score.
    Its categories and points are listed in G:H, and they feed both the
    dropdown and the score lookup.
    """
    i = r - 1
    weight, in_theme = _theme_weights(ws, i, var, themes)
    ws.write(i, ITEM, var.name, fmt["var"])
    n = len(var.categories)
    # The selection cell spans the scale header and categories; formulas refer to its top cell.
    if n:
        ws.merge_range(i, SEL, i + n, SEL, None, fmt["select"])
    else:
        ws.write_blank(i, SEL, None, fmt["select"])
    ws.write_formula(i, WEIGHT, weight, _pct(fmt, "num", *var.weights.values()))
    ws.write(i, CAT, "Category", fmt["scale_head"])
    ws.write(i, PTS, "Vote", fmt["scale_head"])
    for k, cat in enumerate(var.categories, start=1):
        ws.write_string(i + k, CAT, cat.name, fmt["scale"])
        ws.write_number(i + k, PTS, cat.points, fmt["scale_num"])

    if n:
        options = f"$G${r + 1}:$G${r + n}"
        ws.data_validation(i, SEL, i, SEL, dropdown(f"={options}", var.categories))
        # MATCH on "=" instead of VLOOKUP: no 255-character limit and no wildcards.
        lookup = f'INDEX($H${r + 1}:$H${r + n},MATCH(TRUE,INDEX({options}=B{r},0),0))'
        ws.write_formula(i, SCORE, f'=IF(OR(NOT($M{r}),B{r}=""),"",{lookup})', fmt["num"])
    else:
        ws.write_string(i, SCORE, "", fmt["num"])
    ws.write_formula(i, WEIGHTED, f'=IF(ISNUMBER(D{r}),C{r}*D{r},"")', fmt["num"])
    ws.write_string(i, LEVEL, "V")
    ws.write_formula(i, APPLIES, f"=ISNUMBER(D{r})")
    ws.write_formula(i, IN_THEME, in_theme)
    return r + n + 2  # header row + categories + blank spacer


def dropdown(source: str, categories) -> dict:
    """Data validation options for a category dropdown fed by the range `source`.

    Excel's validation rejects values over 255 characters even when they come
    from the list, so for variables with such categories the error message is
    turned off: the dropdown still works and the score formula does the matching.
    """
    if any(len(c.name) > EXCEL_VALIDATION_MAX for c in categories):
        return {"validate": "list", "source": source, "show_error": False}
    return {
        "validate": "list",
        "source": source,
        "error_title": "Invalid selection",
        "error_message": "Pick a category from the list.",
    }


def _level_row(ws, row, node, level, child, first, last, themes, fmt, style) -> None:
    """Write a sub-factor or factor row whose score is the weighted average of its applicable children.

    Children are the rows between `first` and `last` tagged `child` in column K.
    Excluded children (not in the theme or unanswered) drop out of the
    denominator, so the remaining weights are re-scaled to sum to 1.
    `style` is "sub" or "factor".
    """
    i = row - 1
    text_fmt, num_fmt = fmt[style], fmt[style + "_num"]
    weight, in_theme = _theme_weights(ws, i, node, themes)
    rng = lambda col: f"{col}{first}:{col}{last}"
    applicable = f'SUMIFS({rng("C")},{rng("K")},"{child}",{rng("L")},TRUE)'
    score = f'=IF(NOT($M{row}),"",IFERROR(SUMIFS({rng("E")},{rng("K")},"{child}")/{applicable},""))'
    ws.write(i, ITEM, node.name, text_fmt)
    ws.write_blank(i, SEL, None, text_fmt)
    ws.write_formula(i, WEIGHT, weight, _pct(fmt, style + "_num", *node.weights.values()))
    ws.write_formula(i, SCORE, score, num_fmt)
    ws.write_formula(i, WEIGHTED, f'=IF(ISNUMBER(D{row}),C{row}*D{row},"")', num_fmt)
    ws.write_string(i, LEVEL, level)
    ws.write_formula(i, APPLIES, f"=ISNUMBER(D{row})")
    ws.write_formula(i, IN_THEME, in_theme)


def _weights_sheet(ws, card: Scorecard, fmt) -> None:
    """Write the weights table: one row per variable, then a column group per theme.

    Each group holds the factor, sub-factor and variable weights and the overall
    weight (their product); cells are blank where the item is not in that theme.
    """
    for col, (label, width) in enumerate(zip(["Factor", "Sub-factor", "Variable"], [30, 40, 45])):
        ws.set_column(col, col, width)
        ws.write(0, col, "", fmt["header"])
        ws.write(1, col, label, fmt["header"])
    for k, theme in enumerate(card.themes):
        c0 = 3 + 4 * k
        ws.set_column(c0, c0 + 2, 10)
        ws.set_column(c0 + 3, c0 + 3, 14)
        ws.merge_range(0, c0, 0, c0 + 3, theme, fmt["header"])
        for j, label in enumerate(["W factor", "W sub-factor", "W variable", "Overall weight"]):
            ws.write(1, c0 + j, label, fmt["header"])

    r = 2  # 0-based
    totals = [0.0] * len(card.themes)
    for f in card.factors:
        for s in f.subfactors:
            for v in s.variables:
                ws.write(r, 0, f.name, fmt["text"])
                ws.write(r, 1, s.name, fmt["text"])
                if not v.synthetic:
                    ws.write(r, 2, v.name, fmt["text"])
                for k, theme in enumerate(card.themes):
                    if not v.in_theme(theme):
                        continue
                    c0 = 3 + 4 * k
                    cf, cs, cv = (xl_col_to_name(c0 + j) + str(r + 1) for j in range(3))
                    overall = f.weight(theme) * s.weight(theme) * v.weight(theme)
                    totals[k] += overall
                    ws.write_number(r, c0, f.weight(theme), _pct(fmt, "num", f.weight(theme)))
                    ws.write_number(r, c0 + 1, s.weight(theme), _pct(fmt, "num", s.weight(theme)))
                    if v.synthetic:
                        ws.write_formula(r, c0 + 3, f"={cf}*{cs}", _pct(fmt, "num", overall))
                    else:
                        ws.write_number(r, c0 + 2, v.weight(theme), _pct(fmt, "num", v.weight(theme)))
                        ws.write_formula(r, c0 + 3, f"={cf}*{cs}*{cv}", _pct(fmt, "num", overall))
                r += 1
    ws.write(r, 2, "Total", fmt["total_label"])
    for k in range(len(card.themes)):
        col = xl_col_to_name(3 + 4 * k + 3)
        ws.write_formula(r, 3 + 4 * k + 3, f"=SUM({col}3:{col}{r})", _pct(fmt, "total", totals[k]))
    last_col = 3 + 4 * len(card.themes) - 1
    ws.autofilter(1, 0, r - 1, last_col)
    ws.freeze_panes(2, 3)
    ws.protect("", {"autofilter": True, "sort": True, "format_columns": True})


def _summary_sheet(ws, card: Scorecard, names: list[str], fmt) -> None:
    """Write the Summary: theme selector, per-factor results linked to the factor sheets,
    total score, grade, its PD (if the grades have one) and editable grade bands.

    `names` are the factor sheet names, in the same order as `card.factors`.
    Hidden columns: F applicable, G in selected theme, H the theme list.
    """
    multi = len(card.themes) > 1
    ws.set_column(0, 0, 40)
    ws.set_column(1, 4, 14)
    ws.set_column(5, 7, None, None, {"hidden": True})
    ws.write(0, 0, "Scorecard summary", fmt["title"])
    for k, theme in enumerate(card.themes):
        ws.write_string(k, 7, theme)
    if multi:
        ws.write(1, 0, "Theme", fmt["kpi_label"])
        ws.write_string(1, 1, card.themes[0], fmt["input"])
        ws.data_validation(1, 1, 1, 1, {
            "validate": "list", "source": "=ThemeList",
            "error_title": "Invalid theme", "error_message": "Pick a theme from the list.",
        })
    for col, label in enumerate(["Factor", "Weight", "Score (0-100)", "Weighted score", "Unanswered"]):
        ws.write(2, col, label, fmt["header"])

    first = 4
    for k, (f, name) in enumerate(zip(card.factors, names)):
        r = first + k
        ref = "'" + name.replace("'", "''") + "'!"
        ws.write_url(r - 1, 0, f"internal:{ref}A1", fmt["link"], string=f.name)
        ws.write_formula(r - 1, 1, f"={ref}C{FACTOR_ROW}", _pct(fmt, "num", *f.weights.values()))
        ws.write_formula(r - 1, 2, f"={ref}D{FACTOR_ROW}", fmt["num"])
        ws.write_formula(r - 1, 3, f'=IF(ISNUMBER(C{r}),B{r}*C{r},"")', fmt["num"])
        ws.write_formula(r - 1, 4, f'=COUNTIFS({ref}$K:$K,"V",{ref}$B:$B,"",{ref}$M:$M,TRUE)', fmt["text"])
        ws.write_formula(r - 1, 5, f"=ISNUMBER(C{r})")
        ws.write_formula(r - 1, 6, f"={ref}M{FACTOR_ROW}")
    last = first + len(card.factors) - 1
    total, grade = last + 1, last + 2
    if multi:
        ws.conditional_format(first - 1, 0, last - 1, 4, {
            "type": "formula", "criteria": f"=NOT($G{first})", "format": fmt["grey"]})

    ws.write(total - 1, 0, "Total", fmt["total_label"])
    theme_sums = [sum(f.weight(t) for f in card.factors) for t in card.themes]
    ws.write_formula(total - 1, 1, f"=SUM(B{first}:B{last})", _pct(fmt, "total", *theme_sums))
    ws.write_formula(total - 1, 2, f'=IFERROR(SUM(D{first}:D{last})/SUMIFS(B{first}:B{last},F{first}:F{last},TRUE),"")', fmt["kpi"])
    ws.write_formula(total - 1, 3, f"=SUM(D{first}:D{last})", fmt["total"])
    ws.write_formula(total - 1, 4, f"=SUM(E{first}:E{last})", fmt["total_label"])

    pds = [g.pd for g in card.grades]
    has_pd = bool(pds) and all(p is not None for p in pds)
    pd_row = grade + 1 if has_pd else None
    g0 = (pd_row or grade) + 8  # first row of the grades table: 5 blank rows, caption, header
    g1 = g0 + len(card.grades) - 1
    names_rng, mins_rng, pds_rng = f"$A${g0}:$A${g1}", f"$B${g0}:$B${g1}", f"$C${g0}:$C${g1}"
    match = f"INDEX({names_rng},MATCH(TRUE,INDEX({mins_rng}<=C{total},0),0))"
    ws.write(grade - 1, 0, "Grade", fmt["total_label"])
    ws.write_formula(grade - 1, 2, f'=IF(ISNUMBER(C{total}),IFERROR({match},INDEX({names_rng},ROWS({names_rng}))),"")', fmt["kpi_text"])
    ws.write(grade - 1, 3, "", fmt["text"])
    if has_pd:
        ws.write(pd_row - 1, 0, "PD", fmt["total_label"])
        ws.write_formula(pd_row - 1, 2, f'=IFERROR(INDEX({pds_rng},MATCH(C{grade},{names_rng},0)),"")', _pct(fmt, "kpi", *pds))

    ws.write(g0 - 3, 0, "Grade bands (editable, keep sorted from highest to lowest min score)", fmt["note"])
    ws.write(g0 - 2, 0, "Grade", fmt["header"])
    ws.write(g0 - 2, 1, "Min score", fmt["header"])
    if has_pd:
        ws.write(g0 - 2, 2, "PD", fmt["header"])
    for k, g in enumerate(card.grades):
        ws.write_string(g0 - 1 + k, 0, g.name, fmt["input"])
        ws.write_number(g0 - 1 + k, 1, g.min_score, fmt["input_num"])
        if has_pd:
            ws.write_number(g0 - 1 + k, 2, g.pd, _pct(fmt, "input_num", *pds))

    ws.write(g1 + 1, 0, "Unanswered items are left out and the remaining weights at that level are re-scaled. "
                        "Check that Unanswered is 0 before relying on the score.", fmt["note"])
    if multi:
        ws.write(g1 + 2, 0, "Items not in the selected theme are greyed out and left out the same way.", fmt["note"])
    ws.protect("", {"format_columns": True})
    ws.activate()


def _sheet_names(factor_names: list[str]) -> list[str]:
    """Turn factor names into valid, unique Excel sheet names (max 31 chars, no []:*?/\\).

    Clashes with each other or with "Summary"/"Weights" get a " (2)", " (3)", ... suffix.
    """
    used = {"summary", "weights"}
    out = []
    for name in factor_names:
        base = re.sub(r"[\[\]:*?/\\]", "", name).strip("' ")[:31] or "Factor"
        candidate, n = base, 2
        while candidate.lower() in used:
            suffix = f" ({n})"
            candidate, n = base[: 31 - len(suffix)] + suffix, n + 1
        used.add(candidate.lower())
        out.append(candidate)
    return out
