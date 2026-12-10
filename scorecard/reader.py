"""Read the weights workbook into a Scorecard tree.

Every sheet is a theme named after the sheet, except an optional sheet named
"Grades" (Grade | Min score), which holds the grade bands shared by all themes.
Each theme sheet holds the same table (row 1 is a header and is skipped):
    A Factor | B W | C Sub-factor | D W | E Variable | F W | G Category | H Points

Blank name/weight cells inherit from the row above, so the parent levels only
need to be written once. A row with no variable scores the sub-factor directly.
Items are matched across themes by name; a variable shared by several themes
must have the same categories and points in each.
"""
from __future__ import annotations

import math

import openpyxl

from .model import Category, Factor, Grade, Issue, Scorecard, SubFactor, Variable


def read_scorecard(path) -> tuple[Scorecard, list[Issue]]:
    """Read the weights workbook at `path`.

    Returns the scorecard (every item of every theme, each with its per-theme
    weights) and the problems found while reading. Structural checks such as
    weight sums are in validate.
    """
    wb = openpyxl.load_workbook(path, data_only=True)
    theme_sheets = [ws for ws in wb.worksheets if ws.title.strip().lower() != "grades"]
    card = Scorecard(themes=[ws.title.strip() for ws in theme_sheets])
    issues: list[Issue] = []
    multi = len(theme_sheets) > 1
    theme_cats: dict[int, dict[str, list[Category]]] = {}  # id(variable) -> theme -> categories
    for ws, theme in zip(theme_sheets, card.themes):
        found: list[Issue] = []
        _read_theme(ws, theme, card, found, theme_cats)
        for issue in found:
            issue.theme = theme if multi else None
        issues += found
    issues += _merge_categories(card, theme_cats, multi)

    grades_ws = next((ws for ws in wb.worksheets if ws.title.strip().lower() == "grades"), None)
    if grades_ws is not None:
        _read_grades(grades_ws, card, issues)
    return card, issues


def _read_theme(ws, theme: str, card: Scorecard, issues: list[Issue], theme_cats) -> None:
    """Add the items of one theme sheet to `card`, recording their weights for `theme`.

    Tracks the current factor, sub-factor and variable so blank cells inherit
    from the row above. Items already seen (in this or another theme) are
    reused, and a repeated weight within the theme must match the first one.
    The theme's categories are collected in `theme_cats` for _merge_categories.
    """
    cur_f: Factor | None = None
    cur_s: SubFactor | None = None
    cur_v: Variable | None = None

    for r, raw in enumerate(ws.iter_rows(min_row=2, max_col=8, values_only=True), start=2):
        raw = list(raw) + [None] * (8 - len(raw))
        if all(_text(v) is None for v in raw):
            continue
        fname, sname, vname, cname = (_text(raw[i]) for i in (0, 2, 4, 6))
        fw, sw, vw, cpts = (_num(raw[i], r, issues) for i in (1, 3, 5, 7))

        # Factor
        if fname is None:
            if cur_f is None:
                issues.append(Issue("error", "no factor given and none above to inherit", r))
                continue
            f = cur_f
        else:
            f = _find_or_add(card.factors, fname, Factor)
        _attach(f, theme, fw, "factor", r, issues)
        if f is not cur_f:
            cur_f, cur_s, cur_v = f, None, None

        # Sub-factor
        if sname is None:
            if cur_s is None:
                if any(v is not None for v in (vname, vw, cname, cpts)):
                    issues.append(Issue("error", f"no sub-factor given under factor '{f.name}'", r))
                continue
            s = cur_s
        else:
            s = _find_or_add(f.subfactors, sname, SubFactor)
        _attach(s, theme, sw, "sub-factor", r, issues)
        if s is not cur_s:
            cur_s, cur_v = s, None

        # Variable (a sub-factor without variables is scored as a single variable of weight 1)
        if vname is None:
            if cur_v is None:
                cur_v = _find_or_add(s.variables, s.name, lambda name: Variable(name, synthetic=True))
                _attach(cur_v, theme, vw, "variable", r, issues, default=1.0)
            v = cur_v
        else:
            v = cur_v = _find_or_add(s.variables, vname, Variable)
        _attach(v, theme, vw, "variable", r, issues)

        # Category
        cats = theme_cats.setdefault(id(v), {}).setdefault(theme, [])
        if cname is None:
            if cpts is not None:
                issues.append(Issue("error", f"points given without a category for '{v.name}'", r))
        elif any(c.name == cname for c in cats):
            issues.append(Issue("error", f"duplicate category '{cname}' for '{v.name}'", r))
        elif cpts is None:
            issues.append(Issue("error", f"category '{cname}' has no points", r))
        else:
            cats.append(Category(cname, cpts))


def _find_or_add(nodes: list, name: str, make):
    """Return the node called `name` in `nodes`, appending a new one made by `make(name)` if missing."""
    node = next((x for x in nodes if x.name == name), None)
    if node is None:
        node = make(name)
        nodes.append(node)
    return node


def _attach(node, theme: str, weight, level: str, row: int, issues: list[Issue], default=None) -> None:
    """Record `node`'s weight in `theme` the first time the theme mentions it; check repeats match."""
    if theme not in node.weights:
        if weight is None and default is None:
            issues.append(Issue("error", f"{level} '{node.name}' has no weight", row))
        node.weights[theme] = weight if weight is not None else (default or 0.0)
        node.rows[theme] = row
    elif weight is not None and not math.isclose(node.weights[theme], weight, abs_tol=1e-9):
        issues.append(Issue("error", f"{level} '{node.name}' has weight {weight:g} here but {node.weights[theme]:g} above", row))


def _merge_categories(card: Scorecard, theme_cats, multi: bool) -> list[Issue]:
    """Set each variable's categories from the first theme using it; report themes that differ."""
    issues = []
    for f in card.factors:
        for s in f.subfactors:
            for v in s.variables:
                per_theme = theme_cats.get(id(v), {})
                themes = [t for t in card.themes if v.in_theme(t)]
                if not themes:
                    continue
                v.categories = per_theme.get(themes[0], [])
                reference = {(c.name, c.points) for c in v.categories}
                for t in themes[1:]:
                    if {(c.name, c.points) for c in per_theme.get(t, [])} != reference:
                        issues.append(Issue(
                            "error",
                            f"'{v.name}' ({f.name} / {s.name}) has different categories or points than in '{themes[0]}'",
                            v.rows.get(t), t if multi else None))
    return issues


def _read_grades(ws, card: Scorecard, issues: list[Issue]) -> None:
    """Replace `card.grades` with the bands on `ws`, sorted by min score, highest first.

    Columns A and B hold the grade and its min score. A column headed "PD", if
    present, holds each grade's probability of default.
    """
    header = [(_text(v) or "").lower() for v in next(ws.iter_rows(max_row=1, values_only=True), ())]
    pd_col = header.index("pd") if "pd" in header else None
    grades = []
    for r, raw in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        raw = list(raw) + [None] * 2
        name = _text(raw[0])
        score = _num(raw[1], r, issues)
        pd = _num(raw[pd_col], r, issues) if pd_col is not None and pd_col < len(raw) else None
        if name is None and score is None and pd is None:
            continue
        if name is None or score is None:
            issues.append(Issue("error", "Grades: each row needs a grade name and a min score", r))
            continue
        grades.append(Grade(name, score, pd))
    if grades:
        card.grades = sorted(grades, key=lambda g: g.min_score, reverse=True)


def _text(value) -> str | None:
    """Cell value as text with whitespace and line breaks collapsed; None if blank."""
    if value is None:
        return None
    text = " ".join(str(value).split())
    return text or None


def _num(value, row: int, issues: list[Issue]) -> float | None:
    """Cell value as a float; None if blank.

    Also accepts text such as "0,2" or "20%". Anything else is reported as an
    error and returns None.
    """
    if value is None or (isinstance(value, str) and not value.strip()):
        return None
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value)
    text = str(value).strip().replace(",", ".")
    pct = text.endswith("%")
    try:
        number = float(text.rstrip("%").strip())
    except ValueError:
        issues.append(Issue("error", f"'{value}' is not a number", row))
        return None
    return number / 100 if pct else number
