"""Score a Scorecard in Python, mirroring the workbook's formulas.

Each level's score is the weighted average of its applicable children, using
the selected theme's weights. An excluded child (not in the theme, unanswered,
or with nothing answered below it) drops out, so the remaining weights are
re-scaled to sum to 1.
"""
from __future__ import annotations

from .model import Scorecard


def variable_key(f, s, v) -> tuple[str, str, str]:
    """Unique key of a variable: its (factor, sub-factor, variable) names."""
    return f.name, s.name, v.name


def iter_variables(card: Scorecard, theme: str | None = None):
    """Yield (factor, sub-factor, variable) for every variable (only those in `theme` if given), in sheet order."""
    for f in card.factors:
        for s in f.subfactors:
            for v in s.variables:
                if theme is None or v.in_theme(theme):
                    yield f, s, v


def score_card(card: Scorecard, picks: dict, theme: str) -> dict:
    """Score one customer under `theme`.

    `picks` maps variable_key(...) to the chosen category name. Returns a dict
    with "variables", "subfactors" and "factors" scores (keyed like the input,
    by (factor, sub-factor) and by factor name) and the "total". Excluded items
    score None.
    """
    variables, subfactors, factors = {}, {}, {}
    for f in card.factors:
        for s in f.subfactors:
            for v in s.variables:
                pick = picks.get(variable_key(f, s, v))
                points = next((c.points for c in v.categories if c.name == pick), None)
                variables[variable_key(f, s, v)] = points if v.in_theme(theme) else None
            subfactors[f.name, s.name] = _weighted_average(
                (v.weight(theme), variables[variable_key(f, s, v)]) for v in s.variables if v.in_theme(theme))
        factors[f.name] = _weighted_average(
            (s.weight(theme), subfactors[f.name, s.name]) for s in f.subfactors if s.in_theme(theme))
    total = _weighted_average((f.weight(theme), factors[f.name]) for f in card.factors if f.in_theme(theme))
    return {"variables": variables, "subfactors": subfactors, "factors": factors, "total": total}


def grade_for(card: Scorecard, total: float | None) -> str | None:
    """Highest grade whose min score `total` reaches; the lowest grade if it reaches none."""
    if total is None or not card.grades:
        return None
    bands = sorted(card.grades, key=lambda g: g.min_score, reverse=True)
    return next((g.name for g in bands if total >= g.min_score), bands[-1].name)


def _weighted_average(pairs) -> float | None:
    """Weighted average of the (weight, score) pairs whose score is not None; None if there are none."""
    pairs = [(w, x) for w, x in pairs if x is not None]
    total_weight = sum(w for w, _ in pairs)
    if not pairs or total_weight == 0:
        return None
    return sum(w * x for w, x in pairs) / total_weight
