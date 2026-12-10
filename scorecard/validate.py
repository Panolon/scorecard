"""Structural checks on a parsed Scorecard."""
from __future__ import annotations

import math

from .model import Issue, Scorecard

TOLERANCE = 1e-6


def validate(card: Scorecard) -> list[Issue]:
    """Check the scorecard's structure and return the problems found.

    Per theme: weights sum to 1 at every level, every factor has sub-factors,
    every variable has categories, no negative weights. Across the scorecard:
    unique theme names, no sibling names or categories differing only in case,
    unique grade names. Cross-theme category differences are found by the reader.
    """
    issues: list[Issue] = []
    if not card.factors:
        return [Issue("error", "the weights table has no factors")]

    lowered_themes = [t.lower() for t in card.themes]
    if len(set(lowered_themes)) != len(lowered_themes) or any(not t for t in card.themes):
        issues.append(Issue("error", "theme (sheet) names must be unique and not blank"))

    multi = len(card.themes) > 1
    for theme in card.themes:
        label = theme if multi else None
        factors = [f for f in card.factors if f.in_theme(theme)]
        if not factors:
            issues.append(Issue("error", "the theme has no factors", None, label))
            continue
        _check_sum([f.weight(theme) for f in factors], "factor weights", None, label, issues)
        for f in factors:
            subs = [s for s in f.subfactors if s.in_theme(theme)]
            if not subs:
                issues.append(Issue("error", f"factor '{f.name}' has no sub-factors", f.rows[theme], label))
                continue
            _check_sum([s.weight(theme) for s in subs], f"sub-factor weights under '{f.name}'", f.rows[theme], label, issues)
            for s in subs:
                variables = [v for v in s.variables if v.in_theme(theme)]
                _check_sum([v.weight(theme) for v in variables], f"variable weights under '{s.name}'", s.rows[theme], label, issues)
                for v in variables:
                    if not v.categories:
                        issues.append(Issue("error", f"'{v.name}' ({f.name} / {s.name}) has no categories", v.rows[theme], label))
        for node, kind in _all_nodes(card):
            if node.in_theme(theme) and node.weight(theme) < 0:
                issues.append(Issue("error", f"negative weight {node.weight(theme):g} for {kind} '{node.name}'", node.rows[theme], label))

    _check_case(card.factors, "factors", issues)
    for f in card.factors:
        _check_case(f.subfactors, f"sub-factors under '{f.name}'", issues)
        for s in f.subfactors:
            _check_case(s.variables, f"variables under '{s.name}'", issues)
            for v in s.variables:
                _check_case(v.categories, f"categories of '{v.name}'", issues)

    names = [g.name for g in card.grades]
    if len(set(names)) != len(names):
        issues.append(Issue("error", "Grades: grade names must be unique"))
    _check_pd(card, issues)
    return issues


def _check_pd(card: Scorecard, issues: list[Issue]) -> None:
    """Check the grades' PDs: all or none given, each between 0 and 1, rising as grades worsen."""
    pds = [g.pd for g in card.grades]
    if all(p is None for p in pds):
        return
    if any(p is None for p in pds):
        issues.append(Issue("error", "Grades: PD is given for some grades but not all"))
        return
    for g in card.grades:
        if not 0 <= g.pd <= 1:
            issues.append(Issue("error", f"Grades: PD of '{g.name}' is {g.pd:g}; expected a proportion between 0 and 1 (e.g. 0.016 or 1.6%)"))
    bands = sorted(card.grades, key=lambda g: g.min_score, reverse=True)
    if any(better.pd > worse.pd for better, worse in zip(bands, bands[1:])):
        issues.append(Issue("warning", "Grades: PD does not rise from the best grade to the worst"))


def _check_sum(weights, label, row, theme, issues) -> None:
    """Report an error if `weights` do not sum to 1 (within TOLERANCE)."""
    total = sum(weights)
    if not math.isclose(total, 1.0, abs_tol=TOLERANCE):
        issues.append(Issue("error", f"{label} sum to {total:.4g}, expected 1", row, theme))


def _check_case(items, label, issues) -> None:
    """Report names that differ only in upper/lower case.

    Excel's "=" ignores case, so such categories would score as the first one,
    and such items would be confusing to tell apart across themes.
    """
    lowered = [x.name.lower() for x in items]
    clashes = sorted({x.name for x in items if lowered.count(x.name.lower()) > 1})
    if clashes:
        issues.append(Issue("error", f"{label} differ only in upper/lower case: {', '.join(clashes)}"))


def _all_nodes(card: Scorecard):
    """Yield (node, kind) for every factor, sub-factor and variable."""
    for f in card.factors:
        yield f, "factor"
        for s in f.subfactors:
            yield s, "sub-factor"
            for v in s.variables:
                yield v, "variable"
