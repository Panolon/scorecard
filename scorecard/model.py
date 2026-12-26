"""Data model for a scorecard: Factor -> SubFactor -> Variable -> Category.

A scorecard can have several themes (e.g. "Complete and stabilised",
"Construction phase"). Every node keeps one weight per theme it belongs to; a
node missing from a theme's `weights` is not part of that theme. Categories
and points belong to the variable and are the same in every theme.
"""
from __future__ import annotations

from dataclasses import dataclass, field


@dataclass
class Category:
    name: str
    points: float


@dataclass
class Node:
    name: str
    weights: dict[str, float] = field(default_factory=dict)  # theme -> weight
    rows: dict[str, int] = field(default_factory=dict)       # theme -> input row (for messages)

    def in_theme(self, theme: str) -> bool:
        """True if this item is part of `theme`."""
        return theme in self.weights

    def weight(self, theme: str) -> float:
        """Weight in `theme`, 0 if the item is not part of it."""
        return self.weights.get(theme, 0.0)


@dataclass
class Variable(Node):
    categories: list[Category] = field(default_factory=list)
    # True when the input row had no variable, so the sub-factor is scored directly.
    synthetic: bool = False


@dataclass
class SubFactor(Node):
    variables: list[Variable] = field(default_factory=list)


@dataclass
class Factor(Node):
    subfactors: list[SubFactor] = field(default_factory=list)


@dataclass
class Grade:
    name: str
    min_score: float
    pd: float | None = None  # probability of default as a proportion (0.016 = 1.6%), if given


# Placeholder bands, overridden by an optional "Grades" sheet in the input.
DEFAULT_GRADES = [
    Grade("Strong", 80),
    Grade("Good", 60),
    Grade("Satisfactory", 40),
    Grade("Weak", 0),
]


@dataclass
class Scorecard:
    themes: list[str] = field(default_factory=list)
    factors: list[Factor] = field(default_factory=list)
    grades: list[Grade] = field(default_factory=lambda: list(DEFAULT_GRADES))


@dataclass
class Issue:
    level: str  # "error" or "warning"
    message: str
    row: int | None = None
    theme: str | None = None  # set when the workbook has several themes

    def __str__(self) -> str:
        """Format as "[LEVEL] theme, row N: message" for printing to the console."""
        where = ", ".join(x for x in (self.theme, f"row {self.row}" if self.row else None) if x)
        return f"[{self.level.upper()}] {where + ': ' if where else ''}{self.message}"
