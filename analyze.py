"""Analyse how a scorecard's weights drive customer scores and write an HTML report.

    python analyze.py weights.xlsx -o analysis.html --sims 20000 --seed 42 --shock 0.1

With every item answered, the total score is linear in the points:

    total = sum over variables of  W_v * points_v,   W_v = w_factor * w_subfactor * w_variable

so each variable's influence can be measured exactly:

    swing_v     = W_v * (max points - min points)    how far it can move the score
    variance_v  = W_v^2 * Var(points_v)              its share of the score's spread across customers
    N_eff       = 1 / sum W_v^2                      effective number of variables

Simulated customers pick each variable's category uniformly at random (the same
assumption as test_scorecard.py). They give the score distribution, how often a
one-category move changes the grade, and how sensitive grades are to the factor
weights. The report has one tab per theme and works offline (no external files).
"""
import argparse
import json
import math
import sys
from pathlib import Path

import numpy as np

from test_scorecard import make_customers
from scorecard.reader import read_scorecard
from scorecard.scoring import grade_for, iter_variables, score_card, variable_key
from scorecard.validate import validate

HIST_BINS = 40
WATERFALL_TOP = 12  # variables shown individually in a customer's waterfall, the rest are grouped


def analyze_theme(card, theme: str, sims: int, seed: int, shock: float, customers) -> dict:
    """All the numbers the report shows for one theme."""
    factor_index = {f.name: k for k, f in enumerate(card.factors)}
    variables = []
    for f, s, v in iter_variables(card, theme):
        if not v.categories:
            continue
        pts = np.array(sorted(c.points for c in v.categories))
        variables.append({
            "key": variable_key(f, s, v), "f": factor_index[f.name], "factor": f.name, "sub": s.name,
            "name": s.name if v.synthetic else v.name,
            "W": f.weight(theme) * s.weight(theme) * v.weight(theme),
            "wf": f.weight(theme), "within": s.weight(theme) * v.weight(theme), "pts": pts,
        })
    W = np.array([v["W"] for v in variables])
    lo = float(sum(v["W"] * v["pts"].min() for v in variables))
    hi = float(sum(v["W"] * v["pts"].max() for v in variables))
    means = np.array([v["pts"].mean() for v in variables])
    var_pts = np.array([v["pts"].var() for v in variables])
    swing = np.array([v["W"] * (v["pts"].max() - v["pts"].min()) for v in variables])
    var_contrib = W ** 2 * var_pts
    mean = float(W @ means)
    sd = float(math.sqrt(var_contrib.sum()))

    # Simulated customers: idx[c, j] is customer c's category (in points order) on variable j.
    rng = np.random.default_rng(seed)
    idx = np.column_stack([rng.integers(0, len(v["pts"]), sims) for v in variables])
    points = np.column_stack([v["pts"][idx[:, j]] for j, v in enumerate(variables)])
    scores = points @ W
    bands = sorted(card.grades, key=lambda g: g.min_score, reverse=True)
    mins = np.array([g.min_score for g in bands])

    def grades(x):
        """Grade index (0 = best band) of each score, as grade_for does."""
        g = np.full(x.shape, len(bands) - 1)
        for k in range(len(bands) - 1, -1, -1):
            g[x >= mins[k]] = k
        return g

    base = grades(scores)

    # Grade sensitivity: share of customers whose grade changes when one variable moves one category.
    sens_up, sens_down = [], []
    for j, v in enumerate(variables):
        p, i = v["pts"], idx[:, j]
        up, down = i < len(p) - 1, i > 0
        new_up = scores + v["W"] * (p[np.minimum(i + 1, len(p) - 1)] - p[i])
        new_down = scores + v["W"] * (p[np.maximum(i - 1, 0)] - p[i])
        sens_up.append(up & (grades(new_up) != base))
        sens_down.append(down & (grades(new_down) != base))

    # Factor weight stress: shock one factor's weight, re-scale the others to keep the sum at 1.
    theme_factors = [f for f in card.factors if f.in_theme(theme)]
    wf = np.array([f.weight(theme) for f in theme_factors])
    fscores = np.zeros((sims, len(theme_factors)))
    pos = {f.name: k for k, f in enumerate(theme_factors)}
    for j, v in enumerate(variables):
        fscores[:, pos[v["factor"]]] += v["within"] * points[:, j]
    stress = []
    for k, f in enumerate(theme_factors):
        row = {"name": f.name, "f": factor_index[f.name]}
        for side, mult in (("down", 1 - shock), ("up", 1 + shock)):
            w = wf.copy()
            w[k] *= mult
            w /= w.sum()
            new = fscores @ w
            row[side] = float((grades(new) != base).mean())
            row[side + "Shift"] = float((new - scores).mean())
        stress.append(row)

    counts, edges = np.histogram(scores, bins=HIST_BINS, range=(lo, hi) if hi > lo else None)

    out_vars = []
    for j, v in enumerate(variables):
        out_vars.append({
            "f": v["f"], "factor": v["factor"], "sub": v["sub"], "name": v["name"], "W": v["W"],
            "min": float(v["pts"].min()), "max": float(v["pts"].max()), "mean": float(means[j]),
            "swing": float(swing[j]), "swingShare": float(swing[j] / swing.sum()) if swing.sum() else 0,
            "varShare": float(var_contrib[j] / var_contrib.sum()) if var_contrib.sum() else 0,
            "sens": float((sens_up[j] | sens_down[j]).mean()),
            "sensUp": float(sens_up[j].mean()), "sensDown": float(sens_down[j].mean()),
        })

    factors = []
    for f in theme_factors:
        members = [j for j, v in enumerate(variables) if v["factor"] == f.name]
        factors.append({
            "name": f.name, "f": factor_index[f.name], "weight": f.weight(theme),
            "swingShare": float(swing[members].sum() / swing.sum()) if swing.sum() else 0,
            "varShare": float(var_contrib[members].sum() / var_contrib.sum()) if var_contrib.sum() else 0,
        })

    # Waterfalls: each variable moves the score from the average customer by W * (points - mean points).
    out_customers = []
    for name, picks in customers:
        contribs = []
        for j, v in enumerate(variables):
            cats = {c.name: c.points for c in _variable(card, v["key"]).categories}
            p = cats.get(picks.get(v["key"]))
            if p is not None:
                contribs.append({"v": j, "pick": picks[v["key"]], "points": p, "delta": v["W"] * (p - means[j])})
        total = score_card(card, picks, theme)["total"]
        if total is None:
            continue
        assert abs(mean + sum(c["delta"] for c in contribs) - total) < 1e-6, "waterfall does not add up"
        out_customers.append({"name": name, "total": total, "grade": grade_for(card, total), "contribs": contribs})

    return {
        "name": theme,
        "kpi": {"n": len(variables), "neff": float(1 / (W ** 2).sum()), "lo": lo, "hi": hi,
                "mean": mean, "sd": sd, "simMean": float(scores.mean()), "simSd": float(scores.std()),
                "sims": sims},
        "factors": factors, "vars": out_vars, "stress": stress, "customers": out_customers,
        "hist": {"edges": edges.tolist(), "counts": counts.tolist()},
        "grades": [{"name": g.name, "min": g.min_score, "pd": g.pd, "share": float((base == k).mean())}
                   for k, g in enumerate(bands)],
    }


def _variable(card, key):
    """The Variable with key (factor, sub-factor, variable)."""
    return next(v for f, s, v in iter_variables(card) if variable_key(f, s, v) == key)


def write_report(card, themes: list[dict], path, source: str, shock: float) -> None:
    """Fill the HTML template with the analysis and write it to `path`."""
    data = {"source": source, "shock": shock, "waterfallTop": WATERFALL_TOP, "themes": themes}
    payload = json.dumps(data).replace("</", "<\\/")
    page = TEMPLATE.replace("/*DATA*/null", payload)
    Path(path).write_text(page, encoding="utf-8")


def main(argv=None) -> int:
    """Read and validate the weights table, analyse every theme and write the HTML report."""
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("weights", nargs="?", default="weights.xlsx", help="input weights table (default: weights.xlsx)")
    parser.add_argument("-o", "--output", default="analysis.html", help="output report (default: analysis.html)")
    parser.add_argument("--sims", type=int, default=20000, help="simulated customers per theme (default: 20000)")
    parser.add_argument("--seed", type=int, default=42, help="random seed (default: 42)")
    parser.add_argument("--shock", type=float, default=0.1, help="relative factor weight shock for the stress test (default: 0.1)")
    parser.add_argument("--customers", type=int, default=3, help="random example customers for the waterfall (default: 3)")
    args = parser.parse_args(argv)

    try:
        card, issues = read_scorecard(args.weights)
    except FileNotFoundError:
        print(f"Input not found: {args.weights}", file=sys.stderr)
        return 1
    except PermissionError:
        print(f"Cannot read {args.weights}: permission denied (is it locked by another program?)", file=sys.stderr)
        return 1
    issues += validate(card)
    for issue in issues:
        print(issue, file=sys.stderr)
    errors = sum(i.level == "error" for i in issues)
    if errors:
        print(f"\n{errors} error(s) in the weights table. Fix them before analysing.", file=sys.stderr)
        return 1

    customers = make_customers(card, args.customers, args.seed)
    themes = [analyze_theme(card, t, args.sims, args.seed, args.shock, customers) for t in card.themes]
    try:
        write_report(card, themes, args.output, args.weights, args.shock)
    except PermissionError:
        print(f"Cannot write {args.output}: permission denied.", file=sys.stderr)
        return 1
    for t in themes:
        k = t["kpi"]
        print(f"{t['name']}: {k['n']} variables, N_eff {k['neff']:.1f}, range {k['lo']:.1f} to {k['hi']:.1f}, "
              f"expected {k['mean']:.1f} (sd {k['sd']:.1f})")
    print(f"Wrote {args.output}")
    return 0


TEMPLATE = r"""<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Scorecard weight analysis</title>
<style>
:root {
  color-scheme: light;
  --page: #f9f9f7; --surface: #fcfcfb; --ink: #0b0b0b; --ink-2: #52514e; --muted: #898781;
  --grid: #e1e0d9; --axis: #c3c2b7; --ring: rgba(11,11,11,0.10);
  --s1: #2a78d6; --s2: #eb6834; --s3: #1baf7a; --s4: #eda100; --s5: #e87ba4; --s6: #008300; --s7: #4a3aa7; --s8: #e34948;
  --pos: #2a78d6; --neg: #e34948; --neutral: #898781; --zone: #f0efec;
}
@media (prefers-color-scheme: dark) {
  :root:not([data-theme="light"]) {
    color-scheme: dark;
    --page: #0d0d0d; --surface: #1a1a19; --ink: #ffffff; --ink-2: #c3c2b7; --muted: #898781;
    --grid: #2c2c2a; --axis: #383835; --ring: rgba(255,255,255,0.10);
    --s1: #3987e5; --s2: #d95926; --s3: #199e70; --s4: #c98500; --s5: #d55181; --s6: #008300; --s7: #9085e9; --s8: #e66767;
    --pos: #3987e5; --neg: #e66767; --zone: #383835;
  }
}
:root[data-theme="dark"] {
  color-scheme: dark;
  --page: #0d0d0d; --surface: #1a1a19; --ink: #ffffff; --ink-2: #c3c2b7; --muted: #898781;
  --grid: #2c2c2a; --axis: #383835; --ring: rgba(255,255,255,0.10);
  --s1: #3987e5; --s2: #d95926; --s3: #199e70; --s4: #c98500; --s5: #d55181; --s6: #008300; --s7: #9085e9; --s8: #e66767;
  --pos: #3987e5; --neg: #e66767; --zone: #383835;
}
* { box-sizing: border-box; }
body { margin: 0; background: var(--page); color: var(--ink); font: 14px/1.5 system-ui, -apple-system, "Segoe UI", sans-serif; }
main { max-width: 1100px; margin: 0 auto; padding: 24px 16px 64px; }
h1 { font-size: 22px; margin: 0 0 4px; font-weight: 600; }
h2 { font-size: 16px; margin: 0 0 2px; font-weight: 600; }
.sub { color: var(--ink-2); margin: 0 0 12px; }
.card { background: var(--surface); border: 1px solid var(--ring); border-radius: 10px; padding: 16px; margin: 16px 0; }
.tabs { display: flex; flex-wrap: wrap; gap: 6px; margin: 16px 0 0; }
.tabs button, select { font: inherit; color: var(--ink); background: var(--surface); border: 1px solid var(--ring); border-radius: 8px; padding: 6px 12px; cursor: pointer; }
.tabs button[aria-pressed="true"] { border-color: var(--ink); font-weight: 600; }
.tiles { display: grid; grid-template-columns: repeat(auto-fit, minmax(160px, 1fr)); gap: 12px; }
.tile { background: var(--surface); border: 1px solid var(--ring); border-radius: 10px; padding: 12px 14px; }
.tile .label { color: var(--ink-2); font-size: 13px; }
.tile .value { font-size: 24px; font-weight: 600; }
.tile .note { color: var(--muted); font-size: 12px; }
.legend { display: flex; flex-wrap: wrap; gap: 4px 16px; margin: 8px 0; color: var(--ink-2); font-size: 13px; }
.legend span::before { content: ""; display: inline-block; width: 10px; height: 10px; border-radius: 3px; margin-right: 6px; background: var(--c); vertical-align: -1px; }
.legend span.tick::before { width: 2px; height: 12px; border-radius: 0; }
.chart { width: 100%; }
.chart svg { display: block; width: 100%; height: auto; overflow: visible; }
.chart text { fill: var(--ink-2); font-size: 12px; }
.chart .muted { fill: var(--muted); }
.chart .strong { fill: var(--ink); font-weight: 600; }
.grid { stroke: var(--grid); stroke-width: 1; }
.axis { stroke: var(--axis); stroke-width: 1; }
.hit { fill: transparent; }
.hit:hover { fill: var(--ring); }
.math { color: var(--ink-2); }
.math code { background: var(--page); padding: 1px 5px; border-radius: 4px; font-size: 13px; }
.row2 { display: grid; grid-template-columns: 1fr 1fr; gap: 16px; }
.row2 .card { margin: 0; }
@media (max-width: 800px) { .row2 { grid-template-columns: 1fr; } }
table { width: 100%; border-collapse: collapse; font-size: 13px; font-variant-numeric: tabular-nums; }
th, td { padding: 6px 8px; border-bottom: 1px solid var(--grid); text-align: right; }
th { color: var(--ink-2); font-weight: 600; cursor: pointer; user-select: none; position: sticky; top: 0; background: var(--surface); }
th:nth-child(-n+3), td:nth-child(-n+3) { text-align: left; }
td .sw { display: inline-block; width: 8px; height: 8px; border-radius: 2px; margin-right: 6px; }
.scroll { overflow-x: auto; max-height: 520px; }
#tip { position: fixed; pointer-events: none; z-index: 10; background: var(--surface); color: var(--ink); border: 1px solid var(--ring); border-radius: 8px; padding: 8px 10px; font-size: 13px; box-shadow: 0 4px 16px rgba(0,0,0,.12); max-width: 340px; display: none; }
#tip b { font-weight: 600; }
#tip .k { color: var(--ink-2); }
</style>
</head>
<body>
<main>
  <h1>Scorecard weight analysis</h1>
  <p class="sub" id="subtitle"></p>
  <div class="tabs" id="tabs"></div>

  <div class="tiles" id="tiles" style="margin-top:16px"></div>

  <section class="card">
    <h2>Where the score comes from</h2>
    <p class="sub">Each factor's share of the nominal weight, of the swing (how far its variables can move the score) and of the variance (how much of the difference between customers it explains).</p>
    <div class="legend" id="factorLegend"></div>
    <div class="chart" id="shares"></div>
  </section>

  <section class="card">
    <h2>Swing by variable</h2>
    <p class="sub">Score points a variable adds between its lowest and highest category: <code>W × (max − min points)</code>. The tick marks <code>W × 100</code>, its swing on a 0–100 scale. A bar past its tick has a wider points range than 0–100.</p>
    <div class="legend" id="swingLegend"></div>
    <div class="chart" id="swing"></div>
  </section>

  <section class="card">
    <h2>Score distribution</h2>
    <p class="sub" id="histSub"></p>
    <div class="chart" id="hist"></div>
  </section>

  <div class="row2">
    <section class="card">
      <h2>Grade sensitivity</h2>
      <p class="sub">Share of simulated customers whose grade changes if this one variable moves one category up or down. Top 15.</p>
      <div class="chart" id="sens"></div>
    </section>
    <section class="card">
      <h2>Factor weight stress test</h2>
      <p class="sub" id="stressSub"></p>
      <div class="chart" id="stress"></div>
    </section>
  </div>

  <section class="card">
    <h2>One customer's score</h2>
    <p class="sub">Starts at the average customer's score and adds each variable's contribution <code>W × (points − average points)</code>. The largest movers are shown, the rest grouped.</p>
    <label>Customer <select id="customer"></select></label>
    <div class="chart" id="waterfall" style="margin-top:12px"></div>
  </section>

  <section class="card">
    <h2>All variables</h2>
    <p class="sub">Click a column to sort.</p>
    <div class="scroll"><table id="table"></table></div>
  </section>

  <section class="card math">
    <h2>Method</h2>
    <p>With every item answered, the total is linear in the points: <code>total = Σ W·points</code>, where <code>W = w_factor × w_subfactor × w_variable</code> is the variable's overall weight in the theme. So:</p>
    <ul>
      <li><b>Range.</b> Lowest score <code>Σ W·min</code>, highest <code>Σ W·max</code>. The swings add up to the difference.</li>
      <li><b>Expected score and spread.</b> If each category is picked with equal chance and variables independently, <code>E = Σ W·mean</code> and <code>Var = Σ W²·Var(points)</code>. A variable's variance share is <code>W²·Var(points) / Var</code>.</li>
      <li><b>Effective number of variables.</b> <code>N_eff = 1 / Σ W²</code>: the number of equally weighted variables with the same concentration. Far below the actual count means a few variables dominate.</li>
      <li><b>Simulation.</b> Grade shares, grade sensitivity and the stress test use simulated customers with uniform random picks (same as test_scorecard.py). Real customers are not uniform, so read these as properties of the weights, not of a portfolio.</li>
      <li><b>Unanswered items</b> are re-scaled away in the workbook; this analysis assumes everything is answered.</li>
    </ul>
  </section>
</main>
<div id="tip" role="tooltip"></div>
<script>
const DATA = /*DATA*/null;
const NS = "http://www.w3.org/2000/svg";
let T = DATA.themes[0];
let customerIdx = 0;

const esc = s => String(s).replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const num = (x, d = 1) => (x == null || isNaN(x)) ? "–" : x.toLocaleString(undefined, {minimumFractionDigits: d, maximumFractionDigits: d});
const pct = (x, d = 1) => num(100 * x, d) + "%";
const signed = (x, d = 1) => (x > 0 ? "+" : x < 0 ? "−" : "") + num(Math.abs(x), d);
const fcol = f => f < 8 ? `var(--s${f + 1})` : "var(--neutral)";
const clip = (s, n) => s.length > n ? s.slice(0, n - 1) + "…" : s;

function niceTicks(lo, hi, n = 5) {
  if (hi === lo) hi = lo + 1;
  const step0 = (hi - lo) / n, mag = Math.pow(10, Math.floor(Math.log10(step0)));
  const step = [1, 2, 2.5, 5, 10].map(m => m * mag).find(s => s >= step0);
  const out = [];
  for (let v = Math.ceil(lo / step) * step; v <= hi + 1e-9; v += step) out.push(+v.toFixed(10));
  return out;
}

// Horizontal bar from x0 (baseline, square) to x1 (data end, 4px rounded).
function barPath(x0, x1, y, h) {
  const l = Math.min(x0, x1), w = Math.max(Math.abs(x1 - x0), 0.5), r = Math.min(4, w / 2, h / 2);
  if (x1 >= x0) return `M${l},${y}H${l + w - r}Q${l + w},${y} ${l + w},${y + r}V${y + h - r}Q${l + w},${y + h} ${l + w - r},${y + h}H${l}Z`;
  return `M${l + w},${y}H${l + r}Q${l},${y} ${l},${y + r}V${y + h - r}Q${l},${y + h} ${l + r},${y + h}H${l + w}Z`;
}

function svg(w, h, body) { return `<svg xmlns="${NS}" viewBox="0 0 ${w} ${h}" width="${w}" height="${h}">${body}</svg>`; }
const tipAttr = html => ` data-tip="${esc(html)}"`;
const labelWidth = w => Math.min(300, Math.max(110, w * 0.38));
const labelChars = lw => Math.floor(lw / 6.6);

function xAxis(scale, ticks, top, bottom, fmt) {
  return ticks.map(t => `<line class="grid" x1="${scale(t)}" x2="${scale(t)}" y1="${top}" y2="${bottom}"/>` +
    `<text class="muted" x="${scale(t)}" y="${bottom + 14}" text-anchor="middle">${fmt(t)}</text>`).join("");
}

// rows: {label, value, color, tip, tick?}
function hbars(el, rows, opts = {}) {
  const W = el.clientWidth || 600, lw = labelWidth(W), rowH = 24, barH = 14, top = 4;
  const right = W - 56, H = top + rows.length * rowH + 22;
  const max = Math.max(...rows.map(r => Math.max(r.value, r.tick || 0)), 1e-9);
  const ticks = niceTicks(0, max, Math.max(2, Math.floor((right - lw) / 90)));
  const xmax = Math.max(max, ticks[ticks.length - 1]);
  const x = v => lw + (right - lw) * v / xmax;
  let b = xAxis(x, ticks, top, top + rows.length * rowH, opts.fmt || (v => num(v, 0)));
  rows.forEach((r, i) => {
    const y = top + i * rowH;
    b += `<text x="${lw - 8}" y="${y + rowH / 2 + 4}" text-anchor="end">${esc(clip(r.label, labelChars(lw)))}</text>`;
    b += `<path d="${barPath(x(0), x(r.value), y + (rowH - barH) / 2, barH)}" style="fill:${r.color}"/>`;
    if (r.tick != null) b += `<line x1="${x(r.tick)}" x2="${x(r.tick)}" y1="${y + 3}" y2="${y + rowH - 3}" style="stroke:var(--ink);stroke-width:2"/>`;
    b += `<text x="${x(Math.max(r.value, r.tick || 0)) + 6}" y="${y + rowH / 2 + 4}">${(opts.valueFmt || (v => num(v, 1)))(r.value)}</text>`;
    b += `<rect class="hit" x="0" y="${y}" width="${W}" height="${rowH}"${tipAttr(r.tip)}/>`;
  });
  b += `<line class="axis" x1="${x(0)}" x2="${x(0)}" y1="${top}" y2="${top + rows.length * rowH}"/>`;
  el.innerHTML = svg(W, H, b);
}

// rows: {label, segs: [{value (share), color, ink (label color on the fill), tip}]}, each row sums to 1.
function stacked(el, rows) {
  const W = el.clientWidth || 600, lw = Math.min(150, W * 0.3), rowH = 36, barH = 20, right = W - 8, gap = 2;
  const H = rows.length * rowH + 22;
  const x = v => lw + (right - lw) * v;
  let b = xAxis(x, [0, .25, .5, .75, 1], 0, rows.length * rowH, v => pct(v, 0));
  rows.forEach((r, i) => {
    const y = i * rowH + (rowH - barH) / 2;
    b += `<text x="${lw - 8}" y="${y + barH / 2 + 4}" text-anchor="end" class="strong">${esc(r.label)}</text>`;
    let acc = 0;
    const segs = r.segs.filter(s => s.value > 0);
    segs.forEach((s, k) => {
      const x0 = x(acc) + (k ? gap / 2 : 0), x1 = x(acc + s.value) - (k < segs.length - 1 ? gap / 2 : 0);
      acc += s.value;
      if (x1 <= x0) return;
      const d = k === segs.length - 1 ? barPath(x0, x1, y, barH) : `M${x0},${y}H${x1}V${y + barH}H${x0}Z`;
      b += `<path d="${d}" style="fill:${s.color}"${tipAttr(s.tip)}/>`;
      const lbl = pct(s.value, 0);
      if (x1 - x0 > lbl.length * 7 + 10) b += `<text x="${(x0 + x1) / 2}" y="${y + barH / 2 + 4}" text-anchor="middle" style="fill:${s.ink};pointer-events:none">${lbl}</text>`;
    });
  });
  el.innerHTML = svg(W, H, b);
}

function histogram(el, t) {
  const W = el.clientWidth || 600, H = 260, left = 44, right = W - 12, top = 26, bottom = H - 24;
  const e = t.hist.edges, c = t.hist.counts, n = t.kpi.sims;
  const lo = e[0], hi = e[e.length - 1], ymax = Math.max(...c) / n;
  const x = v => left + (right - left) * (v - lo) / (hi - lo || 1);
  const yt = niceTicks(0, ymax, 4), ytop = Math.max(ymax, yt[yt.length - 1]);
  const y = v => bottom - (bottom - top) * v / ytop;
  let b = "";
  // Grade zones, best grade on the right.
  t.grades.forEach((g, k) => {
    const z0 = Math.max(g.min, lo), z1 = k ? Math.min(t.grades[k - 1].min, hi) : hi;
    if (z1 <= z0) return;
    if (k % 2 === 0) b += `<rect x="${x(z0)}" y="${top - 18}" width="${x(z1) - x(z0)}" height="${bottom - top + 18}" style="fill:var(--zone);opacity:.6"/>`;
    b += `<text x="${(x(z0) + x(z1)) / 2}" y="${top - 5}" text-anchor="middle" class="strong">${esc(g.name)} · ${pct(g.share, 0)}</text>`;
    if (g.min > lo) b += `<line x1="${x(g.min)}" x2="${x(g.min)}" y1="${top - 18}" y2="${bottom}" style="stroke:var(--ink-2);stroke-width:1"/>`;
  });
  yt.forEach(v => b += `<line class="grid" x1="${left}" x2="${right}" y1="${y(v)}" y2="${y(v)}"/><text class="muted" x="${left - 6}" y="${y(v) + 4}" text-anchor="end">${pct(v, 0)}</text>`);
  c.forEach((cnt, i) => {
    const x0 = x(e[i]) + 1, x1 = x(e[i + 1]) - 1, v = cnt / n;
    if (v > 0) {
      const h = bottom - y(v), r = Math.min(4, h, (x1 - x0) / 2);
      b += `<path d="M${x0},${bottom}V${y(v) + r}Q${x0},${y(v)} ${x0 + r},${y(v)}H${x1 - r}Q${x1},${y(v)} ${x1},${y(v) + r}V${bottom}Z" style="fill:var(--s1)"/>`;
    }
    b += `<rect class="hit" x="${x(e[i])}" y="${top}" width="${x(e[i + 1]) - x(e[i])}" height="${bottom - top}"${tipAttr(`<b>Score ${num(e[i])} to ${num(e[i + 1])}</b><br><span class="k">Customers</span> ${pct(v)}`)}/>`;
  });
  niceTicks(lo, hi, Math.floor((right - left) / 70)).forEach(v => b += `<text class="muted" x="${x(v)}" y="${bottom + 16}" text-anchor="middle">${num(v, 0)}</text>`);
  b += `<line class="axis" x1="${left}" x2="${right}" y1="${bottom}" y2="${bottom}"/>`;
  const m = t.kpi.mean;
  b += `<line x1="${x(m)}" x2="${x(m)}" y1="${top}" y2="${bottom}" style="stroke:var(--ink);stroke-width:2"/><text x="${x(m) + 4}" y="${top + 12}" class="strong">mean ${num(m)}</text>`;
  el.innerHTML = svg(W, H, b);
}

// rows: {label, left, right, tip}: shares of customers changing grade at −shock / +shock.
function tornado(el, rows, shock) {
  const W = el.clientWidth || 500, lw = Math.min(170, W * 0.34), rowH = 26, barH = 14, top = 20;
  const H = top + rows.length * rowH + 22, mid = lw + (W - lw) / 2, half = (W - lw) / 2 - 40;
  const max = Math.max(...rows.flatMap(r => [r.left, r.right]), 1e-9);
  const x = v => half * v / max;
  let b = `<text x="${mid - 6}" y="12" text-anchor="end" class="muted">weight −${pct(shock, 0)}</text><text x="${mid + 6}" y="12" class="muted">weight +${pct(shock, 0)}</text>`;
  rows.forEach((r, i) => {
    const y = top + i * rowH, yb = y + (rowH - barH) / 2;
    b += `<text x="${lw - 8}" y="${y + rowH / 2 + 4}" text-anchor="end">${esc(clip(r.label, labelChars(lw)))}</text>`;
    b += `<path d="${barPath(mid, mid - x(r.left), yb, barH)}" style="fill:${r.color}"/>`;
    b += `<path d="${barPath(mid, mid + x(r.right), yb, barH)}" style="fill:${r.color}"/>`;
    b += `<text x="${mid - x(r.left) - 4}" y="${y + rowH / 2 + 4}" text-anchor="end">${pct(r.left)}</text>`;
    b += `<text x="${mid + x(r.right) + 4}" y="${y + rowH / 2 + 4}">${pct(r.right)}</text>`;
    b += `<rect class="hit" x="0" y="${y}" width="${W}" height="${rowH}"${tipAttr(r.tip)}/>`;
  });
  b += `<line class="axis" x1="${mid}" x2="${mid}" y1="${top}" y2="${top + rows.length * rowH}"/>`;
  el.innerHTML = svg(W, H, b);
}

// rows: {label, start, end, kind: "total" | "step"}
function waterfall(el, rows) {
  const W = el.clientWidth || 600, lw = labelWidth(W), rowH = 24, barH = 14, top = 4, right = W - 60;
  const H = top + rows.length * rowH + 22;
  const vals = rows.flatMap(r => [r.start, r.end]);
  const ticks = niceTicks(Math.min(0, ...vals), Math.max(...vals), Math.max(2, Math.floor((right - lw) / 80)));
  const lo = Math.min(ticks[0], ...vals), hi = Math.max(ticks[ticks.length - 1], ...vals);
  const x = v => lw + (right - lw) * (v - lo) / (hi - lo || 1);
  let b = xAxis(x, ticks, top, top + rows.length * rowH, v => num(v, 0));
  rows.forEach((r, i) => {
    const y = top + i * rowH, yb = y + (rowH - barH) / 2;
    const color = r.kind === "total" ? "var(--neutral)" : r.end >= r.start ? "var(--pos)" : "var(--neg)";
    b += `<text x="${lw - 8}" y="${y + rowH / 2 + 4}" text-anchor="end"${r.kind === "total" ? ' class="strong"' : ""}>${esc(clip(r.label, labelChars(lw)))}</text>`;
    b += `<path d="${barPath(x(r.start), x(r.end), yb, barH)}" style="fill:${color}"/>`;
    if (i < rows.length - 1) b += `<line x1="${x(r.end)}" x2="${x(r.end)}" y1="${yb + barH}" y2="${yb + rowH}" style="stroke:var(--axis)"/>`;
    const txt = r.kind === "total" ? num(r.end) : signed(r.end - r.start);
    b += `<text x="${x(Math.max(r.start, r.end)) + 6}" y="${y + rowH / 2 + 4}"${r.kind === "total" ? ' class="strong"' : ""}>${txt}</text>`;
    b += `<rect class="hit" x="0" y="${y}" width="${W}" height="${rowH}"${tipAttr(r.tip)}/>`;
  });
  el.innerHTML = svg(W, H, b);
}

function legend(el, items) {
  el.innerHTML = items.map(([label, color, cls]) => `<span class="${cls || ""}" style="--c:${color}">${esc(label)}</span>`).join("");
}

function varTip(v) {
  return `<b>${esc(v.name)}</b><br><span class="k">${esc(v.factor)} / ${esc(v.sub)}</span><br>` +
    `<span class="k">Overall weight</span> ${pct(v.W, 2)}<br><span class="k">Points</span> ${num(v.min, 0)} to ${num(v.max, 0)}<br>` +
    `<span class="k">Swing</span> ${num(v.swing, 2)} pts (${pct(v.swingShare)} of total)<br>` +
    `<span class="k">Variance share</span> ${pct(v.varShare)}<br><span class="k">Grade changes on a 1-step move</span> ${pct(v.sens)}`;
}

function render() {
  const t = T, k = t.kpi;
  document.getElementById("subtitle").textContent = `${DATA.source} · ${t.name} · ${k.sims.toLocaleString()} simulated customers`;
  const best = t.grades.reduce((a, g) => g.share > a.share ? g : a);
  document.getElementById("tiles").innerHTML = [
    ["Variables", k.n, "in this theme"],
    ["Effective variables", num(k.neff), `N_eff = 1 / ΣW² · ${pct(k.neff / k.n, 0)} of the count`],
    ["Score range", `${num(k.lo, 0)} to ${num(k.hi, 0)}`, "all lowest to all highest"],
    ["Expected score", num(k.mean), `sd ${num(k.sd)} with uniform picks`],
    ["Most common grade", esc(best.name), `${pct(best.share, 0)} of simulated customers`],
  ].map(([l, v, n]) => `<div class="tile"><div class="label">${l}</div><div class="value">${v}</div><div class="note">${n}</div></div>`).join("");

  const fl = t.factors.map(f => [f.name, fcol(f.f)]);
  legend(document.getElementById("factorLegend"), fl);
  const seg = (f, key, what) => ({value: f[key], color: fcol(f.f), ink: [2, 3, 4].includes(f.f) ? "#0b0b0b" : "#fff", tip: `<b>${esc(f.name)}</b><br><span class="k">${what}</span> ${pct(f[key])}`});
  stacked(document.getElementById("shares"), [
    {label: "Weight", segs: t.factors.map(f => seg(f, "weight", "Share of weight"))},
    {label: "Swing", segs: t.factors.map(f => seg(f, "swingShare", "Share of swing"))},
    {label: "Variance", segs: t.factors.map(f => seg(f, "varShare", "Share of variance"))},
  ]);

  legend(document.getElementById("swingLegend"), [...fl, ["W × 100", "var(--ink)", "tick"]]);
  const vs = [...t.vars].sort((a, b) => b.swing - a.swing);
  hbars(document.getElementById("swing"), vs.map(v => ({label: v.name, value: v.swing, tick: v.W * 100, color: fcol(v.f), tip: varTip(v)})),
    {valueFmt: v => num(v, 1)});

  document.getElementById("histSub").textContent =
    `Scores of ${k.sims.toLocaleString()} customers who pick each category with equal chance. Simulated mean ${num(k.simMean)} (formula ${num(k.mean)}), sd ${num(k.simSd)} (formula ${num(k.sd)}). Shaded bands are the grades, with the share of customers in each.`;
  histogram(document.getElementById("hist"), t);

  const ss = [...t.vars].sort((a, b) => b.sens - a.sens).slice(0, 15);
  hbars(document.getElementById("sens"), ss.map(v => ({label: v.name, value: v.sens, color: fcol(v.f),
    tip: varTip(v) + `<br><span class="k">Up / down</span> ${pct(v.sensUp)} / ${pct(v.sensDown)}`})), {fmt: v => pct(v, 0), valueFmt: v => pct(v)});

  document.getElementById("stressSub").textContent =
    `Share of simulated customers whose grade changes when one factor's weight is cut or raised by ${pct(DATA.shock, 0)} (the other factors re-scaled to keep the total at 1).`;
  tornado(document.getElementById("stress"), [...t.stress].sort((a, b) => (b.up + b.down) - (a.up + a.down)).map(s => ({
    label: s.name, left: s.down, right: s.up, color: fcol(s.f),
    tip: `<b>${esc(s.name)}</b><br><span class="k">Weight −${pct(DATA.shock, 0)}</span> ${pct(s.down)} change grade, mean shift ${signed(s.downShift, 2)}<br>` +
         `<span class="k">Weight +${pct(DATA.shock, 0)}</span> ${pct(s.up)} change grade, mean shift ${signed(s.upShift, 2)}`})), DATA.shock);

  const sel = document.getElementById("customer");
  sel.innerHTML = t.customers.map((c, i) => `<option value="${i}">${esc(c.name)} · ${num(c.total)} · ${esc(c.grade || "")}</option>`).join("");
  customerIdx = Math.min(customerIdx, t.customers.length - 1);
  sel.value = customerIdx;
  renderWaterfall();
  renderTable();
}

function renderWaterfall() {
  const t = T, c = t.customers[customerIdx];
  if (!c) return;
  const sorted = [...c.contribs].sort((a, b) => Math.abs(b.delta) - Math.abs(a.delta));
  const top = sorted.slice(0, DATA.waterfallTop), rest = sorted.slice(DATA.waterfallTop);
  let acc = t.kpi.mean;
  const rows = [{label: "Average customer", start: 0, end: acc, kind: "total", tip: `<b>Average customer</b><br>Expected score ${num(acc)} with uniform picks`}];
  top.forEach(d => {
    const v = t.vars[d.v];
    rows.push({label: v.name, start: acc, end: acc + d.delta, kind: "step",
      tip: `<b>${esc(v.name)}</b><br><span class="k">Pick</span> ${esc(clip(d.pick, 120))}<br><span class="k">Points</span> ${num(d.points, 0)} (average ${num(v.mean)})<br>` +
           `<span class="k">Weight</span> ${pct(v.W, 2)}<br><span class="k">Contribution</span> ${signed(d.delta, 2)}`});
    acc += d.delta;
  });
  if (rest.length) {
    const s = rest.reduce((a, d) => a + d.delta, 0);
    rows.push({label: `Other ${rest.length} variables`, start: acc, end: acc + s, kind: "step", tip: `<b>Other ${rest.length} variables</b><br><span class="k">Contribution</span> ${signed(s, 2)}`});
    acc += s;
  }
  rows.push({label: `Score · ${c.grade || ""}`, start: 0, end: c.total, kind: "total", tip: `<b>${esc(c.name)}</b><br>Score ${num(c.total)}, grade ${esc(c.grade || "–")}`});
  waterfall(document.getElementById("waterfall"), rows);
}

const COLS = [
  ["Factor", v => v.factor, v => `<span class="sw" style="background:${fcol(v.f)}"></span>${esc(v.factor)}`],
  ["Sub-factor", v => v.sub, v => esc(v.sub)],
  ["Variable", v => v.name, v => esc(v.name)],
  ["Overall weight", v => v.W, v => pct(v.W, 2)],
  ["Points", v => v.max - v.min, v => `${num(v.min, 0)} to ${num(v.max, 0)}`],
  ["Swing (pts)", v => v.swing, v => num(v.swing, 2)],
  ["Swing share", v => v.swingShare, v => pct(v.swingShare)],
  ["Variance share", v => v.varShare, v => pct(v.varShare)],
  ["Grade sensitivity", v => v.sens, v => pct(v.sens)],
];
let sortCol = 5, sortDesc = true;
function renderTable() {
  const rows = [...T.vars].sort((a, b) => {
    const x = COLS[sortCol][1](a), y = COLS[sortCol][1](b);
    return (x < y ? -1 : x > y ? 1 : 0) * (sortDesc ? -1 : 1);
  });
  document.getElementById("table").innerHTML =
    `<thead><tr>${COLS.map((c, i) => `<th data-col="${i}">${c[0]}${i === sortCol ? (sortDesc ? " ↓" : " ↑") : ""}</th>`).join("")}</tr></thead>` +
    `<tbody>${rows.map(v => `<tr>${COLS.map(c => `<td>${c[2](v)}</td>`).join("")}</tr>`).join("")}</tbody>`;
}

document.getElementById("table").addEventListener("click", e => {
  const th = e.target.closest("th");
  if (!th) return;
  const i = +th.dataset.col;
  sortDesc = i === sortCol ? !sortDesc : i > 2;
  sortCol = i;
  renderTable();
});
document.getElementById("customer").addEventListener("change", e => { customerIdx = +e.target.value; renderWaterfall(); });

const tabs = document.getElementById("tabs");
if (DATA.themes.length > 1) {
  tabs.innerHTML = DATA.themes.map((t, i) => `<button data-i="${i}" aria-pressed="${i === 0}">${esc(t.name)}</button>`).join("");
  tabs.addEventListener("click", e => {
    const btn = e.target.closest("button");
    if (!btn) return;
    T = DATA.themes[+btn.dataset.i];
    tabs.querySelectorAll("button").forEach(b => b.setAttribute("aria-pressed", b === btn));
    render();
  });
}

const tip = document.getElementById("tip");
document.addEventListener("mousemove", e => {
  const t = e.target.closest && e.target.closest("[data-tip]");
  if (!t) { tip.style.display = "none"; return; }
  tip.innerHTML = t.getAttribute("data-tip");
  tip.style.display = "block";
  const r = tip.getBoundingClientRect();
  let x = e.clientX + 14, y = e.clientY + 14;
  if (x + r.width > innerWidth - 8) x = e.clientX - r.width - 14;
  if (y + r.height > innerHeight - 8) y = e.clientY - r.height - 14;
  tip.style.left = Math.max(8, x) + "px";
  tip.style.top = Math.max(8, y) + "px";
});

let resizeTimer;
addEventListener("resize", () => { clearTimeout(resizeTimer); resizeTimer = setTimeout(render, 150); });
render();
</script>
</body>
</html>
"""


if __name__ == "__main__":
    sys.exit(main())
