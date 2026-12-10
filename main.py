"""Generate a scorecard workbook from a weights table.

    python main.py weights.xlsx -o scorecard.xlsx
"""
import argparse
import sys

from scorecard.reader import read_scorecard
from scorecard.validate import validate
from scorecard.writer import write_workbook


def main(argv=None) -> int:
    """Read and validate the weights table, then write the scorecard workbook.

    Returns the process exit code: 0 on success, 1 if the input cannot be read,
    has errors (unless --force), or the output cannot be written.
    """
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("weights", nargs="?", default="weights.xlsx", help="input weights table (default: weights.xlsx)")
    parser.add_argument("-o", "--output", default="scorecard.xlsx", help="output workbook (default: scorecard.xlsx)")
    parser.add_argument("--force", action="store_true", help="generate the workbook even if the weights table has errors")
    args = parser.parse_args(argv)

    # Read the scorecard
    try:
        card, issues = read_scorecard(args.weights)
    except FileNotFoundError:
        print(f"Input not found: {args.weights}", file=sys.stderr)
        return 1
    except PermissionError:
        print(f"Cannot read {args.weights}: permission denied (is it locked by another program?)", file=sys.stderr)
        return 1

    # Validation
    issues += validate(card)
    for issue in issues:
        print(issue, file=sys.stderr)
    errors = sum(i.level == "error" for i in issues)
    if errors and not args.force:
        print(f"\n{errors} error(s) in the weights table. Fix them or rerun with --force.", file=sys.stderr)
        return 1

    # Write final excel
    try:
        write_workbook(card, args.output)
    except PermissionError:
        print(f"Cannot write {args.output}: close it in Excel and try again.", file=sys.stderr)
        return 1
    print(f"Wrote {args.output} ({len(card.factors)} factor sheets)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
