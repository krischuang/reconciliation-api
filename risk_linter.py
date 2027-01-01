"""
Spreadsheet Model Risk Linter

Scans .xlsx workbooks for patterns that commonly precede real financial-model
errors: hardcoded values sitting inside formula-driven rows/columns,
formulas that break the pattern of their neighbors, circular references, and
references to external workbooks (which silently break when that file moves
or is unavailable).

This is a screening aid, not an audit. It flags things for human review — it
does not "prove" a spreadsheet is correct, and it will have false positives
(e.g. an intentional one-off override cell) and false negatives (it cannot
catch every kind of error). 100% local processing: no data leaves your
machine, no network calls, no telemetry.
"""

from __future__ import annotations

import re
import sys
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl
from openpyxl.worksheet.worksheet import Worksheet

CELL_REF_RE = re.compile(r"(?:'?([A-Za-z0-9_ ]+)'?!)?\$?([A-Z]{1,3})\$?(\d+)")

# An external-workbook reference is bracketed and is either a link index ([1]Sheet1!A1)
# or a workbook filename ('[Budget.xlsx]Sheet1'!A1). Deliberately NOT a bare \[[^\]]+\]:
# that would also match Excel structured table references such as Table1[Amount], which
# are local and perfectly safe.
EXTERNAL_REF_RE = re.compile(r"\[(?:\d+|[^\[\]]*\.xl[a-z]{0,2})\]", re.IGNORECASE)

# A formula that is a single aggregate over a range — the shape a totals/subtotal cell has.
AGGREGATE_RE = re.compile(
    r"^=\s*(?:SUM|SUBTOTAL|AGGREGATE|AVERAGE[A]?|MEDIAN|COUNT[A]?|MIN|MAX|PRODUCT"
    r"|STDEV[.A-Z]*|VAR[.A-Z]*)\s*\(",
    re.IGNORECASE,
)
RANGE_RE = re.compile(r"\$?([A-Z]{1,3})\$?(\d+)\s*:\s*\$?([A-Z]{1,3})\$?(\d+)")

# Same as RANGE_RE but also captures an optional sheet qualifier, so a range can be
# attributed to the sheet it actually lives on. Needed by the self-containment check in
# find_circular_references: only a range on a cell's OWN sheet can contain that cell.
QUALIFIED_RANGE_RE = re.compile(
    r"(?:'([^']+)'!|([A-Za-z0-9_.]+)!)?"
    r"\$?([A-Z]{1,3})\$?(\d+)\s*:\s*\$?([A-Z]{1,3})\$?(\d+)"
)


_STRING_LITERAL_RE = re.compile(r'"[^"]*"')


def _mask_string_literals(formula: str) -> str:
    """
    Blanks the *contents* of double-quoted string literals while preserving length and
    position, so a literal like ="A1:A10" or ="H05VV-F" cannot be parsed as a cell
    reference or a range. Real spreadsheets contain such literals; without this, the
    self-containment check below reports `A6 = IF(B1="A1:A10",1,0)` as a circular
    reference, which is a false positive (confirmed by running it, then fixed).
    """
    # '~' as filler, not a space or NUL: it cannot appear in any cell-ref or range
    # pattern (so a masked literal can never be re-parsed as one), and unlike NUL it does
    # not make git treat the source file as binary — a defect this product's sibling
    # VS Code extension actually hit in Cycle 40.
    return _STRING_LITERAL_RE.sub(lambda m: '"' + "~" * (len(m.group(0)) - 2) + '"', formula)


@dataclass
class Finding:
    sheet: str
    cell: str
    kind: str
    message: str
    severity: str = "review"  # "review" | "high"

    def __str__(self) -> str:
        return f"[{self.severity.upper()}] {self.sheet}!{self.cell} — {self.kind}: {self.message}"


@dataclass
class LintResult:
    findings: list[Finding] = field(default_factory=list)

    def add(self, *args, **kwargs) -> None:
        self.findings.append(Finding(*args, **kwargs))

    @property
    def count(self) -> int:
        return len(self.findings)


def _is_formula(cell) -> bool:
    return isinstance(cell.value, str) and cell.value.startswith("=")


def _is_number(cell) -> bool:
    return isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool)


def find_hardcoded_in_formula_regions(ws: Worksheet, min_run: int = 4) -> list[Finding]:
    """
    For each row and column, find runs of >= min_run formula cells. If a
    numeric literal (not zero, not a small integer like 1/-1 which are
    often legitimate signs/multipliers) sits inside such a run, flag it.
    """
    findings: list[Finding] = []

    def scan_line(cells, label_prefix: str):
        formula_flags = [_is_formula(c) for c in cells]
        for i, cell in enumerate(cells):
            if not _is_number(cell):
                continue
            if cell.value in (0, 1, -1):
                continue  # common legitimate constants, kept out to reduce noise
            left_formula = i > 0 and formula_flags[i - 1]
            right_formula = i < len(cells) - 1 and formula_flags[i + 1]
            # require formulas on both sides within the run, not just one neighbor,
            # to avoid flagging legitimate input cells at the edge of a calc block
            if left_formula and right_formula:
                run_formula_count = sum(formula_flags)
                if run_formula_count >= min_run - 1:
                    findings.append(
                        Finding(
                            sheet=ws.title,
                            cell=cell.coordinate,
                            kind="hardcoded_value_in_formula_region",
                            message=(
                                f"Numeric literal {cell.value!r} sits between formula cells "
                                f"in {label_prefix}; verify this isn't an accidentally "
                                f"overwritten formula."
                            ),
                        )
                    )

    for row in ws.iter_rows():
        scan_line(list(row), f"row {row[0].row}")
    for col in ws.iter_cols():
        scan_line(list(col), f"column {col[0].column_letter}")

    return findings


def _formula_shape(formula: str, anchor_row: int, anchor_col: int) -> str:
    """
    Normalize a formula by replacing each cell reference with its offset
    relative to the anchor cell, so that a correctly filled-down/across
    formula produces an identical "shape" string across a run.
    """
    def repl(m: re.Match) -> str:
        sheet, col_letters, row_num = m.groups()
        col_num = openpyxl.utils.cell.column_index_from_string(col_letters)
        row_offset = int(row_num) - anchor_row
        col_offset = col_num - anchor_col
        return f"[{sheet or ''}:{row_offset:+d}:{col_offset:+d}]"

    return CELL_REF_RE.sub(repl, formula)


def _summarises_own_run(formula: str, run_cells) -> bool:
    """
    True if `formula` is a single aggregate (SUM/SUBTOTAL/AVERAGE/...) over a range that
    covers cells in its own run — i.e. it is a totals or subtotal cell.

    A totals row sitting under a filled-down column is the most common *correct* pattern
    in a financial model, and its shape necessarily differs from the cells it totals.
    Without this exclusion every subtotal in every workbook is reported as a "possible
    copy/fill error", which is a false positive on normal spreadsheet design.

    A fill-across row of aggregates (=SUM(B2:B5), =SUM(C2:C5), ...) is NOT excluded,
    because those ranges don't cover the aggregate cells themselves — so a genuine
    odd-range-out in such a row is still flagged.
    """
    if not AGGREGATE_RE.match(formula):
        return False
    own = {(c.row, c.column) for c in run_cells}
    if not RANGE_RE.search(formula):
        # An aggregate over a table column or named range (=SUM(Table1[Amount])) has no
        # A1-style range to compare against its neighbours at all, so it can't be a
        # fill-down sibling of them — it's a summary cell.
        return True
    for m in RANGE_RE.finditer(formula):
        c1 = openpyxl.utils.cell.column_index_from_string(m.group(1))
        c2 = openpyxl.utils.cell.column_index_from_string(m.group(3))
        r1, r2 = int(m.group(2)), int(m.group(4))
        lo_r, hi_r = min(r1, r2), max(r1, r2)
        lo_c, hi_c = min(c1, c2), max(c1, c2)
        if any(lo_r <= r <= hi_r and lo_c <= c <= hi_c for r, c in own):
            return True
    return False


def find_inconsistent_formulas(ws: Worksheet, min_run: int = 4) -> list[Finding]:
    """
    Within a run of formula cells in a row or column, compare each formula's
    "shape" (cell references normalized to relative offsets from that cell).
    A formula whose shape doesn't match the majority shape in its run is
    flagged — this is the pattern behind "fill-down didn't cover the last
    row" and "one cell in the middle was edited differently" errors.
    """
    findings: list[Finding] = []

    def scan_line(cells):
        formula_cells = [c for c in cells if _is_formula(c)]
        if len(formula_cells) < min_run:
            return
        # Totals/subtotals that aggregate their own run are correct by design, not fill
        # errors — drop them before comparing, so they are neither flagged nor counted
        # toward the majority.
        comparable = [
            c for c in formula_cells if not _summarises_own_run(c.value, formula_cells)
        ]
        if len(comparable) < min_run:
            return
        shapes = {}
        for c in comparable:
            shape = _formula_shape(c.value, c.row, c.column)
            shapes.setdefault(shape, []).append(c)
        if len(shapes) <= 1:
            return
        majority_shape = max(shapes, key=lambda s: len(shapes[s]))
        for shape, cells_with_shape in shapes.items():
            if shape == majority_shape:
                continue
            for c in cells_with_shape:
                findings.append(
                    Finding(
                        sheet=ws.title,
                        cell=c.coordinate,
                        kind="inconsistent_formula",
                        message=(
                            f"Formula {c.value!r} doesn't match the pattern of the other "
                            f"{len(shapes[majority_shape])} formulas in this run — possible "
                            f"copy/fill error."
                        ),
                    )
                )

    for row in ws.iter_rows():
        scan_line(list(row))
    for col in ws.iter_cols():
        scan_line(list(col))

    return findings


def find_circular_references(wb) -> list[Finding]:
    """
    Builds a reference graph from formula cells (within-workbook references
    only) and reports any cycle. Cross-sheet references are included;
    external-workbook references are excluded here (see
    find_external_references for those).
    """
    edges: dict[str, set[str]] = {}

    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if not _is_formula(cell):
                    continue
                if EXTERNAL_REF_RE.search(cell.value):
                    continue  # external refs handled separately
                node = f"{ws.title}!{cell.coordinate}"
                masked = _mask_string_literals(cell.value)
                refs = set()
                for m in CELL_REF_RE.finditer(masked):
                    sheet, col, row_num = m.groups()
                    target_sheet = sheet.strip("'") if sheet else ws.title
                    refs.add(f"{target_sheet}!{col}{row_num}")
                # A cell that sits INSIDE a range it aggregates is a genuine circular
                # reference, and it is the most common one in real finance models: a
                # totals cell whose SUM range was dragged one row too far, so
                # `A6 = SUM(A1:A10)` includes A6 itself. Excel raises its own "Circular
                # Reference" warning for this. The ref scan above only sees a range's two
                # *endpoints*, so `A1 = SUM(A1:A5)` was caught (A1 is an endpoint) while
                # the far more common interior case was silently missed. Verified
                # empirically before fixing, not inferred from reading the code.
                for rm in QUALIFIED_RANGE_RE.finditer(masked):
                    q_sheet, b_sheet, c1, r1, c2, r2 = rm.groups()
                    range_sheet = q_sheet or b_sheet or ws.title
                    if range_sheet != ws.title:
                        continue
                    lo_r, hi_r = sorted((int(r1), int(r2)))
                    lo_c, hi_c = sorted(
                        (
                            openpyxl.utils.cell.column_index_from_string(c1),
                            openpyxl.utils.cell.column_index_from_string(c2),
                        )
                    )
                    if lo_r <= cell.row <= hi_r and lo_c <= cell.column <= hi_c:
                        # self-edge: the DFS below reports this as a 1-cell cycle
                        refs.add(node)
                if refs:
                    edges.setdefault(node, set()).update(refs)

    findings: list[Finding] = []
    visited: set[str] = set()
    stack: set[str] = set()
    path: list[str] = []

    def dfs(node: str) -> bool:
        visited.add(node)
        stack.add(node)
        path.append(node)
        for neighbor in edges.get(node, ()):
            if neighbor in stack:
                cycle = path[path.index(neighbor):] + [neighbor]
                sheet_name, cell_ref = node.split("!", 1)
                findings.append(
                    Finding(
                        sheet=sheet_name,
                        cell=cell_ref,
                        kind="circular_reference",
                        message=f"Circular reference chain: {' -> '.join(cycle)}",
                        severity="high",
                    )
                )
                return True
            if neighbor not in visited:
                if dfs(neighbor):
                    return True
        stack.discard(node)
        path.pop()
        return False

    for node in list(edges.keys()):
        if node not in visited:
            dfs(node)

    return findings


def find_external_references(wb) -> list[Finding]:
    """
    Flags formulas that reference another workbook (e.g. [1]Sheet1!A1 or
    '[Budget.xlsx]Sheet1'!A1). These are not necessarily broken, but they
    break silently when the source file is renamed, moved, or unavailable —
    worth a manual check before relying on the model.
    """
    findings: list[Finding] = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if not _is_formula(cell):
                    continue
                if EXTERNAL_REF_RE.search(cell.value):
                    findings.append(
                        Finding(
                            sheet=ws.title,
                            cell=cell.coordinate,
                            kind="external_reference",
                            message=(
                                f"Formula references another workbook: {cell.value!r}. "
                                f"Verify the source file is still available at the expected "
                                f"path before relying on this value."
                            ),
                        )
                    )
    return findings


def lint_workbook(path: str | Path) -> LintResult:
    wb = openpyxl.load_workbook(path, data_only=False)
    result = LintResult()
    for ws in wb.worksheets:
        for f in find_hardcoded_in_formula_regions(ws):
            result.findings.append(f)
        for f in find_inconsistent_formulas(ws):
            result.findings.append(f)
    for f in find_circular_references(wb):
        result.findings.append(f)
    for f in find_external_references(wb):
        result.findings.append(f)
    return result


def main() -> int:
    if len(sys.argv) != 2:
        print("Usage: python risk_linter.py <workbook.xlsx>", file=sys.stderr)
        return 2

    path = Path(sys.argv[1])
    if not path.exists():
        print(f"File not found: {path}", file=sys.stderr)
        return 2

    result = lint_workbook(path)

    if not result.findings:
        print(f"No issues flagged in {path.name}. (Screening only — not a guarantee of correctness.)")
        return 0

    high = [f for f in result.findings if f.severity == "high"]
    review = [f for f in result.findings if f.severity != "high"]

    print(f"{result.count} item(s) flagged in {path.name}:\n")
    if high:
        print(f"-- {len(high)} high-priority --")
        for f in high:
            print(f"  {f}")
        print()
    if review:
        print(f"-- {len(review)} for review --")
        for f in review:
            print(f"  {f}")

    print(
        "\nThis is a screening aid, not an audit. Review each item in context — "
        "some flags will be intentional design choices, not errors."
    )
    return 1


if __name__ == "__main__":
    sys.exit(main())
