from __future__ import annotations

import logging
import re
import zipfile
from dataclasses import dataclass, field
from io import BytesIO
from pathlib import Path

# The engine ships no type stubs, and by design it is installed only in this
# container's image — never anywhere the repo-wide mypy run can see it.
import formulas  # type: ignore[import-not-found]
from formulas.functions import get_functions  # type: ignore[import-not-found]
from formulas.tokens.operand import XlError  # type: ignore[import-not-found]
from openpyxl import load_workbook

logger = logging.getLogger("formula_evaluator")

# The engine embeds the file's name in every cell key, so we always load from this
# exact name and the key mapping stays deterministic regardless of what the user
# called their upload.
WORKBOOK_FILENAME = "workbook.xlsx"

# A function call in a formula: a name followed by an open paren. Cell references
# and table structured references (`Table1[Col]`) are not followed by `(`, so they
# do not match. Names are compared uppercased against the engine registry.
_FUNC_CALL_RE = re.compile(r"\b([A-Z][A-Z0-9_.]*)\s*\(", re.IGNORECASE)

# Excel string literals are double-quoted, with an embedded quote written "". They
# are stripped before the scan above runs: otherwise `=CONCATENATE("SEQUENCE(1)")`
# trips the unsupported-functions gate on text that is data, not a call.
_STRING_LITERAL_RE = re.compile(r'"(?:[^"]|"")*"')

# Excel lets a formula qualify a post-2007 function as `_xlfn.NAME`; the registry
# holds both spellings, so strip the prefix before the membership test.
_XLFN_PREFIX = "_XLFN."

# Ceiling on the workbook's *decompressed* size. Bounding the upload bounds only
# the compressed bytes; `.xlsx` is a zip. Overridden per request by the service.
DEFAULT_MAX_UNCOMPRESSED_BYTES = 200 * 1024 * 1024


class EvaluationError(Exception):
    """Raised for any caller-correctable failure. The message reaches the caller."""


class UnsupportedFunctionError(EvaluationError):
    """The workbook uses a function the engine does not implement.

    Deliberately fatal rather than best-effort: the engine may return a plausible
    number for an unimplemented function (``INDIRECT`` with a literal argument
    does exactly that), and a wrong number presented as an answer is worse than a
    refusal that names the function.
    """

    def __init__(self, names: list[str]) -> None:
        self.names = names
        joined = ", ".join(names)
        super().__init__(
            f"workbook uses {len(names)} function(s) this evaluator does not implement: {joined}"
        )


class ModelBuildError(EvaluationError):
    """The engine could not load the workbook into a model.

    ``exception`` is the engine's exception class and ``features`` the workbook
    constructs present that are known to be hard for it, so the caller can say
    what in the file is the likely cause.
    """

    def __init__(self, exception: str, detail: str, features: list[str]) -> None:
        self.exception = exception
        self.detail = detail
        self.features = features
        super().__init__(f"cannot build workbook model: {exception}: {detail}")


@dataclass(frozen=True)
class CellValue:
    """One evaluated cell.

    ``error`` holds the Excel error literal (``#DIV/0!``, ``#NAME?``, ``#REF!``…)
    when the cell evaluated to one, and ``value`` is then ``None``. The two are
    kept apart so a caller cannot mistake the string ``"#DIV/0!"`` for a result.
    """

    value: float | int | str | bool | None
    error: str | None = None


@dataclass
class EvaluationResult:
    values: dict[str, CellValue] = field(default_factory=dict)
    formula_cells: int = 0
    overrides_applied: int = 0
    sheets: list[str] = field(default_factory=list)


def _formula_text(value: object) -> str | None:
    """Return the formula a cell holds, or ``None`` for a plain value.

    A cell carries its formula as a bare ``str`` or, for legacy CSE and modern
    dynamic-array formulas, as an ``ArrayFormula`` whose ``.text`` holds it —
    matching only ``str`` drops every array formula silently.
    """
    if isinstance(value, str):
        return value if value.startswith("=") else None
    text = getattr(value, "text", None)
    if isinstance(text, str) and text.startswith("="):
        return text
    return None


def check_archive_size(data: bytes, max_uncompressed_bytes: int) -> None:
    """Reject a workbook that inflates past ``max_uncompressed_bytes``.

    ``.xlsx`` is a zip container, so bounding the *upload* bounds the compressed
    size only. A small, highly compressible crafted file can inflate enormously
    inside ``load_workbook`` — and the formula-cell gate cannot catch it, because
    that gate needs the file parsed first. The zip central directory declares the
    uncompressed size of every member, so this costs a directory read.
    """
    try:
        with zipfile.ZipFile(BytesIO(data)) as archive:
            total = sum(info.file_size for info in archive.infolist())
    except zipfile.BadZipFile as exc:
        raise EvaluationError(f"cannot read workbook: {exc}") from exc
    if total > max_uncompressed_bytes:
        raise EvaluationError(
            f"workbook inflates to {total} bytes, above the "
            f"{max_uncompressed_bytes} uncompressed limit"
        )


def collect_formulas(data: bytes) -> tuple[dict[str, dict[str, str]], dict[str, str]]:
    """Read every formula in the workbook: ``(cells, defined_names)``.

    ``cells`` maps ``{sheet_name: {ref: formula}}``; ``defined_names`` maps a
    name to the formula it resolves to.

    **Defined names are scanned too, and that is not cosmetic.** A named range
    whose definition uses an unimplemented function is invisible to a cell-only
    walk, so the workbook would sail past the unsupported-function gate and be
    evaluated anyway — the exact "plausible wrong number" outcome that gate
    exists to prevent. Both workbook-global and worksheet-local names are read.

    Uses ``openpyxl`` (already an engine dependency) rather than the engine's own
    model so the gates and the scan can run *before* the expensive graph build.
    """
    cells: dict[str, dict[str, str]] = {}
    names: dict[str, str] = {}
    try:
        wb = load_workbook(BytesIO(data), data_only=False, read_only=True)
    except Exception as exc:  # noqa: BLE001 — any malformed upload is a 422
        raise EvaluationError(f"cannot read workbook: {exc}") from exc
    try:
        for sheet in wb.worksheets:
            found = {
                cell.coordinate: text
                for row in sheet.iter_rows()
                for cell in row
                if (text := _formula_text(getattr(cell, "value", None))) is not None
            }
            if found:
                cells[sheet.title] = found
        names.update(_defined_names(wb))
        for sheet in wb.worksheets:
            names.update(_defined_names(sheet, prefix=f"{sheet.title}!"))
    finally:
        wb.close()
    return cells, names


def _defined_names(holder: object, prefix: str = "") -> dict[str, str]:
    """Defined names on a workbook or worksheet, as ``{name: definition}``.

    Tolerant by construction: a workbook with no names, or an openpyxl version
    that shapes the collection differently, must degrade to "no names" rather
    than fail the whole evaluation.
    """
    container = getattr(holder, "defined_names", None)
    if not container:
        return {}
    found: dict[str, str] = {}
    try:
        for name in container:
            definition = getattr(container[name], "value", None)
            if isinstance(definition, str) and definition:
                found[f"{prefix}{name}"] = definition
    except (AttributeError, KeyError, TypeError):  # pragma: no cover — shape drift
        logger.warning("could not read defined names from %s", type(holder).__name__)
    return found


def collect_formula_cells(data: bytes) -> dict[str, dict[str, str]]:
    """``collect_formulas``' cell half. Kept for callers that only want cells."""
    return collect_formulas(data)[0]


def unsupported_functions(
    formula_cells: dict[str, dict[str, str]],
    defined_names: dict[str, str] | None = None,
) -> list[str]:
    """Names used by the workbook that the engine does not implement, sorted.

    Static and exhaustive over both cell formulas and defined names: every
    function name is checked against the engine's 645-entry registry. See the
    module docstring for why the alternative — inspecting results for ``#NAME?``
    — is unsound.
    """
    registry = get_functions()
    seen: set[str] = set()
    formulas_to_scan = [f for sheet in formula_cells.values() for f in sheet.values()]
    formulas_to_scan.extend((defined_names or {}).values())
    for formula in formulas_to_scan:
        for raw in _FUNC_CALL_RE.findall(_STRING_LITERAL_RE.sub('""', formula)):
            name = raw.upper()
            if name.startswith(_XLFN_PREFIX):
                name = name[len(_XLFN_PREFIX) :]
            if name in registry or f"{_XLFN_PREFIX}{name}" in registry:
                continue
            seen.add(name)
    return sorted(seen)


def _engine_key(sheet: str, ref: str) -> str:
    """Our ``Sheet!A1`` → the engine's ``'[workbook.xlsx]SHEET'!A1``."""
    return f"'[{WORKBOOK_FILENAME}]{sheet.upper()}'!{ref.upper()}"


def parse_cell_ref(address: str) -> tuple[str, str]:
    """Split a wire address ``Sheet!A1`` into ``(sheet, ref)``.

    Sheet names containing ``!`` are not addressable and are rejected rather than
    guessed at; a quoted ``'Raw Data'!A1`` is accepted and unquoted.
    """
    if "!" not in address:
        raise EvaluationError(f"cell address must be 'Sheet!Ref' (got {address!r})")
    sheet, _, ref = address.rpartition("!")
    sheet = sheet.strip()
    if sheet.startswith("'") and sheet.endswith("'") and len(sheet) >= 2:
        sheet = sheet[1:-1]
    if not sheet or not ref:
        raise EvaluationError(f"cell address must be 'Sheet!Ref' (got {address!r})")
    return sheet, ref.strip()


def _to_python(raw: object) -> CellValue:
    """Normalise one engine value into JSON-safe ``CellValue``."""
    if isinstance(raw, XlError):
        return CellValue(value=None, error=str(raw))
    item = getattr(raw, "item", None)  # numpy scalar → python scalar
    if callable(item):
        try:
            raw = item()
        except (ValueError, AttributeError):
            pass
    if raw is None or isinstance(raw, bool | int | str):
        return CellValue(value=raw)
    if isinstance(raw, float):
        # JSON has no NaN/Infinity; surface them as errors rather than emitting
        # literals that json.loads accepts but strict parsers reject.
        if raw != raw or raw in (float("inf"), float("-inf")):
            return CellValue(value=None, error="#NUM!")
        return CellValue(value=raw)
    return CellValue(value=str(raw))


def _cell_from_solution(solution: dict, key: str) -> CellValue | None:
    """Read one cell out of a solved model, or ``None`` if the key is absent."""
    if key not in solution:
        return None
    holder = solution[key]
    value = getattr(holder, "value", holder)
    try:
        raw = value[0, 0]
    except (TypeError, IndexError, KeyError):
        raw = value
    return _to_python(raw)


# Constructs the engine handles poorly, by the archive part that marks them.
_FEATURE_PARTS = (
    ("xl/tables/", "Excel tables"),
    ("xl/externalLinks/", "links to other workbooks"),
    ("xl/pivotTables/", "pivot tables"),
    ("xl/connections.xml", "data connections"),
)

_MAX_DETAIL_CHARS = 300


def workbook_features(data: bytes) -> list[str]:
    """The constructs in ``_FEATURE_PARTS`` this workbook contains, in that order."""
    try:
        with zipfile.ZipFile(BytesIO(data)) as archive:
            names = archive.namelist()
    except zipfile.BadZipFile:
        return []
    return [label for part, label in _FEATURE_PARTS if any(n.startswith(part) for n in names)]


def _engine_detail(exc: BaseException) -> str:
    """The engine's message on one line. Its errors carry ``(format, value)`` args."""
    args = exc.args
    text = str(exc)
    if len(args) >= 2 and isinstance(args[0], str) and "%s" in args[0]:
        try:
            text = args[0] % tuple(args[1:])
        except TypeError:
            pass
    return " ".join(text.split())[:_MAX_DETAIL_CHARS]


# --------------------------------------------------------------------------
# Rewriting what the engine cannot read
# --------------------------------------------------------------------------
#
# The engine cannot parse a structured reference (`Table1[Amount]`, `[@Amount]`)
# and fails the whole model on one; it also lacks SUBTOTAL, which every table
# total row stores. Each is rewritten on the engine's copy into what it denotes.
# Anything that does not resolve exactly is left as written, so it is still
# refused rather than computed over a guess.


@dataclass(frozen=True)
class _Table:
    sheet: str
    min_col: int
    min_row: int
    max_col: int
    max_row: int
    header_rows: int
    totals_rows: int
    columns: tuple[str, ...]  # casefolded, in order

    def contains(self, sheet: str, row: int, col: int) -> bool:
        return (
            sheet == self.sheet
            and self.min_row <= row <= self.max_row
            and self.min_col <= col <= self.max_col
        )


def _read_tables(wb: object) -> dict[str, _Table]:
    from openpyxl.utils import range_boundaries

    tables: dict[str, _Table] = {}
    for ws in wb.worksheets:  # type: ignore[attr-defined]
        for table in ws.tables.values():
            min_col, min_row, max_col, max_row = range_boundaries(table.ref)
            header_rows = 0 if table.headerRowCount == 0 else 1
            tables[table.displayName.casefold()] = _Table(
                sheet=ws.title,
                min_col=min_col,
                min_row=min_row,
                max_col=max_col,
                max_row=max_row,
                header_rows=header_rows,
                totals_rows=1 if table.totalsRowCount else 0,
                columns=tuple(str(c.name).casefold() for c in table.tableColumns),
            )
    return tables


def _skip_quoted(text: str, start: int, quote: str) -> int:
    """Index just past the quoted run opening at ``start``; a doubled quote escapes."""
    i = start + 1
    while i < len(text):
        if text[i] == quote:
            if i + 1 < len(text) and text[i + 1] == quote:
                i += 2
                continue
            return i + 1
        i += 1
    return len(text)


def _group_end(text: str, start: int) -> int:
    """Index just past the bracket group opening at ``start``; ``'`` escapes one char."""
    depth = 0
    i = start
    while i < len(text):
        ch = text[i]
        if ch == "'":
            i += 2
            continue
        if ch == "[":
            depth += 1
        elif ch == "]":
            depth -= 1
            if depth == 0:
                return i + 1
        i += 1
    return -1


def _split_top(text: str, sep: str) -> list[str]:
    """Split on ``sep`` outside brackets."""
    parts, depth, current, i = [], 0, [], 0
    while i < len(text):
        ch = text[i]
        if ch == "'" and i + 1 < len(text):
            current.append(text[i : i + 2])
            i += 2
            continue
        if ch == "[":
            depth += 1
        elif ch == "]":
            depth -= 1
        if ch == sep and depth == 0:
            parts.append("".join(current))
            current = []
        else:
            current.append(ch)
        i += 1
    parts.append("".join(current))
    return parts


def _unescape(name: str) -> str:
    return re.sub(r"'(.)", r"\1", name).strip().casefold()


_Spec = tuple[frozenset[str], bool, tuple[str, str] | None]


def _column_bounds(part: str) -> tuple[str, str] | None:
    """``[A]`` or ``[A]:[B]`` as ``(first, last)`` column names."""
    bounds = [b.strip() for b in _split_top(part, ":")]
    if len(bounds) > 2 or not all(b.startswith("[") and b.endswith("]") for b in bounds):
        return None
    return _unescape(bounds[0][1:-1]), _unescape(bounds[-1][1:-1])


def _parse_specifier(inner: str) -> _Spec | None:
    """``inner`` (the text between a reference's outer brackets) as
    ``(items, this_row, columns)``, or ``None`` when it is not a form we resolve."""
    if inner.startswith("@"):
        rest = inner[1:]
        if not rest:
            return frozenset(), True, None
        columns = _column_bounds(rest) if rest.startswith("[") else (_unescape(rest),) * 2
        return (frozenset(), True, columns) if columns else None
    if not inner.startswith("["):
        if inner.startswith("#"):
            item = inner.strip().casefold()
            return (
                frozenset() if item == "#this row" else frozenset({item}),
                item == "#this row",
                None,
            )
        name = _unescape(inner)
        return frozenset(), False, (name, name)
    items: set[str] = set()
    columns = None
    for part in (p.strip() for p in _split_top(inner, ",")):
        if part.startswith("[#") and part.endswith("]") and ":" not in part:
            items.add(part[1:-1].strip().casefold())
            continue
        # xlsxwriter writes `[[#This Row],Amount]`, with the column unbracketed.
        bounds = _column_bounds(part) if part.startswith("[") else (_unescape(part),) * 2
        if columns is not None or bounds is None:
            return None
        columns = bounds
    this_row = "#this row" in items
    items.discard("#this row")
    return frozenset(items), this_row, columns


def _column_letter(col: int) -> str:
    from openpyxl.utils import get_column_letter

    return str(get_column_letter(col))


def _resolve(table: _Table, spec: _Spec, sheet: str | None, row: int | None) -> str | None:
    """The A1 reference a parsed specifier denotes, or ``None`` if it does not resolve."""
    items, this_row, columns = spec
    first_data = table.min_row + table.header_rows
    last_data = table.max_row - table.totals_rows
    if this_row:
        if items or row is None or sheet != table.sheet or not first_data <= row <= last_data:
            return None
        top = bottom = row
    else:
        spans = {
            frozenset(): (first_data, last_data),
            frozenset({"#data"}): (first_data, last_data),
            frozenset({"#all"}): (table.min_row, table.max_row),
            frozenset({"#headers"}): (table.min_row, table.min_row) if table.header_rows else None,
            frozenset({"#totals"}): (table.max_row, table.max_row) if table.totals_rows else None,
            frozenset({"#headers", "#data"}): (table.min_row, last_data),
            frozenset({"#data", "#totals"}): (first_data, table.max_row),
        }
        span = spans.get(items)
        if span is None:
            return None
        top, bottom = span
    if top > bottom:
        return None
    if columns is None:
        left, right = table.min_col, table.max_col
    else:
        try:
            first, last = (table.min_col + table.columns.index(name) for name in columns)
        except ValueError:
            return None
        left, right = min(first, last), max(first, last)
    ref = f"${_column_letter(left)}${top}"
    if (left, top) != (right, bottom):
        ref += f":${_column_letter(right)}${bottom}"
    if sheet != table.sheet:
        ref = "'" + table.sheet.replace("'", "''") + "'!" + ref
    return ref


_NAME_CHAR_EXTRA = "_.\\"
_SHEET_BANG_RE = re.compile(r"(?:[^\W\d][\w.]*|'(?:[^']|'')+')!")


def _rewrite_formula(
    formula: str,
    tables: dict[str, _Table],
    sheet: str | None = None,
    row: int | None = None,
    col: int | None = None,
) -> str:
    """``formula`` with every resolvable structured reference written as A1.

    ``sheet``/``row``/``col`` place the formula's own cell, for an unqualified
    ``[Col]`` (the table holding the cell) and for ``[@Col]`` (the cell's row).
    A defined name has no cell, so only qualified, row-free references resolve.
    """
    out: list[str] = []
    i, n = 0, len(formula)
    while i < n:
        ch = formula[i]
        if ch in "\"'":
            j = _skip_quoted(formula, i, ch)
            out.append(formula[i:j])
            i = j
            continue
        if ch.isalnum() or ch in _NAME_CHAR_EXTRA:
            j = i
            while j < n and (formula[j].isalnum() or formula[j] in _NAME_CHAR_EXTRA):
                j += 1
            name = formula[i:j]
            table = tables.get(name.casefold())
            if table is not None and j < n and formula[j] == "[":
                end = _group_end(formula, j)
                spec = _parse_specifier(formula[j + 1 : end - 1]) if end > 0 else None
                ref = _resolve(table, spec, sheet, row) if spec is not None else None
                if ref is not None:
                    out.append(ref)
                    i = end
                    continue
            out.append(name)
            i = j
            continue
        if ch == "[":
            end = _group_end(formula, i)
            # `[1]Sheet!A1` is a link to another workbook, not a table reference.
            if end > 0 and not _SHEET_BANG_RE.match(formula, end):
                owner = None
                if sheet is not None and row is not None and col is not None:
                    owner = next((t for t in tables.values() if t.contains(sheet, row, col)), None)
                spec = _parse_specifier(formula[i + 1 : end - 1]) if owner else None
                ref = _resolve(owner, spec, sheet, row) if owner and spec else None
                if ref is not None:
                    out.append(ref)
                    i = end
                    continue
            if end > 0:
                out.append(formula[i:end])
                i = end
                continue
        out.append(ch)
        i += 1
    return "".join(out)


# SUBTOTAL's function numbers, as the plain function each one equals over a
# range with no hidden row and no other SUBTOTAL in it. 1 to 11 and 101 to 111
# differ only on manually hidden rows, and both skip filtered ones.
_SUBTOTAL_FUNCTIONS = {
    1: "AVERAGE",
    2: "COUNT",
    3: "COUNTA",
    4: "MAX",
    5: "MIN",
    6: "PRODUCT",
    7: "STDEV",
    8: "STDEVP",
    9: "SUM",
    10: "VAR",
    11: "VARP",
}
_SUBTOTAL_CALL_RE = re.compile(r"(?<![\w.])SUBTOTAL\(", re.IGNORECASE)
_PLAIN_RANGE_RE = re.compile(
    r"^(?:'(?P<quoted>(?:[^']|'')+)'!|(?P<bare>[^\W\d][\w.]*)!)?"
    r"\$?(?P<c1>[A-Z]{1,3})\$?(?P<r1>\d+)(?::\$?(?P<c2>[A-Z]{1,3})\$?(?P<r2>\d+))?$",
    re.IGNORECASE,
)


def _quoted_spans(formula: str) -> list[tuple[int, int]]:
    """``(start, end)`` of every string literal and quoted sheet name."""
    spans, i = [], 0
    while i < len(formula):
        if formula[i] in "\"'":
            end = _skip_quoted(formula, i, formula[i])
            spans.append((i, end))
            i = end
        else:
            i += 1
    return spans


def _call_end(formula: str, open_paren: int) -> int:
    """Index of the parenthesis closing the call opened at ``open_paren``, or -1."""
    depth, i = 0, open_paren
    while i < len(formula):
        ch = formula[i]
        if ch in "\"'":
            i = _skip_quoted(formula, i, ch)
            continue
        if ch in "([{":
            depth += 1
        elif ch in ")]}":
            depth -= 1
            if depth == 0:
                return i
        i += 1
    return -1


def _split_args(text: str) -> list[str]:
    """Top-level comma-separated arguments of a call."""
    args, depth, start, i = [], 0, 0, 0
    while i < len(text):
        ch = text[i]
        if ch in "\"'":
            i = _skip_quoted(text, i, ch)
            continue
        if ch in "([{":
            depth += 1
        elif ch in ")]}":
            depth -= 1
        elif ch == "," and depth == 0:
            args.append(text[start:i])
            start = i + 1
        i += 1
    args.append(text[start:])
    return [a.strip() for a in args]


@dataclass(frozen=True)
class _SheetFacts:
    """What the SUBTOTAL check needs, read once per workbook rather than per call."""

    sheets: frozenset[str]
    hidden_rows: dict[str, frozenset[int]]
    subtotal_cells: dict[str, tuple[tuple[int, int], ...]]  # (row, col) per sheet


def _sheet_facts(wb: object, formula_cells: dict[str, dict[str, str]]) -> _SheetFacts:
    from openpyxl.utils import coordinate_to_tuple

    worksheets = wb.worksheets  # type: ignore[attr-defined]
    return _SheetFacts(
        sheets=frozenset(ws.title for ws in worksheets),
        hidden_rows={
            ws.title: frozenset(r for r, dim in ws.row_dimensions.items() if dim.hidden)
            for ws in worksheets
        },
        subtotal_cells={
            sheet: tuple(
                coordinate_to_tuple(ref) for ref, f in cells.items() if "SUBTOTAL(" in f.upper()
            )
            for sheet, cells in formula_cells.items()
        },
    )


def _subtotal_safe(ranges: list[str], sheet: str | None, facts: _SheetFacts) -> bool:
    """Whether SUBTOTAL over ``ranges`` equals the plain function: every range is
    a plain reference, no row in it is hidden, and no cell in it is a SUBTOTAL."""
    from openpyxl.utils import column_index_from_string

    for text in ranges:
        match = _PLAIN_RANGE_RE.match(text)
        if match is None:
            return False
        target = (match["quoted"] or "").replace("''", "'") or match["bare"] or sheet
        if target is None or target not in facts.sheets:
            return False
        top, bottom = sorted((int(match["r1"]), int(match["r2"] or match["r1"])))
        left, right = sorted(
            column_index_from_string(c.upper()) for c in (match["c1"], match["c2"] or match["c1"])
        )
        if any(top <= r <= bottom for r in facts.hidden_rows.get(target, ())):
            return False
        if any(
            top <= r <= bottom and left <= c <= right
            for r, c in facts.subtotal_cells.get(target, ())
        ):
            return False
    return True


def _rewrite_subtotals(formula: str, sheet: str | None, facts: _SheetFacts) -> str:
    """``formula`` with each SUBTOTAL that equals a plain function written as it."""
    quoted = _quoted_spans(formula)
    out, i = [], 0
    for match in _SUBTOTAL_CALL_RE.finditer(formula):
        if match.start() < i or any(a <= match.start() < b for a, b in quoted):
            continue
        open_paren = match.end() - 1
        close = _call_end(formula, open_paren)
        if close < 0:
            break
        args = _split_args(formula[open_paren + 1 : close])
        number = int(args[0]) if args and args[0].isdigit() else 0
        function = _SUBTOTAL_FUNCTIONS.get(number - 100 if number > 100 else number)
        if function is None:
            continue
        if len(args) < 2 or not _subtotal_safe(args[1:], sheet, facts):
            continue
        out.append(formula[i : match.start()])
        out.append(f"{function}({','.join(args[1:])})")
        i = close + 1
    out.append(formula[i:])
    return "".join(out)


def prepare_for_engine(
    data: bytes,
    formula_cells: dict[str, dict[str, str]],
    defined_names: dict[str, str],
) -> tuple[bytes, dict[str, dict[str, str]], dict[str, str]]:
    """Rewrite what the engine cannot read into what it can, on the engine's copy.

    Table references become A1 ranges, then a SUBTOTAL that equals a plain
    function becomes it. Returns the bytes to load and the formulas as rewritten,
    which are what the unsupported-function gate must see. Cell keys and values
    are untouched, so every address the caller asks about still resolves.
    """
    every = [f for cells in formula_cells.values() for f in cells.values()]
    every.extend(defined_names.values())
    has_tables = "Excel tables" in workbook_features(data)
    if not any(("[" in f and has_tables) or "SUBTOTAL(" in f.upper() for f in every):
        return data, formula_cells, defined_names
    try:
        wb = load_workbook(BytesIO(data), data_only=False)
    except Exception as exc:  # noqa: BLE001 (collect_formulas already read it once)
        raise EvaluationError(f"cannot read workbook: {exc}") from exc
    from openpyxl.utils import coordinate_to_tuple

    tables = _read_tables(wb) if has_tables else {}
    facts = _sheet_facts(wb, formula_cells)
    cells_out: dict[str, dict[str, str]] = {}
    for sheet_name, cells in formula_cells.items():
        ws = wb[sheet_name]
        cells_out[sheet_name] = {}
        for ref, formula in cells.items():
            row, col = coordinate_to_tuple(ref)
            rewritten = (
                _rewrite_formula(formula, tables, sheet_name, row, col) if tables else formula
            )
            rewritten = _rewrite_subtotals(rewritten, sheet_name, facts)
            cells_out[sheet_name][ref] = rewritten
            if rewritten == formula:
                continue
            cell = ws[ref]
            if hasattr(cell.value, "text"):
                cell.value.text = rewritten
            else:
                cell.value = rewritten
    names_out: dict[str, str] = {}
    for holder, prefix in ((wb, ""), *((ws, f"{ws.title}!") for ws in wb.worksheets)):
        container = getattr(holder, "defined_names", None) or {}
        for name in list(container):
            entry = container[name]
            if not isinstance(entry.value, str):
                continue
            value = _rewrite_formula(entry.value, tables) if tables else entry.value
            value = _rewrite_subtotals(value, None, facts)
            entry.value = value
            names_out[f"{prefix}{name}"] = value
    out = BytesIO()
    wb.save(out)
    return out.getvalue(), cells_out, names_out


def evaluate_workbook(
    data: bytes,
    overrides: dict[str, float | int | str | bool] | None = None,
    cells: list[str] | None = None,
    *,
    max_formula_cells: int,
    max_uncompressed_bytes: int = DEFAULT_MAX_UNCOMPRESSED_BYTES,
    allow_unsupported: bool = False,
) -> EvaluationResult:
    """Evaluate ``data``, optionally under ``overrides``, and return cell values.

    ``cells`` restricts the response to specific ``Sheet!A1`` addresses; omitted,
    every formula cell in the workbook is returned. Overridden cells are always
    included — a what-if answer that omits the input it changed is hard to read.

    Raises ``UnsupportedFunctionError`` before doing any work when the workbook
    uses a function the engine lacks (unless ``allow_unsupported``), and
    ``EvaluationError`` for an unreadable workbook, a breached size gate, or an
    override naming a cell the model does not contain.
    """
    overrides = overrides or {}
    # Cheapest gate first: a zip directory read, before anything is decompressed.
    check_archive_size(data, max_uncompressed_bytes)
    formula_cells, defined_names = collect_formulas(data)
    total = sum(len(v) for v in formula_cells.values())

    if total > max_formula_cells:
        raise EvaluationError(
            f"workbook has {total} formula cells, above the {max_formula_cells} limit"
        )

    original = data
    data, formula_cells, defined_names = prepare_for_engine(data, formula_cells, defined_names)
    missing = unsupported_functions(formula_cells, defined_names)
    if missing and not allow_unsupported:
        raise UnsupportedFunctionError(missing)

    import tempfile

    with tempfile.TemporaryDirectory(prefix="formula-eval-") as tmp:
        path = Path(tmp) / WORKBOOK_FILENAME
        path.write_bytes(data)
        try:
            model = formulas.ExcelModel().loads(str(path)).finish()
        except Exception as exc:  # noqa: BLE001
            raise ModelBuildError(
                type(exc).__name__, _engine_detail(exc), workbook_features(original)
            ) from exc

        # Resolve overrides against the *baseline* solution before applying them.
        # The engine ignores an unknown or mis-cased input key without complaint
        # and hands back baseline numbers, so this is the only thing standing
        # between a typo and a confidently wrong what-if answer.
        try:
            baseline = model.calculate()
        except Exception as exc:  # noqa: BLE001
            raise EvaluationError(f"evaluation failed: {exc}") from exc

        inputs: dict[str, object] = {}
        for address, value in overrides.items():
            sheet, ref = parse_cell_ref(address)
            key = _engine_key(sheet, ref)
            if key not in baseline:
                raise EvaluationError(
                    f"override {address!r} does not resolve to a cell in this workbook"
                )
            inputs[key] = value

        solution = baseline
        if inputs:
            try:
                solution = model.calculate(inputs=inputs)
            except Exception as exc:  # noqa: BLE001
                raise EvaluationError(f"what-if evaluation failed: {exc}") from exc

    # Which addresses to report.
    if cells is not None:
        wanted = [parse_cell_ref(a) for a in cells]
    else:
        wanted = [(sheet, ref) for sheet, refs in formula_cells.items() for ref in refs]
    for address in overrides:
        pair = parse_cell_ref(address)
        if pair not in wanted:
            wanted.append(pair)

    result = EvaluationResult(
        formula_cells=total,
        overrides_applied=len(inputs),
        sheets=sorted(formula_cells),
    )
    for sheet, ref in wanted:
        cell = _cell_from_solution(solution, _engine_key(sheet, ref))
        if cell is None:
            # Requested a cell the model has no node for (an empty cell, or a
            # sheet that holds no formulas). Reported as an explicit error rather
            # than omitted, so the caller never reads absence as zero.
            result.values[f"{sheet}!{ref}"] = CellValue(value=None, error="#N/A")
            continue
        result.values[f"{sheet}!{ref}"] = cell
    return result
